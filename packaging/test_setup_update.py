# setup_update.py 无头单测：不访问外网，HTTP 一律打桩（mock urllib.request.urlopen），文件操作走临时目录。
# 覆盖：版本解析与比较、清单校验逐类非法样例、fetch_manifest 逐前缀回退（内容非法也换）、_http_get 打桩四态、
# download_package 逐镜像回退、extract_installer（正常 / 无 exe / 多 exe / zip-slip / 哈希不符）、build_handoff_args、
# replace_old_exe（结构化字典：replaced / recreated / same / missing / failed，回滚失败如实报告备份路径）、
# 中途断流换来源（B3）、镜像缓存直连复核（B4）、run_update 汇总文本与交接成功后删 zip（B5）、
# 过渡期旧发布密钥信任（2g：旧钥签的清单只允许得出「没有新版本」，含线上 v1.5.1 的真实样本）、
# 当前版本号不可读时拒绝更新、replace_old_exe(running_exe=) 指定本安装器（v1.7.1 自 2.0 线移植，2026-12-08）；
# 第 9 节（更新频道分离；2.0 线第八轮第三段实现，v1.7.1 移植）：产品线两道判断（channel 与签过名的 version 主版本号）、
# 清单地址（2.0 线固定标签 latest-2.0 / 1.x 线「最新版」）、镜像与直连复核两条路都受约束、全部 404 时说明
# 「清单还没有发布」、(iv) GitHub API 资产直连末位候选（取清单与下载安装包，排在全部内置地址之后）、
# `--verify-manifest --line`。旧用例把被测模块配成 1.x 线运行；第 9 节在 as_line() 里临时切换产品线。
# 用法：python packaging\test_setup_update.py   期望末行 RESULT: PASS、退出码 0
import base64
import hashlib
import http.client
import importlib.util
import io
import json
import math
import os
import secrets
import subprocess
import sys
import tempfile
import urllib.error
import zipfile
from unittest import mock

_HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, _HERE)  # 让 setup_update 内部的延迟 import setup_actions 可用

spec = importlib.util.spec_from_file_location("setup_update", os.path.join(_HERE, "setup_update.py"))
su = importlib.util.module_from_spec(spec)
sys.modules["setup_update"] = su  # 注册：setup_actions 的 import setup_update 复用同一模块对象（打桩才生效）
spec.loader.exec_module(su)

ok = True
def check(cond, label):
    global ok
    print(("pass: " if cond else "FAIL: ") + label)
    if not cond: ok = False

def expect_update_error(fn, code, label, contains=None):
    try:
        fn()
        check(False, label + "（未抛出）")
    except su.UpdateError as e:
        good = e.code == code and (contains is None or contains in e.message)
        check(good, label + ("" if good else f"（实际 code={e.code} message={e.message}）"))


# ---------------- 0) 测试用 RSA 密钥对（1024 位，纯 Python：secrets + Miller-Rabin） ----------------
# 清单签名规格要求「测试侧实现 PKCS#1 v1.5 签名」：生成自己的密钥对，打桩替换 su.RELEASE_KEY_N/E，
# 绝不读取真实发布私钥。正文 / 填充格式与 setup_update.verify_manifest_signature 的期望逐字节一致。
def _is_probable_prime(x, rounds=40):
    if x < 2:
        return False
    for sp in (2, 3, 5, 7, 11, 13, 17, 19, 23, 29, 31, 37):
        if x % sp == 0:
            return x == sp
    d = x - 1
    r = 0
    while d % 2 == 0:
        d //= 2
        r += 1
    for _ in range(rounds):
        a = secrets.randbelow(x - 3) + 2
        v = pow(a, d, x)
        if v in (1, x - 1):
            continue
        for _ in range(r - 1):
            v = pow(v, 2, x)
            if v == x - 1:
                break
        else:
            return False
    return True

def _gen_prime(bits):
    while True:
        c = secrets.randbits(bits) | (1 << (bits - 1)) | 1
        if _is_probable_prime(c):
            return c

def _make_keypair():
    while True:
        p, q = _gen_prime(512), _gen_prime(512)
        if p == q:
            continue
        lam = math.lcm(p - 1, q - 1)
        if math.gcd(65537, lam) != 1:
            continue
        return p * q, 65537, pow(65537, -1, lam)

_TEST_N, _TEST_E, _TEST_D = _make_keypair()
_TEST_N2, _TEST_E2, _TEST_D2 = _make_keypair()   # 第二对：「错密钥签名必须失败」用例

def pkcs1v15_sign(data: bytes, n, d) -> bytes:
    """测试侧 PKCS#1 v1.5 + SHA-256 签名（与发布侧 SignData(bytes, SHA256-OID) 同一格式）"""
    k = (n.bit_length() + 7) // 8
    digest = hashlib.sha256(data).digest()
    prefix = bytes.fromhex("3031300d060960864801650304020105000420")
    tail = prefix + digest
    em = b"\x00\x01" + b"\xff" * (k - 3 - len(tail)) + b"\x00" + tail
    return pow(int.from_bytes(em, "big"), d, n).to_bytes(k, "big")

def sign_manifest(m) -> str:
    """用测试私钥给清单签名（返回 base64）——签名正文按 su.manifest_signing_text 生成"""
    return base64.b64encode(pkcs1v15_sign(su.manifest_signing_text(m).encode("utf-8"), _TEST_N, _TEST_D)).decode("ascii")

def sign_manifest_wrong_key(m) -> str:
    """用第二对测试密钥签名（模拟「另一个发布者」的签名）"""
    return base64.b64encode(pkcs1v15_sign(su.manifest_signing_text(m).encode("utf-8"), _TEST_N2, _TEST_D2)).decode("ascii")

# 打桩：验签改用测试公钥（模块级常量调用时读取，这里直接替换）
su.RELEASE_KEY_N = format(_TEST_N, "x")
su.RELEASE_KEY_E = _TEST_E

# 【频道分离】产品线配置：既有用例的清单版本都是 1.x，所以把被测模块配置成 1.x 线（读 GitHub「最新版」、
# 不启用 (iv) 末位候选），保持这些用例的原有语义。本线（1.x）源码里的缺省值本来就是 1.x 线，下面三行里
# 对产品线三项是原地赋值，实际只关掉了末位候选；第 9 节的 9.1 用 importlib 重新加载源码核对真实缺省值，
# 2.0 线的行为在 as_line() 里临时切换验证。
_LINE_DEFAULTS = dict(PRODUCT_LINE=su.PRODUCT_LINE, EXPECTED_MAJOR=su.EXPECTED_MAJOR, CHANNEL_TAG=su.CHANNEL_TAG,
                      MANIFEST_URL=su.MANIFEST_URL, ENABLE_API_FALLBACK=su.ENABLE_API_FALLBACK)
su.PRODUCT_LINE, su.EXPECTED_MAJOR, su.CHANNEL_TAG = "1.x", 1, None
su.MANIFEST_URL = su.channel_manifest_url(None)
su.ENABLE_API_FALLBACK = False

# ---------------- 1) 版本解析与比较 ----------------
check(su.parse_version("1.4.5") == (1, 4, 5), "parse_version：1.4.5 → (1,4,5)")
check(su.parse_version("1.10.0") == (1, 10, 0), "parse_version：逐段按整数比（1.10 > 1.9）")
check(su.parse_version(" 1.4 ") == (1, 4), "parse_version：容忍首尾空白、两段版本")
check(su.parse_version("") is None and su.parse_version("abc") is None
      and su.parse_version("1..4") is None and su.parse_version("1.4.5-beta") is None
      and su.parse_version(None) is None and su.parse_version(1.45) is None,
      "parse_version：空串/非数字/空段/后缀/非字符串 → None")
check(su.is_newer("1.4.5", "1.4.4") is True, "is_newer：新 > 旧 → True")
check(su.is_newer("1.4.4", "1.4.4") is False, "is_newer：相等 → False（严格大于）")
check(su.is_newer("1.4.3", "1.4.4") is False, "is_newer：旧 < 新 → False")
check(su.is_newer("1.4.5", "未知版本") is False, "is_newer：任一无法解析 → False")

# ---------------- 2) 清单校验（每类非法各一例） ----------------
GOOD_URL = "https://github.com/jasonisbrave/attachlink/releases/download/v1.4.5/AttachLink-1.4.5.zip"
SHA = "a" * 64
def manifest(**over):
    m = {"version": "1.4.5", "published": "2026-11-25", "url": GOOD_URL,
         "size_zip": 123, "sha256_zip": SHA, "sha256_exe": SHA,
         "notes_url": "https://github.com/jasonisbrave/attachlink/releases/tag/v1.4.5",
         "channel": "1.x"}   # 产品线字段（不参与签名）；本文件前面的用例都是 1.x 线清单
    m.update(over)
    m = {k: v for k, v in m.items() if v is not None}
    m["sig_alg"] = su.SIG_ALG
    m["signature"] = sign_manifest(m)   # 合法清单一律带测试密钥签名（sig 字段不参与正文）
    return m

def tamper_signed(m, **over):
    """对已签名的清单原地篡改字段（签名保持原样）——用于「篡改必须验签失败」用例"""
    m.update(over)
    return m

su.validate_manifest(manifest())  # 合法清单静默通过
check(True, "validate_manifest：合法清单通过")
expect_update_error(lambda: su.validate_manifest("not a dict"), "manifest", "清单校验：非 JSON 对象")
expect_update_error(lambda: su.validate_manifest(manifest(version="abc")), "manifest", "清单校验：version 非法")
expect_update_error(lambda: su.validate_manifest(manifest(url="http://github.com/jasonisbrave/attachlink/releases/download/v1.4.5/AttachLink-1.4.5.zip")),
                    "manifest", "清单校验：url 非 https")
expect_update_error(lambda: su.validate_manifest(manifest(url="https://evil.example.com/jasonisbrave/attachlink/releases/download/v1.4.5/AttachLink-1.4.5.zip")),
                    "manifest", "清单校验：url 主机不对", contains="github.com")
expect_update_error(lambda: su.validate_manifest(manifest(url="https://github.com/other/repo/releases/download/v1.4.5/AttachLink-1.4.5.zip")),
                    "manifest", "清单校验：url 路径前缀不对")
expect_update_error(lambda: su.validate_manifest(manifest(url="https://github.com/jasonisbrave/attachlink/releases/download/v1.4.5/AttachLink-1.4.5.exe")),
                    "manifest", "清单校验：url 不以 .zip 结尾")
expect_update_error(lambda: su.validate_manifest(manifest(sha256_zip="a" * 63)), "manifest", "清单校验：哈希 63 位")
expect_update_error(lambda: su.validate_manifest(manifest(sha256_exe="z" * 64)), "manifest", "清单校验：哈希非十六进制")
expect_update_error(lambda: su.validate_manifest(manifest(size_zip=-1)), "manifest", "清单校验：size_zip 为负")
expect_update_error(lambda: su.validate_manifest(manifest(size_zip=True)), "manifest", "清单校验：size_zip 为布尔")
expect_update_error(lambda: su.validate_manifest(manifest(notes_url="http://github.com/x")), "manifest", "清单校验：notes_url 非 https")
expect_update_error(lambda: su.validate_manifest(manifest(url=None)), "manifest", "清单校验：缺 url")

# 回环放宽：本地测试清单允许 http://127.0.0.1，但不放行外网 http / 哈希错误
su.validate_manifest(manifest(url="http://127.0.0.1:8765/AttachLink-1.4.5.zip"), relax_url_gate=True)
check(True, "validate_manifest：relax 下回环 http 清单通过")
expect_update_error(lambda: su.validate_manifest(manifest(url="http://example.com/x.zip"), relax_url_gate=True),
                    "manifest", "清单校验：relax 只放行回环，不放行外网 http")

# ---------------- 3) _http_get（打桩 urlopen：超时 / 404 / HTML / 正常 / 协议闸） ----------------
class FakeResp:
    def __init__(self, body=b"", status=200, ctype="application/json", headers=None):
        self._buf = io.BytesIO(body)
        self.status = status
        self.headers = headers if headers is not None else {"Content-Type": ctype}
    def read(self, n=-1):
        return self._buf.read(n)
    def getcode(self):
        return self.status
    def __enter__(self):
        return self
    def __exit__(self, *exc):
        return False

def fake_urlopen(responses, calls=None, record_headers=None):
    """按 URL 返回预设响应；'*' 兜底；预设值为可调用对象时逐次调用（每次拿全新响应），
    为 Exception 时抛出"""
    def _fake(request, timeout=None):
        url = request.full_url
        if calls is not None:
            calls.append(url)
        if record_headers is not None:
            record_headers.append(dict(request.header_items()))
        item = responses.get(url, responses.get("*"))
        if isinstance(item, Exception):
            raise item
        if callable(item):
            item = item()
        return item
    return _fake

with mock.patch("urllib.request.urlopen", fake_urlopen({"*": TimeoutError()})):
    expect_update_error(lambda: su._http_get("https://github.com/x.json", 1), "network",
                        "_http_get：超时 → network", contains="请求失败")
http404 = urllib.error.HTTPError("https://github.com/x.json", 404, "Not Found", None, io.BytesIO(b"nf"))
with mock.patch("urllib.request.urlopen", fake_urlopen({"*": http404})):
    expect_update_error(lambda: su._http_get("https://github.com/x.json", 1), "network",
                        "_http_get：404 → network", contains="404")
with mock.patch("urllib.request.urlopen", fake_urlopen({"*": FakeResp(b"<html>err</html>", ctype="text/html; charset=utf-8")})):
    status, ctype, body = su._http_get("https://github.com/x.json", 1)
    check(status == 200 and ctype.startswith("text/html") and body == b"<html>err</html>",
          "_http_get：返回 HTML 时如实透传（由调用方按类型拒绝）")
chunks_seen = []
with mock.patch("urllib.request.urlopen", fake_urlopen({"*": FakeResp(b'{"version":"1.4.5"}')})):
    status, ctype, body = su._http_get("https://github.com/x.json", 1, on_chunk=chunks_seen.append)
    check(status == 200 and ctype == "application/json" and body == b'{"version":"1.4.5"}',
          "_http_get：正常返回（状态 / 类型 / 响应体）")
    check(sum(chunks_seen) == len(body) and len(chunks_seen) >= 1, "_http_get：on_chunk 收到全部字节")
seen_headers = []
with mock.patch("urllib.request.urlopen", fake_urlopen({"*": lambda: FakeResp(b"ok")}, record_headers=seen_headers)):
    su._http_get("https://github.com/x.json", 1)
ua = seen_headers[0].get("User-agent", "")
check(isinstance(ua, str) and ua.startswith("AttachLinkSetup/"),
      f"_http_get：User-Agent 为 AttachLinkSetup/<版本>（实际 {ua!r}）")
expect_update_error(lambda: su._http_get("http://github.com/x", 1), "network", "_http_get：http 未放行 → 拒绝")
with mock.patch("urllib.request.urlopen", fake_urlopen({"*": lambda: FakeResp(b"loop")})):
    check(su._http_get("http://127.0.0.1:9/x", 1, allow_loopback_http=True)[2] == b"loop",
          "_http_get：放行后回环 http 可用")
    check(su._http_get("http://localhost:9/x", 1, allow_loopback_http=True)[2] == b"loop",
          "_http_get：放行后 localhost 可用")
    expect_update_error(lambda: su._http_get("http://example.com/x", 1, allow_loopback_http=True),
                        "network", "_http_get：放行只限回环主机，外网 http 仍拒绝")

# ---------------- 2b) fetch_manifest：内容非法也换前缀，全失败按原因分类 ----------------
FP0, FP1, FP2 = su.MIRROR_PREFIXES
VALID_MJSON = json.dumps(manifest(version="1.4.9", size_zip=10)).encode("utf-8")   # 测试密钥签名
su._last_good_prefix = ""
with mock.patch("urllib.request.urlopen",
                fake_urlopen({FP0 + su.MANIFEST_URL: FakeResp(b"<html>mirror 404 page</html>", ctype="text/html; charset=utf-8"),
                              FP1 + su.MANIFEST_URL: FakeResp(VALID_MJSON, ctype="application/json")})):
    m, worked = su.fetch_manifest(log=lambda s: None)
check(m["version"] == "1.4.9" and worked == FP1,
      "fetch_manifest：首个前缀 200+网页 → 换前缀成功，生效前缀是第二个")
check(su._last_good_prefix == FP1, "fetch_manifest：成功后记录上次成功前缀")

bad_all = {p + su.MANIFEST_URL: (lambda: FakeResp(b"<html>err</html>", ctype="text/html")) for p in (FP0, FP1, FP2)}
bad_all[su.MANIFEST_URL] = lambda: FakeResp(b"<html>err</html>", ctype="text/html")
try:
    with mock.patch("urllib.request.urlopen", fake_urlopen(bad_all)):
        su.fetch_manifest(log=lambda s: None)
    check(False, "fetch_manifest：全部前缀内容非法应抛错")
except su.UpdateError as e:
    check(e.code == "manifest" and "gh-proxy.com" in e.message and "https://github.com" in e.message,
          f"fetch_manifest：全部内容非法 → manifest 并逐条列地址（实际 {e.code}）")

net_all = {u: urllib.error.URLError("conn refused") for u in
           [p + su.MANIFEST_URL for p in (FP0, FP1, FP2)] + [su.MANIFEST_URL]}
try:
    with mock.patch("urllib.request.urlopen", fake_urlopen(net_all)):
        su.fetch_manifest(log=lambda s: None)
    check(False, "fetch_manifest：全部前缀网络失败应抛错")
except su.UpdateError as e:
    check(e.code == "network", f"fetch_manifest：全部网络失败 → network（实际 {e.code}）")
su._last_good_prefix = ""  # 还原，避免影响后续用例的前缀顺序

# ---------------- 2a) NB-2：清单大小上限 64 KB（超过即判 manifest「清单异常大」） ----------------
loop_base = "http://127.0.0.1:8765/latest.json"
big_body = b'{"version":"1.4.9", ' + b' ' * (su.MAX_MANIFEST_BYTES + 100) + b'}'
with mock.patch("urllib.request.urlopen", fake_urlopen({loop_base: lambda: FakeResp(big_body, ctype="application/json")})):
    expect_update_error(lambda: su.fetch_manifest(manifest_url=loop_base, log=lambda s: None),
                        "manifest", "fetch_manifest：清单超过 64 KB → manifest「清单异常大」", contains="清单异常大")

# ---------------- 2b2) NB-2：整轮清单获取 30 秒总时限，超时不再请求剩余前缀 ----------------
budget_calls = []
budget_resp = {p + su.MANIFEST_URL: urllib.error.URLError("slow") for p in (FP0, FP1, FP2)}
budget_resp[su.MANIFEST_URL] = urllib.error.URLError("slow")
mono = iter([0.0, 0.0, 999.0])   # start=0.0；第 1 个前缀检查后 0-0 不超时；第 2 次检查 999-0 > 30 → 停止
try:
    with mock.patch("urllib.request.urlopen", fake_urlopen(budget_resp, budget_calls)), \
         mock.patch.object(su, "_monotonic", lambda: next(mono)):
        su.fetch_manifest(log=lambda s: None)
    check(False, "fetch_manifest：总时限到后应抛错")
except su.UpdateError as e:
    check("总时限已到" in e.message, f"fetch_manifest：总时限 → 错误消息说明「总时限已到」（实际 {e.message}）")
check(len(budget_calls) == 1, f"fetch_manifest：总时限到 → 不再请求剩余前缀（实际请求 {len(budget_calls)} 次）")

# ---------------- 2b3) NB-3：最终跳转地址校验（geturl 复查，被降级/跳走 → 拒绝且不读内容） ----------------
class RedirectResp(FakeResp):
    """提供 geturl() 的打桩响应：模拟 urllib 跟随重定向后的最终地址"""
    def __init__(self, body, final_url, **kw):
        super().__init__(body, **kw)
        self._final = final_url
    def geturl(self):
        return self._final

# 最终地址被降级到 http（非回环）→ 拒绝
with mock.patch("urllib.request.urlopen",
                fake_urlopen({loop_base: lambda: RedirectResp(VALID_MJSON, "http://github.com/" + su.REPO + "/evil.zip")})):
    expect_update_error(lambda: su.fetch_manifest(manifest_url=loop_base, log=lambda s: None),
                        "manifest", "_check_final_url：http 降级 → 拒绝", contains="最终地址未通过校验")
# 最终地址跳到白名单外主机 → 拒绝
with mock.patch("urllib.request.urlopen",
                fake_urlopen({loop_base: lambda: RedirectResp(VALID_MJSON, "https://evil.example.com/x.zip")})):
    expect_update_error(lambda: su.fetch_manifest(manifest_url=loop_base, log=lambda s: None),
                        "manifest", "_check_final_url：白名单外主机 → 拒绝", contains="evil.example.com")
# 最终地址合法（github.com https）→ 正常通过
github_final = su.MANIFEST_URL
with mock.patch("urllib.request.urlopen",
                fake_urlopen({loop_base: lambda: RedirectResp(VALID_MJSON, github_final)})):
    m, worked = su.fetch_manifest(manifest_url=loop_base, log=lambda s: None)
check(m["version"] == "1.4.9", "_check_final_url：最终地址 github.com https → 放行")

# ---------------- 2b3b) v1.5.1：GitHub 把 Release 资产 302 到资产主机，直连取清单曾被白名单拦下 ----------------
ASSET_FINAL = "https://release-assets.githubusercontent.com/github-production-release-asset/123/abc?x=1"
asset_url = f"https://github.com/{su.REPO}/releases/download/v9/AttachLink-9.zip"
check(su._final_url_allowed(ASSET_FINAL, asset_url, False),
      "_final_url_allowed：本仓库 Release 资产地址 → GitHub 资产主机 放行")
check(su._final_url_allowed(ASSET_FINAL, su.MANIFEST_URL, False),
      "_final_url_allowed：清单地址（releases/latest/download）→ GitHub 资产主机 放行")
check(su._final_url_allowed(ASSET_FINAL, su.MIRROR_PREFIXES[0] + asset_url, False),
      "_final_url_allowed：内置加速镜像 → GitHub 资产主机 放行")
check(su._final_url_allowed("https://objects.githubusercontent.com/github-production-release-asset/1/2", asset_url, False),
      "_final_url_allowed：旧的资产主机同样放行")
check(not su._final_url_allowed(ASSET_FINAL, "https://github.com/other/repo/releases/download/v9/a.zip", False),
      "_final_url_allowed：别的仓库的资产地址 → 拒绝")
check(not su._final_url_allowed(ASSET_FINAL, f"https://github.com/{su.REPO}/raw/main/x.zip", False),
      "_final_url_allowed：本仓库但不是 Release 资产路径 → 拒绝")
check(not su._final_url_allowed(ASSET_FINAL, "https://evil.example.com/" + asset_url, False),
      "_final_url_allowed：任意第三方来源跳到资产主机 → 拒绝")
check(not su._final_url_allowed("http://release-assets.githubusercontent.com/x", asset_url, False),
      "_final_url_allowed：资产主机被降级到 http → 拒绝")
check(not su._final_url_allowed("https://release-assets.githubusercontent.com.evil.example/x", asset_url, False),
      "_final_url_allowed：仿冒资产主机（后缀拼接）→ 拒绝")
check(not su._final_url_allowed(ASSET_FINAL, loop_base, True),
      "_final_url_allowed：回环测试清单跳到资产主机 → 拒绝")
# 走完整取清单链路：GitHub 直连地址被 302 到资产主机 → 能取到内容
with mock.patch("urllib.request.urlopen",
                fake_urlopen({su.MANIFEST_URL: lambda: RedirectResp(VALID_MJSON, ASSET_FINAL)})):
    try:
        _status, _ctype, _body = su._http_get(su.MANIFEST_URL, 5, allow_loopback_http=False, max_bytes=su.MAX_MANIFEST_BYTES)
        check(_status == 200 and su.verify_manifest_signature(su.json.loads(_body.decode("utf-8"))),
              "_http_get：直连清单被 302 到 GitHub 资产主机 → 取到且验签通过")
    except su.UpdateError as e:
        check(False, f"_http_get：直连清单被 302 到 GitHub 资产主机 → 取到（实际报错：{e.message[:60]}）")
# 只看「请求主机是不是内置镜像」不够：镜像可以代理任意地址，那不应获得资产主机的放行
check(not su._final_url_allowed(ASSET_FINAL, su.MIRROR_PREFIXES[0] + "https://evil.example/x", False),
      "_final_url_allowed：内置镜像代理别的地址 → 不放行资产主机")
check(not su._final_url_allowed(ASSET_FINAL, su.MIRROR_PREFIXES[0] + "https://github.com/other/repo/releases/download/v9/a.zip", False),
      "_final_url_allowed：内置镜像代理别的仓库的资产 → 不放行资产主机")
check(not su._final_url_allowed(ASSET_FINAL, su.MIRROR_PREFIXES[0] + asset_url.replace("https://", "http://"), False),
      "_final_url_allowed：内置镜像代理 http 形态的资产地址 → 不放行资产主机")
for _h in sorted(su.GITHUB_ASSET_REDIRECT_HOSTS):
    check(su._final_url_allowed(f"https://{_h}/github-production-release-asset/1/2", asset_url, False),
          f"_final_url_allowed：资产主机 {_h} 放行")

# ---------------- 2c) 回环清单只直连；User-Agent 仅 ASCII ----------------
loop_base = "http://127.0.0.1:8765/latest.json"
loop_calls = []
with mock.patch("urllib.request.urlopen",
                fake_urlopen({loop_base: FakeResp(VALID_MJSON, ctype="application/json")}, calls=loop_calls)):
    m, worked = su.fetch_manifest(manifest_url=loop_base, log=lambda s: None)
check(m["version"] == "1.4.9" and worked == "" and loop_calls == [loop_base],
      f"fetch_manifest：回环清单地址只直连、不拼加速前缀（实际请求 {loop_calls}）")
with mock.patch.object(su, "_current_version", lambda: "未知版本"):
    check(su._user_agent() == "AttachLinkSetup/unknown", "_user_agent：版本号非法时用纯 ASCII 的 unknown")
with mock.patch.object(su, "_current_version", lambda: "1.4.5"):
    check(su._user_agent() == "AttachLinkSetup/1.4.5", "_user_agent：版本号合法时带版本号")

# ---------------- 2d) 清单签名：正文格式、验签全分支、fetch_manifest 回退、--verify-manifest 入口 ----------------
# 正文逐字节格式：字段顺序 / 行序 / 行尾带 "\n" / published 不参与
EXPECT_TEXT = ("AttachLink manifest v1\n"
               "version=1.4.5\n"
               "url=" + GOOD_URL + "\n"
               "size_zip=123\n"
               "sha256_zip=" + SHA + "\n"
               "sha256_exe=" + SHA + "\n"
               "notes_url=https://github.com/jasonisbrave/attachlink/releases/tag/v1.4.5\n")
check(su.manifest_signing_text(manifest()) == EXPECT_TEXT,
      "manifest_signing_text：字段顺序 / 行序 / 行尾换行逐字节一致（published 不参与签名）")
_nonotes = manifest(notes_url=None, size_zip=None)
check("size_zip=" not in su.manifest_signing_text(_nonotes)
      and su.manifest_signing_text(_nonotes).endswith("\nnotes_url=\n"),
      "manifest_signing_text：size_zip 缺省整行省略、notes_url 缺省为空值行")

# 验签：测试私钥签出的签名必须通过自己的验签（即 DigestInfo/填充字节与发布侧互操作）
check(su.verify_manifest_signature(manifest()), "verify_manifest_signature：测试密钥签出的清单通过")
_k = (su.RELEASE_KEY_N if isinstance(su.RELEASE_KEY_N, int) else int(su.RELEASE_KEY_N, 16)).bit_length()
_k = (_k + 7) // 8
for _f, _v in [("version", "1.4.6"), ("url", GOOD_URL + "x"), ("size_zip", 124),
               ("sha256_zip", "b" * 64), ("sha256_exe", "c" * 64),
               ("notes_url", "https://github.com/jasonisbrave/attachlink/releases/tag/v9.9.9")]:
    check(not su.verify_manifest_signature(tamper_signed(manifest(), **{_f: _v})),
          f"verify_manifest_signature：篡改 {_f} 后签名失效 → False")
check(not su.verify_manifest_signature(tamper_signed(manifest(), sig_alg="RS256-SHA256-PKCS1v15:v2")),
      "verify_manifest_signature：sig_alg 不匹配 → False")
_no_sig = manifest(); _no_sig.pop("signature")
check(not su.verify_manifest_signature(_no_sig), "verify_manifest_signature：缺 signature → False")
check(not su.verify_manifest_signature(tamper_signed(manifest(), signature="!!!not-base64!!!")),
      "verify_manifest_signature：signature 非合法 base64 → False")
check(not su.verify_manifest_signature(tamper_signed(manifest(), signature=base64.b64encode(b"\x00" * (_k - 1)).decode())),
      "verify_manifest_signature：签名长度 ≠ 模数字节数 → False")
check(not su.verify_manifest_signature(tamper_signed(manifest(), signature=base64.b64encode(b"\xff" * _k).decode())),
      "verify_manifest_signature：签名值 ≥ 模数 → False")
check(not su.verify_manifest_signature(tamper_signed(manifest(), signature=sign_manifest_wrong_key(manifest()))),
      "verify_manifest_signature：另一对密钥签的名 → False")
check(not su.verify_manifest_signature("not a dict") and not su.verify_manifest_signature(None),
      "verify_manifest_signature：非 dict 入参 → False，不抛异常")

# ---------------- 2g) 过渡期信任旧发布密钥（2.0 第八轮，2026-12-08）：旧钥签的清单只允许得出「没有新版本」 ----------------
# 背景：2026-11-26 换过发布密钥（旧私钥文件丢失后重建，不是泄露；提交 1082d4d），线上 v1.5.1 的 latest.json 仍是旧钥签的。
# 过渡措施：除现行公钥外再接受旧公钥，但旧钥签的清单只有在「没有新版本」时才被采用——当前版本号读不出、
# 或清单声称有更新的版本，一律按验签失败处理（绝不下载安装）。过渡期结束把 TRUST_LEGACY_RELEASE_KEY 改成 False。
_TEST_N3, _TEST_E3, _TEST_D3 = _make_keypair()   # 第三对测试密钥：既不是现行钥也不是旧钥（「未知密钥」用例）

def signed_with(n, d, m) -> dict:
    """用指定的测试私钥给清单签名（sig_alg + signature），返回新字典"""
    m = dict(m)
    m["sig_alg"] = su.SIG_ALG
    m["signature"] = base64.b64encode(pkcs1v15_sign(su.manifest_signing_text(m).encode("utf-8"), n, d)).decode("ascii")
    return m

def _body_of(m) -> bytes:
    return json.dumps(m).encode("utf-8")

_new_signed = signed_with(_TEST_N, _TEST_D, manifest(version="1.6.0"))          # 现行钥（测试对 1）
_old_signed = signed_with(_TEST_N2, _TEST_D2, manifest(version="1.5.1"))        # 旧钥（测试对 2）
_unknown_signed = signed_with(_TEST_N3, _TEST_D3, manifest(version="1.6.0"))    # 未知钥（测试对 3）

with mock.patch.object(su, "LEGACY_RELEASE_KEY_N", format(_TEST_N2, "x")), \
     mock.patch.object(su, "LEGACY_RELEASE_KEY_E", _TEST_E2):
    check(su.TRUST_LEGACY_RELEASE_KEY is True, "旧钥过渡信任：开关缺省打开（TRUST_LEGACY_RELEASE_KEY = True）")
    check(su.manifest_signature_key(_new_signed) == "current", "manifest_signature_key：现行钥签 → current")
    check(su.manifest_signature_key(_old_signed) == "legacy", "manifest_signature_key：旧钥签 → legacy")
    check(su.manifest_signature_key(_unknown_signed) is None, "manifest_signature_key：别的密钥签 → None")
    check(su.verify_manifest_signature(_old_signed) is False and su.verify_manifest_signature(_new_signed) is True,
          "verify_manifest_signature：仍只认现行公钥（含义不变）")
    man, reason = su._parse_manifest_body(_body_of(_old_signed), False, current_version="1.7.1")
    check(man is not None and man["version"] == "1.5.1" and reason is None,
          "旧钥签 + 清单版本不比当前新 → 采用（安装器据此显示「已是最新版本」）")
    man, reason = su._parse_manifest_body(_body_of(_old_signed), False, current_version="1.5.1")
    check(man is not None and reason is None, "旧钥签 + 版本相同 → 采用（没有新版本）")
    man, reason = su._parse_manifest_body(_body_of(_old_signed), False, current_version="1.4.4")
    check(man is None and reason is not None and "旧发布密钥" in reason and "v1.5.1" in reason,
          "旧钥签 + 清单声称有新版本 → 按验签失败处理，不采用")
    man, reason = su._parse_manifest_body(_body_of(_old_signed), False, current_version="未知版本")
    check(man is None and reason is not None and "旧发布密钥" in reason,
          "旧钥签 + 当前版本号读不出 → 按验签失败处理（宁可报失败也不冒险）")
    man, reason = su._parse_manifest_body(_body_of(_old_signed), False)
    check(man is None and reason is not None, "旧钥签 + 没给当前版本 → 按验签失败处理")
    man, reason = su._parse_manifest_body(_body_of(_new_signed), False, current_version="1.4.4")
    check(man is not None and man["version"] == "1.6.0" and reason is None, "现行钥签 + 有新版本 → 行为不变（采用）")
    man, reason = su._parse_manifest_body(_body_of(_new_signed), False, current_version="未知版本")
    check(man is not None and reason is None, "现行钥签 + 当前版本号读不出 → 清单本身仍采用（行为不变）")
    man, reason = su._parse_manifest_body(_body_of(_unknown_signed), False, current_version="1.7.1")
    check(man is None and "清单签名校验失败" in reason, "未知密钥签 → 仍是原来的「清单签名校验失败」")
    with mock.patch.object(su, "TRUST_LEGACY_RELEASE_KEY", False):
        check(su.manifest_signature_key(_old_signed) is None, "关掉过渡开关 → 旧钥签的清单不再被识别")
        man, reason = su._parse_manifest_body(_body_of(_old_signed), False, current_version="1.7.1")
        check(man is None and reason is not None and "旧发布密钥" not in reason,
              "关掉过渡开关 → 旧钥签的清单走原来的验签失败")

# 真实样本：线上 v1.5.1 的 latest.json（2026-12-07 23:23 取自 GitHub 发布资产，旧钥签的）。用模块里的真实公钥核对——
# 它必须被识别为 legacy、不被现行公钥接受；当前 1.7.1 时得出「没有新版本」，当前 1.4.0 时按验签失败处理。
REAL_V151_MANIFEST = {
    "version": "1.5.1",
    "published": "2026-11-25",
    "url": "https://github.com/jasonisbrave/attachlink/releases/download/v1.5.1/AttachLink-1.5.1.zip",
    "size_zip": 11890574,
    "sha256_zip": "3d85f58b89754e2e13094177887f430d8620d35c83e095182450a0920d7e3a84",
    "sha256_exe": "ba1f3c473b78e367469f89a16072ad7d51fef054b0788f89f8402039d8e1dbfb",
    "notes_url": "https://github.com/jasonisbrave/attachlink/releases/tag/v1.5.1",
    "sig_alg": "RS256-SHA256-PKCS1v15:v1",
    "signature": ("kr89qVhj7jaq/wxtABYY+hqef1OQXzXnR3S1nvNr8HVurY6BkWfuuW5LsP0fbg25zjzAn5Ce1HrhZ4QNugpnWWZ5nEy2gtI"
                  "yeRWRC7KQhAzKre/4yjBA/pnGipWK0ri7Fb58kt5jePIl9bKarM6kq0PXny+acko98xHgR9e4bt5tA4rBqnMDsxJZPn"
                  "5DBMF2wL9qu7EZtDdQMncAxt4i3iolbLPP68Y+Gio3jzzxjgZ3mYEGcRN28lafVQwPlWQMNXKLcshzorQ2dCjsTAdj0Fqmf"
                  "wqvLhpA5zF0AIYTUJ+NxR8YYDMg/ojzX7XIjU4UQabXQmkfyKzi/O5OOclQEQ=="),
}
check(su.manifest_signature_key(REAL_V151_MANIFEST) == "legacy",
      "真实样本 v1.5.1 latest.json：旧发布公钥验签通过 → legacy（模块里的旧公钥常量没抄错）")
check(su.verify_manifest_signature(REAL_V151_MANIFEST) is False,
      "真实样本 v1.5.1 latest.json：现行发布公钥不接受（换钥属实）")
man, reason = su._parse_manifest_body(_body_of(REAL_V151_MANIFEST), False, current_version="1.7.1")
check(man is not None and man["version"] == "1.5.1" and reason is None,
      "真实样本：当前 v1.7.1 → 得出「已是最新版本 v1.7.1」，不再是「清单签名校验失败」")
man, reason = su._parse_manifest_body(_body_of(REAL_V151_MANIFEST), False, current_version="1.4.0")
check(man is None and reason is not None and "旧发布密钥" in reason,
      "真实样本：当前 v1.4.0（清单声称更新）→ 按验签失败处理")
with mock.patch.object(su, "TRUST_LEGACY_RELEASE_KEY", False):
    man, reason = su._parse_manifest_body(_body_of(REAL_V151_MANIFEST), False, current_version="1.7.1")
    check(man is None and "旧发布密钥" not in reason, "真实样本：关掉过渡开关 → 恢复「清单签名校验失败」")

# fetch_manifest：字段合法但签名错误 → 弃用该地址并换下一个前缀（本地回环模式同样验签，无旁路）
_SIG_BAD_MJSON = json.dumps(tamper_signed(manifest(version="1.4.9", size_zip=10),
                                          signature=base64.b64encode(b"\x01" * _k).decode())).encode("utf-8")
su._last_good_prefix = ""
with mock.patch("urllib.request.urlopen",
                fake_urlopen({FP0 + su.MANIFEST_URL: lambda: FakeResp(_SIG_BAD_MJSON, ctype="application/json"),
                              FP1 + su.MANIFEST_URL: lambda: FakeResp(VALID_MJSON, ctype="application/json")})):
    m, worked = su.fetch_manifest(log=lambda s: None)
check(m["version"] == "1.4.9" and worked == FP1,
      "fetch_manifest：签名错误 → 弃用该地址并换下一个前缀（字段合法 ≠ 可信）")
# 全部前缀签名错误 → manifest，消息点名「签名校验」
all_badsig = {p + su.MANIFEST_URL: (lambda: FakeResp(_SIG_BAD_MJSON, ctype="application/json")) for p in (FP0, FP1, FP2)}
all_badsig[su.MANIFEST_URL] = lambda: FakeResp(_SIG_BAD_MJSON, ctype="application/json")
su._last_good_prefix = ""
try:
    with mock.patch("urllib.request.urlopen", fake_urlopen(all_badsig)):
        su.fetch_manifest(log=lambda s: None)
    check(False, "fetch_manifest：全部前缀签名错误应抛错")
except su.UpdateError as e:
    check(e.code == "manifest" and "签名校验" in e.message,
          f"fetch_manifest：全部签名错误 → manifest 且消息点名签名（实际 {e.code}）")
su._last_good_prefix = ""   # 还原，避免影响后续用例的前缀顺序

# --verify-manifest 入口：合法 → 0 + OK；篡改 → 1；文件不存在 → 1（子进程打桩测试公钥，不读真实私钥）
with tempfile.TemporaryDirectory() as _d:
    _good = os.path.join(_d, "latest.json")
    with open(_good, "w", encoding="utf-8") as f:
        json.dump(manifest(), f)
    _wrapper = ("import sys, importlib.util;"
                "spec = importlib.util.spec_from_file_location('setup_update', %r);"
                "su = importlib.util.module_from_spec(spec); spec.loader.exec_module(su);"
                "su.RELEASE_KEY_N = %r; su.RELEASE_KEY_E = %d;"
                "sys.exit(su._verify_manifest_cli(sys.argv[1]))"
                ) % (os.path.join(_HERE, "setup_update.py"), format(_TEST_N, "x"), _TEST_E)
    r = subprocess.run([sys.executable, "-c", _wrapper, _good], capture_output=True, text=True, encoding="utf-8", errors="replace")
    check(r.returncode == 0 and "OK" in r.stdout,
          f"--verify-manifest：合法清单 → 退出码 0 且打印 OK（实际 {r.returncode}：{r.stdout.strip()}）")
    _bad = os.path.join(_d, "bad.json")
    with open(_bad, "w", encoding="utf-8") as f:
        json.dump(tamper_signed(manifest(), sha256_zip="b" * 64), f)
    r = subprocess.run([sys.executable, "-c", _wrapper, _bad], capture_output=True, text=True, encoding="utf-8", errors="replace")
    check(r.returncode == 1 and "签名" in r.stdout,
          f"--verify-manifest：篡改清单 → 退出码 1（实际 {r.returncode}：{r.stdout.strip()}）")
    r = subprocess.run([sys.executable, "-c", _wrapper, os.path.join(_d, "ghost.json")],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    check(r.returncode == 1, f"--verify-manifest：文件不存在 → 退出码 1（实际 {r.returncode}）")

# ---------------- 2e) B3：响应头成功后中途断流（超时 / 连接重置 / IncompleteRead）→ 换下一个来源 ----------------
class CutResp(FakeResp):
    """前 cut_after 次 read 正常，之后再 read 就抛异常——模拟「200 响应头 + 首块数据后断流」"""
    def __init__(self, body, exc, cut_after=1, **kw):
        super().__init__(body, **kw)
        self._exc = exc
        self._reads = 0
        self._cut_after = cut_after
    def read(self, n=-1):
        self._reads += 1
        if self._reads > self._cut_after:
            raise self._exc
        return super().read(n)

OLD_MJSON = json.dumps(manifest(version="1.4.4", size_zip=10)).encode("utf-8")   # 测试密钥签名
NEW_MJSON = json.dumps(manifest(version="1.4.9", size_zip=10)).encode("utf-8")
# 清单：第一个镜像 200 后 TimeoutError 断流 → 第二个来源被请求并成功
su._last_good_prefix = ""
cut_calls = []
with mock.patch("urllib.request.urlopen",
                fake_urlopen({FP0 + su.MANIFEST_URL: lambda: CutResp(OLD_MJSON, TimeoutError("模拟中途断流"), ctype="application/json"),
                              FP1 + su.MANIFEST_URL: lambda: FakeResp(VALID_MJSON, ctype="application/json")},
                             cut_calls)):
    m, worked = su.fetch_manifest(log=lambda s: None)
check(m["version"] == "1.4.9" and worked == FP1 and len(cut_calls) == 2,
      f"fetch_manifest：镜像 200 后中途断流 → 换下一个来源成功（实际请求 {len(cut_calls)} 次）")
su._last_good_prefix = ""
# 清单：IncompleteRead 断流 → 同样换下一个来源
su._last_good_prefix = ""
cut_calls_ir = []
with mock.patch("urllib.request.urlopen",
                fake_urlopen({FP0 + su.MANIFEST_URL: lambda: CutResp(OLD_MJSON, http.client.IncompleteRead(b"partial"), ctype="application/json"),
                              FP1 + su.MANIFEST_URL: lambda: FakeResp(VALID_MJSON, ctype="application/json")},
                             cut_calls_ir)):
    m, worked = su.fetch_manifest(log=lambda s: None)
check(m["version"] == "1.4.9" and worked == FP1 and len(cut_calls_ir) == 2,
      f"fetch_manifest：IncompleteRead 断流 → 换下一个来源成功（实际请求 {len(cut_calls_ir)} 次）")
su._last_good_prefix = ""

# ---------------- 2f) B4：加速镜像说「没有新版本」→ 用 GitHub 直连复核一次 ----------------
# 镜像缓存旧清单（1.4.4 < 当前 1.4.5？不——「不高于当前」即说没有新版）+ 直连有新版本 → 取直连
su._last_good_prefix = ""
b4_calls = []
with mock.patch("urllib.request.urlopen",
                fake_urlopen({FP0 + su.MANIFEST_URL: lambda: FakeResp(OLD_MJSON, ctype="application/json"),
                              su.MANIFEST_URL: lambda: FakeResp(NEW_MJSON, ctype="application/json")}, b4_calls)):
    m, worked = su.fetch_manifest(current_version="1.4.5", log=lambda s: None)
check(m["version"] == "1.4.9" and worked == "",
      "fetch_manifest：镜像清单版本不高于当前 → 直连复核，以直连（有新版本）为准")
check(b4_calls == [FP0 + su.MANIFEST_URL, su.MANIFEST_URL],
      f"fetch_manifest：复核恰好多请求一次直连（实际 {b4_calls}）")
# 镜像旧 + 直连不通（国内常见）→ 沿用镜像结果，日志注明可能有缓存延迟
su._last_good_prefix = ""
b4b_calls = []
b4b_logs = []
with mock.patch("urllib.request.urlopen",
                fake_urlopen({FP0 + su.MANIFEST_URL: lambda: FakeResp(OLD_MJSON, ctype="application/json"),
                              su.MANIFEST_URL: urllib.error.URLError("direct down")}, b4b_calls)):
    m, worked = su.fetch_manifest(current_version="1.4.5", log=b4b_logs.append)
check(m["version"] == "1.4.4" and worked == FP0 and len(b4b_calls) == 2,
      "fetch_manifest：镜像无新版且直连不通 → 沿用镜像清单并保留镜像前缀")
check(any("缓存" in s for s in b4b_logs), "fetch_manifest：沿用镜像时日志写明可能有缓存延迟")
# 镜像有新版 → 立即返回，不复核直连
su._last_good_prefix = ""
b4c_calls = []
with mock.patch("urllib.request.urlopen",
                fake_urlopen({FP0 + su.MANIFEST_URL: lambda: FakeResp(NEW_MJSON, ctype="application/json")}, b4c_calls)):
    m, worked = su.fetch_manifest(current_version="1.4.5", log=lambda s: None)
check(m["version"] == "1.4.9" and worked == FP0 and len(b4c_calls) == 1,
      "fetch_manifest：镜像有新版 → 立即返回，不请求直连")
# current_version 未传 → 不复核（兼容旧调用方）
su._last_good_prefix = ""
b4d_calls = []
with mock.patch("urllib.request.urlopen",
                fake_urlopen({FP0 + su.MANIFEST_URL: lambda: FakeResp(OLD_MJSON, ctype="application/json")}, b4d_calls)):
    m, worked = su.fetch_manifest(log=lambda s: None)
check(m["version"] == "1.4.4" and worked == FP0 and len(b4d_calls) == 1,
      "fetch_manifest：未传 current_version → 不复核直连")
# 总时限已到 → 不复核
su._last_good_prefix = ""
b4e_calls = []
mono4 = iter([0.0, 0.0, 999.0])   # start=0；循环检查=0；复核剩余预算=999 → 不再请求直连
with mock.patch("urllib.request.urlopen",
                fake_urlopen({FP0 + su.MANIFEST_URL: lambda: FakeResp(OLD_MJSON, ctype="application/json")}, b4e_calls)), \
     mock.patch.object(su, "_monotonic", lambda: next(mono4)):
    m, worked = su.fetch_manifest(current_version="1.4.5", log=lambda s: None)
check(m["version"] == "1.4.4" and worked == FP0 and len(b4e_calls) == 1,
      "fetch_manifest：总时限已到 → 不再用直连复核")
# ---- v1.5.1 补强：直连复核的边界（一级 oracle 复核建议）----
# 组合用例：镜像旧清单 → 直连复核，直连被 302 到 GitHub 资产主机 → 取直连结果，并清空「上次成功的镜像」记录
# （注意：清空后后续下载仍是镜像优先、直连兜底，并不是直连优先）
su._last_good_prefix = ""
b4f_calls = []
with mock.patch("urllib.request.urlopen",
                fake_urlopen({FP0 + su.MANIFEST_URL: lambda: FakeResp(OLD_MJSON, ctype="application/json"),
                              su.MANIFEST_URL: lambda: RedirectResp(NEW_MJSON, ASSET_FINAL)}, b4f_calls)):
    m, worked = su.fetch_manifest(current_version="1.4.5", log=lambda s: None)
check(m["version"] == "1.4.9" and worked == "" and su._last_good_prefix == "" and len(b4f_calls) == 2,
      "fetch_manifest：直连复核被 302 到 GitHub 资产主机 → 取直连结果并清空镜像优先记录")
# 直连那份反而更旧（两份都验签有效）→ 保留镜像结果，不让「最新版本」被旧清单拉低
MID_MJSON = json.dumps(manifest(version="1.4.5", size_zip=10)).encode("utf-8")
su._last_good_prefix = ""
b4g_logs = []
with mock.patch("urllib.request.urlopen",
                fake_urlopen({FP0 + su.MANIFEST_URL: lambda: FakeResp(MID_MJSON, ctype="application/json"),
                              su.MANIFEST_URL: lambda: FakeResp(OLD_MJSON, ctype="application/json")})):
    m, worked = su.fetch_manifest(current_version="1.4.5", log=b4g_logs.append)
check(m["version"] == "1.4.5" and worked == FP0 and su._last_good_prefix == FP0,
      "fetch_manifest：直连清单比镜像旧 → 保留镜像结果并记录镜像前缀")
check(any("低于加速镜像" in s for s in b4g_logs), "fetch_manifest：直连更旧时日志如实说明")
# 复核失败沿用镜像时，也要记录这个成功的镜像前缀（下次优先，不必重试已失败的前缀）
su._last_good_prefix = ""
with mock.patch("urllib.request.urlopen",
                fake_urlopen({FP0 + su.MANIFEST_URL: lambda: FakeResp(OLD_MJSON, ctype="application/json"),
                              su.MANIFEST_URL: urllib.error.URLError("direct down")})):
    m, worked = su.fetch_manifest(current_version="1.4.5", log=lambda s: None)
check(worked == FP0 and su._last_good_prefix == FP0, "fetch_manifest：复核失败沿用镜像 → 记录镜像前缀")


def _fake_get_factory(seen):
    """替代 _http_get：镜像返回旧清单、直连返回新清单，并记录每次调用拿到的超时值"""
    def _fake_get(url, timeout, **kw):
        seen.append(timeout)
        if url == su.MANIFEST_URL:
            return 200, "application/json", NEW_MJSON
        return 200, "application/json", OLD_MJSON
    return _fake_get


# 复核超时受剩余总时限约束：预算充足取 5 秒；临近总时限取「剩余预算」与 1 秒下限的较大者（总时限是软预算）
seen_t = []
with mock.patch.object(su, "_http_get", _fake_get_factory(seen_t)):
    su.fetch_manifest(current_version="1.4.5", log=lambda s: None)
check(seen_t == [su.MANIFEST_TIMEOUT, 5.0], f"fetch_manifest：预算充足时复核超时为 5 秒（实际 {seen_t}）")
seen_t = []
mono_near = iter([0.0, 29.5, 29.5])   # start=0；循环检查=29.5；复核剩余预算=0.5 秒
with mock.patch.object(su, "_http_get", _fake_get_factory(seen_t)), \
     mock.patch.object(su, "_monotonic", lambda: next(mono_near)):
    m, worked = su.fetch_manifest(current_version="1.4.5", log=lambda s: None)
check(seen_t == [su.MANIFEST_TIMEOUT, 1.0] and m["version"] == "1.4.9",
      f"fetch_manifest：临近总时限 → 复核超时取 1 秒下限且仍完成复核（实际 {seen_t}）")
su._last_good_prefix = ""   # 还原，避免影响后续用例的前缀顺序

# ---------------- 4) download_package（哈希不符换前缀；全部不符删 .part 抛 verify） ----------------
ZIP_BODY = b"PK\x03\x04" + os.urandom(4096)
ZIP_SHA = hashlib.sha256(ZIP_BODY).hexdigest()
BAD_BODY = b"PK\x03\x04" + os.urandom(1024)  # 魔数对、哈希错
P0, P1, P2 = su.MIRROR_PREFIXES
GOOD_URL_145 = GOOD_URL

def dl_manifest(url=GOOD_URL_145, body_sha=ZIP_SHA, size=None):
    m = manifest(url=url, sha256_zip=body_sha)
    m["size_zip"] = len(ZIP_BODY) if size is None else size
    return m

calls = []
responses = {
    P0 + GOOD_URL_145: FakeResp(BAD_BODY, ctype="application/octet-stream"),
    P1 + GOOD_URL_145: FakeResp(ZIP_BODY, ctype="application/octet-stream"),
}
with tempfile.TemporaryDirectory() as d:
    with mock.patch("urllib.request.urlopen", fake_urlopen(responses, calls)):
        su._last_good_prefix = ""  # 清掉别的用例可能留下的记录
        out_path = su.download_package(dl_manifest(), d, log=lambda s: None)
    check(os.path.isfile(out_path) and out_path.endswith("AttachLink-1.4.5.zip"),
          "download_package：哈希不符换下一个前缀后成功")
    check(open(out_path, "rb").read() == ZIP_BODY, "download_package：落盘内容与校验一致")
    check(not any(f.endswith(".part") for f in os.listdir(d)), "download_package：成功后无 .part 残留")
    check(calls[0] == P0 + GOOD_URL_145 and P1 + GOOD_URL_145 in calls,
          "download_package：先试第一个镜像再回退第二个")
    check(su._last_good_prefix == P1, "download_package：记录上次成功的前缀")
    # 上次成功前缀优先
    calls2 = []
    with mock.patch("urllib.request.urlopen", fake_urlopen({P1 + GOOD_URL_145: FakeResp(ZIP_BODY, ctype="application/octet-stream")}, calls2)):
        su.download_package(dl_manifest(), d, log=lambda s: None)
    check(calls2[0] == P1 + GOOD_URL_145, "download_package：上次成功的前缀优先重试")

with tempfile.TemporaryDirectory() as d:
    su._last_good_prefix = ""
    all_bad = {p + GOOD_URL_145: FakeResp(BAD_BODY, ctype="application/octet-stream") for p in (P0, P1, P2)}
    all_bad[GOOD_URL_145] = FakeResp(b"<html>proxy error</html>", ctype="text/html")  # 直连返回网页
    try:
        with mock.patch("urllib.request.urlopen", fake_urlopen(all_bad)):
            su.download_package(dl_manifest(), d, log=lambda s: None)
        check(False, "download_package：全部前缀不符应抛 UpdateError")
    except su.UpdateError as e:
        check(e.code == "verify", f"download_package：全部不符 → verify（实际 {e.code}）")
    check(os.listdir(d) == [], "download_package：全部失败后 .part 已删除、目录干净")
    # 全部是网络类失败 → network
    net_fail = {u: urllib.error.URLError("conn refused") for u in
                [p + GOOD_URL_145 for p in (P0, P1, P2)] + [GOOD_URL_145]}
    try:
        with mock.patch("urllib.request.urlopen", fake_urlopen(net_fail)):
            su.download_package(dl_manifest(), d, log=lambda s: None)
        check(False, "download_package：全部网络失败应抛 UpdateError")
    except su.UpdateError as e:
        check(e.code == "network", f"download_package：全部网络失败 → network（实际 {e.code}）")
    # 超大 Content-Length 提前拒绝（其余前缀按网络失败兜底，最终仍归为 verify）
    huge_hdr = {"Content-Type": "application/octet-stream", "Content-Length": str(su.MAX_PACKAGE_BYTES + 1)}
    huge = {P0 + GOOD_URL_145: FakeResp(ZIP_BODY, ctype="application/octet-stream", headers=huge_hdr),
            "*": urllib.error.URLError("conn refused")}
    try:
        with mock.patch("urllib.request.urlopen", fake_urlopen(huge)):
            su.download_package(dl_manifest(), d, log=lambda s: None)
        check(False, "download_package：超大 Content-Length 应拒绝")
    except su.UpdateError as e:
        check(e.code == "verify", "download_package：超大 Content-Length → verify")
    # 大小与清单不符
    wrong_size = {P0 + GOOD_URL_145: FakeResp(ZIP_BODY, ctype="application/octet-stream"),
                  "*": urllib.error.URLError("conn refused")}
    try:
        with mock.patch("urllib.request.urlopen", fake_urlopen(wrong_size)):
            su.download_package(dl_manifest(size=len(ZIP_BODY) + 1), d, log=lambda s: None)
        check(False, "download_package：大小不符应拒绝")
    except su.UpdateError as e:
        check(e.code == "verify" and "大小" in e.message, "download_package：大小不符 → verify")
    # 回环下载地址（本地测试清单）：只直连、不拼镜像前缀
    loop_url = "http://127.0.0.1:8765/AttachLink-1.4.5.zip"
    loop_calls = []
    with mock.patch("urllib.request.urlopen", fake_urlopen({loop_url: FakeResp(ZIP_BODY, ctype="application/octet-stream")}, loop_calls)):
        got = su.download_package(dl_manifest(url=loop_url), d, log=lambda s: None)
    check(os.path.isfile(got) and loop_calls == [loop_url], "download_package：回环地址只直连、成功落盘")

# B3：安装包下载中途断流（首块后连接重置）→ 换下一个来源，且无 .part 残留
with tempfile.TemporaryDirectory() as d:
    cut_dl_calls = []
    with mock.patch("urllib.request.urlopen",
                    fake_urlopen({P0 + GOOD_URL_145: lambda: CutResp(ZIP_BODY, ConnectionResetError("模拟连接重置"), ctype="application/octet-stream"),
                                  P1 + GOOD_URL_145: lambda: FakeResp(ZIP_BODY, ctype="application/octet-stream")},
                                 cut_dl_calls)):
        su._last_good_prefix = ""
        out_path = su.download_package(dl_manifest(), d, log=lambda s: None)
    check(os.path.isfile(out_path) and len(cut_dl_calls) == 2,
          f"download_package：首地址中途断流 → 换下一个来源成功（实际 {len(cut_dl_calls)} 次请求）")
    check(not any(f.endswith(".part") for f in os.listdir(d)), "download_package：断流后无 .part 残留")
su._last_good_prefix = ""

# ---------------- 5) extract_installer ----------------
EXE_BODY = b"MZ" + os.urandom(2048)
EXE_SHA = hashlib.sha256(EXE_BODY).hexdigest()
def ex_manifest(sha=EXE_SHA):
    return manifest(sha256_exe=sha)

def make_zip(path, entries):
    with zipfile.ZipFile(path, "w") as z:
        for name, data in entries:
            z.writestr(name, data)

with tempfile.TemporaryDirectory() as d:
    zp = os.path.join(d, "pkg.zip")
    make_zip(zp, [("AttachLinkSetup.exe", EXE_BODY), ("README.md", b"readme")])
    dest = os.path.join(d, "out")
    exe_path = su.extract_installer(zp, ex_manifest(), dest)
    check(os.path.isfile(exe_path) and os.path.basename(exe_path) == "AttachLinkSetup.exe",
          "extract_installer：正常取出顶层唯一 exe（basename 落盘）")
    check(open(exe_path, "rb").read() == EXE_BODY, "extract_installer：内容一致")
def assert_nothing_written(dest, label):
    """目标目录不存在或为空都算「没有写出文件」"""
    check(not os.path.exists(dest) or os.listdir(dest) == [], label)

with tempfile.TemporaryDirectory() as d:
    zp = os.path.join(d, "pkg.zip")
    make_zip(zp, [("README.md", b"readme"), ("tools/AttachLinkSetup.exe", b"not top-level")])
    dest = os.path.join(d, "out")
    expect_update_error(lambda: su.extract_installer(zp, ex_manifest(), dest), "extract",
                        "extract_installer：顶层没有 exe → extract")
    assert_nothing_written(dest, "extract_installer：失败时目标目录没有写出文件")
with tempfile.TemporaryDirectory() as d:
    zp = os.path.join(d, "pkg.zip")
    make_zip(zp, [("AttachLinkSetup.exe", b"A"), ("AttachLinkSetup.exe", b"B")])  # 同名两条目
    dest = os.path.join(d, "out")
    expect_update_error(lambda: su.extract_installer(zp, ex_manifest(), dest), "extract",
                        "extract_installer：顶层多个 exe → extract")
    assert_nothing_written(dest, "extract_installer：多 exe 时目标目录干净")
with tempfile.TemporaryDirectory() as d:
    zp = os.path.join(d, "pkg.zip")
    make_zip(zp, [("sub/../../AttachLinkSetup.exe", b"evil")])  # 条目名含 ..
    dest = os.path.join(d, "out")
    parent_before = sorted(os.listdir(d))
    expect_update_error(lambda: su.extract_installer(zp, ex_manifest(), dest), "extract",
                        "extract_installer：条目名含 .. → extract")
    check(sorted(os.listdir(d)) == parent_before,
          "extract_installer：zip-slip 条目没有写出任何目录/文件")
with tempfile.TemporaryDirectory() as d:
    zp = os.path.join(d, "pkg.zip")
    make_zip(zp, [("C:/evil/AttachLinkSetup.exe", b"evil")])  # 绝对路径条目
    dest = os.path.join(d, "out")
    expect_update_error(lambda: su.extract_installer(zp, ex_manifest(), dest), "extract",
                        "extract_installer：绝对路径条目 → extract")
    assert_nothing_written(dest, "extract_installer：绝对路径条目没有写出目标目录")
with tempfile.TemporaryDirectory() as d:
    zp = os.path.join(d, "pkg.zip")
    make_zip(zp, [("AttachLinkSetup.exe", EXE_BODY)])
    dest = os.path.join(d, "out")
    os.makedirs(dest)
    expect_update_error(lambda: su.extract_installer(zp, ex_manifest(sha="b" * 64), dest), "verify",
                        "extract_installer：exe 哈希不符 → verify")
    assert_nothing_written(dest, "extract_installer：哈希不符时已删除落盘文件")

# ---------------- 6) build_handoff_args ----------------
check(su.build_handoff_args("C:\\new\\AttachLinkSetup.exe", "C:\\old\\AttachLinkSetup.exe", 4321)
      == ["C:\\new\\AttachLinkSetup.exe", "/install-all", "--updated-from",
          "C:\\old\\AttachLinkSetup.exe", "--wait-pid", "4321"],
      "build_handoff_args：默认动作 /install-all + 交接参数")
check(su.build_handoff_args("n", "o", 1, action="/install")
      == ["n", "/install", "--updated-from", "o", "--wait-pid", "1"],
      "build_handoff_args：可指定动作")

# ---------------- 7) replace_old_exe（临时目录 + 打桩 _running_exe；返回结构化字典） ----------------
#  council C3 修复：先暂存并 SHA-256 校验内容再动旧文件；回滚失败如实报告（不再谎称「已回滚」）；
#  旧文件不存在时按 status 区分 recreated（父目录可写）/ missing（不可写），同文件 → same。
NEW_BODY = b"NEW-INSTALLER-BYTES-0123456789"
NEW_SHA = hashlib.sha256(NEW_BODY).hexdigest()
with tempfile.TemporaryDirectory() as d:
    src = os.path.join(d, "new", "AttachLinkSetup.exe")
    os.makedirs(os.path.dirname(src))
    with open(src, "wb") as f:
        f.write(NEW_BODY)

    def leftovers(dirpath):
        return [n for n in os.listdir(dirpath) if ".new-" in n or ".bak-" in n]

    with mock.patch.object(su, "_running_exe", lambda: src):
        # 旧文件不存在 + 父目录不存在 → missing，说明保留原始原因
        r = su.replace_old_exe(os.path.join(d, "ghost", "AttachLinkSetup.exe"))
        check(not r["ok"] and r["status"] == "missing" and "目录不存在" in r["message"] and r["backup"] is None,
              "replace_old_exe：旧文件不存在且父目录不存在 → missing，说明含原始原因")
        # 与自身同一路径 → same
        r = su.replace_old_exe(src)
        check(r["ok"] and r["status"] == "same" and "同一文件" in r["message"]
              and open(src, "rb").read() == NEW_BODY, "replace_old_exe：与自身同路径 → same，不替换")
        # 旧文件不存在 + 父目录可写 → recreated，新文件哈希与本安装器一致
        re_dir = os.path.join(d, "recreated")
        os.makedirs(re_dir)
        re_old = os.path.join(re_dir, "AttachLinkSetup.exe")
        r = su.replace_old_exe(re_old)
        check(r["ok"] and r["status"] == "recreated" and r["backup"] is None,
              "replace_old_exe：旧文件不存在且父目录可写 → recreated")
        check(open(re_old, "rb").read() == NEW_BODY and hashlib.sha256(open(re_old, "rb").read()).hexdigest() == NEW_SHA,
              "replace_old_exe：recreated 后新文件内容与 SHA-256 与本安装器一致")
        check(leftovers(re_dir) == [], "replace_old_exe：recreated 后无临时文件残留")
        # 旧文件不存在 + 父目录不可写（复制被拒）→ missing
        un_dir = os.path.join(d, "unwritable")
        os.makedirs(un_dir)
        def deny_copy(a, b):
            raise OSError("[Errno 13] Permission denied（模拟目录不可写）")
        with mock.patch.object(su.shutil, "copyfile", deny_copy):
            r = su.replace_old_exe(os.path.join(un_dir, "AttachLinkSetup.exe"))
        check(not r["ok"] and r["status"] == "missing" and "不可写" in r["message"] and r["backup"] is None,
              "replace_old_exe：旧文件不存在且原位置不可写 → missing，说明含不可写原因")
        check(leftovers(un_dir) == [], "replace_old_exe：missing 路径无临时文件残留")
        # 正常覆盖 → replaced
        old = os.path.join(d, "old", "AttachLinkSetup.exe")
        os.makedirs(os.path.dirname(old))
        with open(old, "wb") as f:
            f.write(b"OLD-EXE")
        r = su.replace_old_exe(old)
        check(r["ok"] and r["status"] == "replaced" and open(old, "rb").read() == NEW_BODY,
              "replace_old_exe：正常覆盖 → replaced，内容变为本安装器")
        check(r["backup"] is None and leftovers(os.path.dirname(old)) == [],
              "replace_old_exe：成功后备份已删除、无临时文件残留")
        # 复制出「等长的错误内容」→ SHA-256 校验失败：旧文件未动、无临时残留
        with open(old, "wb") as f:
            f.write(b"OLD-EXE")
        def bad_copy(a, b):
            with open(b, "wb") as fh:
                fh.write(b"X" * len(NEW_BODY))   # 等长但内容错误（旧实现只比大小会误判成功）
        with mock.patch.object(su.shutil, "copyfile", bad_copy):
            r = su.replace_old_exe(old)
        check(not r["ok"] and r["status"] == "failed" and "未被动过" in r["message"] and r["backup"] is None,
              "replace_old_exe：复制出等长错误内容 → 失败且说明旧安装器未被动过")
        check(open(old, "rb").read() == b"OLD-EXE", "replace_old_exe：内容校验失败 → 旧文件字节不变")
        check(leftovers(os.path.dirname(old)) == [], "replace_old_exe：内容校验失败 → 无临时文件残留")
        # 复制抛异常 → 同样失败、旧文件未动
        with open(old, "wb") as f:
            f.write(b"OLD-EXE")
        def boom_copy(a, b):
            raise OSError("模拟复制失败")
        with mock.patch.object(su.shutil, "copyfile", boom_copy):
            r = su.replace_old_exe(old)
        check(not r["ok"] and r["status"] == "failed" and open(old, "rb").read() == b"OLD-EXE",
              "replace_old_exe：复制异常 → 失败，旧文件未变")
        # 旧文件改名失败 → failed（可能被占用）
        real_replace = su.os.replace
        def deny_rename(a, b):
            raise OSError("模拟被占用")
        with mock.patch.object(su.os, "replace", deny_rename):
            r = su.replace_old_exe(old)
        check(not r["ok"] and r["status"] == "failed" and "改名失败" in r["message"]
              and "可能被占用" in r["message"] and r["backup"] is None,
              "replace_old_exe：旧文件改名失败 → failed（可能被占用）")
        check(open(old, "rb").read() == b"OLD-EXE", "replace_old_exe：改名失败 → 旧文件字节不变")
        check(leftovers(os.path.dirname(old)) == [], "replace_old_exe：改名失败 → 无临时文件残留")
        # 替换失败且回滚成功 → 旧文件字节不变，说明写明「已回滚，旧文件未变」
        def fail_put_replace(a, b):
            if ".new-" in a:
                raise OSError("模拟替换失败")
            return real_replace(a, b)
        with open(old, "wb") as f:
            f.write(b"OLD-EXE")
        with mock.patch.object(su.os, "replace", fail_put_replace):
            r = su.replace_old_exe(old)
        check(not r["ok"] and r["status"] == "failed" and "已回滚" in r["message"]
              and "旧文件未变" in r["message"] and r["backup"] is None,
              "replace_old_exe：替换失败且回滚成功 → failed，说明含「已回滚，旧文件未变」")
        check(open(old, "rb").read() == b"OLD-EXE" and leftovers(os.path.dirname(old)) == [],
              "replace_old_exe：回滚成功 → 旧文件字节不变、无备份残留")
        # 替换失败且回滚也失败 → 如实报告：backup 等于备份路径，说明写明原位置没有安装器
        def fail_put_and_rollback_replace(a, b):
            if ".new-" in a:
                raise OSError("模拟替换失败")
            if ".bak-" in a:
                raise OSError("模拟回滚失败")
            return real_replace(a, b)
        with open(old, "wb") as f:
            f.write(b"OLD-EXE")
        with mock.patch.object(su.os, "replace", fail_put_and_rollback_replace):
            r = su.replace_old_exe(old)
        check(not r["ok"] and r["status"] == "failed", "replace_old_exe：替换失败且回滚也失败 → failed")
        check(isinstance(r["backup"], str) and ".bak-" in r["backup"] and os.path.isfile(r["backup"]),
              "replace_old_exe：回滚也失败 → backup 为实际保留的备份路径")
        check("原位置目前没有安装器" in r["message"] and r["backup"] in r["message"] and "改回原文件名" in r["message"],
              "replace_old_exe：回滚也失败 → 说明写明原位置没有安装器且给出备份路径")
        check(not os.path.exists(old), "replace_old_exe：回滚也失败 → 原位置确实没有安装器")
        # 等待一个自己启动、很快退出的子进程
        child = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(0.4)"])
        old2 = os.path.join(d, "old2", "AttachLinkSetup.exe")
        os.makedirs(os.path.dirname(old2))
        with open(old2, "wb") as f:
            f.write(b"OLD-EXE")
        r = su.replace_old_exe(old2, wait_pid=child.pid, timeout=10)
        check(r["ok"] and r["status"] == "replaced" and open(old2, "rb").read() == NEW_BODY
              and "已退出" in r["message"], "replace_old_exe：wait_pid 等子进程退出后替换")
        child.wait()
        # 等待超时 → 不替换
        sleeper = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(3)"])
        old3 = os.path.join(d, "old3", "AttachLinkSetup.exe")
        os.makedirs(os.path.dirname(old3))
        with open(old3, "wb") as f:
            f.write(b"OLD-EXE")
        r = su.replace_old_exe(old3, wait_pid=sleeper.pid, timeout=1)
        check(not r["ok"] and r["status"] == "failed" and "超时" in r["message"]
              and open(old3, "rb").read() == b"OLD-EXE",
              "replace_old_exe：等待超时 → failed，不替换并说明原因")
        sleeper.kill()  # 只结束本测试自己启动并记录了 PID 的进程
        sleeper.wait()

# ---------------- 7a) replace_old_exe(running_exe=…)：显式指定「本安装器」（安装器副本那一段给自己改过名之后用） ----------------
with tempfile.TemporaryDirectory() as d:
    renamed_me = os.path.join(d, "renamed-self.exe")          # 本安装器给自己改过名之后的样子
    copy_path = os.path.join(d, "Programs", "AttachLink", "AttachLinkSetup.exe")
    os.makedirs(os.path.dirname(copy_path))
    with open(renamed_me, "wb") as f:
        f.write(b"NEW-ME")
    with open(copy_path, "wb") as f:
        f.write(b"OLD-COPY")
    with mock.patch.object(su, "_running_exe", lambda: os.path.join(d, "no-such.exe")):   # 缺省来源故意指向不存在的文件
        r = su.replace_old_exe(copy_path, running_exe=renamed_me)
    check(r["ok"] and r["status"] == "replaced" and open(copy_path, "rb").read() == b"NEW-ME",
          "replace_old_exe：running_exe= 指定本安装器 → 以它为准覆盖旧副本")
    with open(copy_path, "wb") as f:
        f.write(b"OLD-COPY")
    with mock.patch.object(su, "_running_exe", lambda: renamed_me):
        r2 = su.replace_old_exe(copy_path)
    check(r2["ok"] and r2["status"] == "replaced" and open(copy_path, "rb").read() == b"NEW-ME",
          "replace_old_exe：不传 running_exe → 仍取 _running_exe()（行为不变）")
    with mock.patch.object(su, "_running_exe", lambda: os.path.join(d, "no-such.exe")):
        r3 = su.replace_old_exe(renamed_me, running_exe=renamed_me)
    check(r3["ok"] and r3["status"] == "same",
          "replace_old_exe：目标就是本安装器 → same（运行中的 exe 不会被复制到自己身上）")

# ---------------- 7b) NB-4：更新临时目录按次隔离（GUID 子目录 + 只清 24 小时旧子目录） ----------------
import time  # noqa: E402
with tempfile.TemporaryDirectory() as d:
    # 打桩 gettempdir 让根目录落在临时目录里（不碰真实 %TEMP%）
    with mock.patch.object(su.tempfile, "gettempdir", lambda: d):
        a = su._update_tmp_dir()
        b = su._update_tmp_dir()
        check(a != b and os.path.dirname(a) == os.path.dirname(b) and os.path.isdir(a) and os.path.isdir(b),
              "_update_tmp_dir：两次调用拿到不同 GUID 子目录（并发更新互不干扰）")
        # 伪造一个过期子目录（25 小时前）与一个新鲜子目录
        stale = os.path.join(os.path.dirname(a), "stale-old")
        fresh = os.path.join(os.path.dirname(a), "fresh-new")
        os.makedirs(stale); os.makedirs(fresh)
        old_time = time.time() - 25 * 3600
        os.utime(stale, (old_time, old_time))
        removed = su._clean_stale_tmp_dirs(os.path.dirname(a))
        check(removed == 1 and not os.path.exists(stale) and os.path.exists(fresh)
              and os.path.exists(a) and os.path.exists(b),
              "_clean_stale_tmp_dirs：只清超过 24 小时的旧子目录，新子目录不被清理")

# ---------------- 8) run_update（打桩网络与版本，验证汇总文本） ----------------
import setup_actions as sa_mod  # 已装 setup_update 的兄弟模块（sys.path 含 packaging）

# 打成真 zip 的发布包字节（extract_installer 会真的解包）
_buf = io.BytesIO()
with zipfile.ZipFile(_buf, "w") as _z:
    _z.writestr("AttachLinkSetup.exe", EXE_BODY)
    _z.writestr("README.md", b"readme")
PKG_BODY = _buf.getvalue()
PKG_SHA = hashlib.sha256(PKG_BODY).hexdigest()

def serve_update(responses):
    return mock.patch("urllib.request.urlopen", fake_urlopen(responses))

with tempfile.TemporaryDirectory() as d:
    # 响应按需新建（可调用对象）：run_update 会被多个用例反复调用，单实例 FakeResp 的缓冲区只够读一次
    responses_by_kind = {
        "manifest": lambda: FakeResp(json.dumps(manifest(version="1.4.5", url=GOOD_URL,
                                                         sha256_zip=PKG_SHA, sha256_exe=EXE_SHA,
                                                         size_zip=len(PKG_BODY))).encode()),
        "pkg": lambda: FakeResp(PKG_BODY, ctype="application/octet-stream"),
    }

    def route(request, timeout=None):
        url = request.full_url
        item = responses_by_kind["manifest"] if url.endswith("latest.json") else responses_by_kind["pkg"]
        return item()

    with mock.patch.object(sa_mod, "read_version", lambda: "1.4.4"), \
         mock.patch.object(su, "_update_tmp_dir", lambda: os.path.join(d, "upd")), \
         mock.patch("urllib.request.urlopen", route):
        summary = su.run_update(dry_run=True, out=lambda s: None)
    upd_dir = os.path.join(d, "upd")
    exe_in_tmp = os.path.join(upd_dir, "AttachLinkSetup.exe")
    check(summary.startswith("试运行完成") and "v1.4.5" in summary and exe_in_tmp in summary,
          "run_update：dry_run → 试运行完成文本带版本与安装器路径")
    check(os.path.isfile(exe_in_tmp) and open(exe_in_tmp, "rb").read() == EXE_BODY,
          "run_update：dry_run 解压出的安装器内容正确")
    head16 = summary.split("SHA-256 前16位 ")[1].split("）")[0]
    check(head16 == hashlib.sha256(EXE_BODY).hexdigest()[:16], "run_update：试运行文本含 SHA-256 前 16 位")
    # 已是最新
    with mock.patch.object(sa_mod, "read_version", lambda: "1.4.5"), \
         mock.patch.object(su, "_update_tmp_dir", lambda: os.path.join(d, "upd")), \
         mock.patch("urllib.request.urlopen", route):
        summary = su.run_update(dry_run=True, out=lambda s: None)
    check(summary == "当前已是最新版本 v1.4.5", "run_update：版本相同 → 已是最新文本")
    # 检查失败
    def always_fail(request, timeout=None):
        raise urllib.error.URLError("no route")
    with mock.patch.object(sa_mod, "read_version", lambda: "1.4.4"), \
         mock.patch.object(su, "_update_tmp_dir", lambda: os.path.join(d, "upd2")), \
         mock.patch("urllib.request.urlopen", always_fail):
        summary = su.run_update(dry_run=True, out=lambda s: None)
    check(summary.startswith("失败：") and "network" in summary and "github.com/jasonisbrave/attachlink/releases" in summary,
          "run_update：网络失败 → 「失败：」文本带类别与建议")
    check(not os.path.exists(os.path.join(d, "upd2")), "run_update：失败后临时目录已清理")
    # 交接仅支持发布版：源码运行（无 sys.frozen）时拒绝交接
    with mock.patch.object(sa_mod, "read_version", lambda: "1.4.4"), \
         mock.patch.object(su, "_update_tmp_dir", lambda: os.path.join(d, "upd3")), \
         mock.patch("urllib.request.urlopen", route):
        summary = su.run_update(dry_run=False, out=lambda s: None)
    check(summary.startswith("失败：") and "发布版安装器" in summary,
          "run_update：非冻结环境拒绝交接（防止误把 python.exe 复制到旧路径）")
    # B5：交接启动成功后删除本次下载的 zip（解压出的新安装器正在运行，必须保留）
    with mock.patch.object(sa_mod, "read_version", lambda: "1.4.4"), \
         mock.patch.object(su, "_update_tmp_dir", lambda: os.path.join(d, "upd4")), \
         mock.patch.object(su, "launch_handoff", lambda args: 4321), \
         mock.patch.object(su.sys, "frozen", True, create=True), \
         mock.patch("urllib.request.urlopen", route):
        summary4 = su.run_update(dry_run=False, out=lambda s: None)
    check(summary4.startswith("已启动新版本安装器（PID 4321）"), "run_update：交接启动成功文本（B5 前置）")
    upd4 = os.path.join(d, "upd4")
    check(not os.path.exists(os.path.join(upd4, "AttachLink-1.4.5.zip")),
          "run_update：交接成功后本次下载的 zip 已删除（B5）")
    check(os.path.isfile(os.path.join(upd4, "AttachLinkSetup.exe")),
          "run_update：交接成功后解压出的新安装器保留（正在运行）")
    # 2026-12-08 修：当前版本号读不出（VERSION.txt 缺失 →「未知版本」）时拒绝更新——
    # 以前按「有新版本」继续下载安装，可能把更新的版本装回旧版本
    _handed_off = [False]
    def _must_not_handoff(args):
        _handed_off[0] = True
        return 0
    with mock.patch.object(sa_mod, "read_version", lambda: "未知版本"), \
         mock.patch.object(su, "_update_tmp_dir", lambda: os.path.join(d, "upd5")), \
         mock.patch.object(su, "launch_handoff", _must_not_handoff), \
         mock.patch.object(su.sys, "frozen", True, create=True), \
         mock.patch("urllib.request.urlopen", route):
        summary5 = su.run_update(dry_run=False, out=lambda s: None)
    check(summary5.startswith("失败：") and "当前版本号不可读" in summary5 and "未知版本" in summary5
          and "本次不更新" in summary5,
          "run_update：当前版本号不可读 → 「失败：」并拒绝更新（不再按有新版本处理）")
    check(not _handed_off[0] and not os.path.exists(os.path.join(d, "upd5", "AttachLink-1.4.5.zip")),
          "run_update：当前版本号不可读 → 不下载、不交接")
    # 旧钥过渡信任走完整流程：旧钥签的清单说「没有新版本」→ 已是最新；说「有新版本」→ 失败（manifest），不下载
    old_signed_manifest = signed_with(_TEST_N2, _TEST_D2, manifest(version="1.4.5", url=GOOD_URL,
                                                                   sha256_zip=PKG_SHA, sha256_exe=EXE_SHA,
                                                                   size_zip=len(PKG_BODY)))
    def route_old(request, timeout=None):
        if request.full_url.endswith("latest.json"):
            return FakeResp(json.dumps(old_signed_manifest).encode())
        return responses_by_kind["pkg"]()
    with mock.patch.object(su, "LEGACY_RELEASE_KEY_N", format(_TEST_N2, "x")), \
         mock.patch.object(su, "LEGACY_RELEASE_KEY_E", _TEST_E2):
        with mock.patch.object(sa_mod, "read_version", lambda: "1.7.1"), \
             mock.patch.object(su, "_update_tmp_dir", lambda: os.path.join(d, "upd6")), \
             mock.patch.object(su, "launch_handoff", _must_not_handoff), \
             mock.patch("urllib.request.urlopen", route_old):
            summary6 = su.run_update(dry_run=False, out=lambda s: None)
        check(summary6 == "当前已是最新版本 v1.7.1" and not _handed_off[0]
              and not os.path.exists(os.path.join(d, "upd6", "AttachLink-1.4.5.zip")),
              "run_update：旧钥签的清单 + 当前版本更新 → 已是最新，不下载")
        with mock.patch.object(sa_mod, "read_version", lambda: "1.4.4"), \
             mock.patch.object(su, "_update_tmp_dir", lambda: os.path.join(d, "upd7")), \
             mock.patch.object(su, "launch_handoff", _must_not_handoff), \
             mock.patch("urllib.request.urlopen", route_old):
            summary7 = su.run_update(dry_run=False, out=lambda s: None)
        check(summary7.startswith("失败：") and "旧发布密钥" in summary7 and "manifest" in summary7
              and not _handed_off[0] and not os.path.exists(os.path.join(d, "upd7", "AttachLink-1.4.5.zip")),
              "run_update：旧钥签的清单却声称有新版本 → 失败（manifest），不下载、不交接")

# ---------------- 9) 更新频道分离 + (iv) GitHub API 资产直连（2.0 线第八轮第三段实现，v1.7.1 移植，2026-12-08） ----------------
# 前面的用例把被测模块配置成 1.x 线；这一节在 as_line() 里临时切到 2.0 线或 1.x 线（本线源码的真实缺省值），
# 退出时还原。全部打桩，不访问外网。
import contextlib

U20 = "https://github.com/jasonisbrave/attachlink/releases/download/v2.0.1/AttachLink-2.0.1.zip"
U20_0 = "https://github.com/jasonisbrave/attachlink/releases/download/v2.0.0/AttachLink-2.0.0.zip"
LATEST_20 = su.channel_manifest_url("latest-2.0")
LATEST_1X = su.channel_manifest_url(None)
API_REL_20 = "https://api.github.com/repos/jasonisbrave/attachlink/releases/tags/latest-2.0"
API_REL_V201 = "https://api.github.com/repos/jasonisbrave/attachlink/releases/tags/v2.0.1"
API_REL_LATEST = "https://api.github.com/repos/jasonisbrave/attachlink/releases/latest"
API_ASSET = "https://api.github.com/repos/jasonisbrave/attachlink/releases/assets/999001"
API_ASSET_ZIP = "https://api.github.com/repos/jasonisbrave/attachlink/releases/assets/999002"

def m20(version="2.0.1", url=U20, **over):
    """2.0 线清单（测试密钥签名）"""
    kw = dict(version=version, url=url, channel="2.0",
              notes_url="https://github.com/jasonisbrave/attachlink/releases/tag/v" + version)
    kw.update(over)
    return manifest(**kw)

def m1x(version="1.7.1", channel="1.x", **over):
    """1.x 线清单（测试密钥签名）；channel=None = 早期没有这个字段的清单"""
    kw = dict(version=version, channel=channel,
              url="https://github.com/jasonisbrave/attachlink/releases/download/v%s/AttachLink-%s.zip" % (version, version),
              notes_url="https://github.com/jasonisbrave/attachlink/releases/tag/v" + version)
    kw.update(over)
    return manifest(**kw)

_LINE_KEYS = ("PRODUCT_LINE", "EXPECTED_MAJOR", "CHANNEL_TAG", "MANIFEST_URL", "ENABLE_API_FALLBACK")
# 旧用例运行时的配置（1.x 线、末位候选关）；_LINE_DEFAULTS 是源码里的真实缺省值（1.x 线，只差末位候选开关）
_LINE_BASE = dict(PRODUCT_LINE="1.x", EXPECTED_MAJOR=1, CHANNEL_TAG=None, MANIFEST_URL=LATEST_1X, ENABLE_API_FALLBACK=False)

@contextlib.contextmanager
def as_line(line, api=True):
    """把被测模块临时切到指定产品线：'2.0' = 固定标签 latest-2.0；'1.x' = 读 GitHub「最新版」（本线源码的真实缺省值）。退出时还原。"""
    saved = {k: getattr(su, k) for k in _LINE_KEYS}
    if line == "2.0":
        su.PRODUCT_LINE, su.EXPECTED_MAJOR, su.CHANNEL_TAG = "2.0", 2, "latest-2.0"
    else:
        su.PRODUCT_LINE, su.EXPECTED_MAJOR, su.CHANNEL_TAG = "1.x", 1, None
    su.MANIFEST_URL = su.channel_manifest_url(su.CHANNEL_TAG)
    su.ENABLE_API_FALLBACK = api
    su._last_good_prefix = ""
    try:
        yield
    finally:
        for k, v in saved.items():
            setattr(su, k, v)
        su._last_good_prefix = ""

def _router(table):
    """替代 _http_get：按 URL 查表（'*' 兜底）。值为一元可调用 → 调用（可返回三元组或抛异常）；
    bytes = 200 响应体；三元组原样返回。.calls 记录每次调用的 URL。"""
    def _get(url, timeout, **kw):
        _get.calls.append(url)
        item = table.get(url, table.get("*"))
        if item is None:
            _get.unexpected.append(url)
            item = NF
        if callable(item):
            item = item(url)
        if isinstance(item, Exception):
            raise item
        if isinstance(item, bytes):
            return 200, "application/json", item
        return item
    _get.calls = []
    _get.unexpected = []
    return _get

NF = lambda url: (404, "text/html", b"not found")                  # noqa: E731
DOWN = lambda url: (_ for _ in ()).throw(su.UpdateError("network", f"请求失败：{url}（timed out）"))   # noqa: E731

def _fetch(log=lambda s: None, **kw):
    """跑 fetch_manifest；每次都从空的「上次成功的镜像」开始，地址顺序固定"""
    su._last_good_prefix = ""
    return su.fetch_manifest(log=log, **kw)

def _fetch_fail(**kw):
    """跑 fetch_manifest，期望抛 UpdateError 并返回它；没抛出时记一条 FAIL 并返回 None"""
    try:
        _fetch(**kw)
    except su.UpdateError as e:
        return e
    check(False, f"fetch_manifest 应当失败（{kw}）")
    return None

# ---- 9.1 源码里的缺省值与清单地址 ----
_spec_fresh = importlib.util.spec_from_file_location("setup_update_fresh", os.path.join(_HERE, "setup_update.py"))
su_fresh = importlib.util.module_from_spec(_spec_fresh)
_spec_fresh.loader.exec_module(su_fresh)
check(su_fresh.PRODUCT_LINE == "1.x" and su_fresh.EXPECTED_MAJOR == 1 and su_fresh.CHANNEL_TAG is None
      and su_fresh.ENABLE_API_FALLBACK is True,
      "频道：源码缺省 = 1.x 线（PRODUCT_LINE / EXPECTED_MAJOR / CHANNEL_TAG / 末位候选开关）")
check(su_fresh.MANIFEST_URL == LATEST_1X ==
      "https://github.com/jasonisbrave/attachlink/releases/latest/download/latest.json",
      "频道：1.x 线的清单地址 = GitHub「最新版」里的 latest.json（与频道分离之前的地址相同）")
check(LATEST_20 == "https://github.com/jasonisbrave/attachlink/releases/download/latest-2.0/latest.json"
      and su_fresh.channel_manifest_url("latest-2.0") == LATEST_20,
      "频道：CHANNEL_TAG 给定时清单地址 = 固定标签下的 latest.json（2.0 线用 latest-2.0）")
check(su_fresh._is_github_release_asset_url(LATEST_20) and su_fresh._is_github_release_asset_url(LATEST_1X)
      and su_fresh._mirror_targets_release_asset(su_fresh.MIRROR_PREFIXES[0] + LATEST_20)
      and su_fresh._final_url_allowed("https://release-assets.githubusercontent.com/blob", LATEST_20, False),
      "频道：新地址仍在 Release 资产白名单内 → 镜像前缀与 302 放行规则都不用改")
check("channel" not in su_fresh.manifest_signing_text(m20()) and "channel" not in su.manifest_signing_text(m20()),
      "频道：channel 不参与签名正文（加这个字段不影响老安装器验签）")
check(su_fresh.validate_manifest(m20()) is None and su_fresh.validate_manifest(m1x()) is None,
      "频道：带 channel 的清单照常通过字段校验")

# ---- 9.2 产品线判断（纯函数）正反例 ----
P = su.manifest_line_problem_for
check(P(m20(), "2.0", 2) is None, "产品线判断：2.0 清单 → 2.0 安装器通过")
_p = P(m1x(), "2.0", 2)
check(_p is not None and "channel=1.x" in _p and "本安装器是 2.0 线" in _p,
      f"产品线判断：1.x 清单 → 2.0 安装器被拒（实际 {_p}）")
check("channel=1.x" in (P(m1x(channel=None), "2.0", 2) or ""), "产品线判断：缺 channel 按 1.x → 2.0 安装器拒绝")
_forged = m1x()
_forged["channel"] = "2.0"                      # channel 不签名：镜像可以随便改
check("不属于 2.0 线" in (P(_forged, "2.0", 2) or ""),
      "产品线判断：1.x 清单把 channel 改成 2.0 → 仍被拒（签过名的 version 主版本号是 1）")
check("不属于 2.0 线" in (P(m20(version="1.9.9"), "2.0", 2) or ""), "产品线判断：channel 对但主版本号不对 → 拒")
_p = P(m20(), "1.x", 1)
check(_p is not None and "channel=2.0" in _p and "本安装器是 1.x 线" in _p,
      f"产品线判断：2.0 清单 → 1.x 安装器被拒（模拟移植后的 1.x 线；实际 {_p}）")
check(P(m1x(), "1.x", 1) is None and P(m1x(channel=None), "1.x", 1) is None,
      "产品线判断：1.x 安装器接受 1.x 清单与早期无 channel 的清单")
_stripped = m20()
_stripped.pop("channel")                        # 2.0 清单被抹掉 channel
check("主版本号应为 1" in (P(_stripped, "1.x", 1) or ""),
      "产品线判断：2.0 清单被抹掉 channel → 1.x 安装器仍拒绝（主版本号是 2）")
check(P(m20(channel="3.0"), "2.0", 2) is not None, "产品线判断：未知 channel → 拒")
check(P(m20(channel=123), "2.0", 2) is not None, "产品线判断：channel 不是字符串 → 拒")
check(P(m20(channel=" 2.0 "), "2.0", 2) is None, "产品线判断：channel 首尾空白容忍")
check(P(m20(version="abc"), "2.0", 2) is not None, "产品线判断：version 解析不了 → 拒")
with as_line("2.0"):
    check(su.manifest_line_problem(m20()) is None and su.manifest_line_problem(m1x()) is not None,
          "产品线判断：manifest_line_problem 取模块常量（2.0 线）")
with as_line("1.x"):
    check(su.manifest_line_problem(m1x()) is None and su.manifest_line_problem(m20()) is not None,
          "产品线判断：manifest_line_problem 取模块常量（1.x 线）")

# ---- 9.3 解析清单：验签通过后再看产品线 ----
with as_line("2.0"):
    man, reason = su._parse_manifest_body(_body_of(m20()), False, current_version="2.0.0")
    check(man is not None and reason is None and man["channel"] == "2.0", "解析清单（2.0 线）：本线清单通过")
    man, reason = su._parse_manifest_body(_body_of(m1x(version="9.9.9")), False, current_version="2.0.0")
    check(man is None and "另一条产品线" in reason, "解析清单（2.0 线）：1.x 线清单哪怕声称 v9.9.9 也不采用")
    man, reason = su._parse_manifest_body(_body_of(m1x(channel=None)), False, current_version="2.0.0")
    check(man is None and "另一条产品线" in reason and "channel=1.x" in reason,
          "解析清单（2.0 线）：缺 channel 的 1.x 清单不采用")
    man, reason = su._parse_manifest_body(_body_of(_forged), False, current_version="2.0.0")
    check(man is None and "不属于 2.0 线" in reason, "解析清单（2.0 线）：channel 被改成 2.0 的 1.x 清单仍不采用")
    _bad = m20()
    _bad["version"] = "1.5.1"                    # 改了签名覆盖的字段
    man, reason = su._parse_manifest_body(_body_of(_bad), False, current_version="2.0.0")
    check(man is None and "签名校验失败" in reason, "解析清单（2.0 线）：篡改 version → 先倒在验签上")
    man, reason = su._parse_manifest_body(_body_of(REAL_V151_MANIFEST), False, current_version="2.0.0")
    check(man is None and "另一条产品线" in reason, "解析清单（2.0 线）：线上 v1.5.1 的真实清单（旧钥签、无 channel）不采用")
with as_line("1.x"):
    man, reason = su._parse_manifest_body(_body_of(m20()), False, current_version="1.7.1")
    check(man is None and "本安装器是 1.x 线" in reason, "解析清单（1.x 线）：2.0 清单不采用")
    check(su._parse_manifest_body(_body_of(m1x()), False, current_version="1.7.1")[0] is not None
          and su._parse_manifest_body(_body_of(m1x(channel=None)), False, current_version="1.7.1")[0] is not None,
          "解析清单（1.x 线）：1.x 清单与无 channel 的清单照常通过")
    man, reason = su._parse_manifest_body(_body_of(REAL_V151_MANIFEST), False, current_version="1.7.1")
    check(man is not None and man["version"] == "1.5.1", "解析清单（1.x 线）：线上 v1.5.1 的真实清单照常可用")

# ---- 9.4 fetch_manifest：镜像路 / 直连复核路都受产品线约束；404 的说法 ----
with as_line("2.0", api=False):
    FP = su.MIRROR_PREFIXES
    body_x99 = _body_of(m1x(version="9.9.9"))
    r = _router({FP[0] + LATEST_20: body_x99,
                 FP[1] + LATEST_20: lambda url: (_ for _ in ()).throw(su.UpdateError("network", "请求失败：timeout")),
                 FP[2] + LATEST_20: _body_of(m20())})
    with mock.patch.object(su, "_http_get", r):
        man, worked = _fetch(current_version="2.0.0")
    check(man["version"] == "2.0.1" and worked == FP[2] and r.calls[0] == FP[0] + LATEST_20,
          "取清单（2.0 线）：加速镜像给出 1.x 线清单 → 不采用、换下一个地址")
    check(r.calls[0].startswith(FP[0]) and LATEST_20 in r.calls[0] and r.calls[1].startswith(FP[1]),
          "取清单（2.0 线）：加速镜像前缀照旧套在 latest-2.0 地址上")
    # 直连复核：镜像说没有新版本 → 直连拿到 1.x 清单 → 不采用，保留镜像结果
    logs = []
    r = _router({FP[0] + LATEST_20: _body_of(m20(version="2.0.0", url=U20_0)), LATEST_20: body_x99})
    with mock.patch.object(su, "_http_get", r):
        man, worked = _fetch(current_version="2.0.0", log=logs.append)
    check(man["version"] == "2.0.0" and worked == FP[0] and LATEST_20 in r.calls,
          "取清单（2.0 线）：直连复核拿到 1.x 线清单 → 不采用，保留加速镜像的本线清单")
    check(any("直连复核未成功" in s and "另一条产品线" in s for s in logs),
          "取清单（2.0 线）：日志说明直连复核拿到的是别的产品线的清单")
    r = _router({FP[0] + LATEST_20: _body_of(m20(version="2.0.0", url=U20_0)), LATEST_20: _body_of(m20())})
    with mock.patch.object(su, "_http_get", r):
        man, worked = _fetch(current_version="2.0.0")
    check(man["version"] == "2.0.1" and worked == "", "取清单（2.0 线）：直连复核拿到更新的本线清单 → 以直连为准（原有行为不变）")
    # 全部地址都是别的产品线
    with mock.patch.object(su, "_http_get", _router({"*": body_x99})):
        e = _fetch_fail(current_version="2.0.0")
    check(e is not None and e.code == "manifest" and "另一条产品线" in e.message and "本安装器是 2.0 线" in e.message
          and e.not_published is False and "已是最新" not in e.message,
          "取清单（2.0 线）：所有地址都是 1.x 线清单 → 检查失败（不说「已是最新」）")
    # 404：全部 404 → 如实说「清单还没有发布」
    with mock.patch.object(su, "_http_get", _router({"*": NF})):
        e = _fetch_fail(current_version="2.0.0")
    check(e is not None and e.code == "network" and e.not_published is True
          and e.message.startswith("GitHub 上还没有 2.0 线的更新清单（「latest-2.0」版本里找不到 latest.json")
          and "4 个地址返回 404" in e.message and "正式发布后才会出现" in e.message,
          f"取清单（2.0 线）：全部地址 404 → 说明「清单还没有发布」（实际 {e.message if e else None}）")
    check(e is not None and e.message.count("HTTP 404") == 4 and "HTTP 404：" not in e.message,
          "取清单：失败清单每条只写一次地址（「HTTP 状态码：地址」里的地址不重复）")
    with mock.patch.object(su, "_http_get", _router({FP[0] + LATEST_20: NF, FP[1] + LATEST_20: DOWN,
                                                     FP[2] + LATEST_20: NF, LATEST_20: NF})):
        e = _fetch_fail(current_version="2.0.0")
    check(e is not None and e.not_published is True and "3 个地址返回 404" in e.message and "请求失败" in e.message,
          "取清单（2.0 线）：3 个 404 + 1 个超时 → 仍判「清单还没有发布」")
    with mock.patch.object(su, "_http_get", _router({FP[0] + LATEST_20: NF, "*": DOWN})):
        e = _fetch_fail(current_version="2.0.0")
    check(e is not None and e.not_published is False and "1 个地址返回 404" in e.message
          and not e.message.startswith("GitHub 上还没有"),
          "取清单（2.0 线）：只有 1 个 404 → 只附一句「可能还没有发布」，不下定论")
    with mock.patch.object(su, "_http_get", _router({"*": DOWN})):
        e = _fetch_fail(current_version="2.0.0")
    check(e is not None and e.not_published is False and "404" not in e.message,
          "取清单（2.0 线）：全部超时 → 普通网络失败，不提「没有发布」")
    # _http_get 抛「HTTP 404：地址」的那条路也计入
    with mock.patch.object(su, "_http_get", _router({FP[0] + LATEST_20: NF, "*": lambda url: (_ for _ in ()).throw(
            su.UpdateError("network", f"HTTP 404：{url}"))})):
        e = _fetch_fail(current_version="2.0.0")
    check(e is not None and e.not_published is True and "4 个地址返回 404" in e.message
          and "HTTP 404：http" not in e.message,
          "取清单：_http_get 抛「HTTP 404：地址」同样计入 404 并去掉重复地址")
with as_line("1.x", api=False):
    FP = su.MIRROR_PREFIXES
    check(su.MANIFEST_URL == LATEST_1X, "取清单（1.x 线）：清单地址回到 GitHub「最新版」")
    body_20 = _body_of(m20(version="9.9.9", url="https://github.com/jasonisbrave/attachlink/releases/download/v9.9.9/AttachLink-9.9.9.zip"))
    with mock.patch.object(su, "_http_get", _router({"*": body_20})):
        e = _fetch_fail(current_version="1.7.1")
    check(e is not None and e.code == "manifest" and "本安装器是 1.x 线" in e.message and "channel=2.0" in e.message,
          "取清单（1.x 线）：镜像把 Latest 换成 2.0 清单（哪怕声称 v9.9.9）→ 1.x 安装器不采用")
    with mock.patch.object(su, "_http_get", _router({FP[0] + LATEST_1X: _body_of(m1x(version="1.7.1"))})):
        man, worked = _fetch(current_version="1.7.1")
    check(man is not None and man["version"] == "1.7.1", "取清单（1.x 线）：1.x 清单照常取得")
    with mock.patch.object(su, "_http_get", _router({"*": NF})):
        e = _fetch_fail(current_version="1.7.1")
    check(e is not None and e.not_published is True and e.message.startswith("GitHub 上还没有 1.x 线的更新清单（「最新版」"),
          "取清单（1.x 线）：全部 404 → 同样如实说明")
_now = {k: getattr(su, k) for k in _LINE_KEYS}
check(_now == _LINE_BASE, f"产品线配置：as_line 退出后模块常量已还原（实际 {_now}，应为 {_LINE_BASE}）")

# ---- 9.5 run_update：别的产品线的清单 → 失败、不下载、不交接 ----
with tempfile.TemporaryDirectory() as _d, as_line("2.0"), \
     mock.patch.object(sa_mod, "read_version", lambda: "2.0.0"), \
     mock.patch.object(su, "_update_tmp_dir", lambda: os.path.join(_d, "upd-x")), \
     mock.patch.object(su.sys, "frozen", True, create=True), \
     mock.patch.object(su, "launch_handoff", _must_not_handoff), \
     mock.patch("urllib.request.urlopen", lambda request, timeout=None: FakeResp(_body_of(m1x(version="9.9.9")))):
    summary_x = su.run_update(dry_run=False, out=lambda s: None)
check(summary_x.startswith("失败：") and "另一条产品线" in summary_x and "manifest" in summary_x
      and not os.path.exists(os.path.join(_d, "upd-x", "AttachLink-9.9.9.zip")) and _handed_off[0] is False,
      f"run_update（2.0 线）：拿到 1.x 线清单 → 「失败：…」不下载、不交接（实际 {summary_x}）")

# ---- 9.6 (iv) GitHub API 资产直连：末位候选 ----
check(su._api_tag_name(U20) == ("v2.0.1", "AttachLink-2.0.1.zip") and su._api_tag_name(LATEST_20) == ("latest-2.0", "latest.json"),
      "(iv) 地址解析：本仓库的发布附件 → (标签, 附件名)")
check(su._api_tag_name("http://127.0.0.1:9/x/AttachLink-2.0.1.zip") is None
      and su._api_tag_name(su.MIRROR_PREFIXES[0] + U20) is None
      and su._api_tag_name("https://github.com/other/repo/releases/download/v2.0.1/AttachLink-2.0.1.zip") is None
      and su._api_tag_name("") is None,
      "(iv) 地址解析：回环 / 镜像前缀 / 别的仓库一律不走 API")
check(su._api_release_url("latest-2.0") == API_REL_20 and su._api_release_url(None) == API_REL_LATEST,
      "(iv) 版本信息地址：固定标签 / 「最新版」")
check(su._is_github_api_asset_url(API_ASSET)
      and not su._is_github_api_asset_url("https://api.github.com/repos/other/x/releases/assets/1")
      and not su._is_github_api_asset_url("http://api.github.com/repos/jasonisbrave/attachlink/releases/assets/1")
      and not su._is_github_api_asset_url("https://evil.example/repos/jasonisbrave/attachlink/releases/assets/1")
      and not su._is_github_api_asset_url("https://api.github.com/repos/jasonisbrave/attachlink/releases/assets/abc"),
      "(iv) 资产地址白名单：只认 https://api.github.com/repos/<本仓库>/releases/assets/<数字>")
check(su._final_url_allowed("https://release-assets.githubusercontent.com/x", API_ASSET, False)
      and su._final_url_allowed(API_ASSET, API_ASSET, False)
      and not su._final_url_allowed("https://release-assets.githubusercontent.com/x", "https://gh-proxy.com/https://evil.example/a", False)
      and not su._final_url_allowed("https://evil.example/x", API_ASSET, False),
      "(iv) 重定向放行：API 资产接口可以 302 到 GitHub 资产主机；别的来源仍然不行")
ASSET_JSON = json.dumps({"tag_name": "latest-2.0", "assets": [
    {"name": "AttachLink-2.0.0.zip", "url": API_ASSET_ZIP}, {"name": "latest.json", "url": API_ASSET}]}).encode()
_h = []
with mock.patch("urllib.request.urlopen", fake_urlopen({API_REL_20: lambda: FakeResp(ASSET_JSON)}, record_headers=_h)):
    data = su._api_get_json(API_REL_20, 3)
    check(isinstance(data, dict) and data.get("tag_name") == "latest-2.0", "(iv) 取版本信息：返回 JSON 对象")
    _hd = dict(_h[0].items())
    check(_hd.get("Accept") == "application/vnd.github+json" and _hd.get("User-agent", "").startswith("AttachLinkSetup/"),
          f"(iv) 取版本信息：请求头带 Accept: application/vnd.github+json 与 User-Agent（实际 {_hd}）")
    check(su._api_asset_url("latest-2.0", "latest.json", 3) == API_ASSET and su._api_asset_url("latest-2.0", "ghost.json", 3) is None,
          "(iv) 找附件：按名字在附件列表里找；找不到返回 None")
    _h2 = []
    def _two(request, timeout=None):
        _h2.append(dict(request.header_items()))
        return FakeResp(ASSET_JSON) if request.full_url == API_REL_20 else FakeResp(_body_of(m20()), ctype="application/octet-stream")
    with mock.patch("urllib.request.urlopen", _two):
        body_api = su._api_fetch_release_asset("latest-2.0", "latest.json", 3)
    check(body_api == _body_of(m20()), "(iv) 取附件：返回附件原始字节")
    check(len(_h2) == 2 and dict(_h2[1].items()).get("Accept") == "application/octet-stream",
          f"(iv) 取附件：资产接口请求带 Accept: application/octet-stream（实际 {[dict(x.items()).get('Accept') for x in _h2]}）")
with mock.patch("urllib.request.urlopen", fake_urlopen({"*": urllib.error.HTTPError(API_REL_20, 404, "Not Found", None, io.BytesIO(b"nf"))})):
    expect_update_error(lambda: su._api_get_json(API_REL_20, 3), "network", "(iv) API 404 → network", contains="HTTP 404")
    expect_update_error(lambda: su._api_fetch_release_asset("latest-2.0", "latest.json", 3), "network",
                        "(iv) 版本不存在 → network（附状态码）", contains="HTTP 404")
with mock.patch("urllib.request.urlopen", fake_urlopen({"*": FakeResp(b"<html>")})):
    expect_update_error(lambda: su._api_get_json(API_REL_20, 3), "network", "(iv) API 返回非 JSON → network")
with mock.patch("urllib.request.urlopen", fake_urlopen({"*": FakeResp(b"[1,2]")})):
    expect_update_error(lambda: su._api_get_json(API_REL_20, 3), "network", "(iv) API 返回的不是 JSON 对象 → network")
with mock.patch("urllib.request.urlopen", fake_urlopen({"*": TimeoutError()})):
    expect_update_error(lambda: su._api_get_json(API_REL_20, 3), "network", "(iv) API 超时 → network")
with mock.patch("urllib.request.urlopen", fake_urlopen({API_REL_20: lambda: FakeResp(b'{"assets": []}')})):
    expect_update_error(lambda: su._api_fetch_release_asset("latest-2.0", "latest.json", 3), "network",
                        "(iv) 版本下没有这个附件 → 提示可能还没发布", contains="可能还没发布")
with as_line("2.0"):
    FP = su.MIRROR_PREFIXES
    order = []
    def _builtin_404(url):
        order.append("builtin")
        return NF(url)
    def _api_ok(url, timeout):
        order.append("api")
        check(url == API_REL_20, f"(iv) 取清单：问的是 latest-2.0 的版本信息（实际 {url}）")
        return {"assets": [{"name": "latest.json", "url": API_ASSET}]}
    def _get_ok(url, timeout, **kw):
        if url == API_ASSET:
            order.append("asset")
            check(kw.get("headers", {}).get("Accept") == "application/octet-stream", "(iv) 取清单：资产请求带 Accept")
            return 200, "application/json", _body_of(m20())
        return _builtin_404(url)
    with mock.patch.object(su, "_api_get_json", _api_ok), mock.patch.object(su, "_http_get", _get_ok):
        man, worked = _fetch(current_version="2.0.0")
    check(man["version"] == "2.0.1" and worked == "", "(iv) 取清单：内置地址全部 404 → API 直连取得本线清单")
    check(order == ["builtin"] * 4 + ["api", "asset"],
          f"(iv) 取清单：API 排在全部内置地址之后、只试一次（实际 {order}）")
    with mock.patch.object(su, "_api_get_json", _api_ok), \
         mock.patch.object(su, "_http_get", _router({API_ASSET: _body_of(m1x(version="9.9.9")), "*": NF})):
        e = _fetch_fail(current_version="2.0.0")
    check(e is not None and e.code == "manifest" and "GitHub API 直连：清单属于另一条产品线" in e.message
          and e.not_published is False,
          "(iv) 取清单：API 取回的是别的产品线的清单 → 同样不采用")
    def _api_404(url, timeout):
        raise su.UpdateError("network", f"HTTP 404：{url}")
    with mock.patch.object(su, "_api_get_json", _api_404), mock.patch.object(su, "_http_get", _router({"*": NF})):
        e = _fetch_fail(current_version="2.0.0")
    check(e is not None and e.not_published is True and "GitHub API 直连：HTTP 404（api.github.com）" in e.message
          and "5 个地址返回 404" in e.message,
          f"(iv) 取清单：内置地址与 API 都是 404 → 明确说「清单还没有发布」（实际 {e.message if e else None}）")
    _never = []
    with mock.patch.object(su, "_api_get_json", lambda url, timeout: _never.append(url) or {"assets": []}), \
         mock.patch.object(su, "_http_get", _router({"*": NF})):
        e_loop = _fetch_fail(manifest_url="http://127.0.0.1:9/latest.json")
    check(e_loop is not None and not _never, "(iv) 取清单：回环地址（本地测试）不走 API")
    with mock.patch.object(su, "_api_get_json", lambda url, timeout: _never.append(url) or {"assets": []}), \
         mock.patch.object(su, "_http_get", _router({"*": NF})):
        e_explicit = _fetch_fail(manifest_url="https://github.com/jasonisbrave/attachlink/releases/download/v9.9.9/latest.json")
    check(e_explicit is not None and not _never, "(iv) 取清单：显式指定的清单地址不走 API")
with as_line("2.0", api=False):
    _never2 = []
    with mock.patch.object(su, "_api_get_json", lambda url, timeout: _never2.append(url) or {"assets": []}), \
         mock.patch.object(su, "_http_get", _router({"*": NF})):
        e_off = _fetch_fail(current_version="2.0.0")
    check(e_off is not None and not _never2 and e_off.not_published is True and "4 个地址返回 404" in e_off.message,
          "(iv) 取清单：开关关掉 → 一步 API 都不调（整段可撤）")
with as_line("1.x"):
    def _api_latest(url, timeout):
        check(url == API_REL_LATEST, f"(iv) 取清单（1.x 线）：问的是「最新版」（实际 {url}）")
        return {"assets": [{"name": "latest.json", "url": API_ASSET}]}
    with mock.patch.object(su, "_api_get_json", _api_latest), \
         mock.patch.object(su, "_http_get", _router({API_ASSET: _body_of(m1x()), "*": NF})):
        man, worked = _fetch(current_version="1.4.0")
    check(man is not None and man["version"] == "1.7.1" and worked == "", "(iv) 取清单（1.x 线）：Latest 也可以经 API 取到")

# ---- 9.7 (iv) 下载安装包：内置地址全失败后走 API，校验照旧 ----
with tempfile.TemporaryDirectory() as _d, as_line("2.0"):
    def _dl_manifest(url=U20, version="2.0.1", body_sha=ZIP_SHA, size=None):
        m = m20(version=version, url=url, sha256_zip=body_sha, sha256_exe=SHA)
        m["size_zip"] = len(ZIP_BODY) if size is None else size
        return m
    ZIP_JSON = json.dumps({"assets": [{"name": "AttachLink-2.0.1.zip", "url": API_ASSET_ZIP}]}).encode()
    _calls, _ah = [], []
    def _dl_ok(request, timeout=None):
        url = request.full_url
        _calls.append(url)
        if url == API_REL_V201:
            return FakeResp(ZIP_JSON)
        if url == API_ASSET_ZIP:
            _ah.append(dict(request.header_items()))
            return FakeResp(ZIP_BODY, ctype="application/octet-stream")
        raise urllib.error.URLError("slow")
    with mock.patch("urllib.request.urlopen", _dl_ok):
        su._last_good_prefix = ""
        out_path = su.download_package(_dl_manifest(), _d, log=lambda s: None)
    check(open(out_path, "rb").read() == ZIP_BODY and os.path.basename(out_path) == "AttachLink-2.0.1.zip",
          "(iv) 下载：内置地址全失败 → API 直连下载，大小 / SHA-256 照常校验")
    check(len(_ah) == 1 and dict(_ah[0].items()).get("Accept") == "application/octet-stream",
          "(iv) 下载：资产接口请求带 Accept: application/octet-stream")
    check(_calls[0].startswith(su.MIRROR_PREFIXES[0]) and _calls[3] == U20 and _calls[4] == API_REL_V201
          and _calls[5] == API_ASSET_ZIP,
          f"(iv) 下载：顺序 = 3 个镜像 → 直连 → API 版本信息 → API 资产（实际 {len(_calls)} 次请求：{_calls}）")
    check(not os.path.exists(os.path.join(_d, "AttachLink-2.0.1.zip.part")), "(iv) 下载：成功后不留 .part")
    def _dl_404(request, timeout=None):
        raise urllib.error.HTTPError(request.full_url, 404, "Not Found", None, io.BytesIO(b"nf"))
    with mock.patch("urllib.request.urlopen", _dl_404):
        su._last_good_prefix = ""
        try:
            su.download_package(_dl_manifest(), _d, log=lambda s: None)
            check(False, "(iv) 下载：API 也失败时应当抛错")
        except su.UpdateError as e:
            check(e.code == "network" and "GitHub API 直连：HTTP 404" in e.message and e.message.count("GitHub API 直连") == 1,
                  f"(iv) 下载：API 也 404 → 失败清单里多一条（实际 {e.message}）")
    def _dl_bad(request, timeout=None):
        if request.full_url == API_REL_V201:
            return FakeResp(ZIP_JSON)
        if request.full_url == API_ASSET_ZIP:
            return FakeResp(BAD_BODY, ctype="application/octet-stream")
        raise urllib.error.URLError("slow")
    with mock.patch("urllib.request.urlopen", _dl_bad):
        try:
            su.download_package(_dl_manifest(), _d, log=lambda s: None)
            check(False, "(iv) 下载：哈希不符时应当抛错")
        except su.UpdateError as e:
            check(e.code == "verify" and "GitHub API 直连" in e.message, f"(iv) 下载：API 取回的包哈希不符 → verify 失败（实际 {e.code}：{e.message}）")
    check(not os.path.exists(os.path.join(_d, "AttachLink-2.0.1.zip.part")), "(iv) 下载：失败后不留 .part")
    _calls_loop = []
    def _dl_loop(request, timeout=None):
        _calls_loop.append(request.full_url)
        raise urllib.error.URLError("slow")
    with mock.patch("urllib.request.urlopen", _dl_loop):
        try:
            su.download_package(_dl_manifest(url="http://127.0.0.1:9/AttachLink-2.0.1.zip"), _d, log=lambda s: None)
            check(False, "(iv) 下载：回环地址失败时应当抛错")
        except su.UpdateError:
            check(True, "(iv) 下载：回环地址 → 只直连一次")
    check(_calls_loop == ["http://127.0.0.1:9/AttachLink-2.0.1.zip"], "(iv) 下载：回环地址不拼镜像、不走 API")
    with mock.patch.object(su, "ENABLE_API_FALLBACK", False), mock.patch("urllib.request.urlopen", _dl_loop):
        try:
            su.download_package(_dl_manifest(), _d, log=lambda s: None)
            check(False, "(iv) 下载：开关关掉时应当抛错")
        except su.UpdateError:
            check(True, "(iv) 下载：开关关掉 → 不走 API")
    check(all(not c.startswith("https://api.github.com") for c in _calls_loop[1:]), "(iv) 下载：开关关掉时没有任何 API 请求")

# ---- 9.8 --verify-manifest --line（发版后核对用） ----
def _cli(args):
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        rc = su._verify_manifest_argv(args)
    return rc, buf.getvalue()

with tempfile.TemporaryDirectory() as _d:
    def _dump(name, m):
        p = os.path.join(_d, name)
        with open(p, "w", encoding="utf-8") as f:
            json.dump(m, f)
        return p
    f20, f1x, f1x_nc = _dump("latest-20.json", m20()), _dump("latest-1x.json", m1x()), _dump("latest-1x-nc.json", m1x(channel=None))
    rc, out = _cli(["--verify-manifest", f20, "--line", "2.0"])
    check(rc == 0 and out.splitlines()[0] == "OK" and "channel=2.0" in out and "version=2.0.1" in out
          and "line=2.0" in out and "现行发布密钥" in out,
          f"--verify-manifest --line 2.0：2.0 清单 → 第一行 OK（实际 {rc}：{out.strip()!r}）")
    rc, out = _cli(["--verify-manifest", f20, "--line", "1.x"])
    check(rc == 1 and out.startswith("失败：清单属于另一条产品线") and "要核对的是 1.x 线" in out,
          f"--verify-manifest --line 1.x：2.0 清单 → 失败（实际 {rc}：{out.strip()!r}）")
    rc, out = _cli(["--verify-manifest", f1x, "--line", "1.x"])
    check(rc == 0 and out.splitlines()[0] == "OK" and "channel=1.x" in out, "--verify-manifest --line 1.x：1.x 清单 → OK")
    rc, out = _cli(["--verify-manifest", f1x_nc, "--line", "1.x"])
    check(rc == 0 and out.splitlines()[0] == "OK" and "清单未写，按缺省" in out,
          "--verify-manifest --line 1.x：早期无 channel 的清单 → OK（按缺省 1.x）")
    rc, out = _cli(["--verify-manifest", f1x, "--line", "2.0"])
    check(rc == 1 and "channel=1.x" in out, "--verify-manifest --line 2.0：1.x 清单 → 失败")
    rc, out = _cli(["--verify-manifest", _dump("forged.json", _forged), "--line", "2.0"])
    check(rc == 1 and "不属于 2.0 线" in out, "--verify-manifest --line 2.0：channel 被改成 2.0 的 1.x 清单 → 失败")
    rc, out = _cli(["--verify-manifest", f20])
    check(rc == 0 and out.splitlines()[0] == "OK" and "line=" not in out, "--verify-manifest（不带 --line）：只做字段校验 + 验签（原有行为）")
    rc, out = _cli(["--verify-manifest", f20, "--line", "3.0"])
    check(rc == 1 and "--line 只认" in out, "--verify-manifest --line 3.0：未知产品线 → 失败")
    rc, out = _cli(["--verify-manifest", f20, "--line"])
    check(rc == 1 and "--line 只认" in out, "--verify-manifest --line（缺值）→ 失败，不崩")
    rc, out = _cli(["--verify-manifest", os.path.join(_d, "ghost.json"), "--line", "2.0"])
    check(rc == 1 and "无法读取" in out, "--verify-manifest：文件不存在 → 失败")
    check(_cli(["--something-else", "x"])[0] is None and _cli(["--verify-manifest"])[0] is None,
          "命令行入口：不是这条命令 / 缺路径 → 返回 None")
    _bad = m20()
    _bad["sha256_zip"] = "b" * 64
    rc, out = _cli(["--verify-manifest", _dump("bad.json", _bad), "--line", "2.0"])
    check(rc == 1 and "签名" in out, "--verify-manifest --line：签名不对 → 失败（产品线判断排在验签之后）")
    f_real = _dump("real-151.json", REAL_V151_MANIFEST)
    rc, out = _cli(["--verify-manifest", f_real, "--line", "1.x"])
    check(rc == 0 and out.splitlines()[0] == "OK" and "过渡期信任的旧发布密钥" in out,
          f"--verify-manifest --line 1.x：线上 v1.5.1 真实清单（旧钥签）→ OK 并注明密钥类别（实际 {rc}：{out.strip()!r}）")
    rc, out = _cli(["--verify-manifest", f_real, "--line", "2.0"])
    check(rc == 1 and "另一条产品线" in out, "--verify-manifest --line 2.0：线上 v1.5.1 真实清单 → 失败（属 1.x 线）")

# ---- 9.9 packaging\verify_channels.py（发版后核对两条线）：分类与判断是纯函数；取清单整体打桩 ----
_vc_spec = importlib.util.spec_from_file_location("verify_channels_t", os.path.join(_HERE, "verify_channels.py"))
vc = importlib.util.module_from_spec(_vc_spec)
_vc_spec.loader.exec_module(vc)
check(vc.su is su, "verify_channels：用的是同一份 setup_update（取清单代码与安装器一致）")
check([l[0] for l in vc.LINES] == ["1.x", "2.0"] and vc.LINES[1][2] == "latest-2.0" and vc.LINES[0][2] is None,
      "verify_channels：核对两条线——1.x 看「最新版」，2.0 看 latest-2.0")
def _err(code, message, np=False):
    e = su.UpdateError(code, message)
    e.not_published = np
    return e
st = vc.classify_error(_err("network", "GitHub 上还没有 2.0 线的更新清单（「latest-2.0」版本里找不到 latest.json）…", True), "2.0")
check(st[0] == "未发布" and st[1] == 2, f"verify_channels 分类：全部 404 → 未发布（退出码 2；实际 {st[:2]}）")
st = vc.classify_error(_err("network", "获取更新清单失败…超时"), "2.0")
check(st[0] == "取不到" and st[1] == 3, "verify_channels 分类：普通网络失败 → 取不到（退出码 3，不误报通过）")
st = vc.classify_error(_err("manifest", "…清单属于另一条产品线（channel=2.0，本安装器是 1.x 线），已忽略该清单"), "1.x")
check(st[0] == "不对" and st[1] == 1 and "不能标「最新版」" in st[2],
      f"verify_channels 分类：「最新版」被 2.0 占了 → 不对（退出码 1）+ 处理办法（实际 {st}）")
st = vc.classify_error(_err("manifest", "…清单签名校验失败…"), "1.x")
check(st[0] == "不对" and st[1] == 1 and st[2] == "", "verify_channels 分类：签名不对 → 不对（退出码 1）")
st = vc.classify_error(_err("manifest", "…清单属于另一条产品线（channel=1.x，本安装器是 2.0 线），已忽略该清单"), "2.0")
check(st[0] == "不对" and st[2] == "", "verify_channels 分类：2.0 通道里放的是 1.x 清单 → 不对（没有「最新版」那句提示）")
pr, info = vc.judge("2.0", 2, m20())
check(pr == [] and info["key"] == "current" and info["channel"] == "2.0", "verify_channels 判断：2.0 清单（现行密钥、channel=2.0）→ 通过")
pr, info = vc.judge("2.0", 2, m20(), expect="2.0.0")
check(len(pr) == 1 and "不是预期的 v2.0.0" in pr[0], "verify_channels 判断：通道里的清单不是预期版本 → 不对")
pr, info = vc.judge("1.x", 1, m1x(channel=None))
check(pr == [] and info["channel"].startswith("未写"), "verify_channels 判断：1.x 线早期无 channel 的清单 → 通过")
pr, info = vc.judge("1.x", 1, REAL_V151_MANIFEST)
check(pr == [] and "旧发布密钥" in info["note"], "verify_channels 判断：线上 v1.5.1（旧钥签）→ 通过并注明过渡期密钥")
_unk = m20()
_unk["signature"] = "AAAA"
pr, info = vc.judge("2.0", 2, _unk)
check(any("签名不可信" in p for p in pr), "verify_channels 判断：签名不是任何一把可信密钥 → 不对")
pr, info = vc.judge("1.x", 1, m20())
check(any("不属于 1.x 线" in p for p in pr), "verify_channels 判断：2.0 清单出现在「最新版」→ 不对")
with as_line("2.0"):
    with mock.patch.object(su, "fetch_manifest", lambda **kw: (m1x(), "")):
        res = vc.check_line("1.x", 1, None)
    check(res["state"] == "通过" and res["code"] == 0 and res["info"]["version"] == "1.7.1" and res["url"] == LATEST_1X
          and res["info"]["via"].startswith("直连"),
          f"verify_channels 取清单：切到 1.x 线去取「最新版」，用安装器同一段代码（实际 {res}）")
    def _np_fetch(**kw):
        raise _err("network", "GitHub 上还没有 2.0 线的更新清单（「latest-2.0」版本里找不到 latest.json）。…", True)
    with mock.patch.object(su, "fetch_manifest", _np_fetch):
        res = vc.check_line("2.0", 2, "latest-2.0")
    check(res["state"] == "未发布" and res["code"] == 2 and res["url"] == LATEST_20 and "还没有上传" in res["hint"],
          f"verify_channels 取清单：全部 404 → 如实报「未发布」（实际 {res['state']} {res['code']}）")
    _seen_major = []
    def _rec_fetch(current_version=None, **kw):
        _seen_major.append(current_version)
        raise _err("network", "请求失败：timeout")
    with mock.patch.object(su, "fetch_manifest", _rec_fetch):
        r1 = vc.check_line("1.x", 1, None)
        r2 = vc.check_line("2.0", 2, "latest-2.0")
    check(r1["state"] == "取不到" and r1["code"] == 3 and r2["code"] == 3
          and _seen_major == ["1.999.999", "2.999.999"],
          f"verify_channels 取清单：超时 → 取不到（退出码 3）；比较用的版本取本线最大值（实际 {_seen_major}）")
check(su.PRODUCT_LINE == "1.x" and su.CHANNEL_TAG is None and su.ENABLE_API_FALLBACK is False and su.MANIFEST_URL == LATEST_1X,
      "verify_channels：核对结束后 setup_update 的产品线常量已还原")
_canned = {"1.x": {"line": "1.x", "tag": "最新版", "url": LATEST_1X, "state": "通过", "code": 0,
                   "info": {"version": "1.7.1", "channel": "1.x", "key": "current", "note": "", "via": "直连（或 GitHub API）"}, "logs": []},
           "2.0": {"line": "2.0", "tag": "latest-2.0", "url": LATEST_20, "state": "未发布", "code": 2,
                   "detail": "GitHub 上还没有 2.0 线的更新清单（「latest-2.0」版本里找不到 latest.json）。获取更新清单失败；尝试过的地址：x",
                   "hint": "这条产品线的清单还没有上传（正式版发布前这是预期现象）", "logs": ["获取清单：x"]}}
def _run_main(args):
    buf = io.StringIO()
    with mock.patch.object(vc, "check_line", lambda line, major, tag, expect=None: dict(_canned[line])), \
         contextlib.redirect_stdout(buf):
        rc = vc.main(args)
    return rc, buf.getvalue()
rc, out = _run_main([])
check(rc == 2 and "结论：1.x 通过；2.0 未发布（退出码 2）" in out and "[1.x] 通过" in out and "预期现象" in out,
      f"verify_channels 入口：1.x 通过 + 2.0 未发布 → 退出码 2，如实输出（实际 {rc}：{out.strip()!r}）")
rc, out = _run_main(["--json"])
check(rc == 2 and out.splitlines()[-1].startswith("JSON ") and json.loads(out.splitlines()[-1][5:])["exit"] == 2
      and "logs" not in json.loads(out.splitlines()[-1][5:])["results"][0],
      "verify_channels 入口：--json 末尾一行 JSON（不含日志明细）")
_canned["2.0"] = dict(_canned["1.x"], line="2.0", tag="latest-2.0", url=LATEST_20)
rc, out = _run_main([])
check(rc == 0 and "两条线" not in out and "结论：1.x 通过；2.0 通过（退出码 0）" in out, "verify_channels 入口：两条都通过 → 退出码 0")
_canned["2.0"] = {"line": "2.0", "tag": "latest-2.0", "url": LATEST_20, "state": "不对", "code": 1, "problems": ["清单是 v2.0.0，不是预期的 v2.0.1"], "logs": [],
                  "info": {"version": "2.0.0", "channel": "2.0", "key": "current", "note": "", "via": "直连"}}
rc, out = _run_main([])
check(rc == 1 and "不对：清单是 v2.0.0" in out, "verify_channels 入口：有不对 → 退出码 1，列出问题")
_canned["2.0"] = {"line": "2.0", "tag": "latest-2.0", "url": LATEST_20, "state": "取不到", "code": 3, "detail": "请求失败：timeout", "hint": "", "logs": []}
rc, out = _run_main([])
check(rc == 3 and "[2.0] 取不到" in out and "退出码 3" in out, "verify_channels 入口：有取不到 → 退出码 3（比未发布更严重）")
_canned["1.x"] = {"line": "1.x", "tag": "最新版", "url": LATEST_1X, "state": "未发布", "code": 2, "detail": "…", "hint": "", "logs": []}
rc, out = _run_main([])
check(rc == 3 and "1.x 未发布；2.0 取不到" in out, "verify_channels 入口：取不到（3）优先于未发布（2）")
rc, out = _run_main(["--expect", "2.0:2.0.0"])
check(rc == 3 and "写法应为" in out, "verify_channels 入口：--expect 写法不对 → 退出码 3")
_exp = []
with mock.patch.object(vc, "check_line", lambda line, major, tag, expect=None: _exp.append((line, expect)) or dict(_canned["2.0"], line=line)), \
     contextlib.redirect_stdout(io.StringIO()):
    rc = vc.main(["--expect", "2.0=2.0.0", "--expect", "1.x=1.7.1"])
check(rc == 3 and dict(_exp) == {"1.x": "1.7.1", "2.0": "2.0.0"}, "verify_channels 入口：--expect 按产品线传给核对函数")
# build\verify-channels.ps1：入口把参数转给上面这个脚本并透传退出码（静态核对）
_psw = os.path.join(_HERE, "..", "build", "verify-channels.ps1")
with open(_psw, "rb") as f:
    _psb = f.read()
check(_psb.startswith(b"\xef\xbb\xbf") and b"\r\n" in _psb and b"verify_channels.py" in _psb and b"exit $code" in _psb,
      "build\\verify-channels.ps1：UTF-8 BOM、调用 verify_channels.py、以 Python 的退出码退出")

print("RESULT:", "PASS" if ok else "FAIL")
# 退出码与结果一致（2026-12-09 复核 P3）：只看退出码的自动化 / 回归驱动不能把 RESULT: FAIL 当成通过
raise SystemExit(0 if ok else 1)
