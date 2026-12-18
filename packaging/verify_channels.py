# -*- coding: utf-8 -*-
"""attachlink 更新频道核对（发版后用；只读；会联网取 GitCode / GitHub 上的清单）。

用法：python -X utf8 packaging\\verify_channels.py [--expect 1.x=1.7.1] [--expect 2.0=2.0.0] [--json]
      （平时经 build\\verify-channels.ps1 调用）

两条产品线各核对一遍，取清单走的就是安装器里那段代码（packaging\\setup_update.py：GitCode 直连 → GitHub 兜底 → GitHub API 末位候选），
所以「这里能取到」等于「安装器能取到」：
  1.x 线：GitHub「最新版」里必须有 latest.json，签名可验，属于 1.x 线（channel = 1.x，或早期没有这个字段；
          签过名的 version 主版本号 = 1）。「最新版」不能是 2.0 的版本。
  2.0 线：固定标签 latest-2.0 的版本里必须有 latest.json，签名可验，channel = 2.0，version 主版本号 = 2。

退出码：0 = 两条线都通过
        1 = 有不对（签名、channel、主版本号、「最新版」被 2.0 占了、版本不是预期的）
        2 = 有还没发布的（latest-2.0 还不存在或里面没有清单）——没发版时如实报，不误报通过
        3 = 有取不到的（网络问题等，无法判断）或用法错误
"""
import argparse
import json
import sys
import os

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)
import setup_update as su  # noqa: E402

LINES = (("1.x", 1, None), ("2.0", 2, "latest-2.0"))
# 取清单时用来比较的「当前版本」：取本线里最大的写法，任何本线版本都不会被当成「更新」而触发别的分支
CURRENT_SENTINEL = {1: "1.999.999", 2: "2.999.999"}
_KEYS = ("PRODUCT_LINE", "EXPECTED_MAJOR", "CHANNEL_TAG", "MANIFEST_URL", "MANIFEST_FALLBACK_URL", "ENABLE_API_FALLBACK")


def classify_error(err, line):
    """取清单失败 → (状态, 退出码, 给发布者看的提示)。状态：未发布 / 不对 / 取不到。"""
    not_published = getattr(err, "not_published", False)
    if err.code == "network" and not_published:
        return "未发布", 2, "这条产品线的清单还没有上传（正式版发布前这是预期现象）"
    if err.code == "network":
        return "取不到", 3, "网络问题，无法判断；换个网络再试"
    hint = ""
    if line == "1.x" and "另一条产品线" in err.message and "channel=2.0" in err.message:
        hint = "GitHub「最新版」现在是 2.0 的版本：2.0 的 Release 不能标「最新版」。把它改成不标最新，并把最新的 1.x Release 设为「最新版」"
    return "不对", 1, hint


def judge(line, major, manifest, expect=None):
    """取到清单后的判断 → (问题列表, 说明字典)。问题为空 = 通过。"""
    problems = []
    version = manifest.get("version", "?")
    channel = manifest.get("channel")
    parsed = su.parse_version(version)
    if parsed is None or parsed[0] != major:
        problems.append(f"清单的版本号 v{version} 不属于 {line} 线（主版本号应为 {major}）")
    if expect and version != expect:
        problems.append(f"清单是 v{version}，不是预期的 v{expect}（通道里的清单没有更新）")
    key = su.manifest_signature_key(manifest)
    note = ""
    if key == "legacy":
        note = "签名：过渡期信任的旧发布密钥（v1.5.1 及更早的清单）；下一次发布起应为现行发布密钥"
    elif key is None:
        problems.append("清单签名不可信（既不是现行发布密钥，也不是过渡期信任的旧发布密钥）")
    if channel is None and line != "1.x":
        problems.append("清单没有写 channel")
    info = {
        "version": version,
        "channel": channel if channel is not None else "未写（按缺省 1.x）",
        "key": key,
        "note": note,
    }
    return problems, info


def check_line(line, major, tag, expect=None):
    """核对一条产品线 → 结果字典。临时把 setup_update 切到这条线，用安装器同一段代码取清单，结束时还原。"""
    saved = {k: getattr(su, k) for k in _KEYS}
    logs = []
    su.PRODUCT_LINE, su.EXPECTED_MAJOR, su.CHANNEL_TAG = line, major, tag
    su.MANIFEST_URL = su.channel_manifest_url(tag)
    su.MANIFEST_FALLBACK_URL = su.channel_manifest_url(tag, su.FALLBACK_RELEASE_HOST)
    su.ENABLE_API_FALLBACK = True
    result = {"line": line, "tag": tag or "最新版", "url": su.MANIFEST_URL}
    try:
        manifest, source = su.fetch_manifest(current_version=CURRENT_SENTINEL[major], log=logs.append)
    except su.UpdateError as err:
        state, code, hint = classify_error(err, line)
        result.update(state=state, code=code, detail=err.message, hint=hint, logs=logs)
        return result
    finally:
        for k, v in saved.items():
            setattr(su, k, v)
    problems, info = judge(line, major, manifest, expect)
    info["via"] = source or "直连（GitHub API）"
    result.update(state="通过" if not problems else "不对", code=0 if not problems else 1,
                  problems=problems, info=info, logs=logs)
    return result


def _print(result):
    tag = f"[{result['line']}]"
    print(f"{tag} 清单地址：{result['url']}")
    if result["state"] in ("通过", "不对"):
        info = result["info"]
        print(f"{tag} 取得清单：v{info['version']}（channel = {info['channel']}；{info['via']}）")
        if info["note"]:
            print(f"{tag} {info['note']}")
        if result["state"] == "通过":
            print(f"{tag} 通过")
        else:
            for p in result["problems"]:
                print(f"{tag} 不对：{p}")
    else:
        first = result["detail"].split("；")[0]
        print(f"{tag} {result['state']}：{first}")
        print(f"{tag} 原因（完整）：{result['detail']}")
        if result.get("hint"):
            print(f"{tag} 处理：{result['hint']}")
        for line in result["logs"]:
            print(f"{tag}   {line}")
    return result


def main(argv=None):
    parser = argparse.ArgumentParser(description="attachlink 更新频道核对（发版后用）")
    parser.add_argument("--expect", action="append", default=[], metavar="线=版本",
                        help="要求某条线的清单正是这个版本，例如 2.0=2.0.0（可重复）")
    parser.add_argument("--json", action="store_true", help="末尾再打印一行 JSON 结果")
    args = parser.parse_args(argv)
    expect = {}
    for item in args.expect:
        if "=" not in item or item.split("=", 1)[0] not in ("1.x", "2.0"):
            print(f"--expect 写法应为 1.x=1.7.1 或 2.0=2.0.0（收到 {item!r}）")
            return 3
        expect[item.split("=", 1)[0]] = item.split("=", 1)[1]
    print("AttachLink 更新频道核对（只读；联网取 GitCode / GitHub 上的清单，取法与安装器一致）")
    results = []
    for line, major, tag in LINES:
        results.append(_print(check_line(line, major, tag, expect.get(line))))
    worst = max(r["code"] for r in results)
    summary = "；".join(f"{r['line']} {r['state']}" for r in results)
    print(f"结论：{summary}（退出码 {worst}）")
    if args.json:
        slim = [{k: v for k, v in r.items() if k != "logs"} for r in results]
        print("JSON " + json.dumps({"results": slim, "exit": worst}, ensure_ascii=False))
    return worst


if __name__ == "__main__":
    sys.exit(main())
