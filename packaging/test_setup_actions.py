# setup_actions.py 无头单测：不启动 PowerShell，用假 Runner 模拟各步退出码，核对编排与结果文案
import contextlib
import importlib.util
import io
import os
import queue as _queue
import tempfile
import types
import zipfile
from unittest import mock

# AttachLink 安装器动作层（setup_actions.py）无头单测：不启动 PowerShell，用假 Runner 模拟各步退出码，核对编排与结果文案。
# 用法：python packaging\test_setup_actions.py   期望末行 RESULT: PASS、退出码 0
# 本文件不进安装包：PyInstaller 只打包被 setup_gui.py 导入的模块。

spec = importlib.util.spec_from_file_location("setup_actions", os.path.join(os.path.dirname(os.path.abspath(__file__)), "setup_actions.py"))
sa = importlib.util.module_from_spec(spec); spec.loader.exec_module(sa)

# 全局打桩「卸载收尾清理」：本文件任何一个用例都不真去删 %TEMP% 里的看门狗日志、不清真实的更新临时目录。
# 2026-11-27 实测：下面「卸载成功 → OK」那个用例会走到 _uninstall_cleanup_tmp，把开发机上常驻看门狗的日志删掉
# （文件后半段只有一处局部打桩，没有覆盖到这里）。
_cleanup_calls = []
sa._uninstall_cleanup_tmp = lambda: _cleanup_calls.append(1)

# 全局打桩「安装器副本」两步（v1.7.1）：既有用例不碰真实的 %LOCALAPPDATA%\Programs\AttachLink。
# 文件末尾的专用用例把这两个名字换回真函数（显式传 target_path 打到临时目录），或换成自己的记录器。
_real_install_copy, _real_uninstall_copy = sa.install_installer_copy, sa.uninstall_installer_copy
sa.install_installer_copy = lambda outq, *a, **k: {"ok": True, "status": "not-frozen", "path": "", "message": ""}
sa.uninstall_installer_copy = lambda outq, *a, **k: {"ok": True, "status": "absent", "path": "", "message": "本机没有安装器副本"}

# 全局打桩「安装前检查」三个入口（v1.7.1，R9）：既有用例调用真的 install_all 时不去读真实的注册表 / 计划任务 / 记录器状态。
# 文件末尾 (m) 节把这三个名字换回真函数（全部打到临时目录 + 假注册表 / 假计划任务），或换成自己的记录器。
_real_pre_check, _real_pre_cleanup, _real_post_verify = sa.preinstall_check, sa.preinstall_cleanup, sa.postinstall_verify
sa.preinstall_check = lambda outq, probe=None: {"found": {}, "notes": [], "recorder": ("none", "")}
sa.preinstall_cleanup = lambda outq, info: []
sa.postinstall_verify = lambda outq, info, machine_deployed=True: {"lines": [], "core": 0, "soft": 0, "machine_pending": False}

# 2026-12-09 守卫：整套测试任何时候都不得动开发机上真实的 Re-Filing 目录与开始菜单快捷方式。
# 当天实测：(m) 节把安装前检查三个入口换回真函数之后，文件末尾 n.4 跑真的 install_all，安装前清理把本机
# 2.0 版留下的 Re-Filing 目录和快捷方式真删掉了（每跑一次这套单测删一次）。这里按「解析出来的真实路径」拦截：
# 不论目录在不在，只要目标就是真实的那个位置就报错并记一笔，整套结束时判 FAIL。打到临时目录的用例照常走真函数。
_REAL_RF_DIR = os.path.normcase(os.path.abspath(sa.refiling_legacy_dir()))
_REAL_RF_LNK = os.path.normcase(os.path.abspath(os.path.join(sa._start_menu_programs_dir(), sa.REFILING_SHORTCUT_NAME)))
_rf_guard_hits = []
_real_remove_legacy_refiling = sa.remove_legacy_refiling


def _guarded_remove_legacy_refiling(outq, target_dir=None, programs_dir=None):
    tdir = sa.refiling_legacy_dir() if target_dir is None else target_dir
    pdir = sa._start_menu_programs_dir() if programs_dir is None else programs_dir
    lnk = os.path.join(pdir, sa.REFILING_SHORTCUT_NAME)
    if (os.path.normcase(os.path.abspath(tdir)) == _REAL_RF_DIR
            or os.path.normcase(os.path.abspath(lnk)) == _REAL_RF_LNK):
        _rf_guard_hits.append(tdir)
        raise AssertionError("测试试图动开发机上真实的 Re-Filing（%s）；这个用例必须打到临时目录" % tdir)
    return _real_remove_legacy_refiling(outq, target_dir, programs_dir)


sa.remove_legacy_refiling = _guarded_remove_legacy_refiling

# 2026-12-08 S6：整套测试期间把安装器日志重定向到临时目录——run_cli / handle_update_handoff 等用例
# 不再往真实的 %TEMP%\AttachLinkSetup.log 追加内容；文件末尾的守卫会核对真实日志前后未被改动。
_ISOLATED_LOG_DIR = tempfile.mkdtemp(prefix="AttachLinkSetup-test-logs-")
_REAL_LOG_FILE_PATH = sa.log_file_path
sa.log_file_path = lambda: os.path.join(_ISOLATED_LOG_DIR, "AttachLinkSetup.log")

def _log_state():
    """真实安装器日志的（存在, 大小, mtime）；读不到就记不存在"""
    try:
        st = os.stat(_REAL_LOG_FILE_PATH())
        return (True, st.st_size, st.st_mtime)
    except OSError:
        return (False, 0, 0.0)
_LOG_GUARD_BEFORE = _log_state()

class Q:
    def __init__(self): self.lines = []
    def put(self, x): self.lines.append(x)

ok = True
def check(cond, label):
    global ok
    print(("pass: " if cond else "FAIL: ") + label)
    if not cond: ok = False

def with_codes(codes):
    """让 Runner.run / run_elevated 依次返回 codes（Standard 用户级在前，Elevated 机器级在后）"""
    seq = {"run": iter([c for k, c in codes if k == "S"]), "run_elevated": iter([c for k, c in codes if k == "E"])}
    class FakeRunner:
        def __init__(self, outq): pass
        def run(self, args, cwd): return next(seq["run"])
        def run_elevated(self, target): return next(seq["run_elevated"])
    return FakeRunner

def run(action, codes, label=""):
    q = Q(); real = sa.Runner; sa.Runner = with_codes(codes)
    try: return sa.safe(action, q), q
    finally: sa.Runner = real

r, q = run(sa.install_all, [("S", 0), ("E", 0)])
check(r.kind == sa.OK and r.code == 0, "一键安装 两步成功 → OK / 0")
check("［1/2］" in "".join(map(str, q.lines)) and "［2/2］" in "".join(map(str, q.lines)), "一键安装 日志带 [1/2] [2/2] 步骤标题")
check("重新打开 Excel（及鼎信诺）" in r.dialog_text("X"), "一键安装成功文案")

r, q = run(sa.install_all, [("S", 2)])
check(r.kind == sa.FAIL and r.code == 2 and r.hint == sa._HINTS[2] and "WPS" in r.hint,
      "第一步 Excel / WPS 在运行 → FAIL / 2，带原因提示（点名 WPS）")
check(not any("［2/2］" in str(x) for x in q.lines), "第一步失败不继续第二步")

# 2026-12-08 oracle T2 + 评审会 A：退出码 2（Excel / WPS 在运行、什么都没做）→ 如实说「未执行」，不再笼统说「安装失败」
# 2026-12-08 修复轮独立复核：脚本拦的是所有带主窗口的 WPS 进程（整合模式下文字 / 演示 / 表格都在 wps.exe 里，
# 分不出来），标题、正文、原因提示要与它同口径——别让开着 WPS 文字的用户只关了表格、反复失败又看不出原因
r, q = run(sa.standard_install, [("S", 2)])
check(r.kind == sa.FAIL and r.code == 2 and r.title == "加载项安装未执行：Excel / WPS（表格、文字、演示）正在运行"
      and "本次安装没有执行，已安装的内容未做任何改动" in r.body and r.hint == sa._HINTS[2]
      and "WPS（表格、文字、演示" in r.hint and "表格、文字、演示都算" in r.body,
      "standard_install 退出码 2 → 「安装未执行：Excel / WPS（表格、文字、演示）正在运行」，正文写明没有改动")
r, q = run(sa.standard_install, [("S", 3)])
check(r.kind == sa.FAIL and r.code == 3 and r.title == "加载项安装失败（退出码 3）" and r.hint == sa._HINTS.get(3, ""),
      "standard_install 退出码 3 → 仍是通用失败文案「加载项安装失败（退出码 3）」")

# 2026-12-08：一键安装中途状态说明——用户级刚换成新版本、机器级（鼎信诺环境）还是旧版 / 不完整时，上面
# build\install.ps1 打印的「⚠ …请再点一次「一键安装」…」提示块是中途状态，紧接着补一行说明「下一步［2/2］会自动
# 同步」；全新安装 / 同版本覆盖不提示，判定自身出错也不提示。判定走真逻辑（临时目录冒充机器级 + 包内 payload）。
_STALE_NOTE = ("[安装检查] 说明：上面带「⚠」的那段是一键安装中途的状态——用户级刚换成新版本，鼎信诺环境（机器级）"
               "还是原来的；下一步「" + sa._STEP2_LABEL + "」会自动同步，不需要另外再点「一键安装」。")

def _wb(data, path):
    with open(path, "wb") as f:
        f.write(data)

def _stale_dirs(m_xlam=None, m_watchdog=None, m_launcher=None,
                p_xlam=b"PKG-XLAM", p_watchdog=b"PKG-WD", p_launcher=b"PKG-LN"):
    """造一套临时「机器级部署目录 + 包内 payload 目录」，返回 (mdir, pdir)；参数为 None 表示不写该文件"""
    mdir = tempfile.mkdtemp(prefix="AttachLink-stale-machine-")
    pdir = tempfile.mkdtemp(prefix="AttachLink-stale-payload-")
    os.makedirs(os.path.join(pdir, "dist"))
    os.makedirs(os.path.join(pdir, "scripts"))
    _wb(p_xlam, os.path.join(pdir, "dist", "AttachLink.xlam"))
    _wb(p_watchdog, os.path.join(pdir, "scripts", "watchdog.ps1"))
    _wb(p_launcher, os.path.join(pdir, "dist", "AttachLink.WatchdogLauncher.exe"))
    if m_xlam is not None: _wb(m_xlam, os.path.join(mdir, "AttachLink.xlam"))
    if m_watchdog is not None: _wb(m_watchdog, os.path.join(mdir, "watchdog.ps1"))
    if m_launcher is not None: _wb(m_launcher, os.path.join(mdir, "AttachLink.WatchdogLauncher.exe"))
    return mdir, pdir

def _run_install_with_dirs(mdir, pdir):
    """打桩 health_check / testkit_start（既有全局桩已覆盖 preinstall_* 与 postinstall_verify），跑 install_all"""
    with mock.patch.object(sa, "_machine_dir", lambda: mdir), \
         mock.patch.object(sa, "payload_dir", lambda: pdir), \
         mock.patch.object(sa, "health_check", lambda outq, **k: sa.ActionResult(sa.OK, 0, "健康检查：0 项异常", "")), \
         mock.patch.object(sa, "testkit_start", lambda outq: ""):
        return run(sa.install_all, [("S", 0), ("E", 0)])

mdir, pdir = _stale_dirs(m_xlam=b"OLD-XLAM")   # 机器级 xlam 与包内不同
r, q = _run_install_with_dirs(mdir, pdir)
_txt = [str(x) for x in q.lines]
_i12 = next(i for i, t in enumerate(_txt) if "［1/2］" in t)
_i22 = next(i for i, t in enumerate(_txt) if "［2/2］" in t and "中途的状态" not in t)
check(r.kind == sa.OK and r.code == 0, "中途状态说明 判定命中 → 安装照常完成 OK / 0")
check(any(t.strip() == _STALE_NOTE for t in _txt), "中途状态说明 机器级 xlam 与包内不同 → 输出说明行（全文一致）")
_inote = next(i for i, t in enumerate(_txt) if t.strip() == _STALE_NOTE)
check(_i12 < _inote < _i22, "中途状态说明 位置在「［1/2］…」之后、「［2/2］…」之前")

mdir, pdir = _stale_dirs()                     # 机器级什么都没有（全新安装）
r, q = _run_install_with_dirs(mdir, pdir)
check(r.kind == sa.OK and not any("一键安装中途的状态" in str(x) for x in q.lines),
      "中途状态说明 全新安装（机器级没有 xlam）→ 不输出")

mdir, pdir = _stale_dirs(m_xlam=b"PKG-XLAM", m_watchdog=b"PKG-WD", m_launcher=b"PKG-LN")   # 同版本覆盖
r, q = _run_install_with_dirs(mdir, pdir)
check(r.kind == sa.OK and not any("一键安装中途的状态" in str(x) for x in q.lines),
      "中途状态说明 机器级与包内完全一致（同版本覆盖）→ 不输出")

mdir, pdir = _stale_dirs(m_xlam=b"PKG-XLAM")   # xlam 一致但缺看门狗
r, q = _run_install_with_dirs(mdir, pdir)
check(r.kind == sa.OK and any(t.strip() == _STALE_NOTE for t in [str(x) for x in q.lines]),
      "中途状态说明 机器级有 xlam 但缺 watchdog.ps1 → 输出说明行")

mdir, pdir = _stale_dirs(m_xlam=b"OLD-XLAM")   # 判定自身抛异常 → 不提示、安装照常
with mock.patch.object(sa, "_machine_dir", lambda: (_ for _ in ()).throw(RuntimeError("判定炸了"))), \
     mock.patch.object(sa, "payload_dir", lambda: pdir), \
     mock.patch.object(sa, "health_check", lambda outq, **k: sa.ActionResult(sa.OK, 0, "健康检查：0 项异常", "")), \
     mock.patch.object(sa, "testkit_start", lambda outq: ""):
    r, q = run(sa.install_all, [("S", 0), ("E", 0)])
check(r.kind == sa.OK and r.code == 0 and not any("一键安装中途的状态" in str(x) for x in q.lines),
      "中途状态说明 判定自身抛异常 → 照常完成、不输出、不报错")


r, q = run(sa.install_all, [("S", 0), ("E", 1223)])
check(r.kind == sa.PARTIAL and r.code == 1223, "第二步 UAC 取消 → PARTIAL / 1223")
check("不使用鼎信诺的同事" in r.dialog_text("日志位置"), "UAC 取消文案区分两类同事")

r, q = run(sa.install_all, [("S", 0), ("E", 5)])
check(r.kind == sa.PARTIAL and r.code == 5, "第二步其他失败 → PARTIAL / 5")

r, q = run(sa.standard_install, [("S", 0)])
check("一键安装" in r.dialog_text("X") and "更多选项" not in r.dialog_text("X"), "仅安装加载项成功文案：指向「一键安装」，且不再提单独部署")

r, q = run(sa.deploy_elevated, [("E", 1223)])
check(r.kind == sa.FAIL and r.code == 1223 and "授权被取消" in r.title, "单独部署 UAC 取消 → FAIL / 1223")

r, q = run(sa.uninstall, [("S", 8)])
check(r.kind == sa.FAIL and r.code == 8, "卸载 exit 8 → FAIL / 8")
r, q = run(sa.uninstall, [("S", 9)])
check(r.kind == sa.FAIL and r.code == 9 and "加载项列表" in r.title, "卸载 exit 9 → FAIL / 9")
r, q = run(sa.uninstall, [("S", 0)])
check(r.kind == sa.OK, "卸载成功 → OK")

def boom(outq): raise RuntimeError("模拟异常")
r = sa.safe(boom, Q())
check(r.kind == sa.FAIL and r.code == 1 and "模拟异常" in r.body, "safe() 把异常转成 FAIL / 1")

check(set(sa.CLI_ACTIONS) == {"/install-all", "/install", "/deploy-elevated", "/uninstall", "/uninstall-elevated", "/healthcheck"}, "静默参数表完整（含 /healthcheck）")

# 版本读取（回归：VERSION_FILE 曾被重复拼接成 payload\payload\VERSION.txt，发布包显示「未知版本」）
with tempfile.TemporaryDirectory() as d:
    os.makedirs(os.path.join(d, "payload"))
    with open(os.path.join(d, "payload", "VERSION.txt"), "w", encoding="utf-8") as fh:
        fh.write("9.9.9\n")
    real_payload_dir = sa.payload_dir
    sa.payload_dir = lambda: os.path.join(d, "payload")
    try:
        check(sa.read_version() == "9.9.9", "read_version：在 payload_dir() 下直接读 VERSION.txt")
        with contextlib.redirect_stdout(io.StringIO()):
            check(sa.selfcheck() == 3, "selfcheck：载荷齐全但缺 VERSION.txt 之外的文件时返回 3（临时目录无载荷）")
            for n in ["dist\\AttachLink.xlam", "scripts\\setup.ps1", "scripts\\watchdog.ps1", "dist\\AttachLink.WatchdogLauncher.exe",
                      "dist\\AttachLink.Watchdog.exe", "build\\install.ps1", "build\\install-elevated.ps1", "run-elevated.ps1", "elevated-capture.ps1"]:
                os.makedirs(os.path.dirname(os.path.join(d, "payload", n)), exist_ok=True)
                open(os.path.join(d, "payload", n), "w").close()
            with contextlib.redirect_stdout(io.StringIO()):
                check(sa.selfcheck() == 3, "selfcheck：缺第 11 个文件 scripts\\healthcheck.ps1 → 3")
            open(os.path.join(d, "payload", "scripts", "healthcheck.ps1"), "w").close()
            with contextlib.redirect_stdout(io.StringIO()):
                check(sa.selfcheck() == 0, "selfcheck：11 个载荷齐全且版本可读 → 0")
            os.remove(os.path.join(d, "payload", "dist", "AttachLink.WatchdogLauncher.exe"))
            buf_miss = io.StringIO()
            with contextlib.redirect_stdout(buf_miss):
                check(sa.selfcheck() == 3, "selfcheck：缺 dist\\AttachLink.WatchdogLauncher.exe → 3")
            check("缺失" in buf_miss.getvalue() and "dist\\AttachLink.WatchdogLauncher.exe" in buf_miss.getvalue(),
                  "selfcheck：缺启动器 exe 时缺失清单报出该文件名")
            open(os.path.join(d, "payload", "dist", "AttachLink.WatchdogLauncher.exe"), "w").close()
            os.remove(os.path.join(d, "payload", "dist", "AttachLink.Watchdog.exe"))
            buf_miss_wd = io.StringIO()
            with contextlib.redirect_stdout(buf_miss_wd):
                check(sa.selfcheck() == 3, "selfcheck：缺 dist\\AttachLink.Watchdog.exe → 3")
            check("缺失" in buf_miss_wd.getvalue() and "dist\\AttachLink.Watchdog.exe" in buf_miss_wd.getvalue(),
                  "selfcheck：缺 .NET 看门狗 exe 时缺失清单报出该文件名")
            open(os.path.join(d, "payload", "dist", "AttachLink.Watchdog.exe"), "w").close()
            open(os.path.join(d, "payload", "VERSION.txt"), "w").close()   # 版本文件变空
            with contextlib.redirect_stdout(io.StringIO()):
                check(sa.selfcheck() == 3, "selfcheck：VERSION.txt 为空 → 3（不再静默显示未知版本）")
    finally:
        sa.payload_dir = real_payload_dir

# run_cli 的纯逻辑分支（不触发安装）：未知参数 → 1
with contextlib.redirect_stdout(io.StringIO()):
    check(sa.run_cli("/no-such-mode") == 1, "未知静默参数 → 1")

# =====================================================================
# 健康检查（v1.5.0）：协议行解析、kind 映射、install_all 自动合并、CLI 透传（全部打桩，不跑真脚本）
# =====================================================================

HC_FAIL_LINES = [
    "HC\tuser.file\tok\t用户级加载项文件在位（C:\\Users\\u\\AppData\\Roaming\\Microsoft\\AddIns\\AttachLink.xlam）",
    "HC\tmachine.deploy\tok\t机器级看门狗已部署（计划任务 + Program Files 目录均在位）",
    "HC\tmachine.heartbeat\tfail\t看门狗可能未运行：日志 300 秒未刷新",
    "HCHINT\tmachine.heartbeat\t确认没有安全软件禁用任务 → 管理员 PowerShell 执行 Start-ScheduledTask",
    "HC\tmachine.conf\tinfo\t父进程白名单生效中：sjp7.exe（仅附着这些进程拉起的 Excel）",
    "HC\tSUMMARY\tok=2 warn=0 fail=1 skip=0 info=1",
]
HC_OK_LINES = [
    "HC\tuser.file\tok\t用户级加载项文件在位",
    "HC\tmachine.deploy\tskip\t未部署机器级看门狗——不使用鼎信诺（管理员运行）时属正常",
    "HC\tmachine.heartbeat\tskip\t未部署机器级看门狗——不使用鼎信诺（管理员运行）时属正常",
    "HC\tmachine.task\tskip\t未部署机器级看门狗——不使用鼎信诺（管理员运行）时属正常",
    "HC\tSUMMARY\tok=1 warn=0 fail=0 skip=3 info=0",
]
HC_WARN_LINES = [
    "HC\tuser.version\twarn\t用户级副本与安装包版本不一致（前 16 位 abc 与 def），请重新安装",
    "HCHINT\tuser.version\t点「一键安装」覆盖安装即可同步版本",
    "HC\tSUMMARY\tok=0 warn=1 fail=0 skip=0 info=0",
]


def with_install_and_hc(step_codes, hc_lines=None, hc_code=0):
    """打桩 Runner：healthcheck.ps1 的调用推送 hc_lines 并返回 hc_code；其余 run / run_elevated 依次返回 step_codes。
    返回 (FakeRunner 类, hc_args 字典)——hc_args["args"] 记录了健康检查收到的命令行参数。"""
    steps = iter(step_codes)
    hc_args = {}

    class FakeRunner:
        def __init__(self, outq): self.outq = outq
        def run(self, args, cwd):
            if any("healthcheck.ps1" in str(a) for a in args):
                hc_args["args"] = [str(a) for a in args]
                for ln in (hc_lines if hc_lines is not None else []):
                    self.outq.put(ln)
                return hc_code
            return next(steps)
        def run_elevated(self, target): return next(steps)
    return FakeRunner, hc_args


def run_patched(action, fake_runner):
    q = Q(); real = sa.Runner; sa.Runner = fake_runner
    try: return sa.safe(action, q), q
    finally: sa.Runner = real

# --- 协议行解析：条目提取 + 状态计数 + HCHINT 回填 + 非协议行忽略 + BOM 容忍 ---
items, summary = sa._parse_hc_lines(HC_FAIL_LINES)
check(len(items) == 4 and summary == {"ok": 2, "warn": 0, "fail": 1, "skip": 0, "info": 1}, "协议行解析：条目数与状态计数")
check(items[2]["id"] == "machine.heartbeat" and items[2]["hint"].startswith("确认没有安全软件"), "协议行解析：HCHINT 回填到同 id 条目")
items2, summary2 = sa._parse_hc_lines(["\ufeffHC\tuser.file\tok\t首行带 BOM", "垃圾行", "", "$ healthcheck ..."])
check(len(items2) == 1 and items2[0]["status"] == "ok" and summary2 is None, "协议行解析：BOM 行可解析、非协议行忽略、无 SUMMARY → None")

# --- health_check 三种 kind 映射 ---
fake, _ = with_install_and_hc([], HC_FAIL_LINES, 10)
r, q = run_patched(sa.health_check, fake)
check(r.kind == sa.FAIL and r.code == 10 and r.title == "健康检查：1 项异常", "health_check：有 fail → FAIL / 10 /「健康检查：1 项异常」")
check(r.hint == "确认没有安全软件禁用任务 → 管理员 PowerShell 执行 Start-ScheduledTask", "health_check：hint=第一个 fail 项的处置提示")
check(r.body.splitlines()[0].startswith("通过 2 项，需留意 0 项，异常 1 项，跳过 0 项"), "health_check：body 首行是汇总")
check(any(l.startswith("· machine.heartbeat") and "Start-ScheduledTask" in l for l in r.body.splitlines()), "health_check：body 每个 fail 一行（消息+处置提示）")
joined = "".join(map(str, q.lines))
check("【通过】user.file" in joined and "【异常】machine.heartbeat" in joined and "【信息】machine.conf" in joined, "health_check：人读行带【通过】【异常】【信息】前缀（info 也推）")
check("【异常】  ↳ 确认没有安全软件" in joined, "health_check：处置提示以「↳」跟随同前缀推送")
check("[健康检查] 健康检查：1 项异常；退出码 10" in joined, "health_check：末尾记一条结论+退出码")

fake, _ = with_install_and_hc([], HC_WARN_LINES, 0)
r, _ = run_patched(sa.health_check, fake)
check(r.kind == sa.PARTIAL and r.code == 0 and r.title == "健康检查：1 项需留意", "health_check：只有 warn → PARTIAL / 0 /「健康检查：1 项需留意」")

fake, _ = with_install_and_hc([], HC_OK_LINES, 0)
r, _ = run_patched(sa.health_check, fake)
check(r.kind == sa.OK and r.code == 0 and r.title == "健康检查：全部正常", "health_check：机器级整组 skip 不计入 warn/fail → OK / 全部正常")
check(r.hint is None and "需留意 0 项，异常 0 项" in r.body.splitlines()[0], "health_check：全过时 hint=None、汇总计数正确")

fake, _ = with_install_and_hc([], ["HC\tscript\tfail\t健康检查脚本自身出错：boom", "HC\tSUMMARY\tok=0 warn=0 fail=1 skip=0 info=0"], 1)
r, _ = run_patched(sa.health_check, fake)
check(r.kind == sa.FAIL and r.code == 1 and "boom" in r.body, "health_check：脚本自身出错 → FAIL / 1（非致命，只记一行）")

fake, hc_args = with_install_and_hc([], HC_OK_LINES, 0)
r, _ = run_patched(lambda outq: sa.health_check(outq, heartbeat_wait_s=7), fake)
check("-HeartbeatWaitSeconds" in hc_args["args"] and hc_args["args"][hc_args["args"].index("-HeartbeatWaitSeconds") + 1] == "7"
      and "-PayloadDir" in hc_args["args"], "health_check：命令行带 -PayloadDir 与 -HeartbeatWaitSeconds（透传参数）")

fake, _ = with_install_and_hc([], ["$ healthcheck.ps1 ...", "输出完全不像协议"], 1)
r, _ = run_patched(sa.health_check, fake)
check(r.kind == sa.FAIL and r.code == 1 and r.title == "健康检查：未获得结果", "health_check：输出不可解析 → FAIL / 1 / 未获得结果")

# --- install_all：第二步之后自动健康检查并合并 ---
fake, hc_args = with_install_and_hc([0, 0], HC_FAIL_LINES, 10)
r, q = run_patched(sa.install_all, fake)
check(r.kind == sa.PARTIAL and r.code == 0, "install_all：两步成功+健康 fail → OK 降级 PARTIAL，退出码不变（0）")
check(r.title == "安装完成，但健康检查发现 1 项异常", "install_all：降级标题「安装完成，但健康检查发现 N 项异常」")
check("■ 健康检查：发现 1 项异常（详情见日志，可点「健康检查」重新查看）" in r.body, "install_all：body 末尾追加 ■ 健康检查行")
check(hc_args["args"][hc_args["args"].index("-HeartbeatWaitSeconds") + 1] == "15", "install_all：自动健康检查等待 15 秒心跳")
check("【异常】machine.heartbeat" in "".join(map(str, q.lines)), "install_all：健康检查人读行进界面日志")

fake, _ = with_install_and_hc([0, 1223], HC_FAIL_LINES, 10)
r, _ = run_patched(sa.install_all, fake)
check(r.kind == sa.PARTIAL and r.code == 1223 and r.title == "加载项已安装，鼎信诺环境未部署", "install_all：UAC 取消+健康 fail → 仍 PARTIAL / 1223，标题保持")
check("■ 健康检查：发现 1 项异常" in r.body, "install_all：PARTIAL 的 body 也追加健康检查行")

fake, hc_args = with_install_and_hc([2], HC_FAIL_LINES, 10)
r, _ = run_patched(sa.install_all, fake)
check(r.kind == sa.FAIL and r.code == 2 and "args" not in hc_args, "install_all：第一步失败 → 直接返回，不跑健康检查")

fake, _ = with_install_and_hc([0, 0], HC_OK_LINES, 0)
r, _ = run_patched(sa.install_all, fake)
check(r.kind == sa.OK and r.code == 0 and r.title == "一键安装完成" and "■ 健康检查" not in r.body, "install_all：健康全过（含机器级 skip）→ 保持 OK，body 不追加")

fake, _ = with_install_and_hc([0, 0], HC_WARN_LINES, 0)
r, _ = run_patched(sa.install_all, fake)
# NB-5：README 承诺「有需留意 / 异常项时结果会列出」→ 只有 warn 时不降级、退出码不变，但结论必须并进正文
check(r.kind == sa.OK and r.code == 0 and r.title == "一键安装完成", "install_all：健康只有 warn → 保持 OK / 0（不降级）")
check("■ 健康检查：1 项需留意" in r.body and "· user.version" in r.body and "点「一键安装」覆盖安装即可同步版本" in r.body,
      "install_all：健康只有 warn → 正文追加「■ 健康检查：N 项需留意：· id 消息（处置：提示）」")

def hc_boom(outq, heartbeat_wait_s=0): raise RuntimeError("hc boom")
real_hc = sa.health_check; sa.health_check = hc_boom
fake, _ = with_install_and_hc([0, 0], None, 0)
try:
    r, q = run_patched(sa.install_all, fake)
finally:
    sa.health_check = real_hc
check(r.kind == sa.OK and r.code == 0 and r.title == "一键安装完成", "install_all：健康检查自身出错 → 只记一行，安装结果与退出码不受影响")
check(any("健康检查" in str(x) and "出错" in str(x) for x in q.lines), "install_all：健康检查出错留了日志行")

# --- run_cli /healthcheck：退出码透传 + 日志快照（打桩，不写真实日志文件） ---
saved = {}
real_runner, real_append, real_save = sa.Runner, sa.append_log_file, sa.save_log_beside_exe
sa.append_log_file = lambda text: None
sa.save_log_beside_exe = lambda text, note="", **kw: saved.setdefault("called", True)   # **kw：run_cli 现在会传 target_dir=（交接模式）
fake, _ = with_install_and_hc([], HC_FAIL_LINES, 10)
sa.Runner = fake
try:
    with contextlib.redirect_stdout(io.StringIO()):
        rc = sa.run_cli("/healthcheck")
finally:
    sa.Runner, sa.append_log_file, sa.save_log_beside_exe = real_runner, real_append, real_save
check(rc == 10, "run_cli /healthcheck：退出码透传（脚本 10 → CLI 10）")
check(saved.get("called"), "run_cli /healthcheck：日志快照另存到 exe 旁被调用")



# ---------------- v1.4.5：检查更新 / 一键更新 ----------------
import sys as _sys
from unittest import mock

_su = sa.setup_update  # setup_actions 实际引用的更新模块对象（打桩要打在它身上）

def patch_update(fetch=None, run_update=None, replace=None):
    """给 setup_update 打桩（fetch_manifest / run_update / replace_old_exe），返回还原用的列表"""
    patches = []
    if fetch is not None:
        patches.append(mock.patch.object(_su, "fetch_manifest", fetch))
    if run_update is not None:
        patches.append(mock.patch.object(_su, "run_update", run_update))
    if replace is not None:
        patches.append(mock.patch.object(_su, "replace_old_exe", replace))
    return [p for p in [pm.__enter__() for pm in patches]], patches

def unpatch(entered, managers):
    for pm in managers:
        pm.__exit__(None, None, None)

MANIFEST_OK = {"version": "1.5.0", "url": "https://github.com/jasonisbrave/attachlink/releases/download/v1.5.0/AttachLink-1.5.0.zip",
               "sha256_zip": "a" * 64, "sha256_exe": "b" * 64, "size_zip": 100}

# check_update：有新版本 → PARTIAL / 20 + 固定格式的一行提示
entered, mgrs = patch_update(fetch=lambda mirror=None, log=print, manifest_url=None, current_version=None: (MANIFEST_OK, ""))
try:
    with mock.patch.object(sa, "read_version", lambda: "1.4.4"):
        r, q = run(lambda q: sa.check_update(q), [])
finally:
    unpatch(entered, mgrs)
check(r.kind == sa.PARTIAL and r.code == 20 and r.title == "发现新版本 v1.5.0",
      "check_update：有新版本 → PARTIAL / 20 / 发现新版本标题")
check(r.hint == "点「一键更新」即可自动下载并安装", "check_update：hint 指向一键更新")
check(any(str(x).strip() == "检查更新：最新 v1.5.0（当前 v1.4.4）" for x in q.lines),
      "check_update：日志含「检查更新：最新 vX（当前 vY）」固定行")
check(not any(str(x).startswith("发布说明：") for x in q.lines) and "发布说明" not in r.body,
      "check_update：清单没有 notes_url 时不输出发布说明行")
# 清单带 notes_url：body 与日志各带一行「发布说明：<地址>」（界面据此显示链接）
NOTES = "https://github.com/jasonisbrave/attachlink/releases/tag/v1.5.0"
entered, mgrs = patch_update(fetch=lambda mirror=None, log=print, manifest_url=None, current_version=None: (dict(MANIFEST_OK, notes_url=NOTES), ""))
try:
    with mock.patch.object(sa, "read_version", lambda: "1.4.4"):
        r, q = run(lambda q: sa.check_update(q), [])
finally:
    unpatch(entered, mgrs)
check(("\n发布说明：" + NOTES) in r.body and any(str(x).strip() == "发布说明：" + NOTES for x in q.lines),
      "check_update：清单带 notes_url → body 与日志各一行「发布说明：<地址>」")

# check_update：当前版本号读不出（parse_version 失败）→ 如实报失败，不说「已是最新」（2026-12-08 oracle S2）
class _FetchMustNot:
    def __init__(self): self.calls = []
    def __call__(self, *a, **kw):
        self.calls.append((a, kw))
        raise AssertionError("fetch_manifest 不应被调用")
_fetch_rec = _FetchMustNot()
entered, mgrs = patch_update(fetch=_fetch_rec)
try:
    with mock.patch.object(sa, "read_version", lambda: "未知版本"):
        r, q = run(lambda q: sa.check_update(q), [])
finally:
    unpatch(entered, mgrs)
check(r.kind == sa.FAIL and r.code == 21 and r.title == "检查更新失败"
      and "读不出当前安装的版本号" in r.body and "已是最新版本" not in r.body and r.hint == sa._HINTS[21],
      "check_update：版本号读不出 → FAIL / 21「检查更新失败」，不说「已是最新」")
check(_fetch_rec.calls == [], "check_update：版本号读不出 → 根本不联网（fetch_manifest 未被调用）")
check(any("读不出当前安装的版本号" in str(x) for x in q.lines), "check_update：版本号读不出 → 原因写进日志")
# 对照：版本号正常 + 清单同版本 → 仍是「已是最新版本」/ OK / 0
entered, mgrs = patch_update(fetch=lambda mirror=None, log=print, manifest_url=None, current_version=None: (MANIFEST_OK, ""))
try:
    with mock.patch.object(sa, "read_version", lambda: "1.5.0"):
        r, q = run(lambda q: sa.check_update(q), [])
finally:
    unpatch(entered, mgrs)
check(r.kind == sa.OK and r.code == 0 and r.title == "已是最新版本",
      "check_update：版本号正常 + 清单同版本 → 仍是 OK / 0「已是最新版本」")

# (GLM-R1 + GLM-R3) 清单说没有新版本、已装的加载项字节不同时，先分清「已装的是不是本安装器这条产品线」：
# 夹具在临时目录里现造一份最小 xlam（zip 只含 xl/vbaProject.bin），不依赖真实 dist\
def _make_xlam(path, marker=True, salt=b""):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    blob = (b"ID=\"{00000000-0000-0000-0000-000000000000}\"\r\nModule=AttachLinkCellRef\r\n" if marker
            else b"ID=\"{00000000-0000-0000-0000-000000000000}\"\r\nModule=AttachLinkCore\r\n") + salt
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("xl/vbaProject.bin", blob)
    return path

def _run_check_with_installed(make_installed, manifest_version="1.4.4", notes_url=None):
    """在临时 payload / 用户级加载项下跑一次 check_update（清单版本默认 1.4.4 = 没有新版本），返回 (结果, 输出)"""
    with tempfile.TemporaryDirectory() as d:
        ref = os.path.join(d, "payload", "dist", "AttachLink.xlam")
        _make_xlam(ref, marker=True)
        user = make_installed(os.path.join(d, "user", "AttachLink.xlam"))
        empty = os.path.join(d, "machine")
        os.makedirs(empty, exist_ok=True)
        saved = (sa.payload_dir, sa._user_addin_path, sa._machine_dir)
        sa.payload_dir = lambda: os.path.join(d, "payload")
        sa._user_addin_path = lambda: user
        sa._machine_dir = lambda: empty
        manifest = dict(MANIFEST_OK, version=manifest_version)
        if notes_url:
            manifest["notes_url"] = notes_url
        try:
            entered, mgrs = patch_update(
                fetch=lambda mirror=None, log=print, manifest_url=None, current_version=None:
                (manifest, ""))
            try:
                with mock.patch.object(sa, "read_version", lambda: "1.4.4"):
                    return run(lambda q: sa.check_update(q), [])
            finally:
                unpatch(entered, mgrs)
        finally:
            sa.payload_dir, sa._user_addin_path, sa._machine_dir = saved

# (a) 已装的是另一条产品线（1.x 的 xlam，本安装器 1.x 线则反过来）+ 清单说没有新版本 → 换线文案
r, q = _run_check_with_installed(lambda p: _make_xlam(p, marker=(_su.PRODUCT_LINE != "2.0"), salt=b"other"))
_installed_line = "1.x" if _su.PRODUCT_LINE == "2.0" else "2.0"
check(r.kind == sa.PARTIAL and r.code == 20 and r.title == "本机装的是另一条产品线",
      "check_update：已装为另一条产品线 → PARTIAL / 20 / 换线标题")
check(f"{_installed_line} 线的 AttachLink" in r.body and f"{_su.PRODUCT_LINE} 线" in r.body
      and "点「一键安装」即可" in r.body
      and "上次的更新没有安装完成" not in r.body and "上次的更新没有安装完成" not in r.hint,
      "check_update：换线文案讲清两条线、不谎称「上次的更新没有安装完成」")
check(f"{_su.PRODUCT_LINE} 线 v1.4.4" in r.hint, "check_update：换线时 hint 指向一键安装并给出目标版本")

# (b) 已装的是本线（与 PRODUCT_LINE 一致）但字节不同 → 保持原来的文案与退出码
r, q = _run_check_with_installed(lambda p: _make_xlam(p, marker=(_su.PRODUCT_LINE == "2.0"), salt=b"rebuilt"))
check(r.kind == sa.PARTIAL and r.code == 20 and r.title == "本机装的不是本安装器的版本"
      and "上次的更新没有安装完成" in r.body and "另一条产品线" not in r.body,
      "check_update：已装为本线但字节不同 → 仍是「本机装的不是本安装器的版本」")

# (c) 已装的加载项读不出（不是 zip）→ 中性文案，两种可能并列
def _not_a_zip(p):
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with open(p, "wb") as fh:
        fh.write(b"not a zip")
    return p
r, q = _run_check_with_installed(_not_a_zip)
check(r.kind == sa.PARTIAL and r.code == 20 and "读不出已装的是哪条产品线" in r.body
      and "上次的更新没有安装完成" in r.body and "别的产品线" in r.body,
      "check_update：已装加载项读不出 → 中性文案并列两种可能")

# (a2) 二轮 DS-R1（与 2.0 线同构）：已装的是另一条产品线 + 清单比本安装器新 → 仍 PARTIAL / 20、
#      标题仍以「发现新版本」开头（界面靠它显示「一键更新」按钮），但正文必须说清「这是换线，
#      不是原线升级」，不能只说「点「一键更新」即可自动下载并安装」。
r, q = _run_check_with_installed(lambda p: _make_xlam(p, marker=(_su.PRODUCT_LINE != "2.0"), salt=b"other"),
                                manifest_version="1.4.5")
check(r.kind == sa.PARTIAL and r.code == 20 and r.title == "发现新版本 v1.4.5",
      "check_update：另一条线 + 清单更高 → PARTIAL / 20 / 标题「发现新版本 v1.4.5」")
check("换线" in r.body and f"{_installed_line} 线" in r.body and f"{_su.PRODUCT_LINE} 线" in r.body,
      "check_update：另一条线 + 清单更高 → 正文说明这是换线（两条线名都在）、不是原线升级")
check(any(x.startswith("换线提示：") for x in r.body.splitlines()),
      "check_update：另一条线 + 清单更高 → 正文里有单独一行「换线提示：…」（界面在提示条里显示这一行）")
check("换线" in r.hint and f"{_su.PRODUCT_LINE} 线 v1.4.5" in r.hint,
      "check_update：另一条线 + 清单更高 → hint 也写明换线并给出目标版本")

NOTES_X = "https://github.com/jasonisbrave/attachlink/releases/tag/v1.4.5"
r, q = _run_check_with_installed(lambda p: _make_xlam(p, marker=(_su.PRODUCT_LINE != "2.0"), salt=b"other"),
                                manifest_version="1.4.5", notes_url=NOTES_X)
check(("\n发布说明：" + NOTES_X) in r.body and any(str(x).strip() == "发布说明：" + NOTES_X for x in q.lines),
      "check_update：另一条线 + 清单更高 → 正文仍带「发布说明：<地址>」一行（界面据此显示链接）")

# (a3) 本机装的是本安装器这条线（字节不同）+ 清单更高 → 文案与移植前完全一样，不提换线
r, q = _run_check_with_installed(lambda p: _make_xlam(p, marker=(_su.PRODUCT_LINE == "2.0"), salt=b"rebuilt"),
                                manifest_version="1.4.5")
check(r.kind == sa.PARTIAL and r.code == 20 and r.title == "发现新版本 v1.4.5"
      and r.hint == "点「一键更新」即可自动下载并安装"
      and "换线" not in r.body and "换线" not in r.hint,
      "check_update：同一条线 + 清单更高 → 仍是「点「一键更新」即可自动下载并安装」，不提换线")

# (a4) 读不出已装的是哪条线 + 清单更高（2026-12-09 oracle C-02；旧断言是「不提换线」，已改）→
#      标题仍是「发现新版本」（界面据此显示「一键更新」），但正文必须单独一行「换线提示：」讲清
#      「一键更新会把本机换成本安装器这条线的版本：可能是换线，也可能是换版本」，hint 也不能只说「一键更新即可」。
r, q = _run_check_with_installed(_not_a_zip, manifest_version="1.4.5")
check(r.kind == sa.PARTIAL and r.code == 20 and r.title == "发现新版本 v1.4.5",
      "check_update：读不出哪条线 + 清单更高 → PARTIAL / 20 / 标题「发现新版本 v1.4.5」")
_a4 = [x for x in r.body.splitlines() if x.startswith("换线提示：")]
check(len(_a4) == 1 and "读不出已装的是哪条产品线" in _a4[0] and f"{_su.PRODUCT_LINE} 线" in _a4[0],
      "check_update：读不出哪条线 + 清单更高 → 正文单独一行「换线提示：」说明读不出哪条线、点了一键更新会换成哪条线")
check("换线而不是原线升级" in r.body and "换回旧版本" in r.body
      and "换线" in r.hint and r.hint != "点「一键更新」即可自动下载并安装",
      "check_update：读不出哪条线 + 清单更高 → 两种可能都讲，hint 不再只说「一键更新即可自动下载并安装」")
check(any("换线提示：" in str(x) for x in q.lines),
      "check_update：读不出哪条线 + 清单更高 → 换线提示写进日志（功能区入口只看日志）")
r, q = _run_check_with_installed(_not_a_zip, manifest_version="1.4.5", notes_url=NOTES_X)
check(any(x.startswith("发布说明：") for x in r.body.splitlines())
      and any(str(x).strip() == "发布说明：" + NOTES_X for x in q.lines),
      "check_update：读不出哪条线 + 清单更高 + 带发布说明 → 「换线提示：」与「发布说明：」各占一行")
# check_update：已是最新 → OK / 0（直连取得，文案不带缓存延迟说明）
entered, mgrs = patch_update(fetch=lambda mirror=None, log=print, manifest_url=None, current_version=None: (dict(MANIFEST_OK, version="1.4.4"), ""))
try:
    with mock.patch.object(sa, "read_version", lambda: "1.4.4"):
        r, q = run(lambda q: sa.check_update(q), [])
finally:
    unpatch(entered, mgrs)
check(r.kind == sa.OK and r.code == 0 and r.title == "已是最新版本" and "缓存延迟" not in r.body,
      "check_update：已是最新（直连）→ OK / 0，文案无缓存延迟说明")

# check_update：已是最新且经加速镜像取得（直连不可达）→ 文案注明可能有缓存延迟
entered, mgrs = patch_update(fetch=lambda mirror=None, log=print, manifest_url=None, current_version=None: (dict(MANIFEST_OK, version="1.4.4"), "https://gh-proxy.com/"))
try:
    with mock.patch.object(sa, "read_version", lambda: "1.4.4"):
        r, q = run(lambda q: sa.check_update(q), [])
finally:
    unpatch(entered, mgrs)
check(r.kind == sa.OK and "缓存延迟" in r.body and "Releases 页面手动下载" in r.body,
      "check_update：经镜像取得已是最新 → 文案注明可能有缓存延迟")

# check_update：清单拉取失败 → FAIL / 21，hint 含 Releases 手动下载入口
def fetch_boom(mirror=None, log=print, manifest_url=None, current_version=None):
    raise _su.UpdateError("network", "获取更新清单失败：…")
entered, mgrs = patch_update(fetch=fetch_boom)
try:
    with mock.patch.object(sa, "read_version", lambda: "1.4.4"):
        r, q = run(lambda q: sa.check_update(q), [])
finally:
    unpatch(entered, mgrs)
check(r.kind == sa.FAIL and r.code == 21 and "github.com/jasonisbrave/attachlink/releases" in r.hint,
      "check_update：失败 → FAIL / 21，hint 给出手动下载地址")

# apply_update：成功交接 → OK / hint=EXIT_AFTER（界面据此关闭自己）；【进度】行格式固定
def run_update_ok(**kw):
    assert kw.get("action") == "/install-all", "apply_update 默认动作应为 /install-all"
    kw["progress"](128, 256)
    kw["progress"](256, 256)
    kw["out"]("已启动新版本安装器（PID 99）")
    return "已启动新版本安装器（PID 99）"
entered, mgrs = patch_update(run_update=run_update_ok)
try:
    r, q = run(lambda q: sa.apply_update(q), [])
finally:
    unpatch(entered, mgrs)
check(r.kind == sa.OK and r.code == 0 and r.title == "已启动新版本安装器", "apply_update：交接成功 → OK")
check(r.hint == "EXIT_AFTER", "apply_update：成功时 hint = EXIT_AFTER（固定标记）")
check("本窗口即将关闭" in r.body and "管理员授权" in r.body, "apply_update：正文说明交接行为")
progress_lines = [str(x).rstrip("\n") for x in q.lines if str(x).startswith("【进度】")]
check(progress_lines == ["【进度】128\t256\t50%", "【进度】256\t256\t100%"],
      "apply_update：【进度】行格式 = 已下载\\t总字节\\t百分比%")

# apply_update：已是最新 → OK；失败 → FAIL / 22 / title 更新失败
entered, mgrs = patch_update(run_update=lambda **kw: "当前已是最新版本 v1.4.4")
try:
    r, _q = run(lambda q: sa.apply_update(q), [])
finally:
    unpatch(entered, mgrs)
check(r.kind == sa.OK and r.code == 0 and r.title == "已是最新版本", "apply_update：已是最新 → OK")
entered, mgrs = patch_update(run_update=lambda **kw: "失败：获取更新清单失败（network）建议：…")
try:
    r, _q = run(lambda q: sa.apply_update(q), [])
finally:
    unpatch(entered, mgrs)
check(r.kind == sa.FAIL and r.code == 22 and r.title == "更新失败" and r.body.startswith("失败："),
      "apply_update：失败 → FAIL / 22 / 更新失败")

# run_cli：识别 /check-update 与 /update，并把附加参数透传
class _Recorder:
    def __init__(self, ret): self.ret = ret; self.calls = []
    def __call__(self, *a, **kw): self.calls.append((a, kw)); return self.ret

saved = (sa.check_update, sa._apply_update, sa.save_log_beside_exe)
try:
    sa.save_log_beside_exe = lambda *a, **k: ""   # 不往源码目录写日志快照
    rec = _Recorder(sa.ActionResult(sa.OK, 0, "已是最新版本", "…"))
    sa.check_update = rec
    with mock.patch.object(_sys, "argv", ["setup_gui.py", "/check-update"]):
        with contextlib.redirect_stdout(io.StringIO()):
            code = sa.run_cli("/check-update")
    check(code == 0 and rec.calls and rec.calls[0][0][1:] == (None, None),
          "run_cli：/check-update → 退出码 0，附加参数缺省为 None")
    with mock.patch.object(_sys, "argv", ["setup_gui.py", "/check-update", "--mirror", "https://m/",
                                          "--manifest-url", "http://127.0.0.1:9/j"]):
        with contextlib.redirect_stdout(io.StringIO()):
            code = sa.run_cli("/check-update")
    check(rec.calls[-1][0][1:] == ("https://m/", "http://127.0.0.1:9/j"),
          "run_cli：--mirror / --manifest-url 透传给 check_update")

    rec2 = _Recorder(sa.ActionResult(sa.FAIL, 22, "更新失败", "失败：…"))
    sa._apply_update = rec2
    with mock.patch.object(_sys, "argv", ["setup_gui.py", "/update", "--update-dry-run"]):
        with contextlib.redirect_stdout(io.StringIO()):
            code = sa.run_cli("/update")
    check(code == 22 and rec2.calls[0][1].get("dry_run") is True
          and rec2.calls[0][1].get("action") == "/install-all",
          "run_cli：/update → --update-dry-run 识别、默认动作 /install-all、退出码取 ActionResult.code")
    with mock.patch.object(_sys, "argv", ["setup_gui.py", "/update"]):
        with contextlib.redirect_stdout(io.StringIO()):
            code = sa.run_cli("/update")
    check(rec2.calls[-1][1].get("dry_run") is False, "run_cli：/update 不带开关时 dry_run=False")
finally:
    sa.check_update, sa._apply_update, sa.save_log_beside_exe = saved

# run_cli：--updated-from 交接参数在任何动作前生效（这里以 /selfcheck 承载）
saved2 = (sa.setup_update.replace_old_exe,)
def _hand(ok, status, message, backup=None):
    return {"ok": ok, "status": status, "message": message, "backup": backup}
rec3 = _Recorder(_hand(True, "replaced", "旧安装器已替换为新版本"))
try:
    sa.setup_update.replace_old_exe = rec3
    with mock.patch.object(_sys, "argv", ["setup_gui.py", "/selfcheck", "--updated-from", "C:\\old\\AttachLinkSetup.exe", "--wait-pid", "123"]):
        with contextlib.redirect_stdout(io.StringIO()):
            code = sa.run_cli("/selfcheck")
    check(rec3.calls and rec3.calls[0][0][0] == "C:\\old\\AttachLinkSetup.exe"
          and rec3.calls[0][1].get("wait_pid") == "123",
          "run_cli：--updated-from / --wait-pid 解析并交给 replace_old_exe")
    check(code == 3, "run_cli：交接后继续执行本行动作（/selfcheck 在无载荷环境返回 3）")
    # 没带 --updated-from 时不触发
    rec3.calls.clear()
    with mock.patch.object(_sys, "argv", ["setup_gui.py", "/no-such-mode"]):
        with contextlib.redirect_stdout(io.StringIO()):
            sa.run_cli("/no-such-mode")
    check(not rec3.calls, "run_cli：无 --updated-from 不调用 replace_old_exe")
finally:
    sa.setup_update.replace_old_exe = saved2[0]

# ---------------- v1.4.5 补修：公开交接入口 / 快照目录 / 环境变量清单地址钩子 ----------------

# (补修3) 公开入口 handle_update_handoff：与旧名互为别名、行为一致
saved_h = (_su.replace_old_exe,)
try:
    rec_h = _Recorder(_hand(True, "replaced", "旧安装器已替换为新版本"))
    _su.replace_old_exe = rec_h
    with mock.patch.object(_sys, "argv", ["setup_gui.py", "--updated-from", "C:\\old\\AttachLinkSetup.exe", "--wait-pid", "77"]):
        sa.handle_update_handoff()
    check(hasattr(sa, "_handle_updated_from") and sa._handle_updated_from is sa.handle_update_handoff,
          "handle_update_handoff：与旧名 _handle_updated_from 互为别名")
    check(rec_h.calls and rec_h.calls[0][0][0] == "C:\\old\\AttachLinkSetup.exe"
          and rec_h.calls[0][1].get("wait_pid") == "77",
          "handle_update_handoff：公开入口解析 --updated-from/--wait-pid 并调用 replace_old_exe")
    rec_h.calls.clear()
    with mock.patch.object(_sys, "argv", ["setup_gui.py", "/selfcheck"]):
        sa.handle_update_handoff()
    check(not rec_h.calls, "handle_update_handoff：无 --updated-from 时不动作")
finally:
    _su.replace_old_exe = saved_h[0]

# (补修2) 交接模式日志快照写到旧安装器所在目录
with tempfile.TemporaryDirectory() as d:
    old_exe = os.path.join(d, "old", "AttachLinkSetup.exe")
    os.makedirs(os.path.dirname(old_exe))
    check(sa._log_beside_dir(["x", "--updated-from", old_exe, "--wait-pid", "1"]) == os.path.dirname(old_exe),
          "_log_beside_dir：--updated-from → 旧安装器所在目录")
    check(sa._log_beside_dir(["x", "/selfcheck"]) is None, "_log_beside_dir：无交接参数 → None")
    check(sa._log_beside_dir(["x", "--updated-from", os.path.join(d, "ghost", "a.exe")]) is None,
          "_log_beside_dir：旧目录不存在 → None（维持现状）")
    saved_s = (sa.check_update, sa.save_log_beside_exe)
    try:
        sa.check_update = _Recorder(sa.ActionResult(sa.OK, 0, "已是最新版本", "…"))
        with mock.patch.object(_sys, "argv", ["setup_gui.py", "/check-update", "--updated-from", old_exe]):
            with contextlib.redirect_stdout(io.StringIO()):
                code = sa.run_cli("/check-update")
        snap = os.path.join(os.path.dirname(old_exe), "AttachLinkSetup.log")
        check(code == 0 and os.path.isfile(snap)
              and "[silent /check-update" in open(snap, encoding="utf-8").read(),
              "run_cli：交接模式日志快照写到旧安装器所在目录")
    finally:
        sa.check_update, sa.save_log_beside_exe = saved_s

# ---------------- v1.5.0（oracle B 复核）：交接结果向上传播，界面 / CLI 如实呈现 ----------------

# B-2-1 handle_update_handoff 返回结构化结果：等待超时 / 覆盖失败 / 抛异常 三种失败都必须传播到返回值
def argv_with_handoff():
    return ["setup_gui.py", "/install-all", "--updated-from", "C:\\old dir\\AttachLinkSetup.exe", "--wait-pid", "123"]

saved_ho = _su.replace_old_exe
try:
    # 等待旧进程超时
    _su.replace_old_exe = lambda old, wait_pid=None: _hand(False, "failed", "等待旧安装器进程（PID 123）退出超时（15 秒），本次未替换")
    with mock.patch.object(_sys, "argv", argv_with_handoff()):
        hand = sa.handle_update_handoff()
    check(hand["attempted"] is True and hand["ok"] is False and "超时" in hand["message"]
          and hand["old_exe"] == "C:\\old dir\\AttachLinkSetup.exe" and hand["status"] == "failed",
          "handle_update_handoff：等待旧进程超时 → attempted/ok=False/message 含原因/status 传播（向上传播）")
    # 覆盖失败（杀毒锁定 / 目录不可写）
    _su.replace_old_exe = lambda old, wait_pid=None: _hand(False, "failed", "替换旧安装器失败（已回滚）：[Errno 13] Permission denied")
    with mock.patch.object(_sys, "argv", argv_with_handoff()):
        hand = sa.handle_update_handoff()
    check(hand["attempted"] is True and hand["ok"] is False and "已回滚" in hand["message"],
          "handle_update_handoff：覆盖失败 → ok=False（向上传播）")
    # 替换失败且回滚也失败：backup 路径必须透传
    _su.replace_old_exe = lambda old, wait_pid=None: _hand(False, "failed", "替换旧安装器失败：原位置目前没有安装器", "C:\\old dir\\AttachLinkSetup.exe.bak-abc123")
    with mock.patch.object(_sys, "argv", argv_with_handoff()):
        hand = sa.handle_update_handoff()
    check(hand["attempted"] is True and hand["ok"] is False
          and hand["backup"] == "C:\\old dir\\AttachLinkSetup.exe.bak-abc123" and hand["status"] == "failed",
          "handle_update_handoff：回滚也失败 → backup 路径透传（向上传播）")
    # 抛异常
    def boom_replace(old, wait_pid=None): raise RuntimeError("模拟交接异常")
    _su.replace_old_exe = boom_replace
    with mock.patch.object(_sys, "argv", argv_with_handoff()):
        hand = sa.handle_update_handoff()
    check(hand["attempted"] is True and hand["ok"] is False and "模拟交接异常" in hand["message"],
          "handle_update_handoff：replace_old_exe 抛异常 → ok=False，message 为异常说明（不向上抛）")
    # 成功
    _su.replace_old_exe = lambda old, wait_pid=None: _hand(True, "replaced", "旧安装器已替换为新版本")
    with mock.patch.object(_sys, "argv", argv_with_handoff()):
        hand = sa.handle_update_handoff()
    check(hand["attempted"] is True and hand["ok"] is True and "已替换" in hand["message"]
          and hand["status"] == "replaced" and hand["backup"] is None,
          "handle_update_handoff：替换成功 → ok=True，status/backup 传播")
    # 未尝试
    with mock.patch.object(_sys, "argv", ["setup_gui.py", "/install-all"]):
        hand = sa.handle_update_handoff()
    check(hand["attempted"] is False and hand["ok"] is None and hand["message"] == ""
          and hand["status"] is None,
          "handle_update_handoff：无 --updated-from → attempted=False / ok=None")
finally:
    _su.replace_old_exe = saved_ho

# B-2-2 handoff_summary_line 纯函数：按 status 区分措辞
_hand_ok = {"attempted": True, "ok": True, "status": "replaced", "backup": None,
            "message": "旧安装器已替换为新版本", "old_exe": "C:\\old\\AttachLinkSetup.exe"}
_hand_fail = {"attempted": True, "ok": False, "status": "failed", "backup": None,
              "message": "等待旧安装器进程（PID 123）退出超时（15 秒），本次未替换",
              "old_exe": "C:\\old\\AttachLinkSetup.exe"}
check(sa.handoff_summary_line(None, "D:\\tmp\\x") == "" and sa.handoff_summary_line({"attempted": False}, "D:\\tmp\\x") == "",
      "handoff_summary_line：未尝试 → 空串")
check(sa.handoff_summary_line(_hand_ok, "D:\\tmp\\x") == "已由旧版本安装器交接启动，旧安装器文件已更新",
      "handoff_summary_line：replaced → 「旧安装器文件已更新」")
check(sa.handoff_summary_line(dict(_hand_ok, status="recreated"), "D:\\tmp\\x")
      == "已由旧版本安装器交接启动；原位置的安装器此前已不存在，已按新版本重建",
      "handoff_summary_line：recreated → 已按新版本重建")
check(sa.handoff_summary_line(dict(_hand_ok, status="same"), "D:\\tmp\\x")
      == "已由旧版本安装器交接启动（旧安装器即本安装器）",
      "handoff_summary_line：same → 旧安装器即本安装器")
check(sa.handoff_summary_line(dict(_hand_ok, ok=False, status="missing",
                                 message="旧安装器文件已不存在，且原位置不可写（Permission denied），未替换"),
                              "D:\\tmp\\guid").startswith(
      "已由旧版本安装器交接启动；旧安装器文件已不存在，且原位置不可写（Permission denied），未替换"
      "——本安装器位于 D:\\tmp\\guid，请把它放到固定位置"),
      "handoff_summary_line：missing → 如实说明未替换并给出本安装器位置")
_line = sa.handoff_summary_line(_hand_fail, "D:\\tmp\\guid")
check(_line.startswith("已由旧版本安装器交接启动；旧安装器文件未能替换（等待旧安装器进程（PID 123）退出超时")
      and "D:\\tmp\\guid" in _line and "复制到原来的安装器位置" in _line,
      "handoff_summary_line：failed → 如实说明未替换并给出本安装器位置与手动复制建议")
_line_bak = sa.handoff_summary_line(dict(_hand_fail, message="替换旧安装器失败：原位置目前没有安装器",
                                         backup="C:\\old\\AttachLinkSetup.exe.bak-abc123"), "D:\\tmp\\guid")
check("旧文件的备份保留在：C:\\old\\AttachLinkSetup.exe.bak-abc123" in _line_bak
      and "原位置目前没有安装器，请把该备份改回原名" in _line_bak,
      "handoff_summary_line：failed 且 backup 非空 → 追加备份路径与改回提示")

# B-2-3 run_cli：交接失败不改退出码，但 [结果] 行与最终打印行必须追加提示
saved_cli = (sa.check_update, sa.append_log_file, sa.save_log_beside_exe, _su.replace_old_exe)
logged = []
try:
    sa.check_update = lambda q, mirror=None, manifest_url=None: sa.ActionResult(sa.OK, 0, "已是最新版本", "…")
    sa.append_log_file = lambda text: logged.append(text)
    sa.save_log_beside_exe = lambda *a, **k: ""
    _su.replace_old_exe = lambda old, wait_pid=None: _hand(False, "failed", "替换旧安装器失败（已回滚）：被占用")
    with mock.patch.object(_sys, "argv", ["setup_gui.py", "/check-update", "--updated-from", "C:\\old\\AttachLinkSetup.exe"]):
        with contextlib.redirect_stdout(io.StringIO()) as out_buf:
            code = sa.run_cli("/check-update")
    check(code == 0, "run_cli：交接失败 → 退出码不变（安装动作本身可能成功）")
    check(any("；注意：旧安装器文件未替换：替换旧安装器失败（已回滚）：被占用" in t for t in logged),
          "run_cli：交接失败 → 日志 [结果] 行追加「；注意：旧安装器文件未替换：<原因>」")
    check("；注意：旧安装器文件未替换：替换旧安装器失败（已回滚）：被占用" in out_buf.getvalue(),
          "run_cli：交接失败 → 最终打印行同样追加提示")
    # 交接成功不追加提示
    logged.clear()
    _su.replace_old_exe = lambda old, wait_pid=None: _hand(True, "replaced", "旧安装器已替换为新版本")
    with mock.patch.object(_sys, "argv", ["setup_gui.py", "/check-update", "--updated-from", "C:\\old\\AttachLinkSetup.exe"]):
        with contextlib.redirect_stdout(io.StringIO()):
            code = sa.run_cli("/check-update")
    check(code == 0 and not any("未替换" in t for t in logged), "run_cli：交接成功 → 无提示追加")
finally:
    sa.check_update, sa.append_log_file, sa.save_log_beside_exe, _su.replace_old_exe = saved_cli

# (补修4) 环境变量 ATTACHLINK_UPDATE_MANIFEST_URL：仅回环地址生效
_env = "ATTACHLINK_UPDATE_MANIFEST_URL"
saved_f, saved_ru = _su.fetch_manifest, _su.run_update
try:
    _su.fetch_manifest = _Recorder((MANIFEST_OK, ""))
    with mock.patch.dict(os.environ, {_env: "http://127.0.0.1:9/j"}):
        with mock.patch.object(sa, "read_version", lambda: "1.4.4"):
            r, q = run(lambda q: sa.check_update(q), [])
    check(_su.fetch_manifest.calls[0][1].get("manifest_url") == "http://127.0.0.1:9/j",
          "check_update：环境变量（回环）→ 作为默认清单地址传给 fetch_manifest")
    check(_su.fetch_manifest.calls[0][1].get("current_version") == "1.4.4",
          "check_update：当前版本传给 fetch_manifest（供直连复核判断）")
    with mock.patch.dict(os.environ, {_env: "https://example.com/latest.json"}):
        with mock.patch.object(sa, "read_version", lambda: "1.4.4"):
            r, q = run(lambda q: sa.check_update(q), [])
    check(_su.fetch_manifest.calls[-1][1].get("manifest_url") is None
          and any("已忽略" in str(x) for x in q.lines),
          "check_update：环境变量（非回环）→ 忽略并写一行日志说明")
    os.environ.pop(_env, None)
    with mock.patch.object(sa, "read_version", lambda: "1.4.4"):
        r, q = run(lambda q: sa.check_update(q), [])
    check(_su.fetch_manifest.calls[-1][1].get("manifest_url") is None,
          "check_update：未设置环境变量 → None")

    rec_ru = _Recorder("已启动新版本安装器（PID 5）")
    _su.run_update = rec_ru
    with mock.patch.dict(os.environ, {_env: "http://localhost:9/j"}):
        r, q = run(lambda q: sa.apply_update(q), [])
    check(rec_ru.calls[0][1].get("manifest_url") == "http://localhost:9/j",
          "apply_update：环境变量（回环 localhost）→ 传给 run_update")
    with mock.patch.dict(os.environ, {_env: "ftp://example.com/x"}):
        r, q = run(lambda q: sa.apply_update(q), [])
    check(rec_ru.calls[-1][1].get("manifest_url") is None and any("已忽略" in str(x) for x in q.lines),
          "apply_update：环境变量（非 http/https）→ 忽略并写日志说明")
finally:
    _su.fetch_manifest = saved_f
    _su.run_update = saved_ru
    os.environ.pop(_env, None)

# ---------------- v1.5.0（council 修复批 A）：卸载 / 部署退出码映射与残留清单 ----------------

RESIDUE_LINES = [
    "⚠ 卸载未完全成功，以下项目未能清除：",
    "  - 加载项副本：C:\\Users\\u\\AppData\\Roaming\\Microsoft\\AddIns\\AttachLink.xlam（文件未能删除）",
    "  - 受信任位置登记：HKCU:\\…\\15.0\\…\\AttachLink（注册表键未能删除）",
    "请关闭所有 Excel（含鼎信诺、WPS 表格）后重新运行卸载；仍失败则按上方清单手动处理。",
]

check(sa._extract_residue_lines(RESIDUE_LINES) == [
    "加载项副本：C:\\Users\\u\\AppData\\Roaming\\Microsoft\\AddIns\\AttachLink.xlam（文件未能删除）",
    "受信任位置登记：HKCU:\\…\\15.0\\…\\AttachLink（注册表键未能删除）",
], "_extract_residue_lines：从子进程输出截取「- 」残留行，遇普通行即停止")

class _ScriptRunner:
    """假 Runner：run / run_elevated 依次返回 codes；run 先把预设输出行进 outq（供残留清单截取）"""
    def __init__(self, codes, lines=None):
        self.seq = {"run": iter([c for k, c in codes if k == "S"]), "run_elevated": iter([c for k, c in codes if k == "E"])}
        self.lines = lines or []
    def make(self):
        seq, lines = self.seq, self.lines
        class R:
            def __init__(self, outq): self.outq = outq
            def run(self, args, cwd):
                for ln in lines: self.outq.put(ln)
                return next(seq["run"])
            def run_elevated(self, target): return next(seq["run_elevated"])
        return R

# 这一段原本在这里局部打桩收尾清理；文件开头已改为全局打桩（见那里的注释），这里保留为双保险
_saved_cleanup = sa._uninstall_cleanup_tmp
sa._uninstall_cleanup_tmp = lambda: None
try:
    fake = _ScriptRunner([("S", 2)]).make()
    r, q = run_patched(sa.uninstall, fake)
    check(r.kind == sa.FAIL and r.code == 2 and "卸载未执行" in r.title and "加载项文件被占用" in r.title,
          "卸载 exit 2 → FAIL / 2 /「卸载未执行：Excel 正在运行或加载项文件被占用」")

    fake = _ScriptRunner([("S", 10)], RESIDUE_LINES).make()
    r, q = run_patched(sa.uninstall, fake)
    check(r.kind == sa.FAIL and r.code == 10 and "有残留" in r.title, "卸载 exit 10 → FAIL / 10 /「有残留」")
    check("加载项副本" in r.body and "受信任位置登记" in r.body, "卸载 exit 10 → 正文截入子进程输出的残留清单")

    fake = _ScriptRunner([("S", 9)]).make()
    r, q = run_patched(sa.uninstall, fake)
    check(r.kind == sa.FAIL and r.code == 9, "卸载 exit 9 → FAIL / 9（既有契约不变）")

    fake = _ScriptRunner([("S", 0)]).make()
    r, q = run_patched(sa.uninstall, fake)
    check(r.kind == sa.OK and r.code == 0 and "核验无残留" in r.body, "卸载 exit 0 → OK，正文如实带「按事实核验无残留」")
    check("已由卸载程序结束" not in r.body, "正常卸载 → 正文不带「已由卸载程序结束」")

    _forced = [">> 正在一键卸载 AttachLink（用户级 + 机器级看门狗）...",
               "用于注销的 Excel 实例（pid 4321）没有按时退出（可能被别的程序占着），结束它后继续清理。",
               "用户级已卸载（日常 Excel 的加载项/受信任位置/副本已移除，且经核验无残留）。"]
    fake = _ScriptRunner([("S", 0)], _forced).make()
    r, q = run_patched(sa.uninstall, fake)
    check(r.kind == sa.OK and r.code == 0 and r.title == "卸载完成", "辅助实例被结束过、卸载 exit 0 → 仍是 OK / 卸载完成")
    check("已由卸载程序结束" in r.body and "不影响卸载结果" in r.body, "辅助实例被结束过 → 正文说明一句（不影响卸载结果）")

    fake = _ScriptRunner([("E", 12)]).make()
    r, q = run_patched(sa.deploy_elevated, fake)
    check(r.kind == sa.FAIL and r.code == 12 and "其他管理员账户" in r.title,
          "单独部署 exit 12 → FAIL / 12 /「使用了其他管理员账户授权」")

    fake = _ScriptRunner([("E", 0)]).make()
    r, q = run_patched(sa.deploy_elevated, fake)
    check(r.kind == sa.OK and "已部署并请求启动" in r.body and "15 秒后的健康检查" in r.body,
          "部署成功文案：「已部署并请求启动（15 秒后的健康检查会核对其心跳）」，不再先说「已启动」")

    fake = _ScriptRunner([("E", 8)]).make()
    r, q = run_patched(sa.uninstall_elevated_only, fake)
    check(r.kind == sa.FAIL and r.code == 8 and "未完全成功" in r.title, "机器级卸载 exit 8 → FAIL / 8 / 未完全成功")
    fake = _ScriptRunner([("E", 0)]).make()
    r, q = run_patched(sa.uninstall_elevated_only, fake)
    check(r.kind == sa.OK and "核验无残留" in r.body, "机器级卸载 exit 0 → OK，正文如实带核验表述")
finally:
    sa._uninstall_cleanup_tmp = _saved_cleanup

fake, _hc = with_install_and_hc([0, 12], HC_OK_LINES, 0)
r, q = run_patched(sa.install_all, fake)
check(r.kind == sa.PARTIAL and r.code == 12 and "其他管理员账户" in r.title,
      "install_all 第二步 exit 12 → PARTIAL / 12 /「使用了其他管理员账户授权」文案")

# ---------------- 2026-11-30 现场（装了 360 的备用机）：计划任务登记后核对不符 → install-elevated.ps1 exit 13 ----------------
# 此前登记报错也被当成成功（「一键安装完成」+ 健康检查一项需留意），而看门狗根本没有在跑
with contextlib.redirect_stdout(io.StringIO()):
    fake = _ScriptRunner([("E", 13)]).make()
    r, q = run_patched(sa.deploy_elevated, fake)
check(r.kind == sa.FAIL and r.code == 13 and "计划任务没能登记" in r.title and "安全软件" in r.body and r.hint == sa._HINTS[13],
      "单独部署 exit 13 → FAIL / 13 /「计划任务没能登记成预期的样子」，正文与提示指向安全软件")
fake, _hc = with_install_and_hc([0, 13], HC_OK_LINES, 0)
r, q = run_patched(sa.install_all, fake)
check(r.kind == sa.PARTIAL and r.code == 13 and "计划任务没能登记" in r.title
      and "日常使用 Excel 里的加载项功能不受影响" in r.body and "信任区" in r.body,
      "install_all 第二步 exit 13 → PARTIAL / 13：不再报「一键安装完成」，正文说明安全软件处置")
fake, _hc = with_install_and_hc([0, 13], HC_FAIL_LINES, 10)
r, q = run_patched(sa.install_all, fake)
check(r.kind == sa.PARTIAL and r.code == 13 and r.title.startswith("加载项已安装"),
      "install_all exit 13 + 健康 fail → 仍 PARTIAL / 13，标题保持（不被健康检查改写成「安装完成」）")



# ---------------- v1.6.0（R3）：图形界面日志快照写到旧安装器所在目录 ----------------
# 缺陷：界面三处收尾 save_log_beside_exe(...) 没传 target_dir，交接模式下快照落进 %TEMP% 更新
# 临时目录（用户看不到），而不是旧安装器所在目录。修复后统一走模块级 save_gui_log_snapshot。
import ast as _ast

_HERE_PACK = os.path.dirname(os.path.abspath(__file__))
if _HERE_PACK not in _sys.path:
    _sys.path.insert(0, _HERE_PACK)   # setup_gui 的 import setup_actions / setup_update 需要
_sys.modules.setdefault("setup_actions", sa)   # 复用同一模块对象（打桩 sa.exe_dir 才生效）
_spec_gui = importlib.util.spec_from_file_location("setup_gui", os.path.join(_HERE_PACK, "setup_gui.py"))
sg = importlib.util.module_from_spec(_spec_gui)
_sys.modules.setdefault("setup_gui", sg)
_spec_gui.loader.exec_module(sg)   # 模块级只有常量与函数定义；Tk 窗口在 App.__init__，import 不开窗

with tempfile.TemporaryDirectory() as d:
    old_exe = os.path.join(d, "old", "AttachLinkSetup.exe")
    os.makedirs(os.path.dirname(old_exe))
    open(old_exe, "w").close()
    exe_dir_tmp = os.path.join(d, "exedir")
    os.makedirs(exe_dir_tmp)
    real_exe_dir = sa.exe_dir
    sa.exe_dir = lambda: exe_dir_tmp   # 源码态 exe_dir() 指向 packaging/ 源码目录，打桩到临时目录
    try:
        # (a) 交接模式：--updated-from <旧exe> → 快照落在旧安装器所在目录且内容一致
        with mock.patch.object(_sys, "argv", ["setup_gui.py", "--updated-from", old_exe, "--wait-pid", "7"]):
            got = sg.save_gui_log_snapshot("gui-log-text", "note-1")
        snap_old = os.path.join(os.path.dirname(old_exe), "AttachLinkSetup.log")
        check(got == snap_old and os.path.isfile(snap_old)
              and open(snap_old, encoding="utf-8").read() == "gui-log-text\nnote-1\n",
              "save_gui_log_snapshot：交接模式快照写到旧安装器所在目录且内容一致")
        check(not os.path.exists(os.path.join(exe_dir_tmp, "AttachLinkSetup.log")),
              "save_gui_log_snapshot：交接模式不写 exe 所在目录")
        os.remove(snap_old)
        # (b) 无 --updated-from → 回落 exe 所在目录
        with mock.patch.object(_sys, "argv", ["setup_gui.py"]):
            got = sg.save_gui_log_snapshot("plain-log")
        snap_exe = os.path.join(exe_dir_tmp, "AttachLinkSetup.log")
        check(got == snap_exe and os.path.isfile(snap_exe)
              and open(snap_exe, encoding="utf-8").read() == "plain-log",
              "save_gui_log_snapshot：无交接参数 → 快照写 exe 所在目录")
        os.remove(snap_exe)
        # (c) --updated-from 指向不存在的目录 → 回落 exe 所在目录
        with mock.patch.object(_sys, "argv", ["setup_gui.py", "--updated-from", os.path.join(d, "ghost", "a.exe")]):
            got = sg.save_gui_log_snapshot("fallback-log")
        check(got == snap_exe and os.path.isfile(snap_exe)
              and open(snap_exe, encoding="utf-8").read() == "fallback-log",
              "save_gui_log_snapshot：旧目录不存在 → 回落 exe 所在目录")
    finally:
        sa.exe_dir = real_exe_dir

# (d) 静态守卫：setup_gui.py 里每一处 save_log_beside_exe( 调用都必须带 target_dir 且在辅助函数内
_gui_src = open(os.path.join(_HERE_PACK, "setup_gui.py"), encoding="utf-8").read()
check('if __name__ == "__main__":' in _gui_src,
      "setup_gui：有 __main__ 守卫（import 不创建 Tk 窗口）")

class _CallGuard(_ast.NodeVisitor):
    """记录每一处 save_log_beside_exe( 调用的（外层函数名, 是否带 target_dir）"""
    def __init__(self):
        self.stack = []
        self.calls = []
    def visit_FunctionDef(self, node):
        self.stack.append(node.name)
        self.generic_visit(node)
        self.stack.pop()
    def visit_Call(self, node):
        if isinstance(node.func, _ast.Name) and node.func.id == "save_log_beside_exe":
            self.calls.append((self.stack[-1] if self.stack else "<module>",
                               any(k.arg == "target_dir" for k in node.keywords)))
        self.generic_visit(node)

_guard = _CallGuard()
_guard.visit(_ast.parse(_gui_src))
check(len(_guard.calls) >= 1, "setup_gui：save_log_beside_exe 仍被调用（经 save_gui_log_snapshot）")
check(all(fn == "save_gui_log_snapshot" and has_target for fn, has_target in _guard.calls),
      f"setup_gui：每一处 save_log_beside_exe( 都在 save_gui_log_snapshot 内且带 target_dir（实际 { _guard.calls }）")
check(hasattr(sg, "save_gui_log_snapshot"), "setup_gui：模块级辅助函数 save_gui_log_snapshot 存在")



# ---------------- 测试包配套：测试记录工具（只带 payload\testkit\TESTKIT_ON 的测试包才有） ----------------
# 全部打桩：候选目录与定位文件指到临时目录（不碰真实桌面），_run_ps_file 不启动 PowerShell。

def _make_test_payload(root, marker=True, drop=None):
    """只造测试记录相关的文件（健康检查脚本、watchdog.ps1、xlam 在正式包的必需清单里也有，这里一并造出）"""
    files = ["testkit\\AttachLinkTestRecorder.ps1", "testkit\\start-recording.cmd", "testkit\\stop-and-pack.cmd",
             "scripts\\healthcheck.ps1", "scripts\\watchdog.ps1", "dist\\AttachLink.xlam"]
    if marker:
        files.append("testkit\\TESTKIT_ON")
    for rel in files:
        if rel == drop:
            continue
        path = os.path.join(root, rel)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "w", encoding="utf-8") as fh:
            fh.write("x")

def _patch_testkit(payload, cands, locator, run_result=None):
    """把 payload_dir / testkit_candidates / testkit_locator / _run_ps_file / log_file_path 指到临时对象；返回 calls 列表"""
    calls = []
    def fake_run(script, *extra, timeout=90):
        calls.append((script, extra))
        if run_result is not None:
            return run_result
        return (0, "RECORDER_STARTED\n") if "Start" in extra else (0, "RECORDER_STOPPED\n")
    return {
        "payload_dir": lambda: payload, "testkit_candidates": lambda: list(cands), "testkit_locator": lambda: locator,
        "_run_ps_file": fake_run, "log_file_path": lambda: os.path.join(os.path.dirname(locator), "no-such-setup.log"),
    }, calls

def _apply_patch(mapping):
    saved = {k: getattr(sa, k) for k in mapping}
    for k, v in mapping.items():
        setattr(sa, k, v)
    return saved

def _restore(saved):
    for k, v in saved.items():
        setattr(sa, k, v)

with tempfile.TemporaryDirectory() as d:
    saved = {k: getattr(sa, k) for k in ("payload_dir", "testkit_candidates", "testkit_locator", "_run_ps_file", "log_file_path")}
    try:
        # 非测试包：没有标记 → 不启用，两个钩子什么都不做
        os.makedirs(os.path.join(d, "plain"))
        _make_test_payload(os.path.join(d, "plain"), marker=False)
        sa.payload_dir = lambda: os.path.join(d, "plain")
        check(sa.testkit_enabled() is False and sa.testkit_payload_files() == [], "testkit：没有 TESTKIT_ON 标记 → 不启用（正式发布包）")
        boom_calls = []
        sa._run_ps_file = lambda *a, **k: boom_calls.append(a) or (0, "RECORDER_STARTED")
        check(sa.testkit_start(Q()) == "" and sa.testkit_stop(Q()) == "" and not boom_calls, "testkit：非测试包 testkit_start / testkit_stop 返回空串且不运行任何进程")
        # 测试包：标记在 → 六个内嵌文件都算必需；自检据此判断
        tp = os.path.join(d, "testkit")
        _make_test_payload(tp)
        sa.payload_dir = lambda: tp
        check(sa.testkit_enabled() is True and len(sa.testkit_payload_files()) == 6
              and "testkit\\AttachLinkTestRecorder.ps1" in sa.testkit_payload_files()
              and "dist\\AttachLink.xlam" in sa.testkit_payload_files(), "testkit：标记在 → 启用，必需清单 6 项（工具 3 项 + 迷你安装包 3 项）")
        with contextlib.redirect_stdout(io.StringIO()):
            rc_full = sa.selfcheck()   # 只有这 6 个文件、没有正式包的其余载荷 → 仍应为 3（缺 VERSION.txt 等）
        check(rc_full == 3, "testkit：selfcheck 的正式包必需清单不受影响（缺 VERSION.txt 等 → 3）")
        for n in ["VERSION.txt", "dist\\AttachLink.WatchdogLauncher.exe", "dist\\AttachLink.Watchdog.exe", "scripts\\setup.ps1",
                  "build\\install.ps1", "build\\install-elevated.ps1", "run-elevated.ps1", "elevated-capture.ps1"]:
            path = os.path.join(tp, n)
            os.makedirs(os.path.dirname(path), exist_ok=True)
            with open(path, "w", encoding="utf-8") as fh:
                fh.write("9.9.9" if n == "VERSION.txt" else "x")
        with contextlib.redirect_stdout(io.StringIO()) as buf_on:
            rc_on = sa.selfcheck()
        check(rc_on == 0 and "测试包" in buf_on.getvalue() and "testkit\\AttachLinkTestRecorder.ps1" in buf_on.getvalue(),
              "testkit：测试包载荷齐全 → selfcheck 0，输出列出 testkit 文件并注明是测试包")
        os.remove(os.path.join(tp, "testkit", "stop-and-pack.cmd"))
        with contextlib.redirect_stdout(io.StringIO()) as buf_miss_tk:
            rc_miss = sa.selfcheck()
        check(rc_miss == 3 and "缺失" in buf_miss_tk.getvalue() and "testkit\\stop-and-pack.cmd" in buf_miss_tk.getvalue(),
              "testkit：测试包缺 testkit\\stop-and-pack.cmd → selfcheck 3 并报出该文件")
        open(os.path.join(tp, "testkit", "stop-and-pack.cmd"), "w").close()
        # testkit_start：放到第一个可写候选目录（中文名），写定位文件，运行 Start，返回并入安装正文的说明
        kit = os.path.join(d, "kit")
        mapping, calls = _patch_testkit(tp, [kit], os.path.join(d, "loc", "testkit-dir.txt"))
        saved2 = _apply_patch(mapping)
        try:
            q = Q()
            note = sa.testkit_start(q)
        finally:
            _restore(saved2)
        installed_ok = all(os.path.isfile(os.path.join(kit, n)) for n in
                           ["AttachLinkTestRecorder.ps1", "重新开始记录.cmd", "停止记录并打包.cmd",
                            "hc\\scripts\\healthcheck.ps1", "hc\\scripts\\watchdog.ps1", "hc\\dist\\AttachLink.xlam"])
        loc_text = open(os.path.join(d, "loc", "testkit-dir.txt"), encoding="mbcs").read()
        check(installed_ok, "testkit_start：工具三件（cmd 用中文名）+ 迷你安装包三件都放到候选目录")
        check(loc_text == kit, "testkit_start：定位文件内容就是目录本身（不带换行，供 Stop-and-Pack.cmd 的 set /p 读取）")
        check(calls and calls[0][0] == os.path.join(kit, "AttachLinkTestRecorder.ps1") and calls[0][1] == ("-Mode", "Start"),
              "testkit_start：用安装到的脚本运行 -Mode Start")
        check("已自动开始" in note and "停止记录并打包.cmd" in note and "桌面" not in note,
              "testkit_start：返回「已自动开始」说明并指向「停止记录并打包.cmd」（临时目录不是桌面，不写「桌面」）")
        # 桌面候选：说明里写「桌面「AttachLink_test」文件夹」
        desk = os.path.join(d, "Desktop", sa.TESTKIT_FOLDER_NAME)
        mapping, calls = _patch_testkit(tp, [desk], os.path.join(d, "loc", "testkit-dir.txt"))
        saved2 = _apply_patch(mapping)
        try:
            note_desk = sa.testkit_start(Q())
        finally:
            _restore(saved2)
        check("桌面「AttachLink_test」文件夹" in note_desk, "testkit_start：目录在桌面下时说明写「桌面「AttachLink_test」文件夹」")
        # 启动失败（进程没有给出标记）→ 说明里写「启动失败」，不抛异常
        mapping, calls = _patch_testkit(tp, [kit], os.path.join(d, "loc", "testkit-dir.txt"), run_result=(1, "boom"))
        saved2 = _apply_patch(mapping)
        try:
            q = Q()
            note_fail = sa.testkit_start(q)
        finally:
            _restore(saved2)
        check("启动失败" in note_fail and "重新开始记录.cmd" in note_fail and any("启动失败" in str(x) for x in q.lines),
              "testkit_start：脚本没给出 RECORDER_STARTED → 返回「启动失败」说明并留一行日志")
        # 没有可写目录 → 「未能启动」
        mapping, calls = _patch_testkit(tp, [], os.path.join(d, "loc", "testkit-dir.txt"))
        saved2 = _apply_patch(mapping)
        try:
            note_none = sa.testkit_start(Q())
        finally:
            _restore(saved2)
        check("未能启动" in note_none and not calls, "testkit_start：没有可写候选目录 → 「未能启动」，不运行脚本")
        # testkit_stop：找到脚本 → 运行 Stop -NoPack（只停不打包）
        mapping, calls = _patch_testkit(tp, [kit], os.path.join(d, "loc", "testkit-dir.txt"))
        saved2 = _apply_patch(mapping)
        try:
            note_stop = sa.testkit_stop(Q())
            note_nr = sa.testkit_stop(Q())
        finally:
            _restore(saved2)
        check(calls and all(c[1] == ("-Mode", "Stop", "-NoPack") for c in calls) and "已停止" in note_stop and "已停止" in note_nr,
              "testkit_stop：运行 -Mode Stop -NoPack；已停止 / 本来就没在运行 都返回说明")
        mapping, calls = _patch_testkit(tp, [os.path.join(d, "nowhere")], os.path.join(d, "loc", "testkit-dir.txt"))
        saved2 = _apply_patch(mapping)
        try:
            check(sa.testkit_stop(Q()) == "" and not calls, "testkit_stop：候选目录里没有脚本 → 空串、不运行")
        finally:
            _restore(saved2)
    finally:
        _restore(saved)

# install_all / uninstall 的接线：钩子的说明并入正文；钩子自身出错不影响结论与退出码
def _with_testkit(start=None, stop=None):
    real_start, real_stop = sa.testkit_start, sa.testkit_stop
    sa.testkit_start = start if start is not None else (lambda outq: "")
    sa.testkit_stop = stop if stop is not None else (lambda outq: "")
    return real_start, real_stop

fake, _ = with_install_and_hc([0, 0], HC_OK_LINES, 0)
saved_tk = _with_testkit(start=lambda outq: "■ 测试记录：NOTE-START")
try:
    r, _ = run_patched(sa.install_all, fake)
finally:
    sa.testkit_start, sa.testkit_stop = saved_tk
check(r.kind == sa.OK and r.code == 0 and r.body.endswith("■ 测试记录：NOTE-START") and r.title == "一键安装完成",
      "install_all：testkit_start 的说明追加在正文末尾，结论与退出码不变")

def tk_boom(outq): raise RuntimeError("tk boom")
saved_tk = _with_testkit(start=tk_boom)
try:
    fake, _ = with_install_and_hc([0, 0], HC_OK_LINES, 0)
    r, q = run_patched(sa.install_all, fake)
finally:
    sa.testkit_start, sa.testkit_stop = saved_tk
check(r.kind == sa.OK and r.code == 0 and "■ 测试记录" not in r.body and any("[测试记录] 自身出错" in str(x) for x in q.lines),
      "install_all：testkit_start 自身出错 → 只记一行，安装结果与退出码不受影响")

started = []
fake, _ = with_install_and_hc([2], None, 0)   # 第一步就失败：不应启动记录
saved_tk = _with_testkit(start=lambda outq: started.append(1) or "■ 测试记录：SHOULD-NOT")
try:
    r, _ = run_patched(sa.install_all, fake)
finally:
    sa.testkit_start, sa.testkit_stop = saved_tk
check(r.kind == sa.FAIL and not started, "install_all：第一步失败直接返回，不启动测试记录")

saved_tk = _with_testkit(stop=lambda outq: "■ 测试记录：NOTE-STOP")
try:
    r, _ = run(sa.uninstall, [("S", 0)])
finally:
    sa.testkit_start, sa.testkit_stop = saved_tk
check(r.kind == sa.OK and r.code == 0 and r.title == "卸载完成" and r.body.endswith("■ 测试记录：NOTE-STOP"),
      "uninstall：卸载成功后 testkit_stop 的说明并入正文")

saved_tk = _with_testkit(stop=tk_boom)
try:
    r, q = run(sa.uninstall, [("S", 0)])
finally:
    sa.testkit_start, sa.testkit_stop = saved_tk
check(r.kind == sa.OK and r.code == 0 and "■ 测试记录" not in r.body and any("停止记录时出错" in str(x) for x in q.lines),
      "uninstall：testkit_stop 自身出错 → 只记一行，卸载结论不受影响")

check(len(_cleanup_calls) >= 1, "卸载成功的用例走到了收尾清理（文件开头已全局打桩：不碰真实 %TEMP% 的看门狗日志与更新临时目录）")

# ---------------- v1.7.1（2026-12-08，自 2.0 线移植）：安装器副本 + 功能区「检查更新」入口 ----------------
# 约定：副本 = %LOCALAPPDATA%\Programs\AttachLink\AttachLinkSetup.exe；安装成功后放置 / 刷新，卸载时删除；
# 运行中的 exe 删不掉但可以改名 → 改成独一无二的名字，交给隐藏 cmd 在它退出后删除（只删那个名字）。
# 全部打到临时目录：真函数一律显式传 target_path，_local_appdata 只在 mock 里指向临时目录；Tk 窗口一律 withdraw。
import re as _re
import time as _time


def _wf(path, data=b"x"):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as fh:
        fh.write(data)
    return path


def _rf(path):
    with open(path, "rb") as fh:
        return fh.read()


def _gone(path, seconds):
    deadline = _time.time() + seconds
    while _time.time() < deadline and os.path.exists(path):
        _time.sleep(0.2)
    return not os.path.exists(path)


# 从这里起换回真函数（上面的全局打桩只保护既有用例）；真函数一律显式传 target_path，打到临时目录
sa.install_installer_copy, sa.uninstall_installer_copy = _real_install_copy, _real_uninstall_copy

# 本节的日志一律不落盘：不往用户真实的 %TEMP%\AttachLinkSetup.log 追加测试行（setup_gui 按名字另有一份绑定，两个都打掉）
sa.append_log_file = lambda text: None
sg.append_log_file = lambda text: None


# (a) 路径与约定（与加载项源码 src\AttachLink.bas 里的更新常量对表）
with tempfile.TemporaryDirectory() as d:
    base = os.path.join(d, "Local")
    p = sa.installer_copy_path(base)
    check(p == os.path.join(base, "Programs", "AttachLink", "AttachLinkSetup.exe"),
          "installer_copy_path：固定在 …\\Programs\\AttachLink\\AttachLinkSetup.exe")
check(sa.RIBBON_CHECK_MODE == "/ribbon-check-update"
      and sa.RELEASES_URL == "https://github.com/jasonisbrave/attachlink/releases"
      and sa.INSTALLER_COPY_EXE_NAME == "AttachLinkSetup.exe" and sa.is_frozen() is False,
      "安装器副本：参数 / 发布页地址 / 文件名约定；源码运行时 is_frozen() 为 False")
_vba_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "src", "AttachLink.bas")
if os.path.isfile(_vba_path):
    _vba = open(_vba_path, encoding="utf-8").read()
    check(bool(_re.search(r'UPDATE_RIBBON_ARG\s+As String\s*=\s*"/ribbon-check-update"', _vba))
          and bool(_re.search(r'UPDATE_RELEASES_URL\s+As String\s*=\s*"' + _re.escape(sa.RELEASES_URL) + '"', _vba)),
          "安装器副本：加载项源码 AttachLink.bas 的参数名与发布页地址和安装器这一侧一致")
    _m_rel = _re.search(r'UPDATE_INSTALLER_RELATIVE\s+As String\s*=\s*"([^"]+)"', _vba)
    check(_m_rel is not None and _m_rel.group(1) == "\\".join(sa.INSTALLER_COPY_DIR_PARTS + (sa.INSTALLER_COPY_EXE_NAME,)),
          "安装器副本：AttachLink.bas 里的副本相对路径 = Programs\\AttachLink\\AttachLinkSetup.exe，与安装器这一侧一致")
else:
    check(False, "安装器副本：找不到 src\\AttachLink.bas，无法对表功能区那一侧的约定")

# (b) 清理残留：只认预期位置与两个固定前缀；副本不在才连日志、空目录一起清
with tempfile.TemporaryDirectory() as d:
    base = os.path.join(d, "Local")
    folder = os.path.join(base, "Programs", "AttachLink")
    os.makedirs(folder)
    other = os.path.join(d, "elsewhere")
    junk_other = _wf(os.path.join(other, "AttachLinkSetup.exe.bak-123"))
    with mock.patch.object(sa, "_local_appdata", lambda: base):
        check(sa._sweep_copy_dir(other) == 0 and os.path.exists(junk_other),
              "_sweep_copy_dir：不是预期位置的目录不动")
        check(sa._sweep_copy_dir(os.path.join(d, "no-such-dir")) == 0, "_sweep_copy_dir：目录不存在 → 0")
        stale = [_wf(os.path.join(folder, n)) for n in ("AttachLinkSetup.exe.bak-abc", "AttachLinkSetup.exe.remove-me-1-abcd")]
        keep = _wf(os.path.join(folder, "other.txt"), b"keep")
        logf = _wf(os.path.join(folder, "AttachLinkSetup.log"), b"log")
        n = sa._sweep_copy_dir(folder)
        check(n == 3 and not any(os.path.exists(f) for f in stale) and not os.path.exists(logf)
              and os.path.exists(keep) and os.path.isdir(folder),
              "_sweep_copy_dir：预期位置 → 清 .bak-* / .remove-me-*；副本不在 → 连日志一起清；别的文件和目录保留")
        copy_path = _wf(os.path.join(folder, "AttachLinkSetup.exe"), b"me")
        _wf(logf, b"log")
        _wf(stale[0], b"x")
        check(sa._sweep_copy_dir(folder) == 1 and os.path.exists(logf) and os.path.exists(copy_path),
              "_sweep_copy_dir：副本还在 → 日志快照保留，只清残留文件")

    # (c) 放置 / 刷新副本（只在发布版下进行；源码运行不动磁盘）
    me = _wf(os.path.join(d, "download", "AttachLinkSetup.exe"), b"ME-V1")
    q = Q()
    res = sa.install_installer_copy(q, running_exe=me, target_path=copy_path)
    check(res["status"] == "not-frozen" and res["ok"] is False and _rf(copy_path) == b"me",
          "install_installer_copy：源码运行 → not-frozen，不往磁盘写")
    check(any("源码运行" in str(x) for x in q.lines), "install_installer_copy：源码运行也记一行日志")
    with mock.patch.object(sa, "is_frozen", lambda: True), mock.patch.object(sa, "_local_appdata", lambda: base):
        q = Q()
        res = sa.install_installer_copy(q, running_exe=me, target_path=copy_path)
        check(res["ok"] is True and res["status"] == "installed" and _rf(copy_path) == b"ME-V1",
              "install_installer_copy：发布版 → 把本安装器复制到副本位置（installed）")
        check(any("已放置 / 更新" in str(x) and copy_path in str(x) and "检查更新" in str(x) for x in q.lines),
              "install_installer_copy：日志写明副本位置与用途（功能区「检查更新」）")
        _wf(me, b"ME-V2")
        res = sa.install_installer_copy(Q(), running_exe=me, target_path=copy_path)
        check(res["ok"] is True and res["status"] == "installed" and _rf(copy_path) == b"ME-V2",
              "install_installer_copy：覆盖安装 → 副本刷新成新内容（旧副本不留下）")
        res = sa.install_installer_copy(Q(), running_exe=copy_path, target_path=copy_path)
        check(res["ok"] is True and res["status"] == "same" and _rf(copy_path) == b"ME-V2",
              "install_installer_copy：本安装器就是副本 → same，不自己复制自己")
        base2 = os.path.join(d, "Local2")
        _wf(os.path.join(base2, "Programs", "AttachLink"), b"not-a-dir")     # 目标目录被同名文件挡住
        q = Q()
        res = sa.install_installer_copy(q, running_exe=me, target_path=sa.installer_copy_path(base2))
        check(res["ok"] is False and res["status"] == "failed" and any("不影响安装结果" in str(x) for x in q.lines),
              "install_installer_copy：放不下 → failed 只记一行，不抛异常")

    # (d) 卸载时删除副本
    with mock.patch.object(sa, "_local_appdata", lambda: base):
        try:
            os.remove(copy_path)
            _wf(stale[0], b"x")
            q = Q()
            res = sa.uninstall_installer_copy(q, target_path=copy_path)
            check(res["ok"] is True and res["status"] == "absent" and "顺手清理" in res["message"]
                  and not os.path.exists(stale[0]) and any("无需删除" in str(x) for x in q.lines),
                  "uninstall_installer_copy：本来没有副本 → absent，顺手清上次留下的文件")
            os.remove(keep)          # 目录里只剩副本 = 真实卸载时的样子
            _wf(copy_path, b"OLD")
            q = Q()
            res = sa.uninstall_installer_copy(q, target_path=copy_path)
            check(res["ok"] is True and res["status"] == "removed" and not os.path.exists(copy_path)
                  and not os.path.exists(folder) and res["message"] == "安装器副本已删除",
                  "uninstall_installer_copy：副本没在运行 → removed，副本与空目录一起消失")
            # 本安装器就是副本（从功能区打开的窗口里点了卸载）：改名 + 交给后台删除；之后以改后的名字为准
            _wf(copy_path, b"ME")
            calls = []
            def _later(renamed, fld):
                calls.append((renamed, fld)); return True
            with mock.patch.object(sa, "_running_exe_for_copy", lambda: copy_path):
                q = Q()
                res = sa.uninstall_installer_copy(q, target_path=copy_path, delete_later=_later)
                check(res["status"] == "deferred" and res["ok"] is True and calls == [(res["path"], folder)],
                      "uninstall_installer_copy：本安装器就是副本 → deferred，把改名文件和目录交给后台删除")
                check(res["path"].startswith(copy_path + ".remove-me-") and os.path.exists(res["path"])
                      and not os.path.exists(copy_path) and _rf(res["path"]) == b"ME",
                      "uninstall_installer_copy：运行中的副本删不掉 → 改成独一无二的名字，内容不变")
                check("本安装器就是那份副本" in res["message"] and "自动删除" in res["message"]
                      and any(res["message"] in str(x) and res["path"] in str(x) for x in q.lines),
                      "uninstall_installer_copy：deferred 的说明写明原因、去向，并进日志")
            check(sa._RENAMED_SELF == res["path"] and sa._running_exe_for_copy() == res["path"],
                  "卸载后给自己改过名 → 之后「本安装器」以改后的名字为准")
            os.remove(res["path"])
            sa._RENAMED_SELF = None      # 下面换场景：本安装器不再是副本
            # 后台删除没安排上：如实说「已改名」，不说「自动删除」
            _wf(copy_path, b"ME")
            with mock.patch.object(sa, "_running_exe_for_copy", lambda: copy_path):
                res = sa.uninstall_installer_copy(Q(), target_path=copy_path, delete_later=lambda r, f: False)
                check(res["status"] == "deferred" and res["ok"] is False and "自动删除" not in res["message"]
                      and "已改名" in res["message"],
                      "uninstall_installer_copy：后台删除没安排上 → ok=False，说明里不承诺自动删除")
                os.remove(res["path"])
                _wf(copy_path, b"ME")
                def _boom_later(r, f):
                    raise OSError("spawn failed")
                res = sa.uninstall_installer_copy(Q(), target_path=copy_path, delete_later=_boom_later)
                check(res["status"] == "deferred" and res["ok"] is False and "安排自动删除时出错" in res["message"],
                      "uninstall_installer_copy：后台删除启动出错 → ok=False，说明里带原因和手动删除提示")
                os.remove(res["path"])
            # 副本被别的进程开着（另一个「检查更新」窗口）：删不掉 → 同样改名 + 后台删除；自己不受影响
            _wf(copy_path, b"OTHER")
            with mock.patch.object(sa, "_RENAMED_SELF", None):
                with mock.patch.object(sa.os, "remove", side_effect=PermissionError(13, "in use")):
                    res = sa.uninstall_installer_copy(Q(), target_path=copy_path, delete_later=_later)
                check(res["status"] == "deferred" and "正在使用" in res["message"] and sa._RENAMED_SELF is None
                      and calls[-1] == (res["path"], folder),
                      "uninstall_installer_copy：副本正被别的窗口使用 → deferred（正在使用），不算到自己头上")
            os.remove(res["path"])
            # 不是文件（同名文件夹）：不动，如实记 failed
            os.makedirs(copy_path)
            q = Q()
            res = sa.uninstall_installer_copy(q, target_path=copy_path)
            check(res["status"] == "failed" and os.path.isdir(copy_path) and any("不是文件" in str(x) for x in q.lines),
                  "uninstall_installer_copy：副本位置是个文件夹 → 不按副本处理，只记一行")
            os.rmdir(copy_path)
        finally:
            sa._RENAMED_SELF = None

# (e) 后台删除：命令行文本 + 真实 cmd 的行为（隐藏窗口；被占用就等，解除后删；到期放手）
with tempfile.TemporaryDirectory() as d:
    folder = os.path.join(d, "Prog", "AttachLink")
    copy_path = os.path.join(folder, "AttachLinkSetup.exe")
    log_path = os.path.join(folder, "AttachLinkSetup.log")
    rn = os.path.join(folder, "AttachLinkSetup.exe.remove-me-1-unit")
    cmd = sa._delete_later_command(rn, folder)
    check(cmd.startswith("cmd.exe /d /c ") and f"in (1,1,{sa._DELETE_LATER_SECONDS // 2})" in cmd
          and f'"{rn}"' in cmd and f'"{copy_path}"' in cmd and f'"{log_path}"' in cmd and f'rd "{folder}"' in cmd,
          "后台删除命令：cmd /d /c + 轮次上限 + 只认改名文件 / 副本 / 日志 / 目录这几个固定路径")
    # e1 被占用：等到解除再删；副本不在 → 连日志和空目录一起清
    _wf(rn, b"renamed")
    _wf(log_path, b"log")
    fh = open(rn, "rb")          # 独占句柄 = 正在运行的 exe（删不掉）
    try:
        with mock.patch.object(sa, "_DELETE_LATER_SECONDS", 60):
            check(sa._spawn_delete_later(rn, folder) is True, "后台删除：隐藏 cmd 启动成功（返回 True）")
            _time.sleep(3.5)
            check(os.path.exists(rn), "后台删除：文件还被占用时不删、继续等")
            fh.close()
            check(_gone(rn, 20), "后台删除：占用解除后删掉改名文件")
            _took = _time.time()
            check(_gone(folder, 20), "后台删除：副本不在 → 连日志快照和空目录一起清")
            print(f"info: 后台删除（60 秒上限）从文件删掉到目录清掉用了 {_time.time() - _took:.1f} 秒")
    finally:
        if not fh.closed:
            fh.close()
    # e2 副本还在（卸载后又装了一次）：只删改名文件，副本和目录都留着
    folder2 = os.path.join(d, "Prog2", "AttachLink")
    copy2 = _wf(os.path.join(folder2, "AttachLinkSetup.exe"), b"new")
    rn2 = _wf(os.path.join(folder2, "AttachLinkSetup.exe.remove-me-2-unit"), b"r")
    with mock.patch.object(sa, "_DELETE_LATER_SECONDS", 8):
        check(sa._spawn_delete_later(rn2, folder2) is True, "后台删除：第二个实例启动成功")
        check(_gone(rn2, 20), "后台删除：没被占用的改名文件很快删掉")
        _time.sleep(1.5)
        check(os.path.exists(copy2) and os.path.isdir(folder2),
              "后台删除：副本还在 → 只删改名文件，新放的副本和目录不动")
    # e3 一直被占用：到期放手退出，不会无限挂着
    folder3 = os.path.join(d, "Prog3", "AttachLink")
    rn3 = _wf(os.path.join(folder3, "AttachLinkSetup.exe.remove-me-3-unit"), b"r")
    fh3 = open(rn3, "rb")
    try:
        with mock.patch.object(sa, "_DELETE_LATER_SECONDS", 8):
            sa._spawn_delete_later(rn3, folder3)
            _time.sleep(12)
            check(os.path.exists(rn3), "后台删除：到期仍被占用 → 文件保留")
            fh3.close()
            _time.sleep(3)
            check(os.path.exists(rn3), "后台删除：到期已放手退出（之后解锁也不会再被删）")
    finally:
        if not fh3.closed:
            fh3.close()

# (f) 功能区入口的检查动作：结果原样返回；多几行说明；失败给发布页
saved_f = (sa.check_update, sa.is_elevated)
try:
    for kind, code, title in ((sa.OK, 0, "已是最新版本"), (sa.PARTIAL, 20, "发现新版本 v9.9.9"),
                              (sa.FAIL, 21, "检查更新失败")):
        rec = _Recorder(sa.ActionResult(kind, code, title, "body"))
        sa.check_update = rec
        sa.is_elevated = lambda: False
        q = Q()
        res = sa.ribbon_check_update(q, "https://m/", "http://127.0.0.1:9/j")
        txt = "".join(q.lines)
        check(res.kind == kind and res.code == code and res.title == title
              and rec.calls and rec.calls[0][0][1:] == ("https://m/", "http://127.0.0.1:9/j"),
              f"ribbon_check_update：{title} → 结果原样返回（退出码 {code}），附加参数透传")
        check(bool(q.lines) and q.lines[0].startswith("这是从 Excel 功能区「检查更新」打开的窗口"),
              f"ribbon_check_update：{title} → 日志第一行说明这是功能区打开的窗口")
        check((sa.RELEASES_URL in txt) == (kind == sa.FAIL),
              f"ribbon_check_update：{title} → {'失败时给出发布页地址' if kind == sa.FAIL else '不失败不给发布页地址'}")
        check("管理员身份运行" not in txt, f"ribbon_check_update：{title} → 普通权限不加管理员提示")
    sa.is_elevated = lambda: True
    q = Q()
    sa.ribbon_check_update(q)
    txt = "".join(q.lines)
    check("管理员身份运行" in txt and sa.installer_copy_path() in txt and "普通桌面" in txt,
          "ribbon_check_update：Excel 以管理员身份运行 → 提示到普通桌面重新运行，并给出副本的实际路径")
finally:
    sa.check_update, sa.is_elevated = saved_f

# (g) 命令行 /ribbon-check-update --silent：退出码同 /check-update，附加参数透传
saved_g = (sa.ribbon_check_update, sa.save_log_beside_exe, sa.append_log_file)
try:
    sa.save_log_beside_exe = lambda *a, **k: ""   # 不往源码目录写日志快照
    sa.append_log_file = lambda text: None        # 不往用户真实的 %TEMP%\AttachLinkSetup.log 追加测试行
    rec = _Recorder(sa.ActionResult(sa.OK, 0, "已是最新版本", "…"))
    sa.ribbon_check_update = rec
    with mock.patch.object(_sys, "argv", ["setup_gui.py", "/ribbon-check-update"]):
        with contextlib.redirect_stdout(io.StringIO()):
            code = sa.run_cli("/ribbon-check-update")
    check(code == 0 and rec.calls and rec.calls[0][0][1:] == (None, None),
          "run_cli：/ribbon-check-update → 退出码 0，附加参数缺省为 None")
    with mock.patch.object(_sys, "argv", ["setup_gui.py", "/ribbon-check-update", "--mirror", "https://m/",
                                          "--manifest-url", "http://127.0.0.1:9/j"]):
        with contextlib.redirect_stdout(io.StringIO()):
            sa.run_cli("/ribbon-check-update")
    check(rec.calls[-1][0][1:] == ("https://m/", "http://127.0.0.1:9/j"),
          "run_cli：/ribbon-check-update 的 --mirror / --manifest-url 透传")
    for kind, code, title in ((sa.PARTIAL, 20, "发现新版本 v9.9.9"), (sa.FAIL, 21, "检查更新失败")):
        rec.ret = sa.ActionResult(kind, code, title, "…")
        with mock.patch.object(_sys, "argv", ["setup_gui.py", "/ribbon-check-update"]):
            with contextlib.redirect_stdout(io.StringIO()):
                got = sa.run_cli("/ribbon-check-update")
        check(got == code, f"run_cli：/ribbon-check-update {title} → 退出码 {code}")
finally:
    sa.ribbon_check_update, sa.save_log_beside_exe, sa.append_log_file = saved_g

# (h) 启动分流：/ribbon-check-update 开窗口（退出码 = 检查结果）；带 --silent 走命令行；其它启动不变
class _FakeApp:
    last = None
    exit_code = 0
    def __init__(self, handoff=None, autostart_install=False, ribbon_check=False):
        self.handoff, self.autostart_install, self.ribbon_check = handoff, autostart_install, ribbon_check
        _FakeApp.last = self
    def run(self):
        return _FakeApp.exit_code

def _main(argv):
    with mock.patch.object(_sys, "argv", argv):
        try:
            sg.main()
            return "no-exit"
        except SystemExit as e:
            return e.code

saved_h = (sg.App, sg.handle_update_handoff, sg.run_cli)
try:
    hand = {"attempted": True, "ok": True, "message": "m", "old_exe": "o", "status": "replaced", "backup": None}
    sg.handle_update_handoff = lambda: hand
    sg.App = _FakeApp
    _FakeApp.exit_code = 20
    check(_main(["AttachLinkSetup.exe", "/ribbon-check-update"]) == 20
          and _FakeApp.last.ribbon_check is True and _FakeApp.last.handoff is hand
          and _FakeApp.last.autostart_install is False,
          "main：/ribbon-check-update → 功能区窗口模式（先做交接自检），退出码取关窗时的检查结果")
    check(_main(["AttachLinkSetup.exe", "/RIBBON-CHECK-UPDATE", "--manifest-url", "http://127.0.0.1:9/j"]) == 20
          and _FakeApp.last.ribbon_check is True,
          "main：参数不分大小写；带 --manifest-url 仍开窗口")
    rec_cli = _Recorder(21)
    sg.run_cli = rec_cli
    check(_main(["AttachLinkSetup.exe", "/ribbon-check-update", "--silent"]) == 21
          and rec_cli.calls and rec_cli.calls[0][0] == ("/ribbon-check-update",),
          "main：/ribbon-check-update --silent → 走命令行，不开窗口")
    check(_main(["AttachLinkSetup.exe", "/ribbon-check-update", "--SILENT"]) == 21,
          "main：--silent 不分大小写")
    rec_cli.calls.clear()
    _FakeApp.exit_code = 0
    check(_main(["AttachLinkSetup.exe"]) == "no-exit" and _FakeApp.last.ribbon_check is False
          and _FakeApp.last.autostart_install is False and _FakeApp.last.handoff is hand and not rec_cli.calls,
          "main：普通启动不变（不传功能区标记）")
    _main(["AttachLinkSetup.exe", "--autostart-install"])
    check(_FakeApp.last.autostart_install is True and _FakeApp.last.ribbon_check is False,
          "main：--autostart-install 的交接启动不变")
    check(_main(["AttachLinkSetup.exe", "/check-update"]) == 21
          and rec_cli.calls and rec_cli.calls[-1][0] == ("/check-update",),
          "main：/check-update 仍走命令行")
finally:
    sg.App, sg.handle_update_handoff, sg.run_cli = saved_h

# (i) 窗口逻辑（Tk 根窗口一律 withdraw，不上桌面）
class _HiddenRoot(sg.tk.Tk):
    def __init__(self, *a, **k):
        super().__init__(*a, **k)
        self.withdraw()

saved_i = (sg.tk.Tk, sg.save_gui_log_snapshot, sa.check_update)
apps = []
snap_calls = []
try:
    sg.tk.Tk = _HiddenRoot
    sg.save_gui_log_snapshot = lambda text, *a, **k: snap_calls.append(text)
    app = sg.App(handoff=None, ribbon_check=True)
    apps.append(app)
    check("（从功能区打开）" in app.root.title() and app.ribbon_check is True and app.ribbon_exit_code is None,
          "App（功能区模式）：标题注明「从功能区打开」，退出码初始为空")
    _after = app.root.tk.call("after", "info")
    _scripts = [app.root.tk.call("after", "info", i)[0] for i in _after]
    check(any("act_check_update" in s for s in _scripts) and any("_drain_queue" in s for s in _scripts),
          "App（功能区模式）：已排定「打开后自动检查」，队列轮询照常")
    plain = sg.App(handoff=None)
    apps.append(plain)
    _scripts_plain = [plain.root.tk.call("after", "info", i)[0] for i in plain.root.tk.call("after", "info")]
    check(not any("act_check_update" in s for s in _scripts_plain) and "（从功能区打开）" not in plain.root.title(),
          "App（普通启动）：不自动检查，标题不变")
    _ok = sa.ActionResult(sa.OK, 0, "已是最新版本", "当前版本 v1 已是最新。")
    _new = sa.ActionResult(sa.PARTIAL, 20, "发现新版本 v9.9.9", "最新版本为 v9.9.9（当前 v1）。", "点「一键更新」即可自动下载并安装")
    _bad = sa.ActionResult(sa.FAIL, 21, "检查更新失败", "未能获取最新版本信息。", "可稍后重试")
    for result, want in ((_ok, 0), (_new, 20), (_bad, 21)):
        a = sg.App(handoff=None, ribbon_check=True)
        apps.append(a)
        a.root.mainloop = lambda: None
        a._finish_check(result)
        check(a.ribbon_exit_code == want and a.run() == want and a.status.cget("text").startswith(("✓ " if want == 0 else "⚠ ")),
              f"App（功能区模式）：{result.title} → 退出码 {want}，状态栏照常显示结果")
    a = sg.App(handoff=None, ribbon_check=True)
    apps.append(a)
    a._finish_check(_bad)
    _log_bad = a.logbox.get("1.0", "end-1c")
    check("检查更新失败" in _log_bad and sa.RELEASES_URL in _log_bad and "可稍后重试" in _log_bad,
          "App（功能区模式）：检查失败 → 日志里写明原因、建议和发布页地址")
    a = sg.App(handoff=None, ribbon_check=True)
    apps.append(a)
    a._finish_check(_new)
    check("一键更新" in a.logbox.get("1.0", "end-1c") and "先保存并关闭 Excel" in a.logbox.get("1.0", "end-1c"),
          "App（功能区模式）：有新版本 → 日志里说明怎么更新（先保存并关闭 Excel）")
    plain._finish_check(_new)
    check(plain.ribbon_exit_code is None, "App（普通启动）：检查结果不产生退出码")
    # 关窗：功能区窗口空闲时直接关并存日志快照
    a = sg.App(handoff=None, ribbon_check=True)
    apps.append(a)
    destroyed = []
    a.root.destroy = lambda: destroyed.append(1)
    n0 = len(snap_calls)
    a._on_close()
    check(destroyed == [1] and len(snap_calls) == n0 + 1, "App（功能区模式）：空闲时关窗 → 直接关，并留日志快照")
    destroyed2 = []
    plain.root.destroy = lambda: destroyed2.append(1)
    n1 = len(snap_calls)
    plain._on_close()
    check(destroyed2 == [1] and len(snap_calls) == n1, "App（普通启动）：空闲时关窗行为不变（直接关）")
    # 检查进行中关窗：功能区窗口允许中断（退出码 21）；普通窗口照旧拒绝
    class _Alive:
        def is_alive(self):
            return True

    a = sg.App(handoff=None, ribbon_check=True)
    apps.append(a)
    a.worker = _Alive()
    a.current_action = "check_update"
    destroyed = []
    a.root.destroy = lambda: destroyed.append(1)
    warns = []
    with mock.patch.object(sg.messagebox, "showwarning", lambda *ar, **kw: warns.append(ar)):
        a._on_close()
        check(destroyed == [1] and a.ribbon_exit_code == 21 and not warns,
              "App（功能区模式）：检查进行中关窗 → 允许（退出码 21），不弹「正在进行」")
        plain.worker = _Alive()
        plain.current_action = "check_update"
        destroyed2 = []
        plain.root.destroy = lambda: destroyed2.append(1)
        plain._on_close()
        check(not destroyed2 and len(warns) == 1, "App（普通启动）：检查进行中关窗 → 照旧弹窗拒绝")
        # 功能区窗口里点了安装 / 更新：同样拒绝半途关窗
        for action in ("install_all", "apply_update", "uninstall"):
            a.worker = _Alive()
            a.current_action = action
            a.root.destroy = lambda: destroyed.append(9)
            before = len(destroyed)
            a._on_close()
            check(len(destroyed) == before and len(warns) == 2,
                  f"App（功能区模式）：{action} 进行中关窗 → 拒绝半途关窗")
            warns.pop()
        a.worker = None
        a.current_action = ""
finally:
    sg.tk.Tk, sg.save_gui_log_snapshot, sa.check_update = saved_i
    for _a in apps:
        try:
            _a.root.__dict__.pop("destroy", None)
            _a.root.destroy()
        except Exception:
            pass

# (i2) 关窗收尾（2026-12-08 oracle S1）：在途关窗先落盘日志快照再关窗；自动关窗测试钩子 _test_autoclose_ms。
# 不开窗口：用 sg.App.__new__(sg.App) 造壳对象，root / logbox / worker 全用桩。
def _shell_app(worker_alive, ribbon_check, current_action="check_update", ribbon_exit_code=None):
    app = sg.App.__new__(sg.App)
    app.worker = types.SimpleNamespace(is_alive=lambda: worker_alive)
    app.ribbon_check = ribbon_check
    app.current_action = current_action
    app.ribbon_exit_code = ribbon_exit_code
    destroyed = []
    app.root = types.SimpleNamespace(destroy=lambda: destroyed.append(1), _destroyed=destroyed)
    app.logbox = types.SimpleNamespace(get=lambda a, b: "log line 1\nlog line 2\n")
    return app

saved_i2 = (sg.save_gui_log_snapshot,)
snap_i2 = []
try:
    sg.save_gui_log_snapshot = lambda *a, **k: snap_i2.append(a)
    # 在途关窗（功能区入口 + 检查更新还没结束）：先把日志快照落盘（带说明），再关窗，退出码 21，不弹警告
    app = _shell_app(worker_alive=True, ribbon_check=True)
    warns_i2 = []
    with mock.patch.object(sg.messagebox, "showwarning", side_effect=AssertionError("不应弹警告")), \
         mock.patch.object(sg, "save_gui_log_snapshot", lambda *a, **k: snap_i2.append(a)):
        app._on_close()
    check(app.root._destroyed == [1] and app.ribbon_exit_code == 21,
          "App（在途关窗）：先落盘快照再关窗，退出码 21")
    check(snap_i2 == [("log line 1\nlog line 2\n", sg.CLOSED_INFLIGHT_NOTE)],
          "App（在途关窗）：快照存的是关窗时的日志内容 + 在途说明")
    # 检查还没开始就关窗（队列空、无结果）：退出码 21，快照带「还没有结果」说明（2026-12-08 补充：
    # 探针发现「开窗 400ms 内关窗」这条路径原先会漏成退出码 0——功能区入口没有结果绝不能退出 0）
    snap_i2.clear()
    app = _shell_app(worker_alive=False, ribbon_check=True, current_action="", ribbon_exit_code=None)
    app.outq = _queue.Queue()
    with mock.patch.object(sg.messagebox, "showwarning", side_effect=AssertionError("不应弹警告")):
        app._on_close()
    check(app.root._destroyed == [1] and app.ribbon_exit_code == 21,
          "App（无结果关窗）：检查还没开始就关窗 → 退出码 21，不退出 0")
    check(snap_i2 == [("log line 1\nlog line 2\n", sg.CLOSED_NO_RESULT_NOTE)],
          "App（无结果关窗）：快照带「还没有结果」说明")

    # 关窗时队列里已有结果、界面还没取走：先取完队列（日志进日志框、随快照落盘），按结果给退出码
    def _drain_case(kind, code, want_note):
        app = _shell_app(worker_alive=False, ribbon_check=True, current_action="check_update", ribbon_exit_code=None)
        app.outq = _queue.Queue()
        app.logbox = types.SimpleNamespace()
        _lines = []
        app.logbox.insert = lambda *a: _lines.append(a[1])
        app.logbox.get = lambda a, b: "".join(_lines)
        app.logbox.see = lambda *a: None
        app.logbox.configure = lambda **k: None
        app.status = types.SimpleNamespace(configure=lambda **k: None)
        app._hide_banner = lambda: None
        app._show_banner = lambda **k: None
        app._set_buttons_state = lambda state: None
        app.ver = "1.7.0"
        app.outq.put("日志一行 A"); app.outq.put("日志一行 B")
        app.outq.put(("__DONE__", sa.ActionResult(kind, code, "标题X", "正文X", "")))
        snap_i2.clear()
        with mock.patch.object(sg.messagebox, "showwarning", side_effect=AssertionError("不应弹警告")):
            app._on_close()
        return app, _lines

    app, _lines = _drain_case(sa.FAIL, 21, True)
    check(app.ribbon_exit_code == 21 and app.root._destroyed == [1] and _lines[:2] == ["日志一行 A\n", "日志一行 B\n"]
          and snap_i2 and snap_i2[0][0].startswith("日志一行 A\n日志一行 B\n"),
          "App（队列已有失败结果）：取完队列再关窗 → 退出码 21，两行日志进了快照")
    app, _lines = _drain_case(sa.OK, 0, False)
    check(app.ribbon_exit_code == 0 and app.root._destroyed == [1] and _lines[:2] == ["日志一行 A\n", "日志一行 B\n"]
          and snap_i2 == [("日志一行 A\n日志一行 B\n",)],
          "App（队列已有「已是最新」结果）：取完队列再关窗 → 退出码 0，快照不带说明")
    app, _lines = _drain_case(sa.PARTIAL, 20, False)
    check(app.ribbon_exit_code == 20 and app.root._destroyed == [1]
          and snap_i2 and snap_i2[0][0].startswith("日志一行 A\n日志一行 B\n") and len(snap_i2[0]) == 1,
          "App（队列已有「有新版本」结果）：取完队列再关窗 → 退出码 20，快照不带说明")
    # 普通启动 + 在途：照旧弹警告、不关窗、不存快照
    snap_i2.clear()
    app = _shell_app(worker_alive=True, ribbon_check=False)
    warns_i2 = []
    with mock.patch.object(sg.messagebox, "showwarning", lambda *ar, **kw: warns_i2.append(ar)):
        app._on_close()
    check(app.root._destroyed == [] and len(warns_i2) == 1 and snap_i2 == [],
          "App（普通启动在途关窗）：仍弹警告、不关窗、不存快照")
    # _test_autoclose_ms：只有「毫秒数合法 + 清单地址指向回环」才返回数值，其余一律 None
    _saved_env = (os.environ.get(sg.TEST_AUTOCLOSE_ENV), os.environ.get(sa.ENV_MANIFEST_URL))
    try:
        os.environ.pop(sg.TEST_AUTOCLOSE_ENV, None); os.environ.pop(sa.ENV_MANIFEST_URL, None)
        check(sg._test_autoclose_ms() is None, "_test_autoclose_ms：无环境变量 → None")
        os.environ[sg.TEST_AUTOCLOSE_ENV] = "1500"; os.environ[sa.ENV_MANIFEST_URL] = "https://example.com/x.json"
        check(sg._test_autoclose_ms() is None, "_test_autoclose_ms：毫秒数合法但清单地址不是回环 → None")
        os.environ[sa.ENV_MANIFEST_URL] = "http://127.0.0.1:9/x.json"
        check(sg._test_autoclose_ms() == 1500, "_test_autoclose_ms：回环清单地址 + 1500 → 1500")
        os.environ[sg.TEST_AUTOCLOSE_ENV] = "abc"
        check(sg._test_autoclose_ms() is None, "_test_autoclose_ms：毫秒数不是数字 → None")
    finally:
        for _k, _v in zip((sg.TEST_AUTOCLOSE_ENV, sa.ENV_MANIFEST_URL), _saved_env):
            if _v is None:
                os.environ.pop(_k, None)
            else:
                os.environ[_k] = _v
finally:
    sg.save_gui_log_snapshot = saved_i2[0]

# (j) 接线：安装成功 → 放置副本；卸载成功 → 删除副本；失败不碰；副本步骤出问题不改结论
saved_j = (sa.install_installer_copy, sa.uninstall_installer_copy)
try:
    calls = []
    def _rec_install(outq, *a, **k):
        calls.append("install")
        return {"ok": True, "status": "installed", "path": "X", "message": "已放置 / 更新"}
    def _rec_uninstall(status, message):
        def stub(outq, *a, **k):
            calls.append("uninstall")
            return {"ok": True, "status": status, "path": "X", "message": message}
        return stub
    def _boom(outq, *a, **k):
        raise RuntimeError("boom")
    sa.install_installer_copy, sa.uninstall_installer_copy = _rec_install, _rec_uninstall("absent", "本机没有安装器副本")
    r, q = run(sa.install_all, [("S", 0), ("E", 0)])
    check(calls == ["install"] and r.kind == sa.OK and r.code == 0, "一键安装成功 → 放置安装器副本一次，结论不变")
    calls.clear()
    r, q = run(sa.standard_install, [("S", 0)])
    check(calls == ["install"] and r.kind == sa.OK and r.code == 0 and "安装器副本" not in r.dialog_text("X"),
          "仅安装加载项成功 → 也放置安装器副本一次，结果正文不加话")
    calls.clear()
    r, q = run(sa.standard_install, [("S", 2)])
    check(not calls and r.code == 2, "安装失败（Excel 在运行）→ 不碰安装器副本")
    sa.install_installer_copy = _boom
    r, q = run(sa.standard_install, [("S", 0)])
    check(r.kind == sa.OK and r.code == 0 and any("不影响安装结果" in str(x) for x in q.lines),
          "放置副本时出异常 → 只记一行，安装结论不变")
    sa.install_installer_copy = _rec_install
    calls.clear()
    sa.uninstall_installer_copy = _rec_uninstall("removed", "安装器副本已删除")
    r, q = run(sa.uninstall, [("S", 0)])
    check(calls == ["uninstall"] and r.kind == sa.OK and r.code == 0 and "安装器副本已删除" in r.body,
          "卸载成功 → 删除安装器副本一次，正文如实写明")
    sa.uninstall_installer_copy = _rec_uninstall("deferred", "本安装器就是那份副本，正在运行、现在删不掉：已改名，它关闭后自动删除")
    r, q = run(sa.uninstall, [("S", 0)])
    check("它关闭后自动删除" in r.body and r.code == 0, "卸载成功（本安装器就是副本）→ 正文说明改名文件会自动删除")
    sa.uninstall_installer_copy = _rec_uninstall("absent", "本机没有安装器副本")
    r, q = run(sa.uninstall, [("S", 0)])
    check("安装器副本" not in r.body and r.code == 0, "卸载成功（本来没有副本）→ 正文不加话")
    calls.clear()
    r, q = run(sa.uninstall, [("S", 8)])
    check(not calls and r.code == 8, "卸载有残留（exit 8）→ 不碰安装器副本")
    sa.uninstall_installer_copy = _boom
    r, q = run(sa.uninstall, [("S", 0)])
    check(r.kind == sa.OK and r.code == 0 and any("不影响卸载结果" in str(x) for x in q.lines),
          "删除副本时出异常 → 只记一行，卸载结论不变")
finally:
    sa.install_installer_copy, sa.uninstall_installer_copy = saved_j

# (k) 网络标记（Zone.Identifier）：用户从网上下载的安装器带着它。功能区「检查更新」会直接运行这份副本（VBA 经 WScript.Shell.Run
#     建进程启动，不是双击打开）；副本若带着网络标记，可能被系统的安全提示拦一下（2.0 线在实测）。副本必须是逐字节复制（只写主数据流）。
import ctypes as _ctypes
import inspect as _inspect
import shutil as _shutil
from ctypes import wintypes as _wt


class _WIN32_FIND_STREAM_DATA(_ctypes.Structure):
    _fields_ = [("StreamSize", _ctypes.c_longlong), ("cStreamName", _ctypes.c_wchar * 296)]


def _streams(path):
    """枚举文件的 NTFS 数据流名（'::$DATA'、':Zone.Identifier:$DATA' …）；读不了返回空表。"""
    k32 = _ctypes.WinDLL("kernel32", use_last_error=True)
    k32.FindFirstStreamW.argtypes = [_wt.LPCWSTR, _ctypes.c_int, _ctypes.POINTER(_WIN32_FIND_STREAM_DATA), _wt.DWORD]
    k32.FindFirstStreamW.restype = _wt.HANDLE
    k32.FindNextStreamW.argtypes = [_wt.HANDLE, _ctypes.POINTER(_WIN32_FIND_STREAM_DATA)]
    k32.FindNextStreamW.restype = _ctypes.c_int
    k32.FindClose.argtypes = [_wt.HANDLE]
    data = _WIN32_FIND_STREAM_DATA()
    handle = k32.FindFirstStreamW(path, 0, _ctypes.byref(data), 0)      # 0 = FindStreamInfoStandard
    if handle is None or handle in (-1, 0xFFFFFFFFFFFFFFFF):
        return []
    names = []
    try:
        while True:
            names.append(str(data.cStreamName))
            if not k32.FindNextStreamW(handle, _ctypes.byref(data)):
                break
    finally:
        k32.FindClose(handle)
    return names


def _has_motw(path):
    return any(s.startswith(":Zone.Identifier") for s in _streams(path))


with tempfile.TemporaryDirectory() as d:
    me = _wf(os.path.join(d, "download", "AttachLinkSetup.exe"), b"ME-MOTW")
    with open(me + ":Zone.Identifier", "wb") as f:
        f.write(b"[ZoneTransfer]\r\nZoneId=3")
    check(_has_motw(me) and "::$DATA" in _streams(me),
          "网络标记：测试用的源文件带着 Zone.Identifier（前提；这台机器的临时目录不支持数据流时这条会失败）")
    base = os.path.join(d, "Local")
    copy_path = sa.installer_copy_path(base)
    with mock.patch.object(sa, "is_frozen", lambda: True), mock.patch.object(sa, "_local_appdata", lambda: base):
        res = sa.install_installer_copy(Q(), running_exe=me, target_path=copy_path)
    check(res["ok"] is True and res["status"] == "installed" and _rf(copy_path) == b"ME-MOTW",
          "网络标记：带标记的源文件照样能放置副本（内容逐字节相同）")
    check(not _has_motw(copy_path) and _streams(copy_path) == ["::$DATA"],
          f"install_installer_copy：副本不带网络标记，只有主数据流（实际：{_streams(copy_path)}）")
    check(_has_motw(me), "网络标记：源文件自己的标记没被动（不去清用户下载目录里的文件）")
    c2 = os.path.join(d, "copy2.exe")
    _shutil.copy2(me, c2)
    if _sys.version_info >= (3, 14):
        check(_has_motw(c2), "对照：这台机器的 Python 上 shutil.copy2 会把网络标记一起带过去（所以副本那一段只能用 copyfile）")
    else:
        print("note: Python", _sys.version.split()[0], "上 copy2 没带网络标记；对照项跳过")
    os.makedirs(os.path.join(d, "ready"))
    tmp_ready, err = sa.setup_update._copy_self_ready(me, os.path.join(d, "ready"))
    check(tmp_ready is not None and err == "" and not _has_motw(tmp_ready),
          "_copy_self_ready：复制出来的临时文件不带网络标记")
    src_copy = (_inspect.getsource(sa.setup_update._copy_self_ready)
                + _inspect.getsource(sa.install_installer_copy))
    check("copyfile" in _inspect.getsource(sa.setup_update._copy_self_ready) and "copy2" not in src_copy
          and "CopyFile2" not in src_copy and "copystat" not in src_copy,
          "源码约束：放置副本只用 shutil.copyfile（逐字节），不换成 copy2 / CopyFile2 / copystat")

# ---- (l) 更新频道分离（2.0 线第八轮第三段实现，v1.7.1 移植，2026-12-08）：清单尚未发布 / 拿到别的产品线的清单 ----
saved_l = _su.fetch_manifest
try:
    os.environ.pop("ATTACHLINK_UPDATE_MANIFEST_URL", None)
    check(_su.MANIFEST_URL == "https://github.com/jasonisbrave/attachlink/releases/latest/download/latest.json"
          and _su.PRODUCT_LINE == "1.x" and _su.EXPECTED_MAJOR == 1 and _su.CHANNEL_TAG is None,
          "更新频道：本安装器是 1.x 线，清单地址 = GitHub「最新版」里的 latest.json（与频道分离之前相同）")
    note_1x = sa._not_published_note()
    check(note_1x.startswith("说明：1.x 线的更新清单要等这条产品线的正式版发布后才会出现在 GitHub「最新版」里")
          and "不代表安装器有问题" in note_1x and note_1x.endswith(sa.RELEASES_URL),
          f"未发布说明（1.x 线）：写明等正式版发布、不是安装器的问题、附发布页（实际 {note_1x!r}）")
    with mock.patch.object(_su, "PRODUCT_LINE", "2.0"), mock.patch.object(_su, "CHANNEL_TAG", "latest-2.0"):
        note_20 = sa._not_published_note()
    check("2.0 线" in note_20 and "GitHub 的「latest-2.0」版本里" in note_20,
          f"未发布说明（2.0 线）：说法随产品线常量变化（实际 {note_20!r}）")

    def _np(mirror=None, log=print, manifest_url=None, current_version=None):
        err = _su.UpdateError("network", "获取更新清单失败，尝试过的地址：x")
        err.not_published = True
        raise err

    _su.fetch_manifest = _np
    with mock.patch.object(sa, "read_version", lambda: "1.7.1"):
        r, q = run(lambda q: sa.check_update(q), [])
    txt = "\n".join(str(x) for x in q.lines)
    check(r.kind == sa.FAIL and r.code == 21 and r.title == "检查更新失败" and "github.com/jasonisbrave/attachlink/releases" in r.hint,
          "check_update：清单尚未发布 → 仍是 FAIL / 21「检查更新失败」+ 手动下载提示")
    check(r.body == "未能获取最新版本信息（这条产品线的更新清单还没有发布）。",
          f"check_update：正文写明「这条产品线的更新清单还没有发布」（实际 {r.body!r}）")
    check("获取更新清单失败，尝试过的地址：x" in txt and note_1x in txt,
          "check_update：清单尚未发布 → 日志 = 失败原因 + 说明 + 发布页")
    with mock.patch.object(sa, "read_version", lambda: "1.7.1"):
        r2, q2 = run(lambda q: sa.ribbon_check_update(q), [])
    txt2 = "\n".join(str(x) for x in q2.lines)
    check(r2.kind == sa.FAIL and r2.code == 21 and note_1x in txt2 and "可手动到发布页查看和下载" in txt2,
          "ribbon_check_update：清单尚未发布 → 日志里有说明、发布页出现（说明行 + 原有的发布页一行）")

    def _cross(mirror=None, log=print, manifest_url=None, current_version=None):
        raise _su.UpdateError(
            "manifest",
            "获取更新清单失败，尝试过的地址：x：清单属于另一条产品线（channel=2.0，本安装器是 1.x 线），已忽略该清单")

    _su.fetch_manifest = _cross
    with mock.patch.object(sa, "read_version", lambda: "1.7.1"):
        r3, q3 = run(lambda q: sa.check_update(q), [])
    txt3 = "\n".join(str(x) for x in q3.lines)
    check(r3.kind == sa.FAIL and r3.code == 21 and r3.body == "未能获取最新版本信息。" and note_1x not in txt3
          and "清单属于另一条产品线（channel=2.0，本安装器是 1.x 线）" in txt3,
          "check_update：拿到的是别的产品线的清单 → 失败（不说「已是最新」），原因写进日志，不加「未发布」说明")

    def _plain(mirror=None, log=print, manifest_url=None, current_version=None):
        raise _su.UpdateError("network", "获取更新清单失败：…")

    _su.fetch_manifest = _plain
    with mock.patch.object(sa, "read_version", lambda: "1.7.1"):
        r4, q4 = run(lambda q: sa.check_update(q), [])
    check(r4.kind == sa.FAIL and r4.code == 21 and r4.body == "未能获取最新版本信息。"
          and note_1x not in "\n".join(str(x) for x in q4.lines),
          "check_update：普通网络失败 → 正文与日志不变（不带 not_published 标记就没有说明行）")

    # 静默入口的退出码：未发布仍是 21
    saved_m = (sa.check_update, sa.append_log_file, sa.save_log_beside_exe)
    try:
        os.environ.pop("ATTACHLINK_UPDATE_MANIFEST_URL", None)
        _su.fetch_manifest = _np
        _log_np = []
        buf = io.StringIO()
        with mock.patch.object(_sys, "argv", ["AttachLinkSetup.exe", "/ribbon-check-update", "--silent"]), \
             contextlib.redirect_stdout(buf), \
             mock.patch.object(sa, "append_log_file", _log_np.append), \
             mock.patch.object(sa, "save_log_beside_exe", lambda *a, **k: ""), \
             mock.patch.object(sa, "read_version", lambda: "1.7.1"):
            code_np = sa.run_cli("/ribbon-check-update")
        out_np = buf.getvalue()
        _logtxt = "\n".join(str(x) for x in _log_np)      # 静默队列每次 put 落一行
        check(code_np == 21 and note_1x in _logtxt and "获取更新清单失败，尝试过的地址：x" in _logtxt
              and "检查更新失败" in out_np and "退出码 21" in out_np,
              f"run_cli /ribbon-check-update --silent：清单未发布 → 退出码 21，日志含说明与发布页（实际 {code_np}；stdout={out_np!r}；log 尾={_logtxt[-300:]!r}）")
    finally:
        sa.check_update, sa.append_log_file, sa.save_log_beside_exe = saved_m
finally:
    _su.fetch_manifest = saved_l

# ---------------- v1.7.1 R9（2026-12-08）：安装前检查 + 旧版清理 ----------------
# 约定：一键安装开头在用户权限下只读检测旧版留下的内容（不读版本号、不比较版本），逐项写日志；用户级装好之后清掉
# 覆盖安装清不掉的残留（正在记录的测试记录先停止并打包、2.0 版留下的 Re-Filing 目录与开始菜单快捷方式）；装完后核对
# 「安装前查到的每一项现在都是本包的版本或已清除」。检测 / 清理 / 核对自身出错都只记一行，不影响安装结论与退出码。
# 全部打到临时目录：APPDATA / LOCALAPPDATA / ProgramFiles / TEMP 指到临时目录，注册表与计划任务一律用假对象，
# 绝不读真实的注册表、不查真实的计划任务、不启动真实的记录器。
import inspect as _inspect
import shutil as _shutil

# 本节把文件开头全局打桩的三个入口换回真函数（全部打到临时目录 + 假注册表 / 假计划任务 / 假记录器；本节是文件最后一节）
sa.preinstall_check, sa.preinstall_cleanup, sa.postinstall_verify = _real_pre_check, _real_pre_cleanup, _real_post_verify


class _R9Reg:
    """假注册表：{"HKCU"|"HKLM": {路径: (子键列表, [(值名, 值)…])}}；装到 _Probe 的 reg_values / reg_subkeys 上"""
    def __init__(self, data): self.d = data

    def reg_subkeys(self, hive, path):
        return list(self.d.get(hive, {}).get(path, ([], []))[0])

    def reg_values(self, hive, path):
        return list(self.d.get(hive, {}).get(path, ([], []))[1])

    def set(self, hive, path, subs, vals):
        self.d.setdefault(hive, {})[path] = (list(subs), list(vals))


class _R9Probe(_R9Reg):
    """安装前检查用的假探针：文件 / 目录看真实（临时）目录，注册表、计划任务、记录器状态用给定值"""
    def __init__(self, reg_data, task=False, rec=("none", "")):
        super().__init__(reg_data.d if isinstance(reg_data, _R9Reg) else reg_data)   # 假注册表可以直接给 _R9Reg，也可以给字典
        self.task, self.rec, self.boom = task, rec, set()

    def is_file(self, p):
        if p in self.boom:
            raise RuntimeError("probe boom")
        return os.path.isfile(p)

    def is_dir(self, p): return os.path.isdir(p)
    def list_dir(self, p): return os.listdir(p)
    def recorder_status(self): return self.rec
    def task_exists(self, name): return self.task


class _R9Env:
    """把 APPDATA / LOCALAPPDATA / ProgramFiles / ProgramW6432 / TEMP / TMP / USERPROFILE 指到临时目录（with 语句）；退出时整个临时目录删掉"""
    KEYS = ("APPDATA", "LOCALAPPDATA", "ProgramFiles", "ProgramW6432", "TEMP", "TMP", "USERPROFILE")

    def __init__(self):
        self.tmp = tempfile.mkdtemp(prefix="al-r9-")
        self.env = {"APPDATA": os.path.join(self.tmp, "Roaming"), "LOCALAPPDATA": os.path.join(self.tmp, "Local"),
                    "ProgramFiles": os.path.join(self.tmp, "PF"), "ProgramW6432": os.path.join(self.tmp, "PF"),
                    "TEMP": os.path.join(self.tmp, "Temp"), "TMP": os.path.join(self.tmp, "Temp"),
                    "USERPROFILE": os.path.join(self.tmp, "UserProfile")}
        self.saved = {k: os.environ.get(k) for k in self.KEYS}

    def __enter__(self):
        for d in self.env.values():
            os.makedirs(d, exist_ok=True)
        os.environ.update(self.env)
        return self

    def __exit__(self, *exc):
        for k, v in self.saved.items():
            if v is None:
                os.environ.pop(k, None)
            else:
                os.environ[k] = v
        _shutil.rmtree(self.tmp, ignore_errors=True)

    def p(self, *parts): return os.path.join(self.tmp, *parts)


@contextlib.contextmanager
def _r9_patch(mapping):
    """临时替换 sa 模块里的名字（with 语句）；退出时恢复"""
    saved = {k: getattr(sa, k) for k in mapping}
    for k, v in mapping.items():
        setattr(sa, k, v)
    try:
        yield saved
    finally:
        for k, v in saved.items():
            setattr(sa, k, v)


def _r9_probe_patch(reg=None, task=None, rec=None):
    """把真 _Probe 的注册表 / 计划任务 / 记录器状态三个探针换成假对象（返回 ExitStack，用于 with 语句）"""
    stack = contextlib.ExitStack()
    if reg is not None:
        stack.enter_context(mock.patch.object(sa._Probe, "reg_values", staticmethod(reg.reg_values)))
        stack.enter_context(mock.patch.object(sa._Probe, "reg_subkeys", staticmethod(reg.reg_subkeys)))
    if task is not None:
        stack.enter_context(mock.patch.object(sa._Probe, "task_exists", staticmethod(task)))
    if rec is not None:
        stack.enter_context(mock.patch.object(sa._Probe, "recorder_status", staticmethod(rec)))
    return stack


_OFF = sa._PRE_OFFICE_ROOT
_EX = _OFF + "\\16.0\\Excel"
_OPT, _AIM, _TL = _EX + "\\Options", _EX + "\\Add-in Manager", _EX + "\\Security\\Trusted Locations"


def _r9_reg_old():
    """一台装过旧版（含 2.0 线）的机器的假注册表：OPEN 指向别处、Add-in Manager 值名、两处受信任位置"""
    return _R9Reg({
        "HKCU": {
            _OFF: (["Common", "16.0"], []),
            _OPT: ([], [("OPEN", r"C:\old\AttachLink.xlam"), ("OPEN1", r"/a " + r"C:\old2\AttachLink.xlam"),
                        ("OPEN2", "AttachLink.xlam"), ("OPEN3", sa._user_addin_path())]),
            _AIM: ([], [(r"C:\old3\AttachLink.xlam", 0)]),
            _TL: (["AttachLink", "Location1"], []),
            _TL + "\\AttachLink": ([], [("Path", "C:\\old\\")]),
        },
        "HKLM": {
            _OFF: (["16.0"], []),
            _TL: (["AttachLink"], []),
            _TL + "\\AttachLink": ([], [("Path", "C:\\Program Files\\AttachLink\\")]),
        },
    })


def _r9_reg_fresh():
    return _R9Reg({"HKCU": {_OFF: (["16.0"], [])}, "HKLM": {_OFF: (["16.0"], [])}})


# ---------------- (a) 只读扫描 + 日志 ----------------
with _R9Env() as _e:
    _adin_dir, _mdir, _rdir = sa._user_addin_dir(), sa._machine_dir(), sa.refiling_legacy_dir()
    _sm = sa._start_menu_programs_dir()
    check(sa._user_addin_path() == os.path.join(_e.env["APPDATA"], "Microsoft", "AddIns", "AttachLink.xlam"),
          "安装前检查：用户级加载项路径 = %APPDATA%\\Microsoft\\AddIns\\AttachLink.xlam")
    check(_mdir == os.path.join(_e.env["ProgramFiles"], "AttachLink"), "安装前检查：机器级目录 = %ProgramFiles%\\AttachLink")
    check(_rdir == os.path.join(_e.env["LOCALAPPDATA"], "Programs", "AttachLink", "Re-Filing"),
          "安装前检查：Re-Filing 目录 = %LOCALAPPDATA%\\Programs\\AttachLink\\Re-Filing")
    check(_sm == os.path.join(_e.env["APPDATA"], "Microsoft", "Windows", "Start Menu", "Programs"),
          "安装前检查：开始菜单程序目录随 APPDATA")

    # 登记解析：库目录自身的登记不算「指向其它路径」；/A 禁用前缀去掉后仍认得出
    _reg = _r9_reg_old()
    check(sa._office_versions(_reg) == ["16.0"], "安装前检查：Office 版本号只认 16.0 这种形式（Common 不算）")
    _reg.d["HKCU"][_OFF] = (["Common", "14.0", "15.0", "16.0"], [])
    check(sa._office_versions(_reg) == ["16.0", "15.0", "14.0"], "安装前检查：Office 版本号从高到低")
    _reg.d["HKCU"][_OFF] = (["Common", "16.0"], [])
    _fr = sa._foreign_registrations(_reg)
    check([p for p, _d in _fr] == [r"C:\old\AttachLink.xlam", r"C:\old2\AttachLink.xlam", r"C:\old3\AttachLink.xlam"],
          "安装前检查：指向其它路径的登记 = OPEN / OPENn 值 + Add-in Manager 值名（库目录自身的两种写法不算）")
    check([d for _p, d in _fr] == [False, True, False], "安装前检查：禁用形态 /A 识别为「已禁用形态」")
    check(sa._trusted_locations(_reg, "HKCU") == ["C:\\old\\"], "安装前检查：用户级受信任位置只取属于 AttachLink 的条目")
    check(sa._trusted_locations(_reg, "HKLM") == ["C:\\Program Files\\AttachLink\\"],
          "安装前检查：机器级受信任位置 = 子键名叫 AttachLink 的那一条")
    _reg2 = _r9_reg_fresh()
    _reg2.set("HKCU", _TL, ["Location2"], [])
    _reg2.set("HKCU", _TL + "\\Location2", [], [("Path", "D:\\docs\\%USERNAME%\\AttachLink-Docs")])
    check(sa._trusted_locations(_reg2, "HKCU") == ["D:\\docs\\%USERNAME%\\AttachLink-Docs"],
          "安装前检查：子键名不叫 AttachLink、但路径里带 attachlink（不分大小写）的条目也算")
    check(sa._norm_addin_entry('  "/A  C:\\x\\AttachLink.xlam" ') == "C:\\x\\AttachLink.xlam",
          "安装前检查：登记条目去引号、去 /A 前缀")
    check(sa._same_path("C:\\X\\Y\\", "c:/x/y") and not sa._same_path("", "c:/x/y") and not sa._same_path("C:\\a", "C:\\ab"),
          "安装前检查：路径比较去尾分隔符、不分大小写、空前缀不算相同")

    # 没有旧版：一行汇总
    q = Q(); info = sa.preinstall_check(q, _R9Probe(_r9_reg_fresh()))
    check(info["found"] == {} and info["notes"] == [] and info["recorder"] == ("none", ""),
          "安装前检查：什么都没有 → found 为空、无说明行（实际 " + repr(info) + "）")
    check(len(q.lines) == 1 and q.lines[0] == "\n安装检查：本机没有安装过 AttachLink，按全新安装处理。\n",
          "安装前检查：没有旧版时日志只有一行「安装检查：本机没有安装过 AttachLink，按全新安装处理。」")

    # 装过旧版（含 2.0 线留下的 Re-Filing、正在记录的测试记录器）：逐项 + 汇总
    _wf(sa._user_addin_path(), b"old")
    for _n in ("AttachLink.xlam", "watchdog.ps1", "AttachLink.WatchdogLauncher.exe", "AttachLink.Watchdog.exe", "watchdog.conf"):
        _wf(os.path.join(_mdir, _n), b"old")
    _wf(sa.installer_copy_path(), b"old-setup")
    for _i in range(6):
        _wf(os.path.join(_rdir, "Re-Filing_%d.exe" % _i), b"rf")
    _wf(os.path.join(_sm, sa.REFILING_SHORTCUT_NAME), b"lnk")
    _wf(os.path.join(_sm, "别的程序.lnk"), b"lnk")
    q = Q(); info = sa.preinstall_check(q, _R9Probe(_r9_reg_old(), task=True, rec=("running", "C:\\kit")))
    check(list(info["found"]) == list(sa.PRE_ORDER), "安装前检查：九类都查到时按固定顺序收录（实际 " + repr(list(info["found"])) + "；notes=" + repr(info["notes"]) + "）")
    _log = "".join(q.lines)
    check(q.lines[0] == "\n安装检查：检测到已安装的 AttachLink（用户级加载项、指向其它路径的加载项登记、用户级受信任位置、机器级部署、计划任务、机器级受信任位置、安装器副本、2.0 版留下的 Re-Filing、正在记录的测试记录器）——不论版本，一律按旧版处理，先清除旧版留下的内容再安装。\n",
          "安装前检查：有旧版时第一行是汇总（类别按顺序、「不论版本，一律按旧版处理」）（实际 " + repr(q.lines[0]) + "）")
    for _d in ("  · 用户级加载项：" + sa._user_addin_path() + "\n",
               "  · 加载项登记指向其它路径：C:\\old\\AttachLink.xlam\n",
               "  · 加载项登记指向其它路径：C:\\old2\\AttachLink.xlam（已禁用形态）\n",
               "  · 加载项登记指向其它路径：C:\\old3\\AttachLink.xlam\n",
               "  · 用户级受信任位置：C:\\old\\\n",
               "  · 机器级部署目录：" + _mdir + "（AttachLink.xlam、watchdog.ps1、AttachLink.WatchdogLauncher.exe、AttachLink.Watchdog.exe）\n",
               "  · 计划任务：AttachLink Watchdog\n",
               "  · 机器级受信任位置：C:\\Program Files\\AttachLink\\\n",
               "  · 安装器副本：" + sa.installer_copy_path() + "\n",
               "  · Re-Filing 目录：" + _rdir + "（Re-Filing_0.exe、Re-Filing_1.exe、Re-Filing_2.exe、Re-Filing_3.exe、Re-Filing_4.exe…）\n",
               "  · 开始菜单快捷方式：" + sa.REFILING_SHORTCUT_NAME + "\n",
               "  · 测试记录器正在记录（C:\\kit）\n"):
        check(_d in _log, "安装前检查：日志逐项列出「" + _d.strip()[:44] + "」（实际日志 " + repr(_log) + "）")
    check("别的程序.lnk" not in _log and "watchdog.conf" not in _log,
          "安装前检查：别的快捷方式、watchdog.conf 不出现在日志里")
    check(info["recorder"] == ("running", "C:\\kit"), "安装前检查：记录器状态带回到结果里")

    # 查不了的项只进说明行，不影响其它项
    _pr = _R9Probe(_r9_reg_old(), task="查询出错（退出码 1）", rec=("unknown", "退出码 1：什么都没输出"))
    _pr.boom.add(sa._user_addin_path())
    q = Q(); info = sa.preinstall_check(q, _pr)
    check(info["notes"] == ["用户级加载项：无法确认（probe boom）", "计划任务：无法确认（查询出错（退出码 1））",
                            "测试记录器：无法确认是否在记录（退出码 1：什么都没输出）"],
          "安装前检查：查不了的项进 notes（检测自身出错 / 计划任务查询出错 / 记录器状态不明）（实际 " + repr(info) + "）")
    check(sa.PRE_USER_REG in info["found"] and sa.PRE_MACHINE_DIR in info["found"] and sa.PRE_TESTKIT not in info["found"]
          and sa.PRE_USER_XLAM not in info["found"],
          "安装前检查：一项出错不影响其它项的检测；记录器状态不明不算「正在记录」（实际 " + repr(info) + "）")
    check(sum(1 for x in q.lines if "无法确认" in x) == 3, "安装前检查：说明行逐条写进日志（实际 " + repr(q.lines) + "）")

    # 上面留下的用户级文件、Re-Filing 目录与快捷方式先清走，只剩安装器副本与机器级目录
    os.remove(sa._user_addin_path()); os.remove(os.path.join(_sm, sa.REFILING_SHORTCUT_NAME)); _shutil.rmtree(_rdir)
    _pr2 = _R9Probe(_r9_reg_fresh(), task=False, rec=("stopped", "C:\\kit"))
    q = Q(); info = sa.preinstall_check(q, _pr2)
    check(list(info["found"]) == [sa.PRE_MACHINE_DIR, sa.PRE_INSTALLER_COPY] and info["notes"] == [],
          "安装前检查：计划任务不存在、记录器已停止 → 不算旧版内容、也不进说明行")

with _R9Env() as _e:
    _pr2 = _R9Probe(_r9_reg_fresh(), task=False, rec=("stopped", "C:\\kit"))
    q = Q(); info = sa.preinstall_check(q, _pr2)
    check(info["found"] == {} and info["notes"] == [] and len(q.lines) == 1 and "按全新安装处理" in q.lines[0],
          "安装前检查：记录器只是装过、没在记录，其它什么都没有 → 仍按「全新安装」汇总")



# ---------------- (b) 正在记录的测试记录：先停止并打包（已有记录都保留，不删） ----------------
_R9_ZIP = "AttachLink-test-records-%s-x.zip" % os.environ.get("COMPUTERNAME", "PC")

with _R9Env() as _e:
    _kit = _e.p("kit")
    _rec_log = os.path.join(_kit, "monitor-0001.log")
    _wf(_rec_log, b"log")
    _wf(os.path.join(_kit, sa.TESTKIT_SCRIPT), b"ps")

    def _stop_env(statuses, zip_to=None, code=0):
        """记录器状态依次取 statuses（用完后停在最后一个）；_run_ps_file 换成假的：记下调用，Stop（不带 -NoPack）时在 zip_to 里生成记录包"""
        state = {"i": 0}

        def _status():
            s = statuses[min(state["i"], len(statuses) - 1)]
            state["i"] += 1
            return s

        calls = []

        def _fake_ps(script, *extra, timeout=90):
            calls.append((extra, timeout))
            if extra[:2] == ("-Mode", "Stop") and "-NoPack" not in extra and zip_to:
                _wf(os.path.join(zip_to, _R9_ZIP), b"zip")
            return (code, "RECORDER_STOPPED")

        return calls, _r9_patch({"_recorder_status": _status, "_run_ps_file": _fake_ps})

    def _clear_zips():
        """把前面场景留在三个落点里的记录包清掉（同一时钟节拍里建的两个文件修改时间相同，分不出新旧）"""
        for _root in (_kit, os.path.join(os.environ["USERPROFILE"], "Desktop", sa.TESTKIT_FOLDER_NAME), os.environ["TEMP"]):
            if os.path.exists(os.path.join(_root, _R9_ZIP)):
                os.remove(os.path.join(_root, _R9_ZIP))

    # 停止并打包：记录包在工具目录里
    _calls, _p = _stop_env([("running", _kit), ("stopped", _kit)], zip_to=_kit)
    with _p:
        q = Q(); note = sa.stop_testkit_recorder(q, pack=True)
    _zip = os.path.join(_kit, _R9_ZIP)
    check(_calls == [(("-Mode", "Stop"), 200)], "停止测试记录：在记录 → 调一次 Stop（不带 -NoPack，即打包）")
    check(note == "■ 测试记录：原来正在进行的记录已停止，已有记录打包成：\n" + _zip + "\n（记录文件和测试文件夹都保留）",
          "停止测试记录：打包成功 → 正文一行说明，带记录包的位置")
    check(os.path.isfile(_rec_log) and os.path.isdir(_kit) and os.path.isfile(_zip), "停止测试记录：记录文件和测试文件夹都保留（只多了一个记录包）")
    check(q.lines and q.lines[0] == "\n[测试记录] 发现旧的测试记录正在进行，先停止并打包（已有记录都会保留）…\n",
          "停止测试记录：动手之前先写一行进度日志")
    check(any("已停止并打包：" + _zip in x for x in q.lines), "停止测试记录：打包结果写进日志")

    # 记录包落在 %TEMP%、「桌面\AttachLink_test」也找得到（记录器自己的三个落点）
    _clear_zips()
    _calls, _p = _stop_env([("running", _kit), ("stopped", _kit)], zip_to=_e.env["TEMP"])
    with _p:
        note = sa.stop_testkit_recorder(Q(), pack=True)
    check(note.endswith("\n" + os.path.join(_e.env["TEMP"], _R9_ZIP) + "\n（记录文件和测试文件夹都保留）"),
          "停止测试记录：记录包落在 %TEMP% 也找得到")
    _desk_kit = os.path.join(_e.env["USERPROFILE"], "Desktop", sa.TESTKIT_FOLDER_NAME)
    _clear_zips()
    _calls, _p = _stop_env([("running", _kit), ("stopped", _kit)], zip_to=_desk_kit)
    with _p:
        note = sa.stop_testkit_recorder(Q(), pack=True)
    check(note.endswith("\n" + os.path.join(_desk_kit, _R9_ZIP) + "\n（记录文件和测试文件夹都保留）"),
          "停止测试记录：记录包落在「桌面\\AttachLink_test」也找得到")

    # 只停不打包（与卸载一致）
    _clear_zips()
    _calls, _p = _stop_env([("running", _kit), ("stopped", _kit)], zip_to=_kit)
    with _p:
        q = Q(); note = sa.stop_testkit_recorder(q, pack=False)
    check(_calls == [(("-Mode", "Stop", "-NoPack"), 60)] and not os.path.exists(os.path.join(_kit, _R9_ZIP)),
          "停止测试记录：pack=False → Stop -NoPack，不生成记录包")
    check(note == "■ 测试记录：原来正在进行的记录已停止（没有打包），记录文件都保留在「" + _kit + "」。",
          "停止测试记录：没有打包 → 正文一行说明")
    check(q.lines[0] == "\n[测试记录] 发现旧的测试记录正在进行，先停止（已有记录都会保留）…\n", "停止测试记录：进度日志里不说「并打包」")

    # 工具在桌面「AttachLink_test」里：位置写成用户看得懂的说法
    _kit2 = os.path.join(_e.env["USERPROFILE"], "Desktop", sa.TESTKIT_FOLDER_NAME)
    _calls, _p = _stop_env([("running", _kit2), ("stopped", _kit2)])
    with _p:
        note = sa.stop_testkit_recorder(Q(), pack=False)
    check(note == "■ 测试记录：原来正在进行的记录已停止（没有打包），记录文件都保留在桌面「AttachLink_test」文件夹。",
          "停止测试记录：工具在桌面时位置写成「桌面「AttachLink_test」文件夹」")

    # 没在记录：什么都不做
    for _st in (("stopped", _kit), ("none", ""), ("unknown", "退出码 1：什么都没输出")):
        _calls, _p = _stop_env([_st])
        with _p:
            q = Q(); note = sa.stop_testkit_recorder(q, pack=True)
        check(note == "" and _calls == [] and q.lines == [], "停止测试记录：没在记录（%s）→ 不动手、不写日志" % _st[0])

    # 停不掉：如实说，不影响安装
    _calls, _p = _stop_env([("running", _kit)])
    with _p:
        q = Q(); note = sa.stop_testkit_recorder(q, pack=True)
    check(note == ("■ 测试记录：原来正在进行的记录没能停止（不影响安装），请双击「" + _kit + "」里的「"
                   + sa.TESTKIT_FILES["testkit\\stop-and-pack.cmd"] + "」。"), "停止测试记录：停不掉 → 正文一行，不影响安装")
    check(any(x.startswith("[测试记录] 停止旧记录失败（退出码 0，不影响安装）") for x in q.lines), "停止测试记录：停不掉 → 写一行日志")
    check(os.path.isfile(_rec_log), "停止测试记录：停不掉时记录文件也在")

    # 停了但没找到记录包（先把前面场景留在三个落点里的记录包清掉）
    _clear_zips()
    _calls, _p = _stop_env([("running", _kit), ("stopped", _kit)])
    with _p:
        note = sa.stop_testkit_recorder(Q(), pack=True)
    check(note.startswith("■ 测试记录：原来正在进行的记录已停止，但没能自动打包（不影响安装）；记录文件都保留在「" + _kit)
          and note.endswith("，需要交给维护者时双击里面的「停止记录并打包.cmd」。"), "停止测试记录：没生成记录包 → 如实说，并指出手动打包的办法（实际 " + repr(note) + "）")

    # 记录器状态查询本身：以记录器的 Status 为准；没有工具目录时不启动 PowerShell
    _ps_calls = []
    with _r9_patch({"testkit_candidates": lambda: [_kit], "_run_ps_file": lambda s, *a, timeout=90: (_ps_calls.append((a, timeout)) or (0, "RUNNING pid=1"))}):
        check(sa._recorder_status() == ("running", _kit), "记录器状态：Status 输出 RUNNING → 正在记录")
    check(_ps_calls == [(("-Mode", "Status"), 30)], "记录器状态：用 -Mode Status 查")
    with _r9_patch({"testkit_candidates": lambda: [_kit], "_run_ps_file": lambda s, *a, timeout=90: (0, "STOPPED")}):
        check(sa._recorder_status() == ("stopped", _kit), "记录器状态：Status 输出 STOPPED → 已停止")
    with _r9_patch({"testkit_candidates": lambda: [_kit], "_run_ps_file": lambda s, *a, timeout=90: (1, "")}):
        check(sa._recorder_status() == ("unknown", "退出码 1："), "记录器状态：查不出结果 → unknown（不算正在记录）")
    _empty = _e.p("no-script")
    _ps_calls = []
    with _r9_patch({"testkit_candidates": lambda: [_empty, _kit], "_run_ps_file": lambda s, *a, timeout=90: (_ps_calls.append(a) or (0, "STOPPED"))}):
        _got = (sa._recorder_status(), list(_ps_calls))
    check(_got == (("stopped", _kit), [("-Mode", "Status")]), "记录器状态：目录里没有记录工具 → 跳过，不启动 PowerShell（实际 " + repr(_got) + "）")
    with _r9_patch({"testkit_candidates": lambda: [], "_run_ps_file": lambda s, *a, timeout=90: (_ps_calls.append(a) or (0, ""))}):
        check(sa._recorder_status() == ("none", ""), "记录器状态：没有候选目录 → none")

    # preinstall_cleanup：在记录 → 先停止并打包（正式包装到测试包上面也停），再清 Re-Filing
    _rdir, _lnk = sa.refiling_legacy_dir(), os.path.join(sa._start_menu_programs_dir(), sa.REFILING_SHORTCUT_NAME)
    _wf(os.path.join(_rdir, "Re-Filing_v0.7.1.exe"), b"rf"); _wf(_lnk, b"lnk")
    _conf = os.path.join(sa._machine_dir(), "watchdog.conf")
    _wf(_conf, b"[watchdog]\nport=1234\n")
    _info = {"found": {sa.PRE_MACHINE_DIR: ["机器级部署目录：x"], sa.PRE_REFILING: ["Re-Filing 目录：" + _rdir]},
             "notes": [], "recorder": ("running", _kit)}
    _calls, _p = _stop_env([("running", _kit), ("stopped", _kit)], zip_to=_kit)
    with _p, _r9_patch({"testkit_enabled": lambda: False}):
        q = Q(); got = sa.preinstall_cleanup(q, _info)
    check(_calls == [(("-Mode", "Stop"), 200)] and len(got) == 2, "清理旧版残留：正在记录 + Re-Filing 残留 → 停止并打包、清 Re-Filing（正式包也一样）")
    check(got[0].startswith("■ 测试记录：原来正在进行的记录已停止，已有记录打包成："), "清理旧版残留：返回的第一行是记录已停止并打包的说明")
    check(got[1] == "■ 旧版残留：已清掉 2.0 版留下的 Re-Filing（开始菜单快捷方式、目录）", "清理旧版残留：返回的第二行是 Re-Filing 已清掉")
    check(not os.path.exists(_rdir) and not os.path.lexists(_lnk), "清理旧版残留：Re-Filing 目录与开始菜单快捷方式都没了")
    check(os.path.isfile(_rec_log) and os.path.isfile(_zip), "清理旧版残留：记录文件与记录包都还在")
    check(os.path.isfile(_conf) and _rf(_conf) == b"[watchdog]\nport=1234\n", "清理旧版残留：机器级目录里的可选配置 watchdog.conf 原样保留")
    _log = "".join(q.lines)
    check(_log.index("发现旧的测试记录正在进行") < _log.index("已删除开始菜单快捷方式"), "清理旧版残留：先停止记录、再清 Re-Filing")

    # 没在记录、没有 Re-Filing 残留：什么都不做
    def _no_stop(outq, pack=True):
        raise AssertionError("没在记录时不应去停记录器")
    _info2 = {"found": {sa.PRE_MACHINE_DIR: ["x"], sa.PRE_USER_XLAM: ["y"]}, "notes": [], "recorder": ("stopped", _kit)}
    q = Q()
    with _r9_patch({"stop_testkit_recorder": _no_stop}):
        got = sa.preinstall_cleanup(q, _info2)
    check(got == [] and q.lines == [], "清理旧版残留：没在记录、没有 Re-Filing 残留 → 不动手、不写日志（同名组件交给覆盖安装）")
    q = Q()
    with _r9_patch({"stop_testkit_recorder": _no_stop}):
        got_none = sa.preinstall_cleanup(q, None)
    check(got_none == [] and q.lines == [], "清理旧版残留：没有安装前检查结果（检查自身出过错）→ 什么都不动")

    # 自身出错只记一行，不外抛
    def _boom(*a, **k):
        raise RuntimeError("boom")
    q = Q()
    with _r9_patch({"stop_testkit_recorder": _boom}):
        got = sa.preinstall_cleanup(q, _info)
    check(got == [] and "\n[安装检查] 停止旧的测试记录时出错（不影响安装结果）：boom\n" in q.lines, "清理旧版残留：停记录器出错 → 只记一行，不外抛")
    q = Q()
    with _r9_patch({"stop_testkit_recorder": lambda outq, pack=True: "", "remove_legacy_refiling": _boom}):
        got = sa.preinstall_cleanup(q, _info)
    check(got == [] and "\n[安装检查] 清理 2.0 版留下的 Re-Filing 时出错（不影响安装结果）：boom\n" in q.lines,
          "清理旧版残留：清 Re-Filing 出错 → 只记一行，不外抛")



# ---------------- (c) 清掉 2.0 版留下的 Re-Filing（目录 + 开始菜单快捷方式） ----------------
with _R9Env() as _e:
    _parent = os.path.join(sa._local_appdata(), "Programs", "AttachLink")
    _rdir, _sm = sa.refiling_legacy_dir(), sa._start_menu_programs_dir()
    _lnk = os.path.join(_sm, sa.REFILING_SHORTCUT_NAME)

    def _put_refiling():
        _wf(os.path.join(_rdir, "Re-Filing_v0.7.1.exe"), b"rf"); _wf(os.path.join(_rdir, "data", "x.dat"), b"d")
        _wf(_lnk, b"lnk"); _wf(os.path.join(_sm, "别的程序.lnk"), b"lnk"); _wf(os.path.join(_parent, "AttachLinkSetup.exe"), b"setup")

    _put_refiling(); q = Q(); got = sa.remove_legacy_refiling(q)
    check(got == ["■ 旧版残留：已清掉 2.0 版留下的 Re-Filing（开始菜单快捷方式、目录）"], "清 Re-Filing：目录与快捷方式都在 → 都清掉，正文一行")
    check(not os.path.exists(_rdir) and not os.path.lexists(_lnk), "清 Re-Filing：目录与快捷方式都没了")
    check(os.path.isfile(os.path.join(_sm, "别的程序.lnk")) and os.path.isfile(os.path.join(_parent, "AttachLinkSetup.exe")),
          "清 Re-Filing：别的快捷方式、上一级的安装器副本都不动")
    _log = "".join(q.lines)
    check("[安装检查] 旧版残留：已删除开始菜单快捷方式：" + _lnk + "\n" in _log
          and "[安装检查] 旧版残留：已删除 2.0 版留下的 Re-Filing 目录：" + _rdir + "\n" in _log, "清 Re-Filing：每一步动作写进日志")
    check("\n[安装检查] 旧版残留：已清掉 2.0 版留下的 Re-Filing（开始菜单快捷方式、目录）\n" in _log, "清 Re-Filing：结论行同时写进日志（带 [安装检查] 前缀，不带 ■）")

    # 只剩快捷方式 → 只删快捷方式
    _put_refiling(); _shutil.rmtree(_rdir); q = Q(); got = sa.remove_legacy_refiling(q)
    check(got == ["■ 旧版残留：已清掉 2.0 版留下的 Re-Filing（开始菜单快捷方式）"] and not os.path.lexists(_lnk), "清 Re-Filing：只剩快捷方式 → 只删快捷方式")
    _wf(os.path.join(_rdir, "Re-Filing_v0.7.1.exe"), b"rf"); q = Q(); got = sa.remove_legacy_refiling(q)
    check(got == ["■ 旧版残留：已清掉 2.0 版留下的 Re-Filing（目录）"] and not os.path.exists(_rdir), "清 Re-Filing：只剩目录 → 只删目录")
    q = Q()
    check(sa.remove_legacy_refiling(q) == [] and q.lines == [], "清 Re-Filing：什么都没有 → 不动手、不写日志")

    # Re-Filing 正在运行、目录被占用：先改名（os.rename）失败 → 什么都不删（快捷方式也不删），只记一行，不外抛
    _put_refiling(); q = Q()
    with mock.patch("os.rename", side_effect=PermissionError(5, "另一个程序正在使用此文件")):
        got = sa.remove_legacy_refiling(q)
    check(got == ["■ 旧版残留：Re-Filing 目录正在使用（多半是 Re-Filing 还开着），这次没有删除；"
                  "关掉 Re-Filing 后重新运行一次安装即可清除：" + _rdir],
          "清 Re-Filing：目录被占用（正在运行）→ 改名失败，什么都不删，只记一行说怎么办，不外抛")
    check(os.path.isfile(os.path.join(_rdir, "Re-Filing_v0.7.1.exe")) and os.path.isfile(os.path.join(_rdir, "data", "x.dat"))
          and os.path.lexists(_lnk), "清 Re-Filing：目录被占用时目录内容原样、快捷方式还在")
    check("[安装检查] 旧版残留：Re-Filing 目录正在使用（多半是 Re-Filing 还开着）" in "".join(q.lines),
          "清 Re-Filing：被占用时写进日志的那一句，与并进正文的那一句内容相同")

    # rmtree 失败（改名已成功）：目录已不在原位置，如实写改名后的路径；快捷方式已删、内容未损
    _put_refiling(); q = Q()
    with mock.patch("shutil.rmtree", side_effect=PermissionError(13, "另一个程序正在使用此文件")):
        got = sa.remove_legacy_refiling(q)
    _renamed_written = got[0].rsplit("：", 1)[-1]
    check(len(got) == 2 and got[0].startswith("■ 旧版残留：Re-Filing 目录未能完全删除")
          and _renamed_written.startswith(_rdir + ".old-") and os.path.isdir(_renamed_written)
          and got[1] == "■ 旧版残留：已清掉 2.0 版留下的 Re-Filing（开始菜单快捷方式）",
          "清 Re-Filing：rmtree 失败（改名已成功）→ 记一行写改名后的路径，快捷方式已删")
    check(not os.path.exists(_rdir) and not os.path.lexists(_lnk),
          "清 Re-Filing：rmtree 失败时原位置目录已不在（已改名）、快捷方式已删")
    _olds = [n for n in os.listdir(_parent) if n.startswith("Re-Filing.old-")]
    check(len(_olds) == 1 and os.path.isfile(os.path.join(_parent, _olds[0], "Re-Filing_v0.7.1.exe"))
          and os.path.isfile(os.path.join(_parent, _olds[0], "data", "x.dat")),
          "清 Re-Filing：rmtree 失败时改名后的目录还在（内容未损，等下次安装再清）")
    _shutil.rmtree(os.path.join(_parent, _olds[0]))

    # 快捷方式删不掉：记一行，目录照删
    _put_refiling(); q = Q()
    with mock.patch("os.remove", side_effect=PermissionError(13, "只读")):
        got = sa.remove_legacy_refiling(q)
    check(len(got) == 2 and got[0].startswith("■ 旧版残留：Re-Filing 的开始菜单快捷方式未能删除（不影响安装结果）：")
          and got[1] == "■ 旧版残留：已清掉 2.0 版留下的 Re-Filing（目录）", "清 Re-Filing：快捷方式删不掉 → 记一行，目录照删")
    check(os.path.lexists(_lnk) and not os.path.exists(_rdir), "清 Re-Filing：快捷方式删不掉时快捷方式还在、目录已删")

    # 安全条件：目录必须在 %LOCALAPPDATA%\Programs\AttachLink\ 之下才删（快捷方式也不动）
    _put_refiling()
    for _bad in (_e.p("elsewhere", "Re-Filing"), _parent, _parent + "2" + os.sep + "Re-Filing"):
        _shutil.rmtree(_bad, ignore_errors=True) if _bad != _parent else None
        _wf(os.path.join(_bad, "Re-Filing_v0.7.1.exe"), b"keep")
        q = Q(); got = sa.remove_legacy_refiling(q, target_dir=_bad)
        check(got == ["■ 旧版残留：Re-Filing 目录 " + _bad + " 不在预期位置（" + _parent + " 之下），没有动"],
              "清 Re-Filing：目录不在 %LOCALAPPDATA%\\Programs\\AttachLink\\ 之下（" + os.path.basename(os.path.dirname(_bad)) + "）→ 不动")
        check(os.path.isfile(os.path.join(_bad, "Re-Filing_v0.7.1.exe")) and q.lines == ["[安装检查] 旧版残留：Re-Filing 目录 " + _bad + " 不在预期位置（" + _parent + " 之下），没有动\n"],
              "清 Re-Filing：位置不对时一个文件都不删，日志只有一行（带 [安装检查] 前缀）")
    check(os.path.lexists(_lnk) and os.path.isdir(_rdir) and os.path.isfile(os.path.join(_rdir, "Re-Filing_v0.7.1.exe")),
          "清 Re-Filing：位置不对时，预期位置的快捷方式和目录也不动")
    os.remove(os.path.join(_parent, "Re-Filing_v0.7.1.exe")); _shutil.rmtree(_rdir); os.remove(_lnk)

    # 快捷方式位置可以显式指定
    _sm2 = _e.p("sm2"); _wf(os.path.join(_sm2, sa.REFILING_SHORTCUT_NAME), b"lnk"); _wf(os.path.join(_rdir, "x.exe"), b"rf")
    got = sa.remove_legacy_refiling(Q(), programs_dir=_sm2)
    check(got == ["■ 旧版残留：已清掉 2.0 版留下的 Re-Filing（开始菜单快捷方式、目录）"]
          and not os.path.lexists(os.path.join(_sm2, sa.REFILING_SHORTCUT_NAME)) and not os.path.exists(_rdir),
          "清 Re-Filing：programs_dir 参数生效")
    # 2026-12-08 oracle S4（续）：上次清理留下的 Re-Filing.old-* 残留——安装前检查要列出来，清理时尽力删掉
    _put_refiling(); _old = _rdir + ".old-deadbeef"; os.rename(_rdir, _old)
    q = Q(); _info = sa.scan_installed(_R9Probe({}))
    check(any(d == "上次清理的残留目录：" + _old for d in _info["found"].get(sa.PRE_REFILING, [])),
          "清 Re-Filing：上次清理的 Re-Filing.old-* 残留 → 安装前检查列出来")
    q = Q(); got = sa.remove_legacy_refiling(q)
    check(not os.path.exists(_old) and not os.path.lexists(_lnk),
          "清 Re-Filing：残留 Re-Filing.old-* 与快捷方式都被清掉（目录已不在原位置）")
    check(any("已删除上次清理留下的 Re-Filing 残留目录：" + _old in str(x) for x in q.lines),
          "清 Re-Filing：删掉残留目录的动作写进日志")
    # 目录联接（junction）：改名删的是联接本身，受害者目录必须完好
    import _winapi as _winapi_mod
    _victim = _e.p("victim"); _wf(os.path.join(_victim, "keep.txt"), b"v")
    _put_refiling(); _shutil.rmtree(_rdir)
    _winapi_mod.CreateJunction(_victim, _rdir)
    q = Q(); got = sa.remove_legacy_refiling(q)
    check(os.path.isdir(_victim) and os.path.isfile(os.path.join(_victim, "keep.txt")),
          "清 Re-Filing：目录联接 → 改名成功后删的是联接，受害者目录完好")
    check(not os.path.lexists(_rdir) and not os.path.lexists(_lnk),
          "清 Re-Filing：联接的原位置与快捷方式都被清掉")
    _shutil.rmtree(_victim, ignore_errors=True)
    # 上面 rmtree(联接) 在 3.12+ 会被拒（Cannot call rmtree on a symbolic link）——残留的 .old- 联接用 os.rmdir 摘掉
    for _n in os.listdir(_parent):
        if _n.startswith("Re-Filing.old-"):
            os.rmdir(os.path.join(_parent, _n))
    # 目录联接 + 改名失败：联接与受害者目录、快捷方式都原样
    os.makedirs(_victim, exist_ok=True); _wf(os.path.join(_victim, "keep.txt"), b"v")
    _winapi_mod.CreateJunction(_victim, _rdir); _wf(_lnk, b"lnk")
    q = Q()
    with mock.patch("os.rename", side_effect=OSError(5, "拒绝访问")):
        got = sa.remove_legacy_refiling(q)
    check(os.path.isdir(_victim) and os.path.isfile(os.path.join(_victim, "keep.txt")) and os.path.lexists(_lnk)
          and got and got[0].startswith("■ 旧版残留：Re-Filing 目录正在使用"),
          "清 Re-Filing：联接 + 改名失败 → 受害者目录、快捷方式都原样，只记一行")
    _shutil.rmtree(_victim, ignore_errors=True)
    for _n in os.listdir(_parent):
        if _n.startswith("Re-Filing.old-"):
            os.rmdir(os.path.join(_parent, _n))
    os.remove(_lnk) if os.path.lexists(_lnk) else None

    check(not hasattr(sa, "install_refiling") and "install_refiling" not in _inspect.getsource(sa.install_all),
          "本线不装 Re-Filing：清掉之后不放回去")


# ---------------- (d) 装完核对 ----------------
class _R9Box(_R9Probe):
    """临时目录里的一台「电脑」，同时当安装前检查的假探针用：old() 摆出旧版（含 2.0 线留下的东西，九类全有），
    new_user() / new_machine() 把用户级 / 机器级换成 pay 目录（假安装包）里的版本"""
    PAY = {("dist", "AttachLink.xlam"): b"NEW-AttachLink.xlam", ("dist", "AttachLink.Watchdog.exe"): b"NEW-Watchdog.exe",
           ("dist", "AttachLink.WatchdogLauncher.exe"): b"NEW-WatchdogLauncher.exe", ("scripts", "watchdog.ps1"): b"NEW-watchdog.ps1"}
    SRC = {"AttachLink.xlam": ("dist", "AttachLink.xlam"), "watchdog.ps1": ("scripts", "watchdog.ps1"),
           "AttachLink.WatchdogLauncher.exe": ("dist", "AttachLink.WatchdogLauncher.exe"),
           "AttachLink.Watchdog.exe": ("dist", "AttachLink.Watchdog.exe")}
    MACH = ("AttachLink.xlam", "watchdog.ps1", "AttachLink.WatchdogLauncher.exe", "AttachLink.Watchdog.exe")

    def __init__(self, env):
        super().__init__({}, task=False)
        self.e, self.kit, self.pay = env, env.p("kit"), env.p("pay")
        self.uxlam, self.mdir, self.rdir = sa._user_addin_path(), sa._machine_dir(), sa.refiling_legacy_dir()
        self.lnk = os.path.join(sa._start_menu_programs_dir(), sa.REFILING_SHORTCUT_NAME)
        self.copy = sa.installer_copy_path()
        self.put_pay()

    def put_pay(self):
        for (_d, _n), _data in self.PAY.items():
            _wf(os.path.join(self.pay, _d, _n), _data)

    def new_bytes(self, name): return self.PAY[self.SRC[name]]

    def pay_path(self, name): return os.path.join(self.pay, *self.SRC[name])

    def reset(self, reg):
        self.d.clear(); self.d.update(reg.d)

    def old(self):
        self.reset(_r9_reg_old())
        _wf(self.uxlam, b"OLD-AttachLink.xlam")
        for _n in self.MACH + ("watchdog.conf",):
            _wf(os.path.join(self.mdir, _n), b"OLD-" + _n.encode())
        _wf(self.copy, b"OLD-setup")
        _wf(os.path.join(self.rdir, "Re-Filing_v0.7.1.exe"), b"rf"); _wf(self.lnk, b"lnk")
        self.task, self.rec = True, ("running", self.kit)

    def fresh(self):
        """没装过：注册表、文件、计划任务、记录器都干净"""
        self.reset(_r9_reg_fresh()); self.task, self.rec = False, ("none", "")
        for _p in (self.uxlam, self.lnk, self.copy):
            if os.path.lexists(_p):
                os.remove(_p)
        for _d in (self.mdir, self.rdir, self.kit):
            _shutil.rmtree(_d, ignore_errors=True)

    def new_user(self):
        _wf(self.uxlam, self.new_bytes("AttachLink.xlam"))
        self.set("HKCU", _OPT, [], [("OPEN", "AttachLink.xlam")]); self.set("HKCU", _AIM, [], [])
        self.set("HKCU", _TL, ["AttachLink"], []); self.set("HKCU", _TL + "\\AttachLink", [], [("Path", sa._user_addin_dir() + "\\")])

    def new_machine(self):
        for _n in self.MACH:
            _wf(os.path.join(self.mdir, _n), self.new_bytes(_n))
        self.set("HKLM", _TL, ["AttachLink"], []); self.set("HKLM", _TL + "\\AttachLink", [], [("Path", self.mdir + "\\")])
        self.task = True

    def refiling_gone(self):
        _shutil.rmtree(self.rdir, ignore_errors=True)
        if os.path.lexists(self.lnk):
            os.remove(self.lnk)

    def snap(self):
        """电脑现状快照：所有文件（路径 + 内容）+ 注册表 + 计划任务 + 记录器状态"""
        out = []
        for _root, _dirs, _files in os.walk(self.e.tmp):
            for _f in _files:
                _p = os.path.join(_root, _f)
                out.append((os.path.relpath(_p, self.e.tmp), _rf(_p)))
        return sorted(out), repr(self.d), self.task, self.rec


class _R9BadReg(_R9Reg):
    def reg_values(self, hive, path): raise OSError("模拟注册表读不了")


with _R9Env() as _e:
    _b = _R9Box(_e)
    _CLEAN = "■ 安装检查：安装前查到的旧版内容已全部清除，现在都是本包的版本。"

    q = Q(); r = sa.postinstall_verify(q, None, machine_deployed=True)
    check(r == {"lines": [], "core": 0, "soft": 0, "machine_pending": False, "log_last": ""} and q.lines == [], "装完核对：没有安装前检查结果 → 空结果")
    _FRESH = "本机原先没有安装过 AttachLink，已按全新安装处理。"
    q = Q(); r = sa.postinstall_verify(q, {"found": {}, "notes": [], "recorder": ("none", "")}, machine_deployed=True)
    check(r["lines"] == ["■ 安装检查：" + _FRESH] and r["core"] == 0 and r["soft"] == 0
          and q.lines == ["\n[安装检查] " + _FRESH + "\n"] and r["log_last"] == "[安装检查] " + _FRESH,
          "装完核对：原先没装过 → 一行「已按全新安装处理」，结论同时写进日志")
    # 2026-12-08 oracle S3：有「无法确认」的项时，开头一句与装完核对的结论都要带出来，不能说「没有安装过」
    with _r9_patch({"scan_installed": lambda probe=None: {"found": {}, "notes": ["计划任务：无法确认（超时）"],
                                                          "recorder": ("none", "")}}):
        q = Q(); _real_pre_check(q)
    _head = "".join(q.lines)
    check("没有查到已安装的 AttachLink（有 1 项无法确认，见下）" in _head and "本机没有安装过" not in _head,
          "安装前检查：found 为空但有 notes → 开头一句如实写「有 1 项无法确认」，不说「没有安装过」")
    q = Q(); r = sa.postinstall_verify(q, {"found": {}, "notes": ["计划任务：无法确认（超时）", "受信任位置：无法确认"],
                                           "recorder": ("none", "")}, machine_deployed=True)
    check(r["lines"] == ["■ 安装检查：安装前没有查到旧版内容（有 2 项当时无法确认），已按全新安装完成。"]
          and r["log_last"] == "[安装检查] 安装前没有查到旧版内容（有 2 项当时无法确认），已按全新安装完成。",
          "装完核对：有 notes → 结论带出「当时无法确认」的项数，不说「没有安装过」")

    def _verify(info, deployed=True, **extra):
        q = Q()
        with _r9_patch(dict({"_recorder_status": lambda: _b.rec}, **extra)), \
             _r9_probe_patch(reg=_b, task=lambda n: _b.task, rec=lambda: _b.rec):
            r = sa.postinstall_verify(q, info, machine_deployed=deployed)
        return r, q

    def _in_log(q, line):
        """正文里的每一行，日志里都有对应的「[安装检查] 」行：明细「· x」↔「[安装检查] x」；结论「■ 安装检查：X」↔「[安装检查] X」"""
        if line.startswith("· "):
            want = "[安装检查] " + line[2:]
        elif line.startswith("■ 安装检查："):
            want = "[安装检查] " + line[len("■ 安装检查："):]
        else:
            return False
        return ("\n" + want + "\n") in q.lines

    def _log_tail(q):
        return [ln for ln in q.lines if ln.strip()][-1].strip()

    _CONCL = "安装前查到的旧版内容已全部清除，现在都是本包的版本。"

    # 安装前检查只读：检查前后电脑上一模一样
    _b.old(); _before = _b.snap(); _ps0 = []; q = Q()
    with _r9_patch({"_recorder_status": lambda: _b.rec, "_run_ps_file": lambda s, *a, timeout=90: (_ps0.append(a) or (0, ""))}), \
         _r9_probe_patch(reg=_b, task=lambda n: _b.task, rec=lambda: _b.rec):
        info = sa.preinstall_check(q)
    check(_b.snap() == _before and _ps0 == [], "安装前检查：只读——检查前后文件、注册表、计划任务、记录器状态一模一样")
    check(list(info["found"]) == list(sa.PRE_ORDER) and info["recorder"] == ("running", _b.kit), "装完核对的前提：九类全查到")

    # 不读版本号、不比较版本：检查、清理（真的停了记录器、清了 Re-Filing）、核对各跑一遍，read_version 一次都不被调用
    _b.old(); _ver = []
    with _r9_patch({"read_version": lambda: _ver.append(1), "payload_dir": lambda: _b.pay,
                    "_recorder_status": lambda: _b.rec,
                    "_run_ps_file": lambda s, *a, timeout=90: (setattr(_b, "rec", ("stopped", _b.kit)) or (0, "RECORDER_STOPPED"))}), \
         _r9_probe_patch(reg=_b, task=lambda n: _b.task, rec=lambda: _b.rec):
        q = Q(); info = sa.preinstall_check(q)
        got = sa.preinstall_cleanup(q, info)
        sa.postinstall_verify(q, info, machine_deployed=True)
    check(_ver == [] and len(got) == 2 and not os.path.exists(_b.rdir) and _b.rec == ("stopped", _b.kit),
          "安装前检查 / 清理 / 核对：全程不读版本号（read_version 一次都没被调用）")

    with _r9_patch({"payload_dir": lambda: _b.pay}):
        # 全部换成本包的版本
        _b.new_user(); _b.new_machine(); _b.refiling_gone(); _b.rec = ("none", "")
        r, q = _verify(info, True)
        check(r["core"] == 0 and r["soft"] == 0 and r["machine_pending"] is False and r["lines"] == [_CLEAN]
              and q.lines == ["\n[安装检查] " + _CONCL + "\n"] and r["log_last"] == "[安装检查] " + _CONCL,
              "装完核对：旧版内容全部清除或换成本包的版本 → 一行结论、无问题明细；结论同时写进日志")

        # 都还是旧的
        _b.old(); info = sa.scan_installed(_b)
        with _r9_patch({"testkit_enabled": lambda: False}):
            r, q = _verify(info, True)
        check(r["core"] == 5 and r["soft"] == 2 and r["machine_pending"] is False, "装完核对：都还是旧的 → 核心 5 项、其它 2 项")
        _SUM7 = "■ 安装检查：安装前查到的旧版内容还有 7 项没有清除或换成本包的版本（明细见日志里带 [安装检查] 的行）"
        check(r["lines"][0] == _SUM7 and len(r["lines"]) == 8 and all(x.startswith("· ") for x in r["lines"][1:]),
              "装完核对：有问题 → 一行汇总 + 逐项明细")
        check("".join(q.lines).count("\n[安装检查] ") == 8 and all(_in_log(q, x) for x in r["lines"])
              and _log_tail(q) == r["log_last"] == "[安装检查] " + _SUM7[len("■ 安装检查："):],
              "装完核对：每个问题与最后的结论都写进日志（带 [安装检查] 前缀）；正文每一行在日志里都有对应行")
        for _x in ("· 用户级加载项还不是本包的版本：" + _b.uxlam,
                   "· 仍有指向其它路径的加载项登记：C:\\old\\AttachLink.xlam；C:\\old2\\AttachLink.xlam；C:\\old3\\AttachLink.xlam",
                   "· 用户级受信任位置不是预期的路径：C:\\old\\",
                   "· 机器级部署目录里还不是本包的版本：AttachLink.Watchdog.exe、AttachLink.WatchdogLauncher.exe、AttachLink.xlam、watchdog.ps1",
                   "· 机器级受信任位置不是预期的路径：C:\\Program Files\\AttachLink\\",
                   "· 2.0 版留下的 Re-Filing 没能清除（可能 Re-Filing 正在运行；关掉它以后可以手动删除）：目录 " + _b.rdir
                   + "、开始菜单快捷方式 " + sa.REFILING_SHORTCUT_NAME,
                   "· 测试记录器仍在记录（本包不是测试包）"):
            check(_x in r["lines"], "装完核对：明细「" + _x[:40] + "…」")

        # 没有完成机器级部署：机器级不核对、不算问题，结论只说用户级
        _b.old(); info = sa.scan_installed(_b); _b.new_user(); _b.refiling_gone(); _b.rec = ("none", "")
        r, q = _verify(info, False)
        _PEND = "用户级的旧版内容已换成本包的版本；机器级的几项这次没有核对（这次没有完成机器级部署，原因见上面的说明）。"
        check(r["machine_pending"] is True and r["core"] == 0 and r["soft"] == 0 and r["lines"] == ["■ 安装检查：" + _PEND]
              and q.lines == ["\n[安装检查] " + _PEND + "\n"], "装完核对：机器级没部署成 → 只说用户级已换好，不说「已全部清除」；结论同时写进日志")
        _shutil.rmtree(_b.mdir); _b.task = False; _b.set("HKLM", _TL, [], [])
        info = sa.scan_installed(_b); r, q = _verify(info, False)
        check(r["machine_pending"] is False and r["lines"] == [_CLEAN], "装完核对：安装前没查到机器级内容 → 不算「机器级待换」")
        # 机器级没部署成、而且用户级还有问题：汇总行里带上「机器级的几项这次没有核对」
        _b.old(); info = sa.scan_installed(_b); _b.new_user(); _b.refiling_gone(); _b.rec = ("none", "")
        _b.set("HKCU", _TL + "\\AttachLink", [], [("Path", "C:\\old\\")])
        r, q = _verify(info, False)
        check(r["core"] == 1 and r["machine_pending"] is True
              and r["lines"][0] == "■ 安装检查：安装前查到的旧版内容还有 1 项没有清除或换成本包的版本（明细见日志里带 [安装检查] 的行）；机器级的几项这次没有核对。"
              and all(_in_log(q, x) for x in r["lines"]) and _log_tail(q) == r["log_last"],
              "装完核对：有问题 + 机器级没部署成 → 汇总行带一句「机器级的几项这次没有核对」，也写进日志")

        def _all_new():
            _b.old(); info = sa.scan_installed(_b); _b.new_user(); _b.new_machine(); _b.refiling_gone(); _b.rec = ("none", "")
            return info

        # 计划任务：不在了 = 核心问题；查询出错 = 没能核对（不能当成「不在了」）
        info = _all_new(); _b.task = False; r, q = _verify(info, True)
        check(r["core"] == 1 and r["soft"] == 0 and r["lines"][1] == "· 计划任务 " + sa.MACHINE_TASK_NAME + " 不在了", "装完核对：计划任务没了 → 核心问题")
        info = _all_new(); _b.task = "查询出错（退出码 1）"; r, q = _verify(info, True)
        check(r["core"] == 0 and r["soft"] == 1 and r["lines"][1] == "· 计划任务：装完后没能核对（查询出错（退出码 1））",
              "装完核对：计划任务查询出错 → 只算「没能核对」，不算「不在了」")

        # 受信任位置 / 登记 / 文件
        info = _all_new(); _b.set("HKCU", _TL + "\\AttachLink", [], [("Path", "C:\\old\\")]); r, q = _verify(info, True)
        check(r["core"] == 1 and r["lines"][1] == "· 用户级受信任位置不是预期的路径：C:\\old\\", "装完核对：用户级受信任位置不对 → 核心问题")
        info = _all_new(); _b.set("HKCU", _TL + "\\AttachLink", [], []); r, q = _verify(info, True)
        check(r["core"] == 1 and r["lines"][1] == "· 用户级受信任位置不是预期的路径：没有登记", "装完核对：用户级受信任位置没登记 → 核心问题")
        _det = sa.scan_installed(_b)["found"].get(sa.PRE_USER_TRUST)
        check(_det == ["用户级受信任位置：（登记项还在，但没有登记路径）"], "安装前检查：受信任位置的登记项还在但没有路径 → 也算查到，明细如实写（实际 " + repr(_det) + "）")
        info = _all_new(); _b.set("HKLM", _TL + "\\AttachLink", [], [("Path", "D:\\x\\")]); r, q = _verify(info, True)
        check(r["core"] == 1 and r["lines"][1] == "· 机器级受信任位置不是预期的路径：D:\\x\\", "装完核对：机器级受信任位置不对 → 核心问题")
        info = _all_new(); _b.set("HKCU", _OPT, [], [("OPEN", "C:\\old\\AttachLink.xlam")]); r, q = _verify(info, True)
        check(r["core"] == 1 and r["lines"][1] == "· 仍有指向其它路径的加载项登记：C:\\old\\AttachLink.xlam", "装完核对：仍有指向其它路径的登记 → 核心问题")
        info = _all_new(); _wf(os.path.join(_b.mdir, "AttachLink.Watchdog.exe"), b"OLD"); r, q = _verify(info, True)
        check(r["core"] == 1 and r["lines"][1] == "· 机器级部署目录里还不是本包的版本：AttachLink.Watchdog.exe", "装完核对：机器级文件没换 → 核心问题")
        info = _all_new(); _wf(_b.uxlam, b"OLD"); r, q = _verify(info, True)
        check(r["core"] == 1 and r["lines"][1] == "· 用户级加载项还不是本包的版本：" + _b.uxlam, "装完核对：用户级加载项没换 → 核心问题")
        info = _all_new(); os.remove(_b.uxlam); r, q = _verify(info, True)
        check(r["core"] == 1 and r["lines"][1] == "· 用户级加载项不在预期位置：" + _b.uxlam, "装完核对：用户级加载项不在了 → 核心问题")

        # 安装器副本：没刷新 → 说明行；已刷新 → 不报
        _up = _e.p("up", "AttachLinkSetup.exe"); _wf(_up, b"NEW-setup")
        with _r9_patch({"is_frozen": lambda: True, "_running_exe_for_copy": lambda: _up}):
            info = _all_new(); _wf(_b.copy, b"OLD-setup"); r, q = _verify(info, True)
            check(r["core"] == 0 and r["soft"] == 1 and r["lines"][1] == "· 安装器副本没有刷新成本包的版本：" + _b.copy, "装完核对：安装器副本没刷新 → 说明行")
            info = _all_new(); _wf(_b.copy, b"OLD-setup"); _wf(_up, b"NEW-setup"); _wf(_b.copy, b"NEW-setup"); r, q = _verify(info, True)
            check(r["core"] == 0 and r["soft"] == 0, "装完核对：安装器副本已刷新 → 不报")
        check(_rf(_b.uxlam) == b"NEW-AttachLink.xlam", "装完核对：（沙箱自检）用户级文件确是本包的版本")

        # Re-Filing 只剩一半
        info = _all_new(); _wf(_b.lnk, b"lnk"); r, q = _verify(info, True)
        check(r["soft"] == 1 and r["core"] == 0 and r["lines"][1] == "· 2.0 版留下的 Re-Filing 没能清除（可能 Re-Filing 正在运行；关掉它以后可以手动删除）：开始菜单快捷方式 " + sa.REFILING_SHORTCUT_NAME,
              "装完核对：Re-Filing 只剩快捷方式 → 说明行")
        info = _all_new(); _wf(os.path.join(_b.rdir, "x.exe"), b"rf"); r, q = _verify(info, True)
        check(r["soft"] == 1 and r["core"] == 0 and r["lines"][1] == "· 2.0 版留下的 Re-Filing 没能清除（可能 Re-Filing 正在运行；关掉它以后可以手动删除）：目录 " + _b.rdir,
              "装完核对：Re-Filing 只剩目录 → 说明行")

        # 对照文件缺失 / 核对自身出错 → 「没能核对」，不外抛
        os.remove(_b.pay_path("AttachLink.xlam")); info = _all_new(); r, q = _verify(info, True)
        check(r["soft"] == 1 and r["core"] == 0 and r["lines"][1] == "· 用户级加载项：装完后没能核对（本包里找不到对照文件 " + _b.pay_path("AttachLink.xlam") + "）",
              "装完核对：本包里找不到对照文件 → 「没能核对」，不外抛")
        _b.put_pay()
        info = _all_new()
        q = Q()
        with _r9_probe_patch(reg=_R9BadReg(_r9_reg_old().d), task=lambda n: _b.task, rec=lambda: _b.rec):
            r = sa.postinstall_verify(q, info, machine_deployed=True)
        check(r["soft"] >= 1 and r["core"] == 0 and any("装完后没能核对" in x for x in r["lines"]) and any("模拟注册表读不了" in x for x in q.lines),
              "装完核对：核对自身出错 → 每项只记一句「没能核对」，不外抛（实际 " + repr((r, q.lines)) + "）")

        # -LegacyPowerShell 形态：不部署 .NET 看门狗，机器目录里没有它不算问题
        os.remove(_b.pay_path("AttachLink.Watchdog.exe")); info = _all_new(); os.remove(os.path.join(_b.mdir, "AttachLink.Watchdog.exe")); r, q = _verify(info, True)
        check(r["core"] == 0 and r["soft"] == 0 and r["lines"] == [_CLEAN], "装完核对：-LegacyPowerShell 形态（没有 .NET 看门狗）→ 不报")
        _b.put_pay()

        # 测试记录器：本包不是测试包却仍在记录 → 说明行；本包是测试包（装完会重新开始记录）→ 不报
        info = _all_new(); _b.rec = ("running", _b.kit)
        r, q = _verify(info, True)
        check(r["soft"] == 1 and r["core"] == 0 and r["lines"][1] == "· 测试记录器仍在记录（本包不是测试包）",
              "装完核对：正式包装上去后记录器仍在记录 → 说明行")
        r, q = _verify(info, True, testkit_enabled=lambda: True)
        check(r["soft"] == 0 and r["core"] == 0 and r["lines"] == [_CLEAN], "装完核对：本包是测试包（装完会重新开始记录）→ 不报")



# ---------------- (e) 接进「一键安装」 ----------------
with _R9Env() as _e:
    _b = _R9Box(_e)
    _ev = []

    def _fake_ps(script, *extra, timeout=90):
        """假的记录器脚本：Stop（不带 -NoPack）后记录器停下、工具目录里多出一个记录包"""
        _ev.append("ps " + " ".join(extra))
        if extra[:2] == ("-Mode", "Stop") and "-NoPack" not in extra:
            _b.rec = ("stopped", _b.kit)
            _wf(os.path.join(_b.kit, _R9_ZIP), b"zip")
        return (0, "RECORDER_STOPPED")

    def _install_user(replace=True):
        def f(outq, label=""):
            _ev.append("standard_install")
            if label:
                outq.put("\n" + label + "\n")
            _b.new_user()
            if not replace:
                _wf(_b.uxlam, b"OLD-AttachLink.xlam")
            return sa.ActionResult(sa.OK, 0, "加载项已启用", "")
        return f

    def _deploy(code):
        def f(outq, label=""):
            _ev.append("deploy_elevated %d" % code)
            if label:
                outq.put("\n" + label + "\n")
            if code == 0:
                _b.new_machine()
            return sa.ActionResult(sa.OK if code == 0 else sa.FAIL, code, "x", "")
        return f

    def _hc(outq, heartbeat_wait_s=0):
        _ev.append("health_check")
        return sa.ActionResult(sa.OK, 0, "健康检查：全部正常", "")

    def _hc_fail(outq, heartbeat_wait_s=0):
        _ev.append("health_check")
        return sa.ActionResult(sa.FAIL, 10, "健康检查：1 项异常", "健康检查：1 项异常\n· watchdog 看门狗没有响应")

    def _start(outq):
        _ev.append("testkit_start")
        return ""

    # 安装器日志文件与记录工具目录都指到临时目录；队列像静默模式那样 put 一行就同步落盘
    _logf = _e.p("Temp", "AttachLinkSetup.log")
    _snap = os.path.join(_b.kit, "AttachLinkSetup-install.log")

    class _Q2(Q):
        def put(self, line):
            super().put(line)
            with open(_logf, "ab") as f:
                f.write(line.encode("utf-8"))

    def go(setup, deploy=0, user=True, pre=None, clean=None, ver=None, hc=_hc, start=_start, first=None, snap=None):
        """跑一遍真的一键安装：三个 R9 入口用真函数；安装 / 部署 / 健康检查 / 记录器 / 安装包目录换成临时的。
        snap 给了才用真的 testkit_resnapshot_log（日志文件、记录工具目录都指到临时目录，队列像静默模式那样同步落盘）"""
        setup(); _ev.clear()
        m = {"preinstall_check": pre or _real_pre_check, "preinstall_cleanup": clean or _real_pre_cleanup,
             "postinstall_verify": ver or _real_post_verify, "standard_install": first or _install_user(user),
             "deploy_elevated": _deploy(deploy), "health_check": hc, "testkit_start": start, "testkit_enabled": lambda: True,
             "_recorder_status": lambda: _b.rec, "_run_ps_file": _fake_ps, "payload_dir": lambda: _b.pay,
             "testkit_resnapshot_log": snap or (lambda last_line, wait_s=3.0: "")}
        if snap:
            m.update({"log_file_path": lambda: _logf, "testkit_candidates": lambda: [_b.kit]})
        q = _Q2() if snap else Q()
        with _r9_patch(m), _r9_probe_patch(reg=_b, task=lambda n: _b.task, rec=lambda: _b.rec):
            r = sa.safe(sa.install_all, q)
        return r, q

    _CLEAN = "■ 安装检查：安装前查到的旧版内容已全部清除，现在都是本包的版本。"
    _CLEAN_LOG = "[安装检查] 安装前查到的旧版内容已全部清除，现在都是本包的版本。"
    _USER_OK = "■ 安装检查：用户级的旧版内容已换成本包的版本；机器级的几项这次没有核对（这次没有完成机器级部署，原因见上面的说明）。"
    _USER_OK_LOG = "[安装检查] 用户级的旧版内容已换成本包的版本；机器级的几项这次没有核对（这次没有完成机器级部署，原因见上面的说明）。"
    _AGAIN = "重新运行「一键安装」并允许管理员授权后，才会换成本包的版本。"
    _PEND1223 = ("这次没有完成机器级部署（管理员授权被取消），C:\\Program Files\\AttachLink 和计划任务里仍是原来装的版本；" + _AGAIN)

    # A. 装过旧版（含 2.0 线留下的东西）+ 管理员授权被取消
    r, q = go(_b.old, deploy=1223)
    _log = "".join(q.lines)
    check(r.kind == sa.PARTIAL and r.code == 1223 and r.title == "加载项已安装，鼎信诺环境未部署",
          "一键安装 A：授权被取消 → 结论仍是「加载项已安装，鼎信诺环境未部署」")
    check(_log.index("安装检查：检测到已安装的 AttachLink（") < _log.index("［1/2］")
          < _log.index("[测试记录] 发现旧的测试记录正在进行") < _log.rindex("［2/2］"),
          "一键安装 A：顺序 = 安装检查 → 用户级安装 → 清理旧版（停记录）→ 机器级部署")
    check(not os.path.exists(_b.rdir) and not os.path.lexists(_b.lnk), "一键安装 A：2.0 版留下的 Re-Filing 目录与快捷方式已清掉")
    check(_b.rec == ("stopped", _b.kit) and os.path.isfile(os.path.join(_b.kit, _R9_ZIP)), "一键安装 A：旧的测试记录已停止并打包")
    check(_rf(_b.uxlam) == b"NEW-AttachLink.xlam" and _rf(os.path.join(_b.mdir, "AttachLink.xlam")) == b"OLD-AttachLink.xlam",
          "一键安装 A：用户级已是本包的版本，机器级没动")
    check("\n■ 安装检查：" + _PEND1223 in r.body and "\n" + _USER_OK in r.body, "一键安装 A：正文写明「用户级已换好；机器级仍是原来装的版本」")
    check("已全部清除" not in r.body and "已按全新安装处理" not in r.body, "一键安装 A：不说「已全部清除」「全新安装」")
    check("■ 测试记录：原来正在进行的记录已停止，已有记录打包成：\n" + os.path.join(_b.kit, _R9_ZIP) in r.body
          and "■ 旧版残留：已清掉 2.0 版留下的 Re-Filing（开始菜单快捷方式、目录）" in r.body, "一键安装 A：清理结果进正文")
    check("\n[安装检查] " + _PEND1223 + "\n" in q.lines and "\n" + _USER_OK_LOG + "\n" in q.lines
          and "[安装检查] 旧版残留：已清掉 2.0 版留下的 Re-Filing（开始菜单快捷方式、目录）\n" in q.lines,
          "一键安装 A：机器级说明、清理结论、核对结论都同时写进日志（每行带 [安装检查] 前缀）")
    check(_ev == ["standard_install", "ps -Mode Stop", "deploy_elevated 1223", "health_check", "testkit_start"],
          "一键安装 A：全程只拉起一次用户级安装、一次机器级部署（只弹一次管理员授权）")

    # B. 机器级也装好
    r, q = go(_b.old)
    check(r.kind == sa.OK and r.code == 0 and r.title == "一键安装完成" and "\n" + _CLEAN in r.body,
          "一键安装 B：旧版内容全部清掉 / 换成本包的版本 → OK，正文一行「已全部清除」")
    check("这次没有完成机器级部署" not in r.body and _USER_OK not in r.body, "一键安装 B：机器级部署成功时不写「没有完成机器级部署」")

    # C. 用户级加载项没换成本包的版本
    r, q = go(_b.old, user=False)
    check(r.kind == sa.PARTIAL and r.code == 0 and r.title == "安装完成，但安装检查发现 1 项旧版内容仍在",
          "一键安装 C：用户级加载项没换成本包的版本 → 结论降为 PARTIAL（退出码不变），标题写明项数")
    check("· 用户级加载项还不是本包的版本：" + _b.uxlam in r.body, "一键安装 C：正文有明细")

    # D. 没装过：按全新安装
    r, q = go(_b.fresh)
    _log = "".join(q.lines)
    check(r.kind == sa.OK and r.code == 0 and r.title == "一键安装完成", "一键安装 D：没装过 → OK")
    check(_log.count("\n安装检查：本机没有安装过 AttachLink，按全新安装处理。\n") == 1
          and "■ 安装检查：本机原先没有安装过 AttachLink，已按全新安装处理。" in r.body, "一键安装 D：日志与正文各有一句「按全新安装处理」")
    check("■ 旧版残留" not in r.body and "■ 测试记录" not in r.body and "检测到已安装" not in _log and "ps " not in " ".join(_ev),
          "一键安装 D：没有旧版可清，不动任何东西")

    # E. 第一步（用户级安装）就失败：安装检查照做，但旧版的东西一概不动
    r, q = go(_b.old, first=lambda outq, label="": sa._failed(2, "加载项安装失败（退出码 2）", "加载项未能安装。"))
    _log = "".join(q.lines)
    check(r.kind == sa.FAIL and r.code == 2, "一键安装 E：用户级安装失败 → 原样返回失败")
    check("安装检查：检测到已安装的 AttachLink（" in _log, "一键安装 E：安装检查照做、照写日志")
    check("■ 安装检查：" not in r.body and "■ 旧版残留" not in r.body and "■ 测试记录" not in r.body,
          "一键安装 E：第一步就失败时正文不写清理 / 核对结论")
    check(os.path.isdir(_b.rdir) and os.path.lexists(_b.lnk) and _b.rec == ("running", _b.kit)
          and "testkit_start" not in _ev and "deploy_elevated" not in " ".join(_ev) and "health_check" not in _ev,
          "一键安装 E：没走到清理——Re-Filing、快捷方式、记录器都原样；机器级部署、健康检查、重新开始记录都没跑")

    # F / G / H. 三个环节各自出错：各记一行日志，安装结论不变
    def _boom(tag):
        def f(*a, **k):
            raise RuntimeError(tag)
        return f
    for _tag, _line, _kw in (("pre-boom", "[安装检查] 自身出错（不影响安装结果）：pre-boom\n", {"pre": _boom("pre-boom")}),
                             ("clean-boom", "[安装检查] 清理旧版内容时出错（不影响安装结果）：clean-boom\n", {"clean": _boom("clean-boom")}),
                             ("ver-boom", "[安装检查] 装完核对自身出错（不影响安装结果）：ver-boom\n", {"ver": _boom("ver-boom")})):
        r, q = go(_b.old, **_kw)
        check(r.kind == sa.OK and r.code == 0 and r.title == "一键安装完成" and ("\n" + _line) in q.lines,
              "一键安装 F/G/H：" + _tag + " → 只记一行日志，结论仍是「一键安装完成」")

    # I. 授权被取消，但安装前没查到机器级内容：不说「机器级仍是原来装的版本」
    def _no_machine():
        _b.old(); _shutil.rmtree(_b.mdir); _b.task = False; _b.set("HKLM", _TL, [], [])
    r, q = go(_no_machine, deploy=1223)
    check("仍是原来装的版本" not in r.body and "这次没有完成机器级部署" not in r.body and "\n" + _CLEAN in r.body,
          "一键安装 I：没查到机器级内容时，授权被取消也不说「机器级仍是原来装的版本」")

    # J / K / L. 机器级部署没成的三种原因，说明各不相同
    r, q = go(_b.old, deploy=13)
    check(r.kind == sa.PARTIAL and r.code == 13 and r.title == "加载项已安装，鼎信诺环境未部署（计划任务没能登记成预期的样子）",
          "一键安装 J：退出码 13 → 结论标题不变")
    check("■ 安装检查：这次没有完成机器级部署（计划任务没能登记成预期的样子）——部署目录里的文件已换成本包的版本" in r.body
          and "仍是原来装的版本" not in r.body, "一键安装 J：说明写「文件已换、计划任务不对」，不说「仍是原来装的版本」")
    r, q = go(_b.old, deploy=12)
    check(r.title == "加载项已安装，鼎信诺环境未部署（使用了其他管理员账户授权）"
          and "■ 安装检查：这次没有完成机器级部署（使用了其他管理员账户授权），C:\\Program Files\\AttachLink 和计划任务里仍是原来装的版本" in r.body,
          "一键安装 K：退出码 12 → 说明原因，并写「仍是原来装的版本」")
    r, q = go(_b.old, deploy=1)
    check("■ 安装检查：这次没有完成机器级部署（部署失败，退出码 1）：部署一开始就停了旧的看门狗（计划任务与进程），"
          "C:\\Program Files\\AttachLink 里的文件和计划任务可能还是原来装的版本，看门狗则可能已经停了" in r.body,
          "一键安装 L：其它退出码 → 文件可能还是原来装的版本、看门狗可能已经停了")

    # M. 健康检查没过、但旧版内容已清干净：结论跟着健康检查走，不再叠加「安装检查」
    r, q = go(_b.old, hc=_hc_fail)
    check(r.kind == sa.PARTIAL and r.code == 0 and r.title == "安装完成，但健康检查发现 1 项异常" and "\n" + _CLEAN in r.body,
          "一键安装 M：健康检查没过、旧版内容已清干净 → 结论跟着健康检查走")

    # N. 先停旧记录，装完才重新开始记录
    go(_b.old)
    check(_ev.index("ps -Mode Stop") < _ev.index("testkit_start"), "一键安装 N：先停旧记录，装完再重新开始记录")
    check(_ev.count("ps -Mode Stop") == 1 and "ps -Mode Start" not in _ev, "一键安装 N：清理时停一次记录器；重新开始记录由 testkit_start 负责（这里换了假函数）")

    # O. 日志快照：testkit_start 里那一份是在装完核对之前复制的 → 装完核对之后再复制一次，带上核对的结论；记录器的启动不推迟
    _b.old()
    if os.path.exists(_logf):
        os.remove(_logf)
    r, q = go(lambda: None, snap=sa.testkit_resnapshot_log)
    _snap_txt = _rf(_snap).decode("utf-8")
    check(_snap_txt.count("\n" + _CLEAN_LOG + "\n") == 1 and "\n[测试记录] 日志快照已更新（带上装完核对的结论）：" + _snap + "\n" in q.lines,
          "一键安装 O：记录工具目录里的日志快照带上装完核对的结论（实际 " + repr(_snap_txt[-200:]) + "）")
    check(_ev.index("ps -Mode Stop") < _ev.index("deploy_elevated 0") < _ev.index("health_check") < _ev.index("testkit_start") and r.kind == sa.OK,
          "一键安装 O：记录器的启动不推迟——仍是先停旧记录、装完就重新开始记录，核对与快照更新在最后")
    _tk = {"testkit_enabled": lambda: True, "testkit_candidates": lambda: [_b.kit], "log_file_path": lambda: _logf}
    _old_txt = "[测试记录] 已自动开始\n"
    os.remove(_snap)
    with _r9_patch({**_tk, "full_log_text": lambda: _old_txt}):
        _g1 = sa.testkit_resnapshot_log("")
        _g2 = sa.testkit_resnapshot_log(_CLEAN_LOG, wait_s=0.2)
    check(_g1 == "" and _g2 == _snap and _rf(_snap) == _rf(_logf),
          "日志快照：没有结论行要等 → 不复制；等不到（到时间）→ 仍复制当前日志，返回快照路径")
    os.remove(_snap)
    with _r9_patch({**_tk, "full_log_text": lambda: _old_txt, "testkit_enabled": lambda: False}):
        _g3 = sa.testkit_resnapshot_log(_CLEAN_LOG)
    check(_g3 == "" and not os.path.exists(_snap), "日志快照：不是测试包 → 不复制")
    _seen, _slept = [], []

    def _late():
        _seen.append(1)
        return _old_txt + _CLEAN_LOG + "\n" if len(_seen) >= 3 else _old_txt
    with _r9_patch({**_tk, "full_log_text": _late}), mock.patch.object(sa.time, "sleep", side_effect=lambda s: _slept.append(s)):
        _g4 = sa.testkit_resnapshot_log(_CLEAN_LOG, wait_s=30)
    check(_g4 == _snap and len(_seen) == 3 and len(_slept) == 2 and _rf(_snap) == _rf(_logf),
          "日志快照：结论行还没落到日志文件 → 等它落盘再复制，落盘后不再多等")
    with _r9_patch({**_tk, "full_log_text": lambda: _old_txt}), mock.patch("shutil.copyfile", side_effect=OSError("只读")):
        _g5 = sa.testkit_resnapshot_log(_CLEAN_LOG)
    check(_g5 == "", "日志快照：复制失败 → 返回空串，不外抛")
    with _r9_patch({**_tk, "full_log_text": lambda: _old_txt, "testkit_candidates": lambda: []}):
        _g6 = sa.testkit_resnapshot_log(_CLEAN_LOG)
    check(_g6 == "", "日志快照：没有记录工具目录 → 返回空串")

    # 卸载流程里并进正文的结论，日志里同样有
    _wf(os.path.join(_b.kit, sa.TESTKIT_SCRIPT), b"ps")
    q = Q()
    with _r9_patch({"testkit_enabled": lambda: True, "testkit_candidates": lambda: [_b.kit],
                    "_run_ps_file": lambda s, *a, timeout=90: (0, sa.TESTKIT_STOPPED)}):
        _note = sa.testkit_stop(q)
    check(_note.startswith("■ 测试记录：后台记录已停止") and any("[测试记录] 后台记录已停" in x for x in q.lines),
          "卸载流程：停止记录的结论既进正文、也进日志（实际 " + repr((_note[:30], q.lines)) + "）")


# ---------------- (f) 源码约束 ----------------
def _code(fn):
    """去掉注释行的源码（只看真正执行的语句）"""
    return "\n".join(_l for _l in _inspect.getsource(fn).splitlines() if not _l.strip().startswith("#"))


def _cls_code(cls):
    """整个类的源码（去掉注释行）；类属性换成假函数也不受影响"""
    return "\n".join(_l for _l in _inspect.getsource(cls).splitlines() if not _l.strip().startswith("#"))


_task_src = _inspect.getsource(sa._Probe.task_exists)
check("PRE_PROBE_TASK_ENV" in _task_src and "Get-ScheduledTask -TaskName $n" in _task_src and sa.MACHINE_TASK_NAME not in _task_src,
      "安装前检查：查计划任务用只读的 Get-ScheduledTask，任务名经环境变量传进去（不拼进命令行）")

_read_src = _code(sa.scan_installed) + _code(sa.preinstall_check) + _cls_code(sa._Probe)
for _bad in ("run_elevated", "Start-Process", "runas", "rmtree", "os.remove", "os.unlink", "os.rmdir", "Remove-Item", "Set-ItemProperty",
             "New-Item", "read_version", "SetValueEx", "CreateKey", "DeleteKey", "reg.exe", "schtasks"):
    check(_bad not in _read_src, "安装前检查只读（源码里没有：" + _bad + "）")

for _bad in ("os.remove", "rmtree", "unlink", "os.rmdir", "watchdog.conf"):
    check(_bad not in _code(sa.stop_testkit_recorder) + _code(sa.preinstall_cleanup), "停止测试记录 / 清理旧版残留不删文件、不碰 watchdog.conf（源码里没有：" + _bad + "）")
check("rmtree" in _code(_real_remove_legacy_refiling) and "rmtree" not in _code(sa.preinstall_cleanup),
      "清理旧版残留：只有清 Re-Filing 那一个函数会删目录")   # 看真函数的源码（sa.remove_legacy_refiling 现在是文件开头的守卫包装）
check(sa.PRE_TESTKIT_REINSTALL_PACKS is True, "清理旧版残留：重新安装时旧的测试记录先停止并打包（不丢记录）")

check(list(sa.PRE_LABELS) == list(sa.PRE_ORDER) and len(sa.PRE_ORDER) == 9
      and list(sa.PRE_ORDER) == [sa.PRE_USER_XLAM, sa.PRE_USER_REG, sa.PRE_USER_TRUST, sa.PRE_MACHINE_DIR, sa.PRE_MACHINE_TASK,
                                 sa.PRE_MACHINE_TRUST, sa.PRE_INSTALLER_COPY, sa.PRE_REFILING, sa.PRE_TESTKIT],
      "安装前检查：九类检测项（含 2.0 线留下的 Re-Filing、正在记录的测试记录器），顺序固定")
check(sa.REFILING_DIR_NAME == "Re-Filing" and sa.REFILING_SHORTCUT_NAME == "AttachLink 归档（Re-Filing）.lnk",
      "安装前检查：Re-Filing 目录名与开始菜单快捷方式名和 2.0 线装出来的一致")

_all_src = _code(sa.install_all)
check(_all_src.count("standard_install(") == 1 and _all_src.count("deploy_elevated(") == 1,
      "一键安装：同名组件仍由覆盖安装处理——用户级安装、机器级部署各只跑一遍（不单独跑卸载）")
check(_re.search(r"\b(uninstall\w*|install_refiling)\(", _all_src) is None, "一键安装：不调用卸载、不装 Re-Filing")
_pos = [_all_src.index(_n + "(") for _n in ("preinstall_check", "standard_install", "preinstall_cleanup", "deploy_elevated", "health_check",
                                            "testkit_start", "postinstall_verify")]
check(_pos == sorted(_pos), "一键安装：安装前检查在最前，清理在用户级装好之后，装完核对在最后")

for _c, _why in ((1223, "管理员授权被取消"), (12, "使用了其他管理员账户授权"), (13, "计划任务没能登记成预期的样子"), (1, "部署失败，退出码 1")):
    check(sa._machine_not_deployed_reason(_c) == _why, "机器级没部署成的原因：" + _why)
_n13 = sa._machine_pending_note(13)
check("计划任务没能登记成预期的样子" in _n13 and "部署目录里的文件已换成本包的版本" in _n13 and "仍是原来装的版本" not in _n13,
      "机器级说明：退出码 13 = 文件已换、计划任务不对")
check("（管理员授权被取消）" in sa._machine_pending_note(1223) and "仍是原来装的版本" in sa._machine_pending_note(1223)
      and "（使用了其他管理员账户授权）" in sa._machine_pending_note(12) and "仍是原来装的版本" in sa._machine_pending_note(12),
      "机器级说明：授权被取消 / 用了别的管理员账户 = 机器级仍是原来装的版本")
_n1 = sa._machine_pending_note(1)
check("部署失败，退出码 1" in _n1 and "可能还是原来装的版本" in _n1 and "看门狗则可能已经停了" in _n1
      and "仍是原来装的版本" not in _n1, "机器级说明：其它退出码 = 文件可能还是原来装的版本、看门狗可能已经停了")

# 机器级目录：安装脚本里是写死的 C:\Program Files\AttachLink；取值以 Windows 的标准变量 ProgramW6432 为准
# （2026-12-09 oracle D2-05 更正：原先写的 ProgramW6432Node 不是系统变量，取不到值）。下面只是函数对环境变量的性质：
# 真机上从 32 位程序里拉起本安装器时，Windows 会把 64 位子进程的 ProgramFiles 还原成 ProgramW6432 的值（当日实测五种启动方式），
# 所以新旧取法在正常环境下结果相同，这里不构成行为修复。
check('os.environ.get("ProgramW6432")' in _code(sa._machine_dir) and 'os.environ.get("ProgramW6432Node")' not in _code(sa._machine_dir),
      "机器级目录：只认标准变量 ProgramW6432（取值代码里不再出现 ProgramW6432Node）")
_pf, _pf64 = os.environ.get("ProgramFiles"), os.environ.get("ProgramW6432")
try:
    os.environ["ProgramFiles"] = r"C:\Program Files (x86)"
    os.environ.pop("ProgramW6432", None)
    check(sa._machine_dir() == r"C:\Program Files (x86)\AttachLink", "机器级目录：没有 ProgramW6432 时（32 位系统）取 ProgramFiles")
    os.environ["ProgramW6432"] = r"C:\Program Files"
    check(sa._machine_dir() == r"C:\Program Files\AttachLink", "机器级目录：ProgramFiles 是 (x86) 而 ProgramW6432 是 C:\\Program Files 时取后者（与安装脚本写死的目录一致）")
    os.environ.pop("ProgramFiles", None)
    os.environ.pop("ProgramW6432", None)
    check(sa._machine_dir() == r"C:\Program Files\AttachLink", "机器级目录：两个变量都没有时退回写死的 C:\\Program Files")
finally:
    if _pf is None:
        os.environ.pop("ProgramFiles", None)
    else:
        os.environ["ProgramFiles"] = _pf
    if _pf64 is None:
        os.environ.pop("ProgramW6432", None)
    else:
        os.environ["ProgramW6432"] = _pf64

# 装完核对的结论同时进日志（带 [安装检查] 前缀）：用户回传的安装器日志 / 快照是维护者核对「安装检查是否生效」的凭据
_verify_src, _concl_src, _all_src = _code(sa.postinstall_verify), _code(sa._log_check_concl), _code(sa.install_all)
check('_log_check_concl(outq, concl)' in _verify_src and "outq.put" in _concl_src and '"[安装检查] " + concl' in _concl_src,
      "装完核对：结论行经 _log_check_concl 写进日志（[安装检查] 前缀）")
check('"\\n[安装检查] " + x + "\\n"' in _verify_src and "for x in core + soft:" in _verify_src, "装完核对：每条问题明细也写进日志")
check('"\\n[安装检查] " + note + "\\n"' in _all_src and '"\\n■ 安装检查：" + note' in _all_src, "一键安装：机器级没换成的说明同时进日志与正文")
check(_all_src.index("testkit_start(") < _all_src.index("postinstall_verify(") < _all_src.index("testkit_resnapshot_log("),
      "一键安装：记录器照旧先启动 → 装完核对 → 再更新日志快照（快照带上核对的结论）")
for _c in (1223, 12, 13, 1):
    check(not sa._machine_pending_note(_c).startswith(("[", "■")), "机器级说明（退出码 %d）：本身不带前缀，由 install_all 加「[安装检查] 」与「■ 安装检查：」" % _c)

# 健康检查 diag.setuplog 的措辞如实：安装流程内部读到的可能是更早另一次运行的结论（只改措辞，不改逻辑）
with open(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "scripts", "healthcheck.ps1"), encoding="utf-8-sig") as _f:
    _hc_src = _f.read()
check('安装器日志里最近的一条结论（可能是更早的另一次运行）：$rl' in _hc_src and '安装器日志最近结论：$rl' not in _hc_src,
      "健康检查：diag.setuplog 写成「最近的一条结论（可能是更早的另一次运行）」")

# ====================== (n) 2026-12-08 评审会：A 项日志尾部 / C 项卸载收尾 / F-3 退出码 12 文案 ======================
print()
print("=== (n) 2026-12-08 评审会：结果正文的日志尾部、卸载收尾、退出码 12 的出口 ===")


def _with_sandbox_temp(fn):
    """把 %TEMP% 指到临时目录再跑 fn（安装日志 / 看门狗日志都按 %TEMP% 定位），跑完恢复并删除"""
    d = tempfile.mkdtemp(prefix="al-n-")
    saved = os.environ.get("TEMP")
    os.environ["TEMP"] = d
    try:
        fn(d)
    finally:
        if saved is None:
            os.environ.pop("TEMP", None)
        else:
            os.environ["TEMP"] = saved
        _shutil.rmtree(d, ignore_errors=True)


# n.1 安装日志末尾：只挑错误行，最多 3 行、每行最多 200 字，跳过 PowerShell 报错的续行
def _n1(d):
    _logf = os.path.join(d, "AttachLinkSetup.log")
    with open(_logf, "w", encoding="utf-8") as f:
        f.write("===== AttachLinkSetup /install-all @ 2026-12-08 20:00:00 =====\n")
        f.write("错误：复制文件失败。\n")
        f.write("+ 所在位置 行:1 字符: 1\n")
        f.write("+ CategoryInfo          : NotSpecified: (:) [], MethodInvocationException\n")
        f.write("+ FullyQualifiedErrorId : NativeCommandError\n")
        f.write("Exception: 另一个程序正在使用此文件\n")
        f.write("错误：第二条错误\n")
        f.write("错误：第三条错误\n")
        f.write("错误：" + "长" * 300 + "\n")
    with _r9_patch({"log_file_path": lambda: _logf}):
        got = sa._log_tail_errors()
    lines = got.split("\n")
    check(len(lines) == 3, "n.1 日志尾部最多挑 3 行错误（实际 %d 行）" % len(lines))
    check(lines[0] == "错误：第二条错误" and lines[1] == "错误：第三条错误" and lines[2].startswith("错误：长"),
          "n.1 只留错误行、取最后 3 行（实际：%r）" % lines)
    check(all(not x.startswith("+ ") for x in lines) and "CategoryInfo" not in got and "FullyQualifiedErrorId" not in got,
          "n.1 PowerShell 报错的续行（+ 所在位置 / + CategoryInfo / + FullyQualifiedErrorId）不进正文")
    check(len(lines[2]) == 200 and lines[2].endswith("…"), "n.1 超长行截成 200 字、末尾加「…」（实际长度 %d）" % len(lines[2]))


_with_sandbox_temp(_n1)


# n.1b 真机形状（2026-12-08 修复轮真机回归）：日志跨运行追加，上一次成功运行的收尾（健康检查里「无错误关键字」
# 「且无异常」）就压在这一次的标题行上面；这一次的 throw 带一大串 PowerShell 装饰行（位置、源码回显、CategoryInfo）；
# scripts\setup.ps1 还会补一句通用的「安装失败…」。正文只能留这一次运行里真正的三句。
def _n1b(d):
    _logf = os.path.join(d, "AttachLinkSetup.log")
    s1 = "文件被占用：请关闭 Excel 和 WPS（表格、文字、演示）后重试。"
    s2 = "关掉所有窗口仍提示占用：是后台的 WPS / Excel 进程占着文件。"
    s3 = "此时安装会失败：请在任务管理器结束 wps.exe、et.exe、EXCEL.EXE。"
    for prefix in ("WARNING: ", "警告: "):   # PowerShell 报警行的前缀随界面语言变（本机实测是英文）
        with open(_logf, "w", encoding="utf-8") as f:
            f.write("===== AttachLinkSetup /install-all @ 2026-12-08 20:00:00 =====\n")
            f.write("【通过】machine.files 机器级文件齐全\n")
            f.write("【信息】diag.logerrors 最近 13 行日志无错误关键字\n")
            f.write("验证：%TEMP%\\AttachLinkWatchdog.log 应出现「看门狗启动」且无异常。\n")
            f.write("[安装检查] 安装检查：安装前查到的旧版内容已全部清除\n")
            f.write("[结果] 一键安装完成（退出码 0）\n")
            f.write("===== AttachLinkSetup /install-all @ 2026-12-08 21:00:00 =====\n")
            f.write("[silent] 开始安装\n")
            f.write(">> 已找到安装包 dist\\AttachLink.xlam\n")
            # 三句短话各带 PowerShell 的位置行和源码回显（下面四行是一组）
            f.write(prefix + s1 + "\n")
            f.write("At D:\\x\\build\\install.ps1:545 char:13\n")
            f.write("+             Write-Warning '文件被占用：请关闭 Excel 和 WPS（表格、文字、演示）后重试。'\n")
            f.write("+             ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~\n")
            f.write(prefix + s2 + "\n")
            f.write("所在位置 行:546 字符: 13\n")
            f.write("+             Write-Warning '关掉所有窗口仍提示占用：是后台的 WPS / Excel 进程占着文件。'\n")
            f.write(prefix + s3 + "\n")
            f.write("所在位置 D:\\x\\build\\install.ps1:547 字符: 13\n")
            f.write("+             Write-Warning '此时安装会失败：请在任务管理器结束 wps.exe、et.exe、EXCEL.EXE。'\n")
            # 这一句 throw 是让脚本以错误结束的，故意不带「占用 / 失败」字样（带了就把上面三句挤出正文）
            f.write("安装没有完成：加载项文件正被别的程序使用，复制不进去。（要写入的文件：C:\\Users\\u\\AppData\\Roaming\\Microsoft\\AddIns\\AttachLink.xlam）\n")
            f.write("At D:\\x\\build\\install.ps1:548 char:13\n")
            f.write("+             throw ('安装没有完成：加载项文件正被别的程序使用，复制不进去。（要写入的文件：' + $destXlam  ...\n")
            f.write("+             ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~\n")
            f.write("    + CategoryInfo          : OperationStopped: (安装没有完成：加载项文件正被别...ttachLink.xlam）:String) [], RuntimeException\n")
            f.write("    + FullyQualifiedErrorId : 安装没有完成：加载项文件正被别的程序使用，复制不进去。（要写入的文件：C:\\Users\\u\\AppData\\Roaming\\Microsoft\\AddIns\\Attac \n")
            f.write("   hLink.xlam）\n")
            f.write("安装失败，请把上方错误信息反馈给分发人。\n")
            f.write("At D:\\x\\scripts\\setup.ps1:110 char:32\n")
            f.write("+     if ($LASTEXITCODE -ne 0) { throw '安装失败，请把上方错误信息反馈给分发人。' }\n")
            f.write("+                                ~~~~~~~~~~~~~~~~~~~~~~~~~~~~\n")
            f.write("    + CategoryInfo          : OperationStopped: (安装失败，请把上方错误信息反馈给分发人。:String) [], RuntimeException\n")
            f.write("    + FullyQualifiedErrorId : 安装失败，请把上方错误信息反馈给分发人。\n")
        with _r9_patch({"log_file_path": lambda: _logf}):
            got = sa._log_tail_errors()
        lines = got.split("\n")
        check(len(lines) == 3 and all(l.endswith(s) for l, s in zip(lines, (s1, s2, s3))),
              "n.1b 只留这一次运行里的三句实话（前缀 %r）：上一次运行的「无错误关键字 / 且无异常」、PowerShell 的位置行与源码回显、"
              "折行的后半截、setup.ps1 的通用话都不进正文（实际：%r）" % (prefix, lines))


_with_sandbox_temp(_n1b)


# n.1c 那三句要进得了正文，前提是每一句都不被子进程的控制台折行（安装器拉起的 PowerShell 控制台只有 80 列，
# 折出去的后半句进不了正文）。带「WARNING: 」前缀（9 列，中文是「警告: 」6 列）后每句都不得超过 80 列。
def _n1c():
    _ip = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "build", "install.ps1")
    with open(_ip, encoding="utf-8-sig") as f:
        src = f.read()
    m = _re.search(r"if \(\$isSharing\) \{(.*?)\n        \}", src, _re.S)
    check(m is not None, "n.1c build\\install.ps1 里找得到共享冲突分支（if ($isSharing) {）")
    warns = _re.findall(r"Write-Warning '([^']+)'", m.group(1)) if m else []
    w = [sum(2 if ord(c) > 0x2E7F else 1 for c in s) + 9 for s in warns]
    check(len(warns) == 3 and all(x <= 80 for x in w),
          "n.1c 共享冲突的三句提示带前缀后都在 80 列内（实际：%r 列）" % w)
    # throw 的两段字面量：前半句以「（要写入的文件：」结尾，后半句只有一个「）」（中间拼的是 $destXlam）。
    # 之前的正则要求第二段以「（」开头，从来没匹配上；又没有「找得到」的断言，这条检查一直空转（2026-12-08 oracle 复核发现 2）
    tail = _re.search(r"throw \('([^']*)' \+ \$destXlam \+ '([^']*)'\)", m.group(1)) if m else None
    check(tail is not None, "n.1c 找得到共享冲突分支里结束脚本用的那句 throw（找不到时下面这条检查就是空转）")
    if tail:
        check(not any(k in (tail.group(1) + tail.group(2)) for k in ("占用", "失败", "错误", "异常")),
              "n.1c 结束脚本用的那句 throw 不带「占用 / 失败」字样（带了会把三句提示挤出正文；实际：%r）" % (tail.group(1) + "…" + tail.group(2)))


_n1c()


# n.2 没有日志 / 日志里没有错误行 → 空串（正文不加「安装日志末尾的错误信息」）
def _n2(d):
    _logf = os.path.join(d, "AttachLinkSetup.log")
    with _r9_patch({"log_file_path": lambda: _logf}):
        check(sa._log_tail_errors() == "", "n.2 没有安装日志 → 空串")
        with open(_logf, "w", encoding="utf-8") as f:
            f.write("===== 标题 =====\n一切正常\n[结果] 完成\n")
        check(sa._log_tail_errors() == "", "n.2 日志里只有正常行 → 空串（不拿无关行凑数）")


_with_sandbox_temp(_n2)


# n.2b 接线：standard_install 以退出码 1 失败时，正文里真的并进了**这一次子进程输出**里的错误行（2026-12-08 修复轮独立复核：
# 之前只测了 _log_tail_errors 本身，没人断言 standard_install 用上了它的返回值）。行要从这次输出的内存副本里挑，
# 不能去读日志文件——界面线程隔一会儿才把队列里的行落盘，子进程刚失败时文件里可能只有标题，提示时有时无
# （2026-12-08 oracle 复核发现 1）。顺带钉住 build\install.ps1 那句「文件被占用：…」——它不带「错误 / 失败」字样，
# 靠「占用」这个标记才挑得出来，漏了它正文就只剩一句通用话
def _emit_runner(chunks, code):
    """假 Runner：像真子进程一样把 chunks 依次写进队列（stdout 与 stderr 合在一起的那一路），再返回 code"""
    class EmitRunner:
        def __init__(self, outq): self.q = outq
        def run(self, args, cwd):
            for c in chunks:
                self.q.put(c)
            return code
    return EmitRunner


def _run_with(runner_cls, action):
    q = Q(); real = sa.Runner; sa.Runner = runner_cls
    try: return sa.safe(action, q), q
    finally: sa.Runner = real


def _n2b(d):
    _logf = os.path.join(d, "AttachLinkSetup.log")
    s1 = "文件被占用：请关闭 Excel 和 WPS（表格、文字、演示）后重试。"
    s2 = "关掉所有窗口仍提示占用：是后台的 WPS / Excel 进程占着文件。"
    s3 = "此时安装会失败：请在任务管理器结束 wps.exe、et.exe、EXCEL.EXE。"
    # 给 lines：直接从内存副本里挑，不读文件；空行与 PowerShell 装饰行不进，行尾的换行去掉
    got = sa._log_tail_errors(lines=["[silent] 开始安装\n", "WARNING: " + s1 + "\r\n",
                                     "At D:\\x\\build\\install.ps1:545 char:13\n", "   \n",
                                     "WARNING: " + s2 + "\n", "+             Write-Warning '……'\n"])
    check(got == "WARNING: " + s1 + "\nWARNING: " + s2,
          "n.2b _log_tail_errors 给 lines 时从内存副本里挑：空行、位置行、源码回显不进（实际：%r）" % got)
    check(sa._log_tail_errors(lines=[]) == "" and sa._log_tail_errors(lines=["一切正常\n"]) == "",
          "n.2b 给 lines 而里面没有错误行 → 空串")
    # 界面线程还没把队列里的行落盘：日志文件里只有这一次的标题
    with open(_logf, "w", encoding="utf-8") as f:
        f.write("===== AttachLinkSetup /install-all @ 2026-12-08 20:00:00 =====\n")
    reads = []
    with _r9_patch({"log_file_path": lambda: reads.append(1) or _logf}):
        out = [s1 + "\n", "At D:\\x\\build\\install.ps1:545 char:13\n", "+ CategoryInfo          : NotSpecified\n"]
        r, q = _run_with(_emit_runner(out, 1), sa.standard_install)
        check(r.kind == sa.FAIL and r.code == 1 and ("安装日志末尾的错误信息：\n" + s1) in r.body and "+" not in r.body,
              "n.2b standard_install 退出码 1 → 正文并进这次输出里的错误行，日志文件里还没落盘也照样有（实际：%r）" % r.body)
        check(s1 in "".join(map(str, q.lines)), "n.2b 留副本不影响原队列：界面照样收得到子进程的输出")
        # 三句实话各带 PowerShell 的位置行 / 源码回显：正文只留三句；结束脚本的那句 throw 不带标记词、不进正文
        out3 = ["WARNING: " + s1 + "\n", "At D:\\x\\build\\install.ps1:545 char:13\n",
                "+             Write-Warning '文件被占用……'\n",
                "WARNING: " + s2 + "\n", "所在位置 行:546 字符: 13\n",
                "WARNING: " + s3 + "\n", "+             ~~~~~~~~\n",
                "安装没有完成：加载项文件正被别的程序使用，复制不进去。（要写入的文件：C:\\u\\AttachLink.xlam）\n"]
        r, q = _run_with(_emit_runner(out3, 1), sa.standard_install)
        got = r.body.split("安装日志末尾的错误信息：\n")[-1].split("\n")
        check(len(got) == 3 and all(l.endswith(s) for l, s in zip(got, (s1, s2, s3))),
              "n.2b 三句提示进得了正文，位置行与源码回显不进（实际：%r）" % got)
        # 这次输出里没有错误行 → 正文只有通用的一句；也不去日志文件里拿别的内容凑数
        with open(_logf, "w", encoding="utf-8") as f:
            f.write("===== 标题 =====\n错误：日志文件里的旧内容\n")
        r, q = _run_with(_emit_runner(["[silent] 开始安装\n", ">> 一切正常\n"], 1), sa.standard_install)
        check(r.kind == sa.FAIL and r.code == 1 and r.body.startswith("加载项未能安装。")
              and "安装日志末尾的错误信息" not in r.body and "旧内容" not in r.body,
              "n.2b 这次输出里没有错误行 → 正文只有通用的一句，不拿日志文件里的内容凑数（实际：%r）" % r.body)
        check(not reads, "n.2b 全程没有读日志文件（读了 %d 次）" % len(reads))


_with_sandbox_temp(_n2b)

# n.3 卸载收尾：主日志与轮转旧日志都删；被占用时只跳过那一份，不抛异常、不改卸载结论
_spec_n3 = importlib.util.spec_from_file_location("setup_actions_n3", os.path.join(os.path.dirname(os.path.abspath(__file__)), "setup_actions.py"))
_sa_n3 = importlib.util.module_from_spec(_spec_n3); _spec_n3.loader.exec_module(_sa_n3)


def _n3(d):
    main_log = os.path.join(d, "AttachLinkWatchdog.log")
    prev_log = os.path.join(d, "AttachLinkWatchdog.prev.log")
    _wf(main_log, b"main"); _wf(prev_log, b"prev")
    _sa_n3._uninstall_cleanup_tmp()
    check(not os.path.exists(main_log) and not os.path.exists(prev_log),
          "n.3 卸载收尾：看门狗日志与轮转旧日志（AttachLinkWatchdog.prev.log）都删掉")
    _wf(main_log, b"main"); _wf(prev_log, b"prev")
    fh = open(prev_log, "rb")
    try:
        _sa_n3._uninstall_cleanup_tmp()   # prev.log 被占用（Python 默认共享模式不含 FILE_SHARE_DELETE）
        check(not os.path.exists(main_log), "n.3 旧日志被占用时，主日志照样删掉")
        check(os.path.exists(prev_log), "n.3 旧日志被占用时，这一份跳过（不报错、不影响卸载结论）")
    finally:
        fh.close()
    _sa_n3._uninstall_cleanup_tmp()
    check(not os.path.exists(prev_log), "n.3 占用解除后再次收尾 → 旧日志删掉")


_with_sandbox_temp(_n3)

# n.4 退出码 12 的正文：说清「加载项装在另一个账户下」，出口是「用当前账户重新运行」
# 2026-12-09 修正：这个用例排在 (m) 节之后，那时安装前检查的三个入口已被换回真函数——直接跑 install_all 会真的去读
# 本机安装状态并执行安装前清理（当天实测：把开发机上 2.0 版留下的 Re-Filing 目录和快捷方式删掉了）。它只测退出码 12
# 的正文，三个入口用全局打桩（与文件开头一致）。
fake, _hc = with_install_and_hc([0, 12], HC_OK_LINES, 0)
with _r9_patch({"preinstall_check": lambda outq, probe=None: {"found": {}, "notes": [], "recorder": ("none", "")},
                "preinstall_cleanup": lambda outq, info: [],
                "postinstall_verify": lambda outq, info, machine_deployed=True: {"lines": [], "core": 0, "soft": 0, "machine_pending": False}}):
    r, q = run_patched(sa.install_all, fake)
check("用户级加载项已装在发起安装的账户下" in r.body and "请用自己当前的账户直接双击重新运行安装器" in r.body,
      "n.4 退出码 12 → 正文写明「加载项装在了另一个账户下」，出口是「用自己当前的账户重新运行」")
check("重新打开 Excel 即可" not in r.body, "n.4 退出码 12 → 不再说「重新打开 Excel 即可」（那是没装上的情况）")

# 2026-12-08 S6 守卫：整套跑完后核对真实安装器日志没有被这套测试碰过（大小与 mtime 均不变）
_log_after = _log_state()
check(_log_after == _LOG_GUARD_BEFORE, "守卫：真实安装器日志（%TEMP%\\AttachLinkSetup.log）跑整套前后未被改动")
print(f"real log untouched: {_REAL_LOG_FILE_PATH()}")
# 2026-12-09 守卫：整套跑完后核对没有任何用例试图动开发机上真实的 Re-Filing 目录与开始菜单快捷方式
check(not _rf_guard_hits, "守卫：整套测试没有试图动开发机上真实的 Re-Filing 目录与快捷方式（%d 次）" % len(_rf_guard_hits))

print("RESULT:", "PASS" if ok else "FAIL")
# 退出码与结果一致（2026-12-09 复核 P3）：只看退出码的自动化 / 回归驱动不能把 RESULT: FAIL 当成通过
raise SystemExit(0 if ok else 1)
