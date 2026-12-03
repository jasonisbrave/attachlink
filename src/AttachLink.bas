Attribute VB_Name = "AttachLink"
'=====================================================================
' AttachLink —— 审计底稿附件链接加载项（Excel 加载项 / .xlam）
'---------------------------------------------------------------------
' 功能：
'   1. 插入附件链接：前置检查附件文件夹（无则自动创建；已有则提示核对）
'      -> 多选文件 -> 自动归档复制到底稿同级「附件」文件夹
'      -> 以相对路径在选中单元格插入超链接（底稿文件夹整体搬移不断链）
'      -> 对话框自动定位到上次选取附件的源目录（会话级记忆）
'   1b. 插入文件夹引用：选定文件夹整体复制入附件夹 + 相对链接（点击即
'      在资源管理器打开）；夹内全部文件自动纳入内容基线（可检测篡改）
'   1c. 重命名链接显示名：只改超链接显示文本（应对收到的文件命名不规
'      范），不改动文件本身与链接地址
'   2. 附件清单/体检：按底稿 sheet 分组编号（sheet名-01），
'      检查每个附件是否存在（断链红字）+ SHA-256 内容校验
'      （校验依据 = 附件夹内 _history\auditlog.jsonl 归档操作记录（v1.9.1 起，与 Re-Filing 共写，
'        取代旧版的内容基线 csv 文件）；内容被替换/篡改/同步同名覆盖时红字「■ 内容变更」持续警示）
'   3. 断链修复：指定附件文件夹当前位置，按文件名自动重连
'   4. 清除链接：清除选区内的附件链接并恢复单元格字体格式
'   5. 保存保护：保存时自动把被 Excel 改写为绝对路径的附件链接
'      归一化回相对路径
'   6. 归档（Re-Filing，v1.8.0）：归档附件由合作者的 Re-Filing 承担，安装器把它一并
'      安装到 %LOCALAPPDATA%\Programs\AttachLink\Re-Filing\；右键「归档（Re-Filing）」
'      把它拉起来并指向当前底稿所在目录。原「归档迁移（批量）」不再进菜单，Core 保留
'      供自动化（见第 6 节）
'   7. 右键菜单（单元格右键）：插入附件链接（可多选）/ 插入文件夹引用 /
'      插入底稿引用 / 归档（Re-Filing）+ 「附件管理」子菜单（附件清单 / 体检、
'      附件断链修复、附件版本更新、重命名链接显示名、附件删除）
'   8. 源文件台账（v1.8.0）：每建立一个链接，把「单元格 → 原始源文件」
'      并进附件夹内 _history\RFsource_ledger.json（读 → 合并 → 写，与 Re-Filing 共用一份），
'      供 Re-Filing 归档时做溯源 / 变更检测 / 同步；见模块内「源文件台账」一节
' 设计约定：
'   - 与鼎信诺 COM 加载项共存（走「Excel 加载项」通道，不注册 COM）
'   - 底稿文件保持无宏（宏全部在本加载项内，不污染底稿）
'   - 使用普通超链接而非 HYPERLINK 公式（避免鼎信诺归档公式值化失效）
'   - WPS 兼容（1.3.0）：宿主对象一律晚绑定（As Object）+ 枚举用字面值——
'     WPS VBA 缺 Office 共享类型（FileDialog/CommandBar* 等）与 mso*/xl* 常量，
'     早绑定会触发「用户定义类型未定义」的模块编译错误；清单表归属标记在
'     CustomProperties 之外增加 sheet 级名称回退
' 构建与安装：见 build\build.ps1 与 build\install.ps1
'=====================================================================
Option Explicit

'============================ 配置区 =================================
' 可配置键：ATTACH_FOLDER_NAME / SHOW_EXTENSION / AUTO_EXTEND_CELLS /
'           NOTICE_ONCE_PER_FOLDER / HOTKEY_INSERT / HOTKEY_INDEX / INDEX_SHEET_NAME

' 附件文件夹名（位于底稿同级目录，可改名）
Public Const ATTACH_FOLDER_NAME As String = "附件"
' True = 链接显示文本含扩展名；False = 不含扩展名
Public Const SHOW_EXTENSION As Boolean = False
' True = 选中单元格不足时自动向下扩展（跳过非空格与合并格）
Public Const AUTO_EXTEND_CELLS As Boolean = True
' True = 「附件文件夹已存在」提示对每个「插入入口 × 文件夹」每次会话仅弹一次
' （三个入口相互独立）；False = 每次插入都提示
Public Const NOTICE_ONCE_PER_FOLDER As Boolean = True
' 快捷键：插入附件链接 / 附件清单（改为 "" 可禁用）
Public Const HOTKEY_INSERT As String = "^+a"    ' Ctrl+Shift+A
Public Const HOTKEY_INDEX As String = "^+k"     ' Ctrl+Shift+K
' 附件清单工作表名
Public Const INDEX_SHEET_NAME As String = "附件清单"

' 版本号（单一事实源：安装器/看门狗日志/支持排障都以此为准；语义化递增）
' 1.9.2：预研·归档中介契约 v1（不发版；shake-hand\v3\归档中介契约_v1.md，对接 Re-Filing v0.4.1）——
'       ① auditlog 升级为 17 字段（旧 15 字段 + attachment_id + job_id）：新记录按 attachment_id 分组，
'         旧 15 字段行按 legacy:<规范化arch> 兼容读取（不改写、不批量补 ID）；同 ID 同 ver 异 new 整组冲突、
'         禁止自动写；新写路径必须带 ID 且经共同锁，legacy 组在首次新写时以新 UUID 接续；
'       ② 新附件身份用 Windows CoCreateGuid 生成随机 UUID（不用 Scriptlet.TypeLib）；台账 item/cell 保存
'         attachment_id 投影；
'       ③ 文件插入成功即写「登记引用」（初始源哈希 + 预期 arch + 空 job_id），只有持久化成功才报告已登记，
'         锁失败/不可读时清单与汇总不得显示已登记；目录引用本版不写空哈希合同事件；
'       ④ 归档（Re-Filing）：先调 --version 校验 0.4.1/schema 1，只为当前真实目录生成不可变
'         RFjob_<uuid>.json（schema 1）并以 --job 传入；导出目录无历史但台账已有登记引用时报
'         HISTORY_HANDOFF_REQUIRED；目录参数人工模式保留（不视为对接成功）
' 1.9.1：预研·归档操作记录 auditlog.jsonl（不发版；按联合作者 2026-12-02 定稿的共通字段规格
'       shake-hand\v2\归档操作记录_共通字段规格.md，与 Re-Filing v0.3.0 共写一份留痕）——
'       ① 旧版的内容基线 csv 文件废弃，不再读写；内容校验的依据改为 <附件夹>\_history\auditlog.jsonl
'         （UTF-8 无 BOM、CRLF、一行一条 JSON、15 字段，只追加不覆盖），体检按 arch（小写文件名）分组、
'         取该组最后一条还原快照；坏行跳过、CRLF/LF 都认、tool 带不带版本号都能显示；
'       ② 版本接力改为哈希驱动（与 action 无关）：首次出现 v1、哈希不变沿用、哈希变了 +1，created 永不变；
'         AttachLink 写 归集（体检/断链修复新登记）、受控替换（源文件更新同步 / 附件版本更新）、
'         只登记更替（副本已是源文件当前内容）三类事件，SyncOne 不再无条件 +1；
'       ③ 写入经 _history\RFsync.lock 互斥（独占创建，超 60 秒视为陈旧锁），体检/修复的登记先缓冲、
'         取消即丢弃；会话级 syncMarks 删除，清单「更替记录」直接读流水的 note；
'       ④ 清理插入即复制时代的死代码（ArchiveFileEx / SaveAsAnomalyCopy / FolderCopiesMatch /
'         NextFolderCopyName / EnsureAttachDirPrompted / BaselineMismatch）
' 1.9.0：预研·引用登记与归档一次切换（不发版；维护者 2026-12-01 定：插入不再复制入附件夹，只统一登记中介
'       JSON；归档时 Re-Filing 按登记统一复制入附件夹并把链接改写为相对链接，方便传递）。第一批（插入侧 + 删除侧）：
'       ① 三个插入入口去复制化：链接直指原文件/原文件夹（绝对地址，保存时 Excel 自行相对化）；不再复制副本、
'       不再读内容基线（基线改由归档侧在复制后生成）；附件夹前置检查从三个入口移除；
'       ② 台账登记保留 v2 字节样式，arch 预填「预期副本名（源文件名）」，归档时由 Re-Filing 按去重结果校正；
'       ③ 附件删除改为只移除链接 + 撤台账登记，绝不删除任何文件（原文件是用户自己的源文件）；
'       后续批次：引用体检/清单重构、断链修复适配、保存归一化移除、WPS 宿主阻断、格式分层、契约 v3（arch 校正）
' 1.8.1：预研基础·源文件更新同步（不发版；联合作者 YehOlt 的 Issue #3）——体检时按源文件台账比对【登记路径上的
'       源文件】与附件副本：源文件已被新版覆盖 →「■ 源文件已更新」（橙色）；副本已被同步但基线未登记（Re-Filing）→
'       「待登记更替」；右键体检后确认即一键走受控替换流程（链接地址不变、基线版本 +1、更替时间留痕、不另存副本），
'       无对话框核心 AttachLink_SyncSourceUpdatesCore 供自动化；登记路径失效的跳过并在汇总里说明
' 1.8.0：预研基础·Re-Filing 整合（不发版）——分工（维护者 2026-11-30 定）：AttachLink 负责插入附件与附件管理，
'       归档附件由 Re-Filing 承担。第一步「源文件台账」：每建立一个链接（插入附件链接 / 插入文件夹引用 / 插入底稿引用）
'       把「单元格 → 原始源文件」并进 <附件夹>\_history\RFsource_ledger.json（docs[].cells[].at = 底稿!工作表!单元格 →
'       items[] 的 key / path / hash / size / mtime / arch；读 → 合并 → 写，其他内容原样保留；文件样式与 Re-Filing 的
'       json.dump(indent=2) 逐字节一致，台账写不进去只提示、不影响已插入的链接）。同时修了归档迁移不改写文件夹引用链接。
'       台账规格见 shake-hand\Re-Filing_源文件记录日志_对接规格(1).md；后续切片待定
' 1.7.0：预研基础第 5 步（不发版）——常驻看门狗换成预编译的 .NET 程序 AttachLink.Watchdog.exe（判定规则、装载流程、
'       日志措辞与 PowerShell 版逐项等价；计划任务的直接动作仍是启动器，由它拉起 .NET 看门狗；部署时可带
'       -LegacyPowerShell 退回 PowerShell 版）。本版 VBA 功能无变化，仅版本号
' 1.6.4：预研基础第 4 步（不发版）——改加载项的初始化方式：去掉 Workbook_Open（应用事件的绑定挪进
'       AttachLink_Initialize），去掉「打开工作簿」的事件处理；外部装载完全靠看门狗显式初始化，交互式
'       启动靠 Auto_Open。归一化失败的「打开时再提醒」改为在该工作簿里右键时提醒。
'       本版其余 VBA 功能无变化
' 1.6.3：预研基础第 3 步（不发版）——换掉 VBS 启动器：计划任务直接以无窗口启动器 AttachLink.WatchdogLauncher.exe
'       为动作（看门狗异常退出后由启动器拉起，连续 3 次没能稳定运行才放弃；任务跟踪启动器，状态 Running）。
'       本版 VBA 功能无变化，仅版本号
' 1.6.2：预研基础第 2 步（不发版）——看门狗只附着用户看得见的会话：Application.Visible 为假的隐藏 Excel（各类
'       工具/脚本的后台实例、鼎信诺归档时另起的 Excel）不再被装载，等它变可见再处理。本版 VBA 功能无变化，仅版本号
' 1.6.1：预研基础第 1 步（不发版）——看门狗加固：附着失败按窗口退避（2、4、8、16 秒，封顶 30 秒）、
'       宏名限定到工作簿、装载成功须「初始化成功、菜单在位、版本可读」三项齐备。本版 VBA 功能无变化，仅版本号
' 1.6.0：稳定运行优先版（不扩功能面）——① SHA-256 改 advapi32 CAPI 原生实现优先（条件编译声明：
'       Excel 64 位走 PtrSafe+LongPtr，WPS 走 #Else 分支；分块流式读取；首次使用做标准向量自检，失败则
'       本会话回退），修复 WPS 下使用变慢（纯 VBA 实测 0.21 MB/s：插入 5MB 约 23 秒、体检 50MB 约
'       4 分钟；CAPI 约 300 MB/s），certutil / 纯 VBA 仅作回退；② 底稿引用入口先做附件文件夹前置检查
'       （选目标底稿之前），「文件夹已存在」提示改为每个插入入口对同一文件夹每次会话各提示一次；
'       ③ 右键菜单重排：归档迁移提级到一级，「归档」子菜单更名「附件管理」，重命名链接显示名移入其中。
'       看门狗（watchdog.ps1）同版改为只装载不登记 + 在位判定加固（菜单 Tag 与 Workbooks 三态联合确认，
'       死菜单按未装载处理）。安装器修复一键更新后日志快照写错目录
' 1.5.1：安装器修复——GitHub 直连取更新清单被「最终地址白名单」拦下（GitHub 把 Release 资产 302 到
'       release-assets.githubusercontent.com）；现对本仓库的 Release 资产地址与内置加速镜像放行该跳转。
'       本版 VBA 功能无变化，仅版本号
' 1.5.0：附件身份与可信重连（插入即登记 SHA-256；同名同内容复用、异内容自动另存「名(n).ext」；
'       断链修复按内容哈希分层重连，候选不唯一不猜）/ 基线安全读写（先写临时文件回读校验、备份后替换，
'       损坏或未来格式不覆盖）/ 体检增强（同次体检同一文件只算一次哈希、状态栏进度、Esc 取消）/
'       保存归一化失败可见（状态栏提醒 + 体检红字「正常（■ 绝对路径）」）。安装器另含健康检查与
'       检查更新 / 一键更新（见 README）。看门狗脚本本版未改动
' 1.4.4：修复「卸载后重新安装」失败（提示「加载项注册后未处于启用状态」）——Excel 的加载项列表
'       按文件名识别条目，机器级看门狗登记过 Program Files 副本的机器上，卸载留下的悬空登记会让
'       重新安装绑定到它；现安装前自动清理并核对绑定的是库目录副本，卸载时一并清理 Add-in Manager
'       登记。仅安装脚本变更，本版 VBA 功能无变化，仅版本号
' 1.4.3：与 WPS 共存修复——看门狗只附着 EXCEL.EXE（WPS 表格复用 XLMAIN/EXCEL7 类名，
'       旧版会把 xlam 注入 WPS，致其卡在「正在打开文档」或反复弹「同名文件已打开」）；
'       安装器宿主识别（Excel.Application 被 WPS 接管时改走 CLSID）；看门狗日志改心跳、
'       xlam 缺失时暂停附着。本版 VBA 功能无变化，仅版本号
' 1.4.2：一键卸载整合（用户级 + 机器级看门狗）+ OPEN/OPENn 残留清理与序列重排 + 复核修复批
' 1.4.1：删除附件入口双层根因修复（AttachLink_DeleteAttachmentCore）
' 1.4.0：附件删除（删链接+删文件+基线清理）/ 底稿引用（跨底稿交叉索引）/
'       IsAttachmentLink 识别 ..\ 形态 / 批量操作逐文件故障隔离
'       （导出交付包曾实现后于 2026-11-23 按用户决策下线（代码归档移出，回退任务 T1）；
'        配置外置 INI 未实施，配置仍为源码常量）
' 1.3.1：右键菜单再浓缩（4 顶项：归档子菜单收编体检/断链修复，归档前后步骤统一入口）
' 1.3.0：WPS 表格支持（全量晚绑定改造，需宿主启用 VBA 环境）+ 重命名多选批量 + 安装器墓碑进程误报修复
' 1.2.1：风险处置（Issue #1）——看门狗父进程白名单（配置化默认开放）+ 装载版本日志
' 1.2.0：文件夹引用（复制入附件夹+夹内基线）/ 重命名链接显示名 / 插入对话框记忆上次源目录 / 右键菜单二级化
' ■ 发布流程约定：版本发布（GitHub Release + git push）必须先经用户确认
Public Const ATTACHLINK_VERSION As String = "1.9.2"
'=====================================================================

Private Const MENU_TAG As String = "AttachLinkCtx"
' 归档操作记录（v1.9.1，与 Re-Filing 共写的唯一留痕契约；规格见 shake-hand\v2\归档操作记录_共通字段规格.md）：
' 位置 <附件夹>\_history\auditlog.jsonl，UTF-8 无 BOM，一行一条 JSON（15 字段），只追加、永不覆盖。
' 旧版的内容基线 csv 文件自本版起废弃，不再读写。
Private Const AUDITLOG_FILE As String = "auditlog.jsonl"
' 写入互斥锁（v1.9.4）：Win32 持句柄互斥（CreateFileW share=0 独占 RFsync.lock，句柄持有期间他人
' 打不开；无活句柄的陈旧文件直接打开复用，不按时间强抢；进程崩溃由 OS 释放句柄）
Private Const AUDITLOCK_FILE As String = "RFsync.lock"
Private Const AUDITLOCK_STALE_SEC As Long = 60          ' 仅诊断提示用，不再作为打破依据
' AttachLink 写入 note 字段的固定来源说明（规格：受控替换写「（源文件更新，经同步）」含括号）
Private Const NOTE_REGISTER_INDEX As String = "（AttachLink 体检新登记）"
Private Const NOTE_REGISTER_REPAIR As String = "（AttachLink 断链修复登记）"
Private Const NOTE_REGISTER_INSERT As String = "（AttachLink 插入登记）"
Private Const NOTE_SYNC_REPLACED As String = "（源文件更新，经同步）"
Private Const NOTE_SYNC_ALREADY As String = "（副本已是源文件当前内容，已登记更替）"
' 收养桥事件 note（v1.9.4）：legacy 组被新 attachment_id 收养且哈希有变化时，先补的同 hash 归集行
Private Const NOTE_ADOPT_BRIDGE As String = "（旧记录接续收养：legacy 组以新 attachment_id 继承）"
Private Const NOTE_VERSION_UPDATE As String = "（附件版本更新）"
' Re-Filing 对接：源文件台账——位置、结构、合并规则以 shake-hand\v1\Re-Filing_源文件记录日志_对接规格(1).md 为准
Private Const LEDGER_DIR As String = "_history"
Private Const LEDGER_FILE As String = "RFsource_ledger.json"
' 台账最近一次写入失败的原因（LedgerLoad / LedgerSave 写入，调用方带进提示；"" = 最近一次成功）
Private lastLedgerError As String
' v1.8.1（Issue #3）源文件更新同步的候选种类（快照与「更替记录」改为直接读归档操作记录，见「归档操作记录」一节）
Private Const SYNC_SRC_CHANGED As Long = 1     ' 副本完好、源文件内容已变 → 用源文件替换副本
Private Const SYNC_ALREADY As Long = 2         ' 副本已是源文件当前内容、流水未登记 → 只登记更替
' 通用 JSON 解析 / 输出的会话状态（单线程使用；每次 JsonParse 复位，JsonDump 复位 jOut）
Private jText As String
Private jPos As Long
Private jLen As Long
Private jErr As String
Private jDepth As Long
Private jOut As Collection
' 文件签名（大小、修改时间）一次取齐：kernel32 GetFileAttributesExW，返回 UTC FILETIME（与 Python
' os.stat 的 st_mtime 同源），不经本地时区换算。结构里只有 DWORD，32 / 64 位布局相同；声明按
' #If Win64 双分支（与上面 CAPI 块同样的写法：Excel 64 位走 PtrSafe + LongPtr，WPS 走 #Else）
Private Type FILE_ATTRIBUTE_DATA
    dwFileAttributes As Long
    ftCreationTimeLow As Long
    ftCreationTimeHigh As Long
    ftLastAccessTimeLow As Long
    ftLastAccessTimeHigh As Long
    ftLastWriteTimeLow As Long
    ftLastWriteTimeHigh As Long
    nFileSizeHigh As Long
    nFileSizeLow As Long
End Type
#If Win64 Then
Private Declare PtrSafe Function GetFileAttributesExW Lib "kernel32.dll" (ByVal lpFileName As LongPtr, ByVal fInfoLevelId As Long, ByRef lpFileInformation As FILE_ATTRIBUTE_DATA) As Long
#Else
Private Declare Function GetFileAttributesExW Lib "kernel32.dll" (ByVal lpFileName As Long, ByVal fInfoLevelId As Long, ByRef lpFileInformation As FILE_ATTRIBUTE_DATA) As Long
#End If
' 归档操作记录写锁的等待（v1.9.1）：锁被占用时每次重试前 Sleep 100 毫秒；同样按 #If Win64 双分支
#If Win64 Then
Private Declare PtrSafe Sub Sleep Lib "kernel32.dll" (ByVal dwMilliseconds As Long)
#Else
Private Declare Sub Sleep Lib "kernel32.dll" (ByVal dwMilliseconds As Long)
#End If
' 共同锁 owner token 里的进程号（v1.9.3，与 Re-Filing rf_sync_lock_acquire 的 token 同格式）
#If Win64 Then
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32.dll" () As Long
#Else
Private Declare Function GetCurrentProcessId Lib "kernel32.dll" () As Long
#End If
' 共同锁（v1.9.4，M5 oracle 定稿）：Win32 持句柄互斥——CreateFileW(share=0) 独占打开
' _history\RFsync.lock，句柄持有到提交结束，OS 保证互斥（进程崩溃/强杀由 OS 回收句柄，他人即可接任）；
' 释放时在句柄仍独占的情况下 SetFileInformationByHandle(FileDispositionInfo) 标记删除、再 CloseHandle，
' 绝不 CloseHandle 后再 DeleteFile（那可能删到他人新建的锁）。句柄/指针参数按 #If Win64 双分支
#If Win64 Then
Private Declare PtrSafe Function CreateFileW Lib "kernel32.dll" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare PtrSafe Function CloseHandle Lib "kernel32.dll" (ByVal hObject As LongPtr) As Long
Private Declare PtrSafe Function WriteFile Lib "kernel32.dll" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToWrite As Long, ByRef lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare PtrSafe Function ReadFile Lib "kernel32.dll" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToRead As Long, ByRef lpNumberOfBytesRead As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare PtrSafe Function SetFilePointer Lib "kernel32.dll" (ByVal hFile As LongPtr, ByVal lDistanceToMove As Long, ByVal lpDistanceToMoveHigh As LongPtr, ByVal dwMoveMethod As Long) As Long
Private Declare PtrSafe Function SetEndOfFile Lib "kernel32.dll" (ByVal hFile As LongPtr) As Long
Private Declare PtrSafe Function FlushFileBuffers Lib "kernel32.dll" (ByVal hFile As LongPtr) As Long
Private Declare PtrSafe Function GetLastError Lib "kernel32.dll" () As Long
Private Declare PtrSafe Function SetFileInformationByHandle Lib "kernel32.dll" (ByVal hFile As LongPtr, ByVal FileInformationClass As Long, ByRef lpFileInformation As Byte, ByVal dwBufferSize As Long) As Long
#Else
Private Declare Function CreateFileW Lib "kernel32.dll" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function CloseHandle Lib "kernel32.dll" (ByVal hObject As Long) As Long
Private Declare Function WriteFile Lib "kernel32.dll" (ByVal hFile As Long, ByVal lpBuffer As Long, ByVal nNumberOfBytesToWrite As Long, ByRef lpNumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function ReadFile Lib "kernel32.dll" (ByVal hFile As Long, ByVal lpBuffer As Long, ByVal nNumberOfBytesToRead As Long, ByRef lpNumberOfBytesRead As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function SetFilePointer Lib "kernel32.dll" (ByVal hFile As Long, ByVal lDistanceToMove As Long, ByVal lpDistanceToMoveHigh As Long, ByVal dwMoveMethod As Long) As Long
Private Declare Function SetEndOfFile Lib "kernel32.dll" (ByVal hFile As Long) As Long
Private Declare Function FlushFileBuffers Lib "kernel32.dll" (ByVal hFile As Long) As Long
Private Declare Function GetLastError Lib "kernel32.dll" () As Long
Private Declare Function SetFileInformationByHandle Lib "kernel32.dll" (ByVal hFile As Long, ByVal FileInformationClass As Long, ByRef lpFileInformation As Byte, ByVal dwBufferSize As Long) As Long
#End If
' 新附件身份（v1.9.2，契约 v1 §2）：随机 UUID 一律用 Windows CoCreateGuid（ole32，系统原生），
' 不用 Scriptlet.TypeLib。结构与声明按 #If Win64 双分支（同上面 FILE_ATTRIBUTE_DATA 的写法）
Private Type AL_GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type
#If Win64 Then
Private Declare PtrSafe Function CoCreateGuid Lib "ole32.dll" (ByRef pguid As AL_GUID) As Long
#Else
Private Declare Function CoCreateGuid Lib "ole32.dll" (ByRef pguid As AL_GUID) As Long
#End If

' ■ VBA 位置规则：模块级 Declare 必须放在【第一条过程之前】（本声明区）。
' 曾放在模块中段导致全量编译失败——SaveAs(xlam) 触发全项目编译时报
' 0x800A03EC 或产物宏不可用，而按需编译的 Run 却正常，极具迷惑性
' （见 WORKLOG #15）。新增任何 Declare/模块级变量一律放这里。
' SHA-256 经 WinCrypt CAPI（advapi32）：系统原生组件，无 COM/.NET 依赖
' （.NET COM 路线已实测排除：SHA256Managed 在 .NET 4.x 无 ComputeHash_2、
'  SHA256CryptoServiceProvider 未注册）。
'（CAPI Declare 块已于 1.3.0 移除：WPS VBA 缺 LongPtr/PtrSafe 生态，哈希改经 certutil，见 Sha256File 注释）
' CAPI Declare 块于 v1.6.0 以条件编译形态恢复（R4）：#If Win64 / #Else 双分支，
' Excel 64 位（PtrSafe+LongPtr）与 WPS（VBA6 风格 #Else 分支）均编译运行通过
' （1.3.0 当年失败根因是无条件使用 LongPtr，WPS 报「用户定义类型未定义」）
#If Win64 Then
Private Declare PtrSafe Function CryptAcquireContext Lib "advapi32.dll" Alias "CryptAcquireContextW" (ByRef phProv As LongPtr, ByVal pszContainer As LongPtr, ByVal pszProvider As LongPtr, ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function CryptCreateHash Lib "advapi32.dll" (ByVal hProv As LongPtr, ByVal Algid As Long, ByVal hKey As LongPtr, ByVal dwFlags As Long, ByRef phHash As LongPtr) As Long
Private Declare PtrSafe Function CryptHashData Lib "advapi32.dll" (ByVal hHash As LongPtr, ByVal pbData As LongPtr, ByVal dwDataLen As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function CryptGetHashParam Lib "advapi32.dll" (ByVal hHash As LongPtr, ByVal dwParam As Long, ByRef pbData As Byte, ByRef pdwDataLen As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function CryptDestroyHash Lib "advapi32.dll" (ByVal hHash As LongPtr) As Long
Private Declare PtrSafe Function CryptReleaseContext Lib "advapi32.dll" (ByVal hProv As LongPtr, ByVal dwFlags As Long) As Long
#Else
Private Declare Function CryptAcquireContext Lib "advapi32.dll" Alias "CryptAcquireContextW" (ByRef phProv As Long, ByVal pszContainer As Long, ByVal pszProvider As Long, ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptCreateHash Lib "advapi32.dll" (ByVal hProv As Long, ByVal Algid As Long, ByVal hKey As Long, ByVal dwFlags As Long, ByRef phHash As Long) As Long
Private Declare Function CryptHashData Lib "advapi32.dll" (ByVal hHash As Long, ByVal pbData As Long, ByVal dwDataLen As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptGetHashParam Lib "advapi32.dll" (ByVal hHash As Long, ByVal dwParam As Long, ByRef pbData As Byte, ByRef pdwDataLen As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptDestroyHash Lib "advapi32.dll" (ByVal hHash As Long) As Long
Private Declare Function CryptReleaseContext Lib "advapi32.dll" (ByVal hProv As Long, ByVal dwFlags As Long) As Long
#End If
' CAPI 会话句柄（模块级保存，避免在多个函数签名里重复条件类型；0 = 未占用）
#If Win64 Then
Private capiHProv As LongPtr
Private capiHHash As LongPtr
#Else
Private capiHProv As Long
Private capiHHash As Long
#End If
' CAPI 可用性会话状态：0 未自检 / 1 可用 / -1 不可用（自检失败后本会话不再重试）
Private capiState As Long
' 已提示过「附件文件夹已存在」的（入口 × 文件夹）记录（会话级去重，避免重复
' 打扰：键 = 入口标识 & "|" & 小写附件夹路径；NOTICE_ONCE_PER_FOLDER=False 时
' 记录不参与判断，每次必提示）
Private notifiedAttachDirs As Object
' 上次选取附件/文件夹的源目录（会话级记忆：插入对话框优先定位到这里，不再每次落在附件夹）
Private lastSourceDir As String
' 归档操作记录 / 文件替换最近一次读写失败的原因（AuditLoadEx / AuditFlush / ReplaceFileSafely 写入，调用方带进提示）
Private lastBaselineError As String
' 共同锁持有状态（v1.9.3，owner token + 可重入）：Dictionary，键 = 小写锁文件全路径，
' 值 = Array(owner token, 重入深度)。本进程（Excel 宏宿主单线程）持锁期间再次 Acquire 同一把锁
' 只加深度、不等待不重建；Release 减深度，归零且锁文件内容仍等于本 token 时才删除——
' 非 owner（内容不符）绝不删除他人锁文件
Private lockHeld As Object
' 归档操作记录的操作者（by 字段）会话缓存：首次写入时读一次 Re-Filing 的归档人姓名
Private auditOpCache As String
Private auditOpLoaded As Boolean
' 单次 Core 运行内的哈希缓存（按完整路径小写去重；各 Core 入口开始时重置，T14 去重基础）
Private hashCache As Object
' Sha256File 真实计算次数（缓存命中不计；诊断用，经 AttachLink_GetHashCount 读取）
Private hashComputeCount As Long
' 进度助手真实刷新次数（诊断用，经 AttachLink_GetProgressCount 读取）
Private progressCount As Long
' 保存归一化失败记录（T8）：键=工作簿 FullName（无路径时 Name），值="N|明细"
Private normFail As Object
' 测试钩子（仅测试脚本使用；生产路径恒为 0）：>0 时接下来 N 次「改指链接地址」
' 不真正赋值、按失败处理（每次消耗 1，经 AttachLink_TestRepointFail 设置）。
' 本机 Excel 实测：受保护工作表上 Hyperlink.Address 赋值并不抛错（与
' Hyperlinks.Add 不同），失败可见性链路只能经此钩子在测试中端到端演练。
' 安全性说明（N-03）：仅测试使用；同进程任何宏本来就能直接调用各 Core，
' 本钩子不构成额外攻击面。
Private testRepointFail As Long
' 重入防护（O-06）：任一 Core 运行期间再次进入任何 Core → 直接返回
' 「失败：已有操作正在进行」；所有出口（含取消/失败）经公开包装复位。
' Excel 宏宿主单线程执行，布尔标志无需原子操作。
Private coreBusy As Boolean
' 测试钩子（仅测试使用；同进程宏可直接调用各 Core，本钩子不构成额外攻击面）：
' InsertCore 进入后若发现为 True，先直调一次 InsertCrossRefCore（必被重入防护
' 拦截）并把结果记入 testReentrySeen，随即清标志。生产路径恒为 False。
Private testReentryProbe As Boolean
Private testReentrySeen As String
' 测试钩子（仅测试使用；同进程宏可直接调用各 Core，本钩子不构成额外攻击面）：
' >0 时 CheckFolderBaseline 第 N 次进入时按用户取消处理（Err.Raise 18，
' 经 O-06 的递归透传链路回到 BuildIndexCore 的取消分支）。生产路径恒为 0。
Private testCancelInFolder As Long
' 测试钩子（仅测试使用）：>0 时 InsertCoreInner 开头抛未处理错误，验证
' O-06/V2 包装器出错兜底（忙碌标志复位 + 「失败：<过程名> - <原因>」）。生产恒 0。
Private testThrowAtInsert As Long
' 测试钩子（仅测试脚本使用；保留供编译探针清单调用，v1.9.1 起已无消费者——它原属插入即复制的 ArchiveFileEx）
' >0 时原本表示复制完成后向源文件追加字节。生产路径恒为 0。
Private testGrowAfterCopy As Long

'============================ 注册与注销 ==============================
Public Sub Auto_Open()
    ' 交互式启动的初始化入口：用户双击打开 Excel、或在加载项列表里勾选本加载项时执行。
    ' 外部装载（看门狗经 Workbooks.Open 打开本加载项）不会运行本过程——用代码打开工作簿不触发
    ' Auto_Open；v1.6.4 起 ThisWorkbook 也不再带 Workbook_Open 兜底，那种装载完全靠看门狗显式
    ' 调用 AttachLink_Initialize
    AttachLink_Initialize
End Sub

' 初始化入口（幂等，可重复调用）：挂应用事件、注册右键菜单与快捷键。
' v1.6.4：挂应用事件（ThisWorkbook.AttachLink_BindEvents）挪到这里——原先在 Workbook_Open 里，
' 该入口已去掉（见 ThisWorkbook 模块头注释）
Public Sub AttachLink_Initialize()
    ' 事件对象声明在 ThisWorkbook 模块里；标准模块调用文档模块里的过程必须带对象名（不带会报「子过程或函数未定义」）
    ThisWorkbook.AttachLink_BindEvents
    RegisterMenu True
    If Len(HOTKEY_INSERT) > 0 Then Application.OnKey HOTKEY_INSERT, "AttachLink_Insert"
    If Len(HOTKEY_INDEX) > 0 Then Application.OnKey HOTKEY_INDEX, "AttachLink_BuildIndex"
End Sub

' 右键菜单自愈：菜单被其他加载项（如鼎信诺）重置/清除时，下次右键前自动补回
Public Sub AttachLink_EnsureMenu()
    On Error Resume Next
    Dim cb As Object, c As Object, found As Boolean
    Set cb = Application.CommandBars("Cell")
    If cb Is Nothing Then Exit Sub
    For Each c In cb.Controls
        If c.Tag = MENU_TAG Then found = True: Exit For
    Next c
    If Not found Then RegisterMenu True
End Sub

Public Sub Auto_Close()
    RegisterMenu False
    If Len(HOTKEY_INSERT) > 0 Then Application.OnKey HOTKEY_INSERT
    If Len(HOTKEY_INDEX) > 0 Then Application.OnKey HOTKEY_INDEX
End Sub

Private Sub RegisterMenu(ByVal adding As Boolean)
    Dim cb As Object, ctl As Object, btn As Object
    On Error Resume Next
    Set cb = Application.CommandBars("Cell")
    If cb Is Nothing Then Exit Sub
    For Each ctl In cb.Controls
        If ctl.Tag = MENU_TAG Then ctl.Delete
    Next ctl
    If adding Then
        Set btn = cb.Controls.Add(1, , , 1, True)
        btn.Caption = "插入附件链接（可多选）"
        btn.OnAction = "AttachLink_Insert"
        btn.Tag = MENU_TAG
        btn.BeginGroup = True

        Set btn = cb.Controls.Add(1, , , 2, True)
        btn.Caption = "插入文件夹引用"
        btn.OnAction = "AttachLink_InsertFolder"
        btn.Tag = MENU_TAG

        Set btn = cb.Controls.Add(1, , , 3, True)
        btn.Caption = "插入底稿引用"
        btn.OnAction = "AttachLink_InsertCrossRef"
        btn.Tag = MENU_TAG

        ' v1.8.0：归档交给 Re-Filing（安装器一并安装）；原「归档迁移（批量）」不再进菜单，Core 保留供自动化
        Set btn = cb.Controls.Add(1, , , 4, True)
        btn.Caption = "归档（Re-Filing）"
        btn.OnAction = "AttachLink_ArchiveWithReFiling"
        btn.Tag = MENU_TAG

        ' 二级菜单：附件管理（清单/体检 / 断链修复 / 版本更新 / 重命名 / 删除——
        ' v1.6.0 R6 重排：重命名链接显示名移入子菜单）
        Dim pop As Object, subBtn As Object
        Set pop = cb.Controls.Add(10, , , 5, True)
        pop.Caption = "附件管理"
        pop.Tag = MENU_TAG
        Set subBtn = pop.Controls.Add(1, , , 1, True)
        subBtn.Caption = "附件清单 / 体检"
        subBtn.OnAction = "AttachLink_BuildIndex"
        subBtn.Tag = MENU_TAG
        Set subBtn = pop.Controls.Add(1, , , 2, True)
        subBtn.Caption = "附件断链修复"
        subBtn.OnAction = "AttachLink_Repair"
        subBtn.Tag = MENU_TAG
        Set subBtn = pop.Controls.Add(1, , , 3, True)
        subBtn.Caption = "附件版本更新"
        subBtn.OnAction = "AttachLink_UpdateVersion"
        subBtn.Tag = MENU_TAG
        Set subBtn = pop.Controls.Add(1, , , 4, True)
        subBtn.Caption = "重命名链接显示名"
        subBtn.OnAction = "AttachLink_RenameLink"
        subBtn.Tag = MENU_TAG
        Set subBtn = pop.Controls.Add(1, , , 5, True)
        subBtn.Caption = "附件删除（仅移除链接）"
        subBtn.OnAction = "AttachLink_DeleteAttachment"
        subBtn.Tag = MENU_TAG
        ' 导出交付包已下线（2026-11-23 用户决策：功能鸡肋，回退任务清单 T1 待改进）
    End If
End Sub

'============================ 1. 插入附件链接 =========================
Public Sub AttachLink_Insert()
    On Error GoTo Fail
    Dim wb As Object
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    If Len(wb.Path) = 0 Then
        MsgBox "当前底稿尚未保存，无法登记源文件记录。" & vbCrLf & _
               "请先保存底稿（Ctrl+S）后再插入附件链接。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    If TypeName(Selection) <> "Range" Then
        MsgBox "请先选中要放置附件链接的单元格。", vbInformation, "AttachLink"
        Exit Sub
    End If
    If Selection.Cells.CountLarge > 10000 Then
        MsgBox "选区单元格过多，请选中具体的单元格区域后再插入。", vbInformation, "AttachLink"
        Exit Sub
    End If
    If InStr(1, wb.Path, "://", vbTextCompare) > 0 Then
        MsgBox "底稿保存在网页路径（SharePoint/OneDrive 网页版），相对路径附件链接不可用。" & vbCrLf & _
               "请先把底稿另存到本地磁盘或局域网共享盘（\\服务器\共享文件夹）后再插入。", vbExclamation, "AttachLink"
        Exit Sub
    End If

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' 引用模型（2.0）：插入不再建附件夹、不复制；附件夹由归档侧（Re-Filing）在归档时建立

    Dim fd As Object
    Set fd = Application.FileDialog(3)
    With fd
        .Title = "选择要插入的附件（Ctrl / Shift 可多选；链接直指原文件，不复制）"
        .AllowMultiSelect = True
        .Filters.Clear
        .Filters.Add "所有文件", "*.*"
        ' 优先定位到上次选取附件的源目录（会话级记忆），避免每次翻找
        If Len(lastSourceDir) > 0 Then
            .InitialFileName = lastSourceDir & "\"
        Else
            .InitialFileName = wb.Path & "\"
        End If
        If .Show <> -1 Then Exit Sub
    End With
    lastSourceDir = fso.GetParentFolderName(fd.SelectedItems(1))

    ' 拼接源路径列表（Windows 文件名不含 |，可作分隔符），交给 Core 执行
    Dim srcPaths As String, i As Long
    For i = 1 To fd.SelectedItems.Count
        If i > 1 Then srcPaths = srcPaths & "|"
        srcPaths = srcPaths & fd.SelectedItems(i)
    Next i

    Dim summary As String
    summary = AttachLink_InsertCore(srcPaths, Selection)
    If Left$(summary, 3) = "失败：" Then
        MsgBox summary, vbCritical, "AttachLink"
    Else
        MsgBox summary, IIf(InStr(summary, "失败 ") > 0, vbExclamation, vbInformation), "AttachLink"
    End If
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    MsgBox "插入附件链接时出错：" & Err.Description, vbCritical, "AttachLink"
End Sub

' 插入核心（无对话框，供自动化直调；UI 包装负责前置提示与文件选择）。
' srcPaths = 以 | 连接的绝对路径列表；targetRange = 起始选区（一格一链，
' 不足自动向下扩展）。引用模型（2.0）：链接直指原文件（绝对地址，保存时 Excel
' 自行相对化），不复制文件；源文件登记进台账（arch 预填预期副本名，归档时校正）。
' 返回汇总文本；「失败：」前缀=未执行。
' O-06/V2 重入防护包装：忙碌时直接失败返回；出错兜底——任何出口（含 Inner
' 抛未处理错误）都复位忙碌标志，错误如实转「失败：<过程名> - <原因>」
Public Function AttachLink_InsertCore(ByVal srcPaths As String, ByVal targetRange As Object) As String
    If coreBusy Then
        AttachLink_InsertCore = "失败：已有操作正在进行。"
        Exit Function
    End If
    coreBusy = True
    Err.Clear
    On Error Resume Next
    AttachLink_InsertCore = InsertCoreInner(srcPaths, targetRange)
    If Err.Number <> 0 Then
        AttachLink_InsertCore = "失败：AttachLink_InsertCore - " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
    coreBusy = False
End Function

Private Function InsertCoreInner(ByVal srcPaths As String, ByVal targetRange As Object) As String
    ' V2 测试钩子：注入未处理错误（在挂 On Error 之前 Raise，错误才能穿出 Inner、
    ' 验证包装器兜底复位忙碌标志）。生产恒 0。
    If testThrowAtInsert > 0 Then
        testThrowAtInsert = 0
        Err.Raise vbObjectError + 590, , "测试注入的未处理错误"
    End If
    On Error GoTo Fail
    Dim wb As Object
    Set wb = ActiveWorkbook
    If wb Is Nothing Then
        InsertCoreInner = "失败：没有活动工作簿。"
        Exit Function
    End If
    If Len(wb.Path) = 0 Then
        InsertCoreInner = "失败：活动工作簿尚未保存。"
        Exit Function
    End If
    If targetRange Is Nothing Then
        InsertCoreInner = "失败：未提供目标单元格。"
        Exit Function
    End If
    ' N-05：目标单元格必须属于当前底稿（防自动化直调时把链接插到别的工作簿）
    Dim ownerName As String
    On Error Resume Next
    ownerName = targetRange.Worksheet.Parent.FullName
    On Error GoTo Fail
    If Len(ownerName) = 0 Or StrComp(ownerName, wb.FullName, vbTextCompare) <> 0 Then
        InsertCoreInner = "失败：目标单元格不属于当前底稿。"
        Exit Function
    End If
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim attachDir As String
    attachDir = wb.Path & "\" & ATTACH_FOLDER_NAME
    ' 引用模型（2.0）：不复制、不建附件夹、不读内容基线——附件夹与基线都改由归档侧
    ' （Re-Filing）在归档时建立/生成；台账落在 <附件夹>\_history\，目录由 LedgerSave 自建
    ResetHashCache
    ' O-06 重入演练（仅测试钩子，生产恒 False）：Core 运行期间再调另一 Core，
    ' 必须被上面的重入防护拦截；结果附进汇总供测试断言
    Dim reentryNote As String
    If testReentryProbe Then
        testReentryProbe = False
        testReentrySeen = AttachLink_InsertCrossRefCore("", "Sheet1", Nothing)
        ' V3：Core 运行期间版本更新必须同样被忙碌互斥拦截（UpdateVersionCore 已纳入
        ' coreBusy 协议）——借本探测端到端验证，结果附进汇总供测试断言
        testReentrySeen = testReentrySeen & vbCrLf & "[版本更新探测] " & AttachLink_UpdateVersionCore("", "")
        reentryNote = vbCrLf & "[重入探测] " & testReentrySeen
    End If
    Dim pendingSrc As Collection
    Set pendingSrc = New Collection

    Dim cellList As Collection
    Set cellList = FlattenSelection(targetRange)

    Dim items() As String, n As Long
    items = Split(srcPaths, "|")
    n = UBound(items) + 1

    ' V7：文件名含 # 时 Excel 会把链接地址截断成「附件\hash」加子地址，链接必断且修不了——
    ' 复制之前整批拒绝并列出清单（附件夹内不产生任何复制）
    Dim hashCnt As Long, hashList As String, i As Long
    For i = 0 To UBound(items)
        If Len(items(i)) > 0 Then
            If InStr(fso.GetFileName(items(i)), "#") > 0 Then
                hashCnt = hashCnt + 1
                If hashCnt <= 10 Then hashList = hashList & "、" & fso.GetFileName(items(i))
            End If
        End If
    Next i
    If hashCnt > 0 Then
        InsertCoreInner = "失败：以下文件名含有 #，Excel 超链接无法正确保存，请重命名后再插入：" & Mid$(hashList, 2)
        Exit Function
    End If

    Dim inserted As Long, skipped As Long, failed As Long
    Dim idx As Long
    Dim linkAddr As String, targetCell As Object, failList As String

    For i = 0 To UBound(items)
        If Len(items(i)) > 0 Then
            ' 进度提示（T14 进度助手；WPS 不支持状态栏时静默跳过）
            Progress "正在登记附件 " & (i + 1) & "/" & n & "：" & fso.GetFileName(items(i))
            ' T4：逐文件故障隔离——单个文件处理失败不中断整批
            On Error Resume Next
            Err.Clear
            linkAddr = fso.GetAbsolutePathName(items(i))
            If Err.Number <> 0 Then
                failed = failed + 1
                failList = failList & "  " & fso.GetFileName(items(i)) & "：" & Err.Description & vbCrLf
                Err.Clear
                On Error GoTo Fail
            Else
                On Error GoTo Fail
                Do While idx >= cellList.Count
                    If Not AUTO_EXTEND_CELLS Then Exit Do
                    If Not ExtendCellList(cellList) Then Exit Do
                Loop
                If idx >= cellList.Count Then
                    skipped = skipped + 1
                Else
                    Set targetCell = cellList(idx + 1)
                    ' V8a：受保护工作表上 Hyperlinks.Add 抛错——逐条故障隔离：
                    ' 该条计失败并写明原因（引用模型无副本，未保护处重试即可），
                    ' 整批与其余文件照常继续，不再穿出 Fail
                    On Error Resume Next
                    Err.Clear
                    InsertLink targetCell, linkAddr, DisplayName(fso.GetFileName(items(i)), fso)
                    Dim insErr As Long
                    insErr = Err.Number
                    If insErr <> 0 Then
                        Err.Clear
                        On Error GoTo Fail
                        failed = failed + 1
                        failList = failList & "  " & fso.GetFileName(items(i)) & _
                            "：目标单元格所在工作表受保护，链接未能插入；未复制任何文件，" & _
                            "可在未保护的单元格重试插入" & vbCrLf
                    Else
                        On Error GoTo Fail
                        idx = idx + 1
                        inserted = inserted + 1
                        ' Re-Filing 对接：记下「单元格 → 原始源文件 / 预期副本名 / 显示文字」，
                        ' 循环后整批登记台账。引用模型（2.0）：arch 预填源文件名（预期副本名），
                        ' 归档时 Re-Filing 按去重结果校正。第 5 元素 = attachment_id（登记引用
                        ' 持久化成功后由 AuditRegisterInserts 回写，供台账投影）
                        pendingSrc.Add Array(targetCell, items(i), fso.GetFileName(items(i)), _
                                                 DisplayName(fso.GetFileName(items(i)), fso), "")
                    End If
                End If
            End If
        End If
    Next i
    On Error Resume Next
    Application.StatusBar = False
    On Error GoTo Fail

    ' 归档中介契约 v1（v1.9.2）+ 共同锁短事务（v1.9.3，M6）：文件插入成功即写「登记引用」并登记台账——
    ' 两段写共用同一次外层持锁（内部 AuditFlush / LedgerWriteBatch 经可重入只加深度），锁内严格重读→
    ' 合并→原子替换；源文件哈希在锁外预热（大文件计算不占锁）。持久化失败如实提示、链接不受影响。
    ' 目录引用本版不写合同事件（契约 §3/§9）
    Dim regNote As String, srcNote As String
    regNote = ""
    srcNote = ""
    If pendingSrc.Count > 0 Then
        ' 锁外预热哈希缓存（AuditRegisterInserts / LedgerWriteBatch 内部经 HashFileCached 命中）
        Dim itWarm As Variant
        For Each itWarm In pendingSrc
            If fso.FileExists(CStr(itWarm(1))) Then HashFileCached CStr(itWarm(1))
        Next itWarm
        Dim outerLocked As Boolean
        If Not EnsureFolderDeep(fso, attachDir & "\" & LEDGER_DIR) Then
            outerLocked = False
            lastBaselineError = "无法创建目录 " & attachDir & "\" & LEDGER_DIR
            Err.Clear                                     ' EnsureFolderDeep 的 Resume Next 会留下 Err，须清掉防外层误判
        Else
            outerLocked = AuditLockAcquire(fso, attachDir)
        End If
        Dim regFail As String, srcFail As String, srcOk As Boolean
        If Not outerLocked Then
            regFail = "登记引用未持久化（" & lastBaselineError & "）"
            srcFail = lastBaselineError
            srcOk = False
        Else
            On Error Resume Next
            regFail = AuditRegisterInserts(wb, fso, attachDir, pendingSrc)
            If Err.Number <> 0 Then
                regFail = "登记引用未持久化（" & Err.Description & "）"
                Err.Clear
            End If
            srcFail = ""
            srcOk = LedgerWriteBatch(wb, fso, attachDir, pendingSrc, srcFail)
            If Err.Number <> 0 Then
                srcFail = Err.Description
                Err.Clear
            End If
            On Error GoTo Fail
            AuditLockRelease fso, attachDir
        End If
        If Len(regFail) > 0 Then
            regNote = vbCrLf & "■ " & regFail & "。归档操作记录（_history\" & AUDITLOG_FILE & _
                "）里没有本次登记；可重新插入或在体检时补登记，锁/占用解除前不会显示为已登记。"
        End If
        If Not srcOk Then
            srcNote = vbCrLf & "■ 源文件台账未完整写入（" & srcFail & "）。归档程序 Re-Filing 核对源文件时会缺这部分记录。"
        End If
    End If

    Dim msg As String
    msg = "已插入 " & inserted & " 个附件链接（直指原文件，未复制任何文件）。" & vbCrLf & _
          "源文件已登记进源文件台账；归档时 Re-Filing 将按台账统一复制入同级「" & ATTACH_FOLDER_NAME & _
          "」文件夹，并把链接改写为相对地址。"
    If inserted > 0 And Len(regNote) = 0 Then
        msg = msg & vbCrLf & "登记引用已写入归档操作记录（attachment_id 已生成，供 Re-Filing 归档时接续）。"
    End If
    If skipped > 0 Then msg = msg & vbCrLf & "跳过 " & skipped & " 个文件（已取消或可用单元格不足）。"
    If failed > 0 Then msg = msg & vbCrLf & "失败 " & failed & " 个文件：" & vbCrLf & failList
    msg = msg & srcNote & regNote & reentryNote
    InsertCoreInner = msg
    Exit Function
Fail:
    On Error Resume Next
    Application.StatusBar = False
    InsertCoreInner = "失败：插入附件链接时出错 - " & Err.Description
End Function

'======================== 2. 附件清单 / 体检 ==========================
' 状态列（E）：正常 / 断链（文件不存在）
' 内容基线列（F）：一致 / ■ 内容变更 / 已登记 / 校验不可用 / ■ 记录损坏 / ■ 版本冲突
'   校验依据 = 附件夹内 _history\auditlog.jsonl 归档操作记录（v1.9.1 起，与 Re-Filing 共写；
'   旧版的内容基线 csv 文件不再读写）。哈希不一致（附件被替换、篡改或同步端
'   同名覆盖）持续红字警示且【不写流水】；确为有意替换时走「附件版本更新」或源文件
'   更新同步登记留痕。记录只追加、不覆盖，不存在「删除重建」。
Public Sub AttachLink_BuildIndex()
    On Error GoTo Fail
    Dim wb As Object
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    If Len(wb.Path) = 0 Then
        MsgBox "底稿尚未保存，请先保存后再生成附件清单（需检查附件文件是否存在）。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    ' V10：网页路径底稿无法生成本地附件清单
    If IsWebPathWorkbook(wb) Then
        MsgBox "底稿保存在网页路径（SharePoint/OneDrive 网页版），无法生成本地附件清单。" & vbCrLf & _
               "请先把底稿另存到本地磁盘或局域网共享盘后再体检。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    Dim msg As String
    msg = AttachLink_BuildIndexCore(wb)
    MsgBox msg, vbInformation, "AttachLink 附件清单"
    ' v1.8.1（Issue #3）：体检发现登记路径上的源文件已变化 → 确认后一键同步（受控替换流程）
    Dim plan As String
    On Error Resume Next
    plan = AttachLink_SyncSourceUpdatesCore(wb)                 ' 只比对，不改动
    If Err.Number <> 0 Then
        Err.Clear
        plan = ""
    End If
    On Error GoTo Fail
    If Left$(plan, 3) <> "失败：" And InStr(plan, "登记路径上的文件发生变化 ") > 0 Then
        If MsgBox(plan & vbCrLf & vbCrLf & "是否现在同步？", vbYesNo + vbQuestion, "AttachLink 同步源文件更新") = vbYes Then
            MsgBox AttachLink_SyncSourceUpdatesCore(wb, 1), vbInformation, "AttachLink 同步源文件更新"
        End If
    End If
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    MsgBox "生成附件清单时出错：" & Err.Description, vbCritical, "AttachLink"
End Sub

' 清单核心（独立公开函数：便于自动化测试），返回汇总文本。
' T14：处理进度经状态栏逐链接刷新（可 Esc 取消）；cancelAfter 为测试钩子——
' 处理完第 cancelAfter 个链接后进入与真实取消完全相同的代码路径。
' O-06/V2 重入防护包装：忙碌时直接失败返回；出错兜底——任何出口（含取消/
' 失败/Inner 抛未处理错误）都复位忙碌标志，错误如实转「失败：<过程名> - <原因>」
Public Function AttachLink_BuildIndexCore(ByVal wb As Object, Optional ByVal cancelAfter As Long = 0) As String
    If coreBusy Then
        AttachLink_BuildIndexCore = "失败：已有操作正在进行。"
        Exit Function
    End If
    coreBusy = True
    Err.Clear
    On Error Resume Next
    AttachLink_BuildIndexCore = BuildIndexInner(wb, cancelAfter)
    If Err.Number <> 0 Then
        AttachLink_BuildIndexCore = "失败：AttachLink_BuildIndexCore - " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
    coreBusy = False
End Function

Private Function BuildIndexInner(ByVal wb As Object, Optional ByVal cancelAfter As Long = 0) As String
    On Error GoTo Fail
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If wb Is Nothing Then
        BuildIndexInner = "失败：未提供工作簿。"
        Exit Function
    End If
    If Len(wb.Path) = 0 Then
        BuildIndexInner = "失败：底稿尚未保存，无法生成附件清单。"
        Exit Function
    End If
    ' V10：网页路径底稿（SharePoint/OneDrive「在桌面应用中打开」，wb.Path 以 https://
    ' 开头）下相对链接不可用，体检会把全部链接误判断链并清空旧清单——任何改动之前拒绝
    If IsWebPathWorkbook(wb) Then
        BuildIndexInner = "失败：底稿保存在网页路径（SharePoint/OneDrive 网页版），无法生成本地附件清单。请先把底稿另存到本地磁盘或局域网共享盘后再体检。"
        Exit Function
    End If
    Dim attachDir As String
    ' O-03：附件夹路径规范化（与链接解析路径同一坐标系，前缀/边界判定才可靠）
    attachDir = fso.GetAbsolutePathName(wb.Path & "\" & ATTACH_FOLDER_NAME)

    ' 归档操作记录快照（按 arch 分组取最后一条；SHA-256；单文件失败显示「校验不可用」，不影响清单）
    ' 状态 2（文件无法读取）时只做存在性检查，内容列红字「■ 记录损坏」且绝不写入；坏行在读取时跳过，不算损坏
    ResetHashCache
    Dim baseStatus As Long
    Dim base As Object
    Set base = AuditLoadEx(fso, attachDir, baseStatus)
    Dim evs As Collection
    Set evs = New Collection                       ' 本次体检的新登记（先缓冲：取消即丢弃，结束时一次写入）
    Dim regRows As Collection
    Set regRows = New Collection                   ' 本次显示「已登记」的清单行号——落盘失败时改标「■ 登记未持久化」（契约 §3：持久化失败不得显示已登记）
    Dim regRun As Object
    Set regRun = CreateObject("Scripting.Dictionary")   ' 本次体检登记过的键（同一附件的其余单元格行同样显示「已登记」）
    Dim baseBroken As Boolean, baseErrText As String
    baseBroken = (baseStatus = 2)
    baseErrText = lastBaselineError
    ' 台账条目（写归集事件时取源文件的可移植路径；读不了就写空串，不影响体检）
    Dim ledgerItems As Collection
    Set ledgerItems = AuditLedgerItems(fso, attachDir)
    ' v1.8.1（Issue #3）：按台账比对【登记路径上的源文件】与附件副本——只产出候选清单供本清单标注与汇总，
    ' 不改动任何文件（执行走 AttachLink_SyncSourceUpdatesCore）。基线损坏时无从判断，不做
    Dim syncCands As Collection, syncStale As Long, syncUnavail As Long, syncNote As String
    Dim syncOk As Boolean, syncShown As Long
    Set syncCands = New Collection
    syncOk = False
    syncShown = 0

    ' O-06：改动运行环境前保存进入时的原值，取消/失败出口按原值还原
    Dim prevScreenUpdating As Boolean
    prevScreenUpdating = Application.ScreenUpdating

    ' V2：两个常见受保护触发点在【任何改动之前】给明确文案——清单表已存在且受保护 →
    ' 无法更新；工作簿结构受保护且没有清单表 → 无法新建（错误不再穿出包装器把
    ' coreBusy 永久锁死，审计底稿里受保护的工作表/结构很常见）
    Dim wsExist As Object
    On Error Resume Next
    Set wsExist = wb.Worksheets(INDEX_SHEET_NAME)
    On Error GoTo Fail
    If Not wsExist Is Nothing Then
        If wsExist.ProtectContents Then
            Application.ScreenUpdating = prevScreenUpdating
            BuildIndexInner = "失败：附件清单表受保护，无法更新清单。请先撤销该表的保护后再体检。"
            Exit Function
        End If
    Else
        If wb.ProtectStructure Then
            Application.ScreenUpdating = prevScreenUpdating
            BuildIndexInner = "失败：工作簿结构受保护，无法新建清单表。请先撤销工作簿保护后再体检。"
            Exit Function
        End If
    End If

    ' v1.8.1：比对放在受保护检查之后（只读，不改动任何文件）
    If Not baseBroken Then syncOk = SyncPlan(wb, fso, attachDir, base, syncCands, syncStale, syncUnavail, syncNote)
    Application.ScreenUpdating = False
    Dim wsIdx As Object
    Set wsIdx = GetOrCreateIndexSheet(wb)
    If wsIdx Is Nothing Then
        Application.ScreenUpdating = prevScreenUpdating
        BuildIndexInner = "已存在同名「" & INDEX_SHEET_NAME & "」工作表，但它不是本加载项生成的（缺少归属标记）。" & vbCrLf & _
            "为避免误清空已有数据，本次未覆盖。请先手动改名或删除该表，再重新生成清单。"
        Exit Function
    End If
    wsIdx.Cells.Clear

    ' 标题与表头
    With wsIdx.Range("A1:G1")
        .Merge
        .Cells(1, 1).Value = "附件清单 —— " & wb.Name
        .Cells(1, 1).Font.Bold = True
        .Cells(1, 1).Font.Size = 14
    End With
    wsIdx.Range("A2").Value = "生成时间：" & Format(Now, "yyyy-mm-dd hh:nn")
    If baseBroken Then
        ' 清单顶部醒目说明：归档操作记录不可读，本次未做内容比对与登记
        wsIdx.Range("A2").Value = "生成时间：" & Format(Now, "yyyy-mm-dd hh:nn") & _
            "　■ 归档操作记录不可读（" & baseErrText & "），本次仅检查文件存在性，未做内容比对与登记"
        wsIdx.Range("A2").Font.Color = RGB(192, 0, 0)
        wsIdx.Range("A2").Font.Bold = True
    End If
    wsIdx.Range("A3:G3").Value = Array("编号", "附件名", "相对路径", "所在位置", "状态", "内容基线", "更替记录")

    Dim ws As Object, hl As Object
    Dim r As Long, total As Long, brokenCnt As Long, changedCnt As Long, unavailCnt As Long
    Dim cnt As Long, g As Long, absCnt As Long, conflictCnt As Long
    Dim linkPath As String, ok As Boolean
    Dim h As String, key As String, cellF As String, cellG As String
    Dim cellRef As String, dispText As String, archText As String
    ' 注意：错误处理变量名不得与 VBA 关键字同形（不区分大小写）——eNum 即 Enum，
    ' 会报「语法错误」；故用 errNum/errDesc
    Dim errNum As Long, errDesc As String

    ' T14：允许用户经 Esc / Ctrl+Break 取消（xlErrorHandler → Err 18 → 取消路径）；
    ' 读不到 / 设不上（WPS）则跳过，不影响体检
    Dim prevCancelKey As Long, cancelKeyOk As Boolean
    On Error Resume Next
    Err.Clear
    prevCancelKey = Application.EnableCancelKey
    If Err.Number = 0 Then cancelKeyOk = True
    Application.EnableCancelKey = 2             ' xlErrorHandler
    On Error GoTo Fail

    ' 先数出附件链接总数 N（进度分母与取消提示用）
    Dim totalLinks As Long
    totalLinks = 0
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, INDEX_SHEET_NAME, vbTextCompare) <> 0 Then
            For Each hl In ws.Hyperlinks
                If IsAttachmentLink(hl, fso, wb.Path) Then totalLinks = totalLinks + 1
            Next hl
        End If
    Next ws

    r = 4
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, INDEX_SHEET_NAME, vbTextCompare) <> 0 Then
            cnt = 0
            For Each hl In ws.Hyperlinks
                If IsAttachmentLink(hl, fso, wb.Path) Then cnt = cnt + 1
            Next hl
            If cnt > 0 Then
                ' 分组标题行
                With wsIdx.Range(wsIdx.Cells(r, 1), wsIdx.Cells(r, 7))
                    .Merge
                    .Cells(1, 1).Value = ws.Name & "（" & cnt & " 个附件）"
                    .Cells(1, 1).Font.Bold = True
                    .Interior.Color = RGB(217, 217, 217)
                End With
                r = r + 1
                g = 1
                For Each hl In ws.Hyperlinks
                    If IsAttachmentLink(hl, fso, wb.Path) Then
                        Progress "附件体检 " & (total + 1) & "/" & totalLinks & "：" & hl.TextToDisplay
                        wsIdx.Cells(r, 1).Value = ws.Name & "-" & Format(g, "00")
                        wsIdx.Cells(r, 2).Value = hl.TextToDisplay
                        wsIdx.Cells(r, 3).Value = hl.Address
                        wsIdx.Cells(r, 4).Value = ws.Name & "!" & hl.Range.Address(False, False)
                        linkPath = fso.GetAbsolutePathName(ResolveLinkPath(fso, wb.Path, hl.Address))
                        ok = fso.FileExists(linkPath)
                        cellF = "—"
                        cellG = ""
                        ' 归档操作记录事件用：底稿位置 / 显示文字（规格第三节 cell、display）
                        cellRef = wb.Name & "!" & ws.Name & "!" & hl.Range.Address(False, False)
                        dispText = LinkDisplayText(hl)
                        Dim isFolder As Boolean
                        isFolder = False
                        If Not ok Then isFolder = fso.FolderExists(linkPath)
                        If isFolder Then
                            wsIdx.Cells(r, 5).Value = "文件夹"
                            wsIdx.Cells(r, 5).Font.Color = RGB(0, 102, 204)
                            ' O-03：边界判定（前缀匹配会把「附件2\…」误判为夹内）
                            If Not IsSubPathOf(linkPath, attachDir) Then
                                ' 外部文件夹（如归档前的指回链接）：仅查存在性，不校验记录（键无从落在本附件夹内）
                                cellF = "外部，未校验"
                            ElseIf baseBroken Then
                                cellF = "■ 记录损坏"
                            Else
                                ' 夹内全部文件的内容校验（缺失即登记归集 v1；哈希/遍历失败计入不可用）
                                Dim fCnt As Long, fReg As Long, fBad As Long, fFail As Long
                                fCnt = 0: fReg = 0: fBad = 0: fFail = 0
                                CheckFolderBaseline fso, base, evs, linkPath, attachDir, fReg, fCnt, fBad, fFail, _
                                    cellRef, dispText, AuditSrcOf(ledgerItems, fso.GetFileName(linkPath))
                                If fBad > 0 Then
                                    ' oracle #2：内容变更优先于校验不可用——篡改红字绝不被遮蔽
                                    cellF = "■ 内容变更"
                                    changedCnt = changedCnt + 1
                                    If fFail > 0 Then
                                        cellF = "■ 内容变更（含不可用）"
                                        unavailCnt = unavailCnt + 1
                                    End If
                                ElseIf fFail > 0 Then
                                    cellF = "校验不可用"
                                    unavailCnt = unavailCnt + 1
                                ElseIf fCnt = 0 Then
                                    cellF = "空文件夹"
                                ElseIf fReg > 0 Then
                                    cellF = "已登记 " & fCnt & " 文件"
                                    regRows.Add r
                                Else
                                    cellF = fCnt & " 文件一致"
                                End If
                            End If
                        ElseIf ok Then
                            wsIdx.Cells(r, 5).Value = "正常"
                            wsIdx.Cells(r, 5).Font.Color = RGB(0, 128, 0)
                            ' T8：绝对路径且父目录=本底稿附件夹（保存时未能归一化的残留）→ 红字提示；
                            ' 体检只检测不改写，解除保护后重新保存即可由保存归一化自动修正
                            If InStr(hl.Address, ":") > 0 Or Left$(hl.Address, 2) = "\\" Then
                                If StrComp(fso.GetParentFolderName(linkPath), attachDir, vbTextCompare) = 0 Then
                                    wsIdx.Cells(r, 5).Value = "正常（■ 绝对路径）"
                                    wsIdx.Cells(r, 5).Font.Color = RGB(192, 0, 0)
                                    wsIdx.Cells(r, 5).Font.Bold = True
                                    absCnt = absCnt + 1
                                End If
                            End If
                            ' 内容校验（SHA-256）。键：夹内文件 = 小写文件名（规格第四节；子目录文件 = 小写相对子路径），
                            ' 指向外部附件夹的链接同样按文件名。O-03：边界判定防「附件2\…」误判
                            If IsSubPathOf(linkPath, attachDir) Then
                                key = AuditKeyOf(fso, linkPath, attachDir)
                                archText = AuditArchTextOf(fso, linkPath, attachDir)
                            Else
                                key = LCase$(fso.GetFileName(linkPath))
                                archText = fso.GetFileName(linkPath)
                            End If
                            cellG = ""
                            If baseBroken Then
                                ' 记录不可读：绝不显示「一致」或「已登记」，红字提示人工处置
                                cellF = "■ 记录损坏"
                            Else
                            h = HashFileCached(linkPath)
                            If Len(h) = 0 Then
                                cellF = "校验不可用"
                                unavailCnt = unavailCnt + 1
                            ElseIf Not base.Exists(key) Then
                                AuditQueue base, evs, key, archText, "归集", h, "", NOTE_REGISTER_INDEX, _
                                    cellRef, dispText, AuditSrcOf(ledgerItems, archText)
                                regRun(key) = True
                                cellF = "已登记 v" & SnapVer(base, key)
                                regRows.Add r
                            ElseIf SnapConflict(base, key) Then
                                ' 规格第六节：同一版本出现两个哈希 → 标红人工处理，不自动选、不自动覆盖
                                cellF = "■ 版本冲突"
                                conflictCnt = conflictCnt + 1
                            Else
                                If regRun.Exists(key) Then
                                    ' 同一附件的其余单元格：本次体检刚登记过，同样显示「已登记」（不写第二条）
                                    cellF = "已登记 v" & SnapVer(base, key)
                                    regRows.Add r
                                ElseIf StrComp(SnapHash(base, key), h, vbTextCompare) = 0 Then
                                    cellF = "一致" & SnapVerText(base, key)
                                Else
                                    ' 不写流水：持续警示，直到走「附件版本更新」或源文件更新同步登记
                                    cellF = "■ 内容变更"
                                    changedCnt = changedCnt + 1
                                End If
                                ' 更替记录：版本 >=2 的附件显式备注最近一次替换（审计留痕）；来源直接取流水的 note
                                cellG = SnapHistoryText(base, key)
                            End If
                            End If
                            ' v1.8.1（Issue #3）：登记路径上的源文件已变化 → 内容基线列标注
                            If syncOk Then
                                If SyncCandKind(syncCands, key) = SYNC_SRC_CHANGED Then
                                    cellF = cellF & " ■ 源文件已更新"
                                    syncShown = syncShown + 1
                                ElseIf SyncCandKind(syncCands, key) = SYNC_ALREADY Then
                                    cellF = cellF & "（与源文件当前内容一致，待登记更替）"
                                    syncShown = syncShown + 1
                                End If
                            End If
                        Else
                            wsIdx.Cells(r, 5).Value = "断链"
                            wsIdx.Cells(r, 5).Font.Color = RGB(192, 0, 0)
                            wsIdx.Cells(r, 5).Font.Bold = True
                            brokenCnt = brokenCnt + 1
                        End If
                        wsIdx.Cells(r, 6).Value = cellF
                        If InStr(cellF, "■ 源文件已更新") > 0 Then
                            ' v1.8.1：副本完好、源文件已变——橙色提示（不是篡改红字），确认后同步
                            wsIdx.Cells(r, 6).Font.Color = RGB(192, 102, 0)
                            wsIdx.Cells(r, 6).Font.Bold = True
                        ElseIf Left$(cellF, 6) = "■ 内容变更" Or Left$(cellF, 6) = "■ 记录损坏" Or Left$(cellF, 6) = "■ 版本冲突" Then
                            wsIdx.Cells(r, 6).Font.Color = RGB(192, 0, 0)
                            wsIdx.Cells(r, 6).Font.Bold = True
                        ElseIf Left$(cellF, 2) = "一致" Or Left$(cellF, 3) = "已登记" Then
                            wsIdx.Cells(r, 6).Font.Color = RGB(0, 128, 0)
                        End If
                        If Len(cellG) > 0 Then
                            wsIdx.Cells(r, 7).Value = cellG
                            wsIdx.Cells(r, 7).Font.Color = RGB(0, 102, 204)
                        End If
                        total = total + 1
                        g = g + 1
                        r = r + 1
                        ' T14 测试钩子：处理完第 cancelAfter 个链接后进入与真实取消相同的代码路径
                        If cancelAfter > 0 Then
                            If total >= cancelAfter Then GoTo Cancelled
                        End If
                    End If
                Next hl
            End If
        End If
    Next ws

    ' 新登记一次写入归档操作记录（只追加；取消路径不到这里；不可读时不写）。失败时汇总警告，
    ' 且本次显示「已登记」的行全部改标「■ 登记未持久化」（契约 §3：持久化失败不得显示已登记）
    Dim persistFail As Boolean, persistErr As String
    If evs.Count > 0 And Not baseBroken Then
        If Not AuditFlush(fso, attachDir, evs, base) Then
            persistFail = True
            persistErr = lastBaselineError
            Dim rr As Variant
            For Each rr In regRows
                On Error Resume Next
                wsIdx.Cells(CLng(rr), 6).Value = "■ 登记未持久化"
                wsIdx.Cells(CLng(rr), 6).Font.Color = RGB(192, 0, 0)
                wsIdx.Cells(CLng(rr), 6).Font.Bold = True
                On Error GoTo Fail
            Next rr
        End If
    End If

    ' 汇总行
    If total = 0 Then
        wsIdx.Cells(r + 1, 1).Value = "未发现任何附件链接。"
    Else
        wsIdx.Cells(r + 1, 1).Value = "合计 " & total & " 个附件：正常 " & (total - brokenCnt) & _
            "，断链 " & brokenCnt & IIf(brokenCnt > 0, "（可用右键菜单「附件断链修复」处理）", "") & _
            IIf(changedCnt > 0, "，内容变更 " & changedCnt, "") & IIf(conflictCnt > 0, "，版本冲突 " & conflictCnt, "") & _
            IIf(syncShown > 0, "，源文件已更新 " & syncShown, "")
        wsIdx.Cells(r + 1, 1).Font.Bold = True
    End If

    ' 版式
    With wsIdx
        .Columns("A").ColumnWidth = 18
        .Columns("B").ColumnWidth = 30
        .Columns("C").ColumnWidth = 42
        .Columns("D").ColumnWidth = 26
        .Columns("E").ColumnWidth = 8
        .Columns("F").ColumnWidth = 12
        .Columns("G").ColumnWidth = 24
        .Range("A3:G3").Font.Bold = True
        .Range("A3:G3").Interior.Color = RGB(237, 237, 237)
        If r > 4 Then .Range("A3:G" & (r - 1)).Borders.LineStyle = 1
    End With

    Application.ScreenUpdating = prevScreenUpdating
    On Error Resume Next
    Application.StatusBar = False
    If cancelKeyOk Then Application.EnableCancelKey = prevCancelKey
    On Error GoTo Fail
    wsIdx.Activate

    Dim msg As String
    If total = 0 Then
        msg = "当前底稿中未发现附件链接。"
    Else
        msg = "附件清单已更新：共 " & total & " 个附件，正常 " & (total - brokenCnt) & "，断链 " & brokenCnt
        If changedCnt > 0 Then
            msg = msg & "，内容变更 " & changedCnt & " 个（红字标注——未经「附件版本更新」流程的替换/篡改/同步同名覆盖）。" & vbCrLf & _
                "如确为有意的版本更替，请选中该附件链接单元格，使用右键「附件版本更新」登记（留痕），或按体检提示同步源文件更新；" & _
                "归档操作记录（_history\" & AUDITLOG_FILE & "）只追加、不覆盖，无需也不应删除重建。"
        ElseIf conflictCnt > 0 Then
            msg = msg & "，■ 版本冲突 " & conflictCnt & " 个：归档操作记录里同一版本出现了两个不同的内容标记，" & _
                "请人工核对附件夹内 _history\" & AUDITLOG_FILE & "。"
        ElseIf brokenCnt > 0 Then
            msg = msg & "。可用右键菜单「附件断链修复」重连。"
        ElseIf unavailCnt > 0 Then
            msg = msg & "，内容校验不可用 " & unavailCnt & " 个（SHA-256 计算失败）。"
        ElseIf baseBroken Then
            ' V9：记录不可读时不得再以「内容全部一致」收尾（同一提示框前后矛盾）
            msg = msg & "，■ 归档操作记录不可读，本次未做内容比对、未写入任何登记。"
        Else
            msg = msg & "，内容基线全部一致。"
        End If
        If conflictCnt > 0 And changedCnt > 0 Then
            msg = msg & vbCrLf & "■ 版本冲突 " & conflictCnt & " 个：归档操作记录里同一版本出现了两个不同的内容标记，" & _
                "请人工核对附件夹内 _history\" & AUDITLOG_FILE & "。"
        End If
    End If
    ' v1.8.1（Issue #3）：登记路径上的源文件已变化 → 提示；右键体检的界面包装随后询问是否同步
    If syncShown > 0 Then
        msg = msg & vbCrLf & "■ 登记路径上的文件发生变化 " & syncCands.Count & " 个（" & SyncCandNames(syncCands) & "）：" & _
               "源文件已被新版覆盖，或副本已被同步但未登记更替。下一步会询问是否同步——按受控替换流程处理" & _
               "（链接地址不变、归档操作记录里版本 +1 并记下更替时间，不另存副本）。"
    End If
    If syncStale > 0 Then msg = msg & vbCrLf & "登记路径失效 " & syncStale & " 个（源文件被移动、改名或删除，已跳过）。"
    If Not syncOk Then msg = msg & vbCrLf & "■ " & syncNote
    If absCnt > 0 Then
        msg = msg & "，绝对路径未归一化 " & absCnt & " 个。" & vbCrLf & _
              "这些链接保存时未能归一化为相对路径，工作表受保护或只读时会发生；搬移底稿后会断链，解除保护后重新保存（Ctrl+S）即可自动修正。"
    End If
    If baseBroken Then
        msg = "■ 归档操作记录不可读（" & baseErrText & "）：本次仅检查文件存在性，未做内容比对与登记；" & _
              "请检查附件夹内 _history\" & AUDITLOG_FILE & "（被其他程序占用时请先关闭占用程序；个别坏行不影响读取，无需修复）。" & vbCrLf & msg
    End If
    ' N-01：写入失败按原因区分提示
    If persistFail Then
        msg = msg & vbCrLf & "■ 归档操作记录写入失败：本次新登记未持久化（" & persistErr & "）。" & AuditPersistNote(persistErr)
    End If
    BuildIndexInner = msg
    Exit Function
Cancelled:
    ' T14 取消路径：不写归档操作记录（丢弃本次登记）；清单表清空后 A1 红字说明；还原运行环境
    On Error Resume Next
    Application.StatusBar = False
    If cancelKeyOk Then Application.EnableCancelKey = prevCancelKey
    Application.ScreenUpdating = prevScreenUpdating
    wsIdx.Cells.Clear
    wsIdx.Range("A1").Value = "体检已取消（已处理 " & total & "/" & totalLinks & " 个附件）。归档操作记录未改动。"
    wsIdx.Range("A1").Font.Color = RGB(192, 0, 0)
    wsIdx.Range("A1").Font.Bold = True
    BuildIndexInner = "已取消：已处理 " & total & "/" & totalLinks & " 个附件，归档操作记录未改动。"
    Exit Function
Fail:
    If Err.Number = 18 Then GoTo Cancelled          ' 用户按 Esc / Ctrl+Break
    ' V2：其它错误还原运行环境（按进入时保存的原值）后如实返回「失败：…」，
    ' 不再上抛——未处理错误穿出包装器会把 coreBusy 永久锁死、本会话全部功能不可用
    errNum = Err.Number: errDesc = Err.Description
    On Error Resume Next
    Application.ScreenUpdating = prevScreenUpdating
    Application.StatusBar = False
    If cancelKeyOk Then Application.EnableCancelKey = prevCancelKey
    Err.Clear
    BuildIndexInner = "失败：生成附件清单时出错 - " & errDesc
End Function

'============================ 3. 断链修复 =============================
Public Sub AttachLink_Repair()
    On Error GoTo Fail
    Dim wb As Object
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    If Len(wb.Path) = 0 Then
        MsgBox "底稿尚未保存，请先保存后再执行修复。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    If InStr(1, wb.Path, "://", vbTextCompare) > 0 Then
        MsgBox "底稿保存在网页路径（SharePoint/OneDrive 网页版），无法按本地目录修复断链。" & vbCrLf & _
               "请先把底稿另存到本地磁盘或局域网共享盘后再执行。", vbExclamation, "AttachLink"
        Exit Sub
    End If

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' 统计断链数（oracle #1：文件夹的 FileExists 恒为 False，必须同时排除存在的文件夹，
    ' 否则健康文件夹会被误列入修复并用源目录合并覆盖）
    Dim brokenCnt As Long
    Dim ws As Object, hl As Object, rp As String
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, INDEX_SHEET_NAME, vbTextCompare) <> 0 Then
            For Each hl In ws.Hyperlinks
                If IsAttachmentLink(hl, fso, wb.Path) Then
                    rp = ResolveLinkPath(fso, wb.Path, hl.Address)
                    If Not fso.FileExists(rp) And Not fso.FolderExists(rp) Then brokenCnt = brokenCnt + 1
                End If
            Next hl
        End If
    Next ws
    If brokenCnt = 0 Then
        MsgBox "未发现断链附件，无需修复。", vbInformation, "AttachLink"
        Exit Sub
    End If

    ' 选择附件文件夹当前位置
    Dim fd As Object
    Set fd = Application.FileDialog(4)
    With fd
        .Title = "选择附件文件当前所在的文件夹（共 " & brokenCnt & " 个断链待修复）"
        .InitialFileName = wb.Path & "\"
        If .Show <> -1 Then Exit Sub
    End With
    Dim srcDir As String
    srcDir = fd.SelectedItems(1)
    If Right$(srcDir, 1) = "\" Then srcDir = Left$(srcDir, Len(srcDir) - 1)

    ' N-08：结果含未校验/冲突/重连失败/路径异常时用警示图标，不再一律 vbInformation
    Dim repairMsg As String, repairIcon As Long
    repairMsg = AttachLink_RepairCore(wb, srcDir)
    repairIcon = vbInformation
    If InStr(repairMsg, "未校验") > 0 Or InStr(repairMsg, "冲突") > 0 Or _
       InStr(repairMsg, "重连失败") > 0 Or InStr(repairMsg, "路径异常") > 0 Then repairIcon = vbExclamation
    MsgBox repairMsg, repairIcon, "AttachLink"
    Exit Sub
Fail:
    MsgBox "修复时出错：" & Err.Description, vbCritical, "AttachLink"
End Sub

' 断链修复核心（无对话框，供自动化直调）：遍历底稿断链，按 T3 可信重连规则
' 重连并返回多行汇总。判定顺序（文件链接）：
'   ① 本附件夹已有同名文件：内容与期望基线一致→只改指不复制；不一致→冲突不动；
'   ② 所选目录同名文件：哈希一致→重连；不一致→不按名连，转③；无基线→按名重连并标注未校验；
'   ③ 所选目录（递归）内容一致候选：恰好一个→以原文件名落回重连；多个→候选不唯一不重连；
'   ④ 都没有：有同名异内容文件→「同名但内容不同，未重连」；否则「未找到」。
' 文件夹链接：本附件夹已有同名文件夹→逐文件比对（O-01）；不存在→按名重连，
'   基线有「相对子路径\」前缀条目时先逐个核对内容，全部一致才合并复制。
' O-02：附件夹内链接只用完整相对子路径的基线键，不再回退借根目录同名键；
' O-03：链接统一经 ResolveAttachTarget 规范化+边界校验——自称「附件\」却解析到
'       附件夹外的（如 附件\..\x.pdf）计「链接路径异常」，不复制、不改指、不登记；
'       附件夹之外的归档前指回形态（绝对路径 / ..\ 形态）仍按文件名在夹内根处理。
' O-01：本附件夹已有同名文件夹时逐文件比对（修复源↔本地、本地↔基线），任一
'       同名文件缺失/不一致/哈希不可用即整项不动；全部一致仅改指不复制；
'       本地多出修复源没有的文件不算冲突，但在汇总里如实说明。
' O-04：归档操作记录不可读 = 失败关闭（任何复制/合并/改指之前返回）。
' v1.9.1：期望哈希与新登记都走 _history\auditlog.jsonl（基线键 = 小写相对子路径，与体检同一规则），
'       新登记先缓冲、结束时一次追加（归集，note「（AttachLink 断链修复登记）」）。
' O-06：重入防护包装——忙碌时直接失败返回，包装器保证任何出口都复位标志。
Public Function AttachLink_RepairCore(ByVal wb As Object, ByVal srcDir As String) As String
    If coreBusy Then
        AttachLink_RepairCore = "失败：已有操作正在进行。"
        Exit Function
    End If
    coreBusy = True
    Err.Clear
    On Error Resume Next
    AttachLink_RepairCore = RepairCoreInner(wb, srcDir)
    If Err.Number <> 0 Then
        AttachLink_RepairCore = "失败：AttachLink_RepairCore - " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
    coreBusy = False
End Function

Private Function RepairCoreInner(ByVal wb As Object, ByVal srcDir As String) As String
    On Error GoTo Fail
    If wb Is Nothing Then
        RepairCoreInner = "失败：未提供工作簿。"
        Exit Function
    End If
    If Len(wb.Path) = 0 Then
        RepairCoreInner = "失败：底稿尚未保存。"
        Exit Function
    End If
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(srcDir) Then
        RepairCoreInner = "失败：所选文件夹不存在：" & srcDir
        Exit Function
    End If
    srcDir = fso.GetFolder(srcDir).Path
    ResetHashCache
    Dim attachDir As String
    attachDir = fso.GetAbsolutePathName(wb.Path & "\" & ATTACH_FOLDER_NAME)
    ' O-04：归档操作记录不可读 = 失败关闭——不得绕过附件身份校验按「无记录」乱连
    Dim baseStatus As Long
    Dim base As Object
    Set base = AuditLoadEx(fso, attachDir, baseStatus)
    If baseStatus = 2 Then
        RepairCoreInner = "失败：归档操作记录无法读取（" & lastBaselineError & _
                          "），为避免绕过附件身份校验，本次未执行任何修复。请先关闭占用 _history\" & AUDITLOG_FILE & " 的程序后重试。"
        Exit Function
    End If
    EnsureFolder fso, attachDir
    ' 本次修复的新登记（先缓冲，结束时一次写入归档操作记录）
    Dim evs As Collection
    Set evs = New Collection
    ' 断链链接的底稿位置 / 显示文字（归集事件用）
    Dim cellRef As String, dispText As String

    ' 收集断链（规范化后判存在性：「附件\..\x」这类逃逸形态解析到夹外，按断链进入主循环，
    ' 再由 O-03 闸口归类为「链接路径异常」，绝不复制/改指）
    Dim broken As Collection
    Set broken = New Collection
    Dim ws As Object, hl As Object, rp As String
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, INDEX_SHEET_NAME, vbTextCompare) <> 0 Then
            For Each hl In ws.Hyperlinks
                If IsAttachmentLink(hl, fso, wb.Path) Then
                    rp = fso.GetAbsolutePathName(ResolveLinkPath(fso, wb.Path, hl.Address))
                    If Not fso.FileExists(rp) And Not fso.FolderExists(rp) Then broken.Add hl
                End If
            Next hl
        End If
    Next ws
    If broken.Count = 0 Then
        RepairCoreInner = "未发现断链附件，无需修复。"
        Exit Function
    End If

    ' 所选目录递归文件索引（按内容查找候选；哈希经缓存去重，每文件一次运行只算一次）
    Dim allFiles As Collection
    Set allFiles = New Collection
    CollectFilesRecursive fso, srcDir, allFiles

    Dim cSame As Long, cContent As Long, cLocal As Long, cUnver As Long
    Dim cDiff As Long, cMulti As Long, cMiss As Long, cConflict As Long, cFail As Long
    Dim cFoldOk As Long, cFoldUnver As Long, cFoldBad As Long
    Dim cFoldConflict As Long, cAnomaly As Long
    Dim lSame As String, lContent As String, lLocal As String, lUnver As String
    Dim lDiff As String, lMulti As String, lMiss As String, lConflict As String, lFail As String
    Dim lFoldBad As String, lFoldConflict As String, lAnomaly As String, lFoldOk As String
    Dim lFoldUnver As String

    Dim i As Long, fName As String, linkPath As String, key As String, expected As String
    Dim localPath As String, candPath As String, hC As String, hLocal As String, hF As String
    Dim handled As Boolean, cand As Variant, rel As String
    Dim hits As Collection, hitList As String
    Dim k As Variant, fAny As Boolean, fBad As Boolean
    Dim rg As Long, fc As Long, ff As Long
    Dim relSub As String, relAddr As String, repErr As String
    Dim wantExt As String, scanned As Long, candTotal As Long
    Dim norm As String, isRelClaim As Boolean, extraNote As String
    Dim candFiles As Collection, locFiles As Collection, extraCnt As Long
    Dim sz As Variant, mt As Variant, hV As String, foldKey As String

    For i = 1 To broken.Count
        Set hl = broken(i)
        fName = fso.GetFileName(hl.Address)
        ' O-03：统一规范化 + 附件夹边界判定
        norm = fso.GetAbsolutePathName(ResolveLinkPath(fso, wb.Path, hl.Address))
        isRelClaim = False
        If Not (InStr(hl.Address, ":") > 0 Or Left$(hl.Address, 2) = "\\") Then
            ' V6：附件/a.pdf 正斜杠形态同样算自称「附件\」的相对链接
            If StrComp(Left$(NormSlash(hl.Address), Len(ATTACH_FOLDER_NAME) + 1), ATTACH_FOLDER_NAME & "\", vbTextCompare) = 0 Then isRelClaim = True
        End If
        relSub = "": key = "": expected = ""
        If ResolveAttachTarget(fso, wb.Path, attachDir, hl.Address, relSub) <> "" Then
            ' 链接解析路径在本附件夹内：记录键 = 完整相对子路径（O-02，不再回退借根目录同名键）
            key = LCase$(relSub)
        ElseIf isRelClaim Then
            ' 自称「附件\」却解析到附件夹外（如 附件\..\outside.pdf）：路径异常，不复制/不改指/不登记
            cAnomaly = cAnomaly + 1
            If cAnomaly <= 10 Then lAnomaly = lAnomaly & "、" & hl.Address
        Else
            ' 归档前指回形态（绝对路径 / ..\ 形态指向别处附件夹）：按文件名在本附件夹根处理
            relSub = fName
            key = LCase$(fName)
        End If
        If Len(key) > 0 Then
            If base.Exists(key) Then expected = SnapHash(base, key)
        End If
        ' 归集事件用的底稿位置 / 显示文字（取不到就写空串，不影响修复）
        cellRef = "": dispText = ""
        On Error Resume Next
        cellRef = wb.Name & "!" & hl.Range.Worksheet.Name & "!" & hl.Range.Address(False, False)
        dispText = LinkDisplayText(hl)
        Err.Clear
        On Error GoTo Fail
        If Len(relSub) = 0 Then GoTo NextLink
        localPath = attachDir & "\" & relSub
        relAddr = ATTACH_FOLDER_NAME & "\" & relSub
        ' A4：逐链接故障隔离——单个链接处理抛错只计一项「重连失败」，继续处理其余链接；
        ' 重连成功的登记在循环结束后照常整批落盘
        On Error Resume Next
        Err.Clear

        If fso.FolderExists(srcDir & "\" & fName) Then
            ' ---- 文件夹链接 ----
            candPath = srcDir & "\" & fName
            If fso.FolderExists(localPath) Then
                ' O-01：本附件夹已有同名文件夹——逐文件比对（修复源↔本地、本地↔基线），
                ' 任何不一致/缺失/哈希不可用 → 整项不动，绝不带覆盖合并（旧版 CopyFolder True
                ' 会把本地较新文件覆盖掉、还会让「内容变更」警示消失）
                fBad = False
                Set candFiles = New Collection
                CollectFilesRecursive fso, candPath, candFiles
                Err.Clear
                For Each cand In candFiles
                    rel = Mid$(CStr(cand), Len(candPath) + 2)
                    If Not fso.FileExists(localPath & "\" & rel) Then
                        fBad = True
                        Exit For
                    End If
                    hF = HashFileCached(CStr(cand))
                    hLocal = HashFileCached(localPath & "\" & rel)
                    If Len(hF) = 0 Or Len(hLocal) = 0 Then
                        fBad = True
                        Exit For
                    End If
                    If StrComp(hF, hLocal, vbTextCompare) <> 0 Then
                        fBad = True
                        Exit For
                    End If
                    ' 本地文件对不上记录也算冲突（已登记文件被改动）
                    foldKey = LCase$(relSub & "\" & rel)
                    If base.Exists(foldKey) Then
                        If StrComp(hLocal, SnapHash(base, foldKey), vbTextCompare) <> 0 Then
                            fBad = True
                            Exit For
                        End If
                    End If
                Next cand
                Err.Clear
                If fBad Then
                    cFoldConflict = cFoldConflict + 1
                    If cFoldConflict <= 10 Then lFoldConflict = lFoldConflict & "、" & fName
                Else
                    ' 本地多出的文件不算冲突，但要在汇总里如实说明
                    extraCnt = 0
                    Set locFiles = New Collection
                    CollectFilesRecursive fso, localPath, locFiles
                    Err.Clear
                    For Each cand In locFiles
                        rel = Mid$(CStr(cand), Len(localPath) + 2)
                        If Not fso.FileExists(candPath & "\" & rel) Then extraCnt = extraCnt + 1
                    Next cand
                    Err.Clear
                    extraNote = ""
                    If extraCnt > 0 Then extraNote = "（本地另有 " & extraCnt & " 个修复源没有的文件，未改动）"
                    If TryRepoint(hl, relAddr, repErr) Then
                        cFoldOk = cFoldOk + 1
                        If cFoldOk <= 10 Then lFoldOk = lFoldOk & "、" & fName & extraNote
                    Else
                        cFail = cFail + 1
                        If cFail <= 10 Then lFail = lFail & "、" & fName & "（重连失败：" & repErr & "）"
                    End If
                End If
            Else
                ' 本附件夹尚无同名文件夹：先核对修复源与记录（O-01 前缀用完整相对子路径），
                ' 有记录条目且任一不符 → 不合并；全部一致或无记录 → 合并复制并补登记
                fAny = False: fBad = False
                For Each k In base.Keys
                    If Left$(k, Len(relSub) + 1) = LCase$(relSub) & "\" Then
                        fAny = True
                        rel = Mid$(k, Len(relSub) + 2)
                        If Not fso.FileExists(candPath & "\" & rel) Then
                            fBad = True
                            Exit For
                        End If
                        hF = HashFileCached(candPath & "\" & rel)
                        If Len(hF) = 0 Then
                            fBad = True
                            Exit For
                        End If
                        If StrComp(hF, SnapHash(base, k), vbTextCompare) <> 0 Then
                            fBad = True
                            Exit For
                        End If
                    End If
                Next k
                If fAny And fBad Then
                    cFoldBad = cFoldBad + 1
                    If cFoldBad <= 10 Then lFoldBad = lFoldBad & "、" & fName
                Else
                    EnsureFolderDeep fso, fso.GetParentFolderName(localPath)
                    On Error Resume Next
                    Err.Clear
                    fso.CopyFolder candPath, localPath, True
                    If Err.Number <> 0 Then
                        cFail = cFail + 1
                        If cFail <= 10 Then lFail = lFail & "、" & fName & "（" & Err.Description & "）"
                        Err.Clear
                    Else
                        rg = 0: fc = 0: ff = 0
                        RegisterFolderAudit fso, base, evs, localPath, attachDir, rg, fc, ff, cellRef, dispText
                        If TryRepoint(hl, relAddr, repErr) Then
                            If fAny Then
                                cFoldOk = cFoldOk + 1
                                If cFoldOk <= 10 Then lFoldOk = lFoldOk & "、" & fName
                            Else
                                cFoldUnver = cFoldUnver + 1
                                If cFoldUnver <= 10 Then lFoldUnver = lFoldUnver & "、" & fName
                            End If
                        Else
                            cFail = cFail + 1
                            If cFail <= 10 Then lFail = lFail & "、" & fName & "（文件夹已落回，但链接改指失败：" & repErr & "）"
                        End If
                    End If
                End If
            End If
        Else
            ' ---- 文件链接 ----
            handled = False
            If fso.FileExists(localPath) Then
                ' ① 本附件夹已有同名文件（含子路径原位）
                If Len(expected) > 0 Then
                    hLocal = HashFileCached(localPath)
                    If Len(hLocal) > 0 Then
                        If StrComp(hLocal, expected, vbTextCompare) = 0 Then
                            If TryRepoint(hl, relAddr, repErr) Then
                                cLocal = cLocal + 1
                                If cLocal <= 10 Then lLocal = lLocal & "、" & fName
                            Else
                                cFail = cFail + 1
                                If cFail <= 10 Then lFail = lFail & "、" & fName & "（重连失败：" & repErr & "）"
                            End If
                        Else
                            cConflict = cConflict + 1
                            If cConflict <= 10 Then lConflict = lConflict & "、" & fName
                        End If
                    Else
                        cFail = cFail + 1
                        If cFail <= 10 Then lFail = lFail & "、" & fName & "（哈希不可用）"
                    End If
                Else
                    If TryRepoint(hl, relAddr, repErr) Then
                        AuditEnsure base, evs, LCase$(relSub), relSub, HashFileCached(localPath), NOTE_REGISTER_REPAIR, cellRef, dispText, ""
                        cUnver = cUnver + 1
                        If cUnver <= 10 Then lUnver = lUnver & "、" & fName
                    Else
                        cFail = cFail + 1
                        If cFail <= 10 Then lFail = lFail & "、" & fName & "（重连失败：" & repErr & "）"
                    End If
                End If
                handled = True
            Else
                candPath = srcDir & "\" & fName
                If fso.FileExists(candPath) Then
                    If Len(expected) = 0 Then
                        ' O-02 护栏：子目录断链无基线时，若候选内容与本附件夹根目录同名基线一致，
                        ' 说明唯一能找回的就是根目录文件——不得张冠李戴复制进子目录（旧版借根目录
                        ' 键找回的缺陷形态），按「同名但内容不同」如实归类、不动
                        If InStr(relSub, "\") > 0 And base.Exists(LCase$(fName)) Then
                            hC = HashFileCached(candPath)
                            If Len(hC) > 0 Then
                                If StrComp(hC, Split(base(LCase$(fName)), "|")(0), vbTextCompare) = 0 Then
                                    cDiff = cDiff + 1
                                    If cDiff <= 10 Then lDiff = lDiff & "、" & fName
                                    handled = True
                                End If
                            End If
                        End If
                        If Not handled Then
                            ' ② 无基线：按名重连并标注未校验，登记 v1 建立身份
                            hC = HashFileCached(candPath)
                            sz = fso.GetFile(candPath).Size
                            mt = fso.GetFile(candPath).DateLastModified
                            EnsureFolderDeep fso, fso.GetParentFolderName(localPath)
                            On Error Resume Next
                            Err.Clear
                            fso.CopyFile candPath, localPath, False
                            If Err.Number <> 0 Then
                                cFail = cFail + 1
                                If cFail <= 10 Then lFail = lFail & "、" & fName & "（" & Err.Description & "）"
                                Err.Clear
                            Else
                                ' N-06：复制后校验（源被改动/目标大小不符 → 对目标重新哈希）
                                hV = VerifyCopiedHash(fso, candPath, localPath, sz, mt, hC)
                                If Len(hV) = 0 Then
                                    cFail = cFail + 1
                                    If cFail <= 10 Then lFail = lFail & "、" & fName & "（复制后校验失败）"
                                Else
                                    CacheHash localPath, hV
                                    AuditEnsure base, evs, LCase$(relSub), relSub, hV, NOTE_REGISTER_REPAIR, cellRef, dispText, ""
                                    If TryRepoint(hl, relAddr, repErr) Then
                                        cUnver = cUnver + 1
                                        If cUnver <= 10 Then lUnver = lUnver & "、" & fName
                                    Else
                                        cFail = cFail + 1
                                        If cFail <= 10 Then lFail = lFail & "、" & fName & "（文件已落回附件夹，但链接改指失败：" & repErr & "）"
                                    End If
                                End If
                            End If
                        End If
                        handled = True
                    Else
                        hC = HashFileCached(candPath)
                        If Len(hC) > 0 Then
                            If StrComp(hC, expected, vbTextCompare) = 0 Then
                                ' ② 同名且内容一致：复制落回并重连
                                sz = fso.GetFile(candPath).Size
                                mt = fso.GetFile(candPath).DateLastModified
                                EnsureFolderDeep fso, fso.GetParentFolderName(localPath)
                                On Error Resume Next
                                Err.Clear
                                fso.CopyFile candPath, localPath, False
                                If Err.Number <> 0 Then
                                    cFail = cFail + 1
                                    If cFail <= 10 Then lFail = lFail & "、" & fName & "（" & Err.Description & "）"
                                    Err.Clear
                                Else
                                    ' N-06：复制后校验，不一致时对目标重新哈希
                                    hV = VerifyCopiedHash(fso, candPath, localPath, sz, mt, hC)
                                    If Len(hV) = 0 Then
                                        cFail = cFail + 1
                                        If cFail <= 10 Then lFail = lFail & "、" & fName & "（复制后校验失败）"
                                    Else
                                        CacheHash localPath, hV
                                        AuditEnsure base, evs, LCase$(relSub), relSub, hV, NOTE_REGISTER_REPAIR, cellRef, dispText, ""
                                        If TryRepoint(hl, relAddr, repErr) Then
                                            cSame = cSame + 1
                                            If cSame <= 10 Then lSame = lSame & "、" & fName
                                        Else
                                            cFail = cFail + 1
                                            If cFail <= 10 Then lFail = lFail & "、" & fName & "（文件已落回附件夹，但链接改指失败：" & repErr & "）"
                                        End If
                                    End If
                                End If
                                handled = True
                            End If
                        End If
                        ' 同名异内容 / 哈希不可用：不按名连，转入按内容查找
                    End If
                End If
            End If
            If Not handled Then
                If Len(expected) > 0 Then
                    ' ③ 按内容查找（A5：仅在扩展名相同的文件里找；查找期间刷新进度防假死）
                    wantExt = LCase$(fso.GetExtensionName(fName))
                    candTotal = 0
                    For Each cand In allFiles
                        If StrComp(LCase$(fso.GetExtensionName(CStr(cand))), wantExt, vbTextCompare) = 0 Then candTotal = candTotal + 1
                    Next cand
                    Set hits = New Collection
                    scanned = 0
                    For Each cand In allFiles
                        If StrComp(LCase$(fso.GetExtensionName(CStr(cand))), wantExt, vbTextCompare) = 0 Then
                            scanned = scanned + 1
                            Progress "断链修复：按内容查找 " & fName & "（" & scanned & "/" & candTotal & "）"
                            hC = HashFileCached(CStr(cand))
                            If Len(hC) > 0 Then
                                If StrComp(hC, expected, vbTextCompare) = 0 Then hits.Add CStr(cand)
                            End If
                        End If
                    Next cand
                    If hits.Count = 1 Then
                        ' 恰好一个：以链接原相对子路径落回附件夹（源不动），链接地址不变
                        sz = fso.GetFile(hits(1)).Size
                        mt = fso.GetFile(hits(1)).DateLastModified
                        EnsureFolderDeep fso, fso.GetParentFolderName(localPath)
                        On Error Resume Next
                        Err.Clear
                        fso.CopyFile hits(1), localPath, False
                        If Err.Number <> 0 Then
                            cFail = cFail + 1
                            If cFail <= 10 Then lFail = lFail & "、" & fName & "（" & Err.Description & "）"
                            Err.Clear
                        Else
                            ' N-06：复制后校验，不一致时对目标重新哈希（不得沿用期望哈希登记）
                            hV = VerifyCopiedHash(fso, hits(1), localPath, sz, mt, expected)
                            If Len(hV) = 0 Then
                                cFail = cFail + 1
                                If cFail <= 10 Then lFail = lFail & "、" & fName & "（复制后校验失败）"
                            Else
                                CacheHash localPath, hV
                                AuditEnsure base, evs, LCase$(relSub), relSub, hV, NOTE_REGISTER_REPAIR, cellRef, dispText, ""
                                If TryRepoint(hl, relAddr, repErr) Then
                                    cContent = cContent + 1
                                    If cContent <= 10 Then lContent = lContent & "、" & fName & "←" & fso.GetFileName(hits(1))
                                Else
                                    cFail = cFail + 1
                                    If cFail <= 10 Then lFail = lFail & "、" & fName & "（文件已落回附件夹，但链接改指失败：" & repErr & "）"
                                End If
                            End If
                        End If
                    ElseIf hits.Count > 1 Then
                        hitList = ""
                        Dim hi As Long
                        For hi = 1 To hits.Count
                            If hi > 10 Then
                                hitList = hitList & "；…"
                                Exit For
                            End If
                            If hi > 1 Then hitList = hitList & "；"
                            hitList = hitList & fso.GetFileName(hits(hi))
                        Next hi
                        cMulti = cMulti + 1
                        If cMulti <= 10 Then lMulti = lMulti & "、" & fName & "（候选：" & hitList & "）"
                    Else
                        If fso.FileExists(srcDir & "\" & fName) Then
                            cDiff = cDiff + 1
                            If cDiff <= 10 Then lDiff = lDiff & "、" & fName
                        Else
                            cMiss = cMiss + 1
                            If cMiss <= 10 Then lMiss = lMiss & "、" & fName
                        End If
                    End If
                Else
                    cMiss = cMiss + 1
                    If cMiss <= 10 Then lMiss = lMiss & "、" & fName
                End If
            End If
        End If
NextLink:
        ' A4：逐链接故障隔离的检查点——本链接处理期间的任何未捕获错误只计一项失败
        If Err.Number <> 0 Then
            cFail = cFail + 1
            If cFail <= 10 Then lFail = lFail & "、" & fName & "（处理出错：" & Err.Description & "）"
            Err.Clear
        End If
    Next i
    On Error GoTo Fail

    ' 重连成功的登记整批一次写入归档操作记录（只追加；失败原因经 AuditPersistNote 区分措辞）
    Dim persistNote As String
    If evs.Count > 0 Then
        If Not AuditFlush(fso, attachDir, evs, base) Then
            persistNote = vbCrLf & "■ 归档操作记录写入未完成（" & lastBaselineError & "），本次新登记未留痕，" & AuditPersistNote(lastBaselineError) & "。"
        End If
    End If

    Dim sb As String
    sb = "断链修复完成：共 " & broken.Count & " 个断链。"
    ' N-08：未校验类置顶，便于用户先看到身份未确认的附件
    If cUnver > 0 Then sb = sb & vbCrLf & "· 重连·未校验（无基线）：" & cUnver & " 个" & ListSuffix(lUnver)
    If cFoldUnver > 0 Then sb = sb & vbCrLf & "· 重连·文件夹未校验（无基线）：" & cFoldUnver & " 个" & ListSuffix(lFoldUnver)
    If cSame > 0 Then sb = sb & vbCrLf & "· 重连·内容一致（同名）：" & cSame & " 个" & ListSuffix(lSame)
    If cContent > 0 Then sb = sb & vbCrLf & "· 重连·内容一致（按内容找回）：" & cContent & " 个" & ListSuffix(lContent)
    If cLocal > 0 Then sb = sb & vbCrLf & "· 重连·本附件夹已有同名副本（仅改指，未复制）：" & cLocal & " 个" & ListSuffix(lLocal)
    If cFoldOk > 0 Then sb = sb & vbCrLf & "· 重连·文件夹内容一致（已合并或仅改指）：" & cFoldOk & " 个" & ListSuffix(lFoldOk)
    If cAnomaly > 0 Then sb = sb & vbCrLf & "· 链接路径异常（指向附件夹之外），未处理：" & cAnomaly & " 个" & ListSuffix(lAnomaly)
    If cConflict > 0 Then sb = sb & vbCrLf & "· 冲突·未处理（附件夹内同名文件内容不同）：" & cConflict & " 个" & ListSuffix(lConflict)
    If cFoldConflict > 0 Then sb = sb & vbCrLf & "· 冲突·未处理（附件夹内同名文件夹内容不同）：" & cFoldConflict & " 个" & ListSuffix(lFoldConflict)
    If cFoldBad > 0 Then sb = sb & vbCrLf & "· 文件夹与基线不符未合并 " & cFoldBad & " 个" & ListSuffix(lFoldBad)
    If cDiff > 0 Then sb = sb & vbCrLf & "· 同名但内容不同·未重连：" & cDiff & " 个" & ListSuffix(lDiff)
    If cMulti > 0 Then sb = sb & vbCrLf & "· 候选不唯一·未重连：" & cMulti & " 个" & ListSuffix(lMulti)
    If cMiss > 0 Then sb = sb & vbCrLf & "· 未找到：" & cMiss & " 个" & ListSuffix(lMiss) & "（按内容查找仅限相同扩展名；扩展名不同但内容一致的文件请人工核对）"
    If cFail > 0 Then sb = sb & vbCrLf & "· 重连失败：" & cFail & " 个" & ListSuffix(lFail)
    sb = sb & persistNote
    sb = sb & vbCrLf & "建议运行「附件清单 / 体检」核对。"
    RepairCoreInner = sb
    Exit Function
Fail:
    RepairCoreInner = "失败：断链修复时出错 - " & Err.Description
End Function

' 列表后缀："、" 分隔的清单转 "：a、b"；空串转空
Private Function ListSuffix(ByVal s As String) As String
    If Len(s) > 0 Then ListSuffix = "：" & Mid$(s, 2) Else ListSuffix = ""
End Function

' 递归收集目录内全部文件完整路径
Private Sub CollectFilesRecursive(ByVal fso As Object, ByVal folderPath As String, ByVal out As Collection)
    Dim f As Object, sf As Object
    On Error Resume Next
    For Each f In fso.GetFolder(folderPath).Files
        out.Add f.Path
    Next f
    For Each sf In fso.GetFolder(folderPath).SubFolders
        CollectFilesRecursive fso, sf.Path, out
    Next sf
End Sub

'============================ 4. 清除链接 =============================
Public Sub AttachLink_ClearSelection()
    On Error GoTo Fail
    If TypeName(Selection) <> "Range" Then
        MsgBox "请先选中要清除附件链接的单元格区域。", vbInformation, "AttachLink"
        Exit Sub
    End If
    If Selection.Cells.CountLarge > 10000 Then
        MsgBox "选区单元格过多，请选中具体的单元格区域后再清除。", vbInformation, "AttachLink"
        Exit Sub
    End If

    Dim cnt As Long, area As Object, c As Object
    For Each area In Selection.Areas
        For Each c In area.Cells
            cnt = cnt + ClearCellLinks(c)
        Next c
    Next area

    If cnt = 0 Then
        MsgBox "选区内未发现附件链接。", vbInformation, "AttachLink"
    Else
        MsgBox "已清除 " & cnt & " 个附件链接。", vbInformation, "AttachLink"
    End If
    Exit Sub
Fail:
    MsgBox "清除链接时出错：" & Err.Description, vbCritical, "AttachLink"
End Sub

'============================ 5. 保存保护 =============================
' 保存前把被 Excel 改写为绝对路径、且确实位于本底稿附件文件夹内的
' 链接归一化回相对路径。由 ThisWorkbook 的 app_WorkbookBeforeSave 调用。
' T8：返回未能归一化的链接数（0=全部成功）；逐链接故障隔离（受保护/只读
' 工作表不中断整批），失败明细记入模块级 normFail（键=工作簿 FullName，
' 无路径时用 Name）；某次保存全部成功时清除该工作簿的记录。
Public Function NormalizeAttachmentLinks(ByVal wb As Object) As Long
    On Error Resume Next
    If wb Is Nothing Then Exit Function
    If Len(wb.Path) = 0 Then Exit Function
    ' N-02：先清理已关闭工作簿的归一化失败记录（否则死记录让 OnTime 被反复调度）
    PruneNormFailRecords
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim attachDir As String
    attachDir = fso.GetAbsolutePathName(wb.Path & "\" & ATTACH_FOLDER_NAME)
    Dim ws As Object, hl As Object, parentDir As String
    Dim failCnt As Long, det As String, rpErr As String
    For Each ws In wb.Worksheets
        For Each hl In ws.Hyperlinks
            If IsAttachmentLink(hl, fso, wb.Path) Then
                If InStr(hl.Address, ":") > 0 Or Left$(hl.Address, 2) = "\\" Then
                    ' O-03：绝对地址先规范化再比对（大小写/重复分隔符/.. 一律解析）
                    parentDir = fso.GetAbsolutePathName(fso.GetParentFolderName(hl.Address))
                    If StrComp(parentDir, attachDir, vbTextCompare) = 0 Then
                        ' 改指统一走 TryRepoint（与 A4 同款逐链接故障隔离 + 测试钩子单点注入）
                        If Not TryRepoint(hl, ATTACH_FOLDER_NAME & "\" & fso.GetFileName(hl.Address), rpErr) Then
                            failCnt = failCnt + 1
                            If failCnt <= 20 Then
                                det = det & ws.Name & "!" & hl.Range.Address(False, False) & "：" & rpErr & "；"
                            End If
                        End If
                    End If
                End If
            End If
        Next hl
    Next ws
    ' 记录 / 清除该工作簿的失败明细（供状态栏提醒，以及之后在该工作簿里右键时的提醒）
    If normFail Is Nothing Then Set normFail = CreateObject("Scripting.Dictionary")
    Dim wbKey As String
    wbKey = NormWbKey(wb)
    If failCnt > 0 Then
        normFail(wbKey) = failCnt & "|" & det
    Else
        If normFail.Exists(wbKey) Then normFail.Remove wbKey
    End If
    NormalizeAttachmentLinks = failCnt
End Function

' 归一化记录的工作簿键：有路径用 FullName，无路径用 Name
Private Function NormWbKey(ByVal wb As Object) As String
    If Len(wb.Path) > 0 Then NormWbKey = wb.FullName Else NormWbKey = wb.Name
End Function

' N-02：清理 normFail 中已关闭工作簿的记录——否则底稿关闭后状态栏提醒仍引用死记录，
' OnTime 被无意义反复调度。键为完整路径时按路径查打开中的工作簿；纯名称键
' （未保存工作簿，关闭后无法重开）同样无法核实，一并清理。
Private Sub PruneNormFailRecords()
    On Error Resume Next
    If normFail Is Nothing Then Exit Sub
    If normFail.Count = 0 Then Exit Sub
    Dim k As Variant
    For Each k In normFail.Keys
        If WorkbookByPath(CStr(k)) Is Nothing Then normFail.Remove k
    Next k
End Sub

' T8：归一化失败的状态栏提醒（全程不弹模态框）。
' 保存完成后由 ThisWorkbook 经 Application.OnTime 调用（无参=汇总全部记录）；
' 用户在该工作簿里右键时带 wb 调用（只提醒该工作簿；v1.6.4 起不再处理「打开工作簿」事件，
' 原先的「打开时再提醒」改到这里）。WPS 不支持状态栏时静默跳过。
Public Sub AttachLink_NotifyNormalizeFailure(Optional ByVal wb As Object)
    On Error Resume Next
    If normFail Is Nothing Then Exit Sub
    PruneNormFailRecords
    If normFail.Count = 0 Then Exit Sub
    Dim failCnt As Long, k As Variant, parts() As String
    If Not wb Is Nothing Then
        Dim kk As String
        kk = NormWbKey(wb)
        If normFail.Exists(kk) Then
            parts = Split(normFail(kk), "|")
            failCnt = CLng(parts(0))
        End If
    Else
        For Each k In normFail.Keys
            parts = Split(normFail(k), "|")
            failCnt = failCnt + CLng(parts(0))
        Next k
    End If
    If failCnt > 0 Then
        Application.StatusBar = "■ AttachLink：上次保存有 " & failCnt & " 个附件链接未能归一化为相对路径（搬移底稿后会断链）——详见「附件清单 / 体检」"
    End If
End Sub

'============================ 1b. 插入文件夹引用 ======================
' 把选定的文件夹整体复制到底稿同级「附件」夹内，并插入指向该文件夹副本的
' 相对链接（点击即在资源管理器打开）。复制语义与文件附件一致（归档自包含）；
' 夹内全部文件自动纳入内容基线（体检可检测夹内篡改）。
Public Sub AttachLink_InsertFolder()
    On Error GoTo Fail
    Dim wb As Object
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    If Len(wb.Path) = 0 Then
        MsgBox "当前底稿尚未保存，无法确定「" & ATTACH_FOLDER_NAME & "」文件夹位置。" & vbCrLf & _
               "请先保存底稿（Ctrl+S）后再插入文件夹引用。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    If TypeName(Selection) <> "Range" Then
        MsgBox "请先选中要放置文件夹链接的单元格。", vbInformation, "AttachLink"
        Exit Sub
    End If
    If InStr(1, wb.Path, "://", vbTextCompare) > 0 Then
        MsgBox "底稿保存在网页路径（SharePoint/OneDrive 网页版），相对路径附件链接不可用。", vbExclamation, "AttachLink"
        Exit Sub
    End If

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim attachDir As String
    attachDir = wb.Path & "\" & ATTACH_FOLDER_NAME
    ' 引用模型（2.0）：不再前置建附件夹；attachDir 仅用于「源在附件夹内」防护

    Dim fd As Object
    Set fd = Application.FileDialog(4)
    With fd
        .Title = "选择要引用的文件夹（登记进源文件台账，归档时 Re-Filing 统一复制）"
        If Len(lastSourceDir) > 0 Then
            .InitialFileName = lastSourceDir & "\"
        Else
            .InitialFileName = wb.Path & "\"
        End If
        If .Show <> -1 Then Exit Sub
    End With
    Dim srcDir As String
    srcDir = fd.SelectedItems(1)
    ' 规范化（oracle #5 补）：GetFolder().Path 保留磁盘根、去除非根尾部反斜杠；
    ' 不要预先裁剪尾部 \（"C:\" 裁成 "C:" 会被解析为盘当前目录，绕过根目录防护）
    srcDir = fso.GetFolder(srcDir).Path
    lastSourceDir = fso.GetParentFolderName(srcDir)

    ' 路径防护（oracle #4/#5）：根目录防护前置（先于 fName/destDir 计算与覆盖确认弹窗）
    If Len(fso.GetParentFolderName(srcDir)) = 0 Then
        MsgBox "不能引用磁盘根目录。", vbExclamation, "AttachLink"
        Exit Sub
    End If

    Dim fName As String
    fName = fso.GetFileName(srcDir)

    If IsSubPathOf(srcDir, attachDir) Then
        MsgBox "源文件夹已位于本底稿附件夹内，无需引用。", vbExclamation, "AttachLink"
        Exit Sub
    End If

    ' 确认覆盖弹窗在 Core 之前；Core 失败（返回串以「失败：」开头）则不插入链接（oracle #3）
    Dim summary As String
    summary = AttachLink_InsertFolderCore(srcDir)
    If Left$(summary, 3) = "失败：" Then
        MsgBox summary, vbCritical, "AttachLink 插入文件夹引用"
        Exit Sub
    End If
    MsgBox summary, vbInformation, "AttachLink 插入文件夹引用"

    ' 链接插入当前选区的第一个可用格（沿用插入的扩展约定：一格一链接）。
    ' V1：Core 决定复用原副本或整夹另存 名(2)，链接地址以汇总里「· 链接指向：」为准
    Dim cellList As Collection
    Set cellList = FlattenSelection(Selection)
    If cellList.Count = 0 Then
        MsgBox "选区内没有可放置链接的单元格。", vbInformation, "AttachLink"
        Exit Sub
    End If
    Dim linkAddr As String, pAt As Long
    linkAddr = ""
    pAt = InStr(summary, "· 链接指向：")
    If pAt > 0 Then
        linkAddr = Mid$(summary, pAt + Len("· 链接指向："))
        pAt = InStr(linkAddr, vbCrLf)
        If pAt > 0 Then linkAddr = Left$(linkAddr, pAt - 1)
        linkAddr = Trim$(linkAddr)
    End If
    If Len(linkAddr) = 0 Then linkAddr = srcDir
    InsertLink cellList(1), linkAddr, fso.GetFileName(linkAddr)

    ' Re-Filing 对接（v1.8.0）：文件夹链接也登记一条台账（kind 记 dir、hash 记空）；
    ' 写不进去单独提示，链接不受影响
    Dim recErr As String
    recErr = AttachLink_LedgerRegister(cellList(1), srcDir, fso.GetFileName(linkAddr))
    If Len(recErr) > 0 Then
        MsgBox "文件夹链接已插入，但源文件台账未写入：" & vbCrLf & recErr & vbCrLf & _
               "归档程序 Re-Filing 核对源文件夹时会缺这条记录。", vbExclamation, "AttachLink"
    End If
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    MsgBox "插入文件夹引用时出错：" & Err.Description, vbCritical, "AttachLink"
End Sub

' 文件夹引用核心（独立公开函数：便于自动化测试）。以当前活动工作簿所在
' 目录为基准，复制源文件夹到附件夹并把夹内全部文件登记入内容基线（仅登记
' 缺失键，不改既有版本）。V1：同名目标存在时绝不覆盖合并——逐文件三方比对，
' 全一致复用、否则整夹另存 名(2)。返回汇总文本；含「· 链接指向：」行供 UI 解析。
' O-06/V2 重入防护包装：忙碌时直接失败返回；出错兜底——任何出口都复位标志，
' Inner 抛未处理错误如实转「失败：<过程名> - <原因>」
Public Function AttachLink_InsertFolderCore(ByVal srcDir As String) As String
    If coreBusy Then
        AttachLink_InsertFolderCore = "失败：已有操作正在进行。"
        Exit Function
    End If
    coreBusy = True
    Err.Clear
    On Error Resume Next
    AttachLink_InsertFolderCore = InsertFolderCoreInner(srcDir)
    If Err.Number <> 0 Then
        AttachLink_InsertFolderCore = "失败：AttachLink_InsertFolderCore - " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
    coreBusy = False
End Function

Private Function InsertFolderCoreInner(ByVal srcDir As String) As String
    On Error GoTo Fail
    Dim wbHost As Object
    Set wbHost = ActiveWorkbook
    If wbHost Is Nothing Then
        InsertFolderCoreInner = "失败：没有活动工作簿。"
        Exit Function
    End If
    If Len(wbHost.Path) = 0 Then
        InsertFolderCoreInner = "失败：活动工作簿尚未保存。"
        Exit Function
    End If
    ' V10：网页路径底稿（SharePoint/OneDrive）下相对链接不可用
    If IsWebPathWorkbook(wbHost) Then
        InsertFolderCoreInner = "失败：底稿保存在网页路径（SharePoint/OneDrive 网页版），无法插入文件夹引用。请先把底稿另存到本地磁盘或局域网共享盘。"
        Exit Function
    End If
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(srcDir) Then
        InsertFolderCoreInner = "失败：源文件夹不存在：" & srcDir
        Exit Function
    End If
    srcDir = fso.GetFolder(srcDir).Path                ' oracle #5：Core 直调同样规范化（含大小写归一）

    Dim fName As String
    fName = fso.GetFileName(srcDir)
    Dim attachDir As String
    attachDir = wbHost.Path & "\" & ATTACH_FOLDER_NAME
    ' 路径防护（oracle #4，Core 直调同样校验）
    If Len(fso.GetParentFolderName(srcDir)) = 0 Then
        InsertFolderCoreInner = "失败：不能引用磁盘根目录。"
        Exit Function
    End If
    If IsSubPathOf(srcDir, attachDir) Then
        InsertFolderCoreInner = "失败：源文件夹已位于本底稿附件夹内，无需引用。"
        Exit Function
    End If
    ' V7：文件夹名含 # → Excel 超链接无法正确保存，拒绝（引用模型链接直指原文件夹，
    ' 文件夹名就是地址；夹内文件名不出现在地址里，不再逐一检查）
    If InStr(fName, "#") > 0 Then
        InsertFolderCoreInner = "失败：文件夹名含有 #，Excel 超链接无法正确保存，请重命名后再插入：" & fName
        Exit Function
    End If
    ' 引用模型（2.0）：不复制、不建附件夹副本、不登记内容基线——链接直指原文件夹；
    ' 整夹复制改由归档侧（Re-Filing）在归档时按台账执行。汇总保留「· 链接指向：」行
    ' 供 UI 解析出链接地址（UI 负责把链接放进选区首格并登记台账）
    InsertFolderCoreInner = "文件夹引用已建立：" & vbCrLf & _
        "· 链接指向：" & srcDir & vbCrLf & _
        "· 点击即在资源管理器打开（未复制任何文件）" & vbCrLf & _
        "· 源文件夹已登记进源文件台账；归档时 Re-Filing 将整夹复制入「" & ATTACH_FOLDER_NAME & _
        "」文件夹并把链接改写为相对地址"
    Exit Function
Fail:
    InsertFolderCoreInner = "失败：插入文件夹引用未完成 - " & Err.Description
End Function

' 子路径边界判断（大小写不敏感）：child 等于 parent 或位于 parent 之内
Private Function IsSubPathOf(ByVal child As String, ByVal parent As String) As Boolean
    Dim c As String, p As String
    c = LCase$(child)
    p = LCase$(parent)
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)
    IsSubPathOf = (c = p) Or (Len(c) > Len(p) And Left$(c, Len(p) + 1) = p & "\")
End Function

'============================ 1c. 重命名链接显示名 ====================
' 只改超链接的显示文本（应对收到的文件命名不规范/不清晰），不改动
' 底层文件名与链接地址——体检、哈希基线、归档迁移均不受影响。
' 支持多选批量：选区内全部附件链接按行序逐个弹窗（标题含进度 i/N），
' 留空或取消即停止后续（已改的保留），结束后汇总。
Public Sub AttachLink_RenameLink()
    On Error GoTo Fail
    Dim wb As Object
    Set wb = ActiveWorkbook
    If TypeName(Selection) <> "Range" Then
        MsgBox "请先选中要重命名的附件链接单元格。", vbInformation, "AttachLink"
        Exit Sub
    End If
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' 收集选区内全部附件链接（行序）。
    ' 超大选区（Ctrl+A 全选/整行整列）自动与已用区域交叠限域——否则逐格 COM 迭代
    ' 亿级单元格形同冻结（2026-11-21 用户实测「全选后只能单个修改」的根因）
    Dim links As Collection
    Set links = New Collection
    Dim c As Object, hl As Object, scanRange As Object
    Set scanRange = GetScanRange()
    If scanRange Is Nothing Then
        MsgBox "选区内未发现附件链接。", vbInformation, "AttachLink"
        Exit Sub
    End If
    For Each c In scanRange.Cells
        For Each hl In c.Hyperlinks
            If IsAttachmentLink(hl, fso, wb.Path) Then links.Add hl
        Next hl
    Next c
    If links.Count = 0 Then
        MsgBox "选区内未发现附件链接。", vbInformation, "AttachLink"
        Exit Sub
    End If

    Dim i As Long, newName As String, doneCnt As Long, stopped As Boolean
    For i = 1 To links.Count
        newName = InputBox("重命名附件（" & i & "/" & links.Count & "）：留空或点「取消」停止批量。" & vbCrLf & _
                           "（仅改变链接显示文本，不改动文件本身）", _
                           "AttachLink 重命名链接显示名", links(i).TextToDisplay)
        newName = Trim$(newName)
        If Len(newName) = 0 Then
            stopped = True
            Exit For
        End If
        If StrComp(newName, links(i).TextToDisplay, vbBinaryCompare) <> 0 Then
            links(i).TextToDisplay = newName
            doneCnt = doneCnt + 1
        End If
    Next i

    If links.Count = 1 And doneCnt = 0 And Not stopped Then
        ' 单选未改动：无需提示
    ElseIf stopped And i = 1 Then
        ' 第一个就取消：静默退出
    Else
        MsgBox "批量重命名结束：已改名 " & doneCnt & " 个（共 " & links.Count & " 个" & _
               IIf(stopped, "，在第 " & i & " 个停止", "") & "）。", vbInformation, "AttachLink"
    End If
    Exit Sub
Fail:
    MsgBox "重命名时出错：" & Err.Description, vbCritical, "AttachLink"
End Sub

' 收集/扫描范围解析：Selection 过大（全选/整行/整列，CountLarge>65536）时与
' 工作表已用区域交叠，避免逐格迭代亿级单元格；交叠为空返回 Nothing
Private Function GetScanRange() As Object
    On Error Resume Next
    Dim sel As Object, ws As Object
    Set sel = Selection
    Set ws = sel.Worksheet
    If sel.Cells.CountLarge > 65536 Then
        Set GetScanRange = Application.Intersect(sel, ws.UsedRange)
    Else
        Set GetScanRange = sel
    End If
End Function

' [诊断保留 2026-11-21] 批量重命名核心机制复现（含全选限域回归；下版随测试入仓可移除）
Public Function AttachLink_RenameDiag(ByVal newNamePrefix As String) As String
    Dim out As String
    On Error GoTo Fail
    Dim wb As Object: Set wb = ActiveWorkbook
    If TypeName(Selection) <> "Range" Then AttachLink_RenameDiag = "sel=" & TypeName(Selection): Exit Function
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    Dim links As Collection: Set links = New Collection
    Dim c As Object, hl As Object
    For Each c In GetScanRange().Cells
        For Each hl In c.Hyperlinks
            If IsAttachmentLink(hl, fso, wb.Path) Then links.Add hl
        Next hl
    Next c
    out = "collected=" & links.Count & ";"
    Dim i As Long
    For i = 1 To links.Count
        links(i).TextToDisplay = newNamePrefix & i
        out = out & "r" & i & "=ok;"
    Next i
    AttachLink_RenameDiag = out
    Exit Function
Fail:
    AttachLink_RenameDiag = out & "ERR=" & Err.Number & ":" & Err.Description
End Function

'============================ 1d. 附件删除 ============================
' 删除选区内全部附件链接，并弹窗确认后连带删除附件夹内对应的文件/文件夹
' 与基线条目。与「清除选区链接」（仅删链接不删文件）互为补充。
Public Sub AttachLink_DeleteAttachment()
    On Error GoTo Fail
    Dim wb As Object
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    If Len(wb.Path) = 0 Then
        MsgBox "当前底稿尚未保存。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    ' V10：网页路径底稿无法定位本地台账，直接拒绝
    If IsWebPathWorkbook(wb) Then
        MsgBox "底稿保存在网页路径（SharePoint/OneDrive 网页版），无法执行附件删除。" & vbCrLf & _
               "请先把底稿另存到本地磁盘或局域网共享盘后再执行。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    If TypeName(Selection) <> "Range" Then
        MsgBox "请先选中要删除的附件链接单元格。", vbInformation, "AttachLink"
        Exit Sub
    End If

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' 引用模型（2.0）：附件链接直指原文件——「删除」= 只移除链接 + 撤台账登记，
    ' 绝不删除任何文件（原文件是用户自己的源文件）。
    ' 登记过的链接以台账 cells[].at 识别；未登记的超链接不属于本工具，不碰。
    Dim links As Collection
    Set links = New Collection
    Dim ledger As Object
    Set ledger = LedgerLoadForWb(fso, wb)
    Dim c As Object, hl As Object, scanR As Object
    Set scanR = GetScanRange()
    If Not scanR Is Nothing Then
        For Each c In scanR.Cells
            For Each hl In c.Hyperlinks
                If Not ledger Is Nothing Then
                    If LedgerHasCellAt(ledger, wb.Name, hl.Range) Then
                        links.Add hl.Range.Address(False, False) & "|" & hl.Range.Worksheet.Name
                    End If
                End If
            Next hl
        Next c
    End If
    If links.Count = 0 Then
        MsgBox "选区内未发现本工具登记的附件链接。" & vbCrLf & _
               "（引用模型下只有台账登记过的链接可批量移除；其它超链接请用 Excel 自带的「取消超链接」。）", _
               vbInformation, "AttachLink"
        Exit Sub
    End If

    ' 构建确认清单
    Dim cellList As String, i As Long
    For i = 1 To links.Count
        cellList = cellList & "  " & Replace(CStr(links(i)), "|", "!") & vbCrLf
    Next i
    If Len(cellList) > 1600 Then cellList = Left$(cellList, 1600) & vbCrLf & "  ……（其余略）"

    If MsgBox("附件移除确认（共 " & links.Count & " 个链接）：" & vbCrLf & vbCrLf & _
              cellList & vbCrLf & _
              "将执行：" & vbCrLf & _
              "  · 移除选区内 " & links.Count & " 个附件链接（保留边框/填充）" & vbCrLf & _
              "  · 撤销源文件台账中的对应登记" & vbCrLf & _
              "不会删除任何文件——原文件是你自己的源文件。此操作不可撤销。", _
              vbOKCancel + vbExclamation, "AttachLink 附件删除") <> vbOK Then Exit Sub

    Dim linksJoined As String
    For i = 1 To links.Count
        If i > 1 Then linksJoined = linksJoined & vbLf
        linksJoined = linksJoined & CStr(links(i))
    Next i

    Dim summary As String, msgIcon As Long
    summary = AttachLink_DeleteAttachmentCore(wb, linksJoined, "", fso)
    If InStr(summary, "部分失败") > 0 Or InStr(summary, "失败：") > 0 Then msgIcon = vbExclamation Else msgIcon = vbInformation
    MsgBox summary, msgIcon, "AttachLink"
    Exit Sub
Fail:
    MsgBox "附件删除时出错：" & Err.Description, vbCritical, "AttachLink"
End Sub


' 删除执行核心（无对话框，供自动化测试直调）。引用模型（2.0）：只移除链接 + 撤台账登记，
' 绝不删除任何文件（原文件是用户自己的源文件）。pathsJoined / confirmShared 为 1.x 复制模型
' 的遗留参数，本版不再使用（保留占位以兼容既有调用方签名与测试钩子）。
' O-06/V2 重入防护包装：忙碌时直接失败返回；出错兜底——任何出口都复位标志。
Public Function AttachLink_DeleteAttachmentCore(ByVal wb As Object, ByVal linksJoined As String, _
    ByVal pathsJoined As String, Optional ByVal fsoIn As Object, _
    Optional ByVal confirmShared As Boolean = False) As String
    If coreBusy Then
        AttachLink_DeleteAttachmentCore = "失败：已有操作正在进行。"
        Exit Function
    End If
    coreBusy = True
    Err.Clear
    On Error Resume Next
    AttachLink_DeleteAttachmentCore = DeleteAttachmentCoreInner(wb, linksJoined, fsoIn)
    If Err.Number <> 0 Then
        AttachLink_DeleteAttachmentCore = "失败：AttachLink_DeleteAttachmentCore - " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
    coreBusy = False
End Function

Private Function DeleteAttachmentCoreInner(ByVal wb As Object, _
    ByVal linksJoined As String, Optional ByVal fsoIn As Object) As String
    On Error GoTo Fail

    Dim fso As Object
    If fsoIn Is Nothing Then
        Set fso = CreateObject("Scripting.FileSystemObject")
    Else
        Set fso = fsoIn
    End If

    If wb Is Nothing Then
        DeleteAttachmentCoreInner = "失败：未提供工作簿，未执行任何删除。"
        Exit Function
    End If
    If Len(wb.Path) = 0 Then
        DeleteAttachmentCoreInner = "失败：底稿未保存，未执行任何删除。"
        Exit Function
    End If
    ' V10：网页路径底稿（SharePoint/OneDrive）无法定位本地台账，直接拒绝
    If IsWebPathWorkbook(wb) Then
        DeleteAttachmentCoreInner = "失败：底稿保存在网页路径（SharePoint/OneDrive 网页版），无法执行附件删除。请先把底稿另存到本地磁盘或局域网共享盘。"
        Exit Function
    End If

    Dim linkArr() As String
    linkArr = Split(linksJoined, vbLf)
    If UBound(linkArr) < 0 Then
        DeleteAttachmentCoreInner = "失败：未提供要移除的链接，未执行任何删除。"
        Exit Function
    End If
    Dim i As Long
    For i = 0 To UBound(linkArr)
        If InStr(CStr(linkArr(i)), "|") = 0 Then
            DeleteAttachmentCoreInner = "失败：第 " & (i + 1) & " 项链接引用格式非法，未执行任何删除。"
            Exit Function
        End If
    Next i

    Dim linkDelCnt As Long, linkDelFail As Long
    Dim cleanFail As Long

    ' 1) 删链接 + 清内容（保留单元格边框/填充格式；清除超链接字体样式和文本）
    '    字符串引用 "地址|表名" 在此解析（Split 限 2 段，表名含 | 不受影响）
    Dim cellRef As Object, wsRef As Object
    Dim refParts() As String
    Dim addr As String, sheetName As String
    Dim remaining As Long, itemErr As Long, cleanErr As Long
    Dim atList As Collection
    Set atList = New Collection
    For i = UBound(linkArr) To 0 Step -1
        Set cellRef = Nothing: Set wsRef = Nothing
        Erase refParts
        addr = "": sheetName = ""
        remaining = -1: itemErr = 0: cleanErr = 0
        On Error Resume Next
        refParts = Split(CStr(linkArr(i)), "|", 2)
        If UBound(refParts) = 1 Then
            addr = refParts(0)
            sheetName = refParts(1)
            ' 直接按表名取 Worksheet 对象再 Range(addr)，不拼接含表名的字符串，
            ' 表名中的空格/单引号等特殊字符无需转义
            Set wsRef = wb.Worksheets(sheetName)
            If Not wsRef Is Nothing Then Set cellRef = wsRef.Range(addr)
        End If
        If cellRef Is Nothing Then
            linkDelFail = linkDelFail + 1
        Else
            ' 删链接：ClearHyperlinks 是唯一「删链接且保留边框/填充」的方法——
            ' 实测（2026-11-23，Excel 16.0）Range.Hyperlinks.Delete 与单个
            ' Hyperlink.Delete 均会把单元格边框/填充重置为无格式；ClearHyperlinks 保留。
            ' 宿主若无此方法（老版本）则回退 Hyperlinks.Delete（牺牲格式保功能）。
            Err.Clear
            cellRef.ClearHyperlinks
            itemErr = Err.Number
            If itemErr <> 0 Then
                Err.Clear
                cellRef.Hyperlinks.Delete
                itemErr = Err.Number
            End If
            ' 无异常不代表链接确实消失，复核集合
            If itemErr = 0 Then
                remaining = cellRef.Hyperlinks.Count
                itemErr = Err.Number
            End If
            If itemErr <> 0 Or remaining <> 0 Then
                linkDelFail = linkDelFail + 1
            Else
                linkDelCnt = linkDelCnt + 1
                atList.Add wb.Name & "!" & sheetName & "!" & addr
                ' 用 Value="" 而非 ClearContents（为规避宿主兼容差异沿用 Value=""）；
                ' 每步单独记录错误，避免后续成功调用掩盖前一步失败
                Err.Clear
                cellRef.Value = ""
                If Err.Number <> 0 Then cleanErr = Err.Number
                Err.Clear
                cellRef.Font.Underline = -4142
                If Err.Number <> 0 And cleanErr = 0 Then cleanErr = Err.Number
                Err.Clear
                cellRef.Font.ColorIndex = -4105
                If Err.Number <> 0 And cleanErr = 0 Then cleanErr = Err.Number
                Err.Clear
                cellRef.Font.Bold = False
                If Err.Number <> 0 Then cleanErr = Err.Number
                If cleanErr <> 0 Then cleanFail = cleanFail + 1
            End If
        End If
        Err.Clear
        On Error GoTo 0
    Next i

    ' 2) 撤台账登记（链接移除成功的格子才撤；台账失败只提示，链接已移除，
    '    残留登记由归档端按 at 对账清理——引用模型下归档预检本来就要逐格核对）
    Dim ledgerFail As Long, ledgerNote As String, recErr As String
    Dim itA As Variant
    For Each itA In atList
        recErr = ""
        If Not LedgerRemoveCell(fso, wb, CStr(itA), recErr) Then
            ledgerFail = ledgerFail + 1
            If Len(ledgerNote) = 0 Then ledgerNote = recErr
        End If
    Next itA

    ' 3) 如实汇总：不以链接总数冒充链接成功数
    Dim msg As String
    If linkDelFail > 0 Or cleanFail > 0 Or ledgerFail > 0 Then
        msg = "附件移除结束（部分失败）："
    Else
        msg = "附件移除完成："
    End If
    msg = msg & "已移除 " & linkDelCnt & " 个链接（未删除任何文件——原文件是你自己的源文件）"
    If linkDelFail > 0 Then msg = msg & "，" & linkDelFail & " 个链接移除失败"
    If cleanFail > 0 Then msg = msg & "，" & cleanFail & " 个单元格内容/样式清理失败"
    If ledgerFail > 0 Then msg = msg & "，" & ledgerFail & " 条台账登记未能撤销（" & ledgerNote & _
        "；归档端按 at 对账时会跳过已失效项，不影响归档）"
    DeleteAttachmentCoreInner = msg
    Exit Function
Fail:
    DeleteAttachmentCoreInner = "失败：删除附件时出错 - " & Err.Description
End Function


Private Function PathInDeleted(ByVal p As String, ByVal col As Collection) As Boolean
    ' 本次删除已删掉的路径里是否有 p（不区分大小写）。多处链接指向同一文件时，后处理的链接
    ' 再看该路径已不存在——那是本次删除造成的，不能记成「链接目标本就不存在」
    Dim it As Variant
    If col Is Nothing Then Exit Function
    For Each it In col
        If StrComp(CStr(it), p, vbTextCompare) = 0 Then
            PathInDeleted = True
            Exit Function
        End If
    Next it
End Function

'============================ 1e. 底稿引用 =============================
' 在单元格中插入指向同项目其他底稿**指定工作表**的超链接。
' 目标底稿复制入附件夹（自包含原则），链接指向附件夹内副本。
' 用 Workbooks.Open(ReadOnly) 读取工作表列表供选择（防选错工作表名导致
' 点击链接时 Excel 卡死）。打开目标时加三重防护：
'   EnableEvents=False（防目标宏运行）+ UpdateLinks=0（防外部链接刷新）
'   + DisplayAlerts=False（防弹窗），读完立即关闭并还原。
Public Sub AttachLink_InsertCrossRef()
    On Error GoTo Fail
    Dim wb As Object
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    If Len(wb.Path) = 0 Then
        MsgBox "当前底稿尚未保存。请先保存底稿（Ctrl+S）。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    ' V10：网页路径底稿无法创建本地附件文件夹
    If IsWebPathWorkbook(wb) Then
        MsgBox "底稿保存在网页路径（SharePoint/OneDrive 网页版），无法创建本地附件文件夹。" & vbCrLf & _
               "请先把底稿另存到本地磁盘或局域网共享盘后再插入。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    If TypeName(Selection) <> "Range" Then
        MsgBox "请先选中要放置底稿引用的单元格。", vbInformation, "AttachLink"
        Exit Sub
    End If

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    ' 引用模型（2.0）：不再前置建附件夹——链接直指目标底稿原文件，副本由归档侧建立

    ' 第一步：选择底稿文件
    Dim fd As Object
    Set fd = Application.FileDialog(3)
    With fd
        .Title = "第一步：选择要引用的底稿文件"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel 底稿", "*.xlsx;*.xls;*.xlsm"
        If Len(lastSourceDir) > 0 Then
            .InitialFileName = lastSourceDir & "\"
        Else
            .InitialFileName = wb.Path & "\"
        End If
        If .Show <> -1 Then Exit Sub
    End With
    Dim targetPath As String
    targetPath = fd.SelectedItems(1)
    lastSourceDir = fso.GetParentFolderName(targetPath)

    If StrComp(targetPath, wb.FullName, vbTextCompare) = 0 Then
        MsgBox "不能引用当前底稿自身。", vbInformation, "AttachLink"
        Exit Sub
    End If

    ' 第二步：安全打开目标底稿读取工作表列表（四重防护防卡死/防宏）
    ' oracle 二轮：EnableEvents=False 不等于禁宏——宏经 AutomationSecurity 才真正
    ' 关闭（msoAutomationSecurityForceDisable=3）；Fail 路径必须 stateCaptured 门控，
    ' 防止「捕获前出错」把未初始化的 prev* 默认 False 写回全局（关闭事件/提示/刷屏）
    Dim targetWb As Object, sheetList As String, i As Long
    Dim prevEvents As Boolean, prevAlerts As Boolean, prevScreen As Boolean
    Dim stateCaptured As Boolean, failDesc As String
    Dim prevAutoSec As Variant, autoSecSet As Boolean
    stateCaptured = False
    autoSecSet = False
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    prevScreen = Application.ScreenUpdating
    stateCaptured = True
    On Error Resume Next
    Application.EnableEvents = False              ' 防事件连锁
    Application.DisplayAlerts = False             ' 防弹窗
    Application.ScreenUpdating = False
    Err.Clear
    prevAutoSec = Application.AutomationSecurity  ' 宿主不支持则不设（保持默认）
    If Err.Number = 0 Then
        Application.AutomationSecurity = 3        ' 真正禁宏：ForceDisable
        autoSecSet = (Err.Number = 0)
    End If
    Err.Clear                                     ' oracle 三轮：读取失败的旧错误不得泄入下方 Open 判定
    Set targetWb = Application.Workbooks.Open(targetPath, UpdateLinks:=0, ReadOnly:=True)
    If Err.Number <> 0 Or targetWb Is Nothing Then
        Err.Clear
        If Not targetWb Is Nothing Then targetWb.Close SaveChanges:=False   ' 半开状态兜底（Open 返回对象但带错）
        Application.EnableEvents = prevEvents
        Application.DisplayAlerts = prevAlerts
        Application.ScreenUpdating = prevScreen
        If autoSecSet Then Application.AutomationSecurity = prevAutoSec
        stateCaptured = False
        MsgBox "无法读取目标底稿（文件可能被锁定或格式不支持）。", vbExclamation, "AttachLink"
        On Error GoTo Fail
        Exit Sub
    End If
    On Error GoTo Fail

    Dim sheetCount As Long
    sheetCount = targetWb.Worksheets.Count
    For i = 1 To sheetCount
        sheetList = sheetList & "  " & i & ". " & targetWb.Worksheets(i).Name & vbCrLf
    Next i

    Dim pick As String, targetSheet As String
    If sheetCount = 1 Then
        targetSheet = targetWb.Worksheets(1).Name
    Else
        pick = InputBox("第二步：选择要引用的工作表（输入编号或名称）：" & vbCrLf & vbCrLf & _
                        sheetList, "AttachLink 底稿引用", "1")
        pick = Trim$(pick)
        If Len(pick) = 0 Then GoTo CleanupTarget
        If IsNumeric(pick) Then
            Dim idx As Long
            idx = CLng(pick)
            If idx < 1 Or idx > sheetCount Then
                MsgBox "编号超出范围（1-" & sheetCount & "）。", vbExclamation, "AttachLink"
                GoTo CleanupTarget
            End If
            targetSheet = targetWb.Worksheets(idx).Name
        Else
            Dim found As Boolean
            found = False
            For i = 1 To sheetCount
                If StrComp(targetWb.Worksheets(i).Name, pick, vbTextCompare) = 0 Then
                    targetSheet = targetWb.Worksheets(i).Name
                    found = True
                    Exit For
                End If
            Next i
            If Not found Then
                MsgBox "未找到工作表「" & pick & "」。", vbExclamation, "AttachLink"
                GoTo CleanupTarget
            End If
        End If
    End If

    ' 关闭目标底稿，还原应用状态
    targetWb.Close SaveChanges:=False
    Set targetWb = Nothing
    Application.EnableEvents = prevEvents
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen
    If autoSecSet Then Application.AutomationSecurity = prevAutoSec
    stateCaptured = False

    ' 第三步：插入引用链接（引用模型：直指目标底稿原文件；Core 登记源文件台账）
    Dim cellList As Collection
    Set cellList = FlattenSelection(Selection)
    If cellList.Count = 0 Then
        MsgBox "选区内没有可放置链接的单元格。", vbInformation, "AttachLink"
        Exit Sub
    End If
    Dim summary As String
    summary = AttachLink_InsertCrossRefCore(targetPath, targetSheet, cellList(1))
    If Left$(summary, 3) = "失败：" Then
        MsgBox summary, vbCritical, "AttachLink 底稿引用"
    Else
        MsgBox summary, vbInformation, "AttachLink 底稿引用"
    End If
    Exit Sub
CleanupTarget:
    On Error Resume Next
    If Not targetWb Is Nothing Then targetWb.Close SaveChanges:=False
    If stateCaptured Then
        Application.EnableEvents = prevEvents
        Application.DisplayAlerts = prevAlerts
        Application.ScreenUpdating = prevScreen
    End If
    If autoSecSet Then Application.AutomationSecurity = prevAutoSec
    On Error GoTo Fail
    Exit Sub
Fail:
    On Error Resume Next
    failDesc = Err.Description                    ' 清理动作可能清掉 Err，先存
    If Not targetWb Is Nothing Then targetWb.Close SaveChanges:=False
    If stateCaptured Then
        Application.EnableEvents = prevEvents
        Application.DisplayAlerts = prevAlerts
        Application.ScreenUpdating = prevScreen
    End If
    If autoSecSet Then Application.AutomationSecurity = prevAutoSec
    MsgBox "插入底稿引用时出错：" & failDesc, vbCritical, "AttachLink"
End Sub

' 底稿引用核心（无对话框，供自动化直调）：引用模型（2.0）下链接直指目标底稿原文件、
' 带 SubAddress 跳转，不复制文件；源登记进源文件台账。返回汇总文本；「失败：」前缀=未插入。
' O-06/V2 重入防护包装：忙碌时直接失败返回；出错兜底——任何出口都复位标志，
' Inner 抛未处理错误如实转「失败：<过程名> - <原因>」
Public Function AttachLink_InsertCrossRefCore(ByVal targetPath As String, ByVal targetSheet As String, _
                                              ByVal targetCell As Object) As String
    If coreBusy Then
        AttachLink_InsertCrossRefCore = "失败：已有操作正在进行。"
        Exit Function
    End If
    coreBusy = True
    Err.Clear
    On Error Resume Next
    AttachLink_InsertCrossRefCore = InsertCrossRefCoreInner(targetPath, targetSheet, targetCell)
    If Err.Number <> 0 Then
        AttachLink_InsertCrossRefCore = "失败：AttachLink_InsertCrossRefCore - " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
    coreBusy = False
End Function

Private Function InsertCrossRefCoreInner(ByVal targetPath As String, ByVal targetSheet As String, _
                                         ByVal targetCell As Object) As String
    On Error GoTo Fail
    Dim wb As Object
    Set wb = ActiveWorkbook
    If wb Is Nothing Then
        InsertCrossRefCoreInner = "失败：没有活动工作簿。"
        Exit Function
    End If
    If Len(wb.Path) = 0 Then
        InsertCrossRefCoreInner = "失败：活动工作簿尚未保存。"
        Exit Function
    End If
    ' V10：网页路径底稿（SharePoint/OneDrive）下无法登记源文件记录
    If IsWebPathWorkbook(wb) Then
        InsertCrossRefCoreInner = "失败：底稿保存在网页路径（SharePoint/OneDrive 网页版），无法登记源文件记录。请先把底稿另存到本地磁盘或局域网共享盘。"
        Exit Function
    End If
    If targetCell Is Nothing Then
        InsertCrossRefCoreInner = "失败：未提供目标单元格。"
        Exit Function
    End If
    ' N-05：目标单元格必须属于当前底稿
    Dim ownerName As String
    On Error Resume Next
    ownerName = targetCell.Worksheet.Parent.FullName
    On Error GoTo Fail
    If Len(ownerName) = 0 Or StrComp(ownerName, wb.FullName, vbTextCompare) <> 0 Then
        InsertCrossRefCoreInner = "失败：目标单元格不属于当前底稿。"
        Exit Function
    End If
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(targetPath) Then
        InsertCrossRefCoreInner = "失败：目标底稿不存在：" & targetPath
        Exit Function
    End If
    ' V7：底稿文件名含 # 时链接地址会被 Excel 截断，复制之前拒绝
    If InStr(fso.GetFileName(targetPath), "#") > 0 Then
        InsertCrossRefCoreInner = "失败：以下文件名含有 #，Excel 超链接无法正确保存，请重命名后再插入：" & fso.GetFileName(targetPath)
        Exit Function
    End If
    If StrComp(targetPath, wb.FullName, vbTextCompare) = 0 Then
        InsertCrossRefCoreInner = "失败：不能引用当前底稿自身。"
        Exit Function
    End If
    Dim attachDir As String
    attachDir = wb.Path & "\" & ATTACH_FOLDER_NAME
    ' 引用模型（2.0）：不复制目标底稿——链接直指原文件（绝对地址，保存时 Excel 自行
    ' 相对化）；副本与基线改由归档侧（Re-Filing）在归档时建立/生成。台账目录由 LedgerSave 自建
    ResetHashCache

    ' 插入链接：Address=目标底稿绝对路径，SubAddress=工作表!A1
    If targetCell.Hyperlinks.Count > 0 Then targetCell.Hyperlinks(1).Delete
    Dim relAddr As String, subAddr As String, dispName As String
    relAddr = fso.GetAbsolutePathName(targetPath)
    dispName = fso.GetBaseName(targetPath) & "-" & targetSheet
    ' SubAddress 转义（oracle 复核）：统一单引号包裹（Excel 对简单表名同样合法），
    ' 表名内的单引号按 Excel 规则双写——空格/引号/括号/数字开头等全部安全
    subAddr = "'" & Replace(targetSheet, "'", "''") & "'!A1"
    targetCell.Hyperlinks.Add Anchor:=targetCell, Address:=relAddr, SubAddress:=subAddr, TextToDisplay:=dispName

    ' 归档中介契约 v1（v1.9.2）+ 共同锁短事务（v1.9.3，M6）：登记引用与台账共用同一次外层持锁
    ' （内部经可重入只加深度）；目标底稿哈希在锁外预热
    Dim regNote As String, regFail As String, oneRec As Collection
    Dim srcNote As String, srcFail As String, srcOk As Boolean
    regNote = ""
    srcNote = ""
    srcOk = False
    Set oneRec = New Collection
    oneRec.Add Array(targetCell, targetPath, fso.GetFileName(targetPath), dispName, "")   ' arch 预填预期副本名，归档时校正
    If fso.FileExists(targetPath) Then HashFileCached targetPath                          ' 锁外预热
    Dim outerLocked As Boolean
    If Not EnsureFolderDeep(fso, attachDir & "\" & LEDGER_DIR) Then
        outerLocked = False
        lastBaselineError = "无法创建目录 " & attachDir & "\" & LEDGER_DIR
        Err.Clear                                         ' EnsureFolderDeep 的 Resume Next 会留下 Err，须清掉防外层误判
    Else
        outerLocked = AuditLockAcquire(fso, attachDir)
    End If
    If Not outerLocked Then
        regFail = "登记引用未持久化（" & lastBaselineError & "）"
        srcFail = lastBaselineError
    Else
        On Error Resume Next
        regFail = AuditRegisterInserts(wb, fso, attachDir, oneRec)
        If Err.Number <> 0 Then
            regFail = "登记引用未持久化（" & Err.Description & "）"
            Err.Clear
        End If
        srcFail = ""
        srcOk = LedgerWriteBatch(wb, fso, attachDir, oneRec, srcFail)
        If Err.Number <> 0 Then
            srcFail = Err.Description
            Err.Clear
        End If
        On Error GoTo Fail
        AuditLockRelease fso, attachDir
    End If
    If Len(regFail) > 0 Then
        regNote = vbCrLf & "■ " & regFail & "。归档操作记录里没有本次登记；锁/占用解除后可重新插入补登记。"
    End If
    If Not srcOk Then
        srcNote = vbCrLf & "■ 源文件台账未写入（" & srcFail & "）。归档程序 Re-Filing 核对源文件时会缺这条记录。"
    End If

    Dim msg As String
    msg = "底稿引用已插入：" & vbCrLf & _
          "  显示名：" & dispName & vbCrLf & _
          "  指向：" & relAddr & vbCrLf & _
          "  工作表：" & targetSheet & vbCrLf & _
          "点击链接即打开原目标底稿并跳转到该工作表（未复制任何文件；源已登记进源文件台账，" & _
          "归档时 Re-Filing 统一复制并改写为相对地址）。" & regNote & srcNote
    InsertCrossRefCoreInner = msg
    Exit Function
Fail:
    InsertCrossRefCoreInner = "失败：插入底稿引用未完成 - " & Err.Description
End Function

'============================ 5b. 归档（Re-Filing，v1.8.0）======================
' 分工（维护者 2026-11-30 定）：AttachLink 负责插入附件与附件管理，归档附件由合作者的 Re-Filing 承担。
' 安装器把它一并装到 %LOCALAPPDATA%\Programs\AttachLink\Re-Filing\（用户级：它的自更新要往自己的目录
' 写新 exe，所以不进提权的 Program Files）。这里只做一件事：从右键把它拉起来、指向当前底稿所在目录。
' Re-Filing v0.1.0 的 main() 还不读命令行参数（已请合作者补上）：现在把目录作为第一个参数传过去，
' 并在提示里给出目录，用户在它的「选择文件夹」里选同一个目录即可；对方加上参数后这里无需再改。
' 它的自更新不清理旧文件，目录里可能并存多个版本：按文件名里的版本号取最高的一个。

' Re-Filing 的安装目录
Private Function ReFilingDir() As String
    ReFilingDir = Environ$("LOCALAPPDATA") & "\Programs\AttachLink\Re-Filing"
End Function

' 版本比较键：把文件名里的各组数字逐组补零到 4 位后用点连接（Re-Filing_v0.1.10.exe → 0000.0001.0010），
' 按字符串比较即为版本先后；没有数字的排最前（带版本号的优先）
Private Function VersionKey(ByVal fName As String) As String
    Dim i As Long, ch As String, digits As String, out As String
    For i = 1 To Len(fName) + 1
        If i <= Len(fName) Then ch = Mid$(fName, i, 1) Else ch = ""
        If ch >= "0" And ch <= "9" Then
            digits = digits & ch
        ElseIf Len(digits) > 0 Then
            If Len(digits) < 4 Then digits = String$(4 - Len(digits), "0") & digits
            out = out & "." & digits
            digits = ""
        End If
    Next i
    If Len(out) = 0 Then
        VersionKey = "-"                             ' "-" 小于任何数字键：不带版本号的文件，只在目录里没有带版本号的时才会被选中
    Else
        VersionKey = Mid$(out, 2)
    End If
End Function

' 已安装的 Re-Filing 可执行文件（目录里版本最高的 Re-Filing*.exe）；没装返回 ""。
' inDir 仅供测试指定目录，默认用安装目录。只读目录、不启动任何程序
Public Function AttachLink_ReFilingExe(Optional ByVal inDir As String = "") As String
    On Error GoTo Fail
    Dim fso As Object, d As Object, f As Object, bestKey As String, k As String
    If Len(inDir) = 0 Then inDir = ReFilingDir()
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(inDir) Then Exit Function
    Set d = fso.GetFolder(inDir)
    bestKey = ""
    For Each f In d.Files
        If InStr(1, f.Name, "Re-Filing", vbTextCompare) = 1 Then
            If StrComp(fso.GetExtensionName(f.Name), "exe", vbTextCompare) = 0 Then
                k = VersionKey(f.Name)
                If StrComp(k, bestKey, vbTextCompare) > 0 Then
                    bestKey = k
                    AttachLink_ReFilingExe = f.Path
                End If
            End If
        End If
    Next f
    Exit Function
Fail:
    AttachLink_ReFilingExe = ""
End Function

' 交给 Re-Filing 的命令行（"…\Re-Filing_vX.exe" "目录"）：只拼字符串、不启动，供界面与测试共用。
' 没装 Re-Filing 返回 ""
Public Function AttachLink_ReFilingLaunchCmd(ByVal folder As String, Optional ByVal inDir As String = "") As String
    Dim exe As String
    exe = AttachLink_ReFilingExe(inDir)
    If Len(exe) = 0 Then
        AttachLink_ReFilingLaunchCmd = ""
    Else
        AttachLink_ReFilingLaunchCmd = """" & exe & """ """ & folder & """"
    End If
End Function

' ---- 契约 v1 §4：启动前 --version 校验（要求 0.4.1 / schema 1）----
' 宽松解析输出：首个 x.y.z 版本号 >= 要求版本，且 "schema" 后 20 字符内出现 >= 要求值的整数。
' 10 秒跑不完 / 跑不起来 / 输出不符都视为不通过（info 带原因）
Private Function ReFilingVersionOk(ByVal exe As String, ByRef info As String) As Boolean
    On Error GoTo Fail
    Dim sh As Object, ex As Object
    Set sh = CreateObject("WScript.Shell")
    Set ex = sh.Exec("""" & exe & """ --version")
    Dim t As Single
    t = Timer
    Do While ex.Status = 0
        If Timer - t > 10 Then
            On Error Resume Next
            ex.Terminate
            On Error GoTo Fail
            info = "--version 10 秒无响应"
            Exit Function
        End If
        DoEvents
    Loop
    If ex.ExitCode <> 0 Then
        info = "--version 退出码 " & ex.ExitCode
        Exit Function
    End If
    Dim out As String
    out = ex.StdOut.ReadAll
    If Not TextHasVersionAtLeast(out, 0, 4, 1) Then
        info = "版本号低于 0.4.1 或未报告版本（输出：" & Left$(Replace(out, vbCrLf, " "), 160) & "）"
        Exit Function
    End If
    If Not TextHasSchemaAtLeast(out, 1) Then
        info = "未报告 schema 1（输出：" & Left$(Replace(out, vbCrLf, " "), 160) & "）"
        Exit Function
    End If
    ReFilingVersionOk = True
    Exit Function
Fail:
    info = "无法运行 --version（" & Err.Description & "）"
End Function

' 文本里存在 >= 指定值的 x.y.z 版本号（首个命中即判）
Private Function TextHasVersionAtLeast(ByVal text As String, ByVal maj As Long, ByVal min As Long, ByVal rev As Long) As Boolean
    Dim i As Long, j As Long, tok As String, p() As String
    i = 1
    Do While i <= Len(text)
        If Mid$(text, i, 1) Like "[0-9]" Then
            tok = ""
            j = i
            Do While j <= Len(text)
                If Mid$(text, j, 1) Like "[0-9.]" Then
                    tok = tok & Mid$(text, j, 1)
                    j = j + 1
                Else
                    Exit Do
                End If
            Loop
            p = Split(tok, ".")
            If UBound(p) >= 2 Then
                If IsNumeric(p(0)) And IsNumeric(p(1)) And IsNumeric(p(2)) Then
                    If CLng(p(0)) > maj Then TextHasVersionAtLeast = True: Exit Function
                    If CLng(p(0)) = maj Then
                        If CLng(p(1)) > min Then TextHasVersionAtLeast = True: Exit Function
                        If CLng(p(1)) = min Then
                            If CLng(p(2)) >= rev Then TextHasVersionAtLeast = True: Exit Function
                        End If
                    End If
                End If
            End If
            i = j
        Else
            i = i + 1
        End If
    Loop
End Function

' 文本里 "schema" 后 20 字符内出现 >= 指定值的整数
Private Function TextHasSchemaAtLeast(ByVal text As String, ByVal minSchema As Long) As Boolean
    Dim pos As Long, j As Long, num As String
    pos = InStr(1, text, "schema", vbTextCompare)
    Do While pos > 0
        num = ""
        j = pos + 6
        Do While j <= Len(text) And j <= pos + 20
            If Mid$(text, j, 1) Like "[0-9]" Then
                num = num & Mid$(text, j, 1)
            ElseIf Len(num) > 0 Then
                Exit Do
            End If
            j = j + 1
        Loop
        If Len(num) > 0 Then
            If CLng(num) >= minSchema Then TextHasSchemaAtLeast = True: Exit Function
        End If
        pos = InStr(pos + 6, text, "schema", vbTextCompare)
    Loop
End Function

' 契约 v1 §5：导出目录无历史（auditlog 不存在）但台账表明存在登记引用（有 refs 的条目）→
' 报 HISTORY_HANDOFF_REQUIRED，不得新建空日志把旧引用当新 v1。返回 "" 表示可以生成本次 job
Private Function ReFilingHistoryCheck(ByVal fso As Object, ByVal attachDir As String) As String
    On Error GoTo Fail
    If fso.FileExists(AuditPath(attachDir)) Then Exit Function       ' 历史已随件到达：可交接
    Dim lp As String
    lp = LedgerPath(attachDir)
    If Not fso.FileExists(lp) Then Exit Function                     ' 无历史也无台账：全新目录
    Dim root As Object, items As Collection, it As Variant, i As Long, v As Variant
    Set root = LedgerLoad(fso, lp, attachDir)
    If root Is Nothing Then Exit Function                            ' 台账读不出：不拦（RF 侧预检会把关）
    Set items = ObjColl(root, "items")
    For i = 1 To items.Count
        CollGet items, i, v
        If VarType(v) = vbObject Then
            Set it = v
            Dim refs As Collection
            Set refs = ObjColl(it, "refs")
            If refs.Count > 0 Then
                ReFilingHistoryCheck = "HISTORY_HANDOFF_REQUIRED" & vbCrLf & _
                    "该目录没有归档操作记录（_history\" & AUDITLOG_FILE & "），但源文件台账里已有登记引用。" & vbCrLf & _
                    "按归档中介契约 §5：请先把编制期的 _history 文件夹随底稿一并带到本目录（或核对后导入），" & vbCrLf & _
                    "再执行归档——不能新建空记录把旧引用当新 v1。"
                Exit Function
            End If
        End If
    Next i
    Exit Function
Fail:
    ReFilingHistoryCheck = ""                                        ' 检查自身出错不拦归档（RF 预检兜底）
End Function

' 契约 v1 §4：为当前真实目录生成不可变 RFjob_<uuid>.json（schema 1），独占创建（已存在即失败，
' 不覆盖）。root/auditlog/ledger 都是创建时真实路径；attachment_ids = 创建时从 audit 登记快照收集的
' 全部非空 attachment_id 去重排序（M2：AL 插入后立即建 job 也有显式快照，RF 不再靠秒级时间猜顺序；
' 无 ID 时为合法 []）；doc_map=[] 表示无用户确认映射（不按相似文件名猜测）。成功返回 job 完整路径
Private Function ReFilingCreateJob(ByVal fso As Object, ByVal rootDir As String, ByVal attachDir As String, _
                                   ByRef errText As String) As String
    On Error GoTo Fail
    Dim histDir As String
    histDir = attachDir & "\" & LEDGER_DIR
    If Not EnsureFolderDeep(fso, histDir) Then
        errText = "无法创建目录 " & histDir
        Err.Clear
        Exit Function
    End If
    Dim jobId As String, p As String
    jobId = NewUuid()
    p = histDir & "\RFjob_" & jobId & ".json"
    ' M2：从当前 audit 登记快照收集全部非空 attachment_id（去重排序）写入 job，形成显式快照。
    ' 快照读不出（status=2）失败关闭：不生成「空快照」job 让 RF 按空名单执行
    Dim st As Long, snap As Object
    Set snap = AuditLoadEx(fso, attachDir, st)
    If st = 2 Then
        errText = "读取归档操作记录失败（" & lastBaselineError & "），未生成归档任务"
        Exit Function
    End If
    Dim ids As Object, kk As Variant, id0 As String
    Set ids = CreateObject("Scripting.Dictionary")
    For Each kk In snap.Keys
        If Left$(CStr(kk), 3) = "@m:" Then
            id0 = LCase$(AuditIdOfGroup(snap(CStr(kk))))
            If Len(id0) > 0 Then
                If Not ids.Exists(id0) Then ids.Add id0, 1
            End If
        End If
    Next kk
    Dim arr() As String, nId As Long
    nId = ids.Count
    If nId > 0 Then
        ReDim arr(0 To nId - 1)
        Dim iId As Long
        For Each kk In ids.Keys
            arr(iId) = CStr(kk)
            iId = iId + 1
        Next kk
        Dim a As Long, b As Long, tmp As String            ' 插入排序（去重后集合小，从简）
        For a = 1 To nId - 1
            tmp = arr(a)
            b = a - 1
            Do While b >= 0
                If StrComp(arr(b), tmp, vbBinaryCompare) <= 0 Then Exit Do
                arr(b + 1) = arr(b)
                b = b - 1
            Loop
            arr(b + 1) = tmp
        Next a
    End If
    Dim idsJson As String
    idsJson = "["
    If nId > 0 Then
        Dim jId As Long
        For jId = 0 To nId - 1
            If jId > 0 Then idsJson = idsJson & ", "
            idsJson = idsJson & JStr(arr(jId))
        Next jId
    End If
    idsJson = idsJson & "]"
    ' 独占占位：不可变任务请求，同名（理论上 UUID 不会撞）已存在即失败，绝不覆盖
    Dim ts As Object
    Set ts = fso.CreateTextFile(p, False, False)
    ts.Close
    Dim text As String
    text = "{" & vbCrLf & _
        "  ""schema"": 1," & vbCrLf & _
        "  ""job_id"": " & JStr(jobId) & "," & vbCrLf & _
        "  ""stage"": ""inserted""," & vbCrLf & _
        "  ""root"": " & JStr(rootDir) & "," & vbCrLf & _
        "  ""auditlog"": " & JStr(AuditPath(attachDir)) & "," & vbCrLf & _
        "  ""ledger"": " & JStr(LedgerPath(attachDir)) & "," & vbCrLf & _
        "  ""attachment_ids"": " & idsJson & "," & vbCrLf & _
        "  ""doc_map"": []," & vbCrLf & _
        "  ""created_by"": " & JStr("AttachLink v" & ATTACHLINK_VERSION) & vbCrLf & _
        "}"
    Dim n As Long, bytes() As Byte
    bytes = Utf8Bytes(text)
    n = FreeFile
    Open p For Binary Access Write As #n
    Put #n, 1, bytes
    Close #n
    ReFilingCreateJob = p
    Exit Function
Fail:
    errText = Err.Description
End Function

' 右键「归档（Re-Filing）」：契约 v1（v1.9.2）——先 --version 校验（0.4.1/schema 1），
' 只为当前真实目录生成不可变 RFjob 并以 --job 传入；校验不过可经用户确认退到目录参数人工模式
' （契约 §4：目录参数保留人工独立模式，不视为对接成功）
Public Sub AttachLink_ArchiveWithReFiling()
    On Error GoTo Fail
    Dim wb As Object, folder As String, exe As String
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    If Len(wb.Path) = 0 Then
        MsgBox "当前底稿尚未保存，无法确定要归档的目录。请先保存底稿（Ctrl+S）。", vbExclamation, "AttachLink 归档"
        Exit Sub
    End If
    folder = wb.Path
    exe = AttachLink_ReFilingExe()
    If Len(exe) = 0 Then
        MsgBox "没有找到 Re-Filing。它应安装在：" & vbCrLf & ReFilingDir() & vbCrLf & vbCrLf & _
               "请重新运行 AttachLink 安装器的「一键安装」，它会一并安装 Re-Filing。", vbExclamation, "AttachLink 归档"
        Exit Sub
    End If
    If IsWpsHost() Then
        ' WPS 的宏安全拦截子进程创建：不能从宏启动外部程序，指路给开始菜单（契约 v1 §7：WPS 只给路径）
        MsgBox "请从开始菜单打开「AttachLink 归档（Re-Filing）」，然后在它的「选择文件夹」里选择：" & vbCrLf & folder, _
               vbInformation, "AttachLink 归档"
        Exit Sub
    End If
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim verInfo As String
    If Not ReFilingVersionOk(exe, verInfo) Then
        If MsgBox("Re-Filing 契约校验未通过（" & verInfo & "）。" & vbCrLf & vbCrLf & _
                  "按归档中介契约需要 Re-Filing 0.4.1（schema 1）才能生成任务对接。" & vbCrLf & _
                  "「是」= 仍以目录参数人工模式启动（不视为对接成功）　「否」= 取消", _
                  vbYesNo + vbExclamation, "AttachLink 归档") <> vbYes Then Exit Sub
        CreateObject("WScript.Shell").Run """" & exe & """ """ & folder & """", 1, False
        MsgBox "已以人工模式启动 Re-Filing（目录已作为参数传入，未走契约任务对接）。" & vbCrLf & _
               "请升级 Re-Filing 到 0.4.1 以上以获得登记引用接续。", vbInformation, "AttachLink 归档"
        Exit Sub
    End If
    Dim attachDir As String
    attachDir = folder & "\" & ATTACH_FOLDER_NAME
    Dim histErr As String
    histErr = ReFilingHistoryCheck(fso, attachDir)
    If Len(histErr) > 0 Then
        MsgBox histErr, vbCritical, "AttachLink 归档"
        Exit Sub
    End If
    Dim jobPath As String, jobErr As String
    jobPath = ReFilingCreateJob(fso, folder, attachDir, jobErr)
    If Len(jobPath) = 0 Then
        MsgBox "生成归档任务（RFjob）失败：" & jobErr & vbCrLf & _
               "可从开始菜单手动打开「AttachLink 归档（Re-Filing）」。", vbExclamation, "AttachLink 归档"
        Exit Sub
    End If
    CreateObject("WScript.Shell").Run """" & exe & """ --job """ & jobPath & """", 1, False
    MsgBox "已按归档中介契约生成任务（RFjob）并启动 Re-Filing：" & vbCrLf & jobPath & vbCrLf & vbCrLf & _
           "任务只描述当前真实目录；归档完成后 Re-Filing 会把「归档完成」写进同一份归档操作记录。", _
           vbInformation, "AttachLink 归档"
    Exit Sub
Fail:
    MsgBox "启动 Re-Filing 时出错：" & Err.Description & vbCrLf & _
           "可从开始菜单手动打开「AttachLink 归档（Re-Filing）」。", vbExclamation, "AttachLink 归档"
End Sub

'============================ 6. 归档迁移（批量）======================
' ■ v1.8.0 起不在右键菜单（归档交给 Re-Filing，见 5b 节）；Core 与界面包装保留，供自动化与测试。
' 场景：鼎信诺「归档」把处理后的底稿另存到新目录（如 桌面\客户名\财报底稿），
' 附件文件夹不在其处理范围。归档件中的链接仍指向账套原地址，且手工复制
' 附件夹后链接不会跟着变——归档件不自包含。
' 用法：在【归档目录】中打开任一底稿后运行，选择编制阶段的账套附件文件夹：
'   1) 把该附件文件夹整体【移动】到归档目录同级（账套不再保留副本，
'      避免双份存储；目标已有同名文件以账套原件覆盖）
'   2) 批量改写归档目录下所有 Excel 底稿的附件链接（绝对地址 -> 相对地址）
'   3) 汇总每个文件的处理结果；单个文件失败不影响其余文件
' 注意：移动后账套底稿的附件链接将失效（后续以归档目录为准；如需回溯
'       账套底稿，可用「附件断链修复」指向归档附件夹重连）
' 范围：仅处理归档目录第一层的 .xls/.xlsx/.xlsm/.xlsb（与鼎信诺归档输出一致）
Public Sub AttachLink_ArchiveMigrate()
    On Error GoTo Fail
    Dim wb As Object
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    If Len(wb.Path) = 0 Then
        MsgBox "当前底稿尚未保存。请在【归档目录】中打开任一底稿后再运行本功能。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    If InStr(1, wb.Path, "://", vbTextCompare) > 0 Then
        MsgBox "底稿位于网页路径（SharePoint/OneDrive 网页版），无法执行归档迁移。", vbExclamation, "AttachLink"
        Exit Sub
    End If

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' 源目录建议值：当前底稿中出现最多的绝对附件链接目录（即账套附件夹）
    Dim suggest As String
    suggest = SuggestAttachSource(wb, fso)

    Dim fd As Object
    Set fd = Application.FileDialog(4)
    With fd
        .Title = "选择编制阶段的「" & ATTACH_FOLDER_NAME & "」文件夹（源 = 账套中的附件文件夹）"
        If Len(suggest) > 0 Then
            .InitialFileName = suggest
        Else
            .InitialFileName = wb.Path & "\"
        End If
        If .Show <> -1 Then Exit Sub
    End With
    Dim srcDir As String
    srcDir = fd.SelectedItems(1)
    If Right$(srcDir, 1) = "\" Then srcDir = Left$(srcDir, Len(srcDir) - 1)
    ' 容错：选到账套目录（附件夹的上级）时自动进入其中的附件子文件夹
    If StrComp(fso.GetFileName(srcDir), ATTACH_FOLDER_NAME, vbTextCompare) <> 0 Then
        If fso.FolderExists(srcDir & "\" & ATTACH_FOLDER_NAME) Then
            srcDir = srcDir & "\" & ATTACH_FOLDER_NAME
        End If
    End If
    If Not fso.FolderExists(srcDir) Then
        MsgBox "源文件夹不存在：" & srcDir, vbCritical, "AttachLink"
        Exit Sub
    End If

    Dim dstDir As String
    dstDir = wb.Path & "\" & ATTACH_FOLDER_NAME

    If MsgBox("归档迁移计划（移动模式）：" & vbCrLf & vbCrLf & _
              "源（账套附件文件夹，整体移动）：" & vbCrLf & "  " & srcDir & vbCrLf & _
              "目标（归档目录同级「" & ATTACH_FOLDER_NAME & "」，同名以账套原件覆盖）：" & vbCrLf & "  " & dstDir & vbCrLf & vbCrLf & _
              "移动后：账套中的附件文件夹移除（不留副本，账套底稿链接将失效）；" & vbCrLf & _
              "归档底稿链接全部改写为相对地址，归档件自包含。" & vbCrLf & vbCrLf & _
              "「确定」开始　　「取消」退出", vbOKCancel + vbExclamation, "AttachLink") <> vbOK Then Exit Sub

    MsgBox AttachLink_ArchiveMigrateCore(srcDir), vbInformation, "AttachLink 归档迁移"
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    MsgBox "归档迁移时出错：" & Err.Description, vbCritical, "AttachLink"
End Sub

' 归档迁移核心（独立公开函数：便于自动化测试与复用）。以当前活动工作簿
' 所在目录为归档目录。返回汇总文本；失败信息也包含在返回文本中。
' O-06 重入防护包装：忙碌时直接失败返回；包装器保证任何出口都复位标志
Public Function AttachLink_ArchiveMigrateCore(ByVal srcDir As String) As String
    If coreBusy Then
        AttachLink_ArchiveMigrateCore = "失败：已有操作正在进行。"
        Exit Function
    End If
    coreBusy = True
    Err.Clear
    On Error Resume Next
    AttachLink_ArchiveMigrateCore = ArchiveMigrateCoreInner(srcDir)
    If Err.Number <> 0 Then
        AttachLink_ArchiveMigrateCore = "失败：AttachLink_ArchiveMigrateCore - " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
    coreBusy = False
End Function

Private Function ArchiveMigrateCoreInner(ByVal srcDir As String) As String
    Dim wbHost As Object
    Set wbHost = ActiveWorkbook
    If wbHost Is Nothing Then
        ArchiveMigrateCoreInner = "失败：没有活动工作簿（请在归档目录中打开任一底稿后运行）。"
        Exit Function
    End If
    If Len(wbHost.Path) = 0 Then
        ArchiveMigrateCoreInner = "失败：活动工作簿尚未保存。"
        Exit Function
    End If
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(srcDir) Then
        ArchiveMigrateCoreInner = "失败：源文件夹不存在：" & srcDir
        Exit Function
    End If

    Dim archiveRoot As String, dstDir As String
    archiveRoot = wbHost.Path
    dstDir = archiveRoot & "\" & ATTACH_FOLDER_NAME
    If Not EnsureFolder(fso, dstDir) Then
        ArchiveMigrateCoreInner = "失败：无法创建目标文件夹：" & dstDir
        Exit Function
    End If

    Dim prevEvents As Boolean, prevAlerts As Boolean, prevScreen As Boolean
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    prevScreen = Application.ScreenUpdating

    Dim errs As Collection
    Set errs = New Collection
    Dim movedCnt As Long

    On Error GoTo Fail
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False

    ' 1) 整体移动（目标已有同名文件以账套原件覆盖；单文件失败记入清单不中断；
    '    V5：移动失败的文件 rel 记入 moveFail——它们的链接不得改写，保持原样）
    Dim moveFail As Collection
    Set moveFail = New Collection
    movedCnt = MoveTreeInto(fso, srcDir, dstDir, errs, moveFail)

    ' 2) 批量改写归档目录第一层的 Excel 底稿
    Dim scanned As Long, touched As Long, rewritten As Long
    Dim f As Object, wb As Object, n As Long, opened As Boolean
    For Each f In fso.GetFolder(archiveRoot).Files
        Select Case LCase$(fso.GetExtensionName(f.Name))
            Case "xls", "xlsx", "xlsm", "xlsb"
            Case Else
                GoTo NextFile
        End Select
        If Left$(f.Name, 2) = "~$" Then GoTo NextFile
        scanned = scanned + 1
        Set wb = Nothing
        opened = False
        On Error Resume Next
        ' 已打开的（含活动工作簿）就地处理；按完整路径匹配，避免与
        ' 其他目录中的同名工作簿（如账套原件）混淆
        Set wb = WorkbookByPath(f.Path)
        If wb Is Nothing Then
            Set wb = Application.Workbooks.Open(f.Path)
            If wb Is Nothing Then
                errs.Add f.Name & "：打开失败 - " & Err.Description
                Err.Clear
                GoTo NextFile
            End If
            opened = True
        End If
        On Error GoTo FileFail
        n = RewriteAbsoluteAttachLinks(wb, fso)
        If n > 0 Then
            wb.Save
            touched = touched + 1
            rewritten = rewritten + n
        End If
        If opened Then wb.Close SaveChanges:=False
        GoTo NextFile
FileFail:
        errs.Add f.Name & "：" & Err.Description
        On Error Resume Next
        If opened And Not wb Is Nothing Then wb.Close SaveChanges:=False
        On Error GoTo 0
NextFile:
    Next f

    Application.EnableEvents = prevEvents
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen

    Dim s As String, i As Long
    s = "归档迁移完成：" & vbCrLf & _
        "· 附件已移动到 " & dstDir & "（成功 " & movedCnt & " 个文件）" & vbCrLf & _
        "· 扫描底稿 " & scanned & " 个，改写链接 " & rewritten & " 处（涉及 " & touched & " 个底稿）"
    If errs.Count > 0 Then
        s = s & vbCrLf & "· 失败/跳过 " & errs.Count & " 项："
        For i = 1 To errs.Count
            If i > 5 Then
                s = s & vbCrLf & "  ……（其余省略，共 " & errs.Count & " 项）"
                Exit For
            End If
            s = s & vbCrLf & "  " & errs(i)
        Next i
    End If
    ' V5：移动失败的文件如实单列——它们的链接保持原地址（未改写，不是断链漏报）
    If moveFail.Count > 0 Then
        s = s & vbCrLf & "· 以下文件移动失败，链接保持原样："
        For i = 1 To moveFail.Count
            If i > 10 Then
                s = s & vbCrLf & "  ……（其余省略，共 " & moveFail.Count & " 个）"
                Exit For
            End If
            s = s & vbCrLf & "  " & moveFail(i)
        Next i
    End If
    s = s & vbCrLf & vbCrLf & "建议对归档底稿运行「附件清单 / 体检」复核。"
    ArchiveMigrateCoreInner = s
    Exit Function
Fail:
    Application.EnableEvents = prevEvents
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen
    ArchiveMigrateCoreInner = "归档迁移失败（未完成）：" & Err.Description & vbCrLf & _
        "已移动文件 " & movedCnt & " 个。"
End Function

'============================ 7. 附件版本更新 =========================
' 场景：附件存在差错需要有意替换。直接覆盖会触发体检「■ 内容变更」红字
' （无法与恶意替换区分）。本功能走受控更替流程：删除旧文件、写入新文件、
' 基线版本 +1 并记录更替时间——体检显示「一致 vN」绿字，且清单「更替记录」
' 列显式备注替换动作（审计留痕）。未经本流程的替换仍红字警示。
' 用法：选中带附件链接的单元格 → 右键「附件版本更新」→ 选择新文件 → 确认。
Public Sub AttachLink_UpdateVersion()
    On Error GoTo Fail
    Dim wb As Object
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    If Len(wb.Path) = 0 Then
        MsgBox "当前底稿尚未保存，无法定位附件文件夹。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    ' V10：网页路径底稿无法定位本地附件
    If IsWebPathWorkbook(wb) Then
        MsgBox "底稿保存在网页路径（SharePoint/OneDrive 网页版），无法执行附件版本更新。" & vbCrLf & _
               "请先把底稿另存到本地磁盘或局域网共享盘后再执行。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    If TypeName(Selection) <> "Range" Then
        MsgBox "请先选中要更新版本的附件链接单元格。", vbInformation, "AttachLink"
        Exit Sub
    End If

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' 取选区中第一个附件链接（超大选区经 GetScanRange 限域，防全选冻结）
    Dim c As Object, hl As Object, target As Object, scanR As Object
    Set target = Nothing
    Set scanR = GetScanRange()
    If Not scanR Is Nothing Then
        For Each c In scanR.Cells
            For Each hl In c.Hyperlinks
                If IsAttachmentLink(hl, fso, wb.Path) Then Set target = hl: Exit For
            Next hl
            If Not target Is Nothing Then Exit For
        Next c
    End If
    If target Is Nothing Then
        MsgBox "选区内未发现附件链接。请选中要更新版本的附件链接单元格。", vbInformation, "AttachLink"
        Exit Sub
    End If

    Dim attachDir As String, fullPath As String, fName As String
    attachDir = fso.GetAbsolutePathName(wb.Path & "\" & ATTACH_FOLDER_NAME)
    ' O-03：规范化 + 附件夹边界判定（前缀匹配会把「附件\..\x」误判为夹内）
    fullPath = fso.GetAbsolutePathName(ResolveLinkPath(fso, wb.Path, target.Address))
    fName = fso.GetFileName(fullPath)
    If Not IsSubPathOf(fullPath, attachDir) Or StrComp(fullPath, attachDir, vbTextCompare) = 0 Then
        MsgBox "该链接指向本底稿附件文件夹之外（可能是归档前的指回链接），请先用右键「归档（Re-Filing）」完成归档，或用「附件断链修复」。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    If Not fso.FileExists(fullPath) Then
        If fso.FolderExists(fullPath) Then
            MsgBox "「附件版本更新」暂不支持文件夹引用。" & vbCrLf & _
                   "如需更换文件夹内容：清除该链接后删除附件夹内的旧文件夹，重新「插入文件夹引用」；" & vbCrLf & _
                   "归档后夹内文件会由体检重新登记（记录只追加，旧条目保留在 _history\" & AUDITLOG_FILE & "）。", vbInformation, "AttachLink"
        Else
            MsgBox "附件文件不存在（断链）：请先用「附件断链修复」恢复后再更新版本。", vbExclamation, "AttachLink"
        End If
        Exit Sub
    End If

    ' 归档操作记录必须已登记这个附件（版本号与历史来自流水）；不可读如实拒绝，不得静默
    Dim base As Object, key As Variant, meta() As String
    Dim baseStatus As Long
    Set base = AuditLoadEx(fso, attachDir, baseStatus)
    If baseStatus = 2 Then
        MsgBox "归档操作记录无法读取（" & lastBaselineError & "），无法执行版本更新。" & vbCrLf & _
               "请关闭占用附件夹内 _history\" & AUDITLOG_FILE & " 的程序后重试。", vbCritical, "AttachLink"
        Exit Sub
    End If
    key = AuditKeyOf(fso, fullPath, attachDir)
    If Not base.Exists(key) Then
        MsgBox "该附件尚未登记。请先运行「附件清单 / 体检」登记，再进行版本更新。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    If SnapConflict(base, key) Then
        MsgBox "归档操作记录里这个附件同一版本出现了两个不同的内容标记（版本冲突），请先人工核对 _history\" & AUDITLOG_FILE & "。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    meta = Split(base(key), "|", 7)
    ' meta: 0=哈希 1=版本 2=登记时间 3=更新时间 4=冲突标记 5=备注 6=来源（AuditLoadEx 的快照格式）
    If SnapVer(base, key) < 1 Then meta(1) = "1"

    ' 选择新文件
    Dim fd As Object
    Set fd = Application.FileDialog(3)
    With fd
        .Title = "选择替换「" & fName & "」的新版本文件（v" & (CLng(meta(1)) + 1) & "）"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "所有文件", "*.*"
        .InitialFileName = attachDir & "\"
        If .Show <> -1 Then Exit Sub
    End With
    Dim newPath As String
    newPath = fd.SelectedItems(1)
    If StrComp(newPath, fullPath, vbTextCompare) = 0 Then
        MsgBox "选择的还是当前附件本身，无需更替。", vbInformation, "AttachLink"
        Exit Sub
    End If

    ' 内容相同无需更替
    Dim hNew As String
    hNew = Sha256File(newPath)
    If Len(hNew) = 0 Then
        MsgBox "新文件 SHA-256 校验不可用（读取失败），已取消。", vbExclamation, "AttachLink"
        Exit Sub
    End If
    If StrComp(hNew, meta(0), vbTextCompare) = 0 Then
        MsgBox "新文件与当前版本（v" & meta(1) & "）内容完全相同，无需更替。", vbInformation, "AttachLink"
        Exit Sub
    End If

    If MsgBox("附件版本更替确认：" & vbCrLf & vbCrLf & _
              "附件：" & fName & vbCrLf & _
              "版本：v" & meta(1) & " → v" & (CLng(meta(1)) + 1) & vbCrLf & _
              "旧版本文件将被【替换】（更替动作将记入体检清单与归档操作记录，可留痕追溯）。" & vbCrLf & vbCrLf & _
              "「是」执行更替　　「否」取消", vbYesNo + vbExclamation, "AttachLink 附件版本更新") <> vbYes Then Exit Sub

    ' N-07：文件更替与基线更新收敛到 Core（可自动化直调、可失败注入测试）；
    ' Core 内部任何失败路径下原附件与基线均保持不变
    Dim coreMsg As String
    coreMsg = AttachLink_UpdateVersionCore(fullPath, newPath)
    If Left$(coreMsg, 2) = "失败" Then
        MsgBox coreMsg, vbCritical, "AttachLink"
    Else
        MsgBox coreMsg, vbInformation, "AttachLink"
    End If
    Exit Sub
Fail:
    MsgBox "附件版本更新时出错（文件可能被占用，请关闭相关程序后重试；归档操作记录未被修改）：" & Err.Description, vbCritical, "AttachLink"
End Sub

' N-07：附件版本更替核心（无对话框，供 UI 与自动化直调共用）。
' 更替走「newPath → 同目录临时文件 → ReplaceFileSafely 备份替换」（旧版 Delete+Copy
' 在中途失败时原文件已删：复制被占用/被截获即两失）；临时副本先与源哈希比对（N-06
' 同款防截获），全部成功后才写基线。返回结果消息；以「失败」开头表示未执行更替，
' 此时原附件字节与基线均未变动。
' V3：忙碌保护——体检进行中发起版本更新会把文件换成新内容、体检结束再用内存里
' 的旧字典回写基线（二次体检误报「■ 内容变更」）。与六 Core 同款包装（含 V2 出错
' 兜底）。已知限制：落盘前重读磁盘基线合并不做（跨进程基线无锁属已知限制，
' 同进程并发已由 coreBusy 排除；本批范围之外）。
Public Function AttachLink_UpdateVersionCore(ByVal fullPath As String, ByVal newPath As String) As String
    If coreBusy Then
        AttachLink_UpdateVersionCore = "失败：已有操作正在进行。"
        Exit Function
    End If
    coreBusy = True
    Err.Clear
    On Error Resume Next
    AttachLink_UpdateVersionCore = UpdateVersionCoreInner(fullPath, newPath)
    If Err.Number <> 0 Then
        AttachLink_UpdateVersionCore = "失败：AttachLink_UpdateVersionCore - " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
    coreBusy = False
End Function

Private Function UpdateVersionCoreInner(ByVal fullPath As String, ByVal newPath As String) As String
    On Error GoTo Fail
    Dim wb As Object
    Set wb = ActiveWorkbook
    If wb Is Nothing Then
        UpdateVersionCoreInner = "失败：没有活动工作簿。"
        Exit Function
    End If
    If Len(wb.Path) = 0 Then
        UpdateVersionCoreInner = "失败：底稿尚未保存。"
        Exit Function
    End If
    ' V10：网页路径底稿（SharePoint/OneDrive）下无法定位本地附件
    If IsWebPathWorkbook(wb) Then
        UpdateVersionCoreInner = "失败：底稿保存在网页路径（SharePoint/OneDrive 网页版），无法执行附件版本更新。请先把底稿另存到本地磁盘或局域网共享盘。"
        Exit Function
    End If
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim attachDir As String
    attachDir = fso.GetAbsolutePathName(wb.Path & "\" & ATTACH_FOLDER_NAME)
    fullPath = fso.GetAbsolutePathName(fullPath)
    ' O-03：入口统一规范化 + 附件夹边界判定
    If Not IsSubPathOf(fullPath, attachDir) Or StrComp(fullPath, attachDir, vbTextCompare) = 0 Then
        UpdateVersionCoreInner = "失败：附件路径不在本底稿附件文件夹内（可能是归档前的指回链接），请先用右键「归档（Re-Filing）」完成归档，或用「附件断链修复」。"
        Exit Function
    End If
    If Not fso.FileExists(fullPath) Then
        UpdateVersionCoreInner = "失败：附件文件不存在（断链），请先用「附件断链修复」恢复后再更新版本。"
        Exit Function
    End If
    If Not fso.FileExists(newPath) Then
        UpdateVersionCoreInner = "失败：新版本文件不存在：" & newPath
        Exit Function
    End If
    ' 归档操作记录必须已登记（版本号与历史来自流水）；不可读如实拒绝，不得静默
    Dim base As Object, key As Variant, meta() As String
    Dim baseStatus As Long
    Set base = AuditLoadEx(fso, attachDir, baseStatus)
    If baseStatus = 2 Then
        UpdateVersionCoreInner = "失败：归档操作记录无法读取（" & lastBaselineError & "），无法执行版本更新。" & vbCrLf & _
                   "请关闭占用附件夹内 _history\" & AUDITLOG_FILE & " 的程序后重试。"
        Exit Function
    End If
    key = AuditKeyOf(fso, fullPath, attachDir)
    If Not base.Exists(key) Then
        UpdateVersionCoreInner = "失败：该附件尚未登记。请先运行「附件清单 / 体检」登记，再进行版本更新。"
        Exit Function
    End If
    If SnapConflict(base, key) Then
        UpdateVersionCoreInner = "失败：归档操作记录里这个附件同一版本出现了两个不同的内容标记（版本冲突），请先人工核对 _history\" & AUDITLOG_FILE & "。"
        Exit Function
    End If
    meta = Split(base(key), "|", 7)
    ' meta: 0=哈希 1=版本 2=登记时间 3=更新时间 4=冲突标记 5=备注 6=来源（AuditLoadEx 的快照格式）
    If CLng(Val(meta(1))) < 1 Then meta(1) = "1"
    If StrComp(fso.GetAbsolutePathName(newPath), fullPath, vbTextCompare) = 0 Then
        UpdateVersionCoreInner = "失败：选择的还是当前附件本身，无需更替。"
        Exit Function
    End If
    ' 内容相同无需更替
    Dim hNew As String
    hNew = Sha256File(newPath)
    If Len(hNew) = 0 Then
        UpdateVersionCoreInner = "失败：新文件 SHA-256 校验不可用（读取失败），已取消，原附件与归档操作记录均未改动。"
        Exit Function
    End If
    If StrComp(hNew, meta(0), vbTextCompare) = 0 Then
        UpdateVersionCoreInner = "新文件与当前版本（v" & meta(1) & "）内容完全相同，无需更替。"
        Exit Function
    End If

    ' 文件操作全部成功后才写基线（避免中途失败造成状态不一致）
    Dim tmpPath As String, hTmp As String
    tmpPath = attachDir & "\" & fso.GetFileName(newPath) & ".updtmp"
    On Error Resume Next
    If fso.FileExists(tmpPath) Then fso.DeleteFile tmpPath, True
    Err.Clear
    fso.CopyFile newPath, tmpPath, False
    If Err.Number <> 0 Then
        UpdateVersionCoreInner = "失败：新版本文件读取/复制失败（" & Err.Description & "），已取消，原附件与归档操作记录均未改动。"
        On Error Resume Next
        fso.DeleteFile tmpPath, True
        Err.Clear
        Exit Function
    End If
    ' N-06 同款：临时副本先与源哈希比对，防复制截断/被截获
    hTmp = Sha256File(tmpPath)
    If Len(hTmp) = 0 Or StrComp(hTmp, hNew, vbTextCompare) <> 0 Then
        UpdateVersionCoreInner = "失败：新版本文件读取校验不一致，已取消，原附件与归档操作记录均未改动。"
        On Error Resume Next
        fso.DeleteFile tmpPath, True
        Err.Clear
        Exit Function
    End If
    On Error GoTo Fail
    If Not ReplaceFileSafely(fso, tmpPath, fullPath) Then
        ' 清理临时副本，不留半截文件（与 ReplaceFileSafely 的 tmp 契约一致）
        On Error Resume Next
        fso.DeleteFile tmpPath, True
        Err.Clear
        UpdateVersionCoreInner = "失败：替换旧版本失败（" & lastBaselineError & "），原附件与归档操作记录均未改动。"
        Exit Function
    End If

    ' 文件已替换 → 追加「受控替换」事件（规格第五节：old = 上一版哈希、new = 新哈希、ver 按哈希接力 +1、note 注明来源）
    Dim cellRef As String, dispText As String, archText As String
    archText = AuditArchTextOf(fso, fullPath, attachDir)
    AuditFirstLinkCell wb, fso, fullPath, cellRef, dispText           ' 尽力而为：找不到链接就写空串
    If Not AuditAppend(base, fso, attachDir, key, archText, "受控替换", hNew, meta(0), NOTE_VERSION_UPDATE, _
                       cellRef, dispText, AuditSrcOf(AuditLedgerItems(fso, attachDir), archText)) Then
        ' 文件已替换但流水写失败：必须明说（体检将显示「■ 内容变更」），不得静默
        UpdateVersionCoreInner = "附件文件已替换为 v" & (CLng(meta(1)) + 1) & "，但归档操作记录写入失败：" & lastBaselineError & vbCrLf & _
                   "体检将显示「■ 内容变更」。请检查附件夹内 _history\" & AUDITLOG_FILE & " 后重新运行「附件清单 / 体检」。"
        Exit Function
    End If

    UpdateVersionCoreInner = "附件版本更新完成：" & fso.GetFileName(fullPath) & " 已更替为 v" & SnapVer(base, key) & "。" & vbCrLf & _
           "链接地址不变（同名替换）。建议重新运行「附件清单 / 体检」核对。"
    Exit Function
Fail:
    UpdateVersionCoreInner = "失败：附件版本更新时出错（文件可能被占用，请关闭相关程序后重试；归档操作记录未被修改）：" & Err.Description
End Function

'============================ 自检 ====================================
' 构建脚本用：确认模块可以编译
Public Function AttachLink_SelfTest() As Boolean
    AttachLink_SelfTest = (Len(ATTACH_FOLDER_NAME) > 0) And (Len(AUDITLOG_FILE) > 0) And (Len(ATTACHLINK_VERSION) > 0)
End Function

' 版本探针：供安装器/看门狗日志经 Application.Run 查询（与 ATTACHLINK_VERSION 常量同源）。
' 注意函数名不能叫 AttachLink_Version——VBA 标识符大小写不敏感，会与常量重名（实测踩坑）
Public Function AttachLink_GetVersion() As String
    AttachLink_GetVersion = ATTACHLINK_VERSION
End Function

'====================== 内容基线（SHA-256）辅助 ======================
' v1.6.0（R4）首选 advapi32 CAPI 原生 SHA-256：真实 WPS/Excel 实测约 300~350 MB/s
' （1.5.1 的 WPS 纯 VBA 路径实测仅 0.21 MB/s：插入 1MB 4.7s / 5MB 23.3s / 20MB 94s，
' 底稿引用 10MB 48.8s，体检 50MB 约 4 分钟，登记哈希成了主耗时）。CAPI 为系统原生
' 组件、无子进程（WPS 拦截 WScript.Shell/VBA.Shell 子进程创建，certutil 在 WPS 不可用），
' Excel 64 位与 WPS（#Else 分支）均编译运行通过，哈希与 Get-FileHash/标准向量一致。
' 回退路径：CAPI 返回空时按宿主分派——WPS 纯 VBA → certutil；Excel certutil → 纯 VBA
' （纯 VBA 含 50MB 护栏）。certutil 单文件约 150ms（Excel）进程开销，纯 VBA 仅兜底。
Private Function Sha256File(ByVal filePath As String) As String
    ' v1.6.0 分派：先 CAPI；空结果走原宿主回退链（宿主误判/环境异常时兜底，oracle 建议）
    hashComputeCount = hashComputeCount + 1   ' 真实计算计数（缓存命中不经过本函数）
    Dim h As String
    h = Sha256CAPI(filePath)
    If Len(h) > 0 Then
        Sha256File = h
        Exit Function
    End If
    If IsWpsHost() Then
        h = Sha256VBA(filePath)
        If Len(h) = 0 Then h = Sha256Certutil(filePath)
    Else
        h = Sha256Certutil(filePath)
        If Len(h) = 0 Then h = Sha256VBA(filePath)
    End If
    Sha256File = h
End Function

' ---- 单次运行哈希缓存（T14 去重基础）：同一 Core 运行内同一文件只真实计算一次 ----
Private Sub ResetHashCache()
    Set hashCache = CreateObject("Scripting.Dictionary")
End Sub

' 带缓存的哈希：命中直接返回；未命中真实计算并缓存（含失败结果空串，同次运行不重复尝试）
Private Function HashFileCached(ByVal filePath As String) As String
    If hashCache Is Nothing Then ResetHashCache
    Dim k As String
    k = LCase$(filePath)
    If hashCache.Exists(k) Then
        HashFileCached = hashCache(k)
    Else
        HashFileCached = Sha256File(filePath)
        hashCache(k) = HashFileCached
    End If
End Function

' 已知内容的文件直接写入缓存（复制落盘后立即登记，内容=源，无需重算）
Private Sub CacheHash(ByVal filePath As String, ByVal h As String)
    If Len(h) = 0 Then Exit Sub
    If hashCache Is Nothing Then ResetHashCache
    hashCache(LCase$(filePath)) = h
End Sub

' 诊断：本进程内 Sha256File 真实计算次数（缓存命中不计）
Public Function AttachLink_GetHashCount() As Long
    AttachLink_GetHashCount = hashComputeCount
End Function

' 诊断：清零真实计算计数（测试用）
Public Function AttachLink_ResetHashCount() As Long
    hashComputeCount = 0
    AttachLink_ResetHashCount = 0
End Function

' 测试/诊断入口（R4，不含对话框）：按指定引擎计算文件 SHA-256（小写十六进制或 ""）。
' engine：0 = 生产分派（等同 Sha256File，计入 hashComputeCount）；1 = 仅 CAPI；
' 2 = 仅 certutil；3 = 仅纯 VBA。1~3 直调对应引擎，不改计数、不走缓存。
Public Function AttachLink_HashEngine(ByVal filePath As String, ByVal engine As Long) As String
    Select Case engine
        Case 1
            AttachLink_HashEngine = Sha256CAPI(filePath)
        Case 2
            AttachLink_HashEngine = Sha256Certutil(filePath)
        Case 3
            AttachLink_HashEngine = Sha256VBA(filePath)
        Case Else
            AttachLink_HashEngine = Sha256File(filePath)
    End Select
End Function

' 测试/诊断入口（R4，不含对话框）：哈希引擎会话状态。
' 返回形如 "capi=1;win64=0"（capi：0 未自检 / 1 可用 / -1 不可用；win64：条件编译 0/1）
Public Function AttachLink_HashEngineState() As String
#If Win64 Then
    AttachLink_HashEngineState = "capi=" & capiState & ";win64=1"
#Else
    AttachLink_HashEngineState = "capi=" & capiState & ";win64=0"
#End If
End Function

' 测试钩子（仅测试使用，已登记编译探针）：设置本会话的 CAPI 引擎状态并返回设置前的值。
' newState：-1 = 视为「自检失败」（Sha256File 的生产分派改走回退链）；0 = 视为「尚未自检」（下次使用重新自检）；
' 其它值一律忽略——尤其不允许直接置成 1（可用），那会跳过自检、在 CAPI 真有问题的机器上产出错误哈希。
' 用于回归「CAPI 不可用时仍能经回退链得到正确哈希」；不读写任何文件，最坏后果是本会话哈希变慢。
Public Function AttachLink_TestCapiState(ByVal newState As Long) As Long
    AttachLink_TestCapiState = capiState
    ' 只接受 -1 与 0：不允许把状态直接置成 1——那会跳过自检，在 CAPI 真有问题的机器上产出错误哈希
    If newState = -1 Then
        capiState = -1
    ElseIf newState = 0 Then
        capiState = 0
    End If
End Function

' ---- T14 进度助手：状态栏 + DoEvents（WPS 不支持状态栏时静默跳过，不得出错）----
' 注意：本助手的 Resume Next 会吞掉 DoEvents 期间产生的 Err 18（用户 Esc），
' 必须检出并透传给调用方的错误分支，否则取消会失效
Private Sub Progress(ByVal msg As String)
    progressCount = progressCount + 1
    On Error Resume Next
    Application.StatusBar = msg
    DoEvents
    ' O-06 Err 卫生：DoEvents 期间产生的 Err 18（用户 Esc）必须检出并透传；
    ' 其它无关错误（宿主状态栏副作用等）清掉，不得冒泡成假失败
    If Err.Number = 18 Then
        Err.Clear
        On Error GoTo 0
        Err.Raise 18
    ElseIf Err.Number <> 0 Then
        Err.Clear
    End If
End Sub

' 诊断：进度助手真实刷新次数（测试用）
Public Function AttachLink_GetProgressCount() As Long
    AttachLink_GetProgressCount = progressCount
End Function

' 诊断：清零进度计数（测试用）
Public Function AttachLink_ResetProgressCount() As Long
    progressCount = 0
    AttachLink_ResetProgressCount = 0
End Function

' 测试钩子（仅测试脚本使用）：n>0 时接下来 n 次「改指链接地址」不真正赋值、
' 按失败处理（TryRepoint 内逐次消耗）。本机 Excel 实测受保护工作表上
' Hyperlink.Address 赋值不抛错，T8/A4 的失败可见性链路借此端到端演练。
Public Sub AttachLink_TestRepointFail(ByVal n As Long)
    testRepointFail = n
End Sub

' 测试钩子（仅测试脚本使用）：n>0 时 CheckFolderBaseline 第 n 次进入时按用户取消处理
' （Err.Raise 18，演练 O-06 嵌套取消透传链路）。生产路径恒为 0。
Public Sub AttachLink_TestCancelInFolder(ByVal n As Long)
    testCancelInFolder = n
End Sub

' 测试钩子（仅测试脚本使用）：置位重入演练标志——InsertCore 运行期间再调
' InsertCrossRefCore，必须被重入防护拦截；拦截结果经 AttachLink_TestReentrySeen 读取。
Public Sub AttachLink_TestReentryProbe()
    testReentryProbe = True
End Sub

' 测试钩子（仅测试脚本使用）：一次性读取重入演练的拦截结果（读取后即清空，
' 避免跨测试组残留造成假断言；未演练时返回 ""）。
Public Function AttachLink_TestReentrySeen() As String
    AttachLink_TestReentrySeen = testReentrySeen
    testReentrySeen = ""
End Function

' 测试钩子（仅测试脚本使用）：n>0 时 InsertCoreInner 开头抛未处理错误，
' 验证包装器出错兜底（忙碌标志复位 + 「失败：<过程名> - <原因>」）。生产恒 0。
Public Sub AttachLink_TestThrowAtInsert(ByVal n As Long)
    testThrowAtInsert = n
End Sub

' 测试钩子（仅测试脚本使用；v1.9.1 起已无消费者，保留只为编译探针清单仍能调用）：n>0 时原本表示
' 插入即复制时代的归档复制在完成后向源文件追加字节。生产路径恒为 0。
' 追加字节（源大小变化），验证 V11b 复制后校验以目标实际哈希登记。生产恒 0。
Public Sub AttachLink_TestGrowAfterCopy(ByVal n As Long)
    testGrowAfterCopy = n
End Sub

' 测试钩子（仅测试脚本使用）：V10 网页路径闸的可测入口——对给定路径文本返回
' 闸文案（"" = 可通过）。四个 Core 的闸都经 WebPathGateText/IsWebPathWorkbook。
Public Function AttachLink_TestWebPathGate(ByVal pathText As String) As String
    AttachLink_TestWebPathGate = WebPathGateText(pathText)
End Function

' 写入失败附注（N-01：按失败原因区分措辞，不得张冠李戴）——
'   锁被占用 → 说明 RFsync.lock 由系统句柄互斥（持有进程退出即自动释放），下次体检补登记
'   读取失败 → 检查 _history 目录占用（本次未写入新登记）
'   其它（权限/写入失败）→ 检查写权限，下次体检会重新登记
Private Function AuditPersistNote(ByVal errText As String) As String
    If InStr(errText, AUDITLOCK_FILE) > 0 Or InStr(errText, "锁") > 0 Then
        AuditPersistNote = "归档操作记录正被其他程序写入（" & AUDITLOCK_FILE & "），稍后重新体检即可补登记；" & _
            "锁由系统句柄互斥，持有进程退出（含崩溃）后自动释放"
    ElseIf InStr(errText, "读取失败") > 0 Then
        AuditPersistNote = "归档操作记录读不出来，请检查附件夹 _history 目录是否被占用；本次未写入新登记"
    Else
        AuditPersistNote = "请检查附件夹 _history 目录的写权限或文件锁定，下次体检会重新登记"
    End If
End Function

' 递归创建目录（EnsureFolder 的非递归版在父级缺失时会失败；子目录断链落回用）
Private Function EnsureFolderDeep(ByVal fso As Object, ByVal p As String) As Boolean
    On Error Resume Next
    If fso.FolderExists(p) Then
        EnsureFolderDeep = True
        Exit Function
    End If
    Dim parent As String
    parent = fso.GetParentFolderName(p)
    If Len(parent) > 0 Then
        If Not fso.FolderExists(parent) Then
            If Not EnsureFolderDeep(fso, parent) Then Exit Function
        End If
    End If
    fso.CreateFolder p
    EnsureFolderDeep = fso.FolderExists(p)
End Function

' 改指链接地址（A4 逐链接故障隔离：受保护/只读工作表上赋值可能抛错，不得中断整批；
' 失败时 errText 带原因）。测试钩子 testRepointFail>0 时不真正赋值、按失败处理。
Private Function TryRepoint(ByVal hl As Object, ByVal newAddr As String, ByRef errText As String) As Boolean
    If testRepointFail > 0 Then
        testRepointFail = testRepointFail - 1
        errText = "测试注入的改指失败"
        TryRepoint = False
        Exit Function
    End If
    On Error Resume Next
    Err.Clear
    hl.Address = newAddr
    If Err.Number <> 0 Then
        errText = Err.Description
        Err.Clear
        TryRepoint = False
    Else
        TryRepoint = True
    End If
End Function

' 宿主判定：WPS 安装路径含 kingsoft/wps（Application.Name 在 WPS 伪装为 Excel 不可靠）
Private Function IsWpsHost() As Boolean
    On Error Resume Next
    Dim p As String
    p = Application.Path
    IsWpsHost = (InStr(1, p, "kingsoft", vbTextCompare) > 0) Or (InStr(1, p, "wps", vbTextCompare) > 0)
End Function

' ---- CAPI 原生 SHA-256（v1.6.0 R4 主路径，advapi32，无子进程/无 COM/.NET 依赖）----
' 分块流式读取（VBA 原生 Open For Binary + Get，块 4MB），不设文件大小上限。
' 句柄存模块级 capiHProv/capiHHash（类型随条件编译），CapiFinish 无论成败都
' DestroyHash + ReleaseContext 并清零。
Private Function Sha256CAPI(ByVal filePath As String) As String
    On Error GoTo FailClose
    Sha256CAPI = ""
    If capiState < 0 Then Exit Function          ' 本会话自检失败过，不再重试（调用方回退）
    If capiState = 0 Then                        ' 首次使用自检：两个标准向量（空输入、"abc"）
        If Not CapiSelfTest() Then
            capiState = -1
            Exit Function
        End If
        capiState = 1
    End If
    Const CHUNK As Long = 4194304                ' 4MB
    Dim f As Integer, fsize As Long, remaining As Long, n As Long
    Dim buf() As Byte
    f = FreeFile
    Open filePath For Binary Access Read Shared As #f
    fsize = LOF(f)
    remaining = fsize
    If Not CapiBegin() Then GoTo FailClose
    Do While remaining > 0
        n = remaining
        If n > CHUNK Then n = CHUNK
        ReDim buf(0 To n - 1)                    ' 最后一块按剩余字节数
        Get #f, , buf()
        If Not CapiFeed(buf, n) Then GoTo FailClose
        remaining = remaining - n
    Loop
    Close #f
    Sha256CAPI = CapiFinish()                    ' 空串即失败（句柄已在 CapiFinish 释放）
    Exit Function
FailClose:
    On Error Resume Next
    Close #f
    CapiFinish
End Function

' CAPI 首次使用自检：两个标准 SHA-256 向量——空输入（0 字节文件走的就是这条路径）与 3 字节 "abc"，
' 任一不符即判失败（调用方把 capiState 置 -1，本会话回退 certutil / 纯 VBA）
Private Function CapiSelfTest() As Boolean
    CapiSelfTest = False
    If Not CapiBegin() Then Exit Function
    If CapiFinish() <> "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855" Then Exit Function
    Dim buf(0 To 2) As Byte
    buf(0) = 97: buf(1) = 98: buf(2) = 99
    If Not CapiBegin() Then Exit Function
    If Not CapiFeed(buf, 3) Then
        CapiFinish
        Exit Function
    End If
    CapiSelfTest = (CapiFinish() = "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad")
End Function

' CAPI：获取上下文并创建 SHA-256 哈希对象（失败即释放已得句柄）
Private Function CapiBegin() As Boolean
    Const PROV_RSA_AES As Long = 24
    Const CALG_SHA_256 As Long = &H800C&
    Const CRYPT_VERIFYCONTEXT As Long = &HF0000000
    CapiBegin = False
    If CryptAcquireContext(capiHProv, 0, 0, PROV_RSA_AES, CRYPT_VERIFYCONTEXT) = 0 Then Exit Function
    If CryptCreateHash(capiHProv, CALG_SHA_256, 0, 0, capiHHash) = 0 Then
        CryptReleaseContext capiHProv, 0
        capiHProv = 0
        capiHHash = 0
        Exit Function
    End If
    CapiBegin = True
End Function

' CAPI：喂入一段数据（n=0 跳过；数据指针取数组首元素地址，与探针一致）
Private Function CapiFeed(buf() As Byte, ByVal n As Long) As Boolean
    CapiFeed = False
    If n = 0 Then CapiFeed = True: Exit Function
    If capiHHash = 0 Then Exit Function
    CapiFeed = (CryptHashData(capiHHash, VarPtr(buf(LBound(buf))), n, 0) <> 0)
End Function

' CAPI：取哈希值（小写十六进制）并无论成败都 DestroyHash + ReleaseContext、句柄清零
Private Function CapiFinish() As String
    CapiFinish = ""
    If capiHHash <> 0 Then
        Const HP_HASHVAL As Long = &H2&
        Dim outb(0 To 31) As Byte, outLen As Long, i As Long, s As String
        outLen = 32
        If CryptGetHashParam(capiHHash, HP_HASHVAL, outb(0), outLen, 0) <> 0 Then
            For i = 0 To outLen - 1
                s = s & Right$("0" & Hex$(outb(i)), 2)
            Next i
            CapiFinish = LCase$(s)
        End If
        CryptDestroyHash capiHHash
        capiHHash = 0
    End If
    If capiHProv <> 0 Then
        CryptReleaseContext capiHProv, 0
        capiHProv = 0
    End If
End Function

Private Function Sha256Certutil(ByVal filePath As String) As String
    On Error GoTo Fail
    Sha256Certutil = ""
    Dim fso As Object, tmp As String, sh As Object, cmd As String, rc As Long
    Set fso = CreateObject("Scripting.FileSystemObject")
    ' 空文件特判（R4）：certutil 对 0 字节文件报 0x800703ee（ERROR_FILE_INVALID），
    ' 而空输入的 SHA-256 是固定标准向量，直接返回（与 Sha256VBA 空文件特判同理）
    If fso.GetFile(filePath).Size = 0 Then
        Sha256Certutil = "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855"
        Exit Function
    End If
    ' 唯一临时文件（oracle：固定名在多 Excel 并发体检时会互相覆盖/读到旧结果，串哈希属证据正确性问题）
    tmp = Environ$("TEMP") & "\" & fso.GetTempName
    ' chcp 65001：中文路径下 certutil 标题行按 UTF-8 输出避免管道乱码；哈希行为纯 ASCII
    cmd = "cmd /c chcp 65001>nul & certutil -hashfile """ & filePath & """ SHA256>""" & tmp & """ 2>nul"
    Set sh = CreateObject("WScript.Shell")
    rc = sh.Run(cmd, 0, True)                             ' 隐藏窗口 + 等待完成；返回退出码
    If rc <> 0 Then GoTo Cleanup                          ' 命令失败不得解析历史文件
    If Not fso.FileExists(tmp) Then GoTo Cleanup
    ' 解析：找首个 64 位十六进制行
    Dim stm As Object, text As String, lines() As String, i As Long, line As String
    Dim j As Long, hexOk As Boolean, ch As String
    Set stm = CreateObject("ADODB.Stream")
    With stm
        .Type = 2
        .Charset = "UTF-8"
        .Open
        .LoadFromFile tmp
        .Position = 0
        text = .ReadText
        .Close
    End With
    lines = Split(text, vbLf)
    For i = 0 To UBound(lines)
        line = UCase$(Replace(Replace(lines(i), vbCr, ""), " ", ""))
        If Len(line) = 64 Then
            hexOk = True
            For j = 1 To 64
                ch = Mid$(line, j, 1)
                If InStr("0123456789ABCDEF", ch) = 0 Then hexOk = False: Exit For
            Next j
    If hexOk Then Sha256Certutil = LCase$(line): Exit For
        End If
    Next i
Cleanup:
    On Error Resume Next
    fso.DeleteFile tmp, True                              ' 成功/失败均清理
    On Error GoTo 0
    Exit Function
Fail:
    Sha256Certutil = ""
    Resume Cleanup                                     ' 异常路径同样清理临时文件（oracle 复验）
End Function

' ---- 纯 VBA SHA-256（WPS 路径；无任何外部依赖/Declare）----
' 性能预期约 0.3~1 MB/s（VBA 解释循环）：小附件秒级，数 MB 附件十秒级——
' WPS 场景登记为一次性成本，可接受；Excel 不走此路径。
Private Function Sha256VBA(ByVal filePath As String) As String
    On Error GoTo Fail
    Sha256VBA = ""
    ' 读入全文件
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    ' 空文件特判：直接返回标准 SHA-256（e3b0c442...），避免 ADODB 空 Read 的 UBound 失败
    If fso.GetFile(filePath).Size = 0 Then
        Sha256VBA = "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855"
        Exit Function
    End If
    ' 大文件护栏（oracle 建议）：全文件读入 + 约 0.3~1MB/s，超 50MB 直接降级「校验不可用」
    If fso.GetFile(filePath).Size > 52428800 Then Exit Function
    Dim stm As Object, bytes As Variant
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1
    stm.Open
    stm.LoadFromFile filePath
    stm.Position = 0
    bytes = stm.Read
    stm.Close
    Dim n As Long
    n = UBound(bytes) - LBound(bytes) + 1

    ' 消息填充：msg = data + &H80 + 零 + 8 字节大端位长（512 对齐）
    Dim totalLen As Double
    totalLen = CDbl(n) * 8#
    Dim padded As Long
    padded = ((n + 8) \ 64 + 1) * 64
    Dim msg() As Byte
    ReDim msg(0 To padded - 1)
    Dim i As Long
    For i = 0 To n - 1
        msg(i) = bytes(i)
    Next i
    msg(n) = 128
    For i = 0 To 7
        msg(padded - 1 - i) = CByte(Int(totalLen / (256# ^ i)) - Int(Int(totalLen / (256# ^ i)) / 256#) * 256#)
    Next i

    ' 初始哈希
    Dim h0 As Long, h1 As Long, h2 As Long, h3 As Long, h4 As Long, h5 As Long, h6 As Long, h7 As Long
    h0 = &H6A09E667: h1 = &HBB67AE85: h2 = &H3C6EF372: h3 = &HA54FF53A
    h4 = &H510E527F: h5 = &H9B05688C: h6 = &H1F83D9AB: h7 = &H5BE0CD19

    ' 常量 K
    Dim K(0 To 63) As Long
    K(0) = &H428A2F98: K(1) = &H71374491: K(2) = &HB5C0FBCF: K(3) = &HE9B5DBA5
    K(4) = &H3956C25B: K(5) = &H59F111F1: K(6) = &H923F82A4: K(7) = &HAB1C5ED5
    K(8) = &HD807AA98: K(9) = &H12835B01: K(10) = &H243185BE: K(11) = &H550C7DC3
    K(12) = &H72BE5D74: K(13) = &H80DEB1FE: K(14) = &H9BDC06A7: K(15) = &HC19BF174
    K(16) = &HE49B69C1: K(17) = &HEFBE4786: K(18) = &HFC19DC6: K(19) = &H240CA1CC
    K(20) = &H2DE92C6F: K(21) = &H4A7484AA: K(22) = &H5CB0A9DC: K(23) = &H76F988DA
    K(24) = &H983E5152: K(25) = &HA831C66D: K(26) = &HB00327C8: K(27) = &HBF597FC7
    K(28) = &HC6E00BF3: K(29) = &HD5A79147: K(30) = &H6CA6351: K(31) = &H14292967
    K(32) = &H27B70A85: K(33) = &H2E1B2138: K(34) = &H4D2C6DFC: K(35) = &H53380D13
    K(36) = &H650A7354: K(37) = &H766A0ABB: K(38) = &H81C2C92E: K(39) = &H92722C85
    K(40) = &HA2BFE8A1: K(41) = &HA81A664B: K(42) = &HC24B8B70: K(43) = &HC76C51A3
    K(44) = &HD192E819: K(45) = &HD6990624: K(46) = &HF40E3585: K(47) = &H106AA070
    K(48) = &H19A4C116: K(49) = &H1E376C08: K(50) = &H2748774C: K(51) = &H34B0BCB5
    K(52) = &H391C0CB3: K(53) = &H4ED8AA4A: K(54) = &H5B9CCA4F: K(55) = &H682E6FF3
    K(56) = &H748F82EE: K(57) = &H78A5636F: K(58) = &H84C87814: K(59) = &H8CC70208
    K(60) = &H90BEFFFA: K(61) = &HA4506CEB: K(62) = &HBEF9A3F7: K(63) = &HC67178F2

    ' 分块处理
    Dim blk As Long, w(0 To 63) As Long
    Dim a As Long, b As Long, cc As Long, d As Long, e As Long, f As Long, g As Long, hh As Long
    Dim t1 As Long, t2 As Long, j As Long, off As Long
    For blk = 0 To padded - 1 Step 64
        off = blk
        For j = 0 To 15
            w(j) = DblToLong(CDbl(msg(off)) * 16777216# + CDbl(msg(off + 1)) * 65536# + CDbl(msg(off + 2)) * 256# + CDbl(msg(off + 3)))
            off = off + 4
        Next j
        For j = 16 To 63
            w(j) = Add32(Add32(Sig1(w(j - 2)), w(j - 7)), Add32(Sig0(w(j - 15)), w(j - 16)))
        Next j
        a = h0: b = h1: cc = h2: d = h3: e = h4: f = h5: g = h6: hh = h7
        For j = 0 To 63
            t1 = Add32(Add32(Add32(Add32(Ep1(e), Ch(e, f, g)), hh), K(j)), w(j))
            t2 = Add32(Ep0(a), Maj(a, b, cc))
            hh = g: g = f: f = e
            e = Add32(d, t1)
            d = cc: cc = b: b = a
            a = Add32(t1, t2)
        Next j
        h0 = Add32(h0, a): h1 = Add32(h1, b): h2 = Add32(h2, cc): h3 = Add32(h3, d)
        h4 = Add32(h4, e): h5 = Add32(h5, f): h6 = Add32(h6, g): h7 = Add32(h7, hh)
    Next blk

    Sha256VBA = LCase$(ToHex8(h0) & ToHex8(h1) & ToHex8(h2) & ToHex8(h3) & _
                       ToHex8(h4) & ToHex8(h5) & ToHex8(h6) & ToHex8(h7))
    Exit Function
Fail:
    Sha256VBA = ""
End Function

' ---- SHA-256 位运算辅助（Long 按补码，模 2^32；移位经 Double 中转避免负数整除方向错）----
Private Function Add32(ByVal x As Long, ByVal y As Long) As Long
    Dim dx As Double, dy As Double, s As Double
    dx = x: If dx < 0 Then dx = dx + 4294967296#
    dy = y: If dy < 0 Then dy = dy + 4294967296#
    s = dx + dy
    Do While s >= 4294967296#
        s = s - 4294967296#
    Loop
    Add32 = DblToLong(s)
End Function

Private Function DblToLong(ByVal d As Double) As Long
    If d >= 2147483648# Then d = d - 4294967296#
    DblToLong = CLng(d)
End Function

Private Function Ch(ByVal x As Long, ByVal y As Long, ByVal z As Long) As Long
    Ch = (x And y) Or ((Not x) And z)
End Function

Private Function Maj(ByVal x As Long, ByVal y As Long, ByVal z As Long) As Long
    Maj = (x And y) Or (x And z) Or (y And z)
End Function

' 循环右移 n 位（无符号语义）
Private Function Rotr(ByVal x As Long, ByVal n As Long) As Long
    Dim d As Double, hi As Double, lo As Double, v As Double
    d = x: If d < 0 Then d = d + 4294967296#
    hi = Int(d / (2# ^ n))                       ' 高 32-n 位下移
    lo = d - hi * (2# ^ n)                       ' 低 n 位
    v = hi + lo * (2# ^ (32 - n))
    Do While v >= 4294967296#
        v = v - 4294967296#
    Loop
    Rotr = DblToLong(v)
End Function

' 逻辑右移 n 位（无符号语义）
Private Function Shr(ByVal x As Long, ByVal n As Long) As Long
    Dim d As Double
    d = x: If d < 0 Then d = d + 4294967296#
    Shr = DblToLong(Int(d / (2# ^ n)))
End Function

Private Function Ep0(ByVal x As Long) As Long
    Ep0 = Rotr(x, 2) Xor Rotr(x, 13) Xor Rotr(x, 22)
End Function

Private Function Ep1(ByVal x As Long) As Long
    Ep1 = Rotr(x, 6) Xor Rotr(x, 11) Xor Rotr(x, 25)
End Function

Private Function Sig0(ByVal x As Long) As Long
    Sig0 = Rotr(x, 7) Xor Rotr(x, 18) Xor Shr(x, 3)
End Function

Private Function Sig1(ByVal x As Long) As Long
    Sig1 = Rotr(x, 17) Xor Rotr(x, 19) Xor Shr(x, 10)
End Function

Private Function ToHex8(ByVal x As Long) As String
    ' WPS 兼容：Hex$ 对 >=2^31 的数值会经 Long 转换而溢出（实测 E6）——
    ' 按字节分段格式化，每段 0~255 永不溢出
    Dim d As Double, s As String, i As Long, b As Double
    d = x: If d < 0 Then d = d + 4294967296#
    s = ""
    For i = 3 To 0 Step -1
        b = Int(d / (256# ^ i))
        d = d - b * (256# ^ i)
        s = s & Right$("0" & Hex$(CLng(b)), 2)
    Next i
    ToHex8 = s
End Function
'==================== 归档操作记录 auditlog.jsonl（v1.9.2，契约 v1，与 Re-Filing 共写）====================
' 规格：shake-hand\v3\归档中介契约_v1.md（2026-12-02 实现基线，AttachLink 1.9.2 / Re-Filing 0.4.1）。要点：
'   · 文件：<附件夹>\_history\auditlog.jsonl，UTF-8 无 BOM，一行一条 JSON，只追加、永不覆盖；
'   · 新记录 17 字段（旧 15 字段后追加 attachment_id、job_id）。新附件身份 = AttachLink 用 CoCreateGuid
'     生成的随机 UUID（不得用 basename、内容 hash 或 arch 代替）；job_id「登记引用」为空、「归档完成」必填（RF 写）；
'   · 分组（契约 §2）：新记录按 attachment_id 分组；旧 15 字段行按 legacy:<规范化arch> 兼容读取——不批量补 ID、
'     不改写原行；legacy 组在 AttachLink 首次新写时以新 UUID 接续（ adoption，历史经快照延续、不改旧行）。
'     新附件不得冒用 legacy ID；同 ID、同 ver、不同非空 new → 整组冲突（判断覆盖整组 (ver,new) 对，不是只看
'     最大版本），双方禁止自动写——落盘（AuditFlush）遇冲突组整批失败关闭；
'   · arch = 小写文件名 / 小写相对子路径（反斜杠）；读取归一（→/（…）/大小写）与 Re-Filing 同规则；
'   · 读取：逐行解析，坏行跳过不中断，CRLF 与 LF 都认；只有整份文件读不出来才算「不可读」，调用方失败关闭；
'     快照镜像到组内每个已知 arch 键（同名异身份时归最新写入的组），调用方仍按 arch 键查询；
'   · 版本接力只看哈希：首次出现 v1；与最近的 new 相同则 ver/created/updated 沿用；不同则 ver = 最大 ver + 1；
'     created 首次出现后永不变；
'   · 写入：事件先在内存排队（体检 / 修复的登记整批一次写，取消即丢弃），落盘时持 _history\RFsync.lock
'     （独占创建；等不到 10 秒放弃；锁超 60 秒视为陈旧、打破；契约 §8 共同锁，Re-Filing v0.4.1 同遵守），
'     锁内重读快照再算版本，二进制追加到文件末尾，最后删锁。
' 快照字典（本节各函数的 base）：
'   · arch 键（如 "a.pdf"、"sub\y.txt"）→ "new|ver|created|updated|conflict|note|src"（Split(…, "|", 7) 取段；
'     note/src 里的 "|" 已剔除/不存在，保证恰好 7 段）——是该 arch 当前所属组的镜像；
'   · "@g:" & 组键 → 同上快照（组的唯一事实）；组键 = attachment_id，或 "legacy:" & 规范化 arch；
'   · "@p:" & 组键 → 整组 (ver,new) 对登记 "ver#hash;ver#hash"（同 ver 异 hash 冲突的判据）；
'   · "@a:" & 组键 → 组内已知 arch 列表（";" 分隔）； "@m:" & arch → 组键（arch → 组映射，同名归最新）。
' AttachLink 写四类事件：登记引用（插入登记，v1.9.2 起）、归集（体检 / 断链修复新登记）、
'   受控替换（源文件更新同步 / 附件版本更新）、只登记更替（副本已是源文件当前内容）；job_id 恒为空
'   （「归档完成」由 Re-Filing 写）；tool 写 "AttachLink v<版本>"；by 与 Re-Filing 的 rf_operator_label 同口径。

Private Function AuditPath(ByVal attachDir As String) As String
    AuditPath = attachDir & "\" & LEDGER_DIR & "\" & AUDITLOG_FILE
End Function

Private Function AuditLockPath(ByVal attachDir As String) As String
    AuditLockPath = attachDir & "\" & LEDGER_DIR & "\" & AUDITLOCK_FILE
End Function

' 记录键：夹内根目录文件 = 小写文件名；夹内子目录文件 = 小写相对子路径（反斜杠）
Private Function AuditKeyOf(ByVal fso As Object, ByVal fullPath As String, ByVal attachDir As String) As String
    Dim rel As String
    rel = Mid$(fullPath, Len(attachDir) + 2)
    If InStr(rel, "\") > 0 Then
        AuditKeyOf = LCase$(rel)
    Else
        AuditKeyOf = LCase$(fso.GetFileName(fullPath))
    End If
End Function

' arch_text（附件名原文）：夹内 = 原大小写的文件名 / 相对子路径；夹外链接 = 文件名
Private Function AuditArchTextOf(ByVal fso As Object, ByVal fullPath As String, ByVal attachDir As String) As String
    If IsSubPathOf(fullPath, attachDir) And StrComp(fullPath, attachDir, vbTextCompare) <> 0 Then
        AuditArchTextOf = Mid$(fullPath, Len(attachDir) + 2)
    Else
        AuditArchTextOf = fso.GetFileName(fullPath)
    End If
End Function

' ---- 快照取值（调用方先确认 base.Exists(key)；key 为 arch 键，值为该 arch 当前所属组的镜像）----
Private Function SnapHash(ByVal base As Object, ByVal key As String) As String
    SnapHash = Split(base(key), "|", 7)(0)
End Function

Private Function SnapVer(ByVal base As Object, ByVal key As String) As Long
    SnapVer = CLng(Val(Split(base(key), "|", 7)(1)))
End Function

Private Function SnapConflict(ByVal base As Object, ByVal key As String) As Boolean
    SnapConflict = (Split(base(key), "|", 7)(4) = "1")
End Function

Private Function SnapCreated(ByVal base As Object, ByVal key As String) As String
    SnapCreated = Split(base(key), "|", 7)(2)
End Function

Private Function SnapUpdated(ByVal base As Object, ByVal key As String) As String
    SnapUpdated = Split(base(key), "|", 7)(3)
End Function

' 组内最近一条事件的来源路径（可移植路径；无 → ""）
Private Function SnapSrc(ByVal base As Object, ByVal key As String) As String
    SnapSrc = Split(base(key), "|", 7)(6)
End Function

' ---- 组（attachment_id / legacy:<arch>）----
' arch → 组键（"" = 未登记）
Private Function AuditGroupOf(ByVal base As Object, ByVal key As String) As String
    If base.Exists("@m:" & key) Then AuditGroupOf = base("@m:" & key)
End Function

' 组键 → attachment_id（legacy 组无 ID → ""）
Private Function AuditIdOfGroup(ByVal grp As String) As String
    If Len(grp) = 0 Then Exit Function
    If Left$(grp, 7) = "legacy:" Then Exit Function
    AuditIdOfGroup = grp
End Function

' arch → attachment_id（未登记或 legacy 组 → ""；台账投影用）
Private Function AuditIdOf(ByVal base As Object, ByVal key As String) As String
    AuditIdOf = AuditIdOfGroup(AuditGroupOf(base, key))
End Function

' 组的快照与 (ver,new) 对落进字典，并把快照镜像到组内每个已知 arch 键
' （arch 映射已被别的组夺走的除外——同名异身份时镜像归最新写入的组）
Private Sub AuditGroupStore(ByVal base As Object, ByVal grp As String, ByVal arch As String, _
                            ByVal snapV As String, ByVal pairs As String)
    base("@g:" & grp) = snapV
    base("@p:" & grp) = pairs
    Dim lst As String
    lst = ""
    If base.Exists("@a:" & grp) Then lst = base("@a:" & grp)
    If Len(arch) > 0 Then
        If InStr(";" & lst & ";", ";" & arch & ";") = 0 Then
            If Len(lst) > 0 Then lst = lst & ";"
            lst = lst & arch
        End If
        base("@m:" & arch) = grp
    End If
    base("@a:" & grp) = lst
    Dim a As Variant
    For Each a In Split(lst, ";")
        If Len(CStr(a)) > 0 Then
            If StrComp(base("@m:" & CStr(a)), grp, vbBinaryCompare) = 0 Then base(CStr(a)) = snapV
        End If
    Next a
End Sub

' legacy 组以新 UUID 接续（契约 §2：新写路径必须带 ID；旧行不改写，历史经快照延续）。
' 返回新组键（= newId）
Private Function AuditGroupAdopt(ByVal base As Object, ByVal legacyGrp As String, ByVal newId As String) As String
    Dim snapV As String, pairs As String, lst As String
    snapV = "": pairs = "": lst = ""
    If base.Exists("@g:" & legacyGrp) Then snapV = base("@g:" & legacyGrp)
    If base.Exists("@p:" & legacyGrp) Then pairs = base("@p:" & legacyGrp)
    If base.Exists("@a:" & legacyGrp) Then lst = base("@a:" & legacyGrp)
    On Error Resume Next
    base.Remove "@g:" & legacyGrp
    base.Remove "@p:" & legacyGrp
    base.Remove "@a:" & legacyGrp
    On Error GoTo 0
    Dim a As Variant
    For Each a In Split(lst, ";")
        If Len(CStr(a)) > 0 Then base("@m:" & CStr(a)) = newId
    Next a
    base("@g:" & newId) = snapV
    base("@p:" & newId) = pairs
    base("@a:" & newId) = lst
    For Each a In Split(lst, ";")
        If Len(CStr(a)) > 0 Then base(CStr(a)) = snapV
    Next a
    AuditGroupAdopt = newId
End Function

' 收养判定（与 RF 最终口径一致）：legacy 组被唯一新 ID 收养，必须有内容/哈希接续——legacy 组记录
' 过的【所有】非空哈希，每一个都与本行的 new 或 old 一致才收养（本行 new == legacy 哈希 = 同内容
' 重登记/收养桥；本行 old == legacy 哈希 = 明确父子，受控替换/版本接力/只登记更替）。返回：
' 1=收养；0=legacy 组无哈希可验（不盲目收养、也不冲突，各成组）；-1=哈希不接续（歧义，失败关闭）
Private Function AuditAdoptDecision(ByVal base As Object, ByVal legacyGrp As String, _
                                    ByVal newH As String, ByVal oldH As String) As Long
    Dim hashes As String, pe As Variant, pp() As String, latest As String
    hashes = ""
    If base.Exists("@p:" & legacyGrp) Then
        For Each pe In Split(base("@p:" & legacyGrp), ";")
            If Len(CStr(pe)) > 0 Then
                pp = Split(CStr(pe), "#")
                If UBound(pp) >= 1 Then
                    If Len(pp(1)) > 0 Then
                        If InStr(hashes, ";" & LCase$(pp(1))) = 0 Then hashes = hashes & ";" & LCase$(pp(1))
                    End If
                End If
            End If
        Next pe
    End If
    If base.Exists("@g:" & legacyGrp) Then
        latest = LCase$(Split(base("@g:" & legacyGrp), "|", 7)(0))
        If Len(latest) > 0 Then
            If InStr(hashes, ";" & latest) = 0 Then hashes = hashes & ";" & latest
        End If
    End If
    If Len(hashes) = 0 Then AuditAdoptDecision = 0: Exit Function          ' 无哈希可验：不盲目收养
    If Len(newH) = 0 And Len(oldH) = 0 Then AuditAdoptDecision = -1: Exit Function
    For Each pe In Split(Mid$(hashes, 2), ";")
        If StrComp(CStr(pe), newH, vbTextCompare) <> 0 And StrComp(CStr(pe), oldH, vbTextCompare) <> 0 Then
            AuditAdoptDecision = -1                                        ' 有任一历史哈希 new/old 都接不上：歧义
            Exit Function
        End If
    Next pe
    AuditAdoptDecision = 1
End Function

' legacy 组的「单一哈希」：组内全部非空哈希去重后恰有一个时返回它，否则 ""（无哈希 / 多哈希都不补桥）。
' 写侧收养桥用（AuditQueue）：收养且本次 new 与 legacy 哈希不同（受控替换/只登记更替/同步）时，
' 先补一条同 hash 的「归集」收养事件，让 legacy 哈希出现在新 ID 的 new 里（RF 收养判据）
Private Function AuditLegacySingleHash(ByVal base As Object, ByVal legacyGrp As String) As String
    Dim hashes As String, pe As Variant, pp() As String, latest As String
    hashes = ""
    If base.Exists("@p:" & legacyGrp) Then
        For Each pe In Split(base("@p:" & legacyGrp), ";")
            If Len(CStr(pe)) > 0 Then
                pp = Split(CStr(pe), "#")
                If UBound(pp) >= 1 Then
                    If Len(pp(1)) > 0 Then
                        If InStr(hashes, ";" & LCase$(pp(1))) = 0 Then hashes = hashes & ";" & LCase$(pp(1))
                    End If
                End If
            End If
        Next pe
    End If
    If base.Exists("@g:" & legacyGrp) Then
        latest = LCase$(Split(base("@g:" & legacyGrp), "|", 7)(0))
        If Len(latest) > 0 Then
            If InStr(hashes, ";" & latest) = 0 Then hashes = hashes & ";" & latest
        End If
    End If
    If Len(hashes) - Len(Replace(hashes, ";", "")) = 1 Then AuditLegacySingleHash = Mid$(hashes, 2)   ' 恰一个
End Function

' 把整组标为冲突（同名异身份 / 歧义旧改名链的失败关闭标记）：组快照 conflict 位置 1 并镜像到组内各 arch 键
Private Sub AuditMarkConflict(ByVal base As Object, ByVal grp As String)
    If Not base.Exists("@g:" & grp) Then Exit Sub
    Dim p() As String, pairs As String
    p = Split(base("@g:" & grp), "|", 7)
    If p(4) = "1" Then Exit Sub
    p(4) = "1"
    pairs = ""
    If base.Exists("@p:" & grp) Then pairs = base("@p:" & grp)
    AuditGroupStore base, grp, "", Join(p, "|"), pairs
End Sub

' 在 (ver,new) 对登记串里查同 ver 异 hash（整组冲突判据）；命中返回 True
Private Function AuditPairConflicts(ByVal pairs As String, ByVal ver As Long, ByVal newHash As String) As Boolean
    Dim pe As Variant, pp() As String
    For Each pe In Split(pairs, ";")
        If Len(CStr(pe)) > 0 Then
            pp = Split(CStr(pe), "#")
            If CLng(Val(pp(0))) = ver Then
                If UBound(pp) >= 1 Then
                    If StrComp(pp(1), newHash, vbTextCompare) <> 0 Then
                        AuditPairConflicts = True
                        Exit Function
                    End If
                End If
            End If
        End If
    Next pe
End Function

' 把 (ver,new) 补进登记串（已存在则不重复）
Private Function AuditPairAdd(ByVal pairs As String, ByVal ver As Long, ByVal newHash As String) As String
    If InStr(";" & pairs & ";", ";" & ver & "#" & newHash & ";") > 0 Then
        AuditPairAdd = pairs
    ElseIf Len(pairs) > 0 Then
        AuditPairAdd = pairs & ";" & ver & "#" & newHash
    Else
        AuditPairAdd = ver & "#" & newHash
    End If
End Function

' 版本的清单显示：有版本 → " vN"（前面带空格，拼在「一致」后）；旧数据没有 ver → 「（版本未记录）」（不自动回填）
Private Function SnapVerText(ByVal base As Object, ByVal key As String) As String
    Dim v As Long
    v = SnapVer(base, key)
    If v >= 1 Then
        SnapVerText = " v" & v
    Else
        SnapVerText = "（版本未记录）"
    End If
End Function

' 清单「更替记录」列：版本 >= 2 时 "v(N-1)→vN <最近更替时间> <note>"（note 非空才带）
Private Function SnapHistoryText(ByVal base As Object, ByVal key As String) As String
    Dim parts() As String, v As Long
    parts = Split(base(key), "|", 7)
    v = CLng(Val(parts(1)))
    If v < 2 Then Exit Function
    SnapHistoryText = "v" & (v - 1) & "→v" & v & " " & Replace(parts(3), "T", " ")
    If Len(parts(5)) > 0 Then SnapHistoryText = SnapHistoryText & " " & parts(5)
End Function

' ---- 读取 ----
' 读快照：status 0 = 正常（可能为空字典）/ 1 = 文件不存在 / 2 = 无法读取（lastBaselineError 带原因）。
' 坏行不构成失败——只有整份文件读不出来才返回 2（此时返回空字典，调用方失败关闭、不得写）
Private Function AuditLoadEx(ByVal fso As Object, ByVal attachDir As String, ByRef status As Long) As Object
    Dim d As Object, p As String
    Set d = CreateObject("Scripting.Dictionary")
    status = 0
    lastBaselineError = ""
    p = AuditPath(attachDir)
    If Not fso.FileExists(p) Then
        status = 1
        Set AuditLoadEx = d
        Exit Function
    End If
    On Error GoTo BadRead
    Dim text As String, lines() As String, i As Long
    text = ReadTextFileUtf8(fso, p)
    lines = Split(text, vbLf)
    For i = 0 To UBound(lines)
        AuditApplyLine Replace(lines(i), vbCr, ""), d
    Next i
    Set AuditLoadEx = d
    Exit Function
BadRead:
    status = 2
    lastBaselineError = "读取失败：" & Err.Description
    Err.Clear
    Set d = CreateObject("Scripting.Dictionary")
    Set AuditLoadEx = d
End Function

' arch 的归一（与 Re-Filing rf_log_arch_key + .lower() 逐条对齐，两边不得各自解释）：
' 含 → 取【最后一个】箭头之后的一段（多箭头改名链取末段，同 s.split("→")[-1]）；
' 去掉结尾的（……）补充说明；正斜杠归一为反斜杠（Windows 相对键，与 AuditKeyOf 的子路径键同形）；
' 两端空白；整体小写
Private Function AuditNormArch(ByVal s As String) As String
    Dim p As Long
    s = Trim$(s)
    If InStr(s, "/") > 0 Then s = Replace(s, "/", "\")
    p = InStrRev(s, "→")
    If p > 0 Then s = Trim$(Mid$(s, p + 1))
    If Len(s) > 1 Then
        If Right$(s, 1) = "）" Then
            p = InStrRev(s, "（")
            If p > 0 Then s = Trim$(Left$(s, p - 1))
        End If
    End If
    AuditNormArch = LCase$(s)
End Function

' 一行事件并入快照（按文件顺序，后者覆盖前者；new 取最后一个非空；ver 取最大；created 保留首次值）。
' 连接键一律取 rec.arch（与 Re-Filing 最终口径一致：rec.arch 是连接键，arch_text 仅人话展示、
' 绝不参与 legacy 身份、arch 空跳过不回退），经 AuditNormArch 归一（多箭头取末段 / 去尾注 /
' 正斜杠归一 / 小写，保留子路径）。分组：有 attachment_id 的行按 ID 组（arch 命中 legacy 组且
' 内容/哈希接续（AuditAdoptContinuity）时以该唯一新 ID 收养接续；无接续证据 → 歧义失败关闭）；
' 无 ID 的行并入该 arch 当前所属组（兼容旧工具在接续后仍写 15 字段），否则自成 legacy:<arch> 组。
' 冲突（失败关闭，不自动选边）：① 同组（含 legacy:<arch> 组）同 ver、不同非空 new → 整组冲突
' （覆盖整组 (ver,new) 对，与 rf_audit_check_conflicts 同口径）；② 同名异身份——arch 已属另一个
' ID 组（歧义旧改名链）→ 新旧两组都标冲突（与 rf_audit_lookup_id「同 arch 多身份失败关闭」同口径）。
' 旧行不改写
Private Sub AuditApplyLine(ByVal ln As String, ByVal snap As Object)
    ln = Trim$(ln)
    If Len(ln) = 0 Then Exit Sub
    Dim root As Variant, errText As String
    If Not JsonParse(ln, root, errText) Then Exit Sub            ' 坏行：跳过，不中断
    If VarType(root) <> vbObject Then Exit Sub
    If TypeName(root) <> "Dictionary" Then Exit Sub
    Dim arch As String
    arch = AuditNormArch(JsonStr(JsonGet(root, "arch")))         ' 连接键只认 rec.arch；arch_text 仅人话
    If Len(arch) = 0 Then Exit Sub                               ' arch 空：跳过（不回退 arch_text，与 RF 最终口径一致）
    Dim attId As String, newH As String, oldH As String
    attId = LCase$(Trim$(JsonStr(JsonGet(root, "attachment_id"))))
    newH = LCase$(Trim$(JsonStr(JsonGet(root, "new"))))
    oldH = LCase$(Trim$(JsonStr(JsonGet(root, "old"))))
    Dim grp As String, g0 As String, ambig As Boolean, ad As Long
    ambig = False
    If Len(attId) > 0 Then
        If snap.Exists("@g:" & attId) Then
            grp = attId
        ElseIf snap.Exists("@m:" & arch) Then
            g0 = snap("@m:" & arch)
            If Left$(g0, 7) = "legacy:" Then
                ad = AuditAdoptDecision(snap, g0, newH, oldH)
                If ad = 1 Then
                    grp = AuditGroupAdopt(snap, g0, attId)      ' 唯一新 ID + 内容/哈希接续（new 或 old）：收养 legacy 组
                ElseIf ad = 0 Then
                    grp = attId                                  ' legacy 组无哈希可验：不收养、不冲突，各成组
                Else
                    grp = attId                                  ' 哈希不接续：不收养，歧义失败关闭（两组标冲突）
                    AuditMarkConflict snap, g0
                    ambig = True
                End If
            Else
                grp = attId                                  ' 同名异身份：歧义，两组都标冲突（失败关闭）
                AuditMarkConflict snap, g0
                ambig = True
            End If
        Else
            grp = attId
        End If
    ElseIf snap.Exists("@m:" & arch) Then
        grp = snap("@m:" & arch)                             ' 无 ID 行并入该 arch 当前组（兼容读取）
    Else
        grp = "legacy:" & arch
    End If
    Dim ver As Long, created As String, updated As String, at As String, note As String, srcT As String
    ver = CLng(Val(Trim$(JsonStr(JsonGet(root, "ver")))))
    created = Trim$(JsonStr(JsonGet(root, "created")))
    updated = Trim$(JsonStr(JsonGet(root, "updated")))
    at = Trim$(JsonStr(JsonGet(root, "at")))
    note = Replace(JsonStr(JsonGet(root, "note")), "|", "")
    srcT = Replace(JsonStr(JsonGet(root, "src")), "|", "")
    Dim sNew As String, sVer As Long, sCreated As String, sUpdated As String, sConflict As Long, sSrc As String, sPairs As String
    Dim p() As String
    sPairs = ""
    If snap.Exists("@g:" & grp) Then
        p = Split(snap("@g:" & grp), "|", 7)
        sNew = p(0)
        sVer = CLng(Val(p(1)))
        sCreated = p(2)
        sUpdated = p(3)
        sConflict = CLng(Val(p(4)))
        sSrc = p(6)
    End If
    If snap.Exists("@p:" & grp) Then sPairs = snap("@p:" & grp)
    If ambig Then sConflict = 1                              ' 同名异身份：本组同样标冲突
    If Len(newH) > 0 Then
        If ver > 0 Then
            ' 契约 §2：同组（含 legacy 组）同 ver、不同非空 new → 整组冲突（覆盖整组 (ver,new) 对）
            If AuditPairConflicts(sPairs, ver, newH) Then sConflict = 1
            sPairs = AuditPairAdd(sPairs, ver, newH)
        End If
    End If
    If ver > sVer Then sVer = ver
    If Len(sCreated) = 0 Then
        If Len(created) > 0 Then sCreated = created Else sCreated = at
    End If
    If Len(updated) > 0 Then
        sUpdated = updated
    ElseIf Len(sUpdated) = 0 Then
        sUpdated = at
    End If
    If Len(newH) > 0 Then sNew = newH
    If Len(srcT) > 0 Then sSrc = srcT
    AuditGroupStore snap, grp, arch, sNew & "|" & sVer & "|" & sCreated & "|" & sUpdated & "|" & sConflict & "|" & note & "|" & sSrc, sPairs
End Sub

' ---- 版本接力（规格第六节，只看哈希，与 action 无关）----
' 返回 "ver|created|updated"。snapV = "" 表示首次出现
Private Function AuditRelay(ByVal snapV As String, ByVal newHash As String, ByVal at As String) As String
    Dim p() As String, sNew As String, ver As Long, created As String, updated As String
    If Len(snapV) = 0 Then
        AuditRelay = "1|" & at & "|" & at
        Exit Function
    End If
    p = Split(snapV, "|", 7)
    sNew = p(0)
    ver = CLng(Val(p(1)))
    created = p(2)
    updated = p(3)
    If ver < 1 Then ver = 1
    If Len(created) = 0 Then created = at
    If StrComp(newHash, sNew, vbTextCompare) = 0 Then
        If Len(updated) = 0 Then updated = at
        AuditRelay = ver & "|" & created & "|" & updated
    Else
        AuditRelay = (ver + 1) & "|" & created & "|" & at
    End If
End Function

' 把一个新事件应用到快照（版本接力），返回 ver。attId 传入期望的 attachment_id（"" = 由本函数定）：
' 组已存在时以组为准；legacy 组仅在内容/哈希接续（AuditAdoptDecision=1：组内全部历史哈希 == 本行
' new，RF rf_audit_load 同口径）时以新 UUID 收养接续；无哈希可验（=0）不收养不冲突、各成组；哈希
' 不接续（=-1）与同名异身份（arch 已属另一个 ID 组）都是歧义：标冲突、失败关闭。收养且哈希有变化
' 的场景由 AuditQueue 先补「收养桥」事件（同 hash 归集），使写出的流水满足 RF 收养判据。
' 解析后的 attachment_id 经 attId 回传给调用方（写进事件行）；oldHash 仅留档备查（判据只看 new）
Private Function AuditApplyEvent(ByVal base As Object, ByVal key As String, ByVal newHash As String, _
                                 ByVal note As String, ByVal at As String, ByRef attId As String, _
                                 ByVal srcText As String, ByVal oldHash As String) As Long
    Dim grp As String, g0 As String, ambig As Boolean, ad As Long
    ambig = False
    attId = LCase$(Trim$(attId))
    If Len(attId) > 0 Then
        If base.Exists("@m:" & key) Then
            g0 = base("@m:" & key)
            If StrComp(AuditIdOfGroup(g0), attId, vbBinaryCompare) = 0 Then
                grp = g0
            ElseIf Left$(g0, 7) = "legacy:" Then
                ad = AuditAdoptDecision(base, g0, newHash, oldHash)
                If ad = 1 Then
                    grp = AuditGroupAdopt(base, g0, attId)
                ElseIf ad = 0 Then
                    grp = attId                      ' legacy 组无哈希可验：不收养、不冲突，各成组
                Else
                    grp = attId                      ' 哈希不接续：不收养，歧义失败关闭（两组标冲突）
                    AuditMarkConflict base, g0
                    ambig = True
                End If
            Else
                grp = attId                          ' 同名异身份：歧义，两组都标冲突（失败关闭）
                AuditMarkConflict base, g0
                ambig = True
            End If
        Else
            grp = attId
        End If
    ElseIf base.Exists("@m:" & key) Then
        g0 = base("@m:" & key)
        If Left$(g0, 7) = "legacy:" Then
            attId = NewUuid()                        ' legacy 组首次新写：内容/哈希接续（new 或 old）才以新 UUID 收养
            ad = AuditAdoptDecision(base, g0, newHash, oldHash)
            If ad = 1 Then
                grp = AuditGroupAdopt(base, g0, attId)
            ElseIf ad = 0 Then
                grp = attId                          ' 无哈希可验：不收养、不冲突，各成组
            Else
                grp = attId                          ' 哈希不接续（写侧正常已被 AuditQueue 的收养桥接住）：失败关闭
                AuditMarkConflict base, g0
                ambig = True
            End If
        Else
            grp = g0
            attId = g0
        End If
    Else
        attId = NewUuid()                            ' 新附件：CoCreateGuid 随机 UUID（契约 §2）
        grp = attId
    End If
    Dim snapV As String, conflict As Long, r() As String, pairs As String, sSrc As String
    snapV = "": conflict = 0: pairs = "": sSrc = ""
    If base.Exists("@g:" & grp) Then
        snapV = base("@g:" & grp)
        conflict = CLng(Val(Split(snapV, "|", 7)(4)))
        sSrc = Split(snapV, "|", 7)(6)
    End If
    If ambig Then conflict = 1                       ' 同名异身份：本组同样标冲突
    If base.Exists("@p:" & grp) Then pairs = base("@p:" & grp)
    r = Split(AuditRelay(snapV, newHash, at), "|")
    If Len(newHash) > 0 And CLng(r(0)) > 0 Then
        If AuditPairConflicts(pairs, CLng(r(0)), newHash) Then conflict = 1
        pairs = AuditPairAdd(pairs, CLng(r(0)), newHash)
    End If
    If Len(srcText) > 0 Then sSrc = Replace(srcText, "|", "")
    AuditGroupStore base, grp, key, newHash & "|" & r(0) & "|" & r(1) & "|" & r(2) & "|" & conflict & "|" & Replace(note, "|", "") & "|" & sSrc, pairs
    AuditApplyEvent = CLng(r(0))
End Function

' ---- 事件排队与落盘 ----
' 事件数组（Collection evs 的元素）：Array(arch键, arch_text, action, new, old, note, cell, display, src, attachment_id, job_id, 预期父快照)
' 排队时先按内存快照做一次版本接力（后续判断立即可见，同一附件不会重复登记）；落盘（AuditFlush）时在锁内
' 重读快照再算一遍，所以即使别的程序在中间写过，版本也不会虚增。attachment_id 在排队时解析定稿
' （新附件在此生成 UUID），落盘时锁内重读仍按同一 ID 接续。第 12 元素 = 排队时该 arch 的父快照
' 「ver|hash」（AuditParentOf），落盘时锁内重读若父快照已被第三方改动 → 整批失败关闭，不静默接着写
Private Sub AuditQueue(ByRef base As Object, ByVal evs As Collection, ByVal key As String, ByVal archText As String, _
                       ByVal action As String, ByVal newHash As String, ByVal oldHash As String, ByVal note As String, _
                       ByVal cellRef As String, ByVal dispText As String, ByVal srcText As String, _
                       Optional ByVal attId As String = "", Optional ByVal jobId As String = "")
    If evs Is Nothing Then Exit Sub
    If Len(key) = 0 Then Exit Sub
    ' RF 最终收养判据：legacy 组的哈希必须出现在新 ID 的任一 new 里才被接续——收养且本次哈希不同
    ' （受控替换 / 只登记更替 / 同步等）时，先补一条同 hash 的「归集」收养桥（同 hash 不虚增版本），
    ' 让写出的流水对 RF 可读；多哈希 legacy 组不补桥（无法唯一接续，本事件将按歧义失败关闭）
    Dim g0 As String, bh As String
    If base.Exists("@m:" & key) Then
        g0 = base("@m:" & key)
        If Left$(g0, 7) = "legacy:" Then
            bh = AuditLegacySingleHash(base, g0)
            If Len(bh) > 0 And StrComp(bh, newHash, vbTextCompare) <> 0 Then
                AuditQueue base, evs, key, archText, "归集", bh, "", NOTE_ADOPT_BRIDGE, _
                           cellRef, dispText, srcText, attId
            End If
        End If
    End If
    Dim id As String, parent As String
    id = attId
    parent = AuditParentOf(base, key)                ' 预期父快照：应用本事件之前的组状态
    AuditApplyEvent base, key, newHash, note, IsoLocalNow(), id, srcText, oldHash
    evs.Add Array(key, archText, action, newHash, oldHash, Replace(note, "|", ""), cellRef, dispText, srcText, id, jobId, parent)
End Sub

' key 当前所属组的「ver|hash」（未登记 → "0|"）。排队时记为预期父快照、落盘时锁内重读比对
Private Function AuditParentOf(ByVal base As Object, ByVal key As String) As String
    If Not base.Exists("@m:" & key) Then
        AuditParentOf = "0|"
        Exit Function
    End If
    Dim grp As String
    grp = base("@m:" & key)
    If Not base.Exists("@g:" & grp) Then
        AuditParentOf = "0|"
        Exit Function
    End If
    Dim p() As String
    p = Split(base("@g:" & grp), "|", 7)
    AuditParentOf = CLng(Val(p(1))) & "|" & LCase$(p(0))
End Function

' 落盘：持锁 → 重读快照 → 逐事件算版本与 ID → 追加（17 字段）→ 删锁。成功 True；失败 False 且
' lastBaselineError 带原因。冲突组禁止自动写（契约 §2）：任一事件命中冲突组即整批失败关闭。
' 成功后 base 替换为锁内重读（含本次事件）的快照，调用方后续判断以磁盘为准
Private Function AuditFlush(ByVal fso As Object, ByVal attachDir As String, ByVal evs As Collection, ByRef base As Object) As Boolean
    lastBaselineError = ""
    If evs Is Nothing Then
        AuditFlush = True
        Exit Function
    End If
    If evs.Count = 0 Then
        AuditFlush = True
        Exit Function
    End If
    On Error GoTo Fail
    Dim p As String
    p = AuditPath(attachDir)
    If Not EnsureFolderDeep(fso, fso.GetParentFolderName(p)) Then
        lastBaselineError = "无法创建目录 " & fso.GetParentFolderName(p)
        Err.Clear
        Exit Function
    End If
    If Not AuditLockAcquire(fso, attachDir) Then Exit Function      ' 原因已写入 lastBaselineError
    Dim ok As Boolean, st As Long, fresh As Object, text As String, i As Long
    Dim ev As Variant, at As String, ver As Long, k As String, evId As String
    ok = False
    Set fresh = AuditLoadEx(fso, attachDir, st)
    If st = 2 Then GoTo Done                                        ' 读不出来：不写（原因已在 lastBaselineError）
    text = ""
    For i = 1 To evs.Count
        ev = evs(i)
        k = CStr(ev(0))
        ' 父快照复核（契约 §3 失败关闭）：排队时记下的预期父「ver|hash」与锁内重读不符 =
        ' 排队后已被第三方改动——整批失败关闭，不静默接着写（调用方重新读取后再决定）
        If UBound(ev) >= 11 Then
            If StrComp(AuditParentOf(fresh, k), CStr(ev(11)), vbTextCompare) <> 0 Then
                lastBaselineError = "归档操作记录在登记期间已被其他程序改动（" & k & " 的父版本与预期不符），本次未写入；请重新操作以基于最新记录登记"
                GoTo Done
            End If
        End If
        at = IsoLocalNow()
        evId = CStr(ev(9))
        ver = AuditApplyEvent(fresh, k, CStr(ev(3)), CStr(ev(5)), at, evId, CStr(ev(8)), CStr(ev(4)))
        If SnapConflict(fresh, k) Then
            ' 契约 §2：同 ID 同 ver 异 new 整组冲突，双方禁止自动写——整批失败关闭
            lastBaselineError = "归档操作记录存在版本冲突（同一附件同一版本有两个不同内容标记），已停止写入，请人工核对 _history\" & AUDITLOG_FILE
            GoTo Done
        End If
        text = text & AuditLine(at, "AttachLink v" & ATTACHLINK_VERSION, AuditOperator(), CStr(ev(2)), ver, _
            SnapCreated(fresh, k), SnapUpdated(fresh, k), CStr(ev(6)), CStr(ev(7)), k, CStr(ev(1)), CStr(ev(8)), _
            CStr(ev(4)), CStr(ev(3)), CStr(ev(5)), evId, CStr(ev(10))) & vbCrLf
    Next i
    If Not AppendUtf8NoBom(fso, p, text) Then GoTo Done                     ' 原因已由 AppendUtf8NoBom 写入 lastBaselineError
    Set base = fresh
    ok = True
Done:
    AuditLockRelease fso, attachDir
    AuditFlush = ok
    Exit Function
Fail:
    lastBaselineError = "写入失败：" & Err.Description
    Err.Clear
    AuditLockRelease fso, attachDir
End Function

' 单事件直接落盘（版本更新等「一个动作一条事件」的调用方）：排队 + 立即写入
Private Function AuditAppend(ByRef base As Object, ByVal fso As Object, ByVal attachDir As String, ByVal key As String, _
                             ByVal archText As String, ByVal action As String, ByVal newHash As String, _
                             ByVal oldHash As String, ByVal note As String, ByVal cellRef As String, _
                             ByVal dispText As String, ByVal srcText As String, _
                             Optional ByVal attId As String = "") As Boolean
    Dim evs As Collection
    Set evs = New Collection
    AuditQueue base, evs, key, archText, action, newHash, oldHash, note, cellRef, dispText, srcText, attId
    AuditAppend = AuditFlush(fso, attachDir, evs, base)
End Function

' 确保归档操作记录已登记 key（仅缺失时追加一条「归集」v1，不改既有版本/哈希）；
' 哈希为空、已登记时不写（先查流水，已存在就不再写）
Private Sub AuditEnsure(ByRef base As Object, ByVal evs As Collection, ByVal key As String, ByVal archText As String, _
                        ByVal h As String, ByVal note As String, ByVal cellRef As String, ByVal dispText As String, _
                        ByVal srcText As String)
    If Len(h) = 0 Then Exit Sub
    If Len(key) = 0 Then Exit Sub
    If base.Exists(key) Then Exit Sub
    AuditQueue base, evs, key, archText, "归集", h, "", note, cellRef, dispText, srcText
End Sub

' ---- 插入登记（契约 §3「登记引用」，v1.9.2）----
' 为「文件插入」找可接续的登记：① 任一 ID 组当前哈希与源相同 → 复用该组（同内容不重复登记，
' 与台账按内容键共享条目同口径）：该 arch 已归属本组（同 arch 多格）→ needEvent=False 不写事件；
' 本次 arch 不同名 / 尚未归属 → needEvent=True，追加同 ID 的「别名登记引用」（同 ver/created/hash，
' job_id 空——Re-Filing job 预检按 arch 找登记，缺别名会 REGISTRATION_REQUIRED）；② 该预期 arch 的
' ID 组来源路径与本次相同（源文件已更新后重新插入）→ 接续该组（needEvent=True，版本按哈希接力 +1）。
' 都不满足返回 ""（调用方生成新 UUID；arch 命中 legacy 组时由 AuditApplyEvent 以新 UUID 接续）
Private Function AuditFindRegistrant(ByVal base As Object, ByVal key As String, ByVal h As String, _
                                     ByVal srcP As String, ByRef needEvent As Boolean) As String
    needEvent = True
    Dim k As Variant, grp As String, seg() As String
    For Each k In base.Keys
        If Left$(CStr(k), 3) = "@g:" Then
            grp = Mid$(CStr(k), 4)
            If Left$(grp, 7) <> "legacy:" Then
                seg = Split(base(CStr(k)), "|", 7)
                If Len(seg(0)) > 0 Then
                    If StrComp(seg(0), h, vbTextCompare) = 0 Then
                        ' 同内容复用该组；只有「该 arch 已归属本组」才不写事件（同 arch 多格不重复）。
                        ' 异名（或 arch 归属他组）必须追加同 ID 的别名登记引用，否则 Re-Filing 按新 arch
                        ' 找不到登记（REGISTRATION_REQUIRED）；事件同 hash → 版本接力不升版、created 沿用
                        If base.Exists("@m:" & key) Then
                            needEvent = (StrComp(base("@m:" & key), grp, vbBinaryCompare) <> 0)
                        Else
                            needEvent = True
                        End If
                        AuditFindRegistrant = grp
                        Exit Function
                    End If
                End If
            End If
        End If
    Next k
    grp = AuditGroupOf(base, key)
    If Len(grp) > 0 Then
        If Left$(grp, 7) <> "legacy:" Then
            If base.Exists("@g:" & grp) Then
                seg = Split(base("@g:" & grp), "|", 7)
                If Len(srcP) > 0 Then
                    If StrComp(seg(6), srcP, vbTextCompare) = 0 Then
                        AuditFindRegistrant = grp      ' 同一来源重新登记（needEvent 保持 True）
                        Exit Function
                    End If
                End If
            End If
        End If
    End If
End Function

' Collection 不支持按下标赋值（coll(i) = v 报 424）——用「删了按原位插回」替换第 i 个元素（顺序不变）
Private Sub CollReplace(ByVal c As Collection, ByVal i As Long, ByVal v As Variant)
    c.Remove i
    If i > c.Count Then
        c.Add v                      ' 原末位：删后 i 已超出，直接追加即回原位
    Else
        c.Add v, , i                 ' 插到原第 i 位之前 = 回到原位置
    End If
End Sub

' 文件插入成功后登记「登记引用」（契约 §3：attachment_id = 新 UUID；job_id = ""；ver = 1（新 ID）；
' new = 初始源文件完整 SHA-256；arch = 预期名；src/cell = 当时真实来源和底稿位置）。整批一次持锁落盘；
' 只有持久化成功才把 ID 回写进 items 第 5 元素（供台账投影）并返回 ""——失败时清空全部 ID、返回失败说明，
' 调用方不得向用户显示「已登记」。目录引用 / 不存在的源本版不写合同事件（不得写空哈希冒充文件版本）。
' items 元素：Array(单元格, 源路径, 预期 arch 名, 显示文字[, attachment_id])；第 5 元素由本过程回写
Private Function AuditRegisterInserts(ByVal wb As Object, ByVal fso As Object, ByVal attachDir As String, _
                                      ByVal items As Collection) As String
    On Error GoTo Fail
    If items Is Nothing Then Exit Function
    If items.Count = 0 Then Exit Function
    Dim baseStatus As Long, base As Object
    Set base = AuditLoadEx(fso, attachDir, baseStatus)
    If baseStatus = 2 Then
        AuditRegisterInserts = "归档操作记录不可读（" & lastBaselineError & "），本次插入的登记引用未持久化"
        Exit Function
    End If
    Dim evs As Collection
    Set evs = New Collection
    Dim i As Long, it As Variant, srcPath As String, archName As String, h As String, key As String
    Dim attId As String, cellRef As String, skipList As String, srcP As String
    Dim needEvent As Boolean, stage As String
    For i = 1 To items.Count
        it = items(i)
        srcPath = CStr(it(1))
        archName = CStr(it(2))
        If fso.FileExists(srcPath) Then
            stage = "hash"
            h = HashFileCached(srcPath)
            If Len(h) = 0 Then
                skipList = skipList & "、" & fso.GetFileName(srcPath) & "（源文件哈希不可用）"
            Else
                key = LCase$(archName)
                stage = "portable"
                srcP = PortablePath(fso.GetAbsolutePathName(srcPath))
                stage = "find"
                attId = AuditFindRegistrant(base, key, h, srcP, needEvent)
                stage = "uuid"
                If Len(attId) = 0 Then attId = NewUuid()
                If needEvent Then
                    stage = "cellref"
                    cellRef = wb.Name & "!" & it(0).Worksheet.Name & "!" & it(0).Address(False, False)
                    stage = "queue"
                    AuditQueue base, evs, key, archName, "登记引用", h, "", NOTE_REGISTER_INSERT, _
                               cellRef, CStr(it(3)), srcP, attId
                End If
                If UBound(it) >= 4 Then
                    it(4) = attId
                    CollReplace items, i, it
                End If
            End If
        End If
    Next i
    If evs.Count > 0 Then
        If Not AuditFlush(fso, attachDir, evs, base) Then
            For i = 1 To items.Count
                it = items(i)
                If UBound(it) >= 4 Then
                    it(4) = ""
                    CollReplace items, i, it
                End If
            Next i
            AuditRegisterInserts = "登记引用未持久化（" & lastBaselineError & "）"
            Exit Function
        End If
    End If
    If Len(skipList) > 0 Then AuditRegisterInserts = "部分文件未登记（" & Mid$(skipList, 2) & "）"
    Exit Function
Fail:
    AuditRegisterInserts = "登记引用未持久化（错误 " & Err.Number & "：" & Err.Description & "，阶段 " & stage & "）"
End Function

' 取锁（v1.9.4，M5 oracle 定稿：Win32 持句柄互斥，与 Re-Filing 同方案）：
' CreateFileW(RFsync.lock, GENERIC_READ|GENERIC_WRITE|DELETE, share=0, OPEN_ALWAYS)——他人持句柄时
' 打开即 sharing violation（等 100ms 重试，最多 10 秒失败关闭）；无活句柄的陈旧文件直接打开复用
' （不按 60 秒强抢；60 秒仅诊断）。成功后截断重写 owner token（uuid无连字符|PID|时间），句柄存入
' lockHeld（holdKey → Array(handle, token, depth)）持有到提交结束。本进程已持有同一把锁时只加
' 重入深度、立即成功。进程崩溃/强杀由 OS 回收句柄，他人即可打开接任
Private Function AuditLockAcquire(ByVal fso As Object, ByVal attachDir As String) As Boolean
    On Error Resume Next
    Dim lp As String, holdKey As String
    lp = AuditLockPath(attachDir)
    holdKey = LCase$(lp)
    If lockHeld Is Nothing Then Set lockHeld = CreateObject("Scripting.Dictionary")
    If lockHeld.Exists(holdKey) Then
        Dim held As Variant
        held = lockHeld(holdKey)
        held(2) = CLng(held(2)) + 1
        lockHeld(holdKey) = held
        AuditLockAcquire = True                        ' 可重入：本线程已持锁
        Exit Function
    End If
    If Not EnsureFolderDeep(fso, fso.GetParentFolderName(lp)) Then
        lastBaselineError = "无法创建目录 " & fso.GetParentFolderName(lp)
        Err.Clear
        Exit Function
    End If
    Dim token As String
    token = Replace(NewUuid(), "-", "") & "|" & GetCurrentProcessId() & "|" & IsoLocalNow()
    If Len(token) < 8 Then token = "al" & Format$(Timer * 1000, "0") & "|" & GetCurrentProcessId() & "|" & IsoLocalNow()  ' CoCreateGuid 异常（On Error 吞掉）时的兜底 token，仍保证非空唯一
    Const GENERIC_RW_DELETE As Long = &H80000000 Or &H40000000 Or &H10000   ' GENERIC_READ|GENERIC_WRITE|DELETE
    Const OPEN_ALWAYS As Long = 4
    Const FILE_ATTRIBUTE_NORMAL As Long = &H80
    Const ERR_SHARING_VIOLATION As Long = 32
    Const ERR_LOCK_VIOLATION As Long = 33
    Dim gle As Long, t0 As Date, lastErr As String
#If Win64 Then
    Dim h As LongPtr
#Else
    Dim h As Long
#End If
    lastErr = ""
    t0 = Now
    Do
        Err.Clear
        h = CreateFileW(StrPtr(lp), GENERIC_RW_DELETE, 0, 0, OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0)
        If h <> -1 And h <> 0 Then                     ' INVALID_HANDLE_VALUE(-1)；0 亦视为失败（防御）
            If AuditLockWriteToken(h, token) Then
                Err.Clear
                lockHeld(holdKey) = Array(h, token, 1)
                AuditLockAcquire = True
                Exit Function
            End If
            lastErr = "写入锁 token 失败（GetLastError=" & GetLastError() & "）"
            CloseHandle h                              ' 写不进 token：不当持有，关句柄后重试
        Else
            gle = GetLastError()
            If gle = ERR_SHARING_VIOLATION Or gle = ERR_LOCK_VIOLATION Then
                lastErr = "锁正被其他进程持有（sharing/lock violation，GetLastError=" & gle & "）"
            Else
                lastErr = "打开锁文件失败（GetLastError=" & gle & "）"
            End If
        End If
        If DateDiff("s", t0, Now) >= 10 Then Exit Do                  ' 等 10 秒仍拿不到锁
        Sleep 100
    Loop
    lastBaselineError = "归档操作记录正被其他程序写入（" & AUDITLOCK_FILE & " 被持有），等待 10 秒未获得写入锁，本次未写入（" & lastErr & "；" & lp & "）"
End Function

' 独占句柄内重写 owner token（截断到 0 → 写 → SetEndOfFile 去尾 → flush）。token 为纯 ASCII，
' 按 ANSI 字节写入（与 Re-Filing 的 UTF-8 编码对 ASCII 等价）
#If Win64 Then
Private Function AuditLockWriteToken(ByVal h As LongPtr, ByVal token As String) As Boolean
#Else
Private Function AuditLockWriteToken(ByVal h As Long, ByVal token As String) As Boolean
#End If
    On Error Resume Next
    Dim b() As Byte, written As Long, ok As Boolean
    b = StrConv(token, vbFromUnicode)
    SetFilePointer h, 0, 0, 0                          ' FILE_BEGIN
    ok = (WriteFile(h, VarPtr(b(0)), UBound(b) + 1, written, 0) <> 0) And (written = UBound(b) + 1)
    If ok Then ok = (SetEndOfFile(h) <> 0)
    If ok Then ok = (FlushFileBuffers(h) <> 0)
    AuditLockWriteToken = ok
    Err.Clear
End Function

' 独占句柄内读回 token（读不了/空 → ""）
#If Win64 Then
Private Function AuditLockReadToken(ByVal h As LongPtr) As String
#Else
Private Function AuditLockReadToken(ByVal h As Long) As String
#End If
    On Error Resume Next
    Dim b(0 To 255) As Byte, got As Long, s As String
    SetFilePointer h, 0, 0, 0                          ' FILE_BEGIN
    If ReadFile(h, VarPtr(b(0)), 256, got, 0) = 0 Then Exit Function
    If got > 0 Then
        s = StrConv(b, vbUnicode)                      ' ANSI 字节 → Unicode（token 纯 ASCII）
        AuditLockReadToken = Left$(s, got)
    End If
    Err.Clear
End Function

' 放锁：只减本进程的重入深度；归零且句柄内读回的 token 与本进程持有记录一致时，在句柄仍独占的
' 情况下 SetFileInformationByHandle(FileDispositionInfo, DeleteFile=True) 标记删除、再 CloseHandle
' ——删除随最后一个句柄关闭生效，绝不可能删到他人新建的锁；禁止 CloseHandle 后再 DeleteFile。
' token 不符或标记删除失败都不假装成功（原因记入 lastBaselineError），但句柄照常关闭释放互斥
Private Sub AuditLockRelease(ByVal fso As Object, ByVal attachDir As String)
    On Error Resume Next
    If lockHeld Is Nothing Then Exit Sub
    Dim holdKey As String, held As Variant
    holdKey = LCase$(AuditLockPath(attachDir))
    If Not lockHeld.Exists(holdKey) Then Exit Sub
    held = lockHeld(holdKey)
    If CLng(held(2)) > 1 Then
        held(2) = CLng(held(2)) - 1
        lockHeld(holdKey) = held
        Exit Sub
    End If
    lockHeld.Remove holdKey
    Dim token As String, disp As Byte
#If Win64 Then
    Dim h As LongPtr
#Else
    Dim h As Long
#End If
    h = held(0)
    token = CStr(held(1))
    If StrComp(AuditLockReadToken(h), token, vbBinaryCompare) = 0 Then
        disp = 1                                       ' FILE_DISPOSITION_INFO.DeleteFile = TRUE
        If SetFileInformationByHandle(h, 4, disp, 1) = 0 Then   ' FileDispositionInfo = 4
            lastBaselineError = "锁释放时标记删除失败（GetLastError=" & GetLastError() & "）；锁文件将残留为无主的陈旧文件，下次写入直接复用"
        End If
    Else
        lastBaselineError = "锁释放时句柄内 token 与持有记录不符；未标记删除，仅关闭句柄"
    End If
    CloseHandle h
    Err.Clear
End Sub

' 操作者（规格第三节 by）：Re-Filing 的归档人姓名存在时「姓名（电脑用户名）」，否则仅电脑用户名
' （与 Re-Filing 的 rf_operator_label 同口径：读 %USERPROFILE%\Documents\Re-Filing\archivist.json；读不到不影响）。会话内缓存
Private Function AuditOperator() As String
    Dim account As String, dispName As String, p As String, fso As Object, root As Variant, errText As String
    If auditOpLoaded Then
        AuditOperator = auditOpCache
        Exit Function
    End If
    account = Environ$("USERNAME")
    If Len(account) = 0 Then account = "未知用户"
    dispName = ""
    On Error Resume Next
    p = Environ$("USERPROFILE") & "\Documents\Re-Filing\archivist.json"
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(p) Then
        If JsonParse(ReadTextFileUtf8(fso, p), root, errText) Then
            If VarType(root) = vbObject Then dispName = Trim$(JsonStr(JsonGet(root, "name")))
        End If
    End If
    Err.Clear
    If Len(dispName) > 0 And StrComp(dispName, account, vbTextCompare) <> 0 Then
        auditOpCache = dispName & "（" & account & "）"
    ElseIf Len(dispName) > 0 Then
        auditOpCache = dispName
    Else
        auditOpCache = account
    End If
    auditOpLoaded = True
    AuditOperator = auditOpCache
End Function

' JSON 字符串字面量（带引号；与 Python json.dumps(ensure_ascii=False) 同口径，中文原样）
Private Function JStr(ByVal s As String) As String
    JStr = """" & JsonEscape(s) & """"
End Function

' 随机 UUID（契约 §2：新附件身份用 Windows CoCreateGuid，不用 Scriptlet.TypeLib；小写、带连字符）
Private Function NewUuid() As String
    Dim g As AL_GUID, hr As Long, i As Long, s As String
    hr = CoCreateGuid(g)
    If hr <> 0 Then Err.Raise vbObjectError + 592, "NewUuid", "CoCreateGuid 失败（HRESULT " & hr & "）"
    s = Right$("00000000" & Hex$(g.Data1), 8) & "-" & _
        Right$("0000" & Hex$(g.Data2), 4) & "-" & _
        Right$("0000" & Hex$(g.Data3), 4) & "-"
    For i = 0 To 1
        s = s & Right$("00" & Hex$(g.Data4(i)), 2)
    Next i
    s = s & "-"
    For i = 2 To 7
        s = s & Right$("00" & Hex$(g.Data4(i)), 2)
    Next i
    NewUuid = LCase$(s)
End Function

' 一行事件：17 字段，顺序 = 旧 15 字段 + attachment_id + job_id（契约 §2），分隔符与 json.dumps 默认相同
Private Function AuditLine(ByVal at As String, ByVal tool As String, ByVal byWhom As String, ByVal action As String, _
                           ByVal ver As Long, ByVal created As String, ByVal updated As String, _
                           ByVal cellRef As String, ByVal dispText As String, ByVal arch As String, _
                           ByVal archText As String, ByVal srcText As String, ByVal oldH As String, _
                           ByVal newH As String, ByVal note As String, ByVal attId As String, _
                           ByVal jobId As String) As String
    AuditLine = "{" & _
        """at"": " & JStr(at) & ", ""tool"": " & JStr(tool) & ", ""by"": " & JStr(byWhom) & _
        ", ""action"": " & JStr(action) & ", ""ver"": " & Trim$(Str$(ver)) & _
        ", ""created"": " & JStr(created) & ", ""updated"": " & JStr(updated) & _
        ", ""cell"": " & JStr(cellRef) & ", ""display"": " & JStr(dispText) & _
        ", ""arch"": " & JStr(arch) & ", ""arch_text"": " & JStr(archText) & ", ""src"": " & JStr(srcText) & _
        ", ""old"": " & JStr(oldH) & ", ""new"": " & JStr(newH) & ", ""note"": " & JStr(note) & _
        ", ""attachment_id"": " & JStr(attId) & ", ""job_id"": " & JStr(jobId) & "}"
End Function

' 追加 UTF-8（无 BOM）文本：VBA 原生二进制追加（Put 到文件末尾），不重写既有内容。
' 既有文件末尾不是换行时（上一写入者中途崩溃）先补一个 CRLF，保证新行独占一行；既有字节一律不动。
' 文件被别的程序以不允许写共享的方式打开时失败（FileShare.Read 锁定 → 追加失败，如实返回 False）
Private Function AppendUtf8NoBom(ByVal fso As Object, ByVal p As String, ByVal text As String) As Boolean
    On Error GoTo Fail
    Dim bytes() As Byte, n As Long, lastB As Byte, pre() As Byte
    If Len(text) = 0 Then
        AppendUtf8NoBom = True
        Exit Function
    End If
    bytes = Utf8Bytes(text)
    n = FreeFile
    Open p For Binary Access Read Write Lock Read Write As #n
    If LOF(n) > 0 Then
        Seek #n, LOF(n)
        Get #n, , lastB
        If lastB <> 10 Then
            pre = Utf8Bytes(vbCrLf)
            Put #n, LOF(n) + 1, pre
        End If
    End If
    Put #n, LOF(n) + 1, bytes
    Close #n
    AppendUtf8NoBom = True
    Exit Function
Fail:
    lastBaselineError = "写入失败：" & Err.Description      ' 调用方带进提示（AuditFlush 在本函数失败时不另设原因）
    AppendUtf8NoBom = False
    On Error Resume Next
    Close #n
    Err.Clear
End Function

' 台账条目集合（写事件的 src 字段用）；台账不存在或读不了 → Nothing（不影响调用方）
Private Function AuditLedgerItems(ByVal fso As Object, ByVal attachDir As String) As Collection
    Dim root As Object, p As String
    On Error Resume Next
    p = LedgerPath(attachDir)
    If fso.FileExists(p) Then
        Set root = LedgerLoad(fso, p, attachDir)
        If Not root Is Nothing Then Set AuditLedgerItems = ObjColl(root, "items")
    End If
    Err.Clear
End Function

' 台账里某个附件名对应的源文件可移植路径（文件夹条目也算；找不到 → ""）
Private Function AuditSrcOf(ByVal items As Variant, ByVal archName As String) As String
    Dim i As Long, v As Variant, it As Object
    If VarType(items) <> vbObject Then Exit Function
    If items Is Nothing Then Exit Function
    If Len(archName) = 0 Then Exit Function
    For i = 1 To items.Count
        CollGet items, i, v
        If VarType(v) = vbObject Then
            Set it = v
            If StrComp(JsonStr(JsonGet(it, "arch")), archName, vbTextCompare) = 0 Then
                AuditSrcOf = JsonStr(JsonGet(it, "path"))
                Exit Function
            End If
        End If
    Next i
End Function

' 工作簿里第一个指向 fullPath 的附件链接所在位置 / 显示文字（找不到或出错 → 空串）
Private Sub AuditFirstLinkCell(ByVal wb As Object, ByVal fso As Object, ByVal fullPath As String, _
                               ByRef cellRef As String, ByRef dispText As String)
    Dim ws As Object, hl As Object, rp As String
    cellRef = ""
    dispText = ""
    On Error Resume Next
    For Each ws In wb.Worksheets
        For Each hl In ws.Hyperlinks
            rp = fso.GetAbsolutePathName(ResolveLinkPath(fso, wb.Path, hl.Address))
            If StrComp(rp, fullPath, vbTextCompare) = 0 Then
                cellRef = wb.Name & "!" & ws.Name & "!" & hl.Range.Address(False, False)
                dispText = LinkDisplayText(hl)
                Exit Sub
            End If
        Next hl
    Next ws
    Err.Clear
End Sub

' 链接显示文字（取不到 → 空串，不抛错）
Private Function LinkDisplayText(ByVal hl As Object) As String
    On Error Resume Next
    LinkDisplayText = CStr(hl.TextToDisplay)
    If Err.Number <> 0 Then
        Err.Clear
        LinkDisplayText = ""
    End If
End Function

' 递归把文件夹内全部文件登记进归档操作记录（仅缺失键；键 = 小写相对子路径；note 注明断链修复）；
' 同时统计文件总数与失败数（哈希/遍历错误）。整批事件由调用方结束时一次写入
Private Sub RegisterFolderAudit(ByVal fso As Object, ByRef base As Object, ByVal evs As Collection, _
                                ByVal folderPath As String, ByVal attachDir As String, _
                                ByRef regCnt As Long, ByRef fileCnt As Long, ByRef failCnt As Long, _
                                ByVal cellRef As String, ByVal dispText As String)
    Dim f As Object, sf As Object, key As String, h As String, rel As String
    On Error Resume Next
    For Each f In fso.GetFolder(folderPath).Files
        fileCnt = fileCnt + 1
        rel = Mid$(f.Path, Len(attachDir) + 2)
        key = LCase$(rel)
        If Not base.Exists(key) Then
            h = HashFileCached(f.Path)
            If Len(h) > 0 Then
                AuditQueue base, evs, key, rel, "归集", h, "", NOTE_REGISTER_REPAIR, cellRef, dispText, ""
                regCnt = regCnt + 1
            Else
                failCnt = failCnt + 1
            End If
        End If
    Next f
    If Err.Number <> 0 Then failCnt = failCnt + 1: Err.Clear
    For Each sf In fso.GetFolder(folderPath).SubFolders
        RegisterFolderAudit fso, base, evs, sf.Path, attachDir, regCnt, fileCnt, failCnt, cellRef, dispText
    Next sf
    If Err.Number <> 0 Then failCnt = failCnt + 1: Err.Clear
End Sub

' 安全替换（独立小函数，便于失败注入测试）：把已校验的 tmp 替换到 dst。
' 顺序：清残留 .bak → dst 存在则 MoveFile dst→dst.bak → MoveFile tmp→dst；
' 后一步失败把 .bak 改回 dst 并返回 False；成功后删除 .bak。
' 契约：任何失败路径下，dst 处要么是原文件、要么是完整新文件，绝不两者同时消失。
Private Function ReplaceFileSafely(ByVal fso As Object, ByVal tmp As String, ByVal dst As String) As Boolean
    Dim bak As String, hadOrig As Boolean, mvErr As String
    bak = dst & ".bak"
    hadOrig = fso.FileExists(dst)
    On Error Resume Next
    If fso.FileExists(bak) Then fso.DeleteFile bak, True
    If hadOrig Then fso.MoveFile dst, bak
    If Err.Number <> 0 Then
        lastBaselineError = "备份原文件失败（" & Err.Description & "），正式文件未改动"
        Err.Clear
        ReplaceFileSafely = False
        Exit Function
    End If
    fso.MoveFile tmp, dst
    If Err.Number <> 0 Then
        mvErr = Err.Description
        Err.Clear
        If hadOrig Then fso.MoveFile bak, dst            ' 回滚：备份改回正式文件
        If Err.Number <> 0 Then
            lastBaselineError = "替换正式文件失败（" & mvErr & "），且回滚失败（" & Err.Description & _
                                "）——原文件完整保留在 " & bak & "，请人工改回"
        Else
            lastBaselineError = "替换正式文件失败（" & mvErr & "），已回滚为原文件"
        End If
        Err.Clear
        ReplaceFileSafely = False
        Exit Function
    End If
    If hadOrig Then fso.DeleteFile bak, True
    If Err.Number <> 0 Then Err.Clear                    ' .bak 残留不影响替换成功事实
    ReplaceFileSafely = True
End Function

'==================== 源文件台账（Re-Filing 对接，v1.8.0）====================
' 归档程序 Re-Filing（贡献者另行开发）在归档时把链接指向的源文件复制进附件夹、改写链接，并靠一份
' 「源文件台账」记住每个附件副本来自哪里、外部源文件后来变没变（它的变更检测 / 同步 / 找回原路径都读这份）。
' 对接规格（shake-hand\Re-Filing_源文件记录日志_对接规格(1).md）约定：AttachLink 每建立一个链接，就把
' 「这个单元格 → 原始源文件」并进 <附件夹>\_history\RFsource_ledger.json——
'   { "schema": 2, "created": "", "updated": "", "root": "", "docs": [...], "items": [...] }
'   docs[]：{ "file": 底稿文件名, "sheets": {}, "cells": [ { "at": "底稿名!工作表!单元格", "kind": "rel",
'            "source": "items[].key", "display": "链接显示文字", "arch": "附件副本文件名" } ] }
'   items[]：{ "key": 源文件首次登记的 SHA-256（文件夹为 dir:<小写绝对路径>）, "recorded": 首次登记时间,
'            "refs": ["at", ...], "path": 外部源文件的可移植路径, "hash": 当前内容 SHA-256, "size": 字节数,
'            "mtime": 修改时间（浮点秒）, "synced": 最近登记时间, "arch": "附件副本文件名",
'            "kind": "file" 或 "dir", "status": "active" }
' 它是「当前状态表」而不是流水：读 → 合并 → 写（规格第 7 节）——按 file / at / key 就地更新，保留
'   recorded 与 key（内容更新只改 hash），其他底稿、单元格、条目、字段一律原样保留。
' 文件样式与 Re-Filing 的 json.dump(ensure_ascii=False, indent=2) 逐字节一致：UTF-8 无 BOM、CRLF、
'   字段顺序保持、中文不转义、末尾一个换行；先写 .tmp 再安全替换。台账读不了或解析失败时失败关闭
'   （不写、只提示）——Re-Filing 读到坏文件会静默从空台账重来（rf_ledger_load），不能让半截文件出在我们这边。
' 这是维护者 2026-11-27 定的「中介机制必须独立在编辑中的账套文件之外」的落点：指纹不写进链接，改存
'   这份账套之外的记录；归档后 Re-Filing 按副本名（arch）与源哈希（key）与底稿对上。
' 只登记「归集」（建立链接）。附件删除同步撤登记（2.0 起）；附件版本更新暂不改动台账（会留下过期条目，由 Re-Filing 的
'   forget / check 口径兜住）；归档迁移时台账随附件夹一起走、单元格位置不变，无需改动。

' 台账路径：<附件夹>\_history\RFsource_ledger.json
Private Function LedgerPath(ByVal attachDir As String) As String
    LedgerPath = attachDir & "\" & LEDGER_DIR & "\" & LEDGER_FILE
End Function

' 新台账骨架（键的先后与 Re-Filing rf_ledger_load 的骨架相同）
Private Function LedgerNewRoot(ByVal rootDir As String) As Object
    Dim d As Object, c As Collection
    Set d = CreateObject("Scripting.Dictionary")
    d("schema") = Array("2")
    d("created") = ""
    d("updated") = ""
    d("root") = rootDir
    Set c = New Collection
    Set d("docs") = c
    Set c = New Collection
    Set d("items") = c
    Set LedgerNewRoot = d
End Function

' 一本底稿的节点：{ "file", "sheets": {}, "cells": [] }（sheets 是部件名→表名映射，AttachLink 拿不到部件名，
' 建空对象、不改动已有键——规格 7.3「只补充/更新键，不删已有键」）
Private Function LedgerNewDoc(ByVal fname As String) As Object
    Dim d As Object, o As Object, c As Collection
    Set d = CreateObject("Scripting.Dictionary")
    d("file") = fname
    Set o = CreateObject("Scripting.Dictionary")
    Set d("sheets") = o
    Set c = New Collection
    Set d("cells") = c
    Set LedgerNewDoc = d
End Function

Private Function LedgerNewCell(ByVal at As String, ByVal disp As String, ByVal archName As String) As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("at") = at
    d("kind") = "rel"
    d("source") = ""
    d("display") = disp
    d("arch") = archName
    Set LedgerNewCell = d
End Function

Private Function LedgerNewItem(ByVal key As String, ByVal nowS As String) As Object
    Dim d As Object, c As Collection
    Set d = CreateObject("Scripting.Dictionary")
    d("key") = key
    d("recorded") = nowS
    Set c = New Collection
    Set d("refs") = c
    Set LedgerNewItem = d
End Function

' 节点值的字符串形式：Null / Empty / 对象 / 数组 → ""；数字 → 原文；其余 → CStr（不因 Null 抛错）
Private Function JsonStr(ByVal v As Variant) As String
    Select Case VarType(v)
        Case vbString
            JsonStr = v
        Case vbBoolean
            If v Then
                JsonStr = "true"
            Else
                JsonStr = "false"
            End If
        Case vbEmpty, vbNull, vbObject
            JsonStr = ""
        Case Else
            If IsArray(v) Then
                JsonStr = CStr(v(0))
            Else
                JsonStr = CStr(v)
            End If
    End Select
End Function

' 取对象 d 里键 k 上的数组（Collection）；缺失或不是数组时新建一个空数组放回去
Private Function ObjColl(ByVal d As Object, ByVal k As String) As Collection
    Dim v As Variant, c As Collection
    DictGet d, k, v
    If VarType(v) = vbObject Then
        If TypeName(v) = "Collection" Then
            Set ObjColl = v
            Exit Function
        End If
    End If
    Set c = New Collection
    Set d(k) = c
    Set ObjColl = c
End Function

' ■ VBA 取值规则：Let 赋值（v = dict(key)、v = coll(i)）会触发对象的默认成员——Dictionary 的 Item 必须带参数，
'   直接报 450。凡是可能装着对象的值，一律经下面两个助手取出：对象用 Set 复制引用，其他直接赋值。
Private Sub DictGet(ByVal d As Variant, ByVal k As String, ByRef out As Variant)
    out = Empty
    On Error Resume Next
    If VarType(d) <> vbObject Then Exit Sub
    If Not d.Exists(k) Then Exit Sub
    If IsObject(d(k)) Then
        Set out = d(k)
    Else
        out = d(k)
    End If
    Err.Clear
End Sub

Private Sub CollGet(ByVal c As Collection, ByVal i As Long, ByRef out As Variant)
    If IsObject(c(i)) Then
        Set out = c(i)
    Else
        out = c(i)
    End If
End Sub

' 读节点上的字符串字段值（缺失、节点不是对象、值是对象 / 数组时返回空串）
Private Function JsonGet(ByVal node As Variant, ByVal k As String) As Variant
    Dim out As Variant
    DictGet node, k, out
    If IsObject(out) Then
        JsonGet = ""
    Else
        JsonGet = out
    End If
End Function

' 读台账：文件不存在 → 新骨架；读不了 / 顶层不是对象 / 解析失败 / items 不是数组 → 返回 Nothing，
' 原因写入 lastLedgerError（失败关闭：调用方不得再写）
Private Function LedgerLoad(ByVal fso As Object, ByVal p As String, ByVal rootDir As String) As Object
    lastLedgerError = ""
    On Error GoTo Fail
    Dim text As String, root As Variant, errText As String
    If Not fso.FileExists(p) Then
        Set LedgerLoad = LedgerNewRoot(rootDir)
        Exit Function
    End If
    text = ReadTextFileUtf8(fso, p)
    If Not JsonParse(text, root, errText) Then
        lastLedgerError = "台账无法解析（" & errText & "），未改动"
        Exit Function
    End If
    If VarType(root) <> vbObject Then
        lastLedgerError = "台账顶层不是 JSON 对象，未改动"
        Exit Function
    End If
    If TypeName(root) = "Collection" Then
        lastLedgerError = "台账顶层不是 JSON 对象（是数组），未改动"
        Exit Function
    End If
    If Not LedgerShape(root) Then Exit Function
    Set LedgerLoad = root
    Exit Function
Fail:
    lastLedgerError = "台账读取失败（" & Err.Description & "），未改动"
End Function

' 形状检查与补全（同 Re-Filing：items 必须是数组，docs / schema 缺了补默认值）
Private Function LedgerShape(ByVal root As Object) As Boolean
    On Error GoTo Fail
    LedgerShape = False
    Dim v As Variant, c As Collection
    DictGet root, "items", v
    If IsNull(v) Or IsEmpty(v) Then
        Set c = New Collection
        Set root("items") = c
    ElseIf VarType(v) <> vbObject Then
        lastLedgerError = "台账 items 不是数组，未改动"
        Exit Function
    ElseIf TypeName(v) <> "Collection" Then
        lastLedgerError = "台账 items 不是数组，未改动"
        Exit Function
    End If
    DictGet root, "docs", v
    If IsNull(v) Or IsEmpty(v) Then
        Set c = New Collection
        Set root("docs") = c
    End If
    If IsEmpty(JsonGet(root, "schema")) Then root("schema") = Array("2")
    LedgerShape = True
    Exit Function
Fail:
    lastLedgerError = "台账结构异常（" & Err.Description & "），未改动"
End Function

' 写台账：items 的 path 统一转可移植路径、刷新 updated（created 只写一次）、root 记项目根目录，
' 再按 indent=2 / CRLF / 末尾换行写临时文件并安全替换。失败返回 False，原因在 lastLedgerError
Private Function LedgerSave(ByVal fso As Object, ByVal p As String, ByVal root As Object, ByVal rootDir As String) As Boolean
    lastLedgerError = ""
    On Error GoTo Fail
    Dim items As Collection, i As Long, v As Variant, it As Object, raw As String
    Dim tmp As String, text As String
    If Not EnsureFolderDeep(fso, LedgerDirOf(p)) Then
        lastLedgerError = "无法创建目录 " & LedgerDirOf(p)
        GoTo Fail
    End If
    Set items = ObjColl(root, "items")
    For i = 1 To items.Count
        CollGet items, i, v
        If VarType(v) = vbObject Then
            Set it = v
            raw = JsonStr(JsonGet(it, "path"))
            If Len(raw) > 0 Then
                If InStr(raw, "%") = 0 Then it("path") = PortablePath(raw)
            End If
        End If
    Next i
    root("updated") = IsoLocalNow()
    If Len(JsonStr(JsonGet(root, "created"))) = 0 Then root("created") = root("updated")
    root("root") = rootDir
    If Not root.Exists("schema") Then root("schema") = Array("2")
    text = Replace(JsonDump(root), vbLf, vbCrLf) & vbCrLf
    tmp = p & ".tmp"
    If Not WriteTextFileUtf8NoBom(tmp, text) Then
        lastLedgerError = "临时文件写入失败：" & tmp
        GoTo Fail
    End If
    If Not ReplaceFileSafely(fso, tmp, p) Then
        lastLedgerError = lastBaselineError
        GoTo Fail
    End If
    LedgerSave = True
    Exit Function
Fail:
    If Len(lastLedgerError) = 0 Then lastLedgerError = "错误 " & Err.Number & "：" & Err.Description
    On Error Resume Next
    If Len(tmp) > 0 Then fso.DeleteFile tmp, True
    LedgerSave = False
    Err.Clear                                             ' 失败原因已入 lastLedgerError，不留 Err 给调用方误判
End Function

' 台账文件所在目录（<附件夹>\_history）
Private Function LedgerDirOf(ByVal ledgerFile As String) As String
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    LedgerDirOf = fso.GetParentFolderName(ledgerFile)
End Function

Private Function LedgerFindDoc(ByVal docs As Collection, ByVal fname As String) As Object
    Dim i As Long, v As Variant
    For i = 1 To docs.Count
        CollGet docs, i, v
        If VarType(v) = vbObject Then
            If StrComp(JsonStr(JsonGet(v, "file")), fname, vbBinaryCompare) = 0 Then
                Set LedgerFindDoc = v
                Exit Function
            End If
        End If
    Next i
End Function

Private Function LedgerFindCell(ByVal doc As Object, ByVal at As String) As Object
    Dim cells As Collection, i As Long, v As Variant
    If Not doc.Exists("cells") Then Exit Function
    If TypeName(doc("cells")) <> "Collection" Then Exit Function
    Set cells = doc("cells")
    For i = 1 To cells.Count
        CollGet cells, i, v
        If VarType(v) = vbObject Then
            If StrComp(JsonStr(JsonGet(v, "at")), at, vbBinaryCompare) = 0 Then
                Set LedgerFindCell = v
                Exit Function
            End If
        End If
    Next i
End Function

' 规格第 7 节第 5 条：先按 key 找条目；找不到再按 path 展开后的绝对路径找（大小写不敏感）
Private Function LedgerFindItem(ByVal root As Object, ByVal fso As Object, ByVal key As String, _
                                ByVal srcPath As String) As Object
    Dim items As Collection, i As Long, v As Variant, p As String
    Dim srcAbs As String, hit As Boolean
    Set items = ObjColl(root, "items")
    For i = 1 To items.Count
        CollGet items, i, v
        If VarType(v) = vbObject Then
            If StrComp(JsonStr(JsonGet(v, "key")), key, vbBinaryCompare) = 0 Then
                Set LedgerFindItem = v
                Exit Function
            End If
        End If
    Next i
    srcAbs = LCase$(fso.GetAbsolutePathName(srcPath))
    For i = 1 To items.Count
        CollGet items, i, v
        If VarType(v) = vbObject Then
            p = ExpandPortable(JsonStr(JsonGet(v, "path")))
            If Len(p) > 0 Then
                If StrComp(LCase$(fso.GetAbsolutePathName(p)), srcAbs, vbTextCompare) = 0 Then
                    Set LedgerFindItem = v
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

' 把 at 加进条目的 refs（已存在则不加）
Private Sub LedgerAddRef(ByVal it As Object, ByVal at As String)
    Dim refs As Collection, r As Variant
    Set refs = ObjColl(it, "refs")
    For Each r In refs
        If CStr(r) = at Then Exit Sub
    Next r
    refs.Add at
End Sub

' 把 at 从 key 对应条目的 refs 里去掉；refs 空了就删掉该条目（同 Re-Filing forget 的口径）
Private Sub LedgerDropRef(ByVal root As Object, ByVal key As String, ByVal at As String)
    Dim items As Collection, it As Object, i As Long, r As Variant, refs As Collection, newRefs As Collection, hit As Boolean
    Set items = ObjColl(root, "items")
    For i = 1 To items.Count
        If VarType(items(i)) = vbObject Then
            Set it = items(i)
            If StrComp(JsonStr(JsonGet(it, "key")), key, vbBinaryCompare) = 0 Then
                hit = False
                Set newRefs = New Collection
                Set refs = ObjColl(it, "refs")
                For Each r In refs
                    If CStr(r) = at Then
                        hit = True
                    Else
                        newRefs.Add r
                    End If
                Next r
                If hit Then
                    If newRefs.Count = 0 Then
                        items.Remove i
                    Else
                        Set it("refs") = newRefs
                    End If
                End If
                Exit Sub
            End If
        End If
    Next i
End Sub

' 规格 7.9：源文件本来就在本项目附件夹里——不登记外部源，清掉该单元格的 source 并从旧条目的 refs 里去掉
Private Sub LedgerForgetCell(ByVal root As Object, ByVal cellNode As Object, ByVal at As String)
    Dim oldKey As String
    oldKey = JsonStr(JsonGet(cellNode, "source"))
    cellNode("source") = ""
    If Len(oldKey) > 0 Then LedgerDropRef root, oldKey, at
End Sub

' 引用模型（2.0）：为本工作簿读出台账（附件夹下的 _history 台账；不存在/读取失败 → Nothing，
' 调用方按「无登记」处理，不得因此阻断）
Private Function LedgerLoadForWb(ByVal fso As Object, ByVal wb As Object) As Object
    On Error Resume Next
    Dim attachDir As String
    attachDir = fso.GetAbsolutePathName(wb.Path & "\" & ATTACH_FOLDER_NAME)
    Set LedgerLoadForWb = LedgerLoad(fso, LedgerPath(attachDir), wb.Path)
End Function

' 台账里是否存在某一格的有效登记（at = 底稿名!表名!单元格；source 为空的格子不算，规格 7.9）
Private Function LedgerHasCellAt(ByVal ledger As Object, ByVal wbName As String, ByVal cell As Object) As Boolean
    If ledger Is Nothing Then Exit Function
    Dim at As String, docs As Collection, i As Long, v As Variant, cellNode As Object
    at = wbName & "!" & cell.Worksheet.Name & "!" & cell.Address(False, False)
    Set docs = ObjColl(ledger, "docs")
    For i = 1 To docs.Count
        CollGet docs, i, v
        If VarType(v) = vbObject Then
            If StrComp(JsonStr(JsonGet(v, "file")), wbName, vbBinaryCompare) = 0 Then
                Set cellNode = LedgerFindCell(v, at)
                If Not cellNode Is Nothing Then
                    If Len(JsonStr(JsonGet(cellNode, "source"))) > 0 Then
                        LedgerHasCellAt = True
                        Exit Function
                    End If
                End If
            End If
        End If
    Next i
End Function

' 从台账移除某一格的登记：撤 refs（refs 空的条目随 LedgerDropRef 一并删除）、删格子节点。
' 「读 → 合并 → 写」整段在共同锁（RFsync.lock）内完成（v1.9.3：锁内重读，坏台账失败关闭）。
' 台账读不了/写不了/拿不到锁时返回 False 并给原因（链接已移除；残留登记由归档端按 at 对账清理）
Private Function LedgerRemoveCell(ByVal fso As Object, ByVal wb As Object, ByVal at As String, ByRef errText As String) As Boolean
    On Error GoTo Fail
    errText = ""
    Dim attachDir As String, p As String, root As Object, locked As Boolean
    locked = False
    attachDir = fso.GetAbsolutePathName(wb.Path & "\" & ATTACH_FOLDER_NAME)
    p = LedgerPath(attachDir)
    If Not EnsureFolderDeep(fso, fso.GetParentFolderName(p)) Then
        errText = "无法创建目录 " & fso.GetParentFolderName(p)
        Err.Clear
        Exit Function
    End If
    If Not AuditLockAcquire(fso, attachDir) Then
        errText = lastBaselineError
        Exit Function
    End If
    locked = True
    Set root = LedgerLoad(fso, p, wb.Path)              ' 锁内重读
    If root Is Nothing Then
        errText = lastLedgerError
        AuditLockRelease fso, attachDir
        Exit Function
    End If
    Dim doc As Object, cellNode As Object
    Set doc = LedgerFindDoc(ObjColl(root, "docs"), wb.Name)
    If doc Is Nothing Then
        LedgerRemoveCell = True: AuditLockRelease fso, attachDir: Exit Function   ' 无登记视为已清
    End If
    Dim cells As Collection, i As Long, v As Variant, found As Boolean
    Set cells = ObjColl(doc, "cells")
    For i = 1 To cells.Count
        CollGet cells, i, v
        If VarType(v) = vbObject Then
            If StrComp(JsonStr(JsonGet(v, "at")), at, vbBinaryCompare) = 0 Then
                Set cellNode = v
                found = True
                Exit For
            End If
        End If
    Next i
    If Not found Then
        LedgerRemoveCell = True: AuditLockRelease fso, attachDir: Exit Function   ' 无登记视为已清
    End If
    LedgerForgetCell root, cellNode, at                 ' 撤 refs（refs 空的条目一并删除）
    cells.Remove i
    If Not LedgerSave(fso, p, root, wb.Path) Then
        errText = lastLedgerError
        AuditLockRelease fso, attachDir
        Exit Function
    End If
    AuditLockRelease fso, attachDir
    LedgerRemoveCell = True
    Exit Function
Fail:
    errText = "错误 " & Err.Number & "：" & Err.Description
    LedgerRemoveCell = False
    If locked Then AuditLockRelease fso, attachDir
End Function

' 把「cell 上的链接 ← 原始源 srcPath（附件副本 archName、显示文字 disp）」并进台账（规格第 7 节）。
' 先取齐源文件签名再动树：签名取不到时树保持原样、返回 False 并说明是哪一条。
' attId（v1.9.2，契约 §1/§2）：登记引用持久化成功后的 attachment_id，作投影写进 item/cell；
' 空 = 不写该键（目录引用、直接台账登记等无 ID 场景）
Private Function LedgerRegister(ByVal root As Object, ByVal fso As Object, ByVal wb As Object, ByVal cell As Object, _
                                ByVal srcPath As String, ByVal archName As String, ByVal disp As String, _
                                ByVal attachDir As String, ByRef errText As String, _
                                Optional ByVal attId As String = "") As Boolean
    On Error GoTo Fail
    errText = ""
    Dim docs As Collection, items As Collection, doc As Object, cellNode As Object, it As Object
    Dim at As String, fname As String, nowS As String, isDir As Boolean, inArchive As Boolean
    Dim h As String, key As String, oldKey As String, sizeText As String, mtimeText As String, stage As String
    stage = "取单元格位置"
    fname = wb.Name
    at = fname & "!" & cell.Worksheet.Name & "!" & cell.Address(False, False)
    stage = "取源文件签名"
    isDir = fso.FolderExists(srcPath)
    inArchive = IsSubPathOf(fso.GetAbsolutePathName(srcPath), attachDir)
    h = ""
    sizeText = ""
    mtimeText = ""
    If Not inArchive Then
        If isDir Then
            key = "dir:" & LCase$(fso.GetAbsolutePathName(srcPath))
            sizeText = "0"
            mtimeText = "0"
        Else
            h = HashFileCached(srcPath)
            If Len(h) = 0 Then
                errText = fso.GetFileName(srcPath) & "（源文件哈希不可用）"
                Exit Function
            End If
            If Not FileSig(srcPath, sizeText, mtimeText) Then
                errText = fso.GetFileName(srcPath) & "（读不到大小或修改时间）"
                Exit Function
            End If
            key = h
        End If
    End If
    nowS = IsoLocalNow()
    stage = "定位底稿"
    Set docs = ObjColl(root, "docs")
    Set items = ObjColl(root, "items")
    Set doc = LedgerFindDoc(docs, fname)
    If doc Is Nothing Then
        Set doc = LedgerNewDoc(fname)
        docs.Add doc
    End If
    stage = "定位单元格"
    Set cellNode = LedgerFindCell(doc, at)
    If cellNode Is Nothing Then
        Set cellNode = LedgerNewCell(at, disp, archName)
        ObjColl(doc, "cells").Add cellNode
    End If
    If inArchive Then
        stage = "清外部源"
        LedgerForgetCell root, cellNode, at
        On Error Resume Next
        cellNode.Remove "attachment_id"             ' 改指附件夹内文件：外部登记投影随之撤下
        On Error GoTo Fail
    Else
        stage = "定位条目"
        Set it = LedgerFindItem(root, fso, key, srcPath)
        If it Is Nothing Then
            Set it = LedgerNewItem(key, nowS)
            items.Add it
        End If
        key = JsonStr(JsonGet(it, "key"))           ' 身份键以条目为准：内容更新只改 hash，不改 key
        stage = "换源时清旧引用"
        oldKey = JsonStr(JsonGet(cellNode, "source"))
        If Len(oldKey) > 0 Then
            If StrComp(oldKey, key, vbBinaryCompare) <> 0 Then LedgerDropRef root, oldKey, at
        End If
        stage = "登记引用"
        LedgerAddRef it, at
        stage = "更新条目"
        ' 原地更新；键的先后与 Re-Filing 的 it.update(path, hash, size, mtime, synced, arch, kind, status) 一致
        it("path") = srcPath                       ' 保存时统一转可移植路径（同 rf_ledger_save）
        it("hash") = h
        it("size") = Array(sizeText)
        it("mtime") = Array(mtimeText)
        it("synced") = nowS
        it("arch") = archName
        it("kind") = IIf(isDir, "dir", "file")
        it("status") = "active"
        If Len(attId) > 0 Then it("attachment_id") = attId      ' attachment_id 投影（契约 §2，附加在既有键之后）
        cellNode("source") = key
    End If
    cellNode("arch") = archName
    cellNode("display") = disp
    If Len(attId) > 0 Then cellNode("attachment_id") = attId
    LedgerRegister = True
    Exit Function
Fail:
    errText = fso.GetFileName(srcPath) & "：错误 " & Err.Number & " " & Err.Description & "（阶段：" & stage & "）"
    LedgerRegister = False
End Function

' 一批「刚建立的链接 → 原始源」并入台账（读 → 合并 → 写，整批只落盘一次）。
' items：Collection，元素为 Array(链接所在单元格, 原始源路径, 附件副本文件名, 显示文字)。
' 共同锁契约（v1.9.3）：大文件哈希/签名在锁外预取（HashFileCached 缓存预热），
' 「读台账 → 合并 → 写回」整段在共同锁（RFsync.lock）内完成——锁内重读，不拿锁外读到的旧树直接写，
' 坏台账失败关闭（不当空台账覆盖）。与 AuditFlush 嵌套时经锁的可重入不会死锁。
' 返回 True = 全部登记；False 时 failNote 带原因（调用方如实提示，链接不受影响）
Private Function LedgerWriteBatch(ByVal wb As Object, ByVal fso As Object, ByVal attachDir As String, _
                                  ByVal items As Collection, ByRef failNote As String) As Boolean
    failNote = ""
    lastLedgerError = ""
    On Error GoTo Fail
    If items.Count = 0 Then
        LedgerWriteBatch = True
        Exit Function
    End If
    ' 锁外预取：源文件哈希与签名（大文件计算不占用共同锁；LedgerRegister 内经缓存命中）
    Dim itPre As Variant
    For Each itPre In items
        If fso.FileExists(CStr(itPre(1))) Then
            If Not IsSubPathOf(fso.GetAbsolutePathName(CStr(itPre(1))), attachDir) Then
                HashFileCached CStr(itPre(1))
                Dim szPre As String, mtPre As String
                FileSig CStr(itPre(1)), szPre, mtPre
            End If
        End If
    Next itPre
    Dim p As String, root As Object, it As Variant, recErr As String, skipped As Long, skipList As String
    Dim locked As Boolean
    locked = False
    p = LedgerPath(attachDir)
    If Not EnsureFolderDeep(fso, fso.GetParentFolderName(p)) Then
        failNote = "无法创建目录 " & fso.GetParentFolderName(p)
        LedgerWriteBatch = False
        Err.Clear
        Exit Function
    End If
    If Not AuditLockAcquire(fso, attachDir) Then
        failNote = lastBaselineError
        LedgerWriteBatch = False
        Exit Function
    End If
    locked = True
    Set root = LedgerLoad(fso, p, wb.Path)          ' 锁内重读：以磁盘最新为准合并
    If root Is Nothing Then
        failNote = lastLedgerError
        LedgerWriteBatch = False
        AuditLockRelease fso, attachDir
        Exit Function
    End If
    For Each it In items
        recErr = ""
        Dim itAttId As String
        itAttId = ""
        If IsArray(it) Then
            If UBound(it) >= 4 Then itAttId = CStr(it(4))     ' attachment_id 投影（AuditRegisterInserts 回写）
        End If
        If Not LedgerRegister(root, fso, wb, it(0), CStr(it(1)), CStr(it(2)), CStr(it(3)), attachDir, recErr, itAttId) Then
            skipped = skipped + 1
            skipList = skipList & "、" & recErr
        End If
    Next it
    If skipped = items.Count Then
        failNote = skipped & " 条未能登记（" & Mid$(skipList, 2) & "），台账未改动"
        LedgerWriteBatch = False
        AuditLockRelease fso, attachDir
        Exit Function
    End If
    If Not LedgerSave(fso, p, root, wb.Path) Then
        failNote = lastLedgerError
        LedgerWriteBatch = False
        AuditLockRelease fso, attachDir
        Exit Function
    End If
    AuditLockRelease fso, attachDir
    If skipped > 0 Then
        failNote = skipped & " 条未能登记（" & Mid$(skipList, 2) & "），其余已写入"
        LedgerWriteBatch = False
    Else
        LedgerWriteBatch = True
    End If
    Exit Function
Fail:
    failNote = "错误 " & Err.Number & "：" & Err.Description
    LedgerWriteBatch = False
    If locked Then AuditLockRelease fso, attachDir    ' 只放本次拿到的锁（外层持锁时的失败不得减外层深度）
End Function

' 为 targetCell 上刚建立的链接登记一条台账（界面包装与自动化直调）。srcPath 是原始源文件或源文件夹，
' archName 是附件夹里的副本文件名（文件夹引用为副本文件夹名）。返回 "" = 已写入；否则为「失败：…」说明。
Public Function AttachLink_LedgerRegister(ByVal targetCell As Object, ByVal srcPath As String, ByVal archName As String) As String
    On Error GoTo Fail
    If targetCell Is Nothing Then
        AttachLink_LedgerRegister = "失败：未提供链接所在单元格。"
        Exit Function
    End If
    If Len(srcPath) = 0 Then
        AttachLink_LedgerRegister = "失败：未提供原始源路径。"
        Exit Function
    End If
    Dim wb As Object, fso As Object, attachDir As String, disp As String
    Dim recs As Collection, note As String
    Set wb = targetCell.Worksheet.Parent
    If wb Is Nothing Or Len(wb.Path) = 0 Then
        AttachLink_LedgerRegister = "失败：链接所在底稿尚未保存。"
        Exit Function
    End If
    Set fso = CreateObject("Scripting.FileSystemObject")
    ResetHashCache                                ' 独立入口：不复用上一次 Core 的哈希缓存（含当时的失败结果）
    If fso.FolderExists(srcPath) Then srcPath = fso.GetFolder(srcPath).Path    ' 规范化（去尾部反斜杠）
    If Len(archName) = 0 Then archName = fso.GetFileName(srcPath)
    attachDir = wb.Path & "\" & ATTACH_FOLDER_NAME
    disp = ""
    On Error Resume Next
    disp = CStr(targetCell.Hyperlinks(1).TextToDisplay)
    If Err.Number <> 0 Then
        Err.Clear
        disp = ""
    End If
    On Error GoTo Fail
    If Len(disp) = 0 Then disp = DisplayName(archName, fso)
    Set recs = New Collection
    recs.Add Array(targetCell, srcPath, archName, disp)
    If LedgerWriteBatch(wb, fso, attachDir, recs, note) Then
        AttachLink_LedgerRegister = ""
    Else
        AttachLink_LedgerRegister = "失败：" & note
    End If
    Exit Function
Fail:
    AttachLink_LedgerRegister = "失败：AttachLink_LedgerRegister - " & Err.Description
End Function

' 测试/诊断入口（纯函数，不读写文件）：可移植路径规则（见 PortablePath）
Public Function AttachLink_TestPortablePath(ByVal p As String) As String
    AttachLink_TestPortablePath = PortablePath(p)
End Function

' 测试入口（仅测试脚本使用）：共同锁可重入与 owner 校验演练（v1.9.3）。
' 返回 "ok" 或第一个不符项的说明。步骤：两次 Acquire（第二次应重入立即成功）→ 锁文件在 →
' 第一次 Release（深度未归零，锁文件必须还在）→ 第二次 Release（归零且 owner 相符，锁文件应删）→
' 放一个他人 token 的锁文件，本进程 Release（未持有）不得删除它
Public Function AttachLink_TestLockReentrant(ByVal attachDir As String) As String
    On Error GoTo Fail
    Dim fso As Object, lp As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    lp = AuditLockPath(attachDir)
    EnsureFolderDeep fso, fso.GetParentFolderName(lp)
    If lockHeld Is Nothing Then Set lockHeld = CreateObject("Scripting.Dictionary")
    If lockHeld.Exists(LCase$(lp)) Then AttachLink_TestLockReentrant = "前置失败：锁已被本会话持有": Exit Function
    If fso.FileExists(lp) Then AttachLink_TestLockReentrant = "前置失败：锁文件已存在": Exit Function
    If Not AuditLockAcquire(fso, attachDir) Then AttachLink_TestLockReentrant = "第一次取锁失败：" & lastBaselineError: Exit Function
    If Not AuditLockAcquire(fso, attachDir) Then AttachLink_TestLockReentrant = "重入取锁失败（不应等待/失败）": AuditLockRelease fso, attachDir: Exit Function
    If Not fso.FileExists(lp) Then AttachLink_TestLockReentrant = "持锁期间锁文件不存在": GoTo CleanFail
    AuditLockRelease fso, attachDir
    If Not fso.FileExists(lp) Then AttachLink_TestLockReentrant = "深度未归零时锁文件被提前删除": GoTo CleanFail
    AuditLockRelease fso, attachDir
    If fso.FileExists(lp) Then AttachLink_TestLockReentrant = "深度归零且 owner 相符时锁文件未删除": GoTo CleanFail
    ' 他人锁：内容不是本进程的 token，Release（未持有记录）不得删除
    Dim f As Object
    Set f = fso.CreateTextFile(lp, True, False)
    f.Write "0123456789abcdef0123456789abcdef|99999|2000-01-01T00:00:00"
    f.Close
    AuditLockRelease fso, attachDir
    If Not fso.FileExists(lp) Then AttachLink_TestLockReentrant = "非 owner 的 Release 删除了他人锁文件": Exit Function
    fso.DeleteFile lp, True
    AttachLink_TestLockReentrant = "ok"
    Exit Function
CleanFail:
    On Error Resume Next
    Do While lockHeld.Exists(LCase$(lp))               ' 逐层放锁（含关闭句柄），不直接删持有记录
        AuditLockRelease fso, attachDir
    Loop
    If fso.FileExists(lp) Then fso.DeleteFile lp, True
    Exit Function
Fail:
    AttachLink_TestLockReentrant = "错误 " & Err.Number & "：" & Err.Description
End Function

' 测试入口（仅测试脚本使用）：持锁不释放（跨语言 owner 测试用——外部随后以错误 token 尝试释放，
' 必须失败且锁文件保留；share=0 时外部甚至读不开锁文件）。返回 "ok|<token>" 或失败原因
' 测试入口（仅测试脚本使用）：走真实 ReFilingCreateJob 生成 RFjob（M2：attachment_ids 从当前
' audit 登记快照收集）。成功返回 "ok|<job路径>"，失败返回原因
Public Function AttachLink_TestCreateJob(ByVal rootDir As String, ByVal attachDir As String) As String
    On Error GoTo Fail
    Dim fso As Object, errText As String, p As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    p = ReFilingCreateJob(fso, rootDir, attachDir, errText)
    If Len(p) > 0 Then
        AttachLink_TestCreateJob = "ok|" & p
    Else
        AttachLink_TestCreateJob = "失败：" & errText
    End If
    Exit Function
Fail:
    AttachLink_TestCreateJob = "错误 " & Err.Number & "：" & Err.Description
End Function

Public Function AttachLink_TestLockHold(ByVal attachDir As String) As String
    On Error GoTo Fail
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    EnsureFolderDeep fso, attachDir & "\" & LEDGER_DIR
    If AuditLockAcquire(fso, attachDir) Then
        Dim held As Variant
        held = lockHeld(LCase$(AuditLockPath(attachDir)))
        AttachLink_TestLockHold = "ok|" & CStr(held(1))
    Else
        AttachLink_TestLockHold = "取锁失败：" & lastBaselineError
    End If
    Exit Function
Fail:
    AttachLink_TestLockHold = "错误 " & Err.Number & "：" & Err.Description
End Function

' 测试入口（仅测试脚本使用）：释放 AttachLink_TestLockHold 持有的锁。返回 "ok" 或失败原因
Public Function AttachLink_TestLockReleaseHeld(ByVal attachDir As String) As String
    On Error GoTo Fail
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    AuditLockRelease fso, attachDir
    If CreateObject("Scripting.FileSystemObject").FileExists(AuditLockPath(attachDir)) Then
        AttachLink_TestLockReleaseHeld = "释放后锁文件仍在"
    Else
        AttachLink_TestLockReleaseHeld = "ok"
    End If
    Exit Function
Fail:
    AttachLink_TestLockReleaseHeld = "错误 " & Err.Number & "：" & Err.Description
End Function

' 测试入口（仅测试脚本使用）：竞争演练——连续 n 次取锁/放锁（与并行运行的 Re-Filing 侧
' rf_sync_lock 循环互抢同一把锁）。任一次取锁失败即返回 "fail:…"，全部完成返回 "ok:<n>"
Public Function AttachLink_TestLockLoop(ByVal attachDir As String, ByVal n As Long) As String
    On Error GoTo Fail
    Dim fso As Object, i As Long
    Set fso = CreateObject("Scripting.FileSystemObject")
    EnsureFolderDeep fso, attachDir & "\" & LEDGER_DIR
    For i = 1 To n
        If Not AuditLockAcquire(fso, attachDir) Then
            AttachLink_TestLockLoop = "fail:第 " & i & " 次取锁失败：" & lastBaselineError
            Exit Function
        End If
        AuditLockRelease fso, attachDir
    Next i
    AttachLink_TestLockLoop = "ok:" & n
    Exit Function
Fail:
    AttachLink_TestLockLoop = "fail:错误 " & Err.Number & "：" & Err.Description
End Function

' 测试入口（仅测试脚本使用）：父快照复核（v1.9.3）——排队一条「归集」事件后，模拟第三方在落盘前
' 对同一 arch 追加了异哈希事件，AuditFlush 必须失败关闭（不静默接着写）。
' 返回 "blocked:" & 原因 = 符合预期；否则为不符项说明
Public Function AttachLink_TestFlushStaleParent(ByVal attachDir As String, ByVal key As String, ByVal thirdHash As String) As String
    On Error GoTo Fail
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    EnsureFolderDeep fso, attachDir & "\" & LEDGER_DIR
    Dim st As Long, base As Object, evs As Collection
    Set base = AuditLoadEx(fso, attachDir, st)
    If st = 2 Then AttachLink_TestFlushStaleParent = "前置失败：记录不可读": Exit Function
    Set evs = New Collection
    AuditQueue base, evs, LCase$(key), key, "归集", String$(64, "a"), "", "（父快照测试）", "", "", ""
    ' 第三方插队：同 arch、异哈希、另一个 ID 的合法事件行直接落盘（绕过本进程快照）
    Dim thirdLine As String, at As String
    at = IsoLocalNow()
    thirdLine = AuditLine(at, "Re-Filing test", "tester", "归集", 1, at, at, "", "", LCase$(key), key, "", "", _
                          LCase$(thirdHash), "（第三方插队）", Replace(NewUuid(), "-", ""), "") & vbCrLf
    If Not AppendUtf8NoBom(fso, AuditPath(attachDir), thirdLine) Then
        AttachLink_TestFlushStaleParent = "前置失败：第三方行写入失败"
        Exit Function
    End If
    If AuditFlush(fso, attachDir, evs, base) Then
        AttachLink_TestFlushStaleParent = "父快照已变但仍写入成功（应失败关闭）"
    Else
        AttachLink_TestFlushStaleParent = "blocked:" & lastBaselineError
    End If
    Exit Function
Fail:
    AttachLink_TestFlushStaleParent = "错误 " & Err.Number & "：" & Err.Description
End Function

' 源文件签名：字节数与修改时间（浮点秒，UTC，与 Python os.stat 的 st_mtime 同源）。一次 GetFileAttributesExW
' 取齐，不经本地时区换算。失败返回 False
Private Function FileSig(ByVal path As String, ByRef sizeText As String, ByRef mtimeText As String) As Boolean
    On Error GoTo Fail
    Dim fi As FILE_ATTRIBUTE_DATA
    If GetFileAttributesExW(StrPtr(path), 0, fi) = 0 Then Exit Function
    sizeText = Format$(UnsignedCur(fi.nFileSizeHigh) * CCur(4294967296#) + UnsignedCur(fi.nFileSizeLow), "0")
    mtimeText = PyFloatText((UnsignedDbl(fi.ftLastWriteTimeHigh) * 4294967296# + UnsignedDbl(fi.ftLastWriteTimeLow)) / 10000000# - 11644473600#)
    FileSig = True
    Exit Function
Fail:
    FileSig = False
End Function

' Long 按无符号 32 位转 Currency（大小用：精确整数）
Private Function UnsignedCur(ByVal v As Long) As Currency
    If v < 0 Then
        UnsignedCur = CCur(v) + CCur(4294967296#)
    Else
        UnsignedCur = CCur(v)
    End If
End Function

' Long 按无符号 32 位转 Double（FILETIME 用：数值超出 Currency 范围）
Private Function UnsignedDbl(ByVal v As Long) As Double
    If v < 0 Then
        UnsignedDbl = CDbl(v) + 4294967296#
    Else
        UnsignedDbl = CDbl(v)
    End If
End Function

' 浮点数的 JSON 文本：Python repr 风格——整数值也带 .0
Private Function PyFloatText(ByVal d As Double) As String
    Dim s As String
    s = Trim$(Str$(d))
    If InStr(s, ".") = 0 Then s = s & ".0"
    PyFloatText = s
End Function

' 占位符路径展开（与 Re-Filing rf_resolve_path 的常用路径一致：先环境变量，OneDrive 取三个变量里第一个非空的）
Private Function ExpandPortable(ByVal p As String) As String
    Dim od As String
    ExpandPortable = p
    If Len(p) = 0 Then Exit Function
    If InStr(1, p, "%USERPROFILE%", vbTextCompare) > 0 Then
        ExpandPortable = Replace(ExpandPortable, "%USERPROFILE%", Environ$("USERPROFILE"), 1, -1, vbTextCompare)
    End If
    If InStr(1, ExpandPortable, "%OneDrive%", vbTextCompare) > 0 Then
        od = OneDriveRoot()
        If Len(od) > 0 Then ExpandPortable = Replace(ExpandPortable, "%OneDrive%", od, 1, -1, vbTextCompare)
    End If
End Function

Private Function OneDriveRoot() As String
    OneDriveRoot = Environ$("OneDrive")
    If Len(OneDriveRoot) = 0 Then OneDriveRoot = Environ$("OneDriveConsumer")
    If Len(OneDriveRoot) = 0 Then OneDriveRoot = Environ$("OneDriveCommercial")
    If Len(OneDriveRoot) > 3 Then
        If Right$(OneDriveRoot, 1) = "\" Then OneDriveRoot = Left$(OneDriveRoot, Len(OneDriveRoot) - 1)
    End If
End Function

' 可移植路径（规格第 9 节；与 Re-Filing rf_store_path 同规则）：按最长匹配根，把 OneDrive（三个环境变量
' 都算）与 USERPROFILE 的根换成 %同名% 占位符（目录边界、大小写不敏感）；都不匹配时原样返回。
Private Function PortablePath(ByVal p As String) As String
    Dim roots(1 To 4) As String, tags(1 To 4) As String, root As String
    Dim i As Long, best As Long, bestLen As Long
    roots(1) = Environ$("USERPROFILE")
    tags(1) = "%USERPROFILE%"
    roots(2) = Environ$("OneDrive")
    tags(2) = "%OneDrive%"
    roots(3) = Environ$("OneDriveConsumer")
    tags(3) = "%OneDrive%"
    roots(4) = Environ$("OneDriveCommercial")
    tags(4) = "%OneDrive%"
    For i = 1 To 4
        root = roots(i)
        If Len(root) > 3 Then
            If Right$(root, 1) = "\" Then root = Left$(root, Len(root) - 1)
        End If
        If Len(root) > bestLen Then
            If IsSubPathOf(p, root) Then
                best = i
                bestLen = Len(root)
                roots(i) = root
            End If
        End If
    Next i
    If best = 0 Then
        PortablePath = p
    Else
        PortablePath = tags(best) & Mid$(p, Len(roots(best)) + 1)
    End If
End Function

' 本机本地时间 YYYY-MM-DDTHH:MM:SS（无时区、无毫秒；逐项取值再拼，不受区域设置影响）
Private Function IsoLocalNow() As String
    Dim d As Date
    d = Now
    IsoLocalNow = Format$(Year(d), "0000") & "-" & Format$(Month(d), "00") & "-" & Format$(Day(d), "00") & _
                  "T" & Format$(Hour(d), "00") & ":" & Format$(Minute(d), "00") & ":" & Format$(Second(d), "00")
End Function

' ---- 通用 JSON（够用即可）：解析 / 输出 ----
' 对象 → Scripting.Dictionary（保持键顺序），数组 → Collection，数字 → 单元素 Variant 数组（唯一元素
' 是 JSON 原文，输出时原样写出；新数字由调用方生成文本），其余为 String / Boolean / Null。
' 输出与 Python json.dumps(ensure_ascii=False, indent=2) 一致：两空格缩进、": " 与 ", " 分隔、
' 空容器写 {} / []、中文不转义。

' 整棵树输出为一个字符串（换行为 LF，调用方按需转 CRLF）
Private Function JsonDump(ByVal root As Variant) As String
    Dim chunks As Collection, v As Variant, arr() As String, i As Long, n As Long
    Set chunks = New Collection
    Set jOut = chunks
    JsonEmit root, 0
    n = chunks.Count
    If n = 0 Then
        JsonDump = ""
        Exit Function
    End If
    ReDim arr(1 To n)
    i = 0
    For Each v In chunks
        i = i + 1
        arr(i) = CStr(v)
    Next v
    JsonDump = Join(arr, "")
End Function

Private Sub JsonEmit(ByVal node As Variant, ByVal indent As Long)
    Dim t As VbVarType
    t = VarType(node)
    Select Case t
        Case vbString
            jOut.Add """" & JsonEscape(CStr(node)) & """"
        Case vbBoolean
            If node Then
                jOut.Add "true"
            Else
                jOut.Add "false"
            End If
        Case vbNull, vbEmpty
            jOut.Add "null"
        Case vbObject
            If TypeName(node) = "Collection" Then
                JsonEmitArray node, indent
            Else
                JsonEmitObject node, indent
            End If
        Case Else
            If IsArray(node) Then jOut.Add CStr(node(0))
    End Select
End Sub

Private Sub JsonEmitObject(ByVal d As Object, ByVal indent As Long)
    Dim k As Variant, inner As String, first As Boolean
    inner = String$(indent + 2, " ")
    If d.Count = 0 Then
        jOut.Add "{}"
        Exit Sub
    End If
    jOut.Add "{"
    first = True
    For Each k In d.Keys
        If Not first Then jOut.Add ","
        first = False
        jOut.Add vbLf & inner & """" & JsonEscape(CStr(k)) & """: "
        JsonEmit d(k), indent + 2
    Next k
    jOut.Add vbLf & String$(indent, " ") & "}"
End Sub

Private Sub JsonEmitArray(ByVal c As Collection, ByVal indent As Long)
    Dim v As Variant, inner As String, first As Boolean
    inner = String$(indent + 2, " ")
    If c.Count = 0 Then
        jOut.Add "[]"
        Exit Sub
    End If
    jOut.Add "["
    first = True
    For Each v In c
        If Not first Then jOut.Add ","
        first = False
        jOut.Add vbLf & inner
        JsonEmit v, indent + 2
    Next v
    jOut.Add vbLf & String$(indent, " ") & "]"
End Sub

' JSON 字符串转义：只转义必须转义的（\、"、控制字符），中文等非 ASCII 原样输出
Private Function JsonEscape(ByVal s As String) As String
    Dim out As String, i As Long, ch As String, code As Long
    out = ""
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536
        Select Case code
            Case 34: out = out & "\"""
            Case 92: out = out & "\\"
            Case 8: out = out & "\b"
            Case 12: out = out & "\f"
            Case 10: out = out & "\n"
            Case 13: out = out & "\r"
            Case 9: out = out & "\t"
            Case Else
                If code < 32 Then
                    out = out & "\u00" & Right$("0" & Hex$(code), 2)
                Else
                    out = out & ch
                End If
        End Select
    Next i
    JsonEscape = out
End Function

' 解析一份 JSON 文本（容忍开头 BOM）。成功返回 True 且 root 为节点树；失败返回 False，errText 带原因
Private Function JsonParse(ByVal text As String, ByRef root As Variant, ByRef errText As String) As Boolean
    jText = text
    jPos = 1
    jErr = ""
    jDepth = 0
    jLen = Len(jText)
    If jLen > 0 Then
        If Left$(jText, 1) = ChrW$(&HFEFF&) Then
            jText = Mid$(jText, 2)
            jLen = jLen - 1
        End If
    End If
    root = Empty
    JsonSkipWs
    JsonParseValue root
    If Len(jErr) > 0 Then GoTo Fail
    JsonSkipWs
    If jPos <= jLen Then
        jErr = "第 " & jPos & " 个字符之后有多余内容"
        GoTo Fail
    End If
    If IsEmpty(root) Then
        jErr = "空文档"
        GoTo Fail
    End If
    JsonParse = True
    Exit Function
Fail:
    errText = jErr
    JsonParse = False
End Function

Private Sub JsonParseValue(ByRef out As Variant)
    Dim ch As String
    out = Empty
    ch = JsonPeek()
    Select Case ch
        Case "{"
            Set out = JsonParseObject()
        Case "["
            Set out = JsonParseArray()
        Case """"
            out = JsonParseString()
        Case "t", "f", "n"
            out = JsonParseLiteral()
        Case "-", "0", "1", "2", "3", "4", "5", "6", "7", "8", "9"
            out = JsonParseNumber()
        Case ""
            jErr = "意外结束"
        Case Else
            jErr = "第 " & jPos & " 个字符处无法识别的值"
    End Select
    If jErr <> "" Then out = Empty
End Sub

Private Function JsonParseObject() As Object
    Dim d As Object, k As String, v As Variant, ch As String
    Set d = CreateObject("Scripting.Dictionary")
    jPos = jPos + 1                                     ' 跳过 {
    JsonSkipWs
    If jErr <> "" Then Exit Function
    If JsonPeek() = "}" Then
        jPos = jPos + 1
        Set JsonParseObject = d
        Exit Function
    End If
    If jDepth >= 64 Then
        jErr = "嵌套过深"
        Exit Function
    End If
    jDepth = jDepth + 1
    Do
        JsonSkipWs
        If JsonPeek() <> """" Then
            jErr = "第 " & jPos & " 个字符处应为键名引号"
            Exit Function
        End If
        k = JsonParseString()
        If jErr <> "" Then Exit Function
        JsonSkipWs
        If JsonPeek() <> ":" Then
            jErr = "第 " & jPos & " 个字符处应为冒号"
            Exit Function
        End If
        jPos = jPos + 1
        JsonSkipWs
        JsonParseValue v
        If jErr <> "" Then Exit Function
        If IsObject(v) Then
            Set d(k) = v                               ' 对象 / 数组节点：用 Set 复制引用（重复键取后者，同 Python）
        Else
            d(k) = v
        End If
        JsonSkipWs
        ch = JsonPeek()
        If ch = "" Then
            jErr = "对象未结束"
            Exit Function
        End If
        jPos = jPos + 1
        If ch = "}" Then Exit Do
        If ch <> "," Then
            jErr = "第 " & jPos & " 个字符处应为逗号或右花括号"
            Exit Function
        End If
    Loop
    jDepth = jDepth - 1
    Set JsonParseObject = d
End Function

Private Function JsonParseArray() As Collection
    Dim c As Collection, v As Variant, ch As String
    Set c = New Collection
    jPos = jPos + 1                                     ' 跳过 [
    JsonSkipWs
    If jErr <> "" Then Exit Function
    If JsonPeek() = "]" Then
        jPos = jPos + 1
        Set JsonParseArray = c
        Exit Function
    End If
    If jDepth >= 64 Then
        jErr = "嵌套过深"
        Exit Function
    End If
    jDepth = jDepth + 1
    Do
        JsonSkipWs
        JsonParseValue v
        If jErr <> "" Then Exit Function
        c.Add v
        JsonSkipWs
        ch = JsonPeek()
        If ch = "" Then
            jErr = "数组未结束"
            Exit Function
        End If
        jPos = jPos + 1
        If ch = "]" Then Exit Do
        If ch <> "," Then
            jErr = "第 " & jPos & " 个字符处应为逗号或右方括号"
            Exit Function
        End If
    Loop
    jDepth = jDepth - 1
    Set JsonParseArray = c
End Function

Private Function JsonParseString() As String
    Dim buf As String, ch As String, code As Long, lo As Long
    jPos = jPos + 1                                     ' 跳过开引号
    buf = ""
    Do While jPos <= jLen
        ch = Mid$(jText, jPos, 1)
        jPos = jPos + 1
        If ch = """" Then
            JsonParseString = buf
            Exit Function
        End If
        If ch <> "\" Then
            buf = buf & ch
        Else
            If jPos > jLen Then
                jErr = "字符串未结束"
                Exit Function
            End If
            ch = Mid$(jText, jPos, 1)
            jPos = jPos + 1
            Select Case ch
                Case """", "\", "/"
                    buf = buf & ch
                Case "b": buf = buf & Chr$(8)
                Case "f": buf = buf & Chr$(12)
                Case "n": buf = buf & vbLf
                Case "r": buf = buf & vbCr
                Case "t": buf = buf & vbTab
                Case "u"
                    If jPos + 4 > jLen Then
                        jErr = "转义不完整"
                        Exit Function
                    End If
                    code = JsonHex4(Mid$(jText, jPos, 4))
                    If code < 0 Then
                        jErr = "转义不完整"
                        Exit Function
                    End If
                    jPos = jPos + 4
                    ' 代理对：高代理后紧跟 \uDC00-\uDFFF 时合并成一个码位
                    If code >= &HD800& And code <= &HDBFF& Then
                        If jPos + 6 <= jLen Then
                            If Mid$(jText, jPos, 2) = "\u" Then
                                lo = JsonHex4(Mid$(jText, jPos + 2, 4))
                                If lo >= &HDC00& And lo <= &HDFFF& Then
                                    jPos = jPos + 6
                                    code = &H10000& + (code - &HD800&) * &H400& + (lo - &HDC00&)
                                End If
                            End If
                        End If
                    End If
                    If code <= &HFFFF& Then
                        buf = buf & ChrW$(code)
                    Else
                        code = code - &H10000&
                        buf = buf & ChrW$(&HD800& + code \ &H400&) & ChrW$(&HDC00& + code Mod &H400&)
                    End If
                Case Else
                    jErr = "非法转义"
                    Exit Function
            End Select
        End If
    Loop
    jErr = "字符串未结束"
End Function

Private Function JsonParseLiteral() As Variant
    If Mid$(jText, jPos, 4) = "true" Then
        jPos = jPos + 4
        JsonParseLiteral = True
    ElseIf Mid$(jText, jPos, 5) = "false" Then
        jPos = jPos + 5
        JsonParseLiteral = False
    ElseIf Mid$(jText, jPos, 4) = "null" Then
        jPos = jPos + 4
        JsonParseLiteral = Null
    Else
        jErr = "第 " & jPos & " 个字符处无法识别的字面量"
    End If
End Function

' 数字：按 JSON 语法逐字符走状态机，原文进单元素数组
Private Function JsonParseNumber() As Variant
    Dim s As Long, st As Long, ch As String, done As Boolean
    s = jPos
    st = 0
    done = False
    Do While jPos <= jLen And Not done
        ch = Mid$(jText, jPos, 1)
        Select Case st
            Case 0                                      ' 可选负号
                If ch = "-" Then jPos = jPos + 1
                st = 1
            Case 1                                      ' 整数部分第一位
                If ch = "0" Then
                    jPos = jPos + 1
                    st = 2
                ElseIf ch >= "1" And ch <= "9" Then
                    jPos = jPos + 1
                    st = 3
                Else
                    jErr = "第 " & jPos & " 个字符处数字格式错误"
                End If
            Case 2, 3                                   ' 整数部分后续
                If ch >= "0" And ch <= "9" Then
                    If st = 2 Then
                        jErr = "第 " & jPos & " 个字符处数字格式错误（前导零）"
                    Else
                        jPos = jPos + 1
                    End If
                ElseIf ch = "." Then
                    jPos = jPos + 1
                    st = 4
                ElseIf ch = "e" Or ch = "E" Then
                    jPos = jPos + 1
                    st = 6
                Else
                    done = True
                End If
            Case 4                                      ' 小数点后第一位
                If ch >= "0" And ch <= "9" Then
                    jPos = jPos + 1
                    st = 5
                Else
                    jErr = "第 " & jPos & " 个字符处数字格式错误（小数点后无数字）"
                End If
            Case 5                                      ' 小数部分后续
                If ch >= "0" And ch <= "9" Then
                    jPos = jPos + 1
                ElseIf ch = "e" Or ch = "E" Then
                    jPos = jPos + 1
                    st = 6
                Else
                    done = True
                End If
            Case 6                                      ' 指数符号
                If ch = "+" Or ch = "-" Then
                    jPos = jPos + 1
                    st = 7
                ElseIf ch >= "0" And ch <= "9" Then
                    jPos = jPos + 1
                    st = 8
                Else
                    jErr = "第 " & jPos & " 个字符处数字格式错误（指数无数字）"
                End If
            Case 7                                      ' 指数第一位
                If ch >= "0" And ch <= "9" Then
                    jPos = jPos + 1
                    st = 8
                Else
                    jErr = "第 " & jPos & " 个字符处数字格式错误（指数无数字）"
                End If
            Case 8                                      ' 指数后续
                If ch >= "0" And ch <= "9" Then
                    jPos = jPos + 1
                Else
                    done = True
                End If
        End Select
        If jErr <> "" Then Exit Function
    Loop
    If st <> 2 And st <> 3 And st <> 5 And st <> 8 Then
        jErr = "第 " & jPos & " 个字符处数字格式错误"
        Exit Function
    End If
    JsonParseNumber = Array(Mid$(jText, s, jPos - s))
End Function

' 四位十六进制 → Long（0~65535）；不是十六进制返回 -1
Private Function JsonHex4(ByVal h As String) As Long
    Dim i As Long, d As Long, acc As Long, ch As String
    JsonHex4 = -1
    acc = 0
    For i = 1 To 4
        ch = LCase$(Mid$(h, i, 1))
        If ch >= "0" And ch <= "9" Then
            d = Asc(ch) - Asc("0")
        ElseIf ch >= "a" And ch <= "f" Then
            d = Asc(ch) - Asc("a") + 10
        Else
            Exit Function
        End If
        acc = acc * 16 + d
    Next i
    JsonHex4 = acc
End Function

Private Function JsonPeek() As String
    If jPos <= jLen Then
        JsonPeek = Mid$(jText, jPos, 1)
    Else
        JsonPeek = ""
    End If
End Function

Private Sub JsonSkipWs()
    Dim ch As String
    Do While jPos <= jLen
        ch = Mid$(jText, jPos, 1)
        If ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Then
            jPos = jPos + 1
        Else
            Exit Do
        End If
    Loop
End Sub

' 读 UTF-8 文本（ADODB.Stream；带不带 BOM 都能读）；文件不存在返回 ""
Private Function ReadTextFileUtf8(ByVal fso As Object, ByVal p As String) As String
    If Not fso.FileExists(p) Then Exit Function
    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    With stm
        .Type = 2                                   ' adTypeText
        .Charset = "UTF-8"
        .Open
        .LoadFromFile p
        .Position = 0
        ReadTextFileUtf8 = .ReadText               ' adReadAll（-1）为默认值
        .Close
    End With
End Function

' 写 UTF-8【无 BOM】文本：自己把 UTF-16 编成 UTF-8 字节再按二进制落盘。
' ■ 不能用 ADODB.Stream 的文本流：它会带 BOM（实测首字节 EF BB BF）。Re-Filing 用 encoding="utf-8"
'   做 json.load，遇到 BOM 会把整份台账当成坏文件丢掉、从空台账重来。
' 失败返回 False、不抛错
Private Function WriteTextFileUtf8NoBom(ByVal p As String, ByVal text As String) As Boolean
    On Error GoTo Fail
    Dim bytes() As Byte, n As Long
    n = FreeFile
    If Len(text) = 0 Then
        Open p For Output As #n                     ' 空文本：建一个空文件
        Close #n
    Else
        bytes = Utf8Bytes(text)
        Open p For Binary Access Write As #n
        Put #n, , bytes
        Close #n
    End If
    WriteTextFileUtf8NoBom = True
    Exit Function
Fail:
    WriteTextFileUtf8NoBom = False
    On Error Resume Next
    Close #n
End Function

' UTF-16 → UTF-8 字节数组（不带 BOM）。孤立的代理项按 U+FFFD 写，保证输出是合法 UTF-8
Private Function Utf8Bytes(ByVal text As String) As Byte()
    Dim out() As Byte, i As Long, n As Long, k As Long, c As Long, lo As Long
    n = Len(text)
    If n = 0 Then
        ReDim out(1 To 1)
        Utf8Bytes = out
        Exit Function
    End If
    ReDim out(1 To n * 3)                           ' 每个 UTF-16 码元最多 3 字节（代理对 2 个码元 4 字节）
    k = 1
    i = 1
    Do While i <= n
        c = AscW(Mid$(text, i, 1))
        If c < 0 Then c = c + 65536
        If c >= &HD800& And c <= &HDBFF& Then
            lo = -1
            If i < n Then
                lo = AscW(Mid$(text, i + 1, 1))
                If lo < 0 Then lo = lo + 65536
            End If
            If lo >= &HDC00& And lo <= &HDFFF& Then
                c = &H10000& + (c - &HD800&) * &H400& + (lo - &HDC00&)
                i = i + 1
            Else
                c = &HFFFD&
            End If
        ElseIf c >= &HDC00& And c <= &HDFFF& Then
            c = &HFFFD&
        End If
        If c < &H80& Then
            out(k) = c
            k = k + 1
        ElseIf c < &H800& Then
            out(k) = &HC0& Or (c \ &H40&)
            out(k + 1) = &H80& Or (c And &H3F&)
            k = k + 2
        ElseIf c < &H10000& Then
            out(k) = &HE0& Or (c \ &H1000&)
            out(k + 1) = &H80& Or ((c \ &H40&) And &H3F&)
            out(k + 2) = &H80& Or (c And &H3F&)
            k = k + 3
        Else
            out(k) = &HF0& Or (c \ &H40000&)
            out(k + 1) = &H80& Or ((c \ &H1000&) And &H3F&)
            out(k + 2) = &H80& Or ((c \ &H40&) And &H3F&)
            out(k + 3) = &H80& Or (c And &H3F&)
            k = k + 4
        End If
        i = i + 1
    Loop
    ReDim Preserve out(1 To k - 1)
    Utf8Bytes = out
End Function
'==================== 源文件更新同步（Issue #3，v1.8.1；v1.9.1 改走归档操作记录）====================
' 场景（联合作者 YehOlt 的 Issue #3）：源文件被同路径覆盖成新版，附件夹里的副本还是旧版，体检照样绿字「一致 v1」。
' 做法：体检时按源文件台账（_history\RFsource_ledger.json）比对【登记路径上的源文件】与附件副本——
'   · 副本完好而源文件内容已变 →「源文件已更新」：确认后用源文件当前内容替换副本；
'   · 副本与记录不符、但恰是源文件当前内容（被别的程序同步过而未留痕）→「待登记更替」：确认后只登记、不动文件；
'   · 其余与记录不符的仍是「■ 内容变更」（真篡改或来源不明），不碰；
'   · 登记路径失效（源文件被移动、改名或删除）→ 跳过、汇总里说明，不报错。
' 两类候选都往归档操作记录（_history\auditlog.jsonl）追加事件（规格第五节）：源已更新写「受控替换」
'   （old = 记录里的旧哈希、new = 源文件当前哈希、note「（源文件更新，经同步）」）；待登记写「只登记更替」
'   （old == new == 副本哈希、note「（副本已是源文件当前内容，已登记更替）」）。版本一律按哈希接力（AuditRelay），
'   哈希没变就沿用，不再无条件 +1；台账条目原地更新 hash / size / mtime / synced（key 与 recorded 不变）。
' 边界：只能判断登记路径上的文件有没有变，文件挪了位置就找不到，要手动重新选文件。
' 预筛只比大小与修改时间（一次 GetFileAttributesExW），对不上才算哈希——体检不会因此变慢。
' 比对只产出候选清单，不改动任何文件；执行由 AttachLink_SyncSourceUpdatesCore(apply:=1) 完成（无对话框），
' 右键「附件清单 / 体检」的界面包装在体检后询问是否同步。

' 引用位置里有没有本底稿的（at 以「底稿名!」开头）
Private Function SyncRefInDoc(ByVal it As Object, ByVal fname As String) As Boolean
    Dim refs As Collection, r As Variant
    Set refs = ObjColl(it, "refs")
    For Each r In refs
        If InStr(1, CStr(r), fname & "!", vbTextCompare) = 1 Then
            SyncRefInDoc = True
            Exit Function
        End If
    Next r
End Function

' 按副本名找台账条目：优先「本底稿引用且哈希与记录一致」，其次「哈希与记录一致」，再次任意同名；文件夹条目不参与
Private Function SyncFindItem(ByVal items As Collection, ByVal archName As String, ByVal fname As String, _
                              ByVal baseHash As String) As Object
    Dim pass As Long, i As Long, v As Variant, it As Object
    Dim hitHash As Boolean, hitRef As Boolean
    For pass = 1 To 3
        For i = 1 To items.Count
            CollGet items, i, v
            If VarType(v) = vbObject Then
                Set it = v
                If StrComp(JsonStr(JsonGet(it, "kind")), "dir", vbTextCompare) <> 0 Then
                    If StrComp(JsonStr(JsonGet(it, "arch")), archName, vbTextCompare) = 0 Then
                        hitHash = (StrComp(JsonStr(JsonGet(it, "hash")), baseHash, vbTextCompare) = 0)
                        hitRef = SyncRefInDoc(it, fname)
                        If (pass = 1 And hitHash And hitRef) Or (pass = 2 And hitHash) Or (pass = 3) Then
                            Set SyncFindItem = it
                            Exit Function
                        End If
                    End If
                End If
            End If
        Next i
    Next pass
End Function

' 源文件的大小 / 修改时间与台账登记的是否不同（不同才需要算哈希）
Private Function SyncSigChanged(ByVal sizeText As String, ByVal mtimeText As String, ByVal it As Object) As Boolean
    Dim sLedger As String, mLedger As String
    sLedger = JsonStr(JsonGet(it, "size"))
    mLedger = JsonStr(JsonGet(it, "mtime"))
    If StrComp(sLedger, sizeText, vbTextCompare) <> 0 Then
        SyncSigChanged = True
    ElseIf IsNumeric(mLedger) And IsNumeric(mtimeText) Then
        SyncSigChanged = (Abs(CDbl(mLedger) - CDbl(mtimeText)) > 0.001)
    Else
        SyncSigChanged = True
    End If
End Function

' 文件修改时间的本地可读形式（给人看的比对列表用）
Private Function SyncMtimeText(ByVal fso As Object, ByVal p As String) As String
    On Error Resume Next
    SyncMtimeText = Format$(fso.GetFile(p).DateLastModified, "yyyy-mm-dd hh:nn:ss")
    Err.Clear
End Function

' 比对登记路径上的源文件与附件副本，产出候选清单；不改动任何文件。
' cands：Collection，元素 Array(0 副本完整路径, 1 源文件完整路径, 2 种类, 3 副本名, 4 源修改时间, 5 副本修改时间,
'                                   6 记录里的旧哈希, 7 同步后哈希, 8 记录键, 9 记录版本, 10 底稿位置（多格用「、」连）,
'                                   11 显示文字, 12 源文件可移植路径)
' 返回 True = 比对完成（没有台账也算完成：1.8.0 之前插入的附件无从比对）；台账读不了返回 False，note 带原因
Private Function SyncPlan(ByVal wb As Object, ByVal fso As Object, ByVal attachDir As String, ByVal base As Object, _
                          ByVal cands As Collection, ByRef staleCnt As Long, ByRef unavailCnt As Long, _
                          ByRef note As String) As Boolean
    On Error GoTo Fail
    note = ""
    staleCnt = 0
    unavailCnt = 0
    If Not fso.FileExists(LedgerPath(attachDir)) Then
        SyncPlan = True
        Exit Function
    End If
    Dim root As Object
    Set root = LedgerLoad(fso, LedgerPath(attachDir), wb.Path)
    If root Is Nothing Then
        note = "源文件台账无法读取（" & lastLedgerError & "），本次未比对登记路径"
        Exit Function
    End If
    Dim items As Collection
    Set items = ObjColl(root, "items")
    If items.Count = 0 Then
        SyncPlan = True
        Exit Function
    End If
    Dim ws As Object, hl As Object, seen As Object, cellsByKey As Object, it As Object
    Dim linkPath As String, key As String, srcPath As String, cellRef As String
    Dim copyHash As String, baseHash As String, srcHash As String, sizeText As String, mtimeText As String
    Dim kind As Long
    Set seen = CreateObject("Scripting.Dictionary")
    Set cellsByKey = CreateObject("Scripting.Dictionary")
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, INDEX_SHEET_NAME, vbTextCompare) <> 0 Then
            For Each hl In ws.Hyperlinks
                If IsAttachmentLink(hl, fso, wb.Path) Then
                    linkPath = fso.GetAbsolutePathName(ResolveLinkPath(fso, wb.Path, hl.Address))
                    If fso.FileExists(linkPath) Then
                        If IsSubPathOf(linkPath, attachDir) Then
                            key = AuditKeyOf(fso, linkPath, attachDir)
                            cellRef = wb.Name & "!" & ws.Name & "!" & hl.Range.Address(False, False)
                            ' 事件 cell 字段：引用同一副本的全部位置（规格：多个用「、」连）
                            If cellsByKey.Exists(key) Then
                                cellsByKey(key) = cellsByKey(key) & "、" & cellRef
                            Else
                                cellsByKey(key) = cellRef
                            End If
                            If Not seen.Exists(key) Then
                                seen(key) = True                     ' 多个单元格引用同一副本：只比对一次
                                If base.Exists(key) Then
                                    If Not SnapConflict(base, key) Then   ' 版本冲突：不出候选，留给人
                                        baseHash = SnapHash(base, key)
                                        Set it = SyncFindItem(items, fso.GetFileName(linkPath), wb.Name, baseHash)
                                        If Not it Is Nothing Then
                                            srcPath = ExpandPortable(JsonStr(JsonGet(it, "path")))
                                            If Len(srcPath) = 0 Or Not fso.FileExists(srcPath) Then
                                                staleCnt = staleCnt + 1    ' 登记路径失效：跳过、汇总里说明，不报错
                                            Else
                                                copyHash = HashFileCached(linkPath)
                                                If Len(copyHash) = 0 Then
                                                    unavailCnt = unavailCnt + 1
                                                ElseIf Not FileSig(srcPath, sizeText, mtimeText) Then
                                                    unavailCnt = unavailCnt + 1
                                                Else
                                                    kind = 0
                                                    srcHash = ""
                                                    If StrComp(copyHash, baseHash, vbTextCompare) = 0 Then
                                                        ' 副本完好：源文件大小与修改时间都没变就不必算哈希
                                                        If SyncSigChanged(sizeText, mtimeText, it) Then
                                                            srcHash = HashFileCached(srcPath)
                                                            If Len(srcHash) = 0 Then
                                                                unavailCnt = unavailCnt + 1
                                                            ElseIf StrComp(srcHash, baseHash, vbTextCompare) <> 0 Then
                                                                kind = SYNC_SRC_CHANGED
                                                            End If
                                                        End If
                                                    Else
                                                        ' 副本与记录不符：恰是源文件当前内容（被同步过而未留痕）→ 待登记更替；
                                                        ' 否则仍是「■ 内容变更」，不碰
                                                        srcHash = HashFileCached(srcPath)
                                                        If Len(srcHash) > 0 Then
                                                            If StrComp(srcHash, copyHash, vbTextCompare) = 0 Then kind = SYNC_ALREADY
                                                        End If
                                                    End If
                                                    If kind <> 0 Then
                                                        If kind = SYNC_ALREADY Then srcHash = copyHash
                                                        cands.Add Array(linkPath, srcPath, kind, fso.GetFileName(linkPath), _
                                                                        SyncMtimeText(fso, srcPath), SyncMtimeText(fso, linkPath), _
                                                                        baseHash, srcHash, key, SnapVer(base, key), cellRef, _
                                                                        LinkDisplayText(hl), JsonStr(JsonGet(it, "path")))
                                                    End If
                                                End If
                                            End If
                                        End If
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            Next hl
        End If
    Next ws
    ' 引用同一副本的其余位置并入候选（事件 cell 字段用）；保持候选顺序
    Dim i As Long, c As Variant, patched As Collection
    Set patched = New Collection
    For i = 1 To cands.Count
        c = cands(i)
        If cellsByKey.Exists(CStr(c(8))) Then c(10) = cellsByKey(CStr(c(8)))
        patched.Add c
    Next i
    Do While cands.Count > 0
        cands.Remove 1
    Loop
    For i = 1 To patched.Count
        cands.Add patched(i)
    Next i
    SyncPlan = True
    Exit Function
Fail:
    note = "比对登记路径时出错（" & Err.Description & "）"
    SyncPlan = False
End Function

' 某记录键是否在候选清单里；返回种类（0 = 不是候选）
Private Function SyncCandKind(ByVal cands As Collection, ByVal key As String) As Long
    Dim i As Long, it As Variant
    For i = 1 To cands.Count
        it = cands(i)
        If StrComp(CStr(it(8)), key, vbTextCompare) = 0 Then
            SyncCandKind = CLng(it(2))
            Exit Function
        End If
    Next i
End Function

Private Function SyncCandNames(ByVal cands As Collection) As String
    Dim i As Long, it As Variant, names As String
    For i = 1 To cands.Count
        it = cands(i)
        names = names & "、" & CStr(it(3))
    Next i
    SyncCandNames = Mid$(names, 2)
End Function

' 候选清单的人读文本（体检汇总、界面提示共用）
Private Function SyncPlanText(ByVal cands As Collection, ByVal staleCnt As Long, ByVal unavailCnt As Long, ByVal note As String) As String
    Dim i As Long, it As Variant, n1 As Long, n2 As Long, buf As String, msg As String
    For i = 1 To cands.Count
        it = cands(i)
        If CLng(it(2)) = SYNC_SRC_CHANGED Then
            n1 = n1 + 1
            buf = buf & vbCrLf & "· " & CStr(it(3)) & "：源文件 " & CStr(it(4)) & "，副本 " & CStr(it(5))
        Else
            n2 = n2 + 1
            buf = buf & vbCrLf & "· " & CStr(it(3)) & "：副本已是源文件当前内容（待登记更替），源文件 " & CStr(it(4)) & "，副本 " & CStr(it(5))
        End If
    Next i
    If cands.Count = 0 Then
        msg = "无需同步：登记路径上的源文件与附件副本一致。"
    Else
        msg = "登记路径上的文件发生变化 " & cands.Count & " 个（源文件已更新 " & n1 & " 个、副本已同步待登记 " & n2 & " 个）：" & buf & vbCrLf & _
              "同步将走受控替换流程：链接地址不变、归档操作记录里记下新版本与更替时间，不另存副本。"
    End If
    If staleCnt > 0 Then msg = msg & vbCrLf & "登记路径失效 " & staleCnt & " 个（源文件被移动、改名或删除，已跳过）。"
    If unavailCnt > 0 Then msg = msg & vbCrLf & "校验不可用 " & unavailCnt & " 个（文件读不了，已跳过）。"
    If Len(note) > 0 Then msg = msg & vbCrLf & note
    SyncPlanText = msg
End Function

' 执行一个候选：源已更新 → 源文件经同目录临时文件校验后安全替换副本，再追加「受控替换」（old = 记录里的旧哈希、
' new = 源文件当前哈希、note 注明来源）；待登记 → 不动文件，追加「只登记更替」（old == new == 副本哈希）。
' 版本按归档操作记录的哈希接力规则算（AuditFlush），不再无条件 +1。记录写成功后把台账条目更新记进
' updates（Array(arch名, oldHash, newHash, srcPath)），由 SyncCoreInner 在共同锁内重读台账后统一应用落盘。
' 返回 "ok" 或「失败：…」
Private Function SyncOne(ByVal fso As Object, ByVal attachDir As String, ByRef base As Object, _
                         ByVal updates As Collection, ByRef it As Variant) As String
    On Error GoTo Fail
    Dim copyPath As String, srcPath As String, kind As Long, key As String, newHash As String, oldHash As String
    copyPath = CStr(it(0))
    srcPath = CStr(it(1))
    kind = CLng(it(2))
    key = CStr(it(8))
    newHash = CStr(it(7))
    oldHash = CStr(it(6))
    ' 复核：记录里仍是计划时的旧哈希（计划与执行之间可能被别的操作改过）
    If Not base.Exists(key) Then
        SyncOne = "失败：归档操作记录里的登记已不存在，请重新体检"
        Exit Function
    End If
    If StrComp(SnapHash(base, key), oldHash, vbTextCompare) <> 0 Then
        SyncOne = "失败：归档操作记录已被别的操作改动，请重新体检"
        Exit Function
    End If
    Dim tmpPath As String, hTmp As String
    If kind = SYNC_SRC_CHANGED Then
        ' 与「附件版本更新」同一套安全契约：临时文件 → 校验一致 → 安全替换；任何失败都不动原副本
        tmpPath = copyPath & ".synctmp"
        On Error Resume Next
        If fso.FileExists(tmpPath) Then fso.DeleteFile tmpPath, True
        Err.Clear
        fso.CopyFile srcPath, tmpPath, False
        If Err.Number <> 0 Then
            SyncOne = "失败：源文件复制失败（" & Err.Description & "），原附件与归档操作记录未改动"
            Err.Clear
            fso.DeleteFile tmpPath, True
            Err.Clear
            Exit Function
        End If
        hTmp = Sha256File(tmpPath)
        If Len(hTmp) = 0 Or StrComp(hTmp, newHash, vbTextCompare) <> 0 Then
            fso.DeleteFile tmpPath, True
            Err.Clear
            SyncOne = "失败：源文件在同步过程中又发生了变化，已跳过（请重新体检）"
            Exit Function
        End If
        On Error GoTo Fail
        If Not ReplaceFileSafely(fso, tmpPath, copyPath) Then
            On Error Resume Next
            fso.DeleteFile tmpPath, True
            Err.Clear
            SyncOne = "失败：替换副本失败（" & lastBaselineError & "），原附件与归档操作记录未改动"
            Exit Function
        End If
    End If
    ' 归档操作记录：追加事件（持锁写入、按哈希接力定版本）
    Dim evOld As String, evAction As String, evNote As String
    If kind = SYNC_SRC_CHANGED Then
        evOld = oldHash: evAction = "受控替换": evNote = NOTE_SYNC_REPLACED
    Else
        evOld = newHash: evAction = "只登记更替": evNote = NOTE_SYNC_ALREADY
    End If
    If Not AuditAppend(base, fso, attachDir, key, CStr(it(3)), evAction, newHash, evOld, evNote, _
                       CStr(it(10)), CStr(it(11)), CStr(it(12))) Then
        If kind = SYNC_SRC_CHANGED Then
            SyncOne = "失败：附件副本已替换，但归档操作记录写入失败（" & lastBaselineError & "）——" & _
                      "下次体检会提示「待登记更替」，重新同步即可补登记"
        Else
            SyncOne = "失败：归档操作记录写入失败（" & lastBaselineError & "），未做任何改动"
        End If
        Exit Function
    End If
    ' 台账条目更新登记进 updates（hash / size / mtime / synced 由 LedgerApplySyncUpdates 在共同锁内
    ' 重读台账后统一应用；key、recorded 不变）。条目的哈希可能是旧值（AttachLink 登记）
    ' 也可能是新值（Re-Filing 同步时已更新），两种都认（应用端判）
    updates.Add Array(CStr(it(3)), oldHash, newHash, srcPath)
    SyncOne = "ok"
    Exit Function
Fail:
    SyncOne = "失败：" & Err.Description
End Function

' 共同锁内把同步产生的条目更新应用到（锁内重读的）台账树：按 arch 名 + 旧/新哈希匹配条目，
' 原地更新 hash / size / mtime / synced / status（与 Re-Filing 同步时的条目更新同口径）
Private Sub LedgerApplySyncUpdates(ByVal root As Object, ByVal updates As Collection)
    Dim items As Collection, u As Variant, j As Long, v As Variant, itm As Object
    Dim sizeText As String, mtimeText As String
    Set items = ObjColl(root, "items")
    For Each u In updates
        For j = 1 To items.Count
            CollGet items, j, v
            If VarType(v) = vbObject Then
                Set itm = v
                If StrComp(JsonStr(JsonGet(itm, "arch")), CStr(u(0)), vbTextCompare) = 0 Then
                    If StrComp(JsonStr(JsonGet(itm, "hash")), CStr(u(1)), vbTextCompare) = 0 Or _
                       StrComp(JsonStr(JsonGet(itm, "hash")), CStr(u(2)), vbTextCompare) = 0 Then
                        If FileSig(CStr(u(3)), sizeText, mtimeText) Then
                            itm("size") = Array(sizeText)
                            itm("mtime") = Array(mtimeText)
                        End If
                        itm("hash") = CStr(u(2))
                        itm("synced") = IsoLocalNow()
                        itm("status") = "active"
                    End If
                End If
            End If
        Next j
    Next u
End Sub

' 源文件更新同步核心（无对话框，供界面包装与自动化直调）。
' apply = 0（默认）：只比对，返回候选清单文本，不改动任何文件；
' apply = 1：对比对出的候选逐个执行（失败隔离，不中断整批），返回执行结果。
' 「失败：」前缀 = 未执行
Public Function AttachLink_SyncSourceUpdatesCore(ByVal wb As Object, Optional ByVal apply As Long = 0) As String
    If coreBusy Then
        AttachLink_SyncSourceUpdatesCore = "失败：已有操作正在进行。"
        Exit Function
    End If
    coreBusy = True
    Err.Clear
    On Error Resume Next
    AttachLink_SyncSourceUpdatesCore = SyncCoreInner(wb, apply)
    If Err.Number <> 0 Then
        AttachLink_SyncSourceUpdatesCore = "失败：AttachLink_SyncSourceUpdatesCore - " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
    coreBusy = False
End Function

Private Function SyncCoreInner(ByVal wb As Object, ByVal apply As Long) As String
    On Error GoTo Fail
    If wb Is Nothing Then
        SyncCoreInner = "失败：未提供工作簿。"
        Exit Function
    End If
    If Len(wb.Path) = 0 Then
        SyncCoreInner = "失败：底稿尚未保存。"
        Exit Function
    End If
    If IsWebPathWorkbook(wb) Then
        SyncCoreInner = "失败：底稿保存在网页路径（SharePoint/OneDrive 网页版），无法比对本地源文件。"
        Exit Function
    End If
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim attachDir As String
    attachDir = fso.GetAbsolutePathName(wb.Path & "\" & ATTACH_FOLDER_NAME)
    ResetHashCache
    Dim baseStatus As Long, base As Object
    Set base = AuditLoadEx(fso, attachDir, baseStatus)
    If baseStatus = 2 Then
        SyncCoreInner = "失败：归档操作记录无法读取（" & lastBaselineError & "），不执行同步。请关闭占用 _history\" & AUDITLOG_FILE & " 的程序后重试。"
        Exit Function
    End If
    Dim cands As Collection, staleCnt As Long, unavailCnt As Long, note As String, okPlan As Boolean
    Set cands = New Collection
    okPlan = SyncPlan(wb, fso, attachDir, base, cands, staleCnt, unavailCnt, note)
    If Not okPlan Then
        SyncCoreInner = "失败：" & note
        Exit Function
    End If
    If apply = 0 Or cands.Count = 0 Then
        SyncCoreInner = SyncPlanText(cands, staleCnt, unavailCnt, note)
        Exit Function
    End If
    Dim p As String, updates As Collection
    p = LedgerPath(attachDir)
    Set updates = New Collection
    Dim i As Long, it As Variant, res As String, doneCnt As Long, failCnt As Long, failList As String, lines As String
    For i = 1 To cands.Count
        it = cands(i)
        Progress "同步源文件更新 " & i & "/" & cands.Count & "：" & CStr(it(3))
        res = SyncOne(fso, attachDir, base, updates, it)
        If Left$(res, 3) = "失败：" Then
            failCnt = failCnt + 1
            failList = failList & "  " & CStr(it(3)) & "：" & Mid$(res, 4) & vbCrLf
        Else
            doneCnt = doneCnt + 1
            If CLng(it(2)) = SYNC_ALREADY Then
                lines = lines & vbCrLf & "· " & CStr(it(3)) & " v" & SnapVer(base, CStr(it(8))) & "（副本已是源文件当前内容，已登记更替）"
            Else
                lines = lines & vbCrLf & "· " & CStr(it(3)) & " v" & CLng(it(9)) & "→v" & SnapVer(base, CStr(it(8))) & "（已用源文件当前内容替换）"
            End If
        End If
    Next i
    On Error Resume Next
    Application.StatusBar = False
    On Error GoTo Fail
    Dim persistNote As String
    If updates.Count > 0 Then
        ' 台账持久化（v1.9.3）：「读 → 合并 → 写」整段在共同锁内——锁内重读最新台账再应用条目更新，
        ' 不拿执行前的旧树覆盖他人写入；大文件复制/替换已在锁外完成，锁只包短元数据提交
        If Not AuditLockAcquire(fso, attachDir) Then
            persistNote = vbCrLf & "■ 源文件台账写入失败（" & lastBaselineError & "）。"
        Else
            Dim root As Object
            Set root = LedgerLoad(fso, p, wb.Path)
            If root Is Nothing Then
                persistNote = vbCrLf & "■ 源文件台账写入失败（" & lastLedgerError & "）。"
            Else
                LedgerApplySyncUpdates root, updates
                If Not LedgerSave(fso, p, root, wb.Path) Then
                    persistNote = vbCrLf & "■ 源文件台账写入失败（" & lastLedgerError & "）。"
                End If
            End If
            AuditLockRelease fso, attachDir
        End If
    End If
    SyncCoreInner = "已同步 " & doneCnt & " 个附件（受控替换：链接地址不变、归档操作记录里已记下版本与更替时间，未另存副本）：" & lines & _
                    IIf(failCnt > 0, vbCrLf & "失败 " & failCnt & " 个：" & vbCrLf & failList, "") & _
                    IIf(staleCnt > 0, vbCrLf & "登记路径失效 " & staleCnt & " 个（已跳过）。", "") & persistNote
    Exit Function
Fail:
    On Error Resume Next
    Application.StatusBar = False
    SyncCoreInner = "失败：同步源文件更新时出错 - " & Err.Description
End Function

'============================ 内部辅助 ================================
' 递归校验文件夹内全部文件：缺失键登记「归集」v1（事件进 evs，由调用方结束时一次写入）；哈希不一致与版本冲突
' 计入 badCnt；哈希失败或目录遍历失败计入 failCnt（调用方显示「校验不可用」，不得显示「一致」）。
' 键 = 小写相对子路径；事件的 src = 文件夹条目的可移植路径 + 夹内相对路径（folderSrc 为空则写空串）
Private Sub CheckFolderBaseline(ByVal fso As Object, ByRef base As Object, ByVal evs As Collection, _
                                ByVal folderPath As String, ByVal attachDir As String, _
                                ByRef regCnt As Long, ByRef fileCnt As Long, ByRef badCnt As Long, _
                                ByRef failCnt As Long, ByVal cellRef As String, ByVal dispText As String, _
                                ByVal folderSrc As String)
    Dim f As Object, sf As Object, key As String, h As String, rel As String, inner As String
    On Error Resume Next
    ' O-06 测试钩子（仅测试使用）：第 N 次进入时模拟用户在进度刷新时按 Esc——
    ' 以 On Error GoTo 0 原样抛出，专测「嵌套子文件夹里取消被父级 Resume Next 吞掉」的透传链路
    If testCancelInFolder > 0 Then
        testCancelInFolder = testCancelInFolder - 1
        If testCancelInFolder = 0 Then
            On Error GoTo 0
            Err.Raise 18
        End If
    End If
    For Each f In fso.GetFolder(folderPath).Files
        fileCnt = fileCnt + 1
        ' T14：文件夹体检进度（每 8 个文件刷新一次状态栏）
        If fileCnt Mod 8 = 0 Then Progress "文件夹 " & fso.GetFileName(folderPath) & "：已校验 " & fileCnt & " 个文件"
        rel = Mid$(f.Path, Len(attachDir) + 2)
        inner = Mid$(f.Path, Len(folderPath) + 2)
        key = LCase$(rel)
        h = HashFileCached(f.Path)
        If Len(h) = 0 Then
            failCnt = failCnt + 1
        ElseIf base.Exists(key) Then
            If SnapConflict(base, key) Then
                badCnt = badCnt + 1
            ElseIf StrComp(SnapHash(base, key), h, vbTextCompare) <> 0 Then
                badCnt = badCnt + 1
            End If
        Else
            AuditQueue base, evs, key, rel, "归集", h, "", NOTE_REGISTER_INDEX, cellRef, dispText, _
                IIf(Len(folderSrc) = 0, "", folderSrc & "\" & inner)
            regCnt = regCnt + 1
        End If
    Next f
    ' 用户在进度刷新时按 Esc：透传给体检主循环的取消分支，不得吞掉也不得误计为失败
    If Err.Number = 18 Then
        Err.Clear
        On Error GoTo 0
        Err.Raise 18
    End If
    If Err.Number <> 0 Then failCnt = failCnt + 1: Err.Clear
    For Each sf In fso.GetFolder(folderPath).SubFolders
        CheckFolderBaseline fso, base, evs, sf.Path, attachDir, regCnt, fileCnt, badCnt, failCnt, cellRef, dispText, folderSrc
        ' O-06：子目录递归返回后【首先】检查取消——不得落入下面的通用错误分支被吞掉
        If Err.Number = 18 Then
            Err.Clear
            On Error GoTo 0
            Err.Raise 18
        End If
        If Err.Number <> 0 Then failCnt = failCnt + 1: Err.Clear
    Next sf
    ' 子目录循环结束后同样先查取消再处理通用错误
    If Err.Number = 18 Then
        Err.Clear
        On Error GoTo 0
        Err.Raise 18
    End If
    If Err.Number <> 0 Then failCnt = failCnt + 1: Err.Clear
End Sub


' R5：附件夹前置提示的会话级去重记录（不含对话框，供回归直调）。
' 语义：NOTICE_ONCE_PER_FOLDER=False → 每次都需要提示（Needed 恒 True）；
' True → 每个「插入入口 × 附件夹」每次会话仅提示一次，三个入口相互独立。
' 键 = 入口标识 & "|" & 小写附件夹路径（路径大小写不敏感）。
Public Function AttachLink_FolderNoticeNeeded(ByVal attachDir As String, ByVal entryId As String) As Boolean
    If Not NOTICE_ONCE_PER_FOLDER Then
        AttachLink_FolderNoticeNeeded = True
        Exit Function
    End If
    EnsureNoticeDict
    AttachLink_FolderNoticeNeeded = Not notifiedAttachDirs.Exists(entryId & "|" & LCase$(attachDir))
End Function

' R5：登记「某入口对某附件夹已提示过一次」（已存在→提示、不存在→自动创建
' 两个分支共用；只标记传入的那个入口）。
Public Sub AttachLink_FolderNoticeMark(ByVal attachDir As String, ByVal entryId As String)
    EnsureNoticeDict
    Dim nKey As String
    nKey = entryId & "|" & LCase$(attachDir)
    If Not notifiedAttachDirs.Exists(nKey) Then notifiedAttachDirs.Add nKey, True
End Sub

' R5：清空提示记录（回归用；会话内回到「全部未提示」状态）。
Public Sub AttachLink_FolderNoticeReset()
    If Not notifiedAttachDirs Is Nothing Then notifiedAttachDirs.RemoveAll
End Sub

Private Sub EnsureNoticeDict()
    If notifiedAttachDirs Is Nothing Then Set notifiedAttachDirs = CreateObject("Scripting.Dictionary")
End Sub

Private Function EnsureFolder(ByVal fso As Object, ByVal p As String) As Boolean
    On Error Resume Next
    If Not fso.FolderExists(p) Then fso.CreateFolder p
    EnsureFolder = fso.FolderExists(p)
End Function

' V6：链接地址正斜杠归一。Excel 会把保存时归一化失败的相对链接改写成
' 「附件/a.pdf」形态（绝对地址经 GetAbsolutePathName 后天然为反斜杠，无需处理）；
' 所有判断「附件\」前缀、计算相对子路径的入口统一经本函数。
Private Function NormSlash(ByVal addr As String) As String
    If InStr(addr, "/") > 0 Then NormSlash = Replace(addr, "/", "\") Else NormSlash = addr
End Function

' 判断是否为本加载项插入的附件链接：
' 相对地址以「附件\」开头，或绝对路径的父目录名为附件文件夹，
' 或 ..\ 形态相对地址（鼎信诺归档另存会把链接重基为 ..\账套\...\附件\x，WORKLOG #14）
' fsoIn / wbPathIn：可选传入调用方已建的 FSO 实例 / 底稿路径（用于解析 ..\ 相对形态）
Private Function IsAttachmentLink(ByVal hl As Object, Optional ByVal fsoIn As Object, Optional ByVal wbPathIn As String = "") As Boolean
    Dim a As String
    a = NormSlash(hl.Address)                 ' V6：附件/a.pdf 正斜杠形态同样识别
    If Len(a) = 0 Then Exit Function
    ' 快速预过滤：地址中不含附件文件夹名的不可能是附件链接
    If InStr(1, a, ATTACH_FOLDER_NAME, vbTextCompare) = 0 Then Exit Function
    If StrComp(Left$(a, Len(ATTACH_FOLDER_NAME) + 1), ATTACH_FOLDER_NAME & "\", vbTextCompare) = 0 Then
        IsAttachmentLink = True
    ElseIf InStr(a, ":") > 0 Or Left$(a, 2) = "\\" Then
        Dim fso As Object, parentDir As String
        If fsoIn Is Nothing Then
            Set fso = CreateObject("Scripting.FileSystemObject")
        Else
            Set fso = fsoIn
        End If
        parentDir = fso.GetParentFolderName(a)
        If Len(parentDir) > 0 Then
            If StrComp(fso.GetFileName(parentDir), ATTACH_FOLDER_NAME, vbTextCompare) = 0 Then IsAttachmentLink = True
        End If
    ElseIf Left$(a, 2) = ".." And Len(wbPathIn) > 0 Then
        ' ..\ 相对形态：基于底稿路径解析出完整路径后看父目录名（T12）
        Dim fso2 As Object, fullPath As String
        If fsoIn Is Nothing Then
            Set fso2 = CreateObject("Scripting.FileSystemObject")
        Else
            Set fso2 = fsoIn
        End If
        fullPath = ResolveLinkPath(fso2, wbPathIn, a)
        If Len(fullPath) > 0 Then
            parentDir = fso2.GetParentFolderName(fullPath)
            If Len(parentDir) > 0 Then
                If StrComp(fso2.GetFileName(parentDir), ATTACH_FOLDER_NAME, vbTextCompare) = 0 Then IsAttachmentLink = True
            End If
        End If
    End If
End Function

' 把地址解析为可检查的完整路径（绝对地址原样返回，相对地址基于底稿目录）
Private Function ResolveLinkPath(ByVal fso As Object, ByVal wbPath As String, ByVal addr As String) As String
    addr = NormSlash(addr)                    ' V6：附件/a.pdf → 附件\a.pdf 再解析
    If InStr(addr, ":") > 0 Or Left$(addr, 2) = "\\" Then
        ResolveLinkPath = addr
    Else
        ResolveLinkPath = wbPath & "\" & addr
    End If
End Function

' O-03：附件链接写操作的统一解析闸口——任何复制/改指/登记之前必须过本函数。
' 用 GetAbsolutePathName 规范化（大小写、重复分隔符、. 与 .. 全部解析），
' 用带目录边界的 IsSubPathOf 判定是否真在本底稿附件夹内（前缀匹配会把
' 「附件\..\outside.pdf」误判为夹内）。返回规范化完整路径；不在附件夹内
' 或 relSub 非法时返回 ""——调用方必须放弃一切写操作。
' relSub 输出：附件夹内相对子路径（供落盘路径、基线键与相对链接地址共用）。
Private Function ResolveAttachTarget(ByVal fso As Object, ByVal wbPath As String, _
                                     ByVal attachDir As String, ByVal addr As String, _
                                     ByRef relSub As String) As String
    relSub = ""
    Dim full As String
    full = fso.GetAbsolutePathName(ResolveLinkPath(fso, wbPath, addr))
    If Not IsSubPathOf(full, attachDir) Then Exit Function
    If StrComp(full, attachDir, vbTextCompare) = 0 Then Exit Function
    relSub = Mid$(full, Len(attachDir) + 2)
    ' 纵深防御（V11a 改按路径段判定）：文件名含连续两个点（a..b.pdf）合法，
    ' 只有规范化后仍存在「..」整段才算异常（GetAbsolutePathName 已消解真 .. 段，
    ' 此处是双保险）；也不得有盘符或前导分隔符
    Dim segs() As String, si As Long, badSeg As Boolean
    segs = Split(relSub, "\")
    For si = 0 To UBound(segs)
        If StrComp(segs(si), "..", vbTextCompare) = 0 Then badSeg = True: Exit For
    Next si
    If badSeg Or InStr(relSub, ":") > 0 Or Left$(relSub, 1) = "\" Then
        relSub = ""
        Exit Function
    End If
    ResolveAttachTarget = full
End Function

' V10：网页路径底稿（SharePoint/OneDrive「在桌面应用中打开」，wb.Path 以
' https:// 开头）下相对路径附件链接不可用。返回闸文案（"" = 可通过）；
' 各入口界面宏弹框、Core 返回「失败：…」，文案统一出自本函数。
Private Function WebPathGateText(ByVal pathText As String) As String
    If InStr(1, pathText, "://", vbTextCompare) > 0 Then
        WebPathGateText = "底稿保存在网页路径（SharePoint/OneDrive 网页版），相对路径附件链接不可用。" & vbCrLf & _
                          "请先把底稿另存到本地磁盘或局域网共享盘后再执行。"
    End If
End Function

Private Function IsWebPathWorkbook(ByVal wb As Object) As Boolean
    On Error Resume Next
    IsWebPathWorkbook = (Len(WebPathGateText(CStr(wb.Path))) > 0)
    Err.Clear
End Function

' V4：规范化完整路径是否在本次删除目标集合中（大小写不敏感）
Private Function PathInArray(ByVal fullPath As String, ByRef arr() As String) As Boolean
    Dim j As Long
    For j = 0 To UBound(arr)
        If StrComp(fullPath, CStr(arr(j)), vbTextCompare) = 0 Then
            PathInArray = True
            Exit Function
        End If
    Next j
End Function

' V4："地址|表名" 引用是否在本次删除链接集合中
Private Function RefInArray(ByVal ref As String, ByRef arr() As String) As Boolean
    Dim j As Long
    For j = 0 To UBound(arr)
        If StrComp(ref, CStr(arr(j)), vbTextCompare) = 0 Then
            RefInArray = True
            Exit Function
        End If
    Next j
End Function

' V11b：复制前快照源文件大小/修改时间（VerifyCopiedHash 的输入）
Private Sub SnapshotSrcFile(ByVal fso As Object, ByVal srcPath As String, _
                            ByRef sz As Variant, ByRef mt As Variant)
    On Error Resume Next
    Dim f As Object
    Set f = fso.GetFile(srcPath)
    If f Is Nothing Then
        sz = -1: mt = 0
    Else
        sz = f.Size
        mt = f.DateLastModified
    End If
    Err.Clear
End Sub

' N-06 复制后校验：调用方在复制前快照源大小/修改时间；复制后源被改动、
' 或目标大小与源不符（复制截断/被截获）时，源哈希已不代表目标内容——
' 对目标重新哈希返回；全部一致则沿用源哈希（不重复计算）。
Private Function VerifyCopiedHash(ByVal fso As Object, ByVal srcPath As String, ByVal dstPath As String, _
                                  ByVal srcSize As Variant, ByVal srcMTime As Variant, _
                                  ByVal srcHash As String) As String
    On Error Resume Next
    Dim ok As Boolean, sf As Object, df As Object
    ok = True
    Set sf = fso.GetFile(srcPath)
    Set df = fso.GetFile(dstPath)
    If sf Is Nothing Or df Is Nothing Then
        Err.Clear
        VerifyCopiedHash = ""
        Exit Function
    End If
    If sf.Size <> srcSize Then ok = False
    If ok Then
        If Abs(DateDiff("s", CDate(sf.DateLastModified), CDate(srcMTime))) > 1 Then ok = False
    End If
    If ok Then If df.Size <> srcSize Then ok = False
    ' Err 卫生：调用方靠 Err.Number 做逐链接故障隔离计数，函数不得遗留 Err
    Err.Clear
    If ok Then
        VerifyCopiedHash = srcHash
    Else
        VerifyCopiedHash = Sha256File(dstPath)
    End If
    Err.Clear
End Function

' 展开选区为单元格列表（行优先，合并格只保留左上角格）
Private Function FlattenSelection(ByVal sel As Object) As Collection
    Dim out As New Collection, area As Object, c As Object
    For Each area In sel.Areas
        For Each c In area.Cells
            If c.MergeCells Then
                If StrComp(c.MergeArea.Cells(1, 1).Address, c.Address, vbTextCompare) = 0 Then
                    out.Add c.MergeArea.Cells(1, 1)
                End If
            Else
                out.Add c
            End If
        Next c
    Next area
    Set FlattenSelection = out
End Function

' 向列表末尾所在列的下方追加一个空格（跳过非空格与合并格，最多向下找 200 行）
Private Function ExtendCellList(ByVal cellList As Collection) As Boolean
    ExtendCellList = False
    If cellList.Count = 0 Then Exit Function
    Dim lastCell As Object, r As Long, cand As Object
    Set lastCell = cellList(cellList.Count)
    For r = lastCell.Row + 1 To lastCell.Row + 200
        Set cand = lastCell.Worksheet.Cells(r, lastCell.Column)
        If Not cand.MergeCells Then
            If Application.WorksheetFunction.CountA(cand) = 0 Then
                cellList.Add cand
                ExtendCellList = True
                Exit Function
            End If
        End If
    Next r
End Function

Private Sub InsertLink(ByVal targetCell As Object, ByVal relAddr As String, ByVal disp As String)
    ' 目标格已含超链接时 Hyperlinks.Add 会报 1004，先移除旧链接（保持“一格一链接”约定）
    If targetCell.Hyperlinks.Count > 0 Then targetCell.Hyperlinks(1).Delete
    targetCell.Hyperlinks.Add Anchor:=targetCell, Address:=relAddr, TextToDisplay:=disp
End Sub

Private Function DisplayName(ByVal fName As String, ByVal fso As Object) As String
    If SHOW_EXTENSION Then
        DisplayName = fName
    Else
        DisplayName = fso.GetBaseName(fName)
    End If
    If Len(DisplayName) = 0 Then DisplayName = fName
End Function

' 取得（或创建）附件清单表。
' 同名表存在但缺少本工具归属标记（CustomProperties，WPS 不支持时回退
' sheet 级名称标记 _AttachLinkIndex）时返回 Nothing，
' 防止整表重建误清用户或鼎信诺生成的同名表。
Private Function GetOrCreateIndexSheet(ByVal wb As Object) As Object
    Dim ws As Object
    On Error Resume Next
    Set ws = wb.Worksheets(INDEX_SHEET_NAME)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = INDEX_SHEET_NAME
        MarkIndexSheet ws
    Else
        If Not IndexSheetMarked(ws) Then
            Exit Function
        End If
    End If
    Set GetOrCreateIndexSheet = ws
End Function

' 写入归属标记：CustomProperties（Excel）+ sheet 级名称（WPS 兼容回退），两者都试
Private Sub MarkIndexSheet(ByVal ws As Object)
    On Error Resume Next
    ws.CustomProperties.Add "AttachLinkIndex", "1"
    Err.Clear
    ws.Names.Add "_AttachLinkIndex", "=""1"""
    Err.Clear
    On Error GoTo 0
End Sub

' 读取归属标记：CustomProperties 优先；宿主不支持或未写入时查名称标记
Private Function IndexSheetMarked(ByVal ws As Object) As Boolean
    Dim cp As Object
    On Error Resume Next
    For Each cp In ws.CustomProperties
        If StrComp(cp.Name, "AttachLinkIndex", vbTextCompare) = 0 Then
            IndexSheetMarked = True
            Exit Function
        End If
    Next cp
    Err.Clear
    Dim nm As Object
    Set nm = Nothing
    Set nm = ws.Names("_AttachLinkIndex")
    IndexSheetMarked = Not (nm Is Nothing)
End Function

' 归档迁移：把工作簿中所有「指向别处」的附件链接改写为相对地址（附件\文件名）。
' 关键实证：鼎信诺另存归档时，Excel 会把链接重基为 ../ 相对路径指回账套原件
' （也可能保持绝对路径），两种形态都要处理——凡解析后不落在本底稿同级附件夹
' 内的附件链接，一律按文件名改写为「附件\文件名」（与本工具「附件平铺、
' 一格一链」的写入形态一致）。
' 返回改写数量；遇到受保护工作表等错误时抛出，由调用方记入失败清单。
Private Function RewriteAbsoluteAttachLinks(ByVal wb As Object, ByVal fso As Object) As Long
    Dim ws As Object, hl As Object, a As String, full As String
    Dim parentDir As String, localAttach As String, n As Long
    On Error GoTo Fail
    localAttach = fso.GetAbsolutePathName(wb.Path & "\" & ATTACH_FOLDER_NAME)
    For Each ws In wb.Worksheets
        For Each hl In ws.Hyperlinks
            a = hl.Address
            If Len(a) > 0 Then
                If InStr(1, a, ATTACH_FOLDER_NAME, vbTextCompare) > 0 Then
                    ' O-03：先规范化再判断父目录（.. 与重复分隔符一律解析，防误判）
                    full = fso.GetAbsolutePathName(ResolveLinkPath(fso, wb.Path, a))
                    parentDir = fso.GetParentFolderName(full)
                    If Len(parentDir) > 0 Then
                        If StrComp(fso.GetFileName(parentDir), ATTACH_FOLDER_NAME, vbTextCompare) = 0 Then
                            If StrComp(parentDir, localAttach, vbTextCompare) <> 0 Then
                                ' V5：只改目标文件确实已出现在归档附件夹里的链接——
                                ' 移动失败的保留原地址（迁移方汇总单列，不是断链漏报）
                                ' v1.8.0：目标可能是「插入文件夹引用」生成的文件夹链接，同样接受 FolderExists
                                '（WORKLOG #45 缺陷：只认 FileExists 时这些链接被跳过，迁移后断开）
                                Dim relUnder As String
                                relUnder = Mid$(full, Len(parentDir) + 2)
                                If fso.FileExists(localAttach & "\" & relUnder) Or fso.FolderExists(localAttach & "\" & relUnder) Then
                                    hl.Address = ATTACH_FOLDER_NAME & "\" & relUnder
                                    n = n + 1
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        Next hl
    Next ws
    RewriteAbsoluteAttachLinks = n
    Exit Function
Fail:
    Dim ctx As String
    If Not ws Is Nothing Then ctx = ws.Name & "："
    Err.Raise vbObjectError + 513, , ctx & Err.Description
End Function

' 归档迁移：递归把源目录全部文件【移动】到目标目录（目标已有同名文件时
' 删除旧文件后移入，即以源=账套原件为准）。全部移空后仅删除空目录
' （非空=有移动失败残留，原样保留，绝不递归强删）。
' 返回成功移动的文件数；单文件失败记入 errs 不中断，rel 同时记入 moveFail
' （V5：迁移方后续据此不改写这些文件的链接）。
Private Function MoveTreeInto(ByVal fso As Object, ByVal srcDir As String, ByVal dstDir As String, _
                              ByVal errs As Collection, ByRef moveFail As Collection) As Long
    Dim f As Object, sf As Object, rel As String, dstPath As String, n As Long
    On Error GoTo Fail
    If Not EnsureFolder(fso, dstDir) Then
        errs.Add dstDir & "：无法创建目标文件夹"
        Exit Function
    End If
    For Each f In fso.GetFolder(srcDir).Files
        rel = Mid$(f.Path, Len(srcDir) + 2)
        dstPath = dstDir & "\" & rel
        On Error Resume Next
        If fso.FileExists(dstPath) Then fso.DeleteFile dstPath, True
        fso.MoveFile f.Path, dstPath
        If Err.Number <> 0 Then
            errs.Add rel & "：移动失败 - " & Err.Description
            moveFail.Add rel
            Err.Clear
        Else
            n = n + 1
        End If
        On Error GoTo Fail
    Next f
    For Each sf In fso.GetFolder(srcDir).SubFolders
        n = n + MoveTreeInto(fso, sf.Path, dstDir & "\" & sf.Name, errs, moveFail)
    Next sf
    ' 子目录递归返回后，源目录已无子目录且无文件才删除（留下空壳无害，但顺手清理）
    On Error Resume Next
    If (fso.GetFolder(srcDir).Files.Count = 0) And (fso.GetFolder(srcDir).SubFolders.Count = 0) Then
        fso.DeleteFolder srcDir, False
    End If
    On Error GoTo 0
    MoveTreeInto = n
    Exit Function
Fail:
    errs.Add srcDir & "：读取失败 - " & Err.Description
End Function

' 归档迁移：扫描工作簿中绝对地址的附件链接，返回出现次数最多的附件目录
' （带尾部反斜杠，作为源目录选择器的建议值）；没有则返回空串
Private Function SuggestAttachSource(ByVal wb As Object, ByVal fso As Object) As String
    On Error Resume Next
    Dim ws As Object, hl As Object, dirs As Object, p As String
    Set dirs = CreateObject("Scripting.Dictionary")
    For Each ws In wb.Worksheets
        For Each hl In ws.Hyperlinks
            If IsAttachmentLink(hl, fso, wb.Path) Then
                If InStr(hl.Address, ":") > 0 Or Left$(hl.Address, 2) = "\\" Then
                    p = LCase$(fso.GetParentFolderName(hl.Address))
                    If Len(p) > 0 Then dirs(p) = dirs(p) + 1
                End If
            End If
        Next hl
    Next ws
    Dim k As Variant, best As String, bestN As Long
    For Each k In dirs.Keys
        If dirs(k) > bestN Then
            bestN = dirs(k)
            best = k
        End If
    Next k
    If Len(best) > 0 Then SuggestAttachSource = best & "\"
End Function

' 按完整路径在已打开工作簿中查找（找不到返回 Nothing）。
' 归档迁移用它区分「归档件已打开（就地处理）」与「账套同名原件已打开（互不影响）」
Private Function WorkbookByPath(ByVal fullPath As String) As Object
    Dim w As Object
    For Each w In Application.Workbooks
        If StrComp(w.FullName, fullPath, vbTextCompare) = 0 Then
            Set WorkbookByPath = w
            Exit Function
        End If
    Next w
End Function

' 清除单个单元格上的附件链接；清完无残留链接时恢复字体格式
Private Function ClearCellLinks(ByVal c As Object) As Long
    Dim wb As Object: Set wb = ActiveWorkbook
    Dim i As Long, removed As Long
    For i = c.Hyperlinks.Count To 1 Step -1
        If IsAttachmentLink(c.Hyperlinks(i), , wb.Path) Then
            c.Hyperlinks(i).Delete
            removed = removed + 1
        End If
    Next i
    If removed > 0 Then
        If c.Hyperlinks.Count = 0 Then
            With c.Font
                .Underline = (-4142)
                .ColorIndex = (-4105)
            End With
        End If
    End If
    ClearCellLinks = removed
End Function
