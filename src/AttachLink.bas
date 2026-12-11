Attribute VB_Name = "AttachLink"
' =====================================================================
' AttachLink —— 审计底稿附件链接加载项（Excel 加载项 / .xlam）
'---------------------------------------------------------------------
' v2.0.0（2.0 轻量版）：回归 AttachLink 本质——只做编制端，归档交给 Re-Filing。
' 功能：
'   1. 插入附件链接：多选文件 -> 以绝对路径在选中单元格插入超链接（一格一链，
'      不足自动向下扩展（多列选区按其列宽逐行续排）；直指原文件，
'      不复制任何文件）-> 对话框自动定位到上次
'      选取附件的源目录（会话级记忆）
'   1b. 插入文件夹引用：指向选定文件夹的链接（点击即在资源管理器打开；不复制）
'   1c. 插入底稿引用：指向另一份底稿并定位到指定工作表（带 SubAddress，不复制）
'   1d. 重命名链接显示名：只改超链接的显示文本，不改动链接地址与文件本身；选区内
'       所有指向本地 / 局域网文件、文件夹、底稿的链接都可以改。显示名在 Re-Filing 归档时
'       直接作为附件名（在它的预览里点「显示名称」）
'   2. 归档：本加载项不做（2026-12-04 用户定，按钮与启动代码一并移除）。归档由独立程序 Re-Filing
'      完成——用户自己打开它并选择底稿目录，它把链接指向的文件复制入同级「附件」文件夹、改写
'      相对地址、留痕。两者之间没有启动、校验等任何联动，只共用「普通超链接 + 同级附件目录」这一约定
'   3. 保存保护：保存时自动把被 Excel 改写为绝对路径的附件链接归一化回相对路径
'   4. 顶部功能区「AttachLink」选项卡（2.0，2026-12-04）：附件链接（可多选）/ 文件夹引用 / 底稿引用 /
'      重命名 / 引用单元格，共五项。回调在 AttachLinkRibbon.bas，标记在 src\ribbon\customUI.xml，
'      按钮转调的仍是下面这批入口过程。单元格右键菜单自 2.0 起不再放任何菜单项（用户 2026-12-04 定），
'      只留一个用户看不见的「在位标记」给看门狗判断装载状态用（见 RegisterBeacon）
'   4b. 快捷键 Ctrl+Shift+K = 插入附件链接（HOTKEY_INSERT；原来的 Ctrl+Shift+A 与别的软件冲突，已让出）
'   4c. 引用选定单元格（第四个功能，只有功能区入口）：在底稿单元格里显示另一个工作簿里
'      所选单元格的内容；拾取中实时预览。模块 AttachLinkCellRef.bas + AttachLinkPickListener.cls
' 分工（维护者 2026-12-03 定）：AttachLink 与 Re-Filing 之间没有任何共享文件——不校验
'   版本、不生成任务文件、不读写台账；接口只有超链接本身（2026-12-04 起不再有启动参数）。
' 自 v1.9.3 起移出（代码不再保留，完整功能面在 main 分支 v1.x 并行维护）：附件清单 / 体检、
'   断链修复、附件版本更新、附件删除、归档迁移（批量）、源文件台账、归档操作记录、SHA-256
' 设计约定：
'   - 与鼎信诺 COM 加载项共存（走「Excel 加载项」通道，不注册 COM）
'   - 底稿文件保持无宏（宏全部在本加载项内，不污染底稿）
'   - 使用普通超链接而非 HYPERLINK 公式（避免鼎信诺归档公式值化失效）
'   - WPS 兼容（1.3.0）：宿主对象一律晚绑定（As Object）+ 枚举用字面值——
'     WPS VBA 缺 Office 共享类型（FileDialog/CommandBar* 等）与 mso*/xl* 常量，
'     早绑定会触发「用户定义类型未定义」的模块编译错误
' 构建与安装：见 build\build.ps1 与 build\install.ps1
Option Explicit

'============================ 配置区 =================================
' 可配置键：ATTACH_FOLDER_NAME / SHOW_EXTENSION / AUTO_EXTEND_CELLS / HOTKEY_INSERT

' 附件文件夹名（位于底稿同级目录，可改名）
Public Const ATTACH_FOLDER_NAME As String = "附件"
' True = 链接显示文本含扩展名；False = 不含扩展名
Public Const SHOW_EXTENSION As Boolean = False
' True = 选中单元格不足时自动向下扩展（多列的连续选区：选区下方按同样的列宽逐行续排；
'       单格 / 单列 / 不连续选区：末格所在列向下；跳过非空格与合并格）
Public Const AUTO_EXTEND_CELLS As Boolean = True
' 选区不足时最多自动扩展的格子数
Private Const MAX_EXTEND_CELLS As Long = 200
' 快捷键：插入附件链接（改为 "" 可禁用）。2.0 起为 Ctrl+Shift+K（用户 2026-12-04 更正：Ctrl+Shift+A
' 与别的软件冲突）。注意：新版本启动时不要去重置 ^+a——Application.OnKey "^+a" 会清掉别的加载项或
' 宿主对这组按键的设置；旧版本的绑定随 Excel 重启自然消失。
Public Const HOTKEY_INSERT As String = "^+k"    ' Ctrl+Shift+K

' 版本号（单一事实源：安装器/看门狗日志/支持排障都以此为准；语义化递增）
' 2.0.0：2.0 线的第一个正式版本号（维护者 2026-12-08 定：下一个测试包直接用 2.0.0，实机通过后原样发版；
'       2.0 的 Release 永远不标「最新版」，对外发布前版本号必须先是 2.x）——
'       ① 功能区最右侧新增「更新」块：检查更新 / 归档工具更新（检查在安装器的单独窗口里进行，
'         Excel 不等待；回调在 AttachLinkUpdate.bas）；
'       ② 更新频道与 1.x 线分开：清单取固定标签 latest-2.0 的通道版本，并核对清单属于 2.0 线
'         （产品线常量在 packaging\setup_update.py；1.x 线继续占 GitHub「最新版」）；
'       ③ 安装时留一份安装器副本（%LOCALAPPDATA%\Programs\AttachLink），功能区「检查更新」启动它；
' 1.10.0：预研·轻量版功能区定稿（先出测试包 1.10.0-test；维护者 2026-12-07 定：实机测试通过后
'       由 1.10.0 发版为 2.0.0）——
'       ① 功能区「引用单元格」去掉「源 / 目标」两个显示框，预览固定两行：内容（源格内容 + 取自哪里、
'         写到哪格）与提示（下一步，或最近一次写入的结果 / 提醒）；按钮间距保持原样，不另加「使用说明」
'         文字块（鼠标悬停提示里已写明用法）；
'       ② 批量插入：选中多少格写多少格，不够时默认向下续排（多列的连续选区按列宽逐行）；
'       ③ 构建导入前先过静态语法闸门（build\assert-vba.ps1）；安装包随附 Re-Filing v0.7.1；
' 1.9.3：预研·轻量版第一稿（不发版；维护者 2026-12-03 定：2.0 = 轻量版加载项，回归 AttachLink 本质）——
'       AttachLink 只管编制端，归档端交给 Re-Filing（对接其 v0.5.0 定稿源码），两者之间不再有共享文件：
'       ① 移出「附件管理」全部功能及代码：附件清单 / 体检、断链修复、附件版本更新、附件删除、归档迁移（批量）、
'         源文件台账、归档操作记录 auditlog.jsonl、登记引用、SHA-256 哈希族与共同锁；
'       ② 归档（Re-Filing）改为纯「启动握手」：定位 exe（安装目录 / 开始菜单与桌面的快捷方式 / 环境变量
'         ATTACHLINK_REFILING_EXE）-> 前置检查（已保存、非老格式、非过宽目录、非「附件」目录本身、Re-Filing
'         未在运行、本目录底稿有未保存修改的先提示保存）-> 以「<exe> "<目录>"」拉起；不再做 --version 校验、
'         不再生成 RFjob（1.9.2「点了归档没反应」的根因：Re-Filing 被拉起后 2 秒内失败退出、不留窗口，
'         而 AttachLink 只报「已启动」）；【这一项已在下文 ⑥ 整段移除，仅作历史记录】；
'       ③ 三个插入入口去登记化（不写 auditlog / 台账 / 哈希），链接仍直指原文件；右键菜单收为五项无子菜单；
'       ④ 重命名链接显示名放开到选区内所有本地 / 局域网文件链接（原来只认已归档的「附件」夹内链接，
'         新插入、未归档的链接改不了显示名）；安装器继续捆绑安装 Re-Filing（换 v0.5.0）；
'       ⑤ 2.0 增补（2026-12-04，版本号未变）：新增顶部功能区「AttachLink」选项卡（六项，含新功能
'         「引用选定单元格」）并取消单元格右键菜单（上面③所说的五项右键菜单随之移除，只留看门狗用的
'         在位标记）；插入附件链接的快捷键由 Ctrl+Shift+A 改为 Ctrl+Shift+K；
'       ⑥ 2.0 第四轮（2026-12-04，版本号未变，用户实测后定的三件事）：「引用单元格」改为实时预览并重做
'         引导（拾取中临时挂一个 SelectionChange 监听——类模块 AttachLinkPickListener，拾取结束即释放；
'         打开源工作簿那一刻的活动单元格不再被当成拾取结果）；功能区拉开间距（分组与分隔线）；
'         移除功能区「归档」按钮和「5. 归档」一节的全部代码——归档只用 Re-Filing 独立完成，AttachLink
'         不再拉起它（上面②随之作废）；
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
Public Const ATTACHLINK_VERSION As String = "2.0.0"
'=====================================================================

Private Const MENU_TAG As String = "AttachLinkCtx"

' 云文件属性（2026-12-11）：OneDrive / SharePoint 的「按需文件」在资源管理器里只是一个占位符，
' 读取时才透明下载；离线或未下载时 Workbooks.Open 会失败，但错误里看不出原因。这里读文件属性里的
' OFFLINE / RECALL_ON_OPEN / RECALL_ON_DATA_ACCESS 三个位，命中就补一句可执行的说明。
' W 版 API 配 StrPtr：路径里的中文和空格不会被转成 ANSI。
Private Declare PtrSafe Function AttachLink_GetFileAttributesW Lib "kernel32" Alias "GetFileAttributesW" (ByVal lpFileName As LongPtr) As Long
Private Const ATTACHLINK_FILE_ATTRIBUTE_OFFLINE As Long = &H1000
Private Const ATTACHLINK_FILE_ATTRIBUTE_RECALL_ON_OPEN As Long = &H40000
Private Const ATTACHLINK_FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS As Long = &H400000
' 测试钩子（生产不调用）：testCloudAttrsOn=True 时把 testCloudAttrs 当作读到的属性——
' 隐藏实例里造不出真正的云占位符，属性判定只能靠注入演练。
Private testCloudAttrsOn As Boolean
Private testCloudAttrs As Long

' ■ VBA 位置规则：模块级 Declare 必须放在【第一条过程之前】（本声明区）。
' 曾放在模块中段导致全量编译失败——SaveAs(xlam) 触发全项目编译时报
' 0x800A03EC 或产物宏不可用，而按需编译的 Run 却正常，极具迷惑性
' （见 WORKLOG #15）。新增任何 Declare/模块级变量一律放这里。
' 上次选取附件/文件夹的源目录（会话级记忆：插入对话框优先定位到这里，不再每次落在附件夹）
Private lastSourceDir As String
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
' 测试钩子（仅测试使用）：>0 时 InsertCoreInner 开头抛未处理错误，验证
' O-06/V2 包装器出错兜底（忙碌标志复位 + 「失败：<过程名> - <原因>」）。生产恒 0。
Private testThrowAtInsert As Long
' 测试钩子（仅测试使用；生产恒 False）：强制 AttachLink_SnapshotWorkbooks 返回 Nothing，
' 验证「无法确认已打开的工作簿时一个文件都不打开」。经 AttachLink_TestSetSnapshotFail 设置。
Private testSnapshotFail As Boolean
' 测试钩子（仅测试使用；生产恒 0）：快照枚举时跳过第 n 本，验证计数闸门把不完整快照判为无效
' （快照缺一本时若照常返回，别名写法下用户那一本会被误判成自己打开的）。0 = 不丢。
Private testSnapshotDrop As Long
' 测试钩子（仅测试使用；生产恒 False）：跳过「按别名同一性找已打开工作簿」这一步，
' 让别名路径真的走到 Workbooks.Open，覆盖「Open 交回用户那一本 → 对象身份兜底」这条路径。
' 只跳过别名查找，不跳过完整路径查找。经 AttachLink_TestSetSkipAlias 设置。
Private testSkipAlias As Boolean

'============================ 注册与注销 ==============================
Public Sub Auto_Open()
    ' 交互式启动的初始化入口：用户双击打开 Excel、或在加载项列表里勾选本加载项时执行。
    ' 外部装载（看门狗经 Workbooks.Open 打开本加载项）不会运行本过程——用代码打开工作簿不触发
    ' Auto_Open；v1.6.4 起 ThisWorkbook 也不再带 Workbook_Open 兜底，那种装载完全靠看门狗显式
    ' 调用 AttachLink_Initialize
    AttachLink_Initialize
End Sub

' 初始化入口（幂等，可重复调用）：挂应用事件、放看门狗用的在位标记、绑定快捷键。
' v1.6.4：挂应用事件（ThisWorkbook.AttachLink_BindEvents）挪到这里——原先在 Workbook_Open 里，
' 该入口已去掉（见 ThisWorkbook 模块头注释）
Public Sub AttachLink_Initialize()
    ' 事件对象声明在 ThisWorkbook 模块里；标准模块调用文档模块里的过程必须带对象名（不带会报「子过程或函数未定义」）
    ThisWorkbook.AttachLink_BindEvents
    RegisterBeacon True
    If Len(HOTKEY_INSERT) > 0 Then Application.OnKey HOTKEY_INSERT, "AttachLink_Insert"
End Sub

Public Sub Auto_Close()
    On Error Resume Next
    AttachLinkCellRef_Shutdown        '结束可能还在进行的拾取：释放监听、关掉本功能只读打开的源工作簿（不刷新功能区）
    AttachLinkUpdate_Shutdown         '取消「检查更新」状态栏提示的定时（2026-12-08）：加载项被卸载或重新装载时若还留着定时，到点时 Excel 会自己把加载项重新打开来跑它，留下一个没人装载的实例
    On Error GoTo 0
    RegisterBeacon False
    If Len(HOTKEY_INSERT) > 0 Then Application.OnKey HOTKEY_INSERT
End Sub

' 看门狗用的「在位标记」（2.0：功能区取代右键菜单后，右键菜单不再放任何可见菜单项）。
' 看门狗（src\WatchdogNet\Engine.cs 的 MenuExists / Decisions.cs 的 GetPresenceDecision，以及备用脚本
' scripts\watchdog.ps1）以「Cell 命令栏上有没有带 MENU_TAG 的控件」判断本加载项是否已装载，这条依赖不能断，
' 所以保留一个控件，但用户看不见也点不到：类型 1（按钮）、无 Caption、无 OnAction、Visible = False、
' Temporary = True（不写入命令栏缓存，随会话消失）。标记若被别的加载项清掉：加载项本身照常可用（功能区、
' 快捷键都不依赖它）；看门狗对已经处理过的窗口不再复查（Engine.cs 的 ProcessWindow 见过就返回），所以当前这个
' 窗口不会自动补回，要等有新窗口出现时才会重新检查、按「未装载」调用 AttachLink_Initialize。
' 不再需要右键自愈（原 AttachLink_EnsureMenu 已随之删除）。
Private Sub RegisterBeacon(ByVal adding As Boolean)
    Dim cb As Object, ctl As Object, beacon As Object
    On Error Resume Next
    Set cb = Application.CommandBars("Cell")
    If cb Is Nothing Then Exit Sub
    For Each ctl In cb.Controls
        If ctl.Tag = MENU_TAG Then ctl.Delete
    Next ctl
    If adding Then
        Set beacon = cb.Controls.Add(1, , , 1, True)
        If beacon Is Nothing Then Exit Sub
        beacon.Tag = MENU_TAG
        beacon.Visible = False
        If beacon.Visible Then beacon.Delete    ' 隐藏不成功就不留——宁可让看门狗下一轮补，也不给用户一个看得见的空按钮
    End If
End Sub

'============================ 1. 插入附件链接 =========================
Public Sub AttachLink_Insert()
    On Error GoTo Fail
    Dim wb As Object
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    If Len(wb.Path) = 0 Then
        MsgBox "当前底稿尚未保存，无法插入附件链接。" & vbCrLf & _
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
    ElseIf InStr(summary, "失败 ") > 0 Then
        '带「失败 」的提醒照弹（与文件夹链接同一口径）
        MsgBox summary, vbExclamation, "AttachLink"
    ElseIf Not HintSeen("InsertLinks") Then
        '汇总只在第一次成功插入时弹一次（2026-12-11 用户反馈：切换工作簿后仍会弹框提示）。
        '链接本身写在格子里、显示名就是文件名，之后逐次弹窗只是打断；失败仍提示。
        MsgBox summary, vbInformation, "AttachLink"
        MarkHintSeen "InsertLinks"
    End If
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    MsgBox "插入附件链接时出错：" & Err.Description, vbCritical, "AttachLink"
End Sub

' 插入核心（无对话框，供自动化直调；UI 包装负责前置提示与文件选择）。
' srcPaths = 以 | 连接的绝对路径列表；targetRange = 起始选区（一格一链，选中多少格写多少格，
' 行优先；不足自动向下扩展）。
' 引用模型（2.0）：链接直指原文件（绝对地址，保存时 Excel
' 自行相对化），不复制文件，也不登记任何台账（v1.9.3）——归档由 Re-Filing 扫描底稿链接完成。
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
    ' 引用模型（2.0）：不复制、不建附件夹、不读内容基线——附件夹由归档侧（Re-Filing）在归档时建立
    ' O-06 重入演练（仅测试钩子，生产恒 False）：Core 运行期间再调另一 Core，
    ' 必须被上面的重入防护拦截；结果附进汇总供测试断言
    Dim reentryNote As String
    If testReentryProbe Then
        testReentryProbe = False
        testReentrySeen = AttachLink_InsertCrossRefCore("", "Sheet1", Nothing)
        reentryNote = vbCrLf & "[重入探测] " & testReentrySeen
    End If

    Dim cellList As Collection
    Set cellList = FlattenSelection(targetRange)
    ' 批量排列：选中的格子逐格写入；不够时默认向下续排——
    ' 多列的连续选区：选区下方按同样的列宽逐行；单格 / 单列 / 不连续选区：末格所在列向下
    Dim extended As Long
    extended = 0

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
            Progress "正在插入附件链接 " & (i + 1) & "/" & n & "：" & fso.GetFileName(items(i))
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
                    If extended >= MAX_EXTEND_CELLS Then Exit Do
                    If Not ExtendCellListDown(cellList, targetRange) Then Exit Do
                    extended = extended + 1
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
                    End If
                End If
            End If
        End If
    Next i
    On Error Resume Next
    Application.StatusBar = False
    On Error GoTo Fail

    Dim msg As String
    msg = "已插入 " & inserted & " 个附件链接（直指原文件，未复制任何文件）。" & vbCrLf & _
          "归档不在 AttachLink 里做：请直接打开 Re-Filing，由它统一把链接指向的文件复制入同级「" & _
          ATTACH_FOLDER_NAME & "」文件夹，并把链接改写为相对地址。"
    If skipped > 0 Then msg = msg & vbCrLf & "跳过 " & skipped & " 个文件（已取消或可用单元格不足）。"
    If extended > 0 Then msg = msg & vbCrLf & "选区不足，已自动向下扩展 " & extended & " 格。"
    If failed > 0 Then msg = msg & vbCrLf & "失败 " & failed & " 个文件：" & vbCrLf & failList
    msg = msg & reentryNote
    InsertCoreInner = msg
    Exit Function
Fail:
    On Error Resume Next
    Application.StatusBar = False
    InsertCoreInner = "失败：插入附件链接时出错 - " & Err.Description
End Function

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
        Application.StatusBar = "■ AttachLink：上次保存有 " & failCnt & " 个附件链接未能归一化为相对路径（搬移底稿后会断链），请检查「附件」文件夹是否仍与底稿放在一起"
    End If
End Sub

'============================ 1b. 插入文件夹引用 ====================
' 在选区首格插入指向选定文件夹的链接。引用模型（2.0）：直指原文件夹、不复制；点击链接
' 即在资源管理器打开。归档时由 Re-Filing 整夹复制到底稿同级「附件」夹并把链接改写为相对地址。
Public Sub AttachLink_InsertFolder()
    On Error GoTo Fail
    Dim wb As Object
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    If Len(wb.Path) = 0 Then
        MsgBox "当前底稿尚未保存，无法插入文件夹引用。" & vbCrLf & _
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
        .Title = "选择要引用的文件夹（链接直指原文件夹，不复制；归档时 Re-Filing 统一复制）"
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
    ' 汇总只在第一次成功插入时弹一次（2026-12-10 用户反馈「第一次弹窗就行了」）：链接本身就写着
    ' 指向哪个文件夹，归档时 Re-Filing 整夹复制，之后逐次弹窗只是打断。带「失败 」的提醒照样弹。
    If InStr(summary, "失败 ") > 0 Or Not HintSeen("FolderRefInsert") Then
        MsgBox summary, vbInformation, "AttachLink 插入文件夹引用"
        MarkHintSeen "FolderRefInsert"
    End If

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

    Exit Sub
Fail:
    Application.ScreenUpdating = True
    MsgBox "插入文件夹引用时出错：" & Err.Description, vbCritical, "AttachLink"
End Sub

' 一次性提示的「已看过」标记（2026-12-10）：按当前 Windows 用户记在
' HKCU\Software\VB and VBA Program Settings\AttachLink\Hints\<name>，跨 Excel 会话有效。
' 读失败（权限 / 安全软件拦截）按「没看过」处理——宁可多弹一次也不吞掉说明；写失败同理，下次还会弹。
Private Function HintSeen(ByVal hintName As String) As Boolean
    On Error Resume Next
    HintSeen = False
    HintSeen = (GetSetting("AttachLink", "Hints", hintName, "") = "1")
End Function

Private Sub MarkHintSeen(ByVal hintName As String)
    On Error Resume Next
    SaveSetting "AttachLink", "Hints", hintName, "1"
End Sub

' 文件夹引用核心（独立公开函数：便于自动化测试）。引用模型（2.0）：只校验源文件夹
' （存在、是目录、非盘符根、不在本底稿的附件夹内），不复制任何文件。返回汇总文本；
' 含「· 链接指向：」行供 UI 解析出链接地址。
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
    ' 引用模型（2.0）：不复制、不建附件夹——链接直指原文件夹；整夹复制改由归档侧
    ' （Re-Filing）在归档时执行。汇总保留「· 链接指向：」行供 UI 解析出链接地址
    InsertFolderCoreInner = "文件夹引用已建立：" & vbCrLf & _
        "· 链接指向：" & srcDir & vbCrLf & _
        "· 点击即在资源管理器打开（未复制任何文件）" & vbCrLf & _
        "· 归档时 Re-Filing 将整夹复制入「" & ATTACH_FOLDER_NAME & _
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
' 只改超链接的显示文本（应对收到的文件命名不规范 / 不清晰），不改动链接地址与文件本身。
' 支持多选批量：选区内全部可改的链接按行序逐个弹窗（标题含进度 i/N），留空或取消即停止
' 后续（已改的保留），结束后汇总。
' v1.9.3：选区内所有指向本地 / 局域网文件、文件夹、底稿的链接都可以改——原来只认已归档的
' 「附件」夹内链接，新插入、未归档的链接改不了；而显示名正是编制阶段就该定下来的东西
' （归档时在 Re-Filing 的预览里点「显示名称」，它就直接成为附件名）。

' 可改显示名的链接：地址非空，且不是网页 / 邮件链接
Private Function IsFileLink(ByVal hl As Object) As Boolean
    On Error Resume Next
    Dim a As String
    IsFileLink = False
    a = Trim$(CStr(hl.Address))
    If Len(a) > 0 And InStr(1, a, "://", vbTextCompare) = 0 And InStr(1, a, "mailto:", vbTextCompare) <> 1 Then
        IsFileLink = True
    End If
    Err.Clear
End Function

Public Sub AttachLink_RenameLink()
    On Error GoTo Fail
    Dim wb As Object
    Set wb = ActiveWorkbook
    If TypeName(Selection) <> "Range" Then
        MsgBox "请先选中要重命名的链接单元格。", vbInformation, "AttachLink"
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
        MsgBox "选区内未发现可重命名的文件链接。", vbInformation, "AttachLink"
        Exit Sub
    End If
    For Each c In scanRange.Cells
        For Each hl In c.Hyperlinks
            If IsFileLink(hl) Then links.Add hl
        Next hl
    Next c
    If links.Count = 0 Then
        MsgBox "选区内未发现可重命名的文件链接。", vbInformation, "AttachLink"
        Exit Sub
    End If

    Dim i As Long, newName As String, doneCnt As Long, stopped As Boolean
    For i = 1 To links.Count
        newName = InputBox("重命名链接（" & i & "/" & links.Count & "）：留空或点「取消」停止批量。" & vbCrLf & _
                           "（仅改变链接显示文本，不改动文件本身；显示名可在归档时直接作为附件名：" & vbCrLf & _
                           "在 Re-Filing 的预览里点「显示名称」）", _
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

'============================ 1e 前置：底稿引用的「取得 / 关闭目标底稿」（2026-12-09 评审会）============================
' 缺陷（真机实测）：以前无条件 Workbooks.Open(目标, ReadOnly:=True)，随后无条件
' Close SaveChanges:=False。目标底稿若已经由用户打开（带未保存修改），Open 返回的是
' 已打开的那一本（工作簿数不变、ReadOnly=False、能读到未保存的值），Close 会把用户的
' 修改连同工作簿一起丢掉。现在先判定状态，再决定用哪一本、关不关：
'   same     —— 同一本（完整路径相同、忽略大小写）已打开：直接返回，不 Open、不改任何应用状态；
'   conflict —— 同名（文件名相同、忽略大小写）但完整路径不同的工作簿已打开：不 Open，提示先关闭；
'   none     —— 没打开：按原来的四重防护以只读方式打开，记 openedByUs=True，用完由 CloseTarget 关。
' 路径写法不同（映射盘 / UNC / 大小写）时 Excel 会把已打开的那本返回来，所以 conflict
' 绝不能去 Open——一 Open 就会把用户那一本当成副本关掉。
' 与「引用单元格」共用同一套所有权判定（本段的两个辅助函数）：只关自己开的。
' 另有一道兜底（不依赖路径比对）：打开前后按【对象身份】比对——Open 返回的那一本
' 若本来就开着（短文件名、映射盘、UNC 等路径比对漏网的情形），同样不算本功能打开的、不关。
' 不能用「工作簿数有没有 +1」判定：别的加载项 / 用户同时开关工作簿时，计数会误判。

' 此刻 Application.Workbooks 里的工作簿对象快照（按顺序放进 Collection）。
' 用途：打开工作簿之前拍一张，打开之后用 AttachLink_WasOpenBefore 判断「这本是不是本来就在」。
' 快照要么完整、要么无效（返回 Nothing），不返回残缺的一份：残缺快照会把用户的工作簿漏掉，
' 于是别名写法下 Open 交回的那一本被误判成「自己打开的」，随后被 Close SaveChanges:=False 关掉。
' 因此枚举或 Add 出任何错 → Nothing；枚举走完但条数与 Workbooks.Count 对不上（静默跳过了一本）→ 也 Nothing。
' 调用方拿到 Nothing 必须放弃本次打开（不打开任何文件、不动上一轮自开的临时源）。
Public Function AttachLink_SnapshotWorkbooks() As Collection
    Dim out As Collection, w As Object, i As Long
    On Error GoTo Fail
    Set AttachLink_SnapshotWorkbooks = Nothing
    If testSnapshotFail Then Exit Function          '测试注入：模拟取不到完整快照
    Set out = New Collection
    i = 0
    For Each w In Application.Workbooks
        i = i + 1
        If i <> testSnapshotDrop Then out.Add w      '测试注入：跳过第 n 本（证明计数闸门生效）
    Next w
    If out.Count <> Application.Workbooks.Count Then GoTo Fail   '不完整快照不作数
    Set AttachLink_SnapshotWorkbooks = out
    Exit Function
Fail:
    Set AttachLink_SnapshotWorkbooks = Nothing
End Function

' wb 是否在 before 快照里（用 VBA 的 Is 比对象身份，这是严格证明）。
' 默认 True（保守：宁可当成用户的、不去关）；只有循环正常走完、一次错都没出，才写 False。
' 为什么不用路径比对：按完整路径找不到不等于没打开——映射盘 / UNC / 8.3 短文件名 /
' 符号链接等别名写法下，Workbooks.Open 会直接返回已打开的那一本（实测：工作簿数不变、
' 同一个对象、设为活动工作簿），路径比对认不出，就会把用户那一本当成临时副本关掉。
' 为什么不用 Workbooks.Count：别的加载项同时开关工作簿时，计数会误判。
' 本函数只看对象身份，不碰路径。before 必须是完整的快照（AttachLink_SnapshotWorkbooks 保证）。
Public Function AttachLink_WasOpenBefore(ByVal wb As Object, ByVal before As Collection) As Boolean
    Dim x As Object
    On Error GoTo Fail
    AttachLink_WasOpenBefore = True           '入参异常时留在保守值（当真用户的）
    If wb Is Nothing Then Exit Function
    If before Is Nothing Then Exit Function
    For Each x In before
        If x Is wb Then Exit Function         '就是之前那一本：本来就在，返回 True
    Next x
    AttachLink_WasOpenBefore = False          '比对走完都没命中：本次新打开的
    Exit Function
Fail:
    AttachLink_WasOpenBefore = True           '枚举出错：不知道在不在，按用户的处理（不关）
End Function

' 按【别名同一性】在已打开的工作簿里找 p 指向的那一本（8.3 短文件名 / 映射盘等写法）。
' 为什么必须有这一层：实测 Excel 的 Open 在别名写法下交回的未必是别名所指的那一本
' （B、H 都开着而 H 活动时，Open(B 的 8.3 短路径) 交回的是 H），所以不能靠 Open 的返回值
' 认定目标；必须在打开之前就按路径同一性把已打开的目标找出来，找不到才 Open。
' 只比 ShortPath（目录 + 短文件名）：短文件名只在同一目录内唯一，跨目录的同名文件短名可能相同，
' 只比短名会把 a\B.xlsx 和 b\B.xlsx 认成一本。
' 取不到短路径（卷不支持 8.3 / 路径不存在 / 宿主没有 FSO）时返回 Nothing，调用方按原逻辑处理。
Public Function AttachLink_WorkbookByAliasPath(ByVal p As String) As Object
    Dim fso As Object, f As Object, key As String, w As Object, k2 As String
    On Error Resume Next
    Set AttachLink_WorkbookByAliasPath = Nothing
    If testSkipAlias Then Exit Function           '测试注入：跳过别名查找，让调用方真的去 Open
    If Len(p) = 0 Then Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso Is Nothing Then Exit Function
    Set f = fso.GetFile(p)
    If f Is Nothing Then Exit Function
    key = CStr(f.ShortPath)
    If Len(key) = 0 Then Exit Function
    For Each w In Application.Workbooks
        Set f = Nothing                        'GetFile 失败时 f 保持上一次的值，先清掉
        k2 = ""
        Set f = fso.GetFile(CStr(w.FullName))  '未保存的工作簿没有路径：GetFile 失败 → 跳过
        If Not f Is Nothing Then k2 = CStr(f.ShortPath)
        Err.Clear
        If Len(k2) > 0 Then
            If StrComp(k2, key, vbTextCompare) = 0 Then
                Set AttachLink_WorkbookByAliasPath = w
                Exit Function
            End If
        End If
    Next w
End Function

' p 是否指的就是 wb 这一本（完整路径相同，或短路径同一）。用于校验 Open 交回的确实是请求的那一本。
Public Function AttachLink_PathMatchesWorkbook(ByVal p As String, ByVal wb As Object) As Boolean
    Dim fso As Object, f As Object
    On Error Resume Next
    AttachLink_PathMatchesWorkbook = False
    If wb Is Nothing Then Exit Function
    If Len(p) = 0 Then Exit Function
    If StrComp(p, CStr(wb.FullName), vbTextCompare) = 0 Then
        AttachLink_PathMatchesWorkbook = True
        Exit Function
    End If
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso Is Nothing Then Exit Function
    Dim a As String, b As String
    Set f = fso.GetFile(p)
    If Not f Is Nothing Then a = CStr(f.ShortPath)
    Set f = Nothing
    Set f = fso.GetFile(CStr(wb.FullName))
    If Not f Is Nothing Then b = CStr(f.ShortPath)
    If Len(a) > 0 And Len(b) > 0 Then
        If StrComp(a, b, vbTextCompare) = 0 Then AttachLink_PathMatchesWorkbook = True
    End If
End Function

' 两个路径是否指向同一个磁盘文件（认不出的别名写法兜底）：用 FSO 比对字节数与最后
' 修改时间，两项都相同才判为同一份——这是「很可能同一份」的证据，不做出错断言：
' 另一份同名复制品若两项也相同，会被当成同一份。取不到文件信息（文件被移走 / FSO 出错）
' 一律返回 False —— 宁可按「另一份同名文件」提示改名，也不要因此放行去 Open 一个不确定的目标。
Private Function SameFileIdentity(ByVal pathA As String, ByVal pathB As String) As Boolean
    Dim fso As Object, fa As Object, fb As Object
    SameFileIdentity = False
    On Error GoTo Fail
    If Len(pathA) = 0 Or Len(pathB) = 0 Then Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set fa = fso.GetFile(pathA)
    Set fb = fso.GetFile(pathB)
    If fa.Size <> fb.Size Then Exit Function
    If fa.DateLastModified <> fb.DateLastModified Then Exit Function
    SameFileIdentity = True
    Exit Function
Fail:
    SameFileIdentity = False
End Function

' 在已打开的工作簿里找【文件名相同、完整路径不同】的那一本（没有返回 Nothing）。
' 用途：Excel 不允许同一个实例里打开两份同名工作簿（实测：直接 Workbooks.Open 另一目录的同名文件，
' DisplayAlerts 开 / 关都返回 Nothing，开不出第二本），所以同名冲突必须在 Open 之前判定并如实说明。
' 说法分三种：同名的那本若就是用户正在编辑的底稿自己，不能叫用户「先关掉它」——大小与修改时间
' 也相同（映射盘 / UNC 等别名写法）就按中性说法说明应当就是底稿自己，否则建议改文件名；若是别的
' 同名工作簿，先说明可能是别名写法造成的「看起来路径不同」，再给出「先关掉那一本」的出路
' （文案见 AttachLink_ConflictNote）。
Public Function AttachLink_SameNameWorkbook(ByVal targetPath As String) As Object
    Dim name As String, w As Object
    On Error Resume Next
    Set AttachLink_SameNameWorkbook = Nothing
    If Len(targetPath) = 0 Then Exit Function
    name = CrossRefBaseName(targetPath)
    If Len(name) = 0 Then Exit Function
    For Each w In Application.Workbooks
        If StrComp(w.Name, name, vbTextCompare) = 0 Then
            Set AttachLink_SameNameWorkbook = w
            Exit Function
        End If
    Next w
End Function

' 同名冲突的提示文案（两种情形分开说，事实不能混）：
'   hostWb 自己就是那本同名工作簿 —— 不能叫用户「先关闭它」：那是他正在用的底稿；
'     若大小与修改时间也都相同，按中性说法提示「应当就是当前底稿自己」（这不是确认，见 SameFileIdentity），
'     仍拒绝打开（安全方向不变）；两项有一样不同才建议改文件名。
'   别的同名工作簿 —— 先说明可能是别名写法（映射盘 / UNC）造成的「看起来路径不同」，
'                      再给出「先关掉那一本」的出路。
Public Function AttachLink_ConflictNote(ByVal targetPath As String, ByVal hostWb As Object) As String
    Dim sameName As Object, name As String
    On Error Resume Next
    AttachLink_ConflictNote = ""
    name = CrossRefBaseName(targetPath)
    Set sameName = AttachLink_SameNameWorkbook(targetPath)
    If Not sameName Is Nothing Then
        If Not hostWb Is Nothing Then
            If sameName Is hostWb Then
                ' 同名的那本可能就是底稿自己，只是路径写法认不出（映射盘 / UNC 等）：
                ' 文件只有一份，叫用户「换文件名」做不到，要直接说不能引用自身。
                ' 宿主未保存时 FullName 为空 → SameFileIdentity 返回 False → 仍走原文案。
                ' 判定只靠大小 + 修改时间，所以说法保持中性（「应当就是」），不说成已确认。
                If SameFileIdentity(targetPath, CStr(hostWb.FullName)) Then
                    AttachLink_ConflictNote = "所选文件与当前底稿同名，大小和修改时间也相同，应当就是当前底稿自己（路径写法不同）。" & _
                        "为避免在同一个 Excel 里开出第二份同名工作簿，这里不打开它；要引用自身不必绕路。"
                    Exit Function
                End If
                AttachLink_ConflictNote = "所选文件与当前底稿同名（都是「" & name & "」）。Excel 不允许在同一个 Excel 里同时打开两份同名工作簿，" & _
                    "所以没法在这里引用它。请先给其中一份换个文件名，再重新操作。"
                Exit Function
            End If
        End If
    End If
    AttachLink_ConflictNote = "同名工作簿「" & name & "」已经在 Excel 里开着，但路径与所选文件不同。" & _
        "如果它就是所选文件（映射盘、UNC 等别名写法），请改用它在标题栏里显示的路径重新选择；" & _
        "如果是另一份同名文件，请先关掉那一本再试。"
End Function

' 目标底稿的打开状态（纯判定、无副作用；供测试经 Application.Run 直调）：
'   "same" / "conflict" / "none"
Public Function AttachLink_TargetOpenState(ByVal targetPath As String) As String
    On Error Resume Next
    AttachLink_TargetOpenState = "none"
    If Len(targetPath) = 0 Then Exit Function
    If Not WorkbookByPath(targetPath) Is Nothing Then
        AttachLink_TargetOpenState = "same"
        Exit Function
    End If
    ' 别名写法（8.3 短文件名 / 映射盘 / UNC）：完整路径比不出，按短路径同一性再找一次。
    ' 必须在 conflict 之前判：别名写法下文件名可能正是同名的那本，先判 conflict 会误报「请先关闭」。
    If Not AttachLink_WorkbookByAliasPath(targetPath) Is Nothing Then
        AttachLink_TargetOpenState = "same"
        Exit Function
    End If
    Dim targetName As String, w As Object
    targetName = CrossRefBaseName(targetPath)
    For Each w In Application.Workbooks
        If StrComp(w.Name, targetName, vbTextCompare) = 0 Then
            AttachLink_TargetOpenState = "conflict"
            Exit Function
        End If
    Next w
End Function

' 路径的最后一段（文件名）。只按 "\" 切：本功能处理的都是本地 / 共享盘路径
Private Function CrossRefBaseName(ByVal p As String) As String
    Dim k As Long
    k = InStrRev(p, "\")
    If k > 0 Then
        CrossRefBaseName = Mid$(p, k + 1)
    Else
        CrossRefBaseName = p
    End If
End Function

' 取得目标底稿（界面用）：
'   same     —— targetWb = 已打开的那一本，openedByUs = False；
'   conflict —— targetWb = Nothing，note = 同名冲突的提示（hostWb 自己同名 / 别的同名工作簿两种说法，
'               见 AttachLink_ConflictNote）；
'   none     —— 只读打开（成功 openedByUs = True；失败 targetWb = Nothing）。
' 打开前先拍已打开工作簿的快照；快照不完整（取不到或缺本）时不开任何文件，targetWb = Nothing。
' note 在 conflict 与「快照不完整」两种情况下非空；其它失败由调用方用原有文案。
' hostWb 只用于 conflict 文案（判断同名的是不是当前底稿自己）；不传按「别的同名工作簿」说。
Public Sub AttachLink_OpenTargetReadOnly(ByVal targetPath As String, ByRef targetWb As Object, _
                                         ByRef openedByUs As Boolean, ByRef note As String, _
                                         Optional ByVal hostWb As Object)
    On Error GoTo Fail
    Set targetWb = Nothing
    openedByUs = False
    note = ""
    Dim state As String
    state = AttachLink_TargetOpenState(targetPath)
    If state = "same" Then
        Set targetWb = WorkbookByPath(targetPath)
        If targetWb Is Nothing Then Set targetWb = AttachLink_WorkbookByAliasPath(targetPath)
        Exit Sub
    End If
    If state = "conflict" Then
        ' 没传底稿（测试钩子走这条路）就按当前活动工作簿认：同名的那一本是不是「当前底稿自己」。
        If hostWb Is Nothing Then Set hostWb = Application.ActiveWorkbook
        note = AttachLink_ConflictNote(targetPath, hostWb)
        Exit Sub
    End If

    ' 云占位符（按需文件未下载 / 离线）：不打开——Workbooks.Open 会触发透明下载。
    ' 2026-12-11 用户要求：引用入口只做提示，下载由用户自己在资源管理器里决定。
    note = AttachLink_CloudRefusalNote(targetPath)
    If Len(note) > 0 Then Exit Sub

    ' 没打开：只读打开（四重防护防卡死/防宏，与改版前一致）
    ' oracle 二轮：EnableEvents=False 不等于禁宏——宏经 AutomationSecurity 才真正
    ' 关闭（msoAutomationSecurityForceDisable=3）；出错路径必须 stateCaptured 门控，
    ' 防止「捕获前出错」把未初始化的 prev* 默认 False 写回全局（关闭事件/提示/刷屏）
    Dim prevEvents As Boolean, prevAlerts As Boolean, prevScreen As Boolean
    Dim stateCaptured As Boolean
    Dim prevAutoSec As Variant, autoSecSet As Boolean
    Dim before As Collection
    stateCaptured = False
    autoSecSet = False
    Set before = AttachLink_SnapshotWorkbooks()   '打开前拍对象快照（所有权判定见 AttachLink_WasOpenBefore）
    If before Is Nothing Then
        ' 取不到完整快照 → 无法确认哪一本是用户已打开的：一个文件都不打开，也不动上一轮的临时副本
        note = "无法确认当前已打开的工作簿，为避免误关您的工作簿，这次没有打开目标。请稍后重试。"
        Exit Sub
    End If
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
        ' 半开状态兜底（Open 返回对象但带错）：只关确实由本次 Open 新添的那本——
        ' 不是打开前就开着的那一本才关（别名写法下 Open 会交回用户那一本）
        If Not targetWb Is Nothing Then
            If Not AttachLink_WasOpenBefore(targetWb, before) Then targetWb.Close SaveChanges:=False
        End If
        Set targetWb = Nothing
        RestoreTargetAppState prevEvents, prevAlerts, prevScreen, prevAutoSec, autoSecSet
        stateCaptured = False
        Exit Sub
    End If
    ' Open 交回的对象必须是请求的那一份（实测：别名写法下 Open 可能交回另一本已打开的工作簿）。
    ' 对不上：本次新开的那本（不在快照里）关掉，如实返回「取不到」；用户本来就开着的一律不关。
    If Not AttachLink_PathMatchesWorkbook(targetPath, targetWb) Then
        If Not AttachLink_WasOpenBefore(targetWb, before) Then targetWb.Close SaveChanges:=False
        Set targetWb = Nothing
        RestoreTargetAppState prevEvents, prevAlerts, prevScreen, prevAutoSec, autoSecSet
        stateCaptured = False
        Exit Sub
    End If
    ' 所有权判定在还原宿主设置之前做（此时事件仍关着，判定本身也不触发任何东西）
    openedByUs = Not AttachLink_WasOpenBefore(targetWb, before)
    RestoreTargetAppState prevEvents, prevAlerts, prevScreen, prevAutoSec, autoSecSet
    stateCaptured = False
    Exit Sub
Fail:
    ' 打开过程中出现未处理的错误：只关本功能确实新打开的那本（打开前不在快照里、且是这一份 Open
    ' 返回的对象）、还原状态，如实返回「取不到」。用户开着的那一本绝不能关。
    On Error Resume Next
    If Not targetWb Is Nothing Then
        If Not before Is Nothing Then
            If Not AttachLink_WasOpenBefore(targetWb, before) Then targetWb.Close SaveChanges:=False
        End If
    End If
    Set targetWb = Nothing
    openedByUs = False
    If stateCaptured Then
        Application.EnableEvents = prevEvents
        Application.DisplayAlerts = prevAlerts
        Application.ScreenUpdating = prevScreen
        If autoSecSet Then Application.AutomationSecurity = prevAutoSec
    End If
End Sub

' 打开完成即还原宿主设置（WPS 不支持 AutomationSecurity 时 autoSecSet=False，不还原）
Private Sub RestoreTargetAppState(ByVal prevEvents As Boolean, ByVal prevAlerts As Boolean, _
                                  ByVal prevScreen As Boolean, ByVal prevAutoSec As Variant, ByVal autoSecSet As Boolean)
    On Error Resume Next
    Application.EnableEvents = prevEvents
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen
    If autoSecSet Then Application.AutomationSecurity = prevAutoSec
End Sub

' 关闭目标底稿：只关本功能打开的只读副本（openedByUs=True 且对象非空）
Public Sub AttachLink_CloseTarget(ByVal targetWb As Object, ByVal openedByUs As Boolean)
    On Error Resume Next
    If Not openedByUs Then Exit Sub
    If targetWb Is Nothing Then Exit Sub
    targetWb.Close SaveChanges:=False
End Sub

' 测试钩子（隐藏实例经 Application.Run 调用；生产不调用）：
' 返回一行可断言的文本：state=…; opened=0/1; nothing=0/1; note=…; count=工作簿数[; count_after_close=…]
Public Function AttachLink_TestOpenTarget(ByVal targetPath As String, ByVal doClose As Boolean) As String
    Dim wb As Object, openedByUs As Boolean, note As String
    Dim state As String, r As String
    state = AttachLink_TargetOpenState(targetPath)
    AttachLink_OpenTargetReadOnly targetPath, wb, openedByUs, note
    r = "state=" & state & "; opened=" & Abs(CInt(openedByUs)) & "; nothing=" & Abs(CInt(wb Is Nothing)) & _
        "; note=" & note & "; count=" & Application.Workbooks.Count
    If doClose Then
        AttachLink_CloseTarget wb, openedByUs
        r = r & "; count_after_close=" & Application.Workbooks.Count
    End If
    AttachLink_TestOpenTarget = r
End Function

'============================ 1e. 底稿引用 =============================
' 在单元格中插入指向同项目其他底稿【指定工作表】的超链接（带 SubAddress，点击即跳到该表 A1）。
' 引用模型（2.0）：直指目标底稿原文件，不复制、不登记任何台账。
' 读取工作表列表供选择（防选错工作表名导致点击链接时 Excel 卡死）：
' 目标底稿已由用户打开就直接用（不 Open、不 Close）；没打开才以只读副本打开、
' 读完立即关闭。打开只读副本时加三重防护：
'   EnableEvents=False（防目标宏运行）+ UpdateLinks=0（防外部链接刷新）
'   + DisplayAlerts=False（防弹窗）；AutomationSecurity=3 真正禁宏。
' 界面流程与测试钩子（AttachLink_TestCrossRefFlow）共用下面三个过程：CrossRefObtainTarget /
' CrossRefFinishInsert / InsertCrossRefCoreInner——在界面上把 CloseTarget 改回无条件关、
' 或把 FlattenSelection 改回用全局 Selection，测试钩子都会跟着失败。

' 第一步·取得目标底稿（文件对话框之后）：
'   targetWb 为空时，note 是给用户看的失败原因（conflict 与「快照不完整」有专门文案，其余为空 → 调用方用通用文案）；
'   couple 非空时，由本过程决定退出（弹框 / 取消即回到 hostWb），界面据此直接结束。
Public Sub CrossRefObtainTarget(ByVal hostWb As Object, ByVal hostCells As Object, ByVal targetPath As String, _
                                ByRef targetWb As Object, ByRef openedByUs As Boolean, ByRef sheetList As String, _
                                Optional ByRef note As String = "", Optional ByVal couple As Boolean = False)
    Dim cloudNote As String
    On Error GoTo Fail
    Set targetWb = Nothing
    openedByUs = False
    sheetList = ""
    note = ""
    If Len(targetPath) = 0 Then Exit Sub
    If targetPathMatchesHost(hostWb, targetPath) Then
        note = "不能引用当前底稿自身。"
        RestoreHostIfNeeded hostWb, couple
        Exit Sub
    End If
    AttachLink_OpenTargetReadOnly targetPath, targetWb, openedByUs, note, hostWb
    If targetWb Is Nothing Then
        If couple Then
            If Len(note) = 0 Then
                note = "无法读取目标底稿（文件可能被锁定或格式不支持）。"
                cloudNote = AttachLink_CloudHintForPath(targetPath)
                If Len(cloudNote) > 0 Then note = note & vbCrLf & cloudNote
            End If
            MsgBox note, vbExclamation, "AttachLink"
        End If
        RestoreHostIfNeeded hostWb, couple
        Exit Sub
    End If
    ' 身份判定：别名写法（映射盘 / 8.3 短文件名等）下 Open 交回的就是底稿自身——
    ' 路径字符串比对认不出，用对象身份判定（用户那本不关）
    If targetWb Is hostWb Then
        AttachLink_CloseTarget targetWb, openedByUs
        Set targetWb = Nothing
        openedByUs = False
        note = "不能引用当前底稿自身。"
        RestoreHostIfNeeded hostWb, couple
        Exit Sub
    End If
    On Error Resume Next
    Dim i As Long, n As Long
    n = targetWb.Worksheets.Count
    For i = 1 To n
        sheetList = sheetList & "  " & i & ". " & targetWb.Worksheets(i).Name & vbCrLf
    Next i
    Err.Clear
    On Error GoTo Fail
    Exit Sub
Fail:
    On Error Resume Next
    AttachLink_CloseTarget targetWb, openedByUs
    Set targetWb = Nothing
    openedByUs = False
    RestoreHostIfNeeded hostWb, couple
End Sub

' 第三步·关闭临时副本 → 恢复原底稿 → 写入（界面与测试钩子共用）。
' hostCells 为空时沿用全局 Selection（只有钩子会这样传）。
Public Function CrossRefFinishInsert(ByVal hostWb As Object, ByVal hostCells As Object, ByVal targetWb As Object, _
                                     ByVal openedByUs As Boolean, ByVal targetPath As String, _
                                     ByVal targetSheet As String, ByRef summary As String) As Boolean
    Dim cellList As Collection, sel As Object
    On Error GoTo Fail
    CrossRefFinishInsert = False
    summary = ""
    If hostWb Is Nothing Then Exit Function
    ' 关闭目标底稿（只关本功能打开的只读副本；用户自己开着的那本不动）
    AttachLink_CloseTarget targetWb, openedByUs
    ' 别名写法下目标经 Open 被激活过：先回到底稿，写入才落在底稿上（激活失败不中断，继续写）
    RestoreActiveHost hostWb
    If hostCells Is Nothing Then
        On Error Resume Next
        Set sel = Nothing
        Set sel = Selection
        Err.Clear
        On Error GoTo Fail
    Else
        Set sel = hostCells
    End If
    If TypeName(sel) <> "Range" Then
        summary = "失败：选区内没有可放置链接的单元格。"
        RestoreHostIfNeeded hostWb, True
        Exit Function
    End If
    Set cellList = FlattenSelection(sel)
    If cellList.Count = 0 Then
        summary = "失败：选区内没有可放置链接的单元格。"
        RestoreHostIfNeeded hostWb, True
        Exit Function
    End If
    ' 插入引用链接（引用模型：直指目标底稿原文件，不登记任何台账）
    summary = AttachLink_InsertCrossRefCore(targetPath, targetSheet, cellList(1))
    CrossRefFinishInsert = True
    Exit Function
Fail:
    On Error Resume Next
    summary = "失败：插入底稿引用未完成 - " & Err.Description
    CrossRefFinishInsert = False
    RestoreHostIfNeeded hostWb, True
End Function

' 界面流程（需要用户操作的地方——文件对话框、选工作表、结果弹框——都在这里）：
'   入口：hostWb 是调用时的活动工作簿，hostCells 是当时选区里的 Range（别名写法下
'         Workbooks.Open 会把目标激活并抢占全局 Selection / ActiveWorkbook，所以必须先存下来）。
Public Sub AttachLink_InsertCrossRef()
    On Error GoTo Fail
    Dim wb As Object, hostWb As Object, hostCells As Object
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
    ' 身份判定：别名写法（映射盘 / 8.3 短文件名等）下 Open 交回的就是底稿自身——
    ' 路径字符串比对认不出，用对象身份判定（用户那本不关）
    ' 先把底稿与选区存下来：后面的 Workbooks.Open 会把目标底稿激活并抢占全局 Selection / ActiveWorkbook
    Set hostWb = wb
    Set hostCells = Nothing
    On Error Resume Next
    If Selection.Parent.Parent Is wb Then Set hostCells = Selection
    Err.Clear
    On Error GoTo Fail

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

    ' 第二步：取得目标底稿（2026-12-09 评审会：不再无条件 Open/Close——
    ' 目标底稿若已由用户打开且带未保存修改，Open 会返回那一本、Close 会丢掉修改。
    ' 状态判定与只读打开见 AttachLink_OpenTargetReadOnly；用户自己开着的不动）
    Dim targetWb As Object, sheetList As String, i As Long
    Dim openedByUs As Boolean, note As String
    CrossRefObtainTarget hostWb, hostCells, targetPath, targetWb, openedByUs, sheetList, note, True
    If targetWb Is Nothing Then
        If note = "不能引用当前底稿自身。" Then MsgBox note, vbInformation, "AttachLink"
        Exit Sub
    End If
    On Error GoTo Fail

    Dim sheetCount As Long
    sheetCount = targetWb.Worksheets.Count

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

    ' 第三步：关闭临时副本 → 恢复原底稿 → 插入引用链接（与测试钩子同一段代码）
    Dim ok As Boolean, summary As String
    ok = CrossRefFinishInsert(hostWb, hostCells, targetWb, openedByUs, targetPath, targetSheet, summary)
    Set targetWb = Nothing
    If Not ok Or Left$(summary, 3) = "失败：" Then
        MsgBox summary, vbCritical, "AttachLink 底稿引用"
    Else
        MsgBox summary, vbInformation, "AttachLink 底稿引用"
    End If
    Exit Sub
CleanupTarget:
    On Error Resume Next
    AttachLink_CloseTarget targetWb, openedByUs
    Set targetWb = Nothing
    On Error GoTo Fail
    RestoreHostIfNeeded hostWb, True
    Exit Sub
Fail:
    On Error Resume Next
    Dim failDesc As String
    failDesc = Err.Description                    ' 清理动作可能清掉 Err，先存
    AttachLink_CloseTarget targetWb, openedByUs
    Set targetWb = Nothing
    RestoreHostIfNeeded hostWb, True
    MsgBox "插入底稿引用时出错：" & failDesc, vbCritical, "AttachLink"
End Sub

' 测试钩子（隐藏实例经 Application.Run 调用；生产不调用）：走与界面完全相同的
' CrossRefObtainTarget → CrossRefFinishInsert → InsertCrossRefCoreInner 三段，跳过对话框。
' hostCells 为空时沿用全局 Selection；工作表名给空串时，目标只有一张表就自动选它（与界面一致），
' 否则原样交给 Core（Core 会以「失败：」拒绝无效表名）。
' 返回一行可断言的文本：ok=0/1; summary=…; host=写入后活动工作簿名; target=目标工作簿名
Public Function AttachLink_TestCrossRefFlow(ByVal targetPath As String, ByVal targetSheetName As String, _
                                            ByVal hostCells As Object) As String
    Dim hostWb As Object, targetWb As Object, sheetList As String, note As String
    Dim openedByUs As Boolean, summary As String, ok As Boolean
    Dim ts As String, tn As String, activ As String
    On Error GoTo Fail
    AttachLink_TestCrossRefFlow = "ok=0; summary=失败：没有活动工作簿。"
    Set hostWb = ActiveWorkbook
    ' 给了 hostCells 就以它所在的工作簿为底稿（与界面里「选区属于当前底稿」等价），
    ' 免得调用方忘了先把底稿激活
    If Not hostCells Is Nothing Then
        On Error Resume Next
        Set hostWb = Nothing
        Set hostWb = hostCells.Worksheet.Parent
        Err.Clear
        On Error GoTo Fail
        If hostWb Is Nothing Then Set hostWb = ActiveWorkbook
    End If
    If hostWb Is Nothing Then Exit Function
    ts = targetSheetName
    CrossRefObtainTarget hostWb, hostCells, targetPath, targetWb, openedByUs, sheetList, note, False
    If Not targetWb Is Nothing Then
        If Len(ts) = 0 Then
            On Error Resume Next
            If targetWb.Worksheets.Count = 1 Then ts = targetWb.Worksheets(1).Name
            Err.Clear
            On Error GoTo Fail
        End If
        tn = ""
        On Error Resume Next
        tn = targetWb.Name
        Err.Clear
        On Error GoTo Fail
        ok = CrossRefFinishInsert(hostWb, hostCells, targetWb, openedByUs, targetPath, ts, summary)
        Set targetWb = Nothing
    Else
        If Len(note) = 0 Then note = "无法读取目标底稿。"
        RestoreHostIfNeeded hostWb, True
        summary = "失败：" & note
        ok = False
        tn = ""
    End If
    activ = ""
    On Error Resume Next
    activ = ActiveWorkbook.Name
    Err.Clear
    On Error GoTo Fail
    AttachLink_TestCrossRefFlow = "ok=" & Abs(CInt(ok)) & "; summary=" & Replace(summary, vbCrLf, " | ") & _
        "; host=" & activ & "; target=" & tn
    Exit Function
Fail:
    On Error Resume Next
    AttachLink_CloseTarget targetWb, openedByUs
    AttachLink_TestCrossRefFlow = "ok=0; summary=失败：AttachLink_TestCrossRefFlow - " & Err.Description
End Function

' 活动工作簿不是 hostWb 时就切回去（别名写法下 Open 把它抢走了）；出错不中断（降级为继续写）。
Private Sub RestoreActiveHost(ByVal hostWb As Object)
    Dim cur As Object
    On Error Resume Next
    If hostWb Is Nothing Then Exit Sub
    Set cur = Nothing
    Set cur = ActiveWorkbook
    If cur Is hostWb Then Exit Sub
    hostWb.Activate
    Err.Clear
End Sub

' couple = True 时（界面 / 钩子路径）把用户带回原底稿；失败不中断。
Private Sub RestoreHostIfNeeded(ByVal hostWb As Object, ByVal couple As Boolean)
    On Error Resume Next
    If Not couple Then Exit Sub
    RestoreActiveHost hostWb
End Sub

' targetPath 是否指的就是 hostWb 这一本：先用对象身份（别名写法下 Open 交回的就是这一本），
' 再用路径字符串（取不到对象时；大小写不敏感之外还比一次 8.3 短路径同一性交给 Open 判定，
' 字符串比对只覆盖最常见的「原样写法」）。
Private Function targetPathMatchesHost(ByVal hostWb As Object, ByVal targetPath As String) As Boolean
    On Error Resume Next
    targetPathMatchesHost = False
    If hostWb Is Nothing Then Exit Function
    If Len(targetPath) = 0 Then Exit Function
    ' 完整路径与 8.3 短路径各比一次：别名写法下字符串不同，但仍是同一本底稿
    If AttachLink_PathMatchesWorkbook(targetPath, hostWb) Then
        targetPathMatchesHost = True
        Exit Function
    End If
End Function

' 底稿引用核心（无对话框，供自动化直调）：引用模型（2.0）下链接直指目标底稿原文件、
' 带 SubAddress 跳转，不复制文件，不登记任何台账。返回汇总文本；「失败：」前缀=未插入。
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
    ' 宿主以目标单元格所属工作簿为准（别名写法下 Workbooks.Open 会把目标底稿设为活动工作簿，
    ' 此时全局 ActiveWorkbook 不是用户的原底稿）；取不到再退回 ActiveWorkbook。
    If Not targetCell Is Nothing Then
        On Error Resume Next
        Set wb = Nothing
        Set wb = targetCell.Worksheet.Parent
        Err.Clear
        On Error GoTo Fail
    End If
    If wb Is Nothing Then
        On Error Resume Next
        Set wb = Nothing
        Set wb = ActiveWorkbook
        Err.Clear
        On Error GoTo Fail
    End If
    If wb Is Nothing Then
        InsertCrossRefCoreInner = "失败：没有活动工作簿。"
        Exit Function
    End If
    If Len(wb.Path) = 0 Then
        InsertCrossRefCoreInner = "失败：活动工作簿尚未保存。"
        Exit Function
    End If
    ' V10：网页路径底稿（SharePoint/OneDrive）下无法插入底稿引用
    If IsWebPathWorkbook(wb) Then
        InsertCrossRefCoreInner = "失败：底稿保存在网页路径（SharePoint/OneDrive 网页版），无法插入底稿引用。请先把底稿另存到本地磁盘或局域网共享盘。"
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
    ' 自身引用判定同样按对象/短路径同一性：别名写法下字符串不同，但仍是同一本底稿
    If AttachLink_PathMatchesWorkbook(targetPath, wb) Then
        InsertCrossRefCoreInner = "失败：不能引用当前底稿自身。"
        Exit Function
    End If
    ' 引用模型（2.0）：不复制目标底稿——链接直指原文件（绝对地址，保存时 Excel 自行相对化）

    ' 插入链接：Address=目标底稿绝对路径，SubAddress=工作表!A1
    If targetCell.Hyperlinks.Count > 0 Then targetCell.Hyperlinks(1).Delete
    Dim relAddr As String, subAddr As String, dispName As String
    relAddr = fso.GetAbsolutePathName(targetPath)
    dispName = fso.GetBaseName(targetPath) & "-" & targetSheet
    ' SubAddress 转义（oracle 复核）：统一单引号包裹（Excel 对简单表名同样合法），
    ' 表名内的单引号按 Excel 规则双写——空格/引号/括号/数字开头等全部安全
    subAddr = "'" & Replace(targetSheet, "'", "''") & "'!A1"
    targetCell.Hyperlinks.Add Anchor:=targetCell, Address:=relAddr, SubAddress:=subAddr, TextToDisplay:=dispName

    Dim msg As String
    msg = "底稿引用已插入：" & vbCrLf & _
          "  显示名：" & dispName & vbCrLf & _
          "  指向：" & relAddr & vbCrLf & _
          "  工作表：" & targetSheet & vbCrLf & _
          "点击链接即打开原目标底稿并跳转到该工作表（未复制任何文件）。"
    InsertCrossRefCoreInner = msg
    Exit Function
Fail:
    InsertCrossRefCoreInner = "失败：插入底稿引用未完成 - " & Err.Description
End Function

'============================ 自检 ====================================
' 构建脚本用：确认模块可以编译
Public Function AttachLink_SelfTest() As Boolean
    AttachLink_SelfTest = (Len(ATTACH_FOLDER_NAME) > 0) And (Len(ATTACHLINK_VERSION) > 0)
End Function

' 版本探针：供安装器/看门狗日志经 Application.Run 查询（与 ATTACHLINK_VERSION 常量同源）。
' 注意函数名不能叫 AttachLink_Version——VBA 标识符大小写不敏感，会与常量重名（实测踩坑）
Public Function AttachLink_GetVersion() As String
    AttachLink_GetVersion = ATTACHLINK_VERSION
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

' 测试钩子（仅测试脚本使用）：强制工作簿快照返回 Nothing（模拟取不到完整快照）。
' 验证「无法确认已打开的工作簿时不打开任何文件、也不关用户的工作簿」。生产恒 False。
Public Sub AttachLink_TestSetSnapshotFail(ByVal onoff As Boolean)
    testSnapshotFail = onoff
End Sub

' 测试钩子（仅测试脚本使用）：快照枚举时跳过第 idx 本（0 = 不丢），验证计数闸门把
' 不完整快照判为无效。传用户那一本在 Workbooks 里的序号即可复现「快照缺了用户那本」。生产恒 0。
Public Sub AttachLink_TestSetSnapshotDrop(ByVal idx As Long)
    testSnapshotDrop = idx
End Sub

' 测试钩子（仅测试脚本使用）：跳过「按别名同一性找已打开工作簿」，让别名路径真的走到
' Workbooks.Open，覆盖「Open 交回用户那一本 → 对象身份兜底」这条路径。生产恒 False。
Public Sub AttachLink_TestSetSkipAlias(ByVal onoff As Boolean)
    testSkipAlias = onoff
End Sub

' 测试钩子（仅测试脚本使用）：V10 网页路径闸的可测入口——对给定路径文本返回
' 闸文案（"" = 可通过）。四个 Core 的闸都经 WebPathGateText/IsWebPathWorkbook。
Public Function AttachLink_TestWebPathGate(ByVal pathText As String) As String
    AttachLink_TestWebPathGate = WebPathGateText(pathText)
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

Private Function Ch(ByVal x As Long, ByVal y As Long, ByVal z As Long) As Long
    Ch = (x And y) Or ((Not x) And z)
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

' 测试钩子（生产不调用）：把下一次属性读取强制成 attrs；传 -1 恢复真实读取。返回上一次的值。
Public Function AttachLink_TestSetCloudAttrs(ByVal attrs As Long) As Long
    On Error Resume Next
    If testCloudAttrsOn Then
        AttachLink_TestSetCloudAttrs = testCloudAttrs
    Else
        AttachLink_TestSetCloudAttrs = -1
    End If
    testCloudAttrs = attrs
    testCloudAttrsOn = (attrs >= 0)
End Function

' 云占位符 / 离线文件的补充说明（"" = 不是，调用方不用追加）。
' 只看三个属性位；文件不存在时 GetFileAttributesW 返回 -1，同样返回 ""。
' 用于「打开源工作簿」「底稿引用」读取目标失败时，把「受保护视图 / 被锁定」之外最常见的一种原因说出来。
Public Function AttachLink_CloudHintForPath(ByVal path As String) As String
    Dim attrs As Long
    On Error Resume Next
    AttachLink_CloudHintForPath = ""
    If Len(path) = 0 Then Exit Function
    If testCloudAttrsOn Then
        attrs = testCloudAttrs
    Else
        attrs = AttachLink_GetFileAttributesW(StrPtr(path))
    End If
    If attrs = -1 Then Exit Function
    If (attrs And ATTACHLINK_FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS) <> 0 Or _
       (attrs And ATTACHLINK_FILE_ATTRIBUTE_RECALL_ON_OPEN) <> 0 Or _
       (attrs And ATTACHLINK_FILE_ATTRIBUTE_OFFLINE) <> 0 Then
        AttachLink_CloudHintForPath = "这个文件还没下载到本机（OneDrive / SharePoint 的按需文件，或当前处于离线状态）：请联网后在资源管理器里右键它选「始终保留在此设备上」，等同步完成后再试。"
    End If
End Function

' 云占位符 / 离线文件的「拒绝打开」说明（"" = 可以先打开）。
' 2026-12-11 用户要求：引用入口不得因为 Workbooks.Open 触发透明下载——没下载到本机的文件一律不打开，
' 只提示用户先自己下载。放在 Open 之前判断，命中即返回说明、调用方直接退出。
Public Function AttachLink_CloudRefusalNote(ByVal path As String) As String
    Dim hint As String
    On Error Resume Next
    AttachLink_CloudRefusalNote = ""
    If Len(path) = 0 Then Exit Function
    hint = AttachLink_CloudHintForPath(path)
    If Len(hint) = 0 Then Exit Function
    AttachLink_CloudRefusalNote = "这个文件还没下载到本机（OneDrive / SharePoint 的按需文件，或当前处于离线状态）。" & _
        "为了避免触发自动下载，这次没有打开它：请联网后在资源管理器里右键它选「始终保留在此设备上」，等同步完成后再操作。"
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

' 选区不足时向下续排一个空格（跳过非空格与合并格，最多向下找 MAX_EXTEND_CELLS 行）：
' 多列的连续选区 -> 从选区下方第一行起、按选区的列宽逐行找；
' 其余（单格 / 单列 / 不连续选区）-> 从列表末格的下一行起、在末格所在列向下找。
Private Function ExtendCellListDown(ByVal cellList As Collection, ByVal sel As Object) As Boolean
    On Error GoTo Done
    ExtendCellListDown = False
    If cellList.Count = 0 Then Exit Function
    Dim lastCell As Object, ws As Object, r As Long, c As Long, cand As Object
    Dim minC As Long, maxC As Long, r0 As Long, maxR As Long
    Set lastCell = cellList(cellList.Count)
    Set ws = lastCell.Worksheet
    minC = lastCell.Column
    maxC = minC
    r0 = lastCell.Row + 1
    If sel.Areas.Count = 1 Then
        If sel.Columns.Count > 1 Then
            minC = sel.Column
            maxC = sel.Column + sel.Columns.Count - 1
            r0 = sel.Row + sel.Rows.Count
        End If
    End If
    maxR = ws.Rows.Count
    If r0 + MAX_EXTEND_CELLS < maxR Then maxR = r0 + MAX_EXTEND_CELLS
    For r = r0 To maxR
        For c = minC To maxC
            Set cand = ws.Cells(r, c)
            If Not cand.MergeCells Then
                If Application.WorksheetFunction.CountA(cand) = 0 Then
                    cellList.Add cand
                    ExtendCellListDown = True
                    Exit Function
                End If
            End If
        Next c
    Next r
Done:
    Err.Clear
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

' 按完整路径在已打开工作簿中查找（找不到返回 Nothing）。
' 保存保护用它清理已关闭工作簿的归一化失败记录（PruneNormFailRecords）。
Private Function WorkbookByPath(ByVal fullPath As String) As Object
    Dim w As Object
    For Each w In Application.Workbooks
        If StrComp(w.FullName, fullPath, vbTextCompare) = 0 Then
            Set WorkbookByPath = w
            Exit Function
        End If
    Next w
End Function
