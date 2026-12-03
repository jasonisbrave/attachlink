# AttachLink 2.0 —— 审计底稿附件链接加载项（预研）

[![Pre-release AttachLink 1.9.2](https://img.shields.io/badge/AttachLink-1.9.2%20%E9%A2%84%E7%A0%94-217346)](https://github.com/jasonisbrave/attachlink/tree/2.0)
[![Pre-release Re-Filing 0.4.3](https://img.shields.io/badge/Re--Filing-0.4.3%20%E9%A2%84%E7%A0%94-8A5A00)](https://github.com/YehOlt/Re-Filing)
[![License: MIT](https://img.shields.io/badge/License-MIT-217346)](https://github.com/jasonisbrave/attachlink/blob/2.0/LICENSE)
![Platform Windows + desktop Excel](https://img.shields.io/badge/Platform-Windows%20%2B%20%E6%A1%8C%E9%9D%A2%E7%89%88%20Excel-0078D6?logo=windows&logoColor=white)

> [!IMPORTANT]
> **当前是 2.0 分支的预研组合：AttachLink 1.9.2 + Re-Filing 0.4.3，不是 GitHub 正式 Release，也未达到直接推广到生产归档的验收状态。**
>
> 「2.0」是分支与演进方向；本轮实际组件版本仍是 **AttachLink 1.9.2 / Re-Filing 0.4.3**。真实鼎信诺导出、`_history` 随件交接及完整端到端归档仍需人工验收。正式使用前应完成相应验收，不要把本页的测试记录理解为生产适用性或安全性的保证。

AttachLink 是 Excel 加载项（`.xlam`，走「Excel 加载项」通道，**不注册 COM**），用于在审计底稿中建立附件链接。2.0 的核心变化是：

> **编制时直接引用源文件并登记身份，不复制附件；归档时由 Re-Filing 统一复制附件、把底稿链接改为相对地址，并复核真实链接与文件哈希。**

宏全部在加载项内，**底稿文件保持无宏**；AttachLink 与鼎信诺 COM 加载项可以共存。

**目录**

- [当前状态与适用范围](#当前状态与适用范围)
- [快速开始：编制到归档](#快速开始编制到归档)
- [AttachLink 功能与使用入口](#attachlink-功能与使用入口)
- [中介文件与身份契约](#中介文件与身份契约)
- [Re-Filing 合同任务与历史交接](#re-filing-合同任务与历史交接)
- [五项 P0 修复与失败恢复](#五项-p0-修复与失败恢复)
- [安装、升级与卸载](#安装升级与卸载)
- [与鼎信诺共存及两级部署](#与鼎信诺共存及两级部署)
- [健康检查与排障](#健康检查与排障)
- [当前限制与范围外事项](#当前限制与范围外事项)
- [本轮验证与产物核对](#本轮验证与产物核对)
- [开发者资料](#开发者资料)
- [致谢](#致谢)

---

## 当前状态与适用范围

| 组件 | 当前版本 | 职责 | 状态 |
|:---|:---|:---|:---|
| AttachLink | **1.9.2** | 在 Excel 中插入直接引用、登记 UUID 与源文件信息；保留链接管理能力 | 预研，非正式 Release |
| Re-Filing | **0.4.3** | 执行合同任务或人工归集：复制附件、改写相对链接、备份底稿、复核并留痕 | 预研，非正式 Release |

环境边界：

- **Windows + 桌面版 Microsoft Excel**；安装脚本要求 PowerShell 5.1+。加载项沿用 Excel 2010+ 的兼容代码路径，但本轮测试不等于逐版本覆盖验收。
- 看门狗默认使用 `AttachLink.Watchdog.exe`，依赖 **.NET Framework 4.8**；Windows 10 1903 以后与 Windows 11 通常自带。需要时可用 `-LegacyPowerShell` 退回 PowerShell 版看门狗。
- **WPS 表格不属于 2.0 当前支持与验收范围**。1.x 文档中的 WPS 功能、性能和菜单承诺不适用于本组合；看门狗仍只附着 `EXCEL.EXE`，不会主动向 WPS 注入加载项。
- 编制端不支持 Mac / 网页版 Excel；网页路径底稿会被相关入口拦截。归档件中的普通超链接本身不依赖加载项，接收方可直接点击，但内容核验需要完整附件与 `_history`。
- 鼎信诺归档输出建议采用 **xlsx** 并保留普通超链接。`.xls` / `.xlsb` 不属于本轮合同任务的端到端归档承诺，不能因人工模式能读取老格式就视为已支持。

分发与升级口径：

- 当前没有 `AttachLink-1.9.2` / `Re-Filing-0.4.3` 组合的 GitHub 正式 Release。预研安装器或源码应由维护者同批提供、构建和核对。
- **不支持从 1.x 一键更新到 2.x**。安装器虽然保留检查更新机制，但当前没有可供本预研组合使用的正式发布通道。
- 预研迭代时请使用同批 AttachLink 与 Re-Filing，不要单独替换其中一端；已部署两级环境的机器必须同步更新用户级与机器级副本。

---

## 快速开始：编制到归档

### 1. 编制期：直接引用，不复制

1. 先把底稿保存到本地磁盘或局域网共享目录。
2. 选中要放链接的单元格，右键选择 **「插入附件链接（可多选）」**，或按 **Ctrl+Shift+A**。
3. 可多选源文件。AttachLink 在单元格中建立**直接指向源文件**的链接，**不把源文件复制到底稿同级「附件」文件夹**。
4. 对文件附件和底稿引用，AttachLink 计算初始源文件 SHA-256，生成随机 UUID，并尝试写入 `登记引用`；只有事件持久化成功，才会报告登记成功。
5. 为保存中介记录，会在底稿同级创建 `附件\_history\`。插入成功但登记写入失败时，链接会保留，界面必须明确提示「未登记」或「未完整写入」，不能把链接存在当作登记成功。

> [!NOTE]
> 初始链接通常使用源文件的绝对地址，Excel 保存时也可能自行调整地址形态。**归档前的直接引用不是可独立交付的归档件**；只有 Re-Filing 完成复制与链接改写后，才进入自包含归档流程。

### 2. 鼎信诺导出后：先交接历史

- AL 不知道未来鼎信诺导出路径，**不会预写未来目录的任务**。
- 编制期的 `附件\_history` 必须实际随件到达导出目录；或者由用户明确选择编制期 `_history`，**人工复制导入并逐字节 / SHA-256 核对**。这里不是自动合并，也不应理解为已有自动交接向导。
- 导出目录没有 `auditlog.jsonl`，但台账表明已有登记引用时，会报 **`HISTORY_HANDOFF_REQUIRED`**。此时不得新建空日志，把既有引用冒充新的 v1。
- 人工导入时若发现目标目录已有不同字节的历史，必须按 **`HISTORY_CONFLICT`** 停止并交人工确认，不自动合并；当前没有自动导入 / 合并器替你完成这项判断。

### 3. 在真实导出目录生成并执行任务

1. 在**实际导出目录**打开任一底稿，右键选择 **「归档（Re-Filing）」**。
2. AttachLink 先运行 Re-Filing `--version`，要求至少 **0.4.1 / contract schema 1**；本预研配套版本为 **0.4.3**。
3. 校验通过后，AL 为当前真实目录生成不可变 `RFjob_<uuid>.json`，包含当时的显式附件 ID 快照，再用 `--job` 启动 RF。
4. RF 先只读预检，再依次执行：全局命名规划 → 底稿备份与字节核对 → 附件临时复制与哈希核对 → 临时 OOXML 改写 → 重新读取真实 Target / 路径 / 哈希 → 批量写 `归档完成` → 重建 ledger 投影 → 写 result。
5. 只有真实复制、链接改写、复核与完成记录满足条件，才可显示完成。写入失败、用户取消、身份或版本冲突都不能假报成功。
6. 归档后请运行一次「附件清单 / 体检」，再把**整个项目目录**移动到另一位置试开链接。交付时保持「底稿 + 附件 + `_history`」整体打包。

> [!WARNING]
> 版本校验失败时，AL 可以经用户确认退到「目录参数人工模式」。**人工模式不等于合同任务对接成功**，不具备本页所述的全部登记接续与任务幂等语义。

### 4. 命令行形式

```text
Re-Filing_v0.4.3.exe --version
Re-Filing_v0.4.3.exe "<具体底稿目录>"
Re-Filing_v0.4.3.exe --job "<实际 RFjob 路径>"
```

- `--version` 输出组件版本与 `contract-schema 1`。
- `--job` 无界面执行合同任务；只有 result 为 `completed` 时进程退出码为 0，其它完成状态或失败均为非 0。
- `--job` 与目录参数同时出现时，目录必须与 `job.root` 一致。
- 仅传目录是人工独立模式，不视为 AL/RF 合同对接成功。

---

## AttachLink 功能与使用入口

| 菜单路径 | 当前行为 |
|:---|:---|
| **插入附件链接（可多选）** | 直接引用源文件，不复制；逐格插入，可向下扩展；文件附件写 `登记引用` + UUID + ledger 投影。快捷键 **Ctrl+Shift+A** |
| **插入文件夹引用** | 直接引用原文件夹，不复制；只写 ledger 目录条目。本版**不写空哈希的 `登记引用`，合同任务跳过目录项** |
| **插入底稿引用** | 直指目标底稿原文件并带工作表跳转；写 `登记引用` + UUID + ledger。RF 当前将目标底稿标为「不复制」，交付时仍需人工保证目标底稿随件及链接有效 |
| **归档（Re-Filing）** | 校验版本，为当前真实目录创建不可变 job，并以 `--job` 启动 RF；不是简单打开目录工具就算完成对接 |
| **附件管理 ▸ 附件清单 / 体检** | 按工作表生成清单，检查断链、内容哈希与版本冲突；内容/版本依据为 `auditlog.jsonl`，不是 CSV。快捷键 **Ctrl+Shift+K** |
| **附件管理 ▸ 附件断链修复** | 对既有附件链接按 auditlog 中的内容身份进行修复；不可读或冲突时失败关闭，不按文件名强行误连 |
| **附件管理 ▸ 附件版本更新** | 仅处理当前底稿「附件」夹内、已登记的文件；先校验临时副本并备份替换，再追加受控替换事件。归档前的外部直接引用需先完成归档或修复 |
| **附件管理 ▸ 重命名链接显示名** | 只改显示文本，不改源文件、附件身份或链接目标；支持选区批量处理 |
| **附件管理 ▸ 附件删除（仅移除链接）** | 只移除本工具登记的链接并撤销对应 ledger 引用，**不删除任何源文件或附件文件**；部分失败会如实汇总 |
| 视图 → 宏 → `AttachLink_ClearSelection` | 清除选区链接的通用入口 |

补充说明：

- 一个单元格最多一个超链接；目标格已有链接时会被替换。文件名或引用文件夹名含 `#` 时拒绝建立，因为 Excel 会截断链接地址。
- 清单每次生成会整表重建；不是本工具生成的同名「附件清单」表不会被覆盖。受保护的清单表或工作簿结构需先解除保护。
- 体检可按 Esc / Ctrl+Break 取消；取消时丢弃本次待写登记，不把已处理数量当成已登记数量。写入失败时，本次「已登记」会改标为「登记未持久化」。
- 体检仍可对已归档附件提示源文件更新，并经确认走受控替换与登记。**这与 RF 合同任务遇到源变化时的行为不同：RF 会停止并要求回 AL 重新登记，不在 job 内自动升版。**
- 版本更新如果已经完成文件替换、但 auditlog 追加失败，会明确提示「文件已替换、记录写入失败」，不会倒报一次完整成功。
- 保存前归一化仍保留，但仅处理**已经指向当前底稿附件夹**、又被 Excel 改成绝对地址的链接；它不会把编制期外部源引用变成归档副本，也不能代替 Re-Filing。
- 旧「归档迁移（批量）」仍保留 Core 供自动化与历史测试，**不在右键菜单，也不是 2.0 新流程的推荐入口**。

---

## 中介文件与身份契约

实现基线见 [归档中介契约 v1](shake-hand/v3/归档中介契约_v1.md)。所有中介文件位于实际项目目录的 `附件\_history\`。

| 文件 / 目录 | 角色 | 不能怎样理解 |
|:---|:---|:---|
| `auditlog.jsonl` | **内容身份、版本与历史的唯一真相**；新事件按附件身份接续 | ledger 或 result 不能替代不可读的 auditlog；不得删除它来「洗白」内容变更 |
| `RFsource_ledger.json` | 可重建的当前状态投影，保存源路径、单元格引用、arch、hash、ID 等 | 不是独立于 auditlog 的第二套版本真相；损坏或缺失不能反推空历史 |
| `RFjob_<uuid>.json` | 不可变任务请求；只描述创建时真实存在的路径与当时 ID 快照 | 创建后不能改；状态不写回 job；复制来的旧 job 不能换个目录直接复用 |
| `RFresult_<uuid>.json` | 执行报告与机器可读状态 | 不是完成真相；result 丢失时可由 auditlog 完成事件辅助重建 |
| `backup-<时间戳>\` | 待写底稿的真实备份，写入前逐份核对 SHA-256 | 不是形式上的空目录；失败恢复不完全时会明确报 `RECOVERY_FAILED` |
| `RFsync.lock` | AL/RF 共同的短元数据提交锁 | 不是按文件时间判断所有权的普通标记文件 |

### auditlog 的 17 个字段

`auditlog.jsonl` 使用 UTF-8 无 BOM、一行一条 JSON，正常写入只追加、不覆盖旧历史。新记录按以下顺序写入：旧 15 字段后追加 `attachment_id`、`job_id`。

```text
at tool by action ver created updated cell display arch arch_text src old new note attachment_id job_id
```

关键规则：

- **附件身份**：新附件由 AL 通过 Windows `CoCreateGuid` 生成随机 UUID；不能用文件名、basename、内容哈希或 arch 代替。
- **登记引用**：文件附件与底稿引用写 `action=登记引用`、新 UUID、空 `job_id`；新 ID 从 `ver=1` 开始，`new` 是初始源文件完整 SHA-256，`arch` 是预期附件名，`src/cell` 是当时的真实来源与底稿位置。
- **归档完成**：RF 只有在附件复制、底稿相对链接改写、真实 Target 与 hash 复核全部成功后才写；必须接续同一 `attachment_id` 并填写当前 `job_id`。同一 `(attachment_id, job_id, 归档完成)` 重跑不重复写。
- **版本与冲突**：同哈希沿用版本和创建时间；哈希变化才按契约接力。同 ID、同 ver 出现不同非空 new 时整组冲突，双方禁止自动写。
- **路径与哈希**：`arch` 使用小写、相对附件夹根目录、反斜杠分隔；拒绝绝对路径、URI 与 `..`。OOXML Target 使用 `/`。`new/old` 必须是完整 64 位小写 SHA-256，不能用展示占位符。
- **读取失败**：逐行坏 JSON / 非对象记录可跳过；整份文件因 I/O 或编码问题不可读时必须失败关闭，不能解释为空历史。
- **旧 15 字段**：仅以 `legacy:<规范化 arch>` 兼容读取，不批量补 UUID、不改写旧行。只有唯一身份与内容接续证据齐全时才允许收养；多身份或歧义改名链失败关闭。**本版不做旧日志批量迁移。**
- **目录引用**：本版没有逐文件内容版本模型，不写空哈希冒充文件版本；合同任务跳过目录项。

### 共同 Win32 句柄锁

AL 与 RF 的 auditlog / ledger 写入共同使用 `_history\RFsync.lock`：

- Windows 上以 `CreateFileW` 打开，访问权限为 `GENERIC_READ | GENERIC_WRITE | DELETE`，`dwShareMode=0`，`OPEN_ALWAYS`。
- 独占句柄一直持有到短元数据提交结束；句柄内记录 owner token、PID 与时间。
- 支持同进程可重入；深度归零且 token 匹配时，以 `SetFileInformationByHandle` 标记 delete-on-close，再关闭句柄删除。
- 不能先关闭句柄再按路径删除，不能仅凭时间强抢活锁。60 秒只用于诊断，不是破坏互斥的依据。
- 进程崩溃后由 OS 释放句柄，遗留锁文件可被后续操作复用。锁只覆盖短元数据提交，不包大文件复制。

---

## Re-Filing 合同任务与历史交接

### job 的真实目录限制

`RFjob schema 1` 至少包含：

```json
{
  "schema": 1,
  "job_id": "uuid",
  "stage": "inserted",
  "root": "实际项目目录 R",
  "auditlog": "R\\附件\\_history\\auditlog.jsonl",
  "ledger": "R\\附件\\_history\\RFsource_ledger.json",
  "attachment_ids": ["创建时的显式 ID 快照"],
  "doc_map": [],
  "created_by": "AttachLink v1.9.2"
}
```

- `root` 必须等于本次启动的真实目录；不能只因为路径「位于某个项目附近」就接受。
- `auditlog` 与 `ledger` 必须分别等于该 root 下规范的 `附件\_history` 路径，不能仅满足「位于 root 内」。
- AL 正常创建 job 时写入**当时的显式 ID 快照**。创建后新增的 ID 不得被旧任务吞入；空快照也是有效过滤集合。
- 可执行但未登记、或无法唯一识别身份的链接使整个 job 以 **`REGISTRATION_REQUIRED`** 失败，RF 不得现场生成新身份。
- `doc_map` 仅允许用户明确确认的映射；本版实现只接受空表。非空时报 **`DOC_MAP_UNSUPPORTED`**，不静默忽略，也不按相似文件名猜映射。
- RF 选择具体底稿目录时会拦截磁盘根、系统顶层目录、用户目录、桌面/文档/下载等大目录、云盘同步根，以及把「附件」输出目录误当底稿根的情况。子目录底稿默认不归集。

### 历史交接只接受两条路

1. 编制期 `_history` **实际随件**到达导出目录；或
2. 用户明确选择编制期 `_history`，**人工复制导入并逐字节 / SHA-256 核对**。

这里的人工导入是用户操作，不是自动合并器。导入后，导出目录是唯一写点，源历史冻结。目标已有不同字节的历史时，应按 `HISTORY_CONFLICT` 停止并人工确认，不自动合并。旧 job 必须在实际导出目录重新生成。

本版不会自动感知鼎信诺导出、预测未来路径、自动猜原文件与导出文件映射，也不会跨日志自动合并。

### 常见任务状态

| 状态 / 代码 | 含义与处理 |
|:---|:---|
| `completed` | 本 job 的完成条件满足；仍可用 auditlog 与实际 Target/hash 追溯核对 |
| `HISTORY_HANDOFF_REQUIRED` | 先完成真实 `_history` 随件或人工字节导入，不要创建空 auditlog |
| `HISTORY_CONFLICT` | 人工交接发现两边历史字节不同时的停止判定；保留现场并人工确认，当前没有自动合并器 |
| `REGISTRATION_REQUIRED` | 回 AL 补齐并持久化登记；不要在 RF 中现场编身份 |
| `SOURCE_CHANGED` | 源文件当前 hash 与登记不符；回 AL 走受控更新并重新登记，本 job 不自动升版 |
| `LINK_KIND_UNSUPPORTED` | formula / field 锚点在本 Pass 被拒绝；不要把它当作已归集 |
| `DOC_MAP_UNSUPPORTED` | 当前不接受非空 doc_map；不要靠文件名猜测替代确认 |
| `SNAPSHOT_AMBIGUOUS` | 空集合兼容任务遇同秒登记无法排序，零写；AL 正常显式 ID 快照不依赖这种猜测 |
| `PARENT_CHANGED` | 预检后父版本已变化，整组零写；重新核对后再下发任务 |
| `INCOMPLETE_JOB` | 完成事件没有覆盖全部预期 ID，不得显示 completed；按备份与实际状态核对后续跑 |
| `completed_projection_stale` | auditlog 已完成但 ledger 投影未写好；重跑只重建投影，不重复完成事件、不回滚日志 |
| `RECOVERY_FAILED` | 恢复未完全成功；停止重复尝试，保留备份与失败报告并人工处置 |

---

## 五项 P0 修复与失败恢复

### 五项 P0 已落地

1. **跨工作表关系不再串写**：按 `(rels_part, rid)` 精确定位链接；不同 sheet 各自出现的 `rId1` 不会互相覆盖。
2. **同名异内容不再误复用**：跨底稿、磁盘历史与后续批次统一规划最终 arch；不同 ID 默认不共享 arch，同名异内容不跳过、不覆盖。
3. **本地链接统一相对化**：包括原有 `file:///` URI 在内的本地 Target 都改为相对地址，不再把编制机绝对路径留进归档件。
4. **改写前有真实底稿备份**：全部待写底稿先复制到 `_history\backup-<时间戳>\` 并逐份核对字节；备份失败即中止，尚未改写底稿。
5. **完成后复核真实文件**：重新读取实际底稿，逐锚点核对 Target、解析路径与附件实际 hash；不再以计划或内存状态代替落盘结果。

### 提交与恢复承诺

- 完成事件前发生失败：恢复已替换底稿，仅删除本 job 新建副本，保留备份与失败 result。
- 本批完成事件批量追加；任一完成事件不能落盘时，不得留下本批其它完成事件。追加失败只可截除本次新追加的残缺字节，不重写旧历史。
- 锁、auditlog 或关键复核失败时，界面不得标为已归档。
- auditlog 已写、ledger 失败时报告 `completed_projection_stale`；随后只重建 ledger，不重复完成事件，也不回滚已经提交的日志。
- result 丢失不代表历史丢失；running 状态重开须依据计划、备份与实际 hash 恢复或续跑，不能另起 job 静默覆盖。
- 扫描与选择阶段取消不改文件；体检取消不写待登记事件；写入与冲突不伪报成功。

> [!WARNING]
> 本版**不承诺多文件操作系统级原子事务，也不提供通用「撤销」按钮或全自动崩溃恢复**。当前承诺是：不假完成、保留真实备份、按实现路径尽力恢复并可核对续跑；恢复失败会明确报告，仍可能需要人工介入。

---

## 安装、升级与卸载

### 按角色选择安装

| 使用场景 | 建议 |
|:---|:---|
| 普通 Excel 中编制、查看或体检 | 「一键安装」；不用鼎信诺或没有管理员权限时选「更多选项 → 仅安装加载项」 |
| 在鼎信诺以管理员身份拉起的 Excel 中编制 | 必须「一键安装」，同时完成用户级加载项与机器级鼎信诺环境部署 |
| 使用 AL → RF 合同任务 | 确认安装结果中 Re-Filing 也已安装为 **0.4.3**；仅装 xlam 不包含完整对接环境 |
| 只接收归档件并点击普通链接 | 不装加载项也可点击；需要清单、哈希体检或修复时再安装 |

### 安装器（推荐）

以下步骤适用于维护者提供的同批预研安装器，或在源码工作区自行构建的安装器：

1. 关闭 Excel（含鼎信诺）与 WPS 表格，避免旧加载项或文件占用。
2. 运行 `AttachLinkSetup.exe`，点 **「一键安装」**；需要使用鼎信诺时，以**当前登录账户的管理员身份**通过 UAC。
3. 「一键安装」依次完成用户级加载项、Re-Filing 用户级安装、机器级看门狗部署，并在成功后自动做一次只读健康检查。
4. 安装完成后彻底重启 Excel；在单元格右键确认菜单出现，再按需运行健康检查。

注意：

- 使用**另一个管理员账户**授权时，机器级任务不会属于当前登录用户；安装器会在改动前停止该部署。普通加载项与鼎信诺环境的安装结论要分开看。
- Re-Filing 安装到 `%LOCALAPPDATA%\Programs\AttachLink\Re-Filing\`，并创建开始菜单「AttachLink 归档（Re-Filing）」。它不进提权的 Program Files。
- **Re-Filing 安装失败在安装器中是非致命子步骤**，只会在结果里单列，可能不改变总体退出码。因此不能只凭「加载项安装成功」认定 RF 可用；应核对 Re-Filing 结果行、安装目录及 `--version`。
- 安装器与 RF exe 当前未做 Authenticode 签名，Windows / 安全软件可能提示或拦截。只使用维护者同批提供的文件；SmartScreen 提示本身不是安全验证。
- 安装 / 卸载 / 更新进行中不要同时启动第二个安装器；当前没有跨进程单实例互斥。

常用静默参数：

```text
AttachLinkSetup.exe /install-all        一键安装
AttachLinkSetup.exe /install            仅安装加载项
AttachLinkSetup.exe /deploy-elevated    仅部署鼎信诺环境（维护用）
AttachLinkSetup.exe /uninstall          一键卸载
AttachLinkSetup.exe /uninstall-elevated 仅卸载机器级环境（维护用）
AttachLinkSetup.exe /selfcheck          检查安装器内嵌载荷
AttachLinkSetup.exe /healthcheck        只读健康检查
```

安装日志：`%TEMP%\AttachLinkSetup.log`。

### 脚本与手动安装（备用）

在完整源码目录运行：

```powershell
# 备用入口：仅用户级加载项；不安装 RF，也不自动部署机器级看门狗
powershell -ExecutionPolicy Bypass -File scripts\setup.ps1

# 仅用户级安装 / 卸载
powershell -ExecutionPolicy Bypass -File build\install.ps1
powershell -ExecutionPolicy Bypass -File build\install.ps1 -Uninstall

# 管理员 PowerShell：鼎信诺机器级看门狗
powershell -ExecutionPolicy Bypass -File build\install-elevated.ps1

# 需要时退回 PowerShell 看门狗
powershell -ExecutionPolicy Bypass -File build\install-elevated.ps1 -LegacyPowerShell
```

手动加载 xlam：把 `dist\AttachLink.xlam` 放到固定目录，在 Excel「文件 → 选项 → 加载项 → 管理：Excel 加载项 → 转到 → 浏览」中选择并勾选；如宏被禁用，把该固定目录加入「信任中心 → 受信任位置」。**手动装 xlam 不会自动安装 Re-Filing，也不会部署鼎信诺看门狗。**

脚本分发至少需要：`dist\AttachLink.xlam`、`scripts\setup.ps1`、`scripts\healthcheck.ps1`、`build\install.ps1`、`build\install-elevated.ps1`，以及 `dist\AttachLink.Watchdog.exe`、`dist\AttachLink.WatchdogLauncher.exe`、`scripts\watchdog.ps1`。缺少产物时不要假定安装器能现场补齐。**脚本入口不安装 Re-Filing**；需要 RF 对接时，应使用同批安装器，或另行放置并运行同批 `Re-Filing_v0.4.3.exe`。

### 升级与覆盖安装

- 预研版本覆盖安装前同样关闭 Excel、鼎信诺与 WPS 表格。
- 使用同批预研安装器重新点「一键安装」；已做机器级部署的机器，必须让 Program Files 中的 xlam / 看门狗与用户级副本一起更新。
- 只更新用户级会让鼎信诺继续运行旧副本。部署脚本与健康检查会用 SHA-256 核对两级版本。
- 不从 1.x Release 清单一键更新到本分支，不将不同轮次的 AL / RF 混用。

### 一键卸载

安装器点「一键卸载」，或运行：

```powershell
powershell -ExecutionPolicy Bypass -File scripts\setup.ps1 -Uninstall
```

卸载会先预检，再清理并按事实核验：Excel 正在运行或 xlam 被占用时不会继续；检测到机器级足迹时请求一次 UAC；最后检查用户级副本、受信任位置、OPEN / Add-in Manager、旧 COM 引导器、计划任务与 Program Files 部署目录。任何 AttachLink 残留都应显示「未完全成功」，不能显示为已清干净。

**两种入口的 RF 清理范围不同**：安装器「一键卸载」会尝试移除随装 Re-Filing；`scripts\setup.ps1 -Uninstall` 只处理 AttachLink 两级环境，不移除 RF 用户目录，需要时请另行关闭并删除该目录。

| 退出码 | 含义 |
|:---|:---|
| 0 | 卸载完成且核验无残留 |
| 2 | 未执行：Excel 正在运行或加载项文件被占用 |
| 8 | 机器级看门狗有残留，或管理员授权被取消 |
| 9 | 只有加载项列表登记未完全清理 |
| 10 | 用户级有残留，明细见结果与日志 |
| 13 | 安装场景：计划任务登记后回读不符合预期，鼎信诺环境未部署成功 |

已运行的 Excel 会话可能保留旧菜单直到关闭；重启后不再出现。

---

## 与鼎信诺共存及两级部署

### 加载通道相互独立

| 机制 | 归属 | 存在位置 |
|:---|:---|:---|
| 鼎信诺 COM 加载项 | Excel 应用 | 系统 COM 组件 |
| 鼎信诺底稿内嵌宏 | 底稿文件 | 文件内部 VBA 工程 |
| AttachLink.xlam | Excel 应用 | 外置加载项文件，不进入底稿 |

- AttachLink 不注册 COM，底稿保持无宏；鼎信诺归档剥离底稿内部宏与数据库连接，不会把外置 xlam 带进底稿。
- 插入的是普通超链接，不是公式或宏。2.0 合同任务会明确拒绝 formula / field 锚点，不能用旧 RF 文档中「HYPERLINK 也可归集」的概括替代当前限制。
- 保存归一化只精确处理当前附件夹内的既有链接，不依赖与鼎信诺保存宏的先后顺序，也不承担归档复制。

### 为什么需要两级部署

普通双击启动的 Excel，可由用户级 OPEN 登记加载 xlam。鼎信诺等审计软件经 COM 自动化拉起的 Excel 会跳过常见加载项初始化路径；鼎信诺以管理员运行时，高完整性 Excel 还不能依赖 HKCU 的用户级信任与登记。因此需要外部看门狗。

| 层级 | 位置与组成 | 覆盖场景 |
|:---|:---|:---|
| 用户级 | `%APPDATA%\Microsoft\AddIns\AttachLink.xlam`、HKCU OPEN / 受信任位置；RF 另装在 `%LOCALAPPDATA%` | 日常手动打开的 Excel；RF 用户级启动 |
| 机器级 | `C:\Program Files\AttachLink\` 下的 xlam、.NET 看门狗、无窗口启动器与回退脚本；HKLM 受信任位置；最高权限计划任务 | 鼎信诺以管理员身份拉起的 Excel |

机器级计划任务直接运行 `AttachLink.WatchdogLauncher.exe`：登录时启动，并以每 5 分钟重复的时间触发器兜底。看门狗异常退出后由启动器按既定策略重试；连续快速失败会放弃并留下非 0 结果，不能据此声称一直在运行。

看门狗当前关键约束：

- 只处理窗口所属进程为 **`EXCEL.EXE`** 的 Excel；即使 WPS 复用 `XLMAIN` / `EXCEL7` 窗口类名也不附着。
- 只附着 `Application.Visible=True` 的会话；后台隐藏实例不装载，变为可见后再按规则处理。最小化仍算可见。
- 不处理隐藏文档窗口；xlam 缺失时暂停附着。
- 已装载且菜单、版本都可确认时不重复打开；缓存残留的「死菜单」先清理再装载。
- 采用 Office Native OM 附着通道，不依赖 ROT、不注入进程；每次附着后释放对象引用。
- 外部装载后显式调用 `AttachLink_Initialize`，并核对初始化、菜单 Tag 与版本三项；缺一项不算成功。
- 可选父进程白名单通过 `build\install-elevated.ps1 -WatchdogParentFilter "<进程名>"` 配置；默认不过滤。已有 `watchdog.conf` 会在常规覆盖安装中保留，需清除时使用 `-ClearWatchdogParentFilter`。

看门狗日志：`%TEMP%\AttachLinkWatchdog.log`。鼎信诺打开底稿后通常等待约 2～4 秒再检查菜单；未出现时先跑健康检查，不要只看计划任务是否存在。

---

## 健康检查与排障

### 健康检查

健康检查确认用户级与机器级文件、版本哈希、OPEN 启用登记、受信任位置、禁用项、计划任务配置与看门狗日志心跳。它是**只读**检查：不写注册表、不改文件、不启停计划任务、不启动 Excel。

- 图形界面：安装器「更多选项 → 健康检查」。
- 命令行：`AttachLinkSetup.exe /healthcheck`。
- 源码环境：`powershell -NoProfile -ExecutionPolicy Bypass -File scripts\healthcheck.ps1`。

退出码：**0 = 无异常项；10 = 发现异常项；1 = 检查脚本自身出错**。「留意」不改变退出码。

| 状态 | 含义 |
|:---|:---|
| 【通过】 | 该项检查正常 |
| 【留意】 | 可用但有隐患，例如两级版本不一致、任务账户或触发器异常 |
| 【异常】 | 功能失效，例如文件缺失、OPEN 未启用、信任位置错误或看门狗无心跳 |
| 【跳过】 | 未部署机器级时相关项跳过；需要鼎信诺时不能忽略这一组 |
| 【信息】 | 日志、OPEN 序列等诊断快照 |

判读要点：

- 看门狗活性以**日志心跳**为准，不能只看任务是否存在或进程名是否出现。
- 任务直接跟踪无窗口启动器，运行期间显示 Running 属正常；Ready 表示当前未运行。手动「结束」后，重复触发器最多约 5 分钟可能再次启动。
- `0x800710E0` 常对应重复触发时已有实例在运行；其它非 0 结果需结合启动器与看门狗日志排查。
- 计划任务查询失败时会显示「无法确认」，不能把查询失败当成「未部署」或「正常」。

### 常见问题定位

| 现象 | 处理 |
|:---|:---|
| 普通 Excel 没有右键菜单 | 跑健康检查；重点看 `user.file`、`user.open`、`user.trusted`、`user.disabled`。彻底退出 Excel 后重开，避免关窗口但进程未退出 |
| 鼎信诺里没有菜单 | 确认使用「一键安装」而非「仅安装加载项」；检查机器级任务、HKLM 信任、版本与心跳，并查看 `%TEMP%\AttachLinkWatchdog.log` |
| 两级版本不一致 | 用同批预研安装器重新「一键安装」，不要只替换其中一级 |
| 找不到 Re-Filing | 重新一键安装；检查 `%LOCALAPPDATA%\Programs\AttachLink\Re-Filing\` 与开始菜单。注意 RF 安装失败可能只是结果中的非致命提示 |
| 契约校验失败 | 执行 `Re-Filing_v0.4.3.exe --version`，确认版本和 `contract-schema 1`；人工目录模式不能替代修复 |
| job 报 root / path 不符 | 不要手改 job；在实际导出目录由 AL 重新生成，确保 auditlog / ledger 指向该目录规范的 `_history` |
| auditlog 不可读或版本冲突 | 停止自动写入，检查文件占用与记录内容；不要用空文件、ledger 或 result 覆盖历史 |
| 体检显示内容变更 | 先人工核实，不要删除 auditlog；确为有意替换时走 AL 的受控版本更新并确认事件持久化 |
| 恢复失败 | 保留 `_history`、备份目录、job / result 和日志，停止盲目重跑并交维护者核对 |

---

## 当前限制与范围外事项

1. **真实鼎信诺端到端导出仍需人工验收**：包括普通链接是否保留、xlsx 导出保真、`_history` 是否随件、导出底稿能否与登记引用一一对应。现有夹具与真实 AL → RF job 测试不能替代这一步。
2. **历史交接不是自动发现**：仍需 `_history` 实际随件，或用户人工选择并做字节导入；不预测未来导出目录，不自动合并不同历史。
3. **目录项不进入合同任务**：AL 可建立目录直接引用与 ledger 条目，但不写空哈希登记；RF job 会跳过目录项，不能据此承诺整夹已自动归档。
4. **formula / field 拒绝**：本 Pass 无法逐锚点复核这些形态，选择后会报 `LINK_KIND_UNSUPPORTED`，不静默改写。
5. **源变化必须回 AL**：RF 预检发现当前源 hash 与登记不符即停止，返回 AL 经受控更新重新登记；job 内不交互确认、不自动升版。
6. **底稿引用不自动复制目标底稿**：RF 当前把这类链接标为「目标底稿 · 不复制」；AL 的登记不等于目标底稿已随件。
7. **旧日志不批量迁移**：旧 15 字段只做受限兼容读取与有证据的唯一接续；复杂旧改名链修复不在本 Pass。
8. **单 job 不做部分成功**：预检或关键执行失败会停止整个选中 job；跨项目去重、全自动崩溃恢复不在本版范围。
9. **格式与目录范围有限**：OOXML 底稿是当前改写基础；老格式可被人工程序扫描不等于支持合同归档。子目录底稿默认不处理，大目录与附件输出目录会被拦截。
10. **编制前置条件**：底稿必须已保存到本地或局域网路径；网页路径会被拦截。一格一链接，`#` 文件名会被拒绝。
11. **单机单账户部署**：不支持多用户 / 终端服务器共用；固定计划任务会被后安装账户覆盖，任何用户卸载都可能移除该任务。
12. **不要夸大锁与哈希的含义**：共同锁保护双方元数据写入，不是全局文件事务；SHA-256 用于身份与完整性核对，不代表附件来源可信，也不构成数字签名或安全背书。
13. **FAQ 与 RF 背景文档含旧版口径**：涉及插入即复制、`_attachlink_baseline.csv`、WPS 支持、旧 RF 版本和旧归档行为时，以本 README、当前代码及契约 v1 为准。RF 旧 README 中「不备份底稿」已不适用于本轮 P0 修复；当前有真实备份与失败恢复，但仍不等于通用撤销功能。

---

## 本轮验证与产物核对

> 验证负责人：**主会话**。以下是 2026-12-03 收线时记录的验证证据；本节不是对未来修改的持续保证。

- **RF 合同回归**：`scripts\test-refiling-contract.py` **60 项 PASS**，覆盖多 sheet、同名异内容、ID / legacy、锁竞争、job 校验、源变化、失败注入、真实改名、崩溃续跑、空快照与 old 接续等。
- **AL 相关回归**：构建及以下 **14 个脚本均 exit 0**：`test-rfledger`、`test-identity`、`test-auditlog`、`test-version`、`test-source-sync`、`test-progress`、`test-folder`、`test-delete`、`test-crossref-menu`、`test-init-contract`、`test-refiling-launch`、`test-compile-probe`、`test-hash`、`test-migrate`。
- **真实 AL → 编译 RF 执行**：真实 Excel AL 插入并生成含显式 ID 数组的 job，交给 PyInstaller RF 0.4.3 exe 以 `--job` 执行；首次执行与同 job 重跑均 exit 0。登记与完成使用同一 UUID，`ver/created` 保持，Target 为 `附件/a.pdf`，副本 hash 一致，**job 字节不变**。
- **尚未覆盖**：真实鼎信诺完整导出与 `_history` 随件交接仍需人工验收；本页列出的其它范围外事项也不能由上述测试推定为已支持。

本地预研产物 SHA-256：

| 产物 | 路径 | SHA-256 |
|:---|:---|:---|
| AttachLink 1.9.2 | `dist\AttachLink.xlam` | `E3881F35C22DA41AE08C5E78B0ECC496F287996EBB698E1A1DCAB3A23765156B` |
| Re-Filing 0.4.3 源码 | `shake-hand\v3\Re-Filing_v0.4.3.py` | `F0465060FB6113DB5E2F354A762C52F45693B6416BC9C4101E41CB718695EFBE` |
| Re-Filing 0.4.3 可执行文件 | `shake-hand\v3\Re-Filing_v0.4.3.exe` | `EA7FBFDADE9B1625A89CF094FCC2C89A9A5B297D1CE6D617E5276D3595FF3288` |

这些哈希只用于核对本轮具体文件字节，**不是 GitHub Release 校验值、代码签名或生产能力证明**。

---

## 开发者资料

主要资料：

- [WORKLOG.md](WORKLOG.md)：逐批实现、根因、验证与未覆盖项；本轮为 `#56`。
- [开发交接.md](开发交接.md)：技术实现与后续任务。
- [归档中介契约 v1](shake-hand/v3/归档中介契约_v1.md)：AL / RF 共同实现基线。
- [Re-Filing 背景说明](shake-hand/v3/README.md)：可了解工具定位与界面背景；其中旧版本号及旧备份口径以当前代码和契约为准。
- [2.0 开发定稿](docs/AttachLink-2.0开发定稿.md)：分支方向与范围决策。`docs\` 为本地预研资料，是否随仓库分发以实际目录为准。

### 关键目录

```text
2.0 worktree/
├── src/
│   ├── AttachLink.bas                 # AL 主模块；版本、插入登记、auditlog、ledger、job、共同锁
│   ├── AttachLink.ThisWorkbook.vba    # 应用事件与保存前归一化
│   ├── WatchdogNet\                   # .NET 看门狗
│   └── WatchdogLauncher.cs            # 无窗口启动器
├── build/
│   ├── build.ps1                      # 构建 xlam / 看门狗相关产物
│   ├── install.ps1                    # 用户级安装与卸载
│   ├── install-elevated.ps1           # 鼎信诺机器级部署
│   └── make-exe.ps1                   # 构建预研安装器，必须携带 Re-Filing exe
├── scripts/
│   ├── setup.ps1 / healthcheck.ps1    # 安装编排 / 只读健康检查
│   ├── test-refiling-contract.py      # RF 合同 60 项回归
│   └── test-*.ps1                     # AL 与部署相关回归
├── shake-hand/v3/
│   ├── 归档中介契约_v1.md
│   ├── Re-Filing_v0.4.3.py
│   └── Re-Filing_v0.4.3.exe           # 本地预研产物，是否入库由 .gitignore 决定
├── dist/                              # xlam 与看门狗构建产物
└── README.md / WORKLOG.md / 开发交接.md
```

### 构建

```powershell
# AL 与看门狗产物
powershell -ExecutionPolicy Bypass -File build\build.ps1

# 明确指定本轮 RF，避免从历史目录误选其它版本
powershell -ExecutionPolicy Bypass -File build\make-exe.ps1 `
  -ReFilingExe "shake-hand\v3\Re-Filing_v0.4.3.exe"

# RF 合同回归
python scripts\test-refiling-contract.py
```

- `build.ps1` 临时开启「信任访问 VBA 工程对象模型」，结束后恢复；构建后调用 `AttachLink_SelfTest` 做编译自检。
- `.bas` 以 UTF-8 读取并转 ANSI（GBK）导入；含中文的 PowerShell 脚本必须保存为 **UTF-8 with BOM**。
- `make-exe.ps1` 从 `src\AttachLink.bas` 的 `ATTACHLINK_VERSION` 读取 AL 版本，并强制要求包内存在 RF exe。
- **预研阶段不要运行 `make-manifest.ps1`、不要创建正式 Release**；测试包 `-TestKit` 同样只用于预研。

### 配置常量

位于 `src\AttachLink.bas` 顶部，修改后需重新构建并同步两级安装：

| 常量 | 当前值 | 说明 |
|:---|:---|:---|
| `ATTACH_FOLDER_NAME` | `"附件"` | 项目根目录下的中介与归档附件目录名 |
| `SHOW_EXTENSION` | `False` | 默认链接显示文本是否含扩展名 |
| `AUTO_EXTEND_CELLS` | `True` | 多选附件时选区不足是否向下扩展 |
| `HOTKEY_INSERT` | `"^+a"` | 插入附件链接：Ctrl+Shift+A |
| `HOTKEY_INDEX` | `"^+k"` | 附件清单 / 体检：Ctrl+Shift+K |
| `INDEX_SHEET_NAME` | `"附件清单"` | 清单工作表名 |
| `ATTACHLINK_VERSION` | `"1.9.2"` | AL 版本单一事实源 |

---

## 致谢

- [YehOlt](https://github.com/YehOlt)——本仓库联合作者，开发归档程序 [Re-Filing](https://github.com/YehOlt/Re-Filing)，并参与源文件台账与归档操作记录规格设计。
- AttachLink 1.9.2 / Re-Filing 0.4.3 在既有合作基础上补齐显式附件身份、不可变合同任务、共同 Win32 句柄锁、真实底稿备份与可核对的失败恢复；后续仍以双方契约和真实端到端验收为准。
