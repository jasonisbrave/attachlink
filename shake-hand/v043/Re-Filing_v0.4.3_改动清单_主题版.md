# Re-Filing v0.4.3 改动清单（主题版）

- 对比对象：`shake-hand\v3\Re-Filing(1).py`（合作者冻结基线 v0.4.0，SHA-256 `2A4C768B7A9EBC371B827097B2D025D82C1D3CD5FFC9F86DA79B2339780D9779`，7546 行）
- 最终文件：`shake-hand\v3\Re-Filing_v0.4.3.py`（SHA-256 `F0465060FB6113DB5E2F354A762C52F45693B6416BC9C4101E41CB718695EFBE`，9208 行）
- 规模：`git diff --no-index --stat` = **1897 insertions(+), 235 deletions(-)**（净 +1662）
- 说明：本清单描述**最终交付源码**相对冻结基线的能力差异；`Re-Filing.py` / `Re-Filing(2).py` 为中间态，不作为本轮对照结论。事实已按函数边界逐项比对（见同目录函数级清单）。

## 结论摘要

`Re-Filing_v0.4.3.py` 不是简单版本号升级，而是围绕“auditlog 唯一真相 + 显式附件身份 + 完成事件最后提交 + 失败可恢复 + 双方共同锁”重建归档中介闭环。基线中不存在 `attachment_id`、`job_id`、`RFjob`、`RFresult`、`CreateFileW`、`rf_sync_lock` 等任何字样；0.4.3 新增 28 个顶层符号，并重写/扩展 `rf_collect`、`rf_verify`、`rf_rewrite_rels`、`rf_backup_files`、`rf_ledger_*`、`rf_rename_archived`、`main()` 等主链路。

## 1. 版本和 CLI

- `VERSION = "0.4.3"`（53）、`CONTRACT_SCHEMA = 1  # 归档中介契约 v1 / RFjob schema 1`（54）。
- 新增 `rf_job_arg(argv=None)`（9132），支持 `--job <path>` / `--job=<path>`。
- `main()`（9144）新增 `--version`：输出 `Re-Filing 0.4.3` 与 `contract-schema 1`。
- `main()` 新增 `--job` 无界面执行：缺省目录时从 `job["root"]` 取；结果写 stdout JSON；`sys.exit(0 if res.get("status") == "completed" else 1)`。

## 2. auditlog：15 → 17 字段，唯一真相

- `AUDIT_FIELDS`（1514-1516）17 项：`at,tool,by,action,ver,created,updated,cell,display,arch,arch_text,src,old,new,note,attachment_id,job_id`；`AUDIT_FIELDS_LEGACY = AUDIT_FIELDS[:15]`（1517）。
- `rf_audit_normalize(rec)`（1810）补齐旧字段为 17 字段，仅内存态、不回写历史。无 ID 旧行映射 `legacy:<规范化arch>`；仅在同 arch 唯一真实身份且 `new/old` hash 可接续时收养，歧义或不接续失败关闭（`RFAuditError`）。
- `rf_audit_load(folder)`（1842）：文件不存在返回 `[]`；不可读/非 UTF-8 抛 `RFAuditError`；坏行/非 dict 跳过。
- `rf_audit_check_conflicts(records)`（1822）：同 `(attachment_id, ver)` 且 `new` 不同非空整组冲突。
- `rf_audit_lookup_id(records, arch)`（1903）：按规范化 arch 查唯一真实 ID；多身份抛错。
- `_audit_full_hash(text)`（1924）：只接受完整 64 位小写 SHA-256。

## 3. 审计写入：预检构造 + 批量追加失败截断

- `_audit_build(records, rec)`（1930）：身份优先 `rec.attachment_id` → arch 查找 → `uuid4().hex`；`action=="归档完成"` 且同 `job_id` 已存在返回 `None`（幂等）；“登记引用”遇同 src 已在其它真实身份下有非登记历史抛“拒绝同 src 多身份登记”；`ver = prior_ver + 1 if (prior_ver and content_change) else max(prior_ver, 1)`；同 ver 异 hash 拒绝。
- `rf_audit_append_many(folder, recs)`（2068）：`with rf_sync_lock(folder)` 内严格 load → 全批 `_audit_build` 预检（批内可见）→ 一次 append；写前补 CRLF 防粘行；异常 truncate 回写前 size / 删除新文件。
- `rf_audit_append(folder, rec)`（2123）：单条 wrapper。
- `rf_op_log(folder, action, lines, when=None, attachment_id=None, job_id="")`（2172）：**签名扩展**，不再自行算 ver/直写；解析“标签：值”后调 `rf_audit_append`。

## 4. 共同 Win32 句柄锁

- 异常：`RFSyncLockError`(1520)、`RFAuditError`(1524)、`RFRecoveryFailed`(1528)、`RFParentChanged`(1532)。
- 常量：`LOCK_FILE="RFsync.lock"`(1509)、`LOCK_WAIT_MAX=10.0`(1510)、`LOCK_STALE_AFTER=60.0`(1511)。
- `rf_sync_lock_acquire`(1641)：Windows `CreateFileW(path, GENERIC_READ|WRITE|DELETE, share=0, OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL)`；内容即 owner token；`content and contended` 时不接管他人刚释放 token；超时返回 `None`。非 Windows 走 `O_CREAT|O_EXCL` + 陈旧接管。
- `rf_sync_lock_release`(1718)：校验 token 后 `_win_delete_close` = `SetFileInformationByHandle(FILE_DISPOSITION_INFO, DeleteFile=1)` + `CloseHandle`，**不**先 Close 后 Delete。
- `rf_sync_lock(folder)`(1756)：同线程可重入（`_LOCK_HELD` depth）；崩溃由 OS 释放句柄。
- 约定：`auditlog/ledger` 元数据写者持短事务锁；大文件复制不在锁内。

## 5. 五项 P0 修复

- **跨 sheet `rId` 串写（写入侧修复）**：`rf_rewrite_rels(txt, changes, part=None)`（2792）键为 `(rels_part,rid)`，`part` 不匹配则跳过；`rf_rewrite_docs`（2861）按 part 调 `rf_rewrite_rels(..., part=name)`。`rf_scan_one`（1279）实测与基线逐字相同，**未改**。
- **同名异内容复用**：`rf_new_paths(rows, attach_dir, used=None, known=None)`（1368）以 `aid or hash` 区分身份；同名异内容 `_k` 让位；磁盘同 hash 仅同 aid 才复用，否则 `disk:foreign`。
- **绝对 file URI**：`rf_make_target(raw, dst, doc_dir)`（1362）一律 `relpath(...).replace("\\","/")`，包括原 file URI。
- **校验假通过**：`rf_verify(doc_rows, plan_by_file, attach_dir)`（2929，103 行）重开 zip 读取实际 Target 并 `rf_sha256` 比对副本；基线仅 `exists+testzip`（21 行）。
- **无底稿备份**：`rf_backup_files`（2706）真实备份到 `_history\backup-%Y%m%d-%H%M%S\` 并逐份 SHA-256 复核；基线同名函数只写审计日志、不复制文件。`rf_restore_backups`（2738）提供校验恢复。

## 6. `rf_collect` 契约化与父版本复核

- 签名（3221）：`rf_collect(folder, scan_result, picked_rows, job_id="", reg_lookup=None, parents=None, arch_aid=None, after_commit=None)`。
- 顺序：备份 → 复制并校验 → 改写 → 真实复核 → 完成事件批量提交 → 投影 → result；失败 `_rf_rollback_all`，不完全则 `RECOVERY_FAILED`。
- formula/field 拒绝：`LINK_KIND_UNSUPPORTED：%s 为 %s 锚点，本 Pass 无法逐锚点复核，拒绝处理。`
- 提交锁内父版本变化 → `RFParentChanged("PARENT_CHANGED：...")`，零写。
- `after_commit` 异常只写 `result["projection_error"]`，不回滚已提交审计。

## 7. RFjob → RFresult 合同任务

- `rf_job_run(folder, job_path)`（3412）写 `_history\RFresult_<job_id>.json`（tmp + `os.replace`）。
- 预检/执行错误码：`JOB_UNREADABLE` → `SCHEMA` → `ROOT_MISMATCH` → `PATH_OUTSIDE_ROOT` → `PATH_MISMATCH` → `DOC_MAP_UNSUPPORTED` → `HISTORY_HANDOFF_REQUIRED`（无 auditlog，不新建空日志）→ `AUDIT` → `SNAPSHOT_AMBIGUOUS` → `SCAN` → `LINK_KIND_UNSUPPORTED` → `REGISTRATION_REQUIRED` → `SOURCE_CHANGED` → `PARENT_CHANGED` → `COLLECT` → `VERIFY` → `INCOMPLETE_JOB` / `completed_projection_stale(LEDGER)`。
- 预期身份：显式 `attachment_ids` 优先；空快照按 job `ctime`（Windows）裁决，`ts==csec` 报 `SNAPSHOT_AMBIGUOUS`。
- 源变化返回 `SOURCE_CHANGED`（回 AL 重新登记，不自动升版）；已完成但投影陈旧走 `rf_ledger_rebuild_from_audit`。

## 8. ledger 投影与恢复

- `LEDGER_FILE="RFsource_ledger.json"` / `OLD_LEDGER_FILE="Re-Filing_源文件记录.json"` / `LEDGER_SCHEMA=2`（3755-3757）：**常量值与基线相同**，语义变为“可从 auditlog 重建的投影”。
- `rf_ledger_load(folder, strict=False)`（3786）：strict 下损坏/结构坏抛 `RFAuditError`，禁止当空覆盖。
- `rf_ledger_save`（3818）：持锁写 tmp + `rf_replace_with_retry`。
- `rf_ledger_rebuild_from_audit`（4661）：锁内严格重读 auditlog + 扫实际 `附件`（跳过 `_history`），按 aid 重建 active/missing；不改审计、不重复完成事件。
- `rf_ledger_register/forget/repoint/force_repoint/rf_extra_roots_save` 均为锁内 wrapper（4633/4638/4644/4650/4656 → impl 4757/3989/4025/4095/3949）。

## 9. 改名流程安全化

- `rf_rename_archived`（4818，105→247 行）：按 `attachment_id` 接续；备份→改写底稿→物理 `os.replace`（目标存在拒绝覆盖）→复读 rels→同锁内读最新 ledger/合并/save→批量 `rf_audit_append`（action=“改名归档附件”，old=new=digest，ver/created 不变）。
- 审计失败 truncate 并 `_ledger_restore_in_lock()`；若台账已写但未能同事务恢复，报 `RECOVERY_FAILED：...锁外不按旧字节回滚`，不覆盖并发新台账。

## 10. 仍在合同边界外

- 历史交接仍需实际随件复制或人工逐字节导入；本版不提供自动合并器。
- 目录项跳过；`formula/field` 锚点拒绝；源变化需回 AL 重新登记；旧 15 字段日志不批量迁移；不虚构鼎信诺未来导出路径。
- 崩溃后等待者可能需重新发起操作（可用性后续项）；不宣称全自动崩溃恢复或通用撤销。

## 11. 明确认定未改的函数（避免误报）

`rf_scan_one`、`rf_rels_target_map`、`rf_rels_part_for`、`rf_rewrite_display`、`rf_ledger_migrate`、`rf_op_log_state`、`rf_mask_hash` 实测与基线逐字相同（SAME）。
