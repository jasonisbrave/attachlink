# Re-Filing v0.4.3 改动清单（函数级）

- 对比对象：`shake-hand\v3\Re-Filing(1).py`（合作者冻结基线 v0.4.0，SHA-256 `2A4C768B7A9EBC371B827097B2D025D82C1D3CD5FFC9F86DA79B2339780D9779`，7546 行）
- 最终文件：`shake-hand\v3\Re-Filing_v0.4.3.py`（SHA-256 `F0465060FB6113DB5E2F354A762C52F45693B6416BC9C4101E41CB718695EFBE`，9208 行）
- `git diff --no-index --stat`（基线→0.4.3）：**1897 insertions(+), 235 deletions(-)**（净 +1662）
- 行号列指 **0.4.3** 中的定义/主块起点，供合作者按行对照。
- 取证方式：按 `def/class` 边界抽取整函数，对基线与 0.4.3 逐函数文本比对；`rf_rels_target_map` 亦逐行核对（仅行号平移，内容相同）。

## A. 新增顶层符号（28）

| 行号(0.4.3) | 符号 | 类型 | 行为变化（一句话） |
|---:|---|---|---|
| 1520 | `RFSyncLockError` | Exception | 共同锁获取/释放失败时的专用异常；超时、句柄无效、token 不匹配等不再混作普通流程失败。 |
| 1524 | `RFAuditError` | Exception | auditlog/ledger 真相层失败关闭异常；不可读、冲突、歧义身份等拒绝零写假成功。 |
| 1528 | `RFRecoveryFailed` | Exception | 回滚或同事务恢复未完成时抛出，明确 `RECOVERY_FAILED`，避免把部分状态报告为成功。 |
| 1532 | `RFParentChanged` | Exception | 提交锁内发现预检时父版本已变化时抛出，触发 `PARENT_CHANGED` 并零写。 |
| 1536 | `_rf_aid_latest(records, aid)` | def | 取某 `attachment_id` 最新有效记录（供版本/父版本/内容变化判断）。 |
| 1554 | `_rf_rollback_all(backups, created)` | def | 统一回滚：恢复备份底稿并删除本批新建副本；汇总回滚错误供 `RECOVERY_FAILED` 上报。 |
| 1576 | `rf__inject(point)` | def | 失败注入钩子（测试用）；生产路径无注入时无副作用。 |
| 1641 | `rf_sync_lock_acquire(history_dir, timeout=LOCK_WAIT_MAX)` | def | Win32 `CreateFileW(path, _GENERIC_RW_DELETE, share=0, OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL)` 独占句柄获取锁，返回 owner token；等待超时返回 `None` 由上层抛 `RFSyncLockError`。 |
| 1718 | `rf_sync_lock_release(history_dir, token)` | def | 校验 token 后通过 `SetFileInformationByHandle(FILE_DISPOSITION_INFO, DeleteFile=1)` + CloseHandle 释放；旧 token 不能释放新 owner。 |
| 1756 | `rf_sync_lock(folder)` | class/context | `folder` 级短事务锁上下文；`_LOCK_HELD` 计数实现同线程重入，重入层 `token=None`。 |
| 1806 | `rf_audit_path(folder)` | def | 返回规范 `_history\auditlog.jsonl` 路径，集中路径口径。 |
| 1810 | `rf_audit_normalize(rec)` | def | 将 15/17 字段记录规范化为 17 字段；旧行无 ID 时映射 `legacy:<规范化arch>`，仅内存态、不回写历史文件。 |
| 1822 | `rf_audit_check_conflicts(records)` | def | 同 `(attachment_id, ver)` 且 `new` 不同非空时整组判冲突，阻止自动写入。 |
| 1842 | `rf_audit_load(folder)` | def | 严格读取审计：不存在返回 `[]`；不可读/解码失败抛 `RFAuditError`；坏行跳过；旧行歧义多身份失败关闭。 |
| 1903 | `rf_audit_lookup_id(records, arch)` | def | 按规范化 arch 查唯一真实 `attachment_id`；缺失返回空串，多身份抛错。 |
| 1924 | `_audit_full_hash(text)` | def | 仅接受完整 64 位小写 SHA-256；占位/短串清空，避免非内容身份参与判断。 |
| 1930 | `_audit_build(records, rec)` | def | 纯计算构造待写记录：身份收养、登记引用多身份拒绝、同 job 归档完成幂等、版本/created/updated 推导、同版异 hash 拒绝。 |
| 2068 | `rf_audit_append_many(folder, recs)` | def | 持锁预检+单次追加；追加失败 truncate 回写前 size 或删除新文件，防残缺行污染。 |
| 2123 | `rf_audit_append(folder, rec)` | def | 单条追加 wrapper；返回写入 dict 或幂等 `None`。 |
| 2738 | `rf_restore_backups(backups)` | def | 从 `_history` 备份恢复底稿：`.rf_restore_tmp` 写入+SHA-256 校验后 replace，恢复失败向上报告。 |
| 3412 | `rf_job_run(folder, job_path)` | def | RFjob schema 1 执行器：严格预检、显式 ID/ctime 快照裁决、调用 `rf_collect`、写 `RFresult_<job_id>.json`；失败零写假完成。 |
| 3949 | `_rf_extra_roots_save_impl(folder, roots)` | def | extra roots 保存的锁内实现（wrapper 持 `rf_sync_lock`）。 |
| 3989 | `_rf_ledger_forget_impl(...)` | def | ledger forget 的锁内实现，避免读改写竞态。 |
| 4025 | `_rf_ledger_repoint_impl(...)` | def | ledger repoint 的锁内实现。 |
| 4095 | `_rf_ledger_force_repoint_impl(...)` | def | ledger force-repoint 的锁内实现。 |
| 4661 | `rf_ledger_rebuild_from_audit(folder)` | def | 从 auditlog + 实际 `附件` 目录重建 ledger 投影；用于 `completed_projection_stale`；不改审计、不重复完成事件。 |
| 4757 | `_rf_ledger_register_impl(folder, collect_result, idx=None)` | def | ledger register 锁内实现：把归档完成结果投影为 ledger items/docs/refs，处理 active/missing 与 ID 接续。 |
| 9132 | `rf_job_arg(argv=None)` | def | 解析 `--job <path>` / `--job=<path>`，供 CLI 无界面合同执行。 |

## B. 关键常量/模型变更

| 行号(0.4.3) | 项目 | 基线 → 0.4.3 | 影响 |
|---:|---|---|---|
| 53-54 | `VERSION` / `CONTRACT_SCHEMA` | `"0.4.0"` → `"0.4.3"`；新增 `CONTRACT_SCHEMA = 1` | AL 可探测版本与合同 schema；RFjob 必须 `schema==1`。 |
| 1458 | `OPLOG_FILE` | `"auditlog.jsonl"`（两版相同） | 文件名不变；读写语义全面收紧（见 C/D）。 |
| 1509-1511 | `LOCK_FILE`/`LOCK_WAIT_MAX`/`LOCK_STALE_AFTER` | 新增 | 共同锁文件 `RFsync.lock`、等待上限 10s、陈旧判定 60s。 |
| 1514-1517 | `AUDIT_FIELDS`/`AUDIT_FIELDS_LEGACY` | 15 字段 → 17 字段 | 追加 `attachment_id,job_id`；旧行只读兼容（`AUDIT_FIELDS[:15]`）。 |
| 3755-3757 | `LEDGER_FILE`/`OLD_LEDGER_FILE`/`LEDGER_SCHEMA` | 两版常量值相同 | ledger 文件名/旧名/schema 2 口径本就存在；本版改变的是**语义**：ledger 降级为可从 auditlog 重建的投影。 |
| 1582-1639 | Win32 锁底座 | 无 → `CreateFileW/_win_read_all/_win_write_token/_win_delete_close` | 句柄持有即锁；delete-on-close 避免释放竞态；`_LOCK_HANDLES` 维护 token→(handle,path)。 |

## C. 修改的既有函数/流程（逐函数实测）

> 判定方式：按 `def/class` 边界抽取整函数与基线逐字比对；行数为该函数（含内部注释）的总行数。未在表中者要么逐字相同（见 D），要么属于新增符号（见 A）。

| 行号(0.4.3) | 函数/方法 | 基线行数→0.4.3行数 | 状态 | 变化要点 |
|---:|---|---:|---|---|
| 792 | `rf_resolve_target(raw, doc_dir, exists=None)` | 51→59 | CHANGED | 唯一新增分支：`elif "%" in s:` 展开 `%USERPROFILE%` 等可移植占位符；展开成功且为绝对路径则 `local=exp`，否则回退 `join(doc_dir,s)`。不是 Target 键/rel 映射变化。 |
| 1362 | `rf_make_target(raw, dst, doc_dir)` | 7→6 | CHANGED | 基线对 `file:` raw 返回绝对 `file:///...` URI；0.4.3 一律 `os.path.relpath(dst, doc_dir).replace("\\", "/")`，**本地 file URI 也相对化**（P0）。 |
| 1368 | `rf_new_paths(rows, attach_dir, used=None, known=None)` | 62→96 | CHANGED | 新增 `known`(arch→aid)、`_ident(h,aid)`；同名异内容 `_k` 让位；磁盘已有同 hash 仅同 aid 才复用，否则 `owner="disk:foreign:..."` 另起新名。 |
| 1496 | `rf_log_arch_key(arch)` | 8→12 | CHANGED | 连接键口径对齐 AL：多箭头取末段、去尾注、`/`→`\`、`lower()`，保留子目录层级（不取 basename）。 |
| 2172 | `rf_op_log(folder, action, lines, when=None, attachment_id=None, job_id="")` | 41→29 | CHANGED | **签名扩展**（多 `attachment_id, job_id`）；不再自行算 ver/直写文件，改为解析“标签：值”后调 `rf_audit_append`，获得 17 字段/冲突拒绝/幂等/截断回滚。 |
| 2706 | `rf_backup_files(doc_paths, history_dir, manifest, root=None)` | 20→32 | CHANGED | **基线只写审计日志、不复制文件**；0.4.3 真实复制到底稿备份 `backup-%Y%m%d-%H%M%S\`，逐份 SHA-256 复核，不一致抛 `底稿备份校验失败（备份字节与原件不一致）：...`（P0）。 |
| 2738 | `rf_restore_backups(backups)` | 0→15 | NEW | `.rf_restore_tmp` 写入+SHA-256 校验后 `rf_replace_with_retry`，汇总恢复失败。 |
| 2753 | `rf_copy_files(plan, created=None)` | 16→39 | CHANGED | `.rf_copy_tmp` 临时写+hash 校验后落盘；同内容跳过、异内容抛“归档目标已存在且内容不同，拒绝覆盖”；记录本批新建供回滚。 |
| 2792 | `rf_rewrite_rels(txt, changes, part=None)` | 11→15 | CHANGED | `changes` 键改为 `(rels_part,rid)`；`part` 指定时 `if part is not None and rels_part != part: continue`，只改本 part rels（修跨 sheet 串写根因）。 |
| 2861 | `rf_rewrite_docs(doc_rows, plan_by_file, attach_dir, update_display=True)` | 68→68 | CHANGED | 行数同但内容变：构造 `(r["rels_part"], r["rid"]) -> newt`，调用 `rf_rewrite_rels(..., part=name)`；配合真实备份/复核链路。 |
| 2929 | `rf_verify(doc_rows, plan_by_file, attach_dir)` | 21→103 | CHANGED | **基线仅 `exists + z.testzip()`**；0.4.3 重开 zip 读 `rf_rels_target_map` 实际 Target，`normcase/normpath` 比对 dst，并 `rf_sha256` 比对副本内容；另有 plain/watch 支路（P0 校验假通过修复）。 |
| 3221 | `rf_collect(folder, scan_result, picked_rows, job_id="", reg_lookup=None, parents=None, arch_aid=None, after_commit=None)` | 56→190 | CHANGED | 合同化主流程：formula/field 拒绝 `LINK_KIND_UNSUPPORTED`；备份→复制→改写→复核→批量完成事件→投影；父版本复核 `RFParentChanged`；失败 `_rf_rollback_all`，不完全抛 `RECOVERY_FAILED`；`after_commit` 异常仅记 `projection_error` 不回滚审计。 |
| 3412 | `rf_job_run(folder, job_path)` | 0→342 | NEW | RFjob schema 1 执行器：严格预检、显式 ID/ctime 快照、写 `RFresult_<job_id>.json`（tmp+replace）；完成仅当 status==completed。 |
| 3786 | `rf_ledger_load(folder, strict=False)` | 21→32 | CHANGED | strict 且文件存在但损坏/结构坏 → `RFAuditError`，防止当空投影覆盖；非 strict 保留旧容错+`rf_ledger_migrate`。 |
| 3818 | `rf_ledger_save(folder, ledger)` | 20→21 | CHANGED | 仅把写 tmp + `rf_replace_with_retry` 包进 `with rf_sync_lock(folder):`。 |
| 4633 | `rf_ledger_register(folder, collect_result, idx=None)` | 61→5 | CHANGED | 降为锁内 wrapper → `_rf_ledger_register_impl`。 |
| 4638/4644/4650/4656 | `rf_ledger_forget / repoint / force_repoint / rf_extra_roots_save` | 各→5 | CHANGED | 均降为 `with rf_sync_lock(folder): return _rf_*_impl(...)`。 |
| 4661 | `rf_ledger_rebuild_from_audit(folder)` | 0→96 | NEW | 锁内严格重读 auditlog + 扫附件目录，按 aid 重建投影，`active/missing`，不改审计/不重复完成事件。 |
| 4818 | `rf_rename_archived(folder, rename_rows)` | 105→247 | CHANGED | 按 `attachment_id` 接续；备份/改写/物理改名/复读/ledger/审计同事务边界；审计失败截断并恢复锁内台账，锁外不按旧字节覆盖并发新台账（`RECOVERY_FAILED`）。 |
| 4502 | `rf_ledger_sync(...)` | 71→75 | CHANGED | 与 audit 重建、active/missing、stale 投影恢复协同（小幅扩展）。 |
| 9132 | `rf_job_arg(argv=None)` | 0→12 | NEW | 解析 `--job <path>` / `--job=<path>`。 |
| 9144 | `main()` | 30→65 | CHANGED | 新增 `--version`（输出版本+`contract-schema 1`）和 `--job` 无界面路径；job 模式 `sys.exit(0 if completed else 1)`。 |
| 5093-9208 | `RefilingApp` 多处方法 | — | CHANGED | UI 与合同/ledger/审计/异常提示对接；不改变核心合同边界。 |

## D. 明确认定未改（避免误报）

| 函数 | 基线行号 | 0.4.3行号 | 说明 |
|---|---:|---:|---|
| `rf_scan_one` | 1256 | 1279 | 逐字相同（83 行）。 |
| `rf_rels_target_map` | 660 | 675 | 逐字相同（16 行，仅行号平移）。 |
| `rf_rels_part_for` | 654 | 669 | 逐字相同（6 行）。 |
| `rf_rewrite_display` | 2083 | 2807 | 逐字相同（54 行）。 |
| `rf_ledger_migrate` | 2485 | 3768 | 逐字相同（18 行）。 |
| `rf_op_log_state` | 1448 | 2130 | 逐字相同（42 行）。 |
| `rf_mask_hash` | 1531 | 2201 | 逐字相同（4 行）。 |

## E. RFjob / RFresult 错误码与失败关闭

| 位置 | 错误码/状态 | 触发条件 | 关闭语义 |
|---|---|---|---|
| `rf_job_run` 预检 | `JOB_UNREADABLE` | job JSON 不可读或非 dict | 不执行归档。 |
| `rf_job_run` 预检 | `SCHEMA` | `schema != 1` 或缺 `job_id` | 拒绝未知合同。 |
| `rf_job_run` 预检 | `ROOT_MISMATCH` | `job.root` 与启动目录不一致 | 防止错目录执行。 |
| `rf_job_run` 预检 | `PATH_OUTSIDE_ROOT` / `PATH_MISMATCH` | auditlog/ledger 越界或不在规范 `_history` 路径 | 防止路径穿越/伪造中介文件。 |
| `rf_job_run` 预检 | `DOC_MAP_UNSUPPORTED` | `doc_map` 非空 | 本 pass 不支持，零写。 |
| `rf_job_run` 预检 | `HISTORY_HANDOFF_REQUIRED` | 无 auditlog | 不新建空日志；要求实际随件交接。 |
| `rf_job_run` 预检 | `AUDIT` | 审计不可读、冲突、同 cell/src 多身份、歧义 arch | 失败关闭。 |
| `rf_job_run` 预检 | `SNAPSHOT_AMBIGUOUS` | job 创建同秒登记无法裁决 | 不猜测快照归属。 |
| `rf_job_run` 扫描 | `LINK_KIND_UNSUPPORTED` | formula/field 锚点 | 拒绝逐锚点盲改。 |
| `rf_job_run` 匹配 | `REGISTRATION_REQUIRED` | 选中项在审计中无登记身份 | 回 AL 登记；job 模式不现场生成新身份。 |
| `rf_job_run` 匹配 | `SOURCE_CHANGED` | 源 hash 与登记不符 | 回 AL 重新登记，不自动升版。 |
| `rf_job_run` / `rf_collect` | `PARENT_CHANGED` | 登记版本晚于审计现状或提交锁内父版本变化 | 零写。 |
| `rf_collect` | `RECOVERY_FAILED` | 回滚未完全成功或改名后事务恢复失败 | 明确人工介入，绝不假成功。 |
| `rf_job_run` 结果 | `completed_projection_stale` / `LEDGER` | 完成事件已在但投影陈旧/失败 | 需从 auditlog 重建投影，不重复完成。 |
| `rf_job_run` 结果 | `INCOMPLETE_JOB` | 预期 ID 未全部被完成事件覆盖 | 不把中断残留当完成。 |

## F. 核对命令（给合作者）

```powershell
# 行数/哈希
Get-FileHash .\shake-hand\v3\Re-Filing_v0.4.3.py -Algorithm SHA256
(Get-Content .\shake-hand\v3\Re-Filing_v0.4.3.py).Count

# 与冻结基线对比
git diff --no-index --stat -- .\shake-hand\v3\Re-Filing(1).py .\shake-hand\v3\Re-Filing_v0.4.3.py

# 合同关键字应不存在于基线
Select-String -Path .\shake-hand\v3\Re-Filing(1).py -Pattern 'attachment_id|job_id|RFjob|RFresult|CreateFileW|rf_sync_lock'

# 快速确认“未改函数”
# rf_scan_one / rf_rels_target_map / rf_rewrite_display / rf_ledger_migrate / rf_op_log_state / rf_mask_hash 应 SAME
```
