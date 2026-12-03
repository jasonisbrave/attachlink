# -*- coding: utf-8 -*-
"""Re-Filing 合同 / P0 回归测试（纯 Python stdlib，不依赖 openpyxl）。

用法：
    C:\\Python314\\python.exe scripts\\test-refiling-contract.py ^
        --module "shake-hand\\v3\\Re-Filing(1).py"

设计要点：
- 用 zipfile + XML 字符串手工生成最小有效 xlsx；多 sheet 时每个 sheet
  的 rels 部件各自使用独立的 rId1（与 Excel 真实产出一致）。
- 所有数据在系统临时目录下自建，测试结束整体清理，不触碰真实文件。
- 每个用例是独立函数，登记进 CASES 列表；后续扩展（锁文件、快照、
  改名、失败注入）只需新增函数并 append 到 CASES。
- 断言写的是「应有行为」而非现状：基线上相关用例预期 FAIL，
  命令退出码非 0 即未过。
"""
import argparse
import hashlib
import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import zipfile
from xml.sax.saxutils import escape as xml_escape

RF = None  # 被测模块，main() 里加载

CASES = []  # [(名称, 函数)]；扩展时往这里追加即可


def case(name):
    def deco(fn):
        CASES.append((name, fn))
        return fn
    return deco


# ---------------------------------------------------------------- 工具

def sha256_bytes(data):
    return hashlib.sha256(data).hexdigest()


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


def write_file(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    mode = "wb" if isinstance(data, (bytes, bytearray)) else "w"
    kw = {} if isinstance(data, (bytes, bytearray)) else {"encoding": "utf-8"}
    with open(path, mode, **kw) as f:
        f.write(data)
    return path


# ------------------------------------------------- 最小有效 xlsx 生成
# sheets: [(sheet_name, [(cell_ref, rid, target, display), ...]), ...]
# 每个 sheet 一个部件 xl/worksheets/sheetN.xml，其 rels 部件
# xl/worksheets/_rels/sheetN.xml.rels 内 hyperlink 关系各自从 rId1 起编。

_CT = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
       '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
       '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
       '<Default Extension="xml" ContentType="application/xml"/>'
       '<Override PartName="/xl/workbook.xml" ContentType='
       '"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
       '{overrides}</Types>')

_ROOT_RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
              '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
              '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
              'relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')

_WB = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
       '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
       'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
       '<sheets>{sheets}</sheets></workbook>')

_WB_RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '{rels}</Relationships>')

_SHEET = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
          '<sheetData>{rows}</sheetData>{hyperlinks}</worksheet>')

_SHEET_RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
               '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
               '{rels}</Relationships>')

_HYPERLINK_REL_TYPE = ("http://schemas.openxmlformats.org/officeDocument/2006/"
                       "relationships/hyperlink")


def make_xlsx(path, sheets):
    """生成最小有效 xlsx。sheets: [(name, [(cell, rid, target, display)])]"""
    overrides = []
    wb_sheets = []
    wb_rels = []
    parts = {}
    for i, (name, links) in enumerate(sheets, 1):
        part = "xl/worksheets/sheet%d.xml" % i
        overrides.append('<Override PartName="/%s" ContentType='
                         '"application/vnd.openxmlformats-officedocument.'
                         'spreadsheetml.worksheet+xml"/>' % part)
        wb_sheets.append('<sheet name="%s" sheetId="%d" r:id="rId%d"/>'
                         % (xml_escape(name), i, i))
        wb_rels.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/'
                       'officeDocument/2006/relationships/worksheet" '
                       'Target="worksheets/sheet%d.xml"/>' % (i, i))
        rows = "".join(
            '<row r="%d"><c r="%s" t="inlineStr"><is><t>%s</t></is></c></row>'
            % (n + 1, cell, xml_escape(display))
            for n, (cell, _rid, _tgt, display) in enumerate(links))
        hyperlinks = ""
        rels = []
        if links:
            hyperlinks = "<hyperlinks>" + "".join(
                '<hyperlink ref="%s" r:id="%s" display="%s"/>'
                % (cell, rid, xml_escape(display))
                for cell, rid, _tgt, display in links) + "</hyperlinks>"
            rels = ['<Relationship Id="%s" Type="%s" Target="%s" TargetMode="External"/>'
                    % (rid, _HYPERLINK_REL_TYPE, xml_escape(tgt))
                    for _cell, rid, tgt, _disp in links]
        parts[part] = _SHEET.format(rows=rows, hyperlinks=hyperlinks)
        if rels:
            parts["xl/worksheets/_rels/sheet%d.xml.rels" % i] = \
                _SHEET_RELS.format(rels="".join(rels))
    parts["[Content_Types].xml"] = _CT.format(overrides="".join(overrides))
    parts["_rels/.rels"] = _ROOT_RELS
    parts["xl/workbook.xml"] = _WB.format(sheets="".join(wb_sheets))
    parts["xl/_rels/workbook.xml.rels"] = _WB_RELS.format(rels="".join(wb_rels))
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, text in parts.items():
            z.writestr(name, text)
    return path


def read_rels_targets(xlsx_path, rels_part):
    """读出指定 rels 部件里全部 hyperlink 关系的 {rid: Target}。"""
    out = {}
    with zipfile.ZipFile(xlsx_path) as z:
        if rels_part not in z.namelist():
            return out
        txt = z.read(rels_part).decode("utf-8")
    for m in re.finditer(r"<Relationship\b([^>]*?)/?>", txt):
        attrs = m.group(1)
        rid = re.search(r'Id=["\']([^"\']+)', attrs)
        tgt = re.search(r'Target=["\']([^"\']+)', attrs)
        typ = re.search(r'Type=["\']([^"\']+)', attrs)
        if rid and tgt and typ and typ.group(1).rstrip("/").endswith("/hyperlink"):
            out[rid.group(1)] = tgt.group(1)
    return out


def rewrite_rels_target(xlsx_path, rels_part, rid, new_target):
    """人为篡改：把某条 hyperlink 关系的 Target 改成 new_target。"""
    with zipfile.ZipFile(xlsx_path, "r") as z:
        data = {n: z.read(n) for n in z.namelist()}
    txt = data[rels_part].decode("utf-8")
    pat = re.compile(
        r'(<Relationship\b[^>]*\bId=["\']%s["\'][^>]*\bTarget=["\'])[^"\']*(["\'])'
        % re.escape(rid))
    txt, n = pat.subn(lambda m: m.group(1) + xml_escape(new_target) + m.group(2), txt)
    assert n == 1, "篡改失败：未找到 %s 的 %s" % (rels_part, rid)
    data[rels_part] = txt.encode("utf-8")
    tmp = xlsx_path + ".tamper_tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n_, b in data.items():
            z.writestr(n_, b)
    os.replace(tmp, xlsx_path)


def is_relative_target(target):
    t = target.strip()
    if t.lower().startswith(("file:", "http:", "https:", "\\\\", "//")):
        return False
    if re.match(r"^[A-Za-z]:[\\/]", t):
        return False
    return True


def resolve_target(target, doc_dir):
    resolved = RF.rf_resolve_target(target, doc_dir)
    return resolved[0] if resolved else ""


# ------------------------------------------------- 驱动 Re-Filing 归集

def collect_all(project):
    """扫描并勾选全部可归集行，执行 rf_collect。返回 (scan, result, picked)。"""
    scan = RF.rf_scan_folder(str(project))
    picked = {}
    for f in scan:
        for idx, row in enumerate(f["rows"]):
            if row.get("check"):
                picked[(f["file"], idx)] = {
                    "picked": False, "final": "—", "keep": "—", "custom": ""}
    result = RF.rf_collect(str(project), scan, picked)
    return scan, result, picked


def verify_again(scan, project):
    """用与 rf_collect 相同的结构重跑一次 rf_verify（篡改后复验用）。"""
    attach = os.path.join(str(project), RF.ARCHIVE_DIR)
    doc_rows = {}
    plan_by_file = {}
    for f in scan:
        fname = f["file"]
        rows = [dict(r) for r in f["rows"]]
        doc_rows[fname] = {"path": f["path"], "rows": rows}
        plan_by_file[fname] = RF.rf_new_paths(rows, attach)
    return RF.rf_verify(doc_rows, plan_by_file, attach)


class WorkDir:
    """系统临时目录下的独立工作区，退出时整体清理。"""

    def __init__(self, tag):
        self.root = tempfile.mkdtemp(prefix="rf-contract-%s-" % tag)
        self.project = os.path.join(self.root, "project")
        self.sources = os.path.join(self.root, "sources")
        os.makedirs(self.project)
        os.makedirs(self.sources)

    def cleanup(self):
        shutil.rmtree(self.root, ignore_errors=True)


# ---------------------------------------------------------------- 用例

@case("P0-1a 多sheet归集(file URI)：各sheet指向自己副本且Target为相对地址")
def test_multi_sheet_file_uri():
    wd = WorkDir("multi-uri")
    try:
        srcs = {}
        for name, content in (("a.pdf", b"A-uri"), ("b.pdf", b"B-uri"), ("c.pdf", b"C-uri")):
            srcs[name] = write_file(os.path.join(wd.sources, name), content)
        sheets = []
        for i, (sname, fname) in enumerate(
                (("SheetA", "a.pdf"), ("SheetB", "b.pdf"), ("SheetC", "c.pdf")), 1):
            uri = "file:///" + srcs[fname].replace("\\", "/")
            sheets.append((sname, [("A1", "rId1", uri, fname)]))
        doc = make_xlsx(os.path.join(wd.project, "multi.xlsx"), sheets)
        scan, result, _picked = collect_all(wd.project)
        assert not result["problems"], "归集自校验已报错: %s" % (result["problems"],)
        attach = os.path.join(wd.project, "附件")
        for i, fname in enumerate(("a.pdf", "b.pdf", "c.pdf"), 1):
            rels_part = "xl/worksheets/_rels/sheet%d.xml.rels" % i
            targets = read_rels_targets(doc, rels_part)
            assert "rId1" in targets, "%s 缺少 rId1 关系" % rels_part
            tgt = targets["rId1"]
            assert is_relative_target(tgt), \
                "%s rId1 Target 不是相对地址: %s" % (rels_part, tgt)
            local = resolve_target(tgt, wd.project)
            expected = os.path.join(attach, fname)
            assert os.path.normcase(os.path.normpath(local)) == \
                   os.path.normcase(os.path.normpath(expected)), \
                "%s 应指向自己的副本 %s，实际解析为 %s" % (rels_part, expected, local)
            assert os.path.isfile(local), "副本不存在: %s" % local
            assert sha256_file(local) == sha256_file(srcs[fname]), \
                "副本内容与原文件不一致: %s" % fname
    finally:
        wd.cleanup()


@case("P0-1b 多sheet归集(普通绝对路径)：各sheet指向自己副本且Target为相对地址")
def test_multi_sheet_plain_path():
    wd = WorkDir("multi-plain")
    try:
        srcs = {}
        for name, content in (("a.pdf", b"A-plain"), ("b.pdf", b"B-plain"), ("c.pdf", b"C-plain")):
            srcs[name] = write_file(os.path.join(wd.sources, name), content)
        sheets = []
        for sname, fname in (("SheetA", "a.pdf"), ("SheetB", "b.pdf"), ("SheetC", "c.pdf")):
            sheets.append((sname, [("A1", "rId1", srcs[fname], fname)]))
        doc = make_xlsx(os.path.join(wd.project, "multi.xlsx"), sheets)
        scan, result, _picked = collect_all(wd.project)
        assert not result["problems"], "归集自校验已报错: %s" % (result["problems"],)
        attach = os.path.join(wd.project, "附件")
        for i, fname in enumerate(("a.pdf", "b.pdf", "c.pdf"), 1):
            rels_part = "xl/worksheets/_rels/sheet%d.xml.rels" % i
            targets = read_rels_targets(doc, rels_part)
            assert "rId1" in targets, "%s 缺少 rId1 关系" % rels_part
            tgt = targets["rId1"]
            assert is_relative_target(tgt), \
                "%s rId1 Target 不是相对地址: %s" % (rels_part, tgt)
            local = resolve_target(tgt, wd.project)
            expected = os.path.join(attach, fname)
            assert os.path.normcase(os.path.normpath(local)) == \
                   os.path.normcase(os.path.normpath(expected)), \
                "%s 应指向自己的副本 %s，实际解析为 %s" % (rels_part, expected, local)
            assert sha256_file(local) == sha256_file(srcs[fname]), \
                "副本内容与原文件不一致: %s" % fname
    finally:
        wd.cleanup()


@case("P0-2a 同名不同内容同批归集：两个底稿各得各的副本，不得静默复用")
def test_same_name_same_batch():
    wd = WorkDir("same-name-batch")
    try:
        v1 = write_file(os.path.join(wd.sources, "v1", "common.pdf"), b"version-1")
        v2 = write_file(os.path.join(wd.sources, "v2", "common.pdf"), b"version-2")
        doc1 = make_xlsx(os.path.join(wd.project, "doc-v1.xlsx"),
                         [("Sheet1", [("A1", "rId1", v1, "common.pdf")])])
        doc2 = make_xlsx(os.path.join(wd.project, "doc-v2.xlsx"),
                         [("Sheet1", [("A1", "rId1", v2, "common.pdf")])])
        scan, result, _picked = collect_all(wd.project)
        assert not result["problems"], "归集自校验已报错: %s" % (result["problems"],)
        attach = os.path.join(wd.project, "附件")
        hashes = {}
        for doc in (doc1, doc2):
            targets = read_rels_targets(doc, "xl/worksheets/_rels/sheet1.xml.rels")
            tgt = targets.get("rId1", "")
            local = resolve_target(tgt, wd.project)
            assert os.path.isfile(local), "链接未解析到归档副本: %s -> %s" % (tgt, local)
            hashes[doc] = sha256_file(local)
        assert hashes[doc1] == sha256_file(v1), \
            "doc-v1 的副本内容应为 v1，实际 %s" % hashes[doc1]
        assert hashes[doc2] == sha256_file(v2), \
            "doc-v2 的副本内容应为 v2，实际 %s（同名不同内容被静默复用）" % hashes[doc2]
        assert hashes[doc1] != hashes[doc2], "两份不同内容被归并成了同一份"
        # 附件夹里应同时存在两份内容（文件名允许 _1 去重后缀）
        names = sorted(os.listdir(attach))
        pdfs = [n for n in names if n.lower().endswith(".pdf")]
        assert len(pdfs) >= 2, "附件夹内应有两份副本，实际: %s" % pdfs
    finally:
        wd.cleanup()


@case("P0-2b 同名不同内容跨批归集：第二批不得静默复用第一批副本")
def test_same_name_cross_batch():
    wd = WorkDir("same-name-cross")
    try:
        v1 = write_file(os.path.join(wd.sources, "v1", "common.pdf"), b"batch-1")
        doc1 = make_xlsx(os.path.join(wd.project, "doc-v1.xlsx"),
                         [("Sheet1", [("A1", "rId1", v1, "common.pdf")])])
        scan1, result1, _ = collect_all(wd.project)
        assert not result1["problems"], "第一批自校验已报错: %s" % (result1["problems"],)
        # 第二批：新底稿指向同名不同内容的源
        v2 = write_file(os.path.join(wd.sources, "v2", "common.pdf"), b"batch-2")
        doc2 = make_xlsx(os.path.join(wd.project, "doc-v2.xlsx"),
                         [("Sheet1", [("A1", "rId1", v2, "common.pdf")])])
        scan2, result2, _ = collect_all(wd.project)
        assert not result2["problems"], "第二批自校验已报错: %s" % (result2["problems"],)
        hashes = {}
        for doc in (doc1, doc2):
            targets = read_rels_targets(doc, "xl/worksheets/_rels/sheet1.xml.rels")
            local = resolve_target(targets.get("rId1", ""), wd.project)
            assert os.path.isfile(local), "链接未解析到归档副本: %s" % doc
            hashes[doc] = sha256_file(local)
        assert hashes[doc1] == sha256_file(v1), "第一批副本内容被改动"
        assert hashes[doc2] == sha256_file(v2), \
            "跨批同名不同内容被静默复用（doc-v2 指向了第一批的副本）"
    finally:
        wd.cleanup()


@case("P0-3a rf_verify 必须发现人为改错的 Target")
def test_verify_detects_wrong_target():
    wd = WorkDir("verify-target")
    try:
        src = write_file(os.path.join(wd.sources, "a.pdf"), b"verify-target")
        doc = make_xlsx(os.path.join(wd.project, "doc.xlsx"),
                        [("Sheet1", [("A1", "rId1", src, "a.pdf")])])
        scan, result, _picked = collect_all(wd.project)
        assert not result["problems"], "归集自校验已报错: %s" % (result["problems"],)
        # 人为把 Target 改成一个不存在的相对路径
        rewrite_rels_target(doc, "xl/worksheets/_rels/sheet1.xml.rels",
                            "rId1", "附件/does-not-exist.pdf")
        problems = verify_again(scan, wd.project)
        assert problems, \
            "rf_verify 未发现人为改错的 Target（应报问题却返回空）"
    finally:
        wd.cleanup()


@case("P0-3b rf_verify 必须发现归档副本内容 hash 错误")
def test_verify_detects_bad_hash():
    wd = WorkDir("verify-hash")
    try:
        src = write_file(os.path.join(wd.sources, "a.pdf"), b"original-content")
        doc = make_xlsx(os.path.join(wd.project, "doc.xlsx"),
                        [("Sheet1", [("A1", "rId1", src, "a.pdf")])])
        scan, result, _picked = collect_all(wd.project)
        assert not result["problems"], "归集自校验已报错: %s" % (result["problems"],)
        # 人为篡改归档副本内容（hash 变化，但文件仍存在）
        archived = os.path.join(wd.project, "附件", "a.pdf")
        assert os.path.isfile(archived), "归档副本不存在: %s" % archived
        write_file(archived, b"tampered-content")
        problems = verify_again(scan, wd.project)
        assert problems, \
            "rf_verify 未发现归档副本内容 hash 错误（应报问题却返回空）"
    finally:
        wd.cleanup()


@case("P0-4 rf_collect 改写前必须留下真实 xlsx 备份（内容与改写前一致）")
def test_collect_backup_before_rewrite():
    wd = WorkDir("backup")
    try:
        src = write_file(os.path.join(wd.sources, "a.pdf"), b"backup-case")
        doc = make_xlsx(os.path.join(wd.project, "doc.xlsx"),
                        [("Sheet1", [("A1", "rId1", src, "a.pdf")])])
        before_hash = sha256_file(doc)
        _scan, result, _picked = collect_all(wd.project)
        assert not result["problems"], "归集自校验已报错: %s" % (result["problems"],)
        history = os.path.join(wd.project, "附件", "_history")
        backups = []
        for root, _dirs, names in os.walk(history):
            for n in names:
                if n.lower().endswith(".xlsx"):
                    backups.append(os.path.join(root, n))
        assert backups, "改写前未在 _history 留下任何 xlsx 备份"
        assert any(sha256_file(b) == before_hash for b in backups), \
            "备份内容均与改写前底稿不一致（备份不是改写前的真实副本）"
    finally:
        wd.cleanup()


@case("P0-5 单sheet多链接：对照改写不错写（rid 与目标一一对应）")
def test_single_sheet_multi_links():
    wd = WorkDir("single-multi")
    try:
        srcs = {}
        for name, content in (("a.pdf", b"SS-A"), ("b.pdf", b"SS-B"), ("c.pdf", b"SS-C")):
            srcs[name] = write_file(os.path.join(wd.sources, name), content)
        links = [("A1", "rId1", srcs["a.pdf"], "a.pdf"),
                 ("A2", "rId2", srcs["b.pdf"], "b.pdf"),
                 ("A3", "rId3", srcs["c.pdf"], "c.pdf")]
        doc = make_xlsx(os.path.join(wd.project, "single.xlsx"),
                        [("OnlySheet", links)])
        scan, result, _picked = collect_all(wd.project)
        assert not result["problems"], "归集自校验已报错: %s" % (result["problems"],)
        targets = read_rels_targets(doc, "xl/worksheets/_rels/sheet1.xml.rels")
        attach = os.path.join(wd.project, "附件")
        for rid, fname in (("rId1", "a.pdf"), ("rId2", "b.pdf"), ("rId3", "c.pdf")):
            assert rid in targets, "缺少关系 %s" % rid
            tgt = targets[rid]
            assert is_relative_target(tgt), "%s Target 不是相对地址: %s" % (rid, tgt)
            local = resolve_target(tgt, wd.project)
            expected = os.path.join(attach, fname)
            assert os.path.normcase(os.path.normpath(local)) == \
                   os.path.normcase(os.path.normpath(expected)), \
                "%s 应指向 %s，实际解析为 %s（发生错写/串写）" % (rid, expected, local)
            assert sha256_file(local) == sha256_file(srcs[fname]), \
                "%s 指向的副本内容不是 %s（发生错写）" % (rid, fname)
    finally:
        wd.cleanup()


# ================================================================ Pass 1
# 归档中介契约 v1（shake-hand/v3/归档中介契约_v1.md）测试。
#
# 契约要求的 0.4.1 模块 API（测试按此调用；0.4.0 缺失即 FAIL）：
#   AUDIT_FIELDS            list，17 字段顺序（旧 15 字段 + attachment_id + job_id）
#   rf_audit_load(folder)   -> [规范化记录]；legacy 15 字段补 "legacy:<arch>" ID；
#                              auditlog 整份不可读时抛异常（不静默跳过）
#   rf_audit_append(folder, rec) -> 写入的记录 dict；带共同锁；同
#                              (attachment_id,job_id,归档完成) 幂等跳过返回 None；
#                              同 ID 同 ver 异 hash 冲突抛异常且零写
#   rf_sync_lock_acquire(history_dir, timeout=10) -> owner token 或 None
#   rf_sync_lock_release(history_dir, token) -> bool（只能释放自己的锁）
#   rf_job_run(folder, job_path) -> result dict（含 status）；写
#                              RFresult_<uuid>.json；失败不假完成
#
# 失败注入点（测试 monkeypatch 模块属性，用例结束恢复）：
#   rf_copy_files / rf_replace_with_retry / rf_verify / rf_audit_append /
#   rf_ledger_register

AUDIT_FIELDS_V1 = ["at", "tool", "by", "action", "ver", "created", "updated",
                   "cell", "display", "arch", "arch_text", "src", "old", "new",
                   "note", "attachment_id", "job_id"]
AUDIT_FIELDS_LEGACY = AUDIT_FIELDS_V1[:15]


def need_api(*names):
    missing = [n for n in names if not hasattr(RF, n)]
    assert not missing, ("模块缺少契约 API：%s（0.4.1 应提供；当前版本 %s）"
                         % ("、".join(missing), getattr(RF, "VERSION", "?")))


def audit_path(project):
    return os.path.join(str(project), "附件", "_history", "auditlog.jsonl")


def ledger_path(project):
    return os.path.join(str(project), "附件", "_history", "RFsource_ledger.json")


def audit_raw_lines(project):
    path = audit_path(project)
    if not os.path.isfile(path):
        return []
    with open(path, "rb") as f:
        blob = f.read()
    return [ln for ln in blob.decode("utf-8").splitlines() if ln.strip()]


def audit_records(project):
    out = []
    for ln in audit_raw_lines(project):
        try:
            rec = json.loads(ln)
        except ValueError:
            continue
        if isinstance(rec, dict):
            out.append(rec)
    return out


def audit_bytes(project):
    path = audit_path(project)
    return open(path, "rb").read() if os.path.isfile(path) else b""


def attach_tree(project):
    """附件夹内（不含 _history）现有文件相对路径集合。"""
    attach = os.path.join(str(project), "附件")
    out = set()
    for root, dirs, names in os.walk(attach):
        dirs[:] = [d for d in dirs if d != "_history"]
        for n in names:
            out.add(os.path.relpath(os.path.join(root, n), attach))
    return out


def make_job(project, job_id, attachment_ids, **over):
    """按 RFjob schema 1 生成任务文件，返回 (路径, dict)。over 可覆盖字段。"""
    root = os.path.abspath(str(project))
    job = {
        "schema": 1,
        "job_id": job_id,
        "stage": "inserted",
        "root": root,
        "auditlog": os.path.join(root, "附件", "_history", "auditlog.jsonl"),
        "ledger": os.path.join(root, "附件", "_history", "RFsource_ledger.json"),
        "attachment_ids": list(attachment_ids),
        "doc_map": [],
        "created_by": "AttachLink v1.9.2",
    }
    job.update(over)
    path = os.path.join(root, "附件", "_history", "RFjob_%s.json" % job_id)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(job, f, ensure_ascii=False, indent=2)
    return path, job


def run_job(project, job_path):
    need_api("rf_job_run")
    return RF.rf_job_run(str(project), job_path)


def result_file(project, job_id):
    return os.path.join(str(project), "附件", "_history",
                        "RFresult_%s.json" % job_id)


def append_register(project, attachment_id, src, arch="a.pdf",
                    cell="doc.xlsx!Sheet1!A1", job_id=""):
    """以契约方式写一条「登记引用」，返回写入记录。"""
    need_api("rf_audit_append")
    return RF.rf_audit_append(str(project), {
        "action": "登记引用", "attachment_id": attachment_id, "job_id": job_id,
        "ver": 1, "arch": arch, "arch_text": arch,
        "src": src, "cell": cell, "display": arch,
        "new": sha256_file(src) if os.path.isfile(src) else "",
    })


def completed_events(project, attachment_id=None):
    out = [r for r in audit_records(project) if r.get("action") == "归档完成"]
    if attachment_id:
        out = [r for r in out if r.get("attachment_id") == attachment_id]
    return out


def setup_registered(wd, attachment_id="11111111-1111-4111-8111-111111111111",
                     content=b"pass1-content"):
    """夹具：doc.xlsx 链接 src；auditlog 已有一条「登记引用」。返回各路径。"""
    src = write_file(os.path.join(wd.sources, "a.pdf"), content)
    doc = make_xlsx(os.path.join(wd.project, "doc.xlsx"),
                    [("Sheet1", [("A1", "rId1", src, "a.pdf")])])
    reg = append_register(wd.project, attachment_id, src)
    return {"src": src, "doc": doc, "reg": reg, "attachment_id": attachment_id}


def assert_zero_write(wd, before_audit, before_tree, label):
    assert audit_bytes(wd.project) == before_audit, "%s：auditlog 被写入" % label
    assert attach_tree(wd.project) == before_tree, "%s：附件夹出现新文件" % label


@case("P1-1 登记→归档完成：同ID同hash不虚增ver/created，同job重跑不重复完成")
def test_p1_register_complete_idempotent():
    wd = WorkDir("p1-idem")
    try:
        fx = setup_registered(wd)
        job_path, job = make_job(wd.project, "22222222-2222-4222-8222-222222222222",
                                 [fx["attachment_id"]])
        result = run_job(wd.project, job_path)
        assert isinstance(result, dict) and result.get("status") == "completed", \
            "job 未完成: %s" % (result,)
        done = completed_events(wd.project, fx["attachment_id"])
        assert len(done) == 1, "归档完成事件应为 1 条，实际 %d" % len(done)
        ev = done[0]
        assert ev.get("job_id") == job["job_id"], "归档完成缺 job_id 或不符"
        assert int(ev.get("ver", 0)) == 1, "同 hash 完成不得虚增 ver: %s" % ev.get("ver")
        assert ev.get("created") == fx["reg"].get("created"), \
            "created 未沿用登记时的值"
        assert ev.get("new") == sha256_file(fx["src"]), "完成记录 hash 与副本不符"
        # 同 job 重跑：不得重复完成事件、不得重复复制
        tree_before = attach_tree(wd.project)
        result2 = run_job(wd.project, job_path)
        assert isinstance(result2, dict), "重跑未返回 result"
        done2 = completed_events(wd.project, fx["attachment_id"])
        assert len(done2) == 1, "同 job 重跑重复写了归档完成（%d 条）" % len(done2)
        assert attach_tree(wd.project) == tree_before, "同 job 重跑重复复制了附件"
        # result 文件存在且对得上 job
        assert os.path.isfile(result_file(wd.project, job["job_id"])), \
            "缺少 RFresult_<uuid>.json"
    finally:
        wd.cleanup()


@case("P1-2 审计记录 17 字段顺序；旧 15 字段 legacy 兼容读取且不改写原行")
def test_p1_field_order_and_legacy():
    wd = WorkDir("p1-fields")
    try:
        src = write_file(os.path.join(wd.sources, "a.pdf"), b"fields")
        rec = append_register(wd.project, "33333333-3333-4333-8333-333333333333", src)
        need_api("AUDIT_FIELDS")
        assert list(RF.AUDIT_FIELDS) == AUDIT_FIELDS_V1, \
            "AUDIT_FIELDS 顺序不符: %s" % (list(RF.AUDIT_FIELDS),)
        lines = audit_raw_lines(wd.project)
        assert len(lines) == 1, "应只有 1 条记录"
        keys = list(json.loads(lines[0]).keys())
        assert keys == AUDIT_FIELDS_V1, "新记录字段顺序不符: %s" % keys
        assert len(rec.get("attachment_id", "")) == 36, "attachment_id 应为 UUID"
        # 旧 15 字段行：原样追加，读取时按 legacy:<arch> 兼容，且原行不被改写
        legacy = {k: "" for k in AUDIT_FIELDS_LEGACY}
        legacy.update({"at": "2026-01-01T00:00:00", "tool": "Re-Filing v0.3.0",
                       "by": "old", "action": "归集", "ver": 1,
                       "created": "2026-01-01T00:00:00", "updated": "2026-01-01T00:00:00",
                       "arch": "old.pdf", "arch_text": "old.pdf", "new": "ab" * 32})
        legacy_line = json.dumps(legacy, ensure_ascii=False)
        with open(audit_path(wd.project), "a", encoding="utf-8") as f:
            f.write(legacy_line + "\n")
        need_api("rf_audit_load")
        loaded = RF.rf_audit_load(str(wd.project))
        assert len(loaded) == 2, "应读出 2 条记录，实际 %d" % len(loaded)
        leg = [r for r in loaded if str(r.get("attachment_id", "")).startswith("legacy:")]
        assert len(leg) == 1, "旧 15 字段行未映射为 legacy:<arch> ID"
        assert leg[0]["attachment_id"] == "legacy:old.pdf", \
            "legacy ID 不符: %s" % leg[0]["attachment_id"]
        lines_after = audit_raw_lines(wd.project)
        assert lines_after[1] == legacy_line, "legacy 原行被改写"
        assert list(json.loads(lines_after[1]).keys()) == AUDIT_FIELDS_LEGACY, \
            "legacy 行被批量补字段"
    finally:
        wd.cleanup()


@case("P1-3 改名保持 attachment_id / ver / created")
def test_p1_rename_keeps_identity():
    wd = WorkDir("p1-rename")
    try:
        fx = setup_registered(wd)
        need_api("rf_audit_append")
        RF.rf_audit_append(str(wd.project), {
            "action": "改名归档附件", "attachment_id": fx["attachment_id"],
            "job_id": "", "arch": "b.pdf", "arch_text": "a.pdf → b.pdf",
            "src": fx["src"], "cell": "doc.xlsx!Sheet1!A1",
            "display": "a.pdf", "new": sha256_file(fx["src"])})
        need_api("rf_audit_load")
        group = [r for r in RF.rf_audit_load(str(wd.project))
                 if r.get("attachment_id") == fx["attachment_id"]]
        assert len(group) == 2, "同 ID 应有 2 条事件，实际 %d" % len(group)
        rename = [r for r in group if r.get("action") == "改名归档附件"]
        assert len(rename) == 1, "缺少改名事件"
        assert int(rename[0].get("ver", 0)) == int(fx["reg"].get("ver", -1)), \
            "改名不得递增 ver"
        assert rename[0].get("created") == fx["reg"].get("created"), \
            "改名不得改变 created"
    finally:
        wd.cleanup()


@case("P1-4a 同ID同ver异hash：整组冲突，双方禁止自动写（零写）")
def test_p1_conflict_zero_write():
    wd = WorkDir("p1-conflict")
    try:
        aid = "44444444-4444-4444-8444-444444444444"
        src = write_file(os.path.join(wd.sources, "a.pdf"), b"conflict")
        os.makedirs(os.path.dirname(audit_path(wd.project)), exist_ok=True)
        base = {k: "" for k in AUDIT_FIELDS_V1}
        for h in ("aa" * 32, "bb" * 32):
            rec = dict(base, at="2026-01-01T00:00:00", tool="t", by="b",
                       action="登记引用", ver=1, created="2026-01-01T00:00:00",
                       updated="2026-01-01T00:00:00", arch="a.pdf",
                       arch_text="a.pdf", new=h, attachment_id=aid)
            with open(audit_path(wd.project), "a", encoding="utf-8") as f:
                f.write(json.dumps(rec, ensure_ascii=False) + "\n")
        before_audit = audit_bytes(wd.project)
        before_tree = attach_tree(wd.project)
        # 读取侧必须能识别冲突
        need_api("rf_audit_load")
        raised = False
        try:
            RF.rf_audit_load(str(wd.project))
        except Exception:
            raised = True
        # 写侧必须拒绝且零写
        try:
            append_register(wd.project, aid, src)
        except Exception:
            pass
        job_path, _job = make_job(wd.project,
                                  "55555555-5555-4555-8555-555555555555", [aid])
        try:
            res = run_job(wd.project, job_path)
            assert not (isinstance(res, dict) and res.get("status") == "completed"), \
                "冲突组不得完成"
        except Exception:
            pass
        assert raised, "rf_audit_load 未识别同 ID 同 ver 异 hash 冲突"
        assert_zero_write(wd, before_audit, before_tree, "冲突组")
    finally:
        wd.cleanup()


@case("P1-4b auditlog 整份不可读：读取抛错，任何写入零落盘")
def test_p1_unreadable_zero_write():
    wd = WorkDir("p1-unreadable")
    try:
        src = write_file(os.path.join(wd.sources, "a.pdf"), b"unreadable")
        os.makedirs(os.path.dirname(audit_path(wd.project)), exist_ok=True)
        garbage = b"\xff\xfe\x00\x9c not-json \x80\x81\n"
        with open(audit_path(wd.project), "wb") as f:
            f.write(garbage)
        before_audit = audit_bytes(wd.project)
        before_tree = attach_tree(wd.project)
        need_api("rf_audit_load", "rf_audit_append")
        try:
            RF.rf_audit_load(str(wd.project))
            raise SystemExit("UNREACHABLE")
        except AssertionError:
            raise
        except SystemExit:
            raise AssertionError("rf_audit_load 对整份不可读日志静默通过")
        except Exception:
            pass
        try:
            append_register(wd.project,
                            "66666666-6666-4666-8666-666666666666", src)
        except Exception:
            pass
        assert_zero_write(wd, before_audit, before_tree, "不可读日志")
    finally:
        wd.cleanup()


@case("P1-5a 共同锁：owner 独占、只能释放自己的锁、他人释放无效")
def test_p1_lock_owner_only():
    wd = WorkDir("p1-lock")
    try:
        need_api("rf_sync_lock_acquire", "rf_sync_lock_release")
        history = os.path.join(wd.project, "附件", "_history")
        os.makedirs(history, exist_ok=True)
        token = RF.rf_sync_lock_acquire(history, timeout=1)
        assert token, "首次取锁失败"
        again = RF.rf_sync_lock_acquire(history, timeout=1)
        assert not again, "锁被持有期间他人仍能取锁"
        assert RF.rf_sync_lock_release(history, "not-the-owner") is False, \
            "非 owner 释放返回成功"
        assert os.path.isfile(os.path.join(history, "RFsync.lock")), \
            "非 owner 释放把锁删掉了"
        assert RF.rf_sync_lock_release(history, token) is True, "owner 释放失败"
        assert not os.path.isfile(os.path.join(history, "RFsync.lock")), \
            "owner 释放后锁文件仍在"
    finally:
        wd.cleanup()


@case("P1-5b 并发追加审计：不丢行、不丢版本、不产生同版异 hash")
def test_p1_concurrent_append():
    import threading
    wd = WorkDir("p1-conc")
    try:
        need_api("rf_audit_append", "rf_audit_load")
        src = write_file(os.path.join(wd.sources, "a.pdf"), b"conc")
        n_threads, n_each = 6, 5
        errors = []

        def worker(tno):
            try:
                for i in range(n_each):
                    RF.rf_audit_append(str(wd.project), {
                        "action": "登记引用",
                        "attachment_id": "thread-%d-%d" % (tno, i),
                        "job_id": "", "ver": 1, "arch": "t%d-%d.pdf" % (tno, i),
                        "arch_text": "t%d-%d.pdf" % (tno, i),
                        "src": src, "cell": "", "display": "",
                        "new": sha256_file(src)})
            except Exception as exc:
                errors.append(exc)

        threads = [threading.Thread(target=worker, args=(t,))
                   for t in range(n_threads)]
        for t in threads:
            t.start()
        for t in threads:
            t.join(30)
        assert not errors, "并发追加抛异常: %s" % (errors[:1],)
        recs = audit_records(wd.project)
        ids = [r.get("attachment_id") for r in recs]
        assert len(recs) == n_threads * n_each, \
            "并发丢行：应 %d 条，实际 %d" % (n_threads * n_each, len(recs))
        assert len(set(ids)) == len(ids), "并发产生重复 attachment_id 记录"
        # 同 ID 连续版本不丢版本
        aid = "77777777-7777-4777-8777-777777777777"
        for v in range(1, 4):
            RF.rf_audit_append(str(wd.project), {
                "action": "登记引用" if v == 1 else "源文件内容已更新",
                "attachment_id": aid, "job_id": "", "ver": v,
                "arch": "v.pdf", "arch_text": "v.pdf", "src": src,
                "cell": "", "display": "", "new": "%02x" % v * 32})
        vers = sorted(int(r.get("ver", 0)) for r in audit_records(wd.project)
                      if r.get("attachment_id") == aid)
        assert vers == [1, 2, 3], "版本丢失或重复: %s" % vers
    finally:
        wd.cleanup()


@case("P1-6a job.root 与启动目录不符 / auditlog 路径不在 root 下：拒绝且零写")
def test_p1_job_path_mismatch():
    wd = WorkDir("p1-jobpath")
    try:
        fx = setup_registered(wd)
        before_audit = audit_bytes(wd.project)
        before_tree = attach_tree(wd.project)
        other = os.path.join(wd.root, "elsewhere")
        os.makedirs(other, exist_ok=True)
        # root 与启动目录不符
        job_path, _j = make_job(wd.project,
                                "88888888-8888-4888-8888-888888888888",
                                [fx["attachment_id"]], root=os.path.abspath(other))
        try:
            res = run_job(wd.project, job_path)
            assert not (isinstance(res, dict) and res.get("status") == "completed"), \
                "root 不符的 job 不得完成"
        except Exception:
            pass
        # auditlog 路径指向 root 之外
        job_path2, _j2 = make_job(wd.project,
                                  "99999999-9999-4999-8999-999999999999",
                                  [fx["attachment_id"]],
                                  auditlog=os.path.join(other, "auditlog.jsonl"))
        try:
            res2 = run_job(wd.project, job_path2)
            assert not (isinstance(res2, dict) and res2.get("status") == "completed"), \
                "auditlog 路径越界的 job 不得完成"
        except Exception:
            pass
        assert_zero_write(wd, before_audit, before_tree, "路径不符 job")
    finally:
        wd.cleanup()


@case("P1-6b 导出目录无历史但 ledger 有登记：报 HISTORY_HANDOFF_REQUIRED，不新建空日志")
def test_p1_history_handoff_required():
    wd = WorkDir("p1-handoff")
    try:
        src = write_file(os.path.join(wd.sources, "a.pdf"), b"handoff")
        make_xlsx(os.path.join(wd.project, "doc.xlsx"),
                  [("Sheet1", [("A1", "rId1", src, "a.pdf")])])
        # 只有 ledger（表明存在登记引用），没有 auditlog
        os.makedirs(os.path.dirname(ledger_path(wd.project)), exist_ok=True)
        with open(ledger_path(wd.project), "w", encoding="utf-8") as f:
            json.dump({"schema": 2, "items": [
                {"arch": "a.pdf", "src": src, "hash": sha256_file(src)}]}, f)
        aid = "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa"
        job_path, _j = make_job(wd.project, aid, [aid])
        res = run_job(wd.project, job_path)
        blob = json.dumps(res, ensure_ascii=False) if isinstance(res, dict) else str(res)
        rf_path = result_file(wd.project, aid)
        if os.path.isfile(rf_path):
            with open(rf_path, encoding="utf-8") as f:
                blob += f.read()
        assert "HISTORY_HANDOFF_REQUIRED" in blob, \
            "缺历史场景未报 HISTORY_HANDOFF_REQUIRED: %s" % blob[:300]
        assert not os.path.isfile(audit_path(wd.project)) or \
            not completed_events(wd.project), \
            "缺历史时新建空日志并把旧引用当成新 v1 完成"
    finally:
        wd.cleanup()


@case("P1-6c 源文件 hash 与登记不符：整个 job 停止，零写")
def test_p1_source_hash_changed():
    wd = WorkDir("p1-srchash")
    try:
        fx = setup_registered(wd)
        # 登记后源文件内容变化
        write_file(fx["src"], b"changed-after-register")
        before_audit = audit_bytes(wd.project)
        before_tree = attach_tree(wd.project)
        job_path, _j = make_job(wd.project,
                                "bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb",
                                [fx["attachment_id"]])
        try:
            res = run_job(wd.project, job_path)
            assert not (isinstance(res, dict) and res.get("status") == "completed"), \
                "源 hash 变化的 job 不得完成"
        except Exception:
            pass
        assert not completed_events(wd.project), "源 hash 变化却写了归档完成"
        assert_zero_write(wd, before_audit, before_tree, "源 hash 变化")
    finally:
        wd.cleanup()


class _Inject:
    """monkeypatch 模块属性，with 结束自动恢复。"""

    def __init__(self, name, replacement):
        self.name, self.replacement = name, replacement

    def __enter__(self):
        self.saved = getattr(RF, self.name)
        setattr(RF, self.name, self.replacement)
        return self

    def __exit__(self, *exc):
        setattr(RF, self.name, self.saved)
        return False


def _boom(msg):
    def raiser(*_a, **_kw):
        raise OSError(msg)
    return raiser


@case("P1-7a 复制失败注入：不假完成，底稿未被改写，可重跑")
def test_p1_inject_copy_failure():
    wd = WorkDir("p1-copy-fail")
    try:
        fx = setup_registered(wd)
        doc_before = sha256_file(fx["doc"])
        before_tree = attach_tree(wd.project)
        job_path, job = make_job(wd.project,
                                 "cccccccc-cccc-4ccc-8ccc-cccccccccccc",
                                 [fx["attachment_id"]])
        with _Inject("rf_copy_files", _boom("注入：复制失败")):
            try:
                res = run_job(wd.project, job_path)
                assert not (isinstance(res, dict) and res.get("status") == "completed"), \
                    "复制失败却报完成"
            except Exception:
                pass
        assert not completed_events(wd.project, fx["attachment_id"]), \
            "复制失败却写了归档完成（假完成）"
        assert sha256_file(fx["doc"]) == doc_before, "复制失败但底稿已被改写"
        assert attach_tree(wd.project) == before_tree, "复制失败却留下半成品副本"
        # 恢复后可重跑完成
        res2 = run_job(wd.project, job_path)
        assert isinstance(res2, dict) and res2.get("status") == "completed", \
            "故障恢复后重跑未完成: %s" % (res2,)
        assert len(completed_events(wd.project, fx["attachment_id"])) == 1
    finally:
        wd.cleanup()


@case("P1-7b 底稿替换失败注入：不假完成，备份存在且字节可恢复")
def test_p1_inject_replace_failure():
    wd = WorkDir("p1-replace-fail")
    try:
        fx = setup_registered(wd)
        doc_before = sha256_file(fx["doc"])
        job_path, job = make_job(wd.project,
                                 "dddddddd-dddd-4ddd-8ddd-dddddddddddd",
                                 [fx["attachment_id"]])
        with _Inject("rf_replace_with_retry", _boom("注入：底稿替换失败")):
            try:
                res = run_job(wd.project, job_path)
                assert not (isinstance(res, dict) and res.get("status") == "completed"), \
                    "底稿替换失败却报完成"
            except Exception:
                pass
        assert not completed_events(wd.project, fx["attachment_id"]), \
            "底稿替换失败却写了归档完成（假完成）"
        # 备份必须存在且与改写前字节一致
        history = os.path.join(wd.project, "附件", "_history")
        backups = []
        for root, _dirs, names in os.walk(history):
            backups += [os.path.join(root, n) for n in names
                        if n.lower().endswith(".xlsx")]
        assert backups, "失败现场无备份，无法恢复"
        assert any(sha256_file(b) == doc_before for b in backups), \
            "备份字节与改写前底稿不一致，无法恢复"
        # 底稿本身要么未被改动，要么与备份一致（可恢复）
        assert sha256_file(fx["doc"]) == doc_before, \
            "失败后底稿处于半改写状态且未恢复"
    finally:
        wd.cleanup()


@case("P1-7c Target 复核失败注入：不假完成")
def test_p1_inject_verify_failure():
    wd = WorkDir("p1-verify-fail")
    try:
        fx = setup_registered(wd)
        job_path, job = make_job(wd.project,
                                 "eeeeeeee-eeee-4eee-8eee-eeeeeeeeeeee",
                                 [fx["attachment_id"]])
        with _Inject("rf_verify", lambda *a, **kw: [("doc.xlsx", "注入：Target 校验失败")]):
            try:
                res = run_job(wd.project, job_path)
                assert not (isinstance(res, dict) and res.get("status") == "completed"), \
                    "Target 复核失败却报完成"
            except Exception:
                pass
        assert not completed_events(wd.project, fx["attachment_id"]), \
            "Target 复核失败却写了归档完成（假完成）"
    finally:
        wd.cleanup()


@case("P1-7d 日志追加失败注入：不假完成，UI 不得标已归档")
def test_p1_inject_audit_failure():
    wd = WorkDir("p1-audit-fail")
    try:
        fx = setup_registered(wd)
        job_path, job = make_job(wd.project,
                                 "ffffffff-ffff-4fff-8fff-ffffffffffff",
                                 [fx["attachment_id"]])
        with _Inject("rf_audit_append", _boom("注入：日志追加失败")):
            try:
                res = run_job(wd.project, job_path)
                assert not (isinstance(res, dict) and res.get("status") == "completed"), \
                    "日志追加失败却报完成"
            except Exception:
                pass
        assert not completed_events(wd.project, fx["attachment_id"]), \
            "日志写不进去却出现归档完成记录"
        # 恢复后重跑能完成且不重复复制
        res2 = run_job(wd.project, job_path)
        assert isinstance(res2, dict) and res2.get("status") == "completed", \
            "日志恢复后重跑未完成: %s" % (res2,)
        assert len(completed_events(wd.project, fx["attachment_id"])) == 1
    finally:
        wd.cleanup()


@case("P1-7e ledger 更新失败注入：completed_projection_stale；只重建投影，不重复完成")
def test_p1_inject_ledger_failure():
    wd = WorkDir("p1-ledger-fail")
    try:
        fx = setup_registered(wd)
        job_path, job = make_job(wd.project,
                                 "00000000-0000-4000-8000-000000000001",
                                 [fx["attachment_id"]])
        with _Inject("rf_ledger_register", _boom("注入：ledger 更新失败")):
            res = run_job(wd.project, job_path)
            status = res.get("status") if isinstance(res, dict) else ""
            assert status == "completed_projection_stale", \
                "auditlog 已写、ledger 失败时应为 completed_projection_stale，实际 %s" % status
        assert len(completed_events(wd.project, fx["attachment_id"])) == 1, \
            "ledger 失败场景归档完成事件应恰好 1 条"
        # 随后只重建 ledger：不重复完成事件、不回滚日志
        res2 = run_job(wd.project, job_path)
        assert isinstance(res2, dict), "重建投影重跑未返回 result"
        assert len(completed_events(wd.project, fx["attachment_id"])) == 1, \
            "重建投影时重复写了归档完成"
        assert os.path.isfile(ledger_path(wd.project)), "ledger 投影未重建"
    finally:
        wd.cleanup()


@case("P1-8 目录项不接合同任务：跳过且不写空 hash 记录")
def test_p1_directory_item_skipped():
    wd = WorkDir("p1-diritem")
    try:
        folder_src = os.path.join(wd.sources, "证据文件夹")
        write_file(os.path.join(folder_src, "内页.pdf"), b"inner")
        doc = make_xlsx(os.path.join(wd.project, "doc.xlsx"),
                        [("Sheet1", [("A1", "rId1", folder_src, "证据文件夹")])])
        aid = "00000000-0000-4000-8000-000000000002"
        job_path, _j = make_job(wd.project, aid, [aid])
        before_lines = audit_raw_lines(wd.project)
        res = run_job(wd.project, job_path)
        blob = json.dumps(res, ensure_ascii=False) if isinstance(res, dict) else str(res)
        new_recs = audit_records(wd.project)[len(before_lines):]
        for r in new_recs:
            assert str(r.get("new") or "").strip(), \
                "目录项被写了空 hash 记录冒充文件版本: %s" % (r,)
            assert r.get("action") != "归档完成" or r.get("new"), \
                "目录项不得有归档完成事件"
        assert ("跳过" in blob) or ("skip" in blob.lower()) or not new_recs, \
            "目录项既未标记跳过又写了记录: %s" % blob[:200]
    finally:
        wd.cleanup()


@case("P1-9 auditlog 夹坏行/非dict行：跳过且可读；整份非UTF8仍失败")
def test_p1_audit_mixed_bad_lines():
    wd = WorkDir("p1-badlines")
    try:
        need_api("rf_audit_load", "rf_audit_append")
        src = write_file(os.path.join(wd.sources, "a.pdf"), b"badlines")
        r1 = append_register(wd.project,
                             "12121212-1212-4121-8121-121212121212", src)
        # 合法行之间夹：坏 JSON 行、非 dict 的合法 JSON 行
        with open(audit_path(wd.project), "a", encoding="utf-8") as f:
            f.write("{not-valid-json\n")
            f.write("[1, 2, 3]\n")
            f.write('"just a string"\n')
            f.write("   \n")
        r2 = append_register(wd.project,
                             "34343434-3434-4434-8434-343434343434", src,
                             arch="b.pdf")
        loaded = RF.rf_audit_load(str(wd.project))
        ids = {r.get("attachment_id") for r in loaded}
        assert ids == {r1["attachment_id"], r2["attachment_id"]}, \
            "坏行未被跳过或合法行丢失: %s" % ids
        # 坏行原样保留在文件里（只追加，不清洗）
        raw = audit_raw_lines(wd.project)
        assert "{not-valid-json" in raw and "[1, 2, 3]" in raw, \
            "读取过程改写了原始坏行"
        # 整份非 UTF-8 仍必须失败（与夹坏行区分）
        with open(audit_path(wd.project), "wb") as f:
            f.write(b"\xff\xfe\x80\x81 garbage \x00\x9c\n")
        try:
            RF.rf_audit_load(str(wd.project))
            raise AssertionError("整份非 UTF-8 日志被静默跳过")
        except AssertionError:
            raise
        except Exception:
            pass
    finally:
        wd.cleanup()


def _two_file_fixture(wd):
    """两个底稿、两个已登记附件，返回 (附件ID列表, {doc: hash}, 登记记录)。"""
    ids, docs, regs = [], {}, []
    for i, (doc_name, src_name, content) in enumerate(
            (("doc1.xlsx", "a.pdf", b"two-file-A"),
             ("doc2.xlsx", "b.pdf", b"two-file-B")), 1):
        aid = "aaaaaaaa-0000-4000-8000-%012d" % i
        src = write_file(os.path.join(wd.sources, src_name), content)
        doc = make_xlsx(os.path.join(wd.project, doc_name),
                        [("Sheet1", [("A1", "rId1", src, src_name)])])
        regs.append(append_register(wd.project, aid, src, arch=src_name,
                                    cell="%s!Sheet1!A1" % doc_name))
        ids.append(aid)
        docs[doc] = sha256_file(doc)
    return ids, docs, regs


@case("P1-10 一次2个文件：第二条完成日志追加失败→无任何新完成事件，底稿/副本回滚，可重跑")
def test_p1_multi_file_commit_atomicity():
    wd = WorkDir("p1-multi-atomic")
    try:
        need_api("rf_audit_append", "rf_job_run")
        ids, docs_before, _regs = _two_file_fixture(wd)
        tree_before = attach_tree(wd.project)
        job_path, job = make_job(wd.project,
                                 "56565656-5656-4656-8656-565656565656", ids)
        real_append = RF.rf_audit_append
        calls = {"n": 0}

        def fail_second(folder, rec, *a, **kw):
            if (rec or {}).get("action") == "归档完成":
                calls["n"] += 1
                if calls["n"] == 2:
                    raise OSError("注入：第二条完成日志追加失败")
            return real_append(folder, rec, *a, **kw)

        with _Inject("rf_audit_append", fail_second):
            try:
                res = run_job(wd.project, job_path)
                assert not (isinstance(res, dict)
                            and res.get("status") == "completed"), \
                    "第二条完成日志失败却整体报完成"
            except Exception:
                pass
        assert not completed_events(wd.project), \
            "部分完成事件已落盘（应整组回滚，实际 %d 条）" \
            % len(completed_events(wd.project))
        for doc, h in docs_before.items():
            assert sha256_file(doc) == h, "失败后底稿未回滚: %s" % doc
        assert attach_tree(wd.project) == tree_before, \
            "失败后本 job 新建副本未清除"
        # 故障消除后同 job 重跑：两个附件各恰好一条完成事件
        res2 = run_job(wd.project, job_path)
        assert isinstance(res2, dict) and res2.get("status") == "completed", \
            "故障消除后重跑未完成: %s" % (res2,)
        for aid in ids:
            assert len(completed_events(wd.project, aid)) == 1, \
                "重跑后 %s 的完成事件数不为 1" % aid
    finally:
        wd.cleanup()


@case("P1-11 已登记+未登记链接混合：REGISTRATION_REQUIRED 且零写，不为未登记项生成新UUID")
def test_p1_registration_required():
    wd = WorkDir("p1-reg-required")
    try:
        need_api("rf_audit_append", "rf_job_run")
        aid = "abababab-abab-4bab-8bab-abababababab"
        src_reg = write_file(os.path.join(wd.sources, "reg.pdf"), b"registered")
        make_xlsx(os.path.join(wd.project, "doc-reg.xlsx"),
                  [("Sheet1", [("A1", "rId1", src_reg, "reg.pdf")])])
        append_register(wd.project, aid, src_reg, arch="reg.pdf",
                        cell="doc-reg.xlsx!Sheet1!A1")
        # 同目录另一底稿：可执行链接但从未登记
        src_new = write_file(os.path.join(wd.sources, "new.pdf"), b"never-registered")
        make_xlsx(os.path.join(wd.project, "doc-new.xlsx"),
                  [("Sheet1", [("A1", "rId1", src_new, "new.pdf")])])
        before_audit = audit_bytes(wd.project)
        before_tree = attach_tree(wd.project)
        job_path, _j = make_job(wd.project,
                                "cdcdcdcd-cdcd-4dcd-8dcd-cdcdcdcdcdcd", [aid])
        res = run_job(wd.project, job_path)
        blob = json.dumps(res, ensure_ascii=False) if isinstance(res, dict) else str(res)
        rf_path = result_file(wd.project, "cdcdcdcd-cdcd-4dcd-8dcd-cdcdcdcdcdcd")
        if os.path.isfile(rf_path):
            with open(rf_path, encoding="utf-8") as f:
                blob += f.read()
        assert "REGISTRATION_REQUIRED" in blob, \
            "混合场景未报 REGISTRATION_REQUIRED: %s" % blob[:300]
        assert_zero_write(wd, before_audit, before_tree, "未登记混合")
        for r in audit_records(wd.project):
            assert r.get("attachment_id") == aid, \
                "为未登记项生成了新 UUID: %s" % (r.get("attachment_id"),)
    finally:
        wd.cleanup()


@case("P1-12 无auditlog且ledger为空仍HANDOFF；root内非canonical日志/台账路径拒绝；非空doc_map报DOC_MAP_UNSUPPORTED")
def test_p1_handoff_canonical_docmap():
    wd = WorkDir("p1-canonical")
    try:
        need_api("rf_audit_append", "rf_job_run")
        fx = setup_registered(wd)
        before_audit = audit_bytes(wd.project)
        before_tree = attach_tree(wd.project)

        # (a) 无任何历史（无 auditlog、ledger 也不存在/为空）：HANDOFF_REQUIRED
        wd2 = WorkDir("p1-nohist")
        try:
            src = write_file(os.path.join(wd2.sources, "a.pdf"), b"nohist")
            make_xlsx(os.path.join(wd2.project, "doc.xlsx"),
                      [("Sheet1", [("A1", "rId1", src, "a.pdf")])])
            aid2 = "efefefef-efef-4fef-8fef-efefefefefef"
            job2, _ = make_job(wd2.project, aid2, [aid2])
            res = run_job(wd2.project, job2)
            blob = json.dumps(res, ensure_ascii=False) \
                if isinstance(res, dict) else str(res)
            rf2 = result_file(wd2.project, aid2)
            if os.path.isfile(rf2):
                with open(rf2, encoding="utf-8") as f:
                    blob += f.read()
            assert "HISTORY_HANDOFF_REQUIRED" in blob, \
                "无历史空目录未报 HISTORY_HANDOFF_REQUIRED: %s" % blob[:300]
            assert not completed_events(wd2.project), "无历史却完成"
        finally:
            wd2.cleanup()

        # (b) auditlog/ledger 在 root 内但非 canonical 路径：拒绝且零写
        root = os.path.abspath(wd.project)
        odd_log = os.path.join(root, "misc", "auditlog.jsonl")
        job_b, _ = make_job(wd.project,
                            "01010101-0101-4101-8101-010101010101",
                            [fx["attachment_id"]], auditlog=odd_log)
        try:
            resb = run_job(wd.project, job_b)
            assert not (isinstance(resb, dict)
                        and resb.get("status") == "completed"), \
                "非 canonical auditlog 路径的 job 不得完成"
        except Exception:
            pass
        odd_ledger = os.path.join(root, "misc", "RFsource_ledger.json")
        job_c, _ = make_job(wd.project,
                            "02020202-0202-4202-8202-020202020202",
                            [fx["attachment_id"]], ledger=odd_ledger)
        try:
            resc = run_job(wd.project, job_c)
            assert not (isinstance(resc, dict)
                        and resc.get("status") == "completed"), \
                "非 canonical ledger 路径的 job 不得完成"
        except Exception:
            pass

        # (c) 非空 doc_map：本版未实现映射，须报 DOC_MAP_UNSUPPORTED
        job_d, _ = make_job(wd.project,
                            "03030303-0303-4303-8303-030303030303",
                            [fx["attachment_id"]],
                            doc_map=[{"source_name": "a.pdf",
                                      "export_name": "a-导出.pdf",
                                      "base": "doc.xlsx"}])
        resd = run_job(wd.project, job_d)
        blobd = json.dumps(resd, ensure_ascii=False) \
            if isinstance(resd, dict) else str(resd)
        rf_d = result_file(wd.project, "03030303-0303-4303-8303-030303030303")
        if os.path.isfile(rf_d):
            with open(rf_d, encoding="utf-8") as f:
                blobd += f.read()
        assert "DOC_MAP_UNSUPPORTED" in blobd, \
            "非空 doc_map 未报 DOC_MAP_UNSUPPORTED: %s" % blobd[:300]

        assert_zero_write(wd, before_audit, before_tree, "canonical/doc_map")
        assert not completed_events(wd.project), "拒绝场景出现完成事件"
    finally:
        wd.cleanup()


class _InjectAttr:
    """monkeypatch 任意对象的属性（如 os.replace），with 结束自动恢复。"""

    def __init__(self, obj, name, replacement):
        self.obj, self.name, self.replacement = obj, name, replacement

    def __enter__(self):
        self.saved = getattr(self.obj, self.name)
        setattr(self.obj, self.name, self.replacement)
        return self

    def __exit__(self, *exc):
        setattr(self.obj, self.name, self.saved)
        return False


def _completed_job(wd):
    """夹具：登记 + job 完成，返回 (fx, job_path, job)。"""
    fx = setup_registered(wd)
    job_path, job = make_job(wd.project,
                             "00000000-0000-4000-8000-000000000000",
                             [fx["attachment_id"]])
    res = run_job(wd.project, job_path)
    assert isinstance(res, dict) and res.get("status") == "completed", \
        "夹具 job 未完成: %s" % (res,)
    return fx, job_path, job


def _rename_event(wd, aid):
    recs = [r for r in audit_records(wd.project)
            if r.get("action") == "改名归档附件" and r.get("attachment_id") == aid]
    return recs


@case("P1-13 真实 rf_rename_archived：保持 attachment_id / ver / created")
def test_p1_real_rename_keeps_identity():
    wd = WorkDir("p1-real-rename")
    try:
        fx, _jp, _j = _completed_job(wd)
        done_before = completed_events(wd.project, fx["attachment_id"])
        assert len(done_before) == 1
        need_api("rf_rename_archived")
        out = RF.rf_rename_archived(str(wd.project), [{
            "fname": "doc.xlsx", "doc_path": fx["doc"],
            "row": {"attach": "a.pdf", "display": "a.pdf",
                    "sheet": "Sheet1", "cell": "A1",
                    "src": "doc.xlsx!Sheet1!A1"},
            "new_name": "renamed.pdf"}])
        assert os.path.isfile(os.path.join(wd.project, "附件", "renamed.pdf")), \
            "物理改名未发生: %s" % (out,)
        events = _rename_event(wd, fx["attachment_id"])
        assert len(events) == 1, "改名事件缺失或重复: %d" % len(events)
        ev = events[0]
        assert int(ev.get("ver", 0)) == 1, "改名虚增 ver: %s" % ev.get("ver")
        assert ev.get("created") == fx["reg"].get("created"), "改名改变 created"
        assert ev.get("attachment_id") == fx["attachment_id"]
    finally:
        wd.cleanup()


@case("P1-14 物理改名失败：底稿/附件/ledger/log 全恢复，不得报成功")
def test_p1_rename_physical_failure():
    wd = WorkDir("p1-rename-fail")
    try:
        fx, _jp, _j = _completed_job(wd)
        doc_before = sha256_file(fx["doc"])
        audit_before = audit_bytes(wd.project)
        ledger_b = open(ledger_path(wd.project), "rb").read() \
            if os.path.isfile(ledger_path(wd.project)) else b""
        old_attach = os.path.join(wd.project, "附件", "a.pdf")
        real_replace = os.replace

        def fail_attach_rename(src, dst, *a, **kw):
            if os.path.normcase(os.path.abspath(str(src))) == \
                    os.path.normcase(os.path.abspath(old_attach)):
                raise OSError("注入：附件物理改名失败")
            return real_replace(src, dst, *a, **kw)

        out = None
        with _InjectAttr(os, "replace", fail_attach_rename):
            try:
                out = RF.rf_rename_archived(str(wd.project), [{
                    "fname": "doc.xlsx", "doc_path": fx["doc"],
                    "row": {"attach": "a.pdf", "display": "a.pdf",
                            "sheet": "Sheet1", "cell": "A1",
                            "src": "doc.xlsx!Sheet1!A1"},
                    "new_name": "renamed.pdf"}])
            except Exception:
                out = None
        blob = json.dumps(out, ensure_ascii=False, default=str) if out else ""
        assert '"renamed' not in blob or "fail" in blob.lower() or not out, \
            "物理改名失败却报成功: %s" % blob[:200]
        assert os.path.isfile(old_attach), "旧附件名丢失（未恢复）"
        assert not os.path.isfile(os.path.join(wd.project, "附件", "renamed.pdf")), \
            "失败现场留下新名副本"
        assert sha256_file(fx["doc"]) == doc_before, "底稿链接未回滚"
        assert audit_bytes(wd.project) == audit_before, "改名失败却写了日志"
        ledger_a = open(ledger_path(wd.project), "rb").read() \
            if os.path.isfile(ledger_path(wd.project)) else b""
        assert ledger_a == ledger_b, "改名失败却改了 ledger"
    finally:
        wd.cleanup()


@case("P1-15 合法 JSONL 无末尾换行：追加后仍每行独立 JSON")
def test_p1_no_trailing_newline():
    wd = WorkDir("p1-newline")
    try:
        need_api("rf_audit_append", "rf_audit_load")
        src = write_file(os.path.join(wd.sources, "a.pdf"), b"newline")
        append_register(wd.project, "15151515-1515-4151-8151-151515151515", src)
        # 去掉文件末尾换行，模拟外部工具写出的日志
        with open(audit_path(wd.project), "rb") as f:
            blob = f.read().rstrip(b"\r\n")
        with open(audit_path(wd.project), "wb") as f:
            f.write(blob)
        append_register(wd.project, "16161616-1616-4161-8161-161616161616",
                        src, arch="b.pdf")
        with open(audit_path(wd.project), "rb") as f:
            lines = [ln for ln in f.read().decode("utf-8").splitlines() if ln.strip()]
        assert len(lines) == 2, "无末尾换行时追加把两条记录粘成一行: %d 行" % len(lines)
        for ln in lines:
            rec = json.loads(ln)  # 每行必须独立可解析
            assert rec.get("action") == "登记引用"
        loaded = RF.rf_audit_load(str(wd.project))
        assert len(loaded) == 2, "读取侧丢记录: %d" % len(loaded)
    finally:
        wd.cleanup()


@case("P1-16 改写后完成前中断：重跑不得 completed 无事件，须 INCOMPLETE_JOB 或安全恢复")
def test_p1_incomplete_job_rerun():
    wd = WorkDir("p1-incomplete")
    try:
        fx, job_path, job = _completed_job(wd)
        # 模拟在「底稿已改写、附件已复制」之后、写完成事件之前崩溃：
        # 从 auditlog 删除归档完成事件，result 置回 running
        kept = [ln for ln in audit_raw_lines(wd.project)
                if json.loads(ln).get("action") != "归档完成"]
        with open(audit_path(wd.project), "w", encoding="utf-8") as f:
            f.write("\n".join(kept) + "\n")
        with open(result_file(wd.project, job["job_id"]), "w", encoding="utf-8") as f:
            json.dump({"job_id": job["job_id"], "status": "running"}, f)
        res = run_job(wd.project, job_path)
        blob = json.dumps(res, ensure_ascii=False) if isinstance(res, dict) else str(res)
        status = res.get("status") if isinstance(res, dict) else ""
        done = completed_events(wd.project, fx["attachment_id"])
        if "INCOMPLETE_JOB" in blob:
            assert not done, "报 INCOMPLETE_JOB 却写了完成事件"
        else:
            assert status == "completed" and len(done) == 1, \
                ("中断重跑既未报 INCOMPLETE_JOB 也未安全恢复：status=%s，完成事件 %d 条"
                 % (status, len(done)))
            assert done[0].get("job_id") == job["job_id"]
    finally:
        wd.cleanup()


@case("P1-17 completed_projection_stale 重跑：真实重建 ledger（非空 manifest），完成事件不重复")
def test_p1_stale_rerun_rebuilds_ledger():
    wd = WorkDir("p1-stale-rebuild")
    try:
        fx = setup_registered(wd)
        job_path, job = make_job(wd.project,
                                 "17171717-1717-4171-8171-171717171717",
                                 [fx["attachment_id"]])
        with _Inject("rf_ledger_register", _boom("注入：ledger 更新失败")):
            res = run_job(wd.project, job_path)
            assert isinstance(res, dict) and \
                res.get("status") == "completed_projection_stale", \
                "前置 stale 场景未成立: %s" % (res,)
        res2 = run_job(wd.project, job_path)
        assert isinstance(res2, dict), "stale 重跑未返回 result"
        assert os.path.isfile(ledger_path(wd.project)), "stale 重跑未重建 ledger"
        with open(ledger_path(wd.project), encoding="utf-8") as f:
            text = f.read()
        assert ("a.pdf" in text) or (fx["attachment_id"] in text), \
            "重建的 ledger 是空 manifest（不含附件条目）: %s" % text[:200]
        assert len(completed_events(wd.project, fx["attachment_id"])) == 1, \
            "stale 重跑重复写了完成事件"
    finally:
        wd.cleanup()


@case("P1-18 不同 ID 同 hash 同底稿：必须各自不同 arch，不得合并")
def test_p1_same_hash_distinct_arch():
    wd = WorkDir("p1-distinct-arch")
    try:
        need_api("rf_audit_append", "rf_job_run")
        content = b"identical-bytes"
        src1 = write_file(os.path.join(wd.sources, "s1", "same.pdf"), content)
        src2 = write_file(os.path.join(wd.sources, "s2", "same.pdf"), content)
        doc = make_xlsx(os.path.join(wd.project, "doc.xlsx"),
                        [("Sheet1", [("A1", "rId1", src1, "same.pdf"),
                                     ("A2", "rId2", src2, "same.pdf")])])
        aid1 = "18181818-1818-4181-8181-181818181811"
        aid2 = "18181818-1818-4181-8181-181818181812"
        append_register(wd.project, aid1, src1, arch="same.pdf",
                        cell="doc.xlsx!Sheet1!A1")
        append_register(wd.project, aid2, src2, arch="same.pdf",
                        cell="doc.xlsx!Sheet1!A2")
        job_path, _j = make_job(wd.project,
                                "18181818-1818-4181-8181-181818181800",
                                [aid1, aid2])
        res = run_job(wd.project, job_path)
        assert isinstance(res, dict) and res.get("status") == "completed", \
            "job 未完成: %s" % (res,)
        targets = read_rels_targets(doc, "xl/worksheets/_rels/sheet1.xml.rels")
        t1 = resolve_target(targets.get("rId1", ""), wd.project)
        t2 = resolve_target(targets.get("rId2", ""), wd.project)
        assert t1 and t2, "链接未解析到副本"
        assert os.path.normcase(t1) != os.path.normcase(t2), \
            "不同 ID 共享了同一个 arch: %s" % t1
        assert sha256_file(t1) == sha256_file(t2) == sha256_file(src1), \
            "副本内容不符"
        assert len(completed_events(wd.project, aid1)) == 1
        assert len(completed_events(wd.project, aid2)) == 1
    finally:
        wd.cleanup()


@case("P1-19 预检后第三方改变父 ver/hash：提交 PARENT_CHANGED 且零写")
def test_p1_parent_changed():
    wd = WorkDir("p1-parent-changed")
    try:
        need_api("rf_audit_append", "rf_job_run")
        fx = setup_registered(wd)
        job_path, _j = make_job(wd.project,
                                "19191919-1919-4191-8191-191919191919",
                                [fx["attachment_id"]])
        real_append = RF.rf_audit_append
        real_copy = RF.rf_copy_files
        tampered = {"done": False}

        def copy_and_tamper(plan):
            # 预检已过、提交未至：第三方给同一 ID 写了新版本（父版本变化）
            if not tampered["done"]:
                tampered["done"] = True
                real_append(str(wd.project), {
                    "action": "源文件内容已更新",
                    "attachment_id": fx["attachment_id"], "job_id": "",
                    "ver": 2, "arch": "a.pdf", "arch_text": "a.pdf",
                    "src": fx["src"], "cell": "", "display": "",
                    "new": "cc" * 32})
            return real_copy(plan)

        with _Inject("rf_copy_files", copy_and_tamper):
            try:
                res = run_job(wd.project, job_path)
            except Exception as exc:
                res = {"status": "raised", "error": str(exc)}
        blob = json.dumps(res, ensure_ascii=False, default=str)
        assert "PARENT_CHANGED" in blob, \
            "父版本变化未报 PARENT_CHANGED: %s" % blob[:300]
        assert not completed_events(wd.project, fx["attachment_id"]), \
            "父版本变化却写了归档完成"
    finally:
        wd.cleanup()


@case("P1-20 恢复备份失败/删除副本失败：必须 RECOVERY_FAILED，不得宣称 rolled_back")
def test_p1_recovery_failed():
    wd = WorkDir("p1-recovery-fail")
    try:
        fx = setup_registered(wd)
        job_path, job = make_job(wd.project,
                                 "20202020-2020-4202-8202-202020202020",
                                 [fx["attachment_id"]])
        # 场景一：底稿替换失败，且恢复（同一替换通道）也失败
        with _Inject("rf_replace_with_retry", _boom("注入：替换与恢复均失败")):
            try:
                res = run_job(wd.project, job_path)
            except Exception as exc:
                res = {"status": "raised", "error": str(exc)}
        blob = json.dumps(res, ensure_ascii=False, default=str)
        rf_path = result_file(wd.project, job["job_id"])
        if os.path.isfile(rf_path):
            with open(rf_path, encoding="utf-8") as f:
                blob += f.read()
        assert "RECOVERY_FAILED" in blob, \
            "恢复失败未报 RECOVERY_FAILED: %s" % blob[:300]
        assert "rolled_back" not in blob.lower(), \
            "恢复失败却宣称 rolled_back"
        assert not completed_events(wd.project, fx["attachment_id"]), \
            "恢复失败场景出现完成事件"
    finally:
        wd.cleanup()


def make_formula_xlsx(path, src, disp="a.pdf"):
    """单元格内 HYPERLINK() 公式链接（kind=formula），无 rels 关系。"""
    rows = ('<row r="1"><c r="A1"><f>HYPERLINK(&quot;%s&quot;,&quot;%s&quot;)</f>'
            '<v>%s</v></c></row>' % (xml_escape(src), xml_escape(disp),
                                     xml_escape(disp)))
    parts = {
        "[Content_Types].xml": _CT.format(overrides=(
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType='
            '"application/vnd.openxmlformats-officedocument.spreadsheetml.'
            'worksheet+xml"/>')),
        "_rels/.rels": _ROOT_RELS,
        "xl/workbook.xml": _WB.format(sheets='<sheet name="Sheet1" sheetId="1" r:id="rId1"/>'),
        "xl/_rels/workbook.xml.rels": _WB_RELS.format(rels=(
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/'
            'officeDocument/2006/relationships/worksheet" '
            'Target="worksheets/sheet1.xml"/>')),
        "xl/worksheets/sheet1.xml": _SHEET.format(rows=rows, hyperlinks=""),
    }
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, text in parts.items():
            z.writestr(name, text)
    return path


@case("P1-21 formula/field 链接：明确 LINK_KIND_UNSUPPORTED，不得改写")
def test_p1_formula_unsupported():
    wd = WorkDir("p1-formula")
    try:
        need_api("rf_audit_append", "rf_job_run")
        src = write_file(os.path.join(wd.sources, "a.pdf"), b"formula-src")
        doc = make_formula_xlsx(os.path.join(wd.project, "doc.xlsx"), src)
        doc_before = sha256_file(doc)
        aid = "21212121-2121-4121-8121-212121212121"
        append_register(wd.project, aid, src, arch="a.pdf",
                        cell="doc.xlsx!Sheet1!A1")
        before_audit = audit_bytes(wd.project)
        job_path, _j = make_job(wd.project,
                                "21212121-2121-4121-8121-212121212100", [aid])
        res = run_job(wd.project, job_path)
        blob = json.dumps(res, ensure_ascii=False) if isinstance(res, dict) else str(res)
        rf_path = result_file(wd.project, "21212121-2121-4121-8121-212121212100")
        if os.path.isfile(rf_path):
            with open(rf_path, encoding="utf-8") as f:
                blob += f.read()
        assert "LINK_KIND_UNSUPPORTED" in blob, \
            "formula 链接未报 LINK_KIND_UNSUPPORTED: %s" % blob[:300]
        assert sha256_file(doc) == doc_before, "formula 底稿被改写"
        assert not completed_events(wd.project, aid), "formula 场景出现完成事件"
        assert audit_bytes(wd.project) == before_audit, "formula 场景写了日志"
    finally:
        wd.cleanup()


def legacy_line(**kw):
    rec = {k: "" for k in AUDIT_FIELDS_LEGACY}
    rec.update(kw)
    return json.dumps(rec, ensure_ascii=False)


@case("P1-22 legacy 规则用 rec.arch：→链取末名/去尾注/小写/保留Windows相对子路径；与 arch_text 无关；歧义失败关闭")
def test_p1_legacy_arch_normalization():
    wd = WorkDir("p1-legacy-rules")
    try:
        need_api("rf_audit_load")
        os.makedirs(os.path.dirname(audit_path(wd.project)), exist_ok=True)
        lines = [
            # 大小写 + 子路径 + 尾注：规范化后应是 legacy:sub\old.pdf
            # （保留相对子路径，仅小写化并去（…）尾注，不取 basename）
            legacy_line(at="2026-01-01T00:00:00", action="归集", ver=1,
                        arch="Sub\\Old.PDF（扫描件）", arch_text="Sub\\Old.PDF（扫描件）",
                        new="aa" * 32),
            # → 链取末名；arch_text 故意给干扰值，必须用 rec.arch
            legacy_line(at="2026-01-02T00:00:00", action="改名归档附件", ver=1,
                        arch="a.pdf → B.pdf", arch_text="显示名甲 → 显示名乙",
                        new="bb" * 32),
        ]
        with open(audit_path(wd.project), "w", encoding="utf-8") as f:
            f.write("\n".join(lines) + "\n")
        loaded = RF.rf_audit_load(str(wd.project))
        ids = sorted(r.get("attachment_id", "") for r in loaded)
        assert ids == ["legacy:b.pdf", "legacy:sub\\old.pdf"], \
            ("legacy 规范化不符（应取 rec.arch：→取末名、去（…）尾注、小写归一、"
             "保留 Windows 相对子路径；不采用 arch_text）: %s" % ids)
        # 歧义：同 arch 两个不同非空 hash 身份 → 失败关闭（读取或写入侧抛错）
        with open(audit_path(wd.project), "a", encoding="utf-8") as f:
            f.write(legacy_line(at="2026-01-03T00:00:00", action="归集", ver=1,
                                arch="b.pdf", new="cc" * 32) + "\n")
        try:
            RF.rf_audit_load(str(wd.project))
            raise AssertionError("同 arch 多身份未失败关闭")
        except AssertionError:
            raise
        except Exception:
            pass
    finally:
        wd.cleanup()


_LOCK_HELPER = r'''
import importlib.util, os, sys
spec = importlib.util.spec_from_file_location("rf_lock_helper", sys.argv[1])
rf = importlib.util.module_from_spec(spec)
spec.loader.exec_module(rf)
history, stale_token = sys.argv[2], sys.argv[3]
token = rf.rf_sync_lock_acquire(history, timeout=1)
print("ACQ:" + (token or "NONE"))
print("REL:" + str(rf.rf_sync_lock_release(history, stale_token)))
print("EXISTS:" + str(os.path.isfile(os.path.join(history, "RFsync.lock"))))
'''


def _make_stale_lock(history, token="stale-owner", age=120):
    """手工造一个超过 60 秒的陈旧锁。"""
    os.makedirs(history, exist_ok=True)
    lock = os.path.join(history, "RFsync.lock")
    with open(lock, "w", encoding="utf-8") as f:
        f.write("%s\n%d\n%d\n" % (token, os.getpid(), int(__import__("time").time()) - age))
    old = __import__("time").time() - age
    os.utime(lock, (old, old))
    return lock


@case("P1-23 并发打破同一陈旧锁：只有一方持锁；旧owner释放不删新锁；跨进程互删/丢行禁止")
def test_p1_stale_lock_break_race():
    import threading
    wd = WorkDir("p1-stale-lock")
    try:
        need_api("rf_sync_lock_acquire", "rf_sync_lock_release")
        history = os.path.join(wd.project, "附件", "_history")
        lock = _make_stale_lock(history)
        # 两线程同时打破同一陈旧锁：恰好一方持锁
        barrier = threading.Barrier(2)
        tokens, errs = [], []

        def racer():
            barrier.wait(10)
            try:
                t = RF.rf_sync_lock_acquire(history, timeout=2)
                if t:
                    tokens.append(t)
            except Exception as exc:
                errs.append(exc)

        threads = [threading.Thread(target=racer) for _ in range(2)]
        for t in threads:
            t.start()
        for t in threads:
            t.join(30)
        assert not errs, "取锁抛异常: %s" % (errs[:1],)
        assert len(tokens) == 1, "陈旧锁竞争应恰好一方持锁，实际 %d 方" % len(tokens)
        winner = tokens[0]
        # 旧 owner（陈旧锁 token）释放：不得删掉新持锁人的锁
        assert RF.rf_sync_lock_release(history, "stale-owner") is False, \
            "旧 owner token 释放返回成功"
        assert os.path.isfile(lock), "旧 owner 释放删掉了新锁"
        # 跨进程：另一进程取锁必须失败，且其旧 token 释放同样不删锁
        helper = write_file(os.path.join(wd.root, "lock_helper.py"), _LOCK_HELPER)
        module_path = RF.__spec__.origin if getattr(RF, "__spec__", None) else ""
        proc = __import__("subprocess").run(
            [sys.executable, helper, module_path, history, "stale-owner"],
            capture_output=True, text=True, timeout=60)
        out = proc.stdout or ""
        assert "ACQ:NONE" in out, "持锁期间另一进程仍取到锁: %s" % out
        assert "REL:False" in out, "另一进程用旧 token 释放成功: %s" % out
        assert "EXISTS:True" in out, "另一进程把新锁删掉了: %s" % out
        # 胜方释放后才可取
        assert RF.rf_sync_lock_release(history, winner) is True, "持锁方释放失败"
        assert not os.path.isfile(lock), "持锁方释放后锁文件仍在"
        # 锁竞争期间审计追加不丢行（锁内提交路径）
        need_api("rf_audit_append")
        src = write_file(os.path.join(wd.sources, "a.pdf"), b"lock-race")
        _make_stale_lock(history)
        barrier2 = threading.Barrier(2)
        errs2 = []

        def appender(n):
            barrier2.wait(10)
            try:
                RF.rf_audit_append(str(wd.project), {
                    "action": "登记引用",
                    "attachment_id": "23232323-2323-4323-8323-23232323232%d" % n,
                    "job_id": "", "ver": 1, "arch": "l%d.pdf" % n,
                    "arch_text": "l%d.pdf" % n, "src": src,
                    "cell": "", "display": "", "new": sha256_file(src)})
            except Exception as exc:
                errs2.append(exc)

        threads = [threading.Thread(target=appender, args=(n,)) for n in (1, 2)]
        for t in threads:
            t.start()
        for t in threads:
            t.join(30)
        assert not errs2, "陈旧锁下并发追加抛异常: %s" % (errs2[:1],)
        assert len(audit_records(wd.project)) == 2, \
            "陈旧锁竞争丢行: %d" % len(audit_records(wd.project))
    finally:
        wd.cleanup()


@case("P1-24 legacy 收养与多箭头：无ID行被新ID收养、多箭头取末段、arch≠arch_text、歧义链失败关闭")
def test_p1_legacy_adoption_and_chains():
    wd = WorkDir("p1-legacy-adopt")
    try:
        need_api("rf_audit_load", "rf_audit_append")
        src = write_file(os.path.join(wd.sources, "scan.pdf"), b"adopted")
        digest = sha256_file(src)
        os.makedirs(os.path.dirname(audit_path(wd.project)), exist_ok=True)
        # 无 ID 旧行 + 同 arch 同 hash 的新 ID 行：旧行应被新 ID 收养，不另立 legacy 身份
        with open(audit_path(wd.project), "w", encoding="utf-8") as f:
            f.write(legacy_line(at="2026-01-01T00:00:00", action="归集", ver=1,
                                arch="scan.pdf", arch_text="scan.pdf",
                                new=digest) + "\n")
        aid = "24242424-2424-4242-8242-242424242424"
        append_register(wd.project, aid, src, arch="scan.pdf")
        loaded = RF.rf_audit_load(str(wd.project))
        scan_ids = {r.get("attachment_id") for r in loaded
                    if "scan.pdf" in str(r.get("arch", ""))}
        assert scan_ids == {aid}, \
            "无ID旧行未被新ID收养（出现并行 legacy 身份或冲突）: %s" % scan_ids
        # 多箭头取末段（arch≠arch_text，干扰值不采用）
        wd2 = WorkDir("p1-multi-arrow")
        try:
            os.makedirs(os.path.dirname(audit_path(wd2.project)), exist_ok=True)
            with open(audit_path(wd2.project), "w", encoding="utf-8") as f:
                f.write(legacy_line(at="2026-01-01T00:00:00", action="改名归档附件",
                                    ver=1, arch="a.pdf → b.pdf → C.pdf（终稿）",
                                    arch_text="显示甲 → 显示乙",
                                    new="dd" * 32) + "\n")
            loaded2 = RF.rf_audit_load(str(wd2.project))
            assert [r.get("attachment_id") for r in loaded2] == ["legacy:c.pdf"], \
                "多箭头未取末段或未去尾注: %s" % [r.get("attachment_id") for r in loaded2]
            # 歧义改名链：两条不同来源链指向同一末名、hash 不同 → 失败关闭
            with open(audit_path(wd2.project), "a", encoding="utf-8") as f:
                f.write(legacy_line(at="2026-01-02T00:00:00", action="改名归档附件",
                                    ver=1, arch="z.pdf → c.pdf",
                                    new="ee" * 32) + "\n")
            try:
                RF.rf_audit_load(str(wd2.project))
                raise AssertionError("歧义改名链未失败关闭")
            except AssertionError:
                raise
            except Exception:
                pass
        finally:
            wd2.cleanup()
    finally:
        wd.cleanup()


@case("P1-25 stale 恢复后 ledger 完整：docs/items/refs/src/arch/hash/attachment_id 齐全")
def test_p1_stale_ledger_full_content():
    wd = WorkDir("p1-stale-full")
    try:
        fx = setup_registered(wd)
        job_path, _j = make_job(wd.project,
                                "25252525-2525-4252-8252-252525252525",
                                [fx["attachment_id"]])
        with _Inject("rf_ledger_register", _boom("注入：ledger 更新失败")):
            res = run_job(wd.project, job_path)
            assert isinstance(res, dict) and \
                res.get("status") == "completed_projection_stale", \
                "前置 stale 场景未成立: %s" % (res,)
        run_job(wd.project, job_path)
        assert os.path.isfile(ledger_path(wd.project)), "stale 恢复未重建 ledger"
        with open(ledger_path(wd.project), encoding="utf-8") as f:
            data = json.load(f)
        text = json.dumps(data, ensure_ascii=False)
        archived = os.path.join(wd.project, "附件", "a.pdf")
        checks = {
            "arch": "a.pdf" in text,
            "src": os.path.basename(fx["src"]) in text,
            "hash": sha256_file(archived) in text or sha256_file(fx["src"]) in text,
            "attachment_id": fx["attachment_id"] in text,
            "docs 引用底稿": "doc.xlsx" in text,
        }
        missing = [k for k, ok in checks.items() if not ok]
        assert not missing, "重建 ledger 缺字段内容: %s；实际 %s" % (missing, text[:300])
        items = data.get("items") or []
        assert items, "重建 ledger 无 items 条目（空 manifest）"
        item = [it for it in items if "a.pdf" in str(it.get("arch", ""))]
        assert item, "items 中无 a.pdf 条目"
        assert item[0].get("hash") or item[0].get("attachment_id"), \
            "items 条目缺 hash/attachment_id: %s" % (item[0],)
        assert len(completed_events(wd.project, fx["attachment_id"])) == 1, \
            "stale 恢复重复完成事件"
    finally:
        wd.cleanup()


@case("P1-26 登记后已有后续版本的旧 job：启动即拒绝（非提交前竞争），零写")
def test_p1_stale_job_rejected():
    wd = WorkDir("p1-stale-job")
    try:
        need_api("rf_audit_append", "rf_job_run")
        fx = setup_registered(wd)
        # job 在 ver=1 时创建；随后第三方登记了 ver=2（先于任何 job 运行）
        job_path, _j = make_job(wd.project,
                                "26262626-2626-4262-8262-262626262626",
                                [fx["attachment_id"]])
        RF.rf_audit_append(str(wd.project), {
            "action": "源文件内容已更新", "attachment_id": fx["attachment_id"],
            "job_id": "", "ver": 2, "arch": "a.pdf", "arch_text": "a.pdf",
            "src": fx["src"], "cell": "", "display": "", "new": "dd" * 32})
        before_audit = audit_bytes(wd.project)
        before_tree = attach_tree(wd.project)
        try:
            res = run_job(wd.project, job_path)
        except Exception as exc:
            res = {"status": "raised", "error": str(exc)}
        blob = json.dumps(res, ensure_ascii=False, default=str)
        rf_path = result_file(wd.project, "26262626-2626-4262-8262-262626262626")
        if os.path.isfile(rf_path):
            with open(rf_path, encoding="utf-8") as f:
                blob += f.read()
        assert ("PARENT_CHANGED" in blob) or ("STALE_JOB" in blob), \
            "过期 job 未以 PARENT_CHANGED/STALE_JOB 拒绝: %s" % blob[:300]
        assert not completed_events(wd.project, fx["attachment_id"]), \
            "过期 job 写了完成事件"
        assert_zero_write(wd, before_audit, before_tree, "过期 job")
    finally:
        wd.cleanup()


@case("P1-27 %USERPROFILE% 可移植 src 正确索引；同 src 多身份失败关闭")
def test_p1_portable_src_and_multi_identity():
    wd = WorkDir("p1-portable")
    saved_up = os.environ.get("USERPROFILE")
    try:
        need_api("rf_audit_append", "rf_job_run")
        # 进程内临时把 USERPROFILE 指到工作区，避免触碰真实用户目录
        os.environ["USERPROFILE"] = wd.root
        sub = os.path.join(wd.root, "Docs")
        src = write_file(os.path.join(sub, "a.pdf"), b"portable-src")
        portable = "%USERPROFILE%" + os.sep + os.path.join("Docs", "a.pdf")
        doc = make_xlsx(os.path.join(wd.project, "doc.xlsx"),
                        [("Sheet1", [("A1", "rId1", portable, "a.pdf")])])
        aid = "27272727-2727-4272-8272-272727272727"
        reg = append_register(wd.project, aid, src, arch="a.pdf",
                              cell="doc.xlsx!Sheet1!A1")
        job_path, _j = make_job(wd.project,
                                "27272727-2727-4272-8272-272727272700", [aid])
        res = run_job(wd.project, job_path)
        assert isinstance(res, dict) and res.get("status") == "completed", \
            "%%USERPROFILE%% 可移植 src 未正确索引/完成: %s" % (res,)
        targets = read_rels_targets(doc, "xl/worksheets/_rels/sheet1.xml.rels")
        local = resolve_target(targets.get("rId1", ""), wd.project)
        archived = os.path.join(wd.project, "附件", "a.pdf")
        assert os.path.normcase(os.path.normpath(local)) == \
               os.path.normcase(os.path.normpath(archived)), \
            "可移植 src 改写后 Target 未指向归档副本: %s" % local
        assert sha256_file(archived) == sha256_file(src), "归档副本 hash 不符"
        assert reg.get("new") == sha256_file(src), "登记 hash 与源不符"
        # 同 src 多身份：另一个 ID 登记同一路径同源文件 → 失败关闭
        before_audit = audit_bytes(wd.project)
        before_tree = attach_tree(wd.project)
        aid2 = "27272727-2727-4272-8272-272727272728"
        try:
            append_register(wd.project, aid2, src, arch="a2.pdf")
        except Exception:
            pass
        job2, _ = make_job(wd.project,
                           "27272727-2727-4272-8272-272727272701", [aid2])
        try:
            res2 = run_job(wd.project, job2)
            assert not (isinstance(res2, dict)
                        and res2.get("status") == "completed"), \
                "同 src 多身份 job 不得完成"
        except Exception:
            pass
        assert not completed_events(wd.project, aid2), "同 src 多身份出现完成事件"
        assert_zero_write(wd, before_audit, before_tree, "同 src 多身份")
    finally:
        if saved_up is None:
            os.environ.pop("USERPROFILE", None)
        else:
            os.environ["USERPROFILE"] = saved_up
        wd.cleanup()


# ================================================================ Attempt 2
# oracle 复核补充用例（P2-*）。


def _two_identity_rename_fixture(wd, with_ledger=True):
    """两个身份（不同 src/hash）各自归档完成。返回 [(aid, src, arch, doc), ...]。"""
    out = []
    for i, (src_name, content, doc_name) in enumerate(
            (("a.pdf", b"rename-A", "docA.xlsx"),
             ("b.pdf", b"rename-B", "docB.xlsx")), 1):
        aid = "31313131-3131-4131-8131-31313131313%d" % i
        src = write_file(os.path.join(wd.sources, src_name), content)
        doc = make_xlsx(os.path.join(wd.project, doc_name),
                        [("Sheet1", [("A1", "rId1", src, src_name)])])
        append_register(wd.project, aid, src, arch=src_name,
                        cell="%s!Sheet1!A1" % doc_name)
        out.append((aid, src, src_name, doc))
    job_path, _j = make_job(wd.project,
                            "31313131-3131-4131-8131-313131313100",
                            [x[0] for x in out])
    res = run_job(wd.project, job_path)
    assert isinstance(res, dict) and res.get("status") == "completed", \
        "夹具 job 未完成: %s" % (res,)
    if not with_ledger and os.path.isfile(ledger_path(wd.project)):
        os.remove(ledger_path(wd.project))
    return out


@case("P2-1 两附件一起改名：事件逐身份/src正确；第二条事件追加失败不留部分事件、恢复无ledger不残留")
def test_p2_rename_two_identities():
    wd = WorkDir("p2-rename-two")
    try:
        need_api("rf_rename_archived", "rf_audit_append")
        items = _two_identity_rename_fixture(wd)
        new_names = {items[0][2]: "one.pdf", items[1][2]: "two.pdf"}
        rename_rows = [{
            "fname": os.path.basename(doc), "doc_path": doc,
            "row": {"attach": arch, "display": arch,
                    "sheet": "Sheet1", "cell": "A1",
                    "src": "%s!Sheet1!A1" % os.path.basename(doc)},
            "new_name": new_names[arch]} for aid, src, arch, doc in items]
        RF.rf_rename_archived(str(wd.project), rename_rows)
        # 逐身份核对：每个改名事件的 attachment_id 与 src 对应各自身份
        for aid, src, arch, doc in items:
            events = _rename_event(wd, aid)
            assert len(events) == 1, "%s 改名事件数 %d" % (aid, len(events))
            ev = events[0]
            assert os.path.basename(str(ev.get("src", ""))) == os.path.basename(src) \
                or str(ev.get("src", "")) == "", \
                "改名事件 src 串身份: %s（应为 %s）" % (ev.get("src"), src)
            assert new_names[arch] in str(ev.get("arch", "")) + str(ev.get("arch_text", "")), \
                "改名事件缺新名: %s" % (ev,)
            assert int(ev.get("ver", 0)) == 1, "改名虚增 ver"
        assert len(_rename_event(wd, "")) == 0 or True  # 占位：无跨身份事件在下面核对
        all_renames = [r for r in audit_records(wd.project)
                       if r.get("action") == "改名归档附件"]
        assert len(all_renames) == 2, "改名事件总数应为 2: %d" % len(all_renames)
        assert {r.get("attachment_id") for r in all_renames} == {x[0] for x in items}, \
            "改名事件身份集合错误"

        # 失败注入：原无 ledger；第二条改名审计追加失败 → 不留部分事件、恢复为无 ledger、不残留新文件
        wd2 = WorkDir("p2-rename-two-fail")
        try:
            items2 = _two_identity_rename_fixture(wd2, with_ledger=False)
            assert not os.path.isfile(ledger_path(wd2.project)), "前置：应无 ledger"
            audit_before = audit_bytes(wd2.project)
            real_append = RF.rf_audit_append
            calls = {"n": 0}

            def fail_second(folder, rec, *a, **kw):
                if (rec or {}).get("action") == "改名归档附件":
                    calls["n"] += 1
                    if calls["n"] == 2:
                        raise OSError("注入：第二条改名审计追加失败")
                return real_append(folder, rec, *a, **kw)

            rename_rows2 = [{
                "fname": os.path.basename(doc), "doc_path": doc,
                "row": {"attach": arch, "display": arch,
                        "sheet": "Sheet1", "cell": "A1",
                        "src": "%s!Sheet1!A1" % os.path.basename(doc)},
                "new_name": "one.pdf" if arch == "a.pdf" else "two.pdf"}
                for aid, src, arch, doc in items2]
            with _Inject("rf_audit_append", fail_second):
                try:
                    RF.rf_rename_archived(str(wd2.project), rename_rows2)
                except Exception:
                    pass
            assert not _rename_event(wd2, items2[0][0]) and \
                   not _rename_event(wd2, items2[1][0]), \
                "第二条事件失败却留下部分改名事件"
            assert audit_bytes(wd2.project) == audit_before, "失败后 auditlog 未恢复"
            for aid, src, arch, doc in items2:
                assert os.path.isfile(os.path.join(wd2.project, "附件", arch)), \
                    "旧附件名未恢复: %s" % arch
                new_name = "one.pdf" if arch == "a.pdf" else "two.pdf"
                assert not os.path.isfile(os.path.join(wd2.project, "附件", new_name)), \
                    "残留新名文件: %s" % new_name
            assert not os.path.isfile(ledger_path(wd2.project)), \
                "原无 ledger，失败后残留新 ledger"
        finally:
            wd2.cleanup()
    finally:
        wd.cleanup()


@case("P2-2 job 预期两个 ID 但只有一个完成事件：重跑不得 completed，且不重复已完成事件")
def test_p2_partial_completion_rerun():
    wd = WorkDir("p2-partial-done")
    try:
        need_api("rf_audit_append", "rf_job_run")
        ids, _docs, _regs = _two_file_fixture(wd)
        job_path, job = make_job(wd.project,
                                 "32323232-3232-4232-8232-323232323232", ids)
        res = run_job(wd.project, job_path)
        assert isinstance(res, dict) and res.get("status") == "completed"
        # 抹掉第二个 ID 的完成事件，模拟「预期两个 ID 但只一个完成」
        kept = []
        for ln in audit_raw_lines(wd.project):
            rec = json.loads(ln)
            if rec.get("action") == "归档完成" and \
                    rec.get("attachment_id") == ids[1]:
                continue
            kept.append(ln)
        with open(audit_path(wd.project), "w", encoding="utf-8") as f:
            f.write("\n".join(kept) + "\n")
        assert len(completed_events(wd.project, ids[0])) == 1
        assert len(completed_events(wd.project, ids[1])) == 0
        res2 = run_job(wd.project, job_path)
        status = res2.get("status") if isinstance(res2, dict) else ""
        assert status != "completed", \
            "缺一个完成事件的重跑不得报 completed: %s" % (res2,)
        blob = json.dumps(res2, ensure_ascii=False) if isinstance(res2, dict) else str(res2)
        assert "INCOMPLETE" in blob.upper() or "RECOVERY_FAILED" in blob, \
            "重跑未给出 INCOMPLETE/恢复失败语义: %s" % blob[:300]
        assert len(completed_events(wd.project, ids[0])) == 1, \
            "已完成 ID 被重复写完成事件"
    finally:
        wd.cleanup()


@case("P2-3 投影重建：同 ID 多 cell/refs 与子目录附件全保留，取最新 arch/hash")
def test_p2_rebuild_preserves_refs():
    wd = WorkDir("p2-rebuild-refs")
    try:
        need_api("rf_audit_append", "rf_ledger_rebuild_from_audit")
        src1 = write_file(os.path.join(wd.sources, "a.pdf"), b"rebuild-A")
        aid1 = "33333333-3333-4333-8333-333333333331"
        # 同 ID 在两条底稿/两个单元格被引用
        append_register(wd.project, aid1, src1, arch="a.pdf",
                        cell="doc1.xlsx!Sheet1!A1")
        RF.rf_audit_append(str(wd.project), {
            "action": "登记引用", "attachment_id": aid1, "job_id": "",
            "ver": 1, "arch": "a.pdf", "arch_text": "a.pdf",
            "src": src1, "cell": "doc2.xlsx!Sheet2!B2",
            "display": "a.pdf", "new": sha256_file(src1)})
        # 子目录附件
        src2 = write_file(os.path.join(wd.sources, "c.pdf"), b"rebuild-C")
        aid2 = "33333333-3333-4333-8333-333333333332"
        append_register(wd.project, aid2, src2, arch="sub\\c.pdf",
                        cell="doc1.xlsx!Sheet1!C3")
        # 无 ledger，直接从 auditlog 重建投影
        assert not os.path.isfile(ledger_path(wd.project))
        RF.rf_ledger_rebuild_from_audit(str(wd.project))
        assert os.path.isfile(ledger_path(wd.project)), "重建未生成 ledger"
        with open(ledger_path(wd.project), encoding="utf-8") as f:
            text = f.read()
        data = json.loads(text)
        items = data.get("items") or []
        it1 = [it for it in items if it.get("attachment_id") == aid1]
        assert it1, "重建缺 aid1 条目"
        blob1 = json.dumps(it1[0], ensure_ascii=False)
        assert "doc1.xlsx" in blob1 and "doc2.xlsx" in blob1, \
            "同 ID 多 cell/refs 未全保留: %s" % blob1[:300]
        assert sha256_file(src1) in blob1, "aid1 最新 hash 缺失"
        it2 = [it for it in items if it.get("attachment_id") == aid2]
        assert it2, "重建缺子目录附件条目"
        assert "sub" in str(it2[0].get("arch", "")) and \
               "c.pdf" in str(it2[0].get("arch", "")), \
            "子目录 arch 未保留: %s" % (it2[0].get("arch"),)
        assert sha256_file(src2) in json.dumps(it2[0]), "aid2 最新 hash 缺失"
    finally:
        wd.cleanup()


def _concurrent_add(wd, marker_arch, marker_id, src):
    """模拟 load 与 save 之间的并发新增登记。"""
    RF.rf_audit_append(str(wd.project), {
        "action": "登记引用", "attachment_id": marker_id, "job_id": "",
        "ver": 1, "arch": marker_arch, "arch_text": marker_arch,
        "src": src, "cell": "docC.xlsx!Sheet1!A1",
        "display": marker_arch, "new": sha256_file(src)})


def _concurrent_ledger_add(real_load, wd, marker_arch, marker_id, src):
    """模拟 load 与 save 之间的并发 ledger 写者：新增一个投影条目。"""
    led = real_load(str(wd.project), strict=True)
    led.setdefault("items", []).append({
        "key": "marker-" + marker_id, "arch": marker_arch,
        "hash": sha256_file(src), "path": src,
        "refs": ["docC.xlsx!Sheet1!A1"], "attachment_id": marker_id,
        "kind": "file", "status": "active"})
    RF.rf_ledger_save(str(wd.project), led)


@case("P2-4 sync/rename/rebuild 在 load 与 save 间并发新增：最终 ledger 不得丢新增（锁内重读）")
def test_p2_ledger_lost_update():
    wd = WorkDir("p2-lost-update")
    try:
        need_api("rf_ledger_sync", "rf_ledger_rebuild_from_audit",
                 "rf_rename_archived", "rf_audit_append")
        src = write_file(os.path.join(wd.sources, "a.pdf"), b"ledger-A")
        marker_src = write_file(os.path.join(wd.sources, "m.pdf"), b"marker-M")
        base_id = "34343434-3434-4343-8343-343434343430"
        append_register(wd.project, base_id, src, arch="a.pdf",
                        cell="doc.xlsx!Sheet1!A1")
        # 先完成一次 job，使 ledger 存在（sync/rename 均有投影可改）
        doc = make_xlsx(os.path.join(wd.project, "doc.xlsx"),
                        [("Sheet1", [("A1", "rId1", src, "a.pdf")])])
        job_path, _j = make_job(wd.project,
                                "34343434-3434-4343-8343-343434343400", [base_id])
        res = run_job(wd.project, job_path)
        assert isinstance(res, dict) and res.get("status") == "completed"
        assert os.path.isfile(ledger_path(wd.project)), "前置：job 后应有 ledger"

        def ledger_text():
            with open(ledger_path(wd.project), encoding="utf-8") as f:
                return f.read()

        def run_with_ledger_race(op_name, op, marker_arch, marker_id):
            """在 rf_ledger_load 返回后、save 前，注入并发 ledger 新增条目。"""
            real_load = RF.rf_ledger_load
            fired = {"done": False}

            def load_then_add(*a, **kw):
                result = real_load(*a, **kw)
                if not fired["done"]:
                    fired["done"] = True
                    _concurrent_ledger_add(real_load, wd, marker_arch,
                                           marker_id, marker_src)
                return result

            with _Inject("rf_ledger_load", load_then_add):
                op()
            assert fired["done"], "%s 未经过 rf_ledger_load（注入点失效）" % op_name
            assert marker_arch in ledger_text() or marker_id in ledger_text(), \
                "%s 的 load/save 之间并发 ledger 新增被覆盖丢失（未锁内重读合并）" % op_name

        # (1) rf_ledger_sync：并发 ledger 新增不得被覆盖
        run_with_ledger_race(
            "rf_ledger_sync",
            lambda: RF.rf_ledger_sync(str(wd.project)),
            "m-sync.pdf", "34343434-3434-4343-8343-343434343431")
        # (2) rf_rename_archived：并发 ledger 新增不得被改名保存覆盖
        run_with_ledger_race(
            "rf_rename_archived",
            lambda: RF.rf_rename_archived(str(wd.project), [{
                "fname": "doc.xlsx", "doc_path": doc,
                "row": {"attach": "a.pdf", "display": "a.pdf",
                        "sheet": "Sheet1", "cell": "A1",
                        "src": "doc.xlsx!Sheet1!A1"},
                "new_name": "b.pdf"}]),
            "m-rename.pdf", "34343434-3434-4343-8343-343434343433")
        # (3) rf_ledger_rebuild_from_audit：并发 auditlog 新增是真相，
        #     投影当轮或下一轮重建必须能补上，不得丢
        real_audit_load = RF.rf_audit_load
        fired = {"done": False}

        def audit_load_then_add(*a, **kw):
            result = real_audit_load(*a, **kw)
            if not fired["done"]:
                fired["done"] = True
                _concurrent_add(wd, "m-rebuild.pdf",
                                "34343434-3434-4343-8343-343434343432", marker_src)
            return result

        with _Inject("rf_audit_load", audit_load_then_add):
            RF.rf_ledger_rebuild_from_audit(str(wd.project))
        assert fired["done"], "rf_ledger_rebuild_from_audit 未经过 rf_audit_load（注入点失效）"
        assert any(r.get("attachment_id") == "34343434-3434-4343-8343-343434343432"
                   for r in audit_records(wd.project)), "并发 auditlog 新增丢失"
        RF.rf_ledger_rebuild_from_audit(str(wd.project))
        assert "m-rebuild.pdf" in ledger_text() or \
               "34343434-3434-4343-8343-343434343432" in ledger_text(), \
            "重建后并发新增的登记未投影进 ledger"
    finally:
        wd.cleanup()


@case("P2-5 lookup 身份只认 rec.arch：arch_text/旧箭头别名不作身份、arch 空跳过；收养需 hash 可接续，歧义拒绝")
def test_p2_lookup_identity_rules():
    wd = WorkDir("p2-lookup")
    try:
        need_api("rf_audit_load", "rf_audit_lookup_id", "rf_audit_append")
        src = write_file(os.path.join(wd.sources, "a.pdf"), b"lookup-A")
        digest = sha256_file(src)
        os.makedirs(os.path.dirname(audit_path(wd.project)), exist_ok=True)
        with open(audit_path(wd.project), "w", encoding="utf-8") as f:
            # arch 与 arch_text 不同：身份只能按 arch
            f.write(legacy_line(at="2026-01-01T00:00:00", action="归集", ver=1,
                                arch="real.pdf",
                                arch_text="alias.pdf → 显示名.pdf",
                                new=digest) + "\n")
            # arch 为空的行：跳过，不产生身份
            f.write(legacy_line(at="2026-01-01T01:00:00", action="归集", ver=1,
                                arch="", arch_text="ghost.pdf",
                                new="ff" * 32) + "\n")
        records = RF.rf_audit_load(str(wd.project))
        # legacy 身份存在于记录中，但 lookup 不返回 legacy ID（新附件不得冒用）
        assert any(r.get("attachment_id") == "legacy:real.pdf" for r in records), \
            "legacy:real.pdf 身份未建立"
        assert RF.rf_audit_lookup_id(records, "real.pdf") == "", \
            "lookup 不得把 legacy ID 当作可接续身份返回"
        assert not RF.rf_audit_lookup_id(records, "alias.pdf"), \
            "arch_text/旧箭头别名被当成身份"
        assert not RF.rf_audit_lookup_id(records, "显示名.pdf"), \
            "arch_text 显示名被当成身份"
        assert not RF.rf_audit_lookup_id(records, "ghost.pdf"), \
            "arch 为空的行产生了身份"
        # 非 legacy 身份：只按 rec.arch 命中，arch_text 别名不命中
        src_real = write_file(os.path.join(wd.sources, "real2.pdf"), b"lookup-B")
        aid_real = "35353535-3535-4353-8353-353535353537"
        RF.rf_audit_append(str(wd.project), {
            "action": "登记引用", "attachment_id": aid_real, "job_id": "",
            "ver": 1, "arch": "real2.pdf",
            "arch_text": "old2.pdf → real2.pdf",
            "src": src_real, "cell": "", "display": "",
            "new": sha256_file(src_real)})
        records = RF.rf_audit_load(str(wd.project))
        assert RF.rf_audit_lookup_id(records, "real2.pdf") == aid_real, \
            "按 rec.arch 查身份失败"
        assert not RF.rf_audit_lookup_id(records, "old2.pdf"), \
            "箭头旧名被当成身份"
        # 收养需内容可接续：同 arch 不同 hash 的新 ID 不得收养旧行 → 失败关闭
        aid = "35353535-3535-4353-8353-353535353535"
        try:
            RF.rf_audit_append(str(wd.project), {
                "action": "登记引用", "attachment_id": aid, "job_id": "",
                "ver": 1, "arch": "real.pdf", "arch_text": "real.pdf",
                "src": src, "cell": "", "display": "", "new": "ab" * 32})
        except Exception:
            pass
        try:
            records2 = RF.rf_audit_load(str(wd.project))
            adopted = [r for r in records2
                       if r.get("attachment_id") == aid
                       and str(r.get("new", "")).lower() == digest]
            assert not adopted, "hash 不可接续的旧行被新 ID 收养"
            # 若写入被接受，则读取侧必须拒绝（歧义失败关闭）
            if any(r.get("attachment_id") == aid for r in records2):
                raise AssertionError("同 arch 异 hash 收养未失败关闭")
        except AssertionError:
            raise
        except Exception:
            pass
        # 同 hash 可接续：收养成功（与 P1-24 呼应，走 lookup 验证）
        wd2 = WorkDir("p2-lookup-ok")
        try:
            src2 = write_file(os.path.join(wd2.sources, "b.pdf"), b"adopt-ok")
            d2 = sha256_file(src2)
            os.makedirs(os.path.dirname(audit_path(wd2.project)), exist_ok=True)
            with open(audit_path(wd2.project), "w", encoding="utf-8") as f:
                f.write(legacy_line(at="2026-01-01T00:00:00", action="归集",
                                    ver=1, arch="b.pdf", arch_text="b.pdf",
                                    new=d2) + "\n")
            aid2 = "35353535-3535-4353-8353-353535353536"
            append_register(wd2.project, aid2, src2, arch="b.pdf")
            recs2 = RF.rf_audit_load(str(wd2.project))
            assert RF.rf_audit_lookup_id(recs2, "b.pdf") == aid2, \
                "同 hash 可接续收养后 lookup 未归到新 ID"
        finally:
            wd2.cleanup()
    finally:
        wd.cleanup()


# ================================================================ M5 进程锁
# 真实进程级锁测试（句柄锁语义）。辅助脚本写到测试临时目录，随 WorkDir 清理。

_LOCK_PROC = r'''
import importlib.util, os, sys, time, hashlib
spec = importlib.util.spec_from_file_location("rf_proc", sys.argv[1])
rf = importlib.util.module_from_spec(spec)
spec.loader.exec_module(rf)
mode = sys.argv[2]

def wait_file(path, timeout=30):
    end = time.time() + timeout
    while time.time() < end:
        if os.path.isfile(path):
            return True
        time.sleep(0.05)
    return False

if mode == "try":
    t = rf.rf_sync_lock_acquire(sys.argv[3], timeout=2)
    print("ACQUIRED:" + (t or "NONE"), flush=True)
elif mode == "stale":
    ok = rf.rf_sync_lock_release(sys.argv[3], sys.argv[4])
    print("REL:" + str(ok), flush=True)
    print("EXISTS:" + str(os.path.isfile(os.path.join(sys.argv[3], "RFsync.lock"))),
          flush=True)
elif mode == "hold":
    history, release_file = sys.argv[3], sys.argv[4]
    stale_file = sys.argv[5] if len(sys.argv) > 5 else ""
    t = rf.rf_sync_lock_acquire(history, timeout=5)
    print("ACQUIRED:" + (t or "NONE"), flush=True)
    if not t:
        sys.exit(0)
    wait_file(release_file)
    print("RELEASED:" + str(rf.rf_sync_lock_release(history, t)), flush=True)
    if stale_file:
        wait_file(stale_file)
        print("RESTALE:" + str(rf.rf_sync_lock_release(history, t)), flush=True)
        print("EXISTS:" + str(os.path.isfile(
            os.path.join(history, "RFsync.lock"))), flush=True)
elif mode == "wait":
    history, release_file = sys.argv[3], sys.argv[4]
    t = rf.rf_sync_lock_acquire(history, timeout=15)
    print("ACQUIRED:" + (t or "NONE"), flush=True)
    if t:
        wait_file(release_file)
        rf.rf_sync_lock_release(history, t)
        print("DONE", flush=True)
elif mode == "append":
    project, src, prefix, count = sys.argv[3], sys.argv[4], sys.argv[5], int(sys.argv[6])
    with open(src, "rb") as f:
        h = hashlib.sha256(f.read()).hexdigest()
    for i in range(count):
        rf.rf_audit_append(project, {
            "action": "登记引用",
            "attachment_id": "%s-%04d" % (prefix, i),
            "job_id": "", "ver": 1,
            "arch": "%s-%d.pdf" % (prefix, i),
            "arch_text": "%s-%d.pdf" % (prefix, i),
            "src": src, "cell": "doc%s.xlsx!Sheet1!A%d" % (prefix, i + 1),
            "display": "", "new": h})
    print("APPENDED:%d" % count, flush=True)
'''


class _Proc:
    """子进程封装：行读取带超时，避免子进程异常时测试挂死。"""

    def __init__(self, args):
        self.p = subprocess.Popen(
            [sys.executable, "-u"] + args,
            stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            text=True, encoding="utf-8", errors="replace")
        self.lines = []
        self._t = threading.Thread(target=self._pump, daemon=True)
        self._t.start()

    def _pump(self):
        for ln in self.p.stdout:
            self.lines.append(ln.rstrip("\n"))

    def wait_line(self, prefix, timeout=30):
        end = time.time() + timeout
        seen = 0
        while time.time() < end:
            for ln in self.lines[seen:]:
                if ln.startswith(prefix):
                    return ln
            seen = len(self.lines)
            time.sleep(0.05)
        raise AssertionError("子进程未在 %ds 内输出 %s*；已有输出: %s"
                             % (timeout, prefix, self.lines))

    def finish(self, timeout=30):
        try:
            self.p.wait(timeout=timeout)
        except subprocess.TimeoutExpired:
            self.p.kill()
            self.p.wait(10)
        return self.lines

    def kill(self):
        self.p.kill()
        try:
            self.p.wait(10)
        except Exception:
            pass


def _rf_origin():
    spec = getattr(RF, "__spec__", None)
    return spec.origin if spec and spec.origin else ""


def _spawn_lock_helper(wd, mode, *args):
    helper = os.path.join(wd.root, "rf_lock_proc.py")
    if not os.path.isfile(helper):
        write_file(helper, _LOCK_PROC)
    return _Proc([helper, _rf_origin(), mode] + [str(a) for a in args])


@case("P3-1 两独立进程打破同一陈旧锁：恰好一方独占成功")
def test_p3_two_process_stale_break():
    wd = WorkDir("p3-stale-race")
    try:
        need_api("rf_sync_lock_acquire", "rf_sync_lock_release")
        history = os.path.join(wd.project, "附件", "_history")
        _make_stale_lock(history)
        a = _spawn_lock_helper(wd, "try", history)
        b = _spawn_lock_helper(wd, "try", history)
        la, lb = a.finish(), b.finish()
        got = [ln for ln in la + lb
               if ln.startswith("ACQUIRED:") and ln != "ACQUIRED:NONE"]
        assert len(got) == 1, \
            "两进程打破同一陈旧锁应恰好一方成功: %s / %s" % (la, lb)
    finally:
        wd.cleanup()


@case("P3-2 强杀持锁进程后：另一方无需强删即可接任")
def test_p3_kill_holder_successor():
    wd = WorkDir("p3-kill-holder")
    try:
        need_api("rf_sync_lock_acquire", "rf_sync_lock_release")
        history = os.path.join(wd.project, "附件", "_history")
        os.makedirs(history, exist_ok=True)
        a = _spawn_lock_helper(wd, "hold", history,
                               os.path.join(wd.root, "never_release"))
        ln = a.wait_line("ACQUIRED:")
        assert ln != "ACQUIRED:NONE", "持锁进程未取到锁"
        a.kill()  # 强杀：句柄随进程死亡释放
        b = _spawn_lock_helper(wd, "try", history)
        lb = b.finish()
        assert any(x.startswith("ACQUIRED:") and x != "ACQUIRED:NONE"
                   for x in lb), \
            "持锁进程被强杀后另一方无法接任（可能要求按 mtime 强抢活锁）: %s" % lb
    finally:
        wd.cleanup()


@case("P3-3 正常释放时有等待者接任：旧 owner 不可能删等待者的新锁")
def test_p3_release_with_waiter():
    wd = WorkDir("p3-waiter")
    try:
        need_api("rf_sync_lock_acquire", "rf_sync_lock_release")
        history = os.path.join(wd.project, "附件", "_history")
        os.makedirs(history, exist_ok=True)
        go_a = os.path.join(wd.root, "go_a")
        go_stale = os.path.join(wd.root, "go_stale")
        go_b = os.path.join(wd.root, "go_b")
        a = _spawn_lock_helper(wd, "hold", history, go_a, go_stale)
        ln = a.wait_line("ACQUIRED:")
        assert ln != "ACQUIRED:NONE"
        b = _spawn_lock_helper(wd, "wait", history, go_b)
        time.sleep(0.5)  # B 已进入等待
        write_file(go_a, b"1")  # A 正常释放
        a.wait_line("RELEASED:True")
        ln_b = b.wait_line("ACQUIRED:", timeout=20)
        assert ln_b != "ACQUIRED:NONE", "等待者未在超时内接任"
        write_file(go_stale, b"1")  # A 用旧 token 再释放
        assert a.wait_line("RESTALE:") == "RESTALE:False", \
            "旧 owner 删除了等待者的新锁"
        assert a.wait_line("EXISTS:") == "EXISTS:True", "新锁被删"
        write_file(go_b, b"1")
        b.wait_line("DONE")
        a.finish()
        b.finish()
    finally:
        wd.cleanup()


@case("P3-4 旧 token 释放新 owner 的锁无效果（第三方进程复核）")
def test_p3_old_token_release_noop():
    wd = WorkDir("p3-old-token")
    try:
        need_api("rf_sync_lock_acquire", "rf_sync_lock_release")
        history = os.path.join(wd.project, "附件", "_history")
        os.makedirs(history, exist_ok=True)
        go_a = os.path.join(wd.root, "go_a")
        go_b = os.path.join(wd.root, "go_b")
        a = _spawn_lock_helper(wd, "hold", history, go_a)
        ln = a.wait_line("ACQUIRED:")
        token_a = ln.split(":", 1)[1]
        write_file(go_a, b"1")
        a.wait_line("RELEASED:True")
        a.finish()
        b = _spawn_lock_helper(wd, "wait", history, go_b)
        ln_b = b.wait_line("ACQUIRED:")
        assert ln_b != "ACQUIRED:NONE"
        # 旧 owner token 从另一进程释放：无效且锁存
        c = _spawn_lock_helper(wd, "stale", history, token_a)
        lc = c.finish()
        assert "REL:False" in lc, "旧 token 释放新 owner 返回成功: %s" % lc
        assert "EXISTS:True" in lc, "旧 token 删掉了新 owner 的锁: %s" % lc
        # 新 owner 仍持锁：第三方取锁必败
        d = _spawn_lock_helper(wd, "try", history)
        ld = d.finish()
        assert "ACQUIRED:NONE" in ld, "旧 token 释放后锁语义被破坏: %s" % ld
        write_file(go_b, b"1")
        b.wait_line("DONE")
        b.finish()
    finally:
        wd.cleanup()


@case("P3-5 句柄锁下双进程并发 auditlog/ledger：不丢行、refs 齐全")
def test_p3_process_concurrent_writes():
    wd = WorkDir("p3-proc-writes")
    try:
        need_api("rf_audit_append", "rf_ledger_rebuild_from_audit")
        src = write_file(os.path.join(wd.sources, "s.pdf"), b"proc-writes")
        n = 10
        a = _spawn_lock_helper(wd, "append", str(wd.project), src, "pa", n)
        b = _spawn_lock_helper(wd, "append", str(wd.project), src, "pb", n)
        la, lb = a.finish(60), b.finish(60)
        assert "APPENDED:%d" % n in la, "进程 A 追加失败: %s" % la
        assert "APPENDED:%d" % n in lb, "进程 B 追加失败: %s" % lb
        lines = audit_raw_lines(wd.project)
        assert len(lines) == 2 * n, \
            "双进程并发丢行：应 %d 实际 %d" % (2 * n, len(lines))
        for ln in lines:
            json.loads(ln)  # 每行独立可解析
        ids = {json.loads(ln)["attachment_id"] for ln in lines}
        assert len(ids) == 2 * n, "双进程产生重复/丢失 attachment_id"
        RF.rf_ledger_rebuild_from_audit(str(wd.project))
        with open(ledger_path(wd.project), encoding="utf-8") as f:
            text = f.read()
        data = json.loads(text)
        assert len(data.get("items") or []) == 2 * n, \
            "ledger 投影丢条目: %d" % len(data.get("items") or [])
        assert "docpa.xlsx" in text and "docpb.xlsx" in text, \
            "refs 丢失一方底稿引用"
    finally:
        wd.cleanup()


# ================================================================ AL 空集合 job
# job.attachment_ids=[] 语义：本任务中全部可唯一识别的登记引用（以 job 创建
# 时点为界，创建后新增登记不被旧 job 误纳）。


@case("P4-1 attachment_ids=[]：首次登记→完成→同job重跑仍completed且不重复完成")
def test_p4_empty_ids_first_and_rerun():
    wd = WorkDir("p4-empty-ids")
    try:
        need_api("rf_audit_append", "rf_job_run")
        fx = setup_registered(wd)
        time.sleep(1.1)  # 登记与 job 创建严格错开秒级时间戳，避免同秒歧义
        job_path, job = make_job(wd.project,
                                 "41414141-4141-4141-8141-414141414141", [])
        res = run_job(wd.project, job_path)
        assert isinstance(res, dict) and res.get("status") == "completed", \
            "空集合 job 首次未完成: %s" % (res,)
        done = completed_events(wd.project, fx["attachment_id"])
        assert len(done) == 1, "空集合 job 应完成唯一登记引用: %d" % len(done)
        assert done[0].get("job_id") == job["job_id"]
        tree_before = attach_tree(wd.project)
        res2 = run_job(wd.project, job_path)
        assert isinstance(res2, dict) and res2.get("status") == "completed", \
            "同 job 重跑未保持 completed: %s" % (res2,)
        assert len(completed_events(wd.project, fx["attachment_id"])) == 1, \
            "重跑重复写完成事件"
        assert attach_tree(wd.project) == tree_before, "重跑重复复制附件"
    finally:
        wd.cleanup()


@case("P4-2 attachment_ids=[] 两个 ID 只一个完成事件：重跑仍 INCOMPLETE，不得 completed")
def test_p4_empty_ids_partial_incomplete():
    wd = WorkDir("p4-empty-partial")
    try:
        need_api("rf_audit_append", "rf_job_run")
        ids, _docs, _regs = _two_file_fixture(wd)
        time.sleep(1.1)  # 登记与 job 创建严格错开秒级时间戳，避免同秒歧义
        job_path, job = make_job(wd.project,
                                 "42424242-4242-4242-8242-424242424242", [])
        res = run_job(wd.project, job_path)
        assert isinstance(res, dict) and res.get("status") == "completed", \
            "空集合 job 首次未完成: %s" % (res,)
        assert len(completed_events(wd.project)) == 2
        # 抹掉一个完成事件，模拟部分完成
        kept = [ln for ln in audit_raw_lines(wd.project)
                if not (json.loads(ln).get("action") == "归档完成"
                        and json.loads(ln).get("attachment_id") == ids[1])]
        with open(audit_path(wd.project), "w", encoding="utf-8") as f:
            f.write("\n".join(kept) + "\n")
        res2 = run_job(wd.project, job_path)
        status = res2.get("status") if isinstance(res2, dict) else ""
        assert status != "completed", \
            "部分完成的空集合 job 重跑不得 completed: %s" % (res2,)
        blob = json.dumps(res2, ensure_ascii=False) if isinstance(res2, dict) else str(res2)
        assert "INCOMPLETE" in blob.upper(), \
            "重跑未报 INCOMPLETE: %s" % blob[:300]
        assert len(completed_events(wd.project, ids[0])) == 1, \
            "已完成 ID 被重复完成"
    finally:
        wd.cleanup()


@case("P4-3 job 创建后新增登记：不得被旧 job 的空集合误纳")
def test_p4_empty_ids_snapshot_boundary():
    wd = WorkDir("p4-empty-snapshot")
    try:
        need_api("rf_audit_append", "rf_job_run")
        fx = setup_registered(wd)
        time.sleep(1.1)  # 登记 → job 创建：严格错开，创建时点可判定
        job_path, job = make_job(wd.project,
                                 "43434343-4343-4343-8343-434343434343", [])
        time.sleep(1.1)  # job 创建 → 新登记：同样严格错开
        src2 = write_file(os.path.join(wd.sources, "late.pdf"), b"late-joiner")
        aid2 = "43434343-4343-4343-8343-434343434344"
        make_xlsx(os.path.join(wd.project, "doc-late.xlsx"),
                  [("Sheet1", [("A1", "rId1", src2, "late.pdf")])])
        append_register(wd.project, aid2, src2, arch="late.pdf",
                        cell="doc-late.xlsx!Sheet1!A1")
        res = run_job(wd.project, job_path)
        assert isinstance(res, dict), "job 未返回 result: %s" % (res,)
        assert len(completed_events(wd.project, fx["attachment_id"])) == 1, \
            "job 创建前的登记未被完成"
        assert not completed_events(wd.project, aid2), \
            "job 创建后新增的登记被旧 job 空集合误纳完成"
        assert not os.path.isfile(os.path.join(wd.project, "附件", "late.pdf")), \
            "误纳的登记被复制进附件夹"
    finally:
        wd.cleanup()


# ================================================================ Attempt 3


@case("P5-1 空快照job（创建时无任何登记）：首次/重跑均不复制不完成；空expected过滤生效")
def test_p5_empty_snapshot_job():
    wd = WorkDir("p5-empty-snapshot")
    try:
        need_api("rf_audit_append", "rf_job_run")
        # job 创建于任何登记之前：快照为空集合
        job_path, job = make_job(wd.project,
                                 "51515151-5151-4151-8151-515151515151", [])
        past = time.time() - 5
        os.utime(job_path, (past, past))
        time.sleep(1.1)
        fx = setup_registered(wd)  # job 创建之后才有的登记
        res = run_job(wd.project, job_path)
        assert isinstance(res, dict), "job 未返回 result: %s" % (res,)
        assert not completed_events(wd.project), \
            "空快照 job 完成了创建后的登记: %s" % (completed_events(wd.project),)
        assert not os.path.isfile(os.path.join(wd.project, "附件", "a.pdf")), \
            "空快照 job 复制了附件（空 expected 未在过滤中生效）"
        res2 = run_job(wd.project, job_path)
        assert isinstance(res2, dict), "重跑未返回 result"
        assert not completed_events(wd.project), "空快照 job 重跑完成登记"
        assert not os.path.isfile(os.path.join(wd.project, "附件", "a.pdf")), \
            "空快照 job 重跑复制附件"
    finally:
        wd.cleanup()


@case("P5-2 同一秒新增登记的快照歧义：SNAPSHOT_AMBIGUOUS/INCOMPLETE 且零写，不得纳入B")
def test_p5_snapshot_ambiguous_same_second():
    wd = WorkDir("p5-snapshot-ambig")
    try:
        need_api("rf_audit_append", "rf_job_run")
        fx = setup_registered(wd)  # ID-A
        job_path, job = make_job(wd.project,
                                 "52525252-5252-4252-8252-525252525252", [])
        src_b = write_file(os.path.join(wd.sources, "b.pdf"), b"same-second-B")
        aid_b = "52525252-5252-4252-8252-525252525253"
        make_xlsx(os.path.join(wd.project, "docB.xlsx"),
                  [("Sheet1", [("A1", "rId1", src_b, "b.pdf")])])
        append_register(wd.project, aid_b, src_b, arch="b.pdf",
                        cell="docB.xlsx!Sheet1!A1")
        # 把 job 创建时点压到与 B 的登记同一秒：实现无法区分先后
        b_rec = [r for r in audit_records(wd.project)
                 if r.get("attachment_id") == aid_b][0]
        b_epoch = time.mktime(time.strptime(b_rec["at"], "%Y-%m-%dT%H:%M:%S"))
        os.utime(job_path, (b_epoch, b_epoch))
        before_audit = audit_bytes(wd.project)
        before_tree = attach_tree(wd.project)
        try:
            res = run_job(wd.project, job_path)
        except Exception as exc:
            res = {"status": "raised", "error": str(exc)}
        blob = json.dumps(res, ensure_ascii=False, default=str)
        rf_path = result_file(wd.project, job["job_id"])
        if os.path.isfile(rf_path):
            with open(rf_path, encoding="utf-8") as f:
                blob += f.read()
        assert ("SNAPSHOT_AMBIGUOUS" in blob) or ("INCOMPLETE" in blob.upper()), \
            "同秒歧义未明确失败: %s" % blob[:300]
        assert not completed_events(wd.project, aid_b), "歧义场景把 B 纳入完成"
        assert_zero_write(wd, before_audit, before_tree, "快照同秒歧义")
    finally:
        wd.cleanup()


@case("P5-3 rename 并发+物理失败：RF未写ledger时并发新增/新建必须保留；已写后审计失败锁内恢复不覆盖并发")
def test_p5_rename_recovery_preserves_concurrent():
    need_api("rf_rename_archived", "rf_audit_append", "rf_audit_load")

    def rename_rows_for(doc, arch, new_name):
        return [{"fname": os.path.basename(doc), "doc_path": doc,
                 "row": {"attach": arch, "display": arch,
                         "sheet": "Sheet1", "cell": "A1",
                         "src": "%s!Sheet1!A1" % os.path.basename(doc)},
                 "new_name": new_name}]

    # (a) RF 从未写 ledger（物理改名即失败）：并发新增必须保留
    wd = WorkDir("p5-rename-a")
    try:
        fx, _jp, _j = _completed_job(wd)
        assert os.path.isfile(ledger_path(wd.project))
        marker_src = write_file(os.path.join(wd.sources, "m.pdf"), b"marker-a")
        real_replace = os.replace
        old_attach = os.path.join(wd.project, "附件", "a.pdf")
        real_load = RF.rf_ledger_load

        def add_then_fail(src, dst, *a, **kw):
            if os.path.normcase(os.path.abspath(str(src))) == \
                    os.path.normcase(os.path.abspath(old_attach)):
                _concurrent_ledger_add(real_load, wd, "m-a.pdf",
                                       "53535353-5353-4353-8353-535353535351",
                                       marker_src)
                raise OSError("注入：附件物理改名失败")
            return real_replace(src, dst, *a, **kw)

        with _InjectAttr(os, "replace", add_then_fail):
            try:
                RF.rf_rename_archived(str(wd.project),
                                      rename_rows_for(fx["doc"], "a.pdf", "one.pdf"))
            except Exception:
                pass
        with open(ledger_path(wd.project), encoding="utf-8") as f:
            text = f.read()
        assert "m-a.pdf" in text, \
            "RF 未写 ledger 却用过早快照回滚，覆盖了并发新增"
        assert os.path.isfile(old_attach), "失败后旧附件名未恢复"
    finally:
        wd.cleanup()

    # (b) 原无 ledger：并发新建的 ledger 不得被恢复删除
    wd = WorkDir("p5-rename-b")
    try:
        fx, _jp, _j = _completed_job(wd)
        os.remove(ledger_path(wd.project))
        marker_src = write_file(os.path.join(wd.sources, "m.pdf"), b"marker-b")
        real_replace = os.replace
        old_attach = os.path.join(wd.project, "附件", "a.pdf")
        real_load = RF.rf_ledger_load

        def create_then_fail(src, dst, *a, **kw):
            if os.path.normcase(os.path.abspath(str(src))) == \
                    os.path.normcase(os.path.abspath(old_attach)):
                _concurrent_ledger_add(real_load, wd, "m-b.pdf",
                                       "53535353-5353-4353-8353-535353535352",
                                       marker_src)
                raise OSError("注入：附件物理改名失败")
            return real_replace(src, dst, *a, **kw)

        with _InjectAttr(os, "replace", create_then_fail):
            try:
                RF.rf_rename_archived(str(wd.project),
                                      rename_rows_for(fx["doc"], "a.pdf", "one.pdf"))
            except Exception:
                pass
        assert os.path.isfile(ledger_path(wd.project)), \
            "并发新建的 ledger 被失败恢复删除"
        with open(ledger_path(wd.project), encoding="utf-8") as f:
            assert "m-b.pdf" in f.read(), "并发新建 ledger 的内容被清空"
    finally:
        wd.cleanup()

    # (c) RF 已写 ledger 后审计追加失败：锁内恢复提交前状态，但不覆盖并发新增
    wd = WorkDir("p5-rename-c")
    try:
        fx, _jp, _j = _completed_job(wd)
        marker_src = write_file(os.path.join(wd.sources, "m.pdf"), b"marker-c")
        real_append = RF.rf_audit_append
        real_load = RF.rf_ledger_load

        def add_then_boom(folder, rec, *a, **kw):
            if (rec or {}).get("action") == "改名归档附件":
                _concurrent_ledger_add(real_load, wd, "m-c.pdf",
                                       "53535353-5353-4353-8353-535353535353",
                                       marker_src)
                raise OSError("注入：改名审计追加失败")
            return real_append(folder, rec, *a, **kw)

        doc_before = sha256_file(fx["doc"])
        with _Inject("rf_audit_append", add_then_boom):
            try:
                RF.rf_rename_archived(str(wd.project),
                                      rename_rows_for(fx["doc"], "a.pdf", "one.pdf"))
            except Exception:
                pass
        assert not _rename_event(wd, fx["attachment_id"]), "审计失败却留下改名事件"
        assert sha256_file(fx["doc"]) == doc_before, "底稿未恢复"
        assert os.path.isfile(os.path.join(wd.project, "附件", "a.pdf")), \
            "附件名未恢复"
        with open(ledger_path(wd.project), encoding="utf-8") as f:
            text = f.read()
        assert "m-c.pdf" in text, "恢复提交前状态时覆盖了并发新增"
        assert '"a.pdf"' in text, "ledger 未恢复到提交前状态（arch 仍为新名）"
    finally:
        wd.cleanup()


@case("P5-4 legacy A + 唯一真实ID old=A/new=B 双端收养可读；old空异hash仍拒绝")
def test_p5_dual_end_adoption():
    wd = WorkDir("p5-dual-adopt")
    try:
        need_api("rf_audit_append", "rf_audit_load", "rf_audit_lookup_id")
        src = write_file(os.path.join(wd.sources, "a.pdf"), b"content-B")
        hash_a = "aa" * 32
        hash_b = sha256_file(src)
        os.makedirs(os.path.dirname(audit_path(wd.project)), exist_ok=True)
        with open(audit_path(wd.project), "w", encoding="utf-8") as f:
            f.write(legacy_line(at="2026-01-01T00:00:00", action="归集", ver=1,
                                arch="a.pdf", arch_text="a.pdf",
                                new=hash_a) + "\n")
        aid = "54545454-5454-4454-8454-545454545454"
        # 真实 ID 的记录 old=A（接续 legacy 内容）、new=B（当前内容）
        RF.rf_audit_append(str(wd.project), {
            "action": "源文件内容已更新", "attachment_id": aid, "job_id": "",
            "ver": 2, "arch": "a.pdf", "arch_text": "a.pdf",
            "src": src, "cell": "doc.xlsx!Sheet1!A1", "display": "a.pdf",
            "old": hash_a, "new": hash_b})
        # 写出后立即读取：同组可读，不得因双端接续报歧义
        records = RF.rf_audit_load(str(wd.project))
        group = [r for r in records if r.get("attachment_id") == aid]
        assert len(group) == 2, \
            "legacy 行未被双端收养进真实 ID 组: %s" \
            % [(r.get("attachment_id"), r.get("action")) for r in records]
        assert RF.rf_audit_lookup_id(records, "a.pdf") == aid, \
            "双端收养后 lookup 未归到真实 ID"
        # old 为空且 hash 不同：仍必须拒绝（不得冒收养）
        wd2 = WorkDir("p5-dual-reject")
        try:
            src2 = write_file(os.path.join(wd2.sources, "c.pdf"), b"content-D")
            os.makedirs(os.path.dirname(audit_path(wd2.project)), exist_ok=True)
            with open(audit_path(wd2.project), "w", encoding="utf-8") as f:
                f.write(legacy_line(at="2026-01-01T00:00:00", action="归集",
                                    ver=1, arch="c.pdf", arch_text="c.pdf",
                                    new="cc" * 32) + "\n")
            aid2 = "54545454-5454-4454-8454-545454545455"
            try:
                RF.rf_audit_append(str(wd2.project), {
                    "action": "登记引用", "attachment_id": aid2, "job_id": "",
                    "ver": 1, "arch": "c.pdf", "arch_text": "c.pdf",
                    "src": src2, "cell": "", "display": "",
                    "old": "", "new": sha256_file(src2)})
            except Exception:
                pass
            try:
                recs2 = RF.rf_audit_load(str(wd2.project))
                if any(r.get("attachment_id") == aid2 for r in recs2):
                    raise AssertionError("old 空且异 hash 被收养，未失败关闭")
            except AssertionError:
                raise
            except Exception:
                pass  # 读取侧失败关闭亦可
        finally:
            wd2.cleanup()
    finally:
        wd.cleanup()


# ---------------------------------------------------------------- 运行器

def load_module(path):
    global RF
    spec = importlib.util.spec_from_file_location("rf_under_test", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    RF = module
    return module


def main(argv=None):
    parser = argparse.ArgumentParser(description="Re-Filing 合同/P0 回归（stdlib only）")
    parser.add_argument("--module", required=True,
                        help="被测 Re-Filing 模块路径（相对脚本所在项目根或绝对路径）")
    parser.add_argument("--filter", default="",
                        help="只运行名称包含该子串的用例")
    args = parser.parse_args(argv)

    module_path = args.module
    if not os.path.isabs(module_path):
        base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        module_path = os.path.join(base, module_path)
    if not os.path.isfile(module_path):
        print("FAIL 模块不存在: %s" % module_path)
        return 2
    load_module(module_path)

    passed = failed = 0
    failures = []
    for name, fn in CASES:
        if args.filter and args.filter not in name:
            continue
        try:
            fn()
        except Exception as exc:
            failed += 1
            failures.append(name)
            print("FAIL %s" % name)
            print("     %s: %s" % (type(exc).__name__, exc))
            if os.environ.get("RF_TEST_TRACE"):
                traceback.print_exc()
        else:
            passed += 1
            print("PASS %s" % name)
    total = passed + failed
    print("-" * 60)
    print("总计 %d 项：PASS %d，FAIL %d" % (total, passed, failed))
    if failures:
        print("失败项：")
        for n in failures:
            print("  - %s" % n)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
