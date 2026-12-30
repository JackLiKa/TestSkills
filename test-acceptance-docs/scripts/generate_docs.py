#!/usr/bin/env python3
"""Generate standardized acceptance documents (test plan / test cases / test report)
from a single JSON spec, and verify consistency across the generated files.

Usage:
  generate_docs.py spec.json --out DIR
  generate_docs.py --template
  generate_docs.py --verify DIR
"""
import argparse
import json
import re
import sys
from collections import OrderedDict
from datetime import datetime
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

RESULTS = ["通过", "不通过", "未测试", "挂起"]
RESOLVED_STATUSES = {"关闭", "已关闭", "已解决", "已处理", "验证通过", "完成", "已完成"}
SUSPENDED_STATUSES = {"挂起", "暂缓", "延期"}
STRATEGY_OPTIONS = ["功能测试", "白盒测试", "强度（压力）测试", "安全性测试", "兼容性测试", "性能测试"]

TEMPLATE = {
    "project": {
        "name": "示例项目",
        "system": "XX示例系统",
        "version": "1.30发布",
        "doc_version": "V1.30",
        "plan_title": "示例系统测试方案",
        "report_title": "示例系统（V1.30）测试报告",
        "env": "Windows 10或以上版本，Chrome浏览器",
        "other_requirements": "无",
        "background": "系统在本迭代做了功能优化，需验证新功能是否符合需求正常运行",
        "purpose": "验证各功能是否正常运行，满足需求",
        "strategies": ["功能测试"],
        "test_type": "功能测试",
        "owner": "",
        "author": "xxx",
        "report_date": "2026-1-29",
        "start_date": "2026-1-15",
        "end_date": "2026-1-29",
        "test_methods": [
            "黑盒测试：基于需求文档设计等价类划分、边界值分析、场景法测试用例",
            "交叉测试：不同角色用户权限下的功能可用性验证",
            "冒烟测试：每日构建后对核心功能进行快速验证，确保基本功能可用",
        ],
        "test_tools": ["手工测试：使用 Excel/ones 管理测试用例与执行记录"],
        "coverage_principles": [
            "需求覆盖率100%：每个需求点对应至少1条正向/反向测试用例",
            "业务流程覆盖率100%：覆盖所有主流程及分支流程",
        ],
        "quality_assessment": "验证后系统趋于稳定，功能正常等；",
        "release_standard": "已达到发布标准",
        "delay": "否",
        "plan_history": [{"no": "1", "item": "", "author": "", "reviewed": ""}],
    },
    "modules": [
        {
            "id": "2091",
            "level1": "2026年1月30日发布",
            "name": "出口-中台小包-新增陆运\\海运登记表(#2091)",
            "priority": "普通",
            "focus": "",
            "cases": [
                {
                    "name": "海运登记表-全表导入成功",
                    "priority": "P1",
                    "type": "功能测试",
                    "precondition": "",
                    "steps": "1、登录跨境中台-海运登记表\n2、使用全表导入功能\n3、点击导入",
                    "expected": "导入成功",
                    "actual": "导入成功",
                    "result": "通过",
                    "defect_ids": "",
                    "remark": "",
                    "maintainer": "余嘉豪",
                    "link": "",
                }
            ],
        }
    ],
    "defects": [
        {
            "id": "#2697",
            "title": "出口-中台-海运登记表-查询的几个功能缺陷",
            "priority": "普通",
            "status": "关闭",
            "module_id": "2091",
            "owner": "",
            "creator": "",
            "created_at": "",
        }
    ],
}


def safe_filename(text):
    return "".join("_" if ch in '\\/:*?"<>|' else ch for ch in str(text)).strip()


def require(d, key, default=""):
    value = d.get(key, default)
    return default if value is None else value


# ------------------------------------------------------------ case quality
PATH_RE = re.compile(r"^\s*(https?://|www\.|/[\w\-./%?=&#]*)(\s+[A-Za-z0-9_.\-]+)?\s*$")
PLACEHOLDER_STEP_RE = re.compile(
    r"执行用例名称所述操作|执行该用例|按用例名称操作|同用例名称|执行用例所述操作|"
    r"按页面操作后得到预期行为|执行.*所述操作。?$"
)
PLACEHOLDER_EXPECTED = {
    "按页面操作后得到预期行为",
    "按頁面操作後得到預期行為",
    "操作完成并得到对应结果",
    "操作完成並得到對應結果",
    "验证功能及恢复原状",
    "驗證功能及恢復原狀",
    "可完成操作并在对应页验证",
    "可完成操作並在對應頁驗證",
}


def _s(value):
    return "" if value is None else str(value).strip()


def _is_path_only(text):
    """True when text is just a URL/path (optionally followed by a viewport like 'desktop')."""
    return bool(PATH_RE.match(_s(text)))


def _duplicates(values):
    seen, dups = set(), []
    for v in values:
        key = _s(v)
        if not key:
            continue
        if key in seen and key not in dups:
            dups.append(key)
        seen.add(key)
    return dups


def _split_ids(value):
    if value is None:
        return []
    if isinstance(value, (list, tuple)):
        return [str(v).strip() for v in value if str(v).strip()]
    return [v.strip() for v in re.split(r"[,，、;\s]+", str(value)) if v.strip()]


def case_quality_issues(case):
    """Return list of human-readable completeness issues for one case dict."""
    issues = []
    name = _s(case.get("name"))
    steps = _s(case.get("steps"))
    expected = _s(case.get("expected"))
    actual = _s(case.get("actual"))
    result = _s(case.get("result")) or "未测试"
    if not name:
        issues.append("用例名称为空")
    elif _is_path_only(name) or name.startswith(("http://", "https://")):
        issues.append(f"用例名称只是路径/URL（{name}），应描述对象+动作+场景")
    if not steps:
        issues.append("步骤描述为空")
    elif _is_path_only(steps):
        issues.append(f"步骤描述只有 URL/路径（{steps}），缺少操作步骤")
    elif PLACEHOLDER_STEP_RE.search(steps):
        issues.append(f"步骤描述是占位模板（{steps}），需写具体操作步骤")
    if not expected:
        issues.append("预期结果为空")
    elif expected in PLACEHOLDER_EXPECTED:
        issues.append(f"预期结果是占位模板（{expected}），需写可观察的具体结果")
    if result in ("通过", "不通过") and not actual:
        issues.append(f"测试结论为“{result}”但实际结果为空")
    if result not in RESULTS:
        issues.append(f"测试结论“{result}”非法，可选: {' / '.join(RESULTS)}")
    return issues


def collect_quality_issues(modules):
    """Collect per-case issues across modules: list of (case_id, [issues])."""
    problems = []
    for module in modules:
        for idx, case in enumerate(module.get("cases") or [], 1):
            cid = _s(case.get("id")) or f"{_s(module.get('name')) or '未命名模块'}#{idx}"
            issues = case_quality_issues(case)
            if issues:
                problems.append((cid, issues))
    return problems


def format_quality_issues(problems, limit=80):
    lines = []
    for cid, issues in problems[:limit]:
        lines.append(f"  {cid}: {'；'.join(issues)}")
    if len(problems) > limit:
        lines.append(f"  ……另有 {len(problems) - limit} 条问题用例未列出")
    return "\n".join(lines)


DEFAULTS = {
    "system": "",
    "version": "",
    "doc_version": "",
    "plan_title": "",
    "report_title": "",
    "env": "",
    "other_requirements": "无",
    "background": "",
    "purpose": "",
    "strategies": ["功能测试"],
    "test_type": "功能测试",
    "owner": "",
    "author": "",
    "report_date": "",
    "start_date": "",
    "end_date": "",
    "test_methods": TEMPLATE["project"]["test_methods"],
    "test_tools": TEMPLATE["project"]["test_tools"],
    "coverage_principles": TEMPLATE["project"]["coverage_principles"],
    "quality_assessment": "验证后系统趋于稳定，功能正常等；",
    "release_standard": "",
    "delay": "否",
    "plan_history": [{"no": "1", "item": "", "author": "", "reviewed": ""}],
}


def normalize_spec(spec):
    spec.setdefault("project", {})
    spec.setdefault("modules", [])
    spec.setdefault("defects", [])
    proj = spec["project"]
    if not str(proj.get("name") or "").strip():
        raise ValueError("project.name 不能为空")
    for k, v in DEFAULTS.items():
        proj.setdefault(k, v)
    name = proj["name"]
    doc_version = proj["doc_version"] or proj["version"]
    if not _s(doc_version):
        raise ValueError("project.doc_version（或 project.version）不能为空")
    if not proj["plan_title"]:
        proj["plan_title"] = f"{name}测试方案"
    if not proj["report_title"]:
        proj["report_title"] = f"{name}（{doc_version}）测试报告"
    if not proj["doc_version"]:
        proj["doc_version"] = doc_version
    if not proj["version"]:
        proj["version"] = doc_version
    for module in spec["modules"]:
        module.setdefault("id", "")
        module.setdefault("level1", "")
        module.setdefault("name", "")
        module.setdefault("priority", "普通")
        module.setdefault("focus", "")
        module.setdefault("cases", [])
        if not _s(module["name"]):
            raise ValueError("modules[].name 不能为空")
        for idx, case in enumerate(module["cases"], 1):
            case.setdefault("id", "")
            if not case["id"]:
                code = str(module["id"]).lstrip("#") or "M%02d" % (
                    spec["modules"].index(module) + 1
                )
                case["id"] = f"TC-{code}-{idx:03d}"
            case.setdefault("name", "")
            case.setdefault("priority", "P1")
            case.setdefault("type", proj["test_type"])
            case.setdefault("precondition", "")
            case.setdefault("steps", "")
            case.setdefault("expected", "")
            case.setdefault("actual", "")
            case.setdefault("result", "未测试")
            case.setdefault("defect_ids", "")
            if isinstance(case["defect_ids"], (list, tuple)):
                case["defect_ids"] = ",".join(str(v) for v in case["defect_ids"] if str(v).strip())
            case.setdefault("remark", "")
            case.setdefault("maintainer", "")
            case.setdefault("link", "")
            if case["result"] not in RESULTS:
                raise ValueError(
                    f"用例 {case['id']} 的测试结论 '{case['result']}' 非法，可选: {RESULTS}"
                )
        if not module["focus"]:
            names = []
            for c in module["cases"]:
                name = _s(c["name"])
                if name and name not in names:
                    names.append(name)
            module["focus"] = "；".join(names)
    problems = collect_quality_issues(spec["modules"])
    if problems:
        raise ValueError(
            f"用例数据质量校验未通过（{len(problems)} 条）：\n"
            + format_quality_issues(problems)
            + "\n请补全用例名称/步骤描述/预期结果/实际结果后重试；"
            "用例名称须为“对象+动作+场景”，步骤须写具体操作，预期须写可观察结果。"
        )
    dup_case_ids = _duplicates(
        c["id"] for m in spec["modules"] for c in m["cases"]
    )
    if dup_case_ids:
        raise ValueError(f"用例编号重复：{dup_case_ids[:10]}")
    module_ids = [str(m.get("id") or "").lstrip("#") for m in spec["modules"] if m.get("id")]
    dup_module_ids = _duplicates(module_ids)
    if dup_module_ids:
        raise ValueError(f"模块 id 重复：{dup_module_ids[:10]}")
    for defect in spec["defects"]:
        defect.setdefault("id", "")
        defect.setdefault("title", "")
        defect.setdefault("priority", "普通")
        defect.setdefault("status", "未解决")
        defect.setdefault("module_id", "")
        defect.setdefault("owner", "")
        defect.setdefault("creator", "")
        defect.setdefault("created_at", "")
        if not _s(defect["title"]):
            raise ValueError(f"缺陷 {defect['id'] or '(无ID)'} 的 title 不能为空")
    duplicate_defect_ids = _duplicates(
        str(d.get("id") or "").strip() for d in spec["defects"] if str(d.get("id") or "").strip()
    )
    if duplicate_defect_ids:
        raise ValueError(f"缺陷 ID 重复：{duplicate_defect_ids[:10]}")
    known_defect_ids = {
        str(d.get("id") or "").strip().lstrip("#") for d in spec["defects"] if d.get("id")
    }
    known_module_ids = set(module_ids)
    for defect in spec["defects"]:
        mid = str(defect["module_id"] or "").lstrip("#")
        if mid and known_module_ids and mid not in known_module_ids:
            raise ValueError(
                f"缺陷 {defect['id']} 的 module_id “{defect['module_id']}” 不在 modules[].id 中"
            )
    if known_defect_ids:
        for module in spec["modules"]:
            for case in module["cases"]:
                for ref in _split_ids(case.get("defect_ids")):
                    if ref.lstrip("#") not in known_defect_ids:
                        raise ValueError(
                            f"用例 {case['id']} 引用了不存在的缺陷 {ref}"
                        )
    return spec
    return spec


def requirement_label(module):
    if module["id"]:
        return f"（#{str(module['id']).lstrip('#')}）"
    return module["name"]


def defect_bucket(defect):
    status = str(defect["status"]).strip()
    if status in RESOLVED_STATUSES:
        return "resolved"
    if status in SUSPENDED_STATUSES:
        return "suspended"
    return "open"


def compute_case_stats(spec):
    rows = []
    totals = {"total": 0, "pass": 0, "fail": 0, "unexecuted": 0}
    for module in spec["modules"]:
        pass_n = sum(1 for c in module["cases"] if c["result"] == "通过")
        fail_n = sum(1 for c in module["cases"] if c["result"] == "不通过")
        unexec_n = sum(1 for c in module["cases"] if c["result"] in ("未测试", "挂起"))
        total = len(module["cases"])
        rate = 100.0 if total == 0 else pass_n * 100.0 / total
        rows.append(
            {
                "label": requirement_label(module),
                "total": total,
                "pass": pass_n,
                "fail": fail_n,
                "unexecuted": unexec_n,
                "rate": f"{rate:.0f}%",
            }
        )
        totals["total"] += total
        totals["pass"] += pass_n
        totals["fail"] += fail_n
        totals["unexecuted"] += unexec_n
    rate = 100.0 if totals["total"] == 0 else totals["pass"] * 100.0 / totals["total"]
    totals["rate"] = f"{rate:.0f}%"
    return rows, totals


def compute_defect_stats(spec):
    rows = []
    totals = {"found": 0, "resolved": 0, "open": 0, "suspended": 0}

    def summarize(defects):
        r = o = s = 0
        for d in defects:
            b = defect_bucket(d)
            if b == "resolved":
                r += 1
            elif b == "suspended":
                s += 1
            else:
                o += 1
        return {"found": len(defects), "resolved": r, "open": o, "suspended": s}

    mapped = set()
    for module in spec["modules"]:
        mid = str(module["id"]).lstrip("#")
        rel = [
            d
            for d in spec["defects"]
            if mid and str(d["module_id"]).lstrip("#") == mid
        ]
        mapped.update(id(d) for d in rel)
        s = summarize(rel)
        s["label"] = requirement_label(module)
        s["rate"] = (
            "100%" if s["found"] == 0 else f"{s['resolved'] * 100.0 / s['found']:.0f}%"
        )
        rows.append(s)
        for k in ("found", "resolved", "open", "suspended"):
            totals[k] += s[k]
    unmapped = [d for d in spec["defects"] if id(d) not in mapped]
    if unmapped:
        s = summarize(unmapped)
        s["label"] = "未关联需求"
        s["rate"] = (
            "100%" if s["found"] == 0 else f"{s['resolved'] * 100.0 / s['found']:.0f}%"
        )
        rows.append(s)
        for k in ("found", "resolved", "open", "suspended"):
            totals[k] += s[k]
    totals["rate"] = (
        "100%"
        if totals["found"] == 0
        else f"{totals['resolved'] * 100.0 / totals['found']:.0f}%"
    )
    return rows, totals


# ---------------------------------------------------------------- docx helpers
def set_run_font(run, name="宋体", size=None, bold=None, color=None):
    run.font.name = name
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), name)
    rfonts.set(qn("w:ascii"), name)
    rfonts.set(qn("w:hAnsi"), name)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)


def init_document():
    doc = Document()
    sec = doc.sections[0]
    sec.left_margin = Cm(2.5)
    sec.right_margin = Cm(2.5)
    sec.top_margin = Cm(2.2)
    sec.bottom_margin = Cm(2.2)

    normal = doc.styles["Normal"]
    normal.font.name = "宋体"
    normal.font.size = Pt(11)
    normal.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")

    for style_name, size in (("Heading 1", 16), ("Heading 2", 14), ("Heading 3", 12)):
        st = doc.styles[style_name]
        st.font.name = "黑体"
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = RGBColor(0, 0, 0)
        st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "黑体")
    return doc


def add_para(doc, text="", bold=False, size=11, align=None, space_after=4):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    if text:
        run = p.add_run(text)
        set_run_font(run, size=size, bold=bold)
    return p


def add_heading(doc, text, level):
    h = doc.add_heading(level=level)
    run = h.add_run(text)
    set_run_font(run, name="黑体", size={1: 16, 2: 14, 3: 12}[level], bold=True)
    return h


def shade_cell(cell, fill_hex):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tc_pr.append(shd)


def cell_text(cell, text, bold=False, size=10.5, center=False):
    cell.text = ""
    lines = str(text).split("\n")
    for i, line in enumerate(lines):
        p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        if center:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(line)
        set_run_font(run, size=size, bold=bold)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def set_table_layout(table, widths):
    tbl_pr = table._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tbl_pr.append(layout)
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:type"), "dxa")
    tbl_w.set(qn("w:w"), str(int(sum(widths) * 567)))
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")
        borders.append(el)
    tbl_pr.append(borders)
    grid = table._tbl.find(qn("w:tblGrid"))
    for i, w in enumerate(widths):
        if i < len(grid.findall(qn("w:gridCol"))):
            grid.findall(qn("w:gridCol"))[i].set(qn("w:w"), str(int(w * 567)))
    for row in table.rows:
        for i, w in enumerate(widths):
            if i < len(row.cells):
                row.cells[i].width = Cm(w)


def add_table(doc, headers, rows, widths=None, header_fill="D9E2F3", center_cols=None):
    center_cols = set(center_cols or [])
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        c = table.rows[0].cells[i]
        cell_text(c, h, bold=True, center=True)
        shade_cell(c, header_fill)
    for row in rows:
        cells = table.add_row().cells
        for i, val in enumerate(row):
            cell_text(cells[i], val, center=i in center_cols)
    if widths:
        set_table_layout(table, widths)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return table


def add_toc(doc):
    p = doc.add_paragraph()
    r_begin = p.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    r_begin._r.append(fld_begin)
    r_instr = p.add_run()
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = 'TOC \\o "1-3" \\h \\z \\u'
    r_instr._r.append(instr)
    r_sep = p.add_run()
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep._r.append(fld_sep)
    r_text = p.add_run("（打开文档后右键此处选择“更新域”生成目录）")
    set_run_font(r_text)
    r_end = p.add_run()
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end._r.append(fld_end)


# ---------------------------------------------------------------- documents
def generate_test_plan(spec, out_dir):
    proj = spec["project"]
    doc = init_document()
    title = proj["plan_title"] or f"{proj['name']}系统测试方案"
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(12)
    set_run_font(p.add_run(title), name="黑体", size=18, bold=True)

    info_pairs = [
        ("项目名称", proj["name"]),
        ("测试系统", proj["system"]),
        ("测试软件版本", proj["version"]),
        ("环境要求", proj["env"]),
        ("其他要求", proj["other_requirements"]),
        ("测试背景说明", proj["background"]),
        ("测试目的", proj["purpose"]),
    ]
    checked = set(proj["strategies"] or [])
    strategy_line = "测试策略包括：" + "、".join(
        ("☑" if s in checked else "□") + s for s in STRATEGY_OPTIONS
    )
    info_pairs.append(("测试策略选择", strategy_line))
    table = doc.add_table(rows=0, cols=2)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for k, v in info_pairs:
        cells = table.add_row().cells
        cell_text(cells[0], k, bold=True)
        shade_cell(cells[0], "F2F2F2")
        cell_text(cells[1], v)
    set_table_layout(table, [3.5, 12.5])
    doc.add_paragraph()

    add_heading(doc, "方案历史修改记录", 2)
    history = proj["plan_history"] or []
    add_table(
        doc,
        ["编号", "修改项", "修改者", "是否评审通过"],
        [
            [require(h, "no", str(i + 1)), require(h, "item"), require(h, "author"), require(h, "reviewed")]
            for i, h in enumerate(history)
        ]
        or [["1", "", "", ""]],
        widths=[2, 7, 3.5, 3.5],
        center_cols=[0, 3],
    )

    add_heading(doc, "一、功能测试", 2)
    rows = [
        [str(i + 1), m["name"], m["focus"], m["priority"]]
        for i, m in enumerate(spec["modules"])
    ]
    add_table(
        doc,
        ["编号", "功能点", "测试重点描述", "优先级"],
        rows,
        widths=[1.5, 4.5, 8.5, 1.8],
        center_cols=[0, 3],
    )

    path = out_dir / f"{safe_filename(proj['name'])}({safe_filename(proj['doc_version'])})-测试方案.docx"
    doc.save(path)
    return path


def generate_test_cases(spec, out_dir):
    proj = spec["project"]
    wb = Workbook()
    ws = wb.active
    ws.title = "测试用例"
    headers = [
        "用例编号", "一级模块", "二级模块", "用例名称", "优先级", "用例类型",
        "前置条件", "步骤描述", "预期结果", "实际结果", "测试结论", "缺陷ID",
        "备注", "维护人", "需求链接",
    ]
    widths = [16, 18, 36, 36, 8, 11, 22, 42, 36, 36, 11, 12, 20, 10, 36]
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="4472C4")
    header_font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="宋体", size=10)

    for i, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=i, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
        ws.column_dimensions[get_column_letter(i)].width = widths[i - 1]
    ws.row_dimensions[1].height = 24

    row_idx = 2
    for module in spec["modules"]:
        for case in module["cases"]:
            values = [
                case["id"], module["level1"], module["name"], case["name"],
                case["priority"], case["type"], case["precondition"], case["steps"],
                case["expected"], case["actual"], case["result"], case["defect_ids"],
                case["remark"], case["maintainer"], case["link"],
            ]
            for col, val in enumerate(values, 1):
                c = ws.cell(row=row_idx, column=col, value=val)
                c.font = body_font
                c.border = border
                c.alignment = Alignment(
                    horizontal="center" if col in (1, 5, 6, 11, 12, 14) else "left",
                    vertical="center",
                    wrap_text=True,
                )
            row_idx += 1
    last_row = row_idx - 1

    if last_row >= 2:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:O{last_row}"
        dv = DataValidation(
            type="list", formula1='"通过,不通过,未测试,挂起"', allow_blank=True,
            showDropDown=False, showErrorMessage=True, errorTitle="测试结论",
            error="请选择：通过 / 不通过 / 未测试 / 挂起",
        )
        ws.add_data_validation(dv)
        dv.add(f"K2:K{max(last_row, 2)}")
        rng = f"A2:O{last_row}"
        styles = {
            "通过": ("C6EFCE", "006100"),
            "不通过": ("FFC7CE", "9C0006"),
            "未测试": ("EDEDED", "595959"),
            "挂起": ("FFEB9C", "9C6500"),
        }
        for result, (fill, color) in styles.items():
            ws.conditional_formatting.add(
                rng,
                FormulaRule(
                    formula=[f'$K2="{result}"'],
                    fill=PatternFill("solid", fgColor=fill),
                    font=Font(color=color),
                    stopIfTrue=False,
                ),
            )

    opt = wb.create_sheet("选项")
    opt["A1"] = "执行状态"
    opt["A1"].font = Font(bold=True)
    for i, val in enumerate(RESULTS, 2):
        opt.cell(row=i, column=1, value=val)
    opt.column_dimensions["A"].width = 14

    path = out_dir / f"{safe_filename(proj['name'])}({safe_filename(proj['doc_version'])})-测试用例.xlsx"
    wb.save(path)
    return path


def parse_created_at(value):
    if not value:
        return ""
    if isinstance(value, datetime):
        return value
    text = str(value).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return text


def generate_defects_xlsx(spec, out_dir):
    proj = spec["project"]
    if not spec["defects"]:
        return None
    wb = Workbook()
    ws = wb.active
    ws.title = f"{proj['name']}-缺陷"
    headers = ["ID", "标题", "优先级", "状态", "负责人", "创建者", "创建时间"]
    widths = [12, 50, 10, 12, 12, 12, 20]
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=i, value=h)
        c.font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4472C4")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
        ws.column_dimensions[get_column_letter(i)].width = widths[i - 1]
    for r, d in enumerate(spec["defects"], 2):
        created = parse_created_at(d["created_at"])
        vals = [d["id"], d["title"], d["priority"], d["status"], d["owner"], d["creator"], created]
        for c_idx, val in enumerate(vals, 1):
            c = ws.cell(row=r, column=c_idx, value=val)
            c.font = Font(name="宋体", size=10)
            c.border = border
            c.alignment = Alignment(
                horizontal="left" if c_idx == 2 else "center", vertical="center", wrap_text=True
            )
            if c_idx == 7 and isinstance(val, datetime):
                c.number_format = "yyyy-mm-dd hh:mm"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{len(spec['defects']) + 1}"
    path = out_dir / f"{safe_filename(proj['name'])}-缺陷.xlsx"
    wb.save(path)
    return path


def generate_test_report(spec, out_dir):
    proj = spec["project"]
    case_rows, case_totals = compute_case_stats(spec)
    defect_rows, defect_totals = compute_defect_stats(spec)
    doc = init_document()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(24)
    set_run_font(
        p.add_run(proj["report_title"] or f"{proj['name']}（{proj['doc_version']}）测试报告"),
        name="黑体", size=18, bold=True,
    )
    add_para(doc, f"编写人：{proj['author']}", align=WD_ALIGN_PARAGRAPH.RIGHT)
    add_para(doc, f"编写日期：{proj['report_date']}", align=WD_ALIGN_PARAGRAPH.RIGHT)
    doc.add_paragraph()

    add_para(doc, "目录", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_toc(doc)
    doc.add_page_break()

    add_heading(doc, "1 测试概要", 1)
    add_heading(doc, "1.1 项目信息", 2)
    add_para(doc, f"项目名称：{proj['name']}")
    add_para(doc, f"项目版本：{proj['doc_version']}")
    add_para(doc, f"测试类型：{proj['test_type']}")
    add_para(doc, f"测试负责人：{proj['owner']}")
    add_para(doc, f"起止时间：{proj['start_date']}-{proj['end_date']}")

    add_heading(doc, "1.2 测试阶段", 2)
    add_heading(doc, "（一）测试目的", 3)
    add_para(doc, proj["purpose"])
    add_heading(doc, "（二）测试范围", 3)
    for module in spec["modules"]:
        add_para(doc, module["name"])
    add_heading(doc, "（三）测试策略", 3)
    add_para(doc, "1.测试方法", bold=True)
    for line in proj["test_methods"]:
        add_para(doc, line)
    add_para(doc, "2.测试工具", bold=True)
    for line in proj["test_tools"]:
        add_para(doc, line)
    add_para(doc, "3.覆盖原则", bold=True)
    for line in proj["coverage_principles"]:
        add_para(doc, line)

    add_heading(doc, "2.1 测试用例执行结果统计", 2)
    case_table_rows = [
        [r["label"], str(r["total"]), str(r["pass"]), str(r["fail"]), str(r["unexecuted"]), r["rate"]]
        for r in case_rows
    ]
    case_table_rows.append(
        [
            "总计：", str(case_totals["total"]), str(case_totals["pass"]),
            str(case_totals["fail"]), str(case_totals["unexecuted"]), case_totals["rate"],
        ]
    )
    add_table(
        doc,
        ["需求", "编写案例数", "通过数", "不通过数", "未执行数", "通过率"],
        case_table_rows,
        widths=[4.5, 2.5, 2.2, 2.2, 2.2, 2.2],
        center_cols=[1, 2, 3, 4, 5],
    )
    has_case_issue = case_totals["fail"] > 0 or case_totals["unexecuted"] > 0
    case_note = "是，" + (
        f"不通过 {case_totals['fail']} 条，未执行 {case_totals['unexecuted']} 条，详见测试用例明细"
        if has_case_issue else ""
    ) if has_case_issue else "否"
    add_para(doc, f"是否存在未执行和不通过的用例（有则说明情况）：{case_note}")

    add_heading(doc, "2.2 缺陷分析", 2)
    defect_table_rows = [
        [r["label"], str(r["found"]), str(r["resolved"]), str(r["open"]), str(r["suspended"]), r["rate"]]
        for r in defect_rows
    ]
    defect_table_rows.append(
        [
            "总计：", str(defect_totals["found"]), str(defect_totals["resolved"]),
            str(defect_totals["open"]), str(defect_totals["suspended"]), defect_totals["rate"],
        ]
    )
    add_table(
        doc,
        ["需求", "发现缺陷数", "已解决", "未解决", "挂起", "解决率"],
        defect_table_rows,
        widths=[4.5, 2.5, 2.2, 2.2, 2.2, 2.2],
        center_cols=[1, 2, 3, 4, 5],
    )
    has_defect_issue = defect_totals["open"] > 0 or defect_totals["suspended"] > 0
    defect_note = (
        f"是，未解决 {defect_totals['open']} 个，挂起 {defect_totals['suspended']} 个，详见缺陷清单"
        if has_defect_issue else "否"
    )
    add_para(doc, f"是否存在未解决和挂起的缺陷（有则说明情况）：{defect_note}")

    add_heading(doc, "3 测试结论", 1)
    coverage = (
        "100%"
        if case_totals["total"] == 0
        else f"{(case_totals['total'] - case_totals['unexecuted']) * 100.0 / case_totals['total']:.0f}%"
    )
    add_para(doc, f"测试覆盖率：{coverage}")
    add_para(doc, f"测试通过率：{case_totals['rate']}")
    add_para(doc, f"是否有延期需求（有延期需说明原因）：{proj['delay']}")
    add_para(doc, f"系统整体质量评估（如稳定性、性能、安全性等）：{proj['quality_assessment']}")
    release = proj["release_standard"]
    if not release:
        release = (
            "已达到发布标准"
            if not has_case_issue and not has_defect_issue
            else "未达到发布标准（存在不通过用例或未解决缺陷）"
        )
    add_para(doc, f"是否达到发布标准：{release}")

    add_heading(doc, "4 附件", 1)
    add_para(doc, "测试方案（含测试范围、用例设计思想）")
    add_para(doc, "测试用例（含用例 ID、前置条件、操作步骤、预期结果）")
    add_para(doc, f"缺陷统计：{proj['name']} | 项目管理")

    path = out_dir / f"{safe_filename(proj['name'])}({safe_filename(proj['doc_version'])})-测试报告.docx"
    doc.save(path)
    return path


def generate_all(spec, out_dir):
    spec = normalize_spec(spec)
    out_dir.mkdir(parents=True, exist_ok=True)
    paths = {
        "plan": generate_test_plan(spec, out_dir),
        "cases": generate_test_cases(spec, out_dir),
        "report": generate_test_report(spec, out_dir),
        "defects": generate_defects_xlsx(spec, out_dir),
    }
    case_rows, case_totals = compute_case_stats(spec)
    defect_rows, defect_totals = compute_defect_stats(spec)
    print(f"[OK] 测试方案: {paths['plan']}")
    print(f"[OK] 测试用例: {paths['cases']}（{case_totals['total']} 条）")
    print(f"[OK] 测试报告: {paths['report']}")
    if paths["defects"]:
        print(f"[OK] 缺陷清单: {paths['defects']}（{defect_totals['found']} 个）")
    print(
        f"[STAT] 用例 通过/不通过/未执行 = {case_totals['pass']}/{case_totals['fail']}/{case_totals['unexecuted']}, "
        f"缺陷 已解决/未解决/挂起 = {defect_totals['resolved']}/{defect_totals['open']}/{defect_totals['suspended']}"
    )
    return paths


# ---------------------------------------------------------------- verify
def _docx_tables(path):
    doc = Document(str(path))
    out = []
    for t in doc.tables:
        out.append([[c.text.strip() for c in row.cells] for row in t.rows])
    return out


def _docx_paras(path):
    return [p.text.strip() for p in Document(str(path)).paragraphs]


def verify_dir(out_dir):
    out_dir = Path(out_dir)
    plan = next(out_dir.glob("*测试方案.docx"), None)
    cases = next(out_dir.glob("*测试用例.xlsx"), None)
    report = next(out_dir.glob("*测试报告.docx"), None)
    defects = next(out_dir.glob("*缺陷*.xlsx"), None)
    errors = []
    if not plan or not cases or not report:
        errors.append(f"缺少必要文档：plan={plan}, cases={cases}, report={report}")
        for e in errors:
            print("[FAIL]", e)
        return False

    wb = load_workbook(cases, data_only=True)
    ws = wb["测试用例"]
    headers = [c.value for c in ws[1]]
    col = {h: i for i, h in enumerate(headers)}
    module_col = col["二级模块"]
    result_col = col["测试结论"]
    xlsx_rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not any(v is not None and str(v).strip() for v in row):
            continue
        xlsx_rows.append(row)
    total = len(xlsx_rows)
    pass_n = sum(1 for r in xlsx_rows if r[result_col] == "通过")
    fail_n = sum(1 for r in xlsx_rows if r[result_col] == "不通过")
    unexec_n = sum(1 for r in xlsx_rows if r[result_col] in ("未测试", "挂起"))
    modules_with_cases = {str(r[module_col]).strip() for r in xlsx_rows if r[module_col]}

    def _cell(row, name):
        i = col.get(name)
        return row[i] if i is not None and i < len(row) else None

    quality_problems = []
    for row in xlsx_rows:
        case = {
            "id": _s(_cell(row, "用例编号")),
            "name": _cell(row, "用例名称"),
            "steps": _cell(row, "步骤描述"),
            "expected": _cell(row, "预期结果"),
            "actual": _cell(row, "实际结果"),
            "result": _cell(row, "测试结论"),
        }
        issues = case_quality_issues(case)
        if issues:
            quality_problems.append((case["id"] or "(无编号)", issues))
    if quality_problems:
        errors.append(
            f"用例明细存在 {len(quality_problems)} 条数据不完整/占位问题：\n"
            + format_quality_issues(quality_problems, limit=20)
        )
    missing_module = [
        _s(_cell(row, "用例编号")) for row in xlsx_rows if not _s(_cell(row, "二级模块"))
    ]
    if missing_module:
        errors.append(f"{len(missing_module)} 条用例的二级模块为空，如 {missing_module[:5]}")

    dup_case_ids = _duplicates(_cell(row, "用例编号") for row in xlsx_rows)
    if dup_case_ids:
        errors.append(f"用例编号重复：{dup_case_ids[:10]}")

    defect_id_col = col.get("缺陷ID")
    known_defects = set()
    if defects is not None:
        wbd = load_workbook(defects, data_only=True)
        wsd = wbd.active
        for r in wsd.iter_rows(min_row=2, values_only=True):
            if r and r[0] is not None and _s(r[0]):
                known_defects.add(_s(r[0]).lstrip("#"))
    if defect_id_col is not None:
        for row in xlsx_rows:
            for ref in _split_ids(_cell(row, "缺陷ID")):
                if known_defects and ref.lstrip("#") not in known_defects:
                    errors.append(
                        f"用例 {_s(_cell(row, '用例编号'))} 引用了不存在的缺陷 {ref}"
                    )
                    break

    report_tables = _docx_tables(report)
    if len(report_tables) < 2:
        errors.append("测试报告缺少统计表格")
    else:
        ct = report_tables[0]
        total_row = ct[-1]
        expected = [str(total), str(pass_n), str(fail_n), str(unexec_n)]
        actual = total_row[1:5]
        if actual != expected:
            errors.append(f"测试报告用例统计表与用例明细不一致：报告={actual}, 明细={expected}")
        rate = "100%" if total == 0 else f"{pass_n * 100.0 / total:.0f}%"
        if total_row[5] != rate:
            errors.append(f"测试报告通过率不一致：报告={total_row[5]}, 应为={rate}")
        sum_rows_total = sum(int(r[1]) for r in ct[1:-1])
        if sum_rows_total != total:
            errors.append(f"测试报告分需求用例数之和={sum_rows_total} != 明细总数={total}")

        dt = report_tables[1]
        found = sum(int(r[1]) for r in dt[1:-1])
        if defects is not None:
            wbd = load_workbook(defects, data_only=True)
            wsd = wbd.active
            defect_rows = [
                r for r in wsd.iter_rows(min_row=2, values_only=True)
                if any(v is not None and str(v).strip() for v in r)
            ]
            if found != len(defect_rows):
                errors.append(f"测试报告缺陷总数({found}) != 缺陷清单({len(defect_rows)})")
            if str(dt[-1][1]) != str(len(defect_rows)):
                errors.append(f"测试报告缺陷总计行({dt[-1][1]}) != 缺陷清单({len(defect_rows)})")
        elif found != int(dt[-1][1]):
            errors.append(f"测试报告缺陷分项之和({found}) != 总计({dt[-1][1]})")

    plan_tables = _docx_tables(plan)
    if plan_tables:
        func_table = plan_tables[-1]
        plan_modules = {r[1] for r in func_table[1:]}
        if plan_modules != modules_with_cases:
            errors.append(
                f"测试方案功能点与用例模块不一致：方案={sorted(plan_modules)}, 用例={sorted(modules_with_cases)}"
            )

    paras = _docx_paras(report)
    if not any(p.startswith("测试通过率：") for p in paras):
        errors.append("测试报告缺少测试通过率结论")

    if errors:
        for e in errors:
            print("[FAIL]", e)
        return False
    print(f"[PASS] 测试方案/测试用例/测试报告三文档一致：用例 {total} 条（通过 {pass_n} / 不通过 {fail_n} / 未执行 {unexec_n}），模块 {len(modules_with_cases)} 个")
    return True


def main():
    parser = argparse.ArgumentParser(description="生成标准化测试验收文档")
    parser.add_argument("spec", nargs="?", help="JSON 规格文件路径（- 表示标准输入）")
    parser.add_argument("--out", default=".", help="输出目录")
    parser.add_argument("--template", action="store_true", help="输出 JSON 模板")
    parser.add_argument("--verify", help="校验已生成文档所在目录的一致性")
    args = parser.parse_args()

    if args.template:
        print(json.dumps(TEMPLATE, ensure_ascii=False, indent=2))
        return 0
    if args.verify:
        return 0 if verify_dir(args.verify) else 1
    if not args.spec:
        parser.error("需要提供 spec 文件，或使用 --template / --verify")
    try:
        if args.spec == "-":
            spec = json.load(sys.stdin)
        else:
            spec = json.loads(Path(args.spec).read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        print(f"[ERROR] 读取 spec 失败: {exc}", file=sys.stderr)
        return 2
    try:
        generate_all(spec, Path(args.out))
    except ValueError as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
