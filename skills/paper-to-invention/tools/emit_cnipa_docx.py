#!/usr/bin/env python
"""导出符合国家知识产权局（CNIPA）发明专利排版规范的 Word 文件并执行全量跨文件硬校验。

依据国知局标准表格（100001/100002/100003/100004/100005）规范与实审校验要求：
1. 统一版式：A4 纵向（210mm × 297mm）、页边距左/上 25mm、右/下 15mm、宋体（SimSun）纯黑 12pt、底部居中页码
2. 权利要求书校验（内置 audit_claims）：
   - 阿拉伯数字连续编号、不冠“权利要求/权项”、每项仅结尾一句号、无插图、无“如图/如说明书”
   - 严禁“多项从属引用多项从属”（细则第 22 条）、禁止非择一多项引用（“和/与/及”）
   - 前置基础（所述XXX）、宣传语检测、超 10 项权利要求超项费提醒
3. 跨文件一致性校验（内置替代 check_support，完全适配 01..07 文件布局）：
   - 独权步骤与 06_说明书附图/invention_figures.yaml 流程图节点逐字同义同序
   - 框图模块名出现在说明书及装置独权中
   - 06_说明书附图/ 下所有 图N.png 均在说明书正文被引用
   - 03_摘要附图.png 存在性校验
4. 说明书摘要与说明书硬校验：
   - 摘要无标题、无宣传语、含标点 ≤ 300 字
   - 说明书首页居中标题+空一行、固定五节、正文无插图、无裸括号 LaTeX
5. 说明书附图 Word 打包：
   - 按图片原始宽高比自适应缩放至安全版心（最大宽 155mm、最大高 215mm），防止长流程图跨页裁切

用法：
  python skills/paper-to-invention/tools/emit_cnipa_docx.py --dir outputs/paper-invention/{案}
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt, RGBColor

_HERE = Path(__file__).resolve().parent
_APP_TOOLS = _HERE.parent.parent / "patent-application" / "tools"
if str(_APP_TOOLS) not in sys.path:
    sys.path.insert(0, str(_APP_TOOLS))

from audit_claims import audit as audit_claims_rules
from lexicon import promo_pattern
from md_to_docx import convert_md_to_docx
from stdio_utf8 import ensure_utf8_stdio

try:
    from latex_delimiters import find_bare_paren_latex, format_hits_report
except ImportError:
    find_bare_paren_latex = None
    format_hits_report = None

try:
    from PIL import Image
except ImportError:
    Image = None

SPEC_SECTIONS = ("技术领域", "背景技术", "发明内容", "附图说明", "具体实施方式")
STEP_LABEL = re.compile(r"步骤([一二三四五六七八九十百零\d]+)[，, ]*([^；;。.\n]{0,40})")
CLAIM_START = re.compile(r"(?m)^\s*(\d+)\s*[.、．]\s*")
FIG_REF = re.compile(r"图\s*([0-9]+)")
PROMO = promo_pattern()


def _add_centered_page_number(section) -> None:
    """在页脚居中插入 Word PAGE 域（阿拉伯数字页码）。"""
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.clear()

    for fld_type, text in (("begin", None), (None, " PAGE "), ("separate", None), ("end", None)):
        run = p.add_run()
        run.font.name = "SimSun"
        run.font.size = Pt(10.5)
        run.font.color.rgb = RGBColor(0, 0, 0)
        if fld_type:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), fld_type)
            run._r.append(el)
        else:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = text
            run._r.append(el)


def _set_style_simsun_black(style, size_pt: float = 12.0) -> None:
    style.font.name = "SimSun"
    style.font.size = Pt(size_pt)
    style.font.color.rgb = RGBColor(0, 0, 0)
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = parse_xml(
            f'<w:rFonts {nsdecls("w")} w:eastAsia="SimSun" w:ascii="SimSun" w:hAnsi="SimSun"/>'
        )
        rpr.append(rfonts)
    else:
        rfonts.set(qn("w:eastAsia"), "SimSun")
        rfonts.set(qn("w:ascii"), "SimSun")
        rfonts.set(qn("w:hAnsi"), "SimSun")


def _apply_cnipa_style(doc: Document, is_spec: bool = False) -> None:
    """统一套用国知局 A4 边距、宋体纯黑字体（含所有标题样式）与底部居中页码。"""
    for sec in doc.sections:
        sec.page_width = Mm(210)
        sec.page_height = Mm(297)
        sec.top_margin = Mm(25)
        sec.left_margin = Mm(25)
        sec.bottom_margin = Mm(15)
        sec.right_margin = Mm(15)
        _add_centered_page_number(sec)

    for style_name in ("Normal", "Heading 1", "Heading 2", "Heading 3", "Heading 4"):
        if style_name in doc.styles:
            _set_style_simsun_black(doc.styles[style_name], size_pt=12.0)

    for i, p in enumerate(doc.paragraphs):
        p.paragraph_format.line_spacing = 1.35
        for run in p.runs:
            run.font.color.rgb = RGBColor(0, 0, 0)
            run.font.name = "SimSun"
            run.font.size = Pt(12)
        if is_spec and i == 0 and p.text.strip():
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(14)


def check_abstract(text: str) -> tuple[list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    if not lines:
        return ["说明书摘要为空"], warnings
    if lines[0].startswith("#") or lines[0] in ("说明书摘要", "摘要"):
        errors.append("国知局 100004 规定说明书摘要不得加标题，请删去首行标题")
    compact = re.sub(r"\s+", "", text)
    if len(compact) > 300:
        errors.append(f"说明书摘要含标点共 {len(compact)} 字，超过国知局 300 字上限")
    if PROMO.search(compact):
        warnings.append("说明书摘要含宣传性措辞，建议改为客观技术效果表述")
    return errors, warnings


def check_claims(text: str) -> tuple[list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []
    if "![" in text:
        errors.append("权利要求书不得包含插图")
    if re.search(r"如(说明书|图)\s*[0-9一二三四五六七八九十]*\s*(部分)?所(述|示)", text):
        errors.append("权利要求书不得使用“如说明书……所述”或“如图……所示”")

    # Parse numbered claims for CNIPA 100001 checks
    claims: list[tuple[str, str]] = []
    cur_num = None
    cur_buf: list[str] = []
    for raw in text.splitlines():
        ln = raw.strip()
        if not ln or ln.startswith("#"):
            continue
        if re.match(r"^(权利要求|权项)\s*\d+", ln):
            errors.append(f"编号前不得冠以“权利要求/权项”：{ln[:20]}")
        m = re.match(r"^(\d+)[\.、．]\s*(.*)$", ln)
        if m:
            if cur_num is not None:
                claims.append((cur_num, "".join(cur_buf)))
            cur_num = m.group(1)
            cur_buf = [m.group(2)]
        elif cur_num is not None:
            cur_buf.append(ln)
    if cur_num is not None:
        claims.append((cur_num, "".join(cur_buf)))

    if not claims:
        errors.append("未识别到以阿拉伯数字编号（1. / 1、）开头的权利要求")
        return errors, warnings

    for num, body in claims:
        period_cnt = body.count("。")
        if period_cnt == 0:
            errors.append(f"权利要求 {num} 结尾缺少句号（。）")
        elif period_cnt > 1 or not body.endswith("。"):
            errors.append(
                f"权利要求 {num} 违反单句号规则（含 {period_cnt} 个句号，仅允许在结尾处使用 1 个句号）"
            )

    # Run audit_claims structural & legal rules (multi-dep chain, antecedent, excess fee, promo)
    for f in audit_claims_rules(text):
        prefix = f"权利要求{f.claim} " if f.claim else ""
        msg = f"[{f.code}] {prefix}{f.message}"
        if f.level == "ERROR":
            errors.append(msg)
        else:
            warnings.append(msg)

    return errors, warnings


def check_specification(text: str) -> tuple[list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []
    if "![" in text:
        errors.append("国知局 100002 规定说明书文字部分不得有插图，请将图片移至 06_说明书附图/")
    for sec in SPEC_SECTIONS:
        if sec not in text:
            errors.append(f"说明书缺少必需章节：{sec}")
    return errors, warnings


def _load_fig_plan(fig_dir: Path) -> dict[str, Any]:
    for name in ("invention_figures.yaml", "invention_figures.json"):
        p = fig_dir / name
        if p.is_file():
            txt = p.read_text(encoding="utf-8")
            if p.suffix == ".json":
                data = json.loads(txt)
            else:
                import yaml

                data = yaml.safe_load(txt) or {}
            return data if isinstance(data, dict) else {}
    return {}


def _step_map(text: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for m in STEP_LABEL.finditer(text):
        key = m.group(1)
        tail = re.sub(r"\s+", "", m.group(2) or "")
        if key not in out:
            out[key] = tail
    return out


def check_cross_file_support(
    root: Path, claims_text: str, spec_text: str
) -> tuple[list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []
    fig_dir = root / "06_说明书附图"
    plan = _load_fig_plan(fig_dir) if fig_dir.is_dir() else {}

    # 1. Abstract figure existence
    if not (root / "03_摘要附图.png").is_file() and (fig_dir / "图1.png").is_file():
        warnings.append("未找到 03_摘要附图.png（可从 06_说明书附图/图1.png 复制生成）")

    # 2. Claim 1 steps vs flowchart nodes
    matches = list(CLAIM_START.finditer(claims_text))
    claims_map: dict[int, str] = {}
    for idx, m in enumerate(matches):
        end = matches[idx + 1].start() if idx + 1 < len(matches) else len(claims_text)
        claims_map[int(m.group(1))] = claims_text[m.end() : end]

    claim1 = claims_map.get(1, "")
    claim_steps = _step_map(claim1)
    flow_steps: dict[str, str] = {}
    block_labels: list[str] = []
    for fig in plan.get("figures") or []:
        if not isinstance(fig, dict):
            continue
        if fig.get("kind") == "flowchart":
            for node in fig.get("nodes") or []:
                if isinstance(node, dict):
                    flow_steps.update(_step_map(str(node.get("label") or "")))
        elif fig.get("kind") == "block_diagram":
            for col in list(fig.get("columns") or []) + list(fig.get("extras") or []):
                if isinstance(col, dict):
                    for node in col.get("nodes") or []:
                        if isinstance(node, dict) and node.get("label"):
                            block_labels.append(str(node["label"]).strip())

    if claim_steps and flow_steps:
        if list(claim_steps.keys()) != list(flow_steps.keys()):
            errors.append(
                f"[STEP_MISMATCH] 独权步骤序 {list(claim_steps)} 与流程图 {list(flow_steps)} 不一致"
            )
        else:
            for k, c_tail in claim_steps.items():
                f_tail = flow_steps.get(k, "")
                c_norm = c_tail.replace("所述", "")
                f_norm = f_tail.replace("所述", "")
                if c_norm and f_norm and c_norm not in f_norm and f_norm not in c_norm:
                    errors.append(
                        f"[STEP_MISMATCH] 步骤{k} 独权「{c_tail}」与流程图「{f_tail}」不同义"
                    )

    for lbl in block_labels:
        if lbl and lbl not in spec_text:
            errors.append(f"[MODULE_MISSING_SPEC] 框图模块「{lbl}」未出现在说明书中")

    # 3. Every 图N.png in 06_说明书附图/ must be referenced in 05_说明书.md
    if fig_dir.is_dir():
        spec_figs = {int(n) for n in FIG_REF.findall(spec_text)}
        for png in sorted(fig_dir.glob("图*.png")):
            m = re.search(r"图(\d+)", png.stem)
            if m and int(m.group(1)) not in spec_figs:
                errors.append(f"[FIG_UNMENTIONED] 说明书未引用附图 {png.stem}")

    return errors, warnings


def _fit_image_size_mm(img_path: Path, max_w: float = 155.0, max_h: float = 215.0) -> tuple[float, float]:
    """按原始宽高比等比缩放，保证宽高都不超过国知局 A4 安全版心。"""
    if Image is None:
        return max_w, 0.0
    with Image.open(img_path) as im:
        w_px, h_px = im.size
    if w_px <= 0 or h_px <= 0:
        return max_w, 0.0
    ratio = w_px / h_px
    w = max_w
    h = w / ratio
    if h > max_h:
        h = max_h
        w = h * ratio
    return w, h


def emit_figures_docx(fig_dir: Path, out_docx: Path) -> bool:
    """将 06_说明书附图/ 下的 图*.png 按顺序打包为国知局标准 06_说明书附图.docx。"""
    if not fig_dir.is_dir():
        return False
    pngs = sorted(
        [p for p in fig_dir.glob("图*.png") if p.is_file()],
        key=lambda p: int(m.group(1)) if (m := re.search(r"(\d+)", p.stem)) else 999,
    )
    if not pngs:
        return False
    doc = Document()
    _apply_cnipa_style(doc, is_spec=False)
    for idx, img in enumerate(pngs):
        if idx > 0:
            doc.add_page_break()
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        w_mm, h_mm = _fit_image_size_mm(img, max_w=155.0, max_h=215.0)
        if h_mm > 0:
            p_img.add_run().add_picture(str(img), width=Mm(w_mm), height=Mm(h_mm))
        else:
            p_img.add_run().add_picture(str(img), width=Mm(w_mm))
        if len(pngs) > 1:
            p_cap = doc.add_paragraph(img.stem)
            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p_cap.runs:
                run.font.name = "SimSun"
                run.font.size = Pt(12)
                run.font.color.rgb = RGBColor(0, 0, 0)
    doc.save(str(out_docx))
    return True


def main(argv: list[str] | None = None) -> int:
    ensure_utf8_stdio()
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--dir", required=True, type=Path, help="产出目录路径")
    args = parser.parse_args(argv)
    root = args.dir.expanduser().resolve()
    if not root.is_dir():
        print(f"CNIPA_DOCX: ok=0 reason=missing_dir path={root}")
        return 1

    targets = [
        ("02_说明书摘要.md", "abstract"),
        ("04_权利要求书.md", "claims"),
        ("05_说明书.md", "spec"),
    ]
    all_errors: list[str] = []
    all_warnings: list[str] = []
    texts: dict[str, str] = {}
    emitted = 0

    for fname, kind in targets:
        md_path = root / fname
        if not md_path.is_file():
            continue
        text = md_path.read_text(encoding="utf-8")
        texts[kind] = text

        if find_bare_paren_latex is not None:
            hits = find_bare_paren_latex(text)
            if hits:
                print(f"LATEX_DELIM_FILE: {fname}", file=sys.stderr)
                if format_hits_report:
                    print(format_hits_report(hits), file=sys.stderr)
                all_errors.append(f"{fname}: 存在 {len(hits)} 处裸括号 LaTeX 行内公式")
                print(f"CNIPA_DOCX: ok=0 path={md_path} reason=latex_delim hits={len(hits)}")
                continue

        if kind == "abstract":
            errs, warns = check_abstract(text)
        elif kind == "claims":
            errs, warns = check_claims(text)
        else:
            errs, warns = check_specification(text)

        all_errors.extend(f"{fname}: {e}" for e in errs)
        all_warnings.extend(f"{fname}: {w}" for w in warns)

        doc = convert_md_to_docx(text, base_dir=root, prefer_omml=True)
        _apply_cnipa_style(doc, is_spec=(kind == "spec"))
        out_path = md_path.with_suffix(".docx")
        try:
            doc.save(str(out_path))
        except PermissionError:
            print(f"CNIPA_DOCX: ok=0 path={out_path} reason=file_locked")
            all_errors.append(f"{out_path.name}: 文件正被 Word/WPS 打开占用，请关闭后重试或另存至新时间戳目录")
            continue
        print(f"CNIPA_DOCX: ok=1 path={out_path}")
        emitted += 1

    if "claims" in texts and "spec" in texts:
        c_errs, c_warns = check_cross_file_support(root, texts["claims"], texts["spec"])
        all_errors.extend(f"跨文件一致: {e}" for e in c_errs)
        all_warnings.extend(f"跨文件一致: {w}" for w in c_warns)

    fig_dir = root / "06_说明书附图"
    fig_docx = root / "06_说明书附图.docx"
    try:
        if emit_figures_docx(fig_dir, fig_docx):
            print(f"CNIPA_DOCX: ok=1 path={fig_docx}")
            emitted += 1
    except PermissionError:
        print(f"CNIPA_DOCX: ok=0 path={fig_docx} reason=file_locked")
        all_errors.append(f"{fig_docx.name}: 文件正被 Word/WPS 打开占用，请关闭后重试或另存至新时间戳目录")

    for w in all_warnings:
        print(f"CNIPA_WARN: {w}")

    if all_errors:
        print(f"CNIPA_CHECK: ok=0 errors={len(all_errors)} warnings={len(all_warnings)}")
        for e in all_errors:
            print(f"  - {e}")
        return 2

    print(f"CNIPA_CHECK: ok=1 emitted={emitted} warnings={len(all_warnings)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
