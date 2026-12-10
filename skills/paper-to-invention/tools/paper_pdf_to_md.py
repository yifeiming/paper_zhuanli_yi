#!/usr/bin/env python
"""面向双栏/单栏学术论文 PDF 的结构化 Markdown 抽取脚本。

解决通用 PDF 抽取在 IEEE / CVPR / ACL / Elsevier 双栏论文中左右栏文字穿插的问题：
- 基于版面块坐标识别跨栏全宽块（标题、摘要、跨栏图表）与左/右两栏正文块
- 按「顶部全宽块 -> 左栏自上而下 -> 右栏自上而下 -> 底部全宽块」顺序重组文本
- 尝试提取页面表格为 Markdown 表格，便于保留实验主表与消融对比表

用法：
  python skills/paper-to-invention/tools/paper_pdf_to_md.py -i paper.pdf -o outputs/paper_raw.md
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

import fitz

_HERE = Path(__file__).resolve().parent
_APP_TOOLS = _HERE.parent.parent / "patent-application" / "tools"
if str(_APP_TOOLS) not in sys.path:
    sys.path.insert(0, str(_APP_TOOLS))

from stdio_utf8 import ensure_utf8_stdio


def _clean_block_text(text: str) -> str:
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    merged: list[str] = []
    for ln in lines:
        if merged and merged[-1].endswith("-") and not merged[-1].endswith("--"):
            merged[-1] = merged[-1][:-1] + ln
        else:
            merged.append(ln)
    return " ".join(merged) if all(ord(c) < 128 or c in "—–“”‘’•·" for c in "".join(merged)[:40]) else "\n".join(merged)


def _extract_page_ordered(page: fitz.Page) -> str:
    pw = page.rect.width
    ph = page.rect.height
    mid_x = pw * 0.5
    raw_blocks = page.get_text("blocks")

    text_blocks = []
    for b in raw_blocks:
        x0, y0, x1, y1, txt, _bno, btype = b
        if btype != 0:
            continue
        clean = txt.strip()
        if not clean:
            continue
        # Skip tiny page numbers at extreme header/footer margins
        if (y1 < ph * 0.05 or y0 > ph * 0.95) and len(clean) <= 6 and clean.isdigit():
            continue
        text_blocks.append((x0, y0, x1, y1, clean))

    if not text_blocks:
        return ""

    # Determine if page is predominantly two-column
    left_narrow = [b for b in text_blocks if b[2] <= mid_x + pw * 0.04 and (b[2] - b[0]) < pw * 0.52]
    right_narrow = [b for b in text_blocks if b[0] >= mid_x - pw * 0.04 and (b[2] - b[0]) < pw * 0.52]
    is_two_col = len(left_narrow) >= 2 and len(right_narrow) >= 2

    if not is_two_col:
        ordered = sorted(text_blocks, key=lambda b: (round(b[1], 1), round(b[0], 1)))
        return "\n\n".join(_clean_block_text(b[4]) for b in ordered)

    # Split into full-width top, left col, right col, full-width bottom
    col_top_y = min(b[1] for b in (left_narrow + right_narrow))
    col_bot_y = max(b[3] for b in (left_narrow + right_narrow))

    top_wide, left_col, right_col, mid_wide, bot_wide = [], [], [], [], []
    for b in text_blocks:
        x0, y0, x1, y1, _ = b
        width = x1 - x0
        spans_center = x0 < mid_x - pw * 0.05 and x1 > mid_x + pw * 0.05 and width > pw * 0.52
        if spans_center:
            if y1 <= col_top_y + 15:
                top_wide.append(b)
            elif y0 >= col_bot_y - 15:
                bot_wide.append(b)
            else:
                mid_wide.append(b)
        elif (x0 + x1) / 2.0 < mid_x:
            left_col.append(b)
        else:
            right_col.append(b)

    ordered = (
        sorted(top_wide, key=lambda b: b[1])
        + sorted(left_col, key=lambda b: b[1])
        + sorted(right_col, key=lambda b: b[1])
        + sorted(mid_wide, key=lambda b: b[1])
        + sorted(bot_wide, key=lambda b: b[1])
    )
    return "\n\n".join(_clean_block_text(b[4]) for b in ordered)


def _extract_tables_md(page: fitz.Page) -> list[str]:
    out: list[str] = []
    if not hasattr(page, "find_tables"):
        return out
    try:
        tabs = page.find_tables()
    except Exception:
        return out
    for idx, tab in enumerate(tabs.tables, start=1):
        rows = tab.extract()
        if not rows or len(rows) < 2:
            continue
        norm_rows = []
        for r in rows:
            cells = [(c or "").replace("\n", " ").strip() for c in r]
            if any(cells):
                norm_rows.append(cells)
        if len(norm_rows) < 2:
            continue
        ncol = max(len(r) for r in norm_rows)
        md_lines = [f"<!-- Detected Table {idx} -->"]
        header = norm_rows[0] + [""] * (ncol - len(norm_rows[0]))
        md_lines.append("| " + " | ".join(header) + " |")
        md_lines.append("| " + " | ".join(["---"] * ncol) + " |")
        for r in norm_rows[1:]:
            row = r + [""] * (ncol - len(r))
            md_lines.append("| " + " | ".join(row) + " |")
        out.append("\n".join(md_lines))
    return out


def convert_pdf(pdf_path: Path, out_md: Path) -> int:
    doc = fitz.open(str(pdf_path))
    parts = [f"# {pdf_path.stem}", f"> Source PDF: `{pdf_path.name}` ({len(doc)} pages)", ""]
    for i, page in enumerate(doc, start=1):
        parts.append(f"<!-- Page {i} -->")
        body = _extract_page_ordered(page)
        if body:
            parts.append(body)
        tables = _extract_tables_md(page)
        for t in tables:
            parts.append("")
            parts.append(t)
        parts.append("")
    out_md.parent.mkdir(parents=True, exist_ok=True)
    out_md.write_text("\n".join(parts), encoding="utf-8")
    return len(doc)


def main(argv: list[str] | None = None) -> int:
    ensure_utf8_stdio()
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("-i", "--input", required=True, type=Path, help="输入学术论文 PDF 路径")
    parser.add_argument("-o", "--output", required=True, type=Path, help="输出 Markdown 路径")
    args = parser.parse_args(argv)
    pdf_path = args.input.expanduser().resolve()
    if not pdf_path.is_file():
        print(f"PAPER_PDF: ok=0 reason=missing_file path={pdf_path}")
        return 1
    pages = convert_pdf(pdf_path, args.output.expanduser().resolve())
    print(f"PAPER_PDF: ok=1 pages={pages} output={args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
