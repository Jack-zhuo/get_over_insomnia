#!/usr/bin/env python3
"""生成《如何走出失眠》Word 文档：正文 + 100页情绪日志"""

from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import datetime
import re
import os

# ── helpers ─────────────────────────────────────────────────────

def set_cell_border(cell, **kwargs):
    """Set cell border. Usage: set_cell_border(cell, top={"sz": 12, "val": "single", "color": "000000"})"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = parse_xml(f'<w:tcBorders {nsdecls("w")}></w:tcBorders>')
    for edge, attrs in kwargs.items():
        el = parse_xml(
            f'<w:{edge} {nsdecls("w")} w:val="{attrs.get("val", "single")}" '
            f'w:sz="{attrs.get("sz", 4)}" w:space="0" '
            f'w:color="{attrs.get("color", "000000")}"/>'
        )
        tcBorders.append(el)
    tcPr.append(tcBorders)


def set_no_border(cell):
    """Remove borders from cell."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = parse_xml(f'<w:tcBorders {nsdecls("w")}></w:tcBorders>')
    for edge in ['top', 'left', 'bottom', 'right']:
        el = parse_xml(f'<w:{edge} {nsdecls("w")} w:val="nil"/>')
        tcBorders.append(el)
    tcPr.append(tcBorders)


def add_run(paragraph, text, bold=False, italic=False, size=None, font_name=None, color=None):
    """Add a styled run to a paragraph."""
    run = paragraph.add_run(text)
    run.bold = bold
    run.italic = italic
    if size:
        run.font.size = size
    if font_name:
        run.font.name = font_name
        run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
    if color:
        run.font.color.rgb = color
    return run


def set_paragraph_spacing(paragraph, before=0, after=0, line_spacing=None):
    """Set paragraph spacing."""
    pf = paragraph.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if line_spacing:
        pf.line_spacing = line_spacing


# ── main document builder ────────────────────────────────────────

def build_document():
    doc = Document()

    # ── page setup ──
    section = doc.sections[0]
    section.page_width = Cm(14.8)   # A5 width — book-like
    section.page_height = Cm(21)    # A5 height
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    section.left_margin = Cm(1.8)
    section.right_margin = Cm(1.5)

    # ── set default font ──
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Times New Roman'
    font.size = Pt(11)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    pf = style.paragraph_format
    pf.line_spacing = 1.5

    # ── parse markdown content ──
    md_path = os.path.join(os.path.dirname(__file__), '如何走出失眠.md')
    with open(md_path, 'r', encoding='utf-8') as f:
        content = f.read()

    lines = content.strip().split('\n')

    # State tracking
    in_blockquote = False
    blockquote_lines = []

    def flush_blockquote():
        nonlocal blockquote_lines
        if blockquote_lines:
            full_text = ' '.join(blockquote_lines)
            # Blockquote: indented paragraph with subtle shading
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.8)
            p.paragraph_format.right_indent = Cm(0.5)
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(4)
            add_run(p, full_text, size=Pt(10))
            # Add shading
            pPr = p._element.get_or_add_pPr()
            shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F5F5F5" w:val="clear"/>')
            pPr.append(shd)
            blockquote_lines = []

    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        # Empty line
        if not stripped:
            flush_blockquote()
            i += 1
            continue

        # Blockquote continuation
        if in_blockquote and stripped.startswith('>'):
            blockquote_lines.append(stripped[1:].strip())
            i += 1
            continue
        elif in_blockquote and not stripped.startswith('>'):
            flush_blockquote()
            in_blockquote = False
            # Fall through to process this line

        # Start of blockquote
        if stripped.startswith('>'):
            in_blockquote = True
            blockquote_lines = [stripped[1:].strip()]
            # Check for multi-line blockquote separated by ">" then ">" on next line
            j = i + 1
            while j < len(lines) and lines[j].strip().startswith('>'):
                blockquote_lines.append(lines[j].strip()[1:].strip())
                j += 1
            full_text = ' '.join(blockquote_lines)
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.8)
            p.paragraph_format.right_indent = Cm(0.5)
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(4)
            add_run(p, full_text, size=Pt(10))
            pPr = p._element.get_or_add_pPr()
            shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F5F5F5" w:val="clear"/>')
            pPr.append(shd)
            blockquote_lines = []
            in_blockquote = False
            i = j
            continue

        # Headings
        if stripped.startswith('# '):
            flush_blockquote()
            h = doc.add_heading(stripped[2:], level=1)
            for run in h.runs:
                run.font.name = 'Times New Roman'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
                run.font.size = Pt(18)
                run.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
            h.paragraph_format.space_before = Pt(24)
            h.paragraph_format.space_after = Pt(12)
            i += 1
            continue

        if stripped.startswith('## '):
            flush_blockquote()
            h = doc.add_heading(stripped[3:], level=2)
            for run in h.runs:
                run.font.name = 'Times New Roman'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
                run.font.size = Pt(14)
            h.paragraph_format.space_before = Pt(18)
            h.paragraph_format.space_after = Pt(8)
            i += 1
            continue

        if stripped.startswith('### '):
            flush_blockquote()
            h = doc.add_heading(stripped[4:], level=3)
            for run in h.runs:
                run.font.name = 'Times New Roman'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
                run.font.size = Pt(12)
            h.paragraph_format.space_before = Pt(14)
            h.paragraph_format.space_after = Pt(6)
            i += 1
            continue

        # Numbered list item
        if re.match(r'^\d+\.\s', stripped):
            flush_blockquote()
            # Extract number and text
            match = re.match(r'^(\d+)\.\s+(.*)', stripped)
            num = match.group(1)
            text = match.group(2)
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.6)
            p.paragraph_format.space_after = Pt(2)
            add_run(p, f'{num}. {text}', size=Pt(11))
            i += 1
            continue

        # Regular paragraph
        flush_blockquote()
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0.7)  # Chinese paragraph indent
        p.paragraph_format.space_after = Pt(2)

        # Parse inline formatting: **bold**, *italic*
        remaining = stripped
        while remaining:
            # Bold
            bold_match = re.match(r'^(.*?)\*\*(.+?)\*\*', remaining)
            if bold_match:
                if bold_match.group(1):
                    add_run(p, bold_match.group(1))
                add_run(p, bold_match.group(2), bold=True)
                remaining = remaining[bold_match.end():]
                continue

            # Italic
            italic_match = re.match(r'^(.*?)\*(.+?)\*', remaining)
            if italic_match:
                if italic_match.group(1):
                    add_run(p, italic_match.group(1))
                add_run(p, italic_match.group(2), italic=True)
                remaining = remaining[italic_match.end():]
                continue

            # Rest
            add_run(p, remaining)
            break

        i += 1

    flush_blockquote()

    # ── PAGE BREAK → mood logs ──
    doc.add_page_break()

    # Section title for mood logs
    h = doc.add_heading('情绪日志', level=1)
    for run in h.runs:
        run.font.name = 'Times New Roman'
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
        run.font.size = Pt(18)
        run.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Intro paragraph for mood log section
    intro = doc.add_paragraph()
    intro.alignment = WD_ALIGN_PARAGRAPH.CENTER
    intro.paragraph_format.space_after = Pt(16)
    add_run(intro, '每天睡前花10分钟填写，坚持100天，你会看到巨大的改变。', size=Pt(10),
            color=RGBColor(0x66, 0x66, 0x66))

    doc.add_page_break()

    # ── generate 100 mood log pages ──
    start_date = datetime.date(2026, 6, 21)

    for day in range(100):
        current_date = start_date + datetime.timedelta(days=day)
        date_str = f'{current_date.year}年{current_date.month}月{current_date.day}日'
        weekday = ['一', '二', '三', '四', '五', '六', '日'][current_date.weekday()]
        date_full = f'{date_str}  星期{weekday}  第{day + 1}天'

        # Page header: date + day number
        dh = doc.add_paragraph()
        dh.alignment = WD_ALIGN_PARAGRAPH.CENTER
        dh.paragraph_format.space_after = Pt(10)
        add_run(dh, date_full, bold=True, size=Pt(13),
                font_name='黑体', color=RGBColor(0x33, 0x33, 0x33))

        # ── mood log table ──
        # Layout: single-column rows with labels on left, writing space on right
        table = doc.add_table(rows=7, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = True

        # Set column widths
        for row in table.rows:
            row.cells[0].width = Cm(2.2)
            row.cells[1].width = Cm(9.8)

        rows_data = [
            ('情境', '描述发生了什么事，导致了不愉快的情绪。（时间、地点、事件）'),
            ('情绪', '你感受到什么情绪？（悲伤、焦虑、愤怒、内疚、羞耻……）\n每种情绪的强度评分（0-100%）：'),
            ('自动思维', '情绪出现时，你脑海中闪过了什么念头？写下来。\n（例如："我永远好不了了""我就是个废物"）'),
            ('认知扭曲', '你的自动思维属于哪一种？\n对照十大认知扭曲，见我之前给你买的摆件。'),
            ('理性回应', '针对每一个自动思维，写出客观、理性的回应。\n（如果是朋友遇到同样的事，你会怎么对他/她说？）\n\n\n\n'),
            ('结果', '重新评估情绪的强度（0-100%）。\n有什么新的感受或认识？'),
            ('', ''),  # footer / notes row
        ]

        for idx, (label, placeholder) in enumerate(rows_data):
            row = table.rows[idx]

            # Label cell
            cell_label = row.cells[0]
            # Clear default paragraph
            cell_label.paragraphs[0].clear()
            p_label = cell_label.paragraphs[0]
            p_label.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf_label = p_label.paragraph_format
            pf_label.space_before = Pt(4)
            pf_label.space_after = Pt(0)
            add_run(p_label, label, bold=True, size=Pt(11), font_name='黑体')

            # Content cell
            cell_content = row.cells[1]
            cell_content.paragraphs[0].clear()
            p_content = cell_content.paragraphs[0]
            pf_content = p_content.paragraph_format
            pf_content.space_before = Pt(4)
            pf_content.space_after = Pt(0)
            add_run(p_content, placeholder, size=Pt(9),
                    color=RGBColor(0x99, 0x99, 0x99))

            # Row height — give plenty of space for writing
            tr = row._tr
            trPr = tr.get_or_add_trPr()
            if idx == 3:  # 认知扭曲 — short row, just a reference
                trPr.append(parse_xml(f'<w:trHeight {nsdecls("w")} w:val="600" w:hRule="atLeast"/>'))
            elif idx == 4:  # 理性回应 — more writing space
                trPr.append(parse_xml(f'<w:trHeight {nsdecls("w")} w:val="1500" w:hRule="atLeast"/>'))
            elif idx == 6:  # footer — tiny
                trPr.append(parse_xml(f'<w:trHeight {nsdecls("w")} w:val="150" w:hRule="atLeast"/>'))
            else:
                trPr.append(parse_xml(f'<w:trHeight {nsdecls("w")} w:val="800" w:hRule="atLeast"/>'))

            # Cell borders
            border_attrs = {"sz": 4, "val": "single", "color": "999999"}
            set_cell_border(cell_label,
                            top=border_attrs, left=border_attrs,
                            bottom=border_attrs, right=border_attrs)
            set_cell_border(cell_content,
                            top=border_attrs, left=border_attrs,
                            bottom=border_attrs, right=border_attrs)

        # Day counter at bottom-right
        footer_p = doc.add_paragraph()
        footer_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        footer_p.paragraph_format.space_before = Pt(6)
        add_run(footer_p, f'第 {day + 1} / 100 天', size=Pt(8),
                color=RGBColor(0xBB, 0xBB, 0xBB))

        # Daily check: meditation & reading
        check_p1 = doc.add_paragraph()
        check_p1.paragraph_format.space_before = Pt(8)
        check_p1.paragraph_format.space_after = Pt(4)
        add_run(check_p1, '今天冥想和阅读了吗？', bold=True, size=Pt(11))

        check_p2 = doc.add_paragraph()
        check_p2.paragraph_format.left_indent = Cm(0.8)
        check_p2.paragraph_format.space_after = Pt(2)
        add_run(check_p2, '阅读三十分钟  □', size=Pt(11))

        check_p3 = doc.add_paragraph()
        check_p3.paragraph_format.left_indent = Cm(0.8)
        check_p3.paragraph_format.space_after = Pt(2)
        add_run(check_p3, '冥想10分钟  □', size=Pt(11))

        # Page break after each mood log (except the last)
        if day < 99:
            doc.add_page_break()

    # ── save ──
    output_path = os.path.join(os.path.dirname(__file__), '如何走出失眠（打印版）.docx')
    doc.save(output_path)
    print(f'✅ 文档已生成: {output_path}')
    print(f'   正文 + {100} 页情绪日志（日期从 {start_date} 开始）')


if __name__ == '__main__':
    build_document()
