#!/usr/bin/env python3
"""Generate 如何走出失眠.pdf — A5, content + 100 mood log pages, using fpdf2"""

from fpdf import FPDF
from fpdf.enums import TableCellFillMode
import datetime
import os
import re

# ── font paths ──
HEITI = '/System/Library/Fonts/STHeiti Medium.ttc'
SONGTI = '/System/Library/Fonts/Supplemental/Songti.ttc'

# ── custom PDF class ──
class InsomniaPDF(FPDF):
    def __init__(self):
        super().__init__('P', 'mm', 'A5')
        self.set_auto_page_break(True, 15)
        # Register fonts
        self.add_font('Heiti', '', HEITI)
        self.add_font('Songti', '', SONGTI)
        self.in_moodlog = False

    def header(self):
        pass

    def footer(self):
        if self.page_no() > 0:
            self.set_y(-12)
            self.set_font('Heiti', '', 8)
            self.set_text_color(180, 180, 180)
            self.cell(0, 10, str(self.page_no()), align='C')

    def write_heading(self, text, level=1):
        """Write a heading with Heiti font."""
        self.set_text_color(26, 26, 26)
        if level == 1:
            self.set_font('Heiti', '', 18)
            self.ln(6)
            self.multi_cell(0, 9, text)
            self.ln(3)
        elif level == 2:
            self.set_font('Heiti', '', 14)
            self.ln(4)
            self.multi_cell(0, 7, text)
            self.ln(2)
        elif level == 3:
            self.set_font('Heiti', '', 12)
            self.ln(3)
            self.multi_cell(0, 6.5, text)
            self.ln(1)

    def write_paragraph(self, text, indent=True):
        """Write a body paragraph with Songti, handling inline **bold** and *italic*."""
        self.set_text_color(26, 26, 26)
        self.set_font('Songti', '', 11)

        # Calculate line width
        left = self.l_margin
        effective_w = self.w - self.l_margin - self.r_margin

        # Build the paragraph line by line with inline formatting
        if indent:
            self.cell(7, 0, '')  # 2-char indent (~7mm for 11pt)

        x_start = self.get_x()
        y_start = self.get_y()

        # Parse and render inline formatting
        segments = self._parse_inline(text)
        self._render_inline_segments(segments, effective_w, x_start)
        self.ln(2)

    def _parse_inline(self, text):
        """Parse text into segments: (text, bold, italic)."""
        segments = []
        remaining = text
        while remaining:
            bold_match = re.match(r'^(.*?)\*\*(.+?)\*\*', remaining)
            italic_match = re.match(r'^(.*?)\*(.+?)\*', remaining)

            if bold_match:
                if bold_match.group(1):
                    segments.append((bold_match.group(1), False, False))
                segments.append((bold_match.group(2), True, False))
                remaining = remaining[bold_match.end():]
            elif italic_match:
                if italic_match.group(1):
                    segments.append((italic_match.group(1), False, False))
                segments.append((italic_match.group(2), False, True))
                remaining = remaining[italic_match.end():]
            else:
                segments.append((remaining, False, False))
                break
        return segments

    def _render_inline_segments(self, segments, effective_w, x_start):
        """Render segments with word-wrap. Bold→Heiti, italic→underline."""
        for text, bold, italic in segments:
            if bold:
                self.set_font('Heiti', '', 11)
            else:
                self.set_font('Songti', '', 11)

            self.multi_cell(effective_w, 6, text, align='L')

    def write_blockquote(self, text):
        """Write a blockquote with grey background and indent."""
        self.set_fill_color(245, 245, 245)
        self.set_text_color(80, 80, 80)
        self.set_font('Songti', '', 10)

        left = self.l_margin + 8
        effective_w = self.w - self.l_margin - self.r_margin - 12

        self.set_x(left)
        y_before = self.get_y()
        self.multi_cell(effective_w, 5.5, text)
        y_after = self.get_y()

        # Draw grey background rectangle
        h = y_after - y_before + 2
        self.set_fill_color(245, 245, 245)
        self.rect(left - 4, y_before - 1, effective_w + 8, h + 2, 'F')

        # Draw left border
        self.set_draw_color(200, 200, 200)
        self.set_line_width(0.6)
        self.line(left - 4, y_before - 1, left - 4, y_after + 1)

        self.set_text_color(26, 26, 26)
        self.ln(2)

    def write_list_item(self, text):
        """Write a numbered or plain list item."""
        self.set_text_color(26, 26, 26)
        self.set_font('Songti', '', 11)
        self.cell(6, 0, '')
        self.multi_cell(self.w - self.l_margin - self.r_margin - 6, 6, text)
        self.ln(1)

    def mood_log_page(self, date_full, day_num):
        """Render one full mood log page."""
        self.add_page()
        self.in_moodlog = True

        # Date heading
        self.set_text_color(51, 51, 51)
        self.set_font('Heiti', '', 13)
        self.cell(0, 10, date_full, align='C')
        self.ln(14)

        # Table setup
        col_w = [22, self.w - self.l_margin - self.r_margin - 22]
        row_h = [18, 18, 18, 12, 30, 16]
        labels = ['情境', '情绪', '自动思维', '认知扭曲', '理性回应', '结果']
        placeholders = [
            '描述发生了什么事，导致了不愉快的情绪。\n（时间、地点、事件）',
            '你感受到什么情绪？\n（悲伤、焦虑、愤怒、内疚、羞耻……）\n每种情绪的强度评分（0-100%）：',
            '情绪出现时，你脑海中闪过了什么念头？\n（例如："我永远好不了了""我就是个废物"）',
            '你的自动思维属于哪一种？\n对照十大认知扭曲，见我之前给你买的摆件。',
            '针对每一个自动思维，写出客观、理性的回应。\n（如果是朋友遇到同样的事，你会怎么对他/她说？）',
            '重新评估情绪的强度（0-100%）。\n有什么新的感受或认识？',
        ]

        for i in range(6):
            y_before = self.get_y()

            # Label cell
            self.set_fill_color(250, 250, 250)
            self.set_text_color(26, 26, 26)
            self.set_font('Heiti', '', 10)

            x0 = self.get_x()
            y0 = self.get_y()
            self.rect(x0, y0, col_w[0], row_h[i], 'D')
            self.set_xy(x0, y0 + (row_h[i] - 5) / 2)
            self.cell(col_w[0], 5, labels[i], align='C')

            # Content cell
            self.set_text_color(153, 153, 153)
            self.set_font('Songti', '', 9)
            x1 = x0 + col_w[0]
            self.rect(x1, y0, col_w[1], row_h[i], 'D')

            # Placeholder text inside content cell
            self.set_xy(x1 + 1.5, y0 + 1.5)
            self.multi_cell(col_w[1] - 3, 4.5, placeholders[i])

            self.set_xy(x0, y0 + row_h[i])

        self.ln(4)

        # Day counter
        self.set_text_color(187, 187, 187)
        self.set_font('Songti', '', 8)
        self.cell(0, 5, f'第 {day_num} / 100 天', align='R')
        self.ln(8)

        # Daily check
        self.set_text_color(26, 26, 26)
        self.set_font('Heiti', '', 11)
        self.cell(0, 6, '今天冥想和阅读了吗？')
        self.ln(8)

        self.set_font('Songti', '', 11)
        self.cell(8, 0, '')
        self.cell(0, 6, '阅读三十分钟  □')
        self.ln(7)
        self.cell(8, 0, '')
        self.cell(0, 6, '冥想10分钟  □')
        self.ln(4)


# ── build PDF ──
def build_pdf():
    pdf = InsomniaPDF()
    pdf.set_left_margin(18)
    pdf.set_right_margin(15)
    pdf.set_top_margin(15)

    # ── read markdown ──
    md_path = os.path.join(os.path.dirname(__file__), '如何走出失眠.md')
    with open(md_path, 'r', encoding='utf-8') as f:
        content = f.read()

    lines = content.strip().split('\n')

    # ── render content ──
    i = 0
    pdf.add_page()

    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        # Empty line
        if not stripped:
            i += 1
            continue

        # Blockquote
        if stripped.startswith('>'):
            bq_lines = []
            while i < len(lines) and lines[i].strip().startswith('>'):
                bq_lines.append(lines[i].strip()[1:].strip())
                i += 1
            pdf.write_blockquote(' '.join(bq_lines))
            continue

        # Heading 1
        if stripped.startswith('# '):
            pdf.write_heading(stripped[2:], level=1)
            i += 1
            continue

        # Heading 2
        if stripped.startswith('## '):
            pdf.write_heading(stripped[3:], level=2)
            i += 1
            continue

        # Heading 3
        if stripped.startswith('### '):
            pdf.write_heading(stripped[4:], level=3)
            i += 1
            continue

        # Regular paragraph
        pdf.write_paragraph(stripped)
        i += 1

    # ── emotion log title page ──
    pdf.add_page()
    pdf.ln(60)
    pdf.set_text_color(26, 26, 26)
    pdf.set_font('Heiti', '', 22)
    pdf.cell(0, 12, '情绪日志', align='C')
    pdf.ln(16)
    pdf.set_text_color(102, 102, 102)
    pdf.set_font('Songti', '', 11)
    pdf.cell(0, 7, '每天睡前花10分钟填写，坚持100天，你会看到巨大的改变。', align='C')

    # ── 100 mood log pages ──
    start_date = datetime.date(2026, 6, 21)
    weekday_names = ['一', '二', '三', '四', '五', '六', '日']

    for day in range(100):
        current_date = start_date + datetime.timedelta(days=day)
        date_str = f'{current_date.year}年{current_date.month}月{current_date.day}日'
        weekday = weekday_names[current_date.weekday()]
        date_full = f'{date_str}  星期{weekday}  第{day + 1}天'

        pdf.mood_log_page(date_full, day + 1)

    # ── save ──
    pdf_path = os.path.join(os.path.dirname(__file__), '如何走出失眠（打印版）.pdf')
    pdf.output(pdf_path)
    print(f'✅ PDF 已生成: {pdf_path}')
    print(f'   正文 + {100} 页情绪日志（日期从 {start_date} 开始）')
    print(f'   总页数: {pdf.page_no()}')


if __name__ == '__main__':
    build_pdf()
