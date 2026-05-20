"""
Document Reader, Editor & Converter v4.0
A green, portable desktop app for reading, editing, previewing, and converting documents.

New in v3.0:
- Tab-separated table auto-detection & conversion (preview + all exports)
- Line numbers in editor with current-line highlight
- Find & replace bar (Ctrl+F)
- Word wrap toggle
"""

import os
import sys
import chardet
from pathlib import Path

from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QListWidget, QListWidgetItem, QTextBrowser, QFileDialog,
    QMessageBox, QSplitter, QLabel, QProgressDialog, QMenu,
    QTabWidget, QPlainTextEdit, QStatusBar, QToolBar, QComboBox,
    QInputDialog, QFrame, QLineEdit, QTextEdit,
    QDialog, QFontComboBox, QSpinBox, QFormLayout, QGroupBox
)
from PySide6.QtCore import Qt, QThread, Signal, QUrl, QSize, QTimer, QRect
from PySide6.QtGui import (
    QAction, QIcon, QFont, QDesktopServices, QTextCursor, QKeySequence,
    QShortcut, QPainter, QColor, QTextFormat, QTextDocument
)

import mistune
import ebooklib
from ebooklib import epub
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table as RLTable, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.enums import TA_LEFT, TA_CENTER
from reportlab.lib import colors


# ===================== 预览区通用 CSS =====================
PREVIEW_CSS_TEMPLATE = """
body {
    font-family: {font_family};
    line-height: 1.7;
    color: #333;
    margin: 0;
    padding: 8px;
    word-wrap: break-word;
    overflow-wrap: break-word;
    font-size: {preview_font_size}px;
}
h1, h2, h3, h4, h5, h6 {
    color: #2c3e50;
    margin-top: 24px;
    margin-bottom: 12px;
    font-weight: 600;
}
h1 { font-size: 1.8em; border-bottom: 2px solid #eaecef; padding-bottom: 8px; }
h2 { font-size: 1.5em; border-bottom: 1px solid #eaecef; padding-bottom: 6px; }
h3 { font-size: 1.25em; }
h4 { font-size: 1.1em; }
code {
    background: #f0f0f0;
    padding: 2px 6px;
    border-radius: 3px;
    font-family: Consolas, "Courier New", monospace;
    font-size: 0.88em;
    color: #d63384;
}
pre {
    background: #f6f8fa;
    padding: 14px;
    border-radius: 6px;
    overflow-x: auto;
    border: 1px solid #e1e4e8;
}
pre code {
    background: none;
    padding: 0;
    color: #333;
    font-size: 0.85em;
}
blockquote {
    border-left: 4px solid #dfe2e5;
    margin: 8px 0;
    padding: 8px 16px;
    color: #6a737d;
    font-style: italic;
    background: #f9f9f9;
    border-radius: 0 4px 4px 0;
}
ul, ol { padding-left: 24px; }
li { margin: 4px 0; }
hr { border: none; border-top: 1px solid #e1e4e8; margin: 20px 0; }
a { color: #0366d6; text-decoration: none; }
a:hover { text-decoration: underline; }
img { max-width: 100%; height: auto; border-radius: 4px; margin: 8px 0; }

/* ===== 表格样式 ===== */
table {
    border-collapse: collapse;
    width: 100%;
    margin: 16px 0;
    font-size: 0.95em;
    overflow: hidden;
    border-radius: 6px;
    border: 1px solid #d0d7de;
}
thead {
    background-color: #f6f8fa;
}
th {
    background-color: #f0f3f6;
    font-weight: 600;
    color: #24292f;
    text-align: left;
    padding: 10px 14px;
    border: 1px solid #d0d7de;
    white-space: nowrap;
}
td {
    padding: 8px 14px;
    border: 1px solid #d0d7de;
    color: #333;
    vertical-align: top;
}
tr:nth-child(even) {
    background-color: #f6f8fa;
}
tr:hover {
    background-color: #e8f0fe;
}

/* ===== 任务列表 ===== */
.task-list-item {
    list-style: none;
    margin-left: -20px;
}
"""
PREVIEW_DEFAULT_FONT = '-apple-system, BlinkMacSystemFont, "Segoe UI", "Microsoft YaHei", sans-serif'
PREVIEW_DEFAULT_FONT_SIZE = 16
PREVIEW_CSS_COMPILED = (PREVIEW_CSS_TEMPLATE
    .replace('{font_family}', PREVIEW_DEFAULT_FONT)
    .replace('{preview_font_size}', str(PREVIEW_DEFAULT_FONT_SIZE)))


# ===================== 编辑器样式（仿 VS Code 暗色） =====================
EDITOR_STYLE_TEMPLATE = """
QPlainTextEdit {
    background-color: #1e1e1e;
    color: #d4d4d4;
    font-family: Consolas, "Courier New", monospace;
    font-size: {editor_font_size}px;
    border: none;
    padding: 12px;
    selection-background-color: #264f78;
    selection-color: #ffffff;
}
QPlainTextEdit:focus {
    border: none;
}
"""
EDITOR_STYLE_COMPILED = EDITOR_STYLE_TEMPLATE.replace('{editor_font_size}', '14')


# ===================== 核心工具类：MD解析 + 格式转换 =====================
class MDConverter:
    def __init__(self):
        self.md_parser = mistune.create_markdown(
            renderer=mistune.HTMLRenderer(),
            plugins=['table']
        )

    def read_md(self, file_path):
        """读取MD文件（自动处理编码乱码）"""
        try:
            with open(file_path, 'rb') as f:
                raw = f.read()
                coding = chardet.detect(raw)['encoding']
                if coding is None:
                    coding = 'utf-8'
            return raw.decode(coding, errors='replace')
        except Exception as e:
            return f"文件读取失败: {str(e)}"

    def _preprocess_tables(self, md_text):
        """
        预处理：检测 Tab 分隔的表格（非标准 Markdown），转换为管道符 | 格式。
        这样 mistune 的 table 插件可以正确解析它们。
        只在代码块外部进行转换。
        """
        lines = md_text.split('\n')
        result = []
        i = 0
        while i < len(lines):
            line = lines[i]

            # 跳过围栏代码块（```...```），不转换其中的内容
            if line.startswith('```') or line.startswith('~~~'):
                result.append(line)
                fence = line[:3]
                i += 1
                while i < len(lines):
                    result.append(lines[i])
                    if lines[i].startswith(fence):
                        i += 1
                        break
                    i += 1
                continue

            # 检测是否有 Tab 分隔符（且不是已有的管道表）
            if '\t' in line and '|' not in line:
                # 收集连续的 Tab 行
                j = i
                table_lines = []
                max_tabs = 0
                while j < len(lines) and '\t' in lines[j] and '|' not in lines[j]:
                    if lines[j].startswith('```') or lines[j].startswith('~~~'):
                        break
                    tl = lines[j]
                    table_lines.append(tl)
                    max_tabs = max(max_tabs, tl.count('\t'))
                    j += 1

                # 至少2行 + 至少1个Tab分隔符 = 视为表格
                if len(table_lines) >= 2 and max_tabs >= 1:
                    pipe_table = self._tabs_to_pipe(table_lines, max_tabs + 1)
                    result.extend(pipe_table)
                    i = j
                    continue

            result.append(line)
            i += 1

        return '\n'.join(result)

    def _tabs_to_pipe(self, tab_lines, num_cols):
        """将 Tab 分隔的行转换为管道符 | 表格（插入分隔行）"""
        pipe_lines = []
        for idx, line in enumerate(tab_lines):
            cells = [c.strip() for c in line.split('\t')]
            while len(cells) < num_cols:
                cells.append('')
            cells = cells[:num_cols]
            pipe_lines.append('| ' + ' | '.join(cells) + ' |')
            if idx == 0:
                pipe_lines.append('| ' + ' | '.join(['---'] * num_cols) + ' |')
        return pipe_lines

    def to_html(self, md_text):
        """Markdown → HTML（支持标准表格 + Tab表格）"""
        processed = self._preprocess_tables(md_text)
        return self.md_parser(processed)

    def to_word(self, md_text, save_path):
        """Markdown → Word（.docx），支持标准表格 + Tab表格"""
        md_text = self._preprocess_tables(md_text)
        doc = Document()

        style = doc.styles['Normal']
        font = style.font
        font.name = 'Microsoft YaHei'
        font.size = Pt(11)

        lines = md_text.split('\n')
        i = 0
        while i < len(lines):
            line = lines[i].rstrip()
            if not line:
                i += 1
                continue

            if line.startswith('# '):
                doc.add_heading(line[2:], level=1)
            elif line.startswith('## '):
                doc.add_heading(line[3:], level=2)
            elif line.startswith('### '):
                doc.add_heading(line[4:], level=3)
            elif line.startswith('#### '):
                doc.add_heading(line[5:], level=4)
            elif line.startswith('##### '):
                doc.add_heading(line[6:], level=5)
            elif line.startswith('###### '):
                doc.add_heading(line[7:], level=6)
            elif '|' in line and i + 1 < len(lines) and '---' in lines[i + 1]:
                table_data = self._parse_table(lines, i)
                if table_data:
                    headers, rows, new_i = table_data
                    table = doc.add_table(rows=len(rows) + 1, cols=len(headers))
                    table.style = 'Light Grid Accent 1'
                    table.alignment = WD_TABLE_ALIGNMENT.CENTER
                    for j, h in enumerate(headers):
                        cell = table.rows[0].cells[j]
                        cell.text = h.strip()
                        for paragraph in cell.paragraphs:
                            for run in paragraph.runs:
                                run.bold = True
                    for ri, row in enumerate(rows):
                        for ci, val in enumerate(row):
                            if ci < len(headers):
                                table.rows[ri + 1].cells[ci].text = val.strip()
                    i = new_i
                    continue
            elif line.startswith('```'):
                code_lines = []
                i += 1
                while i < len(lines) and not lines[i].startswith('```'):
                    code_lines.append(lines[i])
                    i += 1
                p = doc.add_paragraph()
                run = p.add_run('\n'.join(code_lines))
                run.font.name = 'Consolas'
                run.font.size = Pt(10)
                run.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
                i += 1
                continue
            elif line.startswith('> '):
                p = doc.add_paragraph()
                run = p.add_run(line[2:])
                run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)
                run.italic = True
            elif line.startswith('- ') or line.startswith('* '):
                doc.add_paragraph(line[2:], style='List Bullet')
            elif len(line) > 2 and line[0].isdigit() and line[1] == '.':
                doc.add_paragraph(line[line.find('.')+1:].strip(), style='List Number')
            elif line.strip() in ('---', '***', '___'):
                doc.add_paragraph('─' * 50)
            else:
                doc.add_paragraph(line)
            i += 1

        doc.save(save_path)

    def _parse_table(self, lines, start_i):
        """解析 Markdown 表格，返回 (headers, rows, new_i)"""
        i = start_i
        table_lines = []
        while i < len(lines) and '|' in lines[i]:
            table_lines.append(lines[i])
            i += 1
        if len(table_lines) < 2:
            return None
        headers = [c.strip() for c in table_lines[0].strip('|').split('|')]
        rows = []
        for tl in table_lines[2:]:
            cells = [c.strip() for c in tl.strip('|').split('|')]
            rows.append(cells)
        return headers, rows, i

    def to_pdf(self, md_text, save_path):
        """Markdown → PDF（使用 reportlab），支持标准表格 + Tab表格"""
        md_text = self._preprocess_tables(md_text)
        doc = SimpleDocTemplate(
            save_path,
            pagesize=A4,
            rightMargin=72, leftMargin=72,
            topMargin=72, bottomMargin=18
        )

        styles = getSampleStyleSheet()
        story = []

        cn_font = 'Helvetica'
        try:
            font_paths = [
                r"C:\Windows\Fonts\msyh.ttc",
                r"C:\Windows\Fonts\simhei.ttf",
                r"C:\Windows\Fonts\simsun.ttc",
                r"C:\Windows\Fonts\msyhbd.ttc",
            ]
            for fp in font_paths:
                if os.path.exists(fp):
                    try:
                        pdfmetrics.registerFont(TTFont('CN', fp))
                        cn_font = 'CN'
                        break
                    except:
                        continue
        except:
            pass

        h1_style = ParagraphStyle('CustomH1', parent=styles['Heading1'], fontName=cn_font, fontSize=18, spaceAfter=12, spaceBefore=12, textColor='black')
        h2_style = ParagraphStyle('CustomH2', parent=styles['Heading2'], fontName=cn_font, fontSize=16, spaceAfter=10, spaceBefore=10, textColor='black')
        h3_style = ParagraphStyle('CustomH3', parent=styles['Heading3'], fontName=cn_font, fontSize=14, spaceAfter=8, spaceBefore=8, textColor='black')
        body_style = ParagraphStyle('CustomBody', parent=styles['Normal'], fontName=cn_font, fontSize=11, spaceAfter=8, leading=16)
        code_style = ParagraphStyle('CustomCode', parent=styles['Normal'], fontName='Courier', fontSize=9, spaceAfter=8, leftIndent=20, textColor='grey')

        lines = md_text.split('\n')
        i = 0
        while i < len(lines):
            line = lines[i].rstrip()
            if not line:
                i += 1
                continue

            if line.startswith('# '):
                story.append(Paragraph(line[2:], h1_style))
            elif line.startswith('## '):
                story.append(Paragraph(line[3:], h2_style))
            elif line.startswith('### '):
                story.append(Paragraph(line[4:], h3_style))
            elif '|' in line and i + 1 < len(lines) and '---' in lines[i + 1]:
                table_data = self._parse_table(lines, i)
                if table_data:
                    headers, rows, new_i = table_data
                    table_content = [headers] + rows
                    try:
                        t = RLTable(table_content)
                        t.setStyle(TableStyle([
                            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#f0f3f6')),
                            ('TEXTCOLOR', (0, 0), (-1, 0), colors.black),
                            ('FONTNAME', (0, 0), (-1, 0), cn_font),
                            ('FONTSIZE', (0, 0), (-1, 0), 11),
                            ('FONTNAME', (0, 1), (-1, -1), cn_font),
                            ('FONTSIZE', (0, 1), (-1, -1), 10),
                            ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#d0d7de')),
                            ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#f6f8fa')]),
                            ('TOPPADDING', (0, 0), (-1, -1), 6),
                            ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
                            ('LEFTPADDING', (0, 0), (-1, -1), 10),
                            ('RIGHTPADDING', (0, 0), (-1, -1), 10),
                        ]))
                        story.append(t)
                        story.append(Spacer(1, 12))
                    except:
                        story.append(Paragraph(str(table_content), body_style))
                    i = new_i
                    continue
            elif line.startswith('```'):
                code_lines = []
                i += 1
                while i < len(lines) and not lines[i].startswith('```'):
                    code_lines.append(lines[i])
                    i += 1
                story.append(Paragraph('<br/>'.join(code_lines), code_style))
                story.append(Spacer(1, 6))
            elif line.startswith('> '):
                story.append(Paragraph(f'<i>{line[2:]}</i>', body_style))
            elif line.startswith('- ') or line.startswith('* '):
                story.append(Paragraph(f'\u2022 {line[2:]}', body_style))
            elif len(line) > 2 and line[0].isdigit() and line[1] == '.':
                story.append(Paragraph(f'{line[0]}. {line[line.find(".")+1:].strip()}', body_style))
            elif line.strip() in ('---', '***', '___'):
                story.append(Spacer(1, 10))
                story.append(Paragraph('\u2500' * 40, body_style))
                story.append(Spacer(1, 10))
            else:
                story.append(Paragraph(line, body_style))
            i += 1

        doc.build(story)

    def to_html_file(self, md_text, save_path):
        """Markdown → HTML 文件"""
        html = self.to_html(md_text)
        full_html = f'''<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Markdown Export</title>
    <style>
{PREVIEW_CSS_COMPILED}
    </style>
</head>
<body>
{html}
</body>
</html>'''
        with open(save_path, 'w', encoding='utf-8') as f:
            f.write(full_html)


# ===================== 多格式文件加载器 =====================
class FileLoader:
    """支持 .md .txt .docx .epub 的统一文件加载器"""
    SUPPORTED_EXTENSIONS = {'.md', '.txt', '.docx', '.epub'}

    @staticmethod
    def read_raw(file_path):
        """用 chardet 检测编码并读取文件原始文本"""
        try:
            with open(file_path, 'rb') as f:
                raw = f.read()
                coding = chardet.detect(raw)['encoding'] or 'utf-8'
            return raw.decode(coding, errors='replace')
        except Exception as e:
            return f"文件读取失败: {str(e)}"

    @staticmethod
    def load_text(file_path):
        """加载 .txt 文件，尝试检测章节并添加锚点"""
        text = FileLoader.read_raw(file_path)
        chapters = []
        lines = text.split('\n')
        chapter_pattern = re.compile(r'^(第[零一二三四五六七八九十百千万\d]+[章回节]|Chapter\s+\d+|CHAPTER\s+\d+)', re.IGNORECASE)
        html_parts = []
        anchor_count = 0
        for line in lines:
            m = chapter_pattern.match(line.strip())
            if m:
                anchor_count += 1
                anchor_id = f'ch-{anchor_count}'
                title = line.strip()
                chapters.append((title, anchor_id))
                html_parts.append(f'<h2 id="{anchor_id}">{title}</h2>')
            else:
                escaped = line.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                html_parts.append(f'<p>{escaped}</p>' if escaped.strip() else '<br>')
        html = '\n'.join(html_parts)
        return text, html, chapters

    @staticmethod
    def load_docx(file_path):
        """加载 .docx 文件，提取段落并转换为 HTML"""
        try:
            doc = Document(file_path)
        except Exception as e:
            return f"文件读取失败: {str(e)}", f'<p>{e}</p>', []

        raw_lines = []
        html_parts = []
        chapters = []
        heading_count = 0

        for para in doc.paragraphs:
            text = para.text.strip()
            raw_lines.append(text)
            if not text:
                html_parts.append('<br>')
                continue

            style_name = para.style.name if para.style else ''
            escaped = text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')

            if style_name.startswith('Heading'):
                heading_count += 1
                anchor_id = f'ch-{heading_count}'
                level = 1
                for c in style_name:
                    if c.isdigit():
                        level = int(c)
                        break
                level = min(level, 6)
                chapters.append((text, anchor_id))
                html_parts.append(f'<h{level} id="{anchor_id}">{escaped}</h{level}>')
            elif style_name == 'Title':
                heading_count += 1
                anchor_id = f'ch-{heading_count}'
                chapters.append((text, anchor_id))
                html_parts.append(f'<h1 id="{anchor_id}">{escaped}</h1>')
            else:
                html_parts.append(f'<p>{escaped}</p>')

        raw_text = '\n'.join(raw_lines)
        html = '\n'.join(html_parts)
        return raw_text, html, chapters

    @staticmethod
    def load_epub(file_path):
        """加载 .epub 文件，提取章节内容和目录"""
        try:
            book = epub.read_epub(file_path)
        except Exception as e:
            return f"文件读取失败: {str(e)}", f'<p>{e}</p>', []

        chapters = []
        try:
            toc = book.toc
        except Exception:
            toc = []

        toc_items = []
        def extract_toc(items, level=0):
            for item in items:
                if isinstance(item, tuple):
                    href = item[1] if len(item) > 1 else ''
                    title = item[0] if item[0] else '未命名章节'
                    toc_items.append((title, href, level))
                    if len(item) > 2 and isinstance(item[2], list):
                        extract_toc(item[2], level + 1)
                elif hasattr(item, 'href'):
                    toc_items.append((getattr(item, 'title', '未命名章节') or '未命名章节', item.href, level))
        extract_toc(toc)

        all_html_parts = []
        chapter_count = 0
        seen_hrefs = set()

        for title, href, level in toc_items:
            if not href:
                continue
            chapter_count += 1
            anchor_id = f'ch-{chapter_count}'
            chapters.append((title, anchor_id))

            if href in seen_hrefs:
                continue
            seen_hrefs.add(href)

            item = book.get_item_with_href(href)
            if item and item.get_type() == ebooklib.ITEM_DOCUMENT:
                content = item.get_content().decode('utf-8', errors='replace')
                first_tag_end = content.find('>')
                if first_tag_end > 0:
                    content = content[:first_tag_end+1] + f'<a id="{anchor_id}"></a>' + content[first_tag_end+1:]
                all_html_parts.append(content)

        if not all_html_parts:
            for item in book.get_items_of_type(ebooklib.ITEM_DOCUMENT):
                chapter_count += 1
                content = item.get_content().decode('utf-8', errors='replace')
                title_match = re.search(r'<title>(.*?)</title>', content, re.IGNORECASE)
                title = title_match.group(1).strip() if title_match else f'章节 {chapter_count}'
                anchor_id = f'ch-{chapter_count}'
                chapters.append((title, anchor_id))
                first_tag_end = content.find('>')
                if first_tag_end > 0:
                    content = content[:first_tag_end+1] + f'<a id="{anchor_id}"></a>' + content[first_tag_end+1:]
                all_html_parts.append(content)

        html = '\n'.join(all_html_parts)
        text = re.sub(r'<[^>]+>', ' ', html)
        text = re.sub(r'\s+', ' ', text).strip()
        return text, html, chapters

# ===================== 行号区域 =====================
class LineNumberArea(QWidget):
    def __init__(self, editor):
        super().__init__(editor)
        self.editor = editor

    def sizeHint(self):
        return QSize(self.editor.line_number_area_width(), 0)

    def paintEvent(self, event):
        self.editor.line_number_area_paint(event)


# ===================== 代码编辑器（行号 + 当前行高亮） =====================
class CodeEditor(QPlainTextEdit):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.line_number_area = LineNumberArea(self)
        self.blockCountChanged.connect(self.update_line_number_area_width)
        self.updateRequest.connect(self.update_line_number_area)
        self.cursorPositionChanged.connect(self.highlight_current_line)
        self.update_line_number_area_width()

    def line_number_area_width(self):
        digits = len(str(max(1, self.blockCount())))
        space = 10 + self.fontMetrics().horizontalAdvance('9') * digits
        return space

    def update_line_number_area_width(self, _=None):
        self.setViewportMargins(self.line_number_area_width(), 0, 0, 0)

    def update_line_number_area(self, rect, dy):
        if dy:
            self.line_number_area.scroll(0, dy)
        else:
            self.line_number_area.update(0, rect.y(),
                                         self.line_number_area.width(), rect.height())
        if rect.contains(self.viewport().rect()):
            self.update_line_number_area_width()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        cr = self.contentsRect()
        self.line_number_area.setGeometry(
            QRect(cr.left(), cr.top(),
                  self.line_number_area_width(), cr.height()))

    def line_number_area_paint(self, event):
        painter = QPainter(self.line_number_area)
        painter.fillRect(event.rect(), QColor("#252526"))

        block = self.firstVisibleBlock()
        block_number = block.blockNumber()
        offset = self.contentOffset()
        top = round(self.blockBoundingGeometry(block).translated(offset).top())
        bottom = top + round(self.blockBoundingRect(block).height())

        font_height = self.fontMetrics().height()
        area_width = self.line_number_area.width()

        while block.isValid() and top <= event.rect().bottom():
            if block.isVisible() and bottom >= event.rect().top():
                number = str(block_number + 1)
                painter.setPen(QColor("#858585"))
                painter.drawText(0, top, area_width - 5, font_height,
                                 Qt.AlignmentFlag.AlignRight, number)

            block = block.next()
            top = bottom
            bottom = top + round(self.blockBoundingRect(block).height())
            block_number += 1

    def highlight_current_line(self):
        extra_selections = []
        if not self.isReadOnly():
            selection = QTextEdit.ExtraSelection()
            selection.format.setBackground(QColor("#2a2d2e"))
            selection.format.setProperty(QTextFormat.Property.FullWidthSelection, True)
            selection.cursor = self.textCursor()
            selection.cursor.clearSelection()
            extra_selections.append(selection)
        self.setExtraSelections(extra_selections)


# ===================== 查找替换栏 =====================
class FindBar(QFrame):
    """编辑器顶部的查找/替换栏，Ctrl+F 显示，Esc 隐藏"""
    find_requested = Signal(str, bool)      # (text, forward: True=next, False=prev)
    replace_requested = Signal(str, str)     # (find_text, replace_text)
    replace_all_requested = Signal(str, str) # (find_text, replace_text)
    close_requested = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setStyleSheet("""
            QFrame#FindBar {
                background-color: #252526;
                border-bottom: 1px solid #3e3e3e;
            }
            QLineEdit {
                background-color: #3c3c3c;
                color: #cccccc;
                border: 1px solid #555555;
                padding: 4px 8px;
                border-radius: 3px;
                font-size: 13px;
            }
            QLineEdit:focus {
                border-color: #007acc;
            }
            QPushButton {
                background-color: transparent;
                color: #cccccc;
                border: 1px solid transparent;
                padding: 4px 10px;
                border-radius: 3px;
                font-size: 12px;
                min-width: 40px;
            }
            QPushButton:hover {
                background-color: #3e3e3e;
            }
            QLabel {
                color: #cccccc;
                font-size: 12px;
            }
        """)
        self.setObjectName("FindBar")

        layout = QHBoxLayout(self)
        layout.setContentsMargins(8, 5, 8, 5)
        layout.setSpacing(6)

        self.find_input = QLineEdit()
        self.find_input.setPlaceholderText("查找...")
        self.find_input.setMinimumWidth(180)
        self.find_input.returnPressed.connect(
            lambda: self.find_requested.emit(self.find_input.text(), True))
        layout.addWidget(self.find_input)

        self.replace_input = QLineEdit()
        self.replace_input.setPlaceholderText("替换为...")
        self.replace_input.setMinimumWidth(180)
        layout.addWidget(self.replace_input)

        prev_btn = QPushButton("▲")
        prev_btn.setToolTip("上一个 (Shift+Enter)")
        prev_btn.clicked.connect(
            lambda: self.find_requested.emit(self.find_input.text(), False))
        layout.addWidget(prev_btn)

        next_btn = QPushButton("▼")
        next_btn.setToolTip("下一个 (Enter)")
        next_btn.clicked.connect(
            lambda: self.find_requested.emit(self.find_input.text(), True))
        layout.addWidget(next_btn)

        replace_btn = QPushButton("替换")
        replace_btn.clicked.connect(
            lambda: self.replace_requested.emit(
                self.find_input.text(), self.replace_input.text()))
        layout.addWidget(replace_btn)

        replace_all_btn = QPushButton("全部替换")
        replace_all_btn.clicked.connect(
            lambda: self.replace_all_requested.emit(
                self.find_input.text(), self.replace_input.text()))
        layout.addWidget(replace_all_btn)

        layout.addStretch()

        close_btn = QPushButton("✕")
        close_btn.setToolTip("关闭查找栏")
        close_btn.setFixedWidth(28)
        close_btn.clicked.connect(self.close_requested.emit)
        layout.addWidget(close_btn)

        self.hide()

    def keyPressEvent(self, event):
        """Esc 隐藏查找栏"""
        if event.key() == Qt.Key.Key_Escape:
            self.close_requested.emit()
        else:
            super().keyPressEvent(event)


# ===================== 预览浏览器（方向键导航） =====================
class PreviewBrowser(QTextBrowser):
    """带方向键导航的预览区：上下滚动，左右切换文件"""
    scroll_to_prev = Signal()
    scroll_to_next = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self._scroll_step = 3


        # Auto-scroll
        self._auto_scroll = False
        self._auto_scroll_timer = QTimer()
        self._auto_scroll_timer.timeout.connect(self._do_auto_scroll)
        self._auto_scroll_interval = 100

    def set_scroll_step(self, step):
        self._scroll_step = step


    
    def scroll_down(self):
        sb = self.verticalScrollBar()
        font_h = self.fontMetrics().height()
        sb.setValue(sb.value() + font_h * self._scroll_step)

    def _do_auto_scroll(self):
        self.scroll_down()
        if self._auto_scroll:
            self._auto_scroll_timer.start(self._auto_scroll_interval)

    def toggle_auto_scroll(self):
        self._auto_scroll = not self._auto_scroll
        if self._auto_scroll:
            self._auto_scroll_timer.start(self._auto_scroll_interval)
        else:
            self._auto_scroll_timer.stop()

    def set_auto_scroll_speed(self, interval_ms):
        self._auto_scroll_interval = max(10, int(interval_ms))
        if self._auto_scroll:
            self._auto_scroll_timer.stop()
            self._auto_scroll_timer.start(self._auto_scroll_interval)


    def scroll_down(self):
        sb = self.verticalScrollBar()
        font_h = self.fontMetrics().height()
        sb.setValue(sb.value() + font_h * self._scroll_step)

    def _do_auto_scroll(self):
        self.scroll_down()
        if self._auto_scroll:
            self._auto_scroll_timer.start(self._auto_scroll_interval)

    def toggle_auto_scroll(self):
        self._auto_scroll = not self._auto_scroll
        if self._auto_scroll:
            self._auto_scroll_timer.start(self._auto_scroll_interval)
        else:
            self._auto_scroll_timer.stop()

    def set_auto_scroll_speed(self, interval_ms):
        self._auto_scroll_interval = max(10, int(interval_ms))
        if self._auto_scroll:
            self._auto_scroll_timer.stop()
            self._auto_scroll_timer.start(self._auto_scroll_interval)


    def scroll_down(self):
        sb = self.verticalScrollBar()
        font_h = self.fontMetrics().height()
        sb.setValue(sb.value() + font_h * self._scroll_step)

    def _do_auto_scroll(self):
        self.scroll_down()
        if self._auto_scroll:
            self._auto_scroll_timer.start(self._auto_scroll_interval)

    def toggle_auto_scroll(self):
        self._auto_scroll = not self._auto_scroll
        if self._auto_scroll:
            self._auto_scroll_timer.start(self._auto_scroll_interval)
        else:
            self._auto_scroll_timer.stop()

    def set_auto_scroll_speed(self, interval_ms):
        self._auto_scroll_interval = max(10, int(interval_ms))
        if self._auto_scroll:
            self._auto_scroll_timer.stop()
            self._auto_scroll_timer.start(self._auto_scroll_interval)


    def scroll_down(self):
        sb = self.verticalScrollBar()
        font_h = self.fontMetrics().height()
        sb.setValue(sb.value() + font_h * self._scroll_step)

    def _do_auto_scroll(self):
        self.scroll_down()
        if self._auto_scroll:
            self._auto_scroll_timer.start(self._auto_scroll_interval)

    def toggle_auto_scroll(self):
        self._auto_scroll = not self._auto_scroll
        if self._auto_scroll:
            self._auto_scroll_timer.start(self._auto_scroll_interval)
        else:
            self._auto_scroll_timer.stop()

    def set_auto_scroll_speed(self, interval_ms):
        self._auto_scroll_interval = max(10, int(interval_ms))
        if self._auto_scroll:
            self._auto_scroll_timer.stop()
            self._auto_scroll_timer.start(self._auto_scroll_interval)


    def keyPressEvent(self, event):
        """上下滚动，左右切换文件"""
        key = event.key()
        sb = self.verticalScrollBar()
        if key == Qt.Key.Key_Down:
            font_h = self.fontMetrics().height()
            sb.setValue(sb.value() + font_h * self._scroll_step)
        elif key == Qt.Key.Key_Up:
            font_h = self.fontMetrics().height()
            sb.setValue(sb.value() - font_h * self._scroll_step)
        elif key == Qt.Key.Key_Left:
            self.scroll_to_prev.emit()
        elif key == Qt.Key.Key_Right:
            self.scroll_to_next.emit()
        elif key == Qt.Key.Key_PageDown:
            if sb.value() >= sb.maximum():
                self.scroll_to_next.emit()
                return
            super().keyPressEvent(event)
        elif key == Qt.Key.Key_PageUp:
            if sb.value() <= sb.minimum():
                self.scroll_to_prev.emit()
                return
            super().keyPressEvent(event)
        else:
            super().keyPressEvent(event)


# ===================== 文件扫描线程 =====================
class ScanThread(QThread):
    file_found = Signal(str)
    finished_scan = Signal(int)

    def __init__(self, folder):
        super().__init__()
        self.folder = folder
        self._is_running = True

    def run(self):
        count = 0
        for root, dirs, files in os.walk(self.folder):
            if not self._is_running:
                break
            for file in files:
                if not self._is_running:
                    break
                if file.lower().endswith(('.md', '.txt', '.docx', '.epub')):
                    full_path = os.path.join(root, file)
                    self.file_found.emit(full_path)
                    count += 1
        self.finished_scan.emit(count)

    def stop(self):
        self._is_running = False


# ===================== 主界面 =====================
class MDReaderWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.converter = MDConverter()
        self.current_file = ""
        self.current_md_text = ""
        self._last_html = ""
        self.modified = False
        self.scan_thread = None
        self._current_folder = ""
        self._pending_select = ""
        self._loading = False
        self._scroll_step = 3

        # Auto-scroll settings
        self._auto_scroll_interval = 100

        # Font settings
        self._preview_font = PREVIEW_DEFAULT_FONT
        self._preview_font_size = PREVIEW_DEFAULT_FONT_SIZE
        self._editor_font_size = 14
        self._preview_css_compiled = (PREVIEW_CSS_TEMPLATE
            .replace('{font_family}', self._preview_font)
            .replace('{preview_font_size}', str(self._preview_font_size)))
        self._editor_style_compiled = EDITOR_STYLE_TEMPLATE.replace('{editor_font_size}',
            str(self._editor_font_size))

        self.init_window()
        self.init_ui()
        self.init_style()

    def init_window(self):
        self.setWindowTitle("文档阅读器 & 编辑器")
        self.resize(1300, 850)
        self.setMinimumSize(900, 650)

    def init_style(self):
        self.setStyleSheet("""
            QMainWindow {
                background-color: #f5f5f5;
            }
            QPushButton {
                background-color: #2196F3;
                color: white;
                border: none;
                padding: 7px 14px;
                border-radius: 4px;
                font-size: 13px;
                min-width: 80px;
            }
            QPushButton:hover {
                background-color: #1976D2;
            }
            QPushButton:pressed {
                background-color: #0D47A1;
            }
            QPushButton:disabled {
                background-color: #BDBDBD;
            }
            QPushButton#saveBtn {
                background-color: #4CAF50;
            }
            QPushButton#saveBtn:hover {
                background-color: #388E3C;
            }
            QPushButton#saveBtn:disabled {
                background-color: #BDBDBD;
            }
            QTabWidget::pane {
                border: 1px solid #e0e0e0;
                border-radius: 4px;
                background: white;
            }
            QTabBar::tab {
                background: #f0f0f0;
                padding: 8px 20px;
                border: 1px solid #e0e0e0;
                border-bottom: none;
                border-radius: 4px 4px 0 0;
                font-size: 13px;
                min-width: 100px;
            }
            QTabBar::tab:selected {
                background: white;
                font-weight: bold;
                color: #1976D2;
            }
            QTabBar::tab:hover:!selected {
                background: #e3f2fd;
            }
            QListWidget {
                background-color: white;
                border: 1px solid #e0e0e0;
                border-radius: 4px;
                padding: 4px;
                font-size: 12px;
            }
            QListWidget::item {
                padding: 6px;
                border-radius: 3px;
            }
            QListWidget::item:selected {
                background-color: #E3F2FD;
                color: #1565C0;
            }
            QListWidget::item:hover {
                background-color: #F5F5F5;
            }
            QTextBrowser {
                background-color: white;
                border: none;
                padding: 16px;
                font-size: 14px;
            }
            QLabel {
                font-size: 13px;
                color: #666;
            }
            QStatusBar {
                background: #fafafa;
                color: #666;
                font-size: 12px;
                border-top: 1px solid #e0e0e0;
            }
        """)

    def apply_font_settings(self):
        """Recompile CSS and refresh display"""
        self._preview_css_compiled = (PREVIEW_CSS_TEMPLATE
            .replace('{font_family}', self._preview_font)
            .replace('{preview_font_size}', str(self._preview_font_size)))
        self._editor_style_compiled = EDITOR_STYLE_TEMPLATE.replace('{editor_font_size}',
            str(self._editor_font_size))
        self.editor.setStyleSheet(self._editor_style_compiled)
        if self.current_file:
            ext = Path(self.current_file).suffix.lower()
            if ext == '.md':
                self._render_preview(self.current_md_text)
            else:
                styled = f'<style>{self._preview_css_compiled}</style>{self._last_html}'
                self.preview.setHtml(styled)

    def init_ui(self):
        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        layout = QVBoxLayout(main_widget)
        layout.setSpacing(8)
        layout.setContentsMargins(12, 12, 12, 8)

        # ========== 顶部工具栏 ==========
        top_layout = QHBoxLayout()

        self.folder_btn = QPushButton("📁 选择文件夹")
        self.folder_btn.setToolTip("扫描文件夹中的文档（Markdown / TXT / Word / EPUB）")
        self.folder_btn.clicked.connect(self.scan_md_files)
        top_layout.addWidget(self.folder_btn)

        self.refresh_btn = QPushButton("🔄 刷新")
        self.refresh_btn.setToolTip("重新扫描当前文件夹，拾取新增文件")
        self.refresh_btn.clicked.connect(self.refresh_files)
        self.refresh_btn.setEnabled(False)
        top_layout.addWidget(self.refresh_btn)

        self.settings_btn = QPushButton("⚙ 设置")

        self.auto_btn = QPushButton("[ Auto ]")
        self.auto_btn.setToolTip("Toggle auto-scroll")
        self.auto_btn.setStyleSheet("QPushButton { background-color: #3e3e3e; color: #cccccc; border: 1px solid #555; border-radius: 4px; padding: 4px 12px; font-size: 12px; } QPushButton:hover { background-color: #4a4a4a; }")
        self.auto_btn.clicked.connect(self.toggle_auto_scroll_preview)
        top_layout.addWidget(self.auto_btn)


        self.settings_btn.setToolTip("滚动步长等设置")
        self.settings_btn.setStyleSheet("""
            QPushButton#settingsBtn {
                background-color: #607D8B;
                color: white;
                border: none;
                padding: 7px 14px;
                border-radius: 4px;
                font-size: 13px;
                min-width: 80px;
            }
            QPushButton#settingsBtn:hover {
                background-color: #546E7A;
            }
        """)
        self.settings_btn.setObjectName("settingsBtn")
        self.settings_btn.clicked.connect(self.show_settings)
        top_layout.addWidget(self.settings_btn)

        self.status_label = QLabel("就绪")
        self.status_label.setStyleSheet("color: #666; font-size: 12px;")
        top_layout.addWidget(self.status_label, stretch=1)

        self.save_btn = QPushButton("💾 保存")
        self.save_btn.setObjectName("saveBtn")
        self.save_btn.setToolTip("保存当前编辑 (Ctrl+S)")
        self.save_btn.setEnabled(False)
        self.save_btn.clicked.connect(self.save_file)
        top_layout.addWidget(self.save_btn)

        self.word_btn = QPushButton("📄 Word")
        self.pdf_btn = QPushButton("📑 PDF")
        self.html_btn = QPushButton("🌐 HTML")

        self.word_btn.setEnabled(False)
        self.pdf_btn.setEnabled(False)
        self.html_btn.setEnabled(False)

        self.word_btn.clicked.connect(lambda: self.export_file("word"))
        self.pdf_btn.clicked.connect(lambda: self.export_file("pdf"))
        self.html_btn.clicked.connect(lambda: self.export_file("html"))

        top_layout.addWidget(self.word_btn)
        top_layout.addWidget(self.pdf_btn)
        top_layout.addWidget(self.html_btn)

        layout.addLayout(top_layout)

        # ========== 中间区域 ==========
        splitter = QSplitter(Qt.Orientation.Horizontal)

        # --- 左侧：文件列表 ---
        left_widget = QWidget()
        left_layout = QVBoxLayout(left_widget)
        left_layout.setContentsMargins(0, 0, 4, 0)

        list_label = QLabel("📋 文件列表")
        list_label.setStyleSheet("font-weight: bold; font-size: 13px; color: #333; padding: 4px 0;")
        left_layout.addWidget(list_label)

        self.file_list = QListWidget()
        self.file_list.itemClicked.connect(self.load_md_preview)
        self.file_list.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.file_list.customContextMenuRequested.connect(self.show_file_context_menu)
        self.file_list.setMinimumWidth(260)
        self.file_list.setMaximumWidth(400)
        left_layout.addWidget(self.file_list)

        # --- 章节列表 ---
        self.chapter_label = QLabel("📖 章节")
        self.chapter_label.setStyleSheet("font-weight: bold; font-size: 13px; color: #333; padding: 4px 0;")
        self.chapter_label.hide()
        left_layout.addWidget(self.chapter_label)

        self.chapter_list = QListWidget()
        self.chapter_list.setMaximumHeight(200)
        self.chapter_list.itemClicked.connect(self.on_chapter_clicked)
        self.chapter_list.hide()
        left_layout.addWidget(self.chapter_list)

        splitter.addWidget(left_widget)

        # --- 右侧：Tab 切换 预览 | 编辑 ---
        self.tab_widget = QTabWidget()

        # 预览 Tab
        self.preview = PreviewBrowser()
        self.preview.setOpenExternalLinks(True)
        self.preview.setPlaceholderText("选择左侧文件以预览文档内容...")
        self.preview.scroll_to_prev.connect(self.navigate_to_prev_file)
        self.preview.scroll_to_next.connect(self.navigate_to_next_file)
        self.preview.set_scroll_step(self._scroll_step)
        self.tab_widget.addTab(self.preview, "👁 预览")

        # 编辑 Tab（含查找栏 + 工具栏 + 代码编辑器）
        edit_widget = QWidget()
        edit_layout = QVBoxLayout(edit_widget)
        edit_layout.setContentsMargins(0, 0, 0, 0)
        edit_layout.setSpacing(0)

        # 查找替换栏（默认隐藏）
        self.find_bar = FindBar()
        self.find_bar.find_requested.connect(self.find_text)
        self.find_bar.replace_requested.connect(self.replace_text)
        self.find_bar.replace_all_requested.connect(self.replace_all_text)
        self.find_bar.close_requested.connect(self.hide_find_bar)
        edit_layout.addWidget(self.find_bar)

        # 编辑器迷你工具栏
        editor_toolbar = QWidget()
        editor_toolbar.setStyleSheet(
            "background-color: #252526; border-bottom: 1px solid #3e3e3e;")
        toolbar_layout = QHBoxLayout(editor_toolbar)
        toolbar_layout.setContentsMargins(4, 3, 6, 3)
        toolbar_layout.setSpacing(2)

        self.wrap_btn = QPushButton("↩ 自动换行")
        self.wrap_btn.setCheckable(True)
        self.wrap_btn.setChecked(True)
        self.wrap_btn.setToolTip("切换自动换行")
        self.wrap_btn.setStyleSheet("""
            QPushButton {
                background-color: transparent;
                color: #cccccc;
                border: none;
                padding: 2px 10px;
                font-size: 11px;
            }
            QPushButton:hover {
                background-color: #3e3e3e;
            }
            QPushButton:checked {
                color: #4fc3f7;
            }
        """)
        self.wrap_btn.clicked.connect(self.toggle_word_wrap)
        toolbar_layout.addWidget(self.wrap_btn)

        toolbar_layout.addStretch()

        find_btn = QPushButton("🔍 查找 (Ctrl+F)")
        find_btn.setToolTip("打开查找与替换栏")
        find_btn.setStyleSheet("""
            QPushButton {
                background-color: transparent;
                color: #cccccc;
                border: none;
                padding: 2px 10px;
                font-size: 11px;
            }
            QPushButton:hover {
                background-color: #3e3e3e;
            }
        """)
        find_btn.clicked.connect(self.show_find_bar)
        toolbar_layout.addWidget(find_btn)

        edit_layout.addWidget(editor_toolbar)

        # 代码编辑器（行号 + 当前行高亮）
        self.editor = CodeEditor()
        self.editor.setStyleSheet(self._editor_style_compiled)
        self.editor.setLineWrapMode(QPlainTextEdit.LineWrapMode.WidgetWidth)
        self.editor.setPlaceholderText(
            "选择文件后在此编辑内容...\n\n"
            "Ctrl+S 保存  |  Ctrl+F 查找替换")
        self.editor.textChanged.connect(self.on_editor_text_changed)
        edit_layout.addWidget(self.editor)

        self.tab_widget.addTab(edit_widget, "✏️ 编辑")

        # Tab 切换时同步内容
        self.tab_widget.currentChanged.connect(self.on_tab_changed)

        splitter.addWidget(self.tab_widget)
        splitter.setSizes([300, 1000])
        layout.addWidget(splitter, stretch=1)

        # ========== 底部状态栏 ==========
        self.statusBar().showMessage("就绪 | 未选择文件夹")

        # 快捷键
        QShortcut(QKeySequence("Ctrl+S"), self).activated.connect(self.save_file)
        QShortcut(QKeySequence("Ctrl+F"), self).activated.connect(self.show_find_bar)

    # ========== 编辑器事件 ==========
    def on_editor_text_changed(self):
        if self._loading:
            return
        if self.current_file:
            self.modified = True
            self.save_btn.setEnabled(True)
            self._update_window_title()

    def on_tab_changed(self, index):
        if index == 0:  # 切到预览
            md_text = self.editor.toPlainText()
            self._render_preview(md_text)
            # 同步编辑器滚动位置到预览区
            sb = self.editor.verticalScrollBar()
            if sb.maximum() > 0:
                ratio = sb.value() / sb.maximum()
                preview_sb = self.preview.verticalScrollBar()
                preview_sb.setValue(int(ratio * preview_sb.maximum()))
        elif index == 1:  # 切到编辑
            if self.current_file and self.editor.toPlainText() != self.current_md_text:
                self._loading = True
                self.editor.setPlainText(self.current_md_text)
                self._loading = False
            # 同步预览滚动位置到编辑器
            sb = self.preview.verticalScrollBar()
            if sb.maximum() > 0:
                ratio = sb.value() / sb.maximum()
                editor_sb = self.editor.verticalScrollBar()
                editor_sb.setValue(int(ratio * editor_sb.maximum()))

    def _render_preview(self, md_text):
        html = self.converter.to_html(md_text)
        styled_html = f'<style>{PREVIEW_CSS_COMPILED}</style>{html}'
        self.preview.setHtml(styled_html)

    def _update_window_title(self):
        title = "文档阅读器 & 编辑器"
        if self.current_file:
            name = os.path.basename(self.current_file)
            title = f"{name}{' \u25cf' if self.modified else ''} - {title}"
        self.setWindowTitle(title)

    # ========== 自动换行 ==========
    def toggle_word_wrap(self, checked):
        if checked:
            self.editor.setLineWrapMode(QPlainTextEdit.LineWrapMode.WidgetWidth)
        else:
            self.editor.setLineWrapMode(QPlainTextEdit.LineWrapMode.NoWrap)

    # ========== 查找替换 ==========
    def show_find_bar(self):
        self.find_bar.show()
        self.find_bar.find_input.setFocus()
        self.find_bar.find_input.selectAll()

    def hide_find_bar(self):
        self.find_bar.hide()
        self.editor.setFocus()

    def find_text(self, text, forward=True):
        if not text:
            return
        flags = QTextDocument.FindFlags()
        if not forward:
            flags |= QTextDocument.FindFlag.FindBackward

        found = self.editor.find(text, flags)
        if not found:
            self.editor.moveCursor(
                QTextCursor.MoveOperation.Start if forward
                else QTextCursor.MoveOperation.End)
            self.editor.find(text, flags)

    def replace_text(self, find_text, replace_text):
        if not find_text:
            return
        cursor = self.editor.textCursor()
        if cursor.hasSelection() and cursor.selectedText() == find_text:
            cursor.insertText(replace_text)
        self.find_text(find_text, True)

    def replace_all_text(self, find_text, replace_text):
        if not find_text:
            return
        cursor = self.editor.textCursor()
        cursor.beginEditBlock()
        self.editor.moveCursor(QTextCursor.MoveOperation.Start)
        count = 0
        while self.editor.find(find_text):
            cur = self.editor.textCursor()
            cur.insertText(replace_text)
            count += 1
        cursor.endEditBlock()
        self.statusBar().showMessage(f"全部替换完成: {count} 处")

    # ========== 文件列表右键菜单 ==========
    def show_file_context_menu(self, position):
        item = self.file_list.itemAt(position)
        if not item:
            return
        menu = QMenu()
        open_action = menu.addAction("📂 在资源管理器中打开")
        copy_path_action = menu.addAction("📋 复制文件路径")
        delete_action = menu.addAction("🗑 删除文件")

        action = menu.exec(self.file_list.mapToGlobal(position))
        if action == open_action:
            folder = os.path.dirname(item.toolTip())
            QDesktopServices.openUrl(QUrl.fromLocalFile(folder))
        elif action == copy_path_action:
            QApplication.clipboard().setText(item.toolTip())
        elif action == delete_action:
            file_path = item.toolTip()
            reply = QMessageBox.question(self, "确认删除",
                f"确定要删除文件吗？\n{file_path}",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
            if reply == QMessageBox.StandardButton.Yes:
                try:
                    os.remove(file_path)
                    self.file_list.takeItem(self.file_list.row(item))
                    if self.current_file == file_path:
                        self.current_file = ""
                        self.current_md_text = ""
                        self.editor.clear()
                        self.preview.clear()
                        self._update_buttons(False)
                    self.statusBar().showMessage(f"已删除: {os.path.basename(file_path)}")
                except Exception as e:
                    QMessageBox.critical(self, "删除失败", str(e))

    # ========== 文件扫描 ==========
    def scan_md_files(self):
        folder = QFileDialog.getExistingDirectory(self, "选择包含 Markdown 文件的文件夹")
        if not folder:
            return

        self._current_folder = folder
        self.file_list.clear()
        self.preview.clear()
        self.editor.clear()
        self.current_file = ""
        self.current_md_text = ""
        self.modified = False
        self._update_buttons(False)
        self.status_label.setText("扫描中...")
        self.statusBar().showMessage(f"正在扫描: {folder}...")

        self.scan_thread = ScanThread(folder)
        self.scan_thread.file_found.connect(self.add_file_to_list)
        self.scan_thread.finished_scan.connect(self.on_scan_finished)
        self.scan_thread.start()

    def add_file_to_list(self, file_path):
        item = QListWidgetItem(file_path)
        item.setText(os.path.basename(file_path))
        item.setToolTip(file_path)
        self.file_list.addItem(item)

    def on_scan_finished(self, count):
        self.status_label.setText(f"共 {count} 个文件")
        self.statusBar().showMessage(f"扫描完成，共找到 {count} 个文档（支持: .md .txt .docx .epub）")
        self.refresh_btn.setEnabled(True)
        if count == 0:
            QMessageBox.information(self, "提示", "该文件夹中没有找到支持的文档。")
        # 刷新后恢复之前选中的文件
        if self._pending_select:
            for i in range(self.file_list.count()):
                if self.file_list.item(i).text() == self._pending_select:
                    self.file_list.setCurrentItem(self.file_list.item(i))
                    break
            self._pending_select = ""

    def refresh_files(self):
        """重新扫描当前文件夹，刷新文件列表"""
        if not self._current_folder:
            return
        self._pending_select = os.path.basename(self.current_file) if self.current_file else ""
        self.file_list.clear()
        self.status_label.setText("刷新中...")
        self.statusBar().showMessage(f"正在刷新: {self._current_folder}...")
        self.scan_thread = ScanThread(self._current_folder)
        self.scan_thread.file_found.connect(self.add_file_to_list)
        self.scan_thread.finished_scan.connect(self.on_scan_finished)
        self.scan_thread.start()

    # ========== 章节导航 ==========
    def on_chapter_clicked(self, item):
        """点击章节项，滚动预览到对应锚点"""
        anchor_id = item.data(Qt.ItemDataRole.UserRole)
        if anchor_id:
            self.preview.scrollToAnchor(anchor_id)

    # ========== 文件导航 ==========
    def navigate_to_prev_file(self):
        """方向键↑到顶部时，切换到上一个文件并滚动到底部"""
        row = self.file_list.currentRow()
        if row > 0:
            item = self.file_list.item(row - 1)
            self.file_list.setCurrentItem(item)
            self.load_md_preview(item)
            QTimer.singleShot(100, lambda: self.preview.verticalScrollBar().setValue(
                self.preview.verticalScrollBar().maximum()))

    def toggle_auto_scroll_preview(self):
        self.preview.toggle_auto_scroll()
        if self.preview._auto_scroll:
            self.auto_btn.setStyleSheet('QPushButton { background-color: #4fc3f7; color: #000; border: 1px solid #4fc3f7; border-radius: 4px; padding: 4px 12px; font-size: 12px; }')
            self.auto_btn.setText('[ Auto ON ]')
            self.auto_btn.setToolTip('Auto-scroll ON - click to stop')
        else:
            self.auto_btn.setStyleSheet('QPushButton { background-color: #3e3e3e; color: #cccccc; border: 1px solid #555; border-radius: 4px; padding: 4px 12px; font-size: 12px; } QPushButton:hover { background-color: #4a4a4a; }')
            self.auto_btn.setText('[ Auto ]')
            self.auto_btn.setToolTip('Toggle auto-scroll')


    def navigate_to_next_file(self):
        """方向键↓到底部时，切换到下一个文件"""
        row = self.file_list.currentRow()
        if row < self.file_list.count() - 1:
            item = self.file_list.item(row + 1)
            self.file_list.setCurrentItem(item)
            self.load_md_preview(item)

    def show_settings(self):
        """Settings dialog: font, size, scroll step"""
        dlg = QDialog(self)
        dlg.setWindowTitle("Settings")
        dlg.setMinimumWidth(420)
        dlg.setStyleSheet(
            "QDialog{background:#fff}"
            "QLabel{font-size:13px;color:#333}"
            "QGroupBox{font-weight:bold;font-size:14px;border:1px solid #ddd;"
            "border-radius:6px;margin-top:12px;padding-top:16px}"
            "QGroupBox::title{subcontrol-origin:margin;left:12px;padding:0 6px}"
            "QComboBox,QSpinBox{padding:4px 8px;border:1px solid #ccc;"
            "border-radius:4px;font-size:13px}"
            "QPushButton{padding:6px 20px;border-radius:4px;font-size:13px}"
        )
        layout = QVBoxLayout(dlg)

        preview_group = QGroupBox("Preview")
        preview_lay = QFormLayout()
        font_combo = QFontComboBox()
        font_combo.setEditable(True)
        for idx in range(font_combo.count()):
            name = font_combo.itemText(idx).lower()
            if "microsoft yahei" in name or "yahei" in name:
                font_combo.setCurrentIndex(idx)
                break
            if name == "segoe ui":
                font_combo.setCurrentIndex(idx)
        font_combo.setMinimumWidth(200)
        preview_lay.addRow("Font:", font_combo)
        size_spin_p = QSpinBox()
        size_spin_p.setRange(10, 36)
        size_spin_p.setValue(self._preview_font_size)
        size_spin_p.setSuffix(" px")
        preview_lay.addRow("Size:", size_spin_p)
        preview_group.setLayout(preview_lay)
        layout.addWidget(preview_group)

        editor_group = QGroupBox("Editor")
        editor_lay = QFormLayout()
        size_spin_e = QSpinBox()
        size_spin_e.setRange(10, 36)
        size_spin_e.setValue(self._editor_font_size)
        size_spin_e.setSuffix(" px")
        editor_lay.addRow("Size:", size_spin_e)
        editor_group.setLayout(editor_lay)
        layout.addWidget(editor_group)

        scroll_group = QGroupBox("Navigation")
        scroll_lay = QFormLayout()
        scroll_spin = QSpinBox()
        scroll_spin.setRange(1, 20)
        scroll_spin.setValue(self._scroll_step)
        scroll_spin.setSuffix(" lines")
        scroll_lay.addRow("Scroll step:", scroll_spin)
        scroll_group.setLayout(scroll_lay)
        layout.addWidget(scroll_group)

        auto_group = QGroupBox('Auto-scroll')
        auto_lay = QFormLayout()
        a_spin = QSpinBox()
        a_spin.setRange(10, 2000)
        a_spin.setValue(self._auto_scroll_interval)
        a_spin.setSuffix(' ms (越小越快)')
        auto_lay.addRow('速度:', a_spin)
        auto_group.setLayout(auto_lay)
        layout.addWidget(auto_group)

        btn_lay = QHBoxLayout()
        btn_lay.addStretch()
        cancel_btn = QPushButton("Cancel")
        cancel_btn.clicked.connect(dlg.reject)
        ok_btn = QPushButton("OK")
        ok_btn.setDefault(True)
        ok_btn.clicked.connect(dlg.accept)
        btn_lay.addWidget(cancel_btn)
        btn_lay.addWidget(ok_btn)
        layout.addLayout(btn_lay)

        if dlg.exec() == QDialog.DialogCode.Accepted:
            fname = font_combo.currentText()
            self._preview_font = f'"{fname}", sans-serif'
            self._preview_font_size = size_spin_p.value()
            self._editor_font_size = size_spin_e.value()
            self._scroll_step = scroll_spin.value()
            self._auto_scroll_interval = a_spin.value()
            self.preview.set_auto_scroll_speed(self._auto_scroll_interval)
            self.preview.set_scroll_step(self._scroll_step)
            self.apply_font_settings()
            self.statusBar().showMessage(
                f"Applied - Preview: {fname} {self._preview_font_size}px, "
                f"Editor: {self._editor_font_size}px, Scroll: {self._scroll_step} lines", 3000)
    # ========== 加载 & 预览 ==========
    def load_md_preview(self, item):
        if self.modified and self.current_file:
            reply = QMessageBox.question(self, "未保存的修改",
                "当前文件有未保存的修改，是否保存？",
                QMessageBox.StandardButton.Yes |
                QMessageBox.StandardButton.No |
                QMessageBox.StandardButton.Cancel)
            if reply == QMessageBox.StandardButton.Cancel:
                return
            elif reply == QMessageBox.StandardButton.Yes:
                self.save_file()

        self.current_file = item.toolTip()
        ext = Path(self.current_file).suffix.lower()
        is_md = (ext == '.md')

        if is_md:
            md_text = self.converter.read_md(self.current_file)
            self.current_md_text = md_text
            self._render_preview(md_text)
            self._loading = True
            self.editor.setPlainText(md_text)
            self._loading = False
            self.editor.setReadOnly(False)
            chapters = self._extract_md_chapters(md_text)
        elif ext == '.txt':
            text, html, chapters = FileLoader.load_text(self.current_file)
            self.current_md_text = text
            styled_html = f'<style>{PREVIEW_CSS_COMPILED}</style>{html}'
            self.preview.setHtml(styled_html)
            self._loading = True
            self.editor.setPlainText(text)
            self._loading = False
            self.editor.setReadOnly(True)
        elif ext == '.docx':
            text, html, chapters = FileLoader.load_docx(self.current_file)
            self.current_md_text = text
            styled_html = f'<style>{PREVIEW_CSS_COMPILED}</style>{html}'
            self.preview.setHtml(styled_html)
            self._loading = True
            self.editor.setPlainText(text)
            self._loading = False
            self.editor.setReadOnly(True)
        elif ext == '.epub':
            text, html, chapters = FileLoader.load_epub(self.current_file)
            self.current_md_text = text
            styled_html = f'<style>{PREVIEW_CSS_COMPILED}</style>{html}'
            self.preview.setHtml(styled_html)
            self._loading = True
            self.editor.setPlainText(text)
            self._loading = False
            self.editor.setReadOnly(True)
        else:
            return

        self.modified = False
        if not is_md:
            self._last_html = html
        else:
            self._last_html = ''
        self._update_chapter_list(chapters)
        self._update_buttons(is_md)
        self.save_btn.setEnabled(False)
        self._update_window_title()

        file_size = os.path.getsize(self.current_file)
        if file_size < 1024:
            size_str = f"{file_size} B"
        elif file_size < 1024 * 1024:
            size_str = f"{file_size / 1024:.1f} KB"
        else:
            size_str = f"{file_size / (1024 * 1024):.1f} MB"
        fmt_name = {'.md': 'Markdown', '.txt': 'TXT', '.docx': 'Word', '.epub': 'EPUB'}.get(ext, ext)
        self.statusBar().showMessage(
            f"📄 {os.path.basename(self.current_file)} | "
            f"📦 {size_str} | "
            f"📖 {fmt_name} | "
            f"📁 {os.path.dirname(self.current_file)}")

    def _update_buttons(self, enabled):
        """仅 MD 文件启用导出按钮"""
        self.word_btn.setEnabled(enabled)
        self.pdf_btn.setEnabled(enabled)
        self.html_btn.setEnabled(enabled)

    def _update_chapter_list(self, chapters):
        """更新章节列表"""
        self.chapter_list.clear()
        if chapters:
            for title, anchor_id in chapters:
                item = QListWidgetItem(title)
                item.setData(Qt.ItemDataRole.UserRole, anchor_id)
                self.chapter_list.addItem(item)
            self.chapter_label.show()
            self.chapter_list.show()
            self.chapter_list.setMaximumHeight(250)
        else:
            self.chapter_label.hide()
            self.chapter_list.hide()

    def _extract_md_chapters(self, md_text):
        """从 Markdown 文本中提取章节（标题行）"""
        chapters = []
        count = 0
        for line in md_text.split('\n'):
            line = line.strip()
            m = re.match(r'^(#{1,4})\s+(.+)', line)
            if m:
                count += 1
                anchor_id = f'ch-{count}'
                title = m.group(2).strip()
                chapters.append((title, anchor_id))
        return chapters

    # ========== 保存文件 ==========
    def save_file(self):
        if not self.current_file:
            return
        try:
            content = self.editor.toPlainText()
            with open(self.current_file, 'w', encoding='utf-8') as f:
                f.write(content)
            self.current_md_text = content
            self.modified = False
            self.save_btn.setEnabled(False)
            self._update_window_title()

            if self.tab_widget.currentIndex() == 0:
                self._render_preview(content)

            self.statusBar().showMessage(
                f"✅ 已保存: {os.path.basename(self.current_file)}")
        except Exception as e:
            QMessageBox.critical(self, "保存失败", f"保存文件时出错:\n{str(e)}")

    # ========== 导出文件 ==========
    def export_file(self, fmt):
        if not self.current_file:
            QMessageBox.warning(self, "提示", "请先选择一个 Markdown 文件！")
            return

        md_text = self.editor.toPlainText()
        base_name = os.path.splitext(self.current_file)[0]

        if fmt == "word":
            save_path, _ = QFileDialog.getSaveFileName(
                self, "保存 Word 文档", base_name + ".docx",
                "Word 文档 (*.docx);;所有文件 (*.*)")
            if save_path:
                try:
                    self.converter.to_word(md_text, save_path)
                    QMessageBox.information(self, "导出成功",
                        f"Word 文档已保存至:\n{save_path}")
                except Exception as e:
                    QMessageBox.critical(self, "导出失败",
                        f"导出 Word 时出错:\n{str(e)}")

        elif fmt == "pdf":
            save_path, _ = QFileDialog.getSaveFileName(
                self, "保存 PDF 文件", base_name + ".pdf",
                "PDF 文件 (*.pdf);;所有文件 (*.*)")
            if save_path:
                try:
                    self.converter.to_pdf(md_text, save_path)
                    QMessageBox.information(self, "导出成功",
                        f"PDF 文件已保存至:\n{save_path}")
                except Exception as e:
                    QMessageBox.critical(self, "导出失败",
                        f"导出 PDF 时出错:\n{str(e)}")

        elif fmt == "html":
            save_path, _ = QFileDialog.getSaveFileName(
                self, "保存 HTML 文件", base_name + ".html",
                "HTML 文件 (*.html);;所有文件 (*.*)")
            if save_path:
                try:
                    self.converter.to_html_file(md_text, save_path)
                    QMessageBox.information(self, "导出成功",
                        f"HTML 文件已保存至:\n{save_path}")
                except Exception as e:
                    QMessageBox.critical(self, "导出失败",
                        f"导出 HTML 时出错:\n{str(e)}")

    def closeEvent(self, event):
        if self.modified and self.current_file:
            reply = QMessageBox.question(self, "未保存的修改",
                "当前文件有未保存的修改，是否保存？",
                QMessageBox.StandardButton.Yes |
                QMessageBox.StandardButton.No |
                QMessageBox.StandardButton.Cancel)
            if reply == QMessageBox.StandardButton.Cancel:
                event.ignore()
                return
            elif reply == QMessageBox.StandardButton.Yes:
                self.save_file()
        if self.scan_thread and self.scan_thread.isRunning():
            self.scan_thread.stop()
            self.scan_thread.wait(1000)
        event.accept()


# ===================== 启动 =====================
def main():
    app = QApplication(sys.argv)
    app.setApplicationName("Markdown Reader")
    app.setApplicationVersion("4.0.0")
    window = MDReaderWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()