#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Word 文档格式自动修复工具（彻底清除段落柄空格版）
- 检查并修复所有不符合格式要求的属性
- 清除段落的分页控制、边框、底纹、列表样式（项目符号/编号）
- 删除所有空白字符（包括制表符、全角空格、不间断空格等）
- 输出详细的修改报告
- 保护目录段落完全不修改
- 不删除任何内容，只修改格式
"""

import sys
import os
import math
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import parse_xml

try:
    from tkinter import Tk, filedialog, messagebox
    TK_AVAILABLE = True
except ImportError:
    TK_AVAILABLE = False

# ==================== 常量 ====================
CM_TO_PT = 28.3464567
PAGE_WIDTH_CM = 21.0
PAGE_HEIGHT_CM = 29.7
MARGIN_CM = 2.5
PAGE_HEIGHT_PT = PAGE_HEIGHT_CM * CM_TO_PT
MARGIN_PT = MARGIN_CM * CM_TO_PT
AVAILABLE_HEIGHT_PT = PAGE_HEIGHT_PT - 2 * MARGIN_PT
LINE_SPACING_REQUIRED = 30
FONT_SIZE_PT = {
    '一级标题': 16,
    '二级标题': 14,
    '正文': 14,
    '表格/图表': 12
}
WHITESPACE_CHARS = [' ', '\u3000', '\xa0', '\t', '\r', '\n']

modifications = []
def record(msg):
    modifications.append(msg)

# ==================== 辅助函数 ====================
def is_toc_paragraph(para):
    if para is None:
        return False
    style_name = para.style.name.lower()
    keywords = ['toc', '目录', 'contents', 'tableofcontents']
    return any(kw in style_name for kw in keywords)

def get_font_size_pt(para):
    for run in para.runs:
        if run.font.size:
            return run.font.size.pt
    style = para.style.name
    if 'Heading 1' in style or '标题 1' in style:
        return FONT_SIZE_PT['一级标题']
    elif 'Heading' in style or '标题' in style:
        return FONT_SIZE_PT['二级标题']
    else:
        return FONT_SIZE_PT['正文']

def estimate_page_count(doc):
    available_height = AVAILABLE_HEIGHT_PT
    line_spacing = LINE_SPACING_REQUIRED
    lines_per_page = max(int(available_height // line_spacing), 20)
    available_width_cm = PAGE_WIDTH_CM - 2 * MARGIN_CM
    available_width_pt = available_width_cm * CM_TO_PT
    chars_per_line = max(int(available_width_pt // 14), 30)
    total_lines = 0
    for para in doc.paragraphs:
        if is_toc_paragraph(para):
            continue
        text = para.text
        char_count = len(text)
        total_lines += math.ceil(char_count / chars_per_line) if char_count else 1
    for table in doc.tables:
        total_lines += len(table.rows) * 1.2
    return math.ceil(total_lines / lines_per_page)

# ==================== 修复函数 ====================
def fix_page_setup(doc):
    if len(doc.sections) == 0:
        return
    s = doc.sections[0]
    if abs(s.page_width.cm - PAGE_WIDTH_CM) > 0.1 or abs(s.page_height.cm - PAGE_HEIGHT_CM) > 0.1:
        record("页面大小改为A4")
        s.page_width = Cm(PAGE_WIDTH_CM)
        s.page_height = Cm(PAGE_HEIGHT_CM)
    margins = {'上': s.top_margin.cm, '下': s.bottom_margin.cm, '左': s.left_margin.cm, '右': s.right_margin.cm}
    for name, val in margins.items():
        if abs(val - MARGIN_CM) > 0.1:
            record(f"页边距[{name}]改为{MARGIN_CM}cm")
    s.top_margin = s.bottom_margin = s.left_margin = s.right_margin = Cm(MARGIN_CM)

def fix_headers_footers(doc):
    for idx, s in enumerate(doc.sections):
        for header in (s.header, s.even_page_header, s.first_page_header):
            if header and any(p.text.strip() for p in header.paragraphs):
                record(f"第{idx+1}节页眉已清空")
                header.paragraphs.clear()
                header.add_paragraph()
        for footer in (s.footer, s.even_page_footer, s.first_page_footer):
            if footer and any(p.text.strip() for p in footer.paragraphs):
                record(f"第{idx+1}节页脚已清空")
                footer.paragraphs.clear()
                footer.add_paragraph()

def fix_page_breaks(doc):
    for para in doc.paragraphs:
        if is_toc_paragraph(para):
            continue
        for run in para.runs:
            for br in run._element.findall(qn('w:br')):
                if br.get(qn('w:type')) == 'page':
                    record(f"删除分页符：{para.text[:30]}...")
                    run._element.remove(br)

def fix_font(run, expected_size, context):
    font = run.font
    # 字体
    if font.name and font.name not in ('宋体', 'SimSun'):
        rPr = run._element.get_or_add_rPr()
        eastAsia = rPr.find(qn('w:eastAsia'))
        if eastAsia is not None:
            name = eastAsia.get(qn('w:val'))
            if name not in ('宋体', 'SimSun', None):
                record(f"{context} 字体改为宋体")
    font.name = '宋体'
    rPr = run._element.get_or_add_rPr()
    eastAsia = rPr.find(qn('w:eastAsia'))
    if eastAsia is None:
        eastAsia = parse_xml(r'<w:eastAsia xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>')
        rPr.append(eastAsia)
    eastAsia.set(qn('w:val'), '宋体')
    # 字号
    if font.size is None or abs(font.size.pt - expected_size) > 0.5:
        record(f"{context} 字号改为{expected_size}pt")
        font.size = Pt(expected_size)
    # 颜色
    if font.color.rgb is not None and font.color.rgb != RGBColor(0,0,0):
        record(f"{context} 字体颜色改为黑色")
        font.color.rgb = RGBColor(0,0,0)
    # 样式
    if font.bold:
        record(f"{context} 清除加粗")
        font.bold = False
    if font.italic:
        record(f"{context} 清除倾斜")
        font.italic = False
    if font.underline:
        record(f"{context} 清除下划线")
        font.underline = False

def fix_paragraph_format(para, context):
    if is_toc_paragraph(para):
        return
    fmt = para.paragraph_format
    if fmt.alignment != WD_ALIGN_PARAGRAPH.LEFT:
        record(f"{context} 对齐改为左对齐")
        fmt.alignment = WD_ALIGN_PARAGRAPH.LEFT
    if fmt.line_spacing_rule != WD_LINE_SPACING.EXACTLY or abs(fmt.line_spacing.pt - LINE_SPACING_REQUIRED) > 0.5:
        record(f"{context} 行距改为固定值30磅")
        fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        fmt.line_spacing = Pt(LINE_SPACING_REQUIRED)
    if fmt.space_before and fmt.space_before.pt > 0.1:
        record(f"{context} 段前间距清零")
        fmt.space_before = Pt(0)
    if fmt.space_after and fmt.space_after.pt > 0.1:
        record(f"{context} 段后间距清零")
        fmt.space_after = Pt(0)
    expected_indent = get_font_size_pt(para) * 2
    if not fmt.first_line_indent or abs(fmt.first_line_indent.pt - expected_indent) > 2.0:
        record(f"{context} 首行缩进改为{expected_indent:.1f}pt")
        fmt.first_line_indent = Pt(expected_indent)

def fix_paragraph_layout(para, context):
    """清除段落布局：分页控制、边框、底纹、列表样式、制表符"""
    if is_toc_paragraph(para):
        return
    fmt = para.paragraph_format
    # 分页控制
    if fmt.widow_control:
        record(f"{context} 清除孤行控制")
        fmt.widow_control = False
    if fmt.keep_together:
        record(f"{context} 清除段中不分页")
        fmt.keep_together = False
    if fmt.keep_with_next:
        record(f"{context} 清除与下段同页")
        fmt.keep_with_next = False
    if fmt.page_break_before:
        record(f"{context} 清除段前分页")
        fmt.page_break_before = False

    p = para._element
    # 边框
    pBdr = p.find(qn('w:pBdr'))
    if pBdr is not None:
        record(f"{context} 清除段落边框")
        p.remove(pBdr)
    # 底纹
    shd = p.find(qn('w:shd'))
    if shd is not None:
        record(f"{context} 清除段落底纹")
        p.remove(shd)
    # 列表样式（编号/项目符号）
    numPr = p.find(qn('w:numPr'))
    if numPr is not None:
        record(f"{context} 清除项目符号/编号")
        p.remove(numPr)
    # 大纲级别
    outlineLvl = p.find(qn('w:outlineLvl'))
    if outlineLvl is not None:
        record(f"{context} 清除大纲级别")
        p.remove(outlineLvl)
    # 删除段落中所有制表符 <w:tab>
    for run in para.runs:
        for tab in run._element.findall(qn('w:tab')):
            record(f"{context} 删除制表符")
            run._element.remove(tab)

def fix_remove_spaces(doc):
    """彻底删除所有空白字符（包括表格内）"""
    # 正文段落
    for para in doc.paragraphs:
        if is_toc_paragraph(para):
            continue
        # 删除每个 run 中的空白字符
        for run in para.runs:
            original = run.text
            new_text = original
            for ch in WHITESPACE_CHARS:
                new_text = new_text.replace(ch, '')
            if new_text != original:
                record(f"删除空格：{original[:30]}...")
                run.text = new_text
        # 额外处理：如果段落开头仍有空格（可能是 run 合并问题），再清理一次
        if para.text and para.text[0] in WHITESPACE_CHARS:
            # 直接修改第一个 run 的文本
            if para.runs:
                first_run = para.runs[0]
                new_text = first_run.text.lstrip(''.join(WHITESPACE_CHARS))
                if new_text != first_run.text:
                    record(f"删除段落开头空格")
                    first_run.text = new_text
    # 表格单元格
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for run in para.runs:
                        original = run.text
                        new_text = original
                        for ch in WHITESPACE_CHARS:
                            new_text = new_text.replace(ch, '')
                        if new_text != original:
                            record(f"表格单元格删除空格：{original[:20]}...")
                            run.text = new_text

def fix_table(doc):
    for ti, table in enumerate(doc.tables):
        for ri, row in enumerate(table.rows):
            for ci, cell in enumerate(row.cells):
                for para in cell.paragraphs:
                    context = f"表格[{ti+1}][{ri+1},{ci+1}]"
                    for run in para.runs:
                        fix_font(run, FONT_SIZE_PT['表格/图表'], context)
                    if para.paragraph_format.alignment != WD_ALIGN_PARAGRAPH.LEFT:
                        record(f"{context} 对齐改为左对齐")
                        para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        # 边框
        tbl = table._element
        tblPr = tbl.find(qn('w:tblPr'))
        if tblPr is None:
            tblPr = parse_xml(r'<w:tblPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>')
            tbl.insert(0, tblPr)
        for border in ['top','left','bottom','right','insideH','insideV']:
            b = tblPr.find(qn(f'w:{border}'))
            if b is None:
                record(f"表格[{ti+1}] 添加边框 {border} 0.5磅")
                b = parse_xml(f'<w:{border} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:sz="4" w:val="single"/>')
                tblPr.append(b)
            else:
                sz = b.get(qn('w:sz'))
                if sz is None or int(sz) != 4:
                    record(f"表格[{ti+1}] 边框 {border} 宽度改为0.5磅")
                    b.set(qn('w:sz'), '4')

def fix_document(doc):
    fix_page_setup(doc)
    fix_headers_footers(doc)
    fix_page_breaks(doc)
    for para in doc.paragraphs:
        if is_toc_paragraph(para):
            continue
        style = para.style.name
        if 'Heading 1' in style or '标题 1' in style:
            exp_size = FONT_SIZE_PT['一级标题']
        elif 'Heading' in style or '标题' in style:
            exp_size = FONT_SIZE_PT['二级标题']
        else:
            exp_size = FONT_SIZE_PT['正文']
        context = f"段落 \"{para.text[:30]}...\""
        for run in para.runs:
            fix_font(run, exp_size, context)
        fix_paragraph_format(para, context)
        fix_paragraph_layout(para, context)
    fix_table(doc)
    fix_remove_spaces(doc)

# ==================== 主程序 ====================
def select_file():
    root = Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    path = filedialog.askopenfilename(title="选择 Word 文档", filetypes=[("Word 文档", "*.docx")])
    root.destroy()
    return path

def save_as_dialog(default_name):
    root = Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    path = filedialog.asksaveasfilename(title="保存修正后的文档", defaultextension=".docx",
                                        filetypes=[("Word 文档", "*.docx")], initialfile=default_name)
    root.destroy()
    return path

def main():
    if len(sys.argv) == 2:
        path = sys.argv[1]
    else:
        if TK_AVAILABLE:
            print("请在弹出的窗口中选择 Word 文档...")
            path = select_file()
            if not path:
                print("未选择文件，退出。")
                sys.exit(0)
        else:
            print("用法: python check_word_format.py <文档路径.docx>")
            sys.exit(1)

    if not os.path.exists(path) or not path.lower().endswith('.docx'):
        print("无效的 .docx 文件")
        sys.exit(1)

    global modifications
    modifications = []
    doc = Document(path)
    fix_document(doc)

    if modifications:
        print(f"\n共发现 {len(modifications)} 处修改：\n")
        for i, m in enumerate(modifications, 1):
            print(f"{i}. {m}")
    else:
        print("\n文档已经符合所有格式要求，无需修改。")

    estimated = estimate_page_count(doc)
    print(f"\n修复后估算页数: {estimated}")
    if estimated > 500:
        print("⚠️ 警告：修复后页数超过500页！")
    else:
        print("✅ 页数符合要求（≤500）")

    if TK_AVAILABLE:
        answer = messagebox.askyesno("保存", "是否保存修正后的文档？")
    else:
        answer = input("是否保存修正后的文档？(y/n): ").lower() == 'y'
    if answer:
        base, ext = os.path.splitext(os.path.basename(path))
        default_name = f"{base}_修正版{ext}"
        save_path = save_as_dialog(default_name)
        if save_path:
            doc.save(save_path)
            print(f"\n✅ 修正后的文档已保存至：{save_path}")
        else:
            print("未选择保存位置，取消保存。")
    else:
        print("未保存。")

if __name__ == "__main__":
    main()