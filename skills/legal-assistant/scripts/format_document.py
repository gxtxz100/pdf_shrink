#!/usr/bin/env python3
"""
Word文档格式化脚本
用于将法律文书格式化为符合公文格式要求的Word文档

功能：
1. 设置页面格式（页边距、纸张大小）
2. 设置正文字体字号（仿宋、三号）
3. 自动识别并格式化标题（一级、二级、三级）
4. 设置行距和段落格式
5. 添加页码

用法：
    python format_document.py <输入文件> <输出文件> [选项]
    
选项：
    --no-page-number    不添加页码
    --detect-headings   自动检测并格式化标题
"""

import sys
import re
import argparse
from pathlib import Path

try:
    from docx import Document
    from docx.shared import Pt, Cm, Twips
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.enum.style import WD_STYLE_TYPE
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("错误: 请先安装python-docx库")
    print("安装命令: pip install python-docx")
    sys.exit(1)


# 标题检测正则表达式
HEADING1_PATTERNS = [
    r'^[一二三四五六七八九十]+[、．.]',  # 一、二、三、
    r'^第[一二三四五六七八九十]+[章节条款]',  # 第一章、第一节
]

HEADING2_PATTERNS = [
    r'^[（\(][一二三四五六七八九十]+[）\)]',  # （一）（二）
    r'^（[一二三四五六七八九十]+）',
]

HEADING3_PATTERNS = [
    r'^\d+[、．.\s]',  # 1、 2、 3.
    r'^[（\(]\d+[）\)]',  # （1）（2）
]


def set_chinese_font(element, font_name):
    """设置中文字体"""
    element.font.name = font_name
    element._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)


def detect_heading_level(text):
    """检测标题级别"""
    text = text.strip()
    
    for pattern in HEADING1_PATTERNS:
        if re.match(pattern, text):
            return 1
    
    for pattern in HEADING2_PATTERNS:
        if re.match(pattern, text):
            return 2
    
    for pattern in HEADING3_PATTERNS:
        if re.match(pattern, text):
            return 3
    
    return 0  # 非标题


def add_page_number(doc):
    """添加页码（格式：- X -）"""
    for section in doc.sections:
        footer = section.footer
        footer.is_linked_to_previous = False
        
        # 清除现有内容
        for paragraph in footer.paragraphs:
            paragraph.clear()
        
        paragraph = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # 添加 "- "
        run1 = paragraph.add_run("- ")
        run1.font.name = '仿宋_GB2312'
        run1.font.size = Pt(14)  # 四号
        run1._element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')
        
        # 添加页码字段
        run2 = paragraph.add_run()
        fldChar1 = OxmlElement('w:fldChar')
        fldChar1.set(qn('w:fldCharType'), 'begin')
        run2._r.append(fldChar1)
        
        run3 = paragraph.add_run()
        instrText = OxmlElement('w:instrText')
        instrText.text = "PAGE"
        run3._r.append(instrText)
        
        run4 = paragraph.add_run()
        fldChar2 = OxmlElement('w:fldChar')
        fldChar2.set(qn('w:fldCharType'), 'end')
        run4._r.append(fldChar2)
        
        # 添加 " -"
        run5 = paragraph.add_run(" -")
        run5.font.name = '仿宋_GB2312'
        run5.font.size = Pt(14)
        run5._element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')


def format_paragraph_as_body(paragraph):
    """格式化段落为正文格式"""
    # 段落格式
    paragraph.paragraph_format.first_line_indent = Cm(0.74)  # 首行缩进2字符
    paragraph.paragraph_format.line_spacing = Pt(28)  # 固定行距28磅
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    
    # 字体格式
    for run in paragraph.runs:
        run.font.name = '仿宋_GB2312'
        run.font.size = Pt(16)  # 三号
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')


def format_paragraph_as_heading1(paragraph):
    """格式化段落为一级标题（黑体）"""
    paragraph.paragraph_format.first_line_indent = Pt(0)
    paragraph.paragraph_format.line_spacing = Pt(28)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    
    for run in paragraph.runs:
        run.font.name = '黑体'
        run.font.size = Pt(16)
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')


def format_paragraph_as_heading2(paragraph):
    """格式化段落为二级标题（楷体）"""
    paragraph.paragraph_format.first_line_indent = Pt(0)
    paragraph.paragraph_format.line_spacing = Pt(28)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    
    for run in paragraph.runs:
        run.font.name = '楷体_GB2312'
        run.font.size = Pt(16)
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '楷体_GB2312')


def format_paragraph_as_heading3(paragraph):
    """格式化段落为三级标题（仿宋）"""
    paragraph.paragraph_format.first_line_indent = Pt(0)
    paragraph.paragraph_format.line_spacing = Pt(28)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    
    for run in paragraph.runs:
        run.font.name = '仿宋_GB2312'
        run.font.size = Pt(16)
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')


def format_paragraph_as_title(paragraph):
    """格式化段落为文书标题"""
    paragraph.paragraph_format.first_line_indent = Pt(0)
    paragraph.paragraph_format.line_spacing = Pt(28)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(28)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    for run in paragraph.runs:
        run.font.name = '方正小标宋简体'
        run.font.size = Pt(22)  # 二号
        run.bold = True
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '方正小标宋简体')


def is_title_paragraph(text):
    """判断是否为文书标题"""
    title_keywords = [
        '起诉状', '答辩状', '上诉状', '辩护词', '代理词', 
        '律师函', '法律意见书', '合同', '申请书', '证据目录',
        '阅卷笔录', '辩护意见', '审查意见'
    ]
    text = text.strip()
    return any(keyword in text for keyword in title_keywords) and len(text) < 30


def format_legal_document(input_file, output_file, add_page_num=True, detect_headings=True):
    """
    格式化法律文书为公文格式
    
    参数:
        input_file: 输入的Word文档路径
        output_file: 输出的Word文档路径
        add_page_num: 是否添加页码
        detect_headings: 是否自动检测标题
    """
    # 打开文档
    doc = Document(input_file)
    
    # 设置页面格式
    for section in doc.sections:
        # 设置页边距（上3.7cm, 下3.5cm, 左2.8cm, 右2.6cm）
        section.top_margin = Cm(3.7)
        section.bottom_margin = Cm(3.5)
        section.left_margin = Cm(2.8)
        section.right_margin = Cm(2.6)
        # A4纸张
        section.page_width = Cm(21)
        section.page_height = Cm(29.7)
    
    # 设置默认样式
    style = doc.styles['Normal']
    style.font.name = '仿宋_GB2312'
    style.font.size = Pt(16)
    style.paragraph_format.line_spacing = Pt(28)
    style.paragraph_format.first_line_indent = Cm(0.74)
    style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(0)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')
    
    # 格式化所有段落
    is_first_paragraph = True
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        
        if not text:
            continue
        
        # 检测文书标题（通常是第一段或包含特定关键词的居中段落）
        if is_first_paragraph and is_title_paragraph(text):
            format_paragraph_as_title(paragraph)
            is_first_paragraph = False
            continue
        
        is_first_paragraph = False
        
        if detect_headings:
            # 检测标题级别
            heading_level = detect_heading_level(text)
            
            if heading_level == 1:
                format_paragraph_as_heading1(paragraph)
            elif heading_level == 2:
                format_paragraph_as_heading2(paragraph)
            elif heading_level == 3:
                format_paragraph_as_heading3(paragraph)
            else:
                format_paragraph_as_body(paragraph)
        else:
            format_paragraph_as_body(paragraph)
    
    # 格式化表格
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    paragraph.paragraph_format.first_line_indent = Pt(0)
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for run in paragraph.runs:
                        run.font.name = '仿宋_GB2312'
                        run.font.size = Pt(14)  # 表格字号稍小
                        run._element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')
    
    # 添加页码
    if add_page_num:
        try:
            add_page_number(doc)
        except Exception as e:
            print(f"警告: 添加页码失败 - {e}")
    
    # 保存文档
    doc.save(output_file)
    print(f"文档已格式化并保存到: {output_file}")


def main():
    parser = argparse.ArgumentParser(
        description='将法律文书格式化为符合公文格式要求的Word文档',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
示例:
    python format_document.py input.docx output.docx
    python format_document.py input.docx output.docx --no-page-number
    python format_document.py input.docx output.docx --no-detect-headings
        '''
    )
    parser.add_argument('input_file', help='输入的Word文档路径')
    parser.add_argument('output_file', help='输出的Word文档路径')
    parser.add_argument('--no-page-number', action='store_true', 
                        help='不添加页码')
    parser.add_argument('--no-detect-headings', action='store_true',
                        help='不自动检测标题')
    
    args = parser.parse_args()
    
    # 检查输入文件是否存在
    if not Path(args.input_file).exists():
        print(f"错误: 输入文件不存在 - {args.input_file}")
        sys.exit(1)
    
    try:
        format_legal_document(
            args.input_file, 
            args.output_file,
            add_page_num=not args.no_page_number,
            detect_headings=not args.no_detect_headings
        )
    except Exception as e:
        print(f"错误: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
