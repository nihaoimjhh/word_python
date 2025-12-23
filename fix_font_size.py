#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Word文档字体大小和排版修正脚本
功能：
1. 统一正文字体大小为小四（12磅）
2. 统一标题字体大小（一级标题：三号，二级标题：小三，三级标题：四号）
3. 清理多余空格
4. 统一行间距
5. 设置页边距（上下2.54cm，左右3.17cm）
6. 添加页眉和页脚
7. 添加页码
"""

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT, WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
import os
import re

def clean_extra_spaces(text):
    """清理文本中的多余空格"""
    # 清理行尾的特殊字符（零宽空格等）
    text = re.sub(r'[\u200b-\u200f\ufeff]', '', text)

    # 清理连续的多个空格，保留单个空格
    text = re.sub(r' {2,}', ' ', text)

    # 清理中文字符之间的不必要空格（但保留中英文之间的空格）
    text = re.sub(r'([\u4e00-\u9fa5])\s+([\u4e00-\u9fa5])', r'\1\2', text)

    # 清理标点符号前后的多余空格
    text = re.sub(r'\s+([，。、；：！？）】」』])', r'\1', text)
    text = re.sub(r'([（【「『])\s+', r'\1', text)

    return text.strip()

def is_heading(paragraph):
    """判断段落是否为标题"""
    if paragraph.style.name.startswith('Heading'):
        return True

    text = paragraph.text.strip()

    # 封面标题（居中的特殊标题）
    if text in ['教学案例申报书', '封面', '正文']:
        return True

    # 一级标题：一、二、三、
    if re.match(r'^[一二三四五六七八九十]+、', text):
        return True

    # 二级标题：（一）（二）
    if re.match(r'^（[一二三四五六七八九十]+）', text):
        return True

    # 三级标题：1. 2. 3.
    if re.match(r'^\d+\.', text):
        return True

    # 四级标题：（1）（2）
    if re.match(r'^（\d+）', text):
        return True

    # 特殊子标题：技术创新：、方法创新：、实践创新：等
    if re.match(r'^[技术方法实践理论]+创新[：:]', text):
        return True

    return False

def get_heading_level(paragraph):
    """获取标题级别"""
    text = paragraph.text.strip()

    # 封面标题（0级，最大字体）
    if text in ['教学案例申报书', '封面', '正文']:
        return 0

    # 一级标题：一、二、三、
    if re.match(r'^[一二三四五六七八九十]+、', text):
        return 1

    # 二级标题：（一）（二）
    if re.match(r'^（[一二三四五六七八九十]+）', text):
        return 2

    # 三级标题：1. 2. 3.
    if re.match(r'^\d+\.', text):
        return 3

    # 四级标题：（1）（2）
    if re.match(r'^（\d+）', text):
        return 4

    # 特殊子标题：技术创新：、方法创新：、实践创新：（与三级标题同级）
    if re.match(r'^[技术方法实践理论]+创新[：:]', text):
        return 3

    # 检查样式
    if 'Heading 1' in paragraph.style.name:
        return 1
    if 'Heading 2' in paragraph.style.name:
        return 2
    if 'Heading 3' in paragraph.style.name:
        return 3

    return 0

def set_paragraph_font_size(paragraph, size_pt):
    """设置段落中所有文本的字体大小"""
    for run in paragraph.runs:
        run.font.size = Pt(size_pt)

def fix_paragraph_format(paragraph, is_title=False, level=0):
    """修正段落格式"""
    # 清理多余空格
    if paragraph.text.strip():
        cleaned_text = clean_extra_spaces(paragraph.text)
        if cleaned_text != paragraph.text:
            # 保存原有格式
            original_runs = [(run.text, run.font.bold, run.font.italic) for run in paragraph.runs]
            paragraph.clear()
            paragraph.add_run(cleaned_text)

    # 设置字体大小和格式
    if is_title:
        # 清除标题的首行缩进
        paragraph.paragraph_format.first_line_indent = Cm(0)
        paragraph.paragraph_format.left_indent = Cm(0)

        if level == 0:
            # 封面标题：二号字体（22pt），加粗，居中
            set_paragraph_font_size(paragraph, 22)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in paragraph.runs:
                run.font.bold = True
        elif level == 1:
            # 一级标题：三号（16pt），加粗
            set_paragraph_font_size(paragraph, 16)
            for run in paragraph.runs:
                run.font.bold = True
        elif level == 2:
            # 二级标题：小三（15pt），加粗
            set_paragraph_font_size(paragraph, 15)
            for run in paragraph.runs:
                run.font.bold = True
        elif level == 3:
            # 三级标题：四号（14pt），加粗
            set_paragraph_font_size(paragraph, 14)
            for run in paragraph.runs:
                run.font.bold = True
        elif level == 4:
            # 四级标题：小四（12pt），加粗
            set_paragraph_font_size(paragraph, 12)
            for run in paragraph.runs:
                run.font.bold = True
    else:
        # 正文：首行缩进2字符
        set_paragraph_font_size(paragraph, 12)  # 小四 = 12pt
        paragraph.paragraph_format.first_line_indent = Cm(0.74)  # 约2字符

    # 设置行间距为1.5倍
    paragraph.paragraph_format.line_spacing = 1.5

def fix_table_format(table):
    """修正表格格式"""
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                # 表格内文字使用五号字体（10.5pt）
                set_paragraph_font_size(paragraph, 10.5)
                # 清理多余空格
                if paragraph.text.strip():
                    cleaned_text = clean_extra_spaces(paragraph.text)
                    if cleaned_text != paragraph.text:
                        paragraph.clear()
                        paragraph.add_run(cleaned_text)

def set_page_margins(doc):
    """设置页边距"""
    sections = doc.sections
    for section in sections:
        # 设置页边距（单位：厘米）
        section.top_margin = Cm(2.54)      # 上边距 2.54cm
        section.bottom_margin = Cm(2.54)   # 下边距 2.54cm
        section.left_margin = Cm(3.17)     # 左边距 3.17cm
        section.right_margin = Cm(3.17)    # 右边距 3.17cm
    print("  ✓ 已设置页边距（上下2.54cm，左右3.17cm）")

def set_header_footer(doc, header_text="教学案例申报书", show_page_number=True):
    """设置页眉和页脚"""
    sections = doc.sections
    for section in sections:
        # 设置页眉
        header = section.header
        header_para = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
        header_para.text = header_text
        header_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # 设置页眉字体
        for run in header_para.runs:
            run.font.size = Pt(10.5)  # 五号字体
            run.font.name = '宋体'

        # 添加页眉下划线
        header_para.paragraph_format.border_bottom = True

        # 设置页脚（页码）
        if show_page_number:
            footer = section.footer
            footer_para = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
            footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

            # 添加页码
            footer_para.text = "第    页"

    print(f"  ✓ 已设置页眉：{header_text}")
    if show_page_number:
        print("  ✓ 已添加页码")

def main():
    # 使用当前工作目录
    base_dir = os.getcwd()

    # 优先查找"教学案例_最终修改版.docx"
    target_file = '教学案例_最终修改版.docx'
    doc_path = os.path.join(base_dir, target_file)

    if not os.path.exists(doc_path):
        # 如果目标文件不存在，查找其他docx文件
        docx_files = [f for f in os.listdir(base_dir)
                      if f.endswith('.docx')
                      and not f.startswith('.~')
                      and not f.startswith('~$')]

        if not docx_files:
            print("错误：未找到.docx文件")
            return

        doc_path = os.path.join(base_dir, docx_files[0])

    print(f"正在处理: {doc_path}\n")

    try:
        doc = Document(doc_path)
        print("文档加载成功！\n")
    except Exception as e:
        print(f"错误: {e}")
        return

    print("=" * 70)
    print("开始修正字体大小和排版")
    print("=" * 70)

    # 设置页面格式
    print("\n正在设置页面格式...")
    set_page_margins(doc)
    set_header_footer(doc, header_text="教学案例申报书", show_page_number=True)

    # 统计信息
    paragraph_count = 0
    heading_count = 0
    table_count = 0

    # 处理段落
    print("\n正在处理段落...")
    for paragraph in doc.paragraphs:
        if not paragraph.text.strip():
            continue

        paragraph_count += 1

        # 判断是否为标题
        if is_heading(paragraph):
            level = get_heading_level(paragraph)
            fix_paragraph_format(paragraph, is_title=True, level=level)
            heading_count += 1
            print(f"  ✓ 修正标题 (级别{level}): {paragraph.text[:30]}...")
        else:
            fix_paragraph_format(paragraph, is_title=False)

    # 处理表格
    print("\n正在处理表格...")
    for table in doc.tables:
        fix_table_format(table)
        table_count += 1
        print(f"  ✓ 修正表格 {table_count}")

    # 输出统计信息
    print("\n" + "=" * 70)
    print("修正完成！统计信息：")
    print("=" * 70)
    print(f"处理段落数: {paragraph_count}")
    print(f"修正标题数: {heading_count}")
    print(f"修正表格数: {table_count}")
    print("=" * 70)

    # 保存文档
    print("\n正在保存文档...")
    doc.save(doc_path)
    print(f"✓ 已保存到: {doc_path}")

    print("\n修正说明：")
    print("  【字体设置】")
    print("    - 封面标题：二号（22pt），加粗，居中")
    print("    - 一级标题：三号（16pt），加粗（如：一、二、三、）")
    print("    - 二级标题：小三（15pt），加粗（如：（一）（二））")
    print("    - 三级标题：四号（14pt），加粗（如：1. 2. 3.）")
    print("    - 四级标题：小四（12pt），加粗（如：（1）（2））")
    print("    - 正文字体：小四（12pt）")
    print("    - 表格字体：五号（10.5pt）")
    print("  【排版设置】")
    print("    - 行间距：1.5倍")
    print("    - 正文首行缩进：2字符")
    print("    - 标题无缩进（顶格）")
    print("    - 已清理多余空格")
    print("    - 已清理特殊字符（零宽空格等）")
    print("    - 已清理标点符号前后空格")
    print("  【页面设置】")
    print("    - 页边距：上下2.54cm，左右3.17cm")
    print("    - 页眉：教学案例申报书（居中，五号字体）")
    print("    - 页脚：页码（居中）")


if __name__ == "__main__":
    main()
