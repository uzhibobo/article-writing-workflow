#!/usr/bin/env python3
"""
文章导出工具（支持图片插入与自动裁剪四周）
支持导出为 Word (.docx)、PDF、Markdown (.md) 格式
"""

import argparse
import os
import re
from typing import Optional, List, Dict


def crop_borders(image_path: str, output_path: Optional[str] = None, crop_ratio: float = 0.06) -> bool:
    """
    裁剪图片四周（去除水印）

    Args:
        image_path: 输入图片路径
        output_path: 输出图片路径，如果为 None 则覆盖原文件
        crop_ratio: 裁剪比例（每侧裁剪的比例，默认 0.06 即 6%）

    Returns:
        是否成功裁剪
    """
    try:
        from PIL import Image
    except ImportError:
        print("警告：缺少 Pillow 库，无法裁剪图片。请安装：pip install Pillow")
        return False

    if output_path is None:
        output_path = image_path

    try:
        # 打开图片
        img = Image.open(image_path)
        width, height = img.size

        # 计算裁剪区域（每侧裁剪 crop_ratio）
        crop_left = int(width * crop_ratio)
        crop_top = int(height * crop_ratio)
        crop_right = int(width * (1 - crop_ratio))
        crop_bottom = int(height * (1 - crop_ratio))

        # 检查裁剪后尺寸是否合理
        if crop_left >= crop_right or crop_top >= crop_bottom:
            print(f"裁剪比例过大，跳过裁剪：{image_path}")
            return False

        # 裁剪图片（左上右下）
        cropped = img.crop((crop_left, crop_top, crop_right, crop_bottom))
        cropped.save(output_path)
        print(f"已裁剪四周：{image_path} -> {output_path} (裁剪比例: {crop_ratio*100:.0f}%)")
        return True

    except Exception as e:
        print(f"裁剪失败：{image_path}，错误：{e}")
        return False


def process_images_with_crop(images: List[Dict], crop_borders: bool = True) -> List[Dict]:
    """
    处理图片列表，自动裁剪四周

    Args:
        images: 图片信息列表
        crop_borders: 是否裁剪四周

    Returns:
        处理后的图片信息列表
    """
    if not crop_borders:
        return images

    processed_images = []
    for image in images:
        image_path = image['image_path']

        # 检查图片是否存在
        if os.path.exists(image_path):
            # 裁剪四周
            success = crop_borders(image_path, crop_ratio=0.06)

            # 记录处理结果
            if success:
                image['borders_cropped'] = True
            else:
                image['borders_cropped'] = False

            processed_images.append(image)
        else:
            print(f"警告：图片文件不存在 {image_path}")
            image['borders_cropped'] = False
            processed_images.append(image)

    return processed_images


def parse_images_from_content(article_content: str, images_dir: str = "./images/") -> List[Dict]:
    """
    从文章内容中解析图片标记

    Args:
        article_content: 文章内容
        images_dir: 图片目录

    Returns:
        图片信息列表，每个元素包含：position, description, image_path
    """
    images = []
    lines = article_content.split('\n')

    # 匹配 [IMAGE: 描述] 格式
    pattern = re.compile(r'\[IMAGE:\s*(.*?)\]')

    for i, line in enumerate(lines):
        match = pattern.search(line)
        if match:
            description = match.group(1)
            # 尝试提取图片编号（image_01, image_02 等）
            image_num_match = re.search(r'image_(\d+)', description, re.IGNORECASE)
            if image_num_match:
                image_num = image_num_match.group(1)
                image_filename = f"image_{image_num.zfill(2)}.jpg"
                image_path = os.path.join(images_dir, image_filename)
            else:
                # 如果没有编号，使用默认编号
                image_path = os.path.join(images_dir, f"image_{len(images)+1:02d}.jpg")

            images.append({
                'line_number': i,
                'description': description,
                'image_path': image_path,
                'line_content': line
            })

    return images


def export_to_markdown(article_content: str, output_filename: str, images_dir: str = "./images/",
                       crop_borders: bool = True) -> str:
    """
    导出文章为 Markdown 格式（支持图片插入）

    Args:
        article_content: 文章内容
        output_filename: 输出文件名（不含扩展名）
        images_dir: 图片目录
        crop_borders: 是否裁剪图片四周

    Returns:
        生成的文件路径
    """
    filename = f"{output_filename}.md"
    filepath = os.path.join(".", filename)

    # 解析图片
    images = parse_images_from_content(article_content, images_dir)

    # 处理图片
    if crop_borders:
        images = process_images_with_crop(images, crop_borders)

    # 替换图片标记
    lines = article_content.split('\n')
    result_lines = []

    for i, line in enumerate(lines):
        # 检查是否是图片标记行
        is_image_line = False
        for image in images:
            if image['line_number'] == i:
                is_image_line = True
                # 插入图片 Markdown 语法
                image_relative_path = os.path.relpath(image['image_path'], ".")
                img_markdown = "\n\n![{}]({})\n\n".format(image['description'], image_relative_path)
                result_lines.append(img_markdown)
                break

        if not is_image_line:
            result_lines.append(line)

    # 写入文件
    with open(filepath, "w", encoding="utf-8") as f:
        f.write('\n'.join(result_lines))

    return filepath


def export_to_word(article_content: str, output_filename: str, images_dir: str = "./images/",
                   crop_borders: bool = True) -> Optional[str]:
    """
    导出文章为 Word 格式（支持图片插入）

    Args:
        article_content: 文章内容（Markdown 格式）
        output_filename: 输出文件名（不含扩展名）
        images_dir: 图片目录
        crop_borders: 是否裁剪图片四周

    Returns:
        生成的文件路径，如果失败则返回 None
    """
    try:
        from docx import Document
        from docx.shared import Pt, RGBColor, Inches
        from docx.enum.text import WD_ALIGN_PARAGRAPH
    except ImportError:
        print("错误：缺少 python-docx 库，请安装：pip install python-docx")
        return None

    filename = f"{output_filename}.docx"
    filepath = os.path.join(".", filename)

    # 创建 Word 文档
    doc = Document()

    # 设置默认字体
    doc.styles['Normal'].font.name = '宋体'
    doc.styles['Normal']._element.rPr.rFonts.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia', '宋体')
    doc.styles['Normal'].font.size = Pt(12)

    # 解析图片
    images = parse_images_from_content(article_content, images_dir)

    # 处理图片
    if crop_borders:
        images = process_images_with_crop(images, crop_borders)

    image_map = {img['line_number']: img for img in images}

    # 解析 Markdown 内容并写入 Word
    lines = article_content.split('\n')
    for i, line in enumerate(lines):
        line = line.strip()

        if not line:
            continue

        # 检查是否是图片标记行
        if i in image_map:
            image = image_map[i]
            # 插入图片
            if os.path.exists(image['image_path']):
                try:
                    # 调整图片大小（宽度 6 英寸）
                    doc.add_picture(image['image_path'], width=Inches(6))
                    # 居中对齐
                    last_paragraph = doc.paragraphs[-1]
                    last_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    # 添加图片说明
                    p = doc.add_paragraph(image['description'])
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.runs[0].font.size = Pt(10)
                    p.runs[0].font.color.rgb = RGBColor(128, 128, 128)
                except Exception as e:
                    print(f"警告：插入图片失败 {image['image_path']}：{e}")
            else:
                print(f"警告：图片文件不存在 {image['image_path']}")
            continue

        # 处理标题
        if line.startswith('# '):
            p = doc.add_heading(line[2:], level=1)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.runs[0].font.size = Pt(18)
            p.runs[0].font.bold = True

        elif line.startswith('## '):
            p = doc.add_heading(line[3:], level=2)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.runs[0].font.size = Pt(16)
            p.runs[0].font.bold = True

        elif line.startswith('### '):
            p = doc.add_heading(line[4:], level=3)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.runs[0].font.size = Pt(14)
            p.runs[0].font.bold = True

        # 处理普通段落
        else:
            p = doc.add_paragraph(line)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # 保存文档
    doc.save(filepath)

    return filepath


def export_to_pdf(article_content: str, output_filename: str, images_dir: str = "./images/",
                  crop_borders: bool = True) -> Optional[str]:
    """
    导出文章为 PDF 格式（支持图片插入）

    Args:
        article_content: 文章内容（Markdown 格式）
        output_filename: 输出文件名（不含扩展名）
        images_dir: 图片目录
        crop_borders: 是否裁剪图片四周

    Returns:
        生成的文件路径，如果失败则返回 None
    """
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.units import inch
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Image
        from reportlab.lib.enums import TA_LEFT, TA_CENTER
        from reportlab.lib import colors
    except ImportError:
        print("错误：缺少 reportlab 库，请安装：pip install reportlab")
        return None

    filename = f"{output_filename}.pdf"
    filepath = os.path.join(".", filename)

    # 创建 PDF 文档
    doc = SimpleDocTemplate(
        filepath,
        pagesize=A4,
        rightMargin=72,
        leftMargin=72,
        topMargin=72,
        bottomMargin=18
    )

    # 设置样式
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(
        name='CustomHeading',
        parent=styles['Heading1'],
        fontSize=18,
        textColor=colors.HexColor('#000000'),
        spaceAfter=12,
    ))
    styles.add(ParagraphStyle(
        name='CustomBody',
        parent=styles['BodyText'],
        fontSize=12,
        textColor=colors.HexColor('#333333'),
        leading=16,
        spaceAfter=8,
        alignment=TA_LEFT,
    ))
    styles.add(ParagraphStyle(
        name='ImageCaption',
        parent=styles['BodyText'],
        fontSize=10,
        textColor=colors.HexColor('#666666'),
        alignment=TA_CENTER,
        spaceAfter=12,
    ))

    # 解析图片
    images = parse_images_from_content(article_content, images_dir)

    # 处理图片
    if crop_borders:
        images = process_images_with_crop(images, crop_borders)

    image_map = {img['line_number']: img for img in images}

    # 构建 PDF 内容
    story = []
    lines = article_content.split('\n')

    for i, line in enumerate(lines):
        line = line.strip()

        if not line:
            story.append(Spacer(1, 0.2 * inch))
            continue

        # 检查是否是图片标记行
        if i in image_map:
            image = image_map[i]
            # 插入图片
            if os.path.exists(image['image_path']):
                try:
                    img = Image(image['image_path'], width=6 * inch)
                    img.hAlign = 'CENTER'
                    story.append(img)
                    # 添加图片说明
                    caption = Paragraph(image['description'], styles['ImageCaption'])
                    story.append(caption)
                except Exception as e:
                    print(f"警告：插入图片失败 {image['image_path']}：{e}")
            else:
                print(f"警告：图片文件不存在 {image['image_path']}")
            continue

        # 处理标题
        if line.startswith('# '):
            heading = Paragraph(line[2:], styles['CustomHeading'])
            story.append(heading)
        elif line.startswith('## '):
            heading = Paragraph(line[3:], styles['Heading2'])
            story.append(heading)
        elif line.startswith('### '):
            heading = Paragraph(line[4:], styles['Heading3'])
            story.append(heading)
        else:
            # 处理普通段落
            para = Paragraph(line, styles['CustomBody'])
            story.append(para)

    # 生成 PDF
    doc.build(story)

    return filepath


def export_document(article_content: str, format: str, filename: str,
                   images_dir: str = "./images/", crop_borders: bool = True) -> List[str]:
    """
    导出文章

    Args:
        article_content: 文章内容
        format: 导出格式（md/docx/pdf/all）
        filename: 输出文件名（不含扩展名）
        images_dir: 图片目录
        crop_borders: 是否裁剪图片四周

    Returns:
        生成的文件路径列表
    """
    generated_files = []

    if format.lower() in ['md', 'all']:
        filepath = export_to_markdown(article_content, filename, images_dir, crop_borders)
        if filepath:
            generated_files.append(filepath)
            print(f"✓ 已生成 Markdown: {filepath}")

    if format.lower() in ['docx', 'all']:
        filepath = export_to_word(article_content, filename, images_dir, crop_borders)
        if filepath:
            generated_files.append(filepath)
            print(f"✓ 已生成 Word: {filepath}")

    if format.lower() in ['pdf', 'all']:
        filepath = export_to_pdf(article_content, filename, images_dir, crop_borders)
        if filepath:
            generated_files.append(filepath)
            print(f"✓ 已生成 PDF: {filepath}")

    return generated_files


def main():
    parser = argparse.ArgumentParser(description='文章导出工具（支持图片插入与自动裁剪四周）')
    parser.add_argument('--content', type=str, required=True, help='文章内容（支持 Markdown 格式）')
    parser.add_argument('--format', type=str, default='all', choices=['md', 'docx', 'pdf', 'all'],
                        help='导出格式')
    parser.add_argument('--filename', type=str, required=True, help='输出文件名（不含扩展名）')
    parser.add_argument('--images-dir', type=str, default='./images/', help='图片目录')
    parser.add_argument('--crop-borders', action='store_true', default=True,
                        help='是否自动裁剪图片四周（默认启用）')

    args = parser.parse_args()

    # 导出文档
    generated_files = export_document(
        args.content,
        args.format,
        args.filename,
        args.images_dir,
        args.crop_borders
    )

    if generated_files:
        print(f"\n成功生成 {len(generated_files)} 个文件：")
        for f in generated_files:
            print(f"  - {f}")
    else:
        print("\n未生成任何文件")


if __name__ == '__main__':
    main()
