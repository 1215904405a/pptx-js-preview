#!/usr/bin/env python3
"""Generate a local sample PPTX that exercises common preview features."""

from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "public" / "samples" / "demo.pptx"
ASSET = ROOT / "public" / "samples" / "cover.png"


def make_cover() -> None:
    ASSET.parent.mkdir(parents=True, exist_ok=True)
    image = Image.new("RGB", (1280, 720), (18, 42, 84))
    draw = ImageDraw.Draw(image)
    draw.rectangle((0, 520, 1280, 720), fill=(76, 141, 255))
    draw.ellipse((860, 80, 1220, 440), fill=(255, 196, 72))
    draw.polygon([(80, 180), (280, 80), (420, 260), (160, 340)], fill=(88, 214, 176))
    image.save(ASSET)


def set_run(paragraph, text, size=20, bold=False, color=(255, 255, 255)):
    run = paragraph.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(*color)
    run.font.name = "Calibri"
    return run


def add_title_slide(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(str(ASSET), Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    box = slide.shapes.add_textbox(Inches(0.7), Inches(2.1), Inches(8.5), Inches(2.4))
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    set_run(p, "PPTX JS Preview", size=40, bold=True)
    p2 = tf.add_paragraph()
    set_run(p2, "本地解析 · 高还原幻灯片预览", size=22, color=(220, 230, 245))


def add_agenda_slide(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    fill = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    fill.fill.solid()
    fill.fill.fore_color.rgb = RGBColor(247, 248, 250)
    fill.line.fill.background()

    title = slide.shapes.add_textbox(Inches(0.7), Inches(0.4), Inches(10), Inches(0.8))
    set_run(title.text_frame.paragraphs[0], "预览能力一览", size=32, bold=True, color=(24, 32, 48))

    items = [
        ("01", "文本与字体", "标题、正文、对齐和颜色"),
        ("02", "形状与图片", "矩形、圆角、箭头和封面图"),
        ("03", "表格与图表", "单元格文本和柱状图"),
        ("04", "母版背景", "统一页脚与页码区域"),
    ]
    for i, (num, name, desc) in enumerate(items):
        top = 1.5 + i * 1.2
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(top), Inches(11.8), Inches(1.05))
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(255, 255, 255)
        card.line.color.rgb = RGBColor(220, 226, 234)
        badge = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.95), Inches(top + 0.22), Inches(0.6), Inches(0.6))
        badge.fill.solid()
        badge.fill.fore_color.rgb = RGBColor(76, 141, 255)
        badge.line.fill.background()
        badge.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        set_run(badge.text_frame.paragraphs[0], num, size=12, bold=True)
        text = slide.shapes.add_textbox(Inches(1.8), Inches(top + 0.18), Inches(10), Inches(0.7))
        set_run(text.text_frame.paragraphs[0], name, size=20, bold=True, color=(24, 32, 48))
        p = text.text_frame.add_paragraph()
        set_run(p, desc, size=14, color=(90, 99, 112))


def add_shape_slide(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(20, 24, 32)
    bg.line.fill.background()

    title = slide.shapes.add_textbox(Inches(0.6), Inches(0.35), Inches(10), Inches(0.6))
    set_run(title.text_frame.paragraphs[0], "形状、渐变与图片", size=28, bold=True)

    colors = [
        (MSO_SHAPE.ROUNDED_RECTANGLE, RGBColor(76, 141, 255), "圆角矩形"),
        (MSO_SHAPE.OVAL, RGBColor(88, 214, 176), "圆形"),
        (MSO_SHAPE.RIGHT_ARROW, RGBColor(255, 196, 72), "箭头"),
        (MSO_SHAPE.DIAMOND, RGBColor(255, 107, 107), "菱形"),
    ]
    for i, (shape_type, color, label) in enumerate(colors):
        left = 0.7 + i * 3.1
        shape = slide.shapes.add_shape(shape_type, Inches(left), Inches(1.6), Inches(2.6), Inches(1.8))
        shape.fill.solid()
        shape.fill.fore_color.rgb = color
        shape.line.fill.background()
        shape.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        set_run(shape.text_frame.paragraphs[0], label, size=16, bold=True, color=(20, 24, 32))

    slide.shapes.add_picture(str(ASSET), Inches(0.7), Inches(3.8), Inches(6.2), Inches(3.1))
    note = slide.shapes.add_textbox(Inches(7.2), Inches(4.2), Inches(5.2), Inches(2.2))
    tf = note.text_frame
    tf.word_wrap = True
    set_run(tf.paragraphs[0], "图片按原始比例嵌入幻灯片。", size=18, color=(230, 234, 240))
    p = tf.add_paragraph()
    set_run(p, "预览器会保留位置、尺寸和叠放顺序。", size=18, color=(230, 234, 240))


def add_table_chart_slide(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(255, 255, 255)
    bg.line.fill.background()

    title = slide.shapes.add_textbox(Inches(0.6), Inches(0.3), Inches(12), Inches(0.6))
    set_run(title.text_frame.paragraphs[0], "表格与图表", size=28, bold=True, color=(24, 32, 48))

    rows, cols = 5, 3
    table_shape = slide.shapes.add_table(rows, cols, Inches(0.6), Inches(1.2), Inches(6.0), Inches(3.4))
    table = table_shape.table
    data = [
        ["模块", "还原重点", "状态"],
        ["文本", "字号 / 颜色 / 对齐", "支持"],
        ["形状", "填充 / 线条 / 位置", "支持"],
        ["表格", "单元格与边框", "支持"],
        ["图表", "柱状图数据", "支持"],
    ]
    for r in range(rows):
        for c in range(cols):
            cell = table.cell(r, c)
            cell.text = data[r][c]
            for paragraph in cell.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(14)
                    run.font.bold = r == 0
                    run.font.color.rgb = RGBColor(24, 32, 48) if r else RGBColor(255, 255, 255)
            if r == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(76, 141, 255)

    chart_data = CategoryChartData()
    chart_data.categories = ["文本", "形状", "表格", "图表"]
    chart_data.add_series("覆盖度", (95, 90, 88, 80))
    slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(6.9),
        Inches(1.2),
        Inches(5.8),
        Inches(5.4),
        chart_data,
    )


def add_closing_slide(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(18, 42, 84)
    bg.line.fill.background()
    box = slide.shapes.add_textbox(Inches(1.2), Inches(2.6), Inches(10.8), Inches(2))
    p = box.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    set_run(p, "把本地 PPTX 拖进预览器即可", size=32, bold=True)
    p2 = box.text_frame.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    set_run(p2, "后续可直接打包发布到 GitHub", size=18, color=(210, 222, 240))


def main() -> None:
    make_cover()
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    add_title_slide(prs)
    add_agenda_slide(prs)
    add_shape_slide(prs)
    add_table_chart_slide(prs)
    add_closing_slide(prs)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    prs.save(OUT)
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
