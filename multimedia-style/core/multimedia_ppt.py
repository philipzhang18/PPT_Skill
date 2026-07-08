"""
Core multimedia PPT generation module
"""
from pptx import Presentation
from pptx.util import Cm, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import os

# Dell brand colors
DELL_BLUE = RGBColor(0x00, 0x76, 0xCE)
DELL_GREEN = RGBColor(0x00, 0x8A, 0x00)
DELL_DARK = RGBColor(0x1D, 0x1D, 0x1D)
DELL_GREY = RGBColor(0x6E, 0x6E, 0x6E)
DELL_LIGHT_GREY = RGBColor(0xF5, 0xF5, 0xF5)
DELL_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

class MultimediaPPT:
    """Dell 品牌多媒体 PPT 生成器"""

    def __init__(self):
        self.prs = Presentation()
        self.prs.slide_width = Cm(33.87)
        self.prs.slide_height = Cm(19.05)

    def add_text(self, slide, text, left, top, width, height,
                 size=14, bold=False, color=DELL_DARK, align=PP_ALIGN.LEFT):
        """添加文本框"""
        box = slide.shapes.add_textbox(Cm(left), Cm(top), Cm(width), Cm(height))
        tf = box.text_frame
        tf.word_wrap = True

        p = tf.paragraphs[0]
        p.alignment = align

        run = p.add_run()
        run.text = text
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = color
        return box

    def add_rect(self, slide, left, top, width, height, fill_color):
        """添加矩形"""
        shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Cm(left), Cm(top), Cm(width), Cm(height)
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
        shape.line.fill.background()
        return shape

    def add_cover(self, title, subtitle=''):
        """添加封面页"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])

        # Dell Blue 装饰条
        self.add_rect(slide, 0, 0, 33.87, 0.4, DELL_BLUE)

        # 标题
        self.add_text(slide, title, 2, 5, 30, 2,
                     size=48, bold=True, color=DELL_BLUE, align=PP_ALIGN.CENTER)

        # 副标题
        if subtitle:
            self.add_text(slide, subtitle, 2, 7.5, 30, 1,
                         size=20, color=DELL_GREY, align=PP_ALIGN.CENTER)

        return slide

    def save(self, filename):
        """保存 PPT"""
        os.makedirs(os.path.dirname(filename) or '.', exist_ok=True)
        self.prs.save(filename)
        print(f'Saved: {filename}')
