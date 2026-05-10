import os
from typing import Dict, Any, List
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# 预设风格配置 - 26 种风格
STYLES = {
    # 基础商务风格
    "business_blue": {
        "name": "商务蓝",
        "primary_color": RGBColor(0, 82, 147),
        "secondary_color": RGBColor(240, 248, 255),
        "accent_color": RGBColor(0, 140, 220),
        "light_color": RGBColor(200, 220, 240),
        "font_title": "Arial",
        "font_body": "Calibri",
    },
    "business_dark": {
        "name": "商务深蓝",
        "primary_color": RGBColor(0, 32, 96),
        "secondary_color": RGBColor(230, 235, 245),
        "accent_color": RGBColor(0, 80, 180),
        "light_color": RGBColor(180, 200, 230),
        "font_title": "Arial",
        "font_body": "Calibri",
    },
    "business_gray": {
        "name": "商务灰",
        "primary_color": RGBColor(64, 64, 64),
        "secondary_color": RGBColor(250, 250, 250),
        "accent_color": RGBColor(100, 100, 100),
        "light_color": RGBColor(200, 200, 200),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    # 学术风格
    "academic_blue": {
        "name": "学术蓝",
        "primary_color": RGBColor(31, 73, 125),
        "secondary_color": RGBColor(245, 248, 255),
        "accent_color": RGBColor(60, 120, 180),
        "light_color": RGBColor(180, 200, 230),
        "font_title": "Times New Roman",
        "font_body": "Arial",
    },
    "academic_green": {
        "name": "学术绿",
        "primary_color": RGBColor(55, 96, 72),
        "secondary_color": RGBColor(240, 248, 240),
        "accent_color": RGBColor(80, 140, 100),
        "light_color": RGBColor(180, 210, 190),
        "font_title": "Times New Roman",
        "font_body": "Arial",
    },
    "academic_purple": {
        "name": "学术紫",
        "primary_color": RGBColor(75, 0, 130),
        "secondary_color": RGBColor(248, 245, 255),
        "accent_color": RGBColor(120, 60, 180),
        "light_color": RGBColor(200, 180, 230),
        "font_title": "Times New Roman",
        "font_body": "Arial",
    },
    # 培训/教育风格
    "training_green": {
        "name": "培训绿",
        "primary_color": RGBColor(0, 128, 128),
        "secondary_color": RGBColor(240, 250, 248),
        "accent_color": RGBColor(0, 180, 160),
        "light_color": RGBColor(180, 230, 220),
        "font_title": "Verdana",
        "font_body": "Arial",
    },
    "training_orange": {
        "name": "培训橙",
        "primary_color": RGBColor(230, 126, 34),
        "secondary_color": RGBColor(255, 248, 240),
        "accent_color": RGBColor(255, 160, 80),
        "light_color": RGBColor(255, 220, 180),
        "font_title": "Verdana",
        "font_body": "Arial",
    },
    "training_red": {
        "name": "培训红",
        "primary_color": RGBColor(192, 57, 43),
        "secondary_color": RGBColor(255, 245, 245),
        "accent_color": RGBColor(220, 80, 70),
        "light_color": RGBColor(255, 180, 180),
        "font_title": "Verdana",
        "font_body": "Arial",
    },
    # 产品/科技风格
    "product_dark": {
        "name": "科技深灰",
        "primary_color": RGBColor(64, 64, 64),
        "secondary_color": RGBColor(250, 252, 255),
        "accent_color": RGBColor(100, 130, 160),
        "light_color": RGBColor(180, 190, 200),
        "font_title": "Arial",
        "font_body": "Helvetica",
    },
    "product_blue": {
        "name": "科技蓝",
        "primary_color": RGBColor(41, 128, 185),
        "secondary_color": RGBColor(235, 245, 255),
        "accent_color": RGBColor(70, 160, 220),
        "light_color": RGBColor(180, 210, 240),
        "font_title": "Arial",
        "font_body": "Helvetica",
    },
    "product_purple": {
        "name": "科技紫",
        "primary_color": RGBColor(142, 68, 173),
        "secondary_color": RGBColor(250, 245, 255),
        "accent_color": RGBColor(170, 100, 200),
        "light_color": RGBColor(210, 180, 240),
        "font_title": "Arial",
        "font_body": "Helvetica",
    },
    # 创意风格
    "creative_red": {
        "name": "创意红",
        "primary_color": RGBColor(231, 76, 60),
        "secondary_color": RGBColor(255, 245, 245),
        "accent_color": RGBColor(250, 120, 100),
        "light_color": RGBColor(255, 200, 200),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "creative_yellow": {
        "name": "创意黄",
        "primary_color": RGBColor(241, 196, 15),
        "secondary_color": RGBColor(255, 255, 240),
        "accent_color": RGBColor(255, 210, 50),
        "light_color": RGBColor(255, 240, 180),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "creative_pink": {
        "name": "创意粉",
        "primary_color": RGBColor(219, 68, 119),
        "secondary_color": RGBColor(255, 245, 250),
        "accent_color": RGBColor(240, 120, 160),
        "light_color": RGBColor(255, 200, 220),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "creative_cyan": {
        "name": "创意青",
        "primary_color": RGBColor(0, 172, 172),
        "secondary_color": RGBColor(235, 255, 255),
        "accent_color": RGBColor(50, 200, 200),
        "light_color": RGBColor(180, 240, 240),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "creative_green": {
        "name": "创意绿",
        "primary_color": RGBColor(39, 174, 96),
        "secondary_color": RGBColor(235, 255, 245),
        "accent_color": RGBColor(80, 200, 130),
        "light_color": RGBColor(180, 240, 200),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "creative_orange": {
        "name": "创意橙",
        "primary_color": RGBColor(230, 126, 34),
        "secondary_color": RGBColor(255, 250, 245),
        "accent_color": RGBColor(255, 160, 80),
        "light_color": RGBColor(255, 220, 180),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    # 简约风格
    "minimal_white": {
        "name": "简约白",
        "primary_color": RGBColor(30, 30, 30),
        "secondary_color": RGBColor(250, 250, 250),
        "accent_color": RGBColor(80, 80, 80),
        "light_color": RGBColor(200, 200, 200),
        "font_title": "Helvetica",
        "font_body": "Helvetica",
    },
    "minimal_gray": {
        "name": "简约灰",
        "primary_color": RGBColor(50, 50, 50),
        "secondary_color": RGBColor(248, 248, 248),
        "accent_color": RGBColor(100, 100, 100),
        "light_color": RGBColor(180, 180, 180),
        "font_title": "Helvetica",
        "font_body": "Helvetica",
    },
    # 渐变/多彩风格
    "gradient_blue": {
        "name": "渐变蓝",
        "primary_color": RGBColor(52, 152, 219),
        "secondary_color": RGBColor(240, 248, 255),
        "accent_color": RGBColor(100, 180, 240),
        "light_color": RGBColor(200, 220, 250),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "gradient_purple": {
        "name": "渐变紫",
        "primary_color": RGBColor(155, 89, 182),
        "secondary_color": RGBColor(250, 245, 255),
        "accent_color": RGBColor(180, 130, 210),
        "light_color": RGBColor(220, 200, 240),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "gradient_green": {
        "name": "渐变绿",
        "primary_color": RGBColor(46, 204, 113),
        "secondary_color": RGBColor(235, 255, 245),
        "accent_color": RGBColor(100, 220, 150),
        "light_color": RGBColor(180, 240, 200),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    # 特殊风格
    "elegant_gold": {
        "name": "优雅金",
        "primary_color": RGBColor(160, 120, 60),
        "secondary_color": RGBColor(255, 250, 240),
        "accent_color": RGBColor(190, 150, 90),
        "light_color": RGBColor(230, 210, 170),
        "font_title": "Georgia",
        "font_body": "Georgia",
    },
    "elegant_navy": {
        "name": "优雅藏蓝",
        "primary_color": RGBColor(0, 51, 102),
        "secondary_color": RGBColor(240, 245, 255),
        "accent_color": RGBColor(50, 100, 150),
        "light_color": RGBColor(180, 200, 230),
        "font_title": "Georgia",
        "font_body": "Georgia",
    },
    "warm_brown": {
        "name": "暖棕",
        "primary_color": RGBColor(121, 85, 72),
        "secondary_color": RGBColor(255, 250, 245),
        "accent_color": RGBColor(160, 120, 100),
        "light_color": RGBColor(220, 200, 180),
        "font_title": "Georgia",
        "font_body": "Arial",
    },
}

# 兼容旧风格名称
STYLE_ALIASES = {
    "business": "business_blue",
    "academic": "academic_blue",
    "training": "training_green",
    "product": "product_dark",
}

class PPTGenerator:
    def __init__(self, template_dir: str = "templates"):
        self.template_dir = template_dir
        self.default_style = STYLES["business_blue"]
        self.slide_number = 0

    def _get_style(self, style_name: str) -> Dict:
        """根据风格名称获取完整风格配置"""
        if style_name in STYLE_ALIASES:
            style_name = STYLE_ALIASES[style_name]
        style = STYLES.get(style_name, STYLES["business_blue"])
        # 确保有 light_color
        if "light_color" not in style:
            style["light_color"] = style["secondary_color"]
        return style

    def _hex_to_rgb(self, hex_color: str) -> RGBColor:
        """HEX转RGB"""
        hex_color = hex_color.lstrip('#')
        return RGBColor(int(hex_color[0:2], 16), int(hex_color[2:4], 16), int(hex_color[4:6], 16))

    def generate(self, content: Dict[str, Any], output_path: str, style_name: str = None):
        """根据结构化内容生成 PPT"""
        if style_name is None:
            content_type = content.get("type", "business")
            style_name = content_type

        style = self._get_style(style_name)
        self.slide_number = 0

        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)

        sections = content.get("sections", [])

        # 1. 封面页
        self._add_cover_slide(prs, content["title"], style)

        # 2. 目录页
        if len(sections) > 1:
            self._add_toc_slide(prs, sections, style)

        # 3. 章节内容页
        for i, section in enumerate(sections):
            # 章节分隔页
            self._add_section_divider(prs, section["heading"], i + 1, len(sections), style)

            # 章节内容页（支持多页）
            points = section.get("points", [])
            if len(points) <= 4:
                self._add_content_slide(prs, section["heading"], points, style)
            else:
                # 分成多页，每页最多 4 个点
                for j in range(0, len(points), 4):
                    page_points = points[j:j+4]
                    subtitle = f"{section['heading']} ({j//4 + 1}/{ (len(points)-1)//4 + 1 })"
                    self._add_content_slide(prs, subtitle if j > 0 else section["heading"], page_points, style)

        # 4. 总结页
        if content.get("conclusion"):
            self._add_conclusion_slide(prs, content["conclusion"], style)

        # 5. 感谢页
        self._add_thank_you_slide(prs, style)

        prs.save(output_path)

    def get_available_styles(self) -> Dict[str, str]:
        """返回所有可用风格及其中文名称"""
        return {key: style["name"] for key, style in STYLES.items()}

    def _add_cover_slide(self, prs, title: str, style: Dict):
        """封面页 - 优雅设计"""
        self.slide_number += 1
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        # 底部装饰带
        bottom_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(6.5), Inches(13.333), Inches(1))
        bottom_bar.fill.solid()
        bottom_bar.fill.fore_color.rgb = style["primary_color"]
        bottom_bar.line.fill.background()

        # 左侧装饰方块
        for i in range(5):
            square = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.4), Inches(1.5 + i * 0.9), Inches(0.12), Inches(0.6))
            square.fill.solid()
            square.fill.fore_color.rgb = style["primary_color"]
            square.line.fill.background()

        # 装饰圆环
        circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(10.5), Inches(1), Inches(2.5), Inches(2.5))
        circle.fill.solid()
        circle.fill.fore_color.rgb = style["light_color"]
        circle.line.fill.background()

        # 主标题
        title_box = slide.shapes.add_textbox(Inches(1.2), Inches(2), Inches(10), Inches(2))
        tf = title_box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(48)
        p.font.bold = True
        p.font.color.rgb = style["primary_color"]
        p.font.name = style["font_title"]

        # 副标题装饰线
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.2), Inches(4.2), Inches(3), Inches(0.06))
        line.fill.solid()
        line.fill.fore_color.rgb = style["accent_color"]
        line.line.fill.background()

        # 底部装饰文字
        bottom_text = slide.shapes.add_textbox(Inches(0.5), Inches(6.7), Inches(12), Inches(0.6))
        tf = bottom_text.text_frame
        p = tf.paragraphs[0]
        p.text = "PPT AUTO GENERATOR"
        p.font.size = Pt(14)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.font.name = style["font_body"]
        p.alignment = PP_ALIGN.LEFT

        # 页码
        self._add_page_number(slide, style)

    def _add_toc_slide(self, prs, sections: List, style: Dict):
        """目录页 - 现代设计"""
        self.slide_number += 1
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        # 左侧装饰条
        left_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.4), Inches(7.5))
        left_bar.fill.solid()
        left_bar.fill.fore_color.rgb = style["primary_color"]
        left_bar.line.fill.background()

        # 顶部装饰块
        top_square = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(0.4), Inches(0.3), Inches(0.3))
        top_square.fill.solid()
        top_square.fill.fore_color.rgb = style["accent_color"]
        top_square.line.fill.background()

        # 标题
        title_box = slide.shapes.add_textbox(Inches(1.3), Inches(0.35), Inches(6), Inches(0.6))
        tf = title_box.text_frame
        p = tf.paragraphs[0]
        p.text = "CONTENTS"
        p.font.size = Pt(14)
        p.font.bold = True
        p.font.color.rgb = style["accent_color"]
        p.font.name = style["font_body"]

        # 大标题
        main_title = slide.shapes.add_textbox(Inches(0.8), Inches(0.8), Inches(10), Inches(1))
        tf = main_title.text_frame
        p = tf.paragraphs[0]
        p.text = "目 录"
        p.font.size = Pt(36)
        p.font.bold = True
        p.font.color.rgb = style["primary_color"]
        p.font.name = style["font_title"]

        # 标题下划线
        underline = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.6), Inches(1.5), Inches(0.05))
        underline.fill.solid()
        underline.fill.fore_color.rgb = style["accent_color"]
        underline.line.fill.background()

        # 章节列表
        y_start = 2.2
        for i, section in enumerate(sections):
            y_pos = y_start + i * 1.0

            # 序号背景圆
            circle_bg = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.8), Inches(y_pos), Inches(0.6), Inches(0.6))
            circle_bg.fill.solid()
            circle_bg.fill.fore_color.rgb = style["primary_color"]
            circle_bg.line.fill.background()

            # 序号
            num_box = slide.shapes.add_textbox(Inches(0.8), Inches(y_pos), Inches(0.6), Inches(0.6))
            tf = num_box.text_frame
            tf.paragraphs[0].text = str(i + 1)
            tf.paragraphs[0].font.size = Pt(18)
            tf.paragraphs[0].font.bold = True
            tf.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
            tf.paragraphs[0].alignment = PP_ALIGN.CENTER
            tf.paragraphs[0].font.name = style["font_body"]

            # 连接线
            line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.5), Inches(y_pos + 0.27), Inches(0.5), Inches(0.02))
            line.fill.solid()
            line.fill.fore_color.rgb = style["light_color"]
            line.line.fill.background()

            # 章节标题
            sec_box = slide.shapes.add_textbox(Inches(2.1), Inches(y_pos + 0.08), Inches(10), Inches(0.5))
            tf = sec_box.text_frame
            p = tf.paragraphs[0]
            p.text = section["heading"]
            p.font.size = Pt(20)
            p.font.color.rgb = style["primary_color"]
            p.font.name = style["font_body"]

        # 右下角装饰
        decor = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(11), Inches(6.5), Inches(2), Inches(0.08))
        decor.fill.solid()
        decor.fill.fore_color.rgb = style["accent_color"]
        decor.line.fill.background()

        self._add_page_number(slide, style)

    def _add_section_divider(self, prs, heading: str, current: int, total: int, style: Dict):
        """章节分隔页 - 大气设计"""
        self.slide_number += 1
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        # 左侧大面积装饰
        left_bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(5), Inches(7.5))
        left_bg.fill.solid()
        left_bg.fill.fore_color.rgb = style["primary_color"]
        left_bg.line.fill.background()

        # 大号章节序号（白色）
        num_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(4), Inches(3))
        tf = num_box.text_frame
        p = tf.paragraphs[0]
        p.text = f"{current:02d}"
        p.font.size = Pt(150)
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.font.name = style["font_title"]
        p.alignment = PP_ALIGN.CENTER

        # 右侧装饰线
        right_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(5.5), Inches(2), Inches(0.08), Inches(3.5))
        right_line.fill.solid()
        right_line.fill.fore_color.rgb = style["accent_color"]
        right_line.line.fill.background()

        # 章节标题
        title_box = slide.shapes.add_textbox(Inches(6), Inches(2), Inches(6.5), Inches(1.5))
        tf = title_box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = heading
        p.font.size = Pt(42)
        p.font.bold = True
        p.font.color.rgb = style["primary_color"]
        p.font.name = style["font_title"]

        # 进度指示
        progress_box = slide.shapes.add_textbox(Inches(6), Inches(3.8), Inches(3), Inches(0.5))
        tf = progress_box.text_frame
        p = tf.paragraphs[0]
        p.text = f"Part {current} of {total}"
        p.font.size = Pt(16)
        p.font.color.rgb = style["accent_color"]
        p.font.name = style["font_body"]

        # 底部装饰点
        for i in range(total):
            dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(6 + i * 0.4), Inches(4.5), Inches(0.15), Inches(0.15))
            dot.fill.solid()
            dot.fill.fore_color.rgb = style["primary_color"] if i < current else style["light_color"]
            dot.line.fill.background()

        self._add_page_number(slide, style)

    def _add_content_slide(self, prs, heading: str, points: List[str], style: Dict):
        """内容页 - 卡片式设计"""
        self.slide_number += 1
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        # 顶部装饰条
        top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(0.12))
        top_bar.fill.solid()
        top_bar.fill.fore_color.rgb = style["primary_color"]
        top_bar.line.fill.background()

        # 左侧装饰
        left_decor = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.15), Inches(7.5))
        left_decor.fill.solid()
        left_decor.fill.fore_color.rgb = style["primary_color"]
        left_decor.line.fill.background()

        # 顶部小装饰方块
        for i in range(3):
            sq = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.4 + i * 0.35), Inches(0.25), Inches(0.2), Inches(0.2))
            sq.fill.solid()
            sq.fill.fore_color.rgb = style["accent_color"] if i == 0 else style["light_color"]
            sq.line.fill.background()

        # 章节标题
        title_box = slide.shapes.add_textbox(Inches(0.4), Inches(0.6), Inches(12.5), Inches(0.8))
        tf = title_box.text_frame
        p = tf.paragraphs[0]
        p.text = heading
        p.font.size = Pt(32)
        p.font.bold = True
        p.font.color.rgb = style["primary_color"]
        p.font.name = style["font_title"]

        # 标题下装饰线
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.4), Inches(1.35), Inches(2.5), Inches(0.05))
        line.fill.solid()
        line.fill.fore_color.rgb = style["accent_color"]
        line.line.fill.background()

        # 内容区域 - 卡片式布局
        if len(points) <= 2:
            # 单列居中
            content_top = Inches(1.8)
            for i, point in enumerate(points):
                y_offset = content_top + Inches(i * 1.8)

                # 卡片背景
                card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), y_offset, Inches(11.3), Inches(1.4))
                card.fill.solid()
                card.fill.fore_color.rgb = style["secondary_color"]
                card.line.fill.background()

                # 左侧装饰条
                card_left = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), y_offset, Inches(0.1), Inches(1.4))
                card_left.fill.solid()
                card_left.fill.fore_color.rgb = style["accent_color"]
                card_left.line.fill.background()

                # 内容
                content_box = slide.shapes.add_textbox(Inches(1.4), y_offset + Inches(0.4), Inches(10.5), Inches(0.8))
                tf = content_box.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.text = f"  {point}"
                p.font.size = Pt(22)
                p.font.color.rgb = RGBColor(51, 51, 51)
                p.font.name = style["font_body"]
        else:
            # 多列卡片布局
            cols = 2 if len(points) <= 4 else 2
            card_width = 5.5
            card_height = 1.3
            gap = 0.3

            for i, point in enumerate(points):
                row = i // cols
                col = i % cols

                x = Inches(0.7 + col * (card_width + gap))
                y = Inches(1.7 + row * (card_height + 0.2))

                # 卡片背景
                card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(card_width), Inches(card_height))
                card.fill.solid()
                card.fill.fore_color.rgb = style["secondary_color"]
                card.line.fill.background()

                # 序号圆
                circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, x + Inches(0.15), y + Inches(0.15), Inches(0.4), Inches(0.4))
                circle.fill.solid()
                circle.fill.fore_color.rgb = style["primary_color"]
                circle.line.fill.background()

                # 序号
                num_box = slide.shapes.add_textbox(x + Inches(0.15), y + Inches(0.15), Inches(0.4), Inches(0.4))
                tf = num_box.text_frame
                tf.paragraphs[0].text = str(i + 1)
                tf.paragraphs[0].font.size = Pt(14)
                tf.paragraphs[0].font.bold = True
                tf.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
                tf.paragraphs[0].alignment = PP_ALIGN.CENTER
                tf.paragraphs[0].font.name = style["font_body"]

                # 内容文字
                text_box = slide.shapes.add_textbox(x + Inches(0.65), y + Inches(0.35), Inches(card_width - 0.85), Inches(card_height - 0.5))
                tf = text_box.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.text = point
                p.font.size = Pt(18)
                p.font.color.rgb = RGBColor(51, 51, 51)
                p.font.name = style["font_body"]

        self._add_page_number(slide, style)

    def _add_conclusion_slide(self, prs, conclusion: str, style: Dict):
        """总结页 - 重点突出"""
        self.slide_number += 1
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        # 左侧装饰
        left_bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(4), Inches(7.5))
        left_bg.fill.solid()
        left_bg.fill.fore_color.rgb = style["primary_color"]
        left_bg.line.fill.background()

        # 左侧大字
        left_text = slide.shapes.add_textbox(Inches(0.3), Inches(2.5), Inches(3.5), Inches(2))
        tf = left_text.text_frame
        p = tf.paragraphs[0]
        p.text = "总结"
        p.font.size = Pt(72)
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.font.name = style["font_title"]
        p.alignment = PP_ALIGN.CENTER

        # 装饰线
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(4.5), Inches(2), Inches(0.06), Inches(3.5))
        line.fill.solid()
        line.fill.fore_color.rgb = style["accent_color"]
        line.line.fill.background()

        # 总结内容背景
        content_bg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(5), Inches(2), Inches(7.8), Inches(3.5))
        content_bg.fill.solid()
        content_bg.fill.fore_color.rgb = style["secondary_color"]
        content_bg.line.fill.background()

        # 总结内容
        content_box = slide.shapes.add_textbox(Inches(5.3), Inches(2.8), Inches(7.2), Inches(2.5))
        tf = content_box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = conclusion
        p.font.size = Pt(28)
        p.font.color.rgb = style["primary_color"]
        p.font.name = style["font_body"]
        p.alignment = PP_ALIGN.CENTER

        # 底部装饰
        bottom_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(4.5), Inches(5.8), Inches(8), Inches(0.06))
        bottom_line.fill.solid()
        bottom_line.fill.fore_color.rgb = style["accent_color"]
        bottom_line.line.fill.background()

        self._add_page_number(slide, style)

    def _add_thank_you_slide(self, prs, style: Dict):
        """感谢页 - 优雅收尾"""
        self.slide_number += 1
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        # 中央大圆装饰
        center_circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(4.5), Inches(1.5), Inches(4.5), Inches(4.5))
        center_circle.fill.solid()
        center_circle.fill.fore_color.rgb = style["light_color"]
        center_circle.line.fill.background()

        # 内圆
        inner_circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(5), Inches(2), Inches(3.5), Inches(3.5))
        inner_circle.fill.solid()
        inner_circle.fill.fore_color.rgb = style["secondary_color"]
        inner_circle.line.fill.background()

        # 感谢文字
        thank_box = slide.shapes.add_textbox(Inches(5), Inches(3), Inches(3.5), Inches(1.5))
        tf = thank_box.text_frame
        p = tf.paragraphs[0]
        p.text = "感谢"
        p.font.size = Pt(48)
        p.font.bold = True
        p.font.color.rgb = style["primary_color"]
        p.font.name = style["font_title"]
        p.alignment = PP_ALIGN.CENTER

        # 英文
        sub_box = slide.shapes.add_textbox(Inches(4), Inches(5.2), Inches(5.5), Inches(0.8))
        tf = sub_box.text_frame
        p = tf.paragraphs[0]
        p.text = "THANK YOU FOR YOUR ATTENTION"
        p.font.size = Pt(14)
        p.font.color.rgb = style["accent_color"]
        p.font.name = style["font_body"]
        p.alignment = PP_ALIGN.CENTER

        # 四角装饰
        corners = [(0, 0), (Inches(12.8), 0), (0, Inches(7)), (Inches(12.8), Inches(7))]
        for x, y in corners:
            sq = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, Inches(0.5), Inches(0.5))
            sq.fill.solid()
            sq.fill.fore_color.rgb = style["primary_color"]
            sq.line.fill.background()

        self._add_page_number(slide, style)

    def _add_page_number(self, slide, style: Dict):
        """添加页码 - 右下角"""
        page_box = slide.shapes.add_textbox(Inches(12.3), Inches(7.1), Inches(0.8), Inches(0.3))
        tf = page_box.text_frame
        p = tf.paragraphs[0]
        p.text = f"{self.slide_number}"
        p.font.size = Pt(11)
        p.font.color.rgb = style["accent_color"]
        p.font.name = style["font_body"]
        p.alignment = PP_ALIGN.RIGHT