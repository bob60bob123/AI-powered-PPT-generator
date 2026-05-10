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
        "secondary_color": RGBColor(240, 240, 240),
        "accent_color": RGBColor(0, 120, 200),
        "font_title": "Arial",
        "font_body": "Calibri",
    },
    "business_dark": {
        "name": "商务深蓝",
        "primary_color": RGBColor(0, 32, 96),
        "secondary_color": RGBColor(220, 220, 220),
        "accent_color": RGBColor(0, 80, 160),
        "font_title": "Arial",
        "font_body": "Calibri",
    },
    "business_gray": {
        "name": "商务灰",
        "primary_color": RGBColor(64, 64, 64),
        "secondary_color": RGBColor(245, 245, 245),
        "accent_color": RGBColor(100, 100, 100),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    # 学术风格
    "academic_blue": {
        "name": "学术蓝",
        "primary_color": RGBColor(31, 73, 125),
        "secondary_color": RGBColor(255, 255, 255),
        "accent_color": RGBColor(31, 100, 160),
        "font_title": "Times New Roman",
        "font_body": "Arial",
    },
    "academic_green": {
        "name": "学术绿",
        "primary_color": RGBColor(55, 96, 72),
        "secondary_color": RGBColor(240, 248, 240),
        "accent_color": RGBColor(70, 130, 90),
        "font_title": "Times New Roman",
        "font_body": "Arial",
    },
    "academic_purple": {
        "name": "学术紫",
        "primary_color": RGBColor(75, 0, 130),
        "secondary_color": RGBColor(248, 240, 255),
        "accent_color": RGBColor(100, 50, 160),
        "font_title": "Times New Roman",
        "font_body": "Arial",
    },
    # 培训/教育风格
    "training_green": {
        "name": "培训绿",
        "primary_color": RGBColor(0, 128, 128),
        "secondary_color": RGBColor(245, 255, 250),
        "accent_color": RGBColor(0, 160, 160),
        "font_title": "Verdana",
        "font_body": "Arial",
    },
    "training_orange": {
        "name": "培训橙",
        "primary_color": RGBColor(230, 126, 34),
        "secondary_color": RGBColor(255, 250, 240),
        "accent_color": RGBColor(240, 140, 50),
        "font_title": "Verdana",
        "font_body": "Arial",
    },
    "training_red": {
        "name": "培训红",
        "primary_color": RGBColor(192, 57, 43),
        "secondary_color": RGBColor(255, 245, 245),
        "accent_color": RGBColor(200, 70, 60),
        "font_title": "Verdana",
        "font_body": "Arial",
    },
    # 产品/科技风格
    "product_dark": {
        "name": "科技深灰",
        "primary_color": RGBColor(64, 64, 64),
        "secondary_color": RGBColor(250, 250, 250),
        "accent_color": RGBColor(100, 100, 100),
        "font_title": "Arial",
        "font_body": "Helvetica",
    },
    "product_blue": {
        "name": "科技蓝",
        "primary_color": RGBColor(41, 128, 185),
        "secondary_color": RGBColor(240, 248, 255),
        "accent_color": RGBColor(60, 150, 200),
        "font_title": "Arial",
        "font_body": "Helvetica",
    },
    "product_purple": {
        "name": "科技紫",
        "primary_color": RGBColor(142, 68, 173),
        "secondary_color": RGBColor(250, 240, 255),
        "accent_color": RGBColor(160, 90, 190),
        "font_title": "Arial",
        "font_body": "Helvetica",
    },
    # 创意风格
    "creative_red": {
        "name": "创意红",
        "primary_color": RGBColor(231, 76, 60),
        "secondary_color": RGBColor(255, 240, 240),
        "accent_color": RGBColor(240, 100, 80),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "creative_yellow": {
        "name": "创意黄",
        "primary_color": RGBColor(241, 196, 15),
        "secondary_color": RGBColor(255, 255, 230),
        "accent_color": RGBColor(250, 200, 30),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "creative_pink": {
        "name": "创意粉",
        "primary_color": RGBColor(219, 68, 119),
        "secondary_color": RGBColor(255, 240, 245),
        "accent_color": RGBColor(230, 100, 140),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "creative_cyan": {
        "name": "创意青",
        "primary_color": RGBColor(0, 172, 172),
        "secondary_color": RGBColor(230, 255, 255),
        "accent_color": RGBColor(30, 190, 190),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "creative_green": {
        "name": "创意绿",
        "primary_color": RGBColor(39, 174, 96),
        "secondary_color": RGBColor(230, 255, 235),
        "accent_color": RGBColor(60, 190, 120),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "creative_orange": {
        "name": "创意橙",
        "primary_color": RGBColor(230, 126, 34),
        "secondary_color": RGBColor(255, 250, 235),
        "accent_color": RGBColor(240, 150, 60),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    # 简约风格
    "minimal_white": {
        "name": "简约白",
        "primary_color": RGBColor(0, 0, 0),
        "secondary_color": RGBColor(255, 255, 255),
        "accent_color": RGBColor(100, 100, 100),
        "font_title": "Helvetica",
        "font_body": "Helvetica",
    },
    "minimal_gray": {
        "name": "简约灰",
        "primary_color": RGBColor(50, 50, 50),
        "secondary_color": RGBColor(245, 245, 245),
        "accent_color": RGBColor(80, 80, 80),
        "font_title": "Helvetica",
        "font_body": "Helvetica",
    },
    # 渐变/多彩风格
    "gradient_blue": {
        "name": "渐变蓝",
        "primary_color": RGBColor(52, 152, 219),
        "secondary_color": RGBColor(255, 255, 255),
        "accent_color": RGBColor(90, 170, 230),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "gradient_purple": {
        "name": "渐变紫",
        "primary_color": RGBColor(155, 89, 182),
        "secondary_color": RGBColor(255, 255, 255),
        "accent_color": RGBColor(170, 120, 200),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "gradient_green": {
        "name": "渐变绿",
        "primary_color": RGBColor(46, 204, 113),
        "secondary_color": RGBColor(255, 255, 255),
        "accent_color": RGBColor(80, 210, 140),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    # 特殊风格
    "elegant_gold": {
        "name": "优雅金",
        "primary_color": RGBColor(160, 120, 60),
        "secondary_color": RGBColor(255, 250, 240),
        "accent_color": RGBColor(180, 140, 80),
        "font_title": "Georgia",
        "font_body": "Georgia",
    },
    "elegant_navy": {
        "name": "优雅藏蓝",
        "primary_color": RGBColor(0, 51, 102),
        "secondary_color": RGBColor(240, 248, 255),
        "accent_color": RGBColor(30, 80, 130),
        "font_title": "Georgia",
        "font_body": "Georgia",
    },
    "warm_brown": {
        "name": "暖棕",
        "primary_color": RGBColor(121, 85, 72),
        "secondary_color": RGBColor(255, 248, 240),
        "accent_color": RGBColor(150, 110, 90),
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
        return STYLES.get(style_name, STYLES["business_blue"])

    def _ensure_accent_color(self, style: Dict) -> RGBColor:
        """确保有 accent_color"""
        if "accent_color" not in style:
            style["accent_color"] = style["primary_color"]
        return style["accent_color"]

    def generate(self, content: Dict[str, Any], output_path: str, style_name: str = None):
        """根据结构化内容生成 PPT"""
        if style_name is None:
            content_type = content.get("type", "business")
            style_name = content_type

        style = self._get_style(style_name)
        self._ensure_accent_color(style)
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
            if len(points) <= 5:
                self._add_content_slide(prs, section["heading"], points, style)
            else:
                # 分成多页，每页最多 5 个点
                for j in range(0, len(points), 5):
                    page_points = points[j:j+5]
                    subtitle = f"{section['heading']} ({j//5 + 1}/{ (len(points)-1)//5 + 1 })"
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
        """封面页 - 带装饰元素"""
        self.slide_number += 1
        slide = prs.slides.add_slide(prs.slide_layouts[6])  # 空白布局

        # 背景装饰条
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.15), Inches(7.5))
        shape.fill.solid()
        shape.fill.fore_color.rgb = style["primary_color"]
        shape.line.fill.background()

        # 顶部装饰线
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(2.2), Inches(4), Inches(0.03))
        line.fill.solid()
        line.fill.fore_color.rgb = style["primary_color"]
        line.line.fill.background()

        # 主标题
        title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.4), Inches(12), Inches(1.5))
        tf = title_box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(54)
        p.font.bold = True
        p.font.color.rgb = style["primary_color"]
        p.font.name = style["font_title"]

        # 底部装饰线
        line2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(4.2), Inches(8), Inches(0.03))
        line2.fill.solid()
        line2.fill.fore_color.rgb = style["primary_color"]
        line2.line.fill.background()

        # 页码
        self._add_page_number(slide, style)

    def _add_toc_slide(self, prs, sections: List, style: Dict):
        """目录页"""
        self.slide_number += 1
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        # 标题
        title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(12), Inches(0.8))
        tf = title_box.text_frame
        p = tf.paragraphs[0]
        p.text = "目 录"
        p.font.size = Pt(36)
        p.font.bold = True
        p.font.color.rgb = style["primary_color"]
        p.font.name = style["font_title"]

        # 装饰线
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(1.1), Inches(2), Inches(0.04))
        line.fill.solid()
        line.fill.fore_color.rgb = style["primary_color"]
        line.line.fill.background()

        # 章节列表
        y_start = 1.5
        for i, section in enumerate(sections):
            # 序号圆点
            circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.6), Inches(y_start + i * 0.8), Inches(0.35), Inches(0.35))
            circle.fill.solid()
            circle.fill.fore_color.rgb = style["primary_color"]
            circle.line.fill.background()

            # 序号文字
            num_box = slide.shapes.add_textbox(Inches(0.6), Inches(y_start + i * 0.8), Inches(0.35), Inches(0.35))
            tf = num_box.text_frame
            tf.paragraphs[0].text = str(i + 1)
            tf.paragraphs[0].font.size = Pt(14)
            tf.paragraphs[0].font.bold = True
            tf.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
            tf.paragraphs[0].alignment = PP_ALIGN.CENTER

            # 章节标题
            sec_box = slide.shapes.add_textbox(Inches(1.1), Inches(y_start + i * 0.8), Inches(10), Inches(0.4))
            tf = sec_box.text_frame
            p = tf.paragraphs[0]
            p.text = section["heading"]
            p.font.size = Pt(22)
            p.font.color.rgb = style["primary_color"]
            p.font.name = style["font_body"]

        self._add_page_number(slide, style)

    def _add_section_divider(self, prs, heading: str, current: int, total: int, style: Dict):
        """章节分隔页"""
        self.slide_number += 1
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        # 大号章节序号
        num_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.5), Inches(3), Inches(2))
        tf = num_box.text_frame
        p = tf.paragraphs[0]
        p.text = f"{current:02d}"
        p.font.size = Pt(120)
        p.font.bold = True
        p.font.color.rgb = style["secondary_color"]
        p.font.name = style["font_title"]

        # 章节标题
        title_box = slide.shapes.add_textbox(Inches(0.8), Inches(3.5), Inches(11), Inches(1.2))
        tf = title_box.text_frame
        p = tf.paragraphs[0]
        p.text = heading
        p.font.size = Pt(44)
        p.font.bold = True
        p.font.color.rgb = style["primary_color"]
        p.font.name = style["font_title"]

        # 装饰线
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(4.7), Inches(3), Inches(0.06))
        line.fill.solid()
        line.fill.fore_color.rgb = style["accent_color"]
        line.line.fill.background()

        # 进度指示
        progress_box = slide.shapes.add_textbox(Inches(0.8), Inches(5.0), Inches(5), Inches(0.5))
        tf = progress_box.text_frame
        p = tf.paragraphs[0]
        p.text = f"{current} / {total}"
        p.font.size = Pt(18)
        p.font.color.rgb = style["primary_color"]
        p.font.name = style["font_body"]

        self._add_page_number(slide, style)

    def _add_content_slide(self, prs, heading: str, points: List[str], style: Dict):
        """内容页 - 优化布局"""
        self.slide_number += 1
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        # 顶部装饰条
        top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(0.08))
        top_bar.fill.solid()
        top_bar.fill.fore_color.rgb = style["primary_color"]
        top_bar.line.fill.background()

        # 左侧装饰条
        left_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.08), Inches(7.5))
        left_bar.fill.solid()
        left_bar.fill.fore_color.rgb = style["primary_color"]
        left_bar.line.fill.background()

        # 章节标题
        title_box = slide.shapes.add_textbox(Inches(0.4), Inches(0.25), Inches(12.5), Inches(0.7))
        tf = title_box.text_frame
        p = tf.paragraphs[0]
        p.text = heading
        p.font.size = Pt(28)
        p.font.bold = True
        p.font.color.rgb = style["primary_color"]
        p.font.name = style["font_title"]

        # 标题下划线
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.4), Inches(0.95), Inches(2), Inches(0.04))
        line.fill.solid()
        line.fill.fore_color.rgb = style["accent_color"]
        line.line.fill.background()

        # 内容区域 - 两列布局
        if len(points) <= 4:
            # 单列居中
            content_top = Inches(1.3)
            content_box = slide.shapes.add_textbox(Inches(0.5), content_top, Inches(12.3), Inches(5.5))
            tf = content_box.text_frame
            tf.word_wrap = True

            for i, point in enumerate(points):
                if i > 0:
                    p = tf.add_paragraph()
                else:
                    p = tf.paragraphs[0]
                p.text = f"▶ {point}"
                p.font.size = Pt(22)
                p.font.color.rgb = RGBColor(51, 51, 51)
                p.font.name = style["font_body"]
                p.space_after = Pt(16)
        else:
            # 两列布局
            col1_points = points[:len(points)//2 + len(points)%2]
            col2_points = points[len(points)//2 + len(points)%2:]

            # 左列
            left_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.3), Inches(5.8), Inches(5.5))
            tf = left_box.text_frame
            tf.word_wrap = True
            for i, point in enumerate(col1_points):
                if i > 0:
                    p = tf.add_paragraph()
                else:
                    p = tf.paragraphs[0]
                p.text = f"▶ {point}"
                p.font.size = Pt(20)
                p.font.color.rgb = RGBColor(51, 51, 51)
                p.font.name = style["font_body"]
                p.space_after = Pt(14)

            # 右列
            right_box = slide.shapes.add_textbox(Inches(6.8), Inches(1.3), Inches(5.8), Inches(5.5))
            tf = right_box.text_frame
            tf.word_wrap = True
            for i, point in enumerate(col2_points):
                if i > 0:
                    p = tf.add_paragraph()
                else:
                    p = tf.paragraphs[0]
                p.text = f"▶ {point}"
                p.font.size = Pt(20)
                p.font.color.rgb = RGBColor(51, 51, 51)
                p.font.name = style["font_body"]
                p.space_after = Pt(14)

        self._add_page_number(slide, style)

    def _add_conclusion_slide(self, prs, conclusion: str, style: Dict):
        """总结页"""
        self.slide_number += 1
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        # 背景装饰
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(2.8), Inches(13.333), Inches(2))
        shape.fill.solid()
        shape.fill.fore_color.rgb = style["secondary_color"]
        shape.line.fill.background()

        # 标题
        title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(12), Inches(0.8))
        tf = title_box.text_frame
        p = tf.paragraphs[0]
        p.text = "总 结"
        p.font.size = Pt(36)
        p.font.bold = True
        p.font.color.rgb = style["primary_color"]
        p.font.name = style["font_title"]

        # 装饰线
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(1.1), Inches(2), Inches(0.04))
        line.fill.solid()
        line.fill.fore_color.rgb = style["primary_color"]
        line.line.fill.background()

        # 总结内容
        content_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.9), Inches(12.3), Inches(1.8))
        tf = content_box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = conclusion
        p.font.size = Pt(26)
        p.font.color.rgb = style["primary_color"]
        p.font.name = style["font_body"]
        p.alignment = PP_ALIGN.CENTER

        self._add_page_number(slide, style)

    def _add_thank_you_slide(self, prs, style: Dict):
        """感谢页"""
        self.slide_number += 1
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        # 中央装饰框
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(3), Inches(2), Inches(7.333), Inches(3.5))
        shape.fill.solid()
        shape.fill.fore_color.rgb = style["secondary_color"]
        shape.line.color.rgb = style["primary_color"]
        shape.line.width = Pt(2)

        # 感谢文字
        thank_box = slide.shapes.add_textbox(Inches(3), Inches(2.8), Inches(7.333), Inches(1.2))
        tf = thank_box.text_frame
        p = tf.paragraphs[0]
        p.text = "感谢聆听"
        p.font.size = Pt(48)
        p.font.bold = True
        p.font.color.rgb = style["primary_color"]
        p.font.name = style["font_title"]
        p.alignment = PP_ALIGN.CENTER

        # 副标题
        sub_box = slide.shapes.add_textbox(Inches(3), Inches(4.2), Inches(7.333), Inches(0.8))
        tf = sub_box.text_frame
        p = tf.paragraphs[0]
        p.text = "THANK YOU"
        p.font.size = Pt(20)
        p.font.color.rgb = style["accent_color"]
        p.font.name = style["font_body"]
        p.alignment = PP_ALIGN.CENTER

        self._add_page_number(slide, style)

    def _add_page_number(self, slide, style: Dict):
        """添加页码"""
        # 右下角页码
        page_box = slide.shapes.add_textbox(Inches(12), Inches(7), Inches(1), Inches(0.4))
        tf = page_box.text_frame
        p = tf.paragraphs[0]
        p.text = f"{self.slide_number}"
        p.font.size = Pt(12)
        p.font.color.rgb = style["primary_color"]
        p.font.name = style["font_body"]
        p.alignment = PP_ALIGN.RIGHT
