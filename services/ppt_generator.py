import os
from typing import Dict, Any, List
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# 预设风格配置 - 26 种风格
STYLES = {
    # 基础商务风格
    "business_blue": {
        "name": "商务蓝",
        "primary_color": RGBColor(0, 82, 147),
        "secondary_color": RGBColor(240, 240, 240),
        "font_title": "Arial",
        "font_body": "Calibri",
    },
    "business_dark": {
        "name": "商务深蓝",
        "primary_color": RGBColor(0, 32, 96),
        "secondary_color": RGBColor(220, 220, 220),
        "font_title": "Arial",
        "font_body": "Calibri",
    },
    "business_gray": {
        "name": "商务灰",
        "primary_color": RGBColor(64, 64, 64),
        "secondary_color": RGBColor(245, 245, 245),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    # 学术风格
    "academic_blue": {
        "name": "学术蓝",
        "primary_color": RGBColor(31, 73, 125),
        "secondary_color": RGBColor(255, 255, 255),
        "font_title": "Times New Roman",
        "font_body": "Arial",
    },
    "academic_green": {
        "name": "学术绿",
        "primary_color": RGBColor(55, 96, 72),
        "secondary_color": RGBColor(240, 248, 240),
        "font_title": "Times New Roman",
        "font_body": "Arial",
    },
    "academic_purple": {
        "name": "学术紫",
        "primary_color": RGBColor(75, 0, 130),
        "secondary_color": RGBColor(248, 240, 255),
        "font_title": "Times New Roman",
        "font_body": "Arial",
    },
    # 培训/教育风格
    "training_green": {
        "name": "培训绿",
        "primary_color": RGBColor(0, 128, 128),
        "secondary_color": RGBColor(245, 255, 250),
        "font_title": "Verdana",
        "font_body": "Arial",
    },
    "training_orange": {
        "name": "培训橙",
        "primary_color": RGBColor(230, 126, 34),
        "secondary_color": RGBColor(255, 250, 240),
        "font_title": "Verdana",
        "font_body": "Arial",
    },
    "training_red": {
        "name": "培训红",
        "primary_color": RGBColor(192, 57, 43),
        "secondary_color": RGBColor(255, 245, 245),
        "font_title": "Verdana",
        "font_body": "Arial",
    },
    # 产品/科技风格
    "product_dark": {
        "name": "科技深灰",
        "primary_color": RGBColor(64, 64, 64),
        "secondary_color": RGBColor(250, 250, 250),
        "font_title": "Arial",
        "font_body": "Helvetica",
    },
    "product_blue": {
        "name": "科技蓝",
        "primary_color": RGBColor(41, 128, 185),
        "secondary_color": RGBColor(240, 248, 255),
        "font_title": "Arial",
        "font_body": "Helvetica",
    },
    "product_purple": {
        "name": "科技紫",
        "primary_color": RGBColor(142, 68, 173),
        "secondary_color": RGBColor(250, 240, 255),
        "font_title": "Arial",
        "font_body": "Helvetica",
    },
    # 创意风格
    "creative_red": {
        "name": "创意红",
        "primary_color": RGBColor(231, 76, 60),
        "secondary_color": RGBColor(255, 240, 240),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "creative_yellow": {
        "name": "创意黄",
        "primary_color": RGBColor(241, 196, 15),
        "secondary_color": RGBColor(255, 255, 230),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "creative_pink": {
        "name": "创意粉",
        "primary_color": RGBColor(219, 68, 119),
        "secondary_color": RGBColor(255, 240, 245),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "creative_cyan": {
        "name": "创意青",
        "primary_color": RGBColor(0, 172, 172),
        "secondary_color": RGBColor(230, 255, 255),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "creative_green": {
        "name": "创意绿",
        "primary_color": RGBColor(39, 174, 96),
        "secondary_color": RGBColor(230, 255, 235),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "creative_orange": {
        "name": "创意橙",
        "primary_color": RGBColor(230, 126, 34),
        "secondary_color": RGBColor(255, 250, 235),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    # 简约风格
    "minimal_white": {
        "name": "简约白",
        "primary_color": RGBColor(0, 0, 0),
        "secondary_color": RGBColor(255, 255, 255),
        "font_title": "Helvetica",
        "font_body": "Helvetica",
    },
    "minimal_gray": {
        "name": "简约灰",
        "primary_color": RGBColor(50, 50, 50),
        "secondary_color": RGBColor(245, 245, 245),
        "font_title": "Helvetica",
        "font_body": "Helvetica",
    },
    # 渐变/多彩风格
    "gradient_blue": {
        "name": "渐变蓝",
        "primary_color": RGBColor(52, 152, 219),
        "secondary_color": RGBColor(255, 255, 255),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "gradient_purple": {
        "name": "渐变紫",
        "primary_color": RGBColor(155, 89, 182),
        "secondary_color": RGBColor(255, 255, 255),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    "gradient_green": {
        "name": "渐变绿",
        "primary_color": RGBColor(46, 204, 113),
        "secondary_color": RGBColor(255, 255, 255),
        "font_title": "Arial",
        "font_body": "Arial",
    },
    # 特殊风格
    "elegant_gold": {
        "name": "优雅金",
        "primary_color": RGBColor(160, 120, 60),
        "secondary_color": RGBColor(255, 250, 240),
        "font_title": "Georgia",
        "font_body": "Georgia",
    },
    "elegant_navy": {
        "name": "优雅藏蓝",
        "primary_color": RGBColor(0, 51, 102),
        "secondary_color": RGBColor(240, 248, 255),
        "font_title": "Georgia",
        "font_body": "Georgia",
    },
    "warm_brown": {
        "name": "暖棕",
        "primary_color": RGBColor(121, 85, 72),
        "secondary_color": RGBColor(255, 248, 240),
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

    def _get_style(self, style_name: str) -> Dict:
        """根据风格名称获取完整风格配置"""
        # 先检查别名
        if style_name in STYLE_ALIASES:
            style_name = STYLE_ALIASES[style_name]
        # 返回风格或默认
        return STYLES.get(style_name, STYLES["business_blue"])

    def generate(self, content: Dict[str, Any], output_path: str, style_name: str = None):
        """根据结构化内容生成 PPT"""
        if style_name is None:
            content_type = content.get("type", "business")
            style_name = content_type

        style = self._get_style(style_name)

        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)

        # 标题页
        self._add_title_slide(prs, content["title"], style)

        # 内容页
        for section in content.get("sections", []):
            self._add_content_slide(prs, section["heading"], section["points"], style)

        # 总结页
        if content.get("conclusion"):
            self._add_conclusion_slide(prs, content["conclusion"], style)

        prs.save(output_path)

    def get_available_styles(self) -> Dict[str, str]:
        """返回所有可用风格及其中文名称"""
        return {key: style["name"] for key, style in STYLES.items()}

    def _add_title_slide(self, prs, title: str, style: Dict):
        slide = prs.slides.add_slide(prs.slide_layouts[6])  # 空白布局

        # 标题
        left = Inches(1)
        top = Inches(2.5)
        width = Inches(11.333)
        height = Inches(1.5)

        title_box = slide.shapes.add_textbox(left, top, width, height)
        tf = title_box.text_frame
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(48)
        p.font.bold = True
        p.font.color.rgb = style["primary_color"]
        p.alignment = PP_ALIGN.CENTER

    def _add_content_slide(self, prs, heading: str, points: List[str], style: Dict):
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        # 标题
        left = Inches(0.5)
        top = Inches(0.5)
        width = Inches(12.333)
        height = Inches(1)

        heading_box = slide.shapes.add_textbox(left, top, width, height)
        tf = heading_box.text_frame
        p = tf.paragraphs[0]
        p.text = heading
        p.font.size = Pt(36)
        p.font.bold = True
        p.font.color.rgb = style["primary_color"]

        # 要点
        content_top = Inches(1.8)
        content_box = slide.shapes.add_textbox(left, content_top, width, Inches(5))
        tf = content_box.text_frame
        tf.word_wrap = True

        for i, point in enumerate(points[:8]):  # 最多 8 个要点
            if i > 0:
                p = tf.add_paragraph()
            else:
                p = tf.paragraphs[0]
            p.text = f"• {point}"
            p.font.size = Pt(24)
            p.font.color.rgb = RGBColor(51, 51, 51)
            p.space_after = Pt(12)

    def _add_conclusion_slide(self, prs, conclusion: str, style: Dict):
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        # 总结标题
        left = Inches(1)
        top = Inches(2.5)
        width = Inches(11.333)
        height = Inches(1)

        box = slide.shapes.add_textbox(left, top, width, height)
        tf = box.text_frame
        p = tf.paragraphs[0]
        p.text = "总结"
        p.font.size = Pt(40)
        p.font.bold = True
        p.font.color.rgb = style["primary_color"]
        p.alignment = PP_ALIGN.CENTER

        # 总结内容
        content_box = slide.shapes.add_textbox(left, Inches(3.5), width, Inches(2))
        tf = content_box.text_frame
        p = tf.paragraphs[0]
        p.text = conclusion
        p.font.size = Pt(28)
        p.alignment = PP_ALIGN.CENTER
