import os
from typing import Dict, Any, List
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# 预设风格配置
STYLES = {
    "business": {
        "primary_color": RGBColor(0, 82, 147),
        "secondary_color": RGBColor(240, 240, 240),
        "font_title": "Arial",
        "font_body": "Calibri",
    },
    "academic": {
        "primary_color": RGBColor(31, 73, 125),
        "secondary_color": RGBColor(255, 255, 255),
        "font_title": "Times New Roman",
        "font_body": "Arial",
    },
    "training": {
        "primary_color": RGBColor(0, 128, 128),
        "secondary_color": RGBColor(245, 255, 250),
        "font_title": "Verdana",
        "font_body": "Arial",
    },
    "product": {
        "primary_color": RGBColor(64, 64, 64),
        "secondary_color": RGBColor(250, 250, 250),
        "font_title": "Arial",
        "font_body": "Helvetica",
    }
}

class PPTGenerator:
    def __init__(self, template_dir: str = "templates"):
        self.template_dir = template_dir
        self.default_style = STYLES["business"]

    def generate(self, content: Dict[str, Any], output_path: str):
        """根据结构化内容生成 PPT"""
        content_type = content.get("type", "business")
        style = STYLES.get(content_type, self.default_style)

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
