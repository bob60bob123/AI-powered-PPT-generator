# PPT 自动生成器实现计划

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal：** 用户输入文字材料（粘贴或上传文件），AI 自动解析内容结构并生成 PPT 文件

**Architecture：** Streamlit 网页应用接收用户输入，调用 MiniMax API 解析内容结构，根据内容类型选择模板，使用 python-pptx 生成幻灯片

**Tech Stack：** Streamlit、python-pptx、python-docx、PyPDF2、markdown、MiniMax API

---

## 文件结构

```
ppt-auto/
├── app.py                      # Streamlit 主应用入口
├── config.py                   # 配置（API key、模板路径）
├── services/
│   ├── __init__.py
│   ├── file_parser.py         # 文件解析（docx/pdf/md → text）
│   ├── content_analyzer.py     # MiniMax API 调用，内容结构化
│   └── ppt_generator.py       # PPT 生成引擎
├── templates/                  # PPT 模板文件
│   ├── business.pptx          # 商务风格
│   ├── academic.pptx          # 学术风格
│   ├── creative.pptx          # 创意风格
│   └── ...（共 26 种）
├── prompts/
│   └── analyze_prompt.txt     # MiniMax 分析 prompt
├── requirements.txt            # 依赖列表
└── docs/
    └── ...
```

---

## Task 1: 项目初始化

**Files:**
- Create: `requirements.txt`
- Create: `config.py`
- Create: `services/__init__.py`

- [ ] **Step 1: 创建 requirements.txt**

```
streamlit
python-pptx
python-docx
PyPDF2
markdown
requests
```

- [ ] **Step 2: 创建 config.py**

```python
import os

# MiniMax API 配置
MINIMAX_API_KEY = os.getenv("MINIMAX_API_KEY", "")
MINIMAX_API_URL = "https://api.minimax.chat/v1/text/chatcompletion_v2"

# 文件上传配置
MAX_FILE_SIZE_MB = 10
ALLOWED_EXTENSIONS = {".docx", ".pdf", ".md", ".txt"}

# PPT 模板路径
TEMPLATE_DIR = "templates"
```

- [ ] **Step 3: 创建 services/__init__.py**

```python
from .file_parser import FileParser
from .content_analyzer import ContentAnalyzer
from .ppt_generator import PPTGenerator

__all__ = ["FileParser", "ContentAnalyzer", "PPTGenerator"]
```

- [ ] **Step 4: 提交**

```bash
git add requirements.txt config.py services/
git commit -m "feat: project initialization"
```

---

## Task 2: 文件解析模块

**Files:**
- Create: `services/file_parser.py`
- Create: `tests/test_file_parser.py`

- [ ] **Step 1: 创建测试文件 tests/test_file_parser.py**

```python
import pytest
from services.file_parser import FileParser

def test_parse_txt():
    parser = FileParser()
    content = parser.parse("test content", "txt")
    assert content == "test content"

def test_parse_docx(tmp_path):
    # 创建测试 docx 文件
    from docx import Document
    doc = Document()
    doc.add_heading("Test", level=1)
    doc.add_paragraph("Content here")
    path = tmp_path / "test.docx"
    doc.save(path)

    parser = FileParser()
    content = parser.parse(str(path), "docx")
    assert "Test" in content
    assert "Content here" in content

def test_parse_md():
    parser = FileParser()
    content = parser.parse("# Title\n\nParagraph", "md")
    assert "Title" in content
    assert "Paragraph" in content
```

- [ ] **Step 2: 运行测试验证失败**

```bash
pytest tests/test_file_parser.py -v
```

Expected: FAIL - module not found

- [ ] **Step 3: 创建 services/file_parser.py**

```python
import os
from typing import Optional
import markdown
from docx import Document
from PyPDF2 import PdfReader

class FileParser:
    def __init__(self):
        self.markdown_converter = markdown.Markdown()

    def parse(self, file_path: str, file_ext: str) -> str:
        """根据文件扩展名解析内容"""
        ext = file_ext.lower().lstrip(".")

        if ext == "txt":
            return self._parse_txt(file_path)
        elif ext == "docx":
            return self._parse_docx(file_path)
        elif ext == "pdf":
            return self._parse_pdf(file_path)
        elif ext == "md":
            return self._parse_md(file_path)
        else:
            raise ValueError(f"Unsupported file type: {ext}")

    def _parse_txt(self, file_path: str) -> str:
        with open(file_path, "r", encoding="utf-8") as f:
            return f.read()

    def _parse_docx(self, file_path: str) -> str:
        doc = Document(file_path)
        paragraphs = []
        for para in doc.paragraphs:
            if para.text.strip():
                paragraphs.append(para.text)
        return "\n".join(paragraphs)

    def _parse_pdf(self, file_path: str) -> str:
        reader = PdfReader(file_path)
        text_parts = []
        for page in reader.pages:
            text_parts.append(page.extract_text())
        return "\n".join(text_parts)

    def _parse_md(self, file_path: str) -> str:
        with open(file_path, "r", encoding="utf-8") as f:
            md_content = f.read()
        return markdown.markdown(md_content, extensions=['fenced_code', 'tables'])

    def parse_text(self, text: str) -> str:
        """直接解析文本内容"""
        return text.strip()
```

- [ ] **Step 4: 运行测试验证通过**

```bash
pytest tests/test_file_parser.py -v
```

Expected: PASS

- [ ] **Step 5: 提交**

```bash
git add services/file_parser.py tests/test_file_parser.py
git commit -m "feat: add file parser module"
```

---

## Task 3: MiniMax 内容分析模块

**Files:**
- Create: `prompts/analyze_prompt.txt`
- Create: `services/content_analyzer.py`
- Create: `tests/test_content_analyzer.py`

- [ ] **Step 1: 创建 prompts/analyze_prompt.txt**

```
你是一个专业的 PPT 内容结构分析助手。请分析用户输入的内容，提取出适合制作 PPT 的结构化大纲。

要求：
1. 识别主标题（大主题）
2. 识别章节标题（二级标题）
3. 提取每个章节的关键要点（3-5 个）
4. 判断内容类型：商务汇报/学术演讲/培训演示/产品介绍

输出格式（严格按这个 JSON 格式返回，不要有其他内容）：
{
  "title": "主标题",
  "type": "business|academic|training|product",
  "sections": [
    {
      "heading": "章节标题",
      "points": ["要点1", "要点2", "要点3"]
    }
  ],
  "conclusion": "总结语（如果没有就填空字符串）"
}

注意：
- 只返回 JSON，不要有其他文字
- points 每个不超过 20 个字
- sections 至少 1 个，最多 10 个
```

- [ ] **Step 2: 创建测试文件 tests/test_content_analyzer.py**

```python
import pytest
from unittest.mock import patch, MagicMock
from services.content_analyzer import ContentAnalyzer

def test_analyze_content_structure():
    analyzer = ContentAnalyzer(api_key="test-key")

    mock_response = {
        "choices": [{
            "message": {
                "content": '{"title":"年度报告","type":"business","sections":[{"heading":"业绩回顾","points":["营收增长20%","用户突破1亿"]}],"conclusion":""}'
            }
        }]
    }

    with patch("requests.post") as mock_post:
        mock_post.return_value = MagicMock(status_code=200, json=lambda: mock_response)

        result = analyzer.analyze("这是年度报告内容...")
        assert result["title"] == "年度报告"
        assert result["type"] == "business"
        assert len(result["sections"]) == 1
```

- [ ] **Step 3: 运行测试验证失败**

```bash
pytest tests/test_content_analyzer.py -v
```

Expected: FAIL - module not found

- [ ] **Step 4: 创建 services/content_analyzer.py**

```python
import os
import json
import requests
from typing import Dict, Any

class ContentAnalyzer:
    def __init__(self, api_key: str = None):
        self.api_key = api_key or os.getenv("MINIMAX_API_KEY", "")
        self.api_url = "https://api.minimax.chat/v1/text/chatcompletion_v2"

        # 加载 prompt 模板
        prompt_path = os.path.join(os.path.dirname(__file__), "..", "prompts", "analyze_prompt.txt")
        with open(prompt_path, "r", encoding="utf-8") as f:
            self.prompt_template = f.read()

    def analyze(self, content: str) -> Dict[str, Any]:
        """分析内容并返回结构化大纲"""
        if not self.api_key:
            raise ValueError("MINIMAX_API_KEY is required")

        prompt = self.prompt_template + "\n\n用户内容：\n" + content[:5000]

        headers = {
            "Authorization": f"Bearer {self.api_key}",
            "Content-Type": "application/json"
        }

        payload = {
            "model": "MiniMax-Text-01",
            "messages": [{"role": "user", "content": prompt}],
            "temperature": 0.3,
            "max_tokens": 2000
        }

        response = requests.post(self.api_url, headers=headers, json=payload, timeout=60)
        response.raise_for_status()

        result = response.json()
        content_text = result["choices"][0]["message"]["content"]

        # 提取 JSON
        json_str = self._extract_json(content_text)
        return json.loads(json_str)

    def _extract_json(self, text: str) -> str:
        """从返回内容中提取 JSON"""
        text = text.strip()

        # 尝试找到 JSON 块
        if "```json" in text:
            start = text.find("```json") + 7
            end = text.find("```", start)
            return text[start:end].strip()
        elif "```" in text:
            start = text.find("```") + 3
            end = text.find("```", start)
            return text[start:end].strip()
        elif text.startswith("{"):
            # 直接是 JSON
            end = text.rfind("}") + 1
            return text[:end]

        return text
```

- [ ] **Step 5: 运行测试验证通过**

```bash
pytest tests/test_content_analyzer.py -v
```

Expected: PASS

- [ ] **Step 6: 提交**

```bash
git add prompts/analyze_prompt.txt services/content_analyzer.py tests/test_content_analyzer.py
git commit -m "feat: add MiniMax content analyzer"
```

---

## Task 4: PPT 生成模块

**Files:**
- Create: `services/ppt_generator.py`
- Create: `tests/test_ppt_generator.py`

- [ ] **Step 1: 创建测试文件 tests/test_ppt_generator.py**

```python
import pytest
from services.ppt_generator import PPTGenerator

def test_generate_basic_ppt(tmp_path):
    generator = PPTGenerator()

    content = {
        "title": "测试标题",
        "type": "business",
        "sections": [
            {"heading": "第一章", "points": ["要点1", "要点2"]}
        ],
        "conclusion": ""
    }

    output_path = tmp_path / "test.pptx"
    generator.generate(content, str(output_path))

    assert output_path.exists()
    assert output_path.stat().st_size > 0
```

- [ ] **Step 2: 运行测试验证失败**

```bash
pytest tests/test_ppt_generator.py -v
```

Expected: FAIL - module not found

- [ ] **Step 3: 创建 services/ppt_generator.py**

```python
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
```

- [ ] **Step 4: 运行测试验证通过**

```bash
pytest tests/test_ppt_generator.py -v
```

Expected: PASS

- [ ] **Step 5: 提交**

```bash
git add services/ppt_generator.py tests/test_ppt_generator.py
git commit -m "feat: add PPT generator module"
```

---

## Task 5: Streamlit 主应用

**Files:**
- Create: `app.py`
- Modify: `config.py`（添加 MINIMAX_API_KEY 输入支持）

- [ ] **Step 1: 创建 app.py**

```python
import streamlit as st
import os
import tempfile
from services import FileParser, ContentAnalyzer, PPTGenerator

st.set_page_config(
    page_title="PPT 自动生成器",
    page_icon="📊",
    layout="wide"
)

st.title("📊 PPT 自动生成器")
st.markdown("输入文字材料，AI 自动解析并生成 PPT 文件")

# 侧边栏设置
st.sidebar.header("设置")
api_key = st.sidebar.text_input("MiniMax API Key", type="password", help="输入你的 MiniMax API Key")

if not api_key:
    st.warning("请输入 MiniMax API Key 才能使用")
    st.stop()

# 主内容区
tab1, tab2 = st.tabs(["📝 粘贴文字", "📁 上传文件"])

content_text = ""

with tab1:
    content_text = st.text_area(
        "输入文字内容",
        height=300,
        placeholder="在这里粘贴你要制作 PPT 的文字内容..."
    )

with tab2:
    uploaded_file = st.file_uploader(
        "选择文件",
        type=["docx", "pdf", "md", "txt"]
    )

    if uploaded_file:
        # 保存临时文件
        with tempfile.NamedTemporaryFile(delete=False, suffix=uploaded_file.name) as tmp:
            tmp.write(uploaded_file.getvalue())
            tmp_path = tmp.name

        # 解析文件
        file_ext = os.path.splitext(uploaded_file.name)[1]
        parser = FileParser()

        try:
            content_text = parser.parse(tmp_path, file_ext)
            st.success(f"文件已解析，共 {len(content_text)} 个字符")
            st.text_area("解析内容预览", content_text[:1000] + "..." if len(content_text) > 1000 else content_text, height=200, disabled=True)
        except Exception as e:
            st.error(f"解析失败: {str(e)}")
        finally:
            os.unlink(tmp_path)

# 生成按钮
if st.button("🚀 生成 PPT", type="primary", disabled=not content_text):
    if not content_text.strip():
        st.error("请输入内容")
    else:
        with st.spinner("AI 正在分析内容结构..."):
            try:
                # 分析内容
                analyzer = ContentAnalyzer(api_key=api_key)
                structured = analyzer.analyze(content_text)

                st.success(f"分析完成：{structured['title']}")
                st.json(structured)

                # 生成 PPT
                with st.spinner("正在生成 PPT..."):
                    generator = PPTGenerator()
                    output_path = tempfile.NamedTemporaryFile(delete=False, suffix=".pptx").name
                    generator.generate(structured, output_path)

                # 提供下载
                st.success("PPT 生成完成！")
                with open(output_path, "rb") as f:
                    st.download_button(
                        "📥 下载 PPT 文件",
                        f,
                        file_name=f"{structured['title']}.pptx",
                        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                    )

                os.unlink(output_path)

            except Exception as e:
                st.error(f"生成失败: {str(e)}")
```

- [ ] **Step 2: 提交**

```bash
git add app.py
git commit -m "feat: add Streamlit main app"
```

---

## Task 6: 完整测试

**Files:**
- Modify: `config.py`

- [ ] **Step 1: 安装依赖并测试**

```bash
pip install -r requirements.txt
streamlit run app.py --server.headless true &
sleep 5
curl -s http://localhost:8501 | head -20
```

Expected: 返回 Streamlit 首页 HTML

- [ ] **Step 2: 提交**

```bash
git add -A
git commit -m "feat: complete PPT auto generator"
```

---

## 执行方式

**两个执行选项：**

**1. Subagent-Driven (推荐)** - 每步分配给独立子代理，快速迭代

**2. Inline Execution** - 在当前会话执行，带检查点

选择哪个？