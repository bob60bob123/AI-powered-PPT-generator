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