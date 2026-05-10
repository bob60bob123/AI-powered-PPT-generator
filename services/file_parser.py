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
        # Check if it's inline content (no newlines but has space, or short text)
        if not os.path.exists(file_path):
            return file_path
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
        if not os.path.exists(file_path):
            return markdown.markdown(file_path, extensions=['fenced_code', 'tables'])
        with open(file_path, "r", encoding="utf-8") as f:
            md_content = f.read()
        return markdown.markdown(md_content, extensions=['fenced_code', 'tables'])

    def parse_text(self, text: str) -> str:
        """直接解析文本内容"""
        return text.strip()