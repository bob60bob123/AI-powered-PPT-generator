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
