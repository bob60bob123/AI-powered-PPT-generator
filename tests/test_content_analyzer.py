import pytest
from unittest.mock import patch, MagicMock
from services.content_analyzer import ContentAnalyzer

def test_analyze_content_structure():
    analyzer = ContentAnalyzer(api_key="test-key")

    # 使用 Anthropic 格式的响应
    mock_response = {
        "content": [
            {
                "type": "text",
                "text": '{"title":"年度报告","type":"business","sections":[{"heading":"业绩回顾","points":["营收增长20%","用户突破1亿"]}],"conclusion":""}'
            }
        ]
    }

    with patch("requests.post") as mock_post:
        mock_post.return_value = MagicMock(status_code=200, json=lambda: mock_response)

        result = analyzer.analyze("这是年度报告内容...")
        assert result["title"] == "年度报告"
        assert result["type"] == "business"
        assert len(result["sections"]) == 1