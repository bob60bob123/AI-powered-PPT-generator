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