import os
import json
import requests
from typing import Dict, Any

class ContentAnalyzer:
    def __init__(self, api_key: str = None):
        self.api_key = api_key or os.getenv("ANTHROPIC_AUTH_TOKEN", "")
        self.api_url = "https://api.minimaxi.com/anthropic/v1/messages"
        self.model = "MiniMax-M2.7"

        # 加载 prompt 模板
        prompt_path = os.path.join(os.path.dirname(__file__), "..", "prompts", "analyze_prompt.txt")
        with open(prompt_path, "r", encoding="utf-8") as f:
            self.prompt_template = f.read()

    def analyze(self, content: str) -> Dict[str, Any]:
        """分析内容并返回结构化大纲"""
        if not self.api_key:
            raise ValueError("ANTHROPIC_AUTH_TOKEN is required")

        prompt = self.prompt_template + "\n\n用户内容：\n" + content[:5000]

        headers = {
            "x-api-key": self.api_key,
            "Content-Type": "application/json",
            "anthropic-version": "2023-06-01",
            "anthropic-dangerous-direct-browser-access": "true"
        }

        payload = {
            "model": self.model,
            "max_tokens": 2000,
            "messages": [{"role": "user", "content": prompt}]
        }

        response = requests.post(self.api_url, headers=headers, json=payload, timeout=60)

        # 检查 HTTP 状态码
        if response.status_code != 200:
            error_msg = f"API Error: {response.status_code}"
            try:
                error_detail = response.json()
                error_msg += f" - {error_detail}"
            except:
                error_msg += f" - {response.text[:200]}"
            raise Exception(error_msg)

        result = response.json()

        # 验证响应结构
        if "content" not in result:
            raise Exception(f"API 返回格式错误，缺少 content 字段: {result}")

        content_list = result["content"]
        if not content_list or not isinstance(content_list, list):
            raise Exception(f"API 返回格式错误，content 不是列表: {result}")

        # 查找 text 类型的 content（可能有多个，skip thinking）
        content_text = None
        for item in content_list:
            if isinstance(item, dict) and item.get("type") == "text" and "text" in item:
                content_text = item["text"]
                break

        if not content_text:
            raise Exception(f"API 返回格式错误，没有找到 text 类型 content: {result}")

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