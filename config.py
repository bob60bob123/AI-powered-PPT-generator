import os

# MiniMax API 配置
MINIMAX_API_KEY = os.getenv("MINIMAX_API_KEY", "")
MINIMAX_API_URL = "https://api.minimax.chat/v1/text/chatcompletion_v2"

# 文件上传配置
MAX_FILE_SIZE_MB = 10
ALLOWED_EXTENSIONS = {".docx", ".pdf", ".md", ".txt"}

# PPT 模板路径
TEMPLATE_DIR = "templates"
