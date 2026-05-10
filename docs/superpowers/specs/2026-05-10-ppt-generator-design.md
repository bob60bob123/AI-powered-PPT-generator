# PPT 自动生成器设计文档

**日期**：2026-05-10
**状态**：已批准

## 概述

一款本地网页应用，用户输入文字材料（粘贴或上传文件），AI 自动解析内容结构并生成 PPT 文件。

## 功能范围

| 功能 | 说明 |
|------|------|
| 文字输入 | 直接粘贴多段文字 |
| 文件上传 | 支持 .docx, .pdf, .md |
| AI 解析 | MiniMax API 提取标题/要点/结构 |
| 风格匹配 | 自动识别内容类型匹配预设模板 |
| 模板选择 | 26 种预设风格可选 |
| 预览下载 | 网页预览 + 一键下载 .pptx |

## 技术架构

```
输入（文字/文件）
    │
    ▼
Streamlit 网页界面
    │
    ▼
MiniMax API ── 内容解析 ──→ 结构化大纲
    │
    ▼
python-pptx + 模板引擎
    │
    ▼
生成 .pptx 文件
```

## 技术栈

- **前端**：Streamlit（Python 网页框架）
- **AI**：MiniMax 对话补全 API
- **PPT 生成**：python-pptx
- **文件解析**：python-docx（Word）、PyPDF2（PDF）、markdown（MD）

## 数据流

1. 用户粘贴文字或上传文件
2. Streamlit 读取原始内容
3. 发送给 MiniMax API 解析内容结构
4. 返回结构化大纲（标题层级 + 要点列表）
5. 根据内容类型选择 PPT 模板
6. python-pptx 按模板生成幻灯片
7. 用户预览并下载

## 依赖项

```
streamlit
python-pptx
python-docx
PyPDF2
markdown
anthropic（MiniMax 兼容格式）
requests
```

## 模板风格

26 种预设风格，自动根据内容类型匹配：
- 商务汇报 → 简约蓝白
- 学术演讲 → 清晰结构
- 培训演示 → 活泼多彩
- 产品介绍 → 现代大气