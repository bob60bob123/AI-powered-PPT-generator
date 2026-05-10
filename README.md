# PPT Auto Generator / PPT 自动生成器

[English](#english) | [中文](#中文) | [日本語](#日本語) | [한국어](#한국어)

---

## English

AI-powered PPT generator that transforms text content into professional presentations.

### Features

- **Multiple Input Methods**: Paste text directly or upload files (docx, pdf, md, txt)
- **AI Analysis**: Uses MiniMax API to analyze content structure
- **26 Styles**: Business, Academic, Training, Creative, Minimal, Gradient, Elegant
- **Rich Structure**: Cover page, table of contents, section dividers, two-column layout, thank you page
- **One-click Generation**: Download ready-to-use .pptx files

### Quick Start

```bash
# Clone or download this project
cd ppt-auto

# Install dependencies
pip install -r requirements.txt

# Run the app
streamlit run app.py
```

### Configuration

1. Open the app in browser (default: http://localhost:8501)
2. Enter your MiniMax API Key in the sidebar
3. Select your preferred style
4. Paste text or upload a file
5. Click "生成 PPT" to generate

### API Key Setup

The app uses MiniMax API. Get your API key from [MiniMax Console](https://platform.minimaxi.com/).

You can also set it via environment variable:
```bash
# Linux/Mac
export ANTHROPIC_AUTH_TOKEN=your_api_key

# Windows
set ANTHROPIC_AUTH_TOKEN=your_api_key
```

### Project Structure

```
ppt-auto/
├── app.py                      # Streamlit main app
├── config.py                   # Configuration
├── services/
│   ├── file_parser.py         # File parsing (docx/pdf/md/txt)
│   ├── content_analyzer.py    # MiniMax API integration
│   └── ppt_generator.py       # PPT generation engine
├── prompts/
│   └── analyze_prompt.txt     # AI analysis prompt
├── tests/                      # Unit tests
└── docs/                      # Documentation
```

### Testing

```bash
PYTHONPATH=. pytest tests/ -v
```

---

## 中文

AI 驱动的 PPT 生成器，将文本内容转换为专业演示文稿。

### 功能特点

- **多种输入方式**：直接粘贴文字或上传文件（docx、pdf、md、txt）
- **AI 智能分析**：使用 MiniMax API 分析内容结构
- **26 种风格**：商务、学术、培训、创意、简约、渐变、优雅
- **丰富结构**：封面页、目录页、章节分隔页、双栏布局、感谢页
- **一键生成**：下载即可使用的 .pptx 文件

### 快速开始

```bash
# 克隆或下载项目
cd ppt-auto

# 安装依赖
pip install -r requirements.txt

# 运行应用
streamlit run app.py
```

### 配置说明

1. 在浏览器中打开应用（默认：http://localhost:8501）
2. 在侧边栏输入你的 MiniMax API Key
3. 选择喜欢的风格
4. 粘贴文字或上传文件
5. 点击"生成 PPT"按钮

### API Key 设置

应用使用 MiniMax API，可从 [MiniMax 控制台](https://platform.minimaxi.com/) 获取 API Key。

也可以通过环境变量设置：
```bash
# Linux/Mac
export ANTHROPIC_AUTH_TOKEN=your_api_key

# Windows
set ANTHROPIC_AUTH_TOKEN=your_api_key
```

### 项目结构

```
ppt-auto/
├── app.py                      # Streamlit 主应用
├── config.py                   # 配置文件
├── services/
│   ├── file_parser.py         # 文件解析（docx/pdf/md/txt）
│   ├── content_analyzer.py    # MiniMax API 调用
│   └── ppt_generator.py       # PPT 生成引擎
├── prompts/
│   └── analyze_prompt.txt     # AI 分析 prompt
├── tests/                      # 单元测试
└── docs/                       # 文档
```

### 测试

```bash
PYTHONPATH=. pytest tests/ -v
```

---

## 日本語

AI駆動のPPT生成ツール。テキストコンテンツからプロフェッショナルなプレゼンテーションを作成します。

### 機能

- **複数の入力方法**: テキストの貼り付けまたはファイルアップロード（docx、pdf、md、txt）
- **AI分析**: MiniMax APIを使用してコンテンツ構造を分析
- **26スタイル**: ビジネス、學術、トレーニング、クリエイティブ、ミニマル、グラデーション、エレガント
- **丰富的構造**: 表紙、目次、章分隔り、2カラムレイアウト、感謝ページ
- **ワンクリック生成**: すぐに使える.pptxファイルをダウンロード

### クイックスタート

```bash
cd ppt-auto
pip install -r requirements.txt
streamlit run app.py
```

### API キー設定

[MiniMax コンソール](https://platform.minimaxi.com/) から API キーを取得してください。

環境変数でも設定可能：
```bash
export ANTHROPIC_AUTH_TOKEN=your_api_key
```

---

## 한국어

AI 기반 PPT 생성기 - 텍스트 콘텐츠를 전문적인 프레젠테이션으로 변환합니다.

### 기능

- **다양한 입력 방법**: 텍스트 붙여넣기 또는 파일 업로드 (docx, pdf, md, txt)
- **AI 분석**: MiniMax API를 사용하여 콘텐츠 구조 분석
- **26가지 스타일**: 비즈니스, 학문, 교육, 크리에이티브, 미니멀, 그라데이션, 우아함
- **풍부한 구조**: 표지, 목차, 섹션 구분선, 이중 열 레이아웃, 감사 페이지
- **원클릭 생성**: 바로 사용할 수 있는 .pptx 파일 다운로드

### 빠른 시작

```bash
cd ppt-auto
pip install -r requirements.txt
streamlit run app.py
```

### API 키 설정

[MiniMax 콘솔](https://platform.minimaxi.com/)에서 API 키를 가져오세요.

환경 변수로도 설정 가능:
```bash
export ANTHROPIC_AUTH_TOKEN=your_api_key
```

---

## License / 许可证 / ライセンス / 라이선스

MIT License

## Contributing / 贡献 / 寄稿 / 기여

Contributions are welcome! Please feel free to submit a Pull Request.