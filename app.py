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

# 风格选择
generator = PPTGenerator()
style_options = generator.get_available_styles()

st.sidebar.subheader("🎨 PPT 风格")
selected_style = st.sidebar.selectbox(
    "选择风格（26种可选）",
    options=list(style_options.keys()),
    format_func=lambda x: f"{x} - {style_options[x]}"
)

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

                # 强制使用用户选择的风格
                structured["type"] = selected_style

                st.success(f"分析完成：{structured['title']}")

                # 生成 PPT - 使用用户选择的风格
                with st.spinner("正在生成 PPT..."):
                    generator = PPTGenerator()
                    output_path = tempfile.NamedTemporaryFile(delete=False, suffix=".pptx").name
                    generator.generate(structured, output_path, style_name=selected_style)

                # 提供下载
                st.success("🎉 PPT 生成完成！")
                col1, col2 = st.columns(2)
                with col1:
                    st.info(f"📌 风格：{style_options[selected_style]}")
                with col2:
                    with open(output_path, "rb") as f:
                        st.download_button(
                            "📥 下载 PPT 文件",
                            f,
                            file_name=f"{structured['title']}.pptx",
                            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                        )

                # 显示结构预览
                with st.expander("📋 查看生成的结构"):
                    st.json(structured)

                os.unlink(output_path)

            except Exception as e:
                st.error(f"生成失败: {str(e)}")