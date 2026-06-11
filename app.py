import os
import streamlit as st
import streamlit.components.v1 as components
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from bs4 import BeautifulSoup
import io

# =====================================================================
# 0. サイバーパンク・ダークUI (CSS)
# =====================================================================
st.set_page_config(page_title="SYSTEM: CANVAS CANVAS v1.0", layout="wide")

cyber_css = """
<style>
    .stApp { background-color: #0d0f12 !important; color: #00ffcc !important; font-family: 'Courier New', monospace !important; }
    h1, h2, h3, p, label { color: #00ffcc !important; text-shadow: 0 0 5px rgba(0, 255, 204, 0.3); }
    .stButton > button {
        background-color: #ff0055 !important; color: white !important; border: 2px solid white !important;
        border-radius: 0px !important; box-shadow: 0 0 15px #ff0055; font-weight: bold; width: 100%; transition: 0.3s;
    }
    .stButton > button:hover { background-color: #00ffcc !important; color: #0d0f12 !important; box-shadow: 0 0 20px #00ffcc; }
    iframe { border: 2px dashed #00ffcc !important; background-color: #1a1f26; border-radius: 8px; }
</style>
"""
st.html(cyber_css)

st.title("⚡ VISUAL CANVAS // HTML-PPTX MUTATOR")
st.markdown("---")

# セッション状態の初期化
if "html_content" not in st.session_state:
    st.session_state.html_content = """
    <div style="padding:40px; background-color:#1a1f26; color:#ffffff; border-radius:10px;">
        <h1 id="slide-title" style="color:#00ffcc; font-size:36px;">ここにタイトルを入力 (クリックして編集)</h1>
        <p id="slide-body" style="color:#e2e8f0; font-size:18px; margin-top:20px;">ここに本文を入力してください。画面上の文字を直接クリックして書き換えることができます。</p>
    </div>
    """

# =====================================================================
# 1. ファイルアップロードエリア（HTML / PPTX）
# =====================================================================
col1, col2 = st.columns(2)

with col1:
    st.markdown("### 📥 INGEST HTML FILE")
    uploaded_html = st.file_uploader("編集したいHTMLファイルを選択してください", type=["html"])
    if uploaded_html is not None:
        st.session_state.html_content = uploaded_html.read().decode("utf-8")
        st.success("HTMLマウント完了")

with col2:
    st.markdown("### 📥 INGEST POWERPOINT (PPTX)")
    uploaded_pptx = st.file_uploader("HTMLへ逆変換したいパワポファイルを選択してください", type=["pptx"])
    if uploaded_pptx is not None:
        try:
            prs = Presentation(uploaded_pptx)
            extracted_html = '<div style="padding:40px; background-color:#1a1f26; color:#ffffff; border-radius:10px;">'
            for i, slide in enumerate(prs.slides):
                extracted_html += f'<h2 style="color:#ff0055; margin-top:30px;">Slide {i+1}</h2>'
                for shape in slide.shapes:
                    if hasattr(shape, "text") and shape.text.strip():
                        extracted_html += f'<p style="color:#e2e8f0; font-size:18px; margin:5px 0;">{shape.text}</p>'
            extracted_html += '</div>'
            st.session_state.html_content = extracted_html
            st.success("PPTXからHTMLへのリバースパース完了")
        except Exception as e:
            st.error(f"PPTX解析エラー: {e}")

st.markdown("---")

# =====================================================================
# 2. ビジュアルエディタエンジン（JavaScriptインジェクション）
# =====================================================================
st.markdown("### 🛠️ VISUAL LIVE EDITOR (画面上の文字を直接書き換え可能)")

editor_wrapper = f"""
<!DOCTYPE html>
<html>
<head>
    <style>
        body {{ background-color: #11141a; margin: 0; padding: 20px; font-family: sans-serif; color: white; }}
        [contenteditable="true"]:hover {{ outline: 2px dashed #00ffcc; cursor: text; }}
        [contenteditable="true"]:focus {{ outline: 2px solid #ff0055; background-color: rgba(255,0,85,0.1); }}
    </style>
</head>
<body>
    <div id="canvas-core" contenteditable="true">
        {st.session_state.html_content}
    </div>

    <script>
        const core = document.getElementById('canvas-core');
        core.addEventListener('input', function() {{
            window.parent.postMessage({{
                type: 'streamlit:setComponentValue',
                value: core.innerHTML
            }}, '*');
        }});
    </script>
</body>
</html>
"""

# エディタ画面をStreamlit上にマウント
edited_raw = components.html(editor_wrapper, height=450, scrolling=True)

if edited_raw:
    st.session_state.html_content = edited_raw

st.markdown("---")

# =====================================================================
# 3. パワポ（PPTX）ジェネレータ＆エクスポート機能
# =====================================================================
st.markdown("### ⚡ EXPORT ZONE")

if st.button("📦 GENERATE & DOWNLOAD PPTX SLIDES"):
    soup = BeautifulSoup(st.session_state.html_content, "html.parser")
    
    prs = Presentation()
    blank_slide_layout = prs.slide_layouts[6] 
    slide = prs.slides.add_slide(blank_slide_layout)
    
    top_offset = Inches(1.0)
    
    # 見出し要素の抽出
    h_tag = soup.find(["h1", "h2", "h3"])
    if h_tag:
        txBox = slide.shapes.add_textbox(Inches(1.0), top_offset, Inches(8.0), Inches(1.0))
        tf = txBox.text_frame
        tf.text = h_tag.get_text().strip()
        p = tf.paragraphs[0]
        p.font.size = Pt(36)
        p.font.bold = True
        p.font.color.rgb = RGBColor(0, 242, 255) # サイバーブルー
        top_offset += Inches(1.5)
        
    # 本文要素の抽出
    p_tags = soup.find_all("p")
    if p_tags:
        txBox = slide.shapes.add_textbox(Inches(1.0), top_offset, Inches(8.0), Inches(4.0))
        tf = txBox.text_frame
        tf.word_wrap = True
        for idx, p_tag in enumerate(p_tags):
            if idx == 0:
                p = tf.paragraphs[0]
            else:
                p = tf.add_paragraph()
            p.text = p_tag.get_text().strip()
            p.font.size = Pt(18)
            p.font.color.rgb = RGBColor(248, 250, 252) 
            p.space_after = Pt(14)
            
    binary_output = io.BytesIO()
    prs.save(binary_output)
    binary_output.seek(0)
    
    st.success("🎉 POWERPOINT GENERATION SUCCESS.")
    st.download_button(
        label="🚀 DOWNLOAD POWERPOINT FILE (.PPTX)",
        data=binary_output,
        file_name="canvas_presentation.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
    )