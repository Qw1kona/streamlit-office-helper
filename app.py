#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Streamlit 前端：上传 input.txt 与 Excel，选择目标语言列，批量翻译【】/「」中的词语。
"""
import streamlit as st
import io
from docx import Document
from text_output import (
    extract_bracketed_terms,
    load_excel_data,
    find_translation,
    TARGET_LANG,
    TARGET_LANG_NAME,
)


st.set_page_config(page_title="术语翻译查找工具", layout="wide")
st.title("术语翻译查找工具")
st.caption("从 input.txt 的【】/「」中提取术语，并在 Excel 中查找翻译。")

# 上传/输入文本
st.subheader("上传/输入文本")

input_mode = st.radio(
    "选择输入方式",
    ["上传 TXT", "上传 Word（.docx）", "直接输入/粘贴文本"],
    horizontal=True
)

uploaded_excel = st.file_uploader("上传术语库 Excel（如 TextsAll-1230.xlsx）", type=["xlsx"])

input_text = None

if input_mode == "上传 TXT":
    uploaded_text = st.file_uploader("上传 input.txt", type=["txt"])
    if uploaded_text is not None:
        try:
            input_text = uploaded_text.read().decode("utf-8")
        except Exception as e:
            st.error(f"读取 TXT 失败：{e}")
            st.stop()

elif input_mode == "上传 Word（.docx）":
    uploaded_docx = st.file_uploader("上传 Word 文档（.docx）", type=["docx"])
    if uploaded_docx is not None:
        try:
            doc = Document(io.BytesIO(uploaded_docx.getvalue()))
            input_text = "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
        except Exception as e:
            st.error(f"读取 DOCX 失败：{e}")
            st.stop()

else:
    input_text = st.text_area(
        "在这里输入或粘贴文本",
        height=220,
        placeholder="把要查找的文本粘贴到这里…"
    )
    if input_text is not None:
        input_text = input_text.strip() or None

if input_text and uploaded_excel:

    # 读取 Excel
    try:
        df = load_excel_data(uploaded_excel)
    except Exception as e:
        st.error(f"读取 Excel 失败: {e}")
        st.stop()

    if df is None or df.empty:
        st.error("Excel 为空或读取失败")
        st.stop()

    st.success(f"Excel 加载成功，共 {len(df)} 行")

    # 列选择
    columns = df.columns.tolist()
    if "cn" in columns:
        default_cn = "cn"
    else:
        default_cn = columns[0] if columns else ""

    chinese_col = st.selectbox("中文列名", options=columns, index=columns.index(default_cn) if default_cn in columns else 0)

    # 默认目标语言列：优先使用 constants
    default_target = TARGET_LANG if TARGET_LANG in columns else (columns[1] if len(columns) > 1 else columns[0])
    target_col = st.selectbox("目标语言列名", options=columns, index=columns.index(default_target) if default_target in columns else 0)

    st.caption(f"当前默认语言：{TARGET_LANG_NAME}（{TARGET_LANG}），可在下拉框中修改目标列。")

    if st.button("开始翻译"):
        # 提取词语
        terms = extract_bracketed_terms(input_text)
        st.write(f"找到 {len(terms)} 个独特词语")

        results = []
        not_found = []

        for term in terms:
            trans = find_translation(term, df, chinese_col=chinese_col, target_lang_col=target_col)
            if trans:
                results.append(f"{term} = {trans}")
            else:
                not_found.append(term)

        # 展示结果
        st.subheader("翻译结果")
        if results:
            st.text("\n".join(results))
        else:
            st.info("没有找到任何翻译结果。")

        if not_found:
            st.subheader("未找到翻译的词语")
            st.text("\n".join(not_found))

        # 生成可下载文件
        output_lines = results[:]
        if not_found:
            output_lines.append("\n# 未找到翻译的词语:")
            output_lines += [f"# {t}" for t in not_found]

        st.download_button(
            "下载 output.txt",
            data="\n".join(output_lines),
            file_name="output.txt",
            mime="text/plain",
        )
else:
    st.info("请先提供文本内容并上传 Excel 文件。")

