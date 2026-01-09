# 📄 Streamlit Office Helper

一个基于 **Streamlit** 的轻量级文本处理工具，支持从文本中提取关键词，并结合 Excel 术语库进行自动匹配与翻译，适用于日常办公、翻译辅助和文本整理场景。

---

## ✨ 功能简介

- ✅ 支持多种文本输入方式  
  - 上传 TXT 文件  
  - 上传 Word 文档（`.docx`）  
  - 直接在网页中输入或粘贴文本  

- ✅ 支持上传 Excel 术语库（`.xlsx`）  
- ✅ 从文本中提取关键词并在术语库中查找对应翻译  
- ✅ 清晰展示匹配结果与未匹配词汇  
- ✅ 基于 Streamlit，可直接网页使用，无需本地环境配置

---

## 🗂 项目结构

.
├── app.py # Streamlit 主程序
├── text_output.py # 文本处理与查找逻辑
├── requirements.txt # 依赖列表
├── .gitignore # Git 忽略文件
└── README.md # 项目说明

---

> 以下文件不会上传到 GitHub（已加入 `.gitignore`）：
> - `venv/`
> - `input.txt` （本地测试input）
> - `output.txt` （output）
> - `TextsAll-1230.xlsx` （本地测试术语表）

---

## 🚀 在线使用（推荐）

本项目已适配 **Streamlit Community Cloud**，可直接在线使用：

1. 打开部署后的 Streamlit 页面  
2. 选择文本输入方式（TXT / Word / 直接输入）  
3. 上传 Excel 术语库  
4. 查看自动生成的匹配结果  

---

## 🧑‍💻 本地运行（可选）

### 1️⃣ 创建并激活虚拟环境（Python 3.11）

```bash
python3.11 -m venv venv
source venv/bin/activate