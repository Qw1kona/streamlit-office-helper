#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
脚本功能：
1. 从 input.txt 中提取所有【】和「」内的独特词语
2. 在 TextsAll-1230.xlsx 中查找对应的翻译
3. 以"中文 = 翻译"格式输出到 output.txt
"""

import re
import pandas as pd
from collections import OrderedDict


TARGET_LANG = 'pt-PT'
TARGET_LANG_NAME = '葡萄牙语'


def extract_bracketed_terms(text):
    """从文本中提取所有【】和「」内的词语"""
    # 提取【】内的词语
    pattern1 = r'【([^】]+)】'
    matches1 = re.findall(pattern1, text)
    
    # 提取「」内的词语
    pattern2 = r'「([^」]+)」'
    matches2 = re.findall(pattern2, text)
    
    # 合并所有匹配结果
    all_matches = matches1 + matches2
    
    # 使用 OrderedDict 保持顺序并去重
    unique_terms = list(OrderedDict.fromkeys(all_matches))
    return unique_terms

def load_excel_data(excel_file):
    """加载 Excel 文件数据"""
    try:
        df = pd.read_excel(excel_file)
        return df
    except Exception as e:
        print(f"读取 Excel 文件时出错: {e}")
        return None

def find_single_term_translation(term, df, chinese_col='cn', target_lang_col='pt-PT'):
    """查找单个词语的翻译（精确匹配优先）"""
    if df is None:
        return None
    
    if chinese_col not in df.columns or target_lang_col not in df.columns:
        return None
    
    # 精确匹配（优先）
    exact_match = df[df[chinese_col] == term]
    if not exact_match.empty:
        translation = exact_match[target_lang_col].iloc[0]
        if pd.notna(translation):
            trans_str = str(translation).strip()
            if len(trans_str) < 200:
                return trans_str
    
    return None

def find_translation(term, df, chinese_col='cn', target_lang_col='pt-PT'):
    """在 Excel 中查找词语的翻译，支持拆分组合"""
    if df is None:
        return None
    
    # 在中文列中查找匹配的词语
    if chinese_col not in df.columns:
        print(f"错误: 找不到列 '{chinese_col}'")
        return None
    
    if target_lang_col not in df.columns:
        print(f"错误: 找不到目标语言列 '{target_lang_col}'")
        return None
    
    # 精确匹配（优先）
    exact_match = df[df[chinese_col] == term]
    if not exact_match.empty:
        translation = exact_match[target_lang_col].iloc[0]
        if pd.notna(translation):
            trans_str = str(translation).strip()
            # 过滤掉过长的翻译（可能是误匹配）
            if len(trans_str) < 200:  # 限制翻译长度
                return trans_str
    
    # 模糊匹配（包含关系，但只匹配较短的文本）
    contains_match = df[df[chinese_col].astype(str).str.contains(term, na=False, regex=False)]
    if not contains_match.empty:
        # 优先选择长度相近的匹配
        for idx, row in contains_match.iterrows():
            cn_text = str(row[chinese_col]).strip()
            # 如果中文文本长度与搜索词相近，更可能是正确匹配
            if abs(len(cn_text) - len(term)) <= 5 or cn_text == term:
                translation = row[target_lang_col]
                if pd.notna(translation):
                    trans_str = str(translation).strip()
                    # 过滤掉过长的翻译
                    if len(trans_str) < 200:
                        return trans_str
        
        # 如果没有找到合适的，使用第一个匹配
        translation = contains_match[target_lang_col].iloc[0]
        if pd.notna(translation):
            trans_str = str(translation).strip()
            if len(trans_str) < 200:
                return trans_str
    
    # 如果完整匹配失败，尝试拆分组合翻译
    # 首先按 "·" 分割
    if '·' in term:
        parts = [p.strip() for p in term.split('·') if p.strip()]
        translated_parts = []
        
        for part in parts:
            trans = None
            # 先尝试精确匹配这个部分
            trans = find_single_term_translation(part, df, chinese_col, target_lang_col)
            
            # 如果精确匹配失败，尝试模糊匹配（长度相近的）
            if not trans:
                part_match = df[df[chinese_col].astype(str).str.contains(part, na=False, regex=False)]
                if not part_match.empty:
                    for idx, row in part_match.iterrows():
                        cn_text = str(row[chinese_col]).strip()
                        # 优先选择长度相近的匹配
                        if abs(len(cn_text) - len(part)) <= 3 or cn_text == part:
                            translation = row[target_lang_col]
                            if pd.notna(translation):
                                trans_str = str(translation).strip()
                                if len(trans_str) < 200:
                                    trans = trans_str
                                    break
            
            # 如果还是找不到，尝试查找部分中的子词
            # 例如 "精英人形" 找不到时，尝试找 "人形"
            if not trans and len(part) > 2:
                # 尝试从右到左查找子词（常见词汇通常在后面）
                for i in range(len(part) - 1, 0, -1):
                    subword = part[i:]
                    sub_trans = find_single_term_translation(subword, df, chinese_col, target_lang_col)
                    if sub_trans:
                        trans = sub_trans
                        break
                    # 也尝试模糊匹配子词
                    if not sub_trans:
                        sub_match = df[df[chinese_col].astype(str).str.contains(subword, na=False, regex=False)]
                        if not sub_match.empty:
                            for idx, row in sub_match.iterrows():
                                cn_text = str(row[chinese_col]).strip()
                                if abs(len(cn_text) - len(subword)) <= 2 or cn_text == subword:
                                    translation = row[target_lang_col]
                                    if pd.notna(translation):
                                        trans_str = str(translation).strip()
                                        if len(trans_str) < 200:
                                            trans = trans_str
                                            break
                            if trans:
                                break
            
            if trans:
                translated_parts.append(trans)
        
        # 如果所有部分都找到了翻译，组合它们
        if len(translated_parts) == len(parts) and len(translated_parts) > 0:
            return ' · '.join(translated_parts)
    
    return None

def main():
    # 读取 input.txt
    print("正在读取 input.txt...")
    try:
        with open('input.txt', 'r', encoding='utf-8') as f:
            input_text = f.read()
    except Exception as e:
        print(f"读取 input.txt 时出错: {e}")
        return
    
    # 提取【】和「」内的独特词语
    print("正在提取【】和「」内的词语...")
    terms = extract_bracketed_terms(input_text)
    print(f"找到 {len(terms)} 个独特的词语")
    
    # 加载 Excel 文件
    print("正在加载 Excel 文件...")
    df = load_excel_data('TextsAll-1230.xlsx')
    if df is None:
        return
    
    print(f"Excel 文件已加载，共 {len(df)} 行")
    print(f"列名: {df.columns.tolist()}")
    
    # 选择目标语言
    target_lang = TARGET_LANG
    lang_name = TARGET_LANG_NAME
    print(f"使用中文列: 'cn', 目标语言列: '{target_lang}' ({lang_name})\n")
    
    # 查找翻译
    print("正在查找翻译...")
    results = []
    found_count = 0
    not_found_terms = []
    
    for term in terms:
        translation = find_translation(term, df, chinese_col='cn', target_lang_col=target_lang)
        if translation:
            results.append(f"{term} = {translation}")
            found_count += 1
            print(f"✓ 找到: {term} = {translation}")
        else:
            not_found_terms.append(term)
            print(f"✗ 未找到: {term}")
    
    # 输出结果到 output.txt
    print(f"\n正在写入 output.txt...")
    print(f"找到翻译: {found_count}/{len(terms)}")
    
    with open('output.txt', 'w', encoding='utf-8') as f:
        for result in results:
            f.write(result + '\n')
        
        # 如果有没有找到的词语，也记录下来
        if not_found_terms:
            f.write('\n# 未找到翻译的词语:\n')
            for term in not_found_terms:
                f.write(f"# {term}\n")
    
    print(f"结果已保存到 output.txt")
    if not_found_terms:
        print(f"\n注意: 有 {len(not_found_terms)} 个词语未找到翻译")

if __name__ == '__main__':
    main()

