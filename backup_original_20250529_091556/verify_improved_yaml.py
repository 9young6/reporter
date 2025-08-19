#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
优化版YAML验证工具

比较优化版YAML提取结果与原始DOCX文档内容，评估提取准确性
"""

import os
import sys
import yaml
import docx
import logging
from datetime import datetime
import re
from difflib import SequenceMatcher

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# 添加项目根目录到路径
script_dir = os.path.dirname(os.path.abspath(__file__))
if script_dir not in sys.path:
    sys.path.insert(0, script_dir)

def normalize_text(text):
    """规范化文本，处理特殊字符和格式"""
    if not text:
        return text
        
    # 特殊字符映射
    char_mapping = {
        '—': '-',  # 替换特殊破折号为标准破折号
        '－': '-',
        '（': '(',
        '）': ')',
        '；': ';',
        '，': ',',
        '。': '.',
        '"': '"',
        '"': '"',
        ''': "'",
        ''': "'",
        '：': ':',
    }
    
    # 应用字符映射
    for old, new in char_mapping.items():
        text = text.replace(old, new)
    
    # 规范化空白字符
    text = ' '.join(text.split())
    
    # 去除首尾空格
    return text.strip()

def extract_docx_content(docx_path):
    """提取DOCX文档内容"""
    logger.info(f"提取DOCX文档内容: {docx_path}")
    
    if not os.path.exists(docx_path):
        logger.error(f"文档不存在: {docx_path}")
        return None
    
    try:
        # 读取DOCX文档
        doc = docx.Document(docx_path)
        
        # 提取段落内容
        paragraphs = []
        for para in doc.paragraphs:
            if para.text.strip():
                # 规范化文本
                norm_text = normalize_text(para.text)
                if norm_text:
                    paragraphs.append(norm_text)
        
        # 提取表格内容
        tables = []
        for table in doc.tables:
            table_data = []
            for row in table.rows:
                row_data = []
                for cell in row.cells:
                    # 获取单元格中的文本
                    text = normalize_text(cell.text)
                    row_data.append(text)
                if any(cell for cell in row_data):  # 只添加非空行
                    table_data.append(row_data)
            if table_data:  # 只添加非空表格
                tables.append(table_data)
        
        # 提取标题内容
        titles = []
        title_patterns = [
            re.compile(r'^(\d+)[\.\s]+(.+)$'),  # 匹配 "1. 标题"
            re.compile(r'^(\d+\.\d+)[\.\s]+(.+)$'),  # 匹配 "1.1 标题"
            re.compile(r'^(\d+\.\d+\.\d+)[\.\s]+(.+)$'),  # 匹配 "1.1.1 标题"
        ]
        
        for para in doc.paragraphs:
            text = normalize_text(para.text)
            if not text:
                continue
                
            # 检查是否是标题行
            is_title = False
            
            # 检查是否有标题样式
            if para.style and para.style.name and para.style.name.startswith('Heading'):
                is_title = True
                titles.append(text)
            
            # 使用正则表达式匹配标题模式
            if not is_title:
                for pattern in title_patterns:
                    if pattern.match(text):
                        is_title = True
                        titles.append(text)
                        break
        
        return {
            'paragraphs': paragraphs,
            'tables': tables,
            'titles': titles,
            'total_paragraphs': len(paragraphs),
            'total_tables': len(tables),
            'total_titles': len(titles)
        }
    
    except Exception as e:
        logger.exception(f"提取DOCX内容时出错: {e}")
        return None

def load_yaml_content(yaml_path):
    """加载YAML文件内容"""
    logger.info(f"加载YAML文件内容: {yaml_path}")
    
    if not os.path.exists(yaml_path):
        logger.error(f"YAML文件不存在: {yaml_path}")
        return None
    
    try:
        with open(yaml_path, 'r', encoding='utf-8') as f:
            yaml_data = yaml.safe_load(f)
        
        return yaml_data
    
    except Exception as e:
        logger.exception(f"加载YAML文件时出错: {e}")
        return None

def extract_yaml_content(yaml_data):
    """从YAML数据中提取内容"""
    if not yaml_data or 'report_order' not in yaml_data:
        logger.error("YAML数据格式不正确，缺少report_order键")
        return None
    
    try:
        # 提取文本块
        text_blocks = []
        titles = []
        tables = []
        
        for item in yaml_data['report_order']:
            if isinstance(item, dict):
                # 检查是否是文本块
                if 'enable_polishing' in item and 'text' in item:
                    norm_text = normalize_text(item['text'])
                    text_blocks.append(norm_text)
                
                # 检查是否是标题 (检查&id格式)
                elif any(k.startswith('&') for k in item.keys()):
                    key = next((k for k in item.keys() if k.startswith('&')), None)
                    if key and 'type' in item[key] and item[key]['type'] == 'title':
                        title_item = item[key]
                        title_text = normalize_text(title_item.get('title', ''))
                        titles.append((title_item.get('level', 1), title_text))
                
                # 检查是否是表格
                elif 'type' in item and item['type'] == 'table':
                    tables.append(item)
            
            # 检查section中的文本
            elif isinstance(item, dict) and 'section' in item:
                for section_item in item['section']:
                    if isinstance(section_item, dict) and 'enable_polishing' in section_item and 'text' in section_item:
                        norm_text = normalize_text(section_item['text'])
                        text_blocks.append(norm_text)
        
        return {
            'text_blocks': text_blocks,
            'titles': titles,
            'tables': tables,
            'total_text_blocks': len(text_blocks),
            'total_titles': len(titles),
            'total_tables': len(tables)
        }
    
    except Exception as e:
        logger.exception(f"提取YAML内容时出错: {e}")
        return None

def text_similarity(text1, text2):
    """计算两个文本的相似度"""
    return SequenceMatcher(None, text1, text2).ratio()

def find_best_match(text, candidates, threshold=0.7):
    """查找最匹配的文本"""
    if not candidates:
        return None, 0
        
    best_match = None
    best_score = 0
    
    for candidate in candidates:
        score = text_similarity(text, candidate)
        if score > best_score:
            best_score = score
            best_match = candidate
    
    if best_score >= threshold:
        return best_match, best_score
    return None, best_score

def compare_content(docx_content, yaml_content):
    """比较DOCX内容和YAML内容"""
    if not docx_content or not yaml_content:
        logger.error("无法比较内容，DOCX或YAML内容为空")
        return None
    
    try:
        # 创建比较结果
        comparison = {
            'docx_paragraphs': docx_content['total_paragraphs'],
            'yaml_text_blocks': yaml_content['total_text_blocks'],
            'yaml_titles': len(yaml_content['titles']),
            'docx_tables': docx_content['total_tables'],
            'yaml_tables': len(yaml_content['tables']),
            'text_match_count': 0,
            'text_match_ratio': 0,
            'title_match_count': 0,
            'title_match_ratio': 0,
            'table_match_ratio': 0,
            'matched_text': [],
            'unmatched_text': [],
            'fuzzy_matched_text': []
        }
        
        # 比较文本块 - 精确匹配
        docx_text_set = set(docx_content['paragraphs'])
        yaml_text_set = set(yaml_content['text_blocks'])
        
        exact_matched_text = docx_text_set.intersection(yaml_text_set)
        comparison['matched_text'] = list(exact_matched_text)
        comparison['text_match_count'] += len(exact_matched_text)
        
        # 比较文本块 - 模糊匹配
        docx_remaining = docx_text_set - exact_matched_text
        yaml_remaining = yaml_text_set - exact_matched_text
        
        fuzzy_matched = []
        for docx_text in list(docx_remaining):
            best_match, score = find_best_match(docx_text, yaml_remaining)
            if best_match and score >= 0.7:  # 70%相似度阈值
                fuzzy_matched.append((docx_text, best_match, score))
                docx_remaining.remove(docx_text)
                yaml_remaining.remove(best_match)
        
        comparison['fuzzy_matched_text'] = fuzzy_matched
        comparison['text_match_count'] += len(fuzzy_matched)
        comparison['unmatched_text'] = list(docx_remaining)
        
        # 计算文本匹配率
        if docx_content['total_paragraphs'] > 0:
            comparison['text_match_ratio'] = (len(exact_matched_text) + len(fuzzy_matched)) / docx_content['total_paragraphs']
        
        # 比较标题
        docx_titles = set(docx_content['titles'])
        yaml_titles = set([title[1] for title in yaml_content['titles']])
        
        title_matches = docx_titles.intersection(yaml_titles)
        comparison['title_match_count'] = len(title_matches)
        
        if docx_content['total_titles'] > 0:
            comparison['title_match_ratio'] = len(title_matches) / docx_content['total_titles']
        
        # 表格比较更复杂，这里简化处理
        if docx_content['total_tables'] > 0:
            comparison['table_match_ratio'] = min(yaml_content['total_tables'] / docx_content['total_tables'], 1.0)
        elif yaml_content['total_tables'] == 0:
            comparison['table_match_ratio'] = 1.0  # 如果都没有表格，认为匹配
        
        # 计算总体匹配率
        comparison['overall_match_ratio'] = (
            comparison['text_match_ratio'] * 0.7 + 
            comparison['title_match_ratio'] * 0.2 +
            comparison['table_match_ratio'] * 0.1
        )
        
        return comparison
    
    except Exception as e:
        logger.exception(f"比较内容时出错: {e}")
        return None

def generate_comparison_report(comparison, output_path):
    """生成比较报告"""
    if not comparison:
        logger.error("无法生成比较报告，比较结果为空")
        return False
    
    try:
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write("# 优化版YAML提取验证报告\n\n")
            f.write(f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n")
            
            f.write("## 统计数据\n\n")
            f.write(f"- DOCX段落数量: {comparison['docx_paragraphs']}\n")
            f.write(f"- YAML文本块数量: {comparison['yaml_text_blocks']}\n")
            f.write(f"- YAML标题数量: {comparison['yaml_titles']}\n")
            f.write(f"- DOCX表格数量: {comparison['docx_tables']}\n")
            f.write(f"- YAML表格数量: {comparison['yaml_tables']}\n\n")
            
            f.write("## 匹配率\n\n")
            f.write(f"- 精确文本匹配数量: {len(comparison['matched_text'])}\n")
            f.write(f"- 模糊文本匹配数量: {len(comparison['fuzzy_matched_text'])}\n")
            f.write(f"- 总文本匹配数量: {comparison['text_match_count']}\n")
            f.write(f"- 文本匹配率: {comparison['text_match_ratio']:.2%}\n")
            f.write(f"- 标题匹配率: {comparison['title_match_ratio']:.2%}\n")
            f.write(f"- 表格匹配率: {comparison['table_match_ratio']:.2%}\n")
            f.write(f"- 总体匹配率: {comparison['overall_match_ratio']:.2%}\n\n")
            
            f.write("## 部分精确匹配文本示例\n\n")
            for text in comparison['matched_text'][:10]:  # 限制输出数量
                if len(text) > 100:
                    f.write(f"- {text[:100]}...\n")
                else:
                    f.write(f"- {text}\n")
            
            if len(comparison['matched_text']) > 10:
                f.write(f"... 还有 {len(comparison['matched_text']) - 10} 个未显示 ...\n\n")
            
            f.write("## 部分模糊匹配文本示例\n\n")
            for docx_text, yaml_text, score in comparison['fuzzy_matched_text'][:10]:
                f.write(f"- 相似度 {score:.2%}:\n")
                f.write(f"  原文: {docx_text[:100]}...\n")
                f.write(f"  提取: {yaml_text[:100]}...\n\n")
            
            if len(comparison['fuzzy_matched_text']) > 10:
                f.write(f"... 还有 {len(comparison['fuzzy_matched_text']) - 10} 个未显示 ...\n\n")
                
            f.write("## 部分未匹配文本示例\n\n")
            for text in comparison['unmatched_text'][:10]:  # 限制输出数量
                if len(text) > 100:
                    f.write(f"- {text[:100]}...\n")
                else:
                    f.write(f"- {text}\n")
            
            if len(comparison['unmatched_text']) > 10:
                f.write(f"... 还有 {len(comparison['unmatched_text']) - 10} 个未显示 ...\n")
        
        logger.info(f"比较报告已生成: {output_path}")
        return True
    
    except Exception as e:
        logger.exception(f"生成比较报告时出错: {e}")
        return False

def main():
    """主函数"""
    print("=" * 80)
    print("优化版YAML验证工具")
    print("=" * 80)
    print()
    
    # 文件路径
    docx_path = os.path.join(script_dir, "1-空间站应用有效载荷通用设计要求.docx")
    yaml_path = os.path.join(script_dir, "output", "空间站应用有效载荷通用设计要求_优化版.yaml")
    output_dir = os.path.join(script_dir, "output")
    os.makedirs(output_dir, exist_ok=True)
    
    # 检查文件是否存在
    if not os.path.exists(docx_path):
        print(f"❌ DOCX文件不存在: {docx_path}")
        return
    
    if not os.path.exists(yaml_path):
        print(f"❌ YAML文件不存在: {yaml_path}")
        return
    
    # 提取DOCX内容
    print("提取DOCX文档内容...")
    docx_content = extract_docx_content(docx_path)
    if not docx_content:
        print("❌ 提取DOCX内容失败")
        return
    
    # 加载YAML内容
    print("加载YAML文件内容...")
    yaml_data = load_yaml_content(yaml_path)
    if not yaml_data:
        print("❌ 加载YAML内容失败")
        return
    
    # 提取YAML内容
    print("提取YAML内容...")
    yaml_content = extract_yaml_content(yaml_data)
    if not yaml_content:
        print("❌ 提取YAML内容失败")
        return
    
    # 比较内容
    print("比较内容匹配度...")
    comparison = compare_content(docx_content, yaml_content)
    if not comparison:
        print("❌ 比较内容失败")
        return
    
    # 生成比较报告
    report_path = os.path.join(output_dir, "优化版YAML验证报告.md")
    print(f"生成比较报告: {report_path}")
    success = generate_comparison_report(comparison, report_path)
    
    if success:
        print(f"\n✅ 比较报告生成成功!")
        print(f"- 精确文本匹配数量: {len(comparison['matched_text'])}")
        print(f"- 模糊文本匹配数量: {len(comparison['fuzzy_matched_text'])}")
        print(f"- 总文本匹配数量: {comparison['text_match_count']}")
        print(f"- 文本匹配率: {comparison['text_match_ratio']:.2%}")
        print(f"- 标题匹配率: {comparison['title_match_ratio']:.2%}")
        print(f"- 表格匹配率: {comparison['table_match_ratio']:.2%}")
        print(f"- 总体匹配率: {comparison['overall_match_ratio']:.2%}")
        print(f"报告已保存到: {report_path}")
    else:
        print("\n❌ 比较报告生成失败!")
    
    print("=" * 80)

if __name__ == "__main__":
    main() 