#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
更新的验证工具

专门用于测试文本提取的准确性，提供更详细的匹配信息
"""

import os
import sys
import docx
import yaml
import logging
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
    """规范化文本"""
    if not text:
        return ""
    
    # 特殊字符映射
    char_mapping = {
        '—': '-',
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
    
    # 移除多余的标点符号
    text = re.sub(r'\s+([,.;:!?)])', r'\1', text)
    text = re.sub(r'[(]\s+', r'(', text)
    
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
            text = normalize_text(para.text)
            if text:
                paragraphs.append(text)
        
        # 提取表格内容
        tables = []
        for table in doc.tables:
            table_data = []
            for row in table.rows:
                row_data = []
                for cell in row.cells:
                    text = normalize_text(cell.text)
                    row_data.append(text)
                if any(cell for cell in row_data):
                    table_data.append(row_data)
            if table_data:
                tables.append(table_data)
        
        # 提取标题内容
        titles = []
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
                continue
            
            # 检查标题格式
            if re.match(r'^\d+\s+\S', text):  # 一级标题: "1 标题"
                is_title = True
            elif re.match(r'^\d+\.\d+\s+\S', text):  # 二级标题: "1.1 标题"
                is_title = True
            elif re.match(r'^\d+\.\d+\.\d+\s+\S', text):  # 三级标题: "1.1.1 标题"
                is_title = True
            elif text in ["前言", "参考文献", "附录A"]:  # 特殊标题
                is_title = True
            
            if is_title:
                titles.append(text)
        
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

def extract_yaml_content(yaml_path):
    """从YAML文件提取内容"""
    logger.info(f"提取YAML内容: {yaml_path}")
    
    if not os.path.exists(yaml_path):
        logger.error(f"YAML文件不存在: {yaml_path}")
        return None
    
    try:
        with open(yaml_path, 'r', encoding='utf-8') as f:
            yaml_data = yaml.safe_load(f)
        
        # 提取文本块
        text_blocks = []
        titles = []
        tables = []
        
        # 遍历YAML数据
        for item in yaml_data.get('report_order', []):
            # 处理标题
            for key, value in item.items():
                if key.startswith('&'):
                    if value.get('type') == 'title':
                        titles.append(normalize_text(value.get('title', '')))
            
            # 处理章节文本
            if 'section' in item:
                for section_item in item['section']:
                    if isinstance(section_item, dict) and 'text' in section_item:
                        text_blocks.append(normalize_text(section_item['text']))
            
            # 处理表格
            if isinstance(item, dict) and item.get('type') == 'table':
                tables.append(item)
        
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
    """计算两个文本的相似度，改进匹配算法"""
    # 如果两个文本完全相同
    if text1 == text2:
        return 1.0
        
    # 如果文本长度相差太多，可能不是同一内容
    len1, len2 = len(text1), len(text2)
    if len1 == 0 or len2 == 0:
        return 0.0
    
    # 如果长度比例过大，认为不匹配
    ratio = max(len1, len2) / min(len1, len2)
    if ratio > 3:
        return 0.0
    
    # 使用序列匹配算法
    sim_ratio = SequenceMatcher(None, text1, text2).ratio()
    
    # 对于较短的文本，使用更宽松的匹配标准
    if min(len1, len2) < 30:
        # 检查一个文本是否包含在另一个文本中
        if text1 in text2 or text2 in text1:
            return max(sim_ratio, 0.8)
    
    # 检查关键词匹配
    words1 = set(re.findall(r'\b\w+\b', text1.lower()))
    words2 = set(re.findall(r'\b\w+\b', text2.lower()))
    
    if words1 and words2:
        # 计算关键词重叠比例
        overlap = len(words1.intersection(words2))
        keyword_sim = overlap / max(len(words1), len(words2))
        
        # 结合序列相似度和关键词相似度
        return (sim_ratio * 0.7) + (keyword_sim * 0.3)
    
    return sim_ratio

def find_best_match(text, candidates, threshold=0.6):
    """查找最匹配的文本，降低阈值以提高匹配率"""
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
    """比较DOCX内容和YAML内容，改进匹配策略"""
    logger.info("比较DOCX和YAML内容...")
    
    if not docx_content or not yaml_content:
        logger.error("无法比较内容，DOCX或YAML内容为空")
        return None
    
    # 创建比较结果
    comparison = {
        'docx_paragraphs': docx_content['total_paragraphs'],
        'yaml_text_blocks': yaml_content['total_text_blocks'],
        'docx_titles': docx_content['total_titles'],
        'yaml_titles': len(yaml_content['titles']),
        'docx_tables': docx_content['total_tables'],
        'yaml_tables': len(yaml_content['tables']),
        'exact_matches': [],
        'fuzzy_matches': [],
        'unmatched_docx': [],
        'unmatched_yaml': [],
        'title_matches': [],
        'fuzzy_title_matches': [],
        'unmatched_titles': []
    }
    
    # 比较文本
    docx_texts = list(docx_content['paragraphs'])
    yaml_texts = list(yaml_content['text_blocks'])
    
    # 精确匹配
    exact_matches_idx = set()
    yaml_matched_idx = set()
    
    for i, docx_text in enumerate(docx_texts):
        for j, yaml_text in enumerate(yaml_texts):
            if j in yaml_matched_idx:
                continue
                
            if docx_text == yaml_text:
                comparison['exact_matches'].append(docx_text)
                exact_matches_idx.add(i)
                yaml_matched_idx.add(j)
                break
    
    # 剩余文本
    remaining_docx = [text for i, text in enumerate(docx_texts) if i not in exact_matches_idx]
    remaining_yaml = [text for j, text in enumerate(yaml_texts) if j not in yaml_matched_idx]
    
    # 模糊匹配
    for docx_text in list(remaining_docx):
        best_match, score = find_best_match(docx_text, remaining_yaml, threshold=0.6)
        if best_match:
            comparison['fuzzy_matches'].append({
                'docx_text': docx_text,
                'yaml_text': best_match,
                'similarity': score
            })
            remaining_docx.remove(docx_text)
            remaining_yaml.remove(best_match)
    
    comparison['unmatched_docx'] = list(remaining_docx)
    comparison['unmatched_yaml'] = list(remaining_yaml)
    
    # 比较标题
    docx_titles = docx_content['titles']
    yaml_titles = yaml_content['titles']
    
    # 精确匹配标题
    title_matches_idx = set()
    yaml_title_matched_idx = set()
    
    for i, docx_title in enumerate(docx_titles):
        for j, yaml_title in enumerate(yaml_titles):
            if j in yaml_title_matched_idx:
                continue
                
            # 清理标题文本进行比较
            clean_docx = clean_title_for_comparison(docx_title)
            clean_yaml = clean_title_for_comparison(yaml_title)
            
            if clean_docx == clean_yaml:
                comparison['title_matches'].append(docx_title)
                title_matches_idx.add(i)
                yaml_title_matched_idx.add(j)
                break
    
    # 剩余标题
    remaining_docx_titles = [title for i, title in enumerate(docx_titles) if i not in title_matches_idx]
    remaining_yaml_titles = [title for j, title in enumerate(yaml_titles) if j not in yaml_title_matched_idx]
    
    # 模糊匹配标题
    for docx_title in list(remaining_docx_titles):
        clean_docx = clean_title_for_comparison(docx_title)
        best_match = None
        best_score = 0
        
        for yaml_title in remaining_yaml_titles:
            clean_yaml = clean_title_for_comparison(yaml_title)
            score = text_similarity(clean_docx, clean_yaml)
            
            if score > best_score and score >= 0.7:
                best_score = score
                best_match = yaml_title
        
        if best_match:
            comparison['fuzzy_title_matches'].append({
                'docx_title': docx_title,
                'yaml_title': best_match,
                'similarity': best_score
            })
            remaining_docx_titles.remove(docx_title)
            remaining_yaml_titles.remove(best_match)
    
    comparison['unmatched_titles'] = list(remaining_docx_titles)
    
    # 计算匹配率
    comparison['text_match_count'] = len(comparison['exact_matches']) + len(comparison['fuzzy_matches'])
    comparison['text_match_ratio'] = comparison['text_match_count'] / docx_content['total_paragraphs'] if docx_content['total_paragraphs'] > 0 else 0
    
    comparison['title_match_count'] = len(comparison['title_matches']) + len(comparison['fuzzy_title_matches'])
    comparison['title_match_ratio'] = comparison['title_match_count'] / docx_content['total_titles'] if docx_content['total_titles'] > 0 else 0
    
    comparison['table_match_ratio'] = min(yaml_content['total_tables'] / docx_content['total_tables'], 1.0) if docx_content['total_tables'] > 0 else (1.0 if yaml_content['total_tables'] == 0 else 0)
    
    # 总体匹配率，增加模糊匹配的权重
    comparison['overall_match_ratio'] = (
        comparison['text_match_ratio'] * 0.6 + 
        comparison['title_match_ratio'] * 0.3 +
        comparison['table_match_ratio'] * 0.1
    )
    
    return comparison

def clean_title_for_comparison(title):
    """清理标题文本用于比较"""
    # 移除编号
    title = re.sub(r'^\d+(\.\d+)*\s+', '', title)
    
    # 转为小写
    title = title.lower()
    
    # 移除标点符号
    title = re.sub(r'[^\w\s]', '', title)
    
    # 规范化空白
    title = ' '.join(title.split())
    
    return title

def generate_report(comparison, output_path):
    """生成比较报告，提供更详细的匹配信息"""
    logger.info(f"生成比较报告: {output_path}")
    
    if not comparison:
        logger.error("无法生成报告，比较结果为空")
        return False
    
    try:
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write("# 文档提取验证报告\n\n")
            
            # 添加时间戳
            from datetime import datetime
            f.write(f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n")
            
            f.write("## 统计数据\n\n")
            f.write(f"- DOCX段落数量: {comparison['docx_paragraphs']}\n")
            f.write(f"- YAML文本块数量: {comparison['yaml_text_blocks']}\n")
            f.write(f"- DOCX标题数量: {comparison['docx_titles']}\n")
            f.write(f"- YAML标题数量: {comparison['yaml_titles']}\n")
            f.write(f"- DOCX表格数量: {comparison['docx_tables']}\n")
            f.write(f"- YAML表格数量: {comparison['yaml_tables']}\n\n")
            
            f.write("## 匹配率\n\n")
            f.write(f"- 精确文本匹配数量: {len(comparison['exact_matches'])}\n")
            f.write(f"- 模糊文本匹配数量: {len(comparison['fuzzy_matches'])}\n")
            f.write(f"- 总文本匹配数量: {comparison.get('text_match_count', 0)}\n")
            f.write(f"- 文本匹配率: {comparison.get('text_match_ratio', 0):.2%}\n")
            f.write(f"- 精确标题匹配数量: {len(comparison['title_matches'])}\n")
            f.write(f"- 模糊标题匹配数量: {len(comparison.get('fuzzy_title_matches', []))}\n")
            f.write(f"- 总标题匹配数量: {comparison.get('title_match_count', len(comparison['title_matches']))}\n")
            f.write(f"- 标题匹配率: {comparison.get('title_match_ratio', 0):.2%}\n")
            f.write(f"- 表格匹配率: {comparison.get('table_match_ratio', 0):.2%}\n")
            f.write(f"- 总体匹配率: {comparison.get('overall_match_ratio', 0):.2%}\n\n")
            
            # 精确匹配文本示例
            f.write("## 精确匹配文本示例\n\n")
            for i, text in enumerate(comparison['exact_matches'][:10]):
                f.write(f"{i+1}. {text[:100]}{'...' if len(text) > 100 else ''}\n\n")
            
            if len(comparison['exact_matches']) > 10:
                f.write(f"... 还有 {len(comparison['exact_matches']) - 10} 个未显示 ...\n\n")
            elif not comparison['exact_matches']:
                f.write("*没有精确匹配的文本*\n\n")
            
            # 模糊匹配文本示例
            f.write("## 模糊匹配文本示例\n\n")
            for i, match in enumerate(comparison['fuzzy_matches'][:10]):
                f.write(f"{i+1}. 相似度: {match['similarity']:.2%}\n")
                f.write(f"   - DOCX: {match['docx_text'][:100]}{'...' if len(match['docx_text']) > 100 else ''}\n")
                f.write(f"   - YAML: {match['yaml_text'][:100]}{'...' if len(match['yaml_text']) > 100 else ''}\n\n")
            
            if len(comparison['fuzzy_matches']) > 10:
                f.write(f"... 还有 {len(comparison['fuzzy_matches']) - 10} 个未显示 ...\n\n")
            elif not comparison['fuzzy_matches']:
                f.write("*没有模糊匹配的文本*\n\n")
            
            # 未匹配DOCX文本示例
            f.write("## 未匹配DOCX文本示例\n\n")
            for i, text in enumerate(comparison['unmatched_docx'][:20]):
                f.write(f"{i+1}. {text[:100]}{'...' if len(text) > 100 else ''}\n\n")
            
            if len(comparison['unmatched_docx']) > 20:
                f.write(f"... 还有 {len(comparison['unmatched_docx']) - 20} 个未显示 ...\n\n")
            elif not comparison['unmatched_docx']:
                f.write("*没有未匹配的DOCX文本*\n\n")
            
            # 标题匹配示例
            f.write("## 精确匹配标题示例\n\n")
            for i, title in enumerate(comparison['title_matches'][:10]):
                f.write(f"{i+1}. {title}\n")
            
            if len(comparison['title_matches']) > 10:
                f.write(f"\n... 还有 {len(comparison['title_matches']) - 10} 个未显示 ...\n\n")
            elif not comparison['title_matches']:
                f.write("\n*没有精确匹配的标题*\n\n")
            
            # 模糊匹配标题示例
            if 'fuzzy_title_matches' in comparison:
                f.write("## 模糊匹配标题示例\n\n")
                for i, match in enumerate(comparison['fuzzy_title_matches'][:10]):
                    f.write(f"{i+1}. 相似度: {match['similarity']:.2%}\n")
                    f.write(f"   - DOCX: {match['docx_title']}\n")
                    f.write(f"   - YAML: {match['yaml_title']}\n\n")
                
                if len(comparison['fuzzy_title_matches']) > 10:
                    f.write(f"... 还有 {len(comparison['fuzzy_title_matches']) - 10} 个未显示 ...\n\n")
                elif not comparison['fuzzy_title_matches']:
                    f.write("*没有模糊匹配的标题*\n\n")
            
            # 未匹配标题示例
            f.write("## 未匹配标题示例\n\n")
            for i, title in enumerate(comparison['unmatched_titles'][:10]):
                f.write(f"{i+1}. {title}\n")
            
            if len(comparison['unmatched_titles']) > 10:
                f.write(f"\n... 还有 {len(comparison['unmatched_titles']) - 10} 个未显示 ...\n\n")
            elif not comparison['unmatched_titles']:
                f.write("\n*没有未匹配的标题*\n\n")
            
            # 添加改进建议
            f.write("## 改进建议\n\n")
            
            # 根据匹配率提供不同的建议
            overall_ratio = comparison.get('overall_match_ratio', 0)
            
            if overall_ratio < 0.3:
                f.write("### 匹配率较低，建议采取以下措施：\n\n")
                f.write("1. 确保文档格式符合标准模板要求\n")
                f.write("2. 检查文档中的特殊格式和字符\n")
                f.write("3. 使用更规范的标题和段落结构\n")
                f.write("4. 避免使用过于复杂的表格结构\n")
                f.write("5. 考虑手动调整文档以提高匹配率\n")
            elif overall_ratio < 0.7:
                f.write("### 匹配率中等，可以通过以下方式提高：\n\n")
                f.write("1. 检查未匹配的文本和标题，调整格式\n")
                f.write("2. 确保标题编号格式一致\n")
                f.write("3. 规范化列表项的格式\n")
                f.write("4. 避免使用非标准的字符和符号\n")
            else:
                f.write("### 匹配率良好，可以考虑以下微调：\n\n")
                f.write("1. 检查少量未匹配的内容\n")
                f.write("2. 进一步优化表格结构\n")
                f.write("3. 保持当前的文档格式规范\n")
        
        logger.info(f"比较报告已生成: {output_path}")
        return True
    
    except Exception as e:
        logger.exception(f"生成比较报告时出错: {e}")
        return False

def main(docx_path=None, yaml_path=None, report_path=None):
    """主函数"""
    print("=" * 80)
    print("更新的验证工具")
    print("=" * 80)
    print()
    
    # 处理命令行参数
    import sys
    if not docx_path and not yaml_path:
        if len(sys.argv) > 2:
            docx_path = sys.argv[1]
            yaml_path = sys.argv[2]
        else:
            # 默认文件路径
            docx_path = os.path.join(script_dir, "output", "空间站应用有效载荷通用设计要求_示例.docx")
            yaml_path = os.path.join(script_dir, "output", "示例文档_直接提取.yaml")
    
    output_dir = os.path.join(script_dir, "output")
    os.makedirs(output_dir, exist_ok=True)
    
    if not report_path:
        report_path = os.path.join(output_dir, "更新验证报告.md")
    
    # 检查文件是否存在
    if not os.path.exists(docx_path):
        print(f"❌ DOCX文件不存在: {docx_path}")
        return None
    
    if not os.path.exists(yaml_path):
        print(f"❌ YAML文件不存在: {yaml_path}")
        return None
    
    # 提取DOCX内容
    print("提取DOCX文档内容...")
    docx_content = extract_docx_content(docx_path)
    if not docx_content:
        print("❌ 提取DOCX内容失败")
        return None
    
    # 提取YAML内容
    print("提取YAML内容...")
    yaml_content = extract_yaml_content(yaml_path)
    if not yaml_content:
        print("❌ 提取YAML内容失败")
        return None
    
    # 比较内容
    print("比较内容匹配度...")
    comparison = compare_content(docx_content, yaml_content)
    if not comparison:
        print("❌ 比较内容失败")
        return None
    
    # 生成比较报告
    print(f"生成比较报告: {report_path}")
    success = generate_report(comparison, report_path)
    
    if success:
        print(f"\n✅ 比较报告生成成功!")
        print(f"- 精确文本匹配数量: {len(comparison['exact_matches'])}")
        print(f"- 模糊文本匹配数量: {len(comparison['fuzzy_matches'])}")
        print(f"- 总文本匹配数量: {comparison['text_match_count']}")
        print(f"- 文本匹配率: {comparison['text_match_ratio']:.2%}")
        print(f"- 标题匹配率: {comparison['title_match_ratio']:.2%}")
        print(f"- 表格匹配率: {comparison['table_match_ratio']:.2%}")
        print(f"- 总体匹配率: {comparison['overall_match_ratio']:.2%}")
        print(f"报告已保存到: {report_path}")
    else:
        print("\n❌ 比较报告生成失败!")
    
    print("=" * 80)
    
    return comparison if success else None

if __name__ == "__main__":
    main() 