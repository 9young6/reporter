#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
YAML提取验证工具

比较YAML提取结果与原始DOCX文档内容，评估提取准确性
"""

import os
import sys
import yaml
import docx
import logging
from datetime import datetime
import pandas as pd

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# 添加项目根目录到路径
script_dir = os.path.dirname(os.path.abspath(__file__))
if script_dir not in sys.path:
    sys.path.insert(0, script_dir)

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
                paragraphs.append(para.text.strip())
        
        # 提取表格内容
        tables = []
        for table in doc.tables:
            table_data = []
            for row in table.rows:
                row_data = []
                for cell in row.cells:
                    # 获取单元格中的文本
                    text = cell.text.strip()
                    row_data.append(text)
                if any(cell for cell in row_data):  # 只添加非空行
                    table_data.append(row_data)
            if table_data:  # 只添加非空表格
                tables.append(table_data)
        
        # 提取标题结构
        headings = []
        for para in doc.paragraphs:
            if para.style.name.startswith('Heading') and para.text.strip():
                level = int(para.style.name.replace('Heading ', ''))
                headings.append((level, para.text.strip()))
        
        return {
            'paragraphs': paragraphs,
            'tables': tables,
            'headings': headings,
            'total_paragraphs': len(paragraphs),
            'total_tables': len(tables),
            'total_headings': len(headings)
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
                if 'enable_polishing' in item and 'text' in item:
                    text_blocks.append(item['text'])
                elif 'type' in item and item['type'] == 'title' and 'title' in item:
                    titles.append((item.get('level', 1), item['title']))
                elif 'type' in item and item['type'] == 'table':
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
            'docx_headings': docx_content['total_headings'],
            'yaml_titles': len(yaml_content['titles']),
            'docx_tables': docx_content['total_tables'],
            'yaml_tables': yaml_content['total_tables'],
            'text_match_ratio': 0,
            'title_match_ratio': 0,
            'table_match_ratio': 0,
            'matched_text': [],
            'unmatched_text': [],
            'matched_titles': [],
            'unmatched_titles': []
        }
        
        # 比较文本块
        docx_text_set = set(docx_content['paragraphs'])
        yaml_text_set = set(yaml_content['text_blocks'])
        
        matched_text = docx_text_set.intersection(yaml_text_set)
        comparison['matched_text'] = list(matched_text)
        comparison['unmatched_text'] = list(docx_text_set - yaml_text_set)
        
        if docx_text_set:
            comparison['text_match_ratio'] = len(matched_text) / len(docx_text_set)
        
        # 比较标题
        docx_titles = set([(h[0], h[1]) for h in docx_content['headings']])
        yaml_titles = set([(t[0], t[1]) for t in yaml_content['titles']])
        
        matched_titles = docx_titles.intersection(yaml_titles)
        comparison['matched_titles'] = list(matched_titles)
        comparison['unmatched_titles'] = list(docx_titles - yaml_titles)
        
        if docx_titles:
            comparison['title_match_ratio'] = len(matched_titles) / len(docx_titles)
        
        # 表格比较更复杂，这里简化处理
        if docx_content['total_tables'] > 0:
            comparison['table_match_ratio'] = yaml_content['total_tables'] / docx_content['total_tables']
        elif yaml_content['total_tables'] == 0:
            comparison['table_match_ratio'] = 1.0  # 如果都没有表格，认为匹配
        
        # 计算总体匹配率
        comparison['overall_match_ratio'] = (
            comparison['text_match_ratio'] * 0.5 + 
            comparison['title_match_ratio'] * 0.3 + 
            comparison['table_match_ratio'] * 0.2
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
            f.write("# YAML提取验证报告\n\n")
            f.write(f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n")
            
            f.write("## 统计数据\n\n")
            f.write(f"- DOCX段落数量: {comparison['docx_paragraphs']}\n")
            f.write(f"- YAML文本块数量: {comparison['yaml_text_blocks']}\n")
            f.write(f"- DOCX标题数量: {comparison['docx_headings']}\n")
            f.write(f"- YAML标题数量: {comparison['yaml_titles']}\n")
            f.write(f"- DOCX表格数量: {comparison['docx_tables']}\n")
            f.write(f"- YAML表格数量: {comparison['yaml_tables']}\n\n")
            
            f.write("## 匹配率\n\n")
            f.write(f"- 文本匹配率: {comparison['text_match_ratio']:.2%}\n")
            f.write(f"- 标题匹配率: {comparison['title_match_ratio']:.2%}\n")
            f.write(f"- 表格匹配率: {comparison['table_match_ratio']:.2%}\n")
            f.write(f"- 总体匹配率: {comparison['overall_match_ratio']:.2%}\n\n")
            
            f.write("## 未匹配标题\n\n")
            for title in comparison['unmatched_titles'][:20]:  # 限制输出数量
                f.write(f"- 级别{title[0]}: {title[1]}\n")
            
            if len(comparison['unmatched_titles']) > 20:
                f.write(f"... 还有 {len(comparison['unmatched_titles']) - 20} 个未显示 ...\n")
            
            f.write("\n## 部分未匹配文本\n\n")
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

def create_docx_template():
    """创建DOCX模板文件"""
    template_path = os.path.join(script_dir, "templates", "report_template.docx")
    os.makedirs(os.path.dirname(template_path), exist_ok=True)
    
    try:
        # 创建新文档
        doc = docx.Document()
        
        # 添加标题
        doc.add_heading('空间站应用有效载荷通用设计要求', 0)
        
        # 添加元数据部分
        doc.add_heading('文档元数据', 1)
        table = doc.add_table(rows=4, cols=2)
        table.style = 'Table Grid'
        
        # 填充元数据表格
        cells = table.rows[0].cells
        cells[0].text = '标题'
        cells[1].text = '空间站应用有效载荷通用设计要求'
        
        cells = table.rows[1].cells
        cells[0].text = '文档编号'
        cells[1].text = 'GB/T 42044—2022'
        
        cells = table.rows[2].cells
        cells[0].text = '发布日期'
        cells[1].text = '{{ publish_date }}'
        
        cells = table.rows[3].cells
        cells[0].text = '实施日期'
        cells[1].text = '{{ implementation_date }}'
        
        # 添加章节结构
        doc.add_heading('前言', 1)
        doc.add_paragraph('{{ 前言内容 }}')
        
        doc.add_heading('1. 范围', 1)
        doc.add_paragraph('{{ 范围内容 }}')
        
        doc.add_heading('2. 规范性引用文件', 1)
        doc.add_paragraph('{{ 规范性引用文件内容 }}')
        
        doc.add_heading('3. 术语和定义', 1)
        doc.add_paragraph('{{ 术语和定义内容 }}')
        
        doc.add_heading('4. 有效载荷分类', 1)
        doc.add_paragraph('{{ 有效载荷分类内容 }}')
        
        # 添加子章节示例
        doc.add_heading('4.1 舱内载荷', 2)
        doc.add_paragraph('{{ 舱内载荷内容 }}')
        
        doc.add_heading('4.2 舱外载荷', 2)
        doc.add_paragraph('{{ 舱外载荷内容 }}')
        
        # 添加表格示例
        doc.add_heading('舱内载荷规格表', 2)
        table = doc.add_table(rows=4, cols=4)
        table.style = 'Table Grid'
        
        # 表头
        header_cells = table.rows[0].cells
        header_cells[0].text = '载荷类型'
        header_cells[1].text = '规格'
        header_cells[2].text = '尺寸(mm)'
        header_cells[3].text = '质量(kg)'
        
        # 表格内容
        row = table.rows[1].cells
        row[0].text = 'SPU'
        row[1].text = '1倍单元'
        row[2].text = '{{ 尺寸1 }}'
        row[3].text = '{{ 质量1 }}'
        
        row = table.rows[2].cells
        row[0].text = 'SPU'
        row[1].text = '2倍单元'
        row[2].text = '{{ 尺寸2 }}'
        row[3].text = '{{ 质量2 }}'
        
        row = table.rows[3].cells
        row[0].text = 'SPU'
        row[1].text = '4倍单元'
        row[2].text = '{{ 尺寸3 }}'
        row[3].text = '{{ 质量3 }}'
        
        # 添加更多章节
        doc.add_heading('5. 设计依据', 1)
        doc.add_paragraph('{{ 设计依据内容 }}')
        
        doc.add_heading('6. 设计原则', 1)
        doc.add_paragraph('{{ 设计原则内容 }}')
        
        doc.add_heading('7. 机械设计要求', 1)
        doc.add_paragraph('{{ 机械设计要求内容 }}')
        
        # 添加指导说明
        doc.add_heading('模板使用说明', 1)
        doc.add_paragraph('1. 此模板设计用于生成与YAML报告系统兼容的文档。')
        doc.add_paragraph('2. 请将双大括号中的内容替换为实际内容，例如 {{ 前言内容 }}。')
        doc.add_paragraph('3. 按照此模板格式编写的文档可以被系统准确解析为YAML格式。')
        doc.add_paragraph('4. 请保持段落样式和层级结构不变，以确保正确解析。')
        doc.add_paragraph('5. 表格应保持规范结构，每个单元格中的内容应清晰明确。')
        
        # 保存文档
        doc.save(template_path)
        logger.info(f"DOCX模板已创建: {template_path}")
        return template_path
    
    except Exception as e:
        logger.exception(f"创建DOCX模板时出错: {e}")
        return None

def main():
    """主函数"""
    print("=" * 80)
    print("YAML提取验证工具")
    print("=" * 80)
    print()
    
    # 文件路径
    docx_path = os.path.join(script_dir, "1-空间站应用有效载荷通用设计要求.docx")
    yaml_path = os.path.join(script_dir, "output", "空间站应用有效载荷通用设计要求.yaml")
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
    report_path = os.path.join(output_dir, "提取验证报告.md")
    print(f"生成比较报告: {report_path}")
    success = generate_comparison_report(comparison, report_path)
    
    if success:
        print(f"\n✅ 比较报告生成成功!")
        print(f"- 文本匹配率: {comparison['text_match_ratio']:.2%}")
        print(f"- 标题匹配率: {comparison['title_match_ratio']:.2%}")
        print(f"- 表格匹配率: {comparison['table_match_ratio']:.2%}")
        print(f"- 总体匹配率: {comparison['overall_match_ratio']:.2%}")
    else:
        print("\n❌ 比较报告生成失败!")
    
    # 创建DOCX模板
    print("\n创建DOCX模板文件...")
    template_path = create_docx_template()
    
    if template_path:
        print(f"\n✅ DOCX模板创建成功: {template_path}")
        print("请使用此模板创建标准化文档，以确保YAML提取的准确性。")
    else:
        print("\n❌ DOCX模板创建失败!")
    
    print("=" * 80)

if __name__ == "__main__":
    main() 