#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
提取验证器类

负责验证DOCX->YAML->DOCX转换过程的准确性
"""

import os
import sys
import docx
import logging
import difflib
from collections import OrderedDict

# 导入工具类
from src.utils.file_manager import file_manager
from src.utils.text_processor import text_processor

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class ExtractionValidator:
    """
    提取验证器类
    
    负责验证DOCX->YAML->DOCX转换过程的准确性
    """
    
    def __init__(self, original_docx_path, generated_docx_path, report_path=None):
        """
        初始化提取验证器
        
        参数:
            original_docx_path (str): 原始DOCX文件路径
            generated_docx_path (str): 生成的DOCX文件路径
            report_path (str, optional): 验证报告输出路径，如果为None则使用默认路径
        """
        # 设置原始DOCX文件路径
        self.original_docx_path = original_docx_path
        
        # 设置生成的DOCX文件路径
        self.generated_docx_path = generated_docx_path
        
        # 检查输入文件是否存在
        if not os.path.exists(self.original_docx_path):
            logger.error(f"原始文档不存在: {self.original_docx_path}")
            raise FileNotFoundError(f"原始文档不存在: {self.original_docx_path}")
        
        if not os.path.exists(self.generated_docx_path):
            logger.error(f"生成文档不存在: {self.generated_docx_path}")
            raise FileNotFoundError(f"生成文档不存在: {self.generated_docx_path}")
        
        # 如果未指定报告路径，则使用默认路径
        if report_path is None:
            timestamp = file_manager.get_timestamp()
            self.report_path = file_manager.get_output_path(f"validation_report_{timestamp}.md")
        else:
            self.report_path = report_path
        
        # 确保输出目录存在
        output_dir = os.path.dirname(self.report_path)
        file_manager.ensure_dir(output_dir)
        
        # 初始化验证结果
        self.validation_results = OrderedDict()
        
        logger.info(f"提取验证器初始化，原始文档: {self.original_docx_path}")
        logger.info(f"提取验证器初始化，生成文档: {self.generated_docx_path}")
        logger.info(f"提取验证器初始化，报告路径: {self.report_path}")
    
    def validate_extraction(self):
        """
        验证提取过程
        
        返回:
            str: 验证报告路径
        """
        logger.info("开始验证提取过程")
        
        # 打开文档
        original_doc = docx.Document(self.original_docx_path)
        generated_doc = docx.Document(self.generated_docx_path)
        
        # 验证文档结构
        self.validate_document_structure(original_doc, generated_doc)
        
        # 验证文档内容
        self.validate_document_content(original_doc, generated_doc)
        
        # 验证表格
        self.validate_tables(original_doc, generated_doc)
        
        # 计算总体匹配率
        self.calculate_overall_match_rate()
        
        # 生成验证报告
        self.generate_validation_report()
        
        logger.info(f"验证完成，报告已保存到: {self.report_path}")
        
        return self.report_path
    
    def validate_document_structure(self, original_doc, generated_doc):
        """
        验证文档结构
        
        参数:
            original_doc: 原始docx文档对象
            generated_doc: 生成的docx文档对象
        """
        logger.info("验证文档结构")
        
        # 初始化结构验证结果
        structure_results = OrderedDict()
        
        # 验证段落数量
        original_para_count = len(original_doc.paragraphs)
        generated_para_count = len(generated_doc.paragraphs)
        
        structure_results['paragraph_count'] = {
            'original': original_para_count,
            'generated': generated_para_count,
            'match': original_para_count == generated_para_count,
            'difference': abs(original_para_count - generated_para_count)
        }
        
        # 验证表格数量
        original_table_count = len(original_doc.tables)
        generated_table_count = len(generated_doc.tables)
        
        structure_results['table_count'] = {
            'original': original_table_count,
            'generated': generated_table_count,
            'match': original_table_count == generated_table_count,
            'difference': abs(original_table_count - generated_table_count)
        }
        
        # 验证标题数量（根据样式）
        original_heading_count = self.count_headings(original_doc)
        generated_heading_count = self.count_headings(generated_doc)
        
        structure_results['heading_count'] = {
            'original': original_heading_count,
            'generated': generated_heading_count,
            'match': original_heading_count == generated_heading_count,
            'difference': abs(original_heading_count - generated_heading_count)
        }
        
        # 保存结构验证结果
        self.validation_results['structure'] = structure_results
        
        logger.info(f"文档结构验证完成: 段落匹配={structure_results['paragraph_count']['match']}, 表格匹配={structure_results['table_count']['match']}, 标题匹配={structure_results['heading_count']['match']}")
    
    def count_headings(self, doc):
        """
        计算文档中的标题数量
        
        参数:
            doc: docx文档对象
            
        返回:
            int: 标题数量
        """
        heading_count = 0
        
        for para in doc.paragraphs:
            if para.style and para.style.name.startswith('Heading'):
                heading_count += 1
            else:
                # 尝试根据文本判断是否为标题
                is_title, _ = text_processor.is_title_line(para.text)
                if is_title:
                    heading_count += 1
        
        return heading_count
    
    def validate_document_content(self, original_doc, generated_doc):
        """
        验证文档内容
        
        参数:
            original_doc: 原始docx文档对象
            generated_doc: 生成的docx文档对象
        """
        logger.info("验证文档内容")
        
        # 初始化内容验证结果
        content_results = OrderedDict()
        
        # 提取文本内容
        original_text = [para.text.strip() for para in original_doc.paragraphs if para.text.strip()]
        generated_text = [para.text.strip() for para in generated_doc.paragraphs if para.text.strip()]
        
        # 计算文本匹配数量
        matched_count = 0
        partial_matched_count = 0
        
        # 记录匹配和不匹配的文本
        matched_texts = []
        unmatched_texts = []
        
        # 比较每个段落
        for orig_text in original_text:
            best_match_ratio = 0
            best_match_text = ""
            
            for gen_text in generated_text:
                # 计算文本相似度
                ratio = difflib.SequenceMatcher(None, orig_text, gen_text).ratio()
                
                if ratio > best_match_ratio:
                    best_match_ratio = ratio
                    best_match_text = gen_text
            
            # 判断匹配程度
            if best_match_ratio == 1.0:  # 完全匹配
                matched_count += 1
                matched_texts.append({
                    'original': orig_text,
                    'generated': best_match_text,
                    'ratio': best_match_ratio
                })
            elif best_match_ratio >= 0.7:  # 部分匹配
                partial_matched_count += 1
                matched_texts.append({
                    'original': orig_text,
                    'generated': best_match_text,
                    'ratio': best_match_ratio
                })
            else:  # 不匹配
                unmatched_texts.append({
                    'original': orig_text,
                    'best_match': best_match_text,
                    'ratio': best_match_ratio
                })
        
        # 计算匹配率
        total_paragraphs = len(original_text)
        full_match_rate = matched_count / total_paragraphs if total_paragraphs > 0 else 0
        partial_match_rate = partial_matched_count / total_paragraphs if total_paragraphs > 0 else 0
        overall_match_rate = (full_match_rate + partial_match_rate * 0.7)
        
        # 记录内容验证结果
        content_results['paragraph_count'] = total_paragraphs
        content_results['full_matched'] = matched_count
        content_results['partial_matched'] = partial_matched_count
        content_results['unmatched'] = total_paragraphs - matched_count - partial_matched_count
        content_results['full_match_rate'] = full_match_rate
        content_results['partial_match_rate'] = partial_match_rate
        content_results['overall_match_rate'] = overall_match_rate
        content_results['matched_samples'] = matched_texts[:5]  # 只保存前5个匹配示例
        content_results['unmatched_samples'] = unmatched_texts[:5]  # 只保存前5个不匹配示例
        
        # 保存内容验证结果
        self.validation_results['content'] = content_results
        
        logger.info(f"文档内容验证完成: 完全匹配率={full_match_rate:.2f}, 部分匹配率={partial_match_rate:.2f}, 总体匹配率={overall_match_rate:.2f}")
    
    def validate_tables(self, original_doc, generated_doc):
        """
        验证表格内容
        
        参数:
            original_doc: 原始docx文档对象
            generated_doc: 生成的docx文档对象
        """
        logger.info("验证表格内容")
        
        # 初始化表格验证结果
        table_results = OrderedDict()
        
        # 获取表格数量
        original_table_count = len(original_doc.tables)
        generated_table_count = len(generated_doc.tables)
        
        # 记录表格数量
        table_results['original_count'] = original_table_count
        table_results['generated_count'] = generated_table_count
        
        # 如果表格数量不匹配，记录差异
        if original_table_count != generated_table_count:
            table_results['count_match'] = False
            table_results['count_difference'] = abs(original_table_count - generated_table_count)
            logger.warning(f"表格数量不匹配: 原始={original_table_count}, 生成={generated_table_count}")
        else:
            table_results['count_match'] = True
            table_results['count_difference'] = 0
        
        # 验证每个表格
        table_validations = []
        
        for i in range(min(original_table_count, generated_table_count)):
            original_table = original_doc.tables[i]
            generated_table = generated_doc.tables[i]
            
            # 验证单个表格
            table_validation = self.validate_single_table(original_table, generated_table)
            table_validations.append(table_validation)
        
        # 计算表格整体匹配率
        if table_validations:
            avg_cell_match_rate = sum(t['cell_match_rate'] for t in table_validations) / len(table_validations)
            table_results['average_cell_match_rate'] = avg_cell_match_rate
        else:
            table_results['average_cell_match_rate'] = 0
        
        # 保存表格验证结果
        table_results['table_validations'] = table_validations
        self.validation_results['tables'] = table_results
        
        logger.info(f"表格验证完成: 表格数量匹配={table_results['count_match']}, 平均单元格匹配率={table_results.get('average_cell_match_rate', 0):.2f}")
    
    def validate_single_table(self, original_table, generated_table):
        """
        验证单个表格
        
        参数:
            original_table: 原始表格对象
            generated_table: 生成的表格对象
            
        返回:
            dict: 表格验证结果
        """
        # 初始化表格验证结果
        table_validation = OrderedDict()
        
        # 获取行列数
        original_rows = len(original_table.rows)
        original_cols = len(original_table.rows[0].cells) if original_rows > 0 else 0
        generated_rows = len(generated_table.rows)
        generated_cols = len(generated_table.rows[0].cells) if generated_rows > 0 else 0
        
        # 记录行列数
        table_validation['original_rows'] = original_rows
        table_validation['original_cols'] = original_cols
        table_validation['generated_rows'] = generated_rows
        table_validation['generated_cols'] = generated_cols
        
        # 验证行列数匹配
        row_match = original_rows == generated_rows
        col_match = original_cols == generated_cols
        
        table_validation['row_match'] = row_match
        table_validation['col_match'] = col_match
        
        # 计算单元格匹配率
        matched_cells = 0
        total_cells = 0
        
        # 遍历行列
        for i in range(min(original_rows, generated_rows)):
            for j in range(min(original_cols, generated_cols)):
                original_cell = original_table.rows[i].cells[j]
                generated_cell = generated_table.rows[i].cells[j]
                
                # 获取单元格文本
                original_text = original_cell.text.strip()
                generated_text = generated_cell.text.strip()
                
                # 计算相似度
                ratio = difflib.SequenceMatcher(None, original_text, generated_text).ratio()
                
                # 判断是否匹配
                if ratio >= 0.8:  # 80%相似度视为匹配
                    matched_cells += 1
                
                total_cells += 1
        
        # 计算单元格匹配率
        cell_match_rate = matched_cells / total_cells if total_cells > 0 else 0
        table_validation['matched_cells'] = matched_cells
        table_validation['total_cells'] = total_cells
        table_validation['cell_match_rate'] = cell_match_rate
        
        return table_validation
    
    def calculate_overall_match_rate(self):
        """
        计算总体匹配率
        """
        # 初始化总体验证结果
        overall_results = OrderedDict()
        
        # 获取各部分匹配率
        structure_match = all([
            self.validation_results['structure']['paragraph_count']['match'],
            self.validation_results['structure']['table_count']['match'],
            self.validation_results['structure']['heading_count']['match']
        ])
        
        content_match_rate = self.validation_results['content']['overall_match_rate']
        
        table_match_rate = self.validation_results['tables'].get('average_cell_match_rate', 0)
        
        # 计算总体匹配率（权重可调整）
        structure_weight = 0.2
        content_weight = 0.6
        table_weight = 0.2
        
        overall_match_rate = (
            (1 if structure_match else 0.5) * structure_weight +
            content_match_rate * content_weight +
            table_match_rate * table_weight
        )
        
        # 记录总体匹配率
        overall_results['structure_match'] = structure_match
        overall_results['content_match_rate'] = content_match_rate
        overall_results['table_match_rate'] = table_match_rate
        overall_results['overall_match_rate'] = overall_match_rate
        
        # 添加总体评价
        if overall_match_rate >= 0.9:
            overall_results['evaluation'] = "优秀"
        elif overall_match_rate >= 0.7:
            overall_results['evaluation'] = "良好"
        elif overall_match_rate >= 0.5:
            overall_results['evaluation'] = "一般"
        else:
            overall_results['evaluation'] = "差"
        
        # 保存总体验证结果
        self.validation_results['overall'] = overall_results
        
        logger.info(f"总体匹配率计算完成: {overall_match_rate:.2f}, 评价: {overall_results['evaluation']}")
    
    def generate_validation_report(self):
        """
        生成验证报告
        
        返回:
            bool: 操作是否成功
        """
        try:
            # 创建报告内容
            report_content = []
            
            # 添加报告标题
            report_content.append("# DOCX 文档提取验证报告\n")
            
            # 添加文件信息
            report_content.append("## 文件信息\n")
            report_content.append(f"- 原始文档: `{os.path.basename(self.original_docx_path)}`")
            report_content.append(f"- 生成文档: `{os.path.basename(self.generated_docx_path)}`")
            report_content.append(f"- 验证时间: {file_manager.get_timestamp().replace('_', ' ')}\n")
            
            # 添加总体结果
            overall = self.validation_results['overall']
            report_content.append("## 总体结果\n")
            report_content.append(f"- 总体匹配率: **{overall['overall_match_rate']:.2f}**")
            report_content.append(f"- 评价: **{overall['evaluation']}**")
            report_content.append(f"- 结构匹配: {'✓' if overall['structure_match'] else '✗'}")
            report_content.append(f"- 内容匹配率: {overall['content_match_rate']:.2f}")
            report_content.append(f"- 表格匹配率: {overall['table_match_rate']:.2f}\n")
            
            # 添加结构验证结果
            structure = self.validation_results['structure']
            report_content.append("## 结构验证\n")
            report_content.append("### 段落数量")
            report_content.append(f"- 原始文档: {structure['paragraph_count']['original']}")
            report_content.append(f"- 生成文档: {structure['paragraph_count']['generated']}")
            report_content.append(f"- 差异: {structure['paragraph_count']['difference']}")
            report_content.append(f"- 匹配: {'✓' if structure['paragraph_count']['match'] else '✗'}\n")
            
            report_content.append("### 表格数量")
            report_content.append(f"- 原始文档: {structure['table_count']['original']}")
            report_content.append(f"- 生成文档: {structure['table_count']['generated']}")
            report_content.append(f"- 差异: {structure['table_count']['difference']}")
            report_content.append(f"- 匹配: {'✓' if structure['table_count']['match'] else '✗'}\n")
            
            report_content.append("### 标题数量")
            report_content.append(f"- 原始文档: {structure['heading_count']['original']}")
            report_content.append(f"- 生成文档: {structure['heading_count']['generated']}")
            report_content.append(f"- 差异: {structure['heading_count']['difference']}")
            report_content.append(f"- 匹配: {'✓' if structure['heading_count']['match'] else '✗'}\n")
            
            # 添加内容验证结果
            content = self.validation_results['content']
            report_content.append("## 内容验证\n")
            report_content.append(f"- 总段落数: {content['paragraph_count']}")
            report_content.append(f"- 完全匹配数: {content['full_matched']}")
            report_content.append(f"- 部分匹配数: {content['partial_matched']}")
            report_content.append(f"- 不匹配数: {content['unmatched']}")
            report_content.append(f"- 完全匹配率: {content['full_match_rate']:.2f}")
            report_content.append(f"- 部分匹配率: {content['partial_match_rate']:.2f}")
            report_content.append(f"- 总体匹配率: {content['overall_match_rate']:.2f}\n")
            
            # 添加匹配示例
            if content['matched_samples']:
                report_content.append("### 匹配示例")
                for i, sample in enumerate(content['matched_samples'], 1):
                    report_content.append(f"#### 示例 {i} (匹配率: {sample['ratio']:.2f})")
                    report_content.append(f"- 原始文本: {sample['original']}")
                    report_content.append(f"- 生成文本: {sample['generated']}\n")
            
            # 添加不匹配示例
            if content['unmatched_samples']:
                report_content.append("### 不匹配示例")
                for i, sample in enumerate(content['unmatched_samples'], 1):
                    report_content.append(f"#### 示例 {i} (匹配率: {sample['ratio']:.2f})")
                    report_content.append(f"- 原始文本: {sample['original']}")
                    report_content.append(f"- 最佳匹配: {sample['best_match']}\n")
            
            # 添加表格验证结果
            tables = self.validation_results['tables']
            report_content.append("## 表格验证\n")
            report_content.append(f"- 原始表格数: {tables['original_count']}")
            report_content.append(f"- 生成表格数: {tables['generated_count']}")
            report_content.append(f"- 数量匹配: {'✓' if tables['count_match'] else '✗'}")
            
            if 'average_cell_match_rate' in tables:
                report_content.append(f"- 平均单元格匹配率: {tables['average_cell_match_rate']:.2f}\n")
            
            # 添加单个表格验证结果
            if 'table_validations' in tables and tables['table_validations']:
                report_content.append("### 表格详细验证")
                for i, table_validation in enumerate(tables['table_validations'], 1):
                    report_content.append(f"#### 表格 {i}")
                    report_content.append(f"- 行数: 原始={table_validation['original_rows']}, 生成={table_validation['generated_rows']}, 匹配={'✓' if table_validation['row_match'] else '✗'}")
                    report_content.append(f"- 列数: 原始={table_validation['original_cols']}, 生成={table_validation['generated_cols']}, 匹配={'✓' if table_validation['col_match'] else '✗'}")
                    report_content.append(f"- 单元格匹配: {table_validation['matched_cells']}/{table_validation['total_cells']}")
                    report_content.append(f"- 单元格匹配率: {table_validation['cell_match_rate']:.2f}\n")
            
            # 添加结论
            report_content.append("## 结论\n")
            
            if overall['overall_match_rate'] >= 0.9:
                report_content.append("提取过程非常准确，生成的文档与原始文档几乎完全一致。")
            elif overall['overall_match_rate'] >= 0.7:
                report_content.append("提取过程较为准确，生成的文档与原始文档大部分内容一致，但存在少量差异。")
            elif overall['overall_match_rate'] >= 0.5:
                report_content.append("提取过程一般，生成的文档与原始文档存在较多差异，需要改进。")
            else:
                report_content.append("提取过程不准确，生成的文档与原始文档差异较大，需要重大改进。")
            
            # 添加改进建议
            report_content.append("\n### 改进建议\n")
            
            if not overall['structure_match']:
                report_content.append("- 改进文档结构提取，确保段落、标题和表格数量一致")
            
            if content['overall_match_rate'] < 0.7:
                report_content.append("- 改进文本内容提取，提高文本匹配率")
            
            if tables.get('average_cell_match_rate', 0) < 0.7:
                report_content.append("- 改进表格内容提取，提高表格单元格匹配率")
            
            # 写入报告文件
            with open(self.report_path, 'w', encoding='utf-8') as report_file:
                report_file.write('\n'.join(report_content))
            
            logger.info(f"验证报告已生成: {self.report_path}")
            return True
        
        except Exception as e:
            logger.error(f"生成验证报告失败: {e}")
            return False

# 主函数
def main():
    """
    主函数，用于测试提取验证功能
    """
    # 解析命令行参数
    import argparse
    parser = argparse.ArgumentParser(description='验证DOCX->YAML->DOCX转换过程的准确性')
    parser.add_argument('original_docx', help='原始DOCX文件路径')
    parser.add_argument('generated_docx', help='生成的DOCX文件路径')
    parser.add_argument('--report', '-r', help='验证报告输出路径')
    args = parser.parse_args()
    
    # 创建提取验证器实例
    validator = ExtractionValidator(args.original_docx, args.generated_docx, args.report)
    
    # 验证提取过程
    report_path = validator.validate_extraction()
    
    print(f"验证报告已生成: {report_path}")

# 程序入口
if __name__ == "__main__":
    main() 