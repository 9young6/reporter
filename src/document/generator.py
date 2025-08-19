#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
示例文档生成器类

负责基于模板创建示例文档
"""

import os
import sys
import docx
import logging
import random
from datetime import datetime
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

# 导入工具类
from src.utils.file_manager import file_manager
from src.utils.text_processor import text_processor

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class SampleDocumentGenerator:
    """
    示例文档生成器类
    
    负责基于模板创建示例文档
    """
    
    def __init__(self, template_path=None, output_path=None):
        """
        初始化示例文档生成器
        
        参数:
            template_path (str, optional): 模板文件路径，如果为None则使用默认路径
            output_path (str, optional): 输出文件路径，如果为None则使用默认路径
        """
        # 如果未指定模板路径，则使用默认路径
        if template_path is None:
            self.template_path = file_manager.get_template_path("space_station_payload_template.docx")
        else:
            self.template_path = template_path
        
        # 检查模板文件是否存在
        if not os.path.exists(self.template_path):
            logger.error(f"模板文件不存在: {self.template_path}")
            raise FileNotFoundError(f"模板文件不存在: {self.template_path}")
        
        # 如果未指定输出路径，则使用默认路径
        if output_path is None:
            timestamp = file_manager.get_timestamp()
            self.output_path = file_manager.get_output_path(f"空间站应用有效载荷示例_{timestamp}.docx")
        else:
            self.output_path = output_path
        
        # 确保输出目录存在
        output_dir = os.path.dirname(self.output_path)
        file_manager.ensure_dir(output_dir)
        
        # 创建随机数生成器，用于生成示例数据
        self.random = random.Random()
        self.random.seed(42)  # 使用固定种子，确保结果可复现
        
        logger.info(f"示例文档生成器初始化，模板路径: {self.template_path}")
        logger.info(f"示例文档生成器初始化，输出路径: {self.output_path}")
    
    def create_sample_document(self):
        """
        创建示例文档
        
        返回:
            str: 创建的示例文档路径
        """
        logger.info(f"开始创建示例文档: {self.output_path}")
        
        # 加载模板文档
        doc = docx.Document(self.template_path)
        
        # 更新文档内容
        self.update_document_content(doc)
        
        # 保存文档
        doc.save(self.output_path)
        logger.info(f"示例文档已创建: {self.output_path}")
        
        return self.output_path
    
    def update_document_content(self, doc):
        """
        更新文档内容
        
        参数:
            doc: docx文档对象
        """
        # 更新文档标题部分
        self.update_document_header(doc)
        
        # 更新示例数据
        self.update_sample_data(doc)
        
        # 更新表格数据
        self.update_table_data(doc)
        
        # 移除使用说明部分
        self.remove_usage_instructions(doc)
        
        logger.info("文档内容已更新")
    
    def update_document_header(self, doc):
        """
        更新文档标题部分
        
        参数:
            doc: docx文档对象
        """
        # 遍历段落，查找并更新标题部分
        for i, paragraph in enumerate(doc.paragraphs):
            if '空间站应用有效载荷通用设计要求' in paragraph.text:
                # 修改为示例文档标题
                for run in paragraph.runs:
                    if '空间站应用有效载荷通用设计要求' in run.text:
                        run.text = run.text.replace('空间站应用有效载荷通用设计要求', '空间站科学实验柜载荷设计要求')
            
            if 'GB/T   XXXXX—20XX' in paragraph.text:
                # 更新标准号和年份
                for run in paragraph.runs:
                    if 'GB/T   XXXXX—20XX' in run.text:
                        run.text = run.text.replace('GB/T   XXXXX—20XX', 'GB/T   12345—2025')
            
            if '20XX-XX-XX发布' in paragraph.text:
                # 更新发布日期
                for run in paragraph.runs:
                    if '20XX-XX-XX发布' in run.text:
                        run.text = run.text.replace('20XX-XX-XX发布', '2025-01-01发布')
            
            if '20XX-XX-XX实施' in paragraph.text:
                # 更新实施日期
                for run in paragraph.runs:
                    if '20XX-XX-XX实施' in run.text:
                        run.text = run.text.replace('20XX-XX-XX实施', '2025-05-01实施')
    
    def update_sample_data(self, doc):
        """
        更新示例数据
        
        参数:
            doc: docx文档对象
        """
        # 遍历段落，查找并更新示例数据
        for i, paragraph in enumerate(doc.paragraphs):
            # 更新起草单位
            if '本文件起草单位：【填写起草单位】' in paragraph.text:
                paragraph.text = '本文件起草单位：国家空间科学中心，中国空间技术研究院，上海航天技术研究院，中国航天科技集团公司第五研究院。'
            
            # 更新起草人
            if '本文件主要起草人：【填写起草人】' in paragraph.text:
                paragraph.text = '本文件主要起草人：张三、李四、王五、赵六、钱七、孙八、周九、吴十。'
            
            # 更新范围部分
            if '本文件规定了空间站应用有效载荷的设计依据' in paragraph.text:
                paragraph.text = '本文件规定了空间站科学实验柜载荷的设计依据、设计原则、分类、技术要求、接口要求、环境适应性要求以及验证方法。'
            
            # 更新引用文件
            if 'GB/T 15389 故障模式、影响及危害性分析' in paragraph.text:
                paragraph.text = 'GB/T 15389-2008 故障模式、影响及危害性分析'
    
    def update_table_data(self, doc):
        """
        更新表格数据
        
        参数:
            doc: docx文档对象
        """
        # 遍历表格，查找并更新表格数据
        for i, table in enumerate(doc.tables):
            # 查找舱内载荷规格表
            if len(table.rows) > 1 and '载荷类型' in table.rows[0].cells[0].text:
                # 更新表格数据
                for row in range(1, len(table.rows)):
                    # 更新最大重量数据，增加实际值和最大值的差异
                    weight_cell = table.rows[row].cells[3]
                    if '≤' in weight_cell.text:
                        max_weight = int(weight_cell.text.replace('≤', ''))
                        actual_weight = self.random.randint(int(max_weight * 0.7), max_weight)
                        weight_cell.text = f"{actual_weight}"
            
            # 查找检查单表格
            if len(table.rows) > 1 and '检查项' in table.rows[0].cells[0].text:
                # 添加检查结果
                results = ['通过', '通过', '不适用', '通过', '通过', '通过', '待确认', '通过', '通过', '通过']
                
                for row in range(1, len(table.rows)):
                    if row - 1 < len(results):
                        result_cell = table.rows[row].cells[2]
                        result_cell.text = results[row - 1]
    
    def remove_usage_instructions(self, doc):
        """
        移除使用说明部分
        
        参数:
            doc: docx文档对象
        """
        # 查找使用说明部分的起始位置
        instruction_start = -1
        for i, paragraph in enumerate(doc.paragraphs):
            if paragraph.text == '模板使用说明' and i > 0 and paragraph.style.name.startswith('Heading'):
                instruction_start = i
                break
        
        # 如果找到了使用说明部分，移除所有段落
        if instruction_start >= 0:
            # 逆序删除段落，避免索引变化
            for i in range(len(doc.paragraphs) - 1, instruction_start - 1, -1):
                # 获取要删除的段落的父元素
                p = doc.paragraphs[i]._element
                # 从父元素中删除段落
                p.getparent().remove(p)
            
            logger.info("已移除使用说明部分")
    
    def insert_sample_experiments(self, doc):
        """
        插入示例实验内容
        
        参数:
            doc: docx文档对象
        """
        # 找到适当位置插入示例实验内容
        insert_position = -1
        for i, paragraph in enumerate(doc.paragraphs):
            if '附录A' in paragraph.text and i > 0 and paragraph.style.name.startswith('Heading'):
                insert_position = i
                break
        
        # 如果找到了插入位置，添加示例实验内容
        if insert_position >= 0:
            # 在附录A前添加示例实验内容
            doc.add_paragraph().add_run().add_break()  # 添加分页符
            
            # 添加实验示例章节
            p = doc.add_paragraph()
            p.style = 'Heading 1'
            p.text = '6 实验示例'
            
            doc.add_paragraph('本章节提供了几个使用科学实验柜开展的示例实验，仅供参考。')
            
            # 添加示例实验1
            p = doc.add_paragraph()
            p.style = 'Heading 2'
            p.text = '6.1 微重力流体实验'
            
            doc.add_paragraph('本实验旨在研究微重力环境下流体的表面张力和毛细管现象，具体实验参数如下：')
            
            # 添加实验参数表
            table = doc.add_table(rows=1, cols=2)
            table.style = 'Table Grid'
            
            # 设置表头
            header_cells = table.rows[0].cells
            header_cells[0].text = '参数'
            header_cells[1].text = '值'
            
            # 加粗表头
            for cell in header_cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.bold = True
            
            # 添加表格数据
            data = [
                ['实验温度', '25±0.1℃'],
                ['实验容器', '透明有机玻璃'],
                ['测试流体', '硅油（粘度5cSt）'],
                ['流体注入速率', '0.5ml/min'],
                ['数据采集频率', '10Hz'],
                ['实验持续时间', '120分钟']
            ]
            
            # 填充表格数据
            for item in data:
                cells = table.add_row().cells
                for i, text in enumerate(item):
                    cells[i].text = text
            
            # 添加示例实验2
            p = doc.add_paragraph()
            p.style = 'Heading 2'
            p.text = '6.2 空间材料生长实验'
            
            doc.add_paragraph('本实验旨在研究微重力环境下半导体材料的生长过程，具体实验参数如下：')
            
            # 添加实验参数表
            table = doc.add_table(rows=1, cols=2)
            table.style = 'Table Grid'
            
            # 设置表头
            header_cells = table.rows[0].cells
            header_cells[0].text = '参数'
            header_cells[1].text = '值'
            
            # 加粗表头
            for cell in header_cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.bold = True
            
            # 添加表格数据
            data = [
                ['实验温度', '1200±5℃'],
                ['升温速率', '5℃/min'],
                ['保温时间', '6小时'],
                ['冷却速率', '2℃/min'],
                ['材料样品', 'GaAs单晶'],
                ['样品尺寸', '直径10mm，长度30mm'],
                ['气氛', '高纯氩气（99.999%）'],
                ['气压', '0.8atm']
            ]
            
            # 填充表格数据
            for item in data:
                cells = table.add_row().cells
                for i, text in enumerate(item):
                    cells[i].text = text
            
            logger.info("已插入示例实验内容")

# 主函数
def main():
    """
    主函数，用于测试示例文档生成功能
    """
    # 解析命令行参数
    import argparse
    parser = argparse.ArgumentParser(description='创建空间站应用有效载荷示例文档')
    parser.add_argument('--template', '-t', help='模板文件路径')
    parser.add_argument('--output', '-o', help='输出文件路径')
    args = parser.parse_args()
    
    # 创建示例文档生成器实例
    generator = SampleDocumentGenerator(args.template, args.output)
    
    # 创建示例文档
    output_path = generator.create_sample_document()
    
    print(f"示例文档已创建: {output_path}")

# 程序入口
if __name__ == "__main__":
    main() 