#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
文档模板生成器类

负责创建符合标准的DOCX文档模板
"""

import os
import sys
import docx
import logging
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn

# 导入工具类
from src.utils.file_manager import file_manager

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class TemplateGenerator:
    """
    文档模板生成器类
    
    负责创建符合标准的DOCX文档模板
    """
    
    def __init__(self, output_path=None):
        """
        初始化模板生成器
        
        参数:
            output_path (str, optional): 输出文件路径，如果为None则使用默认路径
        """
        # 如果未指定输出路径，则使用默认路径
        if output_path is None:
            self.output_path = file_manager.get_template_path("space_station_payload_template.docx")
        else:
            self.output_path = output_path
        
        # 确保输出目录存在
        output_dir = os.path.dirname(self.output_path)
        file_manager.ensure_dir(output_dir)
        
        logger.info(f"模板生成器初始化，输出路径: {self.output_path}")
    
    def create_template(self):
        """
        创建空间站应用有效载荷文档模板
        
        返回:
            str: 创建的模板文件路径
        """
        logger.info(f"开始创建文档模板: {self.output_path}")
        
        # 创建新文档
        doc = docx.Document()
        
        # 设置文档样式
        self.set_document_styles(doc)
        
        # 添加文档标题部分
        self.add_document_header(doc)
        
        # 删除目录部分，直接添加前言
        self.add_preface(doc)
        
        # 添加文档标题
        doc.add_heading('空间站应用有效载荷通用设计要求', level=1)
        
        # 添加主要章节
        self.add_main_sections(doc)
        
        # 添加表格示例
        self.add_table_examples(doc)
        
        # 添加引用和附录
        self.add_references_and_appendices(doc)
        
        # 添加使用说明
        self.add_usage_instructions(doc)
        
        # 保存文档
        doc.save(self.output_path)
        logger.info(f"文档模板已创建: {self.output_path}")
        
        return self.output_path
    
    def set_document_styles(self, doc):
        """
        设置文档样式
        
        参数:
            doc: docx文档对象
        """
        # 设置默认字体
        style = doc.styles['Normal']
        font = style.font
        font.name = 'SimSun'
        font.size = Pt(12)
        
        # 添加章节编号样式
        if 'Section Number' not in doc.styles:
            section_num_style = doc.styles.add_style('Section Number', WD_STYLE_TYPE.CHARACTER)
            section_num_font = section_num_style.font
            section_num_font.name = 'SimSun'
            section_num_font.bold = True
        
        # 设置标题样式
        for i in range(1, 5):  # 1-4级标题
            heading_name = f'Heading {i}'
            if heading_name in doc.styles:
                heading_style = doc.styles[heading_name]
                heading_font = heading_style.font
                heading_font.name = 'SimHei'
                heading_font.size = Pt(16 - 2 * (i - 1))  # 16pt, 14pt, 12pt, 10pt
                heading_font.bold = True
        
        # 设置表格样式
        table_style = doc.styles['Table Grid']
        table_style.font.name = 'SimSun'
        table_style.font.size = Pt(10.5)
    
    def add_document_header(self, doc):
        """
        添加文档标题部分
        
        参数:
            doc: docx文档对象
        """
        # 添加国家标准编号
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run('ICS   49.020')
        run.font.size = Pt(14)
        
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run('CCS  V  04')
        run.font.size = Pt(14)
        
        # 添加中华人民共和国国家标准
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run('中 华 人 民 共 和 国 国 家 标 准')
        run.font.size = Pt(18)
        run.font.bold = True
        
        # 添加标准号
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run('GB/T   XXXXX—20XX')
        run.font.size = Pt(16)
        run.font.bold = True
        
        # 添加标题
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run('空间站应用有效载荷通用设计要求')
        run.font.size = Pt(22)
        run.font.bold = True
        
        # 添加英文标题
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run('General design requirements for utilization payloads of space station')
        run.font.size = Pt(14)
        run.italic = True
        
        # 添加发布实施日期
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run('20XX-XX-XX发布')
        run.font.size = Pt(14)
        
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run('20XX-XX-XX实施')
        run.font.size = Pt(14)
        
        # 添加发布单位
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run('国 家 市 场 监 督 管 理 总 局')
        run.font.size = Pt(16)
        run.font.bold = True
        
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run('国 家 标 准 化 管 理 委 员 会')
        run.font.size = Pt(16)
        run.font.bold = True
        
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run('发 布')
        run.font.size = Pt(16)
        run.font.bold = True
        
        # 添加分页符
        doc.add_page_break()
    
    def add_preface(self, doc):
        """
        添加前言部分
        
        参数:
            doc: docx文档对象
        """
        doc.add_heading('前    言', level=1)
        
        preface_text = [
            "本文件按照GB/T 1.1—2020《标准化工作导则 第1部分：标准化文件的结构和起草规则》的规定起草。",
            "请注意本文件的某些内容可能涉及专利。本文件的发布机构不承担识别专利的责任。",
            "本文件由全国载人航天标准化技术委员会(SAC/TC 570)归口。",
            "本文件起草单位：【填写起草单位】",
            "本文件主要起草人：【填写起草人】",
            "本文件为首次发布。"
        ]
        
        for text in preface_text:
            doc.add_paragraph(text)
        
        # 添加分页符
        doc.add_page_break()
    
    def add_main_sections(self, doc):
        """
        添加主要章节
        
        参数:
            doc: docx文档对象
        """
        # 1. 范围
        doc.add_heading('1 范围', level=1)
        doc.add_paragraph('本文件规定了空间站应用有效载荷的设计依据、设计原则、有效载荷分类、有效载荷通用设计及验证要求。')
        doc.add_paragraph('本文件适用于空间站舱内外应用有效载荷的设计和验证。随货运飞船或载人飞船上行的有效载荷，随载人飞船下行的有效载荷，以及在货运飞船、载人飞船及货物气闸舱开展在轨实(试)验的有效载荷可参照使用。')
        
        # 2. 规范性引用文件
        doc.add_heading('2 规范性引用文件', level=1)
        doc.add_paragraph('下列文件中的内容通过文中的规范性引用而构成本文件必不可少的条款。其中，注日期的引用文件，仅该日期对应的版本适用于本文件；不注日期的引用文件，其最新版本（包括所有的修改单）适用于本文件。')
        
        reference_docs = [
            "GB/T 30114.1 载人航天工程术语 第1部分：基本术语",
            "GB/T 15389 故障模式、影响及危害性分析",
            "GJB 1362 人机工程设计准则",
            "GJB 2873 空间碎片减缓要求"
        ]
        
        for ref in reference_docs:
            doc.add_paragraph(ref)
        
        # 3. 术语和定义
        doc.add_heading('3 术语和定义', level=1)
        doc.add_paragraph('GB/T 30114.1界定的术语和定义适用于本文件。')
        doc.add_paragraph('下列术语和定义适用于本文件。')
        
        # 3.1 空间站应用有效载荷
        doc.add_heading('3.1 空间站应用有效载荷', level=2)
        doc.add_paragraph('为实现空间科学与技术研究及空间应用目的而安装在空间站上的装置或设备。')
        
        # 3.2 空间站平台
        doc.add_heading('3.2 空间站平台', level=2)
        doc.add_paragraph('为空间站应用有效载荷提供支持的空间站系统，包括各组合段、载人飞船、货运飞船。')
        
        # 4. 有效载荷分类
        doc.add_heading('4 有效载荷分类', level=1)
        doc.add_paragraph('有效载荷分类如下：')
        
        # 4.1 舱内载荷
        doc.add_heading('4.1 舱内载荷', level=2)
        doc.add_paragraph('舱内载荷主要用于在空间站舱内开展空间科学研究、技术试验和应用等任务。根据安装方式和接口特点，舱内载荷可分为：')
        
        load_types = [
            "a) 实验柜标准载荷单元(SPU)：采用背板固定安装在舱内科学实验柜或舱内空置机柜内，具有标准接口和包络，用于实现特定科学实验目标的实验装置；",
            "b) 实验柜标准抽屉单元(SDU)：采用标准导轨安装在舱内科学实验柜或舱内空置机柜内，具有标准接口和包络，用于实现特定科学实验目标的实验装置；",
            "c) 舱内独立载荷：不安装在实验柜内，独立安装在舱内其他位置的载荷；",
            "d) 舱内标准单元载荷：安装在舱内标准接口板上的载荷。"
        ]
        
        for item in load_types:
            doc.add_paragraph(item)
        
        # 4.2 舱外载荷
        doc.add_heading('4.2 舱外载荷', level=2)
        doc.add_paragraph('舱外载荷主要用于在空间站舱外开展空间科学研究、技术试验、地球观测等任务。根据安装方式和接口特点，舱外载荷可分为：')
        
        outdoor_load_types = [
            "a) 舱外暴露平台标准载荷单元(ESU)：安装在舱外暴露平台上，具有标准接口和包络，用于实现特定科学实验目标的实验装置；",
            "b) 舱外独立载荷：不安装在舱外暴露平台上，独立安装在舱外其他位置的载荷。"
        ]
        
        for item in outdoor_load_types:
            doc.add_paragraph(item)
        
        # 5. 设计依据
        doc.add_heading('5 设计依据', level=1)
        doc.add_paragraph('空间站应用有效载荷的主要设计依据为研制任务书、研制技术要求、接口要求和设计规范。')
        
        design_basis = [
            "a) 研制任务书：明确有效载荷的研制目标、主要技术指标、研制进度等要求；",
            "b) 研制技术要求：明确有效载荷的功能、性能、可靠性、安全性、环境适应性等技术要求；",
            "c) 接口要求：明确有效载荷与空间站之间的机械、电气、数据、软件等接口要求；",
            "d) 设计规范：包括国家标准、行业标准、企业标准等相关设计规范。"
        ]
        
        for item in design_basis:
            doc.add_paragraph(item)
    
    def add_table_examples(self, doc):
        """
        添加表格示例
        
        参数:
            doc: docx文档对象
        """
        # 添加舱内载荷规格表
        doc.add_heading('表格示例', level=2)
        doc.add_paragraph('以下是舱内载荷规格表示例:')
        
        # 创建表格
        table = doc.add_table(rows=1, cols=4)
        table.style = 'Table Grid'
        
        # 设置表头
        header_cells = table.rows[0].cells
        header_cells[0].text = '载荷类型'
        header_cells[1].text = '单元类型'
        header_cells[2].text = '尺寸 (mm)'
        header_cells[3].text = '最大重量 (kg)'
        
        # 加粗表头
        for cell in header_cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.bold = True
        
        # 添加表格数据
        data = [
            ['SPU', '1倍单元', '437 mm×370 mm×190 mm', '≤30'],
            ['SPU', '2倍单元', '437 mm×370 mm×380 mm', '≤60'],
            ['SPU', '4倍单元', '437 mm×370 mm×760 mm', '≤120'],
            ['SDU', '1倍单元', '437 mm×525 mm×220 mm', '≤30'],
            ['SDU', '2倍单元', '437 mm×525 mm×440 mm', '≤60'],
            ['SDU', '3倍单元', '437 mm×525 mm×660 mm', '≤90']
        ]
        
        # 填充表格数据
        for item in data:
            cells = table.add_row().cells
            for i, text in enumerate(item):
                cells[i].text = text
        
        # 添加表格标题
        caption = doc.add_paragraph('表1 舱内载荷规格参数')
        caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    def add_references_and_appendices(self, doc):
        """
        添加引用和附录
        
        参数:
            doc: docx文档对象
        """
        # 添加参考文献
        doc.add_heading('参考文献', level=1)
        
        references = [
            "[1] GB/T 36055—2018 航天器地面与空间环境相容性要求",
            "[2] ISO 24113:2019 Space systems — Space debris mitigation requirements",
            "[3] ISO 16454:2007 Space systems — Structural design — Stress analysis requirements",
            "[4] ECSS-Q-ST-70-02C Space product assurance — Thermal vacuum outgassing test for the screening of space materials"
        ]
        
        for ref in references:
            doc.add_paragraph(ref)
        
        # 添加附录
        doc.add_heading('附录A', level=1)
        doc.add_heading('（资料性）', level=1)
        doc.add_heading('空间站应用有效载荷检查单', level=1)
        
        doc.add_paragraph('本附录提供了空间站应用有效载荷研制过程中的检查单示例，用于有效载荷研制单位自检和空间站平台方验收检查。')
        
        # 添加检查单表格
        table = doc.add_table(rows=1, cols=3)
        table.style = 'Table Grid'
        
        # 设置表头
        header_cells = table.rows[0].cells
        header_cells[0].text = '检查项'
        header_cells[1].text = '检查要求'
        header_cells[2].text = '结果'
        
        # 加粗表头
        for cell in header_cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.bold = True
        
        # 添加检查项
        check_items = [
            ['机械接口', '检查有效载荷机械接口是否符合要求', ''],
            ['电气接口', '检查有效载荷电气接口是否符合要求', ''],
            ['数据接口', '检查有效载荷数据接口是否符合要求', ''],
            ['软件接口', '检查有效载荷软件接口是否符合要求', ''],
            ['重量', '检查有效载荷重量是否符合要求', ''],
            ['尺寸', '检查有效载荷尺寸是否符合要求', ''],
            ['安全要求', '检查有效载荷是否满足安全要求', ''],
            ['可靠性要求', '检查有效载荷是否满足可靠性要求', ''],
            ['电磁兼容性', '检查有效载荷是否满足电磁兼容性要求', ''],
            ['热控要求', '检查有效载荷是否满足热控要求', '']
        ]
        
        # 填充表格数据
        for item in check_items:
            cells = table.add_row().cells
            for i, text in enumerate(item):
                cells[i].text = text
    
    def add_usage_instructions(self, doc):
        """
        添加使用说明
        
        参数:
            doc: docx文档对象
        """
        doc.add_heading('模板使用说明', level=1)
        
        instructions = [
            "1. 本模板基于GB/T 42044—2022《空间站应用有效载荷通用设计要求》制作，用于创建符合国家标准的空间站应用有效载荷相关文档。",
            "2. 使用本模板时，请先修改文档标题部分的标准号、发布日期等信息。",
            "3. 前言部分的起草单位和起草人信息需要根据实际情况填写。",
            "4. 主要章节内容可以根据具体需求进行修改和扩展，但建议保持整体结构不变。",
            "5. 表格示例可根据实际情况调整或删除。",
            "6. 参考文献和附录部分可根据实际需要添加或修改。",
            "7. 正式使用前请删除本使用说明。"
        ]
        
        for item in instructions:
            doc.add_paragraph(item)
        
        doc.add_heading('符号和格式说明', level=2)
        
        format_instructions = [
            "1. 标题格式：",
            "   - 一级标题：'1 标题'（数字和标题间有空格）",
            "   - 二级标题：'1.1 标题'",
            "   - 三级标题：'1.1.1 标题'",
            "2. 列表格式：",
            "   - 字母编号：'a) 内容'",
            "   - 数字编号：'1) 内容'",
            "3. 表格格式：",
            "   - 表格标题：'表1 标题'（居中）",
            "   - 表头加粗",
            "   - 单元格内容居左对齐"
        ]
        
        for item in format_instructions:
            doc.add_paragraph(item)
        
        doc.add_heading('文档格式检查清单', level=2)
        
        checklist = [
            "□ 文档标题和标准号是否正确",
            "□ 前言中的起草单位和起草人是否已填写",
            "□ 章节编号是否连续正确",
            "□ 表格编号是否连续正确",
            "□ 引用文件是否最新有效",
            "□ 参考文献格式是否规范",
            "□ 附录内容是否完整",
            "□ 是否已删除模板使用说明"
        ]
        
        for item in checklist:
            doc.add_paragraph(item)

# 主函数
def main():
    """
    主函数，用于测试模板生成功能
    """
    # 解析命令行参数
    import argparse
    parser = argparse.ArgumentParser(description='创建空间站应用有效载荷文档模板')
    parser.add_argument('--output', '-o', help='输出文件路径')
    args = parser.parse_args()
    
    # 创建模板生成器实例
    if args.output:
        generator = TemplateGenerator(args.output)
    else:
        generator = TemplateGenerator()
    
    # 创建模板
    output_path = generator.create_template()
    
    print(f"模板文件已创建: {output_path}")

# 程序入口
if __name__ == "__main__":
    main() 