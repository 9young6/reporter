#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
空间站应用有效载荷文档模板生成器

创建一个标准化的DOCX模板，使其更符合空间站应用有效载荷通用设计要求文档的结构
"""

import os
import sys
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
import logging

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# 添加项目根目录到路径
script_dir = os.path.dirname(os.path.abspath(__file__))
if script_dir not in sys.path:
    sys.path.insert(0, script_dir)

def create_space_station_document_template(output_path):
    """创建空间站应用有效载荷文档模板"""
    
    logger.info(f"开始创建文档模板: {output_path}")
    
    # 创建目录
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    
    # 创建新文档
    doc = docx.Document()
    
    # 设置文档样式
    _set_document_styles(doc)
    
    # 添加文档标题部分
    _add_document_header(doc)
    
    # 添加目录
    doc.add_heading('目    次', level=1)
    doc.add_paragraph('【目录会自动生成，这里只是占位符】')
    
    # 添加前言
    _add_preface(doc)
    
    # 添加文档标题
    doc.add_heading('空间站应用有效载荷通用设计要求', level=1)
    
    # 添加主要章节
    _add_main_sections(doc)
    
    # 添加表格示例
    _add_table_examples(doc)
    
    # 添加引用和附录
    _add_references_and_appendices(doc)
    
    # 添加使用说明
    _add_usage_instructions(doc)
    
    # 保存文档
    doc.save(output_path)
    logger.info(f"文档模板已创建: {output_path}")
    
    return output_path

def _set_document_styles(doc):
    """设置文档样式"""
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

def _add_document_header(doc):
    """添加文档标题部分"""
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

def _add_preface(doc):
    """添加前言部分"""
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

def _add_main_sections(doc):
    """添加主要章节"""
    # 1. 范围
    doc.add_heading('1 范围', level=1)
    doc.add_paragraph('本文件规定了空间站应用有效载荷的设计依据、设计原则、有效载荷分类、有效载荷通用设计及验证要求。')
    doc.add_paragraph('本文件适用于空间站舱内外应用有效载荷的设计和验证。随货运飞船或载人飞船上行的有效载荷，随载人飞船下行的有效载荷，以及在货运飞船、载人飞船及货物气闸舱开展在轨实(试)验的有效载荷可参照使用。')
    
    # 2. 规范性引用文件
    doc.add_heading('2 规范性引用文件', level=1)
    doc.add_paragraph('下列文件中的内容通过文中的规范性引用而构成本文件必不可少的条款。其中，注日期的引用文件，仅该日期对应的版本适用于本文件；不注日期的引用文件，其最新版本(包括所有的修改单)适用于本文件。')
    
    # 使用段落样式格式化引用文件列表
    reference_docs = [
        'GB/T 30114.1 空间科学及其应用术语 第1部分：基础通用',
        'GB/T 34829 空间站应用有效载荷数据通信规范',
        'GB/T 35439 空间站应用有效载荷安全性、可靠性与维修性保证通用要求',
        'GB 50868 建筑工程容许振动标准'
    ]
    
    for ref in reference_docs:
        p = doc.add_paragraph()
        p.add_run(ref)
    
    # 3. 术语和定义
    doc.add_heading('3 术语和定义', level=1)
    doc.add_paragraph('GB/T 30114.1界定的术语和定义适用于本文件。')
    doc.add_paragraph('下列术语和定义适用于本文件。')
    
    # 添加术语示例
    terms = [
        ('3.1', '载荷接口', '实现载荷与空间站之间机械、电气、数据及软件等互联的设备'),
        ('3.2', '有效载荷', '安装在空间站内外，开展空间科学研究、技术试验、地球观测、空间环境监测等应用任务的设备')
    ]
    
    for term_id, term, definition in terms:
        p = doc.add_paragraph()
        p.add_run(f"{term_id} ").bold = True
        p.add_run(f"{term}\n").bold = True
        p.add_run(definition)
    
    # 4. 有效载荷分类
    doc.add_heading('4 有效载荷分类', level=1)
    doc.add_paragraph('有效载荷分类如下：')
    
    # 使用字母列表样式
    p = doc.add_paragraph()
    p.add_run('a) ').bold = True
    p.add_run('舱内载荷主要包括实验柜标准载荷单元(SPU)、实验柜标准抽屉单元(SDU)、舱内独立载荷、舱内标准单元载荷，其中：')
    
    # 使用缩进的数字列表样式
    subpoints = [
        '1) SPU：采用背板固定安装在舱内科学实验柜或舱内空置机柜内，具有标准接口和包络，用于实现特定科学实验目标的实验装置。SPU标准包络大小可为1倍、2倍或4倍单元；',
        '2) SDU：采用标准导轨安装在舱内科学实验柜或舱内空置机柜内，具有标准接口和包络，用于实现特定科学实验目标的实验装置。SDU标准包络大小可为1倍、2倍或3倍单元；'
    ]
    
    for subpoint in subpoints:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Pt(24)  # 缩进
        p.add_run(subpoint)
    
    p = doc.add_paragraph()
    p.add_run('b) ').bold = True
    p.add_run('舱外载荷主要包括舱外暴露平台标准载荷单元(ESU)、舱外独立载荷，其中：')
    
    # 4.1 舱内载荷
    doc.add_heading('4.1 舱内载荷', level=2)
    doc.add_paragraph('舱内载荷主要用于在空间站舱内开展空间科学研究、技术试验和应用等任务。')
    
    # 4.2 舱外载荷
    doc.add_heading('4.2 舱外载荷', level=2)
    doc.add_paragraph('舱外载荷主要用于在空间站舱外开展空间科学研究、技术试验、地球观测等任务。')
    
    # 5. 设计依据
    doc.add_heading('5 设计依据', level=1)
    doc.add_paragraph('空间应用有效载荷的主要设计依据为研制任务书、研制技术要求、接口要求和设计规范。')
    
    # 6. 设计原则
    doc.add_heading('6 设计原则', level=1)
    doc.add_paragraph('空间应用有效载荷的设计原则如下：')
    
    principles = [
        'a) 安全性、可靠性高：正常和故障情况下不危及航天员的安全和健康，不影响航天器安全及其飞行任务，不影响其他系统正常工作；在保证功能和性能达到规定要求的条件下，尽量使用经过飞行试验验证的、成熟的产品、部件、元器件及设计技术。',
        'b) 应用效益最大化：符合应用任务需求，在满足安全要求的前提下，确保应用任务成功性，实现应用效益最大化。',
        'c) 资源利用率高：遵循轻小化、集成化、模块化设计思想，提高有效载荷对平台资源的利用率。'
    ]
    
    for principle in principles:
        p = doc.add_paragraph()
        p.add_run(principle)
    
    # 7. 机械设计要求
    doc.add_heading('7 机械设计要求', level=1)
    
    # 7.1 结构设计
    doc.add_heading('7.1 结构设计', level=2)
    doc.add_paragraph('7.1.1 有效载荷的结构设计应满足力学环境(包括静载、动载、冲击、声振、加速度、压差、压力等)和安装接口要求。')
    doc.add_paragraph('7.1.2 有效载荷应采用相对刚性较大、质量分布均匀的结构设计，使其固有频率满足结构可靠性要求，避免模态耦合。')
    
    # 7.2 固连接口
    doc.add_heading('7.2 固连接口', level=2)
    doc.add_paragraph('7.2.1 有效载荷的固连接口应兼容空间站提供的标准接口。')
    doc.add_paragraph('7.2.2 有效载荷的固连接口应便于航天员操作。')

def _add_table_examples(doc):
    """添加表格示例"""
    # 添加表格标题
    doc.add_heading('表格示例', level=1)
    
    # 表1 舱内载荷规格参数
    p = doc.add_paragraph()
    p.add_run('表1 舱内载荷规格参数').bold = True
    
    # 创建舱内载荷规格表
    table = doc.add_table(rows=7, cols=4)
    table.style = 'Table Grid'
    
    # 表头
    header_cells = table.rows[0].cells
    for cell in header_cells:
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.font.bold = True
    
    header_cells[0].text = '舱内载荷规格'
    header_cells[1].text = '子规格'
    header_cells[2].text = '本体尺寸\n(宽×深×高)\nmm'
    header_cells[3].text = '质量\nkg'
    
    # 表格内容
    data = [
        ('SPU', '1倍单元', '437 mm×370 mm×190 mm', '≤30'),
        ('SPU', '2倍单元', '437 mm×370 mm×380 mm', '≤60'),
        ('SPU', '4倍单元', '437 mm×370 mm×760 mm', '≤120'),
        ('SDU', '1倍单元', '437 mm×525 mm×220 mm', '≤30'),
        ('SDU', '2倍单元', '437 mm×525 mm×440 mm', '≤60'),
        ('SDU', '3倍单元', '437 mm×525 mm×660 mm', '≤90')
    ]
    
    for i, (type_, subtype, size, weight) in enumerate(data):
        row = table.rows[i + 1].cells
        row[0].text = type_
        row[1].text = subtype
        row[2].text = size
        row[3].text = weight
    
    # 添加间隔
    doc.add_paragraph()
    
    # 表2 辐照度限值
    p = doc.add_paragraph()
    p.add_run('表2 辐照度限值').bold = True
    
    table = doc.add_table(rows=4, cols=4)
    table.style = 'Table Grid'
    
    # 表头
    header_cells = table.rows[0].cells
    for cell in header_cells:
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.font.bold = True
    
    header_cells[0].text = '接触时间'
    header_cells[1].text = '辐照度限值\nμW/cm²'
    header_cells[2].text = '接触时间'
    header_cells[3].text = '辐照度限值\nμW/cm²'
    
    # 表格内容
    data = [
        ('1000 s~10000 s', '10', '100 s~1000 s', '100'),
        ('10 s~100 s', '1000', '1 s~10 s', '10000'),
        ('0.1 s~1 s', '100000', '<0.1 s', '1000000')
    ]
    
    for i, (time1, limit1, time2, limit2) in enumerate(data):
        row = table.rows[i + 1].cells
        row[0].text = time1
        row[1].text = limit1
        row[2].text = time2
        row[3].text = limit2

def _add_references_and_appendices(doc):
    """添加参考文献和附录"""
    # 参考文献
    doc.add_heading('参考文献', level=1)
    
    references = [
        '[1] ISO 9000:2015 质量管理体系 基础和术语',
        '[2] ISO 9001:2015 质量管理体系 要求',
        '[3] JB/T 8421-2013 飞行器结构用元器件使用工艺要求',
        '[4] JB/T 8496-2011 航天器结构元件热处理规范'
    ]
    
    for ref in references:
        doc.add_paragraph(ref)
    
    # 附录A
    doc.add_heading('附录A\n（资料性）\n空间站有效载荷典型实例', level=1)
    
    doc.add_paragraph('本附录给出了空间站有效载荷的典型实例，供参考。')
    
    # 附录A.1
    doc.add_heading('A.1 舱内有效载荷', level=2)
    doc.add_paragraph('典型的舱内有效载荷包括：')
    
    examples = [
        'a) 材料科学研究设备：材料熔炼炉、生物反应器等；',
        'b) 生命科学研究设备：植物培养箱、动物饲养箱等；',
        'c) 空间技术试验设备：辐射环境探测仪、太空辐射测量仪等；'
    ]
    
    for example in examples:
        p = doc.add_paragraph()
        p.add_run(example)
    
    # 添加图片说明
    doc.add_paragraph('图A.1给出了舱内有效载荷的示例图。')
    doc.add_paragraph('[此处添加图片]')
    
    # 附录A.2
    doc.add_heading('A.2 舱外有效载荷', level=2)
    doc.add_paragraph('典型的舱外有效载荷包括：')
    
    examples = [
        'a) 天文观测设备：天文望远镜、γ射线探测器等；',
        'b) 地球观测设备：多光谱相机、高光谱成像仪等；',
        'c) 空间环境探测设备：空间粒子探测器、空间气象监测设备等；'
    ]
    
    for example in examples:
        p = doc.add_paragraph()
        p.add_run(example)

def _add_usage_instructions(doc):
    """添加使用说明"""
    doc.add_page_break()
    doc.add_heading('模板使用说明', level=1)
    
    instructions = [
        "1. 此模板专为生成空间站应用有效载荷通用设计要求文档而设计，遵循了GB/T 42044—2022的结构和格式。",
        "2. 使用此模板时，请保留文档的整体结构和格式，包括标题编号、段落样式和表格格式，只替换具体内容。",
        "3. 文档标题层次：",
        "   - 一级标题格式：'1 标题'（数字与标题文本之间有空格）",
        "   - 二级标题格式：'1.1 标题'",
        "   - 三级标题格式：'1.1.1 标题'",
        "4. 列表项编号格式：",
        "   - 一级列表项使用字母编号：'a) 内容'",
        "   - 二级列表项使用数字编号：'1) 内容'",
        "5. 表格应使用标准表格格式，包含表头和表号（如'表1 表格标题'）。",
        "6. 引用文件和参考文献应按照标准格式列出。",
        "7. 术语和定义应使用标准格式：'3.1 术语名称 定义内容'。",
        "8. 使用按照本模板编写的文档，可以被YAML提取工具以更高的准确率解析。"
    ]
    
    for instruction in instructions:
        doc.add_paragraph(instruction)
    
    # 添加模板文档符号说明
    doc.add_heading('符号和格式说明', level=2)
    
    symbols = [
        "【文本】：表示需要替换的内容",
        "表1、表2：表格编号应连续",
        "图A.1：附录中图片编号格式",
        "—：使用中文破折号，不要使用连字符-",
        "……：使用中文省略号",
        "※：特别注意事项标记"
    ]
    
    for symbol in symbols:
        doc.add_paragraph(symbol)
    
    # 格式检查清单
    doc.add_heading('文档格式检查清单', level=2)
    
    checklist = [
        "□ 文档标题和编号正确",
        "□ 段落编号连续完整",
        "□ 表格格式统一",
        "□ 引用文件格式正确",
        "□ 术语定义格式统一",
        "□ 列表项格式正确",
        "□ 空白行和缩进设置合理"
    ]
    
    for item in checklist:
        doc.add_paragraph(item)

def main():
    """主函数"""
    print("=" * 80)
    print("空间站应用有效载荷文档模板生成器")
    print("=" * 80)
    print()
    
    # 输出路径
    templates_dir = os.path.join(script_dir, "templates")
    os.makedirs(templates_dir, exist_ok=True)
    
    template_path = os.path.join(templates_dir, "space_station_payload_template.docx")
    
    # 创建模板
    print(f"开始创建标准文档模板...")
    result_path = create_space_station_document_template(template_path)
    
    if result_path:
        print(f"\n✅ 标准文档模板创建成功!")
        print(f"模板文件路径: {result_path}")
        print("\n请使用此模板创建标准化的空间站应用有效载荷文档，以确保YAML提取的准确性。")
    else:
        print(f"\n❌ 标准文档模板创建失败!")
    
    print("=" * 80)

if __name__ == "__main__":
    main() 