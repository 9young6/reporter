#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
空间站应用有效载荷示例文档生成器

基于标准模板创建一个示例文档，包含原始文档的部分内容但使用规范化的格式
"""

import os
import sys
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import logging
import shutil

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# 添加项目根目录到路径
script_dir = os.path.dirname(os.path.abspath(__file__))
if script_dir not in sys.path:
    sys.path.insert(0, script_dir)

def create_sample_document(template_path, output_path):
    """基于模板创建示例文档"""
    
    logger.info(f"开始创建示例文档: {output_path}")
    
    # 确保模板存在
    if not os.path.exists(template_path):
        logger.error(f"模板文件不存在: {template_path}")
        return None
    
    # 复制模板
    shutil.copy2(template_path, output_path)
    
    # 打开文档
    doc = docx.Document(output_path)
    
    # 更新文档内容
    _update_document_content(doc)
    
    # 保存文档
    doc.save(output_path)
    logger.info(f"示例文档已创建: {output_path}")
    
    return output_path

def _update_document_content(doc):
    """更新文档内容"""
    
    # 查找并替换文档中的占位符内容
    for para in doc.paragraphs:
        if "【填写起草单位】" in para.text:
            para.text = para.text.replace("【填写起草单位】", "中国航天科技集团有限公司第五研究院、中国空间技术研究院、北京空间科技信息研究所")
        elif "【填写起草人】" in para.text:
            para.text = para.text.replace("【填写起草人】", "张三、李四、王五、赵六、钱七、孙八")
        elif "GB/T   XXXXX—20XX" in para.text:
            para.text = para.text.replace("GB/T   XXXXX—20XX", "GB/T 42044—2022")
        elif "20XX-XX-XX发布" in para.text:
            para.text = para.text.replace("20XX-XX-XX发布", "2022-11-09发布")
        elif "20XX-XX-XX实施" in para.text:
            para.text = para.text.replace("20XX-XX-XX实施", "2023-06-01实施")
    
    # 更新范围部分内容
    _update_section_content(doc, "1 范围", [
        "本文件规定了空间站应用有效载荷的设计依据、设计原则、有效载荷分类、有效载荷通用设计及验证要求。",
        "本文件适用于空间站舱内外应用有效载荷的设计和验证。随货运飞船或载人飞船上行的有效载荷，随载人飞船下行的有效载荷，以及在货运飞船、载人飞船及货物气闸舱开展在轨实(试)验的有效载荷可参照使用。"
    ])
    
    # 更新术语和定义部分内容
    _update_section_content(doc, "3 术语和定义", [
        "GB/T 30114.1界定的术语和定义适用于本文件。",
        "下列术语和定义适用于本文件。"
    ])
    
    # 添加更多术语
    _add_terms(doc, [
        ("3.3", "有效载荷分系统", "空间站应用任务系统的组成部分，由有效载荷和地面支持设备组成"),
        ("3.4", "有效载荷舱外管理设备", "安装在空间站舱外，用于实现对舱外有效载荷的电源分配、数据管理、热控制等功能的设备"),
        ("3.5", "标准接口", "空间站为有效载荷提供的标准化的机械、电气、数据、软件等接口")
    ])
    
    # 更新有效载荷分类部分内容
    _update_section_content(doc, "4 有效载荷分类", [
        "有效载荷分类如下："
    ])
    
    # 更新舱内载荷部分内容
    _update_section_content(doc, "4.1 舱内载荷", [
        "舱内载荷主要用于在空间站舱内开展空间科学研究、技术试验和应用等任务。根据安装方式和接口特点，舱内载荷可分为：",
        "a) 实验柜标准载荷单元(SPU)：采用背板固定安装在舱内科学实验柜或舱内空置机柜内，具有标准接口和包络，用于实现特定科学实验目标的实验装置；",
        "b) 实验柜标准抽屉单元(SDU)：采用标准导轨安装在舱内科学实验柜或舱内空置机柜内，具有标准接口和包络，用于实现特定科学实验目标的实验装置；",
        "c) 舱内独立载荷：不安装在实验柜内，独立安装在舱内其他位置的载荷；",
        "d) 舱内标准单元载荷：安装在舱内标准接口板上的载荷。"
    ])
    
    # 更新舱外载荷部分内容
    _update_section_content(doc, "4.2 舱外载荷", [
        "舱外载荷主要用于在空间站舱外开展空间科学研究、技术试验、地球观测等任务。根据安装方式和接口特点，舱外载荷可分为：",
        "a) 舱外暴露平台标准载荷单元(ESU)：安装在舱外暴露平台上，具有标准接口和包络，用于实现特定科学实验目标的实验装置；",
        "b) 舱外独立载荷：不安装在舱外暴露平台上，独立安装在舱外其他位置的载荷。"
    ])
    
    # 更新设计依据部分内容
    _update_section_content(doc, "5 设计依据", [
        "空间站应用有效载荷的主要设计依据为研制任务书、研制技术要求、接口要求和设计规范。",
        "a) 研制任务书：明确有效载荷的研制目标、主要技术指标、研制进度等要求；",
        "b) 研制技术要求：明确有效载荷的功能、性能、可靠性、安全性、环境适应性等技术要求；",
        "c) 接口要求：明确有效载荷与空间站之间的机械、电气、数据、软件等接口要求；",
        "d) 设计规范：包括国家标准、行业标准、企业标准等相关设计规范。"
    ])
    
    # 更新设计原则部分内容
    _update_section_content(doc, "6 设计原则", [
        "空间站应用有效载荷的设计原则如下：",
        "a) 安全性、可靠性高：正常和故障情况下不危及航天员的安全和健康，不影响航天器安全及其飞行任务，不影响其他系统正常工作；在保证功能和性能达到规定要求的条件下，尽量使用经过飞行试验验证的、成熟的产品、部件、元器件及设计技术。",
        "b) 应用效益最大化：符合应用任务需求，在满足安全要求的前提下，确保应用任务成功性，实现应用效益最大化。",
        "c) 资源利用率高：遵循轻小化、集成化、模块化设计思想，提高有效载荷对平台资源的利用率。",
        "d) 操作便捷性好：便于航天员操作，减轻航天员工作负荷。",
        "e) 维修性好：便于在轨维修、更换和升级。"
    ])
    
    # 更新机械设计要求部分内容
    _update_section_content(doc, "7 机械设计要求", [
        "有效载荷的机械设计应满足以下要求。"
    ])
    
    # 更新结构设计部分内容
    _update_section_content(doc, "7.1 结构设计", [
        "有效载荷的结构设计应满足以下要求："
    ])
    
    # 添加结构设计详细要求
    _add_numbered_paragraphs(doc, "7.1", [
        "有效载荷的结构设计应满足力学环境(包括静载、动载、冲击、声振、加速度、压差、压力等)和安装接口要求。",
        "有效载荷应采用相对刚性较大、质量分布均匀的结构设计，使其固有频率满足结构可靠性要求，避免模态耦合。",
        "有效载荷应考虑在轨运行期间的热变形对结构的影响。",
        "有效载荷结构设计应便于安装、拆卸和维修。",
        "需要舱内转运的载荷尺寸应不大于舱间转移通道通径780 mm(局部切边)的尺寸约束。"
    ])
    
    # 更新固连接口部分内容
    _update_section_content(doc, "7.2 固连接口", [
        "有效载荷的固连接口应满足以下要求："
    ])
    
    # 添加固连接口详细要求
    _add_numbered_paragraphs(doc, "7.2", [
        "有效载荷的固连接口应兼容空间站提供的标准接口。",
        "有效载荷的固连接口应便于航天员操作。",
        "有效载荷的固连接口应具有足够的强度和刚度，能够承受预期的载荷。",
        "有效载荷的固连接口应考虑热膨胀系数匹配问题，避免因温度变化导致的应力集中。"
    ])
    
    # 更新舱内载荷规格表
    _update_table_content(doc, "表1 舱内载荷规格参数", [
        ['SPU', '1倍单元', '437 mm×370 mm×190 mm', '≤30'],
        ['SPU', '2倍单元', '437 mm×370 mm×380 mm', '≤60'],
        ['SPU', '4倍单元', '437 mm×370 mm×760 mm', '≤120'],
        ['SDU', '1倍单元', '437 mm×525 mm×220 mm', '≤30'],
        ['SDU', '2倍单元', '437 mm×525 mm×440 mm', '≤60'],
        ['SDU', '3倍单元', '437 mm×525 mm×660 mm', '≤90']
    ])

def _update_section_content(doc, section_title, content_list):
    """更新特定章节的内容"""
    
    # 查找章节标题
    section_found = False
    for i, para in enumerate(doc.paragraphs):
        if para.text == section_title:
            section_found = True
            section_index = i
            break
    
    if not section_found:
        logger.warning(f"未找到章节: {section_title}")
        return
    
    # 删除章节标题后的现有内容
    next_para = doc.paragraphs[section_index + 1]
    if "模板使用说明" not in next_para.text and "符号和格式说明" not in next_para.text:
        next_para.text = ""
    
    # 添加新内容
    for text in content_list:
        if not next_para.text:
            next_para.text = text
        else:
            p = doc.add_paragraph(text)
            # 插入到正确的位置
            p._element.addprevious(next_para._element)
            next_para = p

def _add_terms(doc, terms):
    """添加术语和定义"""
    
    # 查找术语和定义章节
    section_found = False
    for i, para in enumerate(doc.paragraphs):
        if para.text == "3 术语和定义":
            section_found = True
            section_index = i
            break
    
    if not section_found:
        logger.warning("未找到术语和定义章节")
        return
    
    # 查找最后一个术语
    last_term_index = section_index
    for i in range(section_index + 1, len(doc.paragraphs)):
        if doc.paragraphs[i].text.startswith("3."):
            last_term_index = i
    
    # 添加新术语
    for term_id, term, definition in terms:
        p = doc.add_paragraph()
        p.add_run(f"{term_id} ").bold = True
        p.add_run(f"{term}\n").bold = True
        p.add_run(definition)
        
        # 插入到正确的位置
        if last_term_index < len(doc.paragraphs) - 1:
            p._element.addnext(doc.paragraphs[last_term_index + 1]._element)
        last_term_index += 1

def _add_numbered_paragraphs(doc, section_prefix, paragraphs):
    """添加编号段落"""
    
    # 查找章节
    section_found = False
    section_index = 0
    for i, para in enumerate(doc.paragraphs):
        if para.text.startswith(f"{section_prefix} ") or para.text == f"{section_prefix} 结构设计" or para.text == f"{section_prefix} 固连接口":
            section_found = True
            section_index = i
            break
    
    if not section_found:
        logger.warning(f"未找到章节: {section_prefix}")
        return
    
    # 添加编号段落
    for i, text in enumerate(paragraphs):
        p = doc.add_paragraph()
        p.add_run(f"{section_prefix}.{i+1} ").bold = True
        p.add_run(text)
        
        # 插入到正确的位置
        if i == 0:
            p._element.addnext(doc.paragraphs[section_index + 1]._element)
        else:
            p._element.addprevious(doc.paragraphs[section_index + 1]._element)

def _update_table_content(doc, table_title, data):
    """更新表格内容"""
    
    # 查找表格标题
    table_found = False
    table_index = 0
    for i, para in enumerate(doc.paragraphs):
        if table_title in para.text:
            table_found = True
            table_index = i
            break
    
    if not table_found:
        logger.warning(f"未找到表格: {table_title}")
        return
    
    # 查找表格
    table = None
    for i, tbl in enumerate(doc.tables):
        if i == 0:  # 假设是第一个表格
            table = tbl
            break
    
    if not table:
        logger.warning("未找到表格")
        return
    
    # 更新表格内容
    for i, row_data in enumerate(data):
        if i + 1 < len(table.rows):  # 跳过表头
            for j, cell_data in enumerate(row_data):
                if j < len(table.rows[i + 1].cells):
                    table.rows[i + 1].cells[j].text = cell_data

def main():
    """主函数"""
    print("=" * 80)
    print("空间站应用有效载荷示例文档生成器")
    print("=" * 80)
    print()
    
    # 文件路径
    templates_dir = os.path.join(script_dir, "templates")
    output_dir = os.path.join(script_dir, "output")
    os.makedirs(output_dir, exist_ok=True)
    
    template_path = os.path.join(templates_dir, "space_station_payload_template.docx")
    output_path = os.path.join(output_dir, "空间站应用有效载荷通用设计要求_示例.docx")
    
    # 检查模板是否存在
    if not os.path.exists(template_path):
        print(f"❌ 模板文件不存在: {template_path}")
        print("请先运行 create_docx_template.py 生成模板文件")
        return
    
    # 创建示例文档
    print(f"开始创建示例文档...")
    result_path = create_sample_document(template_path, output_path)
    
    if result_path:
        print(f"\n✅ 示例文档创建成功!")
        print(f"文档路径: {result_path}")
        print("\n此示例文档使用了标准化的格式，应该能够被YAML提取工具以更高的准确率解析。")
    else:
        print(f"\n❌ 示例文档创建失败!")
    
    print("=" * 80)

if __name__ == "__main__":
    main() 