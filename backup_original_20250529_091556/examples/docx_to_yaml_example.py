#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
.docx文档到YAML模板转换示例

本示例演示如何使用DocxToYamlParser从现有的.docx文档中提取结构信息，
并生成对应的YAML配置模板，用于后续的报告自动生成。

功能包括：
- 解析现有.docx文档结构
- 识别标题、表格、图片等元素
- 生成对应的YAML配置模板
- 支持遥测数据模板增强
- 提供文档结构分析
"""

import os
import sys
import logging
from datetime import datetime

# 添加项目根目录到Python路径
project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, project_root)

from core.docx_to_yaml_parser import DocxToYamlParser
from docx import Document
from docx.shared import Inches

def setup_logging():
    """设置日志"""
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        handlers=[
            logging.StreamHandler(),
            logging.FileHandler('examples/docx_to_yaml_example.log', encoding='utf-8')
        ]
    )

def create_sample_docx_document():
    """创建示例.docx文档用于演示解析"""
    doc = Document()
    
    # 添加文档标题
    title = doc.add_heading('系统性能监控报告', 0)
    
    # 添加报告概述
    doc.add_paragraph('本报告基于2024年5月1日至5月2日期间的系统遥测数据，分析系统各项性能指标的变化趋势和统计特征。')
    
    # 添加一级章节
    doc.add_heading('1. 报告概述', level=1)
    doc.add_paragraph('分析时间段：2024年5月1日 00:00:00 至 2024年5月2日 23:59:59')
    doc.add_paragraph('本报告涵盖了CPU使用率、内存占用率、磁盘I/O等关键遥测指标。遥测代号包括：TM001（CPU使用率）、TM002（内存使用率）、TM003（磁盘I/O）。')
    
    # 添加二级章节 - 数据统计
    doc.add_heading('2. 遥测数据统计分析', level=1)
    doc.add_paragraph('以下表格展示了监控期间各遥测参数的统计信息：')
    
    # 添加遥测数据统计表格
    table = doc.add_table(rows=1, cols=7)
    table.style = 'Table Grid'
    
    # 表头
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = '遥测代号'
    hdr_cells[1].text = '数据点数'
    hdr_cells[2].text = '最大值'
    hdr_cells[3].text = '最小值'
    hdr_cells[4].text = '平均值'
    hdr_cells[5].text = '标准差'
    hdr_cells[6].text = '最新值'
    
    # 添加示例数据行
    sample_data = [
        ['TM001', '144', '95.2', '12.5', '45.8', '15.2', '38.9'],
        ['TM002', '144', '87.3', '8.9', '42.1', '12.8', '41.2'],
        ['TM003', '144', '98.7', '5.2', '35.6', '18.5', '29.8']
    ]
    
    for row_data in sample_data:
        row_cells = table.add_row().cells
        for i, value in enumerate(row_data):
            row_cells[i].text = value
    
    # 添加数据质量说明
    doc.add_paragraph('数据完整性检查：在分析期间，所有遥测代号的数据采集率均达到99%以上，数据质量良好。')
    
    # 添加趋势分析章节
    doc.add_heading('3. 数据趋势分析', level=1)
    doc.add_paragraph('本章节通过图表形式展示遥测数据TM001、TM002、TM003的时间序列变化趋势，帮助识别数据模式和异常情况。')
    
    # 添加图表说明段落
    doc.add_paragraph('图表1：遥测数据趋势图')
    doc.add_paragraph('[此处应插入遥测数据趋势图表]')
    doc.add_paragraph('从趋势图可以看出，系统性能在监控期间保持稳定，各项指标均在正常范围内波动。')
    
    # 添加系统配置章节
    doc.add_heading('4. 系统配置信息', level=1)
    doc.add_paragraph('以下为系统相关的配置和状态信息：')
    
    # 添加配置信息表格
    config_table = doc.add_table(rows=1, cols=3)
    config_table.style = 'Table Grid'
    
    config_hdr = config_table.rows[0].cells
    config_hdr[0].text = '配置项'
    config_hdr[1].text = '配置值'
    config_hdr[2].text = '说明'
    
    # 添加配置数据
    config_data = [
        ['采样频率', '1Hz', '数据采样频率'],
        ['缓冲区大小', '1024KB', '数据缓冲区大小'],
        ['保留天数', '30天', '数据保留天数'],
        ['告警阈值', '80%', '性能告警阈值']
    ]
    
    for config_row in config_data:
        row_cells = config_table.add_row().cells
        for i, value in enumerate(config_row):
            row_cells[i].text = value
    
    # 添加结论章节
    doc.add_heading('5. 分析结论', level=1)
    doc.add_paragraph('根据本次分析，系统运行状态良好，各项遥测指标均在预期范围内。建议继续保持当前监控策略，并关注TM003指标的波动情况。')
    doc.add_paragraph('报告生成完成。如有疑问或需要进一步分析，请联系系统管理员。本报告为自动生成，数据截止到报告生成时间。')
    
    # 保存文档
    docx_path = "examples/sample_performance_report.docx"
    doc.save(docx_path)
    
    return docx_path

def create_complex_sample_docx():
    """创建更复杂的示例文档"""
    doc = Document()
    
    # 文档标题
    doc.add_heading('网络设备巡检报告', 0)
    
    # 报告基本信息
    doc.add_paragraph('报告生成时间：2024年5月15日')
    doc.add_paragraph('巡检时间范围：2024年5月1日 - 2024年5月14日')
    
    # 概述
    doc.add_heading('一、巡检概述', level=1)
    doc.add_paragraph('本次巡检涵盖核心交换机、路由器、防火墙等关键网络设备，重点监控设备运行状态、性能指标和安全事件。')
    
    # 设备清单
    doc.add_heading('二、设备清单', level=1)
    device_table = doc.add_table(rows=1, cols=4)
    device_table.style = 'Table Grid'
    
    device_hdr = device_table.rows[0].cells
    device_hdr[0].text = '设备名称'
    device_hdr[1].text = '设备类型'
    device_hdr[2].text = 'IP地址'
    device_hdr[3].text = '运行状态'
    
    devices = [
        ['Core-SW-01', '核心交换机', '192.168.1.10', '正常'],
        ['Core-SW-02', '核心交换机', '192.168.1.11', '正常'],
        ['FW-01', '防火墙', '192.168.1.1', '正常'],
        ['Router-01', '路由器', '192.168.1.254', '告警']
    ]
    
    for device in devices:
        row_cells = device_table.add_row().cells
        for i, value in enumerate(device):
            row_cells[i].text = value
    
    # 性能分析
    doc.add_heading('三、性能分析', level=1)
    
    # 子章节：响应时间分析
    doc.add_heading('3.1 响应时间分析', level=2)
    doc.add_paragraph('监控期间各设备响应时间统计，遥测代号NET_RTT_001至NET_RTT_004：')
    
    response_table = doc.add_table(rows=1, cols=5)
    response_table.style = 'Table Grid'
    
    resp_hdr = response_table.rows[0].cells
    resp_hdr[0].text = '设备'
    resp_hdr[1].text = '平均响应时间(ms)'
    resp_hdr[2].text = '最大响应时间(ms)'
    resp_hdr[3].text = '最小响应时间(ms)'
    resp_hdr[4].text = '超时次数'
    
    response_data = [
        ['Core-SW-01', '1.2', '5.8', '0.8', '0'],
        ['Core-SW-02', '1.5', '6.2', '0.9', '1'],
        ['FW-01', '2.1', '8.5', '1.2', '0'],
        ['Router-01', '15.8', '45.2', '2.1', '5']
    ]
    
    for resp_data in response_data:
        row_cells = response_table.add_row().cells
        for i, value in enumerate(resp_data):
            row_cells[i].text = value
    
    # 子章节：带宽使用分析
    doc.add_heading('3.2 带宽使用分析', level=2)
    doc.add_paragraph('各设备端口带宽使用情况（遥测代号：NET_BW_001-NET_BW_008）：')
    doc.add_paragraph('图表2：网络带宽使用趋势图')
    doc.add_paragraph('[此处应插入带宽使用趋势图表]')
    
    # 故障分析
    doc.add_heading('四、故障分析', level=1)
    doc.add_paragraph('监控期间发现的故障和异常事件：')
    
    fault_table = doc.add_table(rows=1, cols=4)
    fault_table.style = 'Table Grid'
    
    fault_hdr = fault_table.rows[0].cells
    fault_hdr[0].text = '时间'
    fault_hdr[1].text = '设备'
    fault_hdr[2].text = '故障类型'
    fault_hdr[3].text = '处理状态'
    
    faults = [
        ['2024-05-03 14:30', 'Router-01', '响应超时', '已处理'],
        ['2024-05-07 09:15', 'Core-SW-02', '端口down', '已恢复'],
        ['2024-05-12 16:45', 'FW-01', '连接数告警', '监控中']
    ]
    
    for fault in faults:
        row_cells = fault_table.add_row().cells
        for i, value in enumerate(fault):
            row_cells[i].text = value
    
    # 建议
    doc.add_heading('五、优化建议', level=1)
    doc.add_paragraph('1. 建议对Router-01进行深入检查，响应时间异常偏高。')
    doc.add_paragraph('2. 增加对Core-SW-02端口状态的监控频率。')
    doc.add_paragraph('3. 考虑升级FW-01的连接数限制配置。')
    
    # 保存文档
    docx_path = "examples/sample_network_report.docx"
    doc.save(docx_path)
    
    return docx_path

def demonstrate_parsing(docx_path: str, parser: DocxToYamlParser):
    """演示文档解析过程"""
    logger = logging.getLogger(__name__)
    
    print(f"\n🔍 开始解析文档: {docx_path}")
    
    # 1. 分析文档结构
    print("\n📊 文档结构分析:")
    analysis = parser.analyze_document_structure(docx_path)
    for key, value in analysis.items():
        print(f"   {key}: {value}")
    
    # 2. 生成基础YAML模板
    print("\n⚙️ 生成基础YAML模板...")
    yaml_path = docx_path.replace('.docx', '_basic.yaml')
    yaml_config = parser.parse_docx_to_yaml(docx_path, yaml_path)
    print(f"   ✅ 基础模板已生成: {yaml_path}")
    
    # 3. 生成增强YAML模板（包含遥测信息）
    print("\n🚀 生成增强YAML模板...")
    enhanced_yaml_path = docx_path.replace('.docx', '_enhanced.yaml')
    telemetry_codes = ['TM001', 'TM002', 'TM003', 'NET_RTT_001', 'NET_BW_001']
    time_range = ('2024-05-01T00:00:00', '2024-05-14T23:59:59')
    
    success = parser.generate_enhanced_yaml_template(
        docx_path, enhanced_yaml_path, telemetry_codes, time_range
    )
    
    if success:
        print(f"   ✅ 增强模板已生成: {enhanced_yaml_path}")
    else:
        print(f"   ❌ 增强模板生成失败")
    
    return yaml_path, enhanced_yaml_path

def main():
    """主函数"""
    setup_logging()
    logger = logging.getLogger(__name__)
    
    try:
        # 创建输出目录
        os.makedirs("examples", exist_ok=True)
        
        print("🎯 .docx文档到YAML模板转换示例")
        print("=" * 50)
        
        # 创建解析器
        parser = DocxToYamlParser(enable_telemetry_detection=True)
        
        # 1. 创建并解析第一个示例文档
        print("\n📄 创建示例文档1: 系统性能监控报告")
        docx_path1 = create_sample_docx_document()
        print(f"   ✅ 文档已创建: {docx_path1}")
        
        yaml_path1, enhanced_yaml_path1 = demonstrate_parsing(docx_path1, parser)
        
        # 2. 创建并解析第二个示例文档
        print("\n📄 创建示例文档2: 网络设备巡检报告")
        docx_path2 = create_complex_sample_docx()
        print(f"   ✅ 文档已创建: {docx_path2}")
        
        yaml_path2, enhanced_yaml_path2 = demonstrate_parsing(docx_path2, parser)
        
        # 3. 显示生成的文件摘要
        print("\n📋 生成文件摘要:")
        print("=" * 30)
        
        generated_files = [
            ("原始文档1", docx_path1),
            ("基础YAML1", yaml_path1),
            ("增强YAML1", enhanced_yaml_path1),
            ("原始文档2", docx_path2),
            ("基础YAML2", yaml_path2),
            ("增强YAML2", enhanced_yaml_path2)
        ]
        
        for desc, path in generated_files:
            if os.path.exists(path):
                size = os.path.getsize(path)
                print(f"   📁 {desc}: {path} ({size} bytes)")
            else:
                print(f"   ❌ {desc}: {path} (文件不存在)")
        
        # 4. 显示使用说明
        print("\n💡 使用说明:")
        print("   1. 生成的YAML文件可以直接用于YamlReportGenerator")
        print("   2. 增强版本包含了具体的遥测代号和时间范围")
        print("   3. 可以根据需要手动调整YAML配置")
        print("   4. 支持解析标题、表格、图片等多种元素")
        
        # 5. 展示如何命令行使用
        print("\n🔧 命令行使用示例:")
        print("   # 仅分析文档结构")
        print(f"   python core/docx_to_yaml_parser.py {docx_path1} --analyze")
        print("\n   # 生成基础YAML模板")
        print(f"   python core/docx_to_yaml_parser.py {docx_path1} -o output.yaml")
        print("\n   # 生成增强YAML模板")
        print(f"   python core/docx_to_yaml_parser.py {docx_path1} -o output.yaml \\")
        print("          --telemetry-codes TM001,TM002,TM003 \\")
        print("          --start-time 2024-05-01T00:00:00 \\")
        print("          --end-time 2024-05-14T23:59:59")
        
        print("\n✅ 示例程序运行完成!")
        
    except Exception as e:
        logger.error(f"程序执行出错: {e}")
        print(f"❌ 程序执行出错: {e}")

if __name__ == "__main__":
    main() 