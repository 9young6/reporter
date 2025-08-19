#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
基于YAML配置的遥测数据报告生成示例

本示例演示如何使用YAML配置文件生成包含遥测数据的报告，包括：
- 数据库连接和遥测数据查询
- 根据YAML配置动态生成报告内容
- 集成图表生成和表格数据
- AI文字润色（可选）
"""

import os
import sys
import logging
from datetime import datetime, timedelta

# 添加项目根目录到Python路径
project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, project_root)

from core.database_connector import DatabaseConnector
from core.yaml_report_generator import YamlReportGenerator
from core.ai_text_polisher import AITextPolisher, MockTextPolisher

def setup_logging():
    """设置日志"""
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        handlers=[
            logging.StreamHandler(),
            logging.FileHandler('examples/yaml_report_example.log', encoding='utf-8')
        ]
    )

def create_sample_yaml_config():
    """创建示例YAML配置文件"""
    yaml_config = """
report_order:
  - title: "遥测数据分析报告"
    level: 1
    content: "本报告分析了2024年5月1日至5月2日期间的遥测数据变化趋势和统计特征。通过对关键遥测参数的监控和分析，为系统运行状态评估提供数据支持。"

  - section:
    - title: "1. 报告概述"
      level: 2
      content: "本章节概述了报告的分析范围、数据来源和主要发现。分析期间系统运行稳定，各项关键指标均在正常范围内。"
    
    - text: "分析时间段：2024年5月1日 00:00:00 至 2024年5月2日 23:59:59"
      enable_polishing: true

  - section:
    - title: "2. 遥测数据统计"
      level: 2
      content: "本章节提供遥测数据的统计分析，包括最大值、最小值、平均值等关键指标。"
    
    - table:
      - type: "range_query"
        telemetry_codes: "TM001,TM002,TM003"
        start_time: "2024-05-01T00:00:00"
        end_time: "2024-05-02T23:59:59"

  - section:
    - title: "3. 数据趋势分析"
      level: 2
      content: "本章节通过图表形式展示遥测数据的时间序列变化趋势，帮助识别数据模式和异常情况。"
    
    - image:
      - type: "telemetry"
        telemetry_codes: "TM001,TM002,TM003"
        start_time: "2024-05-01T00:00:00"
        end_time: "2024-05-02T23:59:59"
        title: "遥测数据趋势图"
        width_cm: 15

  - section:
    - title: "4. 系统配置信息"
      level: 2
      content: "本章节展示系统相关的配置和状态信息。"
    
    - table:
      - type: "direct_query"
        table_name: "system_config"
        columns: ["config_name", "config_value", "description"]
        condition: "status = 'active'"

  - section:
    - title: "5. 数据质量评估"
      level: 2
      content: "本章节评估数据的完整性和质量状况。"
    
    - text: "数据完整性检查：在分析期间，所有遥测代号的数据采集率均达到99%以上，数据质量良好。"
      enable_polishing: true

  - text: "报告生成完成。如有疑问或需要进一步分析，请联系系统管理员。本报告为自动生成，数据截止到报告生成时间。"
    enable_polishing: true
"""
    
    config_path = "examples/sample_telemetry_config.yaml"
    with open(config_path, 'w', encoding='utf-8') as f:
        f.write(yaml_config.strip())
    
    return config_path

def create_sample_docx_template():
    """创建示例docx模板文件"""
    from docxtpl import DocxTemplate
    from docx import Document
    from docx.shared import Inches
    
    # 创建基础文档
    doc = Document()
    
    # 添加标题
    doc.add_heading('{{title_level_1_0}}', 0)
    
    # 添加内容段落
    doc.add_paragraph('{{content_0}}')
    
    # 添加二级标题
    doc.add_heading('{{title_level_2_0}}', 1)
    doc.add_paragraph('{{content_1}}')
    doc.add_paragraph('{{text_0}}')
    
    # 添加二级标题
    doc.add_heading('{{title_level_2_1}}', 1)
    doc.add_paragraph('{{content_2}}')
    
    # 添加表格占位符
    doc.add_paragraph('遥测数据统计表：')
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
    
    # 表格数据行（使用Jinja2循环）
    doc.add_paragraph('{% for item in table_data_0 %}')
    row_cells = table.add_row().cells
    doc.add_paragraph('{{item.遥测代号}} | {{item.数据点数}} | {{item.最大值}} | {{item.最小值}} | {{item.平均值}} | {{item.标准差}} | {{item.最新值}}')
    doc.add_paragraph('{% endfor %}')
    
    # 添加趋势分析章节
    doc.add_heading('{{title_level_2_2}}', 1)
    doc.add_paragraph('{{content_3}}')
    
    # 添加图片占位符
    doc.add_paragraph('{{image_0}}')
    doc.add_paragraph('图表说明：{{image_desc_0}}')
    
    # 添加系统配置章节
    doc.add_heading('{{title_level_2_3}}', 1)
    doc.add_paragraph('{{content_4}}')
    
    # 系统配置表格
    doc.add_paragraph('系统配置信息：')
    config_table = doc.add_table(rows=1, cols=3)
    config_table.style = 'Table Grid'
    
    config_hdr = config_table.rows[0].cells
    config_hdr[0].text = '配置项'
    config_hdr[1].text = '配置值'
    config_hdr[2].text = '说明'
    
    doc.add_paragraph('{% for item in table_data_1 %}')
    doc.add_paragraph('{{item.config_name}} | {{item.config_value}} | {{item.description}}')
    doc.add_paragraph('{% endfor %}')
    
    # 添加数据质量评估章节
    doc.add_heading('{{title_level_2_4}}', 1)
    doc.add_paragraph('{{content_5}}')
    doc.add_paragraph('{{text_1}}')
    
    # 添加结论
    doc.add_paragraph('{{text_2}}')
    
    template_path = "examples/telemetry_report_template.docx"
    doc.save(template_path)
    
    return template_path

def create_sample_database_data():
    """创建示例数据库数据（模拟）"""
    import sqlite3
    import random
    
    # 创建SQLite数据库用于演示
    db_path = "examples/sample_telemetry.db"
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    
    try:
        # 创建遥测数据表
        telemetry_codes = ['TM001', 'TM002', 'TM003']
        
        for code in telemetry_codes:
            cursor.execute(f'''
                CREATE TABLE IF NOT EXISTS `{code}` (
                    Time TIMESTAMP,
                    Value REAL
                )
            ''')
            
            # 插入示例数据
            start_time = datetime(2024, 5, 1)
            for i in range(48):  # 48小时的数据
                timestamp = start_time + timedelta(hours=i)
                # 生成模拟数据：正弦波加噪声
                base_value = 50 + 30 * (0.5 + 0.5 * (i / 48))
                noise = random.uniform(-5, 5)
                value = base_value + noise
                
                cursor.execute(f'''
                    INSERT INTO `{code}` (Time, Value) VALUES (?, ?)
                ''', (timestamp.strftime('%Y-%m-%d %H:%M:%S'), value))
        
        # 创建系统配置表
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS system_config (
                config_name TEXT,
                config_value TEXT,
                description TEXT,
                status TEXT
            )
        ''')
        
        # 插入配置数据
        configs = [
            ('sampling_rate', '1Hz', '数据采样频率', 'active'),
            ('buffer_size', '1024KB', '数据缓冲区大小', 'active'),
            ('retention_days', '30', '数据保留天数', 'active'),
            ('alert_threshold', '80%', '告警阈值', 'active'),
            ('backup_enabled', 'true', '备份功能状态', 'active'),
        ]
        
        for config in configs:
            cursor.execute('''
                INSERT INTO system_config (config_name, config_value, description, status) 
                VALUES (?, ?, ?, ?)
            ''', config)
        
        conn.commit()
        logging.info(f"示例数据库已创建: {db_path}")
        
    finally:
        conn.close()
    
    return db_path

def main():
    """主函数"""
    setup_logging()
    logger = logging.getLogger(__name__)
    
    try:
        # 创建输出目录
        os.makedirs("examples", exist_ok=True)
        os.makedirs("output/charts", exist_ok=True)
        
        logger.info("开始YAML配置报告生成示例")
        
        # 1. 创建示例数据库
        logger.info("创建示例数据库...")
        db_path = create_sample_database_data()
        
        # 2. 创建数据库连接
        logger.info("连接数据库...")
        db_connector = DatabaseConnector('sqlite', database=db_path)
        if not db_connector.connect():
            raise Exception("数据库连接失败")
        
        # 3. 创建AI文字润色器（使用模拟模式）
        logger.info("初始化AI文字润色器...")
        # 可以替换为真实的OpenAI API
        text_polisher = MockTextPolisher()
        
        # 4. 创建YAML报告生成器
        logger.info("初始化YAML报告生成器...")
        yaml_generator = YamlReportGenerator(db_connector, text_polisher)
        
        # 5. 生成示例YAML配置文件
        logger.info("创建示例YAML配置文件...")
        yaml_config_path = create_sample_yaml_config()
        
        # 6. 创建示例docx模板
        logger.info("创建示例docx模板...")
        template_path = create_sample_docx_template()
        
        # 7. 准备基础变量
        base_variables = {
            'report_date': datetime.now().strftime('%Y年%m月%d日'),
            'generated_time': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'report_version': '1.0'
        }
        
        # 8. 生成报告
        logger.info("生成YAML配置报告...")
        output_path = "output/yaml_telemetry_report.docx"
        
        success = yaml_generator.generate_report_from_yaml(
            yaml_config_path,
            template_path,
            output_path,
            base_variables
        )
        
        if success:
            logger.info(f"报告生成成功: {output_path}")
            print(f"\n✅ 报告生成成功!")
            print(f"📁 输出文件: {output_path}")
            print(f"📋 配置文件: {yaml_config_path}")
            print(f"📄 模板文件: {template_path}")
            print(f"🗄️ 数据库文件: {db_path}")
            
            # 显示生成的数据统计
            print(f"\n📊 生成的内容:")
            print(f"   - 图片数量: {yaml_generator.image_counter}")
            print(f"   - 表格数量: {yaml_generator.table_counter}")
            print(f"   - 数据变量: {len(yaml_generator.report_data)}")
            
        else:
            logger.error("报告生成失败")
            print("❌ 报告生成失败，请检查日志获取详细信息")
        
        # 9. 生成示例YAML配置文件（供参考）
        sample_yaml_path = "examples/sample_yaml_config_template.yaml"
        yaml_generator.generate_sample_yaml_config(sample_yaml_path)
        logger.info(f"示例YAML配置模板已生成: {sample_yaml_path}")
        
    except Exception as e:
        logger.error(f"程序执行出错: {e}")
        print(f"❌ 程序执行出错: {e}")
        
    finally:
        # 清理数据库连接
        try:
            if 'db_connector' in locals():
                db_connector.close()
        except:
            pass

if __name__ == "__main__":
    main() 