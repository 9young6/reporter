#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
空间站应用有效载荷报告生成脚本

从已提取的YAML配置中生成空间站应用有效载荷报告
"""

import os
import sys
import yaml
import logging
import sqlite3
from datetime import datetime

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# 添加项目根目录到路径
script_dir = os.path.dirname(os.path.abspath(__file__))
if script_dir not in sys.path:
    sys.path.insert(0, script_dir)

# 导入必要模块
from core.yaml_report_generator import YamlReportGenerator
from core.database_connector import create_database_connector
from core.ai_text_polisher import MockTextPolisher

def generate_space_station_report():
    """从YAML配置生成空间站应用有效载荷报告"""
    # YAML配置路径
    yaml_path = os.path.join(script_dir, "output", "空间站应用有效载荷通用设计要求.yaml")
    
    # 确认YAML文件存在
    if not os.path.exists(yaml_path):
        logger.error(f"YAML配置文件不存在: {yaml_path}")
        return False
    
    # 输出报告路径
    output_dir = os.path.join(script_dir, "output")
    os.makedirs(output_dir, exist_ok=True)
    
    md_output_path = os.path.join(output_dir, "空间站应用有效载荷通用设计要求.md")
    
    try:
        # 创建模拟数据库连接（使用直接SQLite连接而不是数据库连接器）
        db_path = os.path.join(output_dir, "temp_space_station.db")
        if os.path.exists(db_path):
            os.remove(db_path)
            
        conn = sqlite3.connect(db_path)
        
        # 创建模拟的数据表
        create_sample_tables(conn)
        
        # 创建数据库连接器
        db_config = {'database': db_path}
        db_connector = create_database_connector('sqlite', db_config)
        db_connector.connect()
        
        # 创建文本润色器
        text_polisher = MockTextPolisher()
        
        # 创建报告生成器
        generator = YamlReportGenerator(db_connector, text_polisher)
        
        # 基础变量
        base_variables = {
            'report_date': datetime.now().strftime('%Y-%m-%d'),
            'author': '国家标准化管理委员会',
            'revision': 'GB/T 42044—2022',
            'company_name': '中华人民共和国国家标准'
        }
        
        # 生成Markdown报告
        logger.info(f"开始生成Markdown报告: {md_output_path}")
        success = generator.generate_report_from_yaml(
            yaml_config_path=yaml_path,
            template_path='markdown',
            output_path=md_output_path,
            base_variables=base_variables
        )
        
        if success:
            logger.info(f"Markdown报告生成成功: {md_output_path}")
            
            # 尝试生成DOCX报告
            docx_output_path = os.path.join(output_dir, "空间站应用有效载荷通用设计要求.docx")
            
            # 检查是否有DOCX模板
            template_dir = os.path.join(script_dir, "templates")
            docx_template = os.path.join(template_dir, "report_template.docx")
            
            if os.path.exists(docx_template):
                logger.info(f"开始生成DOCX报告: {docx_output_path}")
                
                docx_success = generator.generate_report_from_yaml(
                    yaml_config_path=yaml_path,
                    template_path=docx_template,
                    output_path=docx_output_path,
                    base_variables=base_variables
                )
                
                if docx_success:
                    logger.info(f"DOCX报告生成成功: {docx_output_path}")
                else:
                    logger.error("DOCX报告生成失败")
            else:
                logger.warning(f"DOCX模板不存在，跳过DOCX报告生成: {docx_template}")
            
            # 断开数据库连接
            db_connector.disconnect()
            
            # 清理临时数据库
            if os.path.exists(db_path):
                os.remove(db_path)
                
            return True
        else:
            logger.error("Markdown报告生成失败")
            
            # 清理临时数据库
            if os.path.exists(db_path):
                os.remove(db_path)
                
            return False
    
    except Exception as e:
        logger.exception(f"生成报告时出错: {e}")
        return False

def create_sample_tables(conn):
    """创建示例数据表"""
    try:
        cursor = conn.cursor()
        
        # 创建表格1
        cursor.execute("""
        CREATE TABLE IF NOT EXISTS table_1 (
            id INTEGER PRIMARY KEY,
            舱内载荷规格1 TEXT,
            舱内载荷规格2 TEXT,
            本体尺寸 TEXT,
            质量 TEXT
        )
        """)
        
        # 插入表格1数据
        insert_table1_data = [
            ('SPU', '1倍单元', '437 mm×370 mm×190 mm', '≤30'),
            ('SPU', '2倍单元', '437 mm×370 mm×380 mm', '≤60'),
            ('SPU', '4倍单元', '437 mm×370 mm×760 mm', '≤120'),
            ('SDU', '1倍单元', '437 mm×525 mm×220 mm', '≤30'),
            ('SDU', '2倍单元', '437 mm×525 mm×440 mm', '≤60'),
            ('SDU', '3倍单元', '437 mm×525 mm×660 mm', '≤90')
        ]
        
        for item in insert_table1_data:
            cursor.execute(
                "INSERT INTO table_1 (舱内载荷规格1, 舱内载荷规格2, 本体尺寸, 质量) VALUES (?, ?, ?, ?)",
                item
            )
        
        # 创建表格2
        cursor.execute("""
        CREATE TABLE IF NOT EXISTS table_2 (
            id INTEGER PRIMARY KEY,
            舱内载荷规格1 TEXT,
            舱内载荷规格2 TEXT,
            本体尺寸 TEXT,
            质量 TEXT
        )
        """)
        
        # 插入表格2数据
        insert_table2_data = [
            ('舱内标准单元载荷', 'I型', '520 mm×345 mm×302 mm', '≤20'),
            ('舱内标准单元载荷', 'Ⅱ型', '520 mm×260 mm×302 mm', '≤15'),
            ('舱内标准单元载荷', 'Ⅲ型', '520 mm×165 mm×302 mm', '≤10'),
            ('舱内标准单元载荷', 'IV型', '260 mm×165 mm×302 mm', '≤5')
        ]
        
        for item in insert_table2_data:
            cursor.execute(
                "INSERT INTO table_2 (舱内载荷规格1, 舱内载荷规格2, 本体尺寸, 质量) VALUES (?, ?, ?, ?)",
                item
            )
        
        # 创建表格3
        cursor.execute("""
        CREATE TABLE IF NOT EXISTS table_3 (
            id INTEGER PRIMARY KEY,
            接触时间1 TEXT,
            辐照度限值1 TEXT,
            接触时间2 TEXT,
            辐照度限值2 TEXT
        )
        """)
        
        # 插入表格3数据
        insert_table3_data = [
            ('1000 s~10000 s', '10', '100 s~1000 s', '100'),
            ('10 s~100 s', '1000', '1 s~10 s', '10000'),
            ('0.1 s~1 s', '100000', '<0.1 s', '1000000')
        ]
        
        for item in insert_table3_data:
            cursor.execute(
                "INSERT INTO table_3 (接触时间1, 辐照度限值1, 接触时间2, 辐照度限值2) VALUES (?, ?, ?, ?)",
                item
            )
        
        # 提交事务
        conn.commit()
        
        logger.info("样例数据表创建完成")
        return True
    
    except Exception as e:
        logger.exception(f"创建样例数据表时出错: {e}")
        return False

def analyze_yaml_structure():
    """分析YAML文件结构"""
    yaml_path = os.path.join(script_dir, "output", "空间站应用有效载荷通用设计要求.yaml")
    
    if not os.path.exists(yaml_path):
        logger.error(f"YAML配置文件不存在: {yaml_path}")
        return False
    
    try:
        # 读取YAML文件
        with open(yaml_path, 'r', encoding='utf-8') as f:
            yaml_data = yaml.safe_load(f)
        
        # 分析YAML结构
        if 'report_order' in yaml_data:
            sections = 0
            titles = 0
            tables = 0
            text_blocks = 0
            
            for item in yaml_data['report_order']:
                if isinstance(item, dict):
                    if 'type' in item and item['type'] == 'title':
                        titles += 1
                    elif 'type' in item and item['type'] == 'table':
                        tables += 1
                    elif 'enable_polishing' in item:
                        text_blocks += 1
                elif isinstance(item, list):
                    sections += 1
            
            logger.info(f"YAML文件分析结果:")
            logger.info(f"  标题数量: {titles}")
            logger.info(f"  章节数量: {sections}")
            logger.info(f"  表格数量: {tables}")
            logger.info(f"  文本块数量: {text_blocks}")
            logger.info(f"  报告项总数: {len(yaml_data['report_order'])}")
            
            return True
        else:
            logger.error("YAML文件格式不正确，缺少report_order键")
            return False
    
    except Exception as e:
        logger.exception(f"分析YAML文件时出错: {e}")
        return False

def main():
    """主函数"""
    print("=" * 80)
    print("空间站应用有效载荷报告生成工具")
    print("=" * 80)
    print()
    
    # 分析YAML结构
    print("分析YAML文件结构...")
    analyze_yaml_structure()
    print()
    
    # 生成报告
    print("开始生成报告...")
    success = generate_space_station_report()
    
    if success:
        print("\n✅ 报告生成成功！")
        print(f"报告已保存到output目录")
    else:
        print("\n❌ 报告生成失败！")
    
    print("=" * 80)

if __name__ == "__main__":
    main() 