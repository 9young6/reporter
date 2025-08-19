#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
核心功能测试脚本

测试以下功能：
1. 数据库连接和查询
2. 模板渲染
3. 文本润色
4. 文档解析
"""

import os
import sys
import logging
import tempfile
from datetime import datetime

# 设置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

def test_database_connector():
    """测试数据库连接器"""
    print("\n=== 测试数据库连接器 ===")
    
    from core.database_connector import create_database_connector
    
    # 测试SQLite连接
    db_config = {
        'database': ':memory:'
    }
    
    try:
        # 创建连接
        connector = create_database_connector('sqlite', db_config)
        if connector.connect():
            print("✅ SQLite 连接成功")
            
            # 执行查询
            query = "SELECT * FROM telemetry_data LIMIT 3"
            df = connector.execute_query(query)
            print(f"查询结果: {len(df)} 行")
            if not df.empty:
                print(df.head().to_string())
                
            # 获取遥测数据
            data = connector.get_telemetry_data('SERVER001', '2024-05-01 00:00:00', '2024-05-31 23:59:59')
            print(f"遥测数据查询结果: {len(data)} 行")
            if not data.empty:
                print(data.head().to_string())
                
            # 断开连接
            connector.disconnect()
            print("SQLite 连接器测试完成")
            return True
        else:
            print("❌ SQLite 连接失败")
            return False
    except Exception as e:
        print(f"❌ 数据库连接器测试失败: {e}")
        import traceback
        traceback.print_exc()
        return False

def test_template_renderer():
    """测试模板渲染器"""
    print("\n=== 测试模板渲染器 ===")
    
    from core.template_renderer import TemplateRenderer
    
    try:
        # 创建临时文件
        with tempfile.TemporaryDirectory() as temp_dir:
            # 创建简单模板
            template_path = os.path.join(temp_dir, "test_template.txt")
            with open(template_path, "w", encoding="utf-8") as f:
                f.write("# {{ title }}\n\n")
                f.write("作者: {{ author }}\n")
                f.write("日期: {{ date }}\n\n")
                f.write("## 内容\n\n")
                f.write("{{ content }}\n\n")
                f.write("## 数据\n\n")
                f.write("{% for item in items %}\n")
                f.write("- {{ item.name }}: {{ item.value }}\n")
                f.write("{% endfor %}")
            
            # 渲染上下文
            context = {
                "title": "测试报告",
                "author": "测试用户",
                "date": datetime.now().strftime("%Y-%m-%d"),
                "content": "这是一个测试报告的内容。",
                "items": [
                    {"name": "项目1", "value": "值1"},
                    {"name": "项目2", "value": "值2"},
                    {"name": "项目3", "value": "值3"}
                ]
            }
            
            # 输出路径
            output_path = os.path.join(temp_dir, "test_output.txt")
            
            # 创建渲染器
            renderer = TemplateRenderer()
            
            # 渲染模板
            success = renderer.render_template(template_path, output_path, context)
            
            if success:
                print("✅ 模板渲染成功")
                
                # 读取渲染结果
                with open(output_path, "r", encoding="utf-8") as f:
                    content = f.read()
                    print("渲染结果:\n" + "-" * 40)
                    print(content[:300] + ("..." if len(content) > 300 else ""))
                    print("-" * 40)
                
                return True
            else:
                print("❌ 模板渲染失败")
                return False
    except Exception as e:
        print(f"❌ 模板渲染器测试失败: {e}")
        import traceback
        traceback.print_exc()
        return False

def test_ai_text_polisher():
    """测试AI文本润色"""
    print("\n=== 测试AI文本润色 ===")
    
    from core.ai_text_polisher import MockTextPolisher
    
    try:
        # 创建文本润色器
        polisher = MockTextPolisher()
        
        # 测试文本
        test_text = "这是一个测试文本，需要进行润色处理。"
        
        # 润色文本
        polished_text = polisher.polish_text(test_text)
        
        print(f"原文: {test_text}")
        print(f"润色后: {polished_text}")
        
        if polished_text:
            print("✅ AI文本润色测试成功")
            return True
        else:
            print("❌ AI文本润色测试失败")
            return False
    except Exception as e:
        print(f"❌ AI文本润色测试失败: {e}")
        import traceback
        traceback.print_exc()
        return False

def test_docx_to_yaml_parser():
    """测试Word文档解析为YAML"""
    print("\n=== 测试Word文档解析 ===")
    
    from core.docx_to_yaml_parser import DocxToYamlParser
    
    try:
        # 检查示例文档
        example_docs = [
            "examples/sample_performance_report.docx",
            "examples/sample_network_report.docx"
        ]
        
        for docx_path in example_docs:
            if os.path.exists(docx_path):
                # 创建解析器
                parser = DocxToYamlParser()
                
                # 分析文档结构
                analysis = parser.analyze_document_structure(docx_path)
                
                print(f"文档 '{os.path.basename(docx_path)}' 分析结果:")
                for key, value in analysis.items():
                    print(f"  {key}: {value}")
                
                # 测试成功
                print(f"✅ 文档解析器测试成功 - {os.path.basename(docx_path)}")
                return True
        
        print("❌ 未找到示例文档，无法测试文档解析器")
        return False
    except Exception as e:
        print(f"❌ 文档解析器测试失败: {e}")
        import traceback
        traceback.print_exc()
        return False

def test_telemetry_data_processor():
    """测试遥测数据处理器"""
    print("\n=== 测试遥测数据处理器 ===")
    
    from core.database_connector import create_database_connector
    from core.telemetry_data_processor import TelemetryDataProcessor
    
    try:
        # 创建数据库连接
        db_config = {
            'database': ':memory:'
        }
        connector = create_database_connector('sqlite', db_config)
        
        if connector.connect():
            # 创建遥测数据处理器
            processor = TelemetryDataProcessor(connector)
            
            # 查询遥测数据
            telemetry_data = processor.query_telemetry_data(
                telemetry_codes=['cpu_usage', 'memory_usage'],
                machine_ids=['SERVER001', 'SERVER002'],
                start_time='2024-05-01 00:00:00',
                end_time='2024-05-31 23:59:59'
            )
            
            print(f"遥测数据查询结果: {len(telemetry_data)} 行")
            if not telemetry_data.empty:
                print(telemetry_data.head().to_string())
                print("✅ 遥测数据处理器测试成功")
                return True
            else:
                print("❌ 查询结果为空")
                return False
        else:
            print("❌ 数据库连接失败")
            return False
    except Exception as e:
        print(f"❌ 遥测数据处理器测试失败: {e}")
        import traceback
        traceback.print_exc()
        return False

def main():
    """主函数"""
    print("🚀 开始测试核心功能")
    print("=" * 60)
    
    # 测试数据库连接器
    db_success = test_database_connector()
    
    # 测试模板渲染器
    template_success = test_template_renderer()
    
    # 测试AI文本润色
    polisher_success = test_ai_text_polisher()
    
    # 测试文档解析
    parser_success = test_docx_to_yaml_parser()
    
    # 测试遥测数据处理器
    telemetry_success = test_telemetry_data_processor()
    
    # 测试结果汇总
    print("\n" + "=" * 60)
    print("📋 测试结果汇总:")
    print(f"数据库连接器: {'✅ 通过' if db_success else '❌ 失败'}")
    print(f"模板渲染器: {'✅ 通过' if template_success else '❌ 失败'}")
    print(f"AI文本润色: {'✅ 通过' if polisher_success else '❌ 失败'}")
    print(f"文档解析: {'✅ 通过' if parser_success else '❌ 失败'}")
    print(f"遥测数据处理器: {'✅ 通过' if telemetry_success else '❌ 失败'}")
    
    # 整体结果
    all_passed = all([db_success, template_success, polisher_success, parser_success, telemetry_success])
    print("\n" + "=" * 60)
    if all_passed:
        print("🎉 所有测试通过！")
    else:
        print("❌ 部分测试失败，请检查日志。")

if __name__ == "__main__":
    main() 