#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
遥测数据报告生成演示

本示例展示如何使用YAML配置文件生成完整的遥测数据报告，包括：
1. 数据库连接和数据查询
2. 图表生成和数据分析
3. 文本内容润色
4. 动态报告生成
"""

import os
import sys
import yaml
import logging
from datetime import datetime, timedelta

# 添加项目根目录到路径
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..'))

from core.database_connector import create_database_connector
from core.telemetry_data_processor import TelemetryDataProcessor
from core.yaml_report_generator import YamlReportGenerator
from core.ai_text_polisher import MockTextPolisher
from core.template_renderer import TemplateRenderer

# 设置日志
logging.basicConfig(level=logging.DEBUG, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

def create_sample_yaml_config():
    """创建示例YAML配置文件"""
    config = {
        'report_metadata': {
            'title': '系统遥测数据分析报告',
            'period': '2024-05-01 至 2024-05-14',
            'generated_time': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'author': '系统监控中心'
        },
        
        'report_order': [
            # 报告标题
            {
                'title': '系统遥测数据分析报告',
                'level': 1,
                'content': '本报告基于系统遥测数据，对指定时间段内的服务器性能进行深入分析。'
            },
            
            # 报告概述
            {
                'title': '1. 报告概述',
                'level': 2,
                'content': ''
            },
            {
                'text': '本报告涵盖了2024年5月1日至5月14日期间的系统遥测数据分析。通过对关键性能指标的监控和分析，为系统优化提供数据支撑。',
                'enable_polishing': True
            },
            
            # 系统概览表 - 使用简单的直接查询，不依赖复杂的表格处理
            {
                'title': '2. 系统概览',
                'level': 2,
                'content': '以下是系统基本信息概览。'
            },
            
            # CPU性能分析
            {
                'title': '3. CPU性能分析',
                'level': 2,
                'content': 'CPU使用率是衡量系统负载的关键指标。'
            },
            
            # 优化建议
            {
                'title': '4. 优化建议',
                'level': 2,
                'content': ''
            },
            {
                'text': '基于本次分析结果，建议重点关注以下方面：1) 优化高CPU使用率时段的任务调度；2) 监控内存使用趋势，适时扩容；3) 建立完善的性能监控告警机制；4) 定期进行系统性能评估和优化。',
                'enable_polishing': True
            }
        ]
    }
    
    return config

def create_sample_template():
    """创建示例模板文件"""
    template_content = """系统遥测数据分析报告

{{ report_metadata.title }}
生成时间：{{ report_metadata.generated_time }}
分析周期：{{ report_metadata.period }}
报告作者：{{ report_metadata.author }}

{% for section in sections %}
{{ section.title }}
{% if section.content %}
{{ section.content }}
{% endif %}

{% if section.text %}
{{ section.text }}
{% endif %}

{% if section.table %}
{{ section.table.title }}:
{% for row in section.table.data %}
{{ row | join(' | ') }}
{% endfor %}
{% endif %}

{% if section.chart %}
图表：{{ section.chart.title }}
文件路径：{{ section.chart.image_path }}
{% endif %}

{% endfor %}

------ 报告结束 ------
"""
    
    os.makedirs('templates', exist_ok=True)
    template_path = 'templates/telemetry_report_template.txt'
    
    with open(template_path, 'w', encoding='utf-8') as f:
        f.write(template_content)
    
    return template_path

def main():
    """主函数"""
    print("🚀 开始遥测数据报告生成演示")
    print("=" * 50)
    print("DEBUG: 脚本开始执行")
    
    try:
        # 1. 创建数据库连接
        print("📊 1. 初始化数据库连接...")
        db_config = {
            'type': 'sqlite',
            'database': ':memory:'
        }
        
        try:
            db_connector = create_database_connector('sqlite', db_config)
            if not db_connector.connect():
                raise Exception("数据库连接失败")
            print("   ✅ 数据库连接成功")
        except Exception as e:
            print(f"   ❌ 数据库连接错误: {e}")
            import traceback
            traceback.print_exc()
            return False
        
        # 2. 创建遥测数据处理器
        print("🔧 2. 初始化遥测数据处理器...")
        try:
            telemetry_processor = TelemetryDataProcessor(db_connector)
            print("   ✅ 遥测数据处理器初始化完成")
        except Exception as e:
            print(f"   ❌ 遥测数据处理器初始化错误: {e}")
            import traceback
            traceback.print_exc()
            return False
        
        # 3. 创建AI文本润色器
        print("✨ 3. 初始化AI文本润色器...")
        try:
            ai_polisher = MockTextPolisher()
            print("   ✅ AI文本润色器初始化完成")
        except Exception as e:
            print(f"   ❌ AI文本润色器初始化错误: {e}")
            import traceback
            traceback.print_exc()
            return False
        
        # 4. 创建YAML配置文件
        print("📋 4. 生成YAML配置文件...")
        try:
            config = create_sample_yaml_config()
            yaml_path = 'output/telemetry_report_config.yaml'
            
            os.makedirs('output', exist_ok=True)
            with open(yaml_path, 'w', encoding='utf-8') as f:
                yaml.dump(config, f, allow_unicode=True, default_flow_style=False, indent=2)
            
            print(f"   ✅ YAML配置文件生成: {yaml_path}")
        except Exception as e:
            print(f"   ❌ YAML配置文件生成错误: {e}")
            import traceback
            traceback.print_exc()
            return False
        
        # 5. 创建报告生成器
        print("📝 5. 初始化报告生成器...")
        try:
            report_generator = YamlReportGenerator(db_connector, ai_polisher)
            print("   ✅ 报告生成器初始化完成")
        except Exception as e:
            print(f"   ❌ 报告生成器初始化错误: {e}")
            import traceback
            traceback.print_exc()
            return False
        
        # 6. 创建模板文件
        print("📄 6. 创建报告模板...")
        try:
            template_path = create_sample_template()
            print(f"   ✅ 报告模板创建: {template_path}")
        except Exception as e:
            print(f"   ❌ 报告模板创建错误: {e}")
            import traceback
            traceback.print_exc()
            return False
        
        # 7. 生成报告
        print("🎯 7. 开始生成报告...")
        output_path = 'output/telemetry_analysis_report.txt'
        
        # 基础变量
        base_variables = {
            'report_date': datetime.now().strftime('%Y-%m-%d'),
            'report_time': datetime.now().strftime('%H:%M:%S'),
            'analyst': '系统监控中心'
        }
        
        # 生成报告
        try:
            success = report_generator.generate_report_from_yaml(
                yaml_config_path=yaml_path,
                template_path=template_path,
                output_path=output_path,
                base_variables=base_variables
            )
            
            if success:
                print(f"   ✅ 报告生成成功: {output_path}")
                
                # 检查文件是否真的存在
                if os.path.exists(output_path):
                    print(f"   ✅ 确认文件已创建: {output_path}")
                    file_size = os.path.getsize(output_path)
                    print(f"   📄 文件大小: {file_size} 字节")
                    
                    # 显示报告内容摘要
                    with open(output_path, 'r', encoding='utf-8') as f:
                        content = f.read()
                        lines = content.split('\n')
                        print("\n📋 报告内容摘要:")
                        print("-" * 30)
                        for i, line in enumerate(lines[:20]):  # 显示前20行
                            print(f"{i+1:2d}: {line}")
                        if len(lines) > 20:
                            print(f"... （共{len(lines)}行，只显示前20行）")
                else:
                    print(f"   ❌ 文件未找到: {output_path}")
                    # 列出输出目录中的文件
                    output_dir = os.path.dirname(output_path)
                    print(f"   📁 目录内容 {output_dir}:")
                    for item in os.listdir(output_dir):
                        item_path = os.path.join(output_dir, item)
                        if os.path.isfile(item_path):
                            print(f"      - {item} ({os.path.getsize(item_path)} 字节)")
                        else:
                            print(f"      - {item}/ (目录)")
            else:
                print("   ❌ 报告生成失败")
        except Exception as e:
            print(f"   ❌ 报告生成错误: {e}")
            import traceback
            traceback.print_exc()
            return False
        
        # 8. 数据分析结果展示
        print("\n📈 8. 数据分析结果展示...")
        
        # 查询一些基本统计信息
        try:
            stats_query = "SELECT machine_id, COUNT(*) as data_points, AVG(cpu_usage) as avg_cpu, AVG(memory_usage) as avg_memory FROM telemetry_data GROUP BY machine_id"
            stats_df = db_connector.execute_query(stats_query)
            
            if not stats_df.empty:
                print("   系统统计信息:")
                print(stats_df.to_string(index=False))
        except Exception as e:
            print(f"   ❌ 数据查询错误: {e}")
            import traceback
            traceback.print_exc()
        
        # 9. 清理资源
        print("\n🧹 9. 清理资源...")
        try:
            db_connector.disconnect()
            print("   ✅ 数据库连接已关闭")
        except Exception as e:
            print(f"   ❌ 资源清理错误: {e}")
            import traceback
            traceback.print_exc()
        
    except Exception as e:
        logger.error(f"演示过程中发生错误: {e}")
        print(f"   ❌ 错误: {e}")
        import traceback
        traceback.print_exc()
        return False
    
    print("\n" + "=" * 50)
    print("🎉 遥测数据报告生成演示完成！")
    
    return True

if __name__ == "__main__":
    main() 