#!/usr/bin/env python3
"""
模板渲染示例程序

演示如何使用TemplateDocumentGenerator从模板生成文档，包括如何:
1. 加载内容模板
2. 准备渲染数据（文本变量、表格数据和图片）
3. 生成最终文档
"""

import os
import sys
import datetime
from docxtpl import InlineImage
from docx.shared import Cm

# 添加项目根目录到Python路径
sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from core.content_template import ContentTemplate
from core.template_document_generator import TemplateDocumentGenerator
from core.chart_generator import ChartGenerator

def create_demo_chart(output_path):
    """创建示例图表用于演示"""
    try:
        # 创建图表生成器
        chart_gen = ChartGenerator()
        
        # 创建CPU使用率趋势图表
        data = {
            'x': ['1月', '2月', '3月', '4月', '5月'],
            'y': [65, 59, 80, 81, 56],
            'title': 'CPU使用率趋势',
            'xlabel': '月份',
            'ylabel': '使用率(%)'
        }
        cpu_chart_path = chart_gen.create_line_chart(
            data['x'], data['y'], data['title'], 
            data['xlabel'], data['ylabel'], 
            os.path.join(output_path, 'cpu_trend.png')
        )
        
        # 创建内存使用率图表
        data = {
            'labels': ['已使用', '可用'],
            'sizes': [65, 35],
            'title': '内存使用率'
        }
        memory_chart_path = chart_gen.create_pie_chart(
            data['labels'], data['sizes'], data['title'],
            os.path.join(output_path, 'memory_usage.png')
        )
        
        return {
            'cpu_chart': cpu_chart_path,
            'memory_chart': memory_chart_path
        }
    except Exception as e:
        print(f"创建图表失败: {e}")
        return {}

def main():
    """主函数：演示模板文档生成过程"""
    # 确保输出目录存在
    output_dir = "tests/output"
    os.makedirs(output_dir, exist_ok=True)
    
    try:
        print("开始模板渲染示例...")
        
        # 1. 创建或加载内容模板
        template = ContentTemplate()
        template_path = "templates/extracted_report_template.yaml"
        if os.path.exists(template_path):
            print(f"加载模板: {template_path}")
            template.load_from_file(template_path)
        else:
            print(f"模板文件不存在: {template_path}，使用默认模板")
            template.create_default_template("server_report")
            
        # 2. 创建示例图表
        print("生成示例图表...")
        charts = create_demo_chart(output_dir)
        
        # 3. 准备渲染数据
        print("准备渲染数据...")
        current_date = datetime.datetime.now().strftime("%Y年%m月%d日")
        
        render_data = {
            # 普通文本变量
            "period": "2024年5月",
            "server_count": "15",
            "cpu_avg": "68%",
            "memory_avg": "72%",
            "report_date": current_date,
            
            # 服务器信息表格数据
            "server_info_table_data": [
                {"服务器名称": "Web-01", "ip地址": "192.168.1.101", "cpu核心数": "8", "内存容量": "32GB"},
                {"服务器名称": "DB-01", "ip地址": "192.168.1.102", "cpu核心数": "16", "内存容量": "64GB"},
                {"服务器名称": "App-01", "ip地址": "192.168.1.103", "cpu核心数": "4", "内存容量": "16GB"}
            ],
            
            # 性能数据表格
            "performance_table_data": [
                {"服务器": "Web-01", "cpu使用率": "75%", "内存使用率": "80%", "磁盘空间": "45%"},
                {"服务器": "DB-01", "cpu使用率": "60%", "内存使用率": "70%", "磁盘空间": "55%"},
                {"服务器": "App-01", "cpu使用率": "35%", "内存使用率": "45%", "磁盘空间": "30%"}
            ]
        }
        
        # 添加图表描述
        render_data["cpu_chart_description"] = "CPU使用率在过去5个月内平均保持在68%左右，5月份有明显下降趋势。"
        render_data["memory_chart_description"] = "内存资源当前使用率为72%，剩余28%可用。"
        
        # 4. 生成文档
        print("生成最终文档...")
        output_path = os.path.join(output_dir, "template_rendering_example.docx")
        generator = TemplateDocumentGenerator()
        success = generator.generate_document_from_template(template, render_data, output_path)
        
        if success:
            print(f"文档生成成功！保存到: {output_path}")
        else:
            print("文档生成失败！")
    
    except Exception as e:
        print(f"示例执行失败: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main() 