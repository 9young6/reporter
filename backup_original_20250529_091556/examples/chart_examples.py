#!/usr/bin/env python3
"""
图表生成示例

演示如何使用ChartGenerator创建各种类型的图表
"""

import os
import sys
import matplotlib.pyplot as plt

# 添加项目根目录到Python路径
sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from core.chart_generator import ChartGenerator

def create_line_chart_example():
    """创建折线图示例"""
    print("创建折线图示例...")
    
    # 创建图表生成器
    chart_gen = ChartGenerator()
    
    # 设置输出目录
    output_dir = "tests/output/charts"
    os.makedirs(output_dir, exist_ok=True)
    
    # 准备数据
    months = ['1月', '2月', '3月', '4月', '5月', '6月']
    cpu_values = [65, 59, 80, 81, 56, 72]
    memory_values = [45, 50, 65, 59, 70, 60]
    
    # 生成CPU使用率趋势图
    cpu_chart_path = chart_gen.generate_line_chart(
        months, cpu_values,
        "CPU使用率趋势",
        "月份", "使用率(%)",
        os.path.join(output_dir, "cpu_usage_trend_example.png")
    )
    
    # 生成内存使用率趋势图
    memory_chart_path = chart_gen.generate_line_chart(
        months, memory_values,
        "内存使用率趋势",
        "月份", "使用率(%)",
        os.path.join(output_dir, "memory_usage_trend_example.png")
    )
    
    # 生成多线图（CPU和内存）
    multi_chart_path = os.path.join(output_dir, "system_usage_trend_example.png")
    plt.figure(figsize=(10, 6))
    plt.plot(months, cpu_values, 'r-', label='CPU使用率')
    plt.plot(months, memory_values, 'b-', label='内存使用率')
    plt.title("系统资源使用趋势")
    plt.xlabel("月份")
    plt.ylabel("使用率(%)")
    plt.grid(True)
    plt.legend()
    plt.savefig(multi_chart_path)
    plt.close()
    
    print(f"折线图示例已保存到 {output_dir} 目录")
    return [cpu_chart_path, memory_chart_path, multi_chart_path]

def create_bar_chart_example():
    """创建柱状图示例"""
    print("创建柱状图示例...")
    
    # 创建图表生成器
    chart_gen = ChartGenerator()
    
    # 设置输出目录
    output_dir = "tests/output/charts"
    os.makedirs(output_dir, exist_ok=True)
    
    # 准备数据
    servers = ['Server-1', 'Server-2', 'Server-3', 'Server-4', 'Server-5']
    cpu_values = [75, 62, 85, 45, 70]
    
    # 生成柱状图
    bar_chart_path = chart_gen.generate_bar_chart(
        servers, cpu_values,
        "服务器CPU使用率对比",
        "服务器", "使用率(%)",
        os.path.join(output_dir, "server_cpu_bar_example.png")
    )
    
    # 生成分组柱状图
    memory_values = [65, 45, 70, 55, 60]
    disk_values = [35, 55, 40, 75, 50]
    
    grouped_chart_path = os.path.join(output_dir, "server_resources_grouped_bar_example.png")
    
    plt.figure(figsize=(12, 7))
    bar_width = 0.25
    index = range(len(servers))
    
    plt.bar([i - bar_width for i in index], cpu_values, bar_width, color='r', label='CPU')
    plt.bar(index, memory_values, bar_width, color='b', label='内存')
    plt.bar([i + bar_width for i in index], disk_values, bar_width, color='g', label='磁盘')
    
    plt.xlabel('服务器')
    plt.ylabel('使用率(%)')
    plt.title('服务器资源使用对比')
    plt.xticks(index, servers)
    plt.legend()
    plt.grid(True, axis='y', linestyle='--', alpha=0.7)
    plt.savefig(grouped_chart_path)
    plt.close()
    
    print(f"柱状图示例已保存到 {output_dir} 目录")
    return [bar_chart_path, grouped_chart_path]

def create_pie_chart_example():
    """创建饼图示例"""
    print("创建饼图示例...")
    
    # 创建图表生成器
    chart_gen = ChartGenerator()
    
    # 设置输出目录
    output_dir = "tests/output/charts"
    os.makedirs(output_dir, exist_ok=True)
    
    # 准备数据
    status_labels = ['正常', '警告', '故障', '维护中']
    status_values = [65, 20, 10, 5]
    
    # 生成饼图
    pie_chart_path = chart_gen.generate_pie_chart(
        status_labels, status_values,
        "系统状态分布",
        os.path.join(output_dir, "system_status_pie_example.png")
    )
    
    # 生成环形图
    explode = (0.1, 0, 0, 0)  # 突出"正常"状态
    donut_chart_path = os.path.join(output_dir, "system_status_donut_example.png")
    
    plt.figure(figsize=(8, 8))
    plt.pie(status_values, explode=explode, labels=status_labels, autopct='%1.1f%%',
            shadow=True, startangle=90, colors=['#4CAF50', '#FFC107', '#F44336', '#2196F3'])
    # 添加圆圈，使饼图变成环形图
    circle = plt.Circle((0, 0), 0.3, fc='white')
    plt.gca().add_artist(circle)
    
    plt.axis('equal')  # 使饼图为正圆形
    plt.title("系统状态分布（环形图）")
    plt.savefig(donut_chart_path)
    plt.close()
    
    print(f"饼图示例已保存到 {output_dir} 目录")
    return [pie_chart_path, donut_chart_path]

def main():
    """主函数：创建各种图表示例"""
    print("====== 开始创建图表示例 ======")
    
    line_charts = create_line_chart_example()
    bar_charts = create_bar_chart_example()
    pie_charts = create_pie_chart_example()
    
    print("\n生成的图表文件:")
    for charts in [line_charts, bar_charts, pie_charts]:
        for chart in charts:
            print(f" - {os.path.basename(chart)}")
    
    print("\n====== 图表创建完成 ======")

if __name__ == "__main__":
    main()