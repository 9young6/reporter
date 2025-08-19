#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
空间站应用有效载荷文档处理工具集成脚本

提供统一的界面访问所有空间站文档处理工具
"""

import os
import sys
import logging
import argparse
import subprocess
from datetime import datetime

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# 添加项目根目录到路径
script_dir = os.path.dirname(os.path.abspath(__file__))
if script_dir not in sys.path:
    sys.path.insert(0, script_dir)

def print_banner():
    """打印工具集横幅"""
    banner = """
    =====================================================================
    
             空间站应用有效载荷文档处理工具集成界面
    
    =====================================================================
    """
    print(banner)

def extract_yaml():
    """提取YAML配置"""
    print("\n--- 从DOCX文档提取YAML配置 ---\n")
    docx_path = input("请输入DOCX文件路径（直接回车使用默认文件1-空间站应用有效载荷通用设计要求.docx）: ")
    
    if not docx_path:
        docx_path = "1-空间站应用有效载荷通用设计要求.docx"
    
    if not os.path.exists(docx_path):
        print(f"错误: 文件 {docx_path} 不存在!")
        return
    
    print(f"\n选择提取方式:")
    print("1. 基础提取 (extract_space_station_doc.py)")
    print("2. 优化提取 (improved_docx_to_yaml.py)")
    choice = input("请选择 [1/2]: ")
    
    if choice == "1":
        print("\n正在使用基础提取器...")
        subprocess.run([sys.executable, "extract_space_station_doc.py"])
    elif choice == "2":
        print("\n正在使用优化提取器...")
        subprocess.run([sys.executable, "improved_docx_to_yaml.py"])
    else:
        print("无效的选择!")
        return
    
    print("\n提取完成!\n")

def verify_yaml():
    """验证YAML提取准确性"""
    print("\n--- 验证YAML提取准确性 ---\n")
    
    docx_path = input("请输入原始DOCX文件路径（直接回车使用默认文件1-空间站应用有效载荷通用设计要求.docx）: ")
    if not docx_path:
        docx_path = "1-空间站应用有效载荷通用设计要求.docx"
    
    if not os.path.exists(docx_path):
        print(f"错误: 文件 {docx_path} 不存在!")
        return
    
    yaml_path = input("请输入要验证的YAML文件路径（直接回车使用默认的优化版YAML）: ")
    if not yaml_path:
        yaml_path = os.path.join("output", "空间站应用有效载荷通用设计要求_优化版.yaml")
    
    if not os.path.exists(yaml_path):
        print(f"错误: 文件 {yaml_path} 不存在!")
        return
    
    print("\n正在验证YAML提取准确性...")
    subprocess.run([sys.executable, "verify_improved_yaml.py"])
    
    report_path = os.path.join("output", "优化版YAML验证报告.md")
    if os.path.exists(report_path):
        print(f"\n验证报告已生成: {report_path}")
    
    print("\n验证完成!\n")

def create_template():
    """创建标准文档模板"""
    print("\n--- 创建标准文档模板 ---\n")
    
    print("正在创建空间站应用有效载荷文档模板...")
    subprocess.run([sys.executable, "create_docx_template.py"])
    
    template_path = os.path.join("templates", "space_station_payload_template.docx")
    if os.path.exists(template_path):
        print(f"\n文档模板已创建: {template_path}")
    
    print("\n创建完成!\n")

def generate_report():
    """生成报告"""
    print("\n--- 生成空间站应用有效载荷报告 ---\n")
    
    yaml_path = input("请输入YAML配置文件路径（直接回车使用默认的优化版YAML）: ")
    if not yaml_path:
        yaml_path = os.path.join("output", "空间站应用有效载荷通用设计要求_优化版.yaml")
    
    if not os.path.exists(yaml_path):
        print(f"错误: 文件 {yaml_path} 不存在!")
        return
    
    print("\n正在生成报告...")
    subprocess.run([sys.executable, "generate_space_station_report.py"])
    
    print("\n报告生成完成!\n")

def run_all_steps():
    """运行所有步骤"""
    print("\n--- 运行完整工作流 ---\n")
    
    # 创建模板
    print("步骤 1: 创建标准文档模板")
    create_template()
    
    # 提取YAML
    print("步骤 2: 提取YAML配置")
    docx_path = input("请输入DOCX文件路径（直接回车使用默认文件1-空间站应用有效载荷通用设计要求.docx）: ")
    if not docx_path:
        docx_path = "1-空间站应用有效载荷通用设计要求.docx"
    
    if not os.path.exists(docx_path):
        print(f"错误: 文件 {docx_path} 不存在!")
        return
    
    print("\n正在使用优化提取器...")
    subprocess.run([sys.executable, "improved_docx_to_yaml.py"])
    
    # 验证YAML
    print("步骤 3: 验证YAML提取准确性")
    subprocess.run([sys.executable, "verify_improved_yaml.py"])
    
    # 生成报告
    print("步骤 4: 生成报告")
    subprocess.run([sys.executable, "generate_space_station_report.py"])
    
    print("\n完整工作流已完成!\n")

def show_help():
    """显示帮助信息"""
    print("\n--- 空间站应用有效载荷文档处理工具帮助 ---\n")
    print("此工具集提供以下功能：")
    print("1. 从空间站应用有效载荷DOCX文档中提取YAML结构")
    print("2. 验证YAML提取结果的准确性")
    print("3. 创建标准化的空间站应用有效载荷文档模板")
    print("4. 生成空间站应用有效载荷报告")
    print("5. 运行完整的处理工作流")
    print("\n更详细的使用说明请参考 使用指南.md 文件")
    print("\n")

def main():
    """主函数"""
    print_banner()
    
    while True:
        print("\n选择操作:")
        print("1. 从DOCX文档提取YAML配置")
        print("2. 验证YAML提取准确性")
        print("3. 创建标准文档模板")
        print("4. 生成报告")
        print("5. 运行完整工作流")
        print("6. 帮助")
        print("0. 退出")
        
        choice = input("\n请选择操作 [0-6]: ")
        
        if choice == "1":
            extract_yaml()
        elif choice == "2":
            verify_yaml()
        elif choice == "3":
            create_template()
        elif choice == "4":
            generate_report()
        elif choice == "5":
            run_all_steps()
        elif choice == "6":
            show_help()
        elif choice == "0":
            print("\n感谢使用空间站应用有效载荷文档处理工具!\n")
            break
        else:
            print("无效的选择，请重新选择!")

def parse_args():
    """解析命令行参数"""
    parser = argparse.ArgumentParser(description="空间站应用有效载荷文档处理工具")
    
    parser.add_argument("-e", "--extract", action="store_true", help="从DOCX文档提取YAML配置")
    parser.add_argument("-v", "--verify", action="store_true", help="验证YAML提取准确性")
    parser.add_argument("-t", "--template", action="store_true", help="创建标准文档模板")
    parser.add_argument("-g", "--generate", action="store_true", help="生成报告")
    parser.add_argument("-a", "--all", action="store_true", help="运行完整工作流")
    parser.add_argument("-i", "--interactive", action="store_true", help="启动交互式界面")
    
    return parser.parse_args()

if __name__ == "__main__":
    args = parse_args()
    
    # 如果没有指定参数，默认启动交互式界面
    if not any([args.extract, args.verify, args.template, args.generate, args.all]):
        args.interactive = True
    
    if args.interactive:
        main()
    elif args.all:
        run_all_steps()
    else:
        if args.extract:
            extract_yaml()
        if args.verify:
            verify_yaml()
        if args.template:
            create_template()
        if args.generate:
            generate_report() 