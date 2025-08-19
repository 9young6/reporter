#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
项目启动脚本

提供交互式菜单选择不同功能:
1. 运行核心功能测试
2. 生成示例数据
3. 生成示例报告
4. 运行全面功能测试
5. 退出
"""

import os
import sys
import subprocess
import time

def clear_screen():
    """清屏"""
    os.system('cls' if os.name == 'nt' else 'clear')

def show_banner():
    """显示横幅"""
    banner = """
    ██████╗ ██╗   ██╗ █████╗ ██╗██████╗     ██████╗ ███████╗██████╗  ██████╗ ██████╗ ████████╗███████╗██████╗ 
    ██╔══██╗╚██╗ ██╔╝██╔══██╗██║██╔══██╗    ██╔══██╗██╔════╝██╔══██╗██╔═══██╗██╔══██╗╚══██╔══╝██╔════╝██╔══██╗
    ██████╔╝ ╚████╔╝ ███████║██║██████╔╝    ██████╔╝█████╗  ██████╔╝██║   ██║██████╔╝   ██║   █████╗  ██████╔╝
    ██╔═══╝   ╚██╔╝  ██╔══██║██║██╔══██╗    ██╔══██╗██╔══╝  ██╔═══╝ ██║   ██║██╔══██╗   ██║   ██╔══╝  ██╔══██╗
    ██║        ██║   ██║  ██║██║██║  ██║    ██║  ██║███████╗██║     ╚██████╔╝██║  ██║   ██║   ███████╗██║  ██║
    ╚═╝        ╚═╝   ╚═╝  ╚═╝╚═╝╚═╝  ╚═╝    ╚═╝  ╚═╝╚══════╝╚═╝      ╚═════╝ ╚═╝  ╚═╝   ╚═╝   ╚══════╝╚═╝  ╚═╝
                                                                                                               
    YAML配置化报告生成系统 v1.0.0
    """
    print(banner)

def show_menu():
    """显示菜单"""
    print("\n请选择要执行的操作:")
    print("  1. 运行核心功能测试")
    print("  2. 生成示例数据")
    print("  3. 生成示例报告")
    print("  4. 运行全面功能测试")
    print("  5. 退出")
    print("\n")

def run_core_tests():
    """运行核心功能测试"""
    clear_screen()
    print("正在运行核心功能测试...\n")
    
    try:
        subprocess.run([sys.executable, "test_core.py"], check=True)
    except subprocess.CalledProcessError:
        print("\n测试执行失败，请检查日志。")
    
    input("\n按Enter键返回主菜单...")

def generate_sample_data():
    """生成示例数据"""
    clear_screen()
    print("正在生成示例数据...\n")
    
    try:
        subprocess.run([sys.executable, "examples/sample_data.py"], check=True)
    except subprocess.CalledProcessError:
        print("\n示例数据生成失败，请检查日志。")
    
    input("\n按Enter键返回主菜单...")

def generate_sample_report():
    """生成示例报告"""
    clear_screen()
    print("正在生成示例报告...\n")
    
    try:
        subprocess.run([sys.executable, "examples/generate_sample_report.py"], check=True)
    except subprocess.CalledProcessError:
        print("\n示例报告生成失败，请检查日志。")
    
    input("\n按Enter键返回主菜单...")

def run_all_tests():
    """运行全面功能测试"""
    clear_screen()
    print("正在运行全面功能测试...\n")
    
    try:
        subprocess.run([sys.executable, "run_tests.py"], check=True)
    except subprocess.CalledProcessError:
        print("\n测试执行失败，请检查日志。")
    
    input("\n按Enter键返回主菜单...")

def main():
    """主函数"""
    while True:
        clear_screen()
        show_banner()
        show_menu()
        
        choice = input("请输入选项 (1-5): ")
        
        if choice == '1':
            run_core_tests()
        elif choice == '2':
            generate_sample_data()
        elif choice == '3':
            generate_sample_report()
        elif choice == '4':
            run_all_tests()
        elif choice == '5':
            clear_screen()
            print("感谢使用，再见！")
            sys.exit(0)
        else:
            print("无效选项，请重新输入...")
            time.sleep(1)

if __name__ == "__main__":
    main() 