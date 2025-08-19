#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
空间站应用有效载荷文档处理工具 - 运行入口

提供便捷的命令行入口，调用src/main.py或src/workflow.py中的功能
"""

import os
import sys
import argparse

def main():
    """
    主函数，解析命令行参数并调用相应的功能
    """
    # 确保src目录在导入路径中
    script_dir = os.path.dirname(os.path.abspath(__file__))
    if script_dir not in sys.path:
        sys.path.insert(0, script_dir)
    
    # 创建命令行参数解析器
    parser = argparse.ArgumentParser(description='空间站应用有效载荷文档处理工具')
    
    # 添加子命令
    subparsers = parser.add_subparsers(dest='command', help='要执行的命令')
    
    # 文档处理命令
    doc_parser = subparsers.add_parser('doc', help='文档处理功能')
    doc_parser.add_argument('action', choices=['template', 'sample'], help='要执行的操作')
    doc_parser.add_argument('--template', '-t', help='模板文件路径')
    doc_parser.add_argument('--output', '-o', help='输出文件路径')
    
    # 转换验证工作流命令
    workflow_parser = subparsers.add_parser('workflow', help='DOCX到YAML到DOCX转换验证工作流')
    workflow_parser.add_argument('--output-dir', '-o', help='输出目录路径')
    workflow_parser.add_argument('--force', '-f', action='store_true', help='强制重新创建所有文件')
    
    # 解析命令行参数
    args = parser.parse_args()
    
    # 如果未指定命令，则显示帮助信息
    if not args.command:
        parser.print_help()
        return
    
    # 根据命令调用相应的功能
    if args.command == 'doc':
        # 导入文档处理模块
        from src.main import main as doc_main
        
        # 设置sys.argv以传递参数给doc_main
        sys.argv = [sys.argv[0]] + [args.action]
        
        if args.template:
            sys.argv.extend(['--template', args.template])
        
        if args.output:
            sys.argv.extend(['--output', args.output])
        
        # 执行文档处理功能
        doc_main()
    
    elif args.command == 'workflow':
        # 导入工作流模块
        from src.workflow import main as workflow_main
        
        # 设置sys.argv以传递参数给workflow_main
        sys.argv = [sys.argv[0]]
        
        if args.output_dir:
            sys.argv.extend(['--output-dir', args.output_dir])
        
        if args.force:
            sys.argv.append('--force')
        
        # 执行工作流功能
        workflow_main()

# 程序入口
if __name__ == "__main__":
    main() 