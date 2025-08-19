#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
空间站应用有效载荷文档处理工具 - 主程序入口

整合文档模板生成、示例文档创建等功能
"""

import os
import sys
import logging
import argparse
from datetime import datetime

# 导入工具类
from src.utils.file_manager import file_manager
from src.document.template import TemplateGenerator
from src.document.generator import SampleDocumentGenerator

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class DocumentProcessor:
    """
    文档处理器类
    
    整合文档模板生成、示例文档创建等功能
    """
    
    def __init__(self):
        """
        初始化文档处理器
        """
        logger.info("文档处理器初始化")
    
    def create_template(self, output_path=None):
        """
        创建文档模板
        
        参数:
            output_path (str, optional): 输出文件路径，如果为None则使用默认路径
            
        返回:
            str: 创建的模板文件路径
        """
        # 创建模板生成器实例
        generator = TemplateGenerator(output_path)
        
        # 创建模板
        return generator.create_template()
    
    def create_sample_document(self, template_path=None, output_path=None):
        """
        创建示例文档
        
        参数:
            template_path (str, optional): 模板文件路径，如果为None则使用默认路径
            output_path (str, optional): 输出文件路径，如果为None则使用默认路径
            
        返回:
            str: 创建的示例文档路径
        """
        # 如果未指定模板路径，则检查默认路径是否存在模板
        if template_path is None:
            default_template_path = file_manager.get_template_path("space_station_payload_template.docx")
            
            # 如果默认模板不存在，则创建一个
            if not os.path.exists(default_template_path):
                logger.info("未找到默认模板，自动创建...")
                self.create_template()
        
        # 创建示例文档生成器实例
        generator = SampleDocumentGenerator(template_path, output_path)
        
        # 创建示例文档
        return generator.create_sample_document()
    
    def process_document(self, action, template_path=None, output_path=None):
        """
        处理文档
        
        参数:
            action (str): 要执行的操作，可选值: 'template', 'sample'
            template_path (str, optional): 模板文件路径，如果为None则使用默认路径
            output_path (str, optional): 输出文件路径，如果为None则使用默认路径
            
        返回:
            str: 处理结果路径
        """
        # 根据操作类型执行不同的处理
        if action == 'template':
            # 创建模板
            return self.create_template(output_path)
        
        elif action == 'sample':
            # 创建示例文档
            return self.create_sample_document(template_path, output_path)
        
        else:
            logger.error(f"不支持的操作: {action}")
            return None
    
    def print_banner(self):
        """
        打印程序横幅
        """
        banner = """
╔═════════════════════════════════════════════════════════════════════════════╗
║                                                                             ║
║                 空间站应用有效载荷文档处理工具 v1.0.0                       ║
║                                                                             ║
║          Space Station Payload Document Processing Tool v1.0.0              ║
║                                                                             ║
╚═════════════════════════════════════════════════════════════════════════════╝
        """
        print(banner)

# 主函数
def main():
    """
    主函数，处理命令行参数并执行相应操作
    """
    # 创建文档处理器实例
    processor = DocumentProcessor()
    
    # 打印程序横幅
    processor.print_banner()
    
    # 创建命令行参数解析器
    parser = argparse.ArgumentParser(description='空间站应用有效载荷文档处理工具')
    
    # 添加子命令
    subparsers = parser.add_subparsers(dest='action', help='要执行的操作')
    
    # 创建模板子命令
    template_parser = subparsers.add_parser('template', help='创建文档模板')
    template_parser.add_argument('--output', '-o', help='输出文件路径')
    
    # 创建示例文档子命令
    sample_parser = subparsers.add_parser('sample', help='创建示例文档')
    sample_parser.add_argument('--template', '-t', help='模板文件路径')
    sample_parser.add_argument('--output', '-o', help='输出文件路径')
    
    # 解析命令行参数
    args = parser.parse_args()
    
    # 如果未指定操作，则显示帮助信息
    if not args.action:
        parser.print_help()
        return
    
    # 执行指定操作
    if args.action == 'template':
        output_path = processor.process_document('template', output_path=args.output)
        if output_path:
            print(f"模板文件已创建: {output_path}")
    
    elif args.action == 'sample':
        output_path = processor.process_document('sample', template_path=args.template, output_path=args.output)
        if output_path:
            print(f"示例文档已创建: {output_path}")

# 程序入口
if __name__ == "__main__":
    main() 