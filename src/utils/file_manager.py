#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
文件管理工具类

提供文件路径处理、目录创建、文件复制等功能
"""

import os
import sys
import shutil
import logging
from datetime import datetime

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class FileManager:
    """
    文件管理工具类
    
    提供文件路径处理、目录创建、文件复制等功能
    """
    
    def __init__(self):
        """
        初始化文件管理器
        """
        # 获取项目根目录
        self.project_root = self._get_project_root()
        
        # 定义常用目录路径
        self.templates_dir = os.path.join(self.project_root, "templates")
        self.output_dir = os.path.join(self.project_root, "output")
        self.charts_dir = os.path.join(self.output_dir, "charts")
        
        # 确保基本目录存在
        self.ensure_dir(self.templates_dir)
        self.ensure_dir(self.output_dir)
        self.ensure_dir(self.charts_dir)
    
    def _get_project_root(self):
        """
        获取项目根目录路径
        
        返回:
            str: 项目根目录的绝对路径
        """
        # 当前脚本所在目录
        current_dir = os.path.dirname(os.path.abspath(__file__))
        
        # 向上查找，找到项目根目录（包含src目录的父目录）
        parent_dir = os.path.dirname(current_dir)  # utils的父目录是src
        project_root = os.path.dirname(parent_dir)  # src的父目录是项目根目录
        
        return project_root
    
    def ensure_dir(self, directory):
        """
        确保目录存在，如果不存在则创建
        
        参数:
            directory (str): 需要确保存在的目录路径
            
        返回:
            bool: 操作是否成功
        """
        if not os.path.exists(directory):
            try:
                os.makedirs(directory)
                logger.info(f"已创建目录: {directory}")
                return True
            except Exception as e:
                logger.error(f"创建目录失败: {directory}, 错误: {e}")
                return False
        return True
    
    def get_timestamp(self):
        """
        获取当前时间戳字符串
        
        返回:
            str: 格式化的时间戳字符串
        """
        return datetime.now().strftime("%Y%m%d_%H%M%S")
    
    def copy_file(self, source_path, target_path):
        """
        复制文件
        
        参数:
            source_path (str): 源文件路径
            target_path (str): 目标文件路径
            
        返回:
            bool: 操作是否成功
        """
        try:
            # 确保目标目录存在
            target_dir = os.path.dirname(target_path)
            self.ensure_dir(target_dir)
            
            # 复制文件
            shutil.copy2(source_path, target_path)
            logger.info(f"已复制文件: {source_path} -> {target_path}")
            return True
        except Exception as e:
            logger.error(f"复制文件失败: {source_path} -> {target_path}, 错误: {e}")
            return False
    
    def delete_file(self, file_path):
        """
        删除文件
        
        参数:
            file_path (str): 要删除的文件路径
            
        返回:
            bool: 操作是否成功
        """
        if os.path.exists(file_path):
            try:
                os.remove(file_path)
                logger.info(f"已删除文件: {file_path}")
                return True
            except Exception as e:
                logger.error(f"删除文件失败: {file_path}, 错误: {e}")
                return False
        else:
            logger.warning(f"文件不存在，无需删除: {file_path}")
            return False
    
    def get_template_path(self, template_name):
        """
        获取模板文件的完整路径
        
        参数:
            template_name (str): 模板文件名
            
        返回:
            str: 模板文件的完整路径
        """
        return os.path.join(self.templates_dir, template_name)
    
    def get_output_path(self, filename, timestamp=None):
        """
        获取输出文件的完整路径，可选添加时间戳
        
        参数:
            filename (str): 文件名
            timestamp (str, optional): 时间戳，如果为None则不添加时间戳
            
        返回:
            str: 输出文件的完整路径
        """
        # 如果需要添加时间戳
        if timestamp:
            # 分离文件名和扩展名
            name, ext = os.path.splitext(filename)
            # 添加时间戳
            filename = f"{name}_{timestamp}{ext}"
        
        return os.path.join(self.output_dir, filename)
    
    def get_chart_path(self, chart_name, timestamp=None):
        """
        获取图表文件的完整路径，可选添加时间戳
        
        参数:
            chart_name (str): 图表文件名
            timestamp (str, optional): 时间戳，如果为None则不添加时间戳
            
        返回:
            str: 图表文件的完整路径
        """
        # 如果需要添加时间戳
        if timestamp:
            # 分离文件名和扩展名
            name, ext = os.path.splitext(chart_name)
            # 添加时间戳
            chart_name = f"{name}_{timestamp}{ext}"
        
        return os.path.join(self.charts_dir, chart_name)
    
    def list_files(self, directory, extension=None):
        """
        列出目录中的文件
        
        参数:
            directory (str): 要列出文件的目录路径
            extension (str, optional): 文件扩展名过滤器，如 '.docx'
            
        返回:
            list: 文件路径列表
        """
        if not os.path.exists(directory):
            logger.warning(f"目录不存在: {directory}")
            return []
        
        files = []
        for filename in os.listdir(directory):
            file_path = os.path.join(directory, filename)
            
            # 只包含文件，不包含目录
            if os.path.isfile(file_path):
                # 如果指定了扩展名，则只包含匹配的文件
                if extension:
                    if filename.endswith(extension):
                        files.append(file_path)
                else:
                    files.append(file_path)
        
        return files

# 创建单例实例，方便导入使用
file_manager = FileManager()

# 主函数
def main():
    """
    主函数，用于测试文件管理功能
    """
    # 创建文件管理器实例
    manager = FileManager()
    
    # 获取项目根目录
    print(f"项目根目录: {manager.project_root}")
    
    # 列出templates目录中的文件
    template_files = manager.list_files(manager.templates_dir)
    print(f"模板文件数量: {len(template_files)}")
    for file in template_files[:5]:  # 只显示前5个
        print(f"- {os.path.basename(file)}")
    
    # 生成带时间戳的输出路径
    timestamp = manager.get_timestamp()
    output_path = manager.get_output_path("测试文件.txt", timestamp)
    print(f"输出文件路径: {output_path}")
    
    # 生成图表路径
    chart_path = manager.get_chart_path("测试图表.png", timestamp)
    print(f"图表文件路径: {chart_path}")

# 程序入口
if __name__ == "__main__":
    main() 