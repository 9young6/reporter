#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
文本处理工具类

提供文本规范化、特殊字符处理等功能
"""

import re
import logging

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class TextProcessor:
    """
    文本处理工具类
    
    提供文本规范化、特殊字符处理等功能
    """
    
    def __init__(self):
        """
        初始化文本处理器
        """
        # 特殊字符映射字典
        self.char_mapping = {
            '—': '-',  # 破折号
            '－': '-',  # 全角减号
            '（': '(',  # 全角左括号
            '）': ')',  # 全角右括号
            '；': ';',  # 全角分号
            '，': ',',  # 全角逗号
            '。': '.',  # 全角句号
            '"': '"',   # 全角左引号
            '"': '"',   # 全角右引号
            ''': "'",   # 全角左单引号
            ''': "'",   # 全角右单引号
            '：': ':',  # 全角冒号
            '！': '!',  # 全角感叹号
            '？': '?',  # 全角问号
            '【': '[',  # 全角左方括号
            '】': ']',  # 全角右方括号
            '…': '...', # 省略号
            '·': '.',   # 间隔号
            '℃': 'C',   # 摄氏度
            '％': '%',  # 百分号
            '＋': '+',  # 加号
            '×': '*',   # 乘号
            '÷': '/',   # 除号
            '≤': '<=',  # 小于等于
            '≥': '>='   # 大于等于
        }
    
    def normalize_text(self, text):
        """
        规范化文本，处理特殊字符和空白
        
        参数:
            text (str): 需要规范化的文本
            
        返回:
            str: 规范化后的文本
        """
        # 检查是否为空文本
        if not text:
            return ""
        
        # 处理特殊字符
        normalized_text = text
        
        # 遍历字符映射字典，替换特殊字符
        for old_char, new_char in self.char_mapping.items():
            normalized_text = normalized_text.replace(old_char, new_char)
        
        # 规范化空白字符（将多个空白字符替换为单个空格）
        normalized_text = ' '.join(normalized_text.split())
        
        # 移除标点符号前的空格
        normalized_text = re.sub(r'\s+([,.;:!?)])', r'\1', normalized_text)
        
        # 移除左括号后的空格
        normalized_text = re.sub(r'[(]\s+', r'(', normalized_text)
        
        # 返回处理后的文本，去除首尾空白
        return normalized_text.strip()
    
    def clean_title_text(self, title):
        """
        清理标题文本，去除编号
        
        参数:
            title (str): 标题文本
            
        返回:
            str: 清理后的标题
        """
        # 检查是否为空标题
        if not title:
            return ""
        
        # 移除一级标题的编号："1 标题" -> "标题"
        match = re.match(r'^\d+\s+(.*)', title)
        if match:
            return match.group(1)
        
        # 移除二级标题的编号："1.1 标题" -> "标题"
        match = re.match(r'^\d+\.\d+\s+(.*)', title)
        if match:
            return match.group(1)
        
        # 移除三级标题的编号："1.1.1 标题" -> "标题"
        match = re.match(r'^\d+\.\d+\.\d+\s+(.*)', title)
        if match:
            return match.group(1)
        
        # 如果没有匹配任何模式，返回原始标题
        return title
    
    def is_title_line(self, text, style_name=None):
        """
        判断文本是否是标题行
        
        参数:
            text (str): 文本内容
            style_name (str, optional): 段落样式名称
            
        返回:
            tuple: (是否标题, 标题级别)
        """
        # 检查是否为空文本
        if not text:
            return False, 0
        
        # 检查段落样式
        if style_name and style_name.startswith('Heading'):
            # 尝试从样式名称中提取级别
            try:
                level = int(style_name.replace('Heading ', ''))
                return True, level
            except ValueError:
                # 如果无法提取级别，默认为1级
                return True, 1
        
        # 检查一级标题格式: "1 标题"
        if re.match(r'^\d+\s+\S', text):
            return True, 1
        
        # 检查二级标题格式: "1.1 标题"
        elif re.match(r'^\d+\.\d+\s+\S', text):
            return True, 2
        
        # 检查三级标题格式: "1.1.1 标题"
        elif re.match(r'^\d+\.\d+\.\d+\s+\S', text):
            return True, 3
        
        # 检查特殊标题
        elif text in ["前言", "参考文献", "附录A"]:
            return True, 1
        
        # 如果不是标题，返回False和0级别
        return False, 0
    
    def process_list_item(self, text):
        """
        处理列表项，规范化列表项格式
        
        参数:
            text (str): 列表项文本
            
        返回:
            tuple: (是否列表项, 处理后的文本)
        """
        # 检查是否为空文本
        if not text:
            return False, ""
        
        # 检查是否是字母列表项："a) 内容"
        match = re.match(r'^([a-z])[)）]\s*(.*)', text)
        if match:
            return True, f"{match.group(1)}) {match.group(2)}"
        
        # 检查是否是数字列表项："1) 内容"
        match = re.match(r'^(\d+)[)）]\s*(.*)', text)
        if match:
            return True, f"{match.group(1)}) {match.group(2)}"
        
        # 如果不是列表项，返回False和原始文本
        return False, text

# 创建单例实例，方便导入使用
text_processor = TextProcessor()

# 主函数
def main():
    """
    主函数，用于测试文本处理功能
    """
    # 创建文本处理器实例
    processor = TextProcessor()
    
    # 测试文本规范化
    test_text = "这是一个  测试文本，包含　特殊字符（如全角括号）和　多余的空格。"
    normalized = processor.normalize_text(test_text)
    print(f"原始文本: {test_text}")
    print(f"规范化后: {normalized}")
    
    # 测试标题清理
    test_title = "1.2.3 这是一个测试标题"
    cleaned_title = processor.clean_title_text(test_title)
    print(f"原始标题: {test_title}")
    print(f"清理后: {cleaned_title}")
    
    # 测试标题判断
    titles = ["1 引言", "1.1 背景", "1.1.1 项目概述", "普通文本", "前言"]
    for title in titles:
        is_title, level = processor.is_title_line(title)
        if is_title:
            print(f"'{title}' 是 {level} 级标题")
        else:
            print(f"'{title}' 不是标题")
    
    # 测试列表项处理
    list_items = ["a) 第一项", "1) 第二项", "普通文本"]
    for item in list_items:
        is_list, processed = processor.process_list_item(item)
        if is_list:
            print(f"'{item}' 是列表项，处理后: '{processed}'")
        else:
            print(f"'{item}' 不是列表项")

# 程序入口
if __name__ == "__main__":
    main() 