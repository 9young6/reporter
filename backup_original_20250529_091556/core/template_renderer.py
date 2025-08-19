#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
模板渲染器

提供模板渲染功能，支持简单文本模板和docxtpl模板
"""

import os
import sys
import logging
import traceback
from typing import Dict, Any
from jinja2 import Template

# 创建 logger
logger = logging.getLogger(__name__)

class TemplateRenderer:
    """
    模板渲染器
    
    提供模板渲染功能，支持简单文本模板和docxtpl模板
    """
    
    def __init__(self):
        """初始化模板渲染器"""
        pass
    
    def render_template(self, template_path: str, output_path: str, context: Dict[str, Any]) -> bool:
        """
        渲染模板
        
        Args:
            template_path: 模板文件路径
            output_path: 输出文件路径
            context: 渲染上下文
            
        Returns:
            渲染是否成功
        """
        # 获取文件扩展名
        ext = os.path.splitext(template_path)[1].lower()
        
        if ext == '.docx':
            return self._render_docx_template(template_path, output_path, context)
        else:
            return self._render_text_template(template_path, output_path, context)
    
    def _render_text_template(self, template_path: str, output_path: str, context: Dict[str, Any]) -> bool:
        """渲染文本模板"""
        try:
            logger.debug(f"开始渲染文本模板: {template_path}")
            
            # 读取模板内容
            with open(template_path, 'r', encoding='utf-8') as f:
                template_content = f.read()
            
            logger.debug(f"模板内容长度: {len(template_content)} 字符")
            
            # 使用Jinja2渲染
            template = Template(template_content)
            rendered_content = template.render(**context)
            
            logger.debug(f"渲染后内容长度: {len(rendered_content)} 字符")
            
            # 确保输出目录存在
            output_dir = os.path.dirname(output_path)
            if output_dir and not os.path.exists(output_dir):
                logger.debug(f"创建输出目录: {output_dir}")
                os.makedirs(output_dir, exist_ok=True)
            
            # 写入渲染结果
            with open(output_path, 'w', encoding='utf-8') as f:
                f.write(rendered_content)
            
            # 检查文件是否创建成功
            if os.path.exists(output_path):
                file_size = os.path.getsize(output_path)
                logger.info(f"文本模板渲染成功，文件已创建: {output_path} ({file_size} 字节)")
                return True
            else:
                logger.error(f"文件未成功创建: {output_path}")
                return False
            
        except Exception as e:
            logger.error(f"文本模板渲染失败: {e}")
            logger.error(traceback.format_exc())
            return False
    
    def _render_docx_template(self, template_path: str, output_path: str, context: Dict[str, Any]) -> bool:
        """渲染docx模板"""
        try:
            from docxtpl import DocxTemplate
            
            # 创建模板对象
            doc = DocxTemplate(template_path)
            
            # 渲染模板
            doc.render(context)
            
            # 确保输出目录存在
            output_dir = os.path.dirname(output_path)
            if output_dir and not os.path.exists(output_dir):
                os.makedirs(output_dir, exist_ok=True)
            
            # 保存结果
            doc.save(output_path)
            
            logger.info(f"Word模板渲染成功: {output_path}")
            return True
            
        except Exception as e:
            logger.error(f"Word模板渲染失败: {e}")
            logger.error(traceback.format_exc())
            return False

# 测试函数
def test_template_rendering():
    """测试模板渲染功能"""
    import tempfile
    
    # 设置日志
    logging.basicConfig(level=logging.INFO)
    
    print("开始测试模板渲染...")
    
    # 创建临时目录
    with tempfile.TemporaryDirectory() as temp_dir:
        # 创建一个简单的文本模板
        template_path = os.path.join(temp_dir, "test_template.txt")
        with open(template_path, "w", encoding="utf-8") as f:
            f.write("Hello, {{ name }}!\n")
            f.write("Today is {{ date }}.\n")
            f.write("Your lucky number is {{ number }}.\n")
        
        # 创建渲染上下文
        context = {
            "name": "World",
            "date": "2024-05-28",
            "number": 42
        }
        
        # 创建输出路径
        output_path = os.path.join(temp_dir, "test_output.txt")
        
        # 创建渲染器
        renderer = TemplateRenderer()
        
        # 渲染模板
        success = renderer.render_template(template_path, output_path, context)
        
        if success:
            print(f"模板渲染成功，输出文件: {output_path}")
            
            # 读取渲染结果
            with open(output_path, "r", encoding="utf-8") as f:
                content = f.read()
                print("渲染结果:")
                print("-" * 20)
                print(content)
                print("-" * 20)
            
            return True
        else:
            print("模板渲染失败")
            return False


if __name__ == "__main__":
    test_template_rendering() 