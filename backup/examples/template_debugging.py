#!/usr/bin/env python3
"""
模板调试脚本

提供测试和调试docxtpl模板的工具，包括：
1. 基本模板渲染测试
2. 表格数据渲染测试
3. 图片插入测试
"""

import os
import sys
from pathlib import Path

# 添加项目根目录到Python路径
sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from docxtpl import DocxTemplate, InlineImage
from docx.shared import Cm

def test_simple_template():
    """测试简单模板"""
    print("开始测试简单模板...")
    
    # 使用已创建的模板文件
    template_path = "tests/output/simple_template.docx"
    if not os.path.exists(template_path):
        print(f"错误：模板文件不存在: {template_path}")
        print("请先运行 examples/create_template_examples.py 创建模板")
        return
    
    # 准备渲染数据
    context = {
        'title': '测试文档',
        'name': '张三',
        'items': [
            {'name': '项目1', 'value': 100},
            {'name': '项目2', 'value': 200},
            {'name': '项目3', 'value': 300},
        ]
    }
    
    try:
        # 创建DocxTemplate对象
        print(f"加载模板: {template_path}")
        doc = DocxTemplate(template_path)
        
        # 渲染模板
        print("渲染模板...")
        doc.render(context)
        
        # 保存结果
        output_path = "tests/output/simple_template_result.docx"
        doc.save(output_path)
        print(f"成功保存到: {output_path}")
        
    except Exception as e:
        print(f"渲染失败: {e}")
        import traceback
        traceback.print_exc()

def test_docxtpl_template():
    """测试docxtpl模板"""
    print("开始测试docxtpl模板...")
    
    # 使用已创建的模板文件
    template_path = "tests/output/docxtpl_template.docx"
    if not os.path.exists(template_path):
        print(f"错误：模板文件不存在: {template_path}")
        print("请先运行 examples/create_template_examples.py 创建模板")
        return
    
    # 准备渲染数据
    context = {
        'title': '测试文档',
        'name': '张三',
        'items': [
            {'name': '项目1', 'value': 100},
            {'name': '项目2', 'value': 200},
            {'name': '项目3', 'value': 300},
        ]
    }
    
    try:
        # 创建DocxTemplate对象
        print(f"加载模板: {template_path}")
        doc = DocxTemplate(template_path)
        
        # 渲染模板
        print("渲染模板...")
        doc.render(context)
        
        # 保存结果
        output_path = "tests/output/docxtpl_template_result.docx"
        doc.save(output_path)
        print(f"成功保存到: {output_path}")
        
    except Exception as e:
        print(f"渲染失败: {e}")
        import traceback
        traceback.print_exc()

def test_image_template():
    """测试图片插入功能"""
    print("开始测试图片插入...")
    
    # 使用已创建的模板文件
    template_path = "tests/output/docxtpl_template.docx"
    if not os.path.exists(template_path):
        print(f"错误：模板文件不存在: {template_path}")
        print("请先运行 examples/create_template_examples.py 创建模板")
        return
    
    # 查找测试图片
    test_image = "tests/output/charts/test_pie_chart.png"
    if not os.path.exists(test_image):
        print(f"警告：测试图片不存在: {test_image}")
        print("图片相关功能将无法测试")
        test_image = None
    
    # 准备渲染数据
    context = {
        'title': '图片测试文档',
        'name': '图片测试',
        'items': [
            {'name': '测试项目', 'value': 100},
        ]
    }
    
    # 添加图片数据
    if test_image:
        try:
            # 创建DocxTemplate对象
            print(f"加载模板: {template_path}")
            doc = DocxTemplate(template_path)
            
            # 添加图片
            context['image'] = InlineImage(doc, test_image, width=Cm(10))
            
            # 渲染模板
            print("渲染模板...")
            doc.render(context)
            
            # 保存结果
            output_path = "tests/output/image_template_result.docx"
            doc.save(output_path)
            print(f"成功保存到: {output_path}")
            
        except Exception as e:
            print(f"渲染失败: {e}")
            import traceback
            traceback.print_exc()

def main():
    """主函数：运行所有模板测试"""
    print("====== 开始模板调试 ======")
    
    # 确保输出目录存在
    output_dir = "tests/output"
    os.makedirs(output_dir, exist_ok=True)
    
    # 运行测试
    test_simple_template()
    print("\n" + "-"*50 + "\n")
    test_docxtpl_template()
    print("\n" + "-"*50 + "\n")
    test_image_template()
    
    print("\n====== 调试完成 ======")

if __name__ == "__main__":
    main() 