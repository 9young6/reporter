#!/usr/bin/env python3
"""
模板创建示例

包含创建各种类型模板的示例代码：
1. 创建简单的docx模板文件
2. 创建符合docxtpl要求的模板文件
"""

import os
import sys
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

# 添加项目根目录到Python路径
sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

def create_simple_template():
    """创建简单的docx模板文件"""
    print("创建简单模板文件...")
    
    # 创建新文档
    doc = Document()
    
    # 添加标题
    title = doc.add_heading("{{ title }}", 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # 添加姓名
    doc.add_paragraph("姓名: {{ name }}")
    
    # 添加空行
    doc.add_paragraph("")
    
    # 添加表格
    doc.add_heading("项目列表", 1)
    table = doc.add_table(rows=1, cols=2)
    table.style = 'Table Grid'
    
    # 设置表头
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = "项目名称"
    hdr_cells[1].text = "数值"
    
    # 添加表格数据占位符
    doc.add_paragraph("{% for item in items %}")
    row = table.add_row()
    row.cells[0].text = "{{ item.name }}"
    row.cells[1].text = "{{ item.value }}"
    doc.add_paragraph("{% endfor %}")
    
    # 保存文件
    output_dir = "tests/output"
    if not os.path.exists(output_dir):
        os.makedirs(output_dir, exist_ok=True)
    
    output_path = os.path.join(output_dir, "simple_template.docx")
    doc.save(output_path)
    print(f"模板已保存到: {output_path}")
    return output_path

def create_docxtpl_template():
    """创建符合docxtpl要求的模板文件"""
    print("创建docxtpl模板文件...")
    
    # 创建新文档
    doc = Document()
    
    # 添加标题
    title = doc.add_heading("{{title}}", 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # 添加姓名
    doc.add_paragraph("姓名: {{name}}")
    
    # 添加空行
    doc.add_paragraph("")
    
    # 添加表格 - 不使用循环标记，由docxtpl自动处理
    doc.add_heading("项目列表", 1)
    table = doc.add_table(rows=1, cols=2)
    table.style = 'Table Grid'
    
    # 设置表头
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = "项目名称"
    hdr_cells[1].text = "数值"
    
    # 添加一行作为示例，docxtpl会复制这一行
    row = table.add_row()
    row.cells[0].text = "{{items[0].name}}"
    row.cells[1].text = "{{items[0].value}}"
    
    # 添加图片占位符
    doc.add_heading("图片示例", 1)
    img_para = doc.add_paragraph()
    img_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img_para.add_run("[这里将显示图片]")
    
    # 保存文件
    output_dir = "tests/output"
    if not os.path.exists(output_dir):
        os.makedirs(output_dir, exist_ok=True)
    
    output_path = os.path.join(output_dir, "docxtpl_template.docx")
    doc.save(output_path)
    print(f"模板已保存到: {output_path}")
    return output_path

def main():
    """主函数：创建所有类型的模板示例"""
    print("====== 开始创建模板示例 ======")
    
    create_simple_template()
    create_docxtpl_template()
    
    print("====== 模板创建完成 ======")

if __name__ == "__main__":
    main() 