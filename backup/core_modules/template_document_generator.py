"""
模板文档生成器模块
连接DocumentGenerator和TemplateRenderer，实现基于Jinja2的文档生成
"""

from core.document_generator import DocumentGenerator
from core.template_renderer import TemplateRenderer
import os
import tempfile
from docxtpl import InlineImage
from docx.shared import Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH

class TemplateDocumentGenerator:
    """
    模板文档生成器
    
    连接DocumentGenerator和TemplateRenderer，实现两阶段文档生成
    """
    
    def __init__(self):
        """初始化模板文档生成器"""
        self.doc_generator = DocumentGenerator()
        self.template_renderer = TemplateRenderer()
    
    def generate_document_from_template(self, content_template, variables, output_path):
        """
        从内容模板生成文档
        
        Args:
            content_template: ContentTemplate对象
            variables: 变量字典
            output_path: 输出文件路径
            
        Returns:
            bool: 生成成功返回True，否则返回False
        """
        try:
            # 第一阶段：生成中间Word模板
            temp_template = tempfile.NamedTemporaryFile(suffix='.docx', delete=False).name
            self._generate_docx_template(content_template, temp_template)
            
            # 第二阶段：使用数据渲染模板
            render_data = self._prepare_render_data(content_template, variables)
            self.template_renderer.render_template(temp_template, render_data, output_path)
            
            # 清理临时文件
            if os.path.exists(temp_template):
                os.remove(temp_template)
                
            return True
        except Exception as e:
            print(f"生成文档失败: {e}")
            import traceback
            traceback.print_exc()
            return False
    
    def _generate_docx_template(self, content_template, output_path):
        """
        生成Word模板文件
        
        Args:
            content_template: ContentTemplate对象
            output_path: 输出模板路径
        """
        # 使用DocumentGenerator创建新文档
        doc_gen = self.doc_generator
        
        # 添加标题和作者
        doc_gen.add_article_title(content_template.template_data["report"].get("title", "报告标题"))
        doc_gen.add_author_name(content_template.template_data["report"].get("author", "报告作者"))
        
        # 添加目录
        doc_gen.add_toc()
        
        # 处理各章节，但使用Jinja2语法
        for section in content_template.get_sections():
            self._process_template_section(doc_gen, section, content_template, level=1)
        
        # 保存模板
        doc_gen.save_document(output_path)
    
    def _process_template_section(self, doc, section, content_template, level=1):
        """
        处理模板章节
        
        Args:
            doc: DocumentGenerator对象
            section: 章节配置字典
            content_template: ContentTemplate对象
            level: 章节级别
        """
        # 添加章节标题
        if level == 1:
            doc.add_heading_1(section["title"])
        elif level == 2:
            doc.add_heading_2(section["title"])
        elif level == 3:
            doc.add_heading_3(section["title"])
        else:
            doc.add_paragraph_with_style(section["title"], "Heading 4")
        
        # 添加章节内容（带变量占位符）
        if "content" in section and section["content"]:
            doc.add_body_text(section["content"])
        
        # 处理表格（使用Jinja2循环）
        if "tables" in section and section["tables"]:
            for table_id in section["tables"]:
                if table_id in content_template.template_data["tables"]:
                    table_config = content_template.template_data["tables"][table_id]
                    
                    # 创建支持Jinja2循环的表格
                    self._add_jinja_table(
                        doc, 
                        table_config["title"],
                        table_config["columns"],
                        table_id + "_data"  # 表格数据变量名
                    )
        
        # 处理图表（使用Jinja2图片变量）
        if "charts" in section and section["charts"]:
            for chart_id in section["charts"]:
                if chart_id in content_template.template_data["charts"]:
                    chart_config = content_template.template_data["charts"][chart_id]
                    
                    # 创建支持Jinja2图片的占位符
                    self._add_jinja_image(
                        doc,
                        chart_config["title"],
                        chart_id + "_image"  # 图片变量名
                    )
        
        # 处理子章节
        if "subsections" in section and section["subsections"]:
            for subsection in section["subsections"]:
                self._process_template_section(doc, subsection, content_template, level=level+1)
    
    def _add_jinja_table(self, doc, title, columns, data_variable):
        """
        添加支持Jinja2循环的表格
        
        Args:
            doc: DocumentGenerator对象
            title: 表格标题
            columns: 列名列表
            data_variable: 数据变量名
        """
        # 添加表格标题
        doc.add_paragraph_with_style(title, "Table Title")
        
        # 创建表格
        table = doc.doc.add_table(rows=1, cols=len(columns))
        table.style = "Table Grid"
        
        # 设置表头
        hdr_cells = table.rows[0].cells
        for i, col in enumerate(columns):
            hdr_cells[i].text = col
        
        # 添加一行作为示例，docxtpl会自动复制这一行
        # 对于docxtpl，直接使用数组索引[0]访问第一个元素
        row = table.add_row()
        for i, col in enumerate(columns):
            field = col.lower().replace(" ", "_").replace("（", "").replace("）", "")
            row.cells[i].text = f"{{{{{data_variable}[0].{field}}}}}"
        
        # 添加提示说明
        doc.add_body_text(f"(表格数据从 {data_variable} 变量中获取)")
    
    def _add_jinja_image(self, doc, title, image_variable):
        """
        添加支持图片插入的模板
        
        Args:
            doc: DocumentGenerator对象
            title: 图片标题
            image_variable: 图片变量名
        """
        # 添加图片标题
        doc.add_paragraph_with_style(title, "Chart Title")
        
        # 添加图片占位符段落
        # 对于docxtpl，需要一个特殊的格式来标记图片位置
        img_para = doc.doc.add_paragraph()
        img_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        img_para.add_run(f"[图片:{{{{{image_variable}}}}}]")
        
        # 添加图片描述
        doc.add_body_text(f"图片描述: {{{{{image_variable}_description}}}}")
    
    def _prepare_render_data(self, content_template, variables):
        """
        准备渲染数据
        
        Args:
            content_template: ContentTemplate对象
            variables: 变量字典
            
        Returns:
            dict: 渲染数据字典
        """
        render_data = variables.copy()
        
        # 处理表格数据 - 确保每个表格数据列表至少有一个默认元素
        for table_id, table_config in content_template.template_data.get("tables", {}).items():
            data_key = table_id + "_data"
            
            # 如果没有提供表格数据或数据为空，添加一个默认元素
            if data_key not in render_data or not render_data[data_key]:
                # 创建默认表格行数据
                default_row = {}
                for col in table_config.get("columns", []):
                    field = col.lower().replace(" ", "_").replace("（", "").replace("）", "")
                    default_row[field] = "无数据"
                
                render_data[data_key] = [default_row]
        
        # 处理图片数据
        for chart_id, chart_config in content_template.template_data.get("charts", {}).items():
            image_var = chart_id + "_image"
            desc_var = chart_id + "_image_description"
            
            # 如果没有提供图片，则添加默认描述
            if image_var not in render_data:
                render_data[image_var] = ""  # 空字符串表示没有图片
                render_data[desc_var] = chart_config.get("description", "无图片数据")
        
        return render_data 