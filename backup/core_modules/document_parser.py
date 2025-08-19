"""
文档解析器模块
负责读取现有Word文档并转换为带有jinja2格式的模板
"""

from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
import re
import os
import yaml
import json


class DocumentParser:
    """
    文档解析器类
    用于解析现有Word文档并生成模板和配置文件
    """
    
    def __init__(self):
        """初始化文档解析器"""
        self.parsed_sections = []
        self.parsed_tables = []
        self.parsed_images = []
        self.template_variables = {}
        
    def parse_document(self, input_file):
        """解析Word文档"""
        print(f"开始解析文档: {input_file}")
        
        if not os.path.exists(input_file):
            raise FileNotFoundError(f"文档文件不存在: {input_file}")
        
        # 加载文档
        doc = Document(input_file)
        
        # 解析文档结构
        self._extract_document_structure(doc)
        
        # 解析表格
        self._extract_tables(doc)
        
        # 解析图片
        self._extract_images(doc)
        
        print("文档解析完成")
        
    def _extract_document_structure(self, doc):
        """提取文档结构"""
        print("提取文档结构...")
        
        current_section = None
        section_counter = {"1": 0, "2": 0, "3": 0}
        
        for paragraph in doc.paragraphs:
            style_name = paragraph.style.name
            text = paragraph.text.strip()
            
            if not text:  # 跳过空段落
                continue
            
            # 判断标题级别
            if self._is_heading(style_name):
                level = self._get_heading_level(style_name)
                
                # 更新章节计数器
                if level == 1:
                    section_counter["1"] += 1
                    section_counter["2"] = 0
                    section_counter["3"] = 0
                elif level == 2:
                    section_counter["2"] += 1
                    section_counter["3"] = 0
                elif level == 3:
                    section_counter["3"] += 1
                
                # 创建章节对象
                section = {
                    "level": level,
                    "title": text,
                    "section_number": self._get_section_number(section_counter, level),
                    "content": []
                }
                
                self.parsed_sections.append(section)
                current_section = section
                
            else:
                # 处理正文内容
                if current_section is not None:
                    # 检查是否包含可能的变量
                    processed_text = self._process_text_for_variables(text)
                    
                    content_item = {
                        "type": "text",
                        "content": processed_text
                    }
                    
                    current_section["content"].append(content_item)
    
    def _is_heading(self, style_name):
        """判断是否为标题样式"""
        heading_patterns = [
            'Heading', 'heading', '标题', 'Title', 'title',
            'Heading 1', 'Heading 2', 'Heading 3',
            'Heading 1 Custom', 'Heading 2 Custom', 'Heading 3 Custom'
        ]
        
        for pattern in heading_patterns:
            if pattern in style_name:
                return True
        
        return False
    
    def _get_heading_level(self, style_name):
        """获取标题级别"""
        if '1' in style_name or 'One' in style_name:
            return 1
        elif '2' in style_name or 'Two' in style_name:
            return 2
        elif '3' in style_name or 'Three' in style_name:
            return 3
        else:
            return 1  # 默认为一级标题
    
    def _get_section_number(self, counter, level):
        """获取章节编号"""
        if level == 1:
            return f"{counter['1']}"
        elif level == 2:
            return f"{counter['1']}.{counter['2']}"
        elif level == 3:
            return f"{counter['1']}.{counter['2']}.{counter['3']}"
        else:
            return "1"
    
    def _process_text_for_variables(self, text):
        """处理文本中的潜在变量"""
        # 识别数字模式并转换为变量
        patterns = [
            (r'\d+年\d+月\d+日', 'report_date'),
            (r'\d+年\d+月', 'report_period'),
            (r'\d+个', 'count_value'),
            (r'\d+台', 'server_count'),
            (r'\d+%', 'percentage_value'),
            (r'\d+\.?\d*ms', 'latency_value'),
            (r'\d+\.?\d*MB/s', 'bandwidth_value'),
            (r'\d+\.?\d*GB', 'storage_value'),
        ]
        
        processed_text = text
        for pattern, var_type in patterns:
            matches = re.findall(pattern, text)
            for match in matches:
                var_name = f"{var_type}_{len(self.template_variables) + 1}"
                self.template_variables[var_name] = match
                processed_text = processed_text.replace(match, f"{{{{ {var_name} }}}}")
        
        return processed_text
    
    def _extract_tables(self, doc):
        """提取表格信息"""
        print("提取表格信息...")
        
        table_counter = 0
        for table in doc.tables:
            table_counter += 1
            
            # 获取表头
            headers = []
            if len(table.rows) > 0:
                for cell in table.rows[0].cells:
                    headers.append(cell.text.strip())
            
            # 生成示例数据（不使用原文档中的模板语法）
            sample_data = []
            for i in range(2):  # 生成2行示例数据
                row_data = {}
                for header in headers:
                    key = header.replace(' ', '_').replace('：', '').lower()
                    # 根据列名生成合适的示例数据
                    if '服务器' in header or '机器' in header:
                        row_data[key] = f"SERVER{i+1:03d}"
                    elif 'IP' in header or 'ip' in header:
                        row_data[key] = f"192.168.1.{100+i}"
                    elif 'CPU' in header or 'cpu' in header:
                        if '使用率' in header:
                            row_data[key] = f"{45 + i*5}%"
                        else:
                            row_data[key] = f"{4 + i*2}核心"
                    elif '内存' in header:
                        if '使用率' in header:
                            row_data[key] = f"{60 + i*5}%"
                        else:
                            row_data[key] = f"{16 + i*8}GB"
                    elif '存储' in header or '磁盘' in header:
                        if '使用率' in header:
                            row_data[key] = f"{30 + i*10}%"
                        else:
                            row_data[key] = f"{500 + i*500}GB"
                    elif '状态' in header:
                        row_data[key] = "正常" if i == 0 else "警告"
                    elif '响应时间' in header:
                        row_data[key] = f"{100 + i*50}ms"
                    elif '并发' in header:
                        row_data[key] = f"{1000 + i*500}"
                    elif '错误率' in header:
                        row_data[key] = f"{0.1 + i*0.2}%"
                    elif '带宽' in header:
                        row_data[key] = f"{100 + i*50}Mbps"
                    elif '优先级' in header:
                        row_data[key] = "高" if i == 0 else "中"
                    elif '成本' in header:
                        row_data[key] = f"{10 + i*5}万元"
                    elif '时间' in header or '周期' in header:
                        row_data[key] = f"{2 + i}个月"
                    else:
                        # 默认生成通用示例数据
                        row_data[key] = f"示例数据{i+1}"
                
                sample_data.append(row_data)
            
            # 生成表格变量名
            table_var_name = f"table_{table_counter}_data"
            
            table_info = {
                "table_id": table_counter,
                "variable_name": table_var_name,
                "headers": headers,
                "sample_data": sample_data,
                "description": f"表格{table_counter}"
            }
            
            self.parsed_tables.append(table_info)
    
    def _extract_images(self, doc):
        """提取图片信息"""
        print("提取图片信息...")
        
        image_counter = 0
        # 通过文档关系获取图片信息
        for rel in doc.part.rels.values():
            if "image" in rel.target_ref:
                image_counter += 1
                
                image_var_name = f"image_{image_counter}"
                
                image_info = {
                    "image_id": image_counter,
                    "variable_name": image_var_name,
                    "description": f"图片{image_counter}",
                    "placeholder": f"图片占位符_{image_counter}"
                }
                
                self.parsed_images.append(image_info)
    
    def generate_template(self, output_file):
        """生成模板文件"""
        print(f"生成模板文件: {output_file}")
        
        # 使用模板渲染器创建适合docxtpl的模板
        from core.template_renderer import TemplateRenderer
        
        renderer = TemplateRenderer()
        
        # 创建模板数据结构
        template_data = {
            "title": "{{ report_title }}",
            "author": "{{ author_name }}",
            "sections": []
        }
        
        # 处理章节
        for section in self.parsed_sections:
            section_data = {
                "title": section["title"],
                "level": section["level"],
                "content": []
            }
            
            # 添加内容
            for content_item in section["content"]:
                if content_item["type"] == "text":
                    section_data["content"].append({
                        "type": "text",
                        "text": content_item["content"]
                    })
            
            template_data["sections"].append(section_data)
        
        # 添加表格数据
        template_data["tables"] = []
        for table_info in self.parsed_tables:
            template_data["tables"].append({
                "description": table_info["description"],
                "headers": table_info["headers"],
                "variable_name": table_info["variable_name"]
            })
        
        # 添加图片数据
        template_data["images"] = []
        for image_info in self.parsed_images:
            template_data["images"].append({
                "description": image_info["description"],
                "variable_name": image_info["variable_name"]
            })
        
        # 使用渲染器创建模板
        renderer.create_working_template(output_file, template_data)
        
        print(f"模板文件已生成: {output_file}")
    
    def generate_config(self, output_file):
        """生成配置文件"""
        print(f"生成配置文件: {output_file}")
        
        config = {
            "report_title": "{{ report_title }}",
            "report_meta": {
                "author": "{{ author_name }}",
                "date": "{{ report_date }}",
                "version": "{{ version }}"
            },
            "template_variables": self.template_variables,
            "sections": []
        }
        
        # 添加章节配置
        for section in self.parsed_sections:
            section_config = {
                "level": section["level"],
                "title": section["title"],
                "content": []
            }
            
            # 添加内容配置
            for content_item in section["content"]:
                if content_item["type"] == "text":
                    section_config["content"].append({
                        "type": "text",
                        "template": content_item["content"]
                    })
            
            config["sections"].append(section_config)
        
        # 添加表格配置
        for table_info in self.parsed_tables:
            table_config = {
                "type": "table",
                "variable_name": table_info["variable_name"],
                "headers": table_info["headers"],
                "description": table_info["description"],
                "sample_data": table_info["sample_data"]
            }
            
            # 将表格添加到最后一个章节
            if config["sections"]:
                config["sections"][-1]["content"].append(table_config)
        
        # 添加图片配置
        for image_info in self.parsed_images:
            image_config = {
                "type": "image",
                "variable_name": image_info["variable_name"],
                "description": image_info["description"],
                "placeholder": image_info["placeholder"]
            }
            
            # 将图片添加到最后一个章节
            if config["sections"]:
                config["sections"][-1]["content"].append(image_config)
        
        # 保存配置文件
        output_dir = os.path.dirname(output_file)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        with open(output_file, 'w', encoding='utf-8') as f:
            yaml.dump(config, f, allow_unicode=True, default_flow_style=False, indent=2)
        
        print(f"配置文件已保存到: {output_file}")
    
    def generate_sample_data(self, output_file):
        """生成示例数据文件"""
        print(f"生成示例数据文件: {output_file}")
        
        data = {
            "report_title": "系统性能监控报告",
            "author_name": "技术部 - 监控小组",
            "report_date": "2024年5月27日",
            "version": "v1.0",
        }
        
        # 添加模板变量的示例值
        for var_name, var_value in self.template_variables.items():
            data[var_name] = var_value
        
        # 添加表格数据
        for table_info in self.parsed_tables:
            data[table_info["variable_name"]] = table_info["sample_data"]
        
        # 添加图片数据
        for image_info in self.parsed_images:
            data[image_info["variable_name"]] = f"{image_info['variable_name']}.png"
        
        # 保存数据文件
        output_dir = os.path.dirname(output_file)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        with open(output_file, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        
        print(f"示例数据文件已保存到: {output_file}")


def parse_document_to_template(input_file, output_base_name=None):
    """
    解析文档并生成模板和配置的主函数
    
    Args:
        input_file: 输入的Word文档路径
        output_base_name: 输出文件的基础名称（不包含扩展名）
    
    Returns:
        tuple: (模板文件路径, 配置文件路径, 数据文件路径)
    """
    print("开始文档解析流程...")
    
    # 确定输出文件名
    if output_base_name is None:
        base_name = os.path.splitext(os.path.basename(input_file))[0]
        output_base_name = f"tests/output/{base_name}_template"
    
    template_file = f"{output_base_name}.docx"
    config_file = f"{output_base_name}_config.yaml"
    data_file = f"{output_base_name}_data.json"
    
    # 创建解析器
    parser = DocumentParser()
    
    # 解析文档
    parser.parse_document(input_file)
    
    # 生成模板文件
    parser.generate_template(template_file)
    
    # 生成配置文件
    parser.generate_config(config_file)
    
    # 生成示例数据文件
    parser.generate_sample_data(data_file)
    
    print("文档解析流程完成！")
    print(f"生成的文件：")
    print(f"  模板文件: {template_file}")
    print(f"  配置文件: {config_file}")
    print(f"  数据文件: {data_file}")
    
    return template_file, config_file, data_file


if __name__ == "__main__":
    # 测试文档解析功能
    test_input = "test_document.docx"  # 需要先有一个测试文档
    if os.path.exists(test_input):
        parse_document_to_template(test_input)
    else:
        print(f"测试文档 {test_input} 不存在，请先创建测试文档") 