#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
基于YAML配置的报告生成器

本模块实现根据YAML配置文件生成报告的功能，支持：
- 解析YAML配置文件
- 按配置顺序生成报告内容
- 集成遥测数据处理和大模型文字润色
- 支持多种内容类型（标题、文字、表格、图片）
"""

import yaml
import os
import logging
from datetime import datetime
from typing import Dict, List, Any, Optional
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Cm, Inches
import pandas as pd

from .database_connector import DatabaseConnector
from .telemetry_data_processor import TelemetryDataProcessor
from .template_renderer import TemplateRenderer

# 创建 logger
logger = logging.getLogger(__name__)

class YamlReportGenerator:
    """基于YAML配置的报告生成器"""
    
    def __init__(self, 
                 db_connector: DatabaseConnector,
                 ai_text_polisher: Optional[Any] = None):
        """初始化报告生成器
        
        Args:
            db_connector: 数据库连接器
            ai_text_polisher: AI文字润色器（可选）
        """
        self.db_connector = db_connector
        self.telemetry_processor = TelemetryDataProcessor(db_connector)
        self.template_renderer = TemplateRenderer()
        self.ai_text_polisher = ai_text_polisher
        
        # 内容累积器
        self.report_data = {}
        self.image_counter = 0
        self.table_counter = 0
        
    def generate_report_from_yaml(self, yaml_config_path: str, template_path: str, 
                                 output_path: str, base_variables: dict = None) -> bool:
        """
        根据YAML配置生成报告
        
        Args:
            yaml_config_path: YAML配置文件路径
            template_path: 模板文件路径，如果为"markdown"则生成Markdown格式
            output_path: 输出文件路径
            base_variables: 基础变量
            
        Returns:
            生成报告是否成功
        """
        try:
            logger.info(f"开始根据YAML配置生成报告: {yaml_config_path}")
            
            # 加载YAML配置
            config = self._load_yaml_config(yaml_config_path)
            if not config:
                return False
            
            # 初始化报告数据
            self.report_data = base_variables or {}
            
            # 添加报告元数据
            if 'metadata' in config:
                self.report_data.update(config['metadata'])
                logger.info("已添加报告元数据")
            elif 'report_metadata' in config:
                self.report_data.update(config['report_metadata'])
                logger.info("已添加报告元数据")
                
            # 处理报告顺序 - 支持新旧两种键名
            report_items = None
            if 'report_order' in config:
                report_items = config['report_order']
                logger.info("使用'report_order'键处理报告项")
            elif 'report' in config:
                report_items = config['report']
                logger.info("使用'report'键处理报告项")
                
            if not report_items:
                logger.error("YAML配置文件中缺少报告内容配置（需要'report_order'或'report'键）")
                return False
            
            # 检查是否生成Markdown格式
            is_markdown = (template_path == "markdown")
            
            if is_markdown:
                logger.info("使用Markdown格式生成报告")
                # 生成Markdown格式内容
                markdown_content = []
                
                # 添加标题和元数据
                if 'title' in self.report_data:
                    markdown_content.append(f"# {self.report_data['title']}\n")
                
                # 添加元数据
                meta_items = []
                if 'author' in self.report_data:
                    meta_items.append(f"作者: {self.report_data['author']}")
                if 'date' in self.report_data:
                    meta_items.append(f"日期: {self.report_data['date']}")
                if 'version' in self.report_data:
                    meta_items.append(f"版本: {self.report_data['version']}")
                
                if meta_items:
                    markdown_content.append("**" + " | ".join(meta_items) + "**\n")
                
                if 'description' in self.report_data:
                    markdown_content.append(f"{self.report_data['description']}\n")
                
                markdown_content.append("---\n")
                
                # 处理报告项
                for i, item in enumerate(report_items):
                    try:
                        section_md = self._process_report_item_to_markdown(item)
                        if section_md:
                            markdown_content.append(section_md)
                            
                        logger.info(f"处理报告项 {i+1}/{len(report_items)}")
                        
                    except Exception as e:
                        logger.error(f"处理报告项时出错: {e}")
                        import traceback
                        logger.error(traceback.format_exc())
                        # 继续处理下一项
                
                # 将Markdown内容写入文件
                try:
                    # 确保输出目录存在
                    os.makedirs(os.path.dirname(output_path), exist_ok=True)
                    
                    with open(output_path, 'w', encoding='utf-8') as f:
                        f.write("\n".join(markdown_content))
                    
                    logger.info(f"Markdown报告生成成功: {output_path}")
                    return True
                    
                except Exception as e:
                    logger.error(f"写入输出文件时出错: {e}")
                    return False
            else:
                # 使用模板渲染
                logger.info(f"使用模板渲染生成报告: {template_path}")
                
                # 处理报告项
                sections = []
                for i, item in enumerate(report_items):
                    try:
                        section = {}
                        
                        # 处理标题
                        if 'type' in item and item['type'] == 'title':
                            section['title'] = item.get('content', '')
                            section['level'] = item.get('level', 1)
                        elif 'type' in item and item['type'] == 'section':
                            section['title'] = item.get('title', '')
                            section['level'] = item.get('level', 2)
                            section['content'] = item.get('content', '')
                        
                        # 添加到章节列表
                        if section:
                            sections.append(section)
                        
                        logger.info(f"处理报告项 {i+1}/{len(report_items)}")
                        
                    except Exception as e:
                        logger.error(f"处理报告项时出错: {e}")
                        import traceback
                        logger.error(traceback.format_exc())
                        # 继续处理下一项
                
                # 添加章节数据
                self.report_data['sections'] = sections
                
                # 渲染报告
                renderer = TemplateRenderer()
                success = renderer.render_template(
                    template_path=template_path,
                    output_path=output_path,
                    context=self.report_data
                )
                
                if success:
                    logger.info(f"模板报告生成成功: {output_path}")
                else:
                    logger.error("报告渲染失败")
                
                return success
            
        except Exception as e:
            logger.error(f"生成报告时出错: {e}")
            import traceback
            logger.error(traceback.format_exc())
            return False
            
    def _process_report_item_to_markdown(self, item):
        """处理报告项并转换为Markdown格式"""
        try:
            if 'type' not in item:
                logger.warning(f"报告项缺少'type'字段: {item}")
                return None
                
            item_type = item['type']
            
            if item_type == 'title':
                level = item.get('level', 1)
                content = item.get('content', '')
                return f"{'#' * level} {content}\n"
                
            elif item_type == 'section':
                title = item.get('title', '')
                level = item.get('level', 2)
                content = item.get('content', '')
                
                md = []
                if title:
                    md.append(f"{'#' * level} {title}\n")
                if content:
                    md.append(f"{content}\n")
                    
                return "\n".join(md)
                
            elif item_type == 'text':
                content = item.get('content', '')
                return f"{content}\n"
                
            elif item_type == 'table':
                title = item.get('title', '')
                description = item.get('description', '')
                table_type = item.get('table_type', '')
                query = item.get('query', '')
                
                md = []
                if title:
                    md.append(f"### {title}\n")
                if description:
                    md.append(f"{description}\n")
                
                # 这里应该执行查询并生成表格，但简化处理
                md.append(f"*表格数据 ({table_type}): {query}*\n")
                
                return "\n".join(md)
                
            elif item_type == 'telemetry_chart':
                title = item.get('title', '')
                description = item.get('description', '')
                telemetry_code = item.get('telemetry_code', '')
                
                md = []
                if title:
                    md.append(f"### {title}\n")
                if description:
                    md.append(f"{description}\n")
                
                md.append(f"*遥测数据图表: {telemetry_code}*\n")
                
                return "\n".join(md)
                
            elif item_type == 'telemetry_stats':
                title = item.get('title', '')
                description = item.get('description', '')
                telemetry_code = item.get('telemetry_code', '')
                
                md = []
                if title:
                    md.append(f"### {title}\n")
                if description:
                    md.append(f"{description}\n")
                
                md.append(f"*遥测数据统计: {telemetry_code}*\n")
                
                return "\n".join(md)
                
            else:
                logger.warning(f"未知的报告项类型: {item_type}")
                return None
                
        except Exception as e:
            logger.error(f"处理报告项时出错: {e}")
            return None
    
    def _load_yaml_config(self, yaml_path: str) -> Optional[Dict]:
        """加载YAML配置文件"""
        try:
            with open(yaml_path, 'r', encoding='utf-8') as file:
                config = yaml.safe_load(file)
                logger.info(f"成功加载YAML配置: {yaml_path}")
                return config
        except Exception as e:
            logger.error(f"加载YAML配置文件失败: {e}")
            return None
    
    def _process_report_item(self, item: Dict[str, Any]) -> bool:
        """处理单个报告项
        
        Args:
            item: 报告项配置字典
            
        Returns:
            bool: 处理成功返回True
        """
        try:
            if 'title' in item:
                return self._process_title_item(item)
            elif 'section' in item:
                return self._process_section_item(item)
            elif 'table' in item:
                return self._process_table_item(item)
            elif 'image' in item:
                return self._process_image_item(item)
            elif 'text' in item:
                return self._process_text_item(item)
            else:
                logger.warning(f"未知的报告项类型: {item}")
                return False
                
        except Exception as e:
            logger.error(f"处理报告项时出错: {e}")
            return False
    
    def _process_title_item(self, item: Dict[str, Any]) -> bool:
        """处理标题项"""
        try:
            title_text = item.get('title', '')
            level = item.get('level', 1)
            content = item.get('content', '')
            
            # 文字润色
            if self.ai_text_polisher and content:
                polished_content = self._polish_text(content)
                if polished_content:
                    content = polished_content
            
            # 添加到报告数据中
            title_key = f"title_level_{level}_{len([k for k in self.report_data.keys() if k.startswith('title_')])}"
            content_key = f"content_{len([k for k in self.report_data.keys() if k.startswith('content_')])}"
            
            self.report_data[title_key] = title_text
            if content:
                self.report_data[content_key] = content
            
            logger.info(f"处理标题项: {title_text}")
            return True
            
        except Exception as e:
            logger.error(f"处理标题项时出错: {e}")
            return False
    
    def _process_section_item(self, item: Dict[str, Any]) -> bool:
        """处理章节项"""
        try:
            section_items = item.get('section', [])
            
            for section_item in section_items:
                success = self._process_report_item(section_item)
                if not success:
                    logger.warning(f"处理章节项时出现问题: {section_item}")
            
            return True
            
        except Exception as e:
            logger.error(f"处理章节项时出错: {e}")
            return False
    
    def _process_table_item(self, item: Dict[str, Any]) -> bool:
        """处理表格项"""
        try:
            table_config = item.get('table', [])
            if not isinstance(table_config, list):
                table_config = [table_config]
            
            for table_def in table_config:
                table_type = table_def.get('type', '')
                
                if table_type == 'direct_query':
                    success = self._process_direct_query_table(table_def)
                elif table_type == 'range_query':
                    success = self._process_range_query_table(table_def)
                elif table_type == 'telemetry_stats':
                    success = self._process_telemetry_stats_table(table_def)
                else:
                    logger.warning(f"未知的表格类型: {table_type}")
                    success = False
                
                if not success:
                    logger.warning(f"处理表格时出现问题: {table_def}")
            
            return True
            
        except Exception as e:
            logger.error(f"处理表格项时出错: {e}")
            return False
    
    def _process_direct_query_table(self, table_def: Dict[str, Any]) -> bool:
        """处理直接查询表格"""
        try:
            table_name = table_def.get('table_name', '')
            columns = table_def.get('columns', None)
            condition = table_def.get('condition', None)
            
            # 查询数据
            df = self.telemetry_processor.query_direct_table_data(
                table_name, columns, condition
            )
            
            if df.empty:
                logger.warning(f"表格 {table_name} 查询结果为空")
                table_data = []
            else:
                # 转换为字典列表格式
                table_data = df.to_dict('records')
            
            # 添加到报告数据
            table_key = f"table_data_{self.table_counter}"
            self.report_data[table_key] = table_data
            self.table_counter += 1
            
            logger.info(f"处理直接查询表格: {table_name}, 数据行数: {len(table_data)}")
            return True
            
        except Exception as e:
            logger.error(f"处理直接查询表格时出错: {e}")
            return False
    
    def _process_range_query_table(self, table_def: Dict[str, Any]) -> bool:
        """处理范围查询表格（遥测数据统计）"""
        try:
            telemetry_codes_str = table_def.get('telemetry_codes', '')
            start_time_str = table_def.get('start_time', '')
            end_time_str = table_def.get('end_time', '')
            
            # 解析参数
            telemetry_codes = [code.strip() for code in telemetry_codes_str.split(',')]
            start_time = datetime.fromisoformat(start_time_str.replace('T', ' '))
            end_time = datetime.fromisoformat(end_time_str.replace('T', ' '))
            
            # 计算统计数据
            stats_df = self.telemetry_processor.calculate_telemetry_statistics(
                telemetry_codes, start_time, end_time
            )
            
            if stats_df.empty:
                logger.warning(f"遥测数据统计结果为空")
                table_data = []
            else:
                table_data = stats_df.to_dict('records')
            
            # 添加到报告数据
            table_key = f"table_data_{self.table_counter}"
            self.report_data[table_key] = table_data
            self.table_counter += 1
            
            logger.info(f"处理范围查询表格: {telemetry_codes}, 数据行数: {len(table_data)}")
            return True
            
        except Exception as e:
            logger.error(f"处理范围查询表格时出错: {e}")
            return False
    
    def _process_telemetry_stats_table(self, table_def: Dict[str, Any]) -> bool:
        """处理遥测统计表格"""
        return self._process_range_query_table(table_def)
    
    def _process_image_item(self, item: Dict[str, Any]) -> bool:
        """处理图片项"""
        try:
            image_config = item.get('image', [])
            if not isinstance(image_config, list):
                image_config = [image_config]
            
            for image_def in image_config:
                image_type = image_def.get('type', '')
                
                if image_type == 'telemetry':
                    success = self._process_telemetry_image(image_def)
                elif image_type == 'static':
                    success = self._process_static_image(image_def)
                else:
                    logger.warning(f"未知的图片类型: {image_type}")
                    success = False
                
                if not success:
                    logger.warning(f"处理图片时出现问题: {image_def}")
            
            return True
            
        except Exception as e:
            logger.error(f"处理图片项时出错: {e}")
            return False
    
    def _process_telemetry_image(self, image_def: Dict[str, Any]) -> bool:
        """处理遥测数据图片"""
        try:
            telemetry_codes_str = image_def.get('telemetry_codes', '')
            start_time_str = image_def.get('start_time', '')
            end_time_str = image_def.get('end_time', '')
            title = image_def.get('title', '遥测数据趋势图')
            width_cm = image_def.get('width_cm', 15)
            
            # 解析参数
            telemetry_codes = [code.strip() for code in telemetry_codes_str.split(',')]
            start_time = datetime.fromisoformat(start_time_str.replace('T', ' '))
            end_time = datetime.fromisoformat(end_time_str.replace('T', ' '))
            
            # 查询遥测数据
            telemetry_data = self.telemetry_processor.query_telemetry_data(
                telemetry_codes, start_time, end_time
            )
            
            if telemetry_data.empty:
                logger.warning(f"遥测数据为空，无法生成图片")
                return False
            
            # 生成图表
            output_dir = os.path.dirname(os.path.abspath('.'))
            chart_path = os.path.join(
                output_dir, 'output', 'charts', 
                f'telemetry_chart_{self.image_counter}_{datetime.now().strftime("%Y%m%d_%H%M%S")}.png'
            )
            
            # 确保目录存在
            os.makedirs(os.path.dirname(chart_path), exist_ok=True)
            
            generated_path = self.telemetry_processor.generate_telemetry_chart(
                telemetry_data, title, chart_path
            )
            
            if generated_path:
                # 添加到报告数据（需要使用docxtpl模板时）
                # 注意：这里需要在实际渲染时创建InlineImage对象
                image_key = f"image_{self.image_counter}"
                image_desc_key = f"image_desc_{self.image_counter}"
                
                self.report_data[image_key + "_path"] = generated_path
                self.report_data[image_key + "_width"] = width_cm
                self.report_data[image_desc_key] = f"{title}：显示了{', '.join(telemetry_codes)}的数据趋势"
                
                self.image_counter += 1
                
                logger.info(f"处理遥测数据图片: {generated_path}")
                return True
            else:
                return False
            
        except Exception as e:
            logger.error(f"处理遥测数据图片时出错: {e}")
            return False
    
    def _process_static_image(self, image_def: Dict[str, Any]) -> bool:
        """处理静态图片"""
        try:
            image_path = image_def.get('path', '')
            width_cm = image_def.get('width_cm', 10)
            description = image_def.get('description', '')
            
            if not os.path.exists(image_path):
                logger.warning(f"图片文件不存在: {image_path}")
                return False
            
            # 添加到报告数据
            image_key = f"image_{self.image_counter}"
            image_desc_key = f"image_desc_{self.image_counter}"
            
            self.report_data[image_key + "_path"] = image_path
            self.report_data[image_key + "_width"] = width_cm
            self.report_data[image_desc_key] = description
            
            self.image_counter += 1
            
            logger.info(f"处理静态图片: {image_path}")
            return True
            
        except Exception as e:
            logger.error(f"处理静态图片时出错: {e}")
            return False
    
    def _process_text_item(self, item: Dict[str, Any]) -> bool:
        """处理文字项"""
        try:
            text_content = item.get('text', '')
            enable_polishing = item.get('enable_polishing', False)
            
            # 文字润色
            if self.ai_text_polisher and enable_polishing and text_content:
                polished_text = self._polish_text(text_content)
                if polished_text:
                    text_content = polished_text
            
            # 添加到报告数据
            text_key = f"text_{len([k for k in self.report_data.keys() if k.startswith('text_')])}"
            self.report_data[text_key] = text_content
            
            logger.info(f"处理文字项: {text_content[:50]}...")
            return True
            
        except Exception as e:
            logger.error(f"处理文字项时出错: {e}")
            return False
    
    def _polish_text(self, text: str) -> Optional[str]:
        """使用AI润色文字"""
        try:
            if self.ai_text_polisher:
                polished = self.ai_text_polisher.polish_text(text)
                logger.info(f"文字润色完成")
                return polished
            else:
                return text
        except Exception as e:
            logger.error(f"文字润色时出错: {e}")
            return text
    
    def prepare_template_context(self, template_path: str) -> Dict[str, Any]:
        """准备模板渲染上下文
        
        将路径形式的图片数据转换为InlineImage对象
        
        Args:
            template_path: 模板文件路径
            
        Returns:
            Dict: 准备好的渲染上下文
        """
        try:
            doc_template = DocxTemplate(template_path)
            context = self.report_data.copy()
            
            # 转换图片路径为InlineImage对象
            image_keys = [k for k in context.keys() if k.endswith('_path')]
            
            for path_key in image_keys:
                image_path = context[path_key]
                base_key = path_key.replace('_path', '')
                width_key = base_key + '_width'
                
                if os.path.exists(image_path):
                    width_cm = context.get(width_key, 10)
                    inline_image = InlineImage(doc_template, image_path, width=Cm(width_cm))
                    context[base_key] = inline_image
                    
                    # 清理路径键
                    del context[path_key]
                    if width_key in context:
                        del context[width_key]
            
            return context
            
        except Exception as e:
            logger.error(f"准备模板上下文时出错: {e}")
            return self.report_data
    
    def generate_sample_yaml_config(self, output_path: str) -> bool:
        """生成示例YAML配置文件"""
        try:
            sample_config = {
                'report_order': [
                    {
                        'title': '遥测数据分析报告',
                        'level': 1,
                        'content': '本报告分析了指定时间段内的遥测数据变化趋势和统计特征。'
                    },
                    {
                        'section': [
                            {
                                'title': '1. 数据概览',
                                'level': 2,
                                'content': '本章节提供遥测数据的基本统计信息。'
                            },
                            {
                                'table': [
                                    {
                                        'type': 'range_query',
                                        'telemetry_codes': 'TM001,TM002,TM003',
                                        'start_time': '2024-01-01T00:00:00',
                                        'end_time': '2024-01-02T00:00:00'
                                    }
                                ]
                            }
                        ]
                    },
                    {
                        'section': [
                            {
                                'title': '2. 趋势分析',
                                'level': 2,
                                'content': '本章节展示遥测数据的时间序列趋势。'
                            },
                            {
                                'image': [
                                    {
                                        'type': 'telemetry',
                                        'telemetry_codes': 'TM001,TM002,TM003',
                                        'start_time': '2024-01-01T00:00:00',
                                        'end_time': '2024-01-02T00:00:00',
                                        'title': '遥测数据趋势图',
                                        'width_cm': 15
                                    }
                                ]
                            }
                        ]
                    },
                    {
                        'section': [
                            {
                                'title': '3. 系统数据',
                                'level': 2,
                                'content': '本章节展示系统相关的静态数据。'
                            },
                            {
                                'table': [
                                    {
                                        'type': 'direct_query',
                                        'table_name': 'system_info',
                                        'columns': ['name', 'value', 'description'],
                                        'condition': 'status = "active"'
                                    }
                                ]
                            }
                        ]
                    },
                    {
                        'text': '报告生成完成。如有疑问，请联系系统管理员。',
                        'enable_polishing': True
                    }
                ]
            }
            
            with open(output_path, 'w', encoding='utf-8') as file:
                yaml.dump(sample_config, file, default_flow_style=False, 
                         allow_unicode=True, indent=2)
            
            logger.info(f"示例YAML配置文件已生成: {output_path}")
            return True
            
        except Exception as e:
            logger.error(f"生成示例YAML配置文件时出错: {e}")