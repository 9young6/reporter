"""
内容模板配置模块
提供从外部配置文件加载报告内容模板的功能，使系统适用于不同领域的报告生成
"""

import os
import json
import yaml
import logging
from datetime import datetime
from typing import Dict, List, Any, Optional


class ContentTemplate:
    """
    内容模板配置类
    
    用于管理报告内容模板，支持从YAML或JSON配置文件加载报告结构和内容。
    这使得系统可以灵活地适应不同领域的报告需求，而不需要修改代码。
    
    主要功能：
    - 加载预定义的内容模板配置
    - 提供标题、章节结构和描述文本
    - 定义表格和图表的占位符
    - 支持多种报告类型和领域
    
    使用示例：
    ```python
    # 创建内容模板
    template = ContentTemplate()
    
    # 从文件加载模板
    template.load_from_file("templates/server_report.yaml")
    
    # 获取报告标题和作者
    title = template.get_report_title()
    author = template.get_author()
    
    # 获取章节结构
    sections = template.get_sections()
    
    # 获取特定表格定义
    table_def = template.get_table_definition("server_status")
    ```
    """
    
    def __init__(self):
        """初始化内容模板配置"""
        self.report = {
            "title": "",
            "author": "",
            "version": "1.0",
            "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }
        self.sections = []
        self.tables = {}
        self.charts = {}
        self.templates_dir = "templates"
        self.logger = logging.getLogger(__name__)
    
    def load_from_file(self, file_path: str) -> bool:
        """
        从配置文件加载内容模板
        
        Args:
            file_path (str): YAML或JSON配置文件路径
            
        Returns:
            bool: 加载是否成功
            
        Raises:
            FileNotFoundError: 文件不存在时抛出
            ValueError: 文件格式无效时抛出
        """
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"模板文件不存在: {file_path}")
        
        file_ext = os.path.splitext(file_path)[1].lower()
        
        try:
            with open(file_path, 'r', encoding='utf-8') as f:
                if file_ext == '.yaml' or file_ext == '.yml':
                    self.template_data = yaml.safe_load(f)
                elif file_ext == '.json':
                    self.template_data = json.load(f)
                else:
                    raise ValueError(f"不支持的文件格式: {file_ext}")
            
            # 验证必要的字段
            self._validate_template()
            return True
            
        except Exception as e:
            raise ValueError(f"加载模板文件失败: {e}")
    
    def load_from_dict(self, template_dict: Dict) -> bool:
        """
        从字典加载内容模板
        
        Args:
            template_dict (Dict): 包含模板配置的字典
            
        Returns:
            bool: 加载是否成功
        """
        self.template_data = template_dict
        self._validate_template()
        return True
    
    def _validate_template(self) -> None:
        """
        验证模板数据的有效性
        
        确保模板包含必要的字段和结构
        
        Raises:
            ValueError: 模板数据无效时抛出
        """
        # 检查报告基本信息
        if "report" not in self.template_data:
            self.template_data["report"] = {
                "title": "通用报告",
                "author": "报告生成系统",
                "version": "1.0"
            }
        
        # 确保sections字段存在
        if "sections" not in self.template_data:
            self.template_data["sections"] = []
        
        # 确保tables字段存在
        if "tables" not in self.template_data:
            self.template_data["tables"] = {}
        
        # 确保charts字段存在
        if "charts" not in self.template_data:
            self.template_data["charts"] = {}
    
    def get_report_title(self) -> str:
        """获取报告标题"""
        return self.template_data["report"].get("title", "通用报告")
    
    def get_author(self) -> str:
        """获取报告作者"""
        return self.template_data["report"].get("author", "报告生成系统")
    
    def get_version(self) -> str:
        """获取报告版本"""
        return self.template_data["report"].get("version", "1.0")
    
    def get_sections(self) -> List[Dict]:
        """
        获取报告章节结构
        
        Returns:
            List[Dict]: 章节列表，每个章节包含标题、内容和子章节
        """
        return self.template_data.get("sections", [])
    
    def get_table_definition(self, table_id: str) -> Optional[Dict]:
        """
        获取指定ID的表格定义
        
        Args:
            table_id (str): 表格标识符
            
        Returns:
            Dict: 表格定义，包含表格标题、列和示例数据
            None: 如果找不到指定ID的表格
        """
        tables = self.template_data.get("tables", {})
        return tables.get(table_id)
    
    def get_chart_definition(self, chart_id: str) -> Optional[Dict]:
        """
        获取指定ID的图表定义
        
        Args:
            chart_id (str): 图表标识符
            
        Returns:
            Dict: 图表定义，包含图表类型、标题和数据说明
            None: 如果找不到指定ID的图表
        """
        charts = self.template_data.get("charts", {})
        return charts.get(chart_id)
    
    def create_default_template(self, template_type: str = "server_report") -> Dict:
        """
        创建默认模板配置
        
        Args:
            template_type (str): 模板类型，如 "server_report", "network_report", "business_report"
            
        Returns:
            Dict: 默认模板配置
        """
        # 服务器性能报告模板
        if template_type == "server_report":
            template = {
                "report": {
                    "title": "服务器性能分析报告",
                    "author": "系统运维部",
                    "version": "1.0"
                },
                "sections": [
                    {
                        "title": "1. 系统概述",
                        "content": "本报告提供了系统在{period}期间的性能分析。",
                        "subsections": [
                            {
                                "title": "1.1 系统架构",
                                "content": "系统包含{server_count}台服务器，分别承担不同的业务功能。",
                                "tables": ["server_list"]
                            }
                        ]
                    },
                    {
                        "title": "2. 性能分析",
                        "content": "以下是各系统关键性能指标的分析结果。",
                        "subsections": [
                            {
                                "title": "2.1 CPU使用率",
                                "content": "CPU使用率总体保持在合理范围内。",
                                "charts": ["cpu_usage"],
                                "tables": ["cpu_stats"]
                            },
                            {
                                "title": "2.2 内存使用情况",
                                "content": "内存使用率总体稳定。",
                                "charts": ["memory_usage"],
                                "tables": ["memory_stats"]
                            }
                        ]
                    },
                    {
                        "title": "3. 问题与建议",
                        "content": "根据监控数据分析，提出以下改进建议。",
                        "tables": ["issues"]
                    }
                ],
                "tables": {
                    "server_list": {
                        "title": "服务器基本信息",
                        "columns": ["服务器名称", "IP地址", "CPU核心数", "内存大小", "存储容量", "运行状态"]
                    },
                    "cpu_stats": {
                        "title": "CPU使用率统计",
                        "columns": ["时间段", "平均使用率", "最高使用率", "最低使用率"]
                    },
                    "memory_stats": {
                        "title": "内存使用统计",
                        "columns": ["服务器", "总内存", "已用内存", "使用率", "状态"]
                    },
                    "issues": {
                        "title": "问题汇总",
                        "columns": ["问题编号", "问题描述", "严重级别", "影响范围", "建议措施"]
                    }
                },
                "charts": {
                    "cpu_usage": {
                        "title": "CPU使用率趋势",
                        "type": "line",
                        "description": "展示一段时间内的CPU使用率变化"
                    },
                    "memory_usage": {
                        "title": "内存使用率趋势",
                        "type": "line",
                        "description": "展示一段时间内的内存使用率变化"
                    }
                }
            }
        
        # 网络设备报告模板
        elif template_type == "network_report":
            template = {
                "report": {
                    "title": "网络设备巡检报告",
                    "author": "网络管理部",
                    "version": "1.0"
                },
                "sections": [
                    {
                        "title": "1. 巡检概述",
                        "content": "本次巡检覆盖了公司所有核心网络设备，包括路由器、交换机和防火墙等。",
                        "subsections": [
                            {
                                "title": "1.1 巡检设备清单",
                                "content": "本次巡检覆盖的设备清单如下：",
                                "tables": ["device_list"]
                            }
                        ]
                    },
                    {
                        "title": "2. 巡检结果",
                        "content": "巡检发现的主要问题和性能数据如下：",
                        "subsections": [
                            {
                                "title": "2.1 带宽使用情况",
                                "content": "主干网络带宽使用率总体稳定。",
                                "charts": ["bandwidth_usage"]
                            },
                            {
                                "title": "2.2 设备状态",
                                "content": "各设备运行状态如下：",
                                "tables": ["device_status"]
                            }
                        ]
                    },
                    {
                        "title": "3. 问题与建议",
                        "content": "本次巡检发现的问题和改进建议如下："
                    }
                ],
                "tables": {
                    "device_list": {
                        "title": "设备清单",
                        "columns": ["设备名称", "型号", "位置", "IP地址", "固件版本"]
                    },
                    "device_status": {
                        "title": "设备状态",
                        "columns": ["设备名称", "CPU使用率", "内存使用率", "温度", "运行时间", "状态"]
                    }
                },
                "charts": {
                    "bandwidth_usage": {
                        "title": "带宽使用趋势",
                        "type": "line",
                        "description": "展示主干网络带宽使用率趋势"
                    }
                }
            }
        
        # 业务运营报告模板
        elif template_type == "business_report":
            template = {
                "report": {
                    "title": "业务运营分析报告",
                    "author": "业务分析部",
                    "version": "1.0"
                },
                "sections": [
                    {
                        "title": "1. 运营概述",
                        "content": "本报告分析了{period}期间的业务运营数据。",
                        "subsections": [
                            {
                                "title": "1.1 关键指标总览",
                                "content": "本期关键业务指标概览：",
                                "tables": ["kpi_summary"]
                            }
                        ]
                    },
                    {
                        "title": "2. 业务分析",
                        "content": "以下是各业务线的详细分析：",
                        "subsections": [
                            {
                                "title": "2.1 用户增长情况",
                                "content": "用户增长情况分析：",
                                "charts": ["user_growth"],
                                "tables": ["user_stats"]
                            },
                            {
                                "title": "2.2 收入分析",
                                "content": "收入情况分析：",
                                "charts": ["revenue_trend", "revenue_distribution"],
                                "tables": ["revenue_stats"]
                            }
                        ]
                    },
                    {
                        "title": "3. 结论与建议",
                        "content": "根据分析结果，提出以下改进建议："
                    }
                ],
                "tables": {
                    "kpi_summary": {
                        "title": "关键指标总览",
                        "columns": ["指标名称", "本期值", "上期值", "环比变化", "同比变化", "状态"]
                    },
                    "user_stats": {
                        "title": "用户数据统计",
                        "columns": ["用户类型", "新增用户", "活跃用户", "流失用户", "留存率"]
                    },
                    "revenue_stats": {
                        "title": "收入统计",
                        "columns": ["业务线", "本期收入", "上期收入", "环比变化", "同比变化"]
                    }
                },
                "charts": {
                    "user_growth": {
                        "title": "用户增长趋势",
                        "type": "line",
                        "description": "展示用户增长趋势"
                    },
                    "revenue_trend": {
                        "title": "收入趋势",
                        "type": "line",
                        "description": "展示收入变化趋势"
                    },
                    "revenue_distribution": {
                        "title": "收入分布",
                        "type": "pie",
                        "description": "展示各业务线收入占比"
                    }
                }
            }
        
        # 默认通用模板
        else:
            template = {
                "report": {
                    "title": "通用分析报告",
                    "author": "报告生成系统",
                    "version": "1.0"
                },
                "sections": [
                    {
                        "title": "1. 概述",
                        "content": "报告概述内容"
                    },
                    {
                        "title": "2. 详细分析",
                        "content": "详细分析内容"
                    },
                    {
                        "title": "3. 结论",
                        "content": "结论内容"
                    }
                ],
                "tables": {},
                "charts": {}
            }
        
        # 更新模板数据
        self.template_data = template
        return template
    
    def save_to_file(self, file_path: str) -> bool:
        """
        保存模板到文件
        
        Args:
            file_path (str): 输出文件路径
            
        Returns:
            bool: 保存是否成功
        """
        try:
            # 确保目录存在
            output_dir = os.path.dirname(file_path)
            if output_dir and not os.path.exists(output_dir):
                os.makedirs(output_dir)
            
            file_ext = os.path.splitext(file_path)[1].lower()
            
            with open(file_path, 'w', encoding='utf-8') as f:
                if file_ext == '.yaml' or file_ext == '.yml':
                    yaml.dump(self.template_data, f, default_flow_style=False, allow_unicode=True)
                elif file_ext == '.json':
                    json.dump(self.template_data, f, ensure_ascii=False, indent=2)
                else:
                    raise ValueError(f"不支持的文件格式: {file_ext}")
            
            return True
            
        except Exception as e:
            print(f"保存模板文件失败: {e}")
            return False


def create_example_templates():
    """创建示例模板文件"""
    # 确保目录存在
    template_dir = "templates"
    if not os.path.exists(template_dir):
        os.makedirs(template_dir)
    
    template = ContentTemplate()
    
    # 创建服务器报告模板
    template.create_default_template("server_report")
    template.save_to_file(f"{template_dir}/server_report.yaml")
    
    # 创建网络报告模板
    template.create_default_template("network_report")
    template.save_to_file(f"{template_dir}/network_report.yaml")
    
    # 创建业务报告模板
    template.create_default_template("business_report")
    template.save_to_file(f"{template_dir}/business_report.yaml")
    
    print(f"示例模板已创建在目录: {template_dir}")


if __name__ == "__main__":
    create_example_templates() 