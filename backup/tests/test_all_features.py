#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
全面功能测试脚本

测试所有核心功能：
1. 数据库连接和查询（SQLite/MySQL/MongoDB）
2. 遥测数据处理
3. 图表生成
4. 模板渲染（Markdown/DOCX）
5. YAML报告生成
6. 文档解析和YAML模板生成
7. AI文本润色
"""

import os
import sys
import unittest
import tempfile
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from datetime import datetime, timedelta
import logging
import yaml
import shutil

# 设置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# 添加项目根目录到路径
script_dir = os.path.dirname(os.path.abspath(__file__))
if script_dir not in sys.path:
    sys.path.insert(0, script_dir)

# 导入核心模块
from core.database_connector import create_database_connector, SQLiteConnector
from core.telemetry_data_processor import TelemetryDataProcessor
from core.yaml_report_generator import YamlReportGenerator
from core.template_renderer import TemplateRenderer
from core.ai_text_polisher import MockTextPolisher
from core.docx_to_yaml_parser import DocxToYamlParser
from core.chart_generator import ChartGenerator

class TestDatabaseConnector(unittest.TestCase):
    """测试数据库连接器"""
    
    def setUp(self):
        """设置测试环境"""
        self.temp_db_file = tempfile.NamedTemporaryFile(suffix='.db', delete=False).name
        self.db_config = {'database': self.temp_db_file}
        
    def tearDown(self):
        """清理测试环境"""
        if os.path.exists(self.temp_db_file):
            os.unlink(self.temp_db_file)
    
    def test_sqlite_connection(self):
        """测试SQLite连接"""
        connector = create_database_connector('sqlite', self.db_config)
        self.assertIsInstance(connector, SQLiteConnector)
        
        # 测试连接
        success = connector.connect()
        self.assertTrue(success)
        
        # 测试创建表
        create_table_sql = """
        CREATE TABLE IF NOT EXISTS test_table (
            id INTEGER PRIMARY KEY,
            name TEXT,
            value REAL
        )
        """
        connector.execute_query(create_table_sql)
        
        # 测试插入数据
        insert_sql = "INSERT INTO test_table (name, value) VALUES (?, ?)"
        connector.execute_many(insert_sql, [('test1', 10.5), ('test2', 20.3), ('test3', 30.7)])
        
        # 测试查询数据
        query_sql = "SELECT * FROM test_table"
        df = connector.execute_query(query_sql)
        
        self.assertEqual(len(df), 3)
        self.assertEqual(df['name'].tolist(), ['test1', 'test2', 'test3'])
        
        # 断开连接
        connector.disconnect()

class TestTelemetryDataProcessor(unittest.TestCase):
    """测试遥测数据处理器"""
    
    def setUp(self):
        """设置测试环境"""
        # 创建临时SQLite数据库
        self.temp_db_file = tempfile.NamedTemporaryFile(suffix='.db', delete=False).name
        self.db_config = {'database': self.temp_db_file}
        self.connector = create_database_connector('sqlite', self.db_config)
        self.connector.connect()
        
        # 创建测试表和数据
        self._create_test_data()
        
        # 创建遥测数据处理器
        self.processor = TelemetryDataProcessor(self.connector)
        
    def tearDown(self):
        """清理测试环境"""
        self.connector.disconnect()
        if os.path.exists(self.temp_db_file):
            os.unlink(self.temp_db_file)
    
    def _create_test_data(self):
        """创建测试数据"""
        # 创建遥测数据表
        create_table_sql = """
        CREATE TABLE IF NOT EXISTS telemetry_data (
            id INTEGER PRIMARY KEY,
            machine_id TEXT,
            timestamp TEXT,
            telemetry_code TEXT,
            value REAL
        )
        """
        self.connector.execute_query(create_table_sql)
        
        # 生成测试数据
        now = datetime.now()
        test_data = []
        
        for i in range(100):
            timestamp = (now - timedelta(hours=i)).strftime('%Y-%m-%d %H:%M:%S')
            # CPU数据
            test_data.append(('SERVER001', timestamp, 'cpu_usage', 40 + np.random.normal(0, 5)))
            test_data.append(('SERVER002', timestamp, 'cpu_usage', 50 + np.random.normal(0, 5)))
            
            # 内存数据
            test_data.append(('SERVER001', timestamp, 'memory_usage', 60 + np.random.normal(0, 3)))
            test_data.append(('SERVER002', timestamp, 'memory_usage', 70 + np.random.normal(0, 3)))
        
        # 插入数据
        insert_sql = "INSERT INTO telemetry_data (machine_id, timestamp, telemetry_code, value) VALUES (?, ?, ?, ?)"
        self.connector.execute_many(insert_sql, test_data)
    
    def test_query_telemetry_data(self):
        """测试遥测数据查询"""
        # 查询CPU使用率数据
        now = datetime.now()
        start_time = (now - timedelta(hours=50)).strftime('%Y-%m-%d %H:%M:%S')
        end_time = now.strftime('%Y-%m-%d %H:%M:%S')
        
        telemetry_data = self.processor.query_telemetry_data(
            telemetry_codes=['cpu_usage'],
            machine_ids=['SERVER001', 'SERVER002'],
            start_time=start_time,
            end_time=end_time
        )
        
        # 验证结果
        self.assertFalse(telemetry_data.empty)
        self.assertIn('cpu_usage', telemetry_data.columns)
        self.assertTrue(len(telemetry_data) > 0)
    
    def test_calculate_statistics(self):
        """测试统计计算"""
        now = datetime.now()
        start_time = (now - timedelta(hours=50)).strftime('%Y-%m-%d %H:%M:%S')
        end_time = now.strftime('%Y-%m-%d %H:%M:%S')
        
        stats = self.processor.calculate_telemetry_statistics(
            telemetry_codes=['cpu_usage', 'memory_usage'],
            machine_ids=['SERVER001', 'SERVER002'],
            start_time=start_time,
            end_time=end_time,
            stats=['avg', 'max', 'min', 'std']
        )
        
        # 验证结果
        self.assertFalse(stats.empty)
        self.assertEqual(len(stats), 2)  # 两个遥测代号
        self.assertIn('avg', stats.columns)
        self.assertIn('max', stats.columns)
        self.assertIn('min', stats.columns)
        self.assertIn('std', stats.columns)

class TestChartGenerator(unittest.TestCase):
    """测试图表生成器"""
    
    def setUp(self):
        """设置测试环境"""
        self.output_dir = tempfile.mkdtemp()
        
    def tearDown(self):
        """清理测试环境"""
        shutil.rmtree(self.output_dir)
    
    def test_line_chart_generation(self):
        """测试折线图生成"""
        # 创建测试数据
        dates = pd.date_range(start='2024-01-01', periods=30, freq='D')
        data = {
            'timestamp': dates,
            'SERVER001': np.random.normal(50, 5, 30),
            'SERVER002': np.random.normal(60, 5, 30)
        }
        df = pd.DataFrame(data)
        
        # 创建图表生成器
        chart_generator = ChartGenerator()
        
        # 生成折线图
        output_path = os.path.join(self.output_dir, 'test_line_chart.png')
        chart_generator.create_line_chart(
            df=df, 
            x_column='timestamp',
            y_columns=['SERVER001', 'SERVER002'],
            title='CPU使用率趋势',
            x_label='日期',
            y_label='CPU使用率 (%)',
            output_path=output_path
        )
        
        # 验证图表文件是否生成
        self.assertTrue(os.path.exists(output_path))
        self.assertTrue(os.path.getsize(output_path) > 0)
    
    def test_bar_chart_generation(self):
        """测试柱状图生成"""
        # 创建测试数据
        data = {
            'category': ['SERVER001', 'SERVER002', 'SERVER003', 'SERVER004'],
            'values': [45.2, 52.3, 48.7, 56.1]
        }
        df = pd.DataFrame(data)
        
        # 创建图表生成器
        chart_generator = ChartGenerator()
        
        # 生成柱状图
        output_path = os.path.join(self.output_dir, 'test_bar_chart.png')
        chart_generator.create_bar_chart(
            df=df, 
            x_column='category',
            y_column='values',
            title='平均CPU使用率',
            x_label='服务器',
            y_label='CPU使用率 (%)',
            output_path=output_path
        )
        
        # 验证图表文件是否生成
        self.assertTrue(os.path.exists(output_path))
        self.assertTrue(os.path.getsize(output_path) > 0)

class TestTemplateRenderer(unittest.TestCase):
    """测试模板渲染器"""
    
    def setUp(self):
        """设置测试环境"""
        self.temp_dir = tempfile.mkdtemp()
        
    def tearDown(self):
        """清理测试环境"""
        shutil.rmtree(self.temp_dir)
    
    def test_text_template_rendering(self):
        """测试文本模板渲染"""
        # 创建测试模板
        template_path = os.path.join(self.temp_dir, 'test_template.txt')
        with open(template_path, 'w', encoding='utf-8') as f:
            f.write("# {{ title }}\n\n")
            f.write("作者: {{ author }}\n")
            f.write("日期: {{ date }}\n\n")
            f.write("## 内容\n\n")
            f.write("{{ content }}\n\n")
            f.write("## 数据\n\n")
            f.write("{% for item in items %}\n")
            f.write("- {{ item.name }}: {{ item.value }}\n")
            f.write("{% endfor %}")
        
        # 渲染上下文
        context = {
            "title": "测试报告",
            "author": "测试用户",
            "date": "2024-05-28",
            "content": "这是一个测试报告的内容。",
            "items": [
                {"name": "项目1", "value": "值1"},
                {"name": "项目2", "value": "值2"},
                {"name": "项目3", "value": "值3"}
            ]
        }
        
        # 输出路径
        output_path = os.path.join(self.temp_dir, 'test_output.txt')
        
        # 创建渲染器
        renderer = TemplateRenderer()
        
        # 渲染模板
        success = renderer.render_template(template_path, output_path, context)
        
        # 验证结果
        self.assertTrue(success)
        self.assertTrue(os.path.exists(output_path))
        
        # 检查渲染内容
        with open(output_path, 'r', encoding='utf-8') as f:
            content = f.read()
            self.assertIn("# 测试报告", content)
            self.assertIn("作者: 测试用户", content)
            self.assertIn("日期: 2024-05-28", content)
            self.assertIn("这是一个测试报告的内容。", content)
            self.assertIn("- 项目1: 值1", content)
            self.assertIn("- 项目2: 值2", content)
            self.assertIn("- 项目3: 值3", content)

class TestAITextPolisher(unittest.TestCase):
    """测试AI文本润色"""
    
    def test_mock_text_polisher(self):
        """测试模拟文本润色器"""
        polisher = MockTextPolisher()
        
        # 测试文本
        test_text = "这是一个测试文本，需要进行润色处理。"
        
        # 润色文本
        polished_text = polisher.polish_text(test_text)
        
        # 验证结果
        self.assertIsNotNone(polished_text)
        self.assertTrue(isinstance(polished_text, str))
        self.assertTrue(len(polished_text) > 0)

class TestDocxToYamlParser(unittest.TestCase):
    """测试DOCX到YAML解析器"""
    
    def setUp(self):
        """设置测试环境"""
        self.temp_dir = tempfile.mkdtemp()
        
        # 检查示例文档是否存在
        self.docx_path = 'examples/sample_performance_report.docx'
        self.assertTrue(os.path.exists(self.docx_path), f"示例文档不存在: {self.docx_path}")
        
    def tearDown(self):
        """清理测试环境"""
        shutil.rmtree(self.temp_dir)
    
    def test_document_structure_analysis(self):
        """测试文档结构分析"""
        parser = DocxToYamlParser()
        
        # 分析文档结构
        analysis = parser.analyze_document_structure(self.docx_path)
        
        # 验证分析结果
        self.assertIsNotNone(analysis)
        self.assertIn('total_paragraphs', analysis)
        self.assertIn('total_tables', analysis)
        self.assertIn('titles_by_level', analysis)
    
    def test_docx_to_yaml_conversion(self):
        """测试DOCX到YAML转换"""
        parser = DocxToYamlParser()
        
        # 输出YAML路径
        yaml_path = os.path.join(self.temp_dir, 'test_template.yaml')
        
        # 转换DOCX到YAML
        success = parser.parse_docx_to_yaml(self.docx_path, yaml_path)
        
        # 验证结果
        self.assertTrue(success)
        self.assertTrue(os.path.exists(yaml_path))
        
        # 检查YAML内容
        with open(yaml_path, 'r', encoding='utf-8') as f:
            yaml_content = yaml.safe_load(f)
            self.assertIsNotNone(yaml_content)
            self.assertIn('report_order', yaml_content)

class TestYamlReportGenerator(unittest.TestCase):
    """测试YAML报告生成器"""
    
    def setUp(self):
        """设置测试环境"""
        self.temp_dir = tempfile.mkdtemp()
        
        # 创建临时SQLite数据库
        self.temp_db_file = tempfile.NamedTemporaryFile(suffix='.db', delete=False).name
        self.db_config = {'database': self.temp_db_file}
        self.connector = create_database_connector('sqlite', self.db_config)
        self.connector.connect()
        
        # 创建测试数据
        self._create_test_data()
        
        # 创建YAML配置文件
        self.yaml_config_path = os.path.join(self.temp_dir, 'test_config.yaml')
        self._create_yaml_config()
        
        # 创建文本润色器
        self.text_polisher = MockTextPolisher()
        
        # 创建报告生成器
        self.report_generator = YamlReportGenerator(self.connector, self.text_polisher)
        
    def tearDown(self):
        """清理测试环境"""
        self.connector.disconnect()
        if os.path.exists(self.temp_db_file):
            os.unlink(self.temp_db_file)
        shutil.rmtree(self.temp_dir)
    
    def _create_test_data(self):
        """创建测试数据"""
        # 创建遥测数据表
        create_table_sql = """
        CREATE TABLE IF NOT EXISTS telemetry_data (
            id INTEGER PRIMARY KEY,
            machine_id TEXT,
            timestamp TEXT,
            telemetry_code TEXT,
            value REAL
        )
        """
        self.connector.execute_query(create_table_sql)
        
        # 创建机器信息表
        create_machine_table_sql = """
        CREATE TABLE IF NOT EXISTS machine_info (
            machine_id TEXT PRIMARY KEY,
            machine_name TEXT,
            machine_type TEXT,
            location TEXT,
            status TEXT
        )
        """
        self.connector.execute_query(create_machine_table_sql)
        
        # 插入机器信息数据
        machine_data = [
            ('SERVER001', '应用服务器1', '物理服务器', '机房A', '运行中'),
            ('SERVER002', '应用服务器2', '物理服务器', '机房A', '运行中'),
            ('SERVER003', '数据库服务器', '物理服务器', '机房B', '运行中')
        ]
        insert_machine_sql = "INSERT INTO machine_info (machine_id, machine_name, machine_type, location, status) VALUES (?, ?, ?, ?, ?)"
        self.connector.execute_many(insert_machine_sql, machine_data)
        
        # 生成遥测测试数据
        now = datetime.now()
        test_data = []
        
        for i in range(100):
            timestamp = (now - timedelta(hours=i)).strftime('%Y-%m-%d %H:%M:%S')
            # CPU数据
            test_data.append(('SERVER001', timestamp, 'cpu_usage', 40 + np.random.normal(0, 5)))
            test_data.append(('SERVER002', timestamp, 'cpu_usage', 50 + np.random.normal(0, 5)))
            test_data.append(('SERVER003', timestamp, 'cpu_usage', 45 + np.random.normal(0, 5)))
            
            # 内存数据
            test_data.append(('SERVER001', timestamp, 'memory_usage', 60 + np.random.normal(0, 3)))
            test_data.append(('SERVER002', timestamp, 'memory_usage', 70 + np.random.normal(0, 3)))
            test_data.append(('SERVER003', timestamp, 'memory_usage', 65 + np.random.normal(0, 3)))
        
        # 插入数据
        insert_sql = "INSERT INTO telemetry_data (machine_id, timestamp, telemetry_code, value) VALUES (?, ?, ?, ?)"
        self.connector.execute_many(insert_sql, test_data)
    
    def _create_yaml_config(self):
        """创建测试YAML配置"""
        yaml_config = {
            'metadata': {
                'title': '服务器性能测试报告',
                'author': '测试用户',
                'date': '2024-05-28',
                'version': '1.0',
                'description': '这是一个测试报告'
            },
            'report_order': [
                {
                    'type': 'title',
                    'content': '服务器性能测试报告',
                    'level': 1
                },
                {
                    'type': 'section',
                    'title': '报告概述',
                    'level': 2,
                    'content': '本报告提供了服务器性能的统计和分析。'
                },
                {
                    'type': 'table',
                    'table_type': 'direct_query',
                    'title': '服务器信息',
                    'level': 2,
                    'query': 'SELECT machine_id, machine_name, machine_type, location, status FROM machine_info',
                    'description': '当前监控的服务器列表及其基本信息'
                }
            ]
        }
        
        with open(self.yaml_config_path, 'w', encoding='utf-8') as f:
            yaml.dump(yaml_config, f, default_flow_style=False, allow_unicode=True)
    
    def test_markdown_report_generation(self):
        """测试Markdown报告生成"""
        # 输出路径
        output_path = os.path.join(self.temp_dir, 'test_report.md')
        
        # 基础变量
        base_variables = {
            'report_date': '2024-05-28',
            'author': '测试用户'
        }
        
        # 生成报告
        success = self.report_generator.generate_report_from_yaml(
            yaml_config_path=self.yaml_config_path,
            template_path='markdown',
            output_path=output_path,
            base_variables=base_variables
        )
        
        # 验证结果
        self.assertTrue(success)
        self.assertTrue(os.path.exists(output_path))
        
        # 检查报告内容
        with open(output_path, 'r', encoding='utf-8') as f:
            content = f.read()
            self.assertIn('服务器性能测试报告', content)
            self.assertIn('报告概述', content)
            self.assertIn('服务器信息', content)

def run_tests():
    """运行所有测试"""
    test_loader = unittest.TestLoader()
    test_suite = unittest.TestSuite()
    
    # 添加测试类
    test_suite.addTest(test_loader.loadTestsFromTestCase(TestDatabaseConnector))
    test_suite.addTest(test_loader.loadTestsFromTestCase(TestTelemetryDataProcessor))
    test_suite.addTest(test_loader.loadTestsFromTestCase(TestChartGenerator))
    test_suite.addTest(test_loader.loadTestsFromTestCase(TestTemplateRenderer))
    test_suite.addTest(test_loader.loadTestsFromTestCase(TestAITextPolisher))
    test_suite.addTest(test_loader.loadTestsFromTestCase(TestDocxToYamlParser))
    test_suite.addTest(test_loader.loadTestsFromTestCase(TestYamlReportGenerator))
    
    # 运行测试
    test_runner = unittest.TextTestRunner(verbosity=2)
    test_result = test_runner.run(test_suite)
    
    return test_result.wasSuccessful()

if __name__ == '__main__':
    print("🧪 开始运行全面功能测试...")
    print("=" * 80)
    
    success = run_tests()
    
    print("=" * 80)
    if success:
        print("✅ 所有测试通过!")
        sys.exit(0)
    else:
        print("❌ 测试失败!")
        sys.exit(1) 