#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
示例功能测试脚本

测试项目中的所有示例功能：
1. 示例数据生成
2. 示例报告生成
3. 示例YAML配置文件
4. 文档到YAML转换示例
"""

import os
import sys
import shutil
import tempfile
import unittest
import logging
from datetime import datetime

# 设置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# 添加项目根目录到路径
script_dir = os.path.dirname(os.path.abspath(__file__))
if script_dir not in sys.path:
    sys.path.insert(0, script_dir)

class TestExampleFunctions(unittest.TestCase):
    """测试示例功能"""
    
    def setUp(self):
        """设置测试环境"""
        self.temp_dir = tempfile.mkdtemp()
        self.examples_dir = os.path.join(script_dir, 'examples')
        self.output_dir = os.path.join(script_dir, 'output')
        
        # 确保输出目录存在
        os.makedirs(self.output_dir, exist_ok=True)
        
    def tearDown(self):
        """清理测试环境"""
        shutil.rmtree(self.temp_dir)
    
    def test_sample_data_generation(self):
        """测试示例数据生成"""
        # 导入示例数据生成模块
        from examples.sample_data import create_sample_sqlite_db, create_persistent_sample_db
        
        # 测试内存数据库生成
        conn = create_sample_sqlite_db(':memory:')
        self.assertIsNotNone(conn)
        
        # 测试数据查询
        cursor = conn.cursor()
        cursor.execute("SELECT COUNT(*) as count FROM telemetry_data")
        count = cursor.fetchone()[0]
        self.assertGreater(count, 0)
        
        # 断开连接
        conn.close()
        
        # 测试持久化数据库生成
        temp_db_path = os.path.join(self.temp_dir, 'test_sample.db')
        db_path = create_persistent_sample_db(temp_db_path)
        self.assertEqual(db_path, temp_db_path)
        self.assertTrue(os.path.exists(db_path))
        
        # 验证文件大小
        self.assertGreater(os.path.getsize(db_path), 0)
    
    def test_sample_report_config(self):
        """测试示例报告配置文件"""
        # 检查配置文件是否存在
        config_path = os.path.join(self.examples_dir, 'sample_report_config.yaml')
        self.assertTrue(os.path.exists(config_path))
        
        # 导入YAML处理库
        import yaml
        
        # 读取配置文件
        with open(config_path, 'r', encoding='utf-8') as f:
            config = yaml.safe_load(f)
        
        # 验证配置文件结构
        self.assertIn('metadata', config)
        self.assertIn('report_order', config)
        
        # 验证元数据
        self.assertIn('title', config['metadata'])
        self.assertIn('author', config['metadata'])
        self.assertIn('date', config['metadata'])
        
        # 验证报告项
        self.assertGreater(len(config['report_order']), 0)
        
        # 检查各种类型的报告项
        item_types = set()
        for item in config['report_order']:
            if 'type' in item:
                item_types.add(item['type'])
        
        # 验证存在不同类型的报告项
        self.assertIn('title', item_types)
        self.assertIn('section', item_types)
        self.assertIn('table', item_types)
    
    def test_generate_sample_report(self):
        """测试生成示例报告"""
        # 导入必要模块
        from core.database_connector import create_database_connector
        from core.yaml_report_generator import YamlReportGenerator
        from core.ai_text_polisher import MockTextPolisher
        
        # 检查示例数据库是否存在，如果不存在则创建
        db_path = os.path.join(self.examples_dir, 'sample_data.db')
        if not os.path.exists(db_path):
            from examples.sample_data import create_persistent_sample_db
            db_path = create_persistent_sample_db(db_path)
        
        # 连接数据库
        db_config = {'database': db_path}
        db_connector = create_database_connector('sqlite', db_config)
        self.assertTrue(db_connector.connect())
        
        # 创建文本润色器
        text_polisher = MockTextPolisher()
        
        # 创建报告生成器
        report_generator = YamlReportGenerator(db_connector, text_polisher)
        
        # 配置报告生成参数
        yaml_config_path = os.path.join(self.examples_dir, 'sample_report_config.yaml')
        output_path = os.path.join(self.temp_dir, 'test_sample_report.md')
        
        # 基础变量
        base_variables = {
            "report_date": datetime.now().strftime("%Y-%m-%d"),
            "author": "测试用户",
            "company_name": "测试公司",
            "report_period": "2024年4月15日至2024年5月15日"
        }
        
        # 生成报告
        success = report_generator.generate_report_from_yaml(
            yaml_config_path=yaml_config_path,
            template_path="markdown",
            output_path=output_path,
            base_variables=base_variables
        )
        
        # 验证报告生成结果
        self.assertTrue(success)
        self.assertTrue(os.path.exists(output_path))
        
        # 检查报告内容
        with open(output_path, 'r', encoding='utf-8') as f:
            content = f.read()
            self.assertIn('服务器性能月度报告', content)
            self.assertIn('报告概述', content)
            self.assertIn('CPU使用率分析', content)
        
        # 断开数据库连接
        db_connector.disconnect()
    
    def test_docx_to_yaml_example(self):
        """测试DOCX到YAML转换示例"""
        # 导入必要模块
        from core.docx_to_yaml_parser import DocxToYamlParser
        
        # 检查示例文档是否存在
        docx_path = os.path.join(self.examples_dir, 'sample_performance_report.docx')
        self.assertTrue(os.path.exists(docx_path))
        
        # 创建解析器
        parser = DocxToYamlParser()
        
        # 分析文档结构
        analysis = parser.analyze_document_structure(docx_path)
        self.assertIsNotNone(analysis)
        
        # 生成基础YAML模板
        yaml_path = os.path.join(self.temp_dir, 'test_template.yaml')
        success = parser.parse_docx_to_yaml(docx_path, yaml_path)
        
        # 验证结果
        self.assertTrue(success)
        self.assertTrue(os.path.exists(yaml_path))
        
        # 检查生成的YAML文件
        import yaml
        with open(yaml_path, 'r', encoding='utf-8') as f:
            yaml_content = yaml.safe_load(f)
            self.assertIsNotNone(yaml_content)
            self.assertIn('report_order', yaml_content)
        
        # 生成增强的YAML模板
        enhanced_yaml_path = os.path.join(self.temp_dir, 'enhanced_template.yaml')
        telemetry_codes = ['cpu_usage', 'memory_usage', 'disk_usage']
        time_range = ('2024-05-01T00:00:00', '2024-05-15T23:59:59')
        
        success = parser.generate_enhanced_yaml_template(
            docx_path, 
            enhanced_yaml_path, 
            telemetry_codes, 
            time_range
        )
        
        # 验证结果
        self.assertTrue(success)
        self.assertTrue(os.path.exists(enhanced_yaml_path))

def run_tests():
    """运行所有测试"""
    test_loader = unittest.TestLoader()
    test_suite = unittest.TestSuite()
    
    # 添加测试类
    test_suite.addTest(test_loader.loadTestsFromTestCase(TestExampleFunctions))
    
    # 运行测试
    test_runner = unittest.TextTestRunner(verbosity=2)
    test_result = test_runner.run(test_suite)
    
    return test_result.wasSuccessful()

if __name__ == '__main__':
    print("🧪 开始测试示例功能...")
    print("=" * 80)
    
    success = run_tests()
    
    print("=" * 80)
    if success:
        print("✅ 所有示例测试通过!")
        sys.exit(0)
    else:
        print("❌ 示例测试失败!")
        sys.exit(1) 