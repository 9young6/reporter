#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
示例报告生成脚本

演示如何基于YAML配置生成报告，包括以下步骤：
1. 生成样例数据
2. 连接数据库
3. 初始化报告生成器
4. 根据YAML配置生成报告
"""

import os
import sys
import logging
from datetime import datetime

# 设置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# 添加项目根目录到路径
script_dir = os.path.dirname(os.path.abspath(__file__))
project_root = os.path.dirname(script_dir)
if project_root not in sys.path:
    sys.path.insert(0, project_root)

# 导入所需模块
from core.database_connector import create_database_connector
from core.yaml_report_generator import YamlReportGenerator
from core.ai_text_polisher import MockTextPolisher
from examples.sample_data import create_persistent_sample_db

def ensure_directory_exists(path):
    """确保目录存在"""
    directory = os.path.dirname(path)
    if directory and not os.path.exists(directory):
        os.makedirs(directory, exist_ok=True)
        logger.info(f"创建目录: {directory}")

def generate_sample_report():
    """生成样例报告"""
    print("=" * 60)
    print("🚀 开始生成样例报告")
    print("=" * 60)
    
    # 步骤1: 创建样例数据库
    print("\n📊 步骤1: 创建样例数据库")
    db_path = create_persistent_sample_db()
    print(f"✅ 样例数据库已创建: {db_path}")
    
    # 步骤2: 连接数据库
    print("\n🔌 步骤2: 连接数据库")
    db_config = {
        'database': db_path
    }
    db_connector = create_database_connector('sqlite', db_config)
    
    if db_connector.connect():
        print("✅ 数据库连接成功")
    else:
        print("❌ 数据库连接失败")
        return False
    
    # 步骤3: 初始化报告生成器
    print("\n⚙️ 步骤3: 初始化报告生成器")
    # 创建文本润色器（使用Mock实现）
    text_polisher = MockTextPolisher()
    # 初始化报告生成器
    report_generator = YamlReportGenerator(db_connector, text_polisher)
    print("✅ 报告生成器初始化完成")
    
    # 步骤4: 配置报告生成参数
    print("\n📝 步骤4: 配置报告生成参数")
    
    # YAML配置文件路径
    yaml_config_path = os.path.join(script_dir, "sample_report_config.yaml")
    
    # 创建输出目录
    output_dir = os.path.join(project_root, "output")
    os.makedirs(output_dir, exist_ok=True)
    
    # 文本报告输出路径
    text_output_path = os.path.join(output_dir, "server_performance_report.md")
    
    # 创建基础变量
    base_variables = {
        "report_date": datetime.now().strftime("%Y-%m-%d"),
        "author": "系统监控中心",
        "company_name": "示例科技有限公司",
        "report_period": "2024年4月15日至2024年5月15日"
    }
    
    print(f"✅ 报告配置完成:")
    print(f"  - YAML配置: {yaml_config_path}")
    print(f"  - 输出路径: {text_output_path}")
    
    # 步骤5: 生成报告
    print("\n📄 步骤5: 生成报告")
    
    try:
        # 生成Markdown文本格式报告
        success = report_generator.generate_report_from_yaml(
            yaml_config_path=yaml_config_path,
            template_path="markdown",  # 使用"markdown"表示生成Markdown格式
            output_path=text_output_path,
            base_variables=base_variables
        )
        
        if success:
            print(f"✅ 报告生成成功: {text_output_path}")
            
            # 显示报告内容预览
            with open(text_output_path, "r", encoding="utf-8") as f:
                content = f.read()
                preview_length = min(500, len(content))
                print("\n📑 报告内容预览:")
                print("-" * 60)
                print(content[:preview_length] + "..." if len(content) > preview_length else content)
                print("-" * 60)
                
            print(f"\n完整报告已保存至: {text_output_path}")
        else:
            print("❌ 报告生成失败")
    
    except Exception as e:
        logger.error(f"报告生成过程中出错: {e}")
        import traceback
        traceback.print_exc()
        print("❌ 报告生成失败")
        return False
    
    # 步骤6: 清理资源
    print("\n🧹 步骤6: 清理资源")
    db_connector.disconnect()
    print("✅ 数据库连接已关闭")
    
    print("\n" + "=" * 60)
    print("✨ 样例报告生成完成!")
    print("=" * 60)
    
    return True

def main():
    """主函数"""
    generate_sample_report()

if __name__ == "__main__":
    main() 