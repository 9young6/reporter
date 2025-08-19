#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
空间站应用有效载荷通用设计要求文档提取脚本

从"1-空间站应用有效载荷通用设计要求.docx"文档中提取结构并生成YAML格式
"""

import os
import sys
import logging
from datetime import datetime

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# 添加项目根目录到路径
script_dir = os.path.dirname(os.path.abspath(__file__))
if script_dir not in sys.path:
    sys.path.insert(0, script_dir)

# 导入必要模块
from core.docx_to_yaml_parser import DocxToYamlParser

def extract_document_structure():
    """从文档中提取结构并生成YAML"""
    # 文档路径
    docx_path = os.path.join(script_dir, "1-空间站应用有效载荷通用设计要求.docx")
    
    # 确认文档存在
    if not os.path.exists(docx_path):
        logger.error(f"文档不存在: {docx_path}")
        return False
    
    # 创建输出目录
    output_dir = os.path.join(script_dir, "output")
    os.makedirs(output_dir, exist_ok=True)
    
    # 输出YAML路径
    yaml_path = os.path.join(output_dir, "空间站应用有效载荷通用设计要求.yaml")
    enhanced_yaml_path = os.path.join(output_dir, "空间站应用有效载荷通用设计要求_增强版.yaml")
    
    try:
        # 创建解析器
        parser = DocxToYamlParser()
        
        # 分析文档结构
        logger.info(f"开始分析文档结构: {docx_path}")
        analysis = parser.analyze_document_structure(docx_path)
        
        # 打印分析结果
        logger.info("文档结构分析结果:")
        for key, value in analysis.items():
            logger.info(f"  {key}: {value}")
        
        # 生成基础YAML
        logger.info(f"生成基础YAML配置: {yaml_path}")
        success = parser.parse_docx_to_yaml(docx_path, yaml_path)
        
        if success:
            logger.info(f"基础YAML配置生成成功: {yaml_path}")
            
            # 读取并显示生成的YAML内容
            with open(yaml_path, 'r', encoding='utf-8') as f:
                yaml_content = f.read()
                logger.info("生成的YAML内容片段:")
                logger.info(yaml_content[:500] + "...")
            
            # 生成增强版YAML
            logger.info(f"生成增强版YAML配置: {enhanced_yaml_path}")
            
            # 假设的遥测代码，实际应根据文档内容调整
            telemetry_codes = ['temperature', 'pressure', 'radiation', 'power_consumption']
            time_range = ('2024-01-01T00:00:00', '2024-12-31T23:59:59')
            
            enhanced_success = parser.generate_enhanced_yaml_template(
                docx_path, 
                enhanced_yaml_path, 
                telemetry_codes, 
                time_range
            )
            
            if enhanced_success:
                logger.info(f"增强版YAML配置生成成功: {enhanced_yaml_path}")
                return True
            else:
                logger.error("增强版YAML配置生成失败")
                return False
        else:
            logger.error("基础YAML配置生成失败")
            return False
    
    except Exception as e:
        logger.exception(f"处理文档时出错: {e}")
        return False

def main():
    """主函数"""
    print("=" * 80)
    print("空间站应用有效载荷通用设计要求文档提取工具")
    print("=" * 80)
    
    # 提取文档结构
    success = extract_document_structure()
    
    if success:
        print("\n✅ 文档结构提取成功！")
        print(f"YAML配置文件已保存到output目录")
    else:
        print("\n❌ 文档结构提取失败！")
    
    print("=" * 80)

if __name__ == "__main__":
    main() 