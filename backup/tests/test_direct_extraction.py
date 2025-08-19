#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
直接提取方法验证工具

比较直接提取方法的YAML结果与原始DOCX内容，评估提取准确性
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

# 导入验证模块
from verify_improved_yaml import (
    extract_docx_content,
    load_yaml_content,
    extract_yaml_content,
    compare_content,
    generate_comparison_report
)

def main():
    """主函数"""
    print("=" * 80)
    print("直接提取方法验证工具")
    print("=" * 80)
    print()
    
    # 文件路径
    docx_path = os.path.join(script_dir, "output", "空间站应用有效载荷通用设计要求_示例.docx")
    yaml_path = os.path.join(script_dir, "output", "示例文档_直接提取.yaml")
    output_dir = os.path.join(script_dir, "output")
    os.makedirs(output_dir, exist_ok=True)
    
    # 检查文件是否存在
    if not os.path.exists(docx_path):
        print(f"❌ DOCX文件不存在: {docx_path}")
        return
    
    if not os.path.exists(yaml_path):
        print(f"❌ YAML文件不存在: {yaml_path}")
        return
    
    # 提取DOCX内容
    print("提取DOCX文档内容...")
    docx_content = extract_docx_content(docx_path)
    if not docx_content:
        print("❌ 提取DOCX内容失败")
        return
    
    # 加载YAML内容
    print("加载YAML文件内容...")
    yaml_data = load_yaml_content(yaml_path)
    if not yaml_data:
        print("❌ 加载YAML内容失败")
        return
    
    # 提取YAML内容
    print("提取YAML内容...")
    yaml_content = extract_yaml_content(yaml_data)
    if not yaml_content:
        print("❌ 提取YAML内容失败")
        return
    
    # 比较内容
    print("比较内容匹配度...")
    comparison = compare_content(docx_content, yaml_content)
    if not comparison:
        print("❌ 比较内容失败")
        return
    
    # 生成比较报告
    report_path = os.path.join(output_dir, "直接提取验证报告.md")
    print(f"生成比较报告: {report_path}")
    success = generate_comparison_report(comparison, report_path)
    
    if success:
        print(f"\n✅ 比较报告生成成功!")
        print(f"- 精确文本匹配数量: {len(comparison['matched_text'])}")
        print(f"- 模糊文本匹配数量: {len(comparison['fuzzy_matched_text'])}")
        print(f"- 总文本匹配数量: {comparison['text_match_count']}")
        print(f"- 文本匹配率: {comparison['text_match_ratio']:.2%}")
        print(f"- 标题匹配率: {comparison['title_match_ratio']:.2%}")
        print(f"- 表格匹配率: {comparison['table_match_ratio']:.2%}")
        print(f"- 总体匹配率: {comparison['overall_match_ratio']:.2%}")
        print(f"报告已保存到: {report_path}")
    else:
        print("\n❌ 比较报告生成失败!")
    
    print("=" * 80)

if __name__ == "__main__":
    main() 