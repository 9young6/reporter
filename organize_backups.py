#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
备份文件整理工具

整理和合并backup文件夹的内容，使项目结构更加清晰
"""

import os
import sys
import shutil
import logging
from datetime import datetime

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# 添加项目根目录到路径
script_dir = os.path.dirname(os.path.abspath(__file__))
if script_dir not in sys.path:
    sys.path.insert(0, script_dir)

def organize_backups():
    """整理备份文件夹，创建更有条理的结构"""
    logger.info("开始整理备份文件夹...")
    
    # 原始备份目录
    backup_dir = os.path.join(script_dir, "backup")
    if not os.path.exists(backup_dir):
        logger.error(f"备份目录不存在: {backup_dir}")
        return False
    
    # 创建新的组织结构
    organized_backup_dir = os.path.join(script_dir, "organized_backup")
    os.makedirs(organized_backup_dir, exist_ok=True)
    
    # 创建分类子目录
    test_dir = os.path.join(organized_backup_dir, "tests")
    core_dir = os.path.join(organized_backup_dir, "core_modules")
    tools_dir = os.path.join(organized_backup_dir, "tools")
    examples_dir = os.path.join(organized_backup_dir, "examples")
    legacy_dir = os.path.join(organized_backup_dir, "legacy")
    
    # 创建目录
    for dir_path in [test_dir, core_dir, tools_dir, examples_dir, legacy_dir]:
        os.makedirs(dir_path, exist_ok=True)
    
    # 定义文件分类规则
    test_files = [
        "test_all_features.py", 
        "test_core.py", 
        "test_direct_extraction.py", 
        "test_examples.py", 
        "test_sample_extraction.py",
        "run_tests.py"
    ]
    
    core_modules = [
        "document_generator.py",
        "document_parser.py",
        "chart_generator.py",
        "template_renderer.py",
        "database_connector.py",
        "yaml_report_generator.py",
        "docx_to_yaml_parser.py",
        "ai_text_polisher.py",
        "content_template.py",
        "template_document_generator.py",
        "telemetry_data_processor.py"
    ]
    
    tool_files = [
        "extract_space_station_doc.py",
        "improved_docx_to_yaml.py",
        "verify_improved_yaml.py",
        "verify_yaml_extraction.py",
        "generate_space_station_report.py",
        "space_station_tools.py",
        "run.py"
    ]
    
    # 已处理的文件列表
    processed_files = []
    
    # 处理根目录文件
    logger.info("整理根目录文件...")
    for filename in os.listdir(backup_dir):
        file_path = os.path.join(backup_dir, filename)
        
        # 跳过目录
        if os.path.isdir(file_path):
            continue
        
        # 分类复制文件
        if filename in test_files:
            shutil.copy2(file_path, os.path.join(test_dir, filename))
            processed_files.append(filename)
            logger.info(f"已将测试文件复制到tests目录: {filename}")
        elif filename in tool_files:
            shutil.copy2(file_path, os.path.join(tools_dir, filename))
            processed_files.append(filename)
            logger.info(f"已将工具文件复制到tools目录: {filename}")
        else:
            shutil.copy2(file_path, os.path.join(legacy_dir, filename))
            processed_files.append(filename)
            logger.info(f"已将文件复制到legacy目录: {filename}")
    
    # 处理core目录
    core_backup_dir = os.path.join(backup_dir, "core")
    if os.path.exists(core_backup_dir):
        logger.info("整理core目录文件...")
        for filename in os.listdir(core_backup_dir):
            file_path = os.path.join(core_backup_dir, filename)
            
            # 跳过目录和__pycache__
            if os.path.isdir(file_path) or filename.startswith("__"):
                continue
            
            if filename in core_modules:
                shutil.copy2(file_path, os.path.join(core_dir, filename))
                logger.info(f"已将核心模块复制到core_modules目录: {filename}")
            else:
                shutil.copy2(file_path, os.path.join(legacy_dir, "core_" + filename))
                logger.info(f"已将核心模块复制到legacy目录: {filename}")
    
    # 处理examples目录
    examples_backup_dir = os.path.join(backup_dir, "examples")
    if os.path.exists(examples_backup_dir):
        logger.info("整理examples目录文件...")
        for filename in os.listdir(examples_backup_dir):
            file_path = os.path.join(examples_backup_dir, filename)
            
            # 跳过目录和__pycache__
            if os.path.isdir(file_path) or filename.startswith("__"):
                continue
            
            # 按文件类型分类
            if filename.endswith(".py"):
                shutil.copy2(file_path, os.path.join(examples_dir, filename))
                logger.info(f"已将示例脚本复制到examples目录: {filename}")
            elif filename.endswith(".yaml") or filename.endswith(".docx"):
                shutil.copy2(file_path, os.path.join(examples_dir, filename))
                logger.info(f"已将示例数据复制到examples目录: {filename}")
            elif filename.endswith(".db"):
                shutil.copy2(file_path, os.path.join(examples_dir, filename))
                logger.info(f"已将示例数据库复制到examples目录: {filename}")
            else:
                shutil.copy2(file_path, os.path.join(legacy_dir, "example_" + filename))
                logger.info(f"已将示例文件复制到legacy目录: {filename}")
    
    # 创建README文件
    readme_path = os.path.join(organized_backup_dir, "README.md")
    with open(readme_path, 'w', encoding='utf-8') as f:
        f.write("# 备份文件整理目录\n\n")
        f.write(f"整理时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n")
        f.write("此目录包含了从原始备份中整理出的文件，按功能分类存放：\n\n")
        f.write("## 目录结构\n\n")
        f.write("- `tests/`: 测试脚本和测试相关的工具\n")
        f.write("- `core_modules/`: 核心功能模块\n")
        f.write("- `tools/`: 实用工具和脚本\n")
        f.write("- `examples/`: 示例代码和数据\n")
        f.write("- `legacy/`: 其他未分类或已不再使用的文件\n\n")
        f.write("## 注意事项\n\n")
        f.write("- 这些文件是从原始备份中整理出来的，仅供参考\n")
        f.write("- 项目已经重构，当前使用的核心文件位于项目根目录\n")
        f.write("- 如需恢复某个备份文件，请参考对应目录\n")
    
    logger.info(f"已创建README文件: {readme_path}")
    logger.info("备份文件整理完成!")
    
    return organized_backup_dir

def main():
    """主函数"""
    print("=" * 80)
    print("备份文件整理工具")
    print("=" * 80)
    print()
    
    # 确认操作
    print("此操作将整理backup目录中的文件，创建一个新的组织结构。")
    print("原始备份文件不会被删除。")
    confirm = input("是否继续？(y/n): ")
    
    if confirm.lower() != 'y':
        print("操作已取消")
        return
    
    # 执行整理
    organized_dir = organize_backups()
    
    if organized_dir:
        print(f"\n✅ 备份文件整理完成!")
        print(f"整理后的文件位于: {organized_dir}")
        
        # 询问是否替换原始备份
        replace = input("\n是否用整理后的备份替换原始备份？(y/n): ")
        if replace.lower() == 'y':
            original_backup = os.path.join(script_dir, "backup")
            backup_of_backup = os.path.join(script_dir, f"backup_original_{datetime.now().strftime('%Y%m%d_%H%M%S')}")
            
            # 将原始备份移动到临时位置
            shutil.move(original_backup, backup_of_backup)
            logger.info(f"原始备份已移动到: {backup_of_backup}")
            
            # 将整理后的备份重命名为backup
            shutil.move(organized_dir, original_backup)
            logger.info(f"整理后的备份已替换原始备份")
            
            print(f"\n✅ 已替换原始备份!")
            print(f"原始备份的副本保存在: {backup_of_backup}")
    else:
        print("\n❌ 备份文件整理失败!")
    
    print("=" * 80)

if __name__ == "__main__":
    main() 