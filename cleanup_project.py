#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
项目清理工具

删除不必要的文件，保留核心功能，使项目结构更加清晰
"""

import os
import shutil
import logging
import sys
import yaml

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# 添加项目根目录到路径
script_dir = os.path.dirname(os.path.abspath(__file__))
if script_dir not in sys.path:
    sys.path.insert(0, script_dir)

def cleanup_project():
    """清理项目，删除不必要的文件，保留核心功能"""
    logger.info("开始清理项目...")
    
    # 要保留的核心文件
    core_files = [
        "README.md",
        "requirements.txt",
        "create_docx_template.py",
        "create_sample_document.py",
        "direct_text_extraction.py",
        "update_verification.py",
        "使用指南.md",
        ".gitignore"
    ]
    
    # 要保留的目录
    core_dirs = [
        "templates",
        "output"
    ]
    
    # 要删除的测试文件
    test_files = [
        "test_all_features.py",
        "test_core.py",
        "test_direct_extraction.py",
        "test_examples.py",
        "test_sample_extraction.py",
        "verify_improved_yaml.py",
        "verify_yaml_extraction.py"
    ]
    
    # 要删除的旧版文件
    old_files = [
        "improved_docx_to_yaml.py",
        "extract_space_station_doc.py",
        "generate_space_station_report.py",
        "run.py",
        "run_tests.py",
        "space_station_tools.py"
    ]
    
    # 要删除的目录
    old_dirs = [
        "core",
        "examples",
        "__pycache__"
    ]
    
    # 创建备份目录
    backup_dir = os.path.join(script_dir, "backup")
    os.makedirs(backup_dir, exist_ok=True)
    logger.info(f"创建备份目录: {backup_dir}")
    
    # 备份并删除测试文件
    for file in test_files:
        file_path = os.path.join(script_dir, file)
        if os.path.exists(file_path):
            backup_path = os.path.join(backup_dir, file)
            shutil.copy2(file_path, backup_path)
            os.remove(file_path)
            logger.info(f"已备份并删除测试文件: {file}")
    
    # 备份并删除旧版文件
    for file in old_files:
        file_path = os.path.join(script_dir, file)
        if os.path.exists(file_path):
            backup_path = os.path.join(backup_dir, file)
            shutil.copy2(file_path, backup_path)
            os.remove(file_path)
            logger.info(f"已备份并删除旧版文件: {file}")
    
    # 备份并删除目录
    for dir_name in old_dirs:
        dir_path = os.path.join(script_dir, dir_name)
        if os.path.exists(dir_path) and os.path.isdir(dir_path):
            backup_path = os.path.join(backup_dir, dir_name)
            if os.path.exists(backup_path):
                shutil.rmtree(backup_path)
            shutil.copytree(dir_path, backup_path)
            shutil.rmtree(dir_path)
            logger.info(f"已备份并删除目录: {dir_name}")
    
    # 更新README.md
    update_readme()
    
    logger.info("项目清理完成！")
    logger.info(f"备份文件已保存到: {backup_dir}")
    logger.info("保留的核心文件:")
    for file in core_files:
        logger.info(f"- {file}")
    logger.info("保留的目录:")
    for dir_name in core_dirs:
        logger.info(f"- {dir_name}")

def update_readme():
    """更新README.md文件"""
    readme_path = os.path.join(script_dir, "README.md")
    if not os.path.exists(readme_path):
        logger.warning("README.md文件不存在，跳过更新")
        return
    
    # 读取原始内容
    with open(readme_path, 'r', encoding='utf-8') as f:
        original_content = f.read()
    
    # 新的README内容
    new_content = """# 空间站应用有效载荷文档处理工具

本项目提供了一套工具，用于处理空间站应用有效载荷设计要求文档，包括创建标准模板、生成示例文档、提取文档内容到YAML格式以及验证提取准确性。

## 项目结构

- `create_docx_template.py`: 创建符合GB/T 42044-2022标准的文档模板
- `create_sample_document.py`: 基于模板创建示例文档
- `direct_text_extraction.py`: 从文档中提取内容并生成YAML
- `update_verification.py`: 验证提取准确性并生成报告
- `templates/`: 存放文档模板
- `output/`: 存放生成的文档和YAML文件
- `使用指南.md`: 中文使用说明

## 使用方法

1. 安装依赖：
   ```
   pip install -r requirements.txt
   ```

2. 创建文档模板：
   ```
   python create_docx_template.py
   ```

3. 创建示例文档：
   ```
   python create_sample_document.py
   ```

4. 提取文档内容到YAML：
   ```
   python direct_text_extraction.py <输入文档路径> <输出YAML路径>
   ```

5. 验证提取准确性：
   ```
   python update_verification.py <文档路径> <YAML路径>
   ```

## 注意事项

- 为获得最佳提取效果，请确保文档格式符合标准模板要求
- 提取准确率与文档格式规范程度密切相关
- 查看`使用指南.md`获取更详细的使用说明

## 许可证

本项目采用MIT许可证
"""
    
    # 写入新内容
    with open(readme_path, 'w', encoding='utf-8') as f:
        f.write(new_content)
    
    logger.info("已更新README.md文件")

def remove_toc_from_yaml_templates():
    """
    从所有YAML模板文件中删除目录相关条目
    """
    logging.info("开始删除YAML模板中的目录条目...")
    
    templates_dir = "templates"
    output_dir = "output"
    
    # 处理templates目录
    if os.path.exists(templates_dir):
        for file in os.listdir(templates_dir):
            if file.endswith(('.yaml', '.yml')):
                try:
                    file_path = os.path.join(templates_dir, file)
                    logging.info(f"处理模板文件: {file_path}")
                    
                    # 读取YAML文件
                    with open(file_path, 'r', encoding='utf-8') as f:
                        data = yaml.safe_load(f)
                    
                    # 如果有sections，检查是否有目录相关条目
                    if 'sections' in data:
                        # 过滤掉标题包含"目录"或"目次"的章节
                        data['sections'] = [
                            section for section in data['sections'] 
                            if not (
                                'title' in section and 
                                ('目录' in section['title'] or '目次' in section['title'] or 'Table of Contents' in section['title'])
                            )
                        ]
                    
                    # 写回YAML文件
                    with open(file_path, 'w', encoding='utf-8') as f:
                        yaml.dump(data, f, default_flow_style=False, allow_unicode=True)
                    
                    logging.info(f"已更新模板文件: {file_path}")
                    
                except Exception as e:
                    logging.error(f"处理文件 {file} 时出错: {e}")
    
    # 处理output目录中的提取模板
    if os.path.exists(output_dir):
        for file in os.listdir(output_dir):
            if file.endswith(('.yaml', '.yml')) and ('template' in file or '模板' in file):
                try:
                    file_path = os.path.join(output_dir, file)
                    logging.info(f"处理输出模板文件: {file_path}")
                    
                    # 读取YAML文件
                    with open(file_path, 'r', encoding='utf-8') as f:
                        data = yaml.safe_load(f)
                    
                    # 根据文件格式处理不同的结构
                    if isinstance(data, list):
                        # 过滤掉标题包含"目录"或"目次"的条目
                        data = [
                            item for item in data 
                            if not (
                                isinstance(item, dict) and 
                                'title' in item and 
                                ('目录' in item['title'] or '目次' in item['title'] or 'Table of Contents' in item['title'])
                            )
                        ]
                    elif isinstance(data, dict) and 'report_order' in data:
                        # 过滤掉标题包含"目录"或"目次"的条目
                        data['report_order'] = [
                            item for item in data['report_order'] 
                            if not (
                                isinstance(item, dict) and 
                                'title' in item and 
                                ('目录' in item['title'] or '目次' in item['title'] or 'Table of Contents' in item['title'])
                            )
                        ]
                    
                    # 写回YAML文件
                    with open(file_path, 'w', encoding='utf-8') as f:
                        yaml.dump(data, f, default_flow_style=False, allow_unicode=True)
                    
                    logging.info(f"已更新输出模板文件: {file_path}")
                    
                except Exception as e:
                    logging.error(f"处理文件 {file} 时出错: {e}")
    
    logging.info("YAML模板中的目录条目删除完成")

def main():
    """主函数"""
    print("=" * 80)
    print("项目清理工具")
    print("=" * 80)
    print()
    
    # 确认清理
    print("此操作将删除不必要的文件，并将其备份到backup目录。")
    print("核心功能文件将被保留。")
    confirm = input("是否继续？(y/n): ")
    
    if confirm.lower() != 'y':
        print("操作已取消")
        return
    
    # 执行清理
    cleanup_project()
    
    print("=" * 80)

if __name__ == "__main__":
    # 配置日志
    logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
    
    # 根据命令行参数执行对应的清理操作
    if len(sys.argv) > 1:
        operation = sys.argv[1].lower()
        
        if operation == 'temp':
            cleanup_temp_files()
        elif operation == 'backup':
            cleanup_backup_files()
        elif operation == 'remove-toc':
            remove_toc_from_yaml_templates()
        else:
            print(f"未知的操作: {operation}")
            print("可用操作: temp, backup, remove-toc")
    else:
        # 默认执行所有清理操作
        cleanup_temp_files()
        remove_toc_from_yaml_templates()
        print("清理完成") 