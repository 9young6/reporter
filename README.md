# 通用文档处理工具

本项目提供了一套工具，用于处理各类专业报告和技术文档，包括创建标准模板、生成示例文档、提取文档内容到YAML格式、验证提取准确性以及生成可视化分析报告。

## 项目结构

项目已经重构为基于类的架构，遵循标准的面向对象设计原则：

```
reporter/
├── src/                      # 源代码目录
│   ├── __init__.py           # 包初始化
│   ├── main.py               # 主程序入口
│   ├── document/             # 文档处理模块
│   │   ├── __init__.py
│   │   ├── template.py       # 模板生成器类
│   │   ├── generator.py      # 文档生成器类
│   │   └── parser.py         # 文档解析器类
│   ├── extraction/           # 内容提取模块
│   │   ├── __init__.py
│   │   ├── extractor.py      # YAML提取器类
│   │   └── validator.py      # 提取验证器类
│   ├── visualization/        # 可视化模块
│   │   ├── __init__.py
│   │   ├── chart_maker.py    # 图表生成器类
│   │   └── report_maker.py   # 报告生成器类
│   └── utils/                # 工具类
│       ├── __init__.py
│       ├── file_manager.py   # 文件管理工具类
│       └── text_processor.py # 文本处理工具类
├── templates/                # 模板目录
├── output/                   # 输出目录
│   └── charts/               # 图表输出目录
├── requirements.txt          # 依赖项
├── README.md                 # 项目说明
├── 使用指南.md                # 中文使用说明
└── run.py                    # 运行入口
```

## 依赖项

项目依赖以下Python库：

```bash
pip install -r requirements.txt
```

## 核心功能

项目基于类的架构实现了以下核心功能：

### 1. 文档模板生成

`TemplateGenerator` 类负责创建通用文档模板：

```bash
python run.py template
```

可选参数：
- `--output` 或 `-o`: 指定输出文件路径

### 2. 示例文档生成

`SampleDocumentGenerator` 类基于模板创建示例文档：

```bash
python run.py sample
```

可选参数：
- `--template` 或 `-t`: 指定模板文件路径
- `--output` 或 `-o`: 指定输出文件路径

### 3. 文档内容提取（开发中）

`DocumentExtractor` 类将从文档中提取内容并生成YAML格式数据。

### 4. 提取验证（开发中）

`ExtractionValidator` 类将验证提取结果的准确性并生成验证报告。

### 5. 可视化分析（开发中）

`VisualizationGenerator` 类将生成分析图表和可视化报告。

## 代码特点

项目代码遵循以下特点：

1. 采用类的方式组织代码，每个类代表一个功能组件
2. 使用简单直观的控制结构（if-else, for循环等）
3. 详细的注释说明功能和逻辑
4. 主函数统一放在文件末尾
5. 采用单一职责原则设计类
6. 明确的错误处理和日志记录

## 使用示例

### 创建文档模板

```bash
python run.py template -o templates/my_template.docx
```

### 创建示例文档

```bash
python run.py sample -t templates/my_template.docx -o output/my_sample.docx
```

## 开发计划

1. 完成文档解析器类
2. 实现YAML提取器类
3. 实现提取验证器类
4. 实现可视化生成器类
5. 完善工作流管理器类

## 贡献指南

欢迎提交问题报告和功能建议。如果您想贡献代码，请遵循以下步骤：

1. Fork 本仓库
2. 创建特性分支 (`git checkout -b feature/amazing-feature`)
3. 提交更改 (`git commit -m 'Add some amazing feature'`)
4. 推送到分支 (`git push origin feature/amazing-feature`)
5. 提交 Pull Request

## 许可证

本项目采用 MIT 许可证 - 详见 LICENSE 文件
 