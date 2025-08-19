# 空间站应用有效载荷文档处理工具 - 项目重构计划

## 重构目标

1. 按照功能点将项目重构为基于类的架构
2. 使代码符合初级编程者的习惯（使用if-else, for循环, switch等直观的控制结构）
3. 统一主函数位置和调用方式
4. 增强代码可读性和可维护性
5. 保持所有现有功能

## 目录结构重构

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
├── tests/                    # 测试目录
├── docs/                     # 文档目录
│   ├── 使用指南.md
│   └── api/                  # API文档
├── requirements.txt          # 依赖项
├── README.md                 # 项目说明
└── run.py                    # 运行入口
```

## 核心类设计

### 1. 文档模板生成器 (TemplateGenerator)

```python
class TemplateGenerator:
    """文档模板生成器类，负责创建符合标准的DOCX文档模板"""
    
    def __init__(self, output_path=None):
        """初始化文档模板生成器"""
        # 设置输出路径和默认样式
        pass
        
    def create_template(self):
        """创建空间站应用有效载荷文档模板"""
        # 创建文档并设置样式
        # 添加文档各部分内容
        pass
    
    def set_document_styles(self, doc):
        """设置文档样式"""
        # 设置字体、段落样式等
        pass
    
    def add_document_header(self, doc):
        """添加文档标题部分"""
        # 添加标题、编号等
        pass
    
    # 其他模板生成相关方法
```

### 2. 示例文档生成器 (SampleDocumentGenerator)

```python
class SampleDocumentGenerator:
    """示例文档生成器类，基于模板创建示例文档"""
    
    def __init__(self, template_path, output_path):
        """初始化示例文档生成器"""
        # 设置模板路径和输出路径
        pass
        
    def create_sample_document(self):
        """创建示例文档"""
        # 复制模板
        # 更新文档内容
        pass
    
    def update_document_content(self, doc):
        """更新文档内容"""
        # 替换占位符
        # 添加示例内容
        pass
    
    # 其他示例文档生成相关方法
```

### 3. 文档提取器 (DocumentExtractor)

```python
class DocumentExtractor:
    """文档提取器类，从DOCX文档中提取内容并生成YAML"""
    
    def __init__(self, docx_path, yaml_path):
        """初始化文档提取器"""
        # 设置文档路径和YAML输出路径
        pass
        
    def extract_to_yaml(self):
        """从文档提取内容并生成YAML"""
        # 读取文档
        # 提取内容
        # 生成YAML
        pass
    
    def normalize_text(self, text):
        """规范化文本"""
        # 处理特殊字符
        # 规范化空白字符等
        pass
    
    # 其他提取相关方法
```

### 4. 提取验证器 (ExtractionValidator)

```python
class ExtractionValidator:
    """提取验证器类，验证提取结果的准确性"""
    
    def __init__(self, docx_path, yaml_path, report_path):
        """初始化提取验证器"""
        # 设置文档路径、YAML路径和报告路径
        pass
        
    def validate_extraction(self):
        """验证提取结果"""
        # 提取DOCX内容
        # 读取YAML内容
        # 比较内容
        # 生成报告
        pass
    
    def compare_content(self, docx_content, yaml_content):
        """比较DOCX和YAML内容"""
        # 比较文本、标题、表格等
        pass
    
    # 其他验证相关方法
```

### 5. 可视化生成器 (VisualizationGenerator)

```python
class VisualizationGenerator:
    """可视化生成器类，生成分析图表和报告"""
    
    def __init__(self, verification_result, output_dir, timestamp):
        """初始化可视化生成器"""
        # 设置验证结果、输出目录和时间戳
        pass
        
    def generate_charts(self):
        """生成所有图表"""
        # 生成柱状图
        # 生成雷达图
        # 生成饼图
        pass
    
    def generate_bar_chart(self):
        """生成匹配率柱状图"""
        # 创建柱状图
        pass
    
    def generate_radar_chart(self):
        """生成提取质量雷达图"""
        # 创建雷达图
        pass
    
    def generate_pie_chart(self):
        """生成匹配类型饼图"""
        # 创建饼图
        pass
    
    def generate_analysis_report(self):
        """生成分析报告"""
        # 创建Markdown报告
        pass
    
    # 其他可视化相关方法
```

### 6. 工作流管理器 (WorkflowManager)

```python
class WorkflowManager:
    """工作流管理器类，协调完整的处理流程"""
    
    def __init__(self, force_recreate=False):
        """初始化工作流管理器"""
        # 设置参数和路径
        pass
        
    def run_workflow(self):
        """运行完整工作流"""
        # 创建模板
        # 生成示例文档
        # 提取YAML
        # 验证提取
        # 生成报告
        # 生成可视化
        pass
    
    def print_section_header(self, title):
        """打印章节标题"""
        # 格式化输出章节标题
        pass
    
    # 其他工作流相关方法
```

## 实现计划

1. 首先实现基础工具类 (utils)
2. 按照功能模块依次实现各个核心类
3. 创建主程序入口，整合所有功能
4. 更新文档和使用说明

## 注意事项

1. 每个类的主要功能放在单独的方法中，避免过长的方法
2. 使用明确的if-else语句而非复杂的条件表达式
3. 使用简单的for循环而非复杂的列表推导式
4. 添加详细的注释说明功能和逻辑
5. 主函数统一放在文件末尾，使用`if __name__ == "__main__":`模式
6. 避免使用高级特性如装饰器、元类等难以理解的概念 