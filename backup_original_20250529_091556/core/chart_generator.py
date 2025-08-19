"""
图表生成器模块
支持从DataFrame数据自动生成中文图表
"""

import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import pandas as pd
import numpy as np
import os
import warnings
from datetime import datetime, timedelta
from typing import Dict, List, Optional, Tuple
import seaborn as sns


class ChartGenerator:
    """
    图表生成器类
    用于生成各种类型的图表
    """
    
    def __init__(self):
        """初始化图表生成器"""
        self._setup_chinese_font()
        self._setup_style()
    
    def _setup_chinese_font(self):
        """设置中文字体"""
        # 过滤matplotlib中关于缺失字形的警告
        warnings.filterwarnings("ignore", message="Glyph .* missing from current font")
        
        try:
            # 尝试设置中文字体
            plt.rcParams['font.sans-serif'] = ['SimHei', 'DejaVu Sans', 'Arial Unicode MS', 'Microsoft YaHei']
            plt.rcParams['axes.unicode_minus'] = False
            print("中文字体设置成功")
        except Exception as e:
            print(f"中文字体设置失败: {e}")
            # 使用默认字体
            plt.rcParams['font.sans-serif'] = ['DejaVu Sans']
    
    def _setup_style(self):
        """设置图表样式"""
        # 设置图表风格
        plt.style.use('default')
        sns.set_palette("husl")
        
        # 设置默认图表大小
        plt.rcParams['figure.figsize'] = (10, 6)
        plt.rcParams['figure.dpi'] = 100
        
        # 设置字体大小
        plt.rcParams['font.size'] = 10
        plt.rcParams['axes.titlesize'] = 14
        plt.rcParams['axes.labelsize'] = 12
        plt.rcParams['xtick.labelsize'] = 10
        plt.rcParams['ytick.labelsize'] = 10
        plt.rcParams['legend.fontsize'] = 10
        
        # 在matplotlibrc中设置字体
        plt.rcParams['mathtext.fontset'] = 'custom'
    
    def generate_line_chart(self, data: pd.DataFrame, title: str = "时间序列图", 
                           output_file: str = None) -> str:
        """
        生成折线图
        
        Args:
            data: DataFrame，第一列为时间，其他列为数据系列
            title: 图表标题
            output_file: 输出文件路径
            
        Returns:
            图片文件路径
        """
        if output_file is None:
            output_file = f"tests/output/{title}_line_chart.png"
        
        # 确保输出目录存在
        output_dir = os.path.dirname(output_file)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        try:
            fig, ax = plt.subplots(figsize=(12, 6))
            
            # 获取时间列和数据列
            time_col = data.columns[0]
            data_cols = data.columns[1:]
            
            # 确保时间列是datetime类型
            if not pd.api.types.is_datetime64_any_dtype(data[time_col]):
                data[time_col] = pd.to_datetime(data[time_col])
            
            # 绘制每个数据系列
            for col in data_cols:
                ax.plot(data[time_col], data[col], label=col, linewidth=2, marker='o', markersize=4)
            
            # 设置标题和标签
            ax.set_title(title, fontsize=16, fontweight='bold', pad=20)
            ax.set_xlabel('时间', fontsize=12)
            ax.set_ylabel('数值', fontsize=12)
            
            # 设置时间轴格式
            ax.xaxis.set_major_formatter(mdates.DateFormatter('%m-%d %H:%M'))
            ax.xaxis.set_major_locator(mdates.HourLocator(interval=6))
            plt.setp(ax.xaxis.get_majorticklabels(), rotation=45)
            
            # 添加网格
            ax.grid(True, alpha=0.3)
            
            # 添加图例
            if len(data_cols) > 1:
                ax.legend(loc='best')
            
            # 调整布局
            plt.tight_layout()
            
            # 保存图片
            plt.savefig(output_file, dpi=300, bbox_inches='tight')
            plt.close()
            
            print(f"折线图已生成: {output_file}")
            return output_file
            
        except Exception as e:
            print(f"生成折线图失败: {e}")
            plt.close()
            return self._generate_error_chart(output_file, f"折线图生成失败: {e}")
    
    def generate_bar_chart(self, data: Dict, title: str = "柱状图", 
                          output_file: str = None) -> str:
        """
        生成柱状图
        
        Args:
            data: 数据字典，键为标签，值为数值
            title: 图表标题
            output_file: 输出文件路径
            
        Returns:
            图片文件路径
        """
        if output_file is None:
            output_file = f"tests/output/{title}_bar_chart.png"
        
        # 确保输出目录存在
        output_dir = os.path.dirname(output_file)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        try:
            fig, ax = plt.subplots(figsize=(10, 6))
            
            # 提取标签和数值
            labels = list(data.keys())
            values = list(data.values())
            
            # 创建柱状图
            bars = ax.bar(labels, values, color=plt.cm.Set3(np.linspace(0, 1, len(labels))))
            
            # 设置标题和标签
            ax.set_title(title, fontsize=16, fontweight='bold', pad=20)
            ax.set_ylabel('数值', fontsize=12)
            
            # 在柱子上显示数值
            for bar, value in zip(bars, values):
                height = bar.get_height()
                ax.text(bar.get_x() + bar.get_width()/2., height + max(values)*0.01,
                       f'{value:.2f}', ha='center', va='bottom', fontsize=10)
            
            # 旋转x轴标签（如果标签较长）
            if any(len(str(label)) > 8 for label in labels):
                plt.setp(ax.xaxis.get_majorticklabels(), rotation=45, ha='right')
            
            # 添加网格
            ax.grid(True, axis='y', alpha=0.3)
            
            # 调整布局
            plt.tight_layout()
            
            # 保存图片
            plt.savefig(output_file, dpi=300, bbox_inches='tight')
            plt.close()
            
            print(f"柱状图已生成: {output_file}")
            return output_file
            
        except Exception as e:
            print(f"生成柱状图失败: {e}")
            plt.close()
            return self._generate_error_chart(output_file, f"柱状图生成失败: {e}")
    
    def generate_pie_chart(self, data: Dict, title: str = "饼图", 
                          output_file: str = None) -> str:
        """
        生成饼图
        
        Args:
            data: 数据字典，键为标签，值为数值
            title: 图表标题
            output_file: 输出文件路径
            
        Returns:
            图片文件路径
        """
        if output_file is None:
            output_file = f"tests/output/{title}_pie_chart.png"
        
        # 确保输出目录存在
        output_dir = os.path.dirname(output_file)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        try:
            fig, ax = plt.subplots(figsize=(8, 8))
            
            # 提取标签和数值
            labels = list(data.keys())
            values = list(data.values())
            
            # 生成颜色
            colors = plt.cm.Set3(np.linspace(0, 1, len(labels)))
            
            # 创建饼图
            wedges, texts, autotexts = ax.pie(values, labels=labels, colors=colors, 
                                             autopct='%1.1f%%', startangle=90)
            
            # 设置标题
            ax.set_title(title, fontsize=16, fontweight='bold', pad=20)
            
            # 设置百分比文字样式
            for autotext in autotexts:
                autotext.set_color('white')
                autotext.set_fontweight('bold')
            
            # 确保饼图是圆形
            ax.axis('equal')
            
            # 调整布局
            plt.tight_layout()
            
            # 保存图片
            plt.savefig(output_file, dpi=300, bbox_inches='tight')
            plt.close()
            
            print(f"饼图已生成: {output_file}")
            return output_file
            
        except Exception as e:
            print(f"生成饼图失败: {e}")
            plt.close()
            return self._generate_error_chart(output_file, f"饼图生成失败: {e}")
    
    def generate_heatmap(self, data: pd.DataFrame, title: str = "热力图", 
                        output_file: str = None) -> str:
        """
        生成热力图
        
        Args:
            data: DataFrame数据
            title: 图表标题
            output_file: 输出文件路径
            
        Returns:
            图片文件路径
        """
        if output_file is None:
            output_file = f"tests/output/{title}_heatmap.png"
        
        # 确保输出目录存在
        output_dir = os.path.dirname(output_file)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        try:
            fig, ax = plt.subplots(figsize=(10, 8))
            
            # 只选择数值列
            numeric_data = data.select_dtypes(include=[np.number])
            
            # 计算相关矩阵
            corr_matrix = numeric_data.corr()
            
            # 创建热力图
            sns.heatmap(corr_matrix, annot=True, cmap='coolwarm', center=0,
                       square=True, ax=ax, fmt='.2f')
            
            # 设置标题
            ax.set_title(title, fontsize=16, fontweight='bold', pad=20)
            
            # 调整布局
            plt.tight_layout()
            
            # 保存图片
            plt.savefig(output_file, dpi=300, bbox_inches='tight')
            plt.close()
            
            print(f"热力图已生成: {output_file}")
            return output_file
            
        except Exception as e:
            print(f"生成热力图失败: {e}")
            plt.close()
            return self._generate_error_chart(output_file, f"热力图生成失败: {e}")
    
    def generate_multi_chart(self, data_dict: Dict, title: str = "综合图表", 
                           output_file: str = None) -> str:
        """
        生成多图表组合
        
        Args:
            data_dict: 数据字典，包含不同类型的数据
            title: 图表标题
            output_file: 输出文件路径
            
        Returns:
            图片文件路径
        """
        if output_file is None:
            output_file = f"tests/output/{title}_multi_chart.png"
        
        # 确保输出目录存在
        output_dir = os.path.dirname(output_file)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        try:
            fig, axes = plt.subplots(2, 2, figsize=(15, 12))
            fig.suptitle(title, fontsize=18, fontweight='bold')
            
            # 子图1：折线图
            if 'time_series' in data_dict:
                ts_data = data_dict['time_series']
                time_col = ts_data.columns[0]
                data_col = ts_data.columns[1]
                axes[0, 0].plot(ts_data[time_col], ts_data[data_col], 'b-', linewidth=2)
                axes[0, 0].set_title('时间序列趋势', fontsize=14)
                axes[0, 0].grid(True, alpha=0.3)
                axes[0, 0].tick_params(axis='x', rotation=45)
            
            # 子图2：柱状图
            if 'bar_data' in data_dict:
                bar_data = data_dict['bar_data']
                bars = axes[0, 1].bar(bar_data.keys(), bar_data.values(), 
                                     color=plt.cm.Set2(np.linspace(0, 1, len(bar_data))))
                axes[0, 1].set_title('数据对比', fontsize=14)
                axes[0, 1].grid(True, axis='y', alpha=0.3)
                
                # 添加数值标签
                for bar in bars:
                    height = bar.get_height()
                    axes[0, 1].text(bar.get_x() + bar.get_width()/2., height,
                                   f'{height:.1f}', ha='center', va='bottom')
            
            # 子图3：饼图
            if 'pie_data' in data_dict:
                pie_data = data_dict['pie_data']
                axes[1, 0].pie(pie_data.values(), labels=pie_data.keys(), autopct='%1.1f%%',
                              colors=plt.cm.Set3(np.linspace(0, 1, len(pie_data))))
                axes[1, 0].set_title('比例分布', fontsize=14)
            
            # 子图4：散点图或其他
            if 'scatter_data' in data_dict:
                scatter_data = data_dict['scatter_data']
                x_data = scatter_data.iloc[:, 0]
                y_data = scatter_data.iloc[:, 1]
                axes[1, 1].scatter(x_data, y_data, alpha=0.6, s=50)
                axes[1, 1].set_title('数据分布', fontsize=14)
                axes[1, 1].grid(True, alpha=0.3)
            else:
                # 如果没有散点数据，显示文本信息
                axes[1, 1].text(0.5, 0.5, '数据汇总\n报告生成完成', 
                               ha='center', va='center', fontsize=16,
                               transform=axes[1, 1].transAxes)
                axes[1, 1].set_title('报告状态', fontsize=14)
                axes[1, 1].axis('off')
            
            # 调整布局
            plt.tight_layout()
            
            # 保存图片
            plt.savefig(output_file, dpi=300, bbox_inches='tight')
            plt.close()
            
            print(f"综合图表已生成: {output_file}")
            return output_file
            
        except Exception as e:
            print(f"生成综合图表失败: {e}")
            plt.close()
            return self._generate_error_chart(output_file, f"综合图表生成失败: {e}")
    
    def _generate_error_chart(self, output_file: str, error_message: str) -> str:
        """生成错误提示图表"""
        try:
            fig, ax = plt.subplots(figsize=(8, 6))
            ax.text(0.5, 0.5, f'图表生成失败\n{error_message}', 
                   ha='center', va='center', fontsize=14,
                   transform=ax.transAxes, 
                   bbox=dict(boxstyle="round,pad=0.3", facecolor="lightcoral", alpha=0.5))
            ax.set_title('错误提示', fontsize=16, fontweight='bold')
            ax.axis('off')
            
            plt.tight_layout()
            plt.savefig(output_file, dpi=300, bbox_inches='tight')
            plt.close()
            
            return output_file
        except:
            return output_file


def generate_charts_from_database_data(data_file: str, output_dir: str = "tests/output"):
    """
    从数据库数据文件生成图表
    
    Args:
        data_file: 数据文件路径
        output_dir: 输出目录
    """
    print(f"开始从数据文件生成图表: {data_file}")
    
    # 确保输出目录存在
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
    
    try:
        # 读取数据文件
        with open(data_file, 'r', encoding='utf-8') as f:
            import json
            data = json.load(f)
        
        # 创建图表生成器
        generator = ChartGenerator()
        
        # 1. 生成机器状态柱状图
        if 'machine_summaries' in data:
            machine_data = data['machine_summaries']
            
            # 机器平均值柱状图
            avg_values = {item['machine_id']: item['avg_value'] for item in machine_data}
            chart1 = generator.generate_bar_chart(
                avg_values, 
                "机器平均值对比", 
                f"{output_dir}/machine_avg_values.png"
            )
            
            # 机器状态饼图
            status_count = {}
            for item in machine_data:
                status = item['status']
                status_count[status] = status_count.get(status, 0) + 1
            
            chart2 = generator.generate_pie_chart(
                status_count,
                "机器状态分布",
                f"{output_dir}/machine_status_distribution.png"
            )
        
        # 2. 生成时间序列图表
        from core.database_connector import create_database_connector, DataProcessor
        
        # 创建模拟数据处理器
        mock_config = {'host': 'localhost', 'database': 'test'}
        try:
            # 尝试创建连接器（可能失败，但我们可以生成模拟数据）
            connector = create_database_connector('mysql', mock_config)
            processor = DataProcessor(connector)
            
            # 为每台机器生成时间序列图
            machines = ["machine_001", "machine_002", "machine_003"]
            for machine in machines:
                try:
                    ts_data = processor.generate_time_series_data(machine)
                    chart_file = f"{output_dir}/{machine}_trend.png"
                    generator.generate_line_chart(ts_data, f"{machine} 数据趋势", chart_file)
                except:
                    # 如果失败，生成模拟数据
                    ts_data = _generate_mock_time_series(machine)
                    chart_file = f"{output_dir}/{machine}_trend.png"
                    generator.generate_line_chart(ts_data, f"{machine} 数据趋势", chart_file)
        
        except:
            # 如果数据库连接失败，生成模拟图表
            machines = ["machine_001", "machine_002", "machine_003"]
            for machine in machines:
                ts_data = _generate_mock_time_series(machine)
                chart_file = f"{output_dir}/{machine}_trend.png"
                generator.generate_line_chart(ts_data, f"{machine} 数据趋势", chart_file)
        
        # 3. 生成综合图表
        multi_data = {
            'time_series': _generate_mock_time_series("综合数据"),
            'bar_data': avg_values if 'machine_summaries' in data else {"A": 10, "B": 20, "C": 15},
            'pie_data': status_count if 'machine_summaries' in data else {"正常": 70, "警告": 20, "异常": 10}
        }
        
        generator.generate_multi_chart(
            multi_data,
            "系统综合分析图表",
            f"{output_dir}/comprehensive_analysis.png"
        )
        
        print("图表生成完成！")
        
    except Exception as e:
        print(f"生成图表时发生错误: {e}")


def _generate_mock_time_series(machine_id: str) -> pd.DataFrame:
    """生成模拟时间序列数据"""
    import numpy as np
    
    # 生成时间范围
    end_time = datetime.now()
    start_time = end_time - timedelta(days=7)
    time_range = pd.date_range(start=start_time, end=end_time, freq='H')
    
    # 生成模拟数据
    np.random.seed(hash(machine_id) % 2**32)
    base_value = 50
    noise = np.random.normal(0, 10, len(time_range))
    trend = np.linspace(0, 5, len(time_range))
    values = base_value + trend + noise
    values = np.clip(values, 0, 100)
    
    return pd.DataFrame({
        'time': time_range,
        machine_id: values
    })


if __name__ == "__main__":
    # 测试图表生成功能
    test_data_file = "tests/output/test_mysql_data.json"
    if os.path.exists(test_data_file):
        generate_charts_from_database_data(test_data_file)
    else:
        print("测试数据文件不存在，创建模拟图表...")
        generator = ChartGenerator()
        
        # 生成测试图表
        test_data = _generate_mock_time_series("测试机器")
        generator.generate_line_chart(test_data, "测试时间序列", "tests/output/test_line_chart.png")
        
        test_bar_data = {"服务器A": 45.2, "服务器B": 78.1, "服务器C": 62.5}
        generator.generate_bar_chart(test_bar_data, "服务器性能对比", "tests/output/test_bar_chart.png")
        
        print("测试图表生成完成！") 