#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
遥测数据处理模块

本模块提供遥测数据的查询、处理和可视化功能，支持：
- 从MySQL/MongoDB数据库查询遥测数据
- 数据格式转换和DataFrame处理
- 遥测数据图表生成
- 统计数据计算（最大值、最小值等）
"""

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from datetime import datetime, timedelta
from typing import List, Dict, Tuple, Optional, Any
import logging
from .database_connector import DatabaseConnector
import os
import traceback

# 设置中文字体支持
plt.rcParams['font.sans-serif'] = ['SimHei', 'DejaVu Sans']
plt.rcParams['axes.unicode_minus'] = False

# 创建 logger
logger = logging.getLogger(__name__)

class TelemetryDataProcessor:
    """遥测数据处理器
    
    负责处理遥测数据的查询、转换和可视化
    """
    
    def __init__(self, db_connector: DatabaseConnector):
        """初始化遥测数据处理器
        
        Args:
            db_connector: 数据库连接器实例
        """
        self.db_connector = db_connector
        self.chart_output_dir = 'output/charts'
        os.makedirs(self.chart_output_dir, exist_ok=True)
        logger.info("遥测数据处理器初始化完成")
        
    def query_telemetry_data(self, telemetry_codes: list, machine_ids: list, 
                           start_time: str, end_time: str) -> pd.DataFrame:
        """
        查询遥测数据
        
        Args:
            telemetry_codes: 遥测数据代码列表
            machine_ids: 机器ID列表
            start_time: 开始时间
            end_time: 结束时间
            
        Returns:
            遥测数据DataFrame
        """
        try:
            logger.info(f"开始查询遥测数据: codes={telemetry_codes}, machines={machine_ids}")
            
            # 对于SQLite测试数据
            if hasattr(self.db_connector, 'db_type') and self.db_connector.db_type == 'sqlite':
                # 构造查询
                machine_id_list = "', '".join(machine_ids)
                column_list = ", ".join(telemetry_codes)
                
                query = f"""
                SELECT machine_id, timestamp, {column_list}
                FROM telemetry_data
                WHERE machine_id IN ('{machine_id_list}')
                AND timestamp BETWEEN '{start_time}' AND '{end_time}'
                ORDER BY timestamp
                """
                
                logger.debug(f"SQLite查询: {query}")
                df = self.db_connector.execute_query(query)
                
                if df.empty:
                    logger.warning("查询结果为空")
                else:
                    logger.info(f"查询成功，返回{len(df)}行数据")
                
                return df
            
            # 其他数据库类型
            else:
                all_data = []
                for machine_id in machine_ids:
                    try:
                        data = self.db_connector.get_telemetry_data(machine_id, start_time, end_time)
                        if not data.empty:
                            all_data.append(data)
                    except Exception as e:
                        logger.error(f"查询机器 {machine_id} 数据时出错: {e}")
                        logger.error(traceback.format_exc())
                
                if all_data:
                    df = pd.concat(all_data, ignore_index=True)
                    return df
                else:
                    logger.warning("没有查询到任何数据")
                    return pd.DataFrame()
        
        except Exception as e:
            logger.error(f"查询遥测数据时出错: {e}")
            logger.error(traceback.format_exc())
            return pd.DataFrame()
    
    def _query_single_telemetry(self, 
                              telemetry_code: str, 
                              start_time: datetime, 
                              end_time: datetime) -> Optional[pd.DataFrame]:
        """查询单个遥测代号的数据
        
        Args:
            telemetry_code: 遥测代号
            start_time: 开始时间
            end_time: 结束时间
            
        Returns:
            DataFrame: 包含Time和Value列的数据
        """
        try:
            if self.db_connector.db_type == 'mysql':
                return self._query_mysql_telemetry(telemetry_code, start_time, end_time)
            elif self.db_connector.db_type == 'mongodb':
                return self._query_mongodb_telemetry(telemetry_code, start_time, end_time)
            else:
                raise ValueError(f"不支持的数据库类型: {self.db_connector.db_type}")
                
        except Exception as e:
            self.logger.error(f"查询遥测代号 {telemetry_code} 数据时出错: {e}")
            return None
    
    def _query_mysql_telemetry(self, 
                             telemetry_code: str, 
                             start_time: datetime, 
                             end_time: datetime) -> Optional[pd.DataFrame]:
        """从MySQL查询遥测数据"""
        try:
            query = f"""
                SELECT Time, Value 
                FROM `{telemetry_code}` 
                WHERE Time >= %s AND Time <= %s 
                ORDER BY Time
            """
            
            result = self.db_connector.execute_query(
                query, 
                (start_time.strftime('%Y-%m-%d %H:%M:%S'), 
                 end_time.strftime('%Y-%m-%d %H:%M:%S'))
            )
            
            if result:
                df = pd.DataFrame(result, columns=['Time', 'Value'])
                df['Time'] = pd.to_datetime(df['Time'])
                df['Value'] = pd.to_numeric(df['Value'], errors='coerce')
                return df
            else:
                return pd.DataFrame(columns=['Time', 'Value'])
                
        except Exception as e:
            self.logger.error(f"MySQL查询遥测数据出错: {e}")
            return None
    
    def _query_mongodb_telemetry(self, 
                                telemetry_code: str, 
                                start_time: datetime, 
                                end_time: datetime) -> Optional[pd.DataFrame]:
        """从MongoDB查询遥测数据"""
        try:
            collection = self.db_connector.get_collection(telemetry_code)
            
            query = {
                'Time': {
                    '$gte': start_time,
                    '$lte': end_time
                }
            }
            
            cursor = collection.find(query).sort('Time', 1)
            data = list(cursor)
            
            if data:
                df = pd.DataFrame(data)
                df['Time'] = pd.to_datetime(df['Time'])
                df['Value'] = pd.to_numeric(df['Value'], errors='coerce')
                return df[['Time', 'Value']]
            else:
                return pd.DataFrame(columns=['Time', 'Value'])
                
        except Exception as e:
            self.logger.error(f"MongoDB查询遥测数据出错: {e}")
            return None
    
    def generate_telemetry_chart(self, 
                               telemetry_data: pd.DataFrame, 
                               title: str = "遥测数据趋势图",
                               output_path: str = None,
                               subplot_rows: int = None,
                               subplot_cols: int = None) -> str:
        """生成遥测数据图表
        
        Args:
            telemetry_data: 遥测数据DataFrame
            title: 图表标题
            output_path: 输出文件路径
            subplot_rows: 子图行数
            subplot_cols: 子图列数
            
        Returns:
            str: 生成的图表文件路径
        """
        try:
            if telemetry_data.empty:
                self.logger.warning("遥测数据为空，无法生成图表")
                return None
            
            # 获取遥测代号列表（排除时间列）
            telemetry_codes = [col for col in telemetry_data.columns if col != 'Time']
            num_codes = len(telemetry_codes)
            
            if num_codes == 0:
                self.logger.warning("没有遥测数据列，无法生成图表")
                return None
            
            # 计算子图布局
            if subplot_rows is None or subplot_cols is None:
                subplot_rows, subplot_cols = self._calculate_subplot_layout(num_codes)
            
            # 创建图表
            fig, axes = plt.subplots(subplot_rows, subplot_cols, 
                                   figsize=(15, 4 * subplot_rows))
            fig.suptitle(title, fontsize=16, fontweight='bold')
            
            # 如果只有一个子图，确保axes是数组格式
            if num_codes == 1:
                axes = [axes]
            elif subplot_rows == 1 or subplot_cols == 1:
                axes = axes.flatten()
            else:
                axes = axes.flatten()
            
            # 绘制每个遥测代号的数据
            for i, code in enumerate(telemetry_codes):
                ax = axes[i]
                
                # 过滤有效数据
                valid_data = telemetry_data[telemetry_data[code].notna()]
                
                if not valid_data.empty:
                    ax.plot(valid_data.index, valid_data[code], 
                           linewidth=1.5, label=code, marker='o', markersize=2)
                    
                    ax.set_title(f'{code} 趋势', fontsize=12)
                    ax.set_xlabel('时间', fontsize=10)
                    ax.set_ylabel('数值', fontsize=10)
                    ax.grid(True, alpha=0.3)
                    
                    # 格式化x轴时间显示
                    ax.xaxis.set_major_formatter(mdates.DateFormatter('%H:%M'))
                    ax.xaxis.set_major_locator(mdates.HourLocator(interval=2))
                    plt.setp(ax.xaxis.get_majorticklabels(), rotation=45)
                else:
                    ax.text(0.5, 0.5, f'{code}\n无数据', 
                           ha='center', va='center', transform=ax.transAxes,
                           fontsize=12)
                    ax.set_title(f'{code} 趋势', fontsize=12)
            
            # 隐藏多余的子图
            for i in range(num_codes, len(axes)):
                axes[i].set_visible(False)
            
            plt.tight_layout()
            
            # 保存图表
            if output_path is None:
                output_path = f"telemetry_chart_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png"
            
            plt.savefig(output_path, dpi=300, bbox_inches='tight')
            plt.close()
            
            self.logger.info(f"遥测数据图表已生成: {output_path}")
            return output_path
            
        except Exception as e:
            self.logger.error(f"生成遥测数据图表时出错: {e}")
            return None
    
    def _calculate_subplot_layout(self, num_plots: int) -> Tuple[int, int]:
        """计算子图布局"""
        if num_plots <= 2:
            return 1, num_plots
        elif num_plots <= 4:
            return 2, 2
        elif num_plots <= 6:
            return 2, 3
        elif num_plots <= 9:
            return 3, 3
        else:
            cols = 4
            rows = (num_plots + cols - 1) // cols
            return rows, cols
    
    def calculate_telemetry_statistics(self, 
                                     telemetry_codes: List[str], 
                                     start_time: datetime, 
                                     end_time: datetime) -> pd.DataFrame:
        """计算遥测数据统计信息
        
        Args:
            telemetry_codes: 遥测代号列表
            start_time: 开始时间
            end_time: 结束时间
            
        Returns:
            DataFrame: 包含各遥测代号统计信息的DataFrame
        """
        try:
            stats_data = []
            
            for code in telemetry_codes:
                data = self._query_single_telemetry(code, start_time, end_time)
                
                if data is not None and not data.empty:
                    values = data['Value'].dropna()
                    
                    if not values.empty:
                        stats = {
                            '遥测代号': code,
                            '数据点数': len(values),
                            '最大值': values.max(),
                            '最小值': values.min(),
                            '平均值': values.mean(),
                            '标准差': values.std(),
                            '最新值': values.iloc[-1] if len(values) > 0 else np.nan
                        }
                    else:
                        stats = {
                            '遥测代号': code,
                            '数据点数': 0,
                            '最大值': np.nan,
                            '最小值': np.nan,
                            '平均值': np.nan,
                            '标准差': np.nan,
                            '最新值': np.nan
                        }
                else:
                    stats = {
                        '遥测代号': code,
                        '数据点数': 0,
                        '最大值': np.nan,
                        '最小值': np.nan,
                        '平均值': np.nan,
                        '标准差': np.nan,
                        '最新值': np.nan
                    }
                
                stats_data.append(stats)
            
            return pd.DataFrame(stats_data)
            
        except Exception as e:
            self.logger.error(f"计算遥测数据统计信息时出错: {e}")
            return pd.DataFrame()
    
    def query_direct_table_data(self, query: str, params=None) -> pd.DataFrame:
        """
        通过SQL直接查询表格数据
        
        Args:
            query: SQL查询语句
            params: 查询参数
            
        Returns:
            查询结果的DataFrame
        """
        try:
            logger.info(f"开始直接查询: {query}")
            df = self.db_connector.execute_query(query)
            
            if df.empty:
                logger.warning("查询结果为空")
            else:
                logger.info(f"查询成功，返回{len(df)}行数据")
            
            return df
        except Exception as e:
            logger.error(f"查询表格数据时出错: {e}")
            logger.error(traceback.format_exc())
            # 返回空DataFrame，避免程序崩溃
            return pd.DataFrame() 