"""
数据库连接器模块
支持MySQL、Oracle、MongoDB等数据库的连接和数据获取
"""

import pandas as pd
import json
import os
from datetime import datetime, timedelta
from typing import Dict, List, Optional, Union
import logging

# 创建 logger
logger = logging.getLogger(__name__)

class DatabaseConnector:
    """
    数据库连接器基类
    提供通用的数据库连接和查询接口
    """
    
    def __init__(self, connection_config: Dict):
        """
        初始化数据库连接器
        
        Args:
            connection_config: 数据库连接配置
        """
        self.connection_config = connection_config
        self.connection = None
        self.is_connected = False
        
    def connect(self):
        """连接数据库"""
        raise NotImplementedError("子类必须实现connect方法")
    
    def disconnect(self):
        """断开数据库连接"""
        raise NotImplementedError("子类必须实现disconnect方法")
    
    def execute_query(self, query: str) -> pd.DataFrame:
        """执行查询并返回DataFrame"""
        raise NotImplementedError("子类必须实现execute_query方法")
    
    def get_telemetry_data(self, machine_id: str, start_time: str, end_time: str) -> pd.DataFrame:
        """获取遥测数据"""
        raise NotImplementedError("子类必须实现get_telemetry_data方法")


class MySQLConnector(DatabaseConnector):
    """MySQL数据库连接器"""
    
    def __init__(self, connection_config: Dict):
        super().__init__(connection_config)
        self.host = connection_config.get('host', 'localhost')
        self.port = connection_config.get('port', 3306)
        self.username = connection_config.get('username', 'root')
        self.password = connection_config.get('password', '')
        self.database = connection_config.get('database', '')
        self.db_type = 'mysql'
        
    def connect(self):
        """连接MySQL数据库"""
        try:
            import pymysql
            self.connection = pymysql.connect(
                host=self.host,
                port=self.port,
                user=self.username,
                password=self.password,
                database=self.database,
                charset='utf8mb4'
            )
            self.is_connected = True
            logger.info(f"成功连接到MySQL数据库: {self.host}:{self.port}/{self.database}")
            return True
        except ImportError:
            logger.error("请安装pymysql库: pip install pymysql")
            return False
        except Exception as e:
            logger.error(f"连接MySQL数据库失败: {e}")
            return False
    
    def disconnect(self):
        """断开MySQL连接"""
        if self.connection:
            self.connection.close()
            self.is_connected = False
            logger.info("已断开MySQL数据库连接")
    
    def execute_query(self, query: str, params=None) -> pd.DataFrame:
        """执行MySQL查询"""
        if not self.is_connected:
            if not self.connect():
                return pd.DataFrame()
        
        try:
            if params:
                df = pd.read_sql(query, self.connection, params=params)
            else:
                df = pd.read_sql(query, self.connection)
            return df
        except Exception as e:
            logger.error(f"执行查询失败: {e}")
            return pd.DataFrame()
    
    def get_telemetry_data(self, machine_id: str, start_time: str, end_time: str) -> pd.DataFrame:
        """获取遥测数据"""
        query = f"""
        SELECT * FROM telemetry_data 
        WHERE machine_id = %s 
        AND timestamp BETWEEN %s AND %s
        ORDER BY timestamp
        """
        return self.execute_query(query, params=[machine_id, start_time, end_time])


class OracleConnector(DatabaseConnector):
    """Oracle数据库连接器"""
    
    def __init__(self, connection_config: Dict):
        super().__init__(connection_config)
        self.host = connection_config.get('host', 'localhost')
        self.port = connection_config.get('port', 1521)
        self.service_name = connection_config.get('service_name', 'XE')
        self.username = connection_config.get('username', 'system')
        self.password = connection_config.get('password', '')
        self.db_type = 'oracle'  # 添加数据库类型属性
        
    def connect(self):
        """连接Oracle数据库"""
        try:
            import cx_Oracle
            dsn = cx_Oracle.makedsn(self.host, self.port, service_name=self.service_name)
            self.connection = cx_Oracle.connect(
                user=self.username,
                password=self.password,
                dsn=dsn
            )
            print(f"成功连接到Oracle数据库: {self.host}:{self.port}/{self.service_name}")
        except ImportError:
            print("请安装cx_Oracle库: pip install cx_Oracle")
            raise
        except Exception as e:
            print(f"连接Oracle数据库失败: {e}")
            raise
    
    def disconnect(self):
        """断开Oracle连接"""
        if self.connection:
            self.connection.close()
            print("已断开Oracle数据库连接")
    
    def execute_query(self, query: str) -> pd.DataFrame:
        """执行Oracle查询"""
        if not self.connection:
            self.connect()
        
        try:
            df = pd.read_sql(query, self.connection)
            return df
        except Exception as e:
            print(f"执行查询失败: {e}")
            raise
    
    def get_telemetry_data(self, machine_id: str, start_time: str, end_time: str) -> pd.DataFrame:
        """获取遥测数据"""
        query = f"""
        SELECT "Time", "value" 
        FROM {machine_id}_telemetry 
        WHERE "Time" BETWEEN TO_DATE('{start_time}', 'YYYY-MM-DD HH24:MI:SS') 
            AND TO_DATE('{end_time}', 'YYYY-MM-DD HH24:MI:SS')
        ORDER BY "Time"
        """
        return self.execute_query(query)


class MongoDBConnector(DatabaseConnector):
    """
    MongoDB数据库连接器
    
    提供与MongoDB数据库的连接和操作功能
    """
    
    def __init__(self, connection_config: Dict):
        super().__init__(connection_config)
        self.host = connection_config.get('host', 'localhost')
        self.port = connection_config.get('port', 27017)
        self.database = connection_config.get('database', 'telemetry')
        self.username = connection_config.get('username', None)
        self.password = connection_config.get('password', None)
        self.client = None
        self.db = None
        self.db_type = 'mongodb'
    
    def connect(self):
        """建立MongoDB连接"""
        try:
            from pymongo import MongoClient
            
            if self.username and self.password:
                connection_string = f"mongodb://{self.username}:{self.password}@{self.host}:{self.port}/{self.database}"
            else:
                connection_string = f"mongodb://{self.host}:{self.port}"
                
            self.client = MongoClient(connection_string)
            self.db = self.client[self.database]
            
            # 测试连接
            self.client.admin.command('ping')
            self.is_connected = True
            logger.info(f"成功连接到MongoDB数据库: {self.host}:{self.port}/{self.database}")
            return True
            
        except Exception as e:
            logger.error(f"MongoDB连接失败: {e}")
            return False
    
    def disconnect(self):
        """关闭MongoDB连接"""
        if self.client:
            self.client.close()
            self.is_connected = False
            logger.info("已断开MongoDB数据库连接")
    
    def execute_query(self, collection_name: str, filter_dict: Dict = None) -> pd.DataFrame:
        """
        执行MongoDB查询
        
        Args:
            collection_name: 集合名称
            filter_dict: 查询过滤条件
            
        Returns:
            查询结果的DataFrame
        """
        try:
            if not self.is_connected:
                if not self.connect():
                    return pd.DataFrame()
            
            collection = self.db[collection_name]
            
            if filter_dict is None:
                filter_dict = {}
            
            # 执行查询
            cursor = collection.find(filter_dict)
            
            # 转换为DataFrame
            data = list(cursor)
            if data:
                df = pd.DataFrame(data)
                # 删除MongoDB的_id字段
                if '_id' in df.columns:
                    df = df.drop('_id', axis=1)
                return df
            else:
                return pd.DataFrame()
            
        except Exception as e:
            logger.error(f"MongoDB查询执行失败: {e}")
            return pd.DataFrame()
    
    def get_telemetry_data(self, machine_id: str, start_time: str, end_time: str) -> pd.DataFrame:
        """
        获取指定时间范围内的遥测数据
        
        Args:
            machine_id: 机器ID
            start_time: 开始时间
            end_time: 结束时间
            
        Returns:
            遥测数据DataFrame
        """
        filter_dict = {
            'machine_id': machine_id,
            'timestamp': {
                '$gte': start_time,
                '$lte': end_time
            }
        }
        return self.execute_query('telemetry_data', filter_dict)


class SQLiteConnector(DatabaseConnector):
    """
    SQLite数据库连接器
    
    提供与SQLite数据库的连接和操作功能，主要用于测试和开发
    """
    
    def __init__(self, connection_config: Dict):
        super().__init__(connection_config)
        self.db_type = 'sqlite'
    
    def connect(self):
        """建立SQLite连接"""
        try:
            import sqlite3
            
            # 获取数据库路径，默认为内存数据库
            db_path = self.connection_config.get('database', ':memory:')
            self.connection = sqlite3.connect(db_path)
            self.is_connected = True
            
            # 创建示例表（用于测试）
            self._create_sample_tables()
            logger.info(f"成功连接到SQLite数据库: {db_path}")
            return True
            
        except Exception as e:
            logger.error(f"SQLite连接失败: {e}")
            return False
    
    def disconnect(self):
        """关闭SQLite连接"""
        if self.connection:
            self.connection.close()
            self.is_connected = False
            logger.info("已断开SQLite数据库连接")
    
    def execute_query(self, query: str, params=None) -> pd.DataFrame:
        """
        执行SQL查询
        
        Args:
            query: SQL查询语句
            params: SQL参数，可以是list或dict
            
        Returns:
            查询结果的DataFrame
        """
        try:
            if not self.is_connected:
                logger.info("数据库未连接，尝试建立连接")
                if not self.connect():
                    logger.error("数据库连接失败")
                    return pd.DataFrame()
            
            logger.debug(f"执行SQLite查询: {query}")
            
            if params:
                logger.debug(f"查询参数: {params}")
                df = pd.read_sql_query(query, self.connection, params=params)
            else:
                df = pd.read_sql_query(query, self.connection)
            
            if df.empty:
                logger.warning("查询结果为空DataFrame")
            else:
                logger.info(f"查询成功，返回{len(df)}行数据")
            
            return df
            
        except Exception as e:
            logger.error(f"SQLite查询执行失败: {e}")
            import traceback
            logger.error(traceback.format_exc())
            return pd.DataFrame()
    
    def get_telemetry_data(self, machine_id: str, start_time: str, end_time: str) -> pd.DataFrame:
        """
        获取指定时间范围内的遥测数据
        
        Args:
            machine_id: 机器ID
            start_time: 开始时间
            end_time: 结束时间
            
        Returns:
            遥测数据DataFrame
        """
        query = """
        SELECT * FROM telemetry_data 
        WHERE machine_id = ? 
        AND timestamp BETWEEN ? AND ?
        ORDER BY timestamp
        """
        
        return self.execute_query(query, params=[machine_id, start_time, end_time])
    
    def _create_sample_tables(self):
        """创建示例表用于测试"""
        try:
            cursor = self.connection.cursor()
            
            # 创建遥测数据表
            cursor.execute('''
            CREATE TABLE IF NOT EXISTS telemetry_data (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                machine_id TEXT NOT NULL,
                timestamp TEXT NOT NULL,
                cpu_usage REAL,
                memory_usage REAL,
                disk_usage REAL,
                network_io REAL,
                temperature REAL
            )
            ''')
            
            # 检查是否已有数据
            cursor.execute("SELECT COUNT(*) FROM telemetry_data")
            count = cursor.fetchone()[0]
            
            # 只有在没有数据时才插入示例数据
            if count == 0:
                # 插入示例数据
                sample_data = [
                    ('SERVER001', '2024-05-01 10:00:00', 45.2, 67.8, 23.4, 123.5, 42.1),
                    ('SERVER001', '2024-05-01 10:05:00', 47.1, 68.2, 23.6, 125.2, 42.3),
                    ('SERVER001', '2024-05-01 10:10:00', 44.8, 67.5, 23.2, 121.8, 41.9),
                    ('SERVER002', '2024-05-01 10:00:00', 52.3, 72.1, 34.5, 234.6, 38.7),
                    ('SERVER002', '2024-05-01 10:05:00', 53.7, 73.2, 35.1, 237.2, 39.1),
                    ('SERVER002', '2024-05-01 10:10:00', 51.9, 71.8, 34.2, 232.4, 38.5),
                ]
                
                cursor.executemany('''
                INSERT INTO telemetry_data 
                (machine_id, timestamp, cpu_usage, memory_usage, disk_usage, network_io, temperature)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                ''', sample_data)
                
                self.connection.commit()
                logger.info(f"已创建示例数据 ({len(sample_data)} 行)")
            
        except Exception as e:
            logger.error(f"创建示例表失败: {e}")


class DataProcessor:
    """
    数据处理器
    负责处理从数据库获取的数据，并生成报告所需的格式
    """
    
    def __init__(self, connector: DatabaseConnector):
        """
        初始化数据处理器
        
        Args:
            connector: 数据库连接器实例
        """
        self.connector = connector
    
    def get_machine_list(self) -> List[str]:
        """获取机器列表"""
        # 这里简化处理，实际应该从数据库中查询
        return ["machine_001", "machine_002", "machine_003"]
    
    def get_telemetry_summary(self, machine_id: str, days: int = 7) -> Dict:
        """
        获取遥测数据汇总
        
        Args:
            machine_id: 机器ID
            days: 查询天数
            
        Returns:
            遥测数据汇总字典
        """
        end_time = datetime.now()
        start_time = end_time - timedelta(days=days)
        
        start_str = start_time.strftime('%Y-%m-%d %H:%M:%S')
        end_str = end_time.strftime('%Y-%m-%d %H:%M:%S')
        
        try:
            df = self.connector.get_telemetry_data(machine_id, start_str, end_str)
            
            if df.empty:
                return {
                    "machine_id": machine_id,
                    "status": "无数据",
                    "avg_value": 0,
                    "max_value": 0,
                    "min_value": 0,
                    "data_points": 0
                }
            
            # 确保value列是数值类型
            df['value'] = pd.to_numeric(df['value'], errors='coerce')
            df = df.dropna(subset=['value'])
            
            summary = {
                "machine_id": machine_id,
                "status": "正常" if not df.empty else "异常",
                "avg_value": round(df['value'].mean(), 2) if not df.empty else 0,
                "max_value": round(df['value'].max(), 2) if not df.empty else 0,
                "min_value": round(df['value'].min(), 2) if not df.empty else 0,
                "data_points": len(df)
            }
            
            return summary
            
        except Exception as e:
            print(f"获取机器 {machine_id} 数据失败: {e}")
            return {
                "machine_id": machine_id,
                "status": "连接失败",
                "avg_value": 0,
                "max_value": 0,
                "min_value": 0,
                "data_points": 0
            }
    
    def get_all_machines_summary(self, days: int = 7) -> List[Dict]:
        """获取所有机器的数据汇总"""
        machines = self.get_machine_list()
        summaries = []
        
        for machine_id in machines:
            summary = self.get_telemetry_summary(machine_id, days)
            summaries.append(summary)
        
        return summaries
    
    def generate_time_series_data(self, machine_id: str, days: int = 7) -> pd.DataFrame:
        """
        生成时间序列数据，用于图表绘制
        
        Args:
            machine_id: 机器ID
            days: 查询天数
            
        Returns:
            时间序列DataFrame
        """
        end_time = datetime.now()
        start_time = end_time - timedelta(days=days)
        
        start_str = start_time.strftime('%Y-%m-%d %H:%M:%S')
        end_str = end_time.strftime('%Y-%m-%d %H:%M:%S')
        
        try:
            df = self.connector.get_telemetry_data(machine_id, start_str, end_str)
            
            if df.empty:
                # 生成模拟数据
                return self._generate_mock_data(machine_id, start_time, end_time)
            
            # 确保时间列是datetime类型
            df['Time'] = pd.to_datetime(df['Time'])
            df['value'] = pd.to_numeric(df['value'], errors='coerce')
            df = df.dropna()
            
            # 重命名列以适配图表需求
            df = df.rename(columns={'Time': 'time', 'value': machine_id})
            
            return df
            
        except Exception as e:
            print(f"生成时间序列数据失败: {e}")
            return self._generate_mock_data(machine_id, start_time, end_time)
    
    def _generate_mock_data(self, machine_id: str, start_time: datetime, end_time: datetime) -> pd.DataFrame:
        """生成模拟数据"""
        import numpy as np
        
        # 生成时间序列
        time_range = pd.date_range(start=start_time, end=end_time, freq='H')
        
        # 生成模拟值
        np.random.seed(hash(machine_id) % 2**32)  # 使用机器ID作为随机种子
        base_value = 50
        noise = np.random.normal(0, 10, len(time_range))
        trend = np.linspace(0, 5, len(time_range))
        values = base_value + trend + noise
        
        # 确保值在合理范围内
        values = np.clip(values, 0, 100)
        
        df = pd.DataFrame({
            'time': time_range,
            machine_id: values
        })
        
        return df
    
    def export_report_data(self, output_file: str):
        """导出报告数据"""
        print(f"开始导出报告数据到: {output_file}")
        
        # 获取所有机器的汇总数据
        machine_summaries = self.get_all_machines_summary()
        
        # 准备报告数据
        report_data = {
            "report_title": "系统遥测数据分析报告",
            "author_name": "数据分析团队",
            "report_date": datetime.now().strftime('%Y年%m月%d日'),
            "version": "v1.0",
            "total_machines": len(machine_summaries),
            "report_period": "最近7天",
            "machine_summaries": machine_summaries
        }
        
        # 添加时间序列数据文件名（用于图表）
        chart_files = {}
        for machine in self.get_machine_list():
            chart_files[f"{machine}_chart"] = f"{machine}_trend.png"
        
        report_data.update(chart_files)
        
        # 保存数据
        output_dir = os.path.dirname(output_file)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        with open(output_file, 'w', encoding='utf-8') as f:
            json.dump(report_data, f, ensure_ascii=False, indent=2)
        
        print(f"报告数据已导出到: {output_file}")
        return report_data


def create_database_connector(db_type: str, connection_config: Dict) -> DatabaseConnector:
    """
    创建数据库连接器的工厂函数
    
    Args:
        db_type: 数据库类型 ('mysql', 'oracle', 'mongodb', 'sqlite')
        connection_config: 连接配置
        
    Returns:
        数据库连接器实例
    """
    db_type = db_type.lower()
    
    if db_type == 'mysql':
        return MySQLConnector(connection_config)
    elif db_type == 'oracle':
        return OracleConnector(connection_config)
    elif db_type == 'mongodb':
        return MongoDBConnector(connection_config)
    elif db_type == 'sqlite':
        return SQLiteConnector(connection_config)
    else:
        raise ValueError(f"不支持的数据库类型: {db_type}")


def test_database_connection():
    """测试数据库连接功能"""
    print("测试数据库连接功能...")
    
    # 使用SQLite进行测试
    sqlite_config = {
        'database': ':memory:'
    }
    
    try:
        print("测试 SQLite 连接器...")
        connector = create_database_connector('sqlite', sqlite_config)
        
        if connector.connect():
            print("SQLite连接成功")
            
            # 执行简单查询
            query = "SELECT * FROM telemetry_data LIMIT 3"
            df = connector.execute_query(query)
            print(f"查询结果: {len(df)} 行")
            if not df.empty:
                print(df.head())
            
            # 断开连接
            connector.disconnect()
            print("SQLite连接测试完成")
            return True
        else:
            print("SQLite连接失败")
            return False
    except Exception as e:
        print(f"测试过程中出错: {e}")
        import traceback
        traceback.print_exc()
        return False


if __name__ == "__main__":
    # 设置日志级别
    logging.basicConfig(level=logging.INFO)
    test_database_connection() 