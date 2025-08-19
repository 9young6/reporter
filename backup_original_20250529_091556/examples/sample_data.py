#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
样例数据生成脚本

生成SQLite样例数据库，用于测试和演示目的
"""

import os
import sys
import sqlite3
import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import random

def create_sample_sqlite_db(db_path=':memory:', num_records=1000):
    """创建样例SQLite数据库"""
    print(f"创建样例SQLite数据库: {db_path}")
    
    # 创建数据库连接
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    
    # 创建遥测数据表
    cursor.execute('''
    CREATE TABLE IF NOT EXISTS telemetry_data (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        timestamp DATETIME NOT NULL,
        machine_id TEXT NOT NULL,
        telemetry_code TEXT NOT NULL,
        value REAL NOT NULL,
        status TEXT
    )
    ''')
    
    # 创建系统配置表
    cursor.execute('''
    CREATE TABLE IF NOT EXISTS system_config (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        config_key TEXT NOT NULL,
        config_value TEXT NOT NULL,
        description TEXT,
        last_updated DATETIME
    )
    ''')
    
    # 创建设备信息表
    cursor.execute('''
    CREATE TABLE IF NOT EXISTS machine_info (
        machine_id TEXT PRIMARY KEY,
        machine_name TEXT NOT NULL,
        machine_type TEXT NOT NULL,
        location TEXT,
        ip_address TEXT,
        status TEXT,
        last_updated DATETIME
    )
    ''')
    
    # 生成遥测数据
    start_date = datetime.now() - timedelta(days=30)
    machine_ids = ['SERVER001', 'SERVER002', 'SERVER003', 'SERVER004', 'SERVER005']
    telemetry_codes = ['cpu_usage', 'memory_usage', 'disk_usage', 'network_in', 'network_out', 'temperature']
    
    telemetry_data = []
    
    for i in range(num_records):
        timestamp = start_date + timedelta(minutes=random.randint(1, 43200))  # 30天内随机时间
        machine_id = random.choice(machine_ids)
        telemetry_code = random.choice(telemetry_codes)
        
        # 根据不同的遥测代码生成合理的值
        if telemetry_code == 'cpu_usage':
            value = round(random.uniform(5, 95), 2)  # 5-95%
            status = 'normal' if value < 80 else 'warning' if value < 90 else 'critical'
        elif telemetry_code == 'memory_usage':
            value = round(random.uniform(10, 90), 2)  # 10-90%
            status = 'normal' if value < 75 else 'warning' if value < 85 else 'critical'
        elif telemetry_code == 'disk_usage':
            value = round(random.uniform(20, 95), 2)  # 20-95%
            status = 'normal' if value < 80 else 'warning' if value < 90 else 'critical'
        elif telemetry_code == 'network_in':
            value = round(random.uniform(0, 100), 2)  # 0-100 MB/s
            status = 'normal'
        elif telemetry_code == 'network_out':
            value = round(random.uniform(0, 50), 2)  # 0-50 MB/s
            status = 'normal'
        elif telemetry_code == 'temperature':
            value = round(random.uniform(25, 85), 2)  # 25-85 °C
            status = 'normal' if value < 70 else 'warning' if value < 80 else 'critical'
        
        telemetry_data.append((timestamp, machine_id, telemetry_code, value, status))
    
    # 添加一些遥测数据
    cursor.executemany(
        'INSERT INTO telemetry_data (timestamp, machine_id, telemetry_code, value, status) VALUES (?, ?, ?, ?, ?)',
        telemetry_data
    )
    
    # 添加系统配置数据
    config_data = [
        ('system_name', 'Production Environment', 'System name', datetime.now()),
        ('report_interval', '15', 'Report generation interval in minutes', datetime.now()),
        ('alert_threshold', '90', 'Alert threshold percentage', datetime.now()),
        ('notification_email', 'admin@example.com', 'Notification email address', datetime.now()),
        ('data_retention_days', '90', 'Data retention period in days', datetime.now()),
        ('backup_enabled', 'true', 'Backup status', datetime.now()),
        ('log_level', 'INFO', 'Logging level', datetime.now()),
        ('api_endpoint', 'https://api.example.com/v1', 'API endpoint URL', datetime.now()),
        ('max_connections', '100', 'Maximum database connections', datetime.now()),
        ('auto_cleanup', 'true', 'Automatic data cleanup', datetime.now())
    ]
    
    cursor.executemany(
        'INSERT INTO system_config (config_key, config_value, description, last_updated) VALUES (?, ?, ?, ?)',
        config_data
    )
    
    # 添加设备信息
    machine_data = [
        ('SERVER001', 'Main Server', 'Physical', 'Data Center A', '192.168.1.101', 'active', datetime.now()),
        ('SERVER002', 'Backup Server', 'Physical', 'Data Center B', '192.168.1.102', 'active', datetime.now()),
        ('SERVER003', 'Web Server', 'Virtual', 'Cloud Zone 1', '10.0.0.103', 'active', datetime.now()),
        ('SERVER004', 'Database Server', 'Physical', 'Data Center A', '192.168.1.104', 'maintenance', datetime.now()),
        ('SERVER005', 'Application Server', 'Virtual', 'Cloud Zone 2', '10.0.0.105', 'active', datetime.now())
    ]
    
    cursor.executemany(
        'INSERT INTO machine_info (machine_id, machine_name, machine_type, location, ip_address, status, last_updated) VALUES (?, ?, ?, ?, ?, ?, ?)',
        machine_data
    )
    
    # 提交更改
    conn.commit()
    
    # 显示数据库信息
    cursor.execute("SELECT COUNT(*) FROM telemetry_data")
    telemetry_count = cursor.fetchone()[0]
    
    cursor.execute("SELECT COUNT(*) FROM system_config")
    config_count = cursor.fetchone()[0]
    
    cursor.execute("SELECT COUNT(*) FROM machine_info")
    machine_count = cursor.fetchone()[0]
    
    print(f"数据库创建完成，包含以下数据:")
    print(f"- 遥测数据: {telemetry_count} 条")
    print(f"- 系统配置: {config_count} 条")
    print(f"- 设备信息: {machine_count} 条")
    
    return conn

def create_persistent_sample_db(db_path='examples/sample_data.db'):
    """创建持久化的样例数据库"""
    # 确保目录存在
    os.makedirs(os.path.dirname(db_path), exist_ok=True)
    
    # 如果文件存在，先删除
    if os.path.exists(db_path):
        os.remove(db_path)
    
    # 创建新数据库
    conn = create_sample_sqlite_db(db_path)
    conn.close()
    
    print(f"样例数据库已创建: {db_path}")
    return db_path

def load_sample_data_to_dataframe():
    """加载样例数据到DataFrame"""
    # 创建内存数据库
    conn = create_sample_sqlite_db()
    
    # 查询数据到DataFrame
    telemetry_df = pd.read_sql("SELECT * FROM telemetry_data", conn)
    config_df = pd.read_sql("SELECT * FROM system_config", conn)
    machine_df = pd.read_sql("SELECT * FROM machine_info", conn)
    
    # 关闭连接
    conn.close()
    
    return {
        'telemetry': telemetry_df,
        'config': config_df,
        'machine': machine_df
    }

def main():
    """主函数"""
    # 创建持久化的样例数据库
    db_path = create_persistent_sample_db()
    
    # 显示一些数据示例
    conn = sqlite3.connect(db_path)
    
    # 显示遥测数据示例
    telemetry_df = pd.read_sql("SELECT * FROM telemetry_data LIMIT 5", conn)
    print("\n遥测数据示例:")
    print(telemetry_df)
    
    # 显示系统配置示例
    config_df = pd.read_sql("SELECT * FROM system_config LIMIT 5", conn)
    print("\n系统配置示例:")
    print(config_df)
    
    # 显示设备信息示例
    machine_df = pd.read_sql("SELECT * FROM machine_info", conn)
    print("\n设备信息示例:")
    print(machine_df)
    
    # 关闭连接
    conn.close()
    
    print(f"\n样例数据已准备完成，可用于测试。数据库路径: {db_path}")

if __name__ == "__main__":
    main() 