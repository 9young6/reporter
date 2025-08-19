#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
主测试脚本

运行所有测试：
1. 核心功能测试 (test_core.py)
2. 全面功能测试 (test_all_features.py)
3. 示例功能测试 (test_examples.py)
"""

import os
import sys
import subprocess
import time
import argparse

def run_test_script(script_name):
    """运行测试脚本并返回是否成功"""
    print(f"\n🧪 运行测试脚本: {script_name}")
    print("=" * 80)
    
    # 检查脚本是否存在
    if not os.path.exists(script_name):
        print(f"❌ 测试脚本不存在: {script_name}")
        return False
    
    try:
        # 运行测试脚本
        result = subprocess.run([sys.executable, script_name], check=False)
        
        # 检查返回码
        if result.returncode == 0:
            print(f"✅ {script_name} 测试通过!")
            return True
        else:
            print(f"❌ {script_name} 测试失败!")
            return False
    except Exception as e:
        print(f"❌ 运行 {script_name} 时出错: {e}")
        return False

def main():
    """主函数"""
    # 解析命令行参数
    parser = argparse.ArgumentParser(description='运行项目测试')
    parser.add_argument('--core', action='store_true', help='只运行核心测试')
    parser.add_argument('--all', action='store_true', help='只运行全面功能测试')
    parser.add_argument('--examples', action='store_true', help='只运行示例测试')
    args = parser.parse_args()
    
    # 如果没有指定任何选项，则运行所有测试
    run_all = not (args.core or args.all or args.examples)
    
    # 测试脚本列表
    test_scripts = []
    
    if args.core or run_all:
        test_scripts.append('test_core.py')
    
    if args.all or run_all:
        if os.path.exists('test_all_features.py'):
            test_scripts.append('test_all_features.py')
        else:
            print("⚠️ 警告: test_all_features.py 不存在，跳过全面功能测试")
    
    if args.examples or run_all:
        test_scripts.append('test_examples.py')
    
    # 显示测试开始信息
    print("🚀 开始运行项目测试")
    print("=" * 80)
    
    # 记录开始时间
    start_time = time.time()
    
    # 运行测试脚本
    results = {}
    for script in test_scripts:
        results[script] = run_test_script(script)
    
    # 计算测试耗时
    elapsed_time = time.time() - start_time
    
    # 显示测试结果汇总
    print("\n📋 测试结果汇总")
    print("=" * 80)
    
    all_passed = True
    for script, passed in results.items():
        status = "✅ 通过" if passed else "❌ 失败"
        print(f"{script}: {status}")
        if not passed:
            all_passed = False
    
    print("\n⏱️ 测试耗时: {:.2f} 秒".format(elapsed_time))
    
    # 显示测试结束信息
    print("\n" + "=" * 80)
    if all_passed:
        print("🎉 所有测试通过!")
        sys.exit(0)
    else:
        print("❌ 部分测试失败!")
        sys.exit(1)

if __name__ == "__main__":
    main() 