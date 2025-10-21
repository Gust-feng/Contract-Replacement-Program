# -*- coding: utf-8 -*-
"""
工具函数模块
包含程序中使用的通用工具函数
"""

import os
import sys

def resource_path(relative_path):
    """获取资源文件的绝对路径，支持打包后的程序"""
    try:
        # PyInstaller创建临时文件夹，并将路径存储在_MEIPASS中
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    
    return os.path.join(base_path, relative_path)

def get_resource_path(relative_path):
    """获取资源文件的绝对路径，支持打包后的程序（别名函数）"""
    return resource_path(relative_path)

def get_output_dir():
    """获取输出目录路径"""
    try:
        if getattr(sys, 'frozen', False):
            # 打包后的环境
            输出目录 = os.path.join(os.path.dirname(sys.executable), "生成的合同")
        else:
            # 开发环境
            输出目录 = os.path.join(os.path.dirname(os.path.abspath(__file__)), "生成的合同")
        
        # 确保目录存在
        os.makedirs(输出目录, exist_ok=True)
        return 输出目录
    except Exception as e:
        print(f"创建输出目录失败: {e}")
        # 返回默认目录
        默认目录 = os.path.join(os.path.expanduser("~"), "Desktop", "生成的合同")
        os.makedirs(默认目录, exist_ok=True)
        return 默认目录