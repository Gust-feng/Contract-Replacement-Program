# -*- coding: utf-8 -*-
"""
主程序入口

这是程序的主入口文件，负责启动图形界面应用程序。

使用方法：
直接运行此文件即可启动程序：
python main.py
"""

from gui_interface import 主界面

def main():
    """主函数 - 程序入口点"""
    try:
        # 创建并运行主界面
        app = 主界面()
        app.运行()
    except Exception as e:
        import traceback
        print(f"程序启动失败: {e}")
        print("详细错误信息:")
        traceback.print_exc()
        input("按回车键退出...")

if __name__ == "__main__":
    main()