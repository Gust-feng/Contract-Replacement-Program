# -*- coding: utf-8 -*-
"""
农机购销合同自动生成系统 - 主程序入口

这是程序的主入口文件，负责启动图形界面应用程序。

模块说明：
- utils.py: 工具函数模块，包含资源路径和输出目录获取函数
- database_manager.py: 数据库管理模块，负责SQLite数据库的所有操作
- word_processor.py: Word文档处理模块，负责Word模板的占位符替换
- gui_interface.py: 图形界面模块，包含所有GUI相关功能
- main.py: 主程序入口（当前文件）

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