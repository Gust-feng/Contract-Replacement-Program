# -*- coding: utf-8 -*-
"""
图形用户界面模块
包含主界面类和所有GUI相关功能
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import os
import sys
import sqlite3
import datetime
import subprocess
import win32print
import win32api
from database_manager import 数据库管理器
from word_processor import Word文档处理器
from address_manager import 地址管理器
from utils import get_resource_path, get_output_dir

class 主界面:
    def __init__(self):
        """初始化主界面"""
        self.root = tk.Tk()
        self.root.title("农机购销合同自动生成系统")
        self.root.geometry("1400x900")
        self.root.resizable(True, True)
        
        # 设置样式
        style = ttk.Style()
        style.theme_use('clam')
        
        # 初始化组件
        self.数据库管理器 = 数据库管理器()
        self.word_processor = Word文档处理器()
        self.地址管理器 = 地址管理器()
        
        # 初始化变量
        self.当前编辑产品ID = None
        self.当前文档路径 = None
        
        # 创建界面
        self.创建界面()
        
        # 初始化数据
        self.刷新历史记录()
        # 延迟初始化产品系列显示，确保界面完全加载
        self.root.after(200, self.切换产品系列)
        
        # 设置默认打印机
        self.刷新打印机列表()
        上次打印机 = self.获取上次打印机()
        if 上次打印机 and 上次打印机 in [self.打印机选择.cget('values')[i] for i in range(len(self.打印机选择.cget('values')))]:
            self.打印机选择.set(上次打印机)
        
        # 绑定打印机选择变化事件
        self.打印机选择.bind('<<ComboboxSelected>>', self.保存打印机选择)
    
    def 创建界面(self):
        """创建主界面"""
        # 创建主框架
        main_frame = ttk.Frame(self.root)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # 创建选项卡
        notebook = ttk.Notebook(main_frame)
        notebook.pack(fill=tk.BOTH, expand=True)
        
        # 文档生成选项卡
        self.文档生成框架 = ttk.Frame(notebook)
        notebook.add(self.文档生成框架, text="文档生成")
        
        # 数据管理选项卡
        self.数据管理框架 = ttk.Frame(notebook)
        notebook.add(self.数据管理框架, text="数据管理")
        
        # 创建各个界面
        self.创建文档生成界面()
        self.创建数据管理界面()
        
        # 初始化界面数据
        self.刷新文档生成界面县级列表()
        self.刷新所有地址界面()
    
    def 创建文档生成界面(self):
        """创建文档生成界面"""
        # 主容器
        main_container = ttk.Frame(self.文档生成框架)
        main_container.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # 左侧表单区域
        left_frame = ttk.Frame(main_container)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))
        
        # 右侧历史记录区域
        right_frame = ttk.Frame(main_container)
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=False, padx=(5, 0))
        right_frame.config(width=300)
        
        # === 左侧表单区域 ===
        
        # 基本信息组
        basic_group = ttk.LabelFrame(left_frame, text="基本信息", padding=10)
        basic_group.pack(fill=tk.X, pady=(0, 10))
        
        # 第一行：合同类型和购机者
        row1 = ttk.Frame(basic_group)
        row1.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(row1, text="合同类型:").pack(side=tk.LEFT)
        self.合同类型 = ttk.Combobox(row1, values=["耕地机", "碾米机", "2寸汽油机水泵"], state="readonly", width=12)
        self.合同类型.pack(side=tk.LEFT, padx=(5, 20))
        self.合同类型.bind('<<ComboboxSelected>>', self.合同类型变化)
        
        ttk.Label(row1, text="购机者:").pack(side=tk.LEFT)
        self.购机者 = ttk.Entry(row1, width=20)
        self.购机者.pack(side=tk.LEFT, padx=(5, 0))
        
        # 第二行：联系电话
        row2 = ttk.Frame(basic_group)
        row2.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(row2, text="联系电话:").pack(side=tk.LEFT)
        self.联系电话 = ttk.Entry(row2, width=15)
        self.联系电话.pack(side=tk.LEFT, padx=(5, 0))
        
        # 第三行：地址选择+填写
        row2_5 = ttk.Frame(basic_group)
        row2_5.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(row2_5, text="地址:").pack(side=tk.LEFT)
        
        # 县级选择
        self.县级 = ttk.Combobox(row2_5, state="readonly", width=8)
        self.县级.pack(side=tk.LEFT, padx=(5, 5))
        self.县级.bind('<<ComboboxSelected>>', self.县级变化)
        
        # 镇/乡选择
        self.镇乡 = ttk.Combobox(row2_5, state="readonly", width=8)
        self.镇乡.pack(side=tk.LEFT, padx=(0, 5))
        self.镇乡.bind('<<ComboboxSelected>>', lambda e: self.更新完整地址())
        
        # 详细地址填写
        self.详细地址 = ttk.Entry(row2_5, width=20)
        self.详细地址.pack(side=tk.LEFT, padx=(0, 0))
        self.详细地址.bind('<KeyRelease>', lambda e: self.更新完整地址())
        
        # 隐藏的完整地址字段（用于兼容现有代码）
        self.地址 = ttk.Entry(row2_5, width=0)
        self.地址.pack_forget()  # 隐藏但保留引用
        
        # 产品信息组
        product_group = ttk.LabelFrame(left_frame, text="产品信息", padding=10)
        product_group.pack(fill=tk.X, pady=(0, 10))
        
        # 第一行：生产企业和产品型号
        row3 = ttk.Frame(product_group)
        row3.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(row3, text="生产企业:").pack(side=tk.LEFT)
        self.生产企业 = ttk.Combobox(row3, state="readonly", width=15)
        self.生产企业.pack(side=tk.LEFT, padx=(5, 20))
        self.生产企业.bind('<<ComboboxSelected>>', self.生产企业变化)
        
        ttk.Label(row3, text="产品型号:").pack(side=tk.LEFT)
        self.产品型号 = ttk.Combobox(row3, state="readonly", width=20)
        self.产品型号.pack(side=tk.LEFT, padx=(5, 0))
        self.产品型号.bind('<<ComboboxSelected>>', self.产品型号变化)
        
        # 第二行：单价、数量、总价
        row4 = ttk.Frame(product_group)
        row4.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(row4, text="单价:").pack(side=tk.LEFT)
        self.单价 = ttk.Entry(row4, width=12)
        self.单价.pack(side=tk.LEFT, padx=(5, 10))
        self.单价.bind('<KeyRelease>', self.计算总价)
        
        ttk.Label(row4, text="数量:").pack(side=tk.LEFT)
        self.数量 = ttk.Entry(row4, width=8)
        self.数量.pack(side=tk.LEFT, padx=(5, 10))
        self.数量.insert(0, "1")  # 设置默认值为1
        self.数量.bind('<KeyRelease>', self.计算总价)
        
        ttk.Label(row4, text="总价:").pack(side=tk.LEFT)
        self.总价 = ttk.Entry(row4, width=15, state="readonly")
        self.总价.pack(side=tk.LEFT, padx=(5, 0))
        
        # 编号信息组
        number_group = ttk.LabelFrame(left_frame, text="编号信息", padding=10)
        number_group.pack(fill=tk.X, pady=(0, 10))
        
        row5 = ttk.Frame(number_group)
        row5.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(row5, text="出厂编号:").pack(side=tk.LEFT)
        self.出厂编号 = ttk.Entry(row5, width=20)
        self.出厂编号.pack(side=tk.LEFT, padx=(5, 20))
        
        ttk.Label(row5, text="发动机编号:").pack(side=tk.LEFT)
        self.发动机编号 = ttk.Entry(row5, width=20)
        self.发动机编号.pack(side=tk.LEFT, padx=(5, 0))
        
        # 合同信息组
        contract_group = ttk.LabelFrame(left_frame, text="合同信息", padding=10)
        contract_group.pack(fill=tk.X, pady=(0, 10))
        
        # 合同日期
        row6 = ttk.Frame(contract_group)
        row6.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(row6, text="合同日期:").pack(side=tk.LEFT)
        self.年 = ttk.Entry(row6, width=6)
        self.年.pack(side=tk.LEFT, padx=(5, 2))
        ttk.Label(row6, text="年").pack(side=tk.LEFT)
        
        self.月 = ttk.Entry(row6, width=4)
        self.月.pack(side=tk.LEFT, padx=(5, 2))
        ttk.Label(row6, text="月").pack(side=tk.LEFT)
        
        self.日 = ttk.Entry(row6, width=4)
        self.日.pack(side=tk.LEFT, padx=(5, 2))
        ttk.Label(row6, text="日").pack(side=tk.LEFT, padx=(0, 20))
        
        ttk.Label(row6, text="付款金额:").pack(side=tk.LEFT)
        self.付款金额 = ttk.Entry(row6, width=15)
        self.付款金额.pack(side=tk.LEFT, padx=(5, 0))
        
        # 设置默认日期为当前日期
        现在时间 = datetime.datetime.now()
        self.年.insert(0, 现在时间.strftime("%Y"))
        self.月.insert(0, 现在时间.strftime("%m"))
        self.日.insert(0, 现在时间.strftime("%d"))
        
        # 操作按钮组
        button_group = ttk.LabelFrame(left_frame, text="操作", padding=10)
        button_group.pack(fill=tk.X, pady=(0, 10))
        
        button_frame = ttk.Frame(button_group)
        button_frame.pack(fill=tk.X)
        
        ttk.Button(button_frame, text="生成合同文档", command=self.生成文档).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(button_frame, text="清空表单", command=self.清空表单).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(button_frame, text="打开文件夹", command=self.打开输出文件夹).pack(side=tk.LEFT)
        
        # === 右侧历史记录区域 ===
        history_group = ttk.LabelFrame(right_frame, text="最近生成的合同", padding=5)
        history_group.pack(fill=tk.BOTH, expand=True)
        
        # 历史记录列表
        history_frame = ttk.Frame(history_group)
        history_frame.pack(fill=tk.BOTH, expand=True)
        
        # 创建Treeview
        columns = ('时间', '购机者', '产品型号')
        self.历史记录列表 = ttk.Treeview(history_frame, columns=columns, show='headings', height=15)
        
        # 设置列标题和宽度
        self.历史记录列表.heading('时间', text='时间')
        self.历史记录列表.heading('购机者', text='购机者')
        self.历史记录列表.heading('产品型号', text='产品型号')
        
        self.历史记录列表.column('时间', width=80, anchor='center')
        self.历史记录列表.column('购机者', width=80, anchor='center')
        self.历史记录列表.column('产品型号', width=100, anchor='center')
        
        # 绑定单击和双击事件
        self.历史记录列表.bind('<Button-1>', self.单击选择文档)
        self.历史记录列表.bind('<Double-1>', self.双击打开文档)
        
        # 滚动条
        history_scrollbar = ttk.Scrollbar(history_frame, orient=tk.VERTICAL, command=self.历史记录列表.yview)
        self.历史记录列表.configure(yscrollcommand=history_scrollbar.set)
        
        self.历史记录列表.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        history_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 提示信息
        tip_label = ttk.Label(history_group, text="单击选择文档，双击打开文档", font=('Arial', 8), foreground='gray')
        tip_label.pack(pady=(5, 0))
        
        # === 底部打印功能区域 ===
        print_group = ttk.LabelFrame(left_frame, text="打印功能", padding=10)
        print_group.pack(fill=tk.X, pady=(0, 5))
        
        # 当前文档信息
        doc_info_frame = ttk.Frame(print_group)
        doc_info_frame.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(doc_info_frame, text="当前文档:").pack(side=tk.LEFT)
        self.当前文档标签 = ttk.Label(doc_info_frame, text="未选择文档", foreground="gray")
        self.当前文档标签.pack(side=tk.LEFT, padx=(5, 0))
        
        # 打印机选择和操作
        print_control_frame = ttk.Frame(print_group)
        print_control_frame.pack(fill=tk.X)
        
        ttk.Label(print_control_frame, text="打印机:").pack(side=tk.LEFT)
        self.打印机选择 = ttk.Combobox(print_control_frame, state="readonly", width=20)
        self.打印机选择.pack(side=tk.LEFT, padx=(5, 10))
        
        ttk.Button(print_control_frame, text="刷新", command=self.刷新打印机列表, width=6).pack(side=tk.LEFT, padx=(0, 10))
        
        ttk.Label(print_control_frame, text="份数:").pack(side=tk.LEFT)
        self.打印份数 = ttk.Entry(print_control_frame, width=5)
        self.打印份数.pack(side=tk.LEFT, padx=(5, 10))
        self.打印份数.insert(0, "1")
        
        # 移除打印方式选择，默认使用单面打印
        
        ttk.Button(print_control_frame, text="直接打印", command=self.直接打印).pack(side=tk.LEFT, padx=(0, 5))
    
    def 创建数据管理界面(self):
        """创建数据管理界面"""
        # 创建数据管理选项卡
        data_notebook = ttk.Notebook(self.数据管理框架)
        data_notebook.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # 产品管理选项卡
        self.产品管理框架 = ttk.Frame(data_notebook)
        data_notebook.add(self.产品管理框架, text="产品管理")
        
        # 地址管理选项卡
        self.地址管理框架 = ttk.Frame(data_notebook)
        data_notebook.add(self.地址管理框架, text="地址管理")
        
        # 创建各个管理界面
        self.创建产品管理界面()
        self.创建地址管理界面()
    
    def 创建产品管理界面(self):
        """创建产品管理界面"""
        # 主容器
        main_container = ttk.Frame(self.产品管理框架)
        main_container.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # 上方表单区域
        form_frame = ttk.LabelFrame(main_container, text="产品信息管理", padding=10)
        form_frame.pack(fill=tk.X, pady=(0, 10))
        
        # 表单行1
        form_row1 = ttk.Frame(form_frame)
        form_row1.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(form_row1, text="产品类型:").pack(side=tk.LEFT)
        self.管理产品类型 = ttk.Combobox(form_row1, values=["耕地机", "碾米机", "2寸汽油机水泵"], state="readonly", width=12)
        self.管理产品类型.pack(side=tk.LEFT, padx=(5, 20))
        
        ttk.Label(form_row1, text="生产企业:").pack(side=tk.LEFT)
        self.管理生产企业 = ttk.Entry(form_row1, width=15)
        self.管理生产企业.pack(side=tk.LEFT, padx=(5, 20))
        
        ttk.Label(form_row1, text="产品型号:").pack(side=tk.LEFT)
        self.管理产品型号 = ttk.Entry(form_row1, width=20)
        self.管理产品型号.pack(side=tk.LEFT, padx=(5, 20))
        
        ttk.Label(form_row1, text="单价:").pack(side=tk.LEFT)
        self.管理单价 = ttk.Entry(form_row1, width=12)
        self.管理单价.pack(side=tk.LEFT, padx=(5, 0))
        
        # 操作按钮行
        button_row = ttk.Frame(form_frame)
        button_row.pack(fill=tk.X, pady=(5, 0))
        
        ttk.Button(button_row, text="添加", command=self.添加产品).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(button_row, text="修改", command=self.修改产品).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(button_row, text="删除", command=self.删除产品).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(button_row, text="取消编辑", command=self.取消编辑).pack(side=tk.LEFT, padx=(0, 20))
        ttk.Button(button_row, text="导出数据", command=self.导出产品数据).pack(side=tk.LEFT)
        
        # 产品类型选择区域
        type_frame = ttk.LabelFrame(main_container, text="产品系列", padding=10)
        type_frame.pack(fill=tk.X, pady=(0, 10))
        
        type_row = ttk.Frame(type_frame)
        type_row.pack(fill=tk.X)
        
        ttk.Label(type_row, text="选择产品系列:").pack(side=tk.LEFT)
        self.当前产品系列 = ttk.Combobox(type_row, values=["耕地机", "碾米机", "2寸汽油机水泵"], state="readonly", width=20)
        self.当前产品系列.pack(side=tk.LEFT, padx=(5, 0))
        self.当前产品系列.set("耕地机")  # 默认选择耕地机
        self.当前产品系列.bind('<<ComboboxSelected>>', self.切换产品系列)
        
        # 产品列表区域
        list_frame = ttk.LabelFrame(main_container, text="产品列表", padding=5)
        list_frame.pack(fill=tk.BOTH, expand=True)
        
        # 创建产品列表
        list_container = ttk.Frame(list_frame)
        list_container.pack(fill=tk.BOTH, expand=True)
        
        # 产品列表
        columns = ('产品类型', '生产企业', '产品型号', '单价')
        self.产品列表 = ttk.Treeview(list_container, columns=columns, show='headings')
        
        # 设置列标题和宽度
        self.产品列表.heading('产品类型', text='产品类型')
        self.产品列表.heading('生产企业', text='生产企业')
        self.产品列表.heading('产品型号', text='产品型号')
        self.产品列表.heading('单价', text='单价')
        
        self.产品列表.column('产品类型', width=120, anchor='center')
        self.产品列表.column('生产企业', width=180, anchor='center')
        self.产品列表.column('产品型号', width=200, anchor='center')
        self.产品列表.column('单价', width=120, anchor='center')
        
        # 绑定双击编辑事件
        self.产品列表.bind('<Double-1>', self.双击编辑产品)
        
        # 滚动条
        list_scrollbar = ttk.Scrollbar(list_container, orient=tk.VERTICAL, command=self.产品列表.yview)
        self.产品列表.configure(yscrollcommand=list_scrollbar.set)
        
        self.产品列表.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        list_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 状态栏
        status_frame = ttk.Frame(list_frame)
        status_frame.pack(fill=tk.X, pady=(5, 0))
        
        self.操作状态标签 = ttk.Label(status_frame, text="", foreground="blue")
        self.操作状态标签.pack(side=tk.LEFT)
        
        self.统计标签 = ttk.Label(status_frame, text="")
        self.统计标签.pack(side=tk.RIGHT)
        
        # 初始化显示耕地机系列的产品
        self.root.after(200, self.切换产品系列)
    
    def 创建地址管理界面(self):
        """创建地址管理界面"""
        # 主容器
        main_container = ttk.Frame(self.地址管理框架)
        main_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # 左侧：县级管理
        left_frame = ttk.LabelFrame(main_container, text="县级管理", padding=10)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))
        
        # 县级操作区域
        county_ops_frame = ttk.Frame(left_frame)
        county_ops_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Label(county_ops_frame, text="县级名称:").grid(row=0, column=0, sticky=tk.W, pady=2)
        self.县级名称输入 = ttk.Entry(county_ops_frame, width=20)
        self.县级名称输入.grid(row=0, column=1, padx=(5, 10), pady=2, sticky=tk.W)
        
        county_btn_frame = ttk.Frame(county_ops_frame)
        county_btn_frame.grid(row=1, column=0, columnspan=2, pady=(10, 0), sticky=tk.W)
        
        ttk.Button(county_btn_frame, text="添加县级", command=self.添加县级).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(county_btn_frame, text="删除选中", command=self.删除县级).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(county_btn_frame, text="刷新列表", command=self.刷新所有地址界面).pack(side=tk.LEFT)
        
        # 县级列表
        county_list_frame = ttk.LabelFrame(left_frame, text="县级列表", padding=5)
        county_list_frame.pack(fill=tk.BOTH, expand=True, pady=(10, 0))
        
        county_container = ttk.Frame(county_list_frame)
        county_container.pack(fill=tk.BOTH, expand=True)
        
        self.县级列表 = tk.Listbox(county_container, selectmode=tk.SINGLE)
        county_scrollbar = ttk.Scrollbar(county_container, orient=tk.VERTICAL, command=self.县级列表.yview)
        self.县级列表.configure(yscrollcommand=county_scrollbar.set)
        
        self.县级列表.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        county_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 绑定县级选择事件
        self.县级列表.bind('<<ListboxSelect>>', self.县级选择变化)
        
        # 右侧：镇乡管理
        right_frame = ttk.LabelFrame(main_container, text="镇乡管理", padding=10)
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(5, 0))
        
        # 镇乡操作区域
        town_ops_frame = ttk.Frame(right_frame)
        town_ops_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Label(town_ops_frame, text="当前县级:").grid(row=0, column=0, sticky=tk.W, pady=2)
        self.当前选择县级标签 = ttk.Label(town_ops_frame, text="未选择", foreground="gray")
        self.当前选择县级标签.grid(row=0, column=1, padx=(5, 0), pady=2, sticky=tk.W)
        
        ttk.Label(town_ops_frame, text="镇乡名称:").grid(row=1, column=0, sticky=tk.W, pady=2)
        self.镇乡名称输入 = ttk.Entry(town_ops_frame, width=20)
        self.镇乡名称输入.grid(row=1, column=1, padx=(5, 10), pady=2, sticky=tk.W)
        
        town_btn_frame = ttk.Frame(town_ops_frame)
        town_btn_frame.grid(row=2, column=0, columnspan=2, pady=(10, 0), sticky=tk.W)
        
        ttk.Button(town_btn_frame, text="添加镇乡", command=self.添加镇乡).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(town_btn_frame, text="删除选中", command=self.删除镇乡).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(town_btn_frame, text="刷新列表", command=self.刷新镇乡列表).pack(side=tk.LEFT)
        
        # 镇乡列表
        town_list_frame = ttk.LabelFrame(right_frame, text="镇乡列表", padding=5)
        town_list_frame.pack(fill=tk.BOTH, expand=True, pady=(10, 0))
        
        town_container = ttk.Frame(town_list_frame)
        town_container.pack(fill=tk.BOTH, expand=True)
        
        self.镇乡列表 = tk.Listbox(town_container, selectmode=tk.SINGLE)
        town_scrollbar = ttk.Scrollbar(town_container, orient=tk.VERTICAL, command=self.镇乡列表.yview)
        self.镇乡列表.configure(yscrollcommand=town_scrollbar.set)
        
        self.镇乡列表.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        town_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 绑定镇乡选择事件
        self.镇乡列表.bind('<<ListboxSelect>>', self.镇乡选择变化)
        
        # 底部状态栏和操作按钮
        bottom_frame = ttk.Frame(main_container)
        bottom_frame.pack(fill=tk.X, pady=(10, 0))
        
        # 状态标签
        self.地址管理状态标签 = ttk.Label(bottom_frame, text="就绪", foreground="blue")
        self.地址管理状态标签.pack(side=tk.LEFT)
        
        # 移除数据操作按钮（根据用户要求）
        
        # 初始化列表
        self.刷新所有地址界面()
    

    
    def 初始化状态标签(self):
        """初始化状态标签"""
        # 清空操作状态标签
        if hasattr(self, '操作状态标签'):
            self.操作状态标签.config(text="")
        
        # 清空统计标签
        if hasattr(self, '统计标签'):
            self.统计标签.config(text="")
        
        # 重置当前文档标签
        if hasattr(self, '当前文档标签'):
            self.当前文档标签.config(text="未选择文档", foreground="gray")
        
        # 重置打印份数
        if hasattr(self, '打印份数'):
            self.打印份数.delete(0, tk.END)
            self.打印份数.insert(0, "1")
    
    def 刷新历史记录(self):
        """刷新历史记录列表"""
        # 清空现有记录
        for item in self.历史记录列表.get_children():
            self.历史记录列表.delete(item)
        
        try:
            输出目录 = get_output_dir()
            if not os.path.exists(输出目录):
                return
            
            # 获取所有.docx文件
            文档文件 = []
            for 文件名 in os.listdir(输出目录):
                if 文件名.endswith('.docx') and not 文件名.startswith('~$'):
                    文件路径 = os.path.join(输出目录, 文件名)
                    修改时间 = os.path.getmtime(文件路径)
                    文档文件.append((文件路径, 修改时间, 文件名))
            
            # 按修改时间降序排序
            文档文件.sort(key=lambda x: x[1], reverse=True)
            
            # 同步数据库，删除不存在的文件记录
            for 文件路径, _, _ in 文档文件:
                if not os.path.exists(文件路径):
                    self.数据库管理器.删除合同记录(文件路径)
            
            # 显示最近的文档
            for 文件路径, 修改时间, 文件名 in 文档文件[:20]:  # 只显示最近20个
                try:
                    # 尝试从数据库获取信息
                    购机者, 产品型号 = self.数据库管理器.根据文档路径获取合同信息(文件路径)
                    
                    # 如果数据库中没有，尝试从文件名解析
                    if not 购机者 or not 产品型号:
                        # 文件名格式通常是：时间戳_购机者_产品型号.docx
                        name_parts = 文件名.replace('.docx', '').split('_')
                        if len(name_parts) >= 3:
                            购机者 = name_parts[1] if not 购机者 else 购机者
                            产品型号 = name_parts[2] if not 产品型号 else 产品型号
                        else:
                            购机者 = 购机者 or "未知"
                            产品型号 = 产品型号 or "未知"
                    
                    # 格式化时间
                    时间字符串 = datetime.datetime.fromtimestamp(修改时间).strftime("%m-%d %H:%M")
                    
                    # 插入到列表中，同时保存完整文件路径
                    item = self.历史记录列表.insert("", tk.END, values=(时间字符串, 购机者, 产品型号, 文件路径))
                    
                except Exception as e:
                    print(f"处理文件 {文件名} 时出错: {e}")
                    continue
                    
        except Exception as e:
            print(f"刷新历史记录失败: {e}")
    
    def 单击选择文档(self, event):
        """单击历史记录项选择文档作为打印文档"""
        selection = self.历史记录列表.selection()
        if selection:
            item = selection[0]
            values = self.历史记录列表.item(item, "values")
            if len(values) > 3:
                文档路径 = values[3]
                if os.path.exists(文档路径):
                    # 选择文档作为打印文档
                    self.当前文档路径 = 文档路径
                    文档名称 = os.path.basename(文档路径)
                    self.当前文档标签.config(text=文档名称, foreground="black")
                    self.更新打印区域文档信息(文档路径)
                else:
                    messagebox.showwarning("警告", "文档文件不存在")
                    # 刷新历史记录
                    self.刷新历史记录()
    
    def 双击打开文档(self, event):
        """双击历史记录项打开文档"""
        selection = self.历史记录列表.selection()
        if selection:
            item = selection[0]
            values = self.历史记录列表.item(item, "values")
            if len(values) > 3:
                文档路径 = values[3]
                if os.path.exists(文档路径):
                    try:
                        # 直接打开文档
                        os.startfile(文档路径)
                    except Exception as e:
                        messagebox.showerror("错误", f"无法打开文档: {e}")
                else:
                    messagebox.showwarning("警告", "文档文件不存在")
                    # 刷新历史记录
                    self.刷新历史记录()
    
    def 合同类型变化(self, event=None):
        """合同类型变化时更新生产企业列表"""
        合同类型 = self.合同类型.get()
        if 合同类型:
            # 获取该类型的生产企业
            生产企业列表 = self.数据库管理器.根据类型获取生产企业(合同类型)
            self.生产企业['values'] = 生产企业列表
            
            # 清空产品型号和单价
            self.生产企业.set('')
            self.产品型号['values'] = []
            self.产品型号.set('')
            self.单价.delete(0, tk.END)
            
            # 根据合同类型处理出厂编号
            self.出厂编号.delete(0, tk.END)
            if '碾米机' in 合同类型:
                self.出厂编号.insert(0, 'ysjd')
    
    def 生产企业变化(self, event=None):
        """生产企业变化时更新产品型号列表"""
        生产企业 = self.生产企业.get()
        合同类型 = self.合同类型.get()
        
        if 生产企业 and 合同类型:
            # 获取该企业的产品型号
            产品信息列表 = self.数据库管理器.根据企业获取产品型号(生产企业, 合同类型)
            产品型号列表 = [info[0] for info in 产品信息列表]
            self.产品型号['values'] = 产品型号列表
            
            # 清空产品型号和单价
            self.产品型号.set('')
            self.单价.delete(0, tk.END)
    
    def 产品型号变化(self, event=None):
        """产品型号变化时自动填充单价"""
        生产企业 = self.生产企业.get()
        产品型号 = self.产品型号.get()
        
        if 生产企业 and 产品型号:
            单价 = self.数据库管理器.获取产品单价(生产企业, 产品型号)
            self.单价.delete(0, tk.END)
            self.单价.insert(0, str(单价))
            
            # 自动计算总价
            self.计算总价()
    
    def 县级变化(self, event=None):
        """县级选择变化时更新镇/乡列表"""
        县级 = self.县级.get()
        
        # 根据县级更新镇/乡选项（使用地址管理器）
        if 县级:
            镇乡列表 = self.地址管理器.获取县级镇乡(县级)
            self.镇乡['values'] = 镇乡列表
            self.镇乡.set('')  # 清空当前选择
        else:
            self.镇乡['values'] = []
            self.镇乡.set('')
        
        # 更新完整地址
        self.更新完整地址()
    
    def 刷新文档生成界面县级列表(self):
        """刷新文档生成界面的县级列表"""
        if hasattr(self, '县级'):
            县级列表 = self.地址管理器.获取所有县级()
            self.县级['values'] = 县级列表
    
    def 更新完整地址(self):
        """根据选择的县级、镇乡和详细地址组合完整地址"""
        县级 = self.县级.get()
        镇乡 = self.镇乡.get()
        详细地址 = self.详细地址.get().strip()
        
        # 组合完整地址
        完整地址_parts = []
        if 县级:
            完整地址_parts.append(县级)
        if 镇乡:
            完整地址_parts.append(镇乡)
        if 详细地址:
            完整地址_parts.append(详细地址)
        
        完整地址 = ''.join(完整地址_parts)
        
        # 更新隐藏的地址字段
        self.地址.delete(0, tk.END)
        self.地址.insert(0, 完整地址)
    
    def 计算总价(self, event=None):
        """计算总价"""
        try:
            单价 = float(self.单价.get() or 0)
            数量 = int(self.数量.get() or 0)
            总价 = 单价 * 数量
            
            self.总价.config(state="normal")
            self.总价.delete(0, tk.END)
            self.总价.insert(0, f"{总价:.2f}")
            self.总价.config(state="readonly")
            
            # 同步到付款金额
            self.付款金额.delete(0, tk.END)
            self.付款金额.insert(0, f"{总价:.2f}")
            
        except ValueError:
            self.总价.config(state="normal")
            self.总价.delete(0, tk.END)
            self.总价.config(state="readonly")
    
    def 生成文档(self, 静默模式=False):
        """生成合同文档"""
        try:
            # 收集表单数据
            表单数据 = {
                '合同类型': self.合同类型.get(),
                '乙方购机者': self.购机者.get().strip(),
                '联系电话': self.联系电话.get().strip(),
                '地址': self.地址.get().strip(),
                '生产企业': self.生产企业.get(),
                '产品型号': self.产品型号.get(),
                '单价': self.单价.get().strip(),
                '数量': self.数量.get().strip(),
                '出厂编号': self.出厂编号.get().strip(),
                '发动机编号': self.发动机编号.get().strip(),
                '年': self.年.get().strip(),
                '月': self.月.get().strip(),
                '日': self.日.get().strip(),
                '付款金额': self.付款金额.get().strip()
            }
            
            # 处理数字字段，为空时使用默认值
            try:
                单价 = float(表单数据['单价']) if 表单数据['单价'] else 0.0
                数量 = int(表单数据['数量']) if 表单数据['数量'] else 1
                付款金额 = float(表单数据['付款金额']) if 表单数据['付款金额'] else 单价 * 数量
            except ValueError:
                单价 = 0.0
                数量 = 1
                付款金额 = 0.0
            
            # 收集替换数据
            替换数据 = {
                '{{乙方（购机者）}}': 表单数据['购机者'] or ' ',
                '{{联系电话}}': 表单数据['联系电话'] or ' ',
                '{{地址}}': 表单数据['地址'] or ' ',
                '{{生产企业}}': 表单数据['生产企业'] or ' ',
                '{{产品型号}}': 表单数据['产品型号'] or ' ',
                '{{单价}}': f"{单价:.2f}",
                '{{数量}}': str(数量),
                '{{总价}}': f"{单价 * 数量:.2f}",
                '{{出厂编号}}': 表单数据['出厂编号'] or ' ',
                '{{发动机号}}': 表单数据['发动机编号'] or ' ',
                '{{年}}': 表单数据['年'] or datetime.datetime.now().strftime("%Y"),
                '{{月}}': 表单数据['月'] or datetime.datetime.now().strftime("%m"),
                '{{日}}': 表单数据['日'] or datetime.datetime.now().strftime("%d"),
                '{{付款金额}}': f"{付款金额:.2f}"
            }
            
            # 生成输出文件名
            时间戳 = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            购机者名称 = 表单数据['购机者'] or '客户'
            产品型号名称 = 表单数据['产品型号'] or '产品'
            输出文件名 = f"{时间戳}_{购机者名称}_{产品型号名称}.docx"
            输出路径 = os.path.join(get_output_dir(), 输出文件名)
            
            # 调用Word处理器生成文档
            合同类型 = 表单数据['合同类型'] or '耕地机'  # 默认合同类型
            self.word_processor.替换占位符(合同类型, 替换数据, 输出路径)
            
            # 保存合同记录到数据库
            合同数据 = {
                '合同类型': 合同类型,
                '乙方购机者': 购机者名称,
                '联系电话': 表单数据['联系电话'] or '',
                '地址': 表单数据['地址'] or '',
                '生产企业': 表单数据['生产企业'] or '',
                '产品型号': 产品型号名称,
                '单价': 单价,
                '数量': 数量,
                '总价': 单价 * 数量,
                '出厂编号': 表单数据['出厂编号'] or '',
                '发动机编号': 表单数据['发动机编号'] or '',
                '合同年': 表单数据['年'] or datetime.datetime.now().strftime("%Y"),
                '合同月': 表单数据['月'] or datetime.datetime.now().strftime("%m"),
                '合同日': 表单数据['日'] or datetime.datetime.now().strftime("%d"),
                '付款金额': 付款金额,
                '文档路径': 输出路径
            }
            
            self.数据库管理器.保存合同记录(合同数据)
            
            # 刷新历史记录
            self.刷新历史记录()
            
            # 选中新生成的文档（这会自动更新当前文档路径）
            self.选中最新文档(输出路径)
            
            # 显示成功信息（静默模式下不显示）
            if not 静默模式:
                messagebox.showinfo("成功", f"合同文档生成成功！\n保存位置: {输出路径}")
                
                # 在状态栏显示成功信息，5秒后自动清除
                if hasattr(self, '操作状态标签'):
                    self.操作状态标签.config(text="文档生成成功", foreground="green")
                    self.root.after(5000, lambda: self.操作状态标签.config(text=""))
            
        except Exception as e:
            messagebox.showerror("错误", f"生成文档失败: {str(e)}")
            # 清除状态栏信息
            if hasattr(self, '操作状态标签'):
                self.操作状态标签.config(text="")
    
    def 清空表单(self):
        """清空所有表单字段"""
        # 清空基本信息
        self.合同类型.set('')
        self.购机者.delete(0, tk.END)
        self.联系电话.delete(0, tk.END)
        
        # 清空地址相关字段
        self.县级.set('')
        self.镇乡.set('')
        self.详细地址.delete(0, tk.END)
        self.地址.delete(0, tk.END)  # 清空隐藏的完整地址字段
        
        # 清空产品信息
        self.生产企业.set('')
        self.产品型号.set('')
        self.单价.delete(0, tk.END)
        self.数量.delete(0, tk.END)
        self.数量.insert(0, "1")  # 重新设置默认值为1
        self.总价.config(state="normal")
        self.总价.delete(0, tk.END)
        self.总价.config(state="readonly")
        
        # 清空编号信息
        self.出厂编号.delete(0, tk.END)
        self.发动机编号.delete(0, tk.END)
        
        # 重置日期为当前日期
        现在时间 = datetime.datetime.now()
        self.年.delete(0, tk.END)
        self.年.insert(0, 现在时间.strftime("%Y"))
        self.月.delete(0, tk.END)
        self.月.insert(0, 现在时间.strftime("%m"))
        self.日.delete(0, tk.END)
        self.日.insert(0, 现在时间.strftime("%d"))
        
        # 清空付款金额
        self.付款金额.delete(0, tk.END)
        
        # 统一清理所有状态标签
        self.初始化状态标签()
    
    def 打开输出文件夹(self):
        """打开输出文件夹"""
        try:
            输出目录 = get_output_dir()
            if os.path.exists(输出目录):
                os.startfile(输出目录)
            else:
                messagebox.showwarning("提示", "输出文件夹不存在，将为您创建")
                os.makedirs(输出目录, exist_ok=True)
                os.startfile(输出目录)
        except Exception as e:
            messagebox.showerror("错误", f"无法打开文件夹: {e}")
    
    def 选中最新文档(self, 文档路径):
        """在历史记录中选中指定的文档并更新当前文档路径"""
        try:
            # 遍历历史记录列表，找到匹配的文档
            for item in self.历史记录列表.get_children():
                values = self.历史记录列表.item(item, "values")
                if len(values) > 3 and values[3] == 文档路径:
                    # 选中该项
                    self.历史记录列表.selection_set(item)
                    self.历史记录列表.focus(item)
                    # 滚动到该项
                    self.历史记录列表.see(item)
                    # 更新当前文档路径，确保选择的文档和打印的文档一致
                    self.当前文档路径 = 文档路径
                    文档名称 = os.path.basename(文档路径)
                    self.当前文档标签.config(text=文档名称, foreground="black")
                    break
        except Exception as e:
            print(f"选中文档时出错: {e}")
    
    def 获取配置文件路径(self):
        """获取配置文件路径"""
        try:
            if getattr(sys, 'frozen', False):
                # 打包后的环境
                配置目录 = os.path.dirname(sys.executable)
            else:
                # 开发环境
                配置目录 = os.path.dirname(os.path.abspath(__file__))
            
            配置文件路径 = os.path.join(配置目录, 'printer_config.txt')
            return 配置文件路径
        except Exception as e:
            print(f"获取配置文件路径失败: {e}")
            return None
    
    def 获取上次打印机(self):
        """获取上次使用的打印机"""
        try:
            配置文件路径 = self.获取配置文件路径()
            if 配置文件路径 and os.path.exists(配置文件路径):
                with open(配置文件路径, 'r', encoding='utf-8') as f:
                    return f.read().strip()
        except Exception as e:
            print(f"读取打印机配置失败: {e}")
        return None
    
    def 保存打印机选择(self, event=None):
        """保存当前选择的打印机"""
        try:
            配置文件路径 = self.获取配置文件路径()
            if 配置文件路径:
                选择的打印机 = self.打印机选择.get()
                with open(配置文件路径, 'w', encoding='utf-8') as f:
                    f.write(选择的打印机)
        except Exception as e:
            print(f"保存打印机配置失败: {e}")
    
    def 刷新打印机列表(self):
        """刷新打印机列表"""
        try:
            打印机列表 = [printer[2] for printer in win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS)]
            self.打印机选择['values'] = 打印机列表
            
            # 如果没有选择打印机，设置默认打印机
            if not self.打印机选择.get() and 打印机列表:
                try:
                    默认打印机 = win32print.GetDefaultPrinter()
                    if 默认打印机 in 打印机列表:
                        self.打印机选择.set(默认打印机)
                    else:
                        self.打印机选择.set(打印机列表[0])
                except:
                    self.打印机选择.set(打印机列表[0])
                    
        except Exception as e:
            print(f"刷新打印机列表失败: {e}")
            messagebox.showerror("错误", f"获取打印机列表失败: {e}")
    
    def 更新打印区域文档信息(self, 文档路径):
        """更新打印区域的文档信息"""
        if 文档路径 and os.path.exists(文档路径):
            文档名称 = os.path.basename(文档路径)
            self.当前文档标签.config(text=文档名称, foreground="black")
        else:
            self.当前文档标签.config(text="未选择文档", foreground="gray")
    
    def 执行打印(self, 文档路径, 打印机名称=None, 份数=1):
        """执行单面打印操作"""
        try:
            if not os.path.exists(文档路径):
                messagebox.showerror("错误", "文档文件不存在")
                return False
            
            # 使用系统默认方式进行单面打印
            if 打印机名称:
                for i in range(份数):
                    win32api.ShellExecute(0, "print", 文档路径, f'/d:"{打印机名称}"', ".", 0)
            else:
                for i in range(份数):
                    win32api.ShellExecute(0, "print", 文档路径, None, ".", 0)
            
            messagebox.showinfo("成功", f"文档已发送到打印机，共 {份数} 份")
            return True
            
        except Exception as e:
            messagebox.showerror("错误", f"打印失败: {e}")
            return False
    

    

    
    def 直接打印(self):
        """直接打印当前文档，如果没有选择文档则自动生成"""
        # 如果没有选择文档，自动生成文档
        if not self.当前文档路径:
            # 先生成文档
            try:
                self.生成文档(静默模式=True)  # 静默模式，不显示成功提示
                if not self.当前文档路径:  # 如果生成失败
                    return
            except Exception as e:
                messagebox.showerror("错误", f"生成文档失败: {str(e)}")
                return
        
        try:
            份数 = int(self.打印份数.get() or 1)
            if 份数 <= 0:
                messagebox.showerror("错误", "打印份数必须大于0")
                return
        except ValueError:
            messagebox.showerror("错误", "打印份数必须是有效数字")
            return
        
        打印机名称 = self.打印机选择.get()
        # 执行单面打印
        self.执行打印(self.当前文档路径, 打印机名称, 份数)
    

    
    # === 数据管理相关方法 ===
    
    def 添加产品(self):
        """添加产品到数据库"""
        if self.当前编辑产品ID:
            messagebox.showwarning("警告", "当前正在编辑产品，请先完成编辑或取消编辑")
            return
            
        产品类型 = self.管理产品类型.get()
        生产企业 = self.管理生产企业.get().strip()
        产品型号 = self.管理产品型号.get().strip()
        单价 = self.管理单价.get().strip()
        
        if not all([产品类型, 生产企业, 产品型号, 单价]):
            messagebox.showerror("错误", "请填写所有字段")
            return
        
        try:
            单价 = float(单价)
            if 单价 <= 0:
                messagebox.showerror("错误", "单价必须大于0")
                return
                
            self.数据库管理器.添加产品(产品类型, 生产企业, 产品型号, 单价)
            
            messagebox.showinfo("成功", "产品添加成功")
            self.切换产品系列()  # 刷新当前系列的产品列表
            self.清空管理表单()
            self.操作状态标签.config(text="产品添加成功", foreground="green")
            # 3秒后清理状态并强制刷新界面
            self.root.after(3000, lambda: (self.操作状态标签.config(text=""), self.root.update_idletasks()))
        except ValueError:
            messagebox.showerror("错误", "单价必须是有效数字")
        except sqlite3.IntegrityError:
            messagebox.showerror("错误", "该生产企业和产品型号组合已存在")
        except Exception as e:
            messagebox.showerror("错误", f"添加失败: {str(e)}")
    
    def 修改产品(self):
        """修改产品信息"""
        if self.当前编辑产品ID:
            # 保存修改
            产品类型 = self.管理产品类型.get()
            生产企业 = self.管理生产企业.get().strip()
            产品型号 = self.管理产品型号.get().strip()
            单价 = self.管理单价.get().strip()
            
            if not all([产品类型, 生产企业, 产品型号, 单价]):
                messagebox.showerror("错误", "请填写所有字段")
                return
            
            try:
                单价 = float(单价)
                if 单价 <= 0:
                    messagebox.showerror("错误", "单价必须大于0")
                    return
                    
                self.数据库管理器.修改产品(self.当前编辑产品ID, 产品类型, 生产企业, 产品型号, 单价)
                    
                messagebox.showinfo("成功", "产品修改成功")
                self.当前编辑产品ID = None
                self.切换产品系列()  # 刷新当前系列的产品列表
                self.清空管理表单()
                self.操作状态标签.config(text="产品修改成功", foreground="green")
                # 3秒后清理状态并强制刷新界面
                self.root.after(3000, lambda: (self.操作状态标签.config(text=""), self.root.update_idletasks()))
            except ValueError:
                messagebox.showerror("错误", "单价必须是有效数字")
            except Exception as e:
                messagebox.showerror("错误", f"修改失败: {str(e)}")
        else:
            # 开始编辑
            selection = self.产品列表.selection()
            if not selection:
                messagebox.showwarning("警告", "请选择要修改的产品")
                return
            
            item = selection[0]
            values = self.产品列表.item(item, "values")
            
            self.当前编辑产品ID = values[0]
            self.管理产品类型.set(values[1])
            self.管理生产企业.delete(0, tk.END)
            self.管理生产企业.insert(0, values[2])
            self.管理产品型号.delete(0, tk.END)
            self.管理产品型号.insert(0, values[3])
            self.管理单价.delete(0, tk.END)
            self.管理单价.insert(0, values[4])
            
            self.操作状态标签.config(text=f"正在编辑产品ID: {self.当前编辑产品ID}", foreground="orange")
    
    def 取消编辑(self):
        """取消编辑状态"""
        if self.当前编辑产品ID:
            self.当前编辑产品ID = None
            self.清空管理表单()
            self.操作状态标签.config(text="已取消编辑", foreground="gray")
            # 2秒后清理状态并强制刷新界面
            self.root.after(2000, lambda: (self.操作状态标签.config(text=""), self.root.update_idletasks()))
        else:
            self.清空管理表单()
    
    def 双击编辑产品(self, event):
        """双击产品列表项进行编辑"""
        if self.当前编辑产品ID:
            messagebox.showwarning("警告", "当前正在编辑其他产品，请先完成编辑或取消编辑")
            return
        
        selection = self.产品列表.selection()
        if selection:
            item = selection[0]
            values = self.产品列表.item(item, "values")
            
            # 由于列表只显示部分信息，需要通过产品信息查找完整信息
            try:
                # 获取所有产品找到对应的完整信息
                所有产品 = self.数据库管理器.获取所有产品()
                当前产品 = None
                for 产品 in 所有产品:
                    if 产品[1] == values[0] and 产品[2] == values[1] and 产品[3] == values[2]:
                        当前产品 = 产品
                        break
                
                if not 当前产品:
                    messagebox.showerror("错误", "无法找到对应的产品信息")
                    return
                
                # 填充表单
                self.当前编辑产品ID = 当前产品[0]
                self.管理产品类型.set(当前产品[1])
                self.管理生产企业.delete(0, tk.END)
                self.管理生产企业.insert(0, 当前产品[2])
                self.管理产品型号.delete(0, tk.END)
                self.管理产品型号.insert(0, 当前产品[3])
                self.管理单价.delete(0, tk.END)
                self.管理单价.insert(0, 当前产品[4])
                
                self.操作状态标签.config(text=f"正在编辑产品ID: {self.当前编辑产品ID}", foreground="orange")
                
            except Exception as e:
                messagebox.showerror("错误", f"编辑失败: {str(e)}")
    
    def 清空管理表单(self):
        """清空管理表单"""
        self.管理产品类型.set("")
        self.管理生产企业.delete(0, tk.END)
        self.管理产品型号.delete(0, tk.END)
        self.管理单价.delete(0, tk.END)
    

    
    def 切换产品系列(self, event=None):
        """根据选择的产品系列显示对应的产品"""
        选择的系列 = self.当前产品系列.get()
        
        if not 选择的系列:
            self.统计标签.config(text="请选择产品系列")
            return
        
        # 清空现有数据
        for item in self.产品列表.get_children():
            self.产品列表.delete(item)
        
        try:
            # 获取所有产品
            products = self.数据库管理器.获取所有产品()
            
            if not products:
                self.统计标签.config(text="数据库中暂无产品数据")
                return
            
            # 筛选当前系列的产品
            filtered_products = [product for product in products if product[1] == 选择的系列]
            
            # 显示筛选后的产品（只显示需要的列）
            for product in filtered_products:
                # 产品格式：(ID, 产品类型, 生产企业, 产品型号, 单价, 创建时间)
                # 只显示：产品类型, 生产企业, 产品型号, 单价
                显示数据 = (product[1], product[2], product[3], product[4])
                self.产品列表.insert("", tk.END, values=显示数据)
            
            # 更新统计信息
            if filtered_products:
                self.统计标签.config(text=f"当前系列共 {len(filtered_products)} 条记录")
            else:
                self.统计标签.config(text=f"'{选择的系列}' 系列暂无产品数据")
            
            # 更新操作状态
            if hasattr(self, '操作状态标签'):
                self.操作状态标签.config(text=f"已切换到 '{选择的系列}' 系列", foreground="blue")
                self.root.after(2000, lambda: self.操作状态标签.config(text=""))
            
        except Exception as e:
            error_msg = f"切换系列失败: {str(e)}"
            print(error_msg)  # 调试信息
            messagebox.showerror("错误", error_msg)
            self.统计标签.config(text="加载失败")
            if hasattr(self, '操作状态标签'):
                self.操作状态标签.config(text="切换失败", foreground="red")
    
    def 导出产品数据(self):
        """导出产品数据为CSV文件"""
        try:
            import csv
            from tkinter import filedialog
            
            # 选择保存位置
            file_path = filedialog.asksaveasfilename(
                title="导出产品数据",
                defaultextension=".csv",
                filetypes=[("CSV文件", "*.csv"), ("所有文件", "*.*")]
            )
            
            if file_path:
                products = self.数据库管理器.获取所有产品()
                
                with open(file_path, 'w', newline='', encoding='utf-8-sig') as csvfile:
                    writer = csv.writer(csvfile)
                    # 写入标题行
                    writer.writerow(['ID', '产品类型', '生产企业', '产品型号', '单价', '创建时间'])
                    # 写入数据行
                    for product in products:
                        writer.writerow(product)
                
                messagebox.showinfo("成功", f"数据已导出到: {file_path}")
                self.操作状态标签.config(text="数据导出成功", foreground="green")
                self.root.after(3000, lambda: self.操作状态标签.config(text=""))
                
        except Exception as e:
            messagebox.showerror("错误", f"导出失败: {str(e)}")
    
    def 删除产品(self):
        """删除选中的产品"""
        selection = self.产品列表.selection()
        if not selection:
            messagebox.showwarning("警告", "请选择要删除的产品")
            return
        
        try:
            # 获取所有产品用于查找ID
            所有产品 = self.数据库管理器.获取所有产品()
            
            # 确认删除
            if len(selection) == 1:
                item = selection[0]
                values = self.产品列表.item(item, "values")
                确认信息 = f"确定要删除产品 '{values[1]} - {values[2]}' 吗？"
            else:
                确认信息 = f"确定要删除选中的 {len(selection)} 个产品吗？"
            
            if not messagebox.askyesno("确认删除", 确认信息):
                return
            
            删除计数 = 0
            for item in selection:
                values = self.产品列表.item(item, "values")
                # 通过产品信息查找对应的ID
                for 产品 in 所有产品:
                    if 产品[1] == values[0] and 产品[2] == values[1] and 产品[3] == values[2]:
                        self.数据库管理器.删除产品(产品[0])
                        删除计数 += 1
                        break
            
            messagebox.showinfo("成功", f"成功删除 {删除计数} 个产品")
            self.切换产品系列()  # 刷新当前系列的产品列表
            self.操作状态标签.config(text=f"成功删除 {删除计数} 个产品", foreground="green")
            self.root.after(3000, lambda: self.操作状态标签.config(text=""))
            
        except Exception as e:
            messagebox.showerror("错误", f"删除失败: {str(e)}")
    

    
    def 添加县级(self):
        """添加新的县级"""
        县级名称 = self.县级名称输入.get().strip()
        if not 县级名称:
            messagebox.showwarning("警告", "请输入县级名称")
            return
        
        if self.地址管理器.县级是否存在(县级名称):
            messagebox.showwarning("警告", "该县级已存在")
            return
        
        if self.地址管理器.添加县级(县级名称):
            self.县级名称输入.delete(0, tk.END)
            self.刷新所有地址界面()
            self.显示状态消息(f"已添加县级: {县级名称}")
        else:
            messagebox.showerror("错误", "添加县级失败")
    
    def 删除县级(self):
        """删除选中的县级"""
        selection = self.县级列表.curselection()
        if not selection:
            messagebox.showwarning("警告", "请选择要删除的县级")
            return
        
        县级名称 = self.县级列表.get(selection[0])
        
        if messagebox.askyesno("确认删除", f"确定要删除县级 '{县级名称}' 及其所有镇乡吗？"):
            if self.地址管理器.删除县级(县级名称):
                self.刷新所有地址界面()
                self.显示状态消息(f"已删除县级: {县级名称}")
            else:
                messagebox.showerror("错误", "删除县级失败")
    
    def 刷新所有地址界面(self):
        """统一刷新所有地址相关界面"""
        # 设置刷新标志，防止事件回调干扰
        self._正在刷新 = True
        
        try:
            县级列表 = self.地址管理器.获取所有县级()
            
            # 保存当前县级选择状态
            当前选中县级 = None
            if hasattr(self, '县级列表'):
                selection = self.县级列表.curselection()
                if selection:
                    当前选中县级 = self.县级列表.get(selection[0])
            
            # 刷新地址管理界面的县级列表
            if hasattr(self, '县级列表'):
                # 临时解绑所有事件，避免在刷新过程中触发回调
                self.县级列表.unbind('<<ListboxSelect>>')
                
                self.县级列表.delete(0, tk.END)
                for 县级 in 县级列表:
                    self.县级列表.insert(tk.END, 县级)
                
                # 恢复县级选择状态
                if 当前选中县级 and 当前选中县级 in 县级列表:
                    try:
                        index = 县级列表.index(当前选中县级)
                        self.县级列表.selection_set(index)
                    except (ValueError, tk.TclError):
                        pass
                
                # 重新绑定选择事件
                self.县级列表.bind('<<ListboxSelect>>', self.县级选择变化)
            
            # 刷新文档生成界面的县级下拉框
            if hasattr(self, '县级'):
                self.县级['values'] = 县级列表
            
            # 刷新地址管理界面的县级下拉框
            if hasattr(self, '管理选择县级'):
                self.管理选择县级['values'] = 县级列表
        finally:
            # 清除刷新标志
            self._正在刷新 = False
            
            # 在刷新标志清除后，触发镇乡列表刷新
            self.root.after_idle(self.刷新镇乡列表)
    
    def 刷新镇乡列表(self):
        """刷新镇乡列表"""
        if not hasattr(self, '镇乡列表'):
            return
        
        # 检查是否正在进行批量刷新操作
        if hasattr(self, '_正在刷新') and self._正在刷新:
            # 在批量刷新过程中，延迟执行以避免竞争条件
            self.root.after_idle(lambda: self._执行镇乡列表刷新())
            return
        
        self._执行镇乡列表刷新()
    
    def _执行镇乡列表刷新(self):
        """实际执行镇乡列表刷新的内部方法"""
        if not hasattr(self, '镇乡列表'):
            return
        
        # 检查是否正在选择镇乡，如果是则延迟执行
        if hasattr(self, '_正在选择镇乡') and self._正在选择镇乡:
            self.root.after(200, self._执行镇乡列表刷新)
            return
        
        # 保存当前选中的镇乡
        当前选中镇乡 = None
        current_selection = self.镇乡列表.curselection()
        if current_selection:
            当前选中镇乡 = self.镇乡列表.get(current_selection[0])
        
        if hasattr(self, '县级列表'):
            selection = self.县级列表.curselection()
            if selection:
                县级名称 = self.县级列表.get(selection[0])
                # 更新当前选择县级标签
                if hasattr(self, '当前选择县级标签'):
                    self.当前选择县级标签.config(text=县级名称, foreground="black")
                
                # 获取新的镇乡列表
                新镇乡列表 = self.地址管理器.获取县级镇乡(县级名称)
                
                # 检查是否需要更新列表（避免不必要的刷新）
                当前镇乡列表 = [self.镇乡列表.get(i) for i in range(self.镇乡列表.size())]
                if 当前镇乡列表 != 新镇乡列表:
                    # 临时解绑事件，避免在刷新过程中触发回调
                    self.镇乡列表.unbind('<<ListboxSelect>>')
                    
                    # 清空并重新填充
                    self.镇乡列表.delete(0, tk.END)
                    for 镇乡 in 新镇乡列表:
                        self.镇乡列表.insert(tk.END, 镇乡)
                    
                    # 尝试恢复之前的选中状态
                    if 当前选中镇乡 and 当前选中镇乡 in 新镇乡列表:
                        try:
                            index = 新镇乡列表.index(当前选中镇乡)
                            self.镇乡列表.selection_set(index)
                        except (ValueError, tk.TclError):
                            pass
                    
                    # 重新绑定选择事件
                    self.镇乡列表.bind('<<ListboxSelect>>', self.镇乡选择变化)
            else:
                # 没有选择县级时，清空列表和标签
                self.镇乡列表.delete(0, tk.END)
                if hasattr(self, '当前选择县级标签'):
                    self.当前选择县级标签.config(text="未选择", foreground="gray")
    
    def 显示状态消息(self, 消息, 颜色="green", 持续时间=3000):
        """统一的状态消息显示方法"""
        if hasattr(self, '地址管理状态标签'):
            self.地址管理状态标签.config(text=消息, foreground=颜色)
            if 持续时间 > 0:
                self.root.after(持续时间, lambda: self.地址管理状态标签.config(text=""))
    
    def 县级选择变化(self, event):
        """县级选择变化时刷新镇乡列表"""
        # 检查是否正在进行批量刷新操作
        if hasattr(self, '_正在刷新') and self._正在刷新:
            return
        
        # 检查是否正在选择镇乡，如果是则不触发刷新
        if hasattr(self, '_正在选择镇乡') and self._正在选择镇乡:
            return
        
        # 避免频繁刷新导致界面跳动
        if event and hasattr(event, 'widget'):
            # 延迟刷新，避免界面跳动
            self.root.after_idle(self.刷新镇乡列表)
        else:
            self.刷新镇乡列表()
    
    def 管理县级选择变化(self, event=None):
        """地址管理界面中县级选择变化时的处理"""
        self.刷新镇乡列表()
    
    def 镇乡选择变化(self, event):
        """镇乡选择变化时的处理"""
        # 设置标志，防止在镇乡选择过程中触发不必要的刷新
        self._正在选择镇乡 = True
        
        try:
            # 获取选中的镇乡
            selection = self.镇乡列表.curselection()
            if selection:
                镇乡名称 = self.镇乡列表.get(selection[0])
                # 可以在这里添加选中镇乡后的处理逻辑
                # 例如显示镇乡详细信息等
                pass
        finally:
            # 延迟清除标志，确保选择操作完成
            self.root.after(100, lambda: setattr(self, '_正在选择镇乡', False))
    
    def 添加镇乡(self):
        """添加新的镇乡"""
        # 获取县级名称，优先从选择状态获取，如果没有则从标签获取
        县级名称 = None
        selection = self.县级列表.curselection()
        
        if selection:
            县级名称 = self.县级列表.get(selection[0])
        elif hasattr(self, '当前选择县级标签'):
            # 从标签获取县级名称
            标签文本 = self.当前选择县级标签.cget('text')
            if 标签文本 and 标签文本 != "未选择":
                县级名称 = 标签文本
        
        if not 县级名称:
            messagebox.showwarning("警告", "请先选择县级")
            return
        镇乡名称 = self.镇乡名称输入.get().strip()
        
        if not 镇乡名称:
            messagebox.showwarning("警告", "请输入镇乡名称")
            return
        
        if self.地址管理器.镇乡是否存在(县级名称, 镇乡名称):
            messagebox.showwarning("警告", "该镇乡已存在")
            return
        
        if self.地址管理器.添加镇乡(县级名称, 镇乡名称):
            self.镇乡名称输入.delete(0, tk.END)
            self.刷新镇乡列表()
            self.显示状态消息(f"已在 {县级名称} 添加镇乡: {镇乡名称}")
        else:
            messagebox.showerror("错误", "添加镇乡失败")
    
    def 删除镇乡(self):
        """删除选中的镇乡"""
        # 获取县级名称，优先从选择状态获取，如果没有则从标签获取
        县级名称 = None
        县级selection = self.县级列表.curselection()
        
        if 县级selection:
            县级名称 = self.县级列表.get(县级selection[0])
        elif hasattr(self, '当前选择县级标签'):
            # 从标签获取县级名称
            标签文本 = self.当前选择县级标签.cget('text')
            if 标签文本 and 标签文本 != "未选择":
                县级名称 = 标签文本
        
        if not 县级名称:
            messagebox.showwarning("警告", "请先选择县级")
            return
        
        镇乡selection = self.镇乡列表.curselection()
        if not 镇乡selection:
            messagebox.showwarning("警告", "请选择要删除的镇乡")
            return
        
        镇乡名称 = self.镇乡列表.get(镇乡selection[0])
        
        if messagebox.askyesno("确认删除", f"确定要删除 {县级名称} 的 '{镇乡名称}' 吗？"):
            if self.地址管理器.删除镇乡(县级名称, 镇乡名称):
                self.刷新镇乡列表()
                self.显示状态消息(f"已删除镇乡: {镇乡名称}")
            else:
                messagebox.showerror("错误", "删除镇乡失败")
    
    # 移除导入、导出和重置数据功能（根据用户要求）
    
    def 运行(self):
        """运行主程序"""
        self.root.mainloop()

if __name__ == "__main__":
    app = 主界面()
    app.运行()