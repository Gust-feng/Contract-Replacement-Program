# -*- coding: utf-8 -*-
"""
数据库管理器模块
负责SQLite数据库的连接、表创建、数据操作等功能
"""

import sqlite3
import os
from utils import resource_path

class 数据库管理器:
    def __init__(self):
        """初始化数据库管理器"""
        self.数据库路径 = resource_path("农机合同数据.db")
        self.连接数据库()
        self.创建表()
        self.初始化基础数据()
    
    def 连接数据库(self):
        """连接到SQLite数据库"""
        try:
            self.conn = sqlite3.connect(self.数据库路径)
            self.cursor = self.conn.cursor()
        except Exception as e:
            print(f"数据库连接失败: {e}")
            raise
    
    def 创建表(self):
        """创建数据库表"""
        try:
            # 创建购机者信息表
            self.cursor.execute('''
                CREATE TABLE IF NOT EXISTS 购机者信息 (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    乙方购机者 TEXT NOT NULL,
                    联系电话 TEXT,
                    地址 TEXT,
                    创建时间 TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            ''')
            
            # 创建生产企业产品表
            self.cursor.execute('''
                CREATE TABLE IF NOT EXISTS 生产企业产品 (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    产品类型 TEXT NOT NULL,
                    生产企业 TEXT NOT NULL,
                    产品型号 TEXT NOT NULL,
                    单价 REAL NOT NULL,
                    创建时间 TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    UNIQUE(生产企业, 产品型号)
                )
            ''')
            
            # 创建合同记录表
            self.cursor.execute('''
                CREATE TABLE IF NOT EXISTS 合同记录 (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    合同类型 TEXT NOT NULL,
                    乙方购机者 TEXT NOT NULL,
                    联系电话 TEXT,
                    地址 TEXT,
                    生产企业 TEXT NOT NULL,
                    产品型号 TEXT NOT NULL,
                    单价 REAL NOT NULL,
                    数量 INTEGER NOT NULL,
                    总价 REAL NOT NULL,
                    出厂编号 TEXT NOT NULL,
                    发动机编号 TEXT NOT NULL,
                    合同年 TEXT NOT NULL,
                    合同月 TEXT NOT NULL,
                    合同日 TEXT NOT NULL,
                    付款金额 REAL NOT NULL,
                    文档路径 TEXT,
                    创建时间 TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            ''')
            
            self.conn.commit()
        except Exception as e:
            print(f"创建表失败: {e}")
            raise
    
    def 初始化基础数据(self):
        """初始化基础产品数据 - 使用数据库中的真实数据"""
        try:
            # 检查是否已有数据
            self.cursor.execute("SELECT COUNT(*) FROM 生产企业产品")
            count = self.cursor.fetchone()[0]
            
            if count == 0:
                # 插入基础数据 - 与数据库中实际存在的数据保持一致
                基础产品数据 = [
                    ("耕地机", "重庆浴火机械有限公司", "1WGQZ4.0-95C", 1000.0),
                    ("碾米机", "湖南银杉机电制造有限公司", "6NF-4", 3200.0),
                    ("2寸汽油机水泵", "重庆腾龙盛世机电有限公司", "QGZ50-20-23", 1800.0)
                ]
                
                self.cursor.executemany(
                    "INSERT INTO 生产企业产品 (产品类型, 生产企业, 产品型号, 单价) VALUES (?, ?, ?, ?)",
                    基础产品数据
                )
                self.conn.commit()
        except Exception as e:
            print(f"初始化基础数据失败: {e}")
    
    def 添加产品(self, 产品类型, 生产企业, 产品型号, 单价):
        """添加新产品"""
        try:
            self.cursor.execute(
                "INSERT INTO 生产企业产品 (产品类型, 生产企业, 产品型号, 单价) VALUES (?, ?, ?, ?)",
                (产品类型, 生产企业, 产品型号, 单价)
            )
            self.conn.commit()
        except Exception as e:
            print(f"添加产品失败: {e}")
            raise
    
    def 修改产品(self, 产品ID, 产品类型, 生产企业, 产品型号, 单价):
        """修改产品信息"""
        try:
            self.cursor.execute(
                "UPDATE 生产企业产品 SET 产品类型=?, 生产企业=?, 产品型号=?, 单价=? WHERE id=?",
                (产品类型, 生产企业, 产品型号, 单价, 产品ID)
            )
            self.conn.commit()
        except Exception as e:
            print(f"修改产品失败: {e}")
            raise
    
    def 删除产品(self, 产品ID):
        """删除产品"""
        try:
            self.cursor.execute("DELETE FROM 生产企业产品 WHERE id=?", (产品ID,))
            self.conn.commit()
        except Exception as e:
            print(f"删除产品失败: {e}")
            raise
    
    def 获取所有产品(self):
        """获取所有产品信息"""
        try:
            self.cursor.execute("SELECT * FROM 生产企业产品 ORDER BY 产品类型, 生产企业, 产品型号")
            return self.cursor.fetchall()
        except Exception as e:
            print(f"获取产品信息失败: {e}")
            return []
    
    def 根据类型获取生产企业(self, 产品类型):
        """根据产品类型获取生产企业列表"""
        try:
            self.cursor.execute(
                "SELECT DISTINCT 生产企业 FROM 生产企业产品 WHERE 产品类型=? ORDER BY 生产企业",
                (产品类型,)
            )
            return [row[0] for row in self.cursor.fetchall()]
        except Exception as e:
            print(f"获取生产企业失败: {e}")
            return []
    
    def 根据企业获取产品型号(self, 生产企业, 产品类型=None):
        """根据生产企业获取产品型号列表"""
        try:
            if 产品类型:
                self.cursor.execute(
                    "SELECT 产品型号, 单价 FROM 生产企业产品 WHERE 生产企业=? AND 产品类型=? ORDER BY 产品型号",
                    (生产企业, 产品类型)
                )
            else:
                self.cursor.execute(
                    "SELECT 产品型号, 单价 FROM 生产企业产品 WHERE 生产企业=? ORDER BY 产品型号",
                    (生产企业,)
                )
            return self.cursor.fetchall()
        except Exception as e:
            print(f"获取产品型号失败: {e}")
            return []
    
    def 获取产品单价(self, 生产企业, 产品型号):
        """获取指定产品的单价"""
        try:
            self.cursor.execute(
                "SELECT 单价 FROM 生产企业产品 WHERE 生产企业=? AND 产品型号=?",
                (生产企业, 产品型号)
            )
            result = self.cursor.fetchone()
            return result[0] if result else 0
        except Exception as e:
            print(f"获取产品单价失败: {e}")
            return 0
    def 保存合同记录(self, 合同数据):
        """保存合同记录到数据库"""
        try:
            self.cursor.execute(
                    """INSERT INTO 合同记录 
                       (合同类型, 乙方购机者, 联系电话, 地址, 生产企业, 产品型号, 单价, 数量, 总价, 
                        出厂编号, 发动机编号, 合同年, 合同月, 合同日, 付款金额, 文档路径) 
                       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                    (
                        合同数据['合同类型'], 合同数据['乙方购机者'], 合同数据['联系电话'], 合同数据['地址'],
                        合同数据['生产企业'], 合同数据['产品型号'], 合同数据['单价'], 合同数据['数量'],
                        合同数据['总价'], 合同数据['出厂编号'], 合同数据['发动机编号'],
                        合同数据['合同年'], 合同数据['合同月'], 合同数据['合同日'],
                        合同数据['付款金额'], 合同数据['文档路径']
                    )
                )
            self.conn.commit()
        except Exception as e:
            print(f"保存合同记录失败: {e}")
            raise
    
    def 删除合同记录(self, 文档路径):
        """根据文档路径删除合同记录"""
        try:
            self.cursor.execute("DELETE FROM 合同记录 WHERE 文档路径=?", (文档路径,))
            self.conn.commit()
        except Exception as e:
            print(f"删除合同记录失败: {e}")
    
    def 根据文档路径获取合同信息(self, 文档路径):
        """根据文档路径获取合同信息"""
        try:
            self.cursor.execute(
                "SELECT 乙方购机者, 产品型号 FROM 合同记录 WHERE 文档路径=?",
                (文档路径,)
            )
            result = self.cursor.fetchone()
            return result if result else (None, None)
        except Exception as e:
            print(f"获取合同信息失败: {e}")
            return (None, None)
    
    def 关闭连接(self):
        """关闭数据库连接"""
        try:
            if hasattr(self, 'conn'):
                self.conn.close()
        except Exception as e:
            print(f"关闭数据库连接失败: {e}")
    
    def __del__(self):
        """析构函数，确保数据库连接被关闭"""
        self.关闭连接()