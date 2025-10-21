# -*- coding: utf-8 -*-
"""
地址数据管理模块

负责地址数据的存储、读取和管理，使用JSON格式保存数据。
"""

import json
import os
from typing import Dict, List, Optional
from utils import get_resource_path

class 地址管理器:
    """地址数据管理类"""
    
    def __init__(self):
        """初始化地址管理器"""
        self.数据文件路径 = os.path.join(get_resource_path("."), "address_data.json")
        self.地址数据 = self.加载地址数据()
    
    def 加载地址数据(self) -> Dict[str, List[str]]:
        """从JSON文件加载地址数据"""
        try:
            if os.path.exists(self.数据文件路径):
                with open(self.数据文件路径, 'r', encoding='utf-8') as f:
                    return json.load(f)
            else:
                # 如果文件不存在，返回默认数据
                默认数据 = {
                    "县": ["示例数据"]
                }
                self.保存地址数据(默认数据)
                return 默认数据
        except Exception as e:
            print(f"加载地址数据失败: {e}")
            # 返回默认数据
            return {
                "县": ["镇"]
            }
    
    def 保存地址数据(self, 数据: Optional[Dict[str, List[str]]] = None) -> bool:
        """保存地址数据到JSON文件"""
        try:
            要保存的数据 = 数据 if 数据 is not None else self.地址数据
            
            # 确保目录存在
            os.makedirs(os.path.dirname(self.数据文件路径), exist_ok=True)
            
            with open(self.数据文件路径, 'w', encoding='utf-8') as f:
                json.dump(要保存的数据, f, ensure_ascii=False, indent=2)
            
            if 数据 is not None:
                self.地址数据 = 数据
            
            return True
        except Exception as e:
            print(f"保存地址数据失败: {e}")
            return False
    
    def 获取所有县级(self) -> List[str]:
        """获取所有县级列表"""
        return sorted(list(self.地址数据.keys()))
    
    def 获取县级镇乡(self, 县级: str) -> List[str]:
        """获取指定县级的镇乡列表"""
        return sorted(self.地址数据.get(县级, []))
    
    def 添加县级(self, 县级名称: str) -> bool:
        """添加新的县级"""
        if not 县级名称 or 县级名称.strip() == "":
            return False
        
        县级名称 = 县级名称.strip()
        
        if 县级名称 in self.地址数据:
            return False  # 已存在
        
        self.地址数据[县级名称] = []
        return self.保存地址数据()
    
    def 删除县级(self, 县级名称: str) -> bool:
        """删除县级及其所有镇乡"""
        if 县级名称 not in self.地址数据:
            return False
        
        del self.地址数据[县级名称]
        return self.保存地址数据()
    
    def 添加镇乡(self, 县级名称: str, 镇乡名称: str) -> bool:
        """在指定县级下添加镇乡"""
        if not 镇乡名称 or 镇乡名称.strip() == "":
            return False
        
        镇乡名称 = 镇乡名称.strip()
        
        if 县级名称 not in self.地址数据:
            return False
        
        if 镇乡名称 in self.地址数据[县级名称]:
            return False  # 已存在
        
        self.地址数据[县级名称].append(镇乡名称)
        return self.保存地址数据()
    
    def 删除镇乡(self, 县级名称: str, 镇乡名称: str) -> bool:
        """删除指定县级下的镇乡"""
        if 县级名称 not in self.地址数据:
            return False
        
        if 镇乡名称 not in self.地址数据[县级名称]:
            return False
        
        self.地址数据[县级名称].remove(镇乡名称)
        return self.保存地址数据()
    
    def 县级是否存在(self, 县级名称: str) -> bool:
        """检查县级是否存在"""
        return 县级名称 in self.地址数据
    
    def 镇乡是否存在(self, 县级名称: str, 镇乡名称: str) -> bool:
        """检查镇乡是否存在"""
        if 县级名称 not in self.地址数据:
            return False
        return 镇乡名称 in self.地址数据[县级名称]
    
    def 获取地址数据副本(self) -> Dict[str, List[str]]:
        """获取地址数据的副本"""
        return json.loads(json.dumps(self.地址数据))
    #注释敏感数据
        return self.保存地址数据(默认数据)
    
    def 导入地址数据(self, 文件路径: str) -> bool:
        """从JSON文件导入地址数据"""
        try:
            with open(文件路径, 'r', encoding='utf-8') as f:
                新数据 = json.load(f)
            
            # 验证数据格式
            if not isinstance(新数据, dict):
                return False
            
            for 县级, 镇乡列表 in 新数据.items():
                if not isinstance(县级, str) or not isinstance(镇乡列表, list):
                    return False
                for 镇乡 in 镇乡列表:
                    if not isinstance(镇乡, str):
                        return False
            
            return self.保存地址数据(新数据)
        except Exception as e:
            print(f"导入地址数据失败: {e}")
            return False
    
    def 导出地址数据(self, 文件路径: str) -> bool:
        """导出地址数据到JSON文件"""
        try:
            with open(文件路径, 'w', encoding='utf-8') as f:
                json.dump(self.地址数据, f, ensure_ascii=False, indent=2)
            return True
        except Exception as e:
            print(f"导出地址数据失败: {e}")
            return False