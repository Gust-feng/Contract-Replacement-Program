# -*- coding: utf-8 -*-
"""
Word文档处理器模块
负责Word文档的占位符替换和文档生成功能
"""

import os
from docx import Document
from docx.oxml.ns import qn
from utils import resource_path

class Word文档处理器:
    def __init__(self):
        """初始化Word文档处理器"""
        # 定义三种合同模板的路径,根据实际情况修改
        self.模板路径 = {
            "耕地机": resource_path("word/耕地机合同.docx"),
            "碾米机": resource_path("word/碾米机合同.docx"),
            "2寸汽油机水泵": resource_path("word/2寸汽油机水泵补贴购销合同.docx")
        }
    
    def 替换占位符(self, 模板类型, 替换数据, 输出路径):
        """替换Word文档中的占位符"""
        try:
            # 获取模板路径
            模板路径 = self.模板路径.get(模板类型)
            if not 模板路径 or not os.path.exists(模板路径):
                raise FileNotFoundError(f"模板文件不存在: {模板路径}")
            
            # 打开Word文档
            doc = Document(模板路径)
            
            # 移除文档保护（如果有的话）
            try:
                if doc.settings.element.xpath('.//w:documentProtection'):
                    for protection in doc.settings.element.xpath('.//w:documentProtection'):
                        protection.getparent().remove(protection)
            except:
                pass
            
            # 处理内容控件
            try:
                for element in doc.element.xpath('.//w:sdt'):
                    element.getparent().remove(element)
            except:
                pass
            
            # 替换段落中的占位符
            for paragraph in doc.paragraphs:
                for key, value in 替换数据.items():
                    if key in paragraph.text:
                        # 替换整个段落的文本
                        paragraph.text = paragraph.text.replace(key, str(value))
                        
                        # 设置字体为小四号（12磅）
                        for run in paragraph.runs:
                            run.font.name = '宋体'
                            run.font.size = 152400  # 小四号字体（12磅）
                            run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            
            # 替换表格中的占位符
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for key, value in 替换数据.items():
                            if key in cell.text:
                                cell.text = cell.text.replace(key, str(value))
                                
                                # 设置表格单元格字体为小四号（12磅）
                                for paragraph in cell.paragraphs:
                                    for run in paragraph.runs:
                                        run.font.name = '宋体'
                                        run.font.size = 152400  # 小四号字体（12磅）
                                        run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            
            # 保存文档
            doc.save(输出路径)
            return True
            
        except Exception as e:
            print(f"替换占位符失败: {e}")
            raise
    
    def 检查模板文件(self):
        """检查所有模板文件是否存在"""
        缺失文件 = []
        for 类型, 路径 in self.模板路径.items():
            if not os.path.exists(路径):
                缺失文件.append(f"{类型}: {路径}")
        return 缺失文件
    
    def 获取可用模板(self):
        """获取可用的模板列表"""
        可用模板 = []
        for 类型, 路径 in self.模板路径.items():
            if os.path.exists(路径):
                可用模板.append(类型)
        return 可用模板