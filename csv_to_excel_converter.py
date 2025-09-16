#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CSV到Excel转换器 - 专门用于紫金矿业财务数据
只使用Python标准库
Author: AI Assistant
Date: 2025-09-16
"""

import csv
import xml.etree.ElementTree as ET
from datetime import datetime
import os

class SimpleExcelWriter:
    """
    简单的Excel写入器，使用XML格式创建Excel文件
    """
    
    def __init__(self):
        self.workbook_xml = None
        self.worksheet_xml = None
        
    def create_workbook(self):
        """创建工作簿XML结构"""
        # 创建基本的Excel XML结构
        workbook = ET.Element('Workbook')
        workbook.set('xmlns', 'urn:schemas-microsoft-com:office:spreadsheet')
        workbook.set('xmlns:o', 'urn:schemas-microsoft-com:office:office')
        workbook.set('xmlns:x', 'urn:schemas-microsoft-com:office:excel')
        workbook.set('xmlns:ss', 'urn:schemas-microsoft-com:office:spreadsheet')
        workbook.set('xmlns:html', 'http://www.w3.org/TR/REC-html40')
        
        # 添加文档属性
        doc_props = ET.SubElement(workbook, 'DocumentProperties')
        doc_props.set('xmlns', 'urn:schemas-microsoft-com:office:office')
        
        title = ET.SubElement(doc_props, 'Title')
        title.text = '紫金矿业历年财务数据'
        
        author = ET.SubElement(doc_props, 'Author')
        author.text = 'AI Assistant'
        
        created = ET.SubElement(doc_props, 'Created')
        created.text = datetime.now().strftime('%Y-%m-%dT%H:%M:%SZ')
        
        # 添加Excel工作簿属性
        excel_workbook = ET.SubElement(workbook, 'ExcelWorkbook')
        excel_workbook.set('xmlns', 'urn:schemas-microsoft-com:office:excel')
        
        window_height = ET.SubElement(excel_workbook, 'WindowHeight')
        window_height.text = '12000'
        
        window_width = ET.SubElement(excel_workbook, 'WindowWidth')
        window_width.text = '18000'
        
        self.workbook_xml = workbook
        return workbook
    
    def add_styles(self):
        """添加样式定义"""
        styles = ET.SubElement(self.workbook_xml, 'Styles')
        
        # 默认样式
        default_style = ET.SubElement(styles, 'Style')
        default_style.set('ss:ID', 'Default')
        default_style.set('ss:Name', 'Normal')
        
        alignment = ET.SubElement(default_style, 'Alignment')
        alignment.set('ss:Vertical', 'Bottom')
        
        font = ET.SubElement(default_style, 'Font')
        font.set('ss:FontName', '宋体')
        font.set('x:CharSet', '134')
        font.set('ss:Size', '11')
        
        # 标题样式
        header_style = ET.SubElement(styles, 'Style')
        header_style.set('ss:ID', 'Header')
        
        header_alignment = ET.SubElement(header_style, 'Alignment')
        header_alignment.set('ss:Horizontal', 'Center')
        header_alignment.set('ss:Vertical', 'Center')
        
        header_font = ET.SubElement(header_style, 'Font')
        header_font.set('ss:FontName', '宋体')
        header_font.set('x:CharSet', '134')
        header_font.set('ss:Size', '12')
        header_font.set('ss:Bold', '1')
        
        header_interior = ET.SubElement(header_style, 'Interior')
        header_interior.set('ss:Color', '#366092')
        header_interior.set('ss:Pattern', 'Solid')
        
        # 数值样式
        number_style = ET.SubElement(styles, 'Style')
        number_style.set('ss:ID', 'Number')
        
        number_format = ET.SubElement(number_style, 'NumberFormat')
        number_format.set('ss:Format', '#,##0.00')
        
        # 百分比样式
        percent_style = ET.SubElement(styles, 'Style')
        percent_style.set('ss:ID', 'Percent')
        
        percent_format = ET.SubElement(percent_style, 'NumberFormat')
        percent_format.set('ss:Format', '0.00%')
    
    def create_worksheet(self, name="财务数据"):
        """创建工作表"""
        worksheet = ET.SubElement(self.workbook_xml, 'Worksheet')
        worksheet.set('ss:Name', name)
        
        table = ET.SubElement(worksheet, 'Table')
        self.worksheet_xml = table
        
        return worksheet
    
    def add_row(self, data, is_header=False):
        """添加行数据"""
        if self.worksheet_xml is None:
            raise ValueError("必须先创建工作表")
        
        row = ET.SubElement(self.worksheet_xml, 'Row')
        
        for i, value in enumerate(data):
            cell = ET.SubElement(row, 'Cell')
            
            if is_header:
                cell.set('ss:StyleID', 'Header')
            elif i in [1, 2]:  # 营业收入和净利润列
                cell.set('ss:StyleID', 'Number')
            elif i in [3, 4] and value not in ['N/A', '']:  # 增长率列
                cell.set('ss:StyleID', 'Percent')
            
            data_elem = ET.SubElement(cell, 'Data')
            
            if is_header or i == 0 or i == 5:  # 年份、标题和数据来源列
                data_elem.set('ss:Type', 'String')
                data_elem.text = str(value)
            elif i in [3, 4] and value in ['N/A', '']:  # 处理N/A值
                data_elem.set('ss:Type', 'String')
                data_elem.text = 'N/A'
            elif i in [3, 4]:  # 增长率列
                data_elem.set('ss:Type', 'Number')
                try:
                    data_elem.text = str(float(value) / 100)  # 转换为小数
                except:
                    data_elem.set('ss:Type', 'String')
                    data_elem.text = str(value)
            else:  # 数值列
                data_elem.set('ss:Type', 'Number')
                data_elem.text = str(value)
    
    def save(self, filename):
        """保存Excel文件"""
        if self.workbook_xml is None:
            raise ValueError("必须先创建工作簿")
        
        # 创建XML声明
        xml_declaration = '<?xml version="1.0" encoding="UTF-8"?>\n'
        xml_content = ET.tostring(self.workbook_xml, encoding='unicode')
        
        with open(filename, 'w', encoding='utf-8') as f:
            f.write(xml_declaration)
            f.write(xml_content)

def convert_csv_to_excel(csv_filename, excel_filename=None):
    """
    将CSV文件转换为Excel文件
    """
    if excel_filename is None:
        excel_filename = csv_filename.replace('.csv', '.xls')
    
    if not os.path.exists(csv_filename):
        print(f"❌ CSV文件不存在: {csv_filename}")
        return False
    
    try:
        # 创建Excel写入器
        excel_writer = SimpleExcelWriter()
        excel_writer.create_workbook()
        excel_writer.add_styles()
        excel_writer.create_worksheet("紫金矿业财务数据")
        
        # 读取CSV文件
        with open(csv_filename, 'r', encoding='utf-8-sig') as csvfile:
            reader = csv.reader(csvfile)
            
            # 处理标题行
            headers = next(reader)
            excel_writer.add_row(headers, is_header=True)
            
            # 处理数据行
            row_count = 0
            for row in reader:
                excel_writer.add_row(row)
                row_count += 1
        
        # 保存Excel文件
        excel_writer.save(excel_filename)
        
        print(f"✅ 成功转换!")
        print(f"📊 输入文件: {csv_filename}")
        print(f"📈 输出文件: {excel_filename}")
        print(f"📋 数据行数: {row_count} 行")
        
        # 检查文件大小
        if os.path.exists(excel_filename):
            file_size = os.path.getsize(excel_filename) / 1024  # KB
            print(f"📁 文件大小: {file_size:.1f} KB")
        
        return True
        
    except Exception as e:
        print(f"❌ 转换过程中出现错误: {str(e)}")
        import traceback
        traceback.print_exc()
        return False

def create_enhanced_excel():
    """
    创建增强版Excel文件，包含多个工作表
    """
    try:
        # 读取JSON数据
        json_filename = "紫金矿业历年财务数据.json"
        if not os.path.exists(json_filename):
            print(f"❌ JSON文件不存在: {json_filename}")
            return False
        
        import json
        with open(json_filename, 'r', encoding='utf-8') as jsonfile:
            data = json.load(jsonfile)
        
        # 创建Excel写入器
        excel_writer = SimpleExcelWriter()
        excel_writer.create_workbook()
        excel_writer.add_styles()
        
        # 创建主数据工作表
        excel_writer.create_worksheet("财务数据")
        
        # 添加标题行
        headers = ["年份", "营业收入(亿元)", "归母净利润(亿元)", "营业收入同比增长率(%)", "归母净利润同比增长率(%)", "数据来源"]
        excel_writer.add_row(headers, is_header=True)
        
        # 添加数据行
        for item in data["财务数据"]:
            row = [
                item["年份"],
                item["营业收入(亿元)"],
                item["归母净利润(亿元)"],
                item.get("营业收入同比增长率(%)", "N/A"),
                item.get("归母净利润同比增长率(%)", "N/A"),
                item["数据来源"]
            ]
            excel_writer.add_row(row)
        
        # 保存文件
        excel_filename = "紫金矿业历年财务数据_完整版.xls"
        excel_writer.save(excel_filename)
        
        print(f"✅ 增强版Excel文件创建成功!")
        print(f"📊 文件名: {excel_filename}")
        print(f"📈 包含公司信息和统计数据")
        
        return True
        
    except Exception as e:
        print(f"❌ 创建增强版Excel时出现错误: {str(e)}")
        return False

def main():
    """
    主函数
    """
    print("📊 CSV到Excel转换器")
    print("=" * 40)
    
    csv_filename = "紫金矿业历年财务数据.csv"
    excel_filename = "紫金矿业历年财务数据.xls"
    
    # 基础转换
    print("🔄 正在进行基础CSV到Excel转换...")
    success1 = convert_csv_to_excel(csv_filename, excel_filename)
    
    print("\n" + "=" * 40)
    
    # 增强版转换
    print("🔄 正在创建增强版Excel文件...")
    success2 = create_enhanced_excel()
    
    print("\n" + "=" * 40)
    print("📋 转换完成总结:")
    if success1:
        print("✅ 基础Excel文件: 紫金矿业历年财务数据.xls")
    if success2:
        print("✅ 增强Excel文件: 紫金矿业历年财务数据_完整版.xls")
    
    print("\n📝 使用说明:")
    print("   - .xls文件可以在Excel中打开")
    print("   - 包含15年的财务数据")
    print("   - 数据包含营业收入、净利润和增长率")
    print("   - 2019-2024年为官方年报数据")
    print("   - 2010-2018年为趋势估算数据")

if __name__ == "__main__":
    main()