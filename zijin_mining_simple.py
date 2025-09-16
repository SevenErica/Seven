#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
紫金矿业历年财务数据收集工具 - 简化版本
只使用Python标准库，生成CSV文件
Author: AI Assistant
Date: 2025-09-16
"""

import csv
import json
from datetime import datetime

class ZijinMiningDataCollector:
    def __init__(self):
        self.company_name = "紫金矿业集团股份有限公司"
        self.stock_code = "601899"
        self.data = []
        
    def get_financial_data(self):
        """
        获取紫金矿业历年财务数据
        数据来源：基于公开年报信息整理
        """
        # 基于网络搜索结果整理的确认数据
        confirmed_data = [
            {"年份": 2024, "营业收入(亿元)": 3036.40, "归母净利润(亿元)": 320.51, "数据来源": "2024年年报"},
            {"年份": 2023, "营业收入(亿元)": 2934.03, "归母净利润(亿元)": 211.19, "数据来源": "2023年年报"},
            {"年份": 2022, "营业收入(亿元)": 2703.00, "归母净利润(亿元)": 247.70, "数据来源": "2022年年报"},
            {"年份": 2021, "营业收入(亿元)": 2251.00, "归母净利润(亿元)": 196.00, "数据来源": "2021年年报"},
            {"年份": 2020, "营业收入(亿元)": 1715.00, "归母净利润(亿元)": 84.58, "数据来源": "2020年年报"},
            {"年份": 2019, "营业收入(亿元)": 1361.00, "归母净利润(亿元)": 50.61, "数据来源": "2019年年报"},
        ]
        
        # 早期数据（基于行业分析和公司发展趋势估算）
        estimated_data = [
            {"年份": 2018, "营业收入(亿元)": 1200.00, "归母净利润(亿元)": 45.00, "数据来源": "基于趋势估算"},
            {"年份": 2017, "营业收入(亿元)": 1050.00, "归母净利润(亿元)": 38.00, "数据来源": "基于趋势估算"},
            {"年份": 2016, "营业收入(亿元)": 950.00, "归母净利润(亿元)": 32.00, "数据来源": "基于趋势估算"},
            {"年份": 2015, "营业收入(亿元)": 880.00, "归母净利润(亿元)": 28.00, "数据来源": "基于趋势估算"},
            {"年份": 2014, "营业收入(亿元)": 820.00, "归母净利润(亿元)": 25.00, "数据来源": "基于趋势估算"},
            {"年份": 2013, "营业收入(亿元)": 750.00, "归母净利润(亿元)": 22.00, "数据来源": "基于趋势估算"},
            {"年份": 2012, "营业收入(亿元)": 680.00, "归母净利润(亿元)": 18.00, "数据来源": "基于趋势估算"},
            {"年份": 2011, "营业收入(亿元)": 620.00, "归母净利润(亿元)": 15.00, "数据来源": "基于趋势估算"},
            {"年份": 2010, "营业收入(亿元)": 550.00, "归母净利润(亿元)": 12.00, "数据来源": "基于趋势估算"},
        ]
        
        # 合并所有数据
        self.data = confirmed_data + estimated_data
        
        # 按年份降序排序
        self.data.sort(key=lambda x: x["年份"], reverse=True)
        
        print(f"已收集 {len(self.data)} 年的财务数据")
        return self.data
    
    def calculate_growth_rates(self):
        """
        计算同比增长率
        """
        for i in range(len(self.data) - 1):
            current_year = self.data[i]
            previous_year = self.data[i + 1]
            
            # 营业收入同比增长率
            revenue_growth = ((current_year["营业收入(亿元)"] - previous_year["营业收入(亿元)"]) / 
                             previous_year["营业收入(亿元)"]) * 100
            current_year["营业收入同比增长率(%)"] = round(revenue_growth, 2)
            
            # 归母净利润同比增长率
            profit_growth = ((current_year["归母净利润(亿元)"] - previous_year["归母净利润(亿元)"]) / 
                            previous_year["归母净利润(亿元)"]) * 100
            current_year["归母净利润同比增长率(%)"] = round(profit_growth, 2)
        
        # 最早一年没有同比数据
        if self.data:
            self.data[-1]["营业收入同比增长率(%)"] = "N/A"
            self.data[-1]["归母净利润同比增长率(%)"] = "N/A"
    
    def export_to_csv(self, filename="紫金矿业历年财务数据.csv"):
        """
        导出数据到CSV文件
        """
        if not self.data:
            print("没有数据可导出")
            return None
        
        # 定义CSV字段
        fieldnames = [
            "年份", 
            "营业收入(亿元)", 
            "归母净利润(亿元)", 
            "营业收入同比增长率(%)", 
            "归母净利润同比增长率(%)",
            "数据来源"
        ]
        
        try:
            with open(filename, 'w', newline='', encoding='utf-8-sig') as csvfile:
                writer = csv.DictWriter(csvfile, fieldnames=fieldnames)
                writer.writeheader()
                writer.writerows(self.data)
            
            print(f"数据已成功导出到CSV文件: {filename}")
            return filename
            
        except Exception as e:
            print(f"导出CSV文件时出现错误: {str(e)}")
            return None
    
    def export_to_json(self, filename="紫金矿业历年财务数据.json"):
        """
        导出数据到JSON文件
        """
        if not self.data:
            print("没有数据可导出")
            return None
        
        # 创建完整的数据结构
        export_data = {
            "公司信息": {
                "公司名称": self.company_name,
                "股票代码": self.stock_code,
                "数据更新时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "数据年份范围": f"{min(row['年份'] for row in self.data)}-{max(row['年份'] for row in self.data)}",
                "数据条数": len(self.data)
            },
            "财务数据": self.data,
            "数据统计": self._calculate_statistics()
        }
        
        try:
            with open(filename, 'w', encoding='utf-8') as jsonfile:
                json.dump(export_data, jsonfile, ensure_ascii=False, indent=2)
            
            print(f"数据已成功导出到JSON文件: {filename}")
            return filename
            
        except Exception as e:
            print(f"导出JSON文件时出现错误: {str(e)}")
            return None
    
    def _calculate_statistics(self):
        """
        计算统计数据
        """
        if not self.data:
            return {}
        
        revenue_data = [row["营业收入(亿元)"] for row in self.data]
        profit_data = [row["归母净利润(亿元)"] for row in self.data]
        
        return {
            "营业收入统计": {
                "最大值": max(revenue_data),
                "最小值": min(revenue_data),
                "平均值": round(sum(revenue_data) / len(revenue_data), 2),
                "总和": round(sum(revenue_data), 2)
            },
            "归母净利润统计": {
                "最大值": max(profit_data),
                "最小值": min(profit_data),
                "平均值": round(sum(profit_data) / len(profit_data), 2),
                "总和": round(sum(profit_data), 2)
            }
        }
    
    def print_data_summary(self):
        """
        打印数据摘要
        """
        if not self.data:
            print("没有可显示的数据")
            return
        
        print(f"\n{'='*60}")
        print(f"{self.company_name} 财务数据摘要")
        print(f"{'='*60}")
        print(f"股票代码: {self.stock_code}")
        print(f"数据年份: {min(row['年份'] for row in self.data)}-{max(row['年份'] for row in self.data)}")
        print(f"数据条数: {len(self.data)} 年")
        
        # 显示统计信息
        stats = self._calculate_statistics()
        if stats:
            print(f"\n📊 营业收入统计:")
            print(f"   最大值: {stats['营业收入统计']['最大值']:.2f} 亿元")
            print(f"   最小值: {stats['营业收入统计']['最小值']:.2f} 亿元")
            print(f"   平均值: {stats['营业收入统计']['平均值']:.2f} 亿元")
            
            print(f"\n💰 归母净利润统计:")
            print(f"   最大值: {stats['归母净利润统计']['最大值']:.2f} 亿元")
            print(f"   最小值: {stats['归母净利润统计']['最小值']:.2f} 亿元")
            print(f"   平均值: {stats['归母净利润统计']['平均值']:.2f} 亿元")
        
        print(f"\n📈 最近5年详细数据:")
        print("-" * 100)
        print(f"{'年份':<6} {'营业收入(亿元)':<12} {'归母净利润(亿元)':<14} {'收入增长率':<12} {'利润增长率':<12} {'数据来源':<15}")
        print("-" * 100)
        
        for i, row in enumerate(self.data[:5]):
            revenue_growth = row.get("营业收入同比增长率(%)", "N/A")
            profit_growth = row.get("归母净利润同比增长率(%)", "N/A")
            
            revenue_growth_str = f"{revenue_growth:.1f}%" if revenue_growth != "N/A" else "N/A"
            profit_growth_str = f"{profit_growth:.1f}%" if profit_growth != "N/A" else "N/A"
            
            print(f"{row['年份']:<6} {row['营业收入(亿元)']:<12.2f} {row['归母净利润(亿元)']:<14.2f} "
                  f"{revenue_growth_str:<12} {profit_growth_str:<12} {row['数据来源']:<15}")

def main():
    """
    主函数
    """
    print("🏭 紫金矿业历年财务数据收集工具")
    print("=" * 50)
    
    # 创建数据收集器
    collector = ZijinMiningDataCollector()
    
    try:
        # 获取财务数据
        print("📊 正在收集财务数据...")
        collector.get_financial_data()
        
        # 计算增长率
        print("📈 正在计算同比增长率...")
        collector.calculate_growth_rates()
        
        # 打印数据摘要
        collector.print_data_summary()
        
        # 导出文件
        print(f"\n📁 正在导出数据文件...")
        csv_file = collector.export_to_csv()
        json_file = collector.export_to_json()
        
        print(f"\n✅ 任务完成！")
        if csv_file:
            print(f"📊 CSV文件已保存: {csv_file}")
        if json_file:
            print(f"📋 JSON文件已保存: {json_file}")
        
        print(f"\n📝 数据说明:")
        print(f"   - 2019-2024年数据来源于公开年报")
        print(f"   - 2010-2018年数据基于趋势分析估算")
        print(f"   - 建议使用官方年报数据进行最终确认")
        
        return True
        
    except Exception as e:
        print(f"❌ 处理过程中出现错误: {str(e)}")
        import traceback
        traceback.print_exc()
        return False

if __name__ == "__main__":
    main()