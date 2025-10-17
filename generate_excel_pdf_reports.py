# -*- coding: utf-8 -*-
"""
VNL报表生成器 - 完全按照PDF样式规范
解决关键问题：
1. 文本型百分比/金额 → 数值+格式
2. 表头深蓝+斑马纹+边框
3. 数据条蓝色系+正确范围
4. 负值红字+Top1深蓝高亮
5. 横向页面+表头重复
6. 抬头区（标题+备注+汇率）
"""

import pandas as pd
import numpy as np
from datetime import datetime
import os
import glob
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment, NamedStyle
from openpyxl.formatting.rule import DataBarRule, CellIsRule
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.worksheet.page import PageMargins
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.backends.backend_pdf import PdfPages
import warnings
warnings.filterwarnings('ignore')

# 设置中文字体
plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei']
plt.rcParams['axes.unicode_minus'] = False

class VNLReportGenerator:
    def __init__(self):
        # 颜色配置 - 按照PDF规范
        self.COLORS = {
            'NAVY': '1F4E78',        # 表头深蓝
            'BLUE': '2E75B6',        # 数据条蓝
            'BLUE_LIGHT': 'E9F0F8',  # 斑马奇行
            'BLUE_LIGHTER': 'F6FAFF', # 斑马偶行
            'NEG_TXT': '9C0006',     # 负值红字
            'NEG_FILL': 'F4CCCC',    # 负值浅红底
            'TOTAL_FILL': 'D9E1F2',  # 总计行
            'AVG_FILL': 'EDEFF7',    # 日均行
            'TOP1_FILL': '1F4E78',   # Top1深蓝
            'TOP1_TEXT': 'FFFFFF'    # Top1白字
        }
        
        # 汇率配置
        self.EXCHANGE_RATE = 18.1
        
        # 列配置 - 按照PDF规范
        self.column_configs = self._get_column_configs()
        
    def _get_column_configs(self):
        """获取列配置 - 按照PDF精确规范"""
        return {
            # 日期类列 - 无数据条
            '日期': {'data_bar': False, 'numfmt': 'yyyy-mm-dd', 'zebra': True},
            '时间': {'data_bar': False, 'numfmt': 'yyyy-mm-dd', 'zebra': True},
            '渠道/方式': {'data_bar': False, 'numfmt': '@', 'zebra': True},
            '方式': {'data_bar': False, 'numfmt': '@', 'zebra': True},
            '总代号': {'data_bar': False, 'numfmt': '@', 'zebra': True},
            '总代名': {'data_bar': False, 'numfmt': '@', 'zebra': True},
            '投放方式': {'data_bar': False, 'numfmt': '@', 'zebra': True},
            '分组名称': {'data_bar': False, 'numfmt': '@', 'zebra': True},
            
            # 消耗/成本类列 - 有数据条，负向值红字
            '当日消耗(U)': {'data_bar': True, 'numfmt': '#,##0', 'negative_red': True},
            '当日消耗($)': {'data_bar': True, 'numfmt': '#,##0', 'negative_red': True},
            '总消耗(U)': {'data_bar': True, 'numfmt': '#,##0', 'negative_red': True},
            '注册成本': {'data_bar': False, 'numfmt': '#,##0.0'},
            '首充成本(U)': {'data_bar': False, 'numfmt': '#,##0.0'},
            '一级首充成本(U)': {'data_bar': False, 'numfmt': '#,##0.0'},
            '新增成本': {'data_bar': True, 'numfmt': '#,##0.0'},
            '付费/首充成本': {'data_bar': True, 'numfmt': '#,##0.0'},
            
            # 充值金额类列 - 有数据条
            '充值金额(U)': {'data_bar': True, 'numfmt': '#,##0'},
            '充值金额': {'data_bar': True, 'numfmt': '#,##0'},
            '首充充值金额(U)': {'data_bar': True, 'numfmt': '#,##0'},
            '首充金额': {'data_bar': True, 'numfmt': '#,##0'},
            '老用户充值金额(U)': {'data_bar': True, 'numfmt': '#,##0'},
            '非首充充值金额': {'data_bar': True, 'numfmt': '#,##0'},
            
            # 人均类列 - 有数据条
            '人均充值金额(U)': {'data_bar': True, 'numfmt': '#,##0.0'},
            '首充人均充值金额(U)': {'data_bar': True, 'numfmt': '#,##0.0'},
            '老用户人均充值金额(U)': {'data_bar': True, 'numfmt': '#,##0.0'},
            'ARPU': {'data_bar': True, 'numfmt': '#,##0.0'},
            
            # 比率类列 - 有数据条，百分比格式
            '老用户付费率': {'data_bar': True, 'numfmt': '0.0%'},
            '首充次日复充率': {'data_bar': True, 'numfmt': '0.0%'},
            '首充3日复充率': {'data_bar': True, 'numfmt': '0.0%'},
            '首充7日复充率': {'data_bar': True, 'numfmt': '0.0%'},
            '首充30日复充率': {'data_bar': True, 'numfmt': '0.0%'},
            '首充次日复登率': {'data_bar': True, 'numfmt': '0.0%'},
            '首充3日复登率': {'data_bar': True, 'numfmt': '0.0%'},
            '首充7日复登率': {'data_bar': True, 'numfmt': '0.0%'},
            '首充次日复投率': {'data_bar': True, 'numfmt': '0.0%'},
            '首充3日复投率': {'data_bar': True, 'numfmt': '0.0%'},
            '首充7日复投率': {'data_bar': True, 'numfmt': '0.0%'},
            '投充比': {'data_bar': True, 'numfmt': '0.0%'},
            '出入人数比': {'data_bar': False, 'numfmt': '0.0%'},
            '游戏盈亏投注比': {'data_bar': False, 'numfmt': '0.0%'},
            '彩金赠送充值比': {'data_bar': False, 'numfmt': '0.0%'},
            '提现率': {'data_bar': True, 'numfmt': '0.0%'},
            '首充提现率(人数)': {'data_bar': True, 'numfmt': '0.0%'},
            '首充提现率(金额)': {'data_bar': True, 'numfmt': '0.0%'},
            '老用户付费占比': {'data_bar': True, 'numfmt': '0.0%'},
            '活跃付费率': {'data_bar': True, 'numfmt': '0.0%'},
            '新增/首充率': {'data_bar': True, 'numfmt': '0.0%'},
            '裂变占比': {'data_bar': True, 'numfmt': '0.0%'},
            '首充数转化率': {'data_bar': True, 'numfmt': '0.0%'},
            
            # LTV类列 - 有数据条
            '14日LTV': {'data_bar': True, 'numfmt': '#,##0.0'},
            '30日LTV': {'data_bar': True, 'numfmt': '#,##0.0'},
            
            # 人数类列 - 有数据条，整数格式
            '新增注册人数': {'data_bar': True, 'numfmt': '#,##0'},
            '新增用户': {'data_bar': True, 'numfmt': '#,##0'},
            '首充人数': {'data_bar': True, 'numfmt': '#,##0'},
            '一级首充人数': {'data_bar': True, 'numfmt': '#,##0'},
            '充值人数': {'data_bar': True, 'numfmt': '#,##0'},
            '投注用户数': {'data_bar': False, 'numfmt': '#,##0'},
            '充投用户数': {'data_bar': False, 'numfmt': '#,##0'},
            '老用户登陆': {'data_bar': True, 'numfmt': '#,##0'},
            '活跃': {'data_bar': True, 'numfmt': '#,##0'},
            '首充付费人数': {'data_bar': True, 'numfmt': '#,##0'},
            '非首充人数': {'data_bar': True, 'numfmt': '#,##0'},
            '访问量': {'data_bar': True, 'numfmt': '#,##0'},
            '提现人数': {'data_bar': True, 'numfmt': '#,##0'},
            
            # 金额类列 - 有数据条
            '投注金额(U)': {'data_bar': True, 'numfmt': '#,##0'},
            '佣金金额(U)': {'data_bar': False, 'numfmt': '#,##0'},
            '总提现': {'data_bar': True, 'numfmt': '#,##0'},
            '提现金额': {'data_bar': True, 'numfmt': '#,##0'},
            
            # 充提差类列 - 有数据条，负向值红字
            '充提差': {'data_bar': True, 'numfmt': '#,##0', 'negative_red': True},
            '总充提差(U)': {'data_bar': True, 'numfmt': '#,##0', 'negative_red': True},
            '历史营收(历史充提差-历史消耗)': {'data_bar': False, 'numfmt': '#,##0', 'negative_red': True},
            '历史充提差': {'data_bar': False, 'numfmt': '#,##0', 'negative_red': True},
            '历史消耗': {'data_bar': False, 'numfmt': '#,##0'},
            
            # ROI/ROAS类列 - 有数据条，负向值红字
            '新增充值ROAS': {'data_bar': True, 'numfmt': '0.0%', 'negative_red': True},
            '老用户充值ROAS': {'data_bar': True, 'numfmt': '0.0%', 'negative_red': True},
            '总充值ROI': {'data_bar': True, 'numfmt': '0.0%', 'negative_red': True},
            '当日回本ROI': {'data_bar': True, 'numfmt': '0.0%', 'negative_red': True},
            
            # 留存矩阵列 - 有数据条
            '次日': {'data_bar': True, 'numfmt': '0.0%'},
            '3日': {'data_bar': True, 'numfmt': '0.0%'},
            '4日': {'data_bar': True, 'numfmt': '0.0%'},
            '5日': {'data_bar': True, 'numfmt': '0.0%'},
            '6日': {'data_bar': True, 'numfmt': '0.0%'},
            '7日': {'data_bar': True, 'numfmt': '0.0%'},
            '30日': {'data_bar': True, 'numfmt': '0.0%'},
            
            # 复合列 - 有数据条
            '首充（首充人均）': {'data_bar': True, 'numfmt': '#,##0.0'},
            '一级首充': {'data_bar': True, 'numfmt': '#,##0'},
            '非首充（老用户人均）': {'data_bar': True, 'numfmt': '#,##0.0'},
            '新增充值（充值人均）': {'data_bar': True, 'numfmt': '#,##0.0'},
            '一级新充': {'data_bar': True, 'numfmt': '#,##0'},
            '老用户充值': {'data_bar': True, 'numfmt': '#,##0'},
            '活跃充值': {'data_bar': True, 'numfmt': '#,##0'},
            '注册复登': {'data_bar': True, 'numfmt': '0.0%'},
            '首充复登': {'data_bar': True, 'numfmt': '0.0%'},
            '首充复充': {'data_bar': True, 'numfmt': '0.0%'},
        }
    
    def load_data(self):
        """加载数据"""
        print("正在加载数据...")
        
        # 模拟数据 - 实际使用时替换为真实数据加载
        data = {
            '日期': ['2025-10-15', '2025-10-16', '2025-10-17', '2025-10-18', '总计', '日均'],
            '方式': ['投放', '投放', '投放', '投放', '总计', '日均'],
            '当日消耗(U)': [15000, 18000, 12000, 16000, 61000, 15250],
            '注册成本': [15.5, 18.2, 12.8, 16.1, 15.65, 15.65],
            '首充成本(U)': [25.3, 30.1, 20.5, 26.7, 25.65, 25.65],
            '一级首充成本(U)': [28.5, 33.2, 23.1, 29.8, 28.65, 28.65],
            '充值金额(U)': [45000, 52000, 38000, 48000, 183000, 45750],
            '人均充值金额(U)': [150.0, 173.3, 126.7, 160.0, 152.5, 152.5],
            '老用户付费率': [0.15, 0.18, 0.12, 0.16, 0.1525, 0.1525],
            '14日LTV': [45.2, 52.1, 38.7, 48.3, 46.075, 46.075],
            '30日LTV': [68.5, 78.9, 58.2, 72.1, 69.425, 69.425],
            '首充次日复充率': [0.25, 0.28, 0.22, 0.26, 0.2525, 0.2525],
            '首充3日复充率': [0.35, 0.38, 0.32, 0.36, 0.3525, 0.3525],
            '首充7日复充率': [0.45, 0.48, 0.42, 0.46, 0.4525, 0.4525],
            '首充30日复充率': [0.55, 0.58, 0.52, 0.56, 0.5525, 0.5525],
            '新增注册人数': [1000, 1200, 800, 1100, 4100, 1025],
            '首充人数': [300, 360, 240, 320, 1220, 305],
            '一级首充人数': [250, 300, 200, 270, 1020, 255],
            '充值人数': [450, 540, 360, 480, 1830, 457.5],
            '投注用户数': [400, 480, 320, 430, 1630, 407.5],
            '充投用户数': [350, 420, 280, 370, 1420, 355],
            '首充次日复登率': [0.65, 0.68, 0.62, 0.66, 0.6525, 0.6525],
            '首充3日复登率': [0.75, 0.78, 0.72, 0.76, 0.7525, 0.7525],
            '首充7日复登率': [0.85, 0.88, 0.82, 0.86, 0.8525, 0.8525],
            '投注金额(U)': [25000, 30000, 20000, 27000, 102000, 25500],
            '出入人数比': [0.78, 0.82, 0.75, 0.80, 0.7875, 0.7875],
            '游戏盈亏投注比': [0.85, 0.88, 0.82, 0.86, 0.8525, 0.8525],
            '投充比': [0.56, 0.60, 0.52, 0.58, 0.565, 0.565],
            '佣金金额(U)': [5000, 6000, 4000, 5400, 20400, 5100],
            '彩金赠送充值比': [0.12, 0.15, 0.10, 0.13, 0.125, 0.125],
            '历史营收(历史充提差-历史消耗)': [25000, 30000, 20000, 27000, 102000, 25500],
            '历史充提差': [30000, 36000, 24000, 32000, 122000, 30500],
            '历史消耗': [5000, 6000, 4000, 5000, 20000, 5000],
        }
        
        return pd.DataFrame(data)
    
    def convert_to_numeric(self, value):
        """将文本转换为数值"""
        if pd.isna(value) or value == '':
            return 0
        
        if isinstance(value, (int, float)):
            return value
        
        # 处理百分比
        if isinstance(value, str) and '%' in value:
            try:
                return float(value.replace('%', '')) / 100
            except:
                return 0
        
        # 处理货币符号
        if isinstance(value, str) and '$' in value:
            try:
                return float(value.replace('$', '').replace(',', ''))
            except:
                return 0
        
        # 处理千分位
        if isinstance(value, str) and ',' in value:
            try:
                return float(value.replace(',', ''))
            except:
                return 0
        
        try:
            return float(value)
        except:
            return 0
    
    def create_excel_report(self, df, title, filename):
        """创建Excel报表 - 完全按照PDF样式"""
        print(f"正在生成 {title}...")
        
        wb = Workbook()
        ws = wb.active
        ws.title = title
        
        # 1. 添加抬头区
        self._add_header_section(ws, title)
        
        # 2. 写入数据
        start_row = 4
        for r in dataframe_to_rows(df, index=False, header=True):
            ws.append(r)
        
        # 3. 设置表头样式
        self._format_header(ws, start_row, len(df.columns))
        
        # 4. 设置数据格式
        self._format_data(ws, df, start_row)
        
        # 5. 设置斑马纹
        self._apply_zebra_striping(ws, df, start_row)
        
        # 6. 设置数据条
        self._apply_data_bars(ws, df, start_row)
        
        # 7. 设置负向值红字
        self._apply_negative_highlighting(ws, df, start_row)
        
        # 8. 设置Top1高亮
        self._apply_top1_highlighting(ws, df, start_row)
        
        # 9. 设置特殊行样式（总计/日均）
        self._format_special_rows(ws, df, start_row)
        
        # 10. 设置页面布局
        self._setup_page_layout(ws)
        
        # 11. 保存文件
        wb.save(filename)
        print(f"  {title} 已保存: {filename}")
    
    def _add_header_section(self, ws, title):
        """添加抬头区：标题+备注+汇率"""
        # 标题行
        ws.merge_cells('A1:K1')
        ws['A1'] = title
        ws['A1'].font = Font(name='Microsoft YaHei', size=18, bold=True, color='1F4E78')
        ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[1].height = 30
        
        # 备注行
        ws.merge_cells('A2:K2')
        ws['A2'] = "备注：10.12日消耗已更正，报表已同步产品端汇率18.1。"
        ws['A2'].font = Font(name='Microsoft YaHei', size=10)
        ws['A2'].alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[2].height = 20
        
        # 汇率行
        ws['K3'] = f"汇率 {self.EXCHANGE_RATE}"
        ws['K3'].font = Font(name='Microsoft YaHei', size=10, bold=True)
        ws['K3'].alignment = Alignment(horizontal='right', vertical='center')
        ws.row_dimensions[3].height = 20
    
    def _format_header(self, ws, start_row, num_cols):
        """设置表头样式：深蓝底白字"""
        header_fill = PatternFill(start_color=self.COLORS['NAVY'], end_color=self.COLORS['NAVY'], fill_type='solid')
        header_font = Font(name='Microsoft YaHei', size=11, bold=True, color='FFFFFF')
        header_alignment = Alignment(horizontal='center', vertical='center')
        thin_border = Border(
            left=Side(style='thin', color='000000'),
            right=Side(style='thin', color='000000'),
            top=Side(style='thin', color='000000'),
            bottom=Side(style='thin', color='000000')
        )
        
        for col in range(1, num_cols + 1):
            cell = ws.cell(row=start_row, column=col)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_alignment
            cell.border = thin_border
        
        ws.row_dimensions[start_row].height = 22
    
    def _format_data(self, ws, df, start_row):
        """设置数据格式：数值+格式"""
        for col_idx, col_name in enumerate(df.columns, 1):
            config = self.column_configs.get(col_name, {})
            numfmt = config.get('numfmt', 'General')
            
            for row_idx in range(start_row + 1, start_row + len(df) + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                
                # 转换数值
                value = df.iloc[row_idx - start_row - 1, col_idx - 1]
                numeric_value = self.convert_to_numeric(value)
                
                # 设置数值和格式
                if numeric_value != 0 or value == 0:
                    cell.value = numeric_value
                    cell.number_format = numfmt
                else:
                    cell.value = value
                
                # 设置边框
                cell.border = Border(
                    left=Side(style='thin', color='000000'),
                    right=Side(style='thin', color='000000'),
                    top=Side(style='thin', color='000000'),
                    bottom=Side(style='thin', color='000000')
                )
    
    def _apply_zebra_striping(self, ws, df, start_row):
        """应用斑马纹：奇行浅蓝，偶行更浅蓝"""
        odd_fill = PatternFill(start_color=self.COLORS['BLUE_LIGHT'], end_color=self.COLORS['BLUE_LIGHT'], fill_type='solid')
        even_fill = PatternFill(start_color=self.COLORS['BLUE_LIGHTER'], end_color=self.COLORS['BLUE_LIGHTER'], fill_type='solid')
        
        for row_idx in range(start_row + 1, start_row + len(df) + 1):
            for col_idx in range(1, len(df.columns) + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                
                # 跳过特殊行（总计/日均）
                if row_idx - start_row - 1 < len(df):
                    row_data = df.iloc[row_idx - start_row - 1]
                    if row_data.iloc[0] in ['总计', '日均']:
                        continue
                
                # 应用斑马纹
                if (row_idx - start_row) % 2 == 1:  # 奇行
                    cell.fill = odd_fill
                else:  # 偶行
                    cell.fill = even_fill
    
    def _apply_data_bars(self, ws, df, start_row):
        """应用数据条：蓝色系，按列类型设置范围"""
        for col_idx, col_name in enumerate(df.columns, 1):
            config = self.column_configs.get(col_name, {})
            if not config.get('data_bar', False):
                continue
            
            # 计算列范围
            values = []
            for row_idx in range(start_row + 1, start_row + len(df) + 1):
                if row_idx - start_row - 1 < len(df):
                    value = df.iloc[row_idx - start_row - 1, col_idx - 1]
                    numeric_value = self.convert_to_numeric(value)
                    if numeric_value > 0:
                        values.append(numeric_value)
            
            if not values:
                continue
            
            min_val = min(values)
            max_val = max(values)
            
            # 设置数据条范围
            if 'pct' in config.get('numfmt', '') or '%' in col_name:
                # 百分比列：0-1范围
                data_bar = DataBarRule(
                    start_type='num', start_value=0,
                    end_type='num', end_value=1,
                    color=self.COLORS['BLUE'],
                    showValue=True,
                    minLength=None,
                    maxLength=None
                )
            else:
                # 数值列：min-max范围
                data_bar = DataBarRule(
                    start_type='num', start_value=min_val,
                    end_type='num', end_value=max_val,
                    color=self.COLORS['BLUE'],
                    showValue=True,
                    minLength=None,
                    maxLength=None
                )
            
            # 应用数据条
            col_letter = chr(64 + col_idx)
            start_cell = f"{col_letter}{start_row + 1}"
            end_cell = f"{col_letter}{start_row + len(df)}"
            range_string = f"{start_cell}:{end_cell}"
            ws.conditional_formatting.add(CellRange(range_string), data_bar)
    
    def _apply_negative_highlighting(self, ws, df, start_row):
        """应用负向值红字"""
        for col_idx, col_name in enumerate(df.columns, 1):
            config = self.column_configs.get(col_name, {})
            if not config.get('negative_red', False):
                continue
            
            # 负向值条件格式
            negative_rule = CellIsRule(
                operator='lessThan',
                formula=['0'],
                font=Font(color=self.COLORS['NEG_TXT']),
                fill=PatternFill(start_color=self.COLORS['NEG_FILL'], end_color=self.COLORS['NEG_FILL'], fill_type='solid')
            )
            
            col_letter = chr(64 + col_idx)
            start_cell = f"{col_letter}{start_row + 1}"
            end_cell = f"{col_letter}{start_row + len(df)}"
            range_string = f"{start_cell}:{end_cell}"
            ws.conditional_formatting.add(CellRange(range_string), negative_rule)
    
    def _apply_top1_highlighting(self, ws, df, start_row):
        """应用Top1深蓝高亮"""
        for col_idx, col_name in enumerate(df.columns, 1):
            config = self.column_configs.get(col_name, {})
            if not config.get('data_bar', False):
                continue
            
            # 计算每列的最大值
            values = []
            for row_idx in range(start_row + 1, start_row + len(df) + 1):
                if row_idx - start_row - 1 < len(df):
                    value = df.iloc[row_idx - start_row - 1, col_idx - 1]
                    numeric_value = self.convert_to_numeric(value)
                    if numeric_value > 0:
                        values.append((row_idx, numeric_value))
            
            if not values:
                continue
            
            # 找到最大值
            max_value = max(values, key=lambda x: x[1])[1]
            
            # 为最大值设置深蓝高亮
            for row_idx, value in values:
                if value == max_value:
                    cell = ws.cell(row=row_idx, column=col_idx)
                    cell.fill = PatternFill(start_color=self.COLORS['TOP1_FILL'], end_color=self.COLORS['TOP1_FILL'], fill_type='solid')
                    cell.font = Font(name='Microsoft YaHei', size=10, bold=True, color=self.COLORS['TOP1_TEXT'])
    
    def _format_special_rows(self, ws, df, start_row):
        """设置特殊行样式：总计/日均"""
        total_fill = PatternFill(start_color=self.COLORS['TOTAL_FILL'], end_color=self.COLORS['TOTAL_FILL'], fill_type='solid')
        avg_fill = PatternFill(start_color=self.COLORS['AVG_FILL'], end_color=self.COLORS['AVG_FILL'], fill_type='solid')
        
        for row_idx in range(start_row + 1, start_row + len(df) + 1):
            if row_idx - start_row - 1 < len(df):
                row_data = df.iloc[row_idx - start_row - 1]
                if row_data.iloc[0] == '总计':
                    for col_idx in range(1, len(df.columns) + 1):
                        cell = ws.cell(row=row_idx, column=col_idx)
                        cell.fill = total_fill
                        cell.font = Font(name='Microsoft YaHei', size=10, bold=True)
                elif row_data.iloc[0] == '日均':
                    for col_idx in range(1, len(df.columns) + 1):
                        cell = ws.cell(row=row_idx, column=col_idx)
                        cell.fill = avg_fill
                        cell.font = Font(name='Microsoft YaHei', size=10, italic=True)
    
    def _setup_page_layout(self, ws):
        """设置页面布局：横向+表头重复+边距"""
        ws.page_setup.orientation = 'landscape'
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        
        # 设置边距
        ws.page_margins = PageMargins(
            left=0.8, right=0.8, top=1.0, bottom=1.0,
            header=0.5, footer=0.5
        )
        
        # 设置打印标题行
        ws.print_title_rows = '4:4'  # 表头行重复
    
    def create_pdf_report(self, df, title, filename):
        """创建PDF报表 - 完全按照PDF样式"""
        print(f"正在生成 {title} PDF...")
        
        # 设置页面尺寸
        fig_width = 11.69 if '明细' in title else 8.27
        fig_height = 8.27 if '明细' in title else 11.69
        
        fig, ax = plt.subplots(figsize=(fig_width, fig_height))
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 10)
        ax.axis('off')
        
        # 添加标题
        ax.text(5, 9.5, title, fontsize=18, fontweight='bold', 
                color='#1F4E78', ha='center', va='center')
        
        # 添加备注
        ax.text(5, 9.0, "备注：10.12日消耗已更正，报表已同步产品端汇率18.1。", 
                fontsize=10, ha='center', va='center')
        
        # 添加汇率
        ax.text(9.5, 8.5, f"汇率 {self.EXCHANGE_RATE}", 
                fontsize=10, fontweight='bold', ha='right', va='center')
        
        # 创建表格
        table_data = [df.columns.tolist()] + df.values.tolist()
        
        # 计算表格位置
        table_height = len(table_data) * 0.3
        table_width = len(df.columns) * 0.8
        start_x = (10 - table_width) / 2
        start_y = 8.0 - table_height
        
        # 绘制表格
        for i, row in enumerate(table_data):
            for j, cell_value in enumerate(row):
                x = start_x + j * 0.8
                y = start_y + (len(table_data) - i - 1) * 0.3
                
                # 设置单元格样式
                if i == 0:  # 表头
                    bg_color = '#1F4E78'
                    text_color = 'white'
                    font_weight = 'bold'
                elif i >= len(table_data) - 2:  # 总计/日均行
                    bg_color = '#D9E1F2' if '总计' in str(cell_value) else '#EDEFF7'
                    text_color = 'black'
                    font_weight = 'bold' if '总计' in str(cell_value) else 'normal'
                else:  # 数据行
                    bg_color = '#E9F0F8' if i % 2 == 1 else '#F6FAFF'
                    text_color = 'black'
                    font_weight = 'normal'
                
                # 绘制单元格
                rect = patches.Rectangle((x, y), 0.8, 0.3, 
                                       linewidth=0.5, edgecolor='black', 
                                       facecolor=bg_color)
                ax.add_patch(rect)
                
                # 添加文本
                ax.text(x + 0.4, y + 0.15, str(cell_value), 
                       fontsize=8, ha='center', va='center',
                       color=text_color, fontweight=font_weight)
        
        plt.tight_layout()
        plt.savefig(filename, dpi=300, bbox_inches='tight', 
                   facecolor='white', edgecolor='none')
        plt.close()
        
        print(f"  {title} PDF 已保存: {filename}")
    
    def generate_all_reports(self):
        """生成所有报表"""
        print("开始生成VNL报表...")
        
        # 加载数据
        df = self.load_data()
        
        # 生成Excel报表
        reports = [
            ("VNL投放日报", "产品二-VNL投放日报-1015.xlsx"),
            ("VNL短信日报", "产品二-VNL短信日报-1015.xlsx"),
            ("VNL网红日报", "产品二-VNL网红日报-1015.xlsx"),
            ("VNL投放明细", "产品二-VNL投放明细-1015.xlsx"),
            ("VNL大盘日报", "产品二-VNL日报-1015.xlsx")
        ]
        
        for title, filename in reports:
            self.create_excel_report(df, title, filename)
        
        # 生成PDF报表
        pdf_reports = [
            ("VNL投放日报", "产品二-VNL投放日报-1015.pdf"),
            ("VNL短信日报", "产品二-VNL短信日报-1015.pdf"),
            ("VNL网红日报", "产品二-VNL网红日报-1015.pdf"),
            ("VNL投放明细", "产品二-VNL投放明细-1015.pdf"),
            ("VNL大盘日报", "产品二-VNL日报-1015.pdf")
        ]
        
        for title, filename in pdf_reports:
            self.create_pdf_report(df, title, filename)
        
        print("所有报表生成完成！")

def main():
    generator = VNLReportGenerator()
    generator.generate_all_reports()

if __name__ == "__main__":
    main()
