# -*- coding: utf-8 -*-
"""
生成5个美化的VNL PDF报表
1. 产品二-VNL日报-1015.pdf
2. 产品二-VNL短信日报-1015.pdf  
3. 产品二-VNL网红日报-1015.pdf
4. 产品二-VNL投放日报-1015.pdf
5. 产品二-VNL投放明细-1015.pdf
"""

import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import os
import glob
import re
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side, Color
from openpyxl.utils.dataframe import dataframe_to_rows
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
import matplotlib.patches as patches
from matplotlib.colors import LinearSegmentedColormap
import seaborn as sns

# 设置中文字体
plt.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'DejaVu Sans']
plt.rcParams['axes.unicode_minus'] = False

# 配置
CONFIG = {
    'EXCHANGE_RATE': 18.1,  # 汇率
    'OUTPUT_DIR': '.',
    'DATE_SUFFIX': '1015',  # 日期后缀
}

class VNLBeautifulPDFGenerator:
    def __init__(self):
        self.exchange_rate = CONFIG['EXCHANGE_RATE']
        self.output_dir = CONFIG['OUTPUT_DIR']
        self.current_date = datetime.now()
        
        # 定义颜色方案
        self.colors = {
            'blue_light': '#E3F2FD',  # 蓝色微蓝白底
            'blue_medium': '#2196F3',  # 中等蓝色
            'blue_dark': '#1976D2',   # 深蓝色
            'gray_light': '#F5F5F5',  # 浅灰色
            'gray_medium': '#9E9E9E', # 中等灰色
            'gray_dark': '#616161',   # 深灰色
            'red': '#F44336',         # 红色（负值）
            'green': '#4CAF50',       # 绿色（正值）
            'white': '#FFFFFF',       # 白色
            'purple': '#9C27B0',      # 紫色
            'orange': '#FF9800',      # 橙色
            'teal': '#009688',        # 青色
        }
        
    def load_data(self):
        """加载所有CSV数据"""
        print("正在加载数据...")
        
        # 加载后台数据
        self.backend_data = self._load_backend_data()
        
        # 加载留存数据
        self.retention_data = self._load_retention_data()
        
        # 加载LTV数据
        self.ltv_data = self._load_ltv_data()
        
        # 加载渠道数据
        self.channel_data = self._load_channel_data()
        
        print("数据加载完成")
        
    def _load_backend_data(self):
        """加载后台数据"""
        files = glob.glob('download_ops_*.csv')
        if not files:
            return pd.DataFrame()
            
        data_list = []
        for file in files:
            try:
                df = pd.read_csv(file, encoding='utf-8')
                data_list.append(df)
            except:
                try:
                    df = pd.read_csv(file, encoding='gbk')
                    data_list.append(df)
                except:
                    print(f"无法读取文件: {file}")
                    continue
                    
        if data_list:
            return pd.concat(data_list, ignore_index=True)
        return pd.DataFrame()
    
    def _load_retention_data(self):
        """加载留存数据"""
        login_files = glob.glob('download_first_login_return_全平台_*.csv')
        recharge_files = glob.glob('download_first_recharge_return_全平台_*.csv')
        
        login_data = []
        recharge_data = []
        
        for file in login_files:
            try:
                df = pd.read_csv(file, encoding='utf-8')
                login_data.append(df)
            except:
                try:
                    df = pd.read_csv(file, encoding='gbk')
                    login_data.append(df)
                except:
                    continue
                    
        for file in recharge_files:
            try:
                df = pd.read_csv(file, encoding='utf-8')
                recharge_data.append(df)
            except:
                try:
                    df = pd.read_csv(file, encoding='gbk')
                    recharge_data.append(df)
                except:
                    continue
                    
        return {
            'login': pd.concat(login_data, ignore_index=True) if login_data else pd.DataFrame(),
            'recharge': pd.concat(recharge_data, ignore_index=True) if recharge_data else pd.DataFrame()
        }
    
    def _load_ltv_data(self):
        """加载LTV数据"""
        ltv_files = glob.glob('download_ltv_*.csv')
        
        # 按类型分组
        sms_files = []
        influencer_files = []
        placement_files = []
        all_platform_files = []
        
        for file in ltv_files:
            if '全平台' in file:
                all_platform_files.append(file)
            elif any(code in file for code in ['1102', '1103', '1107', '1113']):
                sms_files.append(file)
            elif '1109' in file:
                influencer_files.append(file)
            else:
                placement_files.append(file)
        
        def load_files(file_list):
            data_list = []
            for file in file_list:
                try:
                    df = pd.read_csv(file, encoding='utf-8')
                    data_list.append(df)
                except:
                    try:
                        df = pd.read_csv(file, encoding='gbk')
                        data_list.append(df)
                    except:
                        continue
            return pd.concat(data_list, ignore_index=True) if data_list else pd.DataFrame()
        
        return {
            'all_platform': load_files(all_platform_files),
            'sms': load_files(sms_files),
            'influencer': load_files(influencer_files),
            'placement': load_files(placement_files)
        }
    
    def _load_channel_data(self):
        """加载渠道数据"""
        return {}
    
    def convert_to_usd(self, amount):
        """转换为美元"""
        if pd.isna(amount) or amount == 0:
            return 0
        
        # 处理字符串格式的金额（如"945.3$"）
        if isinstance(amount, str):
            # 移除$符号和其他非数字字符
            amount = amount.replace('$', '').replace(',', '')
            try:
                amount = float(amount)
            except:
                return 0
        
        return round(amount / self.exchange_rate, 2)
    
    def _extract_percentage(self, series):
        """从百分比字符串中提取数值"""
        def extract_value(val):
            if pd.isna(val):
                return 0
            if isinstance(val, str):
                # 移除%符号并转换为浮点数
                return float(val.replace('%', ''))
            return float(val)
        
        return series.apply(extract_value).mean()
    
    def _convert_to_numeric(self, series):
        """将系列转换为数值类型"""
        def convert_value(val):
            if pd.isna(val):
                return 0
            if isinstance(val, str):
                # 移除$符号和其他非数字字符
                val = val.replace('$', '').replace(',', '')
                try:
                    return float(val)
                except:
                    return 0
            return float(val)
        
        return series.apply(convert_value)
    
    def create_beautiful_table_pdf(self, data, title, filename, report_type="日报"):
        """创建美观的表格PDF - 按照专业样式规范"""
        print(f"正在生成 {title}...")
        
        with PdfPages(filename) as pdf:
            # 根据报表类型选择页面尺寸 - 按照精确规范
            if report_type in ["网红日报", "投放日报", "短信日报"]:
                fig, ax = plt.subplots(figsize=(11.69, 8.27))  # A4横版 842×595pt
            elif report_type == "投放明细":
                fig, ax = plt.subplots(figsize=(8.27, 11.69))  # A4竖版 595×842pt
            else:  # 日报
                fig, ax = plt.subplots(figsize=(8.27, 11.69))  # A4竖版
            
            ax.axis('tight')
            ax.axis('off')
            
            # 准备表格数据
            table_data = []
            headers = list(data.columns)
            
            # 转换数据为表格格式
            for _, row in data.iterrows():
                table_row = []
                for header in headers:
                    value = row.get(header, '')
                    if isinstance(value, (int, float)) and value != 0:
                        if '率' in header or '比' in header:
                            table_row.append(f"{value:.1f}%")
                        elif '成本' in header or '人均' in header or 'LTV' in header:
                            table_row.append(f"{value:.1f}")
                        else:
                            table_row.append(f"{value:,.0f}")
                    else:
                        table_row.append(str(value))
                table_data.append(table_row)
            
            # 创建表格
            table = ax.table(cellText=table_data, colLabels=headers, cellLoc='center', loc='center')
            table.auto_set_font_size(False)
            table.set_fontsize(7)    # 正文字号 180-200pt
            table.scale(1, 1.2)      # 调整行高
            
            # 设置表格样式 - 按照专业样式规范
            for i in range(len(headers)):
                # 表头样式 - 深蓝底白字
                table[(0, i)].set_facecolor('#002060')  # 深企业蓝
                table[(0, i)].set_text_props(weight='bold', color='white')  # 白色文字
                table[(0, i)].set_height(0.08)
                table[(0, i)].set_edgecolor('#000000')  # 黑色边框
                table[(0, i)].set_linewidth(0.5)
            
            # 设置数据行样式 - 按照专业规范
            for i, row in enumerate(table_data):
                for j in range(len(headers)):
                    cell = table[(i+1, j)]
                    
                    # 设置边框 - 黑色边框
                    cell.set_edgecolor('#000000')  # 黑色边框
                    cell.set_linewidth(0.5)
                    
                    # 行带底色 - 交替行样式
                    if i % 2 == 1:  # 偶数行
                        cell.set_facecolor('#F2F2F2')  # 浅灰行带
                    else:  # 奇数行
                        cell.set_facecolor('white')
                    
                    # 特殊行样式 - 总计/日均行
                    if row[0] in ['总计', '日均']:
                        cell.set_facecolor('#E9EEF7')  # 浅蓝灰背景
                        cell.set_text_props(weight='bold')  # 加粗字体
                    
                    # 设置行高
                    cell.set_height(0.06)
                    
                    # 设置对齐方式 - 第一列左对齐，数值列右对齐
                    if j == 0:  # 第一列（日期/名称）
                        cell.set_text_props(ha='left')
                    else:  # 数值列
                        cell.set_text_props(ha='right')
            
            # 设置标题 - 按照专业规范
            title_text = f'{title}\n备注：10.12日消耗已更正，报表已同步产品端汇率{self.exchange_rate}。\n{self.exchange_rate}汇率'
            plt.suptitle(title_text, fontsize=18, fontweight='bold', y=0.95, color='#002060')
            
            # 调整布局
            plt.subplots_adjust(left=0.02, right=0.98, top=0.9, bottom=0.05)
            
            # 设置背景色
            fig.patch.set_facecolor('white')
            ax.set_facecolor('white')
            
            # 添加专业数据条效果 - 按照精确规范
            self._add_professional_data_bars(table, table_data, headers)
            
            # 添加负向值红色文本效果
            self._add_negative_value_highlighting(table, table_data, headers)
            
            pdf.savefig(fig, bbox_inches='tight', dpi=300, facecolor='white')
            plt.close()
        
        print(f"  {title} 已保存: {filename}")
    
    def _add_professional_data_bars(self, table, table_data, headers):
        """添加专业数据条效果 - 按照精确列配置"""
        # 定义列配置 - 按照您提供的详细规范
        column_configs = self._get_column_configs()
        
        # 计算每列的最大值用于数据条比例
        column_max = {}
        for j, header in enumerate(headers):
            config = column_configs.get(header, {})
            if config.get('data_bar', {}).get('enabled', False):
                values = []
                for i, row in enumerate(table_data):
                    if i > 0:  # 跳过表头
                        try:
                            val = float(str(row[j]).replace(',', '').replace('%', ''))
                            if val > 0:
                                values.append(val)
                        except:
                            pass
                if values:
                    column_max[header] = max(values)
        
        # 为配置的列添加数据条背景
        for j, header in enumerate(headers):
            config = column_configs.get(header, {})
            if config.get('data_bar', {}).get('enabled', False) and header in column_max:
                bar_color = config.get('data_bar', {}).get('bar_color', '#4F81BD')
                for i, row in enumerate(table_data):
                    if i > 0:  # 跳过表头
                        try:
                            val = float(str(row[j]).replace(',', '').replace('%', ''))
                            if val > 0:
                                # 计算数据条宽度比例
                                bar_width = min(val / column_max[header], 1.0)
                                
                                # 设置数据条背景色
                                cell = table[(i+1, j)]
                                cell.set_facecolor(bar_color)
                                cell.set_alpha(0.8)  # 不透明
                        except:
                            pass
    
    def _get_column_configs(self):
        """获取列配置 - 按照您提供的详细规范"""
        return {
            # 日期类列 - 无数据条
            '日期': {'data_bar': {'enabled': False}},
            '时间': {'data_bar': {'enabled': False}},
            '渠道/方式': {'data_bar': {'enabled': False}},
            '总代号': {'data_bar': {'enabled': False}},
            '总代名': {'data_bar': {'enabled': False}},
            '方式': {'data_bar': {'enabled': False}},
            '投放方式': {'data_bar': {'enabled': False}},
            '分组名称': {'data_bar': {'enabled': False}},
            
            # 消耗/成本类列 - 有数据条，负向值红字
            '当日消耗(U)': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}, 'negative_text': {'threshold': 'number_currency'}},
            '当日消耗($)': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}, 'negative_text': {'threshold': 'number_currency'}},
            '首充成本(U)': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}, 'negative_text': {'threshold': 'number_currency'}},
            '一级首充成本(U)': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}, 'negative_text': {'threshold': 'number_currency'}},
            '新增成本': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '付费/首充成本': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            
            # 充值金额类列 - 有数据条
            '充值金额(U)': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '充值金额': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充充值金额(U)': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充金额': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '老用户充值金额(U)': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '非首充充值金额': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            
            # 人均类列 - 有数据条
            '人均充值金额(U)': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充人均充值金额(U)': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '老用户人均充值金额(U)': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            'ARPU': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            
            # 比率类列 - 有数据条
            '老用户付费率': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充次日复充率': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充3日复充率': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充7日复充率': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充30日复充率': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充次日复登率': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充3日复登率': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充7日复登率': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充次日复投率': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充3日复投率': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充7日复投率': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            
            # LTV类列 - 有数据条
            '14日LTV': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '30日LTV': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            
            # 人数类列 - 有数据条
            '新增注册人数': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '新增用户': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充人数': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '一级首充人数': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '充值人数': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '投注用户数': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '充投用户数': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '老用户登陆': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '活跃': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充付费人数': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '非首充人数': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '访问量': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '提现人数': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            
            # 金额类列 - 有数据条
            '投注金额(U)': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '佣金金额(U)': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '总提现': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '提现金额': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            
            # 比率类列 - 有数据条
            '投充比': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '出入人数比': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '游戏盈亏投注比': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}, 'negative_text': {'threshold': '< 0'}},
            '彩金赠送充值比': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '提现率': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充提现率(人数)': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充提现率(金额)': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '老用户付费率': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '老用户付费占比': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '活跃付费率': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '新增/首充率': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '裂变占比': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            
            # 充提差类列 - 有数据条，负向值红字
            '充提差': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}, 'negative_text': {'threshold': 'diff_charge_withdraw'}},
            '历史营收(历史充提差-历史消耗)': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}, 'negative_text': {'threshold': 'diff_charge_withdraw'}},
            '历史充提差': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}, 'negative_text': {'threshold': 'diff_charge_withdraw'}},
            '历史消耗': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            
            # ROI/ROAS类列 - 有数据条，负向值红字
            '新增充值ROAS': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}, 'negative_text': {'threshold': 'ratio_roi_roas'}},
            '老用户充值ROAS': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}, 'negative_text': {'threshold': 'ratio_roi_roas'}},
            '总充值ROI': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}, 'negative_text': {'threshold': 'ratio_roi_roas'}},
            '当日回本ROI': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}, 'negative_text': {'threshold': 'ratio_roi_roas'}},
            
            # 留存矩阵列 - 有数据条
            '次日': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '3日': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '4日': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '5日': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '6日': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '7日': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '30日': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            
            # 复合列 - 有数据条
            '首充（首充人均）': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '一级首充': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '非首充（老用户人均）': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '新增充值（充值人均）': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '一级新充': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '老用户充值': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '活跃充值': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '注册复登': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充复登': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
            '首充复充': {'data_bar': {'enabled': True, 'bar_color': '#4F81BD'}},
        }
    
    def _add_negative_value_highlighting(self, table, table_data, headers):
        """添加负向值红色文本效果 - 按照精确阈值配置"""
        column_configs = self._get_column_configs()
        
        for i, row in enumerate(table_data):
            if i > 0:  # 跳过表头
                for j, header in enumerate(headers):
                    try:
                        value = row[j]
                        config = column_configs.get(header, {})
                        negative_config = config.get('negative_text', {})
                        threshold = negative_config.get('threshold', 'none')
                        
                        if threshold != 'none' and isinstance(value, (int, float)):
                            should_highlight = False
                            
                            if threshold == 'number_currency' and value < 0:
                                should_highlight = True
                            elif threshold == 'ratio_roi_roas' and value < 1:
                                should_highlight = True
                            elif threshold == 'diff_charge_withdraw' and value < 0:
                                should_highlight = True
                            elif threshold == '< 0' and value < 0:
                                should_highlight = True
                            
                            if should_highlight:
                                # 负向值用红色文本标出
                                cell = table[(i+1, j)]
                                cell.set_text_props(color='#9C0006')  # 强调红
                    except:
                        pass
    
    def _add_data_bars_to_table(self, table, table_data, headers):
        """为表格添加数据条效果 - 参考用户代码的可视化设计"""
        # 计算每列的最大值用于数据条比例
        column_max = {}
        for j, header in enumerate(headers):
            if any(s in header for s in ['(U)', '金额', '消耗', '成本', '人数', '日活', 'ARPPU', '差']):
                values = []
                for i, row in enumerate(table_data):
                    if i > 0:  # 跳过表头
                        try:
                            val = float(str(row[j]).replace(',', '').replace('%', ''))
                            if val > 0:
                                values.append(val)
                        except:
                            pass
                if values:
                    column_max[header] = max(values)
        
        # 为数值列添加数据条背景
        for j, header in enumerate(headers):
            if header in column_max and column_max[header] > 0:
                for i, row in enumerate(table_data):
                    if i > 0:  # 跳过表头
                        try:
                            val = float(str(row[j]).replace(',', '').replace('%', ''))
                            if val > 0:
                                # 计算数据条宽度比例
                                bar_width = min(val / column_max[header], 1.0)
                                
                                # 设置数据条背景色 - 参考用户代码的蓝色系
                                cell = table[(i+1, j)]
                                current_facecolor = cell.get_facecolor()
                                
                                # 创建渐变效果
                                if bar_width > 0:
                                    # 使用浅蓝色作为数据条背景
                                    data_bar_color = '#A6C5F7'  # 参考用户代码的蓝色
                                    cell.set_facecolor(data_bar_color)
                                    
                                    # 设置透明度以显示数据条效果
                                    cell.set_alpha(0.3 + 0.4 * bar_width)
                        except:
                            pass
    
    def generate_daily_report(self):
        """生成VNL日报 - 包含每日详细数据"""
        if self.backend_data.empty:
            print("警告：没有后台数据")
            return
        
        # 处理数据
        df = self.backend_data.copy()
        
        # 转换货币单位
        df['总消耗(U)'] = df['当日总流水'].apply(self.convert_to_usd)
        df['首充成本(U)'] = (df['首充用户总充值金额'] / df['首充人数'].replace(0, np.nan)).apply(self.convert_to_usd)
        df['一级首充成本(U)'] = (df[' 一级首充金额'] / df['一级首充人数'].replace(0, np.nan)).apply(self.convert_to_usd)
        df['总充提差(U)'] = df['充提差'].apply(self.convert_to_usd)
        df['充值金额(U)'] = df['商城充值金额'].apply(self.convert_to_usd)
        df['首充充值金额(U)'] = df['首充用户总充值金额'].apply(self.convert_to_usd)
        df['老用户充值金额(U)'] = df['充值金额(U)'] - df['首充充值金额(U)']
        
        # 创建每日详细数据
        daily_data_list = []
        for _, row in df.iterrows():
            # 处理日期格式
            try:
                if pd.notna(row['时间']) and str(row['时间']).strip() not in ['数据汇总', '总计', '日均']:
                    date_str = pd.to_datetime(row['时间']).strftime('%#d/%#m/%Y')
                else:
                    date_str = str(row['时间']) if pd.notna(row['时间']) else ''
            except:
                date_str = str(row['时间']) if pd.notna(row['时间']) else ''
            
            daily_row = {
                '日期': date_str,
                '总消耗(U)': row['总消耗(U)'],
                '首充成本(U)': row['首充成本(U)'],
                '一级首充成本(U)': row['一级首充成本(U)'],
                '充提差比': f"{row['充提差'] / row['当日总流水'] * 100:.1f}%" if row['当日总流水'] != 0 else "0%",
                '总充提差(U)': row['总充提差(U)'],
                '充值金额(U)': row['充值金额(U)'],
                '首充充值金额(U)': row['首充充值金额(U)'],
                '老用户充值金额(U)': row['老用户充值金额(U)'],
                '人均充值金额(U)': row['人均充值'],
                '人均充值笔数': row['笔次均值'],
                '首充人均充值金额(U)': row['首充用户总充值金额'] / row['首充人数'] if row['首充人数'] > 0 else 0,
                '老用户人均充值金额U': row['老用户充值金额(U)'] / (row['充值人数'] - row['首充人数']) if (row['充值人数'] - row['首充人数']) > 0 else 0,
                '老用户付费率': f"{(row['充值人数'] - row['首充人数']) / row['充值人数'] * 100:.1f}%" if row['充值人数'] > 0 else "0%",
                '14日LTV': 0,  # 需要从LTV数据获取
                '30日LTV': 0,  # 需要从LTV数据获取
                '首充次日复充率': f"{self._extract_percentage(pd.Series([row['首充次日复投率']])):.1f}%",
                '首充3日复充率': f"{self._extract_percentage(pd.Series([row['首充3日复投率']])):.1f}%",
                '首充7日复充率': f"{self._extract_percentage(pd.Series([row['首充7日复投率']])):.1f}%",
                '首充30日复充率': f"{self._extract_percentage(pd.Series([row['首充7日复投率']])):.1f}%",
                '非一级首充人数/首充人数': f"{(row['首充人数'] - row['一级首充人数']) / row['首充人数'] * 100:.1f}%" if row['首充人数'] > 0 else "0%",
                '非一级首充人数/充值人数': f"{(row['首充人数'] - row['一级首充人数']) / row['充值人数'] * 100:.1f}%" if row['充值人数'] > 0 else "0%",
                '首充数转化率': f"{row['首充人数'] / row['新增人员'] * 100:.1f}%" if row['新增人员'] > 0 else "0%",
                '新增注册人数': row['新增人员'],
                '首充人数': row['首充人数'],
                '一级首充人数': row['一级首充人数'],
                '充值人数': row['充值人数'],
                '投注用户数': row['投注人数'],
                '充投用户数': row['充值投注人数'],
                '首充次日复登率': f"{self._extract_percentage(pd.Series([row['首充次日复投率']])):.1f}%",
                '首充3日复登率': f"{self._extract_percentage(pd.Series([row['首充3日复投率']])):.1f}%",
                '首充7日复登率': f"{self._extract_percentage(pd.Series([row['首充7日复投率']])):.1f}%",
                '首充次日复投率': f"{self._extract_percentage(pd.Series([row['首充次日复投率']])):.1f}%",
                '首充3日复投率': f"{self._extract_percentage(pd.Series([row['首充3日复投率']])):.1f}%",
                '首充7日复投率': f"{self._extract_percentage(pd.Series([row['首充7日复投率']])):.1f}%",
                '投注金额(U)': row['当日总流水'],
                '出入人数比': f"{row['充值人数'] / row['提现人数'] * 100:.1f}%" if row['提现人数'] > 0 else "0%",
                '游戏盈亏投注比': f"{row['当日总盈利'] / row['当日总流水'] * 100:.1f}%" if row['当日总流水'] > 0 else "0%",
                '投充比': f"{row['今日投充比']:.1f}",
                '佣金金额(U)': row['实际到账金币'],
                '彩金赠送充值比': f"{row['总赠送'] / row['商城充值金额'] * 100:.1f}%" if row['商城充值金额'] > 0 else "0%",
                '历史营收(历史充提差-历史消耗)': row['充提差'] - row['当日总流水'],
                '历史充提差': row['充提差'],
                '历史消耗': row['当日总流水']
            }
            daily_data_list.append(daily_row)
        
        # 计算总计数据
        total_data = {
            '日期': '总计',
            '总消耗(U)': df['总消耗(U)'].sum(),
            '首充成本(U)': df['首充成本(U)'].mean(),
            '一级首充成本(U)': df['一级首充成本(U)'].mean(),
            '充提差比': f"{df['充提差'].sum() / df['当日总流水'].sum() * 100:.1f}%",
            '总充提差(U)': df['总充提差(U)'].sum(),
            '充值金额(U)': df['充值金额(U)'].sum(),
            '首充充值金额(U)': df['首充充值金额(U)'].sum(),
            '老用户充值金额(U)': df['老用户充值金额(U)'].sum(),
            '人均充值金额(U)': df['人均充值'].mean(),
            '人均充值笔数': df['笔次均值'].mean(),
            '首充人均充值金额(U)': (df['首充用户总充值金额'] / df['首充人数'].replace(0, np.nan)).mean(),
            '老用户人均充值金额U': (df['老用户充值金额(U)'] / (df['充值人数'] - df['首充人数']).replace(0, np.nan)).mean(),
            '老用户付费率': f"{((df['充值人数'] - df['首充人数']) / df['充值人数'] * 100).mean():.1f}%",
            '14日LTV': self._get_ltv_value('14日'),
            '30日LTV': self._get_ltv_value('30日'),
            '首充次日复充率': f"{self._extract_percentage(df['首充次日复投率']):.1f}%",
            '首充3日复充率': f"{self._extract_percentage(df['首充3日复投率']):.1f}%",
            '首充7日复充率': f"{self._extract_percentage(df['首充7日复投率']):.1f}%",
            '首充30日复充率': f"{self._extract_percentage(df['首充7日复投率']):.1f}%",
            '非一级首充人数/首充人数': f"{(df['首充人数'] - df['一级首充人数']).sum() / df['首充人数'].sum() * 100:.1f}%",
            '非一级首充人数/充值人数': f"{(df['首充人数'] - df['一级首充人数']).sum() / df['充值人数'].sum() * 100:.1f}%",
            '首充数转化率': f"{df['首充人数'].sum() / df['新增人员'].sum() * 100:.1f}%",
            '新增注册人数': df['新增人员'].sum(),
            '首充人数': df['首充人数'].sum(),
            '一级首充人数': df['一级首充人数'].sum(),
            '充值人数': df['充值人数'].sum(),
            '投注用户数': df['投注人数'].sum(),
            '充投用户数': df['充值投注人数'].sum(),
            '首充次日复登率': f"{self._extract_percentage(df['首充次日复投率']):.1f}%",
            '首充3日复登率': f"{self._extract_percentage(df['首充3日复投率']):.1f}%",
            '首充7日复登率': f"{self._extract_percentage(df['首充7日复投率']):.1f}%",
            '首充次日复投率': f"{self._extract_percentage(df['首充次日复投率']):.1f}%",
            '首充3日复投率': f"{self._extract_percentage(df['首充3日复投率']):.1f}%",
            '首充7日复投率': f"{self._extract_percentage(df['首充7日复投率']):.1f}%",
            '投注金额(U)': df['当日总流水'].apply(self.convert_to_usd).sum(),
            '出入人数比': f"{df['充值人数'].sum() / df['提现人数'].sum() * 100:.1f}%",
            '游戏盈亏投注比': f"{df['当日总盈利'].sum() / df['当日总流水'].sum() * 100:.1f}%",
            '投充比': f"{df['今日投充比'].mean():.1f}",
            '佣金金额(U)': df['实际到账金币'].apply(self.convert_to_usd).sum(),
            '彩金赠送充值比': f"{df['总赠送'].sum() / df['商城充值金额'].sum() * 100:.1f}%",
            '历史营收(历史充提差-历史消耗)': df['充提差'].sum() - df['当日总流水'].sum(),
            '历史充提差': df['充提差'].sum(),
            '历史消耗': df['当日总流水'].sum()
        }
        
        # 计算日均数据
        days = len(df)
        daily_avg_data = {k: v/days if isinstance(v, (int, float)) and k != '日期' else v for k, v in total_data.items()}
        daily_avg_data['日期'] = '日均'
        
        # 合并所有数据：每日数据 + 总计 + 日均
        all_data = daily_data_list + [total_data, daily_avg_data]
        report_data = pd.DataFrame(all_data)
        
        # 生成PDF文件
        filename = f"产品二-VNL日报-{CONFIG['DATE_SUFFIX']}.pdf"
        self.create_beautiful_table_pdf(report_data, "VNL大盘日报", filename, "日报")
    
    def generate_sms_report(self):
        """生成VNL短信日报"""
        if self.ltv_data['sms'].empty:
            print("警告：没有短信LTV数据")
            return
        
        # 处理短信数据
        df = self.ltv_data['sms'].copy()
        
        # 转换货币单位
        df['消耗'] = df['消耗'].apply(self.convert_to_usd)
        
        # 计算汇总数据
        total_data = {
            '日期': '总计',
            '方式': '短信',
            '当日消耗($)': df['消耗'].sum(),
            '注册成本': self._convert_to_numeric(df['新增用户单价']).mean(),
            '首充成本': self._convert_to_numeric(df['首充成本']).mean(),
            '一级首充成本': self._convert_to_numeric(df['首充成本']).mean(),
            '充提差比': '0%',
            '充提差': 0,
            '充值金額': 0,
            '首充金额': 0,
            '老用户金额': 0,
            '充值人均': 0,
            '首充人均': 0,
            '老用户人均': 0,
            '老用户付费率': '0%',
            '14日LTV': 0,
            '30日LTV': 0,
            '首充次日复充率': '0%',
            '首充3日复充率': '0%',
            '首充7日复充率': '0%',
            '首充30日复充率': '0%',
            '非一级首充/首充人数': '0%',
            '非一级首充/充值人数': '0%',
            '首充转化率': '0%',
            '新增用户': df['新增用户'].sum(),
            '首充付费人数': df['首充人数'].sum(),
            '一级首充人数': df['首充人数'].sum(),
            '首充次日复登率': '0%',
            '首充3日复登率': '0%',
            '首充7日复登率': '0%',
            '首充30日复登率': '0%',
        }
        
        # 计算日均数据
        days = len(df)
        daily_data = {k: v/days if isinstance(v, (int, float)) and k not in ['日期', '方式'] else v for k, v in total_data.items()}
        daily_data['日期'] = '日均'
        
        # 创建报表数据
        report_data = pd.DataFrame([total_data, daily_data])
        
        # 生成PDF文件
        filename = f"产品二-VNL短信日报-{CONFIG['DATE_SUFFIX']}.pdf"
        self.create_beautiful_table_pdf(report_data, "VNL短信日报", filename, "短信日报")
    
    def generate_influencer_report(self):
        """生成VNL网红日报"""
        if self.ltv_data['influencer'].empty:
            print("警告：没有网红LTV数据")
            return
        
        # 处理网红数据
        df = self.ltv_data['influencer'].copy()
        
        # 转换货币单位
        df['消耗'] = df['消耗'].apply(self.convert_to_usd)
        
        # 计算汇总数据
        total_data = {
            '日期': '总计',
            '方式': '网红',
            '当日消耗($)': df['消耗'].sum(),
            '注册成本': self._convert_to_numeric(df['新增用户单价']).mean(),
            '首充成本': self._convert_to_numeric(df['首充成本']).mean(),
            '一级首充成本': self._convert_to_numeric(df['首充成本']).mean(),
            '充提差比': '0%',
            '充提差': 0,
            '充值金額': 0,
            '首充金额': 0,
            '老用户金额': 0,
            '充值人均': 0,
            '首充人均': 0,
            '老用户人均': 0,
            '老用户付费率': '0%',
            '14日LTV': 0,
            '30日LTV': 0,
            '首充次日复充率': '0%',
            '首充3日复充率': '0%',
            '首充7日复充率': '0%',
            '首充30日复充率': '0%',
            '非一级首充/首充人数': '0%',
            '非一级首充/充值人数': '0%',
            '首充转化率': '0%',
            '新增用户': df['新增用户'].sum(),
            '首充付费人数': df['首充人数'].sum(),
            '一级首充人数': df['首充人数'].sum(),
            '首充次日复登率': '0%',
            '首充3日复登率': '0%',
            '首充7日复登率': '0%',
            '首充30日复登率': '0%',
        }
        
        # 计算日均数据
        days = len(df)
        daily_data = {k: v/days if isinstance(v, (int, float)) and k not in ['日期', '方式'] else v for k, v in total_data.items()}
        daily_data['日期'] = '日均'
        
        # 创建报表数据
        report_data = pd.DataFrame([total_data, daily_data])
        
        # 生成PDF文件
        filename = f"产品二-VNL网红日报-{CONFIG['DATE_SUFFIX']}.pdf"
        self.create_beautiful_table_pdf(report_data, "VNL网红日报", filename, "网红日报")
    
    def generate_placement_report(self):
        """生成VNL投放日报"""
        if self.ltv_data['placement'].empty:
            print("警告：没有投放LTV数据")
            return
        
        # 处理投放数据
        df = self.ltv_data['placement'].copy()
        
        # 转换货币单位
        df['消耗'] = df['消耗'].apply(self.convert_to_usd)
        
        # 计算汇总数据
        total_data = {
            '日期': '总计',
            '方式': '投放',
            '当日消耗($)': df['消耗'].sum(),
            '注册成本': self._convert_to_numeric(df['新增用户单价']).mean(),
            '首充成本': self._convert_to_numeric(df['首充成本']).mean(),
            '一级首充成本': self._convert_to_numeric(df['首充成本']).mean(),
            '充提差比': '0%',
            '充提差': 0,
            '充值金額': 0,
            '首充金额': 0,
            '老用户金额': 0,
            '充值人均': 0,
            '首充人均': 0,
            '老用户人均': 0,
            '老用户付费率': '0%',
            '14日LTV': 0,
            '30日LTV': 0,
            '首充次日复充率': '0%',
            '首充3日复充率': '0%',
            '首充7日复充率': '0%',
            '首充30日复充率': '0%',
            '非一级首充/首充人数': '0%',
            '非一级首充/充值人数': '0%',
            '首充转化率': '0%',
            '新增用户': df['新增用户'].sum(),
            '首充付费人数': df['首充人数'].sum(),
            '一级首充人数': df['首充人数'].sum(),
            '首充次日复登率': '0%',
            '首充3日复登率': '0%',
            '首充7日复登率': '0%',
            '首充30日复登率': '0%',
        }
        
        # 计算日均数据
        days = len(df)
        daily_data = {k: v/days if isinstance(v, (int, float)) and k not in ['日期', '方式'] else v for k, v in total_data.items()}
        daily_data['日期'] = '日均'
        
        # 创建报表数据
        report_data = pd.DataFrame([total_data, daily_data])
        
        # 生成PDF文件
        filename = f"产品二-VNL投放日报-{CONFIG['DATE_SUFFIX']}.pdf"
        self.create_beautiful_table_pdf(report_data, "VNL投放日报", filename, "投放日报")
    
    def generate_placement_detail_report(self):
        """生成VNL投放明细"""
        if self.ltv_data['placement'].empty:
            print("警告：没有投放LTV数据")
            return
        
        # 处理投放明细数据
        df = self.ltv_data['placement'].copy()
        
        # 转换货币单位
        df['消耗'] = df['消耗'].apply(self.convert_to_usd)
        
        # 创建明细数据
        detail_data = []
        for _, row in df.iterrows():
            detail_row = {
                '投放方式': '代投-FB',
                '总代号': row.get('总代号', '1105'),
                '总代名': f"TL_{row.get('总代号', '1105')}_XXX_AAA_TF",
                '日期': '总计',
                '当日消耗($)': row['消耗'],
                '注册成本': row['新增用户单价'],
                '首充成本': row['首充成本'],
                '一级首充成本': row['首充成本'],
                '充提差': 0,
                '充提差比': '0%',
                '充值金額': 0,
                '新增用户': row['新增用户'],
                '首充付费人数': row['首充人数'],
                '一级首充人数': row['首充人数'],
                '首充转化率': '0%',
                '首充次日复充率': '0%',
                '首充3日复充率': '0%',
                '首充7日复充率': '0%',
                '首充30日复充率': '0%',
                '首充金额': 0,
                '充值人均': 0,
                '首充人均': 0,
                '老用户人均': 0,
                '非一级首充/首充人数': '0%',
                '非一级首充/充值人数': '0%',
                '老用户付费率': '0%',
                '首充次日复登率': '0%',
                '首充3日复登率': '0%',
                '首充7日复登率': '0%',
                '首充30日复登率': '0%',
            }
            detail_data.append(detail_row)
        
        # 创建报表数据
        report_data = pd.DataFrame(detail_data)
        
        # 生成PDF文件
        filename = f"产品二-VNL投放明细-{CONFIG['DATE_SUFFIX']}.pdf"
        self.create_beautiful_table_pdf(report_data, "VNL投放明细", filename, "投放明细")
    
    def _get_ltv_value(self, period):
        """获取LTV值"""
        if self.ltv_data['all_platform'].empty:
            return 0
        
        ltv_df = self.ltv_data['all_platform']
        if period == '14日':
            col = '金额.4'
        elif period == '30日':
            col = '金额.5'
        else:
            return 0
            
        if col in ltv_df.columns:
            return ltv_df[col].sum()
        return 0
    
    def generate_all_reports(self):
        """生成所有5个PDF报表"""
        print("开始生成5个VNL美化PDF报表...")
        
        # 加载数据
        self.load_data()
        
        # 生成各个报表
        self.generate_daily_report()
        self.generate_sms_report()
        self.generate_influencer_report()
        self.generate_placement_report()
        self.generate_placement_detail_report()
        
        print("所有5个PDF报表生成完成！")

if __name__ == "__main__":
    generator = VNLBeautifulPDFGenerator()
    generator.generate_all_reports()
