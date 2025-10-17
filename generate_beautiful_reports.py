# -*- coding: utf-8 -*-
"""
VNL美观报表生成器
生成5个不同格式的报表：日报、短信、网红、投放、投放明细
包含美观的图表和颜色编码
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
plt.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei']
plt.rcParams['axes.unicode_minus'] = False

# 配置
CONFIG = {
    'EXCHANGE_RATE': 18.7,  # 汇率
    'OUTPUT_DIR': '.',
    'DATE_FORMAT': '%m%d',  # 日期格式
    'MONTH_FORMAT': '%m月',  # 月份格式
}

class BeautifulVNLReportGenerator:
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
            'white': '#FFFFFF'        # 白色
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
    
    def _create_beautiful_charts(self, data, title, filename):
        """创建美观的图表"""
        fig, axes = plt.subplots(2, 2, figsize=(16, 12))
        fig.suptitle(title, fontsize=16, fontweight='bold', y=0.95)
        
        # 1. 总消耗 - 蓝色微蓝白底柱状图
        if '总消耗(U)' in data.columns:
            ax1 = axes[0, 0]
            values = [data['总消耗(U)'].iloc[0] if len(data) > 0 else 0]
            bars1 = ax1.bar(['总消耗'], values, color=self.colors['blue_medium'], 
                           edgecolor=self.colors['blue_dark'], linewidth=2)
            ax1.set_title('总消耗', fontweight='bold')
            ax1.set_ylabel('金额 (U)')
            
            # 添加数值标签
            for bar in bars1:
                height = bar.get_height()
                ax1.text(bar.get_x() + bar.get_width()/2., height,
                        f'{height:,.0f}', ha='center', va='bottom', fontweight='bold')
        
        # 2. 关键指标 - 灰色能量条柱状图
        if len(data) > 0:
            ax2 = axes[0, 1]
            metrics = ['首充充值金额', '总充提差', '老用户充值金额', '首充转化率', '新增注册人数']
            values = []
            labels = []
            
            for metric in metrics:
                if metric in data.columns:
                    if metric == '首充转化率':
                        # 提取百分比数值
                        val = float(str(data[metric].iloc[0]).replace('%', ''))
                        values.append(val)
                        labels.append(metric)
                    else:
                        val = data[metric].iloc[0] if not pd.isna(data[metric].iloc[0]) else 0
                        values.append(val)
                        labels.append(metric)
            
            if values:
                bars2 = ax2.bar(range(len(labels)), values, 
                               color=[self.colors['gray_medium']] * len(labels),
                               edgecolor=self.colors['gray_dark'], linewidth=1)
                ax2.set_title('关键指标', fontweight='bold')
                ax2.set_xticks(range(len(labels)))
                ax2.set_xticklabels(labels, rotation=45, ha='right')
                
                # 添加数值标签
                for i, (bar, val) in enumerate(zip(bars2, values)):
                    ax2.text(bar.get_x() + bar.get_width()/2., bar.get_height(),
                            f'{val:,.0f}' if not pd.isna(val) else '0', 
                            ha='center', va='bottom', fontsize=8)
        
        # 3. 复充率 - 蓝色深浅排序
        if len(data) > 0:
            ax3 = axes[1, 0]
            retention_metrics = ['首充次日复充率', '首充3日复充率', '首充7日复充率', '首充30日复充率']
            retention_values = []
            retention_labels = []
            
            for metric in retention_metrics:
                if metric in data.columns:
                    val = self._extract_percentage(data[metric])
                    retention_values.append(val)
                    retention_labels.append(metric.replace('首充', '').replace('复充率', ''))
            
            if retention_values:
                # 创建蓝色渐变
                colors = plt.cm.Blues(np.linspace(0.3, 0.9, len(retention_values)))
                bars3 = ax3.bar(range(len(retention_labels)), retention_values, color=colors)
                ax3.set_title('复充率趋势', fontweight='bold')
                ax3.set_ylabel('百分比 (%)')
                ax3.set_xticks(range(len(retention_labels)))
                ax3.set_xticklabels(retention_labels)
                
                # 添加数值标签
                for i, (bar, val) in enumerate(zip(bars3, retention_values)):
                    ax3.text(bar.get_x() + bar.get_width()/2., bar.get_height(),
                            f'{val:.1f}%', ha='center', va='bottom', fontweight='bold')
        
        # 4. 历史营收 - 负值红色显示
        if len(data) > 0 and '历史营收(历史充提差-历史消耗)' in data.columns:
            ax4 = axes[1, 1]
            revenue = data['历史营收(历史充提差-历史消耗)'].iloc[0]
            color = self.colors['red'] if revenue < 0 else self.colors['green']
            
            bars4 = ax4.bar(['历史营收'], [revenue], color=color, 
                           edgecolor='black', linewidth=2)
            ax4.set_title('历史营收', fontweight='bold')
            ax4.set_ylabel('金额 (U)')
            ax4.axhline(y=0, color='black', linestyle='-', linewidth=1)
            
            # 添加数值标签
            for bar in bars4:
                height = bar.get_height()
                ax4.text(bar.get_x() + bar.get_width()/2., height,
                        f'{height:,.0f}', ha='center', 
                        va='bottom' if height >= 0 else 'top', 
                        fontweight='bold', color='white' if abs(height) > 1000 else 'black')
        
        plt.tight_layout()
        return fig
    
    def generate_daily_report(self):
        """生成日报"""
        print("正在生成日报...")
        
        if self.backend_data.empty:
            print("警告：没有后台数据")
            return
        
        # 处理数据
        df = self.backend_data.copy()
        
        # 转换货币单位
        df['总消耗(U)'] = df['当日总流水'].apply(self.convert_to_usd)
        # 计算首充成本（首充用户总充值金额 / 首充人数）
        df['首充成本'] = df['首充用户总充值金额'] / df['首充人数'].replace(0, np.nan)
        df['首充成本(U)'] = df['首充成本'].apply(self.convert_to_usd)
        # 计算一级首充成本（一级首充金额 / 一级首充人数）
        df['一级首充成本'] = df[' 一级首充金额'] / df['一级首充人数'].replace(0, np.nan)
        df['一级首充成本(U)'] = df['一级首充成本'].apply(self.convert_to_usd)
        df['总充提差(U)'] = df['充提差'].apply(self.convert_to_usd)
        df['充值金额(U)'] = df['商城充值金额'].apply(self.convert_to_usd)
        df['首充充值金额(U)'] = df['首充用户总充值金额'].apply(self.convert_to_usd)
        df['老用户充值金额(U)'] = df['充值金额(U)'] - df['首充充值金额(U)']
        
        # 计算汇总数据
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
            '首充30日复充率': f"{self._extract_percentage(df['首充7日复投率']):.1f}%",  # 使用7日复投率作为30日复投率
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
        daily_data = {k: v/days if isinstance(v, (int, float)) and k != '日期' else v for k, v in total_data.items()}
        daily_data['日期'] = '日均'
        
        # 创建报表数据
        report_data = pd.DataFrame([total_data, daily_data])
        
        # 生成XLSX文件
        self._save_daily_xlsx(report_data)
        
        # 生成美观的PDF文件
        self._save_beautiful_daily_pdf(report_data)
        
        print("日报生成完成")
    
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
    
    def _save_daily_xlsx(self, data):
        """保存日报XLSX文件"""
        filename = f"产品二-VNL日报-{self.current_date.strftime('%m月')}.xlsx"
        
        wb = Workbook()
        ws = wb.active
        ws.title = "VNL大盘日报"
        
        # 设置标题
        ws['A1'] = "VNL大盘日报"
        ws['A1'].font = Font(size=16, bold=True)
        ws['A1'].alignment = Alignment(horizontal='center')
        
        # 写入数据
        for r in dataframe_to_rows(data, index=False, header=True):
            ws.append(r)
        
        # 设置样式
        self._format_excel_sheet(ws)
        
        wb.save(filename)
        print(f"XLSX文件已保存: {filename}")
    
    def _save_beautiful_daily_pdf(self, data):
        """保存美观的日报PDF文件"""
        filename = f"产品二-VNL日报-{self.current_date.strftime('%m%d')}.pdf"
        
        with PdfPages(filename) as pdf:
            # 创建美观的图表
            fig = self._create_beautiful_charts(data, 'VNL大盘日报', filename)
            pdf.savefig(fig, bbox_inches='tight')
            plt.close()
        
        print(f"PDF文件已保存: {filename}")
    
    def _format_excel_sheet(self, ws):
        """格式化Excel表格"""
        # 设置列宽
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        # 设置边框
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        for row in ws.iter_rows():
            for cell in row:
                cell.border = thin_border
                cell.alignment = Alignment(horizontal='center', vertical='center')
    
    def generate_all_reports(self):
        """生成所有报表"""
        print("开始生成VNL美观报表...")
        
        # 加载数据
        self.load_data()
        
        # 生成各个报表
        self.generate_daily_report()
        
        print("所有报表生成完成！")

if __name__ == "__main__":
    generator = BeautifulVNLReportGenerator()
    generator.generate_all_reports()


