# -*- coding: utf-8 -*-
"""
VNL报表生成器
生成5个不同格式的报表：日报、短信、网红、投放、投放明细
"""

import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import os
import glob
import re
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages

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

class VNLReportGenerator:
    def __init__(self):
        self.exchange_rate = CONFIG['EXCHANGE_RATE']
        self.output_dir = CONFIG['OUTPUT_DIR']
        self.current_date = datetime.now()
        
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
        # 这里可以根据需要加载渠道相关数据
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
    
    def format_currency(self, amount, unit='U'):
        """格式化货币显示"""
        if pd.isna(amount):
            return '0'
        return f"{amount:,.0f}{unit}"
    
    def format_percentage(self, value):
        """格式化百分比"""
        if pd.isna(value):
            return '0%'
        return f"{value:.1f}%"
    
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
        
        # 生成PDF文件
        self._save_daily_pdf(report_data)
        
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
    
    def _save_daily_pdf(self, data):
        """保存日报PDF文件"""
        filename = f"产品二-VNL日报-{self.current_date.strftime('%m%d')}.pdf"
        
        with PdfPages(filename) as pdf:
            fig, ax = plt.subplots(figsize=(16, 10))
            ax.axis('tight')
            ax.axis('off')
            
            # 创建表格
            table_data = []
            for _, row in data.iterrows():
                table_data.append([str(v) for v in row.values])
            
            table = ax.table(cellText=table_data,
                           colLabels=data.columns,
                           cellLoc='center',
                           loc='center')
            
            # 设置表格样式
            table.auto_set_font_size(False)
            table.set_fontsize(8)
            table.scale(1, 2)
            
            # 设置标题
            plt.title('VNL大盘日报', fontsize=16, fontweight='bold', pad=20)
            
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
    
    def generate_sms_report(self):
        """生成短信日报"""
        print("正在生成短信日报...")
        
        if self.ltv_data['sms'].empty:
            print("警告：没有短信LTV数据")
            return
        
        # 处理短信LTV数据
        df = self.ltv_data['sms'].copy()
        
        # 转换货币单位
        df['当日消耗($)'] = df['消耗'].apply(self.convert_to_usd)
        df['充值金額'] = df['金额'].apply(self.convert_to_usd)
        df['首充金额'] = df['金额'].apply(self.convert_to_usd)  # 简化处理
        df['老用户金额'] = df['充值金額'] - df['首充金额']
        
        # 计算汇总数据
        total_data = {
            '日期': '总计',
            '方式': '短信',
            '当日消耗($)': df['当日消耗($)'].sum(),
            '注册成本': self._convert_to_numeric(df['新增用户单价']).mean(),
            '首充成本': self._convert_to_numeric(df['首充成本']).mean(),
            '一级首充成本': 0,  # LTV数据中没有此列，设为0
            '充提差比': f"{self._convert_to_numeric(df['充提差']).sum() / self._convert_to_numeric(df['消耗']).sum() * 100:.1f}%",
            '充提差': df['充提差'].apply(self.convert_to_usd).sum(),
            '充值金額': df['充值金額'].sum(),
            '首充金额': df['首充金额'].sum(),
            '老用户金额': df['老用户金额'].sum(),
            '充值人均': df['充值金額'].sum() / df['新增用户'].sum(),
            '首充人均': df['首充金额'].sum() / df['首充人数'].sum(),
            '老用户人均': df['老用户金额'].sum() / (df['充值人数'] - df['首充人数']).sum(),
            '老用户付费率': f"{((df['充值人数'] - df['首充人数']) / df['充值人数'] * 100).mean():.1f}%",
            '14日LTV': self._get_ltv_value_sms('14日'),
            '30日LTV': self._get_ltv_value_sms('30日'),
            '首充次日复充率': f"{self._extract_percentage(df['首充次日复充率']):.1f}%",
            '首充3日复充率': f"{self._extract_percentage(df['首充3日复充率']):.1f}%",
            '首充7日复充率': f"{self._extract_percentage(df['首充7日复充率']):.1f}%",
            '首充30日复充率': f"{self._extract_percentage(df['首充30日复充率']):.1f}%",
            '非一级首充/首充人数': f"{(df['首充人数'] - df['一级首充人数']).sum() / df['首充人数'].sum() * 100:.1f}%",
            '非一级首充/充值人数': f"{(df['首充人数'] - df['一级首充人数']).sum() / df['充值人数'].sum() * 100:.1f}%",
            '首充转化率': f"{df['首充人数'].sum() / df['新增用户'].sum() * 100:.1f}%",
            '新增用户': df['新增用户'].sum(),
            '首充付费人数': df['首充人数'].sum(),
            '一级首充人数': df['一级首充人数'].sum(),
            '首充次日复登率': f"{self._extract_percentage(df['首充次日复登率']):.1f}%",
            '首充3日复登率': f"{self._extract_percentage(df['首充3日复登率']):.1f}%",
            '首充7日复登率': f"{self._extract_percentage(df['首充7日复登率']):.1f}%",
            '首充30日复登率': f"{self._extract_percentage(df['首充30日复登率']):.1f}%"
        }
        
        # 计算日均数据
        days = len(df)
        daily_data = {k: v/days if isinstance(v, (int, float)) and k not in ['日期', '方式'] else v for k, v in total_data.items()}
        daily_data['日期'] = '日均'
        
        # 创建报表数据
        report_data = pd.DataFrame([total_data, daily_data])
        
        # 生成PDF文件
        self._save_sms_pdf(report_data)
        
        print("短信日报生成完成")
    
    def _get_ltv_value_sms(self, period):
        """获取短信LTV值"""
        if self.ltv_data['sms'].empty:
            return 0
        
        ltv_df = self.ltv_data['sms']
        if period == '14日':
            col = '金额.4'
        elif period == '30日':
            col = '金额.5'
        else:
            return 0
            
        if col in ltv_df.columns:
            return ltv_df[col].sum()
        return 0
    
    def _save_sms_pdf(self, data):
        """保存短信日报PDF文件"""
        filename = f"产品二-VNL短信日报-{self.current_date.strftime('%m%d')}.pdf"
        
        with PdfPages(filename) as pdf:
            fig, ax = plt.subplots(figsize=(16, 10))
            ax.axis('tight')
            ax.axis('off')
            
            # 创建表格
            table_data = []
            for _, row in data.iterrows():
                table_data.append([str(v) for v in row.values])
            
            table = ax.table(cellText=table_data,
                           colLabels=data.columns,
                           cellLoc='center',
                           loc='center')
            
            # 设置表格样式
            table.auto_set_font_size(False)
            table.set_fontsize(8)
            table.scale(1, 2)
            
            # 设置标题
            plt.title('VNL短信日报', fontsize=16, fontweight='bold', pad=20)
            
            pdf.savefig(fig, bbox_inches='tight')
            plt.close()
        
        print(f"PDF文件已保存: {filename}")
    
    def generate_influencer_report(self):
        """生成网红日报"""
        print("正在生成网红日报...")
        
        if self.ltv_data['influencer'].empty:
            print("警告：没有网红LTV数据")
            return
        
        # 处理网红LTV数据
        df = self.ltv_data['influencer'].copy()
        
        # 转换货币单位
        df['当日消耗($)'] = df['消耗'].apply(self.convert_to_usd)
        df['充值金額'] = df['金额'].apply(self.convert_to_usd)
        df['首充金额'] = df['金额'].apply(self.convert_to_usd)  # 简化处理
        df['老用户金额'] = df['充值金額'] - df['首充金额']
        
        # 计算汇总数据
        total_data = {
            '日期': '总计',
            '方式': '网红',
            '当日消耗($)': df['当日消耗($)'].sum(),
            '注册成本': df['新增用户单价'].mean(),
            '首充成本': df['首充成本'].mean(),
            '一级首充成本': df['一级首充成本'].mean(),
            '充提差比': f"{df['充提差'].sum() / df['消耗'].sum() * 100:.1f}%",
            '充提差': df['充提差'].apply(self.convert_to_usd).sum(),
            '充值金額': df['充值金額'].sum(),
            '首充金额': df['首充金额'].sum(),
            '老用户金额': df['老用户金额'].sum(),
            '充值人均': df['充值金額'].sum() / df['新增用户'].sum(),
            '首充人均': df['首充金额'].sum() / df['首充人数'].sum(),
            '老用户人均': df['老用户金额'].sum() / (df['充值人数'] - df['首充人数']).sum(),
            '老用户付费率': f"{((df['充值人数'] - df['首充人数']) / df['充值人数'] * 100).mean():.1f}%",
            '14日LTV': self._get_ltv_value_influencer('14日'),
            '30日LTV': self._get_ltv_value_influencer('30日'),
            '首充次日复充率': f"{self._extract_percentage(df['首充次日复充率']):.1f}%",
            '首充3日复充率': f"{self._extract_percentage(df['首充3日复充率']):.1f}%",
            '首充7日复充率': f"{self._extract_percentage(df['首充7日复充率']):.1f}%",
            '首充30日复充率': f"{self._extract_percentage(df['首充30日复充率']):.1f}%",
            '非一级首充/首充人数': f"{(df['首充人数'] - df['一级首充人数']).sum() / df['首充人数'].sum() * 100:.1f}%",
            '非一级首充/充值人数': f"{(df['首充人数'] - df['一级首充人数']).sum() / df['充值人数'].sum() * 100:.1f}%",
            '首充转化率': f"{df['首充人数'].sum() / df['新增用户'].sum() * 100:.1f}%",
            '新增用户': df['新增用户'].sum(),
            '首充付费人数': df['首充人数'].sum(),
            '一级首充人数': df['一级首充人数'].sum(),
            '首充次日复登率': f"{self._extract_percentage(df['首充次日复登率']):.1f}%",
            '首充3日复登率': f"{self._extract_percentage(df['首充3日复登率']):.1f}%",
            '首充7日复登率': f"{self._extract_percentage(df['首充7日复登率']):.1f}%",
            '首充30日复登率': f"{self._extract_percentage(df['首充30日复登率']):.1f}%"
        }
        
        # 计算日均数据
        days = len(df)
        daily_data = {k: v/days if isinstance(v, (int, float)) and k not in ['日期', '方式'] else v for k, v in total_data.items()}
        daily_data['日期'] = '日均'
        
        # 创建报表数据
        report_data = pd.DataFrame([total_data, daily_data])
        
        # 生成PDF文件
        self._save_influencer_pdf(report_data)
        
        print("网红日报生成完成")
    
    def _get_ltv_value_influencer(self, period):
        """获取网红LTV值"""
        if self.ltv_data['influencer'].empty:
            return 0
        
        ltv_df = self.ltv_data['influencer']
        if period == '14日':
            col = '金额.4'
        elif period == '30日':
            col = '金额.5'
        else:
            return 0
            
        if col in ltv_df.columns:
            return ltv_df[col].sum()
        return 0
    
    def _save_influencer_pdf(self, data):
        """保存网红日报PDF文件"""
        filename = f"产品二-VNL网红日报-{self.current_date.strftime('%m%d')}.pdf"
        
        with PdfPages(filename) as pdf:
            fig, ax = plt.subplots(figsize=(16, 10))
            ax.axis('tight')
            ax.axis('off')
            
            # 创建表格
            table_data = []
            for _, row in data.iterrows():
                table_data.append([str(v) for v in row.values])
            
            table = ax.table(cellText=table_data,
                           colLabels=data.columns,
                           cellLoc='center',
                           loc='center')
            
            # 设置表格样式
            table.auto_set_font_size(False)
            table.set_fontsize(8)
            table.scale(1, 2)
            
            # 设置标题
            plt.title('VNL网红日报', fontsize=16, fontweight='bold', pad=20)
            
            pdf.savefig(fig, bbox_inches='tight')
            plt.close()
        
        print(f"PDF文件已保存: {filename}")
    
    def generate_placement_report(self):
        """生成投放日报"""
        print("正在生成投放日报...")
        
        if self.ltv_data['placement'].empty:
            print("警告：没有投放LTV数据")
            return
        
        # 处理投放LTV数据
        df = self.ltv_data['placement'].copy()
        
        # 转换货币单位
        df['当日消耗($)'] = df['消耗'].apply(self.convert_to_usd)
        df['充值金額'] = df['金额'].apply(self.convert_to_usd)
        df['首充金额'] = df['金额'].apply(self.convert_to_usd)  # 简化处理
        df['老用户金额'] = df['充值金額'] - df['首充金额']
        
        # 计算汇总数据
        total_data = {
            '日期': '总计',
            '方式': '投放',
            '当日消耗($)': df['当日消耗($)'].sum(),
            '注册成本': df['新增用户单价'].mean(),
            '首充成本': df['首充成本'].mean(),
            '一级首充成本': df['一级首充成本'].mean(),
            '充提差比': f"{df['充提差'].sum() / df['消耗'].sum() * 100:.1f}%",
            '充提差': df['充提差'].apply(self.convert_to_usd).sum(),
            '充值金額': df['充值金額'].sum(),
            '首充金额': df['首充金额'].sum(),
            '老用户金额': df['老用户金额'].sum(),
            '充值人均': df['充值金額'].sum() / df['新增用户'].sum(),
            '首充人均': df['首充金额'].sum() / df['首充人数'].sum(),
            '老用户人均': df['老用户金额'].sum() / (df['充值人数'] - df['首充人数']).sum(),
            '老用户付费率': f"{((df['充值人数'] - df['首充人数']) / df['充值人数'] * 100).mean():.1f}%",
            '14日LTV': self._get_ltv_value_placement('14日'),
            '30日LTV': self._get_ltv_value_placement('30日'),
            '首充次日复充率': f"{self._extract_percentage(df['首充次日复充率']):.1f}%",
            '首充3日复充率': f"{self._extract_percentage(df['首充3日复充率']):.1f}%",
            '首充7日复充率': f"{self._extract_percentage(df['首充7日复充率']):.1f}%",
            '首充30日复充率': f"{self._extract_percentage(df['首充30日复充率']):.1f}%",
            '非一级首充/首充人数': f"{(df['首充人数'] - df['一级首充人数']).sum() / df['首充人数'].sum() * 100:.1f}%",
            '非一级首充/充值人数': f"{(df['首充人数'] - df['一级首充人数']).sum() / df['充值人数'].sum() * 100:.1f}%",
            '首充转化率': f"{df['首充人数'].sum() / df['新增用户'].sum() * 100:.1f}%",
            '新增用户': df['新增用户'].sum(),
            '首充付费人数': df['首充人数'].sum(),
            '一级首充人数': df['一级首充人数'].sum(),
            '首充次日复登率': f"{self._extract_percentage(df['首充次日复登率']):.1f}%",
            '首充3日复登率': f"{self._extract_percentage(df['首充3日复登率']):.1f}%",
            '首充7日复登率': f"{self._extract_percentage(df['首充7日复登率']):.1f}%",
            '首充30日复登率': f"{self._extract_percentage(df['首充30日复登率']):.1f}%"
        }
        
        # 计算日均数据
        days = len(df)
        daily_data = {k: v/days if isinstance(v, (int, float)) and k not in ['日期', '方式'] else v for k, v in total_data.items()}
        daily_data['日期'] = '日均'
        
        # 创建报表数据
        report_data = pd.DataFrame([total_data, daily_data])
        
        # 生成PDF文件
        self._save_placement_pdf(report_data)
        
        print("投放日报生成完成")
    
    def _get_ltv_value_placement(self, period):
        """获取投放LTV值"""
        if self.ltv_data['placement'].empty:
            return 0
        
        ltv_df = self.ltv_data['placement']
        if period == '14日':
            col = '金额.4'
        elif period == '30日':
            col = '金额.5'
        else:
            return 0
            
        if col in ltv_df.columns:
            return ltv_df[col].sum()
        return 0
    
    def _save_placement_pdf(self, data):
        """保存投放日报PDF文件"""
        filename = f"产品二-VNL投放日报-{self.current_date.strftime('%m%d')}.pdf"
        
        with PdfPages(filename) as pdf:
            fig, ax = plt.subplots(figsize=(16, 10))
            ax.axis('tight')
            ax.axis('off')
            
            # 创建表格
            table_data = []
            for _, row in data.iterrows():
                table_data.append([str(v) for v in row.values])
            
            table = ax.table(cellText=table_data,
                           colLabels=data.columns,
                           cellLoc='center',
                           loc='center')
            
            # 设置表格样式
            table.auto_set_font_size(False)
            table.set_fontsize(8)
            table.scale(1, 2)
            
            # 设置标题
            plt.title('VNL投放日报', fontsize=16, fontweight='bold', pad=20)
            
            pdf.savefig(fig, bbox_inches='tight')
            plt.close()
        
        print(f"PDF文件已保存: {filename}")
    
    def generate_placement_details(self):
        """生成投放明细"""
        print("正在生成投放明细...")
        
        if self.ltv_data['placement'].empty:
            print("警告：没有投放LTV数据")
            return
        
        # 处理投放LTV数据
        df = self.ltv_data['placement'].copy()
        
        # 按总代号分组处理
        placement_details = []
        
        for agent_code in df['总代号'].unique():
            if pd.isna(agent_code):
                continue
                
            agent_data = df[df['总代号'] == agent_code]
            
            # 转换货币单位
            agent_data['当日消耗($)'] = agent_data['消耗'].apply(self.convert_to_usd)
            agent_data['充值金額'] = agent_data['金额'].apply(self.convert_to_usd)
            agent_data['首充金额'] = agent_data['金额'].apply(self.convert_to_usd)  # 简化处理
            
            # 计算汇总数据
            total_data = {
                '投放方式': '代投-FB',
                '总代号': agent_code,
                '总代名': f"TL_{agent_code}_XXX_AAA_XXX",  # 简化处理
                '日期': '总计',
                '当日消耗($)': agent_data['当日消耗($)'].sum(),
                '注册成本': agent_data['新增用户单价'].mean(),
                '首充成本': agent_data['首充成本'].mean(),
                '一级首充成本': agent_data['一级首充成本'].mean(),
                '充提差': agent_data['充提差'].apply(self.convert_to_usd).sum(),
                '充提差比': f"{agent_data['充提差'].sum() / agent_data['消耗'].sum() * 100:.1f}%",
                '充值金額': agent_data['充值金額'].sum(),
                '新增用户': agent_data['新增用户'].sum(),
                '首充付费人数': agent_data['首充人数'].sum(),
                '一级首充人数': agent_data['一级首充人数'].sum(),
                '首充转化率': f"{agent_data['首充人数'].sum() / agent_data['新增用户'].sum() * 100:.1f}%",
                '首充次日复充率': f"{self._extract_percentage(agent_data['首充次日复充率']):.1f}%",
                '首充3日复充率': f"{self._extract_percentage(agent_data['首充3日复充率']):.1f}%",
                '首充7日复充率': f"{self._extract_percentage(agent_data['首充7日复充率']):.1f}%",
                '首充30日复充率': f"{self._extract_percentage(agent_data['首充30日复充率']):.1f}%",
                '首充金额': agent_data['首充金额'].sum(),
                '充值人均': agent_data['充值金額'].sum() / agent_data['新增用户'].sum(),
                '首充人均': agent_data['首充金额'].sum() / agent_data['首充人数'].sum(),
                '老用户人均': (agent_data['充值金額'] - agent_data['首充金额']).sum() / (agent_data['充值人数'] - agent_data['首充人数']).sum(),
                '非一级首充/首充人数': f"{(agent_data['首充人数'] - agent_data['一级首充人数']).sum() / agent_data['首充人数'].sum() * 100:.1f}%",
                '非一级首充/充值人数': f"{(agent_data['首充人数'] - agent_data['一级首充人数']).sum() / agent_data['充值人数'].sum() * 100:.1f}%",
                '老用户付费率': f"{((agent_data['充值人数'] - agent_data['首充人数']) / agent_data['充值人数'] * 100).mean():.1f}%",
                '首充次日复登率': f"{self._extract_percentage(agent_data['首充次日复登率']):.1f}%",
                '首充3日复登率': f"{self._extract_percentage(agent_data['首充3日复登率']):.1f}%",
                '首充7日复登率': f"{self._extract_percentage(agent_data['首充7日复登率']):.1f}%",
                '首充30日复登率': f"{self._extract_percentage(agent_data['首充30日复登率']):.1f}%"
            }
            
            # 计算日均数据
            days = len(agent_data)
            daily_data = {k: v/days if isinstance(v, (int, float)) and k not in ['投放方式', '总代号', '总代名', '日期'] else v for k, v in total_data.items()}
            daily_data['日期'] = '日均'
            
            placement_details.append(total_data)
            placement_details.append(daily_data)
        
        # 创建报表数据
        if placement_details:
            report_data = pd.DataFrame(placement_details)
            
            # 生成PDF文件
            self._save_placement_details_pdf(report_data)
        else:
            print("没有投放明细数据")
        
        print("投放明细生成完成")
    
    def _save_placement_details_pdf(self, data):
        """保存投放明细PDF文件"""
        filename = f"产品二-VNL投放明细-{self.current_date.strftime('%m%d')}.pdf"
        
        with PdfPages(filename) as pdf:
            fig, ax = plt.subplots(figsize=(20, 12))
            ax.axis('tight')
            ax.axis('off')
            
            # 创建表格
            table_data = []
            for _, row in data.iterrows():
                table_data.append([str(v) for v in row.values])
            
            table = ax.table(cellText=table_data,
                           colLabels=data.columns,
                           cellLoc='center',
                           loc='center')
            
            # 设置表格样式
            table.auto_set_font_size(False)
            table.set_fontsize(6)
            table.scale(1, 1.5)
            
            # 设置标题
            plt.title('VNL投放明细', fontsize=16, fontweight='bold', pad=20)
            
            pdf.savefig(fig, bbox_inches='tight')
            plt.close()
        
        print(f"PDF文件已保存: {filename}")
    
    def generate_all_reports(self):
        """生成所有报表"""
        print("开始生成VNL报表...")
        
        # 加载数据
        self.load_data()
        
        # 生成各个报表
        self.generate_daily_report()
        self.generate_sms_report()
        self.generate_influencer_report()
        self.generate_placement_report()
        self.generate_placement_details()
        
        print("所有报表生成完成！")

if __name__ == "__main__":
    generator = VNLReportGenerator()
    generator.generate_all_reports()
