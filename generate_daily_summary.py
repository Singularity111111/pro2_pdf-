# -*- coding: utf-8 -*-
import pandas as pd
import glob
import os
import re
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, PatternFill, Font
from openpyxl.formatting.rule import DataBarRule, ColorScaleRule
from datetime import datetime, timedelta
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from matplotlib.backends.backend_pdf import PdfPages
import numpy as np

# 配置
CONFIG = {
    "PLATFORM_NAME": "vnl平台",
    "EXCHANGE_RATE": 18.1,  # 汇率
    "OUTPUT_EXCEL": "VNL大盘日报_新版.xlsx",
    "OUTPUT_PDF": "VNL大盘日报_新版.pdf"
}

def process_cumulative_files(files, date_col_name, sort_by_col=None, existing_data=None, is_incremental=False):
    """
    处理随时间累积的报表文件
    """
    if not files: 
        print(f"  警告：没有找到文件")
        return None
    
    try:
        print(f"  正在处理 {len(files)} 个文件...")
        df = pd.concat([pd.read_csv(f, sep=',', engine='python', on_bad_lines='skip', encoding='utf-8') for f in files], ignore_index=True)
        
        df.columns = df.columns.str.strip()
        print(f"  文件列名: {list(df.columns)}")
        
        if date_col_name not in df.columns: 
            print(f"  错误：找不到日期列 '{date_col_name}'")
            return None
        
        df = df[~df[date_col_name].astype(str).str.contains('数据汇总|总计', na=False, regex=True)].copy()
        df[date_col_name] = pd.to_datetime(df[date_col_name], errors='coerce')
        df.dropna(subset=[date_col_name], inplace=True)

        if df.empty:
            print(f"  警告：过滤后数据为空")
            return None
        
        # 按日期排序
        df.sort_values(by=date_col_name, ascending=True, na_position='first', inplace=True)
        
        # 去重，保留最后一条记录
        original_count = len(df)
        df.drop_duplicates(subset=[date_col_name], keep='last', inplace=True)
        print(f"  去重前: {original_count} 行，去重后: {len(df)} 行")
        
        return df
    except Exception as e:
        print(f"  处理文件 {files} 时出错: {e}")
        import traceback
        traceback.print_exc()
        return None

def convert_currency(value, rate=CONFIG["EXCHANGE_RATE"]):
    """
    汇率换算：将美元转换为人民币
    """
    if pd.isna(value) or value == 0:
        return 0
    try:
        # 如果值包含$符号，先去除
        if isinstance(value, str) and '$' in value:
            value = float(value.replace('$', ''))
        return float(value) * rate
    except:
        return 0

def generate_daily_summary_data(backend_files, channel_quality_files, user_quality_files, economic_files):
    """
    生成VNL大盘日报数据，包含汇率换算
    """
    print("正在生成VNL大盘日报数据...")
    
    # 处理后台数据
    backend_data = None
    if backend_files:
        try:
            backend_df = process_cumulative_files(backend_files, '时间', sort_by_col='当日总盈利')
            if backend_df is not None and not backend_df.empty:
                backend_data = backend_df.sort_values(by='时间').reset_index(drop=True)
                print(f"  后台数据: {len(backend_data)} 行")
        except Exception as e:
            print(f"  处理后台数据出错: {e}")
    
    # 处理渠道数据
    channel_data = None
    if all([channel_quality_files, user_quality_files, economic_files]):
        try:
            df_q = pd.read_csv(channel_quality_files[0], sep=',', engine='python', on_bad_lines='skip', encoding='utf-8')
            df_u = pd.read_csv(user_quality_files[0], sep=',', engine='python', on_bad_lines='skip', encoding='utf-8')
            df_e = pd.read_csv(economic_files[0], sep=',', engine='python', on_bad_lines='skip', encoding='utf-8')
            
            merged = pd.merge(df_q, df_u, on='日期', how='outer', suffixes=('_q', '_u'))
            merged = pd.merge(merged, df_e, on='日期', how='outer')
            
            # 清洗数据
            merged = merged[~merged['日期'].astype(str).str.contains('数据汇总|总计', na=False, regex=True)].copy()
            merged['日期'] = pd.to_datetime(merged['日期'], errors='coerce')
            merged.dropna(subset=['日期'], inplace=True)
            
            if not merged.empty:
                channel_data = merged.sort_values(by='日期').reset_index(drop=True)
                print(f"  渠道数据: {len(channel_data)} 行")
        except Exception as e:
            print(f"  处理渠道数据出错: {e}")
    
    # 合并数据生成大盘日报
    if backend_data is None and channel_data is None:
        print("  警告：没有可用的数据生成大盘日报")
        return None
    
    # 创建大盘日报数据结构
    daily_report_data = []
    
    # 获取日期范围
    all_dates = set()
    if backend_data is not None:
        all_dates.update(backend_data['时间'].dt.date)
    if channel_data is not None:
        all_dates.update(channel_data['日期'].dt.date)
    
    if not all_dates:
        print("  警告：没有找到有效日期")
        return None
    
    # 按日期排序
    sorted_dates = sorted(all_dates)
    
    for date in sorted_dates:
        # 查找对应日期的数据
        backend_row = None
        channel_row = None
        
        if backend_data is not None:
            backend_match = backend_data[backend_data['时间'].dt.date == date]
            if not backend_match.empty:
                backend_row = backend_match.iloc[0]
        
        if channel_data is not None:
            channel_match = channel_data[channel_data['日期'].dt.date == date]
            if not channel_match.empty:
                channel_row = channel_match.iloc[0]
        
        # 计算基础数据
        total_consumption = convert_currency(backend_row.get('当日总流水', 0)) if backend_row is not None else 0
        total_recharge = convert_currency(backend_row.get('商城充值金额', 0)) if backend_row is not None else 0
        new_users = backend_row.get('新增人员', 0) if backend_row is not None else 0
        first_recharge_users = backend_row.get('新增充值人数', 0) if backend_row is not None else 0
        first_recharge_amount = convert_currency(backend_row.get('首充用户总充值金额', 0)) if backend_row is not None else 0
        recharge_users = backend_row.get('充值人数', 0) if backend_row is not None else 0
        betting_users = backend_row.get('投注人数', 0) if backend_row is not None else 0
        recharge_betting_users = backend_row.get('充值投注人数', 0) if backend_row is not None else 0
        recharge_withdrawal_diff = convert_currency(backend_row.get('充提差', 0)) if backend_row is not None else 0
        avg_recharge = convert_currency(backend_row.get('人均充值', 0)) if backend_row is not None else 0
        recharge_times = backend_row.get('商城充值次数', 0) if backend_row is not None else 0
        first_recharge_times = backend_row.get('首充人数', 0) if backend_row is not None else 0
        first_recharge_avg = convert_currency(backend_row.get('首充用户总充值金额', 0)) / max(first_recharge_users, 1) if backend_row is not None and first_recharge_users > 0 else 0
        old_user_recharge_amount = total_recharge - first_recharge_amount
        old_user_recharge_users = recharge_users - first_recharge_users
        old_user_avg = old_user_recharge_amount / max(old_user_recharge_users, 1) if old_user_recharge_users > 0 else 0
        old_user_pay_rate = (old_user_recharge_users / max(recharge_users, 1)) * 100 if recharge_users > 0 else 0
        
        # 计算首充成本
        first_recharge_cost = total_consumption / max(first_recharge_users, 1) if first_recharge_users > 0 else 0
        first_level_recharge_users = backend_row.get('一级新充人数', 0) if backend_row is not None else 0
        first_level_recharge_cost = total_consumption / max(first_level_recharge_users, 1) if first_level_recharge_users > 0 else 0
        
        # 计算充提差比
        recharge_withdrawal_ratio = (recharge_withdrawal_diff / max(total_recharge, 1)) * 100 if total_recharge > 0 else 0
        
        # 计算转化率
        first_recharge_conversion = (first_recharge_users / max(new_users, 1)) * 100 if new_users > 0 else 0
        non_first_level_ratio = ((first_recharge_users - first_level_recharge_users) / max(first_recharge_users, 1)) * 100 if first_recharge_users > 0 else 0
        non_first_level_recharge_ratio = ((first_recharge_users - first_level_recharge_users) / max(recharge_users, 1)) * 100 if recharge_users > 0 else 0
        
        # 计算复登率（从后台数据获取）
        first_recharge_next_day_login_rate = backend_row.get('首充次日复投率', 0) if backend_row is not None else 0
        first_recharge_3day_login_rate = backend_row.get('首充3日复投率', 0) if backend_row is not None else 0
        first_recharge_7day_login_rate = backend_row.get('首充7日复投率', 0) if backend_row is not None else 0
        
        # 构建日报行数据（包含汇率换算和计算）
        row_data = {
            '日期': date.strftime('%#d/%#m/%Y'),
            '总消耗(U)': total_consumption,
            '首充成本(U)': first_recharge_cost,
            '一级首充成本(U)': first_level_recharge_cost,
            '充提差比': recharge_withdrawal_ratio,
            '总充提差(U)': recharge_withdrawal_diff,
            '充值金额(U)': total_recharge,
            '首充充值金额(U)': first_recharge_amount,
            '老用户充值金额(U)': old_user_recharge_amount,
            '人均充值金额(U)': avg_recharge,
            '人均充值笔数': recharge_times / max(recharge_users, 1) if recharge_users > 0 else 0,
            '首充人均充值金额(U)': first_recharge_avg,
            '老用户人均充值金额U': old_user_avg,
            '老用户付费率': old_user_pay_rate,
            '14日LTV': 0,  # 需要从LTV数据获取
            '30日LTV': 0,  # 需要从LTV数据获取
            '首充次日复充率': 0,  # 需要从留存数据获取
            '首充3日复充率': 0,  # 需要从留存数据获取
            '首充7日复充率': 0,  # 需要从留存数据获取
            '首充30日复充率': 0,  # 需要从留存数据获取
            '非一级首充人数/首充人数': non_first_level_ratio,
            '非一级首充人数/充值人数': non_first_level_recharge_ratio,
            '首充数转化率': first_recharge_conversion,
            '新增注册人数': new_users,
            '首充人数': first_recharge_users,
            '一级首充人数': first_level_recharge_users,
            '充值人数': recharge_users,
            '投注用户数': betting_users,
            '充投用户数': recharge_betting_users,
            '首充次日复登率': first_recharge_next_day_login_rate,
            '首充3日复登率': first_recharge_3day_login_rate,
            '首充7日复登率': first_recharge_7day_login_rate,
            '首充次日复投率': 0,  # 需要计算
            '首充3日复投率': 0,  # 需要计算
            '首充7日复投率': 0,  # 需要计算
            '投注金额(U)': 0,  # 需要计算
            '出入人数比': 0,  # 需要计算
            '游戏盈亏投注比': 0,  # 需要计算
            '投充比': backend_row.get('今日投充比', 0) if backend_row is not None else 0,
            '佣金金额(U)': 0,  # 需要计算
            '彩金赠送充值比': 0,  # 需要计算
            '历史营收(历史充提差-历史消耗)': 0,  # 需要计算
            '历史充提差': 0,  # 需要计算
            '历史消耗': 0,  # 需要计算
        }
        
        daily_report_data.append(row_data)
    
    # 创建DataFrame
    daily_df = pd.DataFrame(daily_report_data)
    
    # 计算总计和日均
    total_consumption_sum = daily_df['总消耗(U)'].sum()
    total_recharge_sum = daily_df['充值金额(U)'].sum()
    total_first_recharge_users = daily_df['首充人数'].sum()
    total_first_level_recharge_users = daily_df['一级首充人数'].sum()
    total_new_users = daily_df['新增注册人数'].sum()
    total_recharge_users = daily_df['充值人数'].sum()
    total_first_recharge_amount = daily_df['首充充值金额(U)'].sum()
    total_old_user_recharge_amount = daily_df['老用户充值金额(U)'].sum()
    total_recharge_times = daily_df['人均充值笔数'].sum() * daily_df['充值人数'].sum()  # 近似计算
    total_recharge_withdrawal_diff = daily_df['总充提差(U)'].sum()
    
    total_row = {
        '日期': '总计',
        '总消耗(U)': total_consumption_sum,
        '首充成本(U)': total_consumption_sum / max(total_first_recharge_users, 1),
        '一级首充成本(U)': total_consumption_sum / max(total_first_level_recharge_users, 1),
        '充提差比': (total_recharge_withdrawal_diff / max(total_recharge_sum, 1)) * 100,
        '总充提差(U)': total_recharge_withdrawal_diff,
        '充值金额(U)': total_recharge_sum,
        '首充充值金额(U)': total_first_recharge_amount,
        '老用户充值金额(U)': total_old_user_recharge_amount,
        '人均充值金额(U)': total_recharge_sum / max(total_recharge_users, 1),
        '人均充值笔数': total_recharge_times / max(total_recharge_users, 1),
        '首充人均充值金额(U)': total_first_recharge_amount / max(total_first_recharge_users, 1),
        '老用户人均充值金额U': total_old_user_recharge_amount / max(total_recharge_users - total_first_recharge_users, 1),
        '老用户付费率': ((total_recharge_users - total_first_recharge_users) / max(total_recharge_users, 1)) * 100,
        '14日LTV': 0,  # 需要从LTV数据获取
        '30日LTV': 0,  # 需要从LTV数据获取
        '首充次日复充率': 0,  # 需要从留存数据获取
        '首充3日复充率': 0,  # 需要从留存数据获取
        '首充7日复充率': 0,  # 需要从留存数据获取
        '首充30日复充率': 0,  # 需要从留存数据获取
        '非一级首充人数/首充人数': ((total_first_recharge_users - total_first_level_recharge_users) / max(total_first_recharge_users, 1)) * 100,
        '非一级首充人数/充值人数': ((total_first_recharge_users - total_first_level_recharge_users) / max(total_recharge_users, 1)) * 100,
        '首充数转化率': (total_first_recharge_users / max(total_new_users, 1)) * 100,
        '新增注册人数': total_new_users,
        '首充人数': total_first_recharge_users,
        '一级首充人数': total_first_level_recharge_users,
        '充值人数': total_recharge_users,
        '投注用户数': daily_df['投注用户数'].sum(),
        '充投用户数': daily_df['充投用户数'].sum(),
        '首充次日复登率': pd.to_numeric(daily_df['首充次日复登率'], errors='coerce').mean(),
        '首充3日复登率': pd.to_numeric(daily_df['首充3日复登率'], errors='coerce').mean(),
        '首充7日复登率': pd.to_numeric(daily_df['首充7日复登率'], errors='coerce').mean(),
        '首充次日复投率': 0,  # 需要计算
        '首充3日复投率': 0,  # 需要计算
        '首充7日复投率': 0,  # 需要计算
        '投注金额(U)': 0,  # 需要计算
        '出入人数比': 0,  # 需要计算
        '游戏盈亏投注比': 0,  # 需要计算
        '投充比': daily_df['投充比'].mean(),
        '佣金金额(U)': 0,  # 需要计算
        '彩金赠送充值比': 0,  # 需要计算
        '历史营收(历史充提差-历史消耗)': 0,  # 需要计算
        '历史充提差': 0,  # 需要计算
        '历史消耗': 0,  # 需要计算
    }
    
    # 计算日均
    days_count = len(daily_df)
    avg_row = {
        '日期': '日均',
        '总消耗(U)': daily_df['总消耗(U)'].mean(),
        '首充成本(U)': 0,  # 需要计算
        '一级首充成本(U)': 0,  # 需要计算
        '充提差比': 0,  # 需要计算
        '总充提差(U)': daily_df['总充提差(U)'].mean(),
        '充值金额(U)': daily_df['充值金额(U)'].mean(),
        '首充充值金额(U)': 0,  # 需要计算
        '老用户充值金额(U)': 0,  # 需要计算
        '人均充值金额(U)': 0,  # 需要计算
        '人均充值笔数': 0,  # 需要计算
        '首充人均充值金额(U)': 0,  # 需要计算
        '老用户人均充值金额U': 0,  # 需要计算
        '老用户付费率': 0,  # 需要计算
        '14日LTV': 0,  # 需要计算
        '30日LTV': 0,  # 需要计算
        '首充次日复充率': 0,  # 需要计算
        '首充3日复充率': 0,  # 需要计算
        '首充7日复充率': 0,  # 需要计算
        '首充30日复充率': 0,  # 需要计算
        '非一级首充人数/首充人数': 0,  # 需要计算
        '非一级首充人数/充值人数': 0,  # 需要计算
        '首充数转化率': 0,  # 需要计算
        '新增注册人数': daily_df['新增注册人数'].mean(),
        '首充人数': daily_df['首充人数'].mean(),
        '一级首充人数': daily_df['一级首充人数'].mean(),
        '充值人数': daily_df['充值人数'].mean(),
        '投注用户数': daily_df['投注用户数'].mean(),
        '充投用户数': daily_df['充投用户数'].mean(),
        '首充次日复登率': 0,  # 需要计算
        '首充3日复登率': 0,  # 需要计算
        '首充7日复登率': 0,  # 需要计算
        '首充次日复投率': 0,  # 需要计算
        '首充3日复投率': 0,  # 需要计算
        '首充7日复投率': 0,  # 需要计算
        '投注金额(U)': 0,  # 需要计算
        '出入人数比': 0,  # 需要计算
        '游戏盈亏投注比': 0,  # 需要计算
        '投充比': 0,  # 需要计算
        '佣金金额(U)': 0,  # 需要计算
        '彩金赠送充值比': 0,  # 需要计算
        '历史营收(历史充提差-历史消耗)': 0,  # 需要计算
        '历史充提差': 0,  # 需要计算
        '历史消耗': 0,  # 需要计算
    }
    
    # 合并所有数据
    final_df = pd.concat([daily_df, pd.DataFrame([total_row]), pd.DataFrame([avg_row])], ignore_index=True)
    
    print(f"  大盘日报数据: {len(final_df)} 行（包含总计和日均）")
    print(f"  汇率换算: 1美元 = {CONFIG['EXCHANGE_RATE']} 人民币")
    return final_df

def create_excel_report(df, output_file):
    """
    创建Excel格式的大盘日报
    """
    from openpyxl import Workbook
    from openpyxl.utils.dataframe import dataframe_to_rows
    
    print(f"正在创建Excel报表: {output_file}")
    
    wb = Workbook()
    ws = wb.active
    ws.title = "VNL大盘日报"
    
    # 设置表头
    headers = [
        '日期', '总消耗(U)', '首充成本(U)', '一级首充成本(U)', '充提差比', '总充提差(U)', 
        '充值金额(U)', '首充充值金额(U)', '老用户充值金额(U)', '人均充值金额(U)', 
        '人均充值笔数', '首充人均充值金额(U)', '老用户人均充值金额U', '老用户付费率', 
        '14日LTV', '30日LTV', '首充次日复充率', '首充3日复充率', '首充7日复充率', 
        '首充30日复充率', '非一级首充人数/首充人数', '非一级首充人数/充值人数', 
        '首充数转化率', '新增注册人数', '首充人数', '一级首充人数', '充值人数',
        '投注用户数', '充投用户数', '首充次日复登率', '首充3日复登率', '首充7日复登率',
        '首充次日复投率', '首充3日复投率', '首充7日复投率', '投注金额(U)', 
        '出入人数比', '游戏盈亏投注比', '投充比', '佣金金额(U)', '彩金赠送充值比',
        '历史营收(历史充提差-历史消耗)', '历史充提差', '历史消耗'
    ]
    
    # 写入表头
    for col_idx, header in enumerate(headers, 1):
        ws.cell(row=1, column=col_idx).value = header
    
    # 写入数据
    for row_idx, (_, row) in enumerate(df.iterrows(), 2):
        for col_idx, header in enumerate(headers, 1):
            value = row.get(header, '')
            if isinstance(value, (int, float)) and value != 0:
                ws.cell(row=row_idx, column=col_idx).value = value
            else:
                ws.cell(row=row_idx, column=col_idx).value = value
    
    # 添加单元格内柱状图效果（条件格式）
    try:
        data_rows = len(df) - 2  # 排除总计和日均行
        if data_rows > 0:
            # 为复充率列添加数据条效果
            retention_columns = [
                ('首充次日复充率', 17),  # Q列
                ('首充3日复充率', 18),   # R列
                ('首充7日复充率', 19),   # S列
                ('首充30日复充率', 20),  # T列
            ]
            
            for col_name, col_idx in retention_columns:
                data_bar_rule = DataBarRule(
                    start_type='min',
                    start_value=0,
                    end_type='max',
                    end_value=100,
                    color='4F81BD',  # 蓝色
                    showValue=True,
                    minLength=None,
                    maxLength=None
                )
                
                data_range = f"{get_column_letter(col_idx)}2:{get_column_letter(col_idx)}{data_rows + 1}"
                ws.conditional_formatting.add(data_range, data_bar_rule)
            
            # 为其他数值列添加数据条效果
            numeric_columns = [
                ('总消耗(U)', 2),      # B列
                ('充值金额(U)', 7),     # G列
                ('新增注册人数', 24),   # X列
                ('首充人数', 25),       # Y列
                ('充值人数', 28),       # AB列
            ]
            
            for col_name, col_idx in numeric_columns:
                data_bar_rule = DataBarRule(
                    start_type='min',
                    start_value=0,
                    end_type='max',
                    end_value=None,
                    color='70AD47',  # 绿色
                    showValue=True,
                    minLength=None,
                    maxLength=None
                )
                
                data_range = f"{get_column_letter(col_idx)}2:{get_column_letter(col_idx)}{data_rows + 1}"
                ws.conditional_formatting.add(data_range, data_bar_rule)
            
            print(f"  已添加单元格内柱状图效果")
    except Exception as e:
        print(f"  添加条件格式时出错: {e}")
    
    # 设置列宽
    for col_idx in range(1, len(headers) + 1):
        column_letter = get_column_letter(col_idx)
        ws.column_dimensions[column_letter].width = 15
    
    # 保存文件
    wb.save(output_file)
    print(f"  Excel报表已保存: {output_file}")

def create_pdf_report(df, output_file):
    """
    创建PDF格式的大盘日报 - 表格形式
    """
    print(f"正在创建PDF报表: {output_file}")
    
    # 设置中文字体
    plt.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'DejaVu Sans']
    plt.rcParams['axes.unicode_minus'] = False
    
    with PdfPages(output_file) as pdf:
        # 创建表格页面
        fig, ax = plt.subplots(figsize=(24, 16))
        ax.axis('tight')
        ax.axis('off')
        
        # 准备表格数据
        table_data = []
        headers = [
            '日期', '总消耗(U)', '首充成本(U)', '一级首充成本(U)', '充提差比', '总充提差(U)', 
            '充值金额(U)', '首充充值金额(U)', '老用户充值金额(U)', '人均充值金额(U)', 
            '人均充值笔数', '首充人均充值金额(U)', '老用户人均充值金额U', '老用户付费率', 
            '14日LTV', '30日LTV', '首充次日复充率', '首充3日复充率', '首充7日复充率', 
            '首充30日复充率', '非一级首充人数/首充人数', '非一级首充人数/充值人数', 
            '首充数转化率', '新增注册人数', '首充人数', '一级首充人数', '充值人数',
            '投注用户数', '充投用户数', '首充次日复登率', '首充3日复登率', '首充7日复登率',
            '首充次日复投率', '首充3日复投率', '首充7日复投率', '投注金额(U)', 
            '出入人数比', '游戏盈亏投注比', '投充比', '佣金金额(U)', '彩金赠送充值比',
            '历史营收(历史充提差-历史消耗)', '历史充提差', '历史消耗'
        ]
        
        # 转换数据为表格格式
        for _, row in df.iterrows():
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
        table.set_fontsize(4)
        table.scale(1, 0.8)
        
        # 设置表格样式
        for i in range(len(headers)):
            table[(0, i)].set_facecolor('#4472C4')
            table[(0, i)].set_text_props(weight='bold', color='white')
        
        # 设置总计和日均行的背景色
        for i, row in enumerate(table_data):
            if row[0] in ['总计', '日均']:
                for j in range(len(headers)):
                    table[(i+1, j)].set_facecolor('#F2F2F2')
        
        # 设置标题
        plt.suptitle(f'VNL大盘日报\n备注：10.12日消耗已更正，报表已同步产品端汇率{CONFIG["EXCHANGE_RATE"]}。\n{CONFIG["EXCHANGE_RATE"]}汇率', 
                    fontsize=14, fontweight='bold', y=0.95)
        
        # 调整布局
        plt.subplots_adjust(left=0.02, right=0.98, top=0.9, bottom=0.05)
        
        pdf.savefig(fig, bbox_inches='tight', dpi=300)
        plt.close()
    
    print(f"  PDF报表已保存: {output_file}")

def main():
    """
    主函数
    """
    script_dir = os.path.dirname(os.path.abspath(__file__))
    
    print("=== VNL大盘日报生成器 ===")
    print(f"汇率设置: 1美元 = {CONFIG['EXCHANGE_RATE']} 人民币")
    
    # 查找数据文件
    def find_files(pattern):
        files = glob.glob(os.path.join(script_dir, pattern))
        print(f"查找 '{pattern}': 找到了 {len(files)} 个文件。")
        return files
    
    backend_files = find_files("download_ops_*.csv")
    channel_quality_files = find_files("推广渠道统计-渠道质量*.csv")
    user_quality_files = find_files("推广渠道统计-用户质量*.csv")
    economic_files = find_files("推广渠道统计-经济效益*.csv")
    
    # 生成数据
    daily_summary_data = generate_daily_summary_data(backend_files, channel_quality_files, user_quality_files, economic_files)
    
    if daily_summary_data is None or daily_summary_data.empty:
        print("错误：无法生成大盘日报数据")
        return
    
    # 生成Excel报表
    excel_file = os.path.join(script_dir, CONFIG["OUTPUT_EXCEL"])
    create_excel_report(daily_summary_data, excel_file)
    
    # 生成PDF报表
    pdf_file = os.path.join(script_dir, CONFIG["OUTPUT_PDF"])
    create_pdf_report(daily_summary_data, pdf_file)
    
    print("\n=== 生成完成 ===")
    print(f"Excel报表: {CONFIG['OUTPUT_EXCEL']}")
    print(f"PDF报表: {CONFIG['OUTPUT_PDF']}")

if __name__ == "__main__":
    main()
