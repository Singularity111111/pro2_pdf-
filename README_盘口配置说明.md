# 通用盘口报表生成器使用说明

## 概述
这是一个通用的盘口报表生成器，支持通过配置来适配不同的盘口。只需要修改配置区域，就可以为不同盘口生成相应的报表。

## 主要特性
- ✅ 支持多盘口配置
- ✅ 美观的图表和颜色编码
- ✅ 自动生成PDF和XLSX格式报表
- ✅ 负值红色显示
- ✅ 蓝色渐变复充率图表
- ✅ 灰色能量条关键指标图表

## 配置说明

### 1. 盘口基本信息配置
```python
PIT_CONFIG = {
    'name': '产品二',           # 盘口名称
    'code': 'VNL',            # 盘口代码
    'exchange_rate': 18.7,     # 汇率
    'date_format': '%m%d',     # 日期格式
    'month_format': '%m月',    # 月份格式
    'output_dir': '.',         # 输出目录
}
```

### 2. 文件匹配规则配置
```python
'file_patterns': {
    'backend': 'download_ops_*.csv',                    # 后台数据文件
    'retention_login': 'download_first_login_return_全平台_*.csv',  # 登录留存
    'retention_recharge': 'download_first_recharge_return_全平台_*.csv',  # 充值留存
    'ltv_all': 'download_ltv_全平台_*.csv',           # 全平台LTV
    'ltv_sms': 'download_ltv_*1102*|download_ltv_*1103*|download_ltv_*1107*|download_ltv_*1113*',  # 短信LTV
    'ltv_influencer': 'download_ltv_*1109*',           # 网红LTV
    'ltv_placement': 'download_ltv_*1104*|download_ltv_*1105*|download_ltv_*1108*|download_ltv_*1110*',  # 投放LTV
},
```

### 3. 渠道代码映射配置
```python
'channel_codes': {
    'sms': ['1102', '1103', '1107', '1113'],      # 短信渠道代码
    'influencer': ['1109'],                       # 网红渠道代码
    'placement': ['1104', '1105', '1108', '1110'] # 投放渠道代码
},
```

### 4. 报表标题配置
```python
'report_titles': {
    'daily': 'VNL大盘日报',
    'sms': 'VNL短信日报',
    'influencer': 'VNL网红日报',
    'placement': 'VNL投放日报',
    'placement_details': 'VNL投放明细'
},
```

### 5. 文件名模板配置
```python
'filename_templates': {
    'daily_xlsx': '{name}-{code}日报-{month}.xlsx',
    'daily_pdf': '{name}-{code}日报-{date}.pdf',
    'sms_pdf': '{name}-{code}短信日报-{date}.pdf',
    'influencer_pdf': '{name}-{code}网红日报-{date}.pdf',
    'placement_pdf': '{name}-{code}投放日报-{date}.pdf',
    'placement_details_pdf': '{name}-{code}投放明细-{date}.pdf'
}
```

## 使用示例

### 示例1：产品二-VNL（当前配置）
```python
def generate_vnl_reports():
    """生成VNL报表"""
    generator = ConfigurableReportGenerator()
    generator.generate_all_reports()
```

### 示例2：产品三-ABC
```python
def generate_abc_reports():
    """生成ABC报表"""
    abc_config = PIT_CONFIG.copy()
    abc_config.update({
        'name': '产品三',
        'code': 'ABC',
        'exchange_rate': 20.0,  # 不同汇率
        'channel_codes': {
            'sms': ['2201', '2202'],      # 不同的渠道代码
            'influencer': ['2203'],
            'placement': ['2204', '2205']
        }
    })
    
    generator = ConfigurableReportGenerator(abc_config)
    generator.generate_all_reports()
```

### 示例3：产品四-XYZ
```python
def generate_xyz_reports():
    """生成XYZ报表"""
    xyz_config = PIT_CONFIG.copy()
    xyz_config.update({
        'name': '产品四',
        'code': 'XYZ',
        'exchange_rate': 15.5,
        'channel_codes': {
            'sms': ['3301', '3302', '3303'],
            'influencer': ['3304'],
            'placement': ['3305', '3306', '3307', '3308']
        }
    })
    
    generator = ConfigurableReportGenerator(xyz_config)
    generator.generate_all_reports()
```

## 美观特性

### 1. 颜色编码
- **总消耗**：蓝色微蓝白底柱状图
- **关键指标**（首充充值金额、总充提差、老用户充值金额、首充转化率、新增注册人数）：灰色能量条柱状图
- **复充率**（首充次日复充率到首充30日复充率）：蓝色深浅排序
- **负值**：红色显示
- **正值**：绿色显示

### 2. 图表类型
- 柱状图：用于显示数值对比
- 能量条：用于显示关键指标
- 渐变色彩：用于显示趋势变化
- 颜色编码：用于显示正负值

## 如何为新盘口配置

1. **复制配置模板**：
   ```python
   new_pit_config = PIT_CONFIG.copy()
   ```

2. **修改基本信息**：
   ```python
   new_pit_config.update({
       'name': '新产品名称',
       'code': '新产品代码',
       'exchange_rate': 新汇率,
   })
   ```

3. **修改渠道代码**：
   ```python
   new_pit_config['channel_codes'] = {
       'sms': ['新短信代码1', '新短信代码2'],
       'influencer': ['新网红代码'],
       'placement': ['新投放代码1', '新投放代码2']
   }
   ```

4. **修改文件匹配规则**（如果需要）：
   ```python
   new_pit_config['file_patterns']['ltv_sms'] = 'download_ltv_*新代码*'
   ```

5. **创建生成函数**：
   ```python
   def generate_new_pit_reports():
       generator = ConfigurableReportGenerator(new_pit_config)
       generator.generate_all_reports()
   ```

## 输出文件

### 日报
- **XLSX格式**：`产品二-VNL日报-10月.xlsx`
- **PDF格式**：`产品二-VNL日报-1018.pdf`

### 其他报表（待实现）
- **短信日报**：`产品二-VNL短信日报-1018.pdf`
- **网红日报**：`产品二-VNL网红日报-1018.pdf`
- **投放日报**：`产品二-VNL投放日报-1018.pdf`
- **投放明细**：`产品二-VNL投放明细-1018.pdf`

## 注意事项

1. **文件命名**：确保CSV文件按照配置的命名规则命名
2. **渠道代码**：确保渠道代码与实际文件中的代码一致
3. **汇率设置**：根据实际汇率设置正确的汇率值
4. **文件路径**：确保CSV文件在正确的目录中

## 扩展功能

如需添加新的报表类型或修改现有报表，可以：

1. 在配置中添加新的报表类型
2. 实现对应的生成方法
3. 添加相应的美观图表
4. 更新文件名模板

这样就能轻松地为不同盘口生成美观的报表了！


