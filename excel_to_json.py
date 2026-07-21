import pandas as pd
import json
import re
import math

# ---------- 辅助清洗函数 ----------
def extract_number(value):
    """从字符串中提取第一个数字（整数），如果无法提取则返回 None"""
    if pd.isnull(value):
        return None
    if isinstance(value, (int, float)):
        return int(value)
    match = re.search(r'\d+', str(value))
    if match:
        return int(match.group())
    return None

def safe_int(value):
    """安全的整数转换，失败返回 None，支持带货币符号和逗号"""
    try:
        if pd.isnull(value):
            return None
        cleaned = str(value).replace('¥', '').replace('$', '').replace(',', '').strip()
        if cleaned == '':
            return None
        if '.' in cleaned:
            return int(float(cleaned))
        return int(cleaned)
    except (ValueError, TypeError):
        return None

# ---------- 读取 Excel ----------
df = pd.read_excel('board_info.xlsx', engine='openpyxl')

# 列名映射
column_mapping = {
    '名称': 'name',
    '状态': 'status',
    '版本': 'version',
    '基础': 'base',
    '年份': 'year',
    '类型': 'type',
    '人数': 'players',
    '代理': 'agent',
    'BGG排名': 'bgg_rank',
    '开局次数': 'play_count',
    '购入渠道': 'purchase_channel',
    '购入价': 'purchase_price',
    '售出价': 'sell_price',
    '备注': 'notes'
}

# 只保留存在的列
existing_columns = [col for col in column_mapping.keys() if col in df.columns]
df = df[existing_columns].rename(columns=column_mapping)

# ---------- 清洗各列 ----------
# 年份：整数
if 'year' in df.columns:
    df['year'] = df['year'].apply(safe_int)

# BGG排名：整数
if 'bgg_rank' in df.columns:
    df['bgg_rank'] = df['bgg_rank'].apply(safe_int)

# 开局次数：提取数字（兼容 "5+" 等），缺失填0
if 'play_count' in df.columns:
    df['play_count'] = df['play_count'].apply(lambda x: extract_number(x) if pd.notnull(x) else 0)
    df['play_count'] = df['play_count'].fillna(0).astype(int)

# 购入价：整数
if 'purchase_price' in df.columns:
    df['purchase_price'] = df['purchase_price'].apply(safe_int)

# 售出价：整数
if 'sell_price' in df.columns:
    df['sell_price'] = df['sell_price'].apply(safe_int)

# 其他文本列填充空字符串（注意：状态列若有空值，会变成空字符串，但 Excel 中通常有值）
text_columns = ['name', 'status', 'version', 'base', 'type', 'players', 'agent', 'purchase_channel', 'notes']
for col in text_columns:
    if col in df.columns:
        df[col] = df[col].fillna('')

# 将 NaN 转为 None
df = df.where(pd.notnull(df), None)

# ---------- 转换为字典列表 ----------
records = df.to_dict(orient='records')

# ---------- 后处理：强制将数值字段转为整数或 None ----------
def clean_value(v):
    if v is None or pd.isnull(v):
        return None
    if isinstance(v, float):
        if math.isnan(v) or math.isinf(v):
            return None
        if v.is_integer():
            return int(v)
        return v
    if isinstance(v, int):
        return v
    return v

numeric_fields = ['year', 'bgg_rank', 'play_count', 'purchase_price', 'sell_price']

for record in records:
    for field in numeric_fields:
        if field in record:
            record[field] = clean_value(record[field])
    if record.get('play_count') is None:
        record['play_count'] = 0

# ---------- 输出 JSON ----------
with open('board_info.json', 'w', encoding='utf-8') as f:
    json.dump(records, f, ensure_ascii=False, indent=2)

print(f'✅ 成功转换 {len(records)} 条记录到 board_info.json')