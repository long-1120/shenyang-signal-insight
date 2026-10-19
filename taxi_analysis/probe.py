# -*- coding: utf-8 -*-
"""出租车数据探查：类比 D1 的 profile()"""
import io, json, sys
import pandas as pd
import numpy as np

DATA = r"C:\Users\GSL\Desktop\signal-insight\data\train_100k.csv"
OUT = r"C:\Users\GSL\Desktop\signal-insight\taxi_analysis\probe_report.txt"

buf = io.StringIO()
def p(*a):
    print(*a, file=buf)

df = pd.read_csv(DATA)
p("行数 x 列数:", df.shape)
p("\n--- 字段画像 ---")
for c in df.columns:
    p(f"{c:14s} dtype={str(df[c].dtype):8s} 缺失={df[c].isna().sum():6d} "
      f"缺失率={df[c].isna().mean():.4%} 唯一值={df[c].nunique()}")

p("\n--- CALL_TYPE 分布 ---"); p(df['CALL_TYPE'].value_counts(dropna=False).to_string())
p("\n--- DAY_TYPE 分布 ---"); p(df['DAY_TYPE'].value_counts(dropna=False).to_string())
p("\n--- MISSING_DATA 分布 ---"); p(df['MISSING_DATA'].value_counts(dropna=False).to_string())

# 时间戳（UTC 秒）
ts = pd.to_datetime(df['TIMESTAMP'], unit='s', utc=True)
p("\n--- 时间范围(UTC) ---", ts.min(), "~", ts.max())
ts_lis = ts.dt.tz_convert('Europe/Lisbon')
p("--- 时间范围(里斯本) ---", ts_lis.min(), "~", ts_lis.max())

# POLYLINE 解析
def parse_line(s):
    try:
        return json.loads(s)
    except Exception:
        return None
poly = df['POLYLINE'].map(parse_line)
lens = poly.map(lambda x: len(x) if x is not None else -1)
p("\n--- POLYLINE 点数统计 ---")
p("解析失败:", (lens == -1).sum())
p("空轨迹(0点):", (lens == 0).sum())
p(lens[lens > 0].describe(percentiles=[.5,.9,.99]).to_string())
p("采样间隔标称 15 秒；轨迹时长(分钟)统计:")
dur_min = lens[lens > 0] * 15 / 60
p(dur_min.describe(percentiles=[.5,.9,.99]).to_string())

# 坐标范围（用非空轨迹的首尾采样）
valid = poly[lens > 0]
all_first = np.array([x[0] for x in valid])
p("\n--- 首点 lng 范围 ---", float(np.nanmin(all_first[:,0])), float(np.nanmax(all_first[:,0])))
p("--- 首点 lat 范围 ---", float(np.nanmin(all_first[:,1])), float(np.nanmax(all_first[:,1])))

p("\n--- TAXI_ID 数量 ---", df['TAXI_ID'].nunique())
p("--- ORIGIN_STAND 数量 ---", df['ORIGIN_STAND'].nunique())
p("--- ORIGIN_CALL 数量 ---", df['ORIGIN_CALL'].nunique())

# 每辆车的趟次数
p("\n--- 每车趟次数 ---")
p(df.groupby('TAXI_ID').size().describe(percentiles=[.5,.9,.99]).to_string())

# 站台发车趟次 top
p("\n--- ORIGIN_STAND 发车趟次 top15 ---")
p(df['ORIGIN_STAND'].value_counts().head(15).to_string())

# 按天/小时（里斯本时间）
p("\n--- 按日期趟次数 ---")
p(ts_lis.dt.date.value_counts().sort_index().to_string())

with io.open(OUT, 'w', encoding='utf-8') as f:
    f.write(buf.getvalue())
print("done", len(buf.getvalue()))
