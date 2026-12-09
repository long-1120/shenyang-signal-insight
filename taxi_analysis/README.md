# taxi\_analysis —— 出租车类比分析

（`data/train_100k.csv`，ECML/PKDD 2015，WGS84）。

## 类比映射



| 信令项目             | 出租车项目                           |
| ---------------- | ------------------------------- |
| IMSI（人 / 手机）     | TAXI\_ID（车辆 / 司机）               |
| 一条信令             | 一趟行程 TRIP（TRIP\_ID）             |
| 基站 lac/cell      | POLYLINE 的 GPS 点                |
| 站点 site          | ORIGIN\_STAND 候客站台（62 个）        |
| 区县 district      | 都市区 1km 网格 / 核心 - 内环 - 外环 - 机场  |
| timestamp 毫秒 UTC | TIMESTAMP 秒 UTC → Europe/Lisbon |
| 两时间戳差 lag        | GPS 点标称间隔 15 秒                  |
| 相邻信令间隔 gap       | 同一辆车相邻两趟行程的间隔                   |
| 西塔热点             | 15 号热点站台（发车 4,958 趟）            |
| 驻留 / 停留          | 候客停留（轨迹内停滞 + 趟次间隔）              |
| 扇区数              | 每站台发车趟次                         |

## 文件



| 文件                              | 对应 notebook                     | 分析对象                                     |
| ------------------------------- | ------------------------------- | ---------------------------------------- |
| `taxi_common.py`                | src/signal\_insight（config+viz） | 路径、配色、开源字体、`load_raw`、`profile`、`finish` |
| `D1_项目启动与数据接入.py`               | D1                              | 环境自检、接入、画像、时间换算、按天 / 小时量                 |
| `D2_数据验收与清洗.py`                 | D2 / D02                        | 完整性、规范性、唯一性、一致性、清洗→DWD、趟次间隔              |
| `D3_空间维度分析.py`                  | D03                             | 站台、关联率、站台定位、1km 网格、KDTree 间距             |
| `D4_这份数据是谁.py`                  | D04                             | 到访网格、热点、距离 ECDF、热点小时、潮汐矩阵、时刻小多图          |
| `D5_数据流水线与性能.py`                | D5                              | 流水线封装、幂等断言、阶段耗时、CSV vs pickle            |
| `D6_驻留识别.py`                    | D6                              | 锚点法停留识别、GPS 漂移、参数敏感性、停留表                 |
| `probe.py` / `probe_report.txt` | —                               | 一次性数据探查脚本与结果                             |

## 运行



```
# 用 conda 的 signal 环境（含 pandas / matplotlib / scipy）
conda activate signal
cd taxi_analysis
# 按顺序运行；首次运行会在 _cache/ 生成 pickle 缓存
python D1_项目启动与数据接入.py
python D2_数据验收与清洗.py
python D3_空间维度分析.py
python D4_这份数据是谁.py
python D5_数据流水线与性能.py
python D6_驻留识别.py
```

图片统一保存到 `image/`（200 dpi，遵循 `docs/图表规范.md`）。

## 关键口径



* 样本：100,000 趟，2013-07-01 \~ 2013-07-21（里斯本夏令时 UTC+1），430 辆车。

* 清洗：剔除空轨迹 367、首点越界 15，DWD 保留 99,618 趟（无完全重复行）。

* 热点：15 号站台；500m 内约 1/3 车辆当天到访。

* 停留：锚点法，选用半径 200m、最短时长 10min（结果对半径不敏感、对时长敏感）。

* 机场全天仅 57 趟（本 100k 子集样本极少）。