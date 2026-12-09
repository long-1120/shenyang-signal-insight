# shenyang-signal-insight

用沈阳 2018 年国庆的手机信令样本，回答"国庆傍晚来西塔的人几点来、待多久、从哪来、还去了哪"，并把分析做成每天能运行、结果可复现、口径可追溯的流水线。

> **来源说明**
>
> 本项目基于 [Azurekite/signal-insight](https://github.com/Azure1210/signal-insight) 教学项目整理而来，原作者为 Azurekite，原项目采用 MIT 许可证。
> 我在原项目基础上完成了 D7 西塔访客分析、`taxi_analysis/` 出租车类比分析，并整理了项目文档与仓库配置。
> 二次使用或引用时，请保留原作者的版权声明，详见 [LICENSE](LICENSE)。

## 目录

| 位置                  | 是什么                                                | 进 Git 吗              |
| --------------------- | ----------------------------------------------------- | ---------------------- |
| `data/`               | 本地数据：`signal.db`（ODS 库，脱敏样本）             | **不进**               |
| `docs/`               | 工程规范、数据字典、图表规范、发现清单                | 进                     |
| `notebook/`           | 每天的分析（`D1`–`D7`），运行结果自动清空             | 进                     |
| `src/signal_insight/` | 代码包：notebook、脚本、测试都从这里 import           | 进                     |
| `taxi_analysis/`      | 出租车轨迹数据的类比分析（D1–D6 脚本与说明）          | 进                     |
| `configs/`            | 业务参数的唯一来源（`settings.yaml`）                 | 进                     |
| `pyproject.toml`      | 包的身份证：名字、依赖、构建方式                      | 进                     |

## 怎么开始

1. 准备 Python 3.12+ 环境（推荐 conda），安装依赖：

   ```bash
   python -m pip install -e .
   ```

2. 把脱敏后的 `signal.db` 放进 `data/`。仓库不含数据文件，没有数据时依赖数据库的 cell 会报错，跳过即可。
3. 在 `notebook/` 里按编号顺序打开 notebook，从 D1 开始运行。

运行测试：

```bash
python -m pytest                 # 单元测试与契约测试（自动跳过需要真实库的 smoke 用例）
python -m pytest --run-smoke     # 额外跑 data/signal.db 的对账测试
```

## 我在原项目上做的事

- 新增 `D7` 西塔访客分析：到访时段、停留时长、来源地与每小时商圈停留人数
- 新增 `taxi_analysis/`：用波尔图出租车轨迹数据做与信令分析同构的类比练习（D1–D6）
- 补充 D07–D08 的分析口径参数（`configs/settings.yaml`）与对应文档
- 整理仓库：缓存、临时渲染产物、临时 notebook 移出版本控制，并补充忽略规则

## 数据与合规

- `data/` 与任何明细行都不进版本库；`.gitignore` 已排除 `*.db`、`*.csv`、缓存与出图
- 对外只展示聚合结果，不展示可识别到个人的 IMSI、手机号或完整轨迹
- 样本为脱敏后的教学数据，仅用于分析方法的演示

## 许可证

MIT，详见 [LICENSE](LICENSE)。原项目版权归 Azurekite 所有，本仓库的增量修改版权归高帅龙所有。
