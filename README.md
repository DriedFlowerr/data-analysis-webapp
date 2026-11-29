# 跨境广告投放周报

一个面向跨境商家运营的 Streamlit 工具。导入每日投放明细后，校验数据，用 DuckDB SQL 计算两周环比，定位成交额变化最大的广告系列，并导出可复算的 Excel 周报。

## 启动

使用 Python 3.11 或更高版本。在项目目录运行：

```powershell
python -m pip install -r requirements.txt
python -m streamlit run streamlit_app.py
```

首页默认加载**模拟数据**。用侧栏可以切换上传的报表，也可以打开原来的 CSV Explorer。

CSV Explorer 支持自选 CSV 分隔符和编码、预览数据和数值列统计，以及折线图、柱状图、直方图和散点图。

## 一分钟演示

1. 打开首页，对比 2026 年 11 月 9 日至 15 日和 11 月 16 日至 22 日。两周花费均为 MYR 10,000，归因成交额由 MYR 30,000 降至 MYR 24,000，ROAS 由 **3.00× 降至 2.40×**。
2. 在成交额变化表找到广告系列 B「关键词 · 新品拓展」。下钻查看点击量保持在 4,000、归因客单价保持在 MYR 60，而点击后归因下单率从 **5.00% 降至 2.50%**。可以进一步核对商品页、库存和流量构成。
3. 下载 Excel 周报。用「数据明细」筛选本周，分别汇总「归因成交额」和「广告花费」，核对「周报摘要」中的 2.40×。「指标口径」也提供了可复制的 SUMIFS 示例。
4. 验证导入时，可下载[示例 CSV](examples/roas_case.csv)，复制一行至文件末尾后上传。页面会给出重复记录的两个行号，修正后即可出报。

## 上传格式

支持 UTF-8 或 GB18030 编码的逗号分隔 CSV，以及 XLSX 的第一个工作表。表头使用以下字段，顺序可以调整。

| 字段 | 要求 |
| --- | --- |
| `date` | `YYYY-MM-DD` 或 Excel 日期。使用源报表的本地日。 |
| `market`, `currency`, `attribution_window` | 文件内各自统一。例如 `MY`、`MYR`、`7d_click`。 |
| `campaign_id`, `campaign_name` | 广告系列 ID 和名称。每个日期与广告系列 ID 的组合唯一。带前导零的 ID 以文本保存。 |
| `impressions`, `clicks`, `attributed_orders` | 非负整数。 |
| `spend`, `attributed_sales` | 同一币种的非负金额，最多两位小数。 |

使用同一来源、同一点击归因窗口且归因已结算的明细。两周均按周一至周日计算，每个日期须有记录。若某广告系列在其中一周没有记录，其计数和金额按零汇总。缺报和真实停投需要在源数据中核对。上传文件大小上限为 20 MB。

## 指标口径

- **ROAS** = 归因成交额合计 ÷ 广告花费合计。
- **点击率** = 点击量合计 ÷ 曝光量合计。
- **点击后归因下单率** = 归因订单合计 ÷ 点击量合计。
- **归因客单价** = 归因成交额合计 ÷ 归因订单合计。
- **环比** =（本周 − 上周）÷ 上周。点击率和下单率的绝对变化以百分点展示。分母为零时，相关结果留空。

## 项目结构

```text
streamlit_app.py            Streamlit 部署入口、首页看板和广告系列下钻
reporting/
├── __init__.py             Python 包入口
├── input.py                读取 CSV/XLSX，校验日级明细，筛选可对比的完整自然周
├── metrics.py              用 DuckDB SQL 计算周环比、日趋势和广告系列对比
└── excel.py                把指标、源明细和口径导出为 Excel 周报
examples/
└── roas_case.csv           首页默认加载的两周模拟投放数据
pages/
└── CSV_Explorer.py         侧栏中保留的通用 CSV 浏览和图表页面
.streamlit/
└── config.toml             界面主题和上传大小上限
requirements.txt            本地和云端部署所需的 Python 依赖
.gitignore                  Git 忽略规则
README.md                   启动、演示、上传和指标口径说明
```

本地产生的截图和 Excel 周报可以保存到 `outputs/`。该目录由 Git 忽略。
