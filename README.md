# Discord Community Analysis

一套针对 Discord 频道聊天记录的**抓取 → 打标 → 维度分析**全流程脚本，输出可视化的 Excel 报告（含图表、配色、自动结论）。

适用于产品社区、AI 工具用户群、Discord Server 等场景的用户画像、痛点挖掘和话题趋势分析。

## 流程概览

```
[Discord 频道]
      │ 1. 抓取
      ▼
chat.json
      │ 2. 打标 + 用户画像
      ▼
*_Discord_Analysis_Report.xlsx        （7 个 sheet：用户画像 / HVU / 标签分布 / 异动 / 总览 …）
      │ 3. 维度可视化
      ▼
*_Discord_维度分析报告.xlsx           （3 个 sheet：用户分层 / 地域时区 / 痛点话题趋势）
```

## 目录结构

```
.
├── scrapers/
│   └── discord_scraper.py                      # 1. 频道消息慢速爬取
├── tagger/
│   └── tag_and_user_profile_report.py          # 2. 打标 + HVU 评分 + 综合报告
├── analyzer/
│   └── visual_dimension_analysis_report.py     # 3. 三维度可视化报告
├── requirements.txt
├── .gitignore
├── LICENSE
└── README.md
```

## 安装

需要 Python 3.9+。

```bash
pip install -r requirements.txt
```

## 使用方法

### Step 1 · 抓取频道消息

打开 `scrapers/discord_scraper.py`，填入：

- `TOKEN`：你的 Discord token
- `CHANNEL_ID`：要抓取的频道 ID
- `OUTPUT_FILE`：输出文件名（如 `civitai_chat.json`）
- `AFTER_DATE` / `BEFORE_DATE`：时间范围

然后运行：

```bash
python scrapers/discord_scraper.py
```

注意事项：

- 每次请求间隔 2~4 秒，避免触发 Discord 风控
- 遇到 429 限速会自动等待重试
- **不要同时跑多个实例**
- 抓完后建议改一次 Discord 密码以刷新 token

### Step 2 · 打标 + 用户画像

```bash
python tagger/tag_and_user_profile_report.py --input civitai_chat.json
# 或自定义输出
python tagger/tag_and_user_profile_report.py -i dreamina_chat.json -o dreamina_report.xlsx
```

产出 7 个 sheet：

| Sheet | 内容 |
|---|---|
| User Profiles | 全量用户画像（活跃度、技术水平、痛点、HVU 分数等） |
| HVU Users | 高价值用户清单（S/A/B 档） |
| Comment Labels | 每条消息的标签结果 |
| Label Distribution | 标签分布统计 |
| Anomaly Report | 最新月份相对整体基线的标签变化 |
| High Value Insights | Top 10 高分用户摘要 |
| Summary | 总览指标 |

### Step 3 · 维度可视化报告

```bash
python analyzer/visual_dimension_analysis_report.py --input civitai_Discord_Analysis_Report.xlsx
# 自定义产品名和输出
python analyzer/visual_dimension_analysis_report.py -i dreamina_report.xlsx -p Dreamina -o out.xlsx
```

产出 3 个带图表与自动结论的 sheet：

- **维度1 · 用户分层与技术画像**：层级分布、技术水平、活跃频次、Prompt 风格、审美偏好
- **维度2 · 地域与时区分布**：时区分布、地区分布、S-Tier 时区、各时区技术等级
- **维度3 · 痛点话题趋势分析**：话题标签排名、趋势异动、月度结构、痛点分布、各层级 Top5 痛点

## 关键算法说明

- **HVU（High Value User）评分**：综合技术水平、用户类型、活跃频次、建设性发言四个维度，加权后映射到 S/A/B/C/D 五档
- **打标关键词**：14 类标签（价格抱怨 / 服务器延迟 / 功能需求 / 质量问题 / 审核过滤 / 竞品对比 等），全部硬编码在 `tagger/tag_and_user_profile_report.py` 中，可按需扩展
- **异动检测**：以全部数据为基线，对比最新月份各标签占比变化幅度

## 隐私与合规

- **不要把含真实 token、用户消息或抓取结果的文件 commit 进仓库**（已在 `.gitignore` 中默认排除 `*.json` / `*.xlsx`）
- 抓取的内容仅用于聚合分析，不要公开发布原始消息
- 遵守 Discord 的 [服务条款](https://discord.com/terms) 和目标频道的社区规则

## License

MIT
