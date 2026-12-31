# Competitive Intelligence Skill（互联网科技行业竞品研究）

一个面向互联网科技行业的系统化竞品研究 Skill：按公司建立持续更新的研究档案，覆盖财报、数据底稿、业绩会、业务事件和行业研究五个模块。

适用于云计算、AI、互联网平台、企业软件、SaaS/PaaS/IaaS、数字广告、游戏及科技公司。默认输出中文，保留必要英文业务术语。

## 能做什么

- 按自然年统一季度口径，建立 / 增量更新 Excel 财务底稿；
- 生成带季度同比标注、年度汇总框、增速箭头的可编辑收入图和经营利润图；
- 输出数字为主的季度短段落财报 Word；
- 整理仅含“业绩回顾 / 未来展望”的业绩会纪要（使用管理层原话）；
- 梳理近五年业务调整、产品发布、合作与并购事件；
- 汇总行业竞争格局、技术趋势与风险。

## 交付结构

```text
Company_Name/
├── 01_Financial_Reports/     # 财报分析 Word
├── 02_Financial_Database/    # Excel 数据底稿 + 两张原生图表
├── 03_Earnings_Calls/        # 业绩会要点
├── 04_Business_Developments/ # 业务调整与并购事件
└── 05_Industry_Research/     # 行业研究摘要
```

## 安装

1. 下载或 clone 本仓库，确保根目录有 `SKILL.md`。
2. 复制整个文件夹到 Skills 目录：
   - Windows：`%USERPROFILE%\.comate\skills\`
   - macOS/Linux：`~/.comate/skills/`
3. 最终路径应为 `...\.comate\skills\competitive-intelligence-skill\SKILL.md`，不要多套一层目录。
4. 重启或 Reload 窗口；若未识别，检查目录层级与 `SKILL.md` 的 YAML frontmatter。

## 调用示例

```text
用 competitive-intelligence 建立某公司的完整研究档案，更新至最新已披露季度。
```

## 仓库结构

```text
├── SKILL.md                       # 技能入口与流程规范
├── references/                    # 图表、报告、业绩会、自然年映射等规范
├── templates/                     # 报告大纲、数据字典、空白财务模板
├── scripts/                       # Excel 图表/底稿脚本
└── agents/                        # Skill manifest
```

## 脚本依赖

- **推荐**：Windows + Excel 或 WPS COM，PowerShell STA：
  ```powershell
  powershell -STA -File scripts\build_charts_excel.ps1 -Path book.xlsx
  ```
- 备用：Python（仅基础图，无形状标注）：
  ```bash
  python scripts/build_financial_workbook.py input.xlsx output.xlsx
  ```
- 图表导出 PNG 可用于 Word：Windows 下可用 Excel COM + 剪贴板；若剪贴板不可用，本仓库不内置浏览器渲染脚本，可自行用 Chrome headless 渲染 SVG 或直接用 Excel 图表截图。

## 重要口径与限制

- 正式财务数据以公司官网、交易所、SEC 等正式披露为准；第三方数据仅用于线索和交叉核验。
- 财季与自然年可能不一致：请保留原始 FY 标签、报告期起止日期和映射说明；对财季整体偏移一个月的公司（如英伟达），机械按“结束日”映射到自然季度可能产生歧义，建议同时标注原始财季。
- 年度汇总只在四个季度完整且口径一致时计算。
- 电话会内容优先使用官方文字记录；若无官方实录，应明确标注“依据官方业绩公告 / 业绩演示”，不得把新闻稿当作电话会逐字稿。
- 不同公司的 Non-GAAP 口径、分部边界可能不同，不可直接混用。

## 免责声明

本仓库仅提供基于公开信息的研究流程与模板，不构成投资建议。示例与历史数据来自上市公司公开披露，财务数据请以公司最新公告为准。

## License

代码采用 MIT License；文档与模板采用 CC BY 4.0，除非另有说明。
