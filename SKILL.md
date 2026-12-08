---
name: customs-skill
description: >-
  基于公开海关进出口与海外采购商数据，支持单企外贸趋势与目的国/HS品类集中度分析、集团母公司与外贸子公司分列核查，以及按商品词、HS编码、目的国与联系方式条件直接筛选全球海外采购商，输出交互网页看板、A4 PDF 报告、Excel 外贸台账、文字速报与 data.json。
  触发词：海关进出口、外贸趋势、HS编码、海外采购商开发、外贸客户拓展、目的国集中度、出口分析。
---

# 海关进出口与海外采购商分析（`customs-skill`）

面向外贸业务拓展、国际物流、供应链风控与行业研究人员，提供企业进出口结构诊断、集团外贸子公司分列核查以及全球海外采购商直接检索三种实用分析方式。

## 一、适用业务场景

- **企业外贸结构诊断**：分析目标企业年度出口/进口金额与订单趋势、具体 HS 编码品类集中度（自动剥离未分类桶）、目的国市场依赖度、海外认证与外贸团队招聘节奏。
- **集团母公司与外贸子公司分列核查**：针对通过贸易/供应链子公司实际报关的集团企业，通过 `--include-subsidiaries`（或母体记录稀少时自动触发）补充核心外贸子公司的报关记录，并在表格中标注 `所属主体`，不作未去重简单混加。
- **全球海外采购商直接开发**：无需国内企业名，直接按商品词、HS 编码、买方国家与联系方式筛选（`--overseas-buyers`），输出可联系的海外采购商名录、国别/港口分布与采购频次统计。

## 二、常用命令与参数

```bash
# 1. 离线样例快速验证（不调用外部接口）
python3 <SKILL_DIR>/scripts/collect_data.py \
  --enterprise "示例新能源科技有限公司" \
  --dry-run --output-dir <输出目录> --build

# 2. 单企外贸分析（含集团外贸子公司分列与 PDF）
python3 <SKILL_DIR>/scripts/collect_data.py \
  --enterprise "<企业全称>" \
  --include-subsidiaries \
  --output-dir <输出目录> \
  --build --pdf

# 3. 按商品/HS编码/国家直接开发海外采购商（含联系方式过滤）
python3 <SKILL_DIR>/scripts/collect_data.py \
  --overseas-buyers \
  --product "battery" \
  --buyer-country "美国" \
  --with-contact \
  --output-dir <输出目录> \
  --build --pdf

# 4. 单独执行交付质量检查
python3 <SKILL_DIR>/scripts/verify_gate.py --dir <输出目录>
```

常用可选参数：
- `--enterprise`：企业全称（海外买家开发模式下可省略）。
- `--include-subsidiaries`：补充检索核心外贸/供应链子公司报关记录并与母公司分列展示。
- `--overseas-buyers`：启用全球海外采购商检索模式，可搭配 `--product`、`--hs-code`、`--buyer-country`、`--with-contact`、`--trade-rank`。
- `--no-deep-probe`：跳过关联主体合规与经营异常核查。
- `--pdf`：同步导出 A4 排版 PDF 报告。

## 三、交付物清单

1. **外贸分析网页看板与 PDF（`海关进出口监测看板_<对象>.html` / `.pdf`）**：含年度趋势图、目的国与 HS 品类分布图（或海外采购商国别/港口/频次图）、可筛选明细表与 CSV 导出。
2. **Excel 台账（`海关进出口与海外买家台账_<对象>.xlsx`）**：企业模式含外贸趋势总览、进出口年度对比、HS 编码结构、目的国与海外采购商、海外认证与外贸团队、外贸合规核查及外贸子公司分列核查；海外买家模式含海外采购商开发总览、海外采购商开发名录、目的国统计与关联 HS 编码分布。
3. **文字速报（`进出口监控速报_<对象>.md`）**：核心量化发现、关键指标表、数据清洗记录与术语注释。
4. **结构化数据包（`data.json`）**：完整结构化数据与 `quality_report`。

## 四、数据口径与边界说明

- **完整年度与 YTD 区分**：年度同比拐点分析严格使用相邻完整年度，自动排除当前未完整年度与缺年插值。
- **未分类 HS 桶隔离**：HS 品类集中度（CR3）仅基于具体 HS 编码计算，未分类/其他记录单列提示。
- **空值与精度**：`-` 表未披露，`0` 表真实为零；派生占比均标注“约/推算”。

## 五、环境配置

本目录仅连接海关专属数据服务，读取环境变量 `CUSTOMS_MCP_URL` 与 `CUSTOMS_MCP_TOKEN`（未配置时自动连接本地 `handaas-mcp-server/customs-mcp-server`）。详见 `references/deliverable-spec.md`。
