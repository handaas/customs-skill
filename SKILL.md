---
name: customs-skill
description: >-
  基于公开海关进出口与海外采购商数据，支持单企外贸趋势与全量目的国/HS集中度诊断、集团外贸子公司分列核查、多企出海格局横向对标（--compare，含重合/独占市场、CR3/HHI与合规时效双轨），以及海外精准采购商分层与B2B拓客CRM（--mode targeted_buyers / --overseas-buyers），输出可编辑Word 专报（.docx）、多工作表 Excel 台账（.xlsx）与结构化 data.json。
  触发词：海关进出口、外贸趋势、HS编码、出海对标、同行出口对比、海外采购商开发、精准外贸拓客、目的国集中度、HHI、出口分析。
---

# 海关进出口与全球外贸分析（`customs-skill`）

面向外贸业务拓展、出海战略、国际物流、供应链风控与行业投研团队，基于单一专属海关数据源闭环，提供四大实用分析模式：单企进出口全维诊断、集团外贸子公司分列核查、多企出海格局横向对标，以及海外精准采购商分层与 B2B 拓客 CRM。

海外采购商开发名录支持按位置分层。指定交易排名或使用精准采购商模式时沿用原顺序。仅当本次命令设置 `HANDAAS_STRATIFIED_PAGES=1`、预算至少 3 页、预计页数至少 100 且达到预算的 3 倍时启用。首页保留，其他区段各取中部一页，报告标注实际页码。

## 一、适用业务场景

1. **单企外贸结构与合规诊断（默认 `enterprise` 模式）**：
   - 全量拉取出口目的国分布（默认 `pageSize=50` 多页拉全，自动隔离未披露目的国桶），计算目的国 Top1 / CR3 / HHI 集中度与具体 HS 编码集中度（自动剥离未分类桶）。
   - 同步采集多年度出口趋势与进口趋势（双向供应链核查）、海外认证、外贸招聘脉冲；并穿透母公司及关联子公司行政处罚与经营异常，按「当前在列/近12个月」与「12个月前/已移出」双轨切分。
   - 支持 `--include-subsidiaries`（或母体记录稀疏时自动触发）按「所属主体」分列核查核心外贸/供应链子公司报关记录，不作未去重简单混加。
2. **多企出海格局横向对标（`--compare "企业A,企业B[,企业C]"`）**：
   - 横向对比 2–4 家同行企业 10–15 年出口/进口周期、全量出口目的国版图、正面重合市场 vs 各方独占前沿市场、目的国 CR3/CR5/HHI、核心 HS 品类、海外认证、近 3 月外贸招聘脉冲及关联主体当前/历史合规双轨。
3. **海外精准采购商分层与 B2B 拓客 CRM（`--mode targeted_buyers`）**：
   - 无需国内企业名，按商品词（`--product`）、买方国家（`--buyer-country`）、HS 编码（`--hs-code`）、邮箱/电话（`--has-email` / `--has-phone`）与贸易规模（`--trade-rank`）多页精准检索。
   - 自动对照全库基数与可触达筛选池，采用多语种物流词典剥离国际货代/3PL 通道方，提纯终端直客并按近 12 个月活跃度、双触达、订单频次、披露采购额与垂类相关性生成 P0 / P1 / P2 拓客 CRM 名录与共现 6 位 HS 组合报价线索。
4. **全球海外采购商快速开发（`--overseas-buyers`）**：
   - 筛选海外买方名录、目的国与高频清关目的港分布、直客与国际货代/3PL 分离、采购频次分层与电话/邮箱联系方式覆盖率。

## 二、常用命令与参数

```bash
# 1. 离线样例快速验证（不调用外部接口）
python3 <SKILL_DIR>/scripts/collect_data.py \
  --enterprise "示例新能源科技有限公司" --dry-run \
  --output-dir <输出目录> --build

# 2. 单企外贸诊断（全量目的国 + 进口趋势 + 子公司分列 + 合规双轨 → Word + Excel + data.json）
python3 <SKILL_DIR>/scripts/collect_data.py \
  --enterprise "宁德时代新能源科技股份有限公司" \
  --include-subsidiaries --output-dir <输出目录> --build

# 3. 多企出海格局横向对标（Word 专报 + Excel 台账 + data.json）
python3 <SKILL_DIR>/scripts/collect_data.py \
  --compare "宁德时代新能源科技股份有限公司,阳光电源股份有限公司" \
  --output-dir <输出目录> --build

# 4. 海外精准采购商分层与 B2B 拓客 CRM（Word 专报 + Excel CRM + data.json）
python3 <SKILL_DIR>/scripts/collect_data.py \
  --mode targeted_buyers --product "inverter" --buyer-country "德国" --has-email "是" \
  --page-size 50 --output-dir <输出目录> --build

# 5. 全球海外采购商快速开发（Word 专报 + Excel 名录 + data.json）
python3 <SKILL_DIR>/scripts/collect_data.py \
  --overseas-buyers --product "battery" --buyer-country "美国" --with-contact \
  --max-pages 4 --output-dir <输出目录> --build

# 6. 已有 data.json 独立重编译与交付检查
python3 <SKILL_DIR>/scripts/build_deliverables.py --input <输出目录>/data.json --output-dir <输出目录>
python3 <SKILL_DIR>/scripts/verify_gate.py <输出目录>
```

常用可选参数：
- `--enterprise`：单企模式下的企业全称或标识。
- `--compare`：多企对标模式，逗号分隔 2–4 家企业名称。
- `--mode`：显式指定 `enterprise` / `overseas_buyers` / `compare` / `targeted_buyers`。
- `--product` / `--hs-code` / `--buyer-country` / `--has-email` / `--has-phone` / `--with-contact` / `--trade-rank`：海外采购商精准过滤条件。
- `--include-subsidiaries`：单企模式下分列核查核心外贸/供应链子公司报关记录。
- `--page-size` 控制明细每页条数，默认 50，支持 1 至 50。
- 精准采购商常规最多采集 5 页。总量稳定且少量补页可取全时，默认最多追加 2 页。填写 `--max-pages` 可限定明细页数并关闭补页。可通过环境变量 `HANDAAS_TAIL_PAGES` 将补页上限设为 0 至 10 页。筛选明细计费待确认时暂停分页，并跳过未筛选全库基数查询。
- `--probe-top` / `--no-deep-probe`：控制关联主体合规穿透数量（默认 12）或关闭穿透。

## 三、交付物清单与 V3 检查项

**Word 版式**随业务场景确定。海外采购商研究、境外客户开发采用地球与航线，进出口与贸易合规、出口市场比较采用集装箱货轮。同一场景沿用对应的构图和配色。A4 封面文字用可编辑段落排版，禁用表格和文本框。正文表格不设可见边框，保留业务图表、数据来源和统计口径。按 `requirements.txt` 安装依赖，Pillow 用于绘制封面插图。使用 `scripts/build_deliverables.py` 生成，并由 `scripts/verify_gate.py` 校验。

全四类场景统一交付 **Word 专报（`.docx`）+ Excel 台账（`.xlsx`）+ 结构化 `data.json`**（不再产出 `.html`、`.md`、`.pdf` 或 `.pptx` 文件）：

- **机构级可编辑 Word 专报（`.docx`）**：独立 A4 报告封面（首页隐藏页眉页脚，采用场景插图）、中文字体使用微软雅黑，语言设为 `zh-CN`、顶部「数据洞察」、内存光栅化 2x 高清矢量图表（磁盘零 `.html` 残留）、结构化业务分析表，以及文末两个附录（「附录一：口径与边界」+「附录二：指标口径与专业术语注释」）。
- **Excel 台账**按场景列示历年进出口金额、出口目的国、商品编码、直接采购商、货代和物流商。比较多家企业时，分别列示共同出口市场和仅一家企业出口的市场。
- **结构化数据包（`data.json`）**：含清洗后结构化数据、`data_insights`、`quality_report` 与 `risk_dual_track`。
- **质量检查（`verify_gate.py`）**：内置 V3 检查项，强制校验仅交付 `.docx` + `.xlsx` + `data.json`（禁止残留 `.html`/`.md`/`.pdf`/`.pptx`）、Word 封面/首页隐藏页眉页脚/`微软雅黑`+`zh-CN` 字体锁定/彩色「数据洞察」/嵌入式高清图表/文末两个附录、跨文件指标一致性及零底层技术术语泄露。

**Excel 阅读重点**　按场景先看采购商、企业贸易趋势或同业比较，再查交易时间、目的国和已披露金额。详见 [Excel 阅读重点及格式](references/deliverable-spec.md#excel-阅读重点及格式)。

## 四、数据口径与纪律

- **完整年度与 YTD 隔离**：年度同比与峰值严格基于相邻完整自然年度计算，当年未完整年度（YTD）单列标注，缺年不插值。
- **分类缺口与货代隔离**：未分类 HS 桶与未披露目的国桶单独隔离，不混入 CR3/HHI；海外买家开发与精准拓客模式自动分离国际货代/3PL 收货人与终端直客。
- **合规时效双轨**：行政处罚与经营异常严格区分「当前在列/近12个月」与「12个月前/已移出」，避免历史记录掩盖当前状态。
- **空值与精度**：`-` 表示公开库未披露，`0` 表示真实为零；派生占比与 HHI 均明确标注“约/推算”。

## 五、环境配置

本目录严格遵循单服务闭环，仅读取环境变量 `CUSTOMS_MCP_URL` 与 `CUSTOMS_MCP_TOKEN`（未配置时自动连接本地 `handaas-mcp-server/customs-mcp-server`）；图表内存渲染需 Node.js + Playwright/Chromium。详见 `references/deliverable-spec.md`。

## 无数据早退约定

- 若实时查询在当前业务维度全库 0 命中（含主体未匹配或双主体对比中任一方无数据），脚本将**直接终止报告生成**（不产出空壳 Word/Excel），输出结构化 `status="no_data"` 提示并以退出码 `2` 结束。
- 遇到退出码 `2` 时，请直接向用户说明无法分析的原因与排查建议（核对工商全称、切换核心运营子公司或放宽检索条件），严禁编造数据或强行生成空报告。

## 报告写法

Excel 中有可列示的指标时，另附「指标口径」表。分列直接采购商、货运代理和物流企业。联系方式栏区分电话和邮箱，只有实际联系记录才填写跟进结果。金额注明币种和覆盖年份。

区分进出口方向、申报月份、商品编码和金额单位。抽样交易用于说明商品与交易对象，汇总金额单独列示。

标题直接写所查事项。正文先列事实与统计范围，再写判断或待核实的材料。保留原始名称和披露精度，避免用颜色代替具体建议。
