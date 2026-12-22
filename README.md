# 海关进出口与全球外贸分析（`customs-skill`）

面向外贸业务拓展、出海战略、国际物流与供应链风控人员，支持**单企外贸进出口与合规双轨诊断**、**集团外贸子公司分列核查**、**多企出海格局横向对标**（`--compare`）以及**海外精准采购商分层与 B2B 拓客 CRM**（`--mode targeted_buyers` / `--overseas-buyers`），全场景统一产出**机构级可编辑 Word 专报（`.docx`）**、**多工作表 Excel 台账（`.xlsx`）**与结构化 **`data.json`**。

## 一句话安装

### 给智能体的一句话安装指引（旷湖 SKILL 平台）

将下方整段复制给你的 AI 智能体，仅替换最后一行的 Token 即可完成安装、配置并按需正式执行真实查询：

```text
请帮我安装并配置 customs-skill：
1. 阅读并遵循本 Skill 的 SKILL.md 与 README.md，仓库地址按网络环境二选一：
   国外环境：https://github.com/handaas/customs-skill
   国内环境：https://gitee.com/handaas/customs-skill
   按当前环境规范安装到实际包含 SKILL.md 的目录；保留已有配置，不默认全局注册。
2. 使用旷湖 SKILL 平台在线 MCP：配置 CUSTOMS_MCP_URL（默认地址 https://mcp.handaas.com/customs/customs_bigdata，平台返回地址优先）；不部署本地 MCP，不索要 INTEGRATOR_ID / SECRET_ID / SECRET_KEY。
3. 将下方提供的完整 CUSTOMS_MCP_TOKEN 仅作为本 Skill 专属环境变量 CUSTOMS_MCP_TOKEN 注入运行 Python 的进程，不要配置或复用其他共享或跨 Skill 令牌变量；环境变量必须真正到达该进程，原样保留逗号等字符，不拆分、不解码、不放进 URL、不手动加 Bearer，不写入仓库、README、SKILL.md、示例配置、报告或终端历史，也不回显 Token 或原始鉴权错误。
4. 按本指引正式执行真实查询：使用 collect_data.py --build 按业务场景生成 Word 专报（.docx）、Excel 台账（.xlsx）、结构化 data.json，并通过 verify_gate.py 完成交付质量验收。安装依赖后在 Skill 目录运行 scripts/install_charts.py 校验离线 ECharts（隔离网络可用 --from-dir 指定本地资源目录），生成离线图表需要 Node.js，Word 高清图谱嵌入需本机可用 Chromium / Chrome / Edge。
5. 仅返回脱敏结果：安装目录、服务连接与工具元数据状态、真实查询数据范围与交付文件路径；缺少地址或 Token 时明确指出缺失项。

CUSTOMS_MCP_TOKEN：<在此粘贴本人在旷湖 SKILL 平台获取的 customs-skill 专属完整 Token>
```

### 命令行手动安装与环境变量配置

```bash
python3 -m pip install -r customs-skill/requirements.txt
python3 customs-skill/scripts/install_charts.py

# （可选）配置远程在线 MCP 服务地址与专属令牌；未配置时自动连接本地 handaas-mcp-server
export CUSTOMS_MCP_URL="https://mcp.handaas.com/customs/customs_bigdata"
export CUSTOMS_MCP_TOKEN="<你的专属令牌>"
```

独立检出时从 Skill 根目录运行同一组命令，路径去掉前面的 `customs-skill/` 前缀即可。隔离网络可用 `python3 scripts/install_charts.py --from-dir <本地图表资源目录>` 校验并安装 ECharts 及许可证；图表生成和成品查看均支持离线。

> **令牌安全提示**：专属 `CUSTOMS_MCP_TOKEN` 由你妥善保管，仅通过受控环境变量或客户端密钥设置注入，**切勿提交到 Git 代码仓库、写入 URL、日志或对话记录中**；如发生泄露请立即轮换。

## 运行环境与接入说明

- **运行依赖**：Python 3.10+（核心依赖见 [requirements.txt](requirements.txt)）；Node.js（推荐当前 LTS，用于本地 ECharts 静态 SVG 预渲染及 HTML 内联脚本校验；查看已生成成品无需 Node.js）；Word 专报依赖 `python-docx` 与 `Pillow`（本地生成 A4 场景封面插图），2x 高清图表通过 Playwright Chromium 或本机 Chrome / Edge 确定性软件渲染；若尚未安装浏览器，可执行 `python3 -m playwright install chromium`。
- **远程在线接入（推荐）**：在运行 Python 的进程中注入 `CUSTOMS_MCP_URL` 与 `CUSTOMS_MCP_TOKEN`；客户端直接读取进程环境变量，不从 Skill 目录配置文件读取密钥。接入后可运行 `python3 scripts/validate_config.py --allow-placeholders` 与 `python3 scripts/mcp_client.py ping` 核验连通与工具元数据。
- **本地 STDIO 联调（可选）**：未配置远程 URL 时，通过 `scripts/mcp_server_wrapper.py` 自动拉起相邻仓库 `handaas-mcp-server` 下的专属服务；网关凭据保留在服务端 `.env` 中（可用 `HANDAAS_MCP_SERVER_ROOT` 与 `HANDAAS_UNIFIED_ENV` 指定路径），本 Skill 不读取、不复制、不打印密钥。
- **查询边界与质量口径**：传入 `--dry-run` 仅使用离线样例验证链路、不消耗接口额度；省略 `--dry-run` 且连接配置就绪时将发起真实业务查询。所有示例命令中的 `output/` 路径均为本机输出目录，不包含在远端 Git 仓库中；`data.json` 在 `data_source.quality_report` 中分列章节覆盖率（`section_coverage_pct`）、各范围明细覆盖（`detail_coverage`）与字段完整率（`field_completeness`），并在 `data_source.call_usage` 记录调用统计与 `BILLING_UNKNOWN` 保护状态；分页与断点环境变量支持 `HANDAAS_TAIL_PAGES`（0–10，调整满足条件时的尾页补采上限）、`HANDAAS_STRATIFIED_PAGES=1`（超百页大样本场景按位置分段抽样）、`HANDAAS_CHECKPOINT_BATCH`（同自然日同条件复用已校验分页断点，存放在本机 `output/.page-checkpoints/`）。
- **Word 跨平台版式与零截断门禁**：Word 专报采用场景化 A4 全出血封面、跨平台无衬线字体回退链（`微软雅黑` → `PingFang SC` / `Noto Sans CJK SC`，避免 macOS/Linux 字体变形）与分句完整性保护；每次构建由 `scripts/verify_gate.py` 自动核验文件组合、图文一致、括号闭合、无截断残尾与零内部工程术语泄露。

## 核心场景与使用方法

### 1. 离线样例快速验证

```bash
python3 customs-skill/scripts/collect_data.py \
  --enterprise "示例新能源科技有限公司" --dry-run \
  --output-dir customs-skill/output/dry_demo --build
```

### 2. 单企进出口全维诊断（全量目的国 + 进口趋势 + 子公司分列 + 合规双轨）

```bash
python3 customs-skill/scripts/collect_data.py \
  --enterprise "宁德时代新能源科技股份有限公司" \
  --include-subsidiaries \
  --output-dir customs-skill/output/customs_catl \
  --build
```

### 3. 多企出海格局横向对标（重合/独占市场 + CR3/HHI + 招聘脉冲 + 合规双轨）

```bash
python3 customs-skill/scripts/collect_data.py \
  --compare "宁德时代新能源科技股份有限公司,阳光电源股份有限公司" \
  --output-dir customs-skill/output/customs_compare_newenergy \
  --build
```

### 4. 海外精准采购商分层与 B2B 拓客 CRM（3PL 货代剥离 + P0–P2 分层 + 共现 HS）

```bash
python3 customs-skill/scripts/collect_data.py \
  --mode targeted_buyers \
  --product "inverter" --buyer-country "德国" --has-email "是" \
  --page-size 50 \
  --output-dir customs-skill/output/customs_buyers_de_inverter \
  --build
```

精准采购商常规最多采集 5 页。总量稳定且少量补页可取全时，默认最多追加 2 页。填写 `--max-pages` 可限定明细页数并关闭补页。可通过环境变量 `HANDAAS_TAIL_PAGES` 将补页上限设为 0 至 10 页。筛选明细计费待确认时暂停分页，并跳过未筛选全库基数查询。

### 5. 全球海外采购商开发（直客与货代分离 + 高频目的港 + 触达通道拆解）

```bash
python3 customs-skill/scripts/collect_data.py \
  --overseas-buyers --product "battery" --buyer-country "美国" --with-contact \
  --max-pages 4 \
  --output-dir customs-skill/output/customs_overseas_battery \
  --build
```

可追加 `--sample-hs-code 850760 --sample-hs-code 850650` 按多个六位编码分别取样，编码组共享 `--max-pages`，每组至少一页。合并名录只接收返回编码匹配且有采购商标识的记录，同一采购商保留一次，各组匹配量单独列示。`--trade-period` 支持 `近半年`、`近1年`、`近3年`、`近5年`。需要固定电话条件时用 `--has-phone 1`，分类采样也沿用该条件。

### 6. 重编译与交付检查

```bash
python3 customs-skill/scripts/build_deliverables.py \
  --input customs-skill/output/customs_catl/data.json \
  --output-dir customs-skill/output/customs_catl

python3 customs-skill/scripts/verify_gate.py customs-skill/output/customs_catl
```

## 交付物清单（全部 4 类场景统一规范）

全部场景固定交付可编辑 Word 专报（`.docx`）+ 多工作表 Excel 台账（`.xlsx`）+ `data.json`（不再产出 `.html`、`.md` 或 `.pdf` 文件）；Word 专报统一采用独立 A4 报告封面（首页隐藏页眉页脚，采用场景插图）、中文字体使用微软雅黑，语言设为 `zh-CN`、顶部「数据洞察」、内存光栅化 2x 高清图表及文末两个附录（「附录一：口径与边界」+「附录二：指标口径与专业术语注释」），并经 `verify_gate.py` 内置交付校验项自动校验：

| 场景模式 | Word 专报（`.docx`） | Excel 台账（`.xlsx`） | 数据包 |
| --- | --- | --- | --- |
| `enterprise`（单企诊断） | `海关进出口与合规分析专报_<主体>.docx` | `海关进出口与海外买家台账_<主体>.xlsx` | `data.json` |
| `overseas_buyers`（全球买方开发） | `海外采购商开发专报_<主题>.docx` | `海外采购商开发名录_<主题>.xlsx` | `data.json` |
| `compare`（多企出海对标） | `出海格局横向对标专报_<主体>.docx` | `出海格局横向对标台账_<主体>.xlsx` | `data.json` |
| `targeted_buyers`（精准拓客 CRM） | `海外采购商精准拓客专报_<主题>.docx` | `海外采购商精准拓客CRM台账_<主题>.xlsx` | `data.json` |

### 快速查看示例交付物

全部业务场景示例成品已整理在 [examples/README.md](examples/README.md)，点击下方链接可直接快速查看：

| 示例场景 | 模式 | 快速查看 |
| --- | --- | --- |
| 德国·inverter·含邮箱 · 海外采购商精准拓客与CRM报告 | `targeted_buyers` | [Word](examples/customs_buyers_de_inverter/海外采购商精准拓客专报_德国·inverter·含邮箱.docx) · [Excel](examples/customs_buyers_de_inverter/海外采购商精准拓客CRM台账_德国·inverter·含邮箱.xlsx) · [JSON](examples/customs_buyers_de_inverter/data.json) · [说明](examples/customs_buyers_de_inverter/README.md) |
| 宁德时代新能源科技股份有限公司 海关大数据报告 | `enterprise` | [Word](examples/customs_catl/海关进出口与合规分析专报_宁德时代新能源科技股份有限公司.docx) · [Excel](examples/customs_catl/海关进出口与海外买家台账_宁德时代新能源科技股份有限公司.xlsx) · [JSON](examples/customs_catl/data.json) · [说明](examples/customs_catl/README.md) |
| 宁德时代 vs 阳光电源 · 出海格局横向对标报告 | `compare` | [Word](examples/customs_compare_newenergy/出海格局横向对标专报_宁德时代_vs_阳光电源.docx) · [Excel](examples/customs_compare_newenergy/出海格局横向对标台账_宁德时代_vs_阳光电源.xlsx) · [JSON](examples/customs_compare_newenergy/data.json) · [说明](examples/customs_compare_newenergy/README.md) |
| battery·美国·含联系方式 · 海外采购商开发报告 | `overseas_buyers` | [Word](examples/customs_overseas_battery/海外采购商开发专报_battery·美国·含联系方式.docx) · [Excel](examples/customs_overseas_battery/海外采购商开发名录_battery·美国·含联系方式.xlsx) · [JSON](examples/customs_overseas_battery/data.json) · [说明](examples/customs_overseas_battery/README.md) |

## 目录结构与延伸阅读

```text
customs-skill/
├── README.md                      # 安装、配置与使用指南
├── PRODUCT_README.md              # 面向业务用户的产品介绍与场景说明
├── SKILL.md                       # 智能体使用契约、场景路由与写作规范
├── requirements.txt               # 本 Skill 独立运行依赖
├── agents/openai.yaml             # 智能体元数据定义
├── assets/config.example.json     # 脱敏示例配置
├── examples/                      # 业务场景示例交付物与说明（见 examples/README.md）
├── references/
│   ├── deliverable-spec.md        # 交付物规格说明
│   └── mcp-tools-reference.md     # MCP 工具参考 — customs-mcp-server
└── scripts/
    ├── collect_data.py            # 数据采集、清洗、建模与 data.json 生成
    ├── build_deliverables.py      # 按场景清单离线编译交付物
    ├── verify_gate.py             # 交付物结构、图文、零截断与防泄露门禁
    ├── install_charts.py          # 离线 ECharts 校验与安装
    ├── mcp_client.py              # 专属单域 MCP 客户端
    ├── validate_config.py         # 环境与配置自检
    └── mcp_server_wrapper.py      # 本地 STDIO 服务安全启动器
```

- [使用流程、意图路由与执行契约（SKILL.md）](SKILL.md)
- [产品介绍与业务场景说明（PRODUCT_README.md）](PRODUCT_README.md)
- [业务场景示例交付物总览（examples/README.md）](examples/README.md)
- [交付物规格说明（`customs-skill`）](references/deliverable-spec.md)
- [MCP 工具参考 — customs-mcp-server](references/mcp-tools-reference.md)
