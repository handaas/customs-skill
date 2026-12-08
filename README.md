# 海关进出口与海外采购商分析（`customs-skill`）

面向外贸业务开发、跨境物流与供应链研究人员，支持企业进出口结构诊断、集团母子公司报关分列核查，以及按商品关键词、HS 编码、买方国家与联系方式筛选全球海外采购商，产出交互网页看板、A4 PDF 报告、Excel 外贸台账、文字速报与 `data.json`。

## 一句话安装

```bash
pip install -r customs-skill/requirements.txt

# （可选）配置远端海关 MCP 服务地址与令牌；未配置时自动连接本地 handaas-mcp-server
export CUSTOMS_MCP_URL="https://mcp.handaas.com/customs/customs_bigdata"
export CUSTOMS_MCP_TOKEN="<你的专属令牌>"
```

> **令牌安全提示**：专属 `CUSTOMS_MCP_TOKEN` 由你妥善保管，仅通过受控环境变量或客户端密钥设置注入，请勿写入 URL、代码仓库、日志或对话记录中，如发生泄露请立即轮换。

## 使用方法

### 1. 离线样例快速验证

```bash
python3 customs-skill/scripts/collect_data.py \
  --enterprise "示例新能源科技有限公司" --dry-run \
  --output-dir customs-skill/output/v2/dry_demo --build
```

### 2. 企业进出口与外贸子公司分列核查

```bash
python3 customs-skill/scripts/collect_data.py \
  --enterprise "宁德时代新能源科技股份有限公司" \
  --include-subsidiaries \
  --output-dir customs-skill/output/v2/customs_case \
  --build --pdf
```

### 3. 按商品/HS编码直接筛选全球海外采购商

```bash
python3 customs-skill/scripts/collect_data.py \
  --overseas-buyers --product "battery" --buyer-country "美国" --with-contact \
  --output-dir customs-skill/output/v2/overseas_buyers \
  --build --pdf
```

### 4. 交付质量检查

```bash
python3 customs-skill/scripts/verify_gate.py --dir customs-skill/output/v2/customs_case
```
