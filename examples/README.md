# customs-skill：业务场景示例交付物

本目录与 [README.md](../README.md)、[PRODUCT_README.md](../PRODUCT_README.md) 中的业务场景一一对应，提供可直接打开查阅的最新完整交付物组合。

| 场景标题 | 模式 | 示例对象 | 快速查看交付物 |
| --- | --- | --- | --- |
| [德国·inverter·含邮箱 · 海外采购商精准拓客与CRM报告](customs_buyers_de_inverter/README.md) | `targeted_buyers` | 德国·inverter·含邮箱 | [Word](customs_buyers_de_inverter/海外采购商精准拓客专报_德国·inverter·含邮箱.docx) · [Excel](customs_buyers_de_inverter/海外采购商精准拓客CRM台账_德国·inverter·含邮箱.xlsx) · [JSON](customs_buyers_de_inverter/data.json) |
| [宁德时代新能源科技股份有限公司 海关大数据报告](customs_catl/README.md) | `enterprise` | 宁德时代新能源科技股份有限公司 | [Word](customs_catl/海关进出口与合规分析专报_宁德时代新能源科技股份有限公司.docx) · [Excel](customs_catl/海关进出口与海外买家台账_宁德时代新能源科技股份有限公司.xlsx) · [JSON](customs_catl/data.json) |
| [宁德时代 vs 阳光电源 · 出海格局横向对标报告](customs_compare_newenergy/README.md) | `compare` | 宁德时代 vs 阳光电源 | [Word](customs_compare_newenergy/出海格局横向对标专报_宁德时代_vs_阳光电源.docx) · [Excel](customs_compare_newenergy/出海格局横向对标台账_宁德时代_vs_阳光电源.xlsx) · [JSON](customs_compare_newenergy/data.json) |
| [battery·美国·含联系方式 · 海外采购商开发报告](customs_overseas_battery/README.md) | `overseas_buyers` | battery·美国·含联系方式 | [Word](customs_overseas_battery/海外采购商开发专报_battery·美国·含联系方式.docx) · [Excel](customs_overseas_battery/海外采购商开发名录_battery·美国·含联系方式.xlsx) · [JSON](customs_overseas_battery/data.json) |

## 说明与归档

- 场景元数据清单：[scenarios.json](scenarios.json)
- 以上示例均由实测数据按当前规范离线复编而成；各项指标口径、样本边界及局限详见各场景子目录 `README.md` 与报告文末「口径与边界」。
- 早期历史验收批次（2026-10-27）原始记录保留在本地 `test-records/live-replaced-20261027/`（仅本地审计留档，不随远端仓库发布）。
- 若场景包含 HTML 交互看板/报告，支持在浏览器中直接打开、离线交互筛选以及通过打印功能导出 PDF。
