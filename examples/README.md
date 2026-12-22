# patent-skill：业务场景示例交付物

本目录与 [README.md](../README.md)、[PRODUCT_README.md](../PRODUCT_README.md) 中的业务场景一一对应，提供可直接打开查阅的最新完整交付物组合。

| 场景标题 | 模式 | 示例对象 | 快速查看交付物 |
| --- | --- | --- | --- |
| [比亚迪股份有限公司 专利大数据报告](patent_byd/README.md) | `enterprise` | 比亚迪股份有限公司 | [Word](patent_byd/专利布局与FTO初筛专报_比亚迪股份有限公司.docx) · [Excel](patent_byd/专利布局与FTO初筛台账_比亚迪股份有限公司.xlsx) · [JSON](patent_byd/data.json) |
| [宁德时代 vs 比亚迪 vs 亿纬锂能 · 多企专利布局与技术路线对标报告](patent_compare_battery/README.md) | `compare` | 宁德时代 vs 比亚迪 vs 亿纬锂能 | [Word](patent_compare_battery/多企专利布局与技术路线对标专报_宁德时代_vs_比亚迪_vs_亿纬锂能.docx) · [Excel](patent_compare_battery/多企专利布局与技术路线对标台账_宁德时代_vs_比亚迪_vs_亿纬锂能.xlsx) · [JSON](patent_compare_battery/data.json) |
| [比亚迪股份有限公司 · 专利资产运营与年费预警专项审计报告](patent_ip_audit_byd/README.md) | `ip_audit` | 比亚迪股份有限公司 | [Word](patent_ip_audit_byd/专利资产运营与年费预警审计专报_比亚迪股份有限公司.docx) · [Excel](patent_ip_audit_byd/专利资产运营与年费预警审计台账_比亚迪股份有限公司.xlsx) · [JSON](patent_ip_audit_byd/data.json) |
| [固态电池 · 技术赛道专利全景与 FTO 初筛报告](patent_topic_solid_battery/README.md) | `topic_landscape` | 固态电池 | [HTML](patent_topic_solid_battery/技术赛道专利全景与FTO看板_固态电池.html) · [Word](patent_topic_solid_battery/技术赛道专利全景与FTO专报_固态电池.docx) · [Excel](patent_topic_solid_battery/技术赛道专利全景与FTO初筛台账_固态电池.xlsx) · [JSON](patent_topic_solid_battery/data.json) |

## 说明与归档

- 场景元数据清单：[scenarios.json](scenarios.json)
- 以上示例均由实测数据按当前规范离线复编而成；各项指标口径、样本边界及局限详见各场景子目录 `README.md` 与报告文末「口径与边界」。
- 早期历史验收批次（2026-10-27）原始记录保留在本地 `test-records/live-replaced-20261027/`（仅本地审计留档，不随远端仓库发布）。
- 若场景包含 HTML 交互看板/报告，支持在浏览器中直接打开、离线交互筛选以及通过打印功能导出 PDF。
