# 专利布局、资产运营审计与技术路线对标（`patent-skill`）

面向研发管理、知产法务与产业研究团队，支持**单企专利诊断与 FTO 初筛**、**技术赛道全景格局（`--topic`）**、**专利资产运营与年费续期预警审计（`--mode ip_audit`）**及**多企专利与技术路线横向对标（`--compare`）**四大业务场景，按场景精准输出可编辑 Word 专报（`.docx`）、多 Sheet Excel 台账（`.xlsx`）、技术赛道交互看板（仅 `--topic` 场景）与 `data.json`。

## 一句话安装

### 给智能体的一句话安装指引（旷湖 SKILL 平台）

将下方整段复制给你的 AI 智能体，仅替换最后一行的 Token 即可完成安装、配置并按需正式执行真实查询：

```text
请帮我安装并配置 patent-skill：
1. 阅读并遵循本 Skill 的 SKILL.md 与 README.md，仓库地址按网络环境二选一：
   国外环境：https://github.com/handaas/patent-skill
   国内环境：https://gitee.com/handaas/patent-skill
   按当前环境规范安装到实际包含 SKILL.md 的目录；保留已有配置，不默认全局注册。
2. 使用旷湖 SKILL 平台在线 MCP：配置 PATENT_MCP_URL（默认地址 https://mcp.handaas.com/patent/patent_bigdata，平台返回地址优先）；不部署本地 MCP，不索要 INTEGRATOR_ID / SECRET_ID / SECRET_KEY。
3. 将下方提供的完整 PATENT_MCP_TOKEN 仅作为本 Skill 专属环境变量 PATENT_MCP_TOKEN 注入运行 Python 的进程，不要配置或复用其他共享或跨 Skill 令牌变量；环境变量必须真正到达该进程，原样保留逗号等字符，不拆分、不解码、不放进 URL、不手动加 Bearer，不写入仓库、README、SKILL.md、示例配置、报告或终端历史，也不回显 Token 或原始鉴权错误。
4. 按本指引正式执行真实查询：使用 collect_data.py --build 按业务场景生成 离线交互 HTML 看板、Word 专报（.docx）、Excel 台账（.xlsx）、结构化 data.json，并通过 verify_gate.py 完成交付质量验收。安装依赖后在 Skill 目录运行 scripts/install_charts.py 校验离线 ECharts（隔离网络可用 --from-dir 指定本地资源目录），生成离线图表需要 Node.js，Word 高清图谱嵌入需本机可用 Chromium / Chrome / Edge。
5. 仅返回脱敏结果：安装目录、服务连接与工具元数据状态、真实查询数据范围与交付文件路径；缺少地址或 Token 时明确指出缺失项。

PATENT_MCP_TOKEN：<在此粘贴本人在旷湖 SKILL 平台获取的 patent-skill 专属完整 Token>
```

### 命令行手动安装与环境变量配置

```bash
python3 -m pip install -r patent-skill/requirements.txt
python3 patent-skill/scripts/install_charts.py

# （可选）配置远程在线 MCP 服务地址与专属令牌；未配置时自动连接本地 handaas-mcp-server
export PATENT_MCP_URL="https://mcp.handaas.com/patent/patent_bigdata"
export PATENT_MCP_TOKEN="<你的专属令牌>"
```

独立检出时从 Skill 根目录运行同一组命令，路径去掉前面的 `patent-skill/` 前缀即可。隔离网络可用 `python3 scripts/install_charts.py --from-dir <本地图表资源目录>` 校验并安装 ECharts 及许可证；图表生成和成品查看均支持离线。

> **令牌安全提示**：专属 `PATENT_MCP_TOKEN` 由你妥善保管，仅通过受控环境变量或客户端密钥设置注入，**切勿提交到 Git 代码仓库、写入 URL、日志或对话记录中**；如发生泄露请立即轮换。

## 运行环境与接入说明

- **运行依赖**：Python 3.10+（核心依赖见 [requirements.txt](requirements.txt)）；Node.js（推荐当前 LTS，用于本地 ECharts 静态 SVG 预渲染及 HTML 内联脚本校验；查看已生成成品无需 Node.js）；Word 专报依赖 `python-docx` 与 `Pillow`（本地生成 A4 场景封面插图），2x 高清图表通过 Playwright Chromium 或本机 Chrome / Edge 确定性软件渲染；若尚未安装浏览器，可执行 `python3 -m playwright install chromium`。
- **远程在线接入（推荐）**：在运行 Python 的进程中注入 `PATENT_MCP_URL` 与 `PATENT_MCP_TOKEN`；客户端直接读取进程环境变量，不从 Skill 目录配置文件读取密钥。接入后可运行 `python3 scripts/validate_config.py --allow-placeholders` 与 `python3 scripts/mcp_client.py ping` 核验连通与工具元数据。
- **本地 STDIO 联调（可选）**：未配置远程 URL 时，通过 `scripts/mcp_server_wrapper.py` 自动拉起相邻仓库 `handaas-mcp-server` 下的专属服务；网关凭据保留在服务端 `.env` 中（可用 `HANDAAS_MCP_SERVER_ROOT` 与 `HANDAAS_UNIFIED_ENV` 指定路径），本 Skill 不读取、不复制、不打印密钥。
- **查询边界与质量口径**：传入 `--dry-run` 仅使用离线样例验证链路、不消耗接口额度；省略 `--dry-run` 且连接配置就绪时将发起真实业务查询。所有示例命令中的 `output/` 路径均为本机输出目录，不包含在远端 Git 仓库中；`data.json` 在 `data_source.quality_report` 中分列章节覆盖率（`section_coverage_pct`）、各范围明细覆盖（`detail_coverage`）与字段完整率（`field_completeness`），并在 `data_source.call_usage` 记录调用统计与 `BILLING_UNKNOWN` 保护状态；分页与断点环境变量支持 `HANDAAS_TAIL_PAGES`（0–10，调整满足条件时的尾页补采上限）、`HANDAAS_STRATIFIED_PAGES=1`（超百页大样本场景按位置分段抽样）、`HANDAAS_CHECKPOINT_BATCH`（同自然日同条件复用已校验分页断点，存放在本机 `output/.page-checkpoints/`）。
- **Word 跨平台版式与零截断门禁**：Word 专报采用场景化 A4 全出血封面、跨平台无衬线字体回退链（`微软雅黑` → `PingFang SC` / `Noto Sans CJK SC`，避免 macOS/Linux 字体变形）与分句完整性保护；每次构建由 `scripts/verify_gate.py` 自动核验文件组合、图文一致、括号闭合、无截断残尾与零内部工程术语泄露。

## 使用方法

### 1. 离线样例快速验证

```bash
python3 patent-skill/scripts/collect_data.py \
  --enterprise "示例新能源科技股份有限公司" --mode ip_audit --dry-run \
  --output-dir patent-skill/output/dry_demo --build
```

### 2. 单企业专利布局与 FTO 初筛（Word + Excel + data.json）

```bash
python3 patent-skill/scripts/collect_data.py \
  --enterprise "比亚迪股份有限公司" \
  --output-dir patent-skill/output/patent_byd --build
```

### 3. 技术主题赛道申请人格局与 FTO 清单（HTML看板 + Word + Excel + data.json）

```bash
python3 patent-skill/scripts/collect_data.py \
  --topic "固态电池" \
  --output-dir patent-skill/output/patent_topic_solid_battery --build
```

### 4. 专利资产运营、年费续期预警与转让流向审计（Word + Excel + data.json）

```bash
python3 patent-skill/scripts/collect_data.py \
  --enterprise "比亚迪股份有限公司" --mode ip_audit \
  --output-dir patent-skill/output/patent_ip_audit_byd --build
```

### 5. 多企专利布局与技术路线横向对标（Word + Excel + data.json）

```bash
python3 patent-skill/scripts/collect_data.py \
  --compare "宁德时代新能源科技股份有限公司,比亚迪股份有限公司,惠州亿纬锂能股份有限公司" \
  --output-dir patent-skill/output/patent_compare_battery --build
```

发现同一转让日期存在重复记录时，可在企业分析、资产审计或多企对标命令中追加 `--transfer-recheck-pages 6`。该参数为每家企业的新增请求上限，支持 0 至 100，默认 0。可先用 `--max-pages` 或多企对标的 `--transfer-max-pages` 提高首轮页数。主查询页长至少为 10 时，自动计划在不同页长之间轮转，优先复核重复事件集中、切点有变化的页。已核齐日期跳过。连续至少 12 个有效复核页无新增，且每个未核齐日期均已复核至少 3 种页长时，结束本次自动补查。可用 `--transfer-recheck-page-sizes 37,48,31` 指定页长和顺序，按明确预算继续复核。复核只合并同一个自然日、同一主体、披露总量及日期位置均可核对的事件。使用同一个 `HANDAAS_CHECKPOINT_BATCH` 重跑可复用该批次已核验的页并推进预算允许的新页。报告说明实际新增量及待核对数，结构化结果逐日记录查实与缺口。

企业分析、技术主题和多企对标可用 `--search-type-pages 13` 扩大检索覆盖。每个查询先取不限定类型的首页，再核对四种类型的首页和总量。容量较小的类型分配足够的页数，余量分给其他类型。对标预算按每家企业独立计算。设置 `HANDAAS_STRATIFIED_PAGES=1` 后，分给某个类型的预算至少 3 页、该类型可查页位至少 12 页且达到预算三倍时，按结果位置划分等宽区间取样。结构化结果保留各类型的披露量、唯一记录数、实查页位和样本申请日。某页条数异常时保留此前已核对的页。总览和分类披露量有差异时分别列示。

按企业全称匹配时，可加 `--transfer-counterparty-pages 12` 向一个已知交易对手复核。每家额外 0 至 20 页，默认 0，可独立于同主体复核开启。只从已完整读取、有缺口的日期内选择重复出现的法人双方及转让方向。先按 50 条定位该日期，再尝试交错页长。只有同日同方向至少有一个已知申请号重合时，才补入原企业已核查记录中未见的申请号。补入条数受原查询该日缺口约束。报告另列对手复核页数、匹配依据和补回量，仍使用原查询披露量。多方共同转让暂不使用该方式。

可用 `--page-size 20` 将对标中的申请人检索和同场其他分页设为每页 20 条。

```bash
python3 scripts/collect_data.py --compare '宁德时代新能源科技股份有限公司,惠州亿纬锂能股份有限公司' \
  --page-size 20 --search-type-pages 13
```

企业分析和资产审计支持 `--fee-max-pages 21` 单独调整缴费明细的最大页位。普通分页按页推进，累计返回先核对第二页是否完整延续首屏，再请求能覆盖总量或预算边界的页位。累计页短缺、重复或前缀变动时，保留此前已核对的记录及停止原因。

### 6. 交付检查

```bash
python3 patent-skill/scripts/verify_gate.py patent-skill/output/patent_byd
```

> 内置交付校验项，强制校验封面/字体/场景摘要、关键数字和「数据洞察」/文末两个附录/跨文件一致性/防泄露；含 HTML 看板的 `topic_landscape` 场景同步执行 `node --check` 内联 JS 语法校验与离线 SVG 校验。

## 交付物矩阵

**HTML 阅读顺序**　技术专题先交代专利检索量和纳入实施风险初筛的样本数，分列样本中的有效在权记录。技术分类和申请人分布可回查至专利清单，涉及实施风险时保留法律状态及其核对范围。

全场景严格零 `.md` / `.pdf` 冗余文件（仅 `topic_landscape` 输出 `.html` 看板）；全部 Word 专报均采用独立 A4 报告封面（首页隐藏页眉页脚，采用场景插图）、中文字体使用微软雅黑，语言设为 `zh-CN`、场景摘要、关键数字和「数据洞察」、2x Retina 高清内嵌图表及文末两个附录（`附录一：口径与边界` + `附录二：指标口径与专业术语注释`）：

| 场景模式 | 最终交付物 |
| --- | --- |
| 单企业专利布局与 FTO 初筛（`enterprise`） | Word 专报（`.docx`）+ Excel 台账（`.xlsx`）+ `data.json` |
| 技术赛道专利全景与 FTO 初筛（`topic_landscape`） | HTML 交互看板（`.html`）+ Word 专报（`.docx`）+ Excel 台账（`.xlsx`）+ `data.json` |
| 专利资产运营与年费预警审计（`ip_audit`） | Word 专报（`.docx`）+ Excel 台账（`.xlsx`）+ `data.json` |
| 多企专利布局与技术路线对标（`compare`） | Word 专报（`.docx`）+ Excel 台账（`.xlsx`）+ `data.json` |

### 快速查看示例交付物

全部业务场景示例成品已整理在 [examples/README.md](examples/README.md)，点击下方链接可直接快速查看：

| 示例场景 | 模式 | 快速查看 |
| --- | --- | --- |
| 比亚迪股份有限公司 专利大数据报告 | `enterprise` | [Word](examples/patent_byd/专利布局与FTO初筛专报_比亚迪股份有限公司.docx) · [Excel](examples/patent_byd/专利布局与FTO初筛台账_比亚迪股份有限公司.xlsx) · [JSON](examples/patent_byd/data.json) · [说明](examples/patent_byd/README.md) |
| 宁德时代 vs 比亚迪 vs 亿纬锂能 · 多企专利布局与技术路线对标报告 | `compare` | [Word](examples/patent_compare_battery/多企专利布局与技术路线对标专报_宁德时代_vs_比亚迪_vs_亿纬锂能.docx) · [Excel](examples/patent_compare_battery/多企专利布局与技术路线对标台账_宁德时代_vs_比亚迪_vs_亿纬锂能.xlsx) · [JSON](examples/patent_compare_battery/data.json) · [说明](examples/patent_compare_battery/README.md) |
| 比亚迪股份有限公司 · 专利资产运营与年费预警专项审计报告 | `ip_audit` | [Word](examples/patent_ip_audit_byd/专利资产运营与年费预警审计专报_比亚迪股份有限公司.docx) · [Excel](examples/patent_ip_audit_byd/专利资产运营与年费预警审计台账_比亚迪股份有限公司.xlsx) · [JSON](examples/patent_ip_audit_byd/data.json) · [说明](examples/patent_ip_audit_byd/README.md) |
| 固态电池 · 技术赛道专利全景与 FTO 初筛报告 | `topic_landscape` | [HTML](examples/patent_topic_solid_battery/技术赛道专利全景与FTO看板_固态电池.html) · [Word](examples/patent_topic_solid_battery/技术赛道专利全景与FTO专报_固态电池.docx) · [Excel](examples/patent_topic_solid_battery/技术赛道专利全景与FTO初筛台账_固态电池.xlsx) · [JSON](examples/patent_topic_solid_battery/data.json) · [说明](examples/patent_topic_solid_battery/README.md) |

## 目录结构与延伸阅读

```text
patent-skill/
├── README.md                      # 安装、配置与使用指南
├── PRODUCT_README.md              # 面向业务用户的产品介绍与场景说明
├── SKILL.md                       # 智能体使用契约、场景路由与写作规范
├── requirements.txt               # 本 Skill 独立运行依赖
├── agents/openai.yaml             # 智能体元数据定义
├── assets/config.example.json     # 脱敏示例配置
├── examples/                      # 业务场景示例交付物与说明（见 examples/README.md）
├── references/
│   ├── deliverable-spec.md        # 交付物规格说明
│   └── mcp-tools-reference.md     # MCP 工具参考 — patent-mcp-server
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
- [交付物规格说明（`patent-skill`）](references/deliverable-spec.md)
- [MCP 工具参考 — patent-mcp-server](references/mcp-tools-reference.md)
