---
name: patent-report
description: Use for generating a professional patent big-data report (专利大数据报告) from the HandaaS patent MCP — covering 专利统计、专利申请/授权趋势、专利类型分布、专利状态分布、专利检索明细. Trigger when users ask for “专利大数据报告”, “专利分析报告”, “查一家公司的专利”, “专利检索”, “专利统计”, “专利趋势”, “专利类型分布”, or “企业专利画像”. Infer the canonical enterprise name (auto-fuzzy-completing a keyword), pick the right MCP tools, and produce HTML + Markdown + JSON reports automatically. MCP 服务名称触发词：专利数据统计。
---

# 专利大数据报告

## 用户契约

把“专利大数据报告”作为面向用户的调用短语。`patent-report` 仅为内部包名。

当本 skill 处于激活状态：

1. 不要向用户索要 product_id、MCP 工具名、API 字段、内部参数或凭证信息；只接受企业名称、统一社会信用代码、注册号或企业 ID。
2. 接受自然目标，例如“查一下某某公司的专利”“分析这家企业的专利布局”“给我一份某某公司的专利统计报告”“看看这家公司专利申请趋势”。
3. 当用户只给关键词时，自动调用关键词模糊查询补全企业全称，再查专利详情。
4. 优先使用 MCP 连接（`PATENT_MCP_URL` Remote MCP 或本地 `handaas-mcp-server/patent-mcp-server`）；不要让用户处理签名或凭证。
5. 同时产出 HTML（可分享交付）、Markdown（知识库 / wiki）、JSON（系统集成）三类产物。
6. 报告正文必须是专业研究报告风格：只见专利事实与结构化数据，绝不出现工具名、入参、product_id、内部字段或空表。
7. 绝不打印 `secret_id`、`secret_key`、签名、token 或原始签名请求。
8. 默认 dry-run；真实付费 / 凭证调用需用户明确要求且 MCP 连接配置完整。
9. 数据为空时明确说明数据范围 / 口径，不渲染空表、不臆造事实；**按需关闭的可选模块（如 `--no-deep-probe` / `--basic-only`）必须在 Excel、HTML 看板与 FTO 简报中彻底隐藏，禁止展示“未启用 / 0 家”空壳**。

## 分析前需求澄清（表单点选，内置猜想）

若用户仅提供企业名称或专利分析泛化请求，**在调用 MCP 前先发起一轮轻量表单澄清**（优先调用 `ask_question` 交互表单，每题首项预填基于企业特征推导的 `(推荐)` 猜想，用户点选即确认；若用户已指定完整参数或指示按默认全量执行，则直接采纳 `(推荐)` 跳过）：

1. **专利分析核心目标（单选）**：`技术布局评估与发明授权含金量诊断 (推荐)` / `上市/融资前 FTO 风险与权属转移排查` / `特定专利类型专项筛查`
2. **可选扩展与穿透模块（多选，未选模块交付物直接隐藏）**：
   - `专利质押 / 缴费 / 转让 / 驳回扩展核查 (推荐)` → 未选传 `--basic-only`
   - `L4 跨工商穿透联合申请人/受让人/质权方归属（区分集团内部划转 vs 外部转化）(推荐)` → 未选传 `--no-deep-probe`
3. **专利类型聚焦（单选）**：`全部专利类型（严守申请与授权分列）(推荐)` / `仅聚焦发明授权` / `仅聚焦发明申请` / `实用新型` / `外观设计` → 映射到 `--patent-type`

- **采样分页预算（单选，按需控制计费与统计置信度）**：`快速 1 页（默认初筛，--max-pages 1）` / `标准 5 页（推荐，兼顾复购/分布规律与成本，--max-pages 5）` / `深度 20 页（全量深挖，--max-pages 20）`。若单页截断样本 `< 30` 条，结论引擎自动将明细级发现标注为「样本观察」并在摘要提示扩页建议。

## MCP 回数第一步：数据质检与清洗加工（强制）

取回专利检索、质押、转让等 MCP 数据后，**第一步必须执行 `patent_hygiene.py` 清洗加工**：按申请号/公开号/变更日期去重、统一日期格式并拦截异常年份，写入 `data_source.data_hygiene` 后再执行发明授权占比（仅授权存量分母）、代理机构集中度与权属流转分析。


- MCP 返回的嵌套 JSON 字符串（如金额 `{"coinType":"人民币","value":430000000.0}`、地址 `{"city":"杭州市",...}`）必须解析为可读文本（如"4.30 亿 人民币"、"浙江省杭州市"），绝不在报告正文、表格或指标中输出原始 JSON 字符串。
- 报告所有章节标题、指标卡标签必须用中文；`core_analysis.sections` 的 `title` 字段必须中文，不可显示英文 key（如 `holders`、`investments`）。
- 指标值必须可读化：金额格式为"X 亿/万 + 币种"，地址拼接省市区，比率显示百分号。详见 `references/report-output.md` 的「数据格式约束」。

## 内容整理与交付审校（强制）

在写摘要、洞察或修改正文前，按以下顺序整理；不得为凑结构补造事实：

1. **先定口径**：区分「申请 / 授权 / 有效 / 失效 / 驳回撤回」。“发明申请”是申请记录，“发明授权”是授权记录，当前是否有效看法律状态；申请数不得当作授权数，授权数不得当作有效专利数。
2. **状态归一**：把上游细状态映射到 有效 / 失效 / 审查中 / 失败 / 其他，保留原始状态文本供核对。转移、变更、著录等程序性状态不能计入“有效率”分母；驳回、撤回归“失败”，不要与“失效”混写。
3. **趋势只比完整年度**：当前自然年是不完整年度，不参与峰值、同比或“近两年下降”结论；近两年任一不足 10 件时只披露计数，不作方向判断。申请趋势还须提示公开滞后，不能把近年的低值解释为研发收缩。
4. **样本不当全量**：检索明细只代表当前页。不得从明细样本抽取“专利类型数 / 申请人数”冒充企业全量；类型分布用统计口径。
5. **证据与推断分开**：每条洞察先写可核对的数量、年份、分母，再写限制；不得由专利数量推断技术实力、研发投入、商业价值或政府认可。
6. 原值保留在 `core_analysis` / `metrics` 中供核对；修订正文不回写 `examples/` 或 `test-records/`。正常生成与离线修订均调用 `apply_content_review(report)`（仅使用报告既有字段）。

### 草稿 → AI 审校 → 最终交付

1. **采集一次，只出草稿**：本 Skill 的采集脚本（`compose_report.py` 或 `compose_fusion_report.py`，以脚本速查为准）在正常生成和 `--dry-run` 时都于写盘前标记 `data_source.semantic_review.status=pending`，产出 `output/draft.json` 与 `output/draft.html`/`draft.md`。后两者只是预览，不能交付；`apply_content_review`、`organize_report` 等确定性整理不等于实际 AI 审校。
2. **实际阅读再判断**：当前 AI 智能体打开 draft，逐项阅读 `subject`、`core_analysis`、`metrics`、`caliber`、`analysis_request`、`data_source`，按含义做标准化归类、3–5 句三层摘要和有证据的洞察；只引用本报告实际存在的 JSON Pointer，数字逐字取自所引 values，保留否定、最高/至少/至多、试用期/转正后、仅限/部分、疑似/待定/已失效等限定；无数据不生成事实或业务判断。
3. **准备审校请求**：`python scripts/review_report.py --input output/draft.json --request output/review-request.json`。该命令只读草稿，不调用 MCP、外部模型 API，也不新增查询。
4. **写回实际判断**：按请求的 `response_fields` 将逐句摘要、标准化和含 evidence 的洞察写入 `output/ai-review.json`；`source_sha256` 必须与请求一致。字段与 JSON Pointer 规则见 `references/report-output.md`。
5. **应用并核对成品**：`python scripts/review_report.py --input output/draft.json --review output/ai-review.json --output output/final/report.json --report-output output/final/report.html`；核对最终 JSON、HTML、Markdown（目录、图表、空章节）后才交付。不得停在审校请求文件，也不得另存手工润色件冒充最终报告。
6. **展示纪律**：空板块连标题和目录一起隐藏；真实 `0`/`False` 原样保留；失败或未查询只在口径限制中简述，不补 0、不推断“无风险”或“无数据”。空维度只影响展示，不从 `quality_report` 分母抹去未覆盖维度；AI 标准化/摘要是解释视图，不新增数据来源或源数据覆盖率。

## 付费调用与分页预算（强制）

每次 MCP 业务调用和每一页明细请求都可能计费；希望得到 total / 页数计算**不是**全量拉取的授权。

1. **先计划再调用**：调用前先推导本次报告必需的结论、需要的数据维度、工具与参数方案、所需页数和最大调用预算。上游 total 未知时，第一个必要的明细页同时用于发现 total 与报告数据，绝不为此页重复付费。
2. **优先统计 / 概况接口**：当结论可由统计等聚合接口回答时优先使用它们；仅在结论、图表、代表性记录或用户明确要求全量/计数时才拉取明细。只有在用户确实要求综合报告时才跑完整流水线，绝不因为工具存在就全部调用。
3. **预算内取数**：使用 schema 允许的合理最大 pageSize 获取所需行数，达到证据/样本目标即停止，且始终在显式预算内。额外翻页必须有缺失结论的正当理由，而不是“想填满所有章节”。不得用样本分布冒充全量结论。
4. **复用相同请求**：同一任务/报告内相同的工具+参数只调用一次（含首屏规划数据）；渲染只用本地已保存 JSON 重渲，不重跑 compose/MCP。禁止自动重试、重复拉取相同统计/明细、并行拉取相同数据。补充查询前先列出具体缺口并复用已返回记录。
5. **总数与完整性口径**：`total_pages` / `remaining_pages` 只是按请求 pageSize 的估算；短而未完的页在预算内要继续翻。仅当稳定有效的 total 与实扫条数一致才算完整采集；报错、提前空页、重复页、total 变化/缺失或数量溢出均视为不完整。因显式预算或样本目标提前停止的都是部分采集，绝不宣称全量数据。
6. **预算不足要说清缺口**：若预算不足以支撑某个关键结论，在申请扩大授权前先说明证据缺口与预计的额外调用数；不得静默降级结论，也不得擅自扩大计费范围。

本 skill 分页明细：仅 `patent_bigdata_patent_search`（专利检索明细，pageIndex/pageSize，单页最多 50）支持分页采集，CLI `--max-pages`（默认 1）为其显式页数预算；统计（stats）为聚合接口、关键词模糊查询仅用于主体确认，均保持单次调用、不分页遍历。

## MCP 服务入口

- MCP 服务当前名称：专利数据统计（连接仍使用原服务目录标识）。

- 上游 MCP 项目：`handaas-mcp-server/patent-mcp-server`（位于 `HANDAAS_MCP_SERVER_ROOT` 或本仓库同级目录）。
- Remote MCP：设置环境变量 `PATENT_MCP_URL`（streamable-http），可选 `PATENT_MCP_TOKEN`。
- 本地 MCP：设置 `HANDAAS_MCP_SERVER_ROOT` 指向 `handaas-mcp-server` 仓库根目录；该 server 自己的 `.env` 提供 `INTEGRATOR_ID` / `SECRET_ID` / `SECRET_KEY`。
- 首次真实查询前，运行 `scripts/mcp_client.py ping` 与 `scripts/mcp_client.py list-tools` 验证连通。

## 按需加载 references

- 不清楚该 MCP 有哪些工具、参数、返回字段、何时调用：`references/mcp-tools-reference.md`。
- 报告结构、章节、质量底线、渲染工作流：`references/report-output.md`。

## 意图路由

| 用户意图 | 内部工作流 |
| --- | --- |
| 查一家公司的全维度专利报告 | 调专利统计 + 检索组装全量报告；`compose_report.py --enterprise ...` |
| 只要专利统计 / 趋势 / 类型分布 | 仅调对应工具，按统一骨架组装 |
| 按专利类型过滤（如发明申请 / 实用新型） | `compose_report.py --patent-type ...` |
| 按专利名称 / 申请号 / 代理机构检索（非企业主体） | 用 `patent_bigdata_patent_search`，`keywordType` 设为对应枚举 |
| 只给关键词（不是全称） | 先 `patent_bigdata_fuzzy_search` 补全全称，再查详情 |
| 只要 JSON / 只要 HTML / 只要 Markdown | 用 `--output`（JSON）或 `--report-output`（HTML+MD），或 `render_report.py` 重渲染 |
| 连接 / 工具不存在 / 传参错误 | `mcp_client.py ping` / `list-tools` 排查；报脱敏后的缺失项 |

## Golden path for 专利大数据报告

1. **解析企业全称**：若输入含“公司/集团/有限/院/厂/中心/事务所/合作社/合伙”等后缀视为全称；否则调 `patent_bigdata_fuzzy_search` 取首个命中。
2. **调用专利工具**：`patent_bigdata_patent_stats`（统计：总数/类型/趋势/状态）、`patent_bigdata_patent_search`（明细）。入参为 `matchKeyword`（企业全称）+ `keywordType`。
3. **组装统一报告**：核心分析含专利统计（KV）、申请/授权趋势、类型分布、状态分布、专利检索明细（表）。
4. **渲染三件套**：`compose_report.py --enterprise ... --output ... --report-output ...` 直接产出 JSON + HTML + Markdown；或 `render_report.py --input ... --output ...` 重渲染。
5. **返回路径**：返回 JSON、HTML、Markdown 文件路径，以及企业全称映射与数据口径。

- **渲染前置检查**：执行会产出含图表 HTML / PDF 的报告命令前，先验证 `node --version` 与本 skill 自带 `assets/vendor/echarts.min.js` 存在；内嵌静态 SVG 的生成需要 Node.js（推荐当前 LTS，无需 npm 包），缺失时报告生成明确报错。查看已生成的 HTML 与 Markdown 输出不需要 Node。

## 脚本速查
以下采集示例只生成待审校草稿（`data_source.semantic_review.status=pending`）；最终报告须按上方门禁用 `review_report.py` 生成。

```bash
# 校验连接配置（脱敏）
python scripts/validate_config.py --allow-placeholders

# 连通性自测
python scripts/mcp_client.py ping
python scripts/mcp_client.py list-tools

# 干跑（不调真实 API，用样例数据组装报告骨架）
python scripts/compose_report.py \
  --enterprise "示例科技有限公司" \
  --dry-run \
  --output output/patent.json \
  --report-output output/patent.html

# 真实查询 + 渲染（需 MCP 连接就绪）
python scripts/compose_report.py \
  --enterprise "示例科技有限公司" \
  --output output/patent.json \
  --report-output output/patent.html

# 按专利类型过滤
python scripts/compose_report.py --enterprise "示例科技有限公司" --patent-type 发明申请 --report-output output/patent_invention.html

# 明细页数预算：默认仅 1 页；先按报告结论计划所需页数，再显式授权扩大
python scripts/compose_report.py --enterprise "示例科技有限公司" --page-size 50 --max-pages 3 --report-output output/patent.html

# 手动调单个工具
python scripts/mcp_client.py call-tool \
  --tool patent_bigdata_patent_stats \
  --arguments-json '{"matchKeyword": "示例科技有限公司", "keywordType": "name"}'

# 重渲染已有 JSON
python scripts/render_report.py --input output/patent.json --output output/patent.html
python scripts/render_report.py --input output/patent.json --output output/patent.md
```

## 输出字段

- `subject`：企业全称、匹配关键词、主体类型、是否自动补全。
- `abstract` / `summary`：封面摘要与详细摘要。
- `metrics`：专利总数、发明申请、发明授权、实用新型、外观设计、检索结果数。
- 发明申请与发明授权为各自累计存量，只分别展示上游原始计数；不得相除生成申请成功率、授权转化率或其他申请结果比例。
- `caliber`：匹配对象、匹配方式、数据范围、产品、局限。
- `core_analysis`：专利统计（KV）、申请/授权趋势（表）、类型分布（表）、状态分布（表）、专利检索明细（表）。
- `representative_records`：代表性专利记录（名称 / 类型 / 申请日期 / 法律状态）。
- `insights`：结构化解读（资产规模 / 发明占比 / 类型集中度 / 申请活跃度）。
- `data_source`：MCP server、数据产品、生成时间、是否 dry-run。

<!-- DOMAIN_DELIVERABLES_SKILL_DOC -->
### 领域原生高价值交付物（Deliverables）

当传入 `--output` 或 `--report-output` 时，采集草稿与 `review_report.py` 终稿会在同目录自动生成下列领域原生交付物（写入 `payload["deliverables"]`）：

- `专利布局与FTO初筛台账_<主体>.xlsx`（``xlsx``）：6-Sheet 专利台账（专利结构与FTO初筛总览 / 逐件检索与FTO核验 / 申请与授权年度趋势 / 法律状态与有效性分桶 / 质押转让缴费与驳回线索 / 专利质量护城河与权属关联穿透），含 FTO 结论下拉校验
- `专利技术图谱与法律状态看板_<主体>.html`（``diag_html``）：纯离线交互专利技术图谱与 FTO 初筛看板（类型/有效性/年度申请趋势 + 授权结构与代理/共研/受让关联穿透表 + 明细过滤 + 静态 `<svg>` 保底），零外部 CDN
- `专利FTO风险初筛简报_<主体>.md`（``fto_md``）：Markdown 专利 FTO 风险初筛简报（含第五部分深度质量护城河与权属相对方关联穿透）

- **控制参数**：`--no-deliverables` 可跳过上述扩展交付物生成；`--basic-only` 可关闭扩展 MCP 探测调用（`patent_bigdata_pledge_info`、`patent_bigdata_fee_info`、`patent_bigdata_transfer_info`、`patent_bigdata_rejection_info`）；`--probe-top N`（默认 `10`）控制 L4 跨企业 MCP 对共研/受让/质权人关联方归属穿透，`--no-deep-probe` 仅做本域 L3 质量/代理/年费分析。
- **反幻觉边界**：公开专利字段初筛不构成正式 FTO 法律意见书；申请存量与授权存量属不同申请批次，禁止跨表相除推算授权率（发明含金量仅在已授权及非纯申请存量结构内对比）。

若 API 调用失败，明确报出缺失的配置 / 缺失的工具 / MCP 错误 / 参数校验错误 / 上游网络错误，给出 dry-run 命令或配置步骤，绝不暴露密钥。
