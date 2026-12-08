# 专利布局与技术赛道 FTO 初筛（`patent-skill`）

面向研发、知产法务与产业研究团队，支持单企专利资产结构与权属核查，以及按技术主题关键词检索全赛道头部申请人竞争格局与 50 条逐件 FTO 初筛清单，产出交互网页看板、A4 PDF 报告、Excel FTO 台账、文字速报与 `data.json`。

## 一句话安装

```bash
pip install -r patent-skill/requirements.txt

# （可选）配置远端专利 MCP 服务地址与令牌；未配置时自动连接本地 handaas-mcp-server
export PATENT_MCP_URL="https://mcp.handaas.com/patent/patent_bigdata"
export PATENT_MCP_TOKEN="<你的专属令牌>"
```

> **令牌安全提示**：专属 `PATENT_MCP_TOKEN` 由你妥善保管，仅通过受控环境变量或客户端密钥设置注入，请勿写入 URL、代码仓库、日志或对话记录中，如发生泄露请立即轮换。

## 使用方法

### 1. 离线样例快速验证

```bash
python3 patent-skill/scripts/collect_data.py \
  --enterprise "示例新能源科技有限公司" --dry-run \
  --output-dir patent-skill/output/v2/dry_demo --build
```

### 2. 单企业专利布局与 FTO 核验

```bash
python3 patent-skill/scripts/collect_data.py \
  --enterprise "比亚迪股份有限公司" \
  --output-dir patent-skill/output/v2/patent_case \
  --build --pdf
```

### 3. 技术主题赛道申请人格局与专利清单检索

```bash
python3 patent-skill/scripts/collect_data.py \
  --topic "固态电池" \
  --output-dir patent-skill/output/v2/patent_topic_ssb \
  --build --pdf
```

### 4. 交付质量检查

```bash
python3 patent-skill/scripts/verify_gate.py --dir patent-skill/output/v2/patent_case
```
