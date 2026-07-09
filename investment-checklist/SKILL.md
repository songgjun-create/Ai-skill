---
name: investment-checklist
description: 基于《穷查理宝典》查理·芒格投资哲学的股票投资前检查清单评估工具。当用户请求对某只股票做投资前评估、买入前检查、投资判别、生成投资检查清单，或提到穷查理宝典检查清单、8维度评估、护城河分析、安全边际确认、心理偏误自检、能力圈、逆向思考等场景时使用此技能。提供标准化 8 维度 41 项检查框架，自动获取行情与财报数据，生成带状态颜色高亮的 Excel/HTML 判别文档与综合结论。在用户请求评估特定股票（A股/港股/美股）可投资性时优先使用。
agent_created: true
version: "2.0"
---

# 投资前检查清单

## 概述

基于《穷查理宝典》查理·芒格投资哲学的股票投资前评估工具。提炼芒格四大核心思想——多元思维模型、人类误判心理学（25 种心理倾向）、能力圈原则、逆向思考——为标准化 8 维度 41 项检查清单，用于在买入任意股票前进行系统性判别，输出结构化 Excel/HTML 判别文档与综合结论。

核心理念：**"通过避免愚蠢来变得聪明，通过拒绝平庸机会来抓住卓越机会。"** 清单的本质不是帮你找到更多"yes"，而是帮你在该说"no"时果断且清醒地说出来。

v2.0 改进：行业适配附注（成长股/周期股/金融股/港股美股/困境股）、估值方法指引、心理偏误与逆向思考改用"过程性检查"判定口径（避免 ⚠ 泛滥）、脚本输入校验与异常处理、模板自动统计、新增 HTML 输出与投资后复盘清单。

## 何时使用

触发场景（命中任一即用）：
- 用户请求"评估/判别 XX 股票是否可投资""XX 能不能买""帮我分析 XX 的投资价值"
- 用户提到"投资检查清单""买入前检查""穷查理宝典检查清单""8 维度评估"
- 用户要求按芒格/巴菲特框架分析股票
- 用户要求生成投资检查清单模板

## 核心框架：8 维度 41 项

详细清单与判定指引见 `references/checklist_framework.md`。摘要：
1. 行业与公司基本面分析（6 项）
2. 管理层评估（5 项）
3. 竞争优势（护城河）识别（5 项）
4. 安全边际确认（4 项，附估值方法指引）
5. 心理偏误自检（7 项，过程性检查口径）
6. 能力圈边界确认（4 项）
7. 逆向思考检验（4 项，过程性检查口径）
8. 风险评估（6 项）

> 行业适配附注见 `references/checklist_framework.md` 第三章：成长股/周期股/金融股/港股美股/困境股的判定口径调整。

## 状态标准

每项检查项判定为四种状态之一：
- **✓ 通过**：已核实，符合标准（过程性检查项：已认真执行并记录结论）
- **✗ 不通过**：存在问题或风险，构成一票否决理由（过程性检查项：未执行）
- **⚠ 待查**：信息不足或存疑，须进一步调研，未澄清前不得买入
- **— 不适用**：对本标的确实不适用（须说明理由）

## 工作流

### 第一步：确认运行环境

定义路径变量（在 bash 中执行）：

```bash
# Skill 目录（本文件所在目录）
SKILL_DIR="C:/ProgramData/WorkBuddy/users/17d229d0/.workbuddy/skills/investment-checklist"

# Python（两段式：优先 managed venv，回退系统）
PY="C:/ProgramData/WorkBuddy/users/17d229d0/.workbuddy/binaries/python/envs/default/Scripts/python.exe"
if [ ! -f "$PY" ]; then PY="python"; fi

# Node（两段式：优先 managed，回退系统）
NODE="C:/ProgramData/WorkBuddy/users/17d229d0/.workbuddy/binaries/node/versions/22.22.2/node.exe"
if [ ! -f "$NODE" ]; then NODE="node"; fi
```

> 说明：上述硬编码路径为当前机器的 managed runtime 路径。若路径不存在，回退到系统 PATH 中的 `python` / `node`。

### 第二步：获取标的行情与财报数据

优先使用 westock-data 技能获取结构化数据。westock-data 入口脚本路径：

```bash
WSCRIPT="D:/Users/宋国军/AppData/Local/Programs/WorkBuddy/resources/app.asar.unpacked/resources/builtin-skills/westock-data/scripts/index.js"

# 未知代码先 search 拿代码
"$NODE" "$WSCRIPT" search 贵州茅台
# 实时行情（含 PE/PB/股息率/市值/52周高低）
"$NODE" "$WSCRIPT" quote sh600519
# 财务数据
"$NODE" "$WSCRIPT" finance sh600519
# 机构研报
"$NODE" "$WSCRIPT" report sh600519 --limit 5
# 风险事件
"$NODE" "$WSCRIPT" risk sh600519
```

**代码前缀**：A股 `sh`/`sz`，港股 `hk`，美股 `us`。

**回退方案**：若 westock-data 不可用或数据不全，用 WebSearch 联网搜索最新年报与估值。推荐关键词组合：
- `"<公司名> <年份>年报 营收 净利润 ROE 毛利率"`
- `"<代码> 股价 市盈率 PE 市净率 PB 股息率 <年月>"`

数据须标注来源与日期，并提醒用户以交易所官方披露为准。

### 第三步：按 8 维度逐项评估

依据 `references/checklist_framework.md` 逐项判定状态（✓/✗/⚠/—），并为每项填写评估依据/备注。

**关键提醒**：
- 维度五（心理偏误）与维度七（逆向思考）为**过程性检查项**——只要认真执行并记录结论即给 ✓，勿因"结论存疑"一律给 ⚠
- 注意按行业适配附注调整判定口径（如金融股的杠杆判定、成长股的安全边际）
- 安全边际维度须用至少 2 种估值方法交叉验证

### 第四步：生成 JSON 数据文件

WorkBuddy 根据评估结果生成 JSON 数据文件（示例见 `scripts/eval_example.json`）。**JSON 结构**：

```json
{
  "stock": {
    "code": "sh600519",
    "name": "贵州茅台",
    "date": "2026-07-09",
    "analyst": "评估人姓名（可选）",
    "data_source": ["westock-data", "2025年报（可选）"],
    "framework_version": "2.0"
  },
  "snapshot_title": "一、关键数据快照（数据来源与日期）",
  "snapshot": [
    ["当前股价", "1188.54 元", "PE(TTM)", "17.96 倍"],
    ["总市值", "14857.72 亿元", "PB", "6.38 倍"]
  ],
  "eval_title": "二、8维度投资前检查清单评估",
  "eval": [
    ["一、行业与公司基本面分析", "行业与基本面", [
      ["是否理解公司主营业务与盈利模式？", "一句话讲清靠什么赚钱", "✓ 通过", "评估依据文字"],
      ["行业是否处于结构性增长或稳定阶段？", "避开夕阳/剧烈衰退期", "⚠ 待查", "评估依据文字"]
    ]],
    ["二、管理层评估", "管理层", [ ... ]]
  ],
  "conclusion": [
    ["通过项数 / 总项数", "20 / 41", "E2EFDA"],
    ["最终决策", "有条件可投资", "FFF2CC"]
  ]
}
```

**字段说明**：
- `stock.code/name/date`：必填
- `stock.analyst/data_source/framework_version`：可选
- `eval` 每个维度项格式：`[维度标题, 维度短名, [检查项列表]]`（维度短名用于表格"维度"列显示）
- `eval` 检查项格式：`[检查项, 简要说明, 状态, 评估依据]`（评估依据可缺省）
- `conclusion` 每项格式：`[标签, 值, 颜色码]`（颜色码可缺省，默认浅黄）
- 颜色码参考：通过 E2EFDA / 不通过 FBE5E5 / 待查 FFF2CC / 不适用 EDEDED / 警告 FCE4D6

### 第五步：生成判别文档

生成 Excel（主用）或 HTML（便于在线分享）：

```bash
# Excel 版（主用）
"$PY" "$SKILL_DIR/scripts/gen_evaluation.py" --data eval_data.json --out "<工作区>/outputs/docs/投资判别_<公司名>_检查清单.xlsx"

# HTML 版（便于微信/飞书分享）
"$PY" "$SKILL_DIR/scripts/gen_evaluation_html.py" --data eval_data.json --out "<工作区>/outputs/docs/投资判别_<公司名>_检查清单.html"
```

**输出验证**：生成后须检查脚本输出，确认：
- `SAVED:` 行显示的路径正确
- `STAT:` 行显示的状态统计与 JSON 中的 ✓/✗/⚠/— 数量一致
- 若报错，根据错误信息修正 JSON 后重新生成

### 第六步：生成空白检查清单模板（可选）

若用户仅需通用模板（不针对特定股票）：

```bash
"$PY" "$SKILL_DIR/scripts/gen_template.py" --out "<工作区>/outputs/docs/投资前检查清单_穷查理宝典.xlsx"
```

模板特点：状态下拉菜单 + **COUNTIF 自动统计**（勾选状态后综合结论区自动汇总，无需手动数）。

### 第七步：输出综合结论

文档生成后，在回复中给出：
- 关键数据快照（股价/市值/PE/PB/股息率/最新财报关键指标）
- 8 维度统计（✓/✗/⚠/— 各几项）
- 是否存在一票否决项
- 核心风险提示
- 最终决策（买入 / 观望 / 放弃 / 待补充调研）+ 仓位建议 + 待跟踪信号
- 芒格箴言对照

## 投资后跟踪

买入后须持续检验假设，详见 `references/review_checklist.md`（投资后复盘清单，5 项核心检验）。

## 输出规范

- 文件存盘位置：当前工作区 `outputs/docs/` 目录下
- 文件命名：`投资判别_<公司名>_检查清单.xlsx`（判别版）/ `投资判别_<公司名>_检查清单.html`（HTML版）/ `投资前检查清单_穷查理宝典.xlsx`（模板版）
- 必须包含风险声明：本表为决策辅助工具，不构成投资建议，数据可能延迟，以交易所官方披露为准

## 关键原则（芒格箴言）

- "反过来想，总是反过来想"——先研究如何失败
- "界定能力圈的边界至关重要"——不懂不做
- "拿着锤子的人，看什么都像钉子"——运用多元思维模型
- "通过避免愚蠢来变得聪明"——用清单对抗心理偏误
- "有疑虑，就放过"——宁可错过，不可做错

## 资源说明

- `scripts/gen_evaluation.py`：根据 JSON 数据生成填好状态的股票判别 Excel（v2.0：输入校验、异常处理、状态正则匹配、行高动态）
- `scripts/gen_evaluation_html.py`：根据 JSON 数据生成 HTML 版判别文档（便于在线分享，响应式布局）
- `scripts/gen_template.py`：生成空白可勾选检查清单 Excel（v2.0：COUNTIF 自动统计、颜色统一）
- `scripts/eval_example.json`：JSON 数据文件示例（茅台），含 v2.0 新增字段（analyst/data_source/framework_version）
- `references/checklist_framework.md`：8 维度 41 项清单明细 + 评估指引 + 行业适配附注 + 估值方法指引 + 状态判定标准 + 综合结论判定逻辑
- `references/review_checklist.md`：投资后复盘清单（5 项核心检验，与投资前清单形成闭环）
