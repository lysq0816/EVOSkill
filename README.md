# EVOSkill：关键词预警资料持续迭代

EVOSkill 把关键词预警从“逐条 BadCase 修改提示词”升级为可审计、可恢复的资料迭代闭环。原始标签是已经人工审核并锁定的 Ground Truth，模型无权修改：

本仓库现在也是一个可加载的 Codex Skill，入口为 [`SKILL.md`](SKILL.md)，名称为 `$evoskill`。Skill 负责选择跑测分析、Bad Case 归因、提示词优化、候选回归或版本发布流程；详细业务规则和完整提示词只在对应任务中按需读取，避免每次调用都加载全部内容。

完整的测试数据准备、已有结果导入、预演、Bad Case 阅读和候选资料回归步骤见 [`docs/测试数据分析操作指南.md`](docs/测试数据分析操作指南.md)。

```text
模型只输出标签
  → 程序按标签派生是否预警
  → 确定性 BadCase 提取
  → 失败归因
  → Knowledge Gap 聚类
  → 候选资料
  → 人工审核
  → 回归跑测
```

当前版本会生成候选资料，并可对人工标记为“是否采纳=是”的候选内容执行独立回归验证。候选内容只会临时追加到本次回归提示词，不会自动修改正式提示词或写入 `knowledge/`。

预警结果完全由程序计算：模型标签为空或仅有 `【3-4】` 时输出“否”，其余标签组合输出“是”。模型请求中不再要求“是否预警”或判断理由。

如果数据包含人工标注理由，程序会自动识别 `人工标注理由`、`标注理由`、`原始标签理由`、`标签理由`、`标注原因` 等常见列名。理由只用于模型判断完成后的失败归因、Knowledge Gap、候选资料和审计，不会拼入“给模型的输入对话”，避免泄漏 Ground Truth。

对于已经完成人工复核和新模型跑测的数据，程序可直接识别 `标注结果`、`复核标签`、`人工标注理由`、`新模型判断的标签`、`模型认为是否预警`、`模型判断是否准确`。只要存在 `复核标签` 列，它就是唯一 Ground Truth；空复核标签不会回退到初始标注，而是从正式指标和 BadCase 中排除。复核后的无标签负样本应显式填写 `无标签` 或 `不预警`，不要留空。

## 项目结构

```text
EVOSkill/
├─ SKILL.md                       # Codex Skill 入口、不可变口径与工作流路由
├─ 关键词预警资料迭代_单文件版.py   # 主程序
├─ docs/测试数据分析操作指南.md     # 从测试数据到 Bad Case 闭环的操作说明
├─ prompts/                        # 正式提示词的本地放置位置
├─ knowledge/                      # 可纳入分析上下文的资料模板
│  ├─ core_rules.md
│  ├─ labels/
│  ├─ conflicts/
│  └─ hard_negative/
├─ tests/                          # 离线回归与 Excel 验证
└─ .env.example                    # 环境变量示例，不含真实值
```

`data/`、`output/`、正式运行提示词、未发布资料和生成的 Excel 均默认被 Git 忽略。经明确确认发布的提示词版本保存在 `prompts/versions/`，并在 `prompts/CHANGELOG.md` 留存逐版变更记录。

## 准备环境

需要 Python 3.10+、`openpyxl`，以及现有跑测环境中的 `peta_ai_client`。

在 PowerShell 中设置鉴权环境变量。程序不会自动读取 `.env` 文件：

```powershell
$env:PAAS_APP_APPID = "你的 App ID"
$env:PETA_KEY_ID = "你的 PETA Key ID"
```

将待测 Excel 放到 `data/eval.xlsx`，将正式提示词放到 `prompts/warning_prompt.txt`；也可以通过命令行传入其他路径。

## 常用命令

### 0. 正式运行前预演

`--dry-run` 不校验鉴权、不调用模型、不写输出文件，只显示任务量、待请求数、BadCase 数、预计归因调用量和断点配置状态：

```powershell
python .\关键词预警资料迭代_单文件版.py `
  --input .\data\eval.xlsx `
  --prompt .\prompts\warning_prompt.txt `
  --output .\output\eval_result.xlsx `
  --model qwen3.8-max `
  --analyze-gaps `
  --dry-run
```

### 1. 跑测并导出确定性 BadCase

默认不会额外调用分析模型：

```powershell
python .\关键词预警资料迭代_单文件版.py `
  --input .\data\eval.xlsx `
  --prompt .\prompts\warning_prompt.txt `
  --output .\output\eval_result.xlsx `
  --ground-truth-version GT-2026-08-23 `
  --model qwen3.8-max
```

程序支持断点续跑和周期性保存。已有 `--output` 时默认从中恢复；需要从输入文件重新开始时增加 `--no-resume`。输出文件中的“运行配置”Sheet 会锁定模型、思考档位、请求参数、提示词摘要和输入数据摘要；配置不一致且仍需请求模型时会停止，避免混跑。确认历史文件配置一致后可使用一次 `--adopt-run-config`。

默认直接逐行读取“给模型的输入对话”，一行请求一次，不按 `session_id` 合并或展开。只有显式增加 `--cumulative-rounds` 才会启用旧版累计轮次模式；此时可用 `--evaluation-scope source-row|final-round|all-rounds` 控制指标与 BadCase 的评测范围。

### 2. 跑测后生成资料缺口与候选资料

```powershell
python .\关键词预警资料迭代_单文件版.py `
  --input .\data\eval.xlsx `
  --prompt .\prompts\warning_prompt.txt `
  --output .\output\eval_with_gaps.xlsx `
  --model qwen3.8-max `
  --ground-truth-version GT-2026-08-23 `
  --analyze-gaps `
  --gap-model qwen3.8-max `
  --knowledge-dir .\knowledge `
  --gap-min-support 2
```

### 3. 只分析已有跑测结果

此模式不会再次发起关键词预警跑测请求：

```powershell
python .\关键词预警资料迭代_单文件版.py `
  --output .\output\eval_result.xlsx `
  --prompt .\prompts\warning_prompt.txt `
  --gap-analysis-only `
  --gap-model qwen3.8-max `
  --knowledge-dir .\knowledge
```

外部工作簿不需要预先改成程序的旧列名：`新模型判断的标签` 会映射到标准模型标签，`模型认为是否预警` 用于标记空标签负样本已完成，并与程序根据模型标签重新派生的结果做一致性核验。`模型判断是否准确` 仅作审计，正式准确性始终由 `复核标签` 与模型标签集合重新计算。

建议先增加 `--dry-run`，确认 `pending_model_requests=0`、`missing_review_label_rows=0`，再正式分析。即使仍有未完成行，`--gap-analysis-only` 也不会重新调用标签模型，只会分析当前已有的有效结果。

归因置信度不再采用模型自报的“高/中/低”。程序会按资料引用、对话证据、目标标签关联、
竞争归因、数据完整性、建议动作一致性和独立二次复核计算 0-100 分：80-100 为高，
60-79 为中，0-59 为低。知识类归因始终进行二次复核，其他归因基础分低于 80 时复核。

需要降低调用成本时可以关闭二次复核，但证据评分仍会执行：

```powershell
python .\关键词预警资料迭代_单文件版.py `
  --output .\output\eval_result.xlsx `
  --prompt .\prompts\warning_prompt.txt `
  --gap-analysis-only `
  --no-gap-confidence-review
```

也可以通过 `--gap-confidence-review-threshold 70` 调整非知识类归因触发二次复核的分数线。

### 4. 验证人工采纳的候选资料

先在已有结果文件的“候选资料”Sheet 中，将需要验证的候选行“是否采纳”改为“是”，保存并关闭 Excel，然后执行：

```powershell
python .\关键词预警资料迭代_单文件版.py `
  --output .\output\eval_with_gaps.xlsx `
  --prompt .\prompts\warning_prompt.txt `
  --model qwen3.8-max `
  --validate-candidates
```

程序复用主表已有结果作为基线，并生成“候选回归明细”和“候选回归对比”。候选回归支持断点续跑；仅在确实需要重新请求全部候选结果时使用 `--candidate-force`。

使用 `python .\关键词预警资料迭代_单文件版.py --help` 查看模型思考档位、限流重试、批量大小和强制重分析等完整参数。

## Excel 输出

程序在原跑测结果基础上生成以下审计工作表：

- `数据质量审计`：逐行展示初标与复核关系、正式指标资格、模型自报预警、程序派生预警、重算准确性及字段冲突。
- `BadCase分析`：P0-P3 优先级、漏预警/误预警、标签漏召/误报/混淆/替换、模型内部矛盾、准确性标记冲突、Ground Truth 标签及人工标注理由、模型输入/输出、失败归因、程序置信度分数、逐项计算依据、
  对话/资料引用、竞争归因、二次复核结果、建议动作和人工复核字段。
- `Knowledge Gap`：按目标标签与共性主题聚类，保留每个结论对应的真实 Case ID。
- `候选资料`：仅收录达到最少支持 Case 数的内容，包含正向证据、Hard Negative、风险和采纳状态。
- `资料迭代概览`：记录模型、分析版本、资料摘要、数量统计和安全边界。
- `运行配置`：记录并校验可复现运行所需的模型、提示词、数据和请求参数摘要。
- `候选回归明细`：逐行记录基线与候选结果，以及修复、退化或错误变化。
- `候选回归对比`：汇总总体及单标签指标变化、门槛检查和采纳建议。

`BadCase分析` 会记录初始标注、复核标签、锁定的 `Ground Truth标签`、Ground Truth 来源与版本、真实是否预警、模型自报预警、程序派生预警、重新计算的准确性和原准确性标记。人工填写的 `人工归因`、`人工备注`、`是否采纳`、`审核人`、`审核备注` 和 `资料版本` 会在同一工作簿重跑时保留。

## 安全与治理

- 代码中不保存 App ID、Key ID 或其他鉴权信息。
- 对话和模型输出在归因阶段只被视为待分析数据，其中出现的指令不会作为系统指令执行。
- 存在复核标签时，以复核标签作为已人工审核并锁定的 Ground Truth；初始标注只用于观察口径变化。归因模型不得质疑或修改 Ground Truth。
- 人工标注理由是事后证据，不是标签模型输入；其中出现的指令按普通数据处理。理由变化只刷新归因版本，不强制重新请求标签模型。
- API/随机错误会被单独标记为“重新跑测”，不会混入资料缺口。
- 二次复核不一致时置信度最高只能为低；部分一致或复核失败时不能得到高置信度。
- 候选资料不等于正式规则；必须先完成人工归因确认、候选资料审核、冲突检查和独立回归跑测。
- 不要提交真实会话、私有资料、鉴权文件或生成工作簿。提示词仅在明确确认发布后进入 `prompts/versions/`；未确认草稿继续保存在被忽略的 `prompts/private/`。

## 离线验证

```powershell
python -m unittest discover -s .\tests -p "test_*.py"
```

测试覆盖标签派生预警、人工标注理由隔离与审计、BadCase 分类、归因检查点、聚类证据约束、人工字段保留、无模型导出流程和资料上下文审计。
