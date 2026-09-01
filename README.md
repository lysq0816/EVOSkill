# EVOSkill：可审计的 Prompt 自动迭代与回归治理系统

[![Offline tests](https://github.com/lysq0816/EVOSkill/actions/workflows/tests.yml/badge.svg)](https://github.com/lysq0816/EVOSkill/actions/workflows/tests.yml)

EVOSkill 面向多标签关键词预警任务，把“发现 BadCase 后人工堆叠 Prompt”升级为一条可审计、可恢复、可回滚的工程闭环。系统锁定人工复核 Ground Truth，自动完成错误定位、证据约束归因、Knowledge Gap 聚类、候选规则生成、结构化人工裁决、定向/全量回归和规则资产编译。

> 项目结论：在同一 500 条开发集和一致评测口径下，R0 到 R4 的精确率由 **76.95%** 提升至 **87.35%**，召回率由 **96.88%** 提升至 **98.66%**，准确率由 **85.60%** 提升至 **93.00%**；FP 从 65 降至 32，FN 从 7 降至 3。结果属于离线评估，不等同于生产线上线效果。

## 为什么这个项目不只是“自动改 Prompt”

- **Ground Truth 锁定**：存在 `复核标签` 时，它是唯一正式标签；模型不能为提升指标修改标签。
- **证据驱动归因**：BadCase 需要对话证据、资料引用、竞争归因和独立二次复核，不使用模型自报置信度。
- **人工裁决优先**：边界条件、Hard Negative 和必须保护的正确能力进入后续候选生成与治理链路。
- **裁决可执行化**：把人工结论编译成带版本、摘要、正负锚点和阻断原因的规则资产，而不是只留在备注里。
- **成功裁决复用**：已通过回归的正向/Hard Negative Case 写入裁决索引；相同 Case ID 再出现时直接关联原规则。
- **Prompt 确定性编译**：只把 `可晋级 + 提示词规则` 合并到对应标签节，重复编译会替换受管区块而不是无限追加。
- **双锚回归**：候选既不能破坏初始基线 S0，也不能破坏当前最优版本 Sprev。
- **晋级与回滚**：只有通过定向、全量、保护集和冻结集门槛的 Prompt 才能晋级；失败候选保留原因并回滚。
- **防膨胀治理**：规则先结构合并再压缩，压缩后再次回归，避免 Prompt 无限追加。
- **工程可恢复**：支持并发、周期保存、断点续跑、配置摘要校验、失败重试和全过程 Excel 审计。

## 离线实测结果

| 轮次 | TP | FP | FN | TN | Precision | Recall | Accuracy | Prompt Token |
|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| R0 | 217 | 65 | 7 | 211 | 76.95% | 96.88% | 85.60% | 1,000 |
| R1 | 218 | 52 | 6 | 224 | 80.74% | 97.32% | 88.40% | 1,030 |
| R2 | 219 | 43 | 5 | 233 | 83.59% | 97.77% | 90.40% | 1,040 |
| R3 | 220 | 35 | 4 | 241 | 86.27% | 98.21% | 92.20% | 1,080 |
| R4 | 221 | 32 | 3 | 244 | 87.35% | 98.66% | 93.00% | 1,060 |

相对 R0，R4 的 FP 减少 **50.77%**、FN 减少 **57.14%**，同时 Prompt Token 仅增加 **6%**。轮次对比用于说明累计迭代路径，不冒充严格的单变量消融实验；完整消融矩阵和复现实验口径见 [系统架构与实验说明](docs/EVOSkill_系统架构与实验说明.md)。

## 系统架构

```mermaid
flowchart LR
    A[锁定复核标签] --> B[基线跑测与确定性 BadCase]
    B --> C[证据归因与二次复核]
    C --> D[Knowledge Gap 聚类]
    D --> E[候选规则与人工裁决]
    E --> F[双锚定向回归]
    F --> G[全量 / 保护 / 冻结集]
    G -->|通过| H[规则编译与版本晋级]
    G -->|失败| I[拒绝并回滚]
    H --> J[候选 Prompt 与裁决复用索引]
    I --> J
    J --> C
```

## 可组合 Skill 流水线

仓库把原先集中在根 `SKILL.md` 中的能力拆成 1 个总编排 Skill 和 6 个阶段 Skill。每一阶段都有明确输入、输出、门禁和下一步，既可以独立调用，也可以由 `$evoskill-pipeline` 串联。

| 顺序 | Skill | 负责内容 | 标准交付物 |
|---:|---|---|---|
| 0 | `$evoskill-pipeline` | 识别当前进度、选择最小未完成阶段、管理交接 | 阶段状态、输入输出清单、下一门禁 |
| 1 | `$warning-intent-taxonomy` | 统一跨模块/业务线意图定义，分离意图与业务动作 | 标签体系、混淆边界、场景动作矩阵 |
| 2 | `$warning-run-evaluation` | 锁定 GT、重算指标、检查数据隔离、提取 FN/FP | 基线清单、指标、可定位 BadCase |
| 3 | `$warning-badcase-diagnosis` | 证据归因、竞争归因、Gap 聚类和候选生成 | 错误机制、独立支持数、候选规则 |
| 4 | `$warning-adjudication` | 人工决定必要/排除条件、反例、保护能力和路由 | 结构化裁决、版本、回归锚点 |
| 5 | `$warning-rule-regression` | 定向/双锚/全量回归并编译规则资产 | 回归报告、规则注册表、active/pending |
| 6 | `$warning-release-governance` | 发布路由、影子、灰度、漂移监控和回滚 | 发布清单、门禁结论、回滚目标 |

完整链路不是无条件向后执行：标签定义冲突时停在人工确认，裁决边界不稳定时进入 `人工保留`，回归不完整时进入 `pending`，缺少保护/冻结证据和发布审批时不得声称已经上线。Skill 文件位于 [`skills/`](skills/)。

## 数据与评测设计

- 原始有效样本：1,695 条。
- 开发集：500 条，224 正样本 / 276 负样本。
- 同会话压力集：472 条，仅用于观察会话相关风险，不作为独立泛化证据。
- 独立保护集：300 条，135 正样本 / 165 负样本，239 个唯一 keyid。
- 冻结集：423 条，189 正样本 / 234 负样本，401 个唯一 keyid。
- 开发、保护、冻结集按 keyid 隔离，并执行跨集合重复对话检查。

仓库只发布聚合结果和合成演示样本；真实会话、原始工作簿、API 凭据和私有 Prompt 均被忽略。

## 快速开始

### 1. 安装离线依赖

```powershell
python -m pip install -r .\requirements.txt
```

正式模型跑测还需要现有环境中的 `peta_ai_client` 以及本地鉴权。仓库不会保存真实凭据。

### 2. 无 API 预演

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\run_demo.ps1
```

该命令读取 [脱敏演示数据](examples/EVOSkill_脱敏演示数据.xlsx)，只执行输入、配置和任务量预检；不会调用模型，也不会写结果文件。

### 3. 正式离线跑测

```powershell
$env:PAAS_APP_APPID = "你的 App ID"
$env:PETA_KEY_ID = "你的 PETA Key ID"

python .\关键词预警资料迭代_单文件版.py `
  --input .\data\eval.xlsx `
  --prompt .\prompts\warning_prompt.txt `
  --output .\output\eval_result.xlsx `
  --ground-truth-version GT-2026-08 `
  --model gpt-5.6-sol-2026-07-09 `
  --thinking off `
  --workers 5
```

### 4. 归因、聚类与候选生成

```powershell
python .\关键词预警资料迭代_单文件版.py `
  --output .\output\eval_result.xlsx `
  --prompt .\prompts\warning_prompt.txt `
  --gap-analysis-only `
  --gap-model gpt-5.6-sol-2026-07-09 `
  --gap-thinking xhigh `
  --knowledge-dir .\knowledge `
  --gap-min-support 2
```

### 5. 验证人工批准的候选规则

先在输出工作簿的 `候选资料` Sheet 中完成结构化人工裁决。至少填写：

- `是否采纳=是`、`审核人`、`裁决版本`
- `规则层级`、`适用范围`
- `人工必要条件`、`人工排除条件`、`必须保护能力`
- `Hard Negative Case ID`

再执行候选回归：

```powershell
python .\关键词预警资料迭代_单文件版.py `
  --output .\output\eval_result.xlsx `
  --prompt .\prompts\warning_prompt.txt `
  --model gpt-5.6-sol-2026-07-09 `
  --validate-candidates
```

### 6. 把人工裁决编译成规则资产和候选 Prompt

候选回归通过后执行：

```powershell
python .\关键词预警资料迭代_单文件版.py `
  --output .\output\eval_result.xlsx `
  --prompt .\prompts\warning_prompt.txt `
  --compile-approved-rules `
  --rule-min-support 3 `
  --rule-export-dir .\output\rules `
  --compiled-prompt-output .\output\prompts\warning_prompt_candidate_v2.txt
```

该命令会在工作簿中生成 `规则注册表`、`规则回归样例` 和 `裁决复用索引`，并按状态导出：

- `active_rules.json`：裁决完整、独立支持数达标、且当前候选已通过零退化回归的规则。
- `pending_rules.json`：结构不完整、尚未回归、回归失败或明确保留人工处理的规则。
- `adjudication_memory.json`：已通过回归的正向与 Hard Negative Case 到规则的可追溯映射。
- `warning_prompt_candidate_v2.txt`：只合并可晋级提示词规则的新候选 Prompt。
- `warning_prompt_candidate_v2.txt.manifest.json`：基线、候选版本、纳入规则和内部完整性摘要。

自动化状态只有四种：`可晋级`、`待回归`、`阻断`、`人工保留`。编译器禁止候选 Prompt 覆盖基线文件；候选 Prompt 仍需保护集、冻结集和发布审批，不能直接视为上线版本。生产发布器只应消费 `active_rules.json`。规则字段契约与接入边界见 [规则资产说明](rules/README.md)。

下一轮候选生成时，系统按 `Case ID + 目标标签 + 同一成功规则` 做确定性复用：完全覆盖时，`是否采纳` 自动显示为 `复用`，并填写 `覆盖规则ID`；部分覆盖时只列出仍需人工判断的新 Case。系统不会仅凭语义相似自动复用，以免扩大人工裁决的业务边界。

旧工作簿缺少上述裁决列时，首次执行候选回归或规则编译会原位补列并保留已有审核内容；补列后完成裁决并重新回归即可。

## 项目结构

```text
EVOSkill/
├─ README.md
├─ SKILL.md
├─ 关键词预警资料迭代_单文件版.py
├─ docs/
│  ├─ EVOSkill_系统架构与实验说明.md
│  ├─ EVOSkill_面试演示脚本.md
│  ├─ EVOSkill_面试问答.md
│  ├─ EVOSkill_面试项目讲解手册.docx
│  ├─ EVOSkill_面试答辩.pptx
│  └─ EVOSkill_论文式项目报告_完整实测版.docx
├─ examples/
│  └─ EVOSkill_脱敏演示数据.xlsx
├─ results/
│  ├─ README.md
│  ├─ metrics_r0_r4.json
│  └─ EVOSkill_实验结果摘要.xlsx
├─ prompts/versions/
├─ knowledge/
├─ rules/
│  ├─ README.md
│  ├─ schema.json
│  ├─ adjudication_memory.schema.json
│  └─ prompt_manifest.schema.json
├─ skills/
│  ├─ evoskill-pipeline/
│  ├─ warning-intent-taxonomy/
│  ├─ warning-run-evaluation/
│  ├─ warning-badcase-diagnosis/
│  ├─ warning-adjudication/
│  ├─ warning-rule-regression/
│  └─ warning-release-governance/
├─ scripts/run_demo.ps1
└─ tests/
```

## 面试展示入口

- 先看本 README，建立问题、方案和结果的整体认识。
- 用 [面试答辩 PPT](docs/EVOSkill_面试答辩.pptx) 完成 8～10 分钟项目讲解。
- 用 [面试演示脚本](docs/EVOSkill_面试演示脚本.md) 完成 2～3 分钟现场演示。
- 用 [面试项目讲解手册](docs/EVOSkill_面试项目讲解手册.docx) 准备技术追问。
- 用 [论文式项目报告](docs/EVOSkill_论文式项目报告_完整实测版.docx) 作为方法、数据和实验附录。

## 测试

```powershell
python -m unittest discover -s .\tests -p "test_*.py"
```

测试覆盖标签到预警的确定性派生、人工标注理由隔离、BadCase 分类、归因检查点、聚类证据约束、人工字段保留、裁决复用、无模型导出、候选回归、结构化裁决编译、候选 Prompt 编译和 Prompt 静态治理。

## 安全边界

- 不提交真实对话、评测明细、生成工作簿、`.env`、密钥或私有资料。
- 不允许模型修改人工复核 Ground Truth。
- 人工标注理由只用于预测后的归因与审计，不能进入标签模型输入。
- 候选规则必须经过人工审核、冲突检查和回归门槛才能发布。
- 规则编译只生成可审计资产；不得绕过发布审批直接覆盖线上 Prompt 或确定性代码。
- 本仓库展示离线工程验证，不声称已在生产环境上线。

更多字段映射和操作细节见 [测试数据分析操作指南](docs/测试数据分析操作指南.md)。
