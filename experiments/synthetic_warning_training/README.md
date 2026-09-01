# EVOSkill 关键词预警：端到端模拟训练项目

本目录是一套可复现的**合成数据模拟实验**，用于展示 EVOSkill 业务背景下从数据收集、筛选、标签治理、模型候选比较、权重训练、阈值校准、测试集验收到误差分析的完整过程。它不包含真实客户对话，不代表生产线上效果，也不改变仓库现有 Prompt/规则发布链路。

## 业务约束

- 模型只预测标准标签，不直接输出“是否预警”。
- 标签集合为空，或仅包含 `【3-4分】轻度负面，失望不满` 时，程序派生为“不预警”；其他有效标签任一命中即派生为“预警”。
- 本实验覆盖 9 个代表性主标签及 1 个轻度负面副标签，目的是验证训练工程，不声称替代仓库的完整 36 标签 Prompt。
- 人工理由、复核状态和标签字段不会进入模型输入，防止 Ground Truth 泄漏。

## 一键复现

```powershell
Set-Location .\experiments\synthetic_warning_training
python -m pip install -r .\requirements.txt
python .\run_simulation.py --config .\config.json --output-dir .\output
python .\verify_artifacts.py --project-dir . --output-dir .\output
python .\predict.py --text "我要正式投诉，请登记编号"
python .\build_report.py --experiment-dir . --output ..\..\docs\EVOSkill_关键词预警分类模型_端到端模拟训练报告.docx
```

本仓库内的报告由 Codex 工作区自带的 Python 运行时生成；普通 Python 3.11+ 环境安装上述依赖后也可复现。

## 主要产物

- `output/data/synthetic_warning_dataset.jsonl`：经筛选、脱敏、去重且带固定切分的合成数据。
- `output/artifacts/collection_manifest.json`：数据收集与筛选漏斗、分层分布和隔离检查。
- `output/artifacts/training_log.jsonl`：每个逻辑回归候选的逐轮训练日志。
- `output/artifacts/metrics.json`：候选模型验证结果、主测试结果及压力诊断。
- `output/artifacts/model_bundle.npz`：完整 TF-IDF、权重矩阵、偏置和阈值。
- `output/artifacts/model_weights.json`：每个标签的类别权重、偏置、权重范数及 Top 正/负特征。
- `output/artifacts/error_analysis.json`：测试集错误分型、聚合和可定位样本。
- `output/figures/*.png`：报告使用的数据、训练、模型比较和误差图。
- `../../docs/EVOSkill_关键词预警分类模型_端到端模拟训练报告.docx`：正式项目报告。

## 训练实现

`run_simulation.py` 仅使用 NumPy 和标准库实现：

1. 生成带来源、业务线、时间、语义模板组和人工复核字段的合成候选数据；
2. 执行复核资格过滤、伪 PII 脱敏、质量过滤、冲突排除和精确去重；
3. 在 5 组主表达模板内按时间锁定 Train/Validation/Test，并将第 6 组表达模板整体留作分布漂移压力集；
4. 仅在训练集拟合中文字符 2–4 gram TF-IDF；
5. 比较关键词规则、独立多项式朴素贝叶斯和一对多逻辑回归；
6. 使用带正类权重的二元交叉熵和 Adam 训练逻辑回归，保留逐 Epoch 日志；
7. 仅在验证集校准标签阈值并完成模型选择，最终测试集只评估一次；
8. 压力集暴露纯统计核心对新表达泛化不足及边界误报后，加入 0.55 置信门、按标签否定拦截和高置信业务词典兜底，并同时保留修正前后指标；
9. 导出完整权重、Top 特征、错误样本和图表，并提供测试集与压力集指标重算脚本。

## 边界

合成文本由模板、槽位和扰动组合产生，仍比真实会话更规整。压力集先用于发现问题、再用于检查置信门、否定拦截与词典兜底，因此修正后指标是 post-mitigation diagnostic，而非独立盲测。报告中的指标只能证明这套代码在本次合成实验上可运行、可复现，不能作为线上准确率、收益或上线审批依据。真实试点必须重新执行隐私审批、抽样标注、标签一致性检查、独立冻结集回归、影子流量和人工发布门禁。
