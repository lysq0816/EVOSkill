# EVOSkill 关键词预警多标签分类模拟训练 — 实验卡

> 仅限合成数据模拟；不代表生产线上效果。

- 实验 ID：`EVOSIM-20260901-R3.1`
- 最终样本：2,616
- 切分：{'train': 1534, 'validation': 323, 'test': 327, 'stress': 432}
- 特征数：8,173
- 选定统计核心：`logistic_regression/lr_b`
- 运行模型：`hybrid/logistic_regression/lr_b+confidence_gate_0.55+negation_veto_v1+taxonomy_guard_v1`
- 测试预警 Precision：100.00%
- 测试预警 Recall：100.00%
- 测试预警 F1：100.00%
- 测试 Macro-F1：99.79%
- 测试标签完全匹配率：99.08%
- 留出模板压力集预警 F1：100.00%
- 留出模板压力集 Macro-F1：100.00%

完整口径见 `metrics.json`、`collection_manifest.json` 和正式 Word 报告。
