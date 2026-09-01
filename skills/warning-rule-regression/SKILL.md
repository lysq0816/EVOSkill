---
name: warning-rule-regression
description: Validate final human adjudications against target Cases, Hard Negatives, baseline/current anchors, development, protection, and frozen sets; then compile governed active/pending rule assets. Use after adjudication edits or when checking whether a candidate may advance.
---

# Warning Rule Regression

Prove that the exact current adjudication fixes its target without damaging protected behavior. Static checks and unit tests validate engineering logic but do not replace model regression.

## Preconditions

- The structured adjudication from `$warning-adjudication` is complete.
- Positive and Hard Negative Case IDs are distinct and locatable.
- Baseline S0, current accepted version Sprev, model configuration, dataset scope, and Ground Truth version are recorded.
- The current adjudication version/content matches the regression input.

## Validation order

1. Static structure: required fields, label names, rule level, scope, conflicts, anchors, and independent support count.
2. Targeted regression:
   - target FN/FP Cases;
   - newly touched positive Cases;
   - closest Hard Negatives;
   - correct empty-label negatives;
   - correct only-`【3-4】` negatives.
3. Dual anchors: require no unacceptable regression against S0 and Sprev.
4. Full development regression with the same model and configuration as the comparable baseline.
5. Independent protection regression for every release candidate.
6. Frozen-set evaluation only at the designated final gate; do not repeatedly tune against it.

If any governed adjudication field changes, mark the old regression stale and rerun from the targeted stage.

## Compilation

After candidate regression, run the repository compiler rather than manually constructing JSON:

```powershell
python .\关键词预警资料迭代_单文件版.py `
  --output .\output\eval_result.xlsx `
  --compile-approved-rules `
  --rule-min-support 3 `
  --rule-export-dir .\output\rules
```

Inspect `规则注册表`, `规则回归样例`, `active_rules.json`, and `pending_rules.json`. Validate JSON against [the rule schema](../../rules/schema.json).

The compiler also writes `裁决复用索引` and, when a rule export directory is requested, `adjudication_memory.json`. Only `可晋级` rules contribute reusable Case coverage.

To deterministically build a new candidate Prompt from active prompt-level rules, add both the baseline and a distinct output path:

```powershell
python .\关键词预警资料迭代_单文件版.py `
  --output .\output\eval_result.xlsx `
  --prompt .\prompts\warning_prompt.txt `
  --compile-approved-rules `
  --rule-export-dir .\output\rules `
  --compiled-prompt-output .\output\prompts\warning_prompt_candidate_v2.txt
```

The Prompt compiler must select only `可晋级 + 提示词规则`, merge each rule into its canonical label section, replace its own prior managed blocks on rerun, preserve the baseline file, and emit a manifest. Treat the result as a candidate that still requires protection, frozen-set, and release gates.

## State routing

- `可晋级`: structurally complete, independently supported, and covered by current zero-regression evidence; export to active.
- `待回归`: complete but not covered by current regression; keep pending.
- `阻断`: structural, evidence, support, or regression failure; keep pending with exact reasons.
- `人工保留`: never auto-publish.

The compiler may emit a new candidate Prompt, fragments, reuse memory, or route metadata, but it must not overwrite the baseline/formal Prompt, deterministic code, Ground Truth, or retrieval store.

## Completion report

Report counts by state, reusable adjudicated Case count, Prompt rules compiled, exact regression scope, changed metrics, regression Cases, compiler/test results, and whether protection/frozen evidence remains pending. Do not attribute R0–R4 gains to this compiler unless a new comparable model experiment actually ran.

Hand only `可晋级` assets with release evidence to `$warning-release-governance`.
