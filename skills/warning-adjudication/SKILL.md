---
name: warning-adjudication
description: Turn evidence-bound warning candidates into complete human-owned rule decisions with scope, necessary and excluded conditions, Hard Negatives, protected capabilities, routing level, reviewer, and version. Use when a candidate needs approval, rejection, or an explicit manual-only boundary.
---

# Warning Adjudication

Convert a model suggestion into a precise human decision. The model may organize evidence and draft fields, but a human owns the label boundary, acceptance decision, and reviewer identity.

## Required inputs

- Candidate/Gaps from `$warning-badcase-diagnosis`.
- Locatable positive Case IDs and at least one candidate Hard Negative.
- Canonical taxonomy and any conflicting existing rule.
- A human reviewer authorized to decide the business boundary.

## Adjudication fields

Require all of the following for an accepted automatable candidate:

- `是否采纳`;
- `规则层级`: `提示词规则`, `确定性代码`, `检索示例`, or `保留人工`;
- `适用范围`;
- `人工必要条件`;
- `人工排除条件`;
- `必须保护能力`;
- positive/support Case IDs;
- Hard Negative Case IDs;
- conflict note when an existing rule or label overlaps;
- `审核人` and `裁决版本`.

Write conditions as observable evidence, not vague goals such as “结合上下文判断”. Distinguish speaker, subject, action, target, time, and negation when they determine the boundary.

## Decision rules

- `采纳`: the boundary is stable, testable, and supported by independent Cases.
- `不采纳`: the candidate duplicates an existing rule, is based on a transient failure, or lacks a valid mechanism.
- `保留人工`: the business boundary depends on policy judgment that cannot be expressed as stable necessary conditions and counterexamples.
- `待补证据`: the mechanism may be valid but support Cases or Hard Negatives are insufficient.

An acceptance checkbox alone never makes a rule compilable.

## Versioning behavior

Present reviewers with readable `裁决版本` and `回归状态`. The implementation may store a SHA-256 content fingerprint internally so any field edit automatically invalidates old regression. Do not ask reviewers to calculate or interpret the fingerprint.

After the final human edit:

1. freeze the adjudication content for the next regression run;
2. mark previous regression stale if any governed field changed;
3. hand off exact positive, Hard Negative, and protected anchors to `$warning-rule-regression`.

## Reuse successful adjudications

After regression and compilation mark a rule `可晋级`, persist its positive and Hard Negative Case IDs in `裁决复用索引` / `adjudication_memory.json` with the rule ID, target labels, reviewer, adjudication version, and regression version.

- If a later candidate contains the same positive Case IDs, the same target labels, and one successful rule covers every support Case, mark it `复用` and link `覆盖规则ID`; do not ask a human to fill the same decision again.
- If only some Case IDs are covered, list only the uncovered IDs in `需人工裁决Case ID`.
- Keep reused Cases in regression as permanent anchors. Reuse removes duplicate business adjudication, not testing.
- Do not treat a semantically similar new Case as already adjudicated. A different Case ID still requires explicit coverage evidence or human review.
- If the governed rule content changes, the old regression becomes stale and its memory must not be treated as current coverage.

## Gate

Stop before regression if the reviewer is missing, the positive and negative anchors are not locatable, necessary/excluded conditions contradict each other, or the protected capability is undefined. A `复用` row is not a new accepted candidate and must link to an existing successful rule.

The structured workbook columns and compilation requirements are documented in [the rule asset guide](../../rules/README.md).
