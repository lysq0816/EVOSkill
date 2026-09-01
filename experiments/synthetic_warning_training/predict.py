#!/usr/bin/env python3
"""Run one-text inference with the exported statistical model and taxonomy guard."""

from __future__ import annotations

import argparse
import json
from pathlib import Path

import numpy as np

from run_simulation import apply_operational_policy, sigmoid, transform_texts


def parse_args() -> argparse.Namespace:
    project_dir = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--text", required=True, help="需要分类的单条会话文本")
    parser.add_argument("--config", type=Path, default=project_dir / "config.json")
    parser.add_argument(
        "--bundle",
        type=Path,
        default=project_dir / "output" / "artifacts" / "model_bundle.npz",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    config = json.loads(args.config.read_text(encoding="utf-8"))
    with np.load(args.bundle, allow_pickle=False) as bundle:
        labels = bundle["labels"].astype(str).tolist()
        features = bundle["features"].astype(str).tolist()
        idf = bundle["idf"].astype(np.float32)
        weights = bundle["weights"].astype(np.float32)
        bias = bundle["bias"].astype(np.float32)
        thresholds = bundle["thresholds"].astype(np.float32)
        core_confidence_floor = float(bundle["core_confidence_floor"][0])
        core_model = str(bundle["selected_core_model"][0])
        operational_model = str(bundle["operational_model"][0])

    matrix = transform_texts([args.text], features, idf, config)
    probabilities = sigmoid(matrix @ weights + bias)[0]
    core, confidence_gated_core, gated_core, negation_veto, guard, final = apply_operational_policy(
        probabilities.reshape(1, -1),
        thresholds,
        [args.text],
        labels,
        core_confidence_floor,
    )
    core = core[0]
    confidence_gated_core = confidence_gated_core[0]
    gated_core = gated_core[0]
    negation_veto = negation_veto[0]
    guard = guard[0]
    final = final[0]
    predicted_labels = [label for label, flag in zip(labels, final) if flag]
    non_warning = set(config["non_warning_labels"])
    warning = any(label not in non_warning for label in predicted_labels)

    payload = {
        "simulation_only": True,
        "core_model": core_model,
        "operational_model": operational_model,
        "text": args.text,
        "predicted_labels": predicted_labels,
        "warning": warning,
        "label_details": [
            {
                "label": label,
                "probability": round(float(probability), 6),
                "threshold": round(float(threshold), 6),
                "core_hit": bool(core_hit),
                "confidence_gate_passed": bool(confidence_gated_core_hit),
                "negation_veto_hit": bool(negation_veto_hit),
                "policy_filtered_core_hit": bool(gated_core_hit),
                "taxonomy_guard_hit": bool(guard_hit),
                "final_hit": bool(final_hit),
            }
            for label, probability, threshold, core_hit, confidence_gated_core_hit, negation_veto_hit, gated_core_hit, guard_hit, final_hit in zip(
                labels, probabilities, thresholds, core, confidence_gated_core, negation_veto, gated_core, guard, final
            )
        ],
        "warning_derivation": (
            "标签为空或仅含轻度负面标签时不预警；命中任一其他有效标签即预警。"
        ),
    }
    print(json.dumps(payload, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
