#!/usr/bin/env python3
"""Recompute locked test and stress metrics from the exported model bundle."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any

import numpy as np

from run_simulation import (
    apply_operational_policy,
    evaluate_predictions,
    sigmoid,
    target_matrix,
    transform_texts,
)


def parse_args() -> argparse.Namespace:
    project_dir = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--project-dir", type=Path, default=project_dir)
    parser.add_argument("--output-dir", type=Path, default=project_dir / "output")
    return parser.parse_args()


def read_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8"))


def read_jsonl(path: Path) -> list[dict[str, Any]]:
    return [json.loads(line) for line in path.read_text(encoding="utf-8").splitlines() if line]


def assert_close(actual: float, expected: float, name: str, tolerance: float = 1e-7) -> None:
    if abs(actual - expected) > tolerance:
        raise AssertionError(f"{name}: recomputed={actual}, recorded={expected}")


def main() -> None:
    args = parse_args()
    project_dir = args.project_dir.resolve()
    output_dir = args.output_dir.resolve()
    artifact_dir = output_dir / "artifacts"
    config = read_json(project_dir / "config.json")
    metrics = read_json(artifact_dir / "metrics.json")
    records = read_jsonl(output_dir / "data" / "synthetic_warning_dataset.jsonl")

    with np.load(artifact_dir / "model_bundle.npz", allow_pickle=False) as bundle:
        labels = bundle["labels"].astype(str).tolist()
        features = bundle["features"].astype(str).tolist()
        idf = bundle["idf"].astype(np.float32)
        weights = bundle["weights"].astype(np.float32)
        bias = bundle["bias"].astype(np.float32)
        thresholds = bundle["thresholds"].astype(np.float32)
        core_confidence_floor = float(bundle["core_confidence_floor"][0])
        warning_label_mask = bundle["warning_label_mask"].astype(bool)

    if labels != config["labels"]:
        raise AssertionError("model label order differs from config")
    if len(records) != metrics["dataset"]["selected_count"]:
        raise AssertionError("dataset row count differs from metrics")

    recomputed: dict[str, Any] = {}
    for split, metric_key in (("test", "test_evaluation"), ("stress", "stress_evaluation")):
        split_rows = [row for row in records if row["split"] == split]
        texts = [row["text"] for row in split_rows]
        x = transform_texts(texts, features, idf, config)
        probabilities = sigmoid(x @ weights + bias)
        _, _, _, _, _, operational = apply_operational_policy(
            probabilities,
            thresholds,
            texts,
            labels,
            core_confidence_floor,
        )
        y_true = target_matrix(split_rows, labels)
        calculated = evaluate_predictions(y_true, operational, labels, warning_label_mask)
        recorded = metrics[metric_key]["metrics"]
        for field in ("precision", "recall", "f1", "accuracy"):
            assert_close(
                calculated["warning"][field],
                recorded["warning"][field],
                f"{split}.warning.{field}",
            )
        assert_close(calculated["macro"]["f1"], recorded["macro"]["f1"], f"{split}.macro.f1")
        assert_close(
            calculated["exact_match_accuracy"],
            recorded["exact_match_accuracy"],
            f"{split}.exact_match_accuracy",
        )
        recomputed[split] = {
            "samples": len(split_rows),
            "warning": calculated["warning"],
            "macro_f1": calculated["macro"]["f1"],
            "exact_match_accuracy": calculated["exact_match_accuracy"],
        }

    print(
        json.dumps(
            {
                "status": "verified",
                "experiment_id": metrics["experiment_id"],
                "dataset_rows": len(records),
                "feature_count": len(features),
                "recomputed": recomputed,
            },
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
