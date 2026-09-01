from __future__ import annotations

import importlib.util
import json
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest

from openpyxl import Workbook, load_workbook


PROJECT_ROOT = Path(__file__).resolve().parents[1]
MODULE_PATH = PROJECT_ROOT / "关键词预警资料迭代_单文件版.py"
SPEC = importlib.util.spec_from_file_location("keyword_warning_evolution", MODULE_PATH)
assert SPEC is not None and SPEC.loader is not None
evo = importlib.util.module_from_spec(SPEC)
sys.modules[SPEC.name] = evo
SPEC.loader.exec_module(evo)


class EvolutionPipelineTests(unittest.TestCase):
    def setUp(self) -> None:
        evo.LABEL_ALIASES.clear()
        self.workbook = Workbook()
        self.sheet = self.workbook.active
        self.sheet.title = "数据"
        self.headers = [
            "keyid",
            "业务线",
            evo.INPUT_COL,
            evo.TRUE_LABEL_COL,
            "人工标注理由",
            evo.PRED_WARN_COL,
            evo.PRED_LABEL_COL,
            evo.ELAPSED_COL,
            evo.REASON_COL,
            "模型原始输出",
            "请求错误",
        ]
        self.sheet.append(self.headers)
        rows = [
            ["k1", "酒店", "用户：我要曝光这件事", "B1", "用户明确表达公开传播意图。"],
            ["k2", "酒店", "用户：正常咨询订单", "", "普通咨询，不含预警证据。"],
            ["k3", "机票", "用户：客服服务差并准备公开投诉", "A4、B1", "服务问题并包含公开投诉意图。"],
            ["k4", "火车", "用户：有点失望", "【3-4】", "只有轻度失望。"],
            ["k5", "酒店", "用户：仍未解决", "B0", "问题持续未解决。"],
        ]
        for row in rows:
            self.sheet.append(row)
        self.col_map = {name: index + 1 for index, name in enumerate(self.headers)}
        self.tasks = [
            evo.RowTask(
                row_num=row_num,
                index=row_num - 1,
                dialogue=row[2],
                true_label=row[3],
                annotation_reason=row[4],
            )
            for row_num, row in enumerate(rows, start=2)
        ]
        self.results = {
            2: evo.EvalResult(2, evo.NOT_WARN, "", "未命中", 0.1, "{}"),
            3: evo.EvalResult(3, evo.WARN, "B1", "判断为舆情", 0.1, "{}"),
            4: evo.EvalResult(4, evo.WARN, "A4、B0", "标签混淆", 0.1, "{}"),
            5: evo.EvalResult(5, evo.NOT_WARN, "【3-4】", "轻度负面", 0.1, "{}"),
            6: evo.EvalResult(6, "", "", "请求失败", 0.1, "", error="timeout"),
        }

    def install_rule_fixture(
        self,
        *,
        complete: bool = True,
        regression_passed: bool = True,
    ) -> None:
        """安装一组最小人工裁决、BadCase 锚点和候选回归结果。"""
        for sheet_name in (
            evo.CANDIDATE_SHEET,
            evo.BADCASE_SHEET,
            evo.REGRESSION_SUMMARY_SHEET,
        ):
            if sheet_name in self.workbook.sheetnames:
                del self.workbook[sheet_name]

        badcase_ws = self.workbook.create_sheet(evo.BADCASE_SHEET)
        badcase_ws.append(["BadCase ID", "session_id/keyid"])
        for case_id, session_id in (
            ("BC-1", "session-1"),
            ("BC-2", "session-2"),
            ("BC-3", "session-3"),
            ("HN-1", "session-hn"),
        ):
            badcase_ws.append([case_id, session_id])

        candidate = {
            "候选资料ID": "CK-test",
            "Knowledge Gap ID": "KG-test",
            "目标标签": "B1",
            "资料类型": "标签边界",
            "建议新增内容": "同时满足公开传播意图和明确传播对象时命中 B1。",
            "正向证据": "明确表示公开传播并给出对象或渠道",
            "排除条件/Hard Negative": "只有不满或投诉、没有传播意图",
            "最小上下文证据链": "传播意图 + 传播对象",
            "支持Case数": 3,
            "支持Case ID": "BC-1、BC-2、BC-3",
            "治理状态": "待人工审核",
            "是否采纳": "是",
            "审核人": "reviewer-a",
            "审核备注": "边界与 A4 无冲突",
            "资料版本": "R5",
            "规则层级": "提示词规则",
            "适用范围": "全局",
            "人工必要条件": "出现明确的公开传播意图，且能定位传播对象或渠道",
            "人工排除条件": "仅投诉、仅表达不满或只说升级客服",
            "必须保护能力": "普通投诉不得误命中 B1",
            "Hard Negative Case ID": "HN-1",
            "裁决版本": "ADJ-2026-09-01",
        }
        if not complete:
            candidate["人工排除条件"] = ""
            candidate["必须保护能力"] = ""
            candidate["Hard Negative Case ID"] = ""
        candidate_ws = self.workbook.create_sheet(evo.CANDIDATE_SHEET)
        candidate_ws.append(evo.CANDIDATE_HEADERS)
        candidate_ws.append(
            [candidate.get(header, "") for header in evo.CANDIDATE_HEADERS]
        )
        adjudication_sha256 = evo.candidate_adjudication_sha256([candidate])

        regression_ws = self.workbook.create_sheet(evo.REGRESSION_SUMMARY_SHEET)
        regression_ws.append(
            ["类别", "指标/标签", "基线", "候选", "变化", "门槛结果", "说明"]
        )
        regression_ws.append(["审计", "回归版本", "CR-test", "", "", "", ""])
        regression_ws.append(["审计", "候选资料ID", "CK-test", "", "", "", ""])
        regression_ws.append(
            ["审计", "裁决内容SHA256", adjudication_sha256, "", "", "", ""]
        )
        regression_ws.append(
            ["逐Case", "退化Case数", 0, 0 if regression_passed else 1, "", "", ""]
        )
        regression_ws.append(
            [
                "最终结论",
                "采纳建议",
                "",
                "建议采纳" if regression_passed else "不建议采纳",
                "",
                "",
                "",
            ]
        )

    def test_model_output_contains_labels_only_and_program_derives_warning(self) -> None:
        user_message = evo.build_user_message("用户：测试对话")
        system_message = evo.build_model_system_prompt("## A4【服务问题】")
        self.assertIn('{"判断的标签":[]}', user_message)
        self.assertNotIn("是否需要预警", user_message)
        self.assertNotIn("判断的理由", user_message)
        self.assertIn("你只负责识别命中的标签", system_message)
        self.assertIn("不要输出“是否预警”", system_message)

        warn, labels, reason = evo.parse_model_output('{"判断的标签":[]}')
        self.assertEqual((evo.NOT_WARN, ""), (warn, labels))
        self.assertIn("标签为空", reason)

        warn, labels, reason = evo.parse_model_output(
            '{"判断的标签":["【3-4分】轻度负面，失望不满"]}'
        )
        self.assertEqual((evo.NOT_WARN, "【3-4】"), (warn, labels))
        self.assertIn("仅命中【3-4】", reason)

        warn, labels, reason = evo.parse_model_output(
            '{"判断的标签":["【3-4】","B1【舆情】"]}'
        )
        self.assertEqual((evo.WARN, "【3-4】，B1"), (warn, labels))
        self.assertIn("判定为预警", reason)

        # 兼容历史断点，但旧模型的“是否预警/理由”不能覆盖标签派生规则。
        warn, labels, reason = evo.parse_model_output(
            '{"是否需要预警":"否","判断的标签":"B1","判断的理由":"旧模型说不预警"}'
        )
        self.assertEqual((evo.WARN, "B1"), (warn, labels))
        self.assertNotIn("旧模型", reason)

        with self.assertRaises(ValueError):
            evo.parse_model_output('{"是否需要预警":"否"}')

    def test_resume_rewrites_warning_from_saved_labels(self) -> None:
        self.sheet.cell(2, self.col_map[evo.PRED_WARN_COL], "是")
        self.sheet.cell(2, self.col_map[evo.PRED_LABEL_COL], "【3-4】")
        self.sheet.cell(2, self.col_map[evo.REASON_COL], "旧模型理由")
        result = evo.row_result(self.sheet, self.col_map, 2)
        assert result is not None
        self.assertEqual(evo.NOT_WARN, result.pred_warn)
        self.assertEqual("【3-4】", result.pred_label)
        self.assertIn("程序规则", result.reason)

        self.sheet.cell(3, self.col_map[evo.PRED_WARN_COL], "否")
        self.sheet.cell(3, self.col_map[evo.PRED_LABEL_COL], "B1")
        result = evo.row_result(self.sheet, self.col_map, 3)
        assert result is not None
        self.assertEqual(evo.WARN, result.pred_warn)

    def test_annotation_reason_is_collected_but_not_sent_to_label_model(self) -> None:
        tasks = evo.collect_tasks(self.sheet, self.col_map, self.sheet.max_row, 0)
        self.assertEqual("用户明确表达公开传播意图。", tasks[0].annotation_reason)

        captured: dict[str, object] = {}

        class FakeCompletions:
            def create(self, **kwargs):
                captured.update(kwargs)
                return object()

        client = SimpleNamespace(
            openai=SimpleNamespace(
                chat=SimpleNamespace(completions=FakeCompletions())
            )
        )
        original_sampling = evo.build_sampling_request_kwargs
        original_thinking = evo.build_thinking_request_kwargs
        evo.build_sampling_request_kwargs = lambda _args: {}
        evo.build_thinking_request_kwargs = lambda _args: {}
        try:
            evo.create_completion(
                client,
                SimpleNamespace(model="test-model"),
                "## B1【舆情】",
                tasks[0],
            )
        finally:
            evo.build_sampling_request_kwargs = original_sampling
            evo.build_thinking_request_kwargs = original_thinking

        messages = captured["messages"]
        serialized = repr(messages)
        self.assertIn("用户：我要曝光这件事", serialized)
        self.assertNotIn("用户明确表达公开传播意图", serialized)

    def test_existing_reviewed_results_are_imported_and_audited(self) -> None:
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "已有跑测结果"
        headers = [
            evo.INPUT_COL,
            evo.INITIAL_LABEL_COL,
            evo.REVIEW_LABEL_COL,
            "人工标注理由",
            evo.EXTERNAL_PRED_LABEL_COL,
            evo.MODEL_DECLARED_WARN_COL,
            evo.MODEL_ACCURACY_COL,
        ]
        sheet.append(headers)
        sheet.append(
            [
                "用户：我要公开投诉",
                "A4",
                "B1",
                "复核认为存在公开传播意图。",
                '["A4"]',
                "否",
                "是",
            ]
        )
        sheet.append(
            [
                "用户：普通咨询",
                "B1",
                "无标签",
                "复核后确认不命中任何标签。",
                "",
                "否",
                "是",
            ]
        )
        sheet.append(
            [
                "用户：尚未完成复核",
                "B1",
                "",
                "等待复核。",
                "B1",
                "是",
                "是",
            ]
        )
        col_map = evo.ensure_columns(
            sheet,
            headers,
            [
                evo.PRED_WARN_COL,
                evo.PRED_LABEL_COL,
                evo.ELAPSED_COL,
                evo.REASON_COL,
                "模型原始输出",
                "请求错误",
            ],
        )
        imported = evo.hydrate_external_model_results(
            sheet,
            col_map,
            sheet.max_row,
        )
        self.assertEqual(2, imported["copied_label_rows"])
        self.assertEqual(3, imported["copied_warning_rows"])

        tasks = evo.collect_tasks(sheet, col_map, sheet.max_row, 0)
        self.assertEqual("B1", tasks[0].true_label)
        self.assertEqual("A4", tasks[0].initial_label)
        self.assertEqual(evo.REVIEW_LABEL_COL, tasks[0].ground_truth_source)
        self.assertTrue(tasks[1].ground_truth_valid)
        self.assertFalse(tasks[2].ground_truth_valid)
        self.assertEqual("", tasks[2].true_label)

        results = evo.collect_results(sheet, col_map, tasks)
        self.assertEqual(evo.WARN, results[2].pred_warn)
        self.assertEqual("A4", results[2].pred_label)
        self.assertEqual(evo.NOT_WARN, results[3].pred_warn)
        self.assertEqual("准确", evo.recomputed_accuracy(tasks[1], results[3]))

        evaluation_tasks = [task for task in tasks if task.ground_truth_valid]
        badcases = evo.extract_badcases(sheet, col_map, evaluation_tasks, results)
        self.assertEqual(1, len(badcases))
        case = badcases[0]
        self.assertEqual(2, case.row_num)
        self.assertEqual(
            ["标签替换", "模型内部矛盾", "准确性标记冲突"],
            case.case_types,
        )
        self.assertEqual("P1", case.priority)
        self.assertEqual("不准确", case.computed_accuracy)

        analyses = {
            case.badcase_id: evo.default_badcase_analysis(case, "GE-test")
        }
        evo.write_badcase_sheet(workbook, badcases, analyses, {})
        badcase_ws = workbook[evo.BADCASE_SHEET]
        self.assertEqual(len(evo.BADCASE_HEADERS), badcase_ws.max_column)
        badcase_headers = {
            badcase_ws.cell(1, col).value: col
            for col in range(1, badcase_ws.max_column + 1)
        }
        self.assertEqual(
            "否",
            badcase_ws.cell(
                2,
                badcase_headers[evo.MODEL_DECLARED_WARN_COL],
            ).value,
        )
        self.assertEqual(
            "不准确",
            badcase_ws.cell(2, badcase_headers["重新计算准确性"]).value,
        )

        evo.write_data_quality_audit_sheet(workbook, tasks, results)
        audit_ws = workbook[evo.DATA_AUDIT_SHEET]
        self.assertEqual(len(evo.DATA_AUDIT_HEADERS), audit_ws.max_column)
        audit_headers = {
            audit_ws.cell(1, col).value: col
            for col in range(1, audit_ws.max_column + 1)
        }
        self.assertIn(
            "复核标签缺失",
            audit_ws.cell(4, audit_headers["审计问题"]).value,
        )
        self.assertEqual(
            "排除：复核标签缺失",
            audit_ws.cell(4, audit_headers["正式指标状态"]).value,
        )

    def test_boolean_inaccuracy_accepts_partial_label_match(self) -> None:
        self.assertTrue(evo.accuracy_marker_agrees("否", "部分准确"))
        self.assertFalse(evo.accuracy_marker_agrees("是", "部分准确"))

    def test_gap_analysis_only_dry_run_accepts_external_reviewed_columns(self) -> None:
        with TemporaryDirectory() as temporary_directory:
            temp_dir = Path(temporary_directory)
            workbook_path = temp_dir / "external_results.xlsx"
            prompt_path = temp_dir / "prompt.txt"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(
                [
                    evo.INPUT_COL,
                    evo.INITIAL_LABEL_COL,
                    evo.REVIEW_LABEL_COL,
                    "人工标注理由",
                    evo.EXTERNAL_PRED_LABEL_COL,
                    evo.MODEL_DECLARED_WARN_COL,
                    evo.MODEL_ACCURACY_COL,
                ]
            )
            sheet.append(
                [
                    "用户：我要曝光",
                    "A4",
                    "B1",
                    "存在公开传播意图。",
                    "A4",
                    "是",
                    "否",
                ]
            )
            sheet.append(
                [
                    "用户：普通咨询",
                    "无标签",
                    "无标签",
                    "不含预警证据。",
                    "",
                    "否",
                    "是",
                ]
            )
            sheet.append(
                [
                    "用户：复核尚未完成",
                    "B1",
                    "",
                    "等待复核。",
                    "B1",
                    "是",
                    "是",
                ]
            )
            workbook.save(workbook_path)
            prompt_path.write_text("## A4【服务问题】\n## B1【舆情】\n", encoding="utf-8")

            original_argv = sys.argv
            stdout = StringIO()
            try:
                sys.argv = [
                    str(MODULE_PATH),
                    "--output",
                    str(workbook_path),
                    "--prompt",
                    str(prompt_path),
                    "--gap-analysis-only",
                    "--dry-run",
                ]
                with redirect_stdout(stdout):
                    return_code = evo.main()
            finally:
                sys.argv = original_argv

            self.assertEqual(0, return_code)
            output = stdout.getvalue()
            self.assertIn('"completed_model_rows": 3', output)
            self.assertIn('"pending_model_requests": 0', output)
            self.assertIn('"evaluation_rows": 2', output)
            self.assertIn('"missing_review_label_rows": 1', output)
            self.assertIn('"existing_badcases": 1', output)

    def test_annotation_reason_has_separate_digest_and_analysis_version(self) -> None:
        first = evo.RowTask(2, 1, "用户：我要曝光", "B1", "理由一")
        second = evo.RowTask(2, 1, "用户：我要曝光", "B1", "理由二")
        self.assertEqual(
            evo.task_dataset_sha256([first]),
            evo.task_dataset_sha256([second]),
        )
        first_reason_digest = evo.annotation_reason_dataset_sha256([first])
        second_reason_digest = evo.annotation_reason_dataset_sha256([second])
        self.assertNotEqual(first_reason_digest, second_reason_digest)

        analysis_args = SimpleNamespace(
            model="analysis-model",
            model_provider="generic",
            thinking_mode="off",
        )
        self.assertNotEqual(
            evo.gap_analysis_version(
                analysis_args,
                "knowledge-digest",
                2,
                annotation_reason_digest=first_reason_digest,
            ),
            evo.gap_analysis_version(
                analysis_args,
                "knowledge-digest",
                2,
                annotation_reason_digest=second_reason_digest,
            ),
        )

    def test_annotation_reason_is_audited_and_formula_safe(self) -> None:
        badcases = evo.extract_badcases(
            self.sheet,
            self.col_map,
            self.tasks,
            self.results,
        )
        case = next(item for item in badcases if item.row_num == 2)
        payload = evo.badcase_payload(case, 1000)
        self.assertEqual(
            "用户明确表达公开传播意图。",
            payload["ground_truth_annotation_reason"],
        )
        self.assertIn(evo.GROUND_TRUTH_REASON_COL, evo.REGRESSION_DETAIL_HEADERS)

        case.annotation_reason = "=HYPERLINK(\"https://example.invalid\",\"x\")"
        analyses = {
            item.badcase_id: evo.default_badcase_analysis(item, "GE-test")
            for item in badcases
        }
        evo.write_badcase_sheet(self.workbook, badcases, analyses, {})
        ws = self.workbook[evo.BADCASE_SHEET]
        header_map = {
            ws.cell(1, col).value: col for col in range(1, ws.max_column + 1)
        }
        reason_cell = ws.cell(2, header_map[evo.GROUND_TRUTH_REASON_COL])
        self.assertNotEqual("f", reason_cell.data_type)
        self.assertTrue(str(reason_cell.value).startswith("'="))

        evo.write_candidate_regression_detail_sheet(
            self.workbook,
            self.sheet,
            self.col_map,
            self.tasks,
            self.results,
            self.results,
            "CR-test",
        )
        detail_ws = self.workbook[evo.REGRESSION_DETAIL_SHEET]
        detail_headers = {
            detail_ws.cell(1, col).value: col
            for col in range(1, detail_ws.max_column + 1)
        }
        self.assertEqual(
            "用户明确表达公开传播意图。",
            detail_ws.cell(2, detail_headers[evo.GROUND_TRUTH_REASON_COL]).value,
        )

        dry_run = evo.build_dry_run_summary(
            self.sheet,
            self.col_map,
            self.tasks,
            self.tasks,
            self.results,
            SimpleNamespace(analyze_gaps=False, gap_batch_size=15),
        )
        self.assertEqual(5, dry_run["annotation_reason_rows"])
        self.assertEqual(
            "post-hoc-only; excluded-from-label-model-input",
            dry_run["annotation_reason_usage"],
        )

    def test_ground_truth_is_locked_in_badcase_governance(self) -> None:
        self.assertNotIn("标注问题", evo.ATTRIBUTION_TYPES)
        self.assertNotIn("复核标注", evo.ATTRIBUTION_SYSTEM_PROMPT)
        self.assertIn("锁定的 Ground Truth", evo.ATTRIBUTION_SYSTEM_PROMPT)
        self.assertEqual("待人工复核", evo.normalize_attribution("标注问题"))
        migrated = evo.analysis_from_existing(
            {"失败归因": "标注问题", "建议动作": "复核标注"}
        )
        self.assertEqual("待人工复核", migrated["attribution"])
        self.assertEqual("人工复核", migrated["action"])

    def test_legacy_reason_header_is_migrated_in_place(self) -> None:
        workbook = Workbook()
        sheet = workbook.active
        sheet.append([evo.INPUT_COL, evo.TRUE_LABEL_COL, evo.LEGACY_REASON_COL])
        headers = [evo.text(sheet.cell(1, col).value) for col in range(1, 4)]
        migrated = evo.migrate_legacy_result_headers(sheet, headers)
        self.assertEqual(evo.REASON_COL, migrated[2])
        self.assertEqual(evo.REASON_COL, sheet.cell(1, 3).value)
        col_map = evo.ensure_columns(sheet, migrated, [evo.REASON_COL])
        self.assertEqual(3, col_map[evo.REASON_COL])
        self.assertEqual(3, sheet.max_column)

    def test_extract_badcases_classifies_warning_and_label_errors(self) -> None:
        badcases = evo.extract_badcases(
            self.sheet,
            self.col_map,
            self.tasks,
            self.results,
        )
        self.assertEqual(4, len(badcases))
        by_row = {case.row_num: case for case in badcases}
        self.assertEqual(["漏预警", "标签漏召"], by_row[2].case_types)
        self.assertEqual(["B1"], by_row[2].missing_labels)
        self.assertEqual(["误预警", "标签误报"], by_row[3].case_types)
        self.assertEqual(["标签混淆"], by_row[4].case_types)
        self.assertEqual(["B1"], by_row[4].missing_labels)
        self.assertEqual(["B0"], by_row[4].extra_labels)
        self.assertEqual(["请求错误"], by_row[6].case_types)
        self.assertNotIn(5, by_row)

    def test_manual_review_survives_badcase_sheet_rebuild(self) -> None:
        badcases = evo.extract_badcases(
            self.sheet,
            self.col_map,
            self.tasks,
            self.results,
        )
        analyses = {
            case.badcase_id: evo.default_badcase_analysis(case, "GE-test")
            for case in badcases
        }
        evo.write_badcase_sheet(self.workbook, badcases, analyses, {})
        ws = self.workbook[evo.BADCASE_SHEET]
        header_map = {
            ws.cell(1, col).value: col for col in range(1, ws.max_column + 1)
        }
        ws.cell(2, header_map["人工归因"], "资料缺口")
        ws.cell(2, header_map["人工备注"], "已由人工确认")
        self.assertNotIn("人工标签复核", header_map)
        self.assertEqual(
            evo.GROUND_TRUTH_LOCKED_DEFAULT,
            ws.cell(2, header_map["Ground Truth版本"]).value,
        )
        existing = evo.read_sheet_records(
            self.workbook,
            evo.BADCASE_SHEET,
            "BadCase ID",
        )
        evo.write_badcase_sheet(self.workbook, badcases, analyses, existing)
        rebuilt = self.workbook[evo.BADCASE_SHEET]
        rebuilt_headers = {
            rebuilt.cell(1, col).value: col for col in range(1, rebuilt.max_column + 1)
        }
        self.assertEqual("资料缺口", rebuilt.cell(2, rebuilt_headers["人工归因"]).value)
        self.assertEqual("已由人工确认", rebuilt.cell(2, rebuilt_headers["人工备注"]).value)

    def test_structured_candidate_fields_survive_sheet_rebuild(self) -> None:
        cluster = evo.GapCluster(
            cluster_id="KG-structured",
            target_labels=["B1"],
            gap_type="标签边界",
            title="公开传播意图",
            description="补足传播对象边界",
            support_case_ids=["BC-1", "BC-2", "BC-3"],
            common_pattern="表达对外公开意图",
            suggested_rule="明确存在对外公开传播意图时再命中 B1。",
            positive_evidence="传播意图和对象",
            negative_boundary="普通投诉",
            minimum_context_chain="意图 + 对象",
            risk="与普通投诉混淆",
            conflict_labels=[],
            recommended_action="补边界",
            governance_status="待人工审核",
        )
        evo.write_candidate_sheet(
            self.workbook,
            [cluster],
            3,
            "test-model",
            "2026-09-01",
            {},
        )
        ws = self.workbook[evo.CANDIDATE_SHEET]
        headers = {
            ws.cell(1, col).value: col for col in range(1, ws.max_column + 1)
        }
        manual_values = {
            "是否采纳": "是",
            "审核人": "reviewer-a",
            "规则层级": "确定性代码",
            "适用范围": "酒店",
            "人工必要条件": "存在传播意图",
            "人工排除条件": "普通投诉",
            "必须保护能力": "普通投诉不命中",
            "Hard Negative Case ID": "HN-1",
            "裁决版本": "ADJ-1",
        }
        for header, value in manual_values.items():
            ws.cell(2, headers[header], value)
        existing = evo.read_sheet_records(
            self.workbook,
            evo.CANDIDATE_SHEET,
            "候选资料ID",
        )
        evo.write_candidate_sheet(
            self.workbook,
            [cluster],
            3,
            "test-model",
            "2026-09-02",
            existing,
        )
        rebuilt = self.workbook[evo.CANDIDATE_SHEET]
        rebuilt_headers = {
            rebuilt.cell(1, col).value: col
            for col in range(1, rebuilt.max_column + 1)
        }
        for header, value in manual_values.items():
            self.assertEqual(value, rebuilt.cell(2, rebuilt_headers[header]).value)

    def test_old_candidate_sheet_is_migrated_without_losing_review(self) -> None:
        legacy_headers = evo.CANDIDATE_HEADERS[:20]
        ws = self.workbook.create_sheet(evo.CANDIDATE_SHEET)
        ws.append(legacy_headers)
        record = {
            "候选资料ID": "CK-legacy",
            "目标标签": "B1",
            "建议新增内容": "旧候选规则",
            "支持Case ID": "BC-1",
            "是否采纳": "是",
            "审核人": "legacy-reviewer",
            "审核备注": "保留这条审核信息",
            "资料版本": "R4",
        }
        ws.append([record.get(header, "") for header in legacy_headers])
        added = evo.ensure_candidate_governance_columns(self.workbook)
        self.assertEqual(10, added)
        migrated = evo.read_sheet_records(
            self.workbook,
            evo.CANDIDATE_SHEET,
            "候选资料ID",
        )["CK-legacy"]
        self.assertEqual("legacy-reviewer", migrated["审核人"])
        self.assertEqual("保留这条审核信息", migrated["审核备注"])
        self.assertEqual("提示词规则", migrated["规则层级"])
        self.assertEqual("全局", migrated["适用范围"])

    def test_complete_adjudication_compiles_to_promotable_rule_and_tests(self) -> None:
        self.install_rule_fixture()
        rules, summary = evo.compile_approved_rules(self.workbook, min_support=3)
        self.assertEqual(1, len(rules))
        self.assertEqual("可晋级", rules[0].automation_status)
        self.assertEqual(1, summary["promotable_rules"])
        self.assertEqual(0, summary["blocked_rules"])
        self.assertEqual(5, summary["generated_test_constraints"])
        self.assertEqual(4, summary["reusable_adjudicated_cases"])
        self.assertIn(evo.RULE_REGISTRY_SHEET, self.workbook.sheetnames)
        self.assertIn(evo.RULE_TEST_SHEET, self.workbook.sheetnames)
        self.assertIn(evo.ADJUDICATION_MEMORY_SHEET, self.workbook.sheetnames)

        with TemporaryDirectory() as temp_dir:
            exported = evo.export_structured_rules(rules, Path(temp_dir))
            active = json.loads(Path(exported["active_rules"]).read_text("utf-8"))
            pending = json.loads(Path(exported["pending_rules"]).read_text("utf-8"))
            memory = json.loads(
                Path(exported["adjudication_memory"]).read_text("utf-8")
            )
        self.assertEqual(1, len(active))
        self.assertEqual([], pending)
        self.assertEqual(4, len(memory))
        self.assertEqual(
            {"正向锚点", "Hard Negative"},
            {record["coverage_type"] for record in memory},
        )
        self.assertEqual("RULE-", active[0]["rule_id"][:5])
        self.assertNotIn("dialogue", json.dumps(active, ensure_ascii=False).lower())

    def test_successful_cases_reuse_adjudication_without_repeat_review(self) -> None:
        self.install_rule_fixture()
        rules, _ = evo.compile_approved_rules(self.workbook, min_support=3)
        cluster = evo.GapCluster(
            cluster_id="KG-reclustered",
            target_labels=["B1"],
            gap_type="标签边界",
            title="重新聚类但 Case 相同",
            description="同一批 Case 被重新聚类",
            support_case_ids=["BC-1", "BC-2", "BC-3"],
            common_pattern="公开传播意图",
            suggested_rule="仍然是同一条边界",
            positive_evidence="公开传播",
            negative_boundary="普通投诉",
            minimum_context_chain="意图 + 对象",
            risk="普通投诉误判",
            conflict_labels=[],
            recommended_action="复用",
            governance_status="待人工审核",
        )
        evo.write_candidate_sheet(
            self.workbook,
            [cluster],
            3,
            "test-model",
            "2026-09-02",
            {},
        )
        ws = self.workbook[evo.CANDIDATE_SHEET]
        headers = {
            ws.cell(1, col).value: col for col in range(1, ws.max_column + 1)
        }
        self.assertEqual("复用", ws.cell(2, headers["是否采纳"]).value)
        self.assertEqual(
            "已复用成功裁决", ws.cell(2, headers["裁决复用状态"]).value
        )
        self.assertEqual(rules[0].rule_id, ws.cell(2, headers["覆盖规则ID"]).value)
        self.assertEqual("", ws.cell(2, headers["需人工裁决Case ID"]).value)
        self.assertEqual([], evo.accepted_candidate_records(self.workbook))

        carried_rules, carried_summary = evo.compile_approved_rules(
            self.workbook, min_support=3
        )
        self.assertEqual([rules[0].rule_id], [rule.rule_id for rule in carried_rules])
        self.assertEqual("可晋级", carried_rules[0].automation_status)
        self.assertEqual(1, carried_summary["reused_existing_rules"])
        self.assertEqual(4, carried_summary["reusable_adjudicated_cases"])

    def test_new_case_is_not_silently_treated_as_adjudicated(self) -> None:
        self.install_rule_fixture()
        evo.compile_approved_rules(self.workbook, min_support=3)
        cluster = evo.GapCluster(
            cluster_id="KG-partial",
            target_labels=["B1"],
            gap_type="标签边界",
            title="包含新 Case",
            description="旧 Case 与新 Case 混合",
            support_case_ids=["BC-1", "BC-new"],
            common_pattern="公开传播意图",
            suggested_rule="候选规则",
            positive_evidence="公开传播",
            negative_boundary="普通投诉",
            minimum_context_chain="意图 + 对象",
            risk="普通投诉误判",
            conflict_labels=[],
            recommended_action="人工确认新 Case",
            governance_status="待人工审核",
        )
        evo.write_candidate_sheet(
            self.workbook,
            [cluster],
            2,
            "test-model",
            "2026-09-02",
            {},
        )
        ws = self.workbook[evo.CANDIDATE_SHEET]
        headers = {
            ws.cell(1, col).value: col for col in range(1, ws.max_column + 1)
        }
        self.assertEqual("待审核", ws.cell(2, headers["是否采纳"]).value)
        self.assertEqual(
            "部分Case已裁决", ws.cell(2, headers["裁决复用状态"]).value
        )
        self.assertEqual("BC-new", ws.cell(2, headers["需人工裁决Case ID"]).value)

    def test_prompt_compiler_merges_active_rule_and_is_idempotent(self) -> None:
        self.install_rule_fixture()
        rules, _ = evo.compile_approved_rules(self.workbook, min_support=3)
        baseline = "# 测试 Prompt\n\n## B1【外部舆情】\n原有 B1 规则。\n\n## A4【服务问题】\n原有 A4 规则。\n"
        compiled, manifest = evo.compile_candidate_prompt(
            baseline,
            rules,
            Path("baseline.txt"),
            Path("candidate-v1.txt"),
            created_at="2026-09-01 12:34:56",
        )
        self.assertEqual(1, compiled.count("[EVOSKILL_RULES:B1:BEGIN]"))
        self.assertIn(rules[0].rule_id, compiled)
        self.assertLess(compiled.index("## B1"), compiled.index(rules[0].rule_id))
        self.assertEqual([rules[0].rule_id], manifest["included_rule_ids"])
        self.assertEqual("PROMPT-20260901123456", manifest["candidate_prompt_version"])

        recompiled, _ = evo.compile_candidate_prompt(
            compiled,
            rules,
            Path("candidate-v1.txt"),
            Path("candidate-v2.txt"),
            created_at="2026-09-01 12:35:56",
        )
        self.assertEqual(1, recompiled.count("[EVOSKILL_RULES:B1:BEGIN]"))
        self.assertEqual(compiled, recompiled)

    def test_prompt_compiler_refuses_to_overwrite_baseline(self) -> None:
        self.install_rule_fixture()
        rules, _ = evo.compile_approved_rules(self.workbook, min_support=3)
        with self.assertRaisesRegex(ValueError, "不能与基线 Prompt 相同"):
            evo.compile_candidate_prompt(
                "## B1【外部舆情】\n原规则\n",
                rules,
                Path("same.txt"),
                Path("same.txt"),
            )

    def test_prompt_compiler_supports_combined_emotion_heading(self) -> None:
        self.install_rule_fixture()
        rules, _ = evo.compile_approved_rules(self.workbook, min_support=3)
        rules[0].target_labels = ["【3-4】"]
        compiled, _ = evo.compile_candidate_prompt(
            "## 情绪标签（0-2 / 3-4均为情绪副标签）\n原有情绪规则。\n",
            rules,
            Path("baseline.txt"),
            Path("candidate.txt"),
        )
        self.assertIn("[EVOSKILL_RULES:【3-4】:BEGIN]", compiled)

    def test_incomplete_adjudication_is_blocked_even_after_regression(self) -> None:
        self.install_rule_fixture(complete=False)
        rules, summary = evo.compile_approved_rules(self.workbook, min_support=3)
        self.assertEqual("阻断", rules[0].automation_status)
        self.assertEqual(1, summary["blocked_rules"])
        self.assertIn("缺少人工排除条件", rules[0].blocking_issues)
        self.assertIn("缺少必须保护能力", rules[0].blocking_issues)
        self.assertIn("缺少Hard Negative Case ID", rules[0].blocking_issues)

    def test_complete_adjudication_waits_when_regression_does_not_pass(self) -> None:
        self.install_rule_fixture(regression_passed=False)
        rules, summary = evo.compile_approved_rules(self.workbook, min_support=3)
        self.assertEqual("待回归", rules[0].automation_status)
        self.assertEqual(1, summary["pending_regression_rules"])

    def test_adjudication_edit_invalidates_previous_regression(self) -> None:
        self.install_rule_fixture()
        ws = self.workbook[evo.CANDIDATE_SHEET]
        headers = {
            ws.cell(1, col).value: col for col in range(1, ws.max_column + 1)
        }
        ws.cell(2, headers["人工必要条件"], "回归后改变了必要条件")
        rules, summary = evo.compile_approved_rules(self.workbook, min_support=3)
        self.assertEqual("待回归", rules[0].automation_status)
        self.assertFalse(summary["candidate_regression_content_matches"])

    def test_compile_rules_cli_needs_no_prompt_or_model_call(self) -> None:
        self.install_rule_fixture()
        with TemporaryDirectory() as temp_dir:
            workbook_path = Path(temp_dir) / "evaluation.xlsx"
            export_dir = Path(temp_dir) / "rules"
            self.workbook.save(workbook_path)
            old_argv = sys.argv
            sys.argv = [
                str(MODULE_PATH),
                "--output",
                str(workbook_path),
                "--prompt",
                str(Path(temp_dir) / "missing-prompt.txt"),
                "--compile-approved-rules",
                "--rule-export-dir",
                str(export_dir),
            ]
            stdout = StringIO()
            try:
                with redirect_stdout(stdout):
                    exit_code = evo.main()
            finally:
                sys.argv = old_argv
            self.assertEqual(0, exit_code)
            self.assertIn('"promotable_rules": 1', stdout.getvalue())
            saved = load_workbook(workbook_path, read_only=False, data_only=False)
            self.assertIn(evo.RULE_REGISTRY_SHEET, saved.sheetnames)
            self.assertTrue((export_dir / "active_rules.json").exists())

    def test_compile_rules_cli_can_write_candidate_prompt_and_manifest(self) -> None:
        self.install_rule_fixture()
        with TemporaryDirectory() as temp_dir:
            temp_path = Path(temp_dir)
            workbook_path = temp_path / "evaluation.xlsx"
            baseline_path = temp_path / "baseline.txt"
            candidate_path = temp_path / "candidate.txt"
            manifest_path = temp_path / "candidate.manifest.json"
            self.workbook.save(workbook_path)
            baseline_path.write_text(
                "# 测试 Prompt\n\n## B1【外部舆情】\n原有规则。\n",
                encoding="utf-8",
            )
            old_argv = sys.argv
            sys.argv = [
                str(MODULE_PATH),
                "--output",
                str(workbook_path),
                "--prompt",
                str(baseline_path),
                "--compile-approved-rules",
                "--compiled-prompt-output",
                str(candidate_path),
                "--prompt-manifest-output",
                str(manifest_path),
            ]
            try:
                with redirect_stdout(StringIO()):
                    exit_code = evo.main()
            finally:
                sys.argv = old_argv
            self.assertEqual(0, exit_code)
            self.assertTrue(candidate_path.exists())
            self.assertTrue(manifest_path.exists())
            self.assertNotIn("EVOSKILL_RULES", baseline_path.read_text("utf-8"))
            self.assertIn("EVOSKILL_RULES:B1:BEGIN", candidate_path.read_text("utf-8"))
            manifest = json.loads(manifest_path.read_text("utf-8"))
            self.assertEqual(1, len(manifest["included_rule_ids"]))
            self.assertIn("候选Prompt", manifest["release_status"])

    def test_audit_text_starting_with_equals_is_not_written_as_formula(self) -> None:
        badcases = evo.extract_badcases(
            self.sheet,
            self.col_map,
            self.tasks,
            self.results,
        )
        analyses = {
            case.badcase_id: evo.default_badcase_analysis(case, "GE-test")
            for case in badcases
        }
        first_case = badcases[0]
        analyses[first_case.badcase_id]["knowledge_quote"] = "===== 资料标题 ====="
        evo.write_badcase_sheet(self.workbook, badcases, analyses, {})
        ws = self.workbook[evo.BADCASE_SHEET]
        header_map = {
            ws.cell(1, col).value: col for col in range(1, ws.max_column + 1)
        }
        cell = ws.cell(2, header_map["资料证据引用"])
        self.assertNotEqual("f", cell.data_type)
        self.assertEqual("'===== 资料标题 =====", cell.value)

    def test_gap_cluster_recalculates_support_and_governance(self) -> None:
        badcases = evo.extract_badcases(
            self.sheet,
            self.col_map,
            self.tasks,
            self.results,
        )
        case_by_id = {case.badcase_id: case for case in badcases}
        ids = list(case_by_id)
        item = {
            "target_labels": ["B1"],
            "gap_type": "新表达",
            "title": "公开传播意图",
            "description": "资料缺少间接表达",
            "support_case_ids": [ids[0], ids[1], "BC-unknown"],
            "suggested_rule": "当用户明确表示将问题公开传播时，结合业务定义判断 B1。",
            "positive_evidence": "明确传播对象或渠道",
            "negative_boundary": "仅表达不满但没有传播意图时不命中",
            "risk": "可能与普通投诉混淆",
            "conflict_labels": [],
        }
        cluster = evo.normalize_gap_cluster(
            item,
            set(case_by_id),
            case_by_id,
            min_support=2,
        )
        self.assertIsNotNone(cluster)
        assert cluster is not None
        self.assertEqual(2, len(cluster.support_case_ids))
        self.assertEqual("待人工审核", cluster.governance_status)
        self.assertTrue(cluster.cluster_id.startswith("KG-"))

    def test_short_knowledge_context_is_not_marked_truncated(self) -> None:
        context, metadata = evo.read_knowledge_context(
            "## B1\n示例资料\n",
            PROJECT_ROOT / "tests" / "does-not-exist",
            max_chars=1000,
        )
        self.assertFalse(metadata["truncated"])
        self.assertEqual(metadata["original_chars"], metadata["sent_chars"])
        self.assertIn("示例资料", context)

    def test_attribution_batch_is_normalized_and_checkpointed(self) -> None:
        badcases = evo.extract_badcases(
            self.sheet,
            self.col_map,
            self.tasks,
            self.results,
        )
        analyses = {
            case.badcase_id: evo.default_badcase_analysis(case, "GE-test")
            for case in badcases
        }
        checkpoints: list[int] = []
        purposes: list[str] = []

        def fake_call(_args, _system_prompt, payload, purpose):
            purposes.append(purpose)
            if "归因置信度复核" in purpose:
                return (
                    {
                        "results": [
                            {
                                "badcase_id": item["badcase"]["badcase_id"],
                                "agreement": "一致",
                                "recommended_attribution": "资料缺口",
                                "evidence": "引用与归因一致",
                            }
                            for item in payload["review_cases"]
                        ]
                    },
                    "{}",
                )
            self.assertIn("BadCase归因", purpose)
            return (
                {
                    "results": [
                        {
                            "badcase_id": item["badcase_id"],
                            "attribution": "knowledge_gap",
                            "confidence": "high",
                            "gap_type": "新表达",
                            "evidence": "现有资料未覆盖 B1 的该表达",
                            "dialogue_quote": item["dialogue"],
                            "knowledge_quote": "当前资料",
                            "knowledge_coverage": "当前资料尚未覆盖 B1 的该表达",
                            "alternative_causes": [],
                            "missing_information": [],
                            "candidate_knowledge": "候选规则",
                            "action": "补资料",
                        }
                        for item in payload["badcases"]
                    ]
                },
                "{}",
            )

        original = evo.call_structured_model
        evo.call_structured_model = fake_call
        try:
            evo.attribute_badcases(
                SimpleNamespace(gap_batch_size=2, gap_max_dialogue_chars=1000),
                SimpleNamespace(),
                "当前资料",
                badcases,
                analyses,
                "GE-test",
                checkpoint=lambda: checkpoints.append(1),
            )
        finally:
            evo.call_structured_model = original

        analyzed = [
            item for item in analyses.values() if item["analysis_status"] == "已完成"
        ]
        self.assertEqual(3, len(analyzed))
        self.assertTrue(all(item["attribution"] == "资料缺口" for item in analyzed))
        self.assertTrue(all(item["confidence"] == "高" for item in analyzed))
        self.assertTrue(all(item["confidence_score"] == 100 for item in analyzed))
        self.assertTrue(
            all(item["verification_agreement"] == "一致" for item in analyzed)
        )
        self.assertEqual(2, sum("BadCase归因" in item for item in purposes))
        self.assertEqual(2, sum("归因置信度复核" in item for item in purposes))
        self.assertEqual(2, len(checkpoints))

    def test_confidence_score_uses_evidence_and_competing_causes(self) -> None:
        badcases = evo.extract_badcases(
            self.sheet,
            self.col_map,
            self.tasks,
            self.results,
        )
        case = next(item for item in badcases if item.row_num == 2)
        analysis = evo.normalized_attribution_item(
            {
                "attribution": "资料缺口",
                "confidence": "high",
                "gap_type": "新表达",
                "evidence": "资料未覆盖 B1 的公开传播表达",
                "knowledge_coverage": "当前资料未覆盖该表达",
                "dialogue_quote": "我要曝光这件事",
                "knowledge_quote": "不存在的资料引用",
                "alternative_causes": ["模型能力问题"],
                "missing_information": ["缺少更早轮次"],
                "candidate_knowledge": "候选规则",
                "action": "补资料",
            },
            "GE-test",
            case,
            "当前资料只有基础定义",
            1000,
        )
        self.assertEqual(60, analysis["confidence_score"])
        self.assertEqual("中", analysis["confidence"])
        self.assertIn("原因唯一性 10/20", analysis["confidence_basis"])
        self.assertIn("总分 60/100", analysis["confidence_basis"])

    def test_disagreeing_verifier_caps_confidence_at_low(self) -> None:
        badcases = evo.extract_badcases(
            self.sheet,
            self.col_map,
            self.tasks,
            self.results,
        )
        case = next(item for item in badcases if item.row_num == 2)
        analysis = evo.normalized_attribution_item(
            {
                "attribution": "资料缺口",
                "gap_type": "新表达",
                "evidence": "资料未覆盖 B1 的公开传播表达",
                "knowledge_coverage": "当前资料未覆盖 B1 的该表达",
                "dialogue_quote": "我要曝光这件事",
                "knowledge_quote": "当前资料",
                "alternative_causes": [],
                "missing_information": [],
                "candidate_knowledge": "候选规则",
                "action": "补资料",
            },
            "GE-test",
            case,
            "当前资料只有 B1 基础定义",
            1000,
        )
        evo.apply_verification_result(
            case,
            analysis,
            {
                "agreement": "不一致",
                "recommended_attribution": "模型能力问题",
                "evidence": "资料已经覆盖，首次归因不成立",
            },
            "当前资料只有 B1 基础定义",
            1000,
        )
        self.assertEqual(59, analysis["confidence_score"])
        self.assertEqual("低", analysis["confidence"])
        self.assertIn("最终分数上限为 59", analysis["confidence_basis"])

    def test_pipeline_without_model_exports_review_sheets(self) -> None:
        args = SimpleNamespace(
            no_badcase_export=False,
            knowledge_dir=str(PROJECT_ROOT / "knowledge"),
            gap_max_knowledge_chars=60000,
            gap_model="",
            model="test-model",
            gap_thinking="off",
            gap_min_support=2,
            analyze_gaps=False,
            gap_force=False,
        )
        output_path = PROJECT_ROOT / "tests" / "tmp_pipeline_output.xlsx"
        try:
            summary = evo.run_knowledge_evolution_pipeline(
                self.workbook,
                self.sheet,
                self.col_map,
                self.tasks,
                self.results,
                args,
                "## B1【舆情】\n测试资料",
                output_path,
            )
            self.assertEqual(4, summary["badcases"])
            self.assertEqual(5, summary["annotation_reason_rows"])
            self.assertEqual(4, summary["badcases_with_annotation_reason"])
            saved = load_workbook(output_path, read_only=False, data_only=False)
            for sheet_name in (
                evo.DATA_AUDIT_SHEET,
                evo.BADCASE_SHEET,
                evo.GAP_SHEET,
                evo.CANDIDATE_SHEET,
                evo.EVO_SUMMARY_SHEET,
            ):
                self.assertIn(sheet_name, saved.sheetnames)
            self.assertEqual(5, saved[evo.BADCASE_SHEET].max_row)
            badcase_ws = saved[evo.BADCASE_SHEET]
            badcase_headers = {
                badcase_ws.cell(1, col).value: col
                for col in range(1, badcase_ws.max_column + 1)
            }
            self.assertEqual(
                "用户明确表达公开传播意图。",
                badcase_ws.cell(
                    2,
                    badcase_headers[evo.GROUND_TRUTH_REASON_COL],
                ).value,
            )
            summary_ws = saved[evo.EVO_SUMMARY_SHEET]
            summary_values = {
                summary_ws.cell(row, 1).value: summary_ws.cell(row, 2).value
                for row in range(2, summary_ws.max_row + 1)
            }
            self.assertEqual(5, summary_values["人工标注理由覆盖数"])
            self.assertTrue(summary_values["人工标注理由SHA256"])
        finally:
            output_path.unlink(missing_ok=True)


if __name__ == "__main__":
    unittest.main()
