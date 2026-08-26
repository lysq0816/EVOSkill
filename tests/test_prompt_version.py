from pathlib import Path
import re
import unittest


ROOT = Path(__file__).resolve().parents[1]
PROMPT = ROOT / "prompts" / "versions" / "托管人工v5.4_召回优先结构整合版_v1.txt"


class PromptVersionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.text = PROMPT.read_text(encoding="utf-8-sig")

    def test_output_contract_is_unique_and_tags_only(self):
        self.assertEqual(self.text.count("## 六、唯一输出格式"), 1)
        self.assertIn('{"判断的标签":["标签1","标签2"]}', self.text)
        self.assertNotIn('"是否需要预警"', self.text)
        self.assertNotIn('"判断的理由"', self.text)
        self.assertIsNone(re.search(r"\bA0\b", self.text))

    def test_duplicate_overlay_is_replaced_by_one_decision_gate(self):
        self.assertEqual(self.text.count("# 六点五、全局决策门（高优先级）"), 1)
        self.assertNotIn("# 六点五、本批跑测局部校准规则", self.text)
        for heading in (
            "## A3 【用户认为客服没有理解他的问题】",
            "## 极端情绪",
            "## 海鲜价",
            "## 客人催",
            "# 输出前静默自检",
        ):
            self.assertEqual(self.text.count(heading), 1, heading)

    def test_recall_gate_and_narrow_boundaries_are_present(self):
        required = (
            "候选集合为空：重新扫描全部36个标签",
            "候选集合只有【3-4分】轻度负面，失望不满",
            "相邻多轮中，服务侧明确表示刚刚或正在给客人来电",
            "信息已具备 + 服务侧未承接 + 用户质疑",
            "发之前能不能自己先看看",
            "定贵了/订贵了",
            "每天/反复针对性敲门骚扰",
            "不取消就没法订新的",
        )
        for marker in required:
            self.assertIn(marker, self.text, marker)


if __name__ == "__main__":
    unittest.main()
