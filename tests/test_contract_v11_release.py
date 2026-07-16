from __future__ import annotations

import re
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "围栏工程" / "围栏工程施工合同1.1.md"

FORBIDDEN = (
    r"V0\.\d+",
    r"V1\.0",
    r"V0\.7-D1",
    r"报审深化",
    r"报审版",
    r"非施工版",
    r"原始版本",
    r"历史版本",
    r"修订版",
    r"与其他版本比较",
    r"[−-]45\s*℃",
    r"[−-]42\s*℃",
)

REQUIRED = (
    "围栏工程施工合同",
    "**1.1正式版**",
    "甲方为自然人",
    "暂定围栏长度888.00米",
    "294,523.16元",
    "按含税调整单价331.67元/米计算",
    "30%预付款",
    "20%预付款",
    "质量保证金3%",
    "第一笔为结算总价的2%",
    "第二笔为结算总价的1%",
    "−40℃至+43℃",
    "Q355E",
    "合同施工图",
    "J-01",
    "J-02",
    "J-03",
)


class ContractV11SourceTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.text = SOURCE.read_text(encoding="utf-8")

    def test_source_exists_and_is_standalone(self) -> None:
        self.assertGreater(len(self.text), 20_000)
        for pattern in FORBIDDEN:
            self.assertIsNone(re.search(pattern, self.text), pattern)

    def test_source_contains_approved_facts(self) -> None:
        for anchor in REQUIRED:
            self.assertIn(anchor, self.text)
        self.assertGreaterEqual(self.text.count("294,523.16元"), 4)
        self.assertEqual(self.text.count("质量保证金3%"), 1)

    def test_source_has_complete_contract_and_attachments(self) -> None:
        headings = (
            "## 第一条　工程概况、承包范围和合同文件",
            "## 第二条　合同价款、含税口径与结算",
            "## 第三条　付款方式、履约担保和质量保证金",
            "## 第四条　工期、开工条件和停工处理",
            "## 第五条　材料、低温性能、结构安全和耐久性",
            "## 第六条　施工组织、安全文明施工和现场保护",
            "## 第七条　材料进场、封样、检验和隐蔽验收",
            "## 第八条　竣工验收、结算和资料移交",
            "## 第九条　质量责任、保修和维护",
            "## 第十条　甲乙双方权利义务",
            "## 第十一条　变更、签证和现场条件变化",
            "## 第十二条　暂停、解除和退场结算",
            "## 第十三条　违约责任",
            "## 第十四条　不可抗力",
            "## 第十五条　通知和争议解决",
            "## 第十六条　合同生效、份数和签署",
            "## 附件1　工程量及报价清单",
            "## 附件2　施工前及履约过程确认表",
            "## 附件3　资料移交和验收清单",
            "## 附件4　合同施工图目录",
        )
        for heading in headings:
            self.assertEqual(self.text.count(heading), 1, heading)


if __name__ == "__main__":
    unittest.main()
