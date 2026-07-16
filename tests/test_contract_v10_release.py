import unittest
from contextlib import redirect_stderr
from hashlib import sha256 as _sha256
from io import StringIO
from pathlib import Path
from subprocess import run
from sys import executable
from tempfile import TemporaryDirectory
from unittest.mock import patch

from scripts import build_contract_v10_release as release
from scripts.build_contract_v10_release import (
    extract_contract_facts,
    normalize_contract_text,
)


ROOT = Path(__file__).resolve().parents[1]
V10 = ROOT / "围栏工程" / "围栏施工合同V1.0.md"
OLD_CHECKLIST = ROOT / "围栏工程" / "转施工版前甲乙双方确认清单.md"
CHECKLIST_V10 = ROOT / "围栏工程" / "转施工版前甲乙双方确认清单V1.0.md"
SUMMARY_V10 = ROOT / "围栏工程" / "围栏施工合同V1.0乙方核心内容摘要.md"
WORKTREE_ORIGINAL = ROOT / "围栏工程" / "_orig_20260714.txt"
DONOT_OVERWRITE = ROOT / "围栏工程" / "耐久性设计补充要求.md"
SCRIPT = ROOT / "scripts" / "build_contract_v10_release.py"
CONTRACT_TMP = ROOT / "tmp" / "contract-v10"
DRAWING_PDF = ROOT / "output" / "pdf" / "J-01_围栏标准立面及材料构造图.pdf"
DRAWING_PREVIEW = ROOT / "tmp" / "pdfs" / "fence-drawings-page-1.png"

V10_SHA256 = "90354BD45F60AA0758B3EA00F52C99EECD3F44B1F74B9778770FE70F93312CC7"
OLD_CHECKLIST_SHA256 = "13FF7AFB27C673BBD294352DA666A81CE5574611A61208673B93726D429711CA"
ORIGINAL_SHA256 = "3DFE0C8CB04C77ECBCF5A66BCBCE0DDF119BC08F47CDE967540E8195528D6DB6"
ORIGINAL_LF_SHA256 = "D393EF879744597AFCD4FC1EB2F9ADB10E409A5E07F66B8B6C015646EB345B68"
APPROVED_NORMALIZED_SHA256 = "F69709C37D65C6FAEA4CCB1D0947D0F74831E093A79A589B32D432417F55F207"
APPROVED_REVISION_TITLE = (
    "**V1.0修订版（在V0.9基础上新增造价预期提示与净差签证控制、低温材料分级性能化要求、"
    "开工前置期时限、预付款保函兼作履约担保及20%路径履约保证金、质量保证金分段覆盖至3年"
    "保修期、统一低温设计温度基准）**"
)
APPROVED_EDITS = (
    ("本合同V0.9正文", "本合同V1.0正文", 1),
    ("V0.9附件2技术要求", "V1.0附件2技术要求", 1),
    ("其与V0.9正文", "其与V1.0正文", 2),
    ("不得因V0.9写入耐久性要求", "不得因V1.0写入或延续耐久性要求", 1),
)


def git_main_worktree_root() -> Path:
    result = run(
        ["git", "rev-parse", "--path-format=absolute", "--git-common-dir"],
        cwd=ROOT,
        check=True,
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    return Path(result.stdout.strip()).resolve().parent


MAIN_ORIGINAL = git_main_worktree_root() / "围栏工程" / "_orig_20260714.txt"


def sha256(path: Path) -> str:
    return _sha256(path.read_bytes()).hexdigest().upper()


def read_utf8(path: Path) -> str:
    return path.read_text(encoding="utf-8")


def approved_normalized_text(source: str) -> str:
    text = source.replace(APPROVED_REVISION_TITLE, "**V1.0正式版**")
    for old, new, _expected_count in APPROVED_EDITS:
        text = text.replace(old, new)
    return text


def sha256_lf(path: Path) -> str:
    normalized = read_utf8(path).replace("\r\n", "\n").replace("\r", "\n")
    return _sha256(normalized.encode("utf-8")).hexdigest().upper()


class ContractV10ReleaseTests(unittest.TestCase):
    def assert_single_line_error(self, returncode: int, stderr: str) -> None:
        self.assertNotEqual(returncode, 0)
        self.assertTrue(stderr.startswith("error: "), stderr)
        self.assertEqual(stderr.count("\n"), 1, stderr)

    def test_v10_contract_bytes_are_exact(self) -> None:
        self.assertEqual(sha256(V10), V10_SHA256)

    def test_old_checklist_bytes_are_exact(self) -> None:
        self.assertEqual(sha256(OLD_CHECKLIST), OLD_CHECKLIST_SHA256)

    def test_original_source_is_exact(self) -> None:
        self.assertEqual(sha256(MAIN_ORIGINAL), ORIGINAL_SHA256)
        self.assertEqual(sha256_lf(WORKTREE_ORIGINAL), ORIGINAL_LF_SHA256)

    def test_strict_sha_gate_rejects_changed_bytes(self) -> None:
        with TemporaryDirectory() as temp_dir:
            changed = Path(temp_dir) / V10.name
            changed.write_bytes(V10.read_bytes() + b"\n")
            with self.assertRaises(AssertionError):
                self.assertEqual(sha256(changed), V10_SHA256)

    def test_normalize_contract_text_only_applies_approved_edits(self) -> None:
        source = read_utf8(V10)
        self.assertEqual(source.count(APPROVED_REVISION_TITLE), 1)
        for old, _new, expected_count in APPROVED_EDITS:
            self.assertEqual(source.count(old), expected_count)

        actual = normalize_contract_text(source)
        self.assertEqual(actual, approved_normalized_text(source))
        self.assertEqual(
            _sha256(actual.encode("utf-8")).hexdigest().upper(),
            APPROVED_NORMALIZED_SHA256,
        )

    def test_normalize_contract_text_rejects_duplicate_revision_title(self) -> None:
        source = read_utf8(V10)
        with self.assertRaisesRegex(ValueError, "revision title.*2"):
            normalize_contract_text(f"{source}\n{APPROVED_REVISION_TITLE}\n")

    def test_normalize_contract_text_rejects_appended_historical_quote(self) -> None:
        source = read_utf8(V10)
        with self.assertRaisesRegex(ValueError, "本合同V0.9正文.*2"):
            normalize_contract_text(f"{source}\n> 历史引文：本合同V0.9正文。\n")

    def test_normalize_contract_text_rejects_temperature_residue_variants(self) -> None:
        source = read_utf8(V10)
        for residue in ("-43℃", "−43 ℃", "−43°C"):
            with self.subTest(residue=residue):
                with self.assertRaisesRegex(ValueError, "release residue"):
                    normalize_contract_text(f"{source}\n{residue}\n")

    def test_release_facts_match_approved_values(self) -> None:
        self.assertEqual(
            extract_contract_facts(normalize_contract_text(read_utf8(V10))),
            {
                "base_price": "294,523.16元",
                "length": "888.00米",
                "unit_price": "331.67元/米",
                "advance": "30%保函路径/20%无保函路径",
                "retention": "3%（2%满2年返还、1%满3年返还）",
                "preconstruction": "90日历天",
                "construction": "35日历天",
                "temperature": "−45℃至+43℃",
                "design_life": "25年",
                "warranty": "整体2年；防腐、浸塑层3年",
            },
        )

    def test_normalize_contract_text_requires_revision_title(self) -> None:
        with self.assertRaisesRegex(ValueError, "revision title"):
            normalize_contract_text("合同正文")

    def test_extract_contract_facts_rejects_missing_anchors(self) -> None:
        with self.assertRaisesRegex(ValueError, "base_price"):
            extract_contract_facts("**V1.0正式版**")

    def test_extract_contract_facts_rejects_any_normalized_text_change(self) -> None:
        normalized = normalize_contract_text(read_utf8(V10))
        with self.assertRaisesRegex(ValueError, "normalized text SHA256"):
            extract_contract_facts(f"{normalized}\n<!-- unexpected -->\n")

    def test_extract_contract_facts_rejects_conflicting_fact(self) -> None:
        normalized = normalize_contract_text(read_utf8(V10))
        with self.assertRaisesRegex(ValueError, "normalized text SHA256"):
            extract_contract_facts(f"{normalized}\n> 冲突事实：总工期为36日历天。\n")

    def test_output_validation_rejects_source_same_path(self) -> None:
        with self.assertRaisesRegex(ValueError, "tmp/contract-v10"):
            release.validate_output_path(V10)

    def test_output_validation_rejects_protected_and_outside_paths(self) -> None:
        for output in (
            OLD_CHECKLIST,
            WORKTREE_ORIGINAL,
            DONOT_OVERWRITE,
            DRAWING_PDF,
            DRAWING_PREVIEW,
            CONTRACT_TMP / "do-not-overwrite.svg",
            CONTRACT_TMP.parent / "outside.md",
        ):
            with self.subTest(output=output):
                with self.assertRaisesRegex(ValueError, "tmp/contract-v10"):
                    release.validate_output_path(output)

    def test_cli_rejects_output_outside_contract_tmp_tree(self) -> None:
        with TemporaryDirectory() as temp_dir:
            output = Path(temp_dir) / "normalized.md"
            result = run(
                [
                    executable,
                    str(SCRIPT),
                    "--normalize-only",
                    "--output",
                    str(output),
                ],
                cwd=ROOT,
                capture_output=True,
                text=True,
                encoding="utf-8",
            )
            self.assert_single_line_error(result.returncode, result.stderr)
            self.assertFalse(output.exists())

    def test_cli_success_creates_parent_and_writes_exact_lf_text(self) -> None:
        CONTRACT_TMP.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(dir=CONTRACT_TMP) as temp_dir:
            output = Path(temp_dir) / "nested" / "normalized.md"
            result = run(
                [
                    executable,
                    str(SCRIPT),
                    "--normalize-only",
                    "--output",
                    str(output),
                ],
                cwd=ROOT,
                capture_output=True,
                text=True,
                encoding="utf-8",
            )
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertEqual(result.stderr, "")
            payload = output.read_bytes()
            self.assertNotIn(b"\r\n", payload)
            self.assertEqual(
                payload.decode("utf-8"),
                approved_normalized_text(read_utf8(V10)),
            )

    def test_cli_rejects_changed_source_hash_without_writing(self) -> None:
        CONTRACT_TMP.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(dir=CONTRACT_TMP) as temp_dir:
            temp = Path(temp_dir)
            changed_source = temp / "changed-source.md"
            changed_source.write_bytes(V10.read_bytes() + b"\n")
            output = temp / "normalized.md"
            stderr = StringIO()
            with redirect_stderr(stderr):
                returncode = release.main(
                    ["--normalize-only", "--output", str(output)],
                    source_path=changed_source,
                )
            self.assert_single_line_error(returncode, stderr.getvalue())
            self.assertIn("source SHA256 mismatch", stderr.getvalue())
            self.assertFalse(output.exists())

    def test_cli_calls_full_normalized_fact_gate(self) -> None:
        CONTRACT_TMP.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(dir=CONTRACT_TMP) as temp_dir:
            temp = Path(temp_dir)
            changed_source = temp / "changed-source.md"
            changed_source.write_text(
                f"{read_utf8(V10)}\n> 冲突事实：总工期为36日历天。\n",
                encoding="utf-8",
                newline="\n",
            )
            output = temp / "normalized.md"
            changed_sha = _sha256(changed_source.read_bytes()).hexdigest().upper()
            stderr = StringIO()
            with patch.object(release, "V10_SOURCE_SHA256", changed_sha):
                with redirect_stderr(stderr):
                    returncode = release.main(
                        ["--normalize-only", "--output", str(output)],
                        source_path=changed_source,
                    )
            self.assert_single_line_error(returncode, stderr.getvalue())
            self.assertIn("normalized text SHA256", stderr.getvalue())
            self.assertFalse(output.exists())

    def test_cli_converts_unicode_error_to_single_line_stderr(self) -> None:
        CONTRACT_TMP.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(dir=CONTRACT_TMP) as temp_dir:
            temp = Path(temp_dir)
            invalid_source = temp / "invalid-utf8.md"
            invalid_source.write_bytes(b"\xff")
            output = temp / "normalized.md"
            invalid_sha = _sha256(invalid_source.read_bytes()).hexdigest().upper()
            stderr = StringIO()
            with patch.object(release, "V10_SOURCE_SHA256", invalid_sha):
                with redirect_stderr(stderr):
                    returncode = release.main(
                        ["--normalize-only", "--output", str(output)],
                        source_path=invalid_source,
                    )
            self.assert_single_line_error(returncode, stderr.getvalue())
            self.assertIn("utf-8", stderr.getvalue().lower())
            self.assertFalse(output.exists())

    def test_cli_converts_oserror_to_single_line_stderr(self) -> None:
        CONTRACT_TMP.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(dir=CONTRACT_TMP) as temp_dir:
            temp = Path(temp_dir)
            blocking_file = temp / "blocking-file"
            blocking_file.write_text("not a directory", encoding="utf-8")
            output = blocking_file / "normalized.md"
            stderr = StringIO()
            with redirect_stderr(stderr):
                returncode = release.main(
                    ["--normalize-only", "--output", str(output)]
                )
            self.assert_single_line_error(returncode, stderr.getvalue())
            self.assertFalse(output.exists())

    def test_atomic_replace_failure_preserves_existing_output(self) -> None:
        CONTRACT_TMP.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(dir=CONTRACT_TMP) as temp_dir:
            temp = Path(temp_dir)
            output = temp / "normalized.md"
            output.write_text("existing", encoding="utf-8")
            stderr = StringIO()
            with patch.object(release.os, "replace", side_effect=OSError("replace failed")):
                with redirect_stderr(stderr):
                    returncode = release.main(
                        ["--normalize-only", "--output", str(output)]
                    )
            self.assert_single_line_error(returncode, stderr.getvalue())
            self.assertEqual(output.read_text(encoding="utf-8"), "existing")
            self.assertEqual([path.name for path in temp.iterdir()], [output.name])

    def test_v10_checklist_covers_new_controls(self) -> None:
        text = read_utf8(CHECKLIST_V10)
        for term in (
            "15%",
            "25%",
            "至少两家供应商",
            "关键受力/焊接节点",
            "次要连接及网材构件",
            "−45℃至+43℃",
            "90日历天",
            "30%保函路径",
            "20%无保函路径",
            "3%履约保证金",
            "2%",
            "1%",
        ):
            with self.subTest(term=term):
                self.assertIn(term, text)

    def test_v10_checklist_has_exact_six_stage_structure(self) -> None:
        text = read_utf8(CHECKLIST_V10)
        stages = (
            "## 阶段一　合同签署及申请预付款前",
            "## 阶段二　预付款后至90日前置期届满前",
            "## 阶段三　采购、加工或订货前",
            "## 阶段四　开工及隐蔽施工前",
            "## 阶段五　施工过程及付款节点",
            "## 阶段六　竣工、结算及保修",
        )
        self.assertEqual(
            [line for line in text.splitlines() if line.startswith("## 阶段")],
            list(stages),
        )
        self.assertEqual(
            text.count(
                "| 确认事项 | V1.0要求 | 证据/填写栏 | 甲方本人 | "
                "乙方盖章 | 最迟节点 |"
            ),
            6,
        )

    def test_v10_checklist_preserves_exact_progress_payment_gate(self) -> None:
        text = read_utf8(CHECKLIST_V10)
        exact_gate = (
            "不存在在不适用条件下采用FD-01、未关闭的净差签证或未整改的"
            "重大质量、安全或耐久性问题"
        )
        self.assertIn(exact_gate, text)
        self.assertNotIn("且无约定未关闭问题", text)

    def test_contractor_summary_has_complete_comparison(self) -> None:
        text = read_utf8(SUMMARY_V10)
        self.assertIn("本摘要不替代正式合同", text)
        self.assertIn(
            "| 比较事项 | 原始版本 | V1.0正式版 | 对乙方的实际影响/应对 |",
            text,
        )
        rows = (
            "合同主体",
            "文件体系",
            "工程价款",
            "税票口径",
            "付款路径及担保",
            "质量保证金",
            "工期及前置期",
            "图纸状态",
            "主立柱管长口径",
            "材料低温性能",
            "混凝土耐久性",
            "防腐与检测",
            "结构复核",
            "隐蔽验收",
            "工程变更签证",
            "竣工资料",
            "保修",
            "违约责任",
            "安全责任",
            "争议解决",
        )
        comparison = text.split(
            "## 七、原始版本与V1.0正式版比较", 1
        )[1].split("## 八、签署前核对", 1)[0]
        data_lines = [
            line
            for line in comparison.splitlines()
            if line.startswith("|")
            and not line.startswith("| 比较事项 |")
            and not line.startswith("|---")
        ]
        self.assertEqual(len(data_lines), 20)
        self.assertEqual(
            [line.split("|")[1].strip() for line in data_lines],
            list(rows),
        )
        for line in data_lines:
            with self.subTest(line=line):
                self.assertEqual(len(line.split("|")[1:-1]), 4)

    def test_contractor_summary_locks_facts_and_balanced_exceptions(self) -> None:
        text = read_utf8(SUMMARY_V10)
        conclusion = text.split("## 一、先看结论", 1)[1].split(
            "## 二、乙方分阶段动作", 1
        )[0]
        for term in (
            "294,523.16元",
            "331.67元/米",
            "90日历天",
            "35日历天",
            "−45℃至+43℃",
            "2%",
            "1%",
            "耐久性升级",
            "特殊基础",
            "最终结算价通常高于原报价基准价",
            "不因此产生情势变更或显失公平的抗辩",
            "乙方仍可核验价格",
            "至少两家供应商或市场价格的书面依据",
            "依法解决争议",
        ):
            with self.subTest(term=term):
                self.assertIn(term, conclusion)

        for initial_fact in (
            "30%预付款＋30%材料进场款＋竣工付至97%",
            "3%，在整体1年质保期满后一次性支付",
            "总工期20天",
            "主要规定完工后的现场验收",
            "增项以双方签字签证单确认数量、单价及金额",
        ):
            with self.subTest(initial_fact=initial_fact):
                self.assertIn(initial_fact, text)

        self.assertIn(
            "法律规定或制造商承诺更长期限的，从其规定或承诺",
            text,
        )
