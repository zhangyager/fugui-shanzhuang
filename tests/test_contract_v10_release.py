import unittest
from hashlib import sha256 as _sha256
from pathlib import Path
from subprocess import run
from tempfile import TemporaryDirectory

from scripts.build_contract_v10_release import (
    extract_contract_facts,
    normalize_contract_text,
)


ROOT = Path(__file__).resolve().parents[1]
V10 = ROOT / "围栏工程" / "围栏施工合同V1.0.md"
OLD_CHECKLIST = ROOT / "围栏工程" / "转施工版前甲乙双方确认清单.md"
WORKTREE_ORIGINAL = ROOT / "围栏工程" / "_orig_20260714.txt"

V10_SHA256 = "90354BD45F60AA0758B3EA00F52C99EECD3F44B1F74B9778770FE70F93312CC7"
OLD_CHECKLIST_SHA256 = "13FF7AFB27C673BBD294352DA666A81CE5574611A61208673B93726D429711CA"
ORIGINAL_SHA256 = "3DFE0C8CB04C77ECBCF5A66BCBCE0DDF119BC08F47CDE967540E8195528D6DB6"
ORIGINAL_LF_SHA256 = "D393EF879744597AFCD4FC1EB2F9ADB10E409A5E07F66B8B6C015646EB345B68"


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


def sha256_lf(path: Path) -> str:
    normalized = read_utf8(path).replace("\r\n", "\n").replace("\r", "\n")
    return _sha256(normalized.encode("utf-8")).hexdigest().upper()


class ContractV10ReleaseTests(unittest.TestCase):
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
        actual = normalize_contract_text(read_utf8(V10))
        self.assertIn("**V1.0正式版**", actual)
        for residue in ("本合同V0.9正文", "V0.9附件2技术要求", "其与V0.9正文", "−43℃"):
            self.assertNotIn(residue, actual)
        for required in (
            "本合同V1.0正文",
            "V1.0附件2技术要求",
            "其与V1.0正文",
            "−45℃至+43℃",
        ):
            self.assertIn(required, actual)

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
