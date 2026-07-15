import unittest
from hashlib import sha256 as _sha256
from pathlib import Path
from subprocess import run
from tempfile import TemporaryDirectory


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
