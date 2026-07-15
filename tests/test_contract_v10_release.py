import unittest
from hashlib import sha256 as _sha256
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
V10 = ROOT / "围栏工程" / "围栏施工合同V1.0.md"
OLD_CHECKLIST = ROOT / "围栏工程" / "转施工版前甲乙双方确认清单.md"
ORIGINAL = ROOT / "围栏工程" / "_orig_20260714.txt"


def sha256(path: Path) -> str:
    return _sha256(path.read_bytes()).hexdigest().upper()


def read_utf8(path: Path) -> str:
    return path.read_text(encoding="utf-8")


def sha256_lf(path: Path) -> str:
    normalized = read_utf8(path).replace("\r\n", "\n").replace("\r", "\n")
    return _sha256(normalized.encode("utf-8")).hexdigest().upper()


class ContractV10ReleaseTests(unittest.TestCase):
    def test_protected_inputs_are_exact(self) -> None:
        assert sha256(V10) == "90354BD45F60AA0758B3EA00F52C99EECD3F44B1F74B9778770FE70F93312CC7"
        assert sha256(OLD_CHECKLIST) == "13FF7AFB27C673BBD294352DA666A81CE5574611A61208673B93726D429711CA"
        # The controller separately verifies the original mixed-newline bytes as
        # 3DFE0C8CB04C77ECBCF5A66BCBCE0DDF119BC08F47CDE967540E8195528D6DB6.
        assert sha256_lf(ORIGINAL) == "D393EF879744597AFCD4FC1EB2F9ADB10E409A5E07F66B8B6C015646EB345B68"
