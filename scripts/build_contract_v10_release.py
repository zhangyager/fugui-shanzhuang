from __future__ import annotations

import argparse
import os
import re
import sys
from hashlib import sha256
from pathlib import Path
from tempfile import NamedTemporaryFile


ROOT = Path(__file__).resolve().parents[1]
DEFAULT_SOURCE = ROOT / "围栏工程" / "围栏施工合同V1.0.md"
V10_SOURCE_SHA256 = "90354BD45F60AA0758B3EA00F52C99EECD3F44B1F74B9778770FE70F93312CC7"
ALLOWED_OUTPUT_ROOT = (ROOT / "tmp" / "contract-v10").resolve()
PROTECTED_INPUTS = frozenset(
    path.resolve()
    for path in (
        DEFAULT_SOURCE,
        ROOT / "围栏工程" / "转施工版前甲乙双方确认清单.md",
        ROOT / "围栏工程" / "耐久性设计补充要求.md",
        ROOT / "围栏工程" / "_orig_20260714.txt",
    )
)
PROTECTED_DRAWING_ROOTS = (
    (ROOT / "output" / "pdf").resolve(),
    (ROOT / "tmp" / "pdfs").resolve(),
)
PROTECTED_DRAWING_SUFFIXES = frozenset({".jpg", ".jpeg", ".png", ".pdf", ".svg"})

REVISION_TITLE = (
    "**V1.0修订版（在V0.9基础上新增造价预期提示与净差签证控制、低温材料分级性能化要求、"
    "开工前置期时限、预付款保函兼作履约担保及20%路径履约保证金、质量保证金分段覆盖至3年"
    "保修期、统一低温设计温度基准）**"
)
TITLE_PATTERN = re.compile(rf"^{re.escape(REVISION_TITLE)}$", re.MULTILINE)
RELEASE_REPLACEMENTS = (
    ("本合同V0.9正文", "本合同V1.0正文", 1),
    ("V0.9附件2技术要求", "V1.0附件2技术要求", 1),
    ("其与V0.9正文", "其与V1.0正文", 2),
    ("不得因V0.9写入耐久性要求", "不得因V1.0写入或延续耐久性要求", 1),
)
FORBIDDEN_RELEASE_RESIDUE = (
    "本合同V0.9正文",
    "V0.9附件2技术要求",
    "其与V0.9正文",
)
FORBIDDEN_TEMPERATURE_PATTERN = re.compile(r"(?:-|−)\s*43\s*(?:℃|°C)")
APPROVED_NORMALIZED_SHA256 = "F69709C37D65C6FAEA4CCB1D0947D0F74831E093A79A589B32D432417F55F207"

FACT_SPECS = (
    (
        "base_price",
        "294,523.16元",
        ("原报价基准含税总价为人民币 **294,523.16元**",),
    ),
    (
        "length",
        "888.00米",
        ("以暂定围栏长度888.00米为基准",),
    ),
    (
        "unit_price",
        "331.67元/米",
        ("按含税调整单价331.67元/米计算",),
    ),
    (
        "advance",
        "30%保函路径/20%无保函路径",
        (
            "**预付款保函及无保函替代路径**：30%预付款路径下",
            "20%预付款、27%竣工款的无保函替代路径",
        ),
    ),
    (
        "retention",
        "3%（2%满2年返还、1%满3年返还）",
        (
            "**质量保证金3%，分两笔返还，覆盖至防腐浸塑保修期末**",
            "第一笔为结算总价的2%",
            "第二笔为结算总价的1%",
        ),
    ),
    (
        "preconstruction",
        "90日历天",
        ("乙方应在90日历天内",),
    ),
    (
        "construction",
        "35日历天",
        ("总工期暂定为 **35日历天**",),
    ),
    (
        "temperature",
        "−45℃至+43℃",
        ("温差范围为−45℃至+43℃",),
    ),
    (
        "design_life",
        "25年",
        ("围栏主结构设计使用年限目标为25年",),
    ),
    (
        "warranty",
        "整体2年；防腐、浸塑层3年",
        (
            "整体工程质量缺陷责任期和保修期为2年，防腐、浸塑层非人为脱落及非人为锈蚀保修期为3年",
        ),
    ),
)


def normalize_contract_text(source: str) -> str:
    title_matches = TITLE_PATTERN.findall(source)
    if len(title_matches) != 1:
        raise ValueError(
            f"V1.0 revision title expected exactly once, found {len(title_matches)}"
        )
    for old, _new, expected_count in RELEASE_REPLACEMENTS:
        actual_count = source.count(old)
        if actual_count != expected_count:
            raise ValueError(
                f"approved replacement {old!r} expected {expected_count}, "
                f"found {actual_count}"
            )

    text = source.replace(title_matches[0], "**V1.0正式版**", 1)
    for old, new, _expected_count in RELEASE_REPLACEMENTS:
        text = text.replace(old, new)
    residue = [item for item in FORBIDDEN_RELEASE_RESIDUE if item in text]
    temperature_residue = FORBIDDEN_TEMPERATURE_PATTERN.search(text)
    if temperature_residue:
        residue.append(temperature_residue.group(0))
    if residue:
        raise ValueError(f"release residue: {residue}")
    return text


def extract_contract_facts(text: str) -> dict[str, str]:
    facts: dict[str, str] = {}
    for key, value, anchors in FACT_SPECS:
        for anchor in anchors:
            count = text.count(anchor)
            if count != 1:
                raise ValueError(
                    f"{key} anchor expected exactly once, found {count}: {anchor}"
                )
        facts[key] = value
    actual_sha256 = sha256(text.encode("utf-8")).hexdigest().upper()
    if actual_sha256 != APPROVED_NORMALIZED_SHA256:
        raise ValueError(
            "normalized text SHA256 mismatch: "
            f"expected {APPROVED_NORMALIZED_SHA256}, got {actual_sha256}"
        )
    return facts


def _is_within(path: Path, parent: Path) -> bool:
    return path == parent or parent in path.parents


def validate_output_path(output_path: Path) -> Path:
    resolved = output_path.resolve()
    protected = (
        resolved in PROTECTED_INPUTS
        or resolved.suffix.lower() in PROTECTED_DRAWING_SUFFIXES
        or any(
            _is_within(resolved, drawing_root)
            for drawing_root in PROTECTED_DRAWING_ROOTS
        )
    )
    allowed = resolved != ALLOWED_OUTPUT_ROOT and _is_within(
        resolved, ALLOWED_OUTPUT_ROOT
    )
    if protected or not allowed:
        raise ValueError(
            "output must resolve inside workspace tmp/contract-v10/ "
            "and must not target protected inputs or drawings"
        )
    return resolved


def _read_verified_source(source_path: Path) -> str:
    source_bytes = source_path.read_bytes()
    actual_sha256 = sha256(source_bytes).hexdigest().upper()
    if actual_sha256 != V10_SOURCE_SHA256:
        raise ValueError(
            "V1.0 source SHA256 mismatch: "
            f"expected {V10_SOURCE_SHA256}, got {actual_sha256}"
        )
    source = source_bytes.decode("utf-8")
    return source.replace("\r\n", "\n").replace("\r", "\n")


def _atomic_write_lf(output_path: Path, text: str) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temp_path: Path | None = None
    try:
        with NamedTemporaryFile(
            mode="w",
            encoding="utf-8",
            newline="\n",
            dir=output_path.parent,
            prefix=f".{output_path.name}.",
            suffix=".tmp",
            delete=False,
        ) as temp_file:
            temp_path = Path(temp_file.name)
            temp_file.write(text)
        os.replace(temp_path, output_path)
        temp_path = None
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)


def build_normalized_release(source_path: Path, output_path: Path) -> dict[str, str]:
    resolved_output = validate_output_path(output_path)
    source = _read_verified_source(source_path)
    normalized = normalize_contract_text(source)
    facts = extract_contract_facts(normalized)
    _atomic_write_lf(resolved_output, normalized)
    return facts


def _single_line_error(error: BaseException) -> str:
    message = " ".join(str(error).splitlines()).strip()
    return message or type(error).__name__


def main(
    argv: list[str] | None = None,
    *,
    source_path: Path | None = None,
) -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--normalize-only", action="store_true")
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args(argv)
    try:
        if not args.normalize_only:
            raise ValueError("--normalize-only is required")
        build_normalized_release(source_path or DEFAULT_SOURCE, args.output)
    except (OSError, UnicodeError, ValueError) as error:
        print(f"error: {_single_line_error(error)}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
