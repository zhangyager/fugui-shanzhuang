from __future__ import annotations

import argparse
import re
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
DEFAULT_SOURCE = ROOT / "围栏工程" / "围栏施工合同V1.0.md"

TITLE_PATTERN = re.compile(r"^\*\*V1\.0修订版（.*）\*\*$", re.MULTILINE)
RELEASE_REPLACEMENTS = (
    ("本合同V0.9正文", "本合同V1.0正文"),
    ("V0.9附件2技术要求", "V1.0附件2技术要求"),
    ("其与V0.9正文", "其与V1.0正文"),
    ("不得因V0.9写入耐久性要求", "不得因V1.0写入或延续耐久性要求"),
)
FORBIDDEN_RELEASE_RESIDUE = (
    "本合同V0.9正文",
    "V0.9附件2技术要求",
    "其与V0.9正文",
    "−43℃",
)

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
    text, count = TITLE_PATTERN.subn("**V1.0正式版**", source, count=1)
    if count != 1:
        raise ValueError("V1.0 revision title not found exactly once")
    for old, new in RELEASE_REPLACEMENTS:
        text = text.replace(old, new)
    residue = [item for item in FORBIDDEN_RELEASE_RESIDUE if item in text]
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
    return facts


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--normalize-only", action="store_true")
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    if not args.normalize_only:
        parser.error("--normalize-only is required")

    normalized = normalize_contract_text(DEFAULT_SOURCE.read_text(encoding="utf-8"))
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(normalized, encoding="utf-8", newline="\n")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
