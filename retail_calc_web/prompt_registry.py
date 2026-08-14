from __future__ import annotations

import hashlib
import re
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]

PROMPT_FILES = {
    "我方SPU标签": ROOT / "prompts" / "我方商品SPU标签prompt.md",
    "竞对SPU标签": ROOT / "prompts" / "竞对商品SPU标签prompt.md",
    "SPU商品组标签": ROOT / "prompts" / "SPU商品组标签prompt.md",
    "多竞对活动价": ROOT / "prompts" / "多竞对模式商品组活动价prompt.md",
}


RULE_ID_PATTERNS = {
    "我方SPU标签": re.compile(r"^\|\s*((?:R|G)\d{2})\s*\|"),
    "竞对SPU标签": re.compile(r"^\|\s*(C\d{2})\s*\|"),
    "SPU商品组标签": re.compile(r"^\|\s*(R\d{3})\s*\|"),
    "多竞对活动价": re.compile(r"^\|\s*(R\d{2})\s*\|"),
}


def prompt_manifest() -> list[dict[str, object]]:
    manifest: list[dict[str, object]] = []
    for stage, path in PROMPT_FILES.items():
        if not path.exists():
            raise FileNotFoundError(f"正式 prompt 不存在：{path}")
        content = path.read_bytes()
        manifest.append(
            {
                "阶段": stage,
                "文件名": path.name,
                "绝对路径": str(path),
                "SHA256": hashlib.sha256(content).hexdigest(),
                "行数": len(content.decode("utf-8").splitlines()),
            }
        )
    return manifest


def manifest_by_stage() -> dict[str, dict[str, object]]:
    return {str(row["阶段"]): row for row in prompt_manifest()}


def prompt_rule_ids(stage: str) -> list[str]:
    if stage not in PROMPT_FILES:
        raise KeyError(f"未知 prompt 阶段：{stage}")
    pattern = RULE_ID_PATTERNS[stage]
    rule_ids: list[str] = []
    seen: set[str] = set()
    for line in PROMPT_FILES[stage].read_text(encoding="utf-8").splitlines():
        match = pattern.match(line)
        if not match:
            continue
        rule_id = match.group(1)
        if rule_id not in seen:
            seen.add(rule_id)
            rule_ids.append(rule_id)
    if not rule_ids:
        raise RuntimeError(f"{stage} prompt 未找到机器可核验规则登记表")
    return rule_ids


def verify_rule_contract(stage: str, implemented_rule_ids: list[str]) -> dict[str, object]:
    prompt_ids = prompt_rule_ids(stage)
    prompt_set = set(prompt_ids)
    implemented_set = set(implemented_rule_ids)
    missing = sorted(prompt_set - implemented_set)
    unexpected = sorted(implemented_set - prompt_set)
    return {
        "阶段": stage,
        "prompt规则数": len(prompt_ids),
        "代码规则数": len(implemented_set),
        "缺少代码规则": missing,
        "未登记代码规则": unexpected,
        "状态": "通过" if not missing and not unexpected else "失败",
    }
