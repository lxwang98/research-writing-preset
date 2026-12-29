#!/usr/bin/env python3
"""Merge the audited thesis-format records into the bundled lookup skill.

The raw records live in research/thesis-raw and keep their source evidence.
This script only merges, validates, and presents them; it never fills in a
missing requirement.  Run from any directory:

    python tools/build-thesis-format-library.py
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from collections import Counter
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "research" / "thesis-raw"
SKILL = ROOT / "presets" / "research-writing" / "skills" / "thesis-format-cn"
OUT_DATA = SKILL / "references" / "china-doctoral-formats.json"
OUT_INDEX = SKILL / "references" / "INDEX.md"

REQUIREMENT_KEYS = (
    "paper_and_margins",
    "body_typography",
    "headings",
    "front_parts",
    "abstract_keywords",
    "toc_and_pagination",
    "figures_tables",
    "equations_units",
    "citations_references",
    "printing_submission",
    "other",
)
STATUS_ORDER = (
    "official-current",
    "official-historical",
    "official-page-only",
    "not-publicly-verified",
)
STATUS_LABEL = {
    "official-current": "官方现行版已核实",
    "official-historical": "仅核实官方历史版",
    "official-page-only": "仅核实官方入口，未读规范正文",
    "not-publicly-verified": "未核实到公开官方规范",
}
STATUS_NOTE = {
    "official-current": "找到官方现行规范并读取正文；写作时仍须确认学院当年的补充要求。",
    "official-historical": "官方旧版正文可参考；必须向学校确认当前是否仍适用，不得把它当作已确认的最新规定。",
    "official-page-only": "只有官方入口或通知；未核实字段不得当作学校规则，须向研究生院/学院索取现行规范。",
    "not-publicly-verified": "本次未核实到该校公开官方规范；数据库只覆盖名单，不包含可据此套用的格式要求。",
}


def read_json(path: Path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def clean(value) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip()


def md_cell(value) -> str:
    return clean(value).replace("|", "\\|").replace("\n", " ")


def nonempty_requirement_count(record: dict) -> int:
    return sum(
        1 for key in REQUIREMENT_KEYS if isinstance(record.get("requirements", {}).get(key), str) and record["requirements"][key].strip()
    )


def validate(records: list[dict], roster: list[dict], warnings: list[str]) -> None:
    errors: list[str] = []
    expected = {item["name"] for item in roster}
    seen: Counter = Counter()
    for record in records:
        name = record.get("name")
        seen[name] += 1
        if name not in expected:
            errors.append(f"unknown school name: {name!r}")
        status = record.get("verification")
        if status not in STATUS_ORDER:
            errors.append(f"{name}: invalid verification {status!r}")
        reqs = record.get("requirements")
        if not isinstance(reqs, dict) or list(reqs.keys()) != list(REQUIREMENT_KEYS):
            errors.append(f"{name}: requirements keys/order invalid: {list(reqs or [])}")
        else:
            for key in REQUIREMENT_KEYS:
                if reqs[key] is not None and not isinstance(reqs[key], str):
                    errors.append(f"{name}: {key} must be string or null")
        sources = record.get("sources")
        if not isinstance(sources, list):
            errors.append(f"{name}: sources must be a list")
            continue
        if status in ("official-current", "official-historical") and not sources:
            errors.append(f"{name}: verified status requires source evidence")
        for i, source in enumerate(sources):
            if not isinstance(source, dict) or not clean(source.get("url")):
                errors.append(f"{name}: source {i} has no URL")
            elif not re.match(r"^https?://", source["url"]):
                errors.append(f"{name}: source {i} URL is not http(s)")
            if isinstance(source, dict) and not clean(source.get("evidence")):
                warnings.append(f"{name}: source {i} has no evidence note")
    duplicates = sorted(name for name, count in seen.items() if count > 1)
    if duplicates:
        errors.append(f"duplicate school records: {duplicates}")
    missing = sorted(expected - set(seen))
    if missing:
        errors.append(f"missing schools ({len(missing)}): {missing}")
    for record in records:
        status = record.get("verification")
        n = nonempty_requirement_count(record)
        if status == "not-publicly-verified" and n:
            warnings.append(f"{record['name']}: not-publicly-verified but has {n} non-empty requirement fields")
        if status == "official-page-only" and n == 0:
            warnings.append(f"{record['name']}: official-page-only has no readable numeric requirement (acceptable)")
        if status in ("official-current", "official-historical") and n == 0:
            errors.append(f"{record['name']}: {status} record has no requirements")
    if errors:
        raise SystemExit("Validation failed:\n- " + "\n- ".join(errors))


def build() -> tuple[dict, list[str]]:
    roster = read_json(RAW / "roster-draft.json")
    roster_by_name = {item["name"]: item for item in roster}
    by_name: dict[str, dict] = {}
    warnings: list[str] = []
    for path in sorted(RAW.glob("batch-*.json")):
        batch = read_json(path)
        if not isinstance(batch, list):
            raise SystemExit(f"{path.name}: expected JSON array")
        for record in batch:
            name = record.get("name")
            if name in by_name:
                raise SystemExit(f"duplicate school record in {path.name}: {name!r}")
            by_name[name] = record
    records = []
    for item in roster:
        record = by_name.get(item["name"])
        if record is None:
            continue
        row = dict(record)
        row["id"] = item["id"]
        row["tier"] = item["tier"]
        row["branch"] = item["branch"]
        records.append(row)
    validate(records, roster, warnings)
    counts = Counter(record["verification"] for record in records)
    any_fields = sum(nonempty_requirement_count(record) > 0 for record in records)
    full_fields = sum(nonempty_requirement_count(record) == len(REQUIREMENT_KEYS) for record in records)
    snapshot = max((clean(record.get("verified_at")) for record in records), default="")
    payload = {
        "schema": "dsh.research-writing.thesis-format-cn/1",
        "snapshotDate": snapshot,
        "schoolCount": len(records),
        "statusCounts": {key: counts.get(key, 0) for key in STATUS_ORDER},
        "schoolsWithAnyVerifiedRequirement": any_fields,
        "schoolsWithAllRequirementFields": full_fields,
        "important": "仅汇总公开可核实的校级官方材料；不是学校官方模板。历史版、仅入口和未核实的状态不能当作现行规定；学院/当年通知优先。",
        "records": records,
    }
    return payload, warnings


def source_label(record: dict) -> str:
    sources = record.get("sources") or []
    for source in sources:
        title = clean(source.get("title")) or "官方来源"
        url = clean(source.get("url"))
        title = title.replace("[", "\\[").replace("]", "\\]")
        if url:
            return f"[{md_cell(title)}]({url})"
    return "—"


def render_index(payload: dict) -> str:
    counts = payload["statusCounts"]
    records = payload["records"]
    lines = [
        "# 985 / 211 高校博士论文格式索引",
        "",
        f"数据快照：{payload['snapshotDate']}；名单口径：{payload['schoolCount']} 所。",
        "",
        "> **证据边界**：这是按公开官方材料整理的辅助数据库，不是学校发布的模板，也不保证学校此后没有更新。",
        "> 生成正式论文前，必须核对学校研究生院和所在学院当年的最新模板、通知与补充规定。",
        "",
        "## 覆盖与核验状态",
        "",
        "| 状态 | 数量 | 含义和各状态的使用边界 |",
        "|---|---:|---|",
    ]
    for key in STATUS_ORDER:
        lines.append(f"| {STATUS_LABEL[key]} | {counts[key]} | {STATUS_NOTE[key]} |")
    lines += [
        "",
        f"- 至少有一条可读格式要求的学校：**{payload['schoolsWithAnyVerifiedRequirement']} / {payload['schoolCount']}**。",
        f"- 11 个字段均有内容的学校：**{payload['schoolsWithAllRequirementFields']} / {payload['schoolCount']}**。",
        "- “仅核实官方入口”可能附带从官方通知读到的流程事项；未核实字段仍为 `null`，不得据此编造字体、页边距等数字。",
        "- 这是“985/211 高校”官方名单口径：教育部 2005/2006 名单 112 所，另按通常 116 所口径把中国石油大学、中国地质大学、华北电力大学等跨地办学单位分别列入；详见研究目录中的名单说明。",
        "",
        "## 全部学校",
        "",
        "| 编号 | 学校 | 层次 | 核验状态 | 非空要求字段 | 首选官方来源 |",
        "|---|---|---|---|---:|---|",
    ]
    for record in records:
        tier = "/".join(record.get("tier", []))
        lines.append(
            "| {id} | {name} | {tier} | {status} | {count}/{total} | {source} |".format(
                id=record["id"],
                name=md_cell(record["name"]),
                tier=tier,
                status=STATUS_LABEL[record["verification"]],
                count=nonempty_requirement_count(record),
                total=len(REQUIREMENT_KEYS),
                source=source_label(record),
            )
        )
    lines += [
        "",
        "## 写作前最小的核对流程",
        "",
        "1. 确认学校、学位层次（博士/学术型或专业型）以及适用年份。",
        "2. 用 `scripts/thesis_format.py --school <校名>` 查询；先看“核验状态”“scope”“gaps”。",
        "3. 现行版已核实：可整理校级要求，并另外确认学院补充规定。历史版：只能作为线索并提醒核对最新版。仅入口/未核实：不得输出学校专属硬性规格，先请用户提供最新官方模板。",
        "4. 生成或检查 DOCX 后，按已核实字段逐项回查官方来源；校级通用模板不能覆盖学院对封面、摘要字数、参考文献或提交份数的特别规定。",
        "",
    ]
    return "\n".join(lines)


def main() -> int:
    parser = argparse.ArgumentParser(description="构建并验证博士论文格式数据库")
    parser.add_argument("--check-only", action="store_true", help="只验证，不写入产物")
    args = parser.parse_args()
    payload, warnings = build()
    for warning in warnings:
        print("WARNING:", warning)
    if not args.check_only:
        OUT_DATA.parent.mkdir(parents=True, exist_ok=True)
        OUT_DATA.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        OUT_INDEX.write_text(render_index(payload), encoding="utf-8")
        print(f"Wrote {OUT_DATA.relative_to(ROOT)} and {OUT_INDEX.relative_to(ROOT)}")
    counts = payload["statusCounts"]
    print(f"Validated {payload['schoolCount']} schools; statuses={counts}")
    print(f"Any readable requirement: {payload['schoolsWithAnyVerifiedRequirement']}; all 11 fields: {payload['schoolsWithAllRequirementFields']}")
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())
