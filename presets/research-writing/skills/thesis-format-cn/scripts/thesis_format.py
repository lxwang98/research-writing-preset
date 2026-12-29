#!/usr/bin/env python3
"""Query the bundled 985/211 Chinese doctoral thesis format evidence base.

This script reads only the curated JSON shipped next to it.  It deliberately
prints the verification status, scope, gaps and official sources with every
answer so that a missing or outdated requirement is never presented as fact.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import unicodedata
from pathlib import Path


DATA = Path(__file__).resolve().parents[1] / "references" / "china-doctoral-formats.json"
LABELS = {
    "paper_and_margins": "纸张、页边距与页眉页脚",
    "body_typography": "正文字体字号与行距段落",
    "headings": "章节目标题层级",
    "front_parts": "前置部分、摘要与页面顺序",
    "abstract_keywords": "中英文摘要与关键词",
    "toc_and_pagination": "目录、页码与分页",
    "figures_tables": "插图、表格与题注",
    "equations_units": "公式、符号与量纲单位",
    "citations_references": "引文、参考文献与附录",
    "printing_submission": "打印、装订与提交",
    "other": "其他硬性要求",
}
STATUS_LABEL = {
    "official-current": "官方现行版已核实",
    "official-historical": "仅核实官方历史版",
    "official-page-only": "仅核实官方入口，未读规范正文",
    "not-publicly-verified": "未核实到公开官方规范",
}
STATUS_ORDER = tuple(STATUS_LABEL)
WARNING = {
    "official-historical": "这是官方旧版线索，不是已确认的最新版；正式套用前必须向学校/学院核对现行版本。",
    "official-page-only": "只核实到官方入口（或部分官方通知）。标为未核实的字段不能当作该校规则；请先索取现行研究生手册/模板。",
    "not-publicly-verified": "本次没有核实到该校公开官方格式正文；本条只覆盖名单，不含可套用的格式要求，请勿根据其他学校补造。",
}


def canon(text: str) -> str:
    text = unicodedata.normalize("NFKC", str(text or "")).casefold()
    return re.sub(r"[\s\-—–_·.()（）\[\]【】]", "", text)


def load():
    try:
        return json.loads(DATA.read_text(encoding="utf-8"))
    except FileNotFoundError:
        raise SystemExit(f"找不到数据库文件：{DATA}")


def n_counts(payload):
    return payload.get("statusCounts", {})


def find(query, payload):
    q = canon(query)
    if not q:
        return []
    records = payload["records"]
    # Check official names and aliases first. This avoids a short alias or
    # substring such as “北大” accidentally matching “东北大学”.
    exact = []
    for record in records:
        names = [record["name"], *(record.get("aliases") or [])]
        if any(canon(name) == q for name in names):
            exact.append(record)
    if exact:
        return exact
    return [record for record in records if q in canon(record["name"]) or canon(record["name"]) in q]


def status_heading(record):
    return STATUS_LABEL.get(record["verification"], record["verification"])


def coverage_summary(payload):
    counts = payload.get("statusCounts") or {}
    print(f"中国 985/211 高校博士论文格式库 — 快照 {payload.get('snapshotDate', '?')}；{payload['schoolCount']} 所")
    for key in STATUS_ORDER:
        print(f"  {counts.get(key, 0):3d}  {STATUS_LABEL[key]}（{key}）")
    print(f"有至少一条可读格式要求：{payload.get('schoolsWithAnyVerifiedRequirement', 0)}/{payload['schoolCount']}")
    print(f"11 个字段全部有内容：{payload.get('schoolsWithAllRequirementFields', 0)}/{payload['schoolCount']}")
    print("证据边界：公开官方材料辅助数据库，不是学校官方模板；使用前核对研究生院与学院当年最新通知。")


def list_records(rows, as_json):
    if as_json:
        print(json.dumps(rows, ensure_ascii=False, indent=2))
        return
    if not rows:
        print("没有符合条件的学校。")
        return
    for record in rows:
        n = sum(1 for v in record["requirements"].values() if isinstance(v, str) and v.strip())
        print(f"{record['id']}  {record['name']}  [{'/'.join(record['tier'])}]  {status_heading(record)}  已核实 {n}/11 字段")
    print("\n查询某校完整条款：python scripts/thesis_format.py --school <校名或别名>")


def print_markdown(record, payload):
    print(f"# {record['name']}｜博士论文写作格式")
    print(f"\n编号：{record['id']}　层次：{'/'.join(record['tier'])}　名单分支：{'是' if record.get('branch') else '否'}")
    print(f"核验状态：**{status_heading(record)}**（{record['verification']}）　快照：{payload.get('snapshotDate')}　该条核实日期：{record.get('verified_at')}")
    if record["verification"] in WARNING:
        print(f"\n> **注意：{WARNING[record['verification']]}**")
    print(f"\n**适用范围**：{record.get('scope') or '未注明'}\n")
    print("## 格式要求（学校官方要求优先）\n")
    nonempty = 0
    for key, label in LABELS.items():
        value = record["requirements"].get(key)
        if isinstance(value, str) and value.strip():
            nonempty += 1
            compact = re.sub(r"\s+", " ", value).strip()
            print(f"- **{label}**：{compact}")
        else:
            print(f"- **{label}**：—（未核实）")
    print(f"\n字段覆盖：{nonempty}/{len(LABELS)}。未核实 = 本次没有可确认的官方依据，不等于学校没有要求。")
    overrides = record.get("college_overrides") or []
    if overrides:
        print("\n## 学院/特别说明\n")
        for item in overrides:
            if isinstance(item, str):
                print(f"- {item}")
            else:
                print("- " + json.dumps(item, ensure_ascii=False))
    notes = (record.get("notes") or "").strip()
    if notes:
        print(f"\n## 核验备注\n\n{notes}")
    gaps = record.get("gaps") or []
    if gaps:
        print("\n## 缺口与须确认事项\n")
        for gap in gaps:
            print(f"- {gap}")
    print("\n## 官方来源与证据\n")
    sources = record.get("sources") or []
    if not sources:
        print("- 本次未取得可列出的官方正文来源。")
    for i, source in enumerate(sources, 1):
        title = (source.get("title") or "官方来源").strip()
        url = (source.get("url") or "").strip()
        print(f"{i}. [{title}]({url})")
        meta = "；".join(
            f"{label}：{source[key]}"
            for label, key in (("发布机构", "publisher"), ("日期", "date"), ("类型", "kind"), ("访问日期", "accessed"))
            if source.get(key)
        )
        if meta:
            print(f"   - {meta}")
        if source.get("evidence"):
            print(f"   - 证据摘记：{source['evidence']}")
    print("\n---\n核验日期与链接见上。生成后请向研究生院和所在学院核对当年最新模板；官方文件之间有冲突时，以更新的正式文件或学院书面答复为准。")


def main(argv=None):
    parser = argparse.ArgumentParser(description="查询中国 985/211 高校博士论文写作格式的官方证据库")
    parser.add_argument("--school", "-s", help="学校全名、校名一部分、官方中文/英文别名，例如 清华、PKU")
    parser.add_argument("--list", action="store_true", help="列出学校及核验状态")
    parser.add_argument("--coverage", action="store_true", help="打印覆盖与核验统计")
    parser.add_argument("--tier", choices=("985", "211"), help="配合 --list，按层次筛选")
    parser.add_argument("--status", choices=STATUS_ORDER, help="配合 --list，按核验状态筛选")
    parser.add_argument("--json", action="store_true", help="输出机器可读 JSON")
    args = parser.parse_args(argv)
    payload = load()
    records = payload["records"]
    if args.list:
        rows = records
        if args.tier:
            rows = [r for r in rows if args.tier in r["tier"]]
        if args.status:
            rows = [r for r in rows if r["verification"] == args.status]
        list_records(rows, args.json)
        return 0
    if args.coverage or not args.school:
        coverage_summary(payload)
        if not args.school:
            print("\n用法：--school 清华大学；或 --list；或 --school 复旦 --json。以本 SKILL.md 所在目录运行 scripts/thesis_format.py。")
        return 0
    matches = find(args.school, payload)
    if not matches:
        print(f"未在 {payload['schoolCount']} 所高校名单中找到：{args.school}", file=sys.stderr)
        print("可用 --list 查看名单。若校名含多校区，请用全称（如 中国石油大学（北京））。", file=sys.stderr)
        return 1
    if len(matches) > 1:
        print(f"“{args.school}”匹配到 {len(matches)} 所，请用完整校名：", file=sys.stderr)
        for record in matches:
            print(f"  {record['id']} {record['name']} — {status_heading(record)}", file=sys.stderr)
        return 2
    if args.json:
        print(json.dumps(matches[0], ensure_ascii=False, indent=2))
    else:
        print_markdown(matches[0], payload)
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except AttributeError:
        pass
    raise SystemExit(main())
