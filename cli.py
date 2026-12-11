"""命令列工具（給 Claude Code skill 使用）。

prepare  ：解析 Word／Excel／範例，跑規則檢查，輸出給 Claude 讀的檢查包與規則結果
annotate ：把問題清單（JSON）寫成 Word 註解，輸出標註版 .docx 與 CSV
"""
from __future__ import annotations

import argparse
import csv
import json
import sys
from dataclasses import asdict
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

from checker.annotate import annotate  # noqa: E402
from checker.docx_parser import blocks_to_prompt_text, parse_docx  # noqa: E402
from checker.excel_parser import excel_to_text  # noqa: E402
from checker.llm import SYSTEM  # noqa: E402
from checker.rules import Issue, run_all  # noqa: E402

SEV = {"高": 0, "中": 1, "低": 2}


def cmd_prepare(a):
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    _, blocks = parse_docx(a.doc)
    examples = [parse_docx(p)[1] for p in a.example]
    rule_issues = run_all(blocks, examples)

    parts = ["# 待檢查文件（[P#] 段落、[T#] 表格）", blocks_to_prompt_text(blocks)]
    for p in a.excel:
        with open(p, "rb") as f:
            parts += [f"# 附件 Excel：{Path(p).name}", excel_to_text(f, Path(p).name)]
    for p, eb in zip(a.example, examples):
        parts += [f"# 過去範例：{Path(p).name}", blocks_to_prompt_text(eb)]

    (out / "check_pack.md").write_text("\n\n".join(parts), encoding="utf-8")
    (out / "rule_issues.json").write_text(
        json.dumps([asdict(i) for i in rule_issues], ensure_ascii=False, indent=1), encoding="utf-8")
    (out / "check_instructions.md").write_text(SYSTEM, encoding="utf-8")
    n_chars = sum(len(x) for x in parts)
    print(json.dumps({"check_pack": str(out / "check_pack.md"), "rule_issues": str(out / "rule_issues.json"),
                      "instructions": str(out / "check_instructions.md"),
                      "rule_issue_count": len(rule_issues), "pack_chars": n_chars}, ensure_ascii=False))


def cmd_annotate(a):
    issues: list[Issue] = []
    for p in a.issues:
        for d in json.loads(Path(p).read_text(encoding="utf-8")):
            d.setdefault("evidence", "")
            d.setdefault("source", "Claude")
            issues.append(Issue(**{k: d.get(k, "") for k in Issue.__dataclass_fields__}))
    issues.sort(key=lambda i: (SEV.get(i.severity, 9), i.location))
    doc, blocks = parse_docx(a.doc)
    data, not_placed = annotate(doc, blocks, issues)
    stem = Path(a.doc).stem
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    docx_path = out / f"{stem}_檢查標註.docx"
    csv_path = out / f"{stem}_問題清單.csv"
    docx_path.write_bytes(data)
    with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["嚴重度", "位置", "類別", "來源", "原文片段", "問題", "建議", "依據"])
        for i in issues:
            w.writerow([i.severity, i.location, i.category, i.source, i.quote, i.problem, i.suggestion, i.evidence])
    print(json.dumps({"annotated_docx": str(docx_path), "csv": str(csv_path), "total": len(issues),
                      "high": sum(i.severity == "高" for i in issues),
                      "not_placed": len(not_placed)}, ensure_ascii=False))


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("prepare")
    p.add_argument("--doc", required=True)
    p.add_argument("--excel", nargs="*", default=[])
    p.add_argument("--example", nargs="*", default=[])
    p.add_argument("--out", required=True)
    p.set_defaults(fn=cmd_prepare)
    p = sub.add_parser("annotate")
    p.add_argument("--doc", required=True)
    p.add_argument("--issues", nargs="+", required=True, help="一或多個 JSON 檔（規則結果、Claude 結果）")
    p.add_argument("--out", required=True)
    p.set_defaults(fn=cmd_annotate)
    a = ap.parse_args()
    a.fn(a)


if __name__ == "__main__":
    main()
