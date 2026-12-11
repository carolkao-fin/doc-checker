"""不需呼叫 Claude 的規則檢查：圖表編號、引用、資料來源、標點、與範例格式比對。"""
from __future__ import annotations

import re
from collections import Counter, defaultdict
from dataclasses import dataclass

from .docx_parser import Block

FW = str.maketrans("０１２３４５６７８９－–—．", "0123456789---.")
NUM = r"[0-9０-９]+(?:\s*[-－–—.．]\s*[0-9０-９]+)*"
CAPTION_RE = re.compile(rf"^\s*(表|圖)\s*({NUM})")
REF_RE = re.compile(rf"(表|圖)\s*({NUM})")
HALF_PUNCT_RE = re.compile(r"[一-鿿][,;:?!](?!\d)|[,;:?!]\s*[一-鿿]")


@dataclass
class Issue:
    location: str
    category: str
    severity: str   # 高 / 中 / 低
    quote: str
    problem: str
    suggestion: str
    evidence: str = ""
    source: str = "規則"


def _norm(num: str) -> str:
    return re.sub(r"\s+", "", num.translate(FW))


def _key(num: str) -> tuple:
    return tuple(int(x) for x in re.split(r"[-.]", num) if x.isdigit())


def check_captions(blocks: list[Block]) -> list[Issue]:
    issues: list[Issue] = []
    captions: dict[str, dict[str, str]] = {"表": {}, "圖": {}}  # 編號 -> 段落ID
    refs: list[tuple[str, str, Block]] = []

    for i, b in enumerate(blocks):
        if b.kind != "p" or not b.text.strip():
            continue
        m = CAPTION_RE.match(b.text)
        is_caption = bool(m) and len(b.text.strip()) < 80
        if is_caption:
            kind, num = m.group(1), _norm(m.group(2))
            if num in captions[kind]:
                issues.append(Issue(b.id, "圖表編號", "高", b.text.strip()[:40],
                                    f"{kind}{num} 編號重複（另見 {captions[kind][num]}）",
                                    "重新檢查編號順序"))
            captions[kind][num] = b.id
            if kind == "表":
                nxt = next((x for x in blocks[i + 1:] if x.kind == "t" or x.text.strip()), None)
                if nxt is None or nxt.kind != "t":
                    issues.append(Issue(b.id, "圖表配置", "中", b.text.strip()[:40],
                                        "表標題下方緊接的不是表格", "確認表標題位置（表標題應置於表格上方）"))
        for rm in REF_RE.finditer(b.text):
            if is_caption and rm.start() == m.start(1):
                continue
            refs.append((rm.group(1), _norm(rm.group(2)), b))

    # 編號連續性：同一前綴（如 3-）下序號應連續
    for kind, nums in captions.items():
        groups = defaultdict(list)
        for n in nums:
            k = _key(n)
            if k:
                groups[k[:-1]].append(k[-1])
        for prefix, seq in groups.items():
            seq_sorted = sorted(seq)
            expected = list(range(seq_sorted[0], seq_sorted[0] + len(seq_sorted)))
            if seq_sorted != expected or seq_sorted[0] != 1:
                p = "-".join(map(str, prefix))
                label = f"{kind}{p + '-' if p else ''}"
                missing = sorted(set(range(1, max(seq_sorted) + 1)) - set(seq_sorted))
                if missing:
                    issues.append(Issue("全文", "圖表編號", "中", "",
                                        f"{label}系列編號不連續，缺少：" + "、".join(f"{label}{x}" for x in missing),
                                        "檢查是否漏表或編號誤植"))

    # 內文引用找不到對應標題
    for kind, num, b in refs:
        if num not in captions[kind]:
            issues.append(Issue(b.id, "圖表引用", "高", f"{kind}{num}",
                                f"內文引用「{kind}{num}」，但文件中找不到此{kind}標題",
                                f"確認編號；現有{kind}號：" + ("、".join(sorted(captions[kind], key=_key)) or "無")))
    referenced = {(k, n) for k, n, _ in refs}
    for kind, nums in captions.items():
        for num, pid in nums.items():
            if (kind, num) not in referenced:
                issues.append(Issue(pid, "圖表引用", "低", f"{kind}{num}",
                                    f"{kind}{num} 在內文中未被引用", "視需要在內文補充說明"))
    return issues


def check_sources(blocks: list[Block]) -> list[Issue]:
    issues = []
    for i, b in enumerate(blocks):
        if b.kind != "t":
            continue
        after = []
        for x in blocks[i + 1:i + 6]:
            if x.kind == "t" or CAPTION_RE.match(x.text):
                break  # 到下一個表格或圖表標題就停
            if x.text.strip():
                after.append(x)
        if not any(re.match(r"^\s*(資料來源|來源|註|說明)", x.text) for x in after[:2]):
            issues.append(Issue(b.id, "資料來源", "中", b.rows[0][0][:30] if b.rows and b.rows[0] else "",
                                "表格下方未見「資料來源」", "於表格下方補上「資料來源：…」"))
    return issues


def check_punctuation(blocks: list[Block]) -> list[Issue]:
    issues = []
    for b in blocks:
        if b.kind != "p" or not b.text.strip():
            continue
        hits = HALF_PUNCT_RE.findall(b.text)
        if hits:
            issues.append(Issue(b.id, "標點", "低", hits[0],
                                f"中文段落中有半形標點（{len(hits)} 處，例：「{hits[0]}」）",
                                "改為全形標點（，；：？！）"))
    return issues


def _profile(blocks: list[Block]) -> dict[str, dict]:
    """每個樣式最常見的格式組合。"""
    per_style: dict[str, Counter] = defaultdict(Counter)
    for b in blocks:
        if b.kind == "p" and b.fmt:
            per_style[b.style][tuple(sorted(b.fmt.items(), key=lambda kv: kv[0]))] += 1
    return {s: dict(c.most_common(1)[0][0]) for s, c in per_style.items()}


FMT_LABEL = {"font": "字型", "size": "字級", "bold": "粗體", "align": "對齊",
             "first_indent_pt": "首行縮排(pt)", "line_spacing": "行距"}


def check_against_examples(blocks: list[Block], example_blocks: list[list[Block]]) -> list[Issue]:
    if not example_blocks:
        return []
    ref = {}
    for eb in example_blocks:
        for s, f in _profile(eb).items():
            ref.setdefault(s, f)
    issues = []
    unknown_styles = Counter()
    first_seen = {}
    for b in blocks:
        if b.kind != "p" or not b.fmt:
            continue
        if b.style not in ref:
            unknown_styles[b.style] += 1
            first_seen.setdefault(b.style, b)
            continue
        show = lambda x: "樣式預設" if x is None else x  # noqa: E731
        diffs = [f"{FMT_LABEL[k]}：{show(b.fmt.get(k))}（範例為 {show(v)}）"
                 for k, v in ref[b.style].items() if b.fmt.get(k) != v]
        if diffs:
            issues.append(Issue(b.id, "格式", "中", b.text.strip()[:30],
                                f"樣式「{b.style}」格式與範例不同：" + "；".join(diffs),
                                "套用範例的樣式設定，或清除手動格式"))
    for s, n in unknown_styles.items():
        b = first_seen[s]
        issues.append(Issue(b.id, "格式", "低", b.text.strip()[:30],
                            f"使用了範例中沒有的樣式「{s}」（共 {n} 段）",
                            "改用範例中的對應樣式；範例樣式：" + "、".join(list(ref)[:12])))
    return issues


def run_all(blocks: list[Block], example_blocks: list[list[Block]]) -> list[Issue]:
    return (check_captions(blocks) + check_sources(blocks)
            + check_punctuation(blocks) + check_against_examples(blocks, example_blocks))
