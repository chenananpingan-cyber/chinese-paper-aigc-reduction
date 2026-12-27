#!/usr/bin/env python3
"""
Cross-platform (macOS/Linux/Windows) zero-dependency generator & round-trip
importer for human-in-the-loop polish cards (v2.2.0):
  Mode 1 (--parts): Export prioritized human_polish_cards.md with locked
                    numerical/standard/citation anchors.
  Mode 2 (--to-json): Parse author-completed human_polish_cards.md, verify every
                      locked anchor was preserved, and emit replacements.json
                      directly consumable by rewrite_docx_safe.py.
Standard library only.
"""
import argparse
import collections
import json
import os
import re
import sys


CITE_RE = re.compile(r"\[\d+(?:[-,]\d+)*\]")
NUM_RE = re.compile(
    r"[+−-]?\d+(?:\s+\d{3})*(?:\.\d+)?(?:\s*(?:%|℃|kg|t|MPa|kJ|mol|μm|km|d|h|L|m3|m2|Gt|kW·h|g/L|mg/kg))?"
)
STD_RE = re.compile(r"GB(?:/T)?\s*\d+[—-]\d{4}|ISO\s*\d+:\d{4}")


def uniq(seq):
    seen, out = set(), []
    for x in seq:
        if x not in seen:
            seen.add(x)
            out.append(x)
    return out


def extract_anchors(txt):
    cites = uniq(CITE_RE.findall(txt))
    txt_nc = CITE_RE.sub("", txt)
    nums = uniq(x.strip() for x in NUM_RE.findall(txt_nc))
    stds = uniq(STD_RE.findall(txt))
    return nums, stds, cites


def export_cards(args):
    if not os.path.isfile(args.parts):
        print(f"ERROR: Parts file not found: {args.parts}", file=sys.stderr)
        sys.exit(1)

    groups = collections.OrderedDict()
    with open(args.parts, "r", encoding="utf-8", errors="replace") as f:
        for raw_line in f:
            line = raw_line.strip()
            is_stub = False
            if line.startswith("[STUBBORN] "):
                is_stub = True
                line = line[11:]
            elif line.startswith("[NEW_HIGH] "):
                line = line[11:]

            m = re.match(r"^(P\d+)\s+\[(high|medium)\s*\]\s+len=\s*(\d+)\s+\|\s+(.*)$", line)
            if not m:
                continue
            pid, lvl, txt = m.group(1), m.group(2), m.group(4).strip()
            if lvl == "medium" and not args.include_medium:
                continue
            if pid not in groups:
                groups[pid] = {"pid": pid, "lvl": lvl, "stub": is_stub, "text": txt}
            else:
                groups[pid]["text"] += txt
                if lvl == "high":
                    groups[pid]["lvl"] = "high"
                if is_stub:
                    groups[pid]["stub"] = True

    cards = [g for g in groups.values() if len(g["text"]) >= args.min_len]
    cards.sort(key=lambda g: (1 if g["stub"] else 0, len(g["text"])), reverse=True)
    cards = cards[: args.max_cards]

    out_lines = [
        "# 顽固高风险段人机协同手改卡片（v2.2）",
        "",
        f"> **使用说明**：仅改写下方按权重排序的 Top {len(cards)} 个高风险片段（已跳过全部低风险绿段，跨轮持续标红的【STUBBORN】段落已置顶）。请先理解语义，再按平时组会口头表述转写为自然平实的书面语；**下方每张卡列出的【锁定数值/标准号】与【锁定引用】必须原样保留**，且勿删去【可能/通常/约】等科学限定词。改完后运行 `--to-json` 即可自动校验锚点并生成 `replacements.json` 无损回填。",
        "",
    ]

    tot_chars = 0
    for idx, c in enumerate(cards, 1):
        txt = c["text"]
        tot_chars += len(txt)
        tag = "HIGH / 跨轮顽固 P0" if c["stub"] else c["lvl"].upper()
        nums, stds, cites = extract_anchors(txt)

        out_lines.append(f"## Card {idx:02d} | 原段编号 `{c['pid']}` | 优先级 `{tag}` | 长度 `{len(txt)}` 字符")
        out_lines.append("")
        out_lines.append("**原文（需手改）：**")
        out_lines.append("> " + txt)
        out_lines.append("")
        num_str = "、".join(f"`{x}`" for x in nums) if nums else "无"
        out_lines.append(f"- **锁定数值/指标**：{num_str}")
        if stds:
            out_lines.append("- **锁定标准号**：" + "、".join(f"`{x}`" for x in stds))
        cite_str = "、".join(f"`{x}`" for x in cites) if cites else "无"
        out_lines.append(f"- **锁定引用角标**：{cite_str}")
        out_lines.append("")
        out_lines.append("**你的手改版（在此填写）：**")
        out_lines.append("")
        out_lines.append("---")
        out_lines.append("")

    out_lines.append(f"**汇总**：共抽取 `{len(cards)}` 张卡片，合计 `{tot_chars}` 字符。")

    out_path = args.out or "./human_polish_cards.md"
    out_dir = os.path.dirname(os.path.abspath(out_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(out_lines) + "\n")
    print(f"HANDOFF_CARDS_GENERATED: {out_path} ({len(cards)} cards, {tot_chars} chars)")


def import_cards_to_json(args):
    if not os.path.isfile(args.to_json):
        print(f"ERROR: Cards file not found: {args.to_json}", file=sys.stderr)
        sys.exit(1)

    with open(args.to_json, "r", encoding="utf-8", errors="replace") as f:
        raw = f.read()

    blocks = re.split(r"(?m)^(?=## Card \d+)", raw)
    reps = []
    skipped_empty = 0
    anchor_violations = 0

    for blk in blocks:
        m_hdr = re.match(r"^## (Card \d+) \| 原段编号 `?([^`\s|]+)`?", blk.strip())
        if not m_hdr:
            continue
        card_label = f"{m_hdr.group(1)} ({m_hdr.group(2)})"

        m_orig = re.search(r"\*\*原文（需手改）：\*\*\s*\r?\n((?:>.*\r?\n?)+)", blk)
        if not m_orig:
            continue
        orig_lines = [re.sub(r"^>\s?", "", ln).strip() for ln in m_orig.group(1).splitlines() if ln.strip()]
        orig_text = "".join(orig_lines)

        m_edit = re.search(
            r"\*\*你的手改版（在此填写）：\*\*\s*\r?\n([\s\S]*?)(?:\r?\n---|\r?\n\*\*汇总\*\*|$)",
            blk,
        )
        new_lines = []
        if m_edit:
            for ln in m_edit.group(1).splitlines():
                s = re.sub(r"^>\s?", "", ln).strip()
                if s and not s.startswith("<!--"):
                    new_lines.append(s)
        new_text = "".join(new_lines).strip()

        if not new_text or new_text == orig_text:
            skipped_empty += 1
            continue

        nums, stds, cites = extract_anchors(orig_text)
        missing = []
        for a in cites + stds:
            if a not in new_text:
                missing.append(a)
        # For numbers, compare normalized whitespace (e.g., "350 ℃" or "350℃")
        new_compact = re.sub(r"\s+", "", new_text)
        for n in nums:
            n_compact = re.sub(r"\s+", "", n)
            if n not in new_text and n_compact not in new_compact:
                missing.append(n)

        if missing:
            anchor_violations += 1
            print(
                f"  ANCHOR_MISSING [{card_label}]: missing {', '.join(missing)}",
                file=sys.stderr,
            )

        s_key = orig_text[:24] if len(orig_text) > 24 else orig_text
        reps.append(
            {
                "card": card_label,
                "search_key": s_key,
                "old_text": orig_text,
                "new_text": new_text,
            }
        )

    if args.strict and anchor_violations > 0:
        print(
            f"STRICT_ABORT: {anchor_violations} card(s) dropped locked anchors; JSON not written.",
            file=sys.stderr,
        )
        sys.exit(2)

    out_path = args.out or "./replacements.json"
    out_dir = os.path.dirname(os.path.abspath(out_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(reps, f, ensure_ascii=False, indent=2)
    print(
        f"CARDS_TO_JSON_COMPLETE: {out_path} "
        f"(Exported={len(reps)} | SkippedEmpty={skipped_empty} | AnchorViolations={anchor_violations})"
    )


def main():
    for _s in (sys.stdout, sys.stderr):
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="Generate or import human polish cards (v2.2.0).")
    ap.add_argument("--parts", default="", help="Mode 1: Path to parts.txt or stubborn_parts.txt")
    ap.add_argument("--to-json", default="", help="Mode 2: Path to completed human_polish_cards.md to convert into replacements.json")
    ap.add_argument("--out", default="", help="Output file path (.md for Mode 1, .json for Mode 2)")
    ap.add_argument("--max-cards", type=int, default=10)
    ap.add_argument("--min-len", type=int, default=50)
    ap.add_argument("--include-medium", action="store_true")
    ap.add_argument("--strict", action="store_true", help="Mode 2: abort with exit 2 if any locked anchor is missing")
    args = ap.parse_args()

    if args.to_json:
        import_cards_to_json(args)
    elif args.parts:
        export_cards(args)
    else:
        print("ERROR: Provide either --parts <parts.txt> or --to-json <human_polish_cards.md>.", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
