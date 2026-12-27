#!/usr/bin/env python3
"""
Cross-platform (macOS/Linux/Windows) zero-dependency generator of prioritized
human-in-the-loop polish cards from parse_aigc_report output (parts.txt or
stubborn_parts.txt). Standard library only.
"""
import argparse
import collections
import os
import re
import sys


def uniq(seq):
    seen, out = set(), []
    for x in seq:
        if x not in seen:
            seen.add(x)
            out.append(x)
    return out


def main():
    for _s in (sys.stdout, sys.stderr):
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="Generate prioritized human polish cards.")
    ap.add_argument("--parts", required=True, help="Path to parts.txt or stubborn_parts.txt")
    ap.add_argument("--out", default="./human_polish_cards.md", help="Output Markdown path")
    ap.add_argument("--max-cards", type=int, default=10)
    ap.add_argument("--min-len", type=int, default=50)
    ap.add_argument("--include-medium", action="store_true")
    args = ap.parse_args()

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
        "# 顽固高风险段人机协同手改卡片（v2.1）",
        "",
        f"> **使用说明**：仅改写下方按权重排序的 Top {len(cards)} 个高风险片段（已跳过全部低风险绿段，跨轮持续标红的【STUBBORN】段落已置顶）。请先理解语义，再按平时组会口头表述转写为自然平实的书面语；**下方每张卡列出的【锁定数值/标准号】与【锁定引用】必须原样保留**，且勿删去【可能/通常/约】等科学限定词。改完后直接把对应编号发回即可自动回填与零损耗回归校验。",
        "",
    ]

    tot_chars = 0
    for idx, c in enumerate(cards, 1):
        txt = c["text"]
        tot_chars += len(txt)
        tag = "HIGH / 跨轮顽固 P0" if c["stub"] else c["lvl"].upper()
        cites = uniq(re.findall(r"\[\d+(?:[-,]\d+)*\]", txt))
        txt_nc = re.sub(r"\[\d+(?:[-,]\d+)*\]", "", txt)
        nums = uniq(
            x.strip()
            for x in re.findall(
                r"[+−-]?\d+(?:\s+\d{3})*(?:\.\d+)?(?:\s*(?:%|℃|kg|t|MPa|kJ|mol|μm|km|d|h|L|m3|m2|Gt|kW·h|g/L|mg/kg))?",
                txt_nc,
            )
        )
        stds = uniq(re.findall(r"GB(?:/T)?\s*\d+[—-]\d{4}|ISO\s*\d+:\d{4}", txt))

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

    out_dir = os.path.dirname(os.path.abspath(args.out))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    with open(args.out, "w", encoding="utf-8") as f:
        f.write("\n".join(out_lines) + "\n")
    print(f"HANDOFF_CARDS_GENERATED: {args.out} ({len(cards)} cards, {tot_chars} chars)")


if __name__ == "__main__":
    main()
