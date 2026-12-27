#!/usr/bin/env python3
"""
Cross-platform (macOS/Linux/Windows) zero-dependency parser for PaperYY,
VIP (维普 r729), and CNKI (知网) AIGC detection reports (.zip / dir / .html / .txt).
Standard library only.
"""
import argparse
import collections
import html
import json
import os
import re
import shutil
import sys
import zipfile


CJK_RE = re.compile(r"[\u4e00-\u9fff]")


def write_bigram_log_odds(high_texts, low_texts, top_n):
    def count_bigrams(texts):
        counts = collections.Counter()
        total = 0
        for s in texts:
            chars = CJK_RE.findall(s)
            for i in range(len(chars) - 1):
                counts[chars[i] + chars[i + 1]] += 1
                total += 1
        return counts, total

    hi_map, hi_tot = count_bigrams(high_texts)
    lo_map, lo_tot = count_bigrams(low_texts)
    if hi_tot < 50 or lo_tot < 50:
        print("BIGRAM_STATS: Insufficient HIGH or LOW Chinese text for log-odds comparison.")
        return

    print("\n=== TOP BIGRAMS ENRICHED IN HIGH (vs LOW) ===")
    hi_rows = []
    for k, v in hi_map.items():
        if v >= 3:
            h_rate = (v + 0.5) / (hi_tot + 100.0)
            l_cnt = lo_map.get(k, 0)
            l_rate = (l_cnt + 0.5) / (lo_tot + 100.0)
            hi_rows.append((k, v, l_cnt, round(h_rate / l_rate, 2)))
    hi_rows.sort(key=lambda x: x[3], reverse=True)
    for bg, hc, lc, ratio in hi_rows[:top_n]:
        print(f"  {bg}  High={hc:<4} Low={lc:<4} Ratio={ratio:.2f}")

    print("\n=== TOP BIGRAMS ENRICHED IN LOW (vs HIGH) ===")
    lo_rows = []
    for k, v in lo_map.items():
        if v >= 4:
            l_rate = (v + 0.5) / (lo_tot + 100.0)
            h_cnt = hi_map.get(k, 0)
            h_rate = (h_cnt + 0.5) / (hi_tot + 100.0)
            lo_rows.append((k, v, h_cnt, round(l_rate / h_rate, 2)))
    lo_rows.sort(key=lambda x: x[3], reverse=True)
    for bg, lc, hc, ratio in lo_rows[:top_n]:
        print(f"  {bg}  Low={lc:<4} High={hc:<4} Ratio={ratio:.2f}")


def run_cross_round_diff(cur_parts_path, prev_parts_path, out_dir):
    if not prev_parts_path or not os.path.isfile(prev_parts_path):
        return

    def sig_of(t):
        cjk = "".join(CJK_RE.findall(t))
        return cjk[:16]

    prev_sigs = set()
    prev_cjk_list = []
    with open(prev_parts_path, "r", encoding="utf-8", errors="replace") as f:
        for line in f:
            m = re.match(r"^P\d+\s+\[high\s*\]\s+len=\s*\d+\s+\|\s+(.*)$", line.strip())
            if m:
                txt = m.group(1).strip()
                cjk = "".join(CJK_RE.findall(txt))
                if len(cjk) >= 8:
                    prev_sigs.add(cjk[:16])
                    prev_cjk_list.append(cjk)

    stubborn, new_high = [], []
    cur_sigs = set()
    with open(cur_parts_path, "r", encoding="utf-8", errors="replace") as f:
        for raw_line in f:
            line = raw_line.strip()
            m = re.match(r"^(P\d+)\s+\[high\s*\]\s+len=\s*(\d+)\s+\|\s+(.*)$", line)
            if not m:
                continue
            txt = m.group(3).strip()
            cjk = "".join(CJK_RE.findall(txt))
            sig = sig_of(txt)
            if len(sig) >= 8:
                cur_sigs.add(sig)
            is_persist = len(sig) >= 8 and sig in prev_sigs
            if not is_persist and len(cjk) >= 24:
                mid = cjk[len(cjk) // 3 : len(cjk) // 3 + 12]
                if any(mid in pc for pc in prev_cjk_list):
                    is_persist = True
            if is_persist:
                stubborn.append("[STUBBORN] " + line)
            else:
                new_high.append("[NEW_HIGH] " + line)

    fixed_cnt = sum(1 for ps in prev_sigs if ps not in cur_sigs)
    stub_out = os.path.join(out_dir, "stubborn_parts.txt")
    with open(stub_out, "w", encoding="utf-8") as f:
        f.write("\n".join(stubborn + new_high))
    print("\n=== CROSS-ROUND DIFF (vs Previous Report) ===")
    print(f"STUBBORN_PERSISTENT={len(stubborn)} | NEW_HIGH={len(new_high)} | FIXED_OR_CHANGED={fixed_cnt} | Out={stub_out}")


def main():
    for _s in (sys.stdout, sys.stderr):
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="Parse PaperYY, VIP r729, or CNKI AIGC reports.")
    ap.add_argument("--report", required=True, help="Path to .zip, extracted directory, .html, or .txt")
    ap.add_argument("--out-dir", default="", help="Output directory")
    ap.add_argument("--engine", choices=["auto", "paperyy", "vip", "cnki"], default="auto")
    ap.add_argument("--prev-parts", default="", help="Optional previous round parts.txt for cross-round diff")
    ap.add_argument("--top-bigrams", type=int, default=20)
    args = ap.parse_args()

    if not os.path.exists(args.report):
        print(f"ERROR: Report path not found: {args.report}", file=sys.stderr)
        sys.exit(1)

    report_abs = os.path.abspath(args.report)
    out_dir = args.out_dir or os.path.join(
        os.path.dirname(report_abs),
        os.path.splitext(os.path.basename(report_abs))[0] + "_parsed",
    )
    os.makedirs(out_dir, exist_ok=True)

    work_dir = report_abs
    if os.path.isfile(report_abs) and report_abs.lower().endswith(".zip"):
        work_dir = os.path.join(out_dir, "_extracted")
        if os.path.exists(work_dir):
            shutil.rmtree(work_dir)
        with zipfile.ZipFile(report_abs, "r") as zf:
            zf.extractall(work_dir)

    cand_files = []
    if os.path.isfile(work_dir):
        cand_files.append(work_dir)
    else:
        for root, _, files in os.walk(work_dir):
            for fn in files:
                if fn.lower().endswith((".html", ".htm", ".txt")):
                    cand_files.append(os.path.join(root, fn))
        cand_files.sort(key=lambda p: os.path.getsize(p), reverse=True)

    detected, target_file, raw_content = args.engine, None, ""
    for cf in cand_files:
        with open(cf, "r", encoding="utf-8", errors="replace") as f:
            txt = f.read()
        if detected in ("auto", "paperyy") and '{"title":' in txt and '"paragraphs":' in txt:
            detected, target_file, raw_content = "paperyy", cf, txt
            break
        if detected in ("auto", "vip") and re.search(r"维普AIGC|AIGC检测风险值|R729_SPANS", txt):
            detected, target_file, raw_content = "vip", cf, txt
            break
        if detected in ("auto", "cnki") and re.search(r"知网|CNKI|AI特征显著|疑似AI生成", txt):
            detected, target_file, raw_content = "cnki", cf, txt
            break

    if not target_file:
        print(f"ERROR: Unable to recognize PaperYY, VIP, or CNKI report under: {work_dir}", file=sys.stderr)
        sys.exit(1)

    print(f"ENGINE_DETECTED: {detected.upper()} | FILE: {os.path.basename(target_file)}")
    parts_out = os.path.join(out_dir, "parts.txt")

    if detected == "paperyy":
        idx = raw_content.find('{"title":')
        end = raw_content.find("</script>", idx)
        if idx < 0 or end <= idx:
            print("ERROR: Failed to locate JSON payload inside PaperYY HTML.", file=sys.stderr)
            sys.exit(1)
        json_str = raw_content[idx:end].strip().rstrip(";")
        json_out = os.path.join(out_dir, "report.json")
        with open(json_out, "w", encoding="utf-8") as f:
            f.write(json_str)
        obj = json.loads(json_str)
        est = round(float(obj.get("high", 0)) + 0.25 * float(obj.get("medium", 0)), 2)
        wc = float(obj.get("wordCount", 0) or 0)
        print("=== PAPERYY SUMMARY ===")
        print(
            f"Score={obj.get('score')}% (FormulaEst={est}%) | High={obj.get('high')}% | "
            f"Medium={obj.get('medium')}% | Low={obj.get('low')}% | Unchecked={obj.get('unchecked')}% | WordCount={int(wc)}"
        )

        out_lines = []
        counts = collections.Counter()
        high_texts, low_texts = [], []
        sec_map = collections.OrderedDict([("0_前置与摘要", 0)])
        cur_sec = "0_前置与摘要"

        for p_idx, p in enumerate(obj.get("paragraphs", []), 1):
            parts = p.get("parts") if isinstance(p, dict) and p.get("parts") else [p]
            for pt in parts:
                lvl = pt.get("level") or pt.get("type") or "unchecked"
                txt = re.sub(r"\r?\n", " ", pt.get("text", "")).strip()
                if lvl == "unchecked" and len(txt) <= 50 and re.match(r"^(\d+(\.\d+)*\s+[\u4e00-\u9fff]|参考文献|致谢|附录)", txt):
                    cur_sec = txt
                    sec_map.setdefault(cur_sec, 0)
                out_lines.append(f"P{p_idx:03d} [{lvl:<10}] len={len(txt):4d} | {txt}")
                counts[lvl] += 1
                if lvl == "high":
                    high_texts.append(txt)
                    sec_map[cur_sec] += len(txt)
                elif lvl == "low" and len(CJK_RE.findall(txt)) >= 25:
                    low_texts.append(txt)

        with open(parts_out, "w", encoding="utf-8") as f:
            f.write("\n".join(out_lines) + "\n")
        print(f"CHUNK_COUNTS: HIGH={counts['high']} | MED={counts['medium']} | LOW={counts['low']} | UNCHECKED={counts['unchecked']}")
        print("\n=== HIGH RISK DISTRIBUTION BY SECTION ===")
        for sec, chars in sec_map.items():
            if chars > 0:
                pct = round(chars * 100.0 / wc, 2) if wc > 0 else 0.0
                print(f"  {sec:<36} : {chars:5d} chars (~{pct:.2f}% of doc)")
        print(f"  TOTAL_HIGH_CHARS = {sum(sec_map.values())}")
        write_bigram_log_odds(high_texts, low_texts, args.top_bigrams)
        run_cross_round_diff(parts_out, args.prev_parts, out_dir)
        print(f"\nOUTPUT_FILES: parts={parts_out} | json={json_out}")

    elif detected == "vip":
        print("=== VIP (维普 r729) SUMMARY ===")
        m_score = re.search(r"r729-score-center[^>]*><b>([\d.]+)<span", raw_content)
        vip_score = (m_score.group(1) + "%") if m_score else "Unknown"
        print(f"VIP_RISK_SCORE: {vip_score}")

        span_meta = {}
        m_spans = re.search(r"var\s+R729_SPANS\s*=\s*(\{[\s\S]*?\})\s*;", raw_content)
        if m_spans:
            try:
                span_meta = json.loads(m_spans.group(1))
                with open(os.path.join(out_dir, "vip_spans.json"), "w", encoding="utf-8") as f:
                    f.write(m_spans.group(1))
            except json.JSONDecodeError:
                pass

        out_lines, high_texts, low_texts = [], [], []
        sec_map = collections.OrderedDict()
        intv_map = collections.Counter()
        counts = collections.Counter()
        idx = 0
        for m in re.finditer(r'<span[^>]*data-span-id="([a-f0-9]+)"[^>]*>([\s\S]*?)</span>', raw_content):
            sid = m.group(1)
            txt = html.unescape(re.sub(r"\s+", " ", re.sub(r"<[^>]+>", "", m.group(2)))).strip()
            if len(txt) < 10:
                continue
            idx += 1
            meta = span_meta.get(sid, {})
            fr = float(meta.get("final_risk", 0.0) or 0.0)
            cat = str(meta.get("category", "") or "")
            if cat == "ai" or fr >= 0.50:
                lvl = "high"
            elif cat == "mixed" or fr >= 0.30:
                lvl = "medium"
            else:
                lvl = "low"
            out_lines.append(f"P{idx:03d} [{lvl:<10}] len={len(txt):4d} | {txt}")
            counts[lvl] += 1
            if lvl == "high":
                high_texts.append(txt)
                sec = str(meta.get("section_title", "未分组") or "未分组")
                sec_map[sec] = sec_map.get(sec, 0) + len(txt)
                intv = str(meta.get("ai_intervention_label", "") or "")
                if intv:
                    intv_map[intv] += 1
            elif lvl == "low":
                low_texts.append(txt)

        with open(parts_out, "w", encoding="utf-8") as f:
            f.write("\n".join(out_lines) + "\n")
        print(f"VIP_SPANS: Total={idx} | HIGH={counts['high']} | MED={counts['medium']} | LOW={counts['low']}")
        if sec_map:
            print("\n=== VIP HIGH RISK DISTRIBUTION BY SECTION ===")
            for k, v in sec_map.items():
                print(f"  {k:<36} : {v:5d} chars")
        if intv_map:
            print("\n=== VIP HIGH INTERVENTION TYPES ===")
            for k, v in intv_map.most_common():
                print(f"  {k:<20} : {v} spans")
        write_bigram_log_odds(high_texts, low_texts, args.top_bigrams)
        run_cross_round_diff(parts_out, args.prev_parts, out_dir)
        print(f"\nOUTPUT_FILES: parts={parts_out}")

    elif detected == "cnki":
        print("=== CNKI (知网) SUMMARY ===")
        plain = re.sub(r"<script[^>]*>[\s\S]*?</script>", "", raw_content)
        plain = re.sub(r"<style[^>]*>[\s\S]*?</style>", "", plain)
        plain = html.unescape(re.sub(r"<[^>]+>", "\n", plain))
        out_lines = []
        counts = collections.Counter()
        cur_lvl, idx = "low", 0
        for ln in (x.strip() for x in plain.splitlines()):
            if not ln:
                continue
            if len(ln) < 40:
                if re.search(r"高度疑似|AI特征显著|重度疑似", ln):
                    cur_lvl = "high"
                    continue
                if re.search(r"中度疑似|轻度疑似|疑似AI", ln):
                    cur_lvl = "medium"
                    continue
                if re.search(r"未见明显|安全区间|非AI", ln):
                    cur_lvl = "low"
                    continue
            if len(ln) >= 40 and len(CJK_RE.findall(ln)) >= 20:
                idx += 1
                out_lines.append(f"P{idx:03d} [{cur_lvl:<10}] len={len(ln):4d} | {ln}")
                counts[cur_lvl] += 1
        with open(parts_out, "w", encoding="utf-8") as f:
            f.write("\n".join(out_lines) + "\n")
        print(f"CNKI_SEGMENTS: Total={idx} | HIGH={counts['high']} | MED={counts['medium']} | LOW={counts['low']}")
        run_cross_round_diff(parts_out, args.prev_parts, out_dir)
        print(f"OUTPUT_FILES: parts={parts_out}")


if __name__ == "__main__":
    main()
