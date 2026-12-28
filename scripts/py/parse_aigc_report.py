#!/usr/bin/env python3
"""
Cross-platform (macOS/Linux/Windows) zero-dependency parser for PaperYY,
VIP (维普 r729), and CNKI (知网) AIGC detection reports (.zip / dir / .html / .txt) — v2.3.0.
- Safe ZIP extraction with Zip-Slip path traversal guard
- Robust JSONDecoder.raw_decode extraction for PaperYY HTML and VIP R729_SPANS/R729_IMAGES
- Accurate VIP r729 analysis extraction (zero popover legend pollution), data-span-id merge
  deduplication, strict final_risk > 0.50 / > 0.30 tiering, official chapter table & image check
- CNKI overall risk score + bigram log-odds support
- Cross-round diffing with exact prefix + Chinese 4-gram overlap (>= 0.25) fuzzy tracking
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


def safe_extract_zip(zip_path, dest_dir):
    dest_real = os.path.realpath(dest_dir)
    os.makedirs(dest_real, exist_ok=True)
    with zipfile.ZipFile(zip_path, "r") as zf:
        for info in zf.infolist():
            norm_name = info.filename.replace("\\", "/")
            if norm_name.startswith("/") or ".." in norm_name.split("/"):
                raise ValueError(f"Unsafe ZIP entry path detected (Zip-Slip): {info.filename}")
            target_path = os.path.realpath(os.path.join(dest_real, norm_name))
            if target_path != dest_real and not target_path.startswith(dest_real + os.sep):
                raise ValueError(f"Unsafe ZIP entry escapes target directory: {info.filename}")
        zf.extractall(dest_real)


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


def cjk_4grams(cjk_str):
    if len(cjk_str) < 4:
        return set()
    return {cjk_str[i : i + 4] for i in range(len(cjk_str) - 3)}


def is_similar_chunk(cjk_a, grams_a, cjk_b, grams_b):
    if len(cjk_a) >= 8 and len(cjk_b) >= 8 and cjk_a[:16] == cjk_b[:16]:
        return True
    if grams_a and grams_b:
        denom = min(len(grams_a), len(grams_b))
        if denom >= 8 and (len(grams_a & grams_b) / denom) >= 0.25:
            return True
    return False


def run_cross_round_diff(cur_parts_path, prev_parts_path, out_dir):
    if not prev_parts_path or not os.path.isfile(prev_parts_path):
        return

    prev_items = []
    with open(prev_parts_path, "r", encoding="utf-8", errors="replace") as f:
        for line in f:
            m = re.match(r"^P\d+\s+\[high\s*\]\s+len=\s*\d+\s+\|\s+(.*)$", line.strip())
            if m:
                cjk = "".join(CJK_RE.findall(m.group(1).strip()))
                if len(cjk) >= 8:
                    prev_items.append((cjk, cjk_4grams(cjk)))

    stubborn, new_high = [], []
    matched_prev_indices = set()
    with open(cur_parts_path, "r", encoding="utf-8", errors="replace") as f:
        for raw_line in f:
            line = raw_line.strip()
            m = re.match(r"^(P\d+)\s+\[high\s*\]\s+len=\s*(\d+)\s+\|\s+(.*)$", line)
            if not m:
                continue
            cjk = "".join(CJK_RE.findall(m.group(3).strip()))
            grams = cjk_4grams(cjk)
            is_persist = False
            for pi, (pcjk, pgrams) in enumerate(prev_items):
                if is_similar_chunk(cjk, grams, pcjk, pgrams):
                    is_persist = True
                    matched_prev_indices.add(pi)
            if is_persist:
                stubborn.append("[STUBBORN] " + line)
            else:
                new_high.append("[NEW_HIGH] " + line)

    fixed_cnt = len(prev_items) - len(matched_prev_indices)
    stub_out = os.path.join(out_dir, "stubborn_parts.txt")
    with open(stub_out, "w", encoding="utf-8") as f:
        f.write("\n".join(stubborn + new_high))
    print("\n=== CROSS-ROUND DIFF (vs Previous Report) ===")
    print(f"STUBBORN_PERSISTENT={len(stubborn)} | NEW_HIGH={len(new_high)} | FIXED_OR_CHANGED={fixed_cnt} | Out={stub_out}")


def main():
    for _s in (sys.stdout, sys.stderr):
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="Parse PaperYY, VIP r729, or CNKI AIGC reports (v2.3.0).")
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
        try:
            safe_extract_zip(report_abs, work_dir)
        except ValueError as exc:
            print(f"ERROR: {exc}", file=sys.stderr)
            sys.exit(1)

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
        if idx < 0:
            print("ERROR: Failed to locate JSON payload inside PaperYY HTML.", file=sys.stderr)
            sys.exit(1)
        try:
            obj, end_idx = json.JSONDecoder().raw_decode(raw_content, idx)
        except json.JSONDecodeError as exc:
            print(f"ERROR: Failed to decode PaperYY JSON payload: {exc}", file=sys.stderr)
            sys.exit(1)
        json_str = raw_content[idx:end_idx]
        json_out = os.path.join(out_dir, "report.json")
        with open(json_out, "w", encoding="utf-8") as f:
            f.write(json_str)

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

        m_disc = re.search(r'aria-label="([^"]*AI\s*使用说明[^"]*)"', raw_content)
        ai_disclosure = html.unescape(m_disc.group(1)).strip() if m_disc else "N/A"
        print(f"VIP_AI_DISCLOSURE: {ai_disclosure}")

        summary_lines = []
        m_ana = re.search(r'<div[^>]*class="[^"]*r729-analysis-text[^"]*"[^>]*>([\s\S]*?)</div>', raw_content)
        if m_ana:
            ana_txt = html.unescape(re.sub(r"\s+", " ", re.sub(r"<[^>]+>", "", m_ana.group(1)))).strip()
            if ana_txt:
                summary_lines.append(ana_txt)
        if not summary_lines:
            cleaned_vip = re.sub(r"<script[^>]*>[\s\S]*?</script>", "", raw_content)
            cleaned_vip = re.sub(r"<style[^>]*>[\s\S]*?</style>", "", cleaned_vip)
            cleaned_vip = re.sub(
                r'<div[^>]*class="[^"]*r729-grade-popover[^"]*"[\s\S]*?</p>\s*</div>\s*</div>',
                "",
                cleaned_vip,
            )
            cleaned_vip = re.sub(r"</(?:p|div|li|tr|h[1-6])>|<br\s*/?>", "\n", cleaned_vip, flags=re.IGNORECASE)
            plain_vip = html.unescape(re.sub(r"<[^>]+>", "", cleaned_vip))
            seen_s = set()
            for ln in (re.sub(r"\s+", " ", x).strip() for x in plain_vip.splitlines()):
                if not ln or ln in seen_s:
                    continue
                if re.search(r"全文等级按AI风险值区间展示|存在较明显且集中的高风险特征，需重点核验", ln):
                    continue
                if re.search(r"(?:系统共形成|风险较高的章节|整体判定为|低风险|中度风险|轻度风险|高风险)", ln):
                    seen_s.add(ln)
                    summary_lines.append(ln)
                    if len(summary_lines) >= 6:
                        break
        for sl in summary_lines:
            print("  " + sl)

        # Official chapter distribution table (<section id="r729-chapters">)
        chapter_rows = []
        m_chap = re.search(r'<section[^>]*id="r729-chapters"[^>]*>([\s\S]*?)</section>', raw_content)
        if m_chap:
            m_tbody = re.search(r"<tbody>([\s\S]*?)</tbody>", m_chap.group(1))
            tbody_html = m_tbody.group(1) if m_tbody else m_chap.group(1)
            for tr_m in re.finditer(r"<tr([^>]*)>([\s\S]*?)</tr>", tbody_html):
                tr_attrs, tr_body = tr_m.group(1), tr_m.group(2)
                is_child = "data-r729-child=" in tr_attrs
                m_ct = re.search(r"data-r729-chapter-title[^>]*>([\s\S]*?)</span>", tr_body)
                nums = re.findall(r'<td[^>]*class="[^"]*r729-chapter-num[^"]*"[^>]*>\s*(\d+)\s*</td>', tr_body)
                m_rt = re.search(r'class="[^"]*r729-risk-line[^"]*"[\s\S]*?<b>([\d.]+%)</b>', tr_body)
                if m_ct and len(nums) >= 2 and m_rt:
                    c_name = html.unescape(re.sub(r"<[^>]+>", "", m_ct.group(1))).strip()
                    chapter_rows.append((is_child, c_name, int(nums[0]), int(nums[1]), m_rt.group(1)))

        def decode_js_obj(var_name):
            mv = re.search(rf"var\s+{var_name}\s*=\s*", raw_content)
            if not mv:
                return {}, None
            brace_idx = raw_content.find("{", mv.end())
            if brace_idx < 0:
                return {}, None
            try:
                obj_val, end_pos = json.JSONDecoder().raw_decode(raw_content, brace_idx)
                return (obj_val if isinstance(obj_val, dict) else {}), raw_content[brace_idx:end_pos]
            except json.JSONDecodeError:
                return {}, None

        span_meta, spans_raw = decode_js_obj("R729_SPANS")
        if spans_raw:
            with open(os.path.join(out_dir, "vip_spans.json"), "w", encoding="utf-8") as f:
                f.write(spans_raw)

        img_meta, imgs_raw = decode_js_obj("R729_IMAGES")
        if img_meta and imgs_raw:
            with open(os.path.join(out_dir, "vip_images.json"), "w", encoding="utf-8") as f:
                f.write(imgs_raw)

        # Aggregate consecutive/split <span data-span-id="..."> nodes belonging to the same VIP span
        merged_spans = collections.OrderedDict()
        for m in re.finditer(r'<span[^>]*data-span-id="([a-f0-9]+)"[^>]*>([\s\S]*?)</span>', raw_content):
            sid = m.group(1)
            piece = html.unescape(re.sub(r"\s+", " ", re.sub(r"<[^>]+>", "", m.group(2)))).strip()
            if not piece:
                continue
            merged_spans.setdefault(sid, []).append(piece)

        out_lines, high_texts, low_texts, detail_lines = [], [], [], []
        sec_map = collections.OrderedDict()
        intv_map = collections.Counter()
        counts = collections.Counter()
        idx = 0
        for sid, pieces in merged_spans.items():
            txt = " ".join(pieces).strip()
            if len(txt) < 10:
                continue
            idx += 1
            meta = span_meta.get(sid, {}) if isinstance(span_meta, dict) else {}
            raw_fr = meta.get("final_risk", None)
            cat = str(meta.get("category", "") or "")
            if raw_fr is not None:
                fr = float(raw_fr)
                if fr > 0.50:
                    lvl = "high"
                elif fr > 0.30:
                    lvl = "medium"
                else:
                    lvl = "low"
            else:
                fr = 0.0
                if cat == "ai":
                    lvl = "high"
                elif cat == "mixed":
                    lvl = "medium"
                else:
                    lvl = "low"
            out_lines.append(f"P{idx:03d} [{lvl:<10}] len={len(txt):4d} | {txt}")
            counts[lvl] += 1
            sec = str(meta.get("section_title", "未分组") or "未分组")
            intv = str(meta.get("ai_intervention_label", "") or "无")
            role = str(meta.get("rhetorical_role_label", "") or "未分类")
            ap_val = float(meta.get("ai_prob", 0.0) or 0.0)
            if lvl in ("high", "medium"):
                snip = (txt[:55] + "...") if len(txt) > 55 else txt
                detail_lines.append(
                    f"  P{idx:03d} [{lvl:<6}] risk={fr*100:5.2f}% ai_p={ap_val*100:5.2f}% | "
                    f"intv={intv} | role={role} | sec={sec} | len={len(txt)} | {snip}"
                )
            if lvl == "high":
                high_texts.append(txt)
                sec_map[sec] = sec_map.get(sec, 0) + len(txt)
                if intv and intv != "无":
                    intv_map[intv] += 1
            elif lvl == "low":
                low_texts.append(txt)

        summary_file_lines = [
            f"VIP_RISK_SCORE: {vip_score}",
            f"VIP_AI_DISCLOSURE: {ai_disclosure}",
        ] + summary_lines
        if chapter_rows:
            summary_file_lines.append("\n=== VIP OFFICIAL CHAPTER RISK TABLE ===")
            for is_child, c_name, sus_n, hum_n, ratio_s in chapter_rows:
                prefix = "    - " if is_child else "  "
                summary_file_lines.append(
                    f"{prefix}{c_name:<34} | Suspect={sus_n:2d} | Normal={hum_n:2d} | Risk={ratio_s}"
                )
        if detail_lines:
            summary_file_lines.append("\n=== VIP HIGH & MEDIUM RISK SPANS DETAIL ===")
            summary_file_lines.extend(detail_lines)

        vip_summary_out = os.path.join(out_dir, "vip_summary.txt")
        with open(vip_summary_out, "w", encoding="utf-8") as f:
            f.write("\n".join(summary_file_lines) + "\n")
        with open(parts_out, "w", encoding="utf-8") as f:
            f.write("\n".join(out_lines) + "\n")

        meta_tot = len(span_meta) if isinstance(span_meta, dict) else 0
        print(
            f"VIP_SPANS: Total={idx} (MetaTotal={meta_tot}) | "
            f"HIGH={counts['high']} | MED={counts['medium']} | LOW={counts['low']}"
        )
        if chapter_rows:
            print("\n=== VIP OFFICIAL CHAPTER RISK TABLE ===")
            for is_child, c_name, sus_n, hum_n, ratio_s in chapter_rows:
                prefix = "    - " if is_child else "  "
                print(f"{prefix}{c_name:<34} | Suspect={sus_n:2d} | Normal={hum_n:2d} | Risk={ratio_s}")
        if detail_lines:
            print("\n=== VIP HIGH & MEDIUM RISK SPANS DETAIL ===")
            for dl in detail_lines:
                print(dl)
        if sec_map:
            print("\n=== VIP HIGH RISK DISTRIBUTION BY SECTION ===")
            for k, v in sec_map.items():
                print(f"  {k:<36} : {v:5d} chars")
        if intv_map:
            print("\n=== VIP HIGH INTERVENTION TYPES ===")
            for k, v in intv_map.most_common():
                print(f"  {k:<20} : {v} spans")
        if isinstance(img_meta, dict) and img_meta:
            flagged_imgs = []
            for iid, im in img_meta.items():
                if not isinstance(im, dict):
                    continue
                ilvl = str(im.get("risk_level") or im.get("level") or im.get("category") or "").lower()
                ifr = float(im.get("final_risk", 0.0) or 0.0)
                if ilvl in ("high", "medium", "ai", "mixed") or ifr > 0.30:
                    flagged_imgs.append(
                        f"  IMG {iid} | level={ilvl or 'flagged'} | risk={ifr*100:5.2f}% | "
                        f"label={im.get('label') or im.get('caption') or ''}"
                    )
            print(f"\nVIP_IMAGES: Total={len(img_meta)} | Flagged={len(flagged_imgs)}")
            for fi in flagged_imgs:
                print(fi)
        else:
            print("\nVIP_IMAGES: Total=0 | Flagged=0")
        write_bigram_log_odds(high_texts, low_texts, args.top_bigrams)
        run_cross_round_diff(parts_out, args.prev_parts, out_dir)
        print(f"\nOUTPUT_FILES: parts={parts_out} | summary={vip_summary_out}")

    elif detected == "cnki":
        print("=== CNKI (知网) SUMMARY ===")
        plain = re.sub(r"<script[^>]*>[\s\S]*?</script>", "", raw_content)
        plain = re.sub(r"<style[^>]*>[\s\S]*?</style>", "", plain)
        plain = html.unescape(re.sub(r"<[^>]+>", "\n", plain))

        m_cnki = re.search(r"(?:疑似AI生成全文比例|AIGC检测结果|AI生成内容占比|疑似AIGC全文占比)[^0-9]{0,12}([\d.]+%)", plain)
        cnki_score = m_cnki.group(1) if m_cnki else "Unknown"
        print(f"CNKI_RISK_SCORE: {cnki_score}")

        out_lines, high_texts, low_texts = [], [], []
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
                if cur_lvl == "high":
                    high_texts.append(ln)
                elif cur_lvl == "low":
                    low_texts.append(ln)
        with open(parts_out, "w", encoding="utf-8") as f:
            f.write("\n".join(out_lines) + "\n")
        print(f"CNKI_SEGMENTS: Total={idx} | HIGH={counts['high']} | MED={counts['medium']} | LOW={counts['low']}")
        write_bigram_log_odds(high_texts, low_texts, args.top_bigrams)
        run_cross_round_diff(parts_out, args.prev_parts, out_dir)
        print(f"OUTPUT_FILES: parts={parts_out}")


if __name__ == "__main__":
    main()
