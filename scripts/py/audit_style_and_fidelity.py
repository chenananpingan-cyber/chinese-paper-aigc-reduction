#!/usr/bin/env python3
"""
Cross-platform (macOS/Linux/Windows) zero-dependency auditor for Chinese academic
papers (.md / .txt / .docx) — v2.2.0:
  1) Empirical AIGC style & Chinese/English AI-pattern scorecard + anti-cheat guard
     (XML DOM extraction for .docx skipping tables, OMML, delText & instrText)
  2) Paragraph-level local high-risk hotspot ranking (--top-risks N)
  3) Optional GB/T 7714 [1]->[N] sequential citation audit
  4) Optional zero-loss + epistemic qualifier conservation regression vs baseline
     (supports .docx-to-.docx native tables/OMML + standard Markdown + custom tags)
  5) Optional Word (.docx) OpenXML hygiene audit (rendered color/shading only,
     residual comments, unaccepted track changes, metadata, cheat chars)
  6) Optional machine-readable JSON output (--json-out) and strict gate (--strict)
Standard library only.
"""
import argparse
import json
import math
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"

CJK_RE = re.compile(r"[\u4e00-\u9fff]")
REF_SPLIT_RE = re.compile(r"(?m)^(?:#{1,3}\s*)?参考文献[：:]?\s*$")

LLM_VERBS_RE = re.compile(
    r"(?:阻滞|削弱|瓦解|撑裂|抢占|压低|推高|耗损|归集|折算|标定|避开|剥离|耦合|依托|骤降|回落|持平|逸散|对标|简记|赋能|夯实|倒逼|掣肘|凸显|彰显|打造|深耕|破局)"
)
LLM_CONN_RE = re.compile(
    r"(?:针对这一问题|在此基础上|以期为|另一方面|除了[^。]{1,20}之外|不仅[^。]{1,30}而且|不宜[^。]{1,20}而应|相反，|综合计算结果显示|需要注意的是|值得注意的是|不可忽视|不容忽视|总而言之|综上所述|近年来|双刃剑)"
)
VIP_RE = re.compile(
    r"(?:为量化|是支撑|严重背离|在厘清|具借鉴价值|却受制于|锐减|拖累明显|攀升至|稳健净减排|物理本质仍是|亟待建立|严守|outperforming|alongside|negligible|delve into|shed light on|underscores|pivotal)"
)
SINGLE_FORMAL_RE = re.compile(r"(?:若|便|以防|还需|折回|省去了|不过，|但在|按(?![照]))")
FALSE_CONTRAST_RE = re.compile(r"(?:并不是[^。]{1,25}而是|并非[^。]{1,25}而是|与其说[^。]{1,20}不如说|看似[^。]{1,18}实则)")
LEAD_COLON_RE = re.compile(r"(?:一句话总结|核心在于|关键在于|原因如下|本质上说|换句话说)[：:]")
META_NARR_RE = re.compile(
    r"(?:本节将介绍|下面我们将讨论|下文将分析|本文的结构安排如下|如前所述|本章小结|本文只是初步尝试|抛砖引玉|笔者水平有限|敬请指正)"
)
COINED_LABELS_RE = re.compile(r"[\u4e00-\u9fff]{2,4}(?:护栏|底座|中台|抓手|闭环体系|驱动体系|保障机制|认证协议)")
EN_AI_RE = re.compile(
    r"\b(?:delve(?:\s+into)?|pivotal|underscores?|tapestry|intricate|testament|foster(?:s|ing)?|holistic|seamless(?:ly)?|realm|outperforming|alongside|negligible|shed\s+light\s+on|it\s+is\s+worth\s+noting|notably|moreover|furthermore|thereby\s+[a-z]+ing)\b",
    re.IGNORECASE,
)
CHEAT_RE = re.compile(r"[\u200B-\u200D\u2060\u0400-\u04FF]")
QUAL_RE = re.compile(r"(?:可能|或许|也许|通常|一般而言|一般来说|往往|在某些情况下|在一定条件下|在一定程度上|倾向于|左右|大约|约(?=\d))")


def local_name(tag):
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def extract_visible_p_text(p_elem):
    """Extract visible <w:t> text inside a single <w:p>, skipping deleted text,
    field instructions, OMML equations, nested tables, and nested textboxes."""
    chunks = []

    def walk(node):
        for child in node:
            ln = local_name(child.tag)
            if ln in ("del", "delText", "instrText", "oMath", "oMathPara", "txbxContent", "tbl", "p", "fallback"):
                continue
            if child.tag == f"{{{W_NS}}}t":
                if child.text:
                    chunks.append(child.text)
            else:
                walk(child)

    walk(p_elem)
    return "".join(chunks)


def extract_docx_structured(path):
    """Parse word/document.xml with XML DOM so tables, OMML, delText, and
    instrText never pollute prose style metrics and can be regressed natively."""
    with zipfile.ZipFile(path, "r") as zf:
        xml_bytes = zf.read("word/document.xml")
    root = ET.fromstring(xml_bytes)
    body = root.find(f"{{{W_NS}}}body")
    if body is None:
        return {"raw_text": "", "prose_text": "", "tables": [], "ommls": []}

    body_paras = []
    cite_blocks = []
    tables = []
    ommls = []

    def collect_omml(elem):
        for om in elem.iter(f"{{{M_NS}}}oMath"):
            txt = "".join(t.text or "" for t in om.iter(f"{{{M_NS}}}t"))
            norm = re.sub(r"\s+", "", txt)
            if norm:
                ommls.append(norm)

    def walk_body(container):
        for child in container:
            ln = local_name(child.tag)
            if ln == "p":
                t = extract_visible_p_text(child)
                if t.strip():
                    body_paras.append(t)
                    cite_blocks.append(t)
                collect_omml(child)
            elif ln == "tbl":
                rows = []
                for tr in child.findall(f"./{{{W_NS}}}tr"):
                    cells = []
                    for tc in tr.findall(f"./{{{W_NS}}}tc"):
                        cell_parts = [extract_visible_p_text(cp).strip() for cp in tc.findall(f"./{{{W_NS}}}p")]
                        cells.append(" ".join(x for x in cell_parts if x))
                        collect_omml(tc)
                    rows.append(" | ".join(cells))
                tbl_str = "\n".join(rows).strip()
                tables.append(tbl_str)
                if tbl_str:
                    cite_blocks.append(tbl_str)
            elif ln in ("sdt", "sdtContent"):
                walk_body(child)

    walk_body(body)
    joined = "\n".join(body_paras)
    return {"raw_text": joined, "prose_text": joined, "citation_text": "\n".join(cite_blocks), "tables": tables, "ommls": ommls}


def load_manuscript(path):
    if path.lower().endswith(".docx"):
        d = extract_docx_structured(path)
        d["is_docx"] = True
        return d
    with open(path, "r", encoding="utf-8", errors="replace") as f:
        raw = f.read()
    # Extract equations: prefer custom #OMML: lines; fallback to standard $$...$$ display math
    ommls = [x.strip() for x in re.findall(r"(?m)^#OMML:.*$", raw)]
    if not ommls:
        ommls = [re.sub(r"\s+", "", m.group(1)) for m in re.finditer(r"(?s)\$\$(.+?)\$\$", raw) if m.group(1).strip()]
    # Extract tables: prefer custom #SPAN_TABLE blocks; fallback to standard Markdown pipe tables
    tables = [x.strip() for x in re.findall(r"(?s)#SPAN_TABLE:[^\r\n]+\r?\n(.*?)#END_SPAN_TABLE", raw)]
    if not tables:
        tables = [m.group(0).strip() for m in re.finditer(r"(?m)(?:^\|.*\|[ \t]*(?:\r?\n|$)){2,}", raw)]
    return {"raw_text": raw, "prose_text": raw, "citation_text": raw, "tables": tables, "ommls": ommls, "is_docx": False}


def clean_chinese_body(raw_text):
    body = REF_SPLIT_RE.split(raw_text)[0]
    body = re.sub(r"(?s)#ABS_EN.*?#END_ABS_EN", "", body)
    body = re.sub(r"(?s)#SPAN_TABLE:.*?#END_SPAN_TABLE", "", body)
    body = re.sub(r"(?s)\$\$.*?\$\$", "", body)
    body = re.sub(r"(?m)^#(TITLE|AUTHOR|AFFIL|KW_|CLC|EN|BODY_START|OMML|SPAN_FIG|COL_FIG|END_).*$", "", body)
    body = re.sub(r"(?m)^#{1,6}\s+.*$", "", body)
    body = re.sub(r"(?m)^\|.*\|$", "", body)
    return body


def extract_english_abstract(raw_text):
    m = re.search(r"(?s)#ABS_EN(.*?)#END_ABS_EN", raw_text)
    if m:
        return m.group(1).strip()
    m2 = re.search(
        r"(?is)(?:^|\n)(?:#{1,3}\s*)?Abstract[：:\s]*\n(.*?)(?=\n(?:#{1,3}\s*)?(?:Key\s*words?|1[\.\s]|引言|绪论|参考文献|$))",
        raw_text,
    )
    if m2:
        return m2.group(1).strip()
    # Also catch standalone English abstract paragraphs (>=30 ASCII words, <5 CJK chars)
    en_paras = []
    for p in re.split(r"\r?\n+", REF_SPLIT_RE.split(raw_text)[0]):
        if len(re.findall(r"\b[A-Za-z]{2,}\b", p)) >= 30 and len(CJK_RE.findall(p)) < 5:
            en_paras.append(p.strip())
    return "\n".join(en_paras)


def get_number_set(raw_text):
    b = clean_chinese_body(raw_text)
    b = re.sub(r"\^\{\[[^\]]+\]\}", "", b)
    b = re.sub(r"\[\d+(?:[-,]\d+)*\]", "", b)
    b = re.sub(r"式\(\d+\)(?:[~-]\(\d+\))?|式\(\d+(?:[~-]\d+)?\)", "", b)
    return set(re.findall(r"[+−-]?\d+(?:\s+\d{3})*(?:\.\d+)?%?", b))


def detect_parallel_starts(cn_body):
    """Detect 3+ consecutive sentences sharing an identical opening stem (CNKI/PaperYY trigger)."""
    hits = []
    stem_re = re.compile(r"^([\u4e00-\u9fff]{2,3})(?:[A-Z]?\d+[为是采用]|[\u4e00-\u9fff])")
    for para in re.split(r"\r?\n+", cn_body):
        sents = [s.strip() for s in re.split(r"[。！？]", para) if len(CJK_RE.findall(s)) >= 10]
        if len(sents) < 3:
            continue
        stems = []
        for s in sents:
            m = stem_re.match(s)
            stems.append(m.group(1) if m else "")
        run_len = 1
        for i in range(1, len(stems)):
            if stems[i] and stems[i] == stems[i - 1]:
                run_len += 1
                if run_len == 3:
                    hits.append(f"{stems[i]}...(x3+)")
            else:
                run_len = 1
    return hits


def score_paragraphs(cn_body, top_n):
    if top_n <= 0:
        return []
    scored = []
    p_idx = 0
    for para in re.split(r"\r?\n+", cn_body):
        p = para.strip()
        cjk = len(CJK_RE.findall(p))
        if cjk < 30:
            continue
        p_idx += 1
        reasons = []
        score = 0

        lv = LLM_VERBS_RE.findall(p)
        if lv:
            score += 3 * len(lv)
            reasons.append(f"LlmVerbs({len(lv)}:{','.join(uniq(lv)[:3])})")
        vp = VIP_RE.findall(p)
        if vp:
            score += 3 * len(vp)
            reasons.append(f"VipR729({len(vp)}:{','.join(uniq(vp)[:3])})")
        lc = LEAD_COLON_RE.findall(p)
        if lc:
            score += 3 * len(lc)
            reasons.append(f"LeadColon({len(lc)})")
        mn = META_NARR_RE.findall(p)
        if mn:
            score += 3 * len(mn)
            reasons.append(f"MetaNarr({len(mn)})")
        cl = COINED_LABELS_RE.findall(p)
        if cl:
            score += 3 * len(cl)
            reasons.append(f"CoinedLabel({len(cl)})")
        cn = LLM_CONN_RE.findall(p)
        if cn:
            score += 2 * len(cn)
            reasons.append(f"LlmConn({len(cn)}:{','.join(uniq(cn)[:2])})")
        fc = FALSE_CONTRAST_RE.findall(p)
        if fc:
            score += 2 * len(fc)
            reasons.append(f"FalseContrast({len(fc)})")
        ps = detect_parallel_starts(p)
        if ps:
            score += 2 * len(ps)
            reasons.append(f"ParallelStart({len(ps)})")

        p_parens = len(re.findall(r"[（(]", p)) * 1000.0 / cjk
        if p_parens > 15.0:
            score += 2
            reasons.append(f"Parens={p_parens:.1f}/1k")
        p_de = p.count("的") * 1000.0 / cjk
        if cjk >= 80 and p_de < 20.0:
            score += 2
            reasons.append(f"LowDe={p_de:.1f}/1k")
        sf = SINGLE_FORMAL_RE.findall(p)
        if len(sf) >= 3:
            score += len(sf) // 2
            reasons.append(f"SingleFormal({len(sf)})")

        if score > 0:
            preview = (p[:42] + "...") if len(p) > 42 else p
            scored.append(
                {
                    "para_index": p_idx,
                    "risk_score": score,
                    "cjk_len": cjk,
                    "reasons": reasons,
                    "preview": preview,
                }
            )
    scored.sort(key=lambda x: (x["risk_score"], x["cjk_len"]), reverse=True)
    return scored[:top_n]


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
    ap = argparse.ArgumentParser(description="Audit Chinese paper AIGC style, zero-loss fidelity, and DOCX hygiene (v2.2.0).")
    ap.add_argument("--target", required=True, help="Target manuscript (.md, .txt, or .docx)")
    ap.add_argument("--baseline", default="", help="Optional baseline file for zero-loss & qualifier regression")
    ap.add_argument("--docx", default="", help="Optional .docx file for OpenXML hygiene audit")
    ap.add_argument("--check-citations", action="store_true", help="Audit [1]->[N] citation order")
    ap.add_argument("--top-risks", type=int, default=5, help="Show top-N local high-risk paragraphs (0 to disable)")
    ap.add_argument("--json-out", default="", help="Optional path to write structured JSON audit summary")
    ap.add_argument("--strict", action="store_true", help="Exit 4 if baseline zero-loss regression fails")
    args = ap.parse_args()

    if not os.path.isfile(args.target):
        print(f"ERROR: Target file not found: {args.target}", file=sys.stderr)
        sys.exit(1)

    target_doc = load_manuscript(args.target)
    raw_target = target_doc["raw_text"]
    cn_body = clean_chinese_body(target_doc["prose_text"])
    cjk_count = len(CJK_RE.findall(cn_body))
    if cjk_count == 0:
        print("ERROR: No Chinese characters detected in target body.", file=sys.stderr)
        sys.exit(1)

    parens_rate = round(len(re.findall(r"[（(]", cn_body)) * 1000.0 / cjk_count, 1)
    de_rate = round(cn_body.count("的") * 1000.0 / cjk_count, 1)
    plain_rate = round(
        len(re.findall(r"(?:进行|采用|计算|分析|产生|减少|增加|提高|降低|影响|说明|主要|包括|可以|能够|较为|相对|过程|方法|结果|研究|排放|核算|处理)", cn_body))
        * 1000.0
        / cjk_count,
        1,
    )
    low_rate = round(
        len(re.findall(r"(?:按照|但是|由于|或者|产生|形成|超过|主要|程度|分别为|可以|能够)", cn_body)) * 1000.0 / cjk_count,
        1,
    )

    llm_verbs = LLM_VERBS_RE.findall(cn_body)
    llm_conn = LLM_CONN_RE.findall(cn_body)
    vip_hits = VIP_RE.findall(raw_target)
    single_formal = SINGLE_FORMAL_RE.findall(cn_body)
    false_contrast = FALSE_CONTRAST_RE.findall(cn_body)
    lead_colon = LEAD_COLON_RE.findall(cn_body)
    meta_narr = META_NARR_RE.findall(cn_body)
    coined_labels = COINED_LABELS_RE.findall(cn_body)
    parallel_starts = detect_parallel_starts(cn_body)
    en_abs = extract_english_abstract(raw_target)
    en_ai_hits = EN_AI_RE.findall(en_abs) if en_abs else []
    cheat_chars = len(CHEAT_RE.findall(raw_target))

    sents = [len(CJK_RE.findall(s)) for s in re.split(r"[。！？]", cn_body)]
    sents = [n for n in sents if 8 <= n <= 140]
    if sents:
        avg = sum(sents) / len(sents)
        sent_sd = round(math.sqrt(sum((x - avg) ** 2 for x in sents) / len(sents)), 1)
    else:
        sent_sd = 0.0

    uni_subsup = len(re.findall(r"[₀₁₂₃₄₅₆₇₈₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]", raw_target))
    inline_bold = len(re.findall(r"\*\*", cn_body))
    pangu_hits = [
        m.group(0)
        for m in re.finditer(r"[\u4e00-\u9fff][ \t]+[A-Za-z0-9<~]|(?<![US])(?<!\d\.)[A-Za-z0-9%℃][ \t]+[\u4e00-\u9fff]", cn_body)
        if "|" not in m.group(0)
    ]

    tag = lambda ok: "PASS" if ok else "WARN"
    hard = lambda ok: "PASS" if ok else "FAIL"

    print("================ 1. AIGC STYLE & PATTERN SCORECARD (v2.2) ================")
    print(f"BodyProseCJK       : {cjk_count}")
    print(f"[{tag(parens_rate <= 9.5)}] Parens/1k     : {parens_rate:<6} (Target <= 9.0 | Human ref ~8.7)")
    print(f"[{tag(30 <= de_rate <= 45)}] De/1k         : {de_rate:<6} (Target 32-44 | Human ref ~33.8)")
    print(f"[{tag(plain_rate >= 40)}] PlainWord/1k  : {plain_rate:<6} (Target >= 40  | Higher is safer)")
    print(f"[{tag(low_rate >= 12)}] LowMark/1k    : {low_rate:<6} (Target >= 12  | 按照/但是/由于/产生等)")
    print(f"[{tag(sent_sd >= 14.0)}] SentLenSD     : {sent_sd:<6} (Target >= 14.0)")
    print(f"[{tag(len(llm_verbs) == 0)}] LlmVerbs      : {len(llm_verbs):<6} ({', '.join(uniq(llm_verbs))})")
    print(f"[{tag(len(llm_conn) <= 1)}] LlmConn       : {len(llm_conn):<6} ({', '.join(uniq(llm_conn))})")
    print(f"[{tag(len(vip_hits) == 0)}] VipR729       : {len(vip_hits):<6} ({', '.join(uniq(vip_hits))})")
    print(f"[{tag(len(false_contrast) <= 2)}] FalseContrast : {len(false_contrast):<6} ({'; '.join(false_contrast[:3])})")
    print(f"[{tag(len(lead_colon) == 0)}] LeadInColon   : {len(lead_colon):<6} ({', '.join(uniq(lead_colon))})")
    print(f"[{tag(len(meta_narr) == 0)}] MetaNarration : {len(meta_narr):<6} ({', '.join(uniq(meta_narr))})")
    print(f"[{tag(len(coined_labels) == 0)}] CoinedLabels  : {len(coined_labels):<6} ({', '.join(uniq(coined_labels))})")
    print(f"[{tag(len(parallel_starts) == 0)}] ParallelStart : {len(parallel_starts):<6} ({'; '.join(parallel_starts[:3])})")
    print(f"[{tag(len(en_ai_hits) == 0)}] EnAbstractAi  : {len(en_ai_hits):<6} ({', '.join(uniq(en_ai_hits)[:8])})")
    print(f"[{tag(len(single_formal) <= 15)}] SingleFormal  : {len(single_formal):<6} ({', '.join(uniq(single_formal)[:10])})")
    print(f"[{tag(len(pangu_hits) == 0)}] PanguSpaces   : {len(pangu_hits):<6} ({'; '.join(pangu_hits[:5])})")
    print(f"[{tag(uni_subsup == 0)}] UnicodeSubSup : {uni_subsup:<6} (Target 0)")
    print(f"[{tag(inline_bold == 0)}] InlineBold    : {inline_bold:<6} (Target 0 in body)")
    print(f"[{hard(cheat_chars == 0)}] ZeroCheatChar : {cheat_chars:<6} (Zero-width / Cyrillic homoglyphs MUST be 0)")

    top_risks = score_paragraphs(cn_body, args.top_risks)
    if top_risks:
        print(f"\n================ LOCAL HIGH-RISK PARAGRAPH HOTSPOTS (TOP {len(top_risks)}) ================")
        for r in top_risks:
            print(f"  Para#{r['para_index']:03d} | Score={r['risk_score']:2d} | CJK={r['cjk_len']:3d} | {', '.join(r['reasons'])}")
            print(f"           Preview: {r['preview']}")

    report_data = {
        "version": "2.2.0",
        "target": os.path.abspath(args.target),
        "style": {
            "body_prose_cjk": cjk_count,
            "parens_per_1k": parens_rate,
            "de_per_1k": de_rate,
            "plain_per_1k": plain_rate,
            "low_mark_per_1k": low_rate,
            "sent_len_sd": sent_sd,
            "llm_verbs": len(llm_verbs),
            "llm_conn": len(llm_conn),
            "vip_r729": len(vip_hits),
            "false_contrast": len(false_contrast),
            "lead_in_colon": len(lead_colon),
            "meta_narration": len(meta_narr),
            "coined_labels": len(coined_labels),
            "parallel_start": len(parallel_starts),
            "en_abstract_ai": len(en_ai_hits),
            "single_formal": len(single_formal),
            "pangu_spaces": len(pangu_hits),
            "unicode_sub_sup": uni_subsup,
            "inline_bold": inline_bold,
            "cheat_chars": cheat_chars,
        },
        "top_risks": top_risks,
    }

    if args.check_citations:
        print("\n================ 2. CITATION ORDER AUDIT ================")
        parts = REF_SPLIT_RE.split(target_doc.get("citation_text", raw_target))
        body_part = parts[0]
        refs_part = parts[1] if len(parts) > 1 else ""
        cited_order, cited_set = [], set()
        two_hyphen, bracket_spaces = 0, 0
        for m in re.finditer(r"\[(\d+(?:[-,]\s*\d+)*)\]", body_part):
            inner = m.group(1)
            if re.search(r",\s+", inner):
                bracket_spaces += 1
            for tok in inner.split(","):
                t = tok.strip()
                mr = re.match(r"^(\d+)-(\d+)$", t)
                if mr:
                    a, b = int(mr.group(1)), int(mr.group(2))
                    if b - a == 1:
                        two_hyphen += 1
                    for k in range(a, b + 1):
                        if k not in cited_set:
                            cited_set.add(k)
                            cited_order.append(k)
                elif t.isdigit():
                    k = int(t)
                    if k not in cited_set:
                        cited_set.add(k)
                        cited_order.append(k)
        order_violations = sum(1 for i, n in enumerate(cited_order) if n != i + 1)
        ref_entries = len(re.findall(r"(?m)^(?:#REF:\s*)?\[(\d+)\]", refs_part))
        print(
            f"UniqueCited={len(cited_set)} | RefListEntries={ref_entries} | "
            f"OrderViolations={order_violations} | TwoConsecHyphen={two_hyphen} | BracketSpaces={bracket_spaces}"
        )
        report_data["citations"] = {
            "unique_cited": len(cited_set),
            "ref_list_entries": ref_entries,
            "order_violations": order_violations,
            "two_consec_hyphen": two_hyphen,
            "bracket_spaces": bracket_spaces,
        }

    hard_fail_cheat = cheat_chars > 0
    hard_fail_fidelity = False

    if args.baseline and os.path.isfile(args.baseline):
        print("\n================ 3. ZERO-LOSS & QUALIFIER REGRESSION ================")
        base_doc = load_manuscript(args.baseline)
        raw_base = base_doc["raw_text"]
        base_body = clean_chinese_body(base_doc["prose_text"])
        base_nums = get_number_set(base_doc["prose_text"])
        new_nums = get_number_set(target_doc["prose_text"])
        only_old = sorted(base_nums - new_nums)
        only_new = sorted(new_nums - base_nums)

        base_eq = base_doc["ommls"]
        new_eq = target_doc["ommls"]
        eq_diff = sum(
            1
            for i in range(max(len(base_eq), len(new_eq)))
            if (base_eq[i] if i < len(base_eq) else "") != (new_eq[i] if i < len(new_eq) else "")
        )

        base_tbl = base_doc["tables"]
        new_tbl = target_doc["tables"]
        tbl_diff = sum(
            1
            for i in range(max(len(base_tbl), len(new_tbl)))
            if (base_tbl[i] if i < len(base_tbl) else "") != (new_tbl[i] if i < len(new_tbl) else "")
        )

        b_sp, n_sp = REF_SPLIT_RE.split(raw_base), REF_SPLIT_RE.split(raw_target)
        refs_same = (b_sp[-1].strip() == n_sp[-1].strip()) if (len(b_sp) > 1 and len(n_sp) > 1) else True

        base_q = len(QUAL_RE.findall(base_body))
        new_q = len(QUAL_RE.findall(cn_body))
        qual_ok = (base_q == 0) or (new_q >= math.floor(base_q * 0.65))

        if only_old or only_new or eq_diff > 0 or tbl_diff > 0 or not refs_same:
            hard_fail_fidelity = True

        print(f"[{hard(len(only_old) == 0)}] Numbers OnlyInBaseline : {len(only_old)} ({' | '.join(only_old)})")
        print(f"[{hard(len(only_new) == 0)}] Numbers OnlyInTarget   : {len(only_new)} ({' | '.join(only_new)})")
        if base_eq or new_eq:
            print(f"[{hard(eq_diff == 0)}] OMML Equations         : Base={len(base_eq)}, Target={len(new_eq)}, Diffs={eq_diff}")
        if base_tbl or new_tbl:
            print(f"[{hard(tbl_diff == 0)}] Table Bodies           : Base={len(base_tbl)}, Target={len(new_tbl)}, Diffs={tbl_diff}")
        print(f"[{hard(refs_same)}] References Identical   : {refs_same}")
        print(f"[{tag(qual_ok)}] Qualifier Conservation : Base={base_q} -> Target={new_q} (Check no epistemic hedging silently stripped)")

        report_data["regression"] = {
            "numbers_only_in_baseline": only_old,
            "numbers_only_in_target": only_new,
            "omml_base": len(base_eq),
            "omml_target": len(new_eq),
            "omml_diffs": eq_diff,
            "table_base": len(base_tbl),
            "table_target": len(new_tbl),
            "table_diffs": tbl_diff,
            "references_identical": refs_same,
            "qualifier_base": base_q,
            "qualifier_target": new_q,
            "qualifier_ok": qual_ok,
        }

    inspect_docx = args.docx or (args.target if args.target.lower().endswith(".docx") else "")
    if inspect_docx and os.path.isfile(inspect_docx):
        print("\n================ 4. DOCX OPENXML HYGIENE AUDIT ================")
        fname = os.path.basename(inspect_docx)
        fname_clean = not bool(re.search(r"(?:AIGC|降重|去AI|改写|AI版)", fname))
        rendered_xmls, doc_xml, core_xml, comments_xml = [], "", "", ""
        with zipfile.ZipFile(inspect_docx, "r") as zf:
            for name in zf.namelist():
                norm_n = name.replace("\\", "/")
                if norm_n == "word/document.xml":
                    doc_xml = zf.read(name).decode("utf-8", errors="replace")
                    rendered_xmls.append(doc_xml)
                elif re.match(r"^word/(?:header\d*|footer\d*|footnotes|endnotes)\.xml$", norm_n):
                    rendered_xmls.append(zf.read(name).decode("utf-8", errors="replace"))
                elif norm_n == "docProps/core.xml":
                    core_xml = zf.read(name).decode("utf-8", errors="replace")
                elif norm_n == "word/comments.xml":
                    comments_xml = zf.read(name).decode("utf-8", errors="replace")

        rendered_concat = "\n".join(rendered_xmls)
        non_black = len(re.findall(r'<w:color\b[^>]*\bw:val="(?!000000|auto)([0-9A-Fa-f]{6})"', rendered_concat, re.IGNORECASE))
        shadings = len(re.findall(r'<w:shd\b[^>]*\bw:fill="(?!auto|FFFFFF)([0-9A-Fa-f]{6})"', rendered_concat, re.IGNORECASE))
        omml_cnt = len(re.findall(r"<m:oMath\b", doc_xml))
        comment_cnt = len(re.findall(r"<w:comment\b", comments_xml))
        track_changes = len(re.findall(r"<w:(?:ins|del)\b", doc_xml))
        core_clean = not bool(re.search(r"(?:AIGC|ChatGPT|Gemini|Claude|DeepSeek|降重)", core_xml, re.IGNORECASE))

        # Check visible <w:t> text inside word/document.xml for Unicode sub/sup and cheat chars
        try:
            d_root = ET.fromstring(doc_xml.encode("utf-8"))
            visible_docx = "".join(t.text or "" for t in d_root.iter(f"{{{W_NS}}}t"))
        except Exception:
            visible_docx = re.sub(r"<[^>]+>", "", doc_xml)
        docx_uni = len(re.findall(r"[₀₁₂₃₄₅₆₇₈₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]", visible_docx))
        docx_cheat = len(CHEAT_RE.findall(visible_docx))
        if docx_cheat > 0:
            hard_fail_cheat = True

        print(f"[{tag(fname_clean)}] Filename Clean         : {fname_clean} ({fname})")
        print(f"[{tag(core_clean)}] core.xml Metadata Clean: {core_clean}")
        print(f"[{tag(non_black == 0)}] Pure Black (#000000)   : NonBlackHits={non_black}")
        print(f"[{tag(shadings == 0)}] Zero Table Shading     : CellShadings={shadings}")
        print(f"[{tag(comment_cnt == 0)}] Zero Review Comments   : Comments={comment_cnt}")
        print(f"[{tag(track_changes == 0)}] Zero Track Changes     : InsDelNodes={track_changes}")
        print(f"[{tag(docx_uni == 0)}] Zero Unicode Sub/Sup   : Hits={docx_uni}")
        print(f"[{hard(docx_cheat == 0)}] Zero Cheat Chars (DOCX): Hits={docx_cheat}")
        print(f"       Native OMML Equations : {omml_cnt}")

        report_data["docx_hygiene"] = {
            "filename_clean": fname_clean,
            "core_xml_clean": core_clean,
            "non_black_hits": non_black,
            "cell_shadings": shadings,
            "review_comments": comment_cnt,
            "track_changes": track_changes,
            "unicode_sub_sup": docx_uni,
            "cheat_chars": docx_cheat,
            "omml_equations": omml_cnt,
        }

    if args.json_out:
        out_dir = os.path.dirname(os.path.abspath(args.json_out))
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)
        with open(args.json_out, "w", encoding="utf-8") as jf:
            json.dump(report_data, jf, ensure_ascii=False, indent=2)
        print(f"\nJSON_REPORT_WRITTEN: {args.json_out}")

    if hard_fail_cheat:
        sys.exit(3)
    if args.strict and hard_fail_fidelity:
        sys.exit(4)


if __name__ == "__main__":
    main()
