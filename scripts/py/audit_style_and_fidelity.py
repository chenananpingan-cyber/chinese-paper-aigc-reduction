#!/usr/bin/env python3
"""
Cross-platform (macOS/Linux/Windows) zero-dependency auditor for Chinese academic
papers (.md / .txt / .docx):
  1) 17-item empirical AIGC style & Chinese AI-pattern scorecard + anti-cheat guard
  2) Optional GB/T 7714 [1]->[N] sequential citation audit
  3) Optional zero-loss + epistemic qualifier conservation regression vs baseline
  4) Optional Word (.docx) OpenXML hygiene audit
Standard library only.
"""
import argparse
import math
import os
import re
import sys
import zipfile


CJK_RE = re.compile(r"[\u4e00-\u9fff]")
REF_SPLIT_RE = re.compile(r"(?m)^(?:#{1,3}\s*)?参考文献[：:]?\s*$")


def read_manuscript_text(path):
    if path.lower().endswith(".docx"):
        with zipfile.ZipFile(path, "r") as zf:
            xml = zf.read("word/document.xml").decode("utf-8", errors="replace")
        xml = xml.replace("</w:p>", "\n")
        return re.sub(r"<[^>]+>", "", xml)
    with open(path, "r", encoding="utf-8", errors="replace") as f:
        return f.read()


def clean_chinese_body(raw_text):
    body = REF_SPLIT_RE.split(raw_text)[0]
    body = re.sub(r"(?s)#ABS_EN.*?#END_ABS_EN", "", body)
    body = re.sub(r"(?s)#SPAN_TABLE:.*?#END_SPAN_TABLE", "", body)
    body = re.sub(r"(?m)^#(TITLE|AUTHOR|AFFIL|KW_|CLC|EN|BODY_START|OMML|SPAN_FIG|COL_FIG|END_).*$", "", body)
    body = re.sub(r"(?m)^#{1,6}\s+.*$", "", body)
    body = re.sub(r"(?m)^\|.*\|$", "", body)
    return body


def get_number_set(raw_text):
    b = clean_chinese_body(raw_text)
    b = re.sub(r"\^\{\[[^\]]+\]\}", "", b)
    b = re.sub(r"\[\d+(?:[-,]\d+)*\]", "", b)
    b = re.sub(r"式\(\d+\)(?:[~-]\(\d+\))?|式\(\d+(?:[~-]\d+)?\)", "", b)
    return set(re.findall(r"[+−-]?\d+(?:\s+\d{3})*(?:\.\d+)?%?", b))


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
    ap = argparse.ArgumentParser(description="Audit Chinese paper AIGC style, zero-loss fidelity, and DOCX hygiene.")
    ap.add_argument("--target", required=True, help="Target manuscript (.md, .txt, or .docx)")
    ap.add_argument("--baseline", default="", help="Optional baseline file for zero-loss & qualifier regression")
    ap.add_argument("--docx", default="", help="Optional .docx file for OpenXML hygiene audit")
    ap.add_argument("--check-citations", action="store_true", help="Audit [1]->[N] citation order")
    args = ap.parse_args()

    if not os.path.isfile(args.target):
        print(f"ERROR: Target file not found: {args.target}", file=sys.stderr)
        sys.exit(1)

    raw_target = read_manuscript_text(args.target)
    cn_body = clean_chinese_body(raw_target)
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

    llm_verbs = re.findall(r"(?:阻滞|削弱|瓦解|撑裂|抢占|压低|推高|耗损|归集|折算|标定|避开|剥离|耦合|依托|骤降|回落|持平|逸散|对标|简记|赋能|夯实|倒逼|掣肘|凸显|彰显|打造|深耕|破局)", cn_body)
    llm_conn = re.findall(r"(?:针对这一问题|在此基础上|以期为|另一方面|除了[^。]{1,20}之外|不仅[^。]{1,30}而且|不宜[^。]{1,20}而应|相反，|综合计算结果显示|需要注意的是|值得注意的是|不可忽视|不容忽视|总而言之|综上所述|近年来|双刃剑)", cn_body)
    vip_hits = re.findall(r"(?:为量化|是支撑|严重背离|在厘清|具借鉴价值|却受制于|锐减|拖累明显|攀升至|稳健净减排|物理本质仍是|亟待建立|严守|outperforming|alongside|negligible|delve into|shed light on|underscores|pivotal)", raw_target)
    single_formal = re.findall(r"(?:若|便|以防|还需|折回|省去了|不过，|但在|按(?![照]))", cn_body)
    false_contrast = re.findall(r"(?:并不是[^。]{1,25}而是|并非[^。]{1,25}而是|与其说[^。]{1,20}不如说|看似[^。]{1,18}实则)", cn_body)
    lead_colon = re.findall(r"(?:一句话总结|核心在于|关键在于|原因如下|本质上说|换句话说)[：:]", cn_body)
    meta_narr = re.findall(r"(?:本节将介绍|下面我们将讨论|下文将分析|本文的结构安排如下|如前所述|本章小结|本文只是初步尝试|抛砖引玉|笔者水平有限|敬请指正)", cn_body)
    coined_labels = re.findall(r"[\u4e00-\u9fff]{2,4}(?:护栏|底座|中台|抓手|闭环体系|驱动体系|保障机制|认证协议)", cn_body)
    cheat_chars = len(re.findall(r"[\u200B-\u200D\u2060\u0400-\u04FF]", raw_target))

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

    print("================ 1. AIGC STYLE & PATTERN SCORECARD (v2.1) ================")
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
    print(f"[{tag(len(single_formal) <= 15)}] SingleFormal  : {len(single_formal):<6} ({', '.join(uniq(single_formal)[:10])})")
    print(f"[{tag(len(pangu_hits) == 0)}] PanguSpaces   : {len(pangu_hits):<6} ({'; '.join(pangu_hits[:5])})")
    print(f"[{tag(uni_subsup == 0)}] UnicodeSubSup : {uni_subsup:<6} (Target 0)")
    print(f"[{tag(inline_bold == 0)}] InlineBold    : {inline_bold:<6} (Target 0 in body)")
    print(f"[{hard(cheat_chars == 0)}] ZeroCheatChar : {cheat_chars:<6} (Zero-width / Cyrillic homoglyphs MUST be 0)")

    if args.check_citations:
        print("\n================ 2. CITATION ORDER AUDIT ================")
        parts = REF_SPLIT_RE.split(raw_target)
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

    hard_fail = cheat_chars > 0

    if args.baseline and os.path.isfile(args.baseline):
        print("\n================ 3. ZERO-LOSS & QUALIFIER REGRESSION ================")
        raw_base = read_manuscript_text(args.baseline)
        base_body = clean_chinese_body(raw_base)
        base_nums = get_number_set(raw_base)
        new_nums = get_number_set(raw_target)
        only_old = sorted(base_nums - new_nums)
        only_new = sorted(new_nums - base_nums)

        base_eq = [x.strip() for x in re.findall(r"(?m)^#OMML:.*$", raw_base)]
        new_eq = [x.strip() for x in re.findall(r"(?m)^#OMML:.*$", raw_target)]
        eq_diff = sum(1 for i in range(max(len(base_eq), len(new_eq))) if (base_eq[i] if i < len(base_eq) else "") != (new_eq[i] if i < len(new_eq) else ""))

        base_tbl = [x.strip() for x in re.findall(r"(?s)#SPAN_TABLE:[^\r\n]+\r?\n(.*?)#END_SPAN_TABLE", raw_base)]
        new_tbl = [x.strip() for x in re.findall(r"(?s)#SPAN_TABLE:[^\r\n]+\r?\n(.*?)#END_SPAN_TABLE", raw_target)]
        tbl_diff = sum(1 for i in range(max(len(base_tbl), len(new_tbl))) if (base_tbl[i] if i < len(base_tbl) else "") != (new_tbl[i] if i < len(new_tbl) else ""))

        b_sp, n_sp = REF_SPLIT_RE.split(raw_base), REF_SPLIT_RE.split(raw_target)
        refs_same = (b_sp[-1].strip() == n_sp[-1].strip()) if (len(b_sp) > 1 and len(n_sp) > 1) else True

        qual_re = r"(?:可能|或许|也许|通常|一般而言|一般来说|往往|在某些情况下|在一定条件下|在一定程度上|倾向于|左右|大约|约(?=\d))"
        base_q = len(re.findall(qual_re, base_body))
        new_q = len(re.findall(qual_re, cn_body))
        qual_ok = (base_q == 0) or (new_q >= math.floor(base_q * 0.65))

        print(f"[{hard(len(only_old) == 0)}] Numbers OnlyInBaseline : {len(only_old)} ({' | '.join(only_old)})")
        print(f"[{hard(len(only_new) == 0)}] Numbers OnlyInTarget   : {len(only_new)} ({' | '.join(only_new)})")
        if base_eq or new_eq:
            print(f"[{hard(eq_diff == 0)}] OMML Equations         : Base={len(base_eq)}, Target={len(new_eq)}, Diffs={eq_diff}")
        if base_tbl or new_tbl:
            print(f"[{hard(tbl_diff == 0)}] Table Bodies           : Base={len(base_tbl)}, Target={len(new_tbl)}, Diffs={tbl_diff}")
        print(f"[{hard(refs_same)}] References Identical   : {refs_same}")
        print(f"[{tag(qual_ok)}] Qualifier Conservation : Base={base_q} -> Target={new_q} (Check no epistemic hedging silently stripped)")

    inspect_docx = args.docx or (args.target if args.target.lower().endswith(".docx") else "")
    if inspect_docx and os.path.isfile(inspect_docx):
        print("\n================ 4. DOCX OPENXML HYGIENE AUDIT ================")
        fname = os.path.basename(inspect_docx)
        fname_clean = not bool(re.search(r"(?:AIGC|降重|去AI|改写|AI版)", fname))
        all_xml, doc_xml, core_xml = [], "", ""
        with zipfile.ZipFile(inspect_docx, "r") as zf:
            for name in zf.namelist():
                if name.endswith((".xml", ".rels")):
                    t = zf.read(name).decode("utf-8", errors="replace")
                    all_xml.append(t)
                    if name == "word/document.xml":
                        doc_xml = t
                    elif name == "docProps/core.xml":
                        core_xml = t
        concat = "\n".join(all_xml)
        non_black = len(re.findall(r'w:color="(?!000000|auto)([^"]+)"|w:val="(?!000000)([0-9A-Fa-f]{6})"', concat))
        shadings = len(re.findall(r"<w:shd\b", concat))
        omml_cnt = len(re.findall(r"<m:oMath>", doc_xml))
        core_clean = not bool(re.search(r"(?:AIGC|ChatGPT|Gemini|Claude|DeepSeek|降重)", core_xml))
        plain_docx = re.sub(r"<[^>]+>", "", doc_xml)
        docx_uni = len(re.findall(r"[₀₁₂₃₄₅₆₇₈₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]", plain_docx))
        docx_cheat = len(re.findall(r"[\u200B-\u200D\u2060\u0400-\u04FF]", plain_docx))
        if docx_cheat > 0:
            hard_fail = True

        print(f"[{tag(fname_clean)}] Filename Clean         : {fname_clean} ({fname})")
        print(f"[{tag(core_clean)}] core.xml Metadata Clean: {core_clean}")
        print(f"[{tag(non_black == 0)}] Pure Black (#000000)   : NonBlackHits={non_black}")
        print(f"[{tag(shadings == 0)}] Zero Table Shading     : CellShadings={shadings}")
        print(f"[{tag(docx_uni == 0)}] Zero Unicode Sub/Sup   : Hits={docx_uni}")
        print(f"[{hard(docx_cheat == 0)}] Zero Cheat Chars (DOCX): Hits={docx_cheat}")
        print(f"       Native OMML Equations : {omml_cnt}")

    if hard_fail:
        sys.exit(3)


if __name__ == "__main__":
    main()
