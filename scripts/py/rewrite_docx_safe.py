#!/usr/bin/env python3
"""
Cross-platform (macOS/Linux/Windows) zero-dependency OOXML safe text rewriter
for Word (.docx) files (v2.2.0).
- Modifies ONLY direct/non-nested <w:t> text nodes in word/document.xml
  (never swallows nested <w:txbxContent>, <w:tbl>, <m:oMath>, <w:delText>, or <w:instrText>).
- Guards against flattening superscript/subscript (<w:vertAlign>), Word fields
  (<w:fldChar> / <w:fldSimple>, e.g., EndNote/NoteExpress/Zotero citations & cross-refs),
  and hyperlinks (<w:hyperlink>).
- Supports --dry-run preview, --strict all-or-nothing atomic gate, multi-paragraph
  ambiguity warnings, and non-clobbering .bak backups.
- Preserves original ZIP compression types and ISO/IEC 29500 forward-slash paths.
Standard library only.
"""
import argparse
import datetime
import json
import os
import re
import shutil
import sys
import zipfile
import xml.etree.ElementTree as ET


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
NS_MAP = {
    "w": W_NS,
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
}
for _pfx, _uri in NS_MAP.items():
    ET.register_namespace(_pfx, _uri)


def local_name(tag):
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def set_t_text(t_elem, val):
    t_elem.text = val
    if val and (val.startswith(" ") or val.endswith(" ")):
        t_elem.set(f"{{{XML_NS}}}space", "preserve")


def collect_own_t_meta(p_elem):
    """Collect direct/non-nested <w:t> nodes belonging strictly to p_elem along with
    per-node protection metadata: (t_elem, has_vert_align, in_field, hyperlink_id)."""
    items = []
    state = {"field_depth": 0, "hl_seq": 0}

    def run_has_vert_align(r_elem):
        rpr = r_elem.find(f"{{{W_NS}}}rPr")
        return rpr is not None and rpr.find(f"{{{W_NS}}}vertAlign") is not None

    def walk(node, in_simple_fld=False, hl_id=0, cur_vert=False):
        for child in node:
            ln = local_name(child.tag)
            if ln in ("del", "delText", "instrText", "oMath", "oMathPara", "txbxContent", "tbl", "p", "fallback"):
                continue
            if ln == "fldChar":
                ftype = child.get(f"{{{W_NS}}}fldCharType", "")
                if ftype == "begin":
                    state["field_depth"] += 1
                elif ftype == "end":
                    state["field_depth"] = max(0, state["field_depth"] - 1)
                continue
            if ln == "fldSimple":
                walk(child, in_simple_fld=True, hl_id=hl_id, cur_vert=cur_vert)
            elif ln == "hyperlink":
                state["hl_seq"] += 1
                walk(child, in_simple_fld=in_simple_fld, hl_id=state["hl_seq"], cur_vert=cur_vert)
            elif ln == "r":
                va = run_has_vert_align(child)
                walk(child, in_simple_fld=in_simple_fld, hl_id=hl_id, cur_vert=va)
            elif child.tag == f"{{{W_NS}}}t":
                items.append(
                    {
                        "node": child,
                        "vert": cur_vert,
                        "field": in_simple_fld or (state["field_depth"] > 0),
                        "hl": hl_id,
                    }
                )
            else:
                walk(child, in_simple_fld=in_simple_fld, hl_id=hl_id, cur_vert=cur_vert)

    walk(p_elem)
    return items


def paragraph_plain_text(p_elem):
    return "".join((it["node"].text or "") for it in collect_own_t_meta(p_elem))


def replace_in_paragraph(p_elem, old_text, new_text, allow_styled=False):
    meta = collect_own_t_meta(p_elem)
    if not meta:
        return "MISS"
    full = "".join((it["node"].text or "") for it in meta)
    idx = full.find(old_text)
    if idx < 0:
        return "MISS"

    char_map = []
    for ni, it in enumerate(meta):
        for ci in range(len(it["node"].text or "")):
            char_map.append((ni, ci))

    start_ni, start_off = char_map[idx]
    end_ni, end_off = char_map[idx + len(old_text) - 1]
    span = meta[start_ni : end_ni + 1]

    if not allow_styled:
        # 1) Never silently edit inside/across Word fields (EndNote/NoteExpress/Zotero/cross-ref)
        for it in span:
            if it["field"]:
                return f"STYLED_GUARD:field:{it['node'].text or ''}"
        # 2) Never cross hyperlink boundaries
        if len({it["hl"] for it in span}) > 1:
            hl_txt = next((it["node"].text or "" for it in span if it["hl"] > 0), "")
            return f"STYLED_GUARD:hyperlink:{hl_txt}"
        # 3) Never flatten superscript/subscript runs (<w:vertAlign>) when crossing runs
        if start_ni != end_ni:
            for it in span:
                if it["vert"]:
                    return f"STYLED_GUARD:vertAlign:{it['node'].text or ''}"

    prefix = (meta[start_ni]["node"].text or "")[:start_off]
    suffix = (meta[end_ni]["node"].text or "")[end_off + 1 :]
    if start_ni == end_ni:
        set_t_text(meta[start_ni]["node"], prefix + new_text + suffix)
    else:
        set_t_text(meta[start_ni]["node"], prefix + new_text)
        for mid in range(start_ni + 1, end_ni):
            meta[mid]["node"].text = ""
        set_t_text(meta[end_ni]["node"], suffix)
    return "OK"


def create_non_clobbering_backup(docx_path):
    base_bak = docx_path + ".bak"
    if not os.path.exists(base_bak):
        shutil.copy2(docx_path, base_bak)
        return base_bak
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    cand = f"{base_bak}.{ts}"
    seq = 1
    while os.path.exists(cand):
        cand = f"{base_bak}.{ts}_{seq}"
        seq += 1
    shutil.copy2(docx_path, cand)
    return cand


def main():
    for _s in (sys.stdout, sys.stderr):
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="Safe OOXML in-place .docx text rewriter (v2.2.0, stdlib only).")
    ap.add_argument("--docx", required=True, help="Target .docx file path")
    ap.add_argument("--replacements", required=True, help="JSON file with replacement entries")
    ap.add_argument("--no-backup", action="store_true", help="Skip creating .bak backup")
    ap.add_argument("--allow-styled-cross", action="store_true", help="Allow crossing vertAlign/field/hyperlink boundaries")
    ap.add_argument("--dry-run", action="store_true", help="Simulate replacements without writing any files")
    ap.add_argument("--strict", action="store_true", help="Abort without modifying .docx if any entry fails or is ambiguous")
    args = ap.parse_args()

    if not os.path.isfile(args.docx):
        print(f"ERROR: Docx file not found: {args.docx}", file=sys.stderr)
        sys.exit(1)
    if not os.path.isfile(args.replacements):
        print(f"ERROR: Replacements JSON not found: {args.replacements}", file=sys.stderr)
        sys.exit(1)

    with open(args.replacements, "r", encoding="utf-8") as f:
        parsed = json.load(f)
    reps = parsed if isinstance(parsed, list) else [parsed]
    if not reps:
        print("ERROR: Empty replacement list.", file=sys.stderr)
        sys.exit(1)

    orig_size = os.path.getsize(args.docx)
    entries = {}
    compress_types = {}
    with zipfile.ZipFile(args.docx, "r") as zin:
        for info in zin.infolist():
            norm_fn = info.filename.replace("\\", "/")
            entries[norm_fn] = zin.read(info.filename)
            compress_types[norm_fn] = info.compress_type

    if "word/document.xml" not in entries:
        print("ERROR: Invalid DOCX (missing word/document.xml).", file=sys.stderr)
        sys.exit(1)

    orig_xml_bytes = entries["word/document.xml"]
    root_tag_m = re.search(rb"<w:document\b[^>]*>", orig_xml_bytes)
    if root_tag_m:
        for m in re.finditer(rb'xmlns:([A-Za-z0-9_-]+)="([^"]+)"', root_tag_m.group(0)):
            ET.register_namespace(m.group(1).decode("ascii"), m.group(2).decode("utf-8"))

    root = ET.fromstring(orig_xml_bytes)
    body = root.find(f"{{{W_NS}}}body")
    p_nodes = list(body.iter(f"{{{W_NS}}}p")) if body is not None else []
    orig_chars = sum(len(paragraph_plain_text(p)) for p in p_nodes)

    applied, failed, ambiguous_cnt = 0, [], 0
    for rep in reps:
        s_key = str(rep.get("search_key", "") or "")
        old_t = str(rep.get("old_text", "") or "")
        new_t = str(rep.get("new_text", "") or "")
        preview = (s_key[:36] + "...") if len(s_key) > 36 else (s_key or (old_t[:36] + "..."))
        if not old_t:
            failed.append(f"(empty old_text: {preview})")
            continue

        matches = []
        for p in p_nodes:
            p_full = paragraph_plain_text(p)
            if not p_full.strip():
                continue
            if (not s_key or s_key in p_full) and old_t in p_full:
                matches.append(p)

        if not matches:
            failed.append(preview)
            print(f"  MISS: {preview}", file=sys.stderr)
            continue

        if len(matches) > 1:
            ambiguous_cnt += 1
            print(
                f"  WARN_AMBIGUOUS: [{preview}] matched {len(matches)} paragraphs "
                "(add a more specific search_key to disambiguate).",
                file=sys.stderr,
            )
            if args.strict:
                failed.append(f"AMBIGUOUS({len(matches)}): {preview}")
                continue

        res = replace_in_paragraph(matches[0], old_t, new_t, allow_styled=args.allow_styled_cross)
        if res == "OK":
            applied += 1
            print(f"  {'DRY_OK' if args.dry_run else 'OK'}: {preview}")
        elif res.startswith("STYLED_GUARD:"):
            parts = res.split(":", 2)
            kind = parts[1] if len(parts) > 1 else "styled"
            st_txt = parts[2] if len(parts) > 2 else ""
            failed.append(f"STYLED_GUARD({kind}:{st_txt}): {preview}")
            print(
                f"  SKIPPED_STYLED_RUN: replacement crosses {kind} '{st_txt}' "
                f"in [{preview}]. Split around formula/citation/field or pass --allow-styled-cross.",
                file=sys.stderr,
            )
        else:
            failed.append(preview)
            print(f"  MISS: {preview}", file=sys.stderr)

    new_chars_sim = sum(len(paragraph_plain_text(p)) for p in p_nodes)

    if args.dry_run:
        print("\n=== DRY-RUN SUMMARY (NO FILES MODIFIED) ===")
        print(f"Applied={applied}/{len(reps)} | Failed={len(failed)} | Ambiguous={ambiguous_cnt}")
        print(f"Chars (simulated): {orig_chars} -> {new_chars_sim} (Delta={new_chars_sim - orig_chars})")
        if failed:
            sys.exit(2)
        print("DOCX_DRY_RUN_OK")
        return

    if args.strict and failed:
        print("\n=== STRICT ABORT (NO FILES MODIFIED) ===", file=sys.stderr)
        print(f"Applied={applied}/{len(reps)} | Failed={len(failed)} | Ambiguous={ambiguous_cnt}", file=sys.stderr)
        sys.exit(2)

    if not args.no_backup:
        bak = create_non_clobbering_backup(args.docx)
        print(f"BACKUP_CREATED: {bak}")

    new_xml_bytes = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    new_root_m = re.search(rb"<w:document\b[^>]*>", new_xml_bytes)
    if root_tag_m and new_root_m and root_tag_m.group(0) != new_root_m.group(0):
        new_xml_bytes = new_xml_bytes.replace(new_root_m.group(0), root_tag_m.group(0), 1)
    entries["word/document.xml"] = new_xml_bytes

    tmp_path = args.docx + ".tmp"
    with zipfile.ZipFile(tmp_path, "w") as zout:
        for fn, data in entries.items():
            ctype = compress_types.get(fn, zipfile.ZIP_DEFLATED)
            zi = zipfile.ZipInfo(fn)
            zi.compress_type = ctype
            zout.writestr(zi, data)
    os.replace(tmp_path, args.docx)

    # Post-write integrity check
    new_size = os.path.getsize(args.docx)
    xml_ok, backslash_cnt, new_chars = True, 0, 0
    try:
        with zipfile.ZipFile(args.docx, "r") as zchk:
            for fn in zchk.namelist():
                if "\\" in fn:
                    backslash_cnt += 1
            chk_root = ET.fromstring(zchk.read("word/document.xml"))
            chk_body = chk_root.find(f"{{{W_NS}}}body")
            if chk_body is not None:
                new_chars = sum(len(paragraph_plain_text(p)) for p in chk_body.iter(f"{{{W_NS}}}p"))
    except Exception:
        xml_ok = False

    print("\n=== REWRITE SUMMARY ===")
    print(
        f"Applied={applied}/{len(reps)} | Failed={len(failed)} | Ambiguous={ambiguous_cnt} | "
        f"XMLValid={xml_ok} | BackslashPaths={backslash_cnt}"
    )
    print(f"Chars: {orig_chars} -> {new_chars} (Delta={new_chars - orig_chars}) | Size: {orig_size} -> {new_size} bytes")
    if not xml_ok or failed:
        sys.exit(2)
    print("DOCX_SAFE_REWRITE_OK")


if __name__ == "__main__":
    main()
