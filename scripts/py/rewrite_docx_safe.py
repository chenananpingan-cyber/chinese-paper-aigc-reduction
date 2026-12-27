#!/usr/bin/env python3
"""
Cross-platform (macOS/Linux/Windows) zero-dependency OOXML safe text rewriter
for Word (.docx) files. Modifies ONLY <w:t> text nodes in word/document.xml,
handles cross-<w:r> spans, guards against accidentally flattening superscript/
subscript runs (such as CO2 subscripts or [1] citations), creates a .bak backup,
writes atomically via .tmp + os.replace, and verifies post-write XML integrity.
Standard library only.
"""
import argparse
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


def set_t_text(t_elem, val):
    t_elem.text = val
    if val and (val.startswith(" ") or val.endswith(" ")):
        t_elem.set(f"{{{XML_NS}}}space", "preserve")


def build_parent_map(root):
    return {child: parent for parent in root.iter() for child in parent}


def has_vert_align(t_elem, parent_map):
    r_elem = parent_map.get(t_elem)
    if r_elem is None:
        return False
    rpr = r_elem.find(f"{{{W_NS}}}rPr")
    if rpr is None:
        return False
    return rpr.find(f"{{{W_NS}}}vertAlign") is not None


def replace_in_paragraph(p_elem, old_text, new_text, parent_map, allow_styled=False):
    t_nodes = list(p_elem.iter(f"{{{W_NS}}}t"))
    if not t_nodes:
        return "MISS"
    full = "".join(t.text or "" for t in t_nodes)
    idx = full.find(old_text)
    if idx < 0:
        return "MISS"

    for t in t_nodes:
        cur = t.text or ""
        pos = cur.find(old_text)
        if pos >= 0:
            set_t_text(t, cur[:pos] + new_text + cur[pos + len(old_text) :])
            return "OK"

    char_map = []
    for ni, t in enumerate(t_nodes):
        for ci in range(len(t.text or "")):
            char_map.append((ni, ci))

    start_ni, start_off = char_map[idx]
    end_ni, end_off = char_map[idx + len(old_text) - 1]

    if not allow_styled and start_ni != end_ni:
        for chk in range(start_ni, end_ni + 1):
            if has_vert_align(t_nodes[chk], parent_map):
                return f"STYLED_GUARD:{t_nodes[chk].text or ''}"

    prefix = (t_nodes[start_ni].text or "")[:start_off]
    suffix = (t_nodes[end_ni].text or "")[end_off + 1 :]
    if start_ni == end_ni:
        set_t_text(t_nodes[start_ni], prefix + new_text + suffix)
    else:
        set_t_text(t_nodes[start_ni], prefix + new_text)
        for mid in range(start_ni + 1, end_ni):
            t_nodes[mid].text = ""
        set_t_text(t_nodes[end_ni], suffix)
    return "OK"


def main():
    for _s in (sys.stdout, sys.stderr):
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="Safe OOXML in-place .docx text rewriter (stdlib only).")
    ap.add_argument("--docx", required=True, help="Target .docx file path")
    ap.add_argument("--replacements", required=True, help="JSON file with replacement entries")
    ap.add_argument("--no-backup", action="store_true", help="Skip creating .bak backup")
    ap.add_argument("--allow-styled-cross", action="store_true", help="Allow crossing superscript/subscript runs")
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

    if not args.no_backup:
        bak = args.docx + ".bak"
        shutil.copy2(args.docx, bak)
        print(f"BACKUP_CREATED: {bak}")

    orig_size = os.path.getsize(args.docx)
    entries = {}
    with zipfile.ZipFile(args.docx, "r") as zin:
        for info in zin.infolist():
            entries[info.filename.replace("\\", "/")] = zin.read(info.filename)

    if "word/document.xml" not in entries:
        print("ERROR: Invalid DOCX (missing word/document.xml).", file=sys.stderr)
        sys.exit(1)

    orig_xml_bytes = entries["word/document.xml"]
    # Register any custom namespaces present on root tag before serialization
    for m in re.finditer(rb'xmlns:([A-Za-z0-9_-]+)="([^"]+)"', orig_xml_bytes[:4096]):
        ET.register_namespace(m.group(1).decode("ascii"), m.group(2).decode("utf-8"))

    root = ET.fromstring(orig_xml_bytes)
    body = root.find(f"{{{W_NS}}}body")
    parent_map = build_parent_map(root)
    p_nodes = list(body.iter(f"{{{W_NS}}}p")) if body is not None else []
    orig_chars = sum(len(t.text or "") for p in p_nodes for t in p.iter(f"{{{W_NS}}}t"))

    applied, failed = 0, []
    for rep in reps:
        s_key = str(rep.get("search_key", "") or "")
        old_t = str(rep.get("old_text", "") or "")
        new_t = str(rep.get("new_text", "") or "")
        preview = (s_key[:36] + "...") if len(s_key) > 36 else s_key
        if not old_t:
            failed.append(f"(empty old_text: {preview})")
            continue
        matched = False
        for p in p_nodes:
            p_full = "".join(t.text or "" for t in p.iter(f"{{{W_NS}}}t"))
            if not p_full.strip():
                continue
            if (not s_key or s_key in p_full) and old_t in p_full:
                res = replace_in_paragraph(p, old_t, new_t, parent_map, allow_styled=args.allow_styled_cross)
                if res == "OK":
                    applied += 1
                    matched = True
                    print(f"  OK: {preview}")
                    break
                if res.startswith("STYLED_GUARD:"):
                    st_txt = res.split(":", 1)[1]
                    matched = True
                    failed.append(f"STYLED_GUARD({st_txt}): {preview}")
                    print(
                        f"  SKIPPED_STYLED_RUN: replacement crosses superscript/subscript '{st_txt}' "
                        f"in [{preview}]. Split around formula/citation or pass --allow-styled-cross.",
                        file=sys.stderr,
                    )
                    break
        if not matched:
            failed.append(preview)
            print(f"  MISS: {preview}", file=sys.stderr)

    new_xml_bytes = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    # Restore original <w:document ...> root attribute order if needed
    orig_root_m = re.search(rb"<w:document[^>]*>", orig_xml_bytes)
    new_root_m = re.search(rb"<w:document[^>]*>", new_xml_bytes)
    if orig_root_m and new_root_m and orig_root_m.group(0) != new_root_m.group(0):
        new_xml_bytes = new_xml_bytes.replace(new_root_m.group(0), orig_root_m.group(0), 1)
    entries["word/document.xml"] = new_xml_bytes

    tmp_path = args.docx + ".tmp"
    with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for fn, data in entries.items():
            zout.writestr(fn, data)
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
                new_chars = sum(len(t.text or "") for t in chk_body.iter(f"{{{W_NS}}}t"))
    except Exception:
        xml_ok = False

    print("\n=== REWRITE SUMMARY ===")
    print(f"Applied={applied}/{len(reps)} | Failed={len(failed)} | XMLValid={xml_ok} | BackslashPaths={backslash_cnt}")
    print(f"Chars: {orig_chars} -> {new_chars} (Delta={new_chars - orig_chars}) | Size: {orig_size} -> {new_size} bytes")
    if not xml_ok or failed:
        sys.exit(2)
    print("DOCX_SAFE_REWRITE_OK")


if __name__ == "__main__":
    main()
