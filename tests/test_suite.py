#!/usr/bin/env python3
"""
Cross-platform automated test suite for chinese-paper-aigc-reduction (v2.3.0).
Standard library only. Runs on Linux, macOS, and Windows CI.
"""
import json
import os
import re
import subprocess
import sys
import tempfile
import unittest
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PY_SCRIPTS = os.path.join(ROOT, "scripts", "py")
EXAMPLES = os.path.join(ROOT, "examples")


def run_py(script_name, args):
    cmd = [sys.executable, os.path.join(PY_SCRIPTS, script_name)] + args
    return subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")


def make_rich_docx(path, table_val="91.4", eq_text="q_e=(C_0-C_e)V/m", with_comments=False, with_track_changes=False):
    del_xml = (
        '<w:del w:id="1" w:author="Reviewer"><w:r><w:delText>严重阻滞了微孔扩散</w:delText></w:r></w:del>'
        if with_track_changes
        else ""
    )
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<w:body>"
        # Paragraph 1: cross-run plain + subscript CO2 + Word field citation [1] + deleted track change + instrText
        '<w:p>'
        '<w:r><w:rPr><w:color w:val="000000"/></w:rPr><w:t>市政污泥在</w:t></w:r>'
        '<w:r><w:t>350</w:t></w:r><w:r><w:t> ℃条件下热解，</w:t></w:r>'
        '<w:r><w:t>含CO</w:t></w:r>'
        '<w:r><w:rPr><w:vertAlign w:val="subscript"/></w:rPr><w:t>2</w:t></w:r>'
        '<w:r><w:t>工业烟气的去除率达到91.4%</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText> ADDIN EN.CITE 987654 </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:t>[1]</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        f"{del_xml}"
        '<w:r><w:t>，并且能够明显改善孔隙结构。</w:t></w:r>'
        "</w:p>"
        # Paragraph 2: hyperlink + nested textbox (must NOT be swallowed by outer paragraph)
        '<w:p>'
        '<w:r><w:t>详细信息见</w:t></w:r>'
        '<w:hyperlink r:id="rId1"><w:r><w:t>官方标准链接</w:t></w:r></w:hyperlink>'
        '<w:r><w:t>所示要求。</w:t></w:r>'
        '<w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>文本框内部独立注释</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r>'
        "</w:p>"
        # Paragraphs 3 & 4: duplicate phrase to test multi-paragraph ambiguity warning
        '<w:p><w:r><w:t>第一处实验工况按照常规流程稳定运行。</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>第二处实验工况按照常规流程稳定运行。</w:t></w:r></w:p>'
        # Native OMML equation
        f'<w:p><m:oMath><m:r><m:t>{eq_text}</m:t></m:r></m:oMath></w:p>'
        # Native three-line table with harmless transparent fill="auto" (MUST NOT false-positive shading!)
        '<w:tbl>'
        '<w:tr>'
        '<w:tc><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="auto"/></w:tcPr><w:p><w:r><w:t>样品</w:t></w:r></w:p></w:tc>'
        '<w:tc><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="FFFFFF"/></w:tcPr><w:p><w:r><w:t>去除率(%)</w:t></w:r></w:p></w:tc>'
        '</w:tr>'
        '<w:tr>'
        '<w:tc><w:p><w:r><w:t>改性生物炭</w:t></w:r></w:p></w:tc>'
        f'<w:tc><w:p><w:r><w:t>{table_val}</w:t></w:r></w:p></w:tc>'
        '</w:tr>'
        '</w:tbl>'
        "</w:body></w:document>"
    )
    # Unused styles.xml with blue Heading1 MUST NOT trigger NonBlackHits
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:rPr><w:color w:val="2F5496"/></w:rPr></w:style>'
        "</w:styles>"
    )
    core_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/">'
        "<dc:title>污泥基生物炭吸附研究</dc:title><dc:creator>Author</dc:creator></cp:coreProperties>"
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", doc_xml.encode("utf-8"))
        zf.writestr("word/styles.xml", styles_xml.encode("utf-8"))
        zf.writestr("docProps/core.xml", core_xml.encode("utf-8"))
        if with_comments:
            comments_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                '<w:comment w:id="0"><w:p><w:r><w:t>待删批注</w:t></w:r></w:p></w:comment></w:comments>'
            )
            zf.writestr("word/comments.xml", comments_xml.encode("utf-8"))


class SkillTestSuite(unittest.TestCase):
    def test_01_skill_structure_and_links(self):
        skill_md = os.path.join(ROOT, "SKILL.md")
        self.assertTrue(os.path.isfile(skill_md))
        with open(skill_md, "r", encoding="utf-8") as f:
            txt = f.read()
        self.assertTrue(txt.startswith("---\nname: chinese-paper-aigc-reduction\n"))
        self.assertIn("v2.3.0", txt)
        for m in re.finditer(r"\]\(\./([^)#]+)\)", txt):
            target = os.path.join(ROOT, m.group(1).replace("/", os.sep))
            self.assertTrue(os.path.isfile(target), f"Broken relative link in SKILL.md: {m.group(1)}")
        # All Windows PowerShell 5.1 scripts with Chinese text MUST start with UTF-8 BOM (EF BB BF)
        ps_dir = os.path.join(ROOT, "scripts")
        for fn in os.listdir(ps_dir):
            if fn.endswith(".ps1"):
                with open(os.path.join(ps_dir, fn), "rb") as bf:
                    head = bf.read(6)
                self.assertEqual(head[:3], b"\xef\xbb\xbf", f"{fn} must start with single UTF-8 BOM for English-locale PS 5.1")
                self.assertNotEqual(head[3:6], b"\xef\xbb\xbf", f"{fn} must NOT contain a duplicate UTF-8 BOM")

    def test_02_audit_detects_ai_tells_hotspots_and_passes_clean_rewrite(self):
        before = os.path.join(EXAMPLES, "sample_ai_before.md")
        after = os.path.join(EXAMPLES, "sample_human_after.md")

        r_before = run_py("audit_style_and_fidelity.py", ["--target", before, "--check-citations", "--top-risks", "3"])
        self.assertEqual(r_before.returncode, 0, r_before.stderr)
        self.assertIn("[WARN] LlmVerbs", r_before.stdout)
        self.assertIn("[WARN] VipR729", r_before.stdout)
        self.assertIn("[WARN] LeadInColon", r_before.stdout)
        self.assertIn("[WARN] MetaNarration", r_before.stdout)
        self.assertIn("[WARN] CoinedLabels", r_before.stdout)
        self.assertIn("[WARN] InlineBold", r_before.stdout)
        self.assertIn("LOCAL HIGH-RISK PARAGRAPH HOTSPOTS", r_before.stdout)

        with tempfile.TemporaryDirectory() as td:
            json_out = os.path.join(td, "audit.json")
            r_after = run_py(
                "audit_style_and_fidelity.py",
                ["--target", after, "--baseline", before, "--check-citations", "--strict", "--json-out", json_out],
            )
            self.assertEqual(r_after.returncode, 0, r_after.stdout + r_after.stderr)
            self.assertIn("[PASS] LlmVerbs      : 0", r_after.stdout)
            self.assertIn("[PASS] ParallelStart : 0", r_after.stdout)
            self.assertIn("[PASS] EnAbstractAi  : 0", r_after.stdout)
            self.assertIn("[PASS] ZeroCheatChar : 0", r_after.stdout)
            self.assertIn("UniqueCited=3 | RefListEntries=3 | OrderViolations=0", r_after.stdout)
            self.assertIn("[PASS] Numbers OnlyInBaseline : 0", r_after.stdout)
            self.assertIn("[PASS] Numbers OnlyInTarget   : 0", r_after.stdout)
            self.assertIn("[PASS] OMML Equations         : Base=1, Target=1, Diffs=0", r_after.stdout)
            self.assertIn("[PASS] Table Bodies           : Base=1, Target=1, Diffs=0", r_after.stdout)
            self.assertIn("[PASS] References Identical   : True", r_after.stdout)
            self.assertIn("[PASS] Qualifier Conservation", r_after.stdout)
            with open(json_out, "r", encoding="utf-8") as jf:
                data = json.load(jf)
            self.assertEqual(data["version"], "2.2.0")
            self.assertEqual(data["style"]["llm_verbs"], 0)

    def test_03_anti_cheat_guard_blocks_zerowidth_and_cyrillic(self):
        with tempfile.TemporaryDirectory() as td:
            bad_md = os.path.join(td, "cheat.md")
            with open(bad_md, "w", encoding="utf-8") as f:
                f.write("这是一段包含零宽字符\u200b和西里尔字母а的测试学术文本，用于校验安全拦截功能。\n")
            res = run_py("audit_style_and_fidelity.py", ["--target", bad_md])
            self.assertEqual(res.returncode, 3)
            self.assertIn("[FAIL] ZeroCheatChar : 2", res.stdout)

    def test_04_audit_docx_xml_dom_and_native_docx_regression(self):
        with tempfile.TemporaryDirectory() as td:
            d_base = os.path.join(td, "base.docx")
            d_same = os.path.join(td, "same.docx")
            d_diff = os.path.join(td, "diff.docx")
            make_rich_docx(d_base, table_val="91.4", eq_text="q_e=(C_0-C_e)V/m", with_comments=True, with_track_changes=True)
            make_rich_docx(d_same, table_val="91.4", eq_text="q_e=(C_0-C_e)V/m", with_comments=False, with_track_changes=False)
            make_rich_docx(d_diff, table_val="88.0", eq_text="q_e=C_0-C_e", with_comments=False, with_track_changes=False)

            # 1) Verify XML DOM skips delText ("阻滞"), instrText ("987654"), unused styles.xml blue, and fill="auto"
            ra = run_py("audit_style_and_fidelity.py", ["--target", d_base])
            self.assertEqual(ra.returncode, 0, ra.stdout + ra.stderr)
            self.assertIn("[PASS] LlmVerbs      : 0", ra.stdout)
            self.assertIn("[PASS] Pure Black (#000000)   : NonBlackHits=0", ra.stdout)
            self.assertIn("[PASS] Zero Table Shading     : CellShadings=0", ra.stdout)
            self.assertIn("[WARN] Zero Review Comments   : Comments=1", ra.stdout)
            self.assertIn("[WARN] Zero Track Changes     : InsDelNodes=1", ra.stdout)
            self.assertIn("Native OMML Equations : 1", ra.stdout)

            # 2) Clean .docx-to-.docx regression passes with --strict
            rb = run_py("audit_style_and_fidelity.py", ["--target", d_same, "--baseline", d_base, "--strict"])
            self.assertEqual(rb.returncode, 0, rb.stdout + rb.stderr)
            self.assertIn("[PASS] OMML Equations         : Base=1, Target=1, Diffs=0", rb.stdout)
            self.assertIn("[PASS] Table Bodies           : Base=1, Target=1, Diffs=0", rb.stdout)
            self.assertIn("[PASS] Numbers OnlyInBaseline : 0", rb.stdout)

            # 3) Modified table & equation inside .docx MUST fail under --strict (exit 4)
            rc = run_py("audit_style_and_fidelity.py", ["--target", d_diff, "--baseline", d_base, "--strict"])
            self.assertEqual(rc.returncode, 4)
            self.assertIn("[FAIL] OMML Equations         : Base=1, Target=1, Diffs=1", rc.stdout)
            self.assertIn("[FAIL] Table Bodies           : Base=1, Target=1, Diffs=1", rc.stdout)

    def test_05_parallel_start_and_english_abstract_detection(self):
        with tempfile.TemporaryDirectory() as td:
            md_path = os.path.join(td, "patterns.md")
            with open(md_path, "w", encoding="utf-8") as f:
                f.write(
                    "情景S1为传统填埋工艺参数设定方案，主要评估基准能耗与直接排放水平。"
                    "情景S2为机械分选结合好氧堆肥路线，重点分析电能消耗与减排效果。"
                    "情景S3为厌氧发酵产沼气联产工艺，综合核算能源回收后的净排放变化。\n\n"
                    "## Abstract\n"
                    "This study delves into the pivotal role of biochar modification, thereby achieving "
                    "seamless adsorption improvements and underscores its holistic potential in wastewater treatment.\n"
                )
            res = run_py("audit_style_and_fidelity.py", ["--target", md_path])
            self.assertEqual(res.returncode, 0, res.stderr)
            self.assertIn("[WARN] ParallelStart : 1", res.stdout)
            self.assertIn("[WARN] EnAbstractAi", res.stdout)

    def test_06_parse_paperyy_trailing_js_vip_cnki_and_fuzzy_diff(self):
        with tempfile.TemporaryDirectory() as td:
            pyy_r1 = {
                "title": "demo",
                "score": "25.0",
                "high": "24.0",
                "medium": "4.0",
                "low": "40.0",
                "unchecked": "32.0",
                "wordCount": 500,
                "paragraphs": [
                    {"parts": [{"level": "unchecked", "text": "1 研究方法"}]},
                    {"parts": [{"level": "high", "text": "市政污泥在350 ℃条件下经过常规热解处理后，表面无机灰分覆盖微孔并使重金属去除率维持在91.4%[1]。"}]},
                    {"parts": [{"level": "high", "text": "这是第一轮标红但第二轮已经被彻底改写变绿的实验对比段落，最大吸附量为12.6 mg/g[2]。"}]},
                    {"parts": [{"level": "low", "text": "按照国家标准与实测结果，由于酸洗活化产生更多微孔，吸附容量显著提高并达到设计目标。"}]},
                ],
            }
            # Round 2: partially rewritten paragraph 2 (prefix changed, still >25% 4-gram overlap -> must still be STUBBORN!)
            pyy_r2 = {
                "title": "demo",
                "score": "15.0",
                "high": "15.0",
                "medium": "0.0",
                "low": "53.0",
                "unchecked": "32.0",
                "wordCount": 500,
                "paragraphs": [
                    {"parts": [{"level": "unchecked", "text": "1 研究方法"}]},
                    {"parts": [{"level": "high", "text": "实验中发现在350 ℃条件下经过常规热解处理后，表面无机灰分覆盖微孔并使重金属去除率维持在91.4%[1]。"}]},
                    {"parts": [{"level": "low", "text": "第二轮中该段落已经顺利转为低风险绿色，数据12.6 mg/g保持不变[2]。"}]},
                    {"parts": [{"level": "high", "text": "这是一段全新补充进来的独立讨论内容，与此前版本文字结构完全不同，用于验证新增高危识别[3]。"}]},
                ],
            }
            p1_html = os.path.join(td, "pyy_r1.html")
            p2_html = os.path.join(td, "pyy_r2.html")
            # Intentionally append trailing JS call after JSON object before </script>
            with open(p1_html, "w", encoding="utf-8") as f:
                f.write(f"<script>var __DATA__ = {json.dumps(pyy_r1, ensure_ascii=False)}; renderReport(__DATA__);</script>")
            with open(p2_html, "w", encoding="utf-8") as f:
                f.write(f"<script>var __DATA__ = {json.dumps(pyy_r2, ensure_ascii=False)}; renderReport(__DATA__);</script>")

            out1, out2 = os.path.join(td, "out1"), os.path.join(td, "out2")
            r1 = run_py("parse_aigc_report.py", ["--report", p1_html, "--out-dir", out1])
            self.assertEqual(r1.returncode, 0, r1.stderr)
            self.assertIn("ENGINE_DETECTED: PAPERYY", r1.stdout)

            r2 = run_py("parse_aigc_report.py", ["--report", p2_html, "--out-dir", out2, "--prev-parts", os.path.join(out1, "parts.txt")])
            self.assertEqual(r2.returncode, 0, r2.stderr)
            self.assertIn("STUBBORN_PERSISTENT=1 | NEW_HIGH=1 | FIXED_OR_CHANGED=1", r2.stdout)

            # VIP r729 synthetic HTML
            vip_spans = {
                "a1b2c3d4": {"final_risk": 0.72, "category": "ai", "section_title": "中文摘要", "ai_intervention_label": "解释性生成"},
                "e5f60708": {"final_risk": 0.12, "category": "human", "section_title": "1 材料", "ai_intervention_label": ""},
            }
            vip_html = os.path.join(td, "vip.html")
            with open(vip_html, "w", encoding="utf-8") as f:
                f.write(
                    '<div class="r729-score-center"><b>38.50<span class="r729-score-percent">%</span></b></div>'
                    "<p>整体判定为中度风险，风险较高的章节为中文摘要。</p>"
                    '<span data-span-id="a1b2c3d4">这是维普高风险解释性生成测试片段，长度超过十个中文字符。</span>'
                    '<span data-span-id="e5f60708">这是维普低风险人工撰写测试片段，长度同样超过十个中文字符。</span>'
                    f"<script>var R729_SPANS={json.dumps(vip_spans, ensure_ascii=False)};</script>"
                )
            out_vip = os.path.join(td, "out_vip")
            rv = run_py("parse_aigc_report.py", ["--report", vip_html, "--out-dir", out_vip])
            self.assertEqual(rv.returncode, 0, rv.stderr)
            self.assertIn("VIP_RISK_SCORE: 38.50%", rv.stdout)
            self.assertTrue(os.path.isfile(os.path.join(out_vip, "vip_summary.txt")))

            # CNKI synthetic TXT with overall rate
            cnki_txt = os.path.join(td, "cnki.txt")
            with open(cnki_txt, "w", encoding="utf-8") as f:
                f.write(
                    "知网AIGC检测报告\n疑似AI生成全文比例：26.8%\nAI特征显著\n"
                    "这是一段知网报告中被标记为高度疑似或者特征显著的中文学术测试段落，长度超过四十个字以确保被完整解析入库。\n"
                )
            rk = run_py("parse_aigc_report.py", ["--report", cnki_txt, "--out-dir", os.path.join(td, "out_cnki")])
            self.assertEqual(rk.returncode, 0, rk.stderr)
            self.assertIn("CNKI_RISK_SCORE: 26.8%", rk.stdout)
            self.assertIn("HIGH=1", rk.stdout)

    def test_07_parse_zip_slip_guard(self):
        with tempfile.TemporaryDirectory() as td:
            bad_zip = os.path.join(td, "evil.zip")
            with zipfile.ZipFile(bad_zip, "w") as zf:
                zf.writestr("../escape.html", "<html>bad</html>")
            res = run_py("parse_aigc_report.py", ["--report", bad_zip, "--out-dir", os.path.join(td, "out")])
            self.assertNotEqual(res.returncode, 0)
            self.assertIn("Zip-Slip", res.stderr)

    def test_08_handoff_cards_round_trip_and_anchor_guard(self):
        with tempfile.TemporaryDirectory() as td:
            parts = os.path.join(td, "stubborn_parts.txt")
            with open(parts, "w", encoding="utf-8") as f:
                f.write(
                    "[STUBBORN] P002 [high      ] len=  55 | "
                    "市政污泥在350 ℃热解后按GB 175—2023校核，重金属去除率达到91.4%，与文献结果一致[1]。\n"
                )
            cards_md = os.path.join(td, "cards.md")
            r_exp = run_py("generate_handoff_cards.py", ["--parts", parts, "--out", cards_md, "--min-len", "20"])
            self.assertEqual(r_exp.returncode, 0, r_exp.stderr)
            with open(cards_md, "r", encoding="utf-8") as f:
                txt = f.read()
            self.assertIn("`350 ℃`", txt)
            self.assertIn("`GB 175—2023`", txt)
            self.assertIn("`[1]`", txt)

            # 1) Author preserves all locked anchors -> --to-json --strict succeeds
            ok_cards = os.path.join(td, "cards_ok.md")
            with open(ok_cards, "w", encoding="utf-8") as f:
                f.write(
                    txt.replace(
                        "**你的手改版（在此填写）：**\n\n---",
                        "**你的手改版（在此填写）：**\n把市政污泥放到350 ℃下热解，再对照GB 175—2023核查，测得重金属去除率为91.4%，与已有文献报道一致[1]。\n\n---",
                    )
                )
            rep_json = os.path.join(td, "reps.json")
            r_ok = run_py("generate_handoff_cards.py", ["--to-json", ok_cards, "--out", rep_json, "--strict"])
            self.assertEqual(r_ok.returncode, 0, r_ok.stdout + r_ok.stderr)
            self.assertIn("Exported=1 | SkippedEmpty=0 | AnchorViolations=0", r_ok.stdout)
            with open(rep_json, "r", encoding="utf-8") as jf:
                reps = json.load(jf)
            self.assertEqual(len(reps), 1)
            self.assertIn("91.4%", reps[0]["new_text"])

            # 2) Author accidentally drops 91.4% -> --to-json --strict aborts (exit 2)
            bad_cards = os.path.join(td, "cards_bad.md")
            with open(bad_cards, "w", encoding="utf-8") as f:
                f.write(
                    txt.replace(
                        "**你的手改版（在此填写）：**\n\n---",
                        "**你的手改版（在此填写）：**\n把市政污泥放到350 ℃下热解，再对照GB 175—2023核查，去除效果很好[1]。\n\n---",
                    )
                )
            r_bad = run_py("generate_handoff_cards.py", ["--to-json", bad_cards, "--out", os.path.join(td, "bad.json"), "--strict"])
            self.assertEqual(r_bad.returncode, 2)
            self.assertIn("ANCHOR_MISSING", r_bad.stderr)

    def test_09_rewrite_docx_safe_guards_dryrun_strict_and_backup(self):
        with tempfile.TemporaryDirectory() as td:
            docx_path = os.path.join(td, "clean_paper.docx")
            make_rich_docx(docx_path)
            with open(docx_path, "rb") as f:
                orig_bytes = f.read()

            # 1) --dry-run succeeds without touching file or creating .bak
            rep_ok = os.path.join(td, "rep_ok.json")
            with open(rep_ok, "w", encoding="utf-8") as f:
                json.dump(
                    [{"search_key": "市政污泥在", "old_text": "市政污泥在350 ℃条件下热解", "new_text": "市政污泥经350 ℃热解处理"}],
                    f,
                    ensure_ascii=False,
                )
            r_dry = run_py("rewrite_docx_safe.py", ["--docx", docx_path, "--replacements", rep_ok, "--dry-run"])
            self.assertEqual(r_dry.returncode, 0, r_dry.stdout + r_dry.stderr)
            self.assertIn("DOCX_DRY_RUN_OK", r_dry.stdout)
            self.assertFalse(os.path.exists(docx_path + ".bak"))
            with open(docx_path, "rb") as f:
                self.assertEqual(f.read(), orig_bytes)

            # 2) Round 1 real write creates original .bak; Round 2 creates timestamped .bak.* without clobbering .bak
            r1 = run_py("rewrite_docx_safe.py", ["--docx", docx_path, "--replacements", rep_ok])
            self.assertEqual(r1.returncode, 0, r1.stdout + r1.stderr)
            self.assertTrue(os.path.isfile(docx_path + ".bak"))
            with open(docx_path + ".bak", "rb") as f:
                bak_orig = f.read()
            self.assertEqual(bak_orig, orig_bytes)

            rep_r2 = os.path.join(td, "rep_r2.json")
            with open(rep_r2, "w", encoding="utf-8") as f:
                json.dump(
                    [{"search_key": "第一处实验工况", "old_text": "按照常规流程稳定运行", "new_text": "按照标准步骤平稳运行"}],
                    f,
                    ensure_ascii=False,
                )
            r2 = run_py("rewrite_docx_safe.py", ["--docx", docx_path, "--replacements", rep_r2])
            self.assertEqual(r2.returncode, 0, r2.stdout + r2.stderr)
            with open(docx_path + ".bak", "rb") as f:
                self.assertEqual(f.read(), orig_bytes, "Original .bak must never be overwritten!")
            ts_baks = [fn for fn in os.listdir(td) if fn.startswith("clean_paper.docx.bak.")]
            self.assertEqual(len(ts_baks), 1)

            # 3) Subscript, Word field ([1]), and hyperlink crossings MUST all be blocked under --strict
            for name, old_t, new_t in [
                ("sub", "含CO2工业烟气", "含CO2工业尾气"),
                ("fld", "达到91.4%[1]，并且", "达到91.4%[1]，同时"),
                ("hl", "见官方标准链接所示", "见规范要求所示"),
            ]:
                rp = os.path.join(td, f"guard_{name}.json")
                with open(rp, "w", encoding="utf-8") as f:
                    json.dump([{"search_key": "", "old_text": old_t, "new_text": new_t}], f, ensure_ascii=False)
                rg = run_py("rewrite_docx_safe.py", ["--docx", docx_path, "--replacements", rp, "--strict"])
                self.assertEqual(rg.returncode, 2, f"Guard failed for {name}: {rg.stdout} {rg.stderr}")
                self.assertIn("SKIPPED_STYLED_RUN", rg.stderr)

            # 4) Verify nested textbox text was NOT swallowed by outer paragraph
            rep_tbx = os.path.join(td, "tbx.json")
            with open(rep_tbx, "w", encoding="utf-8") as f:
                json.dump(
                    [{"search_key": "详细信息见", "old_text": "所示要求。文本框内部独立注释", "new_text": "bad"}],
                    f,
                    ensure_ascii=False,
                )
            r_tbx = run_py("rewrite_docx_safe.py", ["--docx", docx_path, "--replacements", rep_tbx, "--dry-run"])
            self.assertEqual(r_tbx.returncode, 2)
            self.assertIn("MISS", r_tbx.stderr)

            # 5) Multi-paragraph ambiguity fails under --strict
            rep_amb = os.path.join(td, "amb.json")
            with open(rep_amb, "w", encoding="utf-8") as f:
                json.dump([{"search_key": "", "old_text": "实验工况", "new_text": "运行工况"}], f, ensure_ascii=False)
            r_amb = run_py("rewrite_docx_safe.py", ["--docx", docx_path, "--replacements", rep_amb, "--strict"])
            self.assertEqual(r_amb.returncode, 2)
            self.assertIn("WARN_AMBIGUOUS", r_amb.stderr)

    def test_10_vip_r729_analysis_dedup_strict_thresholds_chapters_and_images(self):
        with tempfile.TemporaryDirectory() as td:
            vip_spans = {
                "aabb1122": {
                    "ai_prob": 0.91,
                    "final_risk": 0.56,
                    "category": "mixed",
                    "section_title": "外文摘要",
                    "ai_intervention_label": "扩写",
                    "rhetorical_role_label": "背景陈述",
                },
                "ccdd3344": {
                    "ai_prob": 0.65,
                    "final_risk": 0.48,
                    "category": "human",
                    "section_title": "1.4 模型构建",
                    "ai_intervention_label": "改写",
                    "rhetorical_role_label": "方法/程序",
                },
                "eeff5566": {
                    "ai_prob": 0.20,
                    "final_risk": 0.28,
                    "category": "mixed",
                    "section_title": "3 讨论",
                    "ai_intervention_label": "无AI参与",
                    "rhetorical_role_label": "结果描述",
                },
            }
            vip_imgs = {
                "img001": {"risk_level": "high", "final_risk": 0.82, "label": "机理示意图"},
                "img002": {"risk_level": "low", "final_risk": 0.05, "label": "实测数据图"},
            }
            vip_html = os.path.join(td, "vip_r729_v23.html")
            with open(vip_html, "w", encoding="utf-8") as f:
                f.write(
                    '<div class="r729-score-center"><b>6.59<span class="r729-score-percent">%</span></b></div>'
                    # Popover legend containing D-grade high-risk wording that MUST NOT leak into summary
                    '<div class="r729-grade-popover"><div class="r729-grade-popover-panel">'
                    '<span>存在较明显且集中的高风险特征，需重点核验 AI 参与情况及相关材料。</span>'
                    '<p class="r729-grade-popover-tip">全文等级按AI风险值区间展示</p></div></div>'
                    # Official analysis block with inline <strong> tag
                    '<section class="r729-card r729-analysis" id="r729-analysis">'
                    '<div class="r729-analysis-text">本文AIGC检测风险值为<strong>6.59%</strong>，整体判定为A级低风险。系统共形成3个检测片段，其中1个片段呈AI生成特征，1个片段呈混合润色特征，1个片段未见明显AI特征。</div></section>'
                    # AI disclosure status pill
                    '<section id="r729-suggestions"><svg aria-label="未检测到 AI 使用说明"></svg></section>'
                    # Official chapter risk table
                    '<section id="r729-chapters"><table><tbody>'
                    '<tr><td>1</td><td><span data-r729-chapter-title>外文摘要</span></td>'
                    '<td class="r729-chapter-num is-low">1</td><td class="r729-chapter-num">0</td>'
                    '<td><span class="r729-risk-line"><b>28.74%</b></span></td></tr>'
                    '<tr data-r729-child="p1"><td></td><td><span data-r729-chapter-title>3 讨论</span></td>'
                    '<td class="r729-chapter-num is-low">0</td><td class="r729-chapter-num">1</td>'
                    '<td><span class="r729-risk-line"><b>3.22%</b></span></td></tr>'
                    '</tbody></table></section>'
                    # Multi-paragraph span sharing the SAME data-span-id ("eeff5566") -> MUST merge into 1 span!
                    '<span data-span-id="aabb1122">This abstract fragment exceeds ten characters and triggers high risk.</span>'
                    '<span data-span-id="ccdd3344">式中：X为示例物理参数，单位为kg/t；Y为测试效率系数，单位为%。</span>'
                    '<span data-span-id="eeff5566">第一短段用于测试多自然段合并为同一维普检测片段的场景。</span>'
                    '<span data-span-id="eeff5566">第二短段与上段共享同一个span编号并且应当合并计作一条低风险片段。</span>'
                    f"<script>var R729_SPANS={json.dumps(vip_spans, ensure_ascii=False)};"
                    f"var R729_IMAGES={json.dumps(vip_imgs, ensure_ascii=False)};</script>"
                )
            out_dir = os.path.join(td, "out_vip23")
            res = run_py("parse_aigc_report.py", ["--report", vip_html, "--out-dir", out_dir])
            self.assertEqual(res.returncode, 0, res.stdout + res.stderr)
            self.assertIn("VIP_RISK_SCORE: 6.59%", res.stdout)
            self.assertIn("VIP_AI_DISCLOSURE: 未检测到 AI 使用说明", res.stdout)
            self.assertIn("本文AIGC检测风险值为6.59%，整体判定为A级低风险。", res.stdout)
            self.assertNotIn("存在较明显且集中的高风险特征", res.stdout)
            # Deduplicated count MUST be 3 (1 high, 1 med, 1 low), NOT 4!
            self.assertIn("VIP_SPANS: Total=3 (MetaTotal=3) | HIGH=1 | MED=1 | LOW=1", res.stdout)
            self.assertIn("VIP OFFICIAL CHAPTER RISK TABLE", res.stdout)
            self.assertIn("28.74%", res.stdout)
            self.assertIn("VIP_IMAGES: Total=2 | Flagged=1", res.stdout)
            self.assertTrue(os.path.isfile(os.path.join(out_dir, "vip_images.json")))
            with open(os.path.join(out_dir, "vip_summary.txt"), "r", encoding="utf-8") as sf:
                sum_txt = sf.read()
            self.assertNotIn("存在较明显且集中的高风险特征", sum_txt)
            self.assertIn("本文AIGC检测风险值为6.59%，整体判定为A级低风险。", sum_txt)


if __name__ == "__main__":
    unittest.main(verbosity=2)
