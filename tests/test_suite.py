#!/usr/bin/env python3
"""
Cross-platform automated test suite for chinese-paper-aigc-reduction (v2.1.0).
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


def make_synthetic_docx(path, include_subscript=True):
    sub_run = (
        '<w:r><w:t>含CO</w:t></w:r>'
        '<w:r><w:rPr><w:vertAlign w:val="subscript"/></w:rPr><w:t>2</w:t></w:r>'
        '<w:r><w:t>工业烟气</w:t></w:r>'
        if include_subscript
        else '<w:r><w:t>含气体烟气</w:t></w:r>'
    )
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
        "<w:body>"
        '<w:p><w:r><w:rPr><w:color w:val="000000"/></w:rPr><w:t>市政污泥在</w:t></w:r>'
        '<w:r><w:t>350</w:t></w:r><w:r><w:t> ℃条件下热解，</w:t></w:r>'
        f"{sub_run}"
        "<w:r><w:t>去除率达到91.4%。</w:t></w:r></w:p>"
        "<w:p><m:oMath><m:r><m:t>E=mc^2</m:t></m:r></m:oMath></w:p>"
        "</w:body></w:document>"
    )
    core_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/">'
        "<dc:title>污泥基生物炭吸附研究</dc:title><dc:creator>Author</dc:creator></cp:coreProperties>"
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", doc_xml.encode("utf-8"))
        zf.writestr("docProps/core.xml", core_xml.encode("utf-8"))


class SkillTestSuite(unittest.TestCase):
    def test_01_skill_structure_and_links(self):
        skill_md = os.path.join(ROOT, "SKILL.md")
        self.assertTrue(os.path.isfile(skill_md))
        with open(skill_md, "r", encoding="utf-8") as f:
            txt = f.read()
        self.assertTrue(txt.startswith("---\nname: chinese-paper-aigc-reduction\n"))
        for m in re.finditer(r"\]\(\./([^)#]+)\)", txt):
            target = os.path.join(ROOT, m.group(1).replace("/", os.sep))
            self.assertTrue(os.path.isfile(target), f"Broken relative link in SKILL.md: {m.group(1)}")

    def test_02_audit_detects_ai_tells_and_passes_clean_rewrite(self):
        before = os.path.join(EXAMPLES, "sample_ai_before.md")
        after = os.path.join(EXAMPLES, "sample_human_after.md")

        r_before = run_py("audit_style_and_fidelity.py", ["--target", before, "--check-citations"])
        self.assertEqual(r_before.returncode, 0, r_before.stderr)
        self.assertIn("[WARN] LlmVerbs", r_before.stdout)
        self.assertIn("[WARN] VipR729", r_before.stdout)
        self.assertIn("[WARN] LeadInColon", r_before.stdout)
        self.assertIn("[WARN] MetaNarration", r_before.stdout)
        self.assertIn("[WARN] CoinedLabels", r_before.stdout)
        self.assertIn("[WARN] InlineBold", r_before.stdout)

        r_after = run_py(
            "audit_style_and_fidelity.py",
            ["--target", after, "--baseline", before, "--check-citations"],
        )
        self.assertEqual(r_after.returncode, 0, r_after.stderr)
        self.assertIn("[PASS] LlmVerbs      : 0", r_after.stdout)
        self.assertIn("[PASS] VipR729       : 0", r_after.stdout)
        self.assertIn("[PASS] LeadInColon   : 0", r_after.stdout)
        self.assertIn("[PASS] MetaNarration : 0", r_after.stdout)
        self.assertIn("[PASS] CoinedLabels  : 0", r_after.stdout)
        self.assertIn("[PASS] PanguSpaces   : 0", r_after.stdout)
        self.assertIn("[PASS] InlineBold    : 0", r_after.stdout)
        self.assertIn("[PASS] ZeroCheatChar : 0", r_after.stdout)
        self.assertIn("UniqueCited=3 | RefListEntries=3 | OrderViolations=0", r_after.stdout)
        self.assertIn("[PASS] Numbers OnlyInBaseline : 0", r_after.stdout)
        self.assertIn("[PASS] Numbers OnlyInTarget   : 0", r_after.stdout)
        self.assertIn("[PASS] OMML Equations         : Base=1, Target=1, Diffs=0", r_after.stdout)
        self.assertIn("[PASS] Table Bodies           : Base=1, Target=1, Diffs=0", r_after.stdout)
        self.assertIn("[PASS] References Identical   : True", r_after.stdout)
        self.assertIn("[PASS] Qualifier Conservation", r_after.stdout)

    def test_03_anti_cheat_guard_blocks_zerowidth_and_cyrillic(self):
        with tempfile.TemporaryDirectory() as td:
            bad_md = os.path.join(td, "cheat.md")
            with open(bad_md, "w", encoding="utf-8") as f:
                f.write("这是一段包含零宽字符\u200b和西里尔字母а的测试学术文本，用于校验安全拦截功能。\n")
            res = run_py("audit_style_and_fidelity.py", ["--target", bad_md])
            self.assertEqual(res.returncode, 3)
            self.assertIn("[FAIL] ZeroCheatChar : 2", res.stdout)

    def test_04_parse_paperyy_vip_cnki_and_cross_round_diff(self):
        with tempfile.TemporaryDirectory() as td:
            # PaperYY Round 1 & Round 2 synthetic HTML
            pyy_r1_data = {
                "title": "demo",
                "score": "25.0",
                "high": "24.0",
                "medium": "4.0",
                "low": "40.0",
                "unchecked": "32.0",
                "wordCount": 500,
                "paragraphs": [
                    {"parts": [{"level": "unchecked", "text": "1 研究方法"}]},
                    {"parts": [{"level": "high", "text": "这是一段连续两轮都会持续标红的顽固测试段落，包含实测参数350 ℃和去除率91.4%[1]。"}]},
                    {"parts": [{"level": "high", "text": "这是第一轮标红但第二轮已经被成功修复变绿的普通测试段落内容，数据为12.6 mg/g[2]。"}]},
                    {"parts": [{"level": "low", "text": "按照国家标准与实测结果，由于酸洗活化产生更多微孔，吸附容量显著提高并达到设计目标。"}]},
                ],
            }
            pyy_r2_data = {
                "title": "demo",
                "score": "15.0",
                "high": "15.0",
                "medium": "0.0",
                "low": "53.0",
                "unchecked": "32.0",
                "wordCount": 500,
                "paragraphs": [
                    {"parts": [{"level": "unchecked", "text": "1 研究方法"}]},
                    {"parts": [{"level": "high", "text": "这是一段连续两轮都会持续标红的顽固测试段落，包含实测参数350 ℃和去除率91.4%[1]。"}]},
                    {"parts": [{"level": "low", "text": "第二轮中该段落已经顺利转为低风险绿色，数据12.6 mg/g保持不变[2]。"}]},
                    {"parts": [{"level": "high", "text": "这是第二轮新冒出来的一段高风险中文学术测试文本，用于验证跨轮新增识别功能[3]。"}]},
                ],
            }
            p1_html = os.path.join(td, "pyy_r1.html")
            p2_html = os.path.join(td, "pyy_r2.html")
            with open(p1_html, "w", encoding="utf-8") as f:
                f.write(f"<script>{json.dumps(pyy_r1_data, ensure_ascii=False)}</script>")
            with open(p2_html, "w", encoding="utf-8") as f:
                f.write(f"<script>{json.dumps(pyy_r2_data, ensure_ascii=False)}</script>")

            out1, out2 = os.path.join(td, "out1"), os.path.join(td, "out2")
            r1 = run_py("parse_aigc_report.py", ["--report", p1_html, "--out-dir", out1])
            self.assertEqual(r1.returncode, 0, r1.stderr)
            self.assertIn("ENGINE_DETECTED: PAPERYY", r1.stdout)

            r2 = run_py(
                "parse_aigc_report.py",
                ["--report", p2_html, "--out-dir", out2, "--prev-parts", os.path.join(out1, "parts.txt")],
            )
            self.assertEqual(r2.returncode, 0, r2.stderr)
            self.assertIn("STUBBORN_PERSISTENT=1 | NEW_HIGH=1", r2.stdout)

            # Generate handoff cards from stubborn_parts.txt and confirm [STUBBORN] ranks first
            cards_path = os.path.join(td, "cards.md")
            rc = run_py("generate_handoff_cards.py", ["--parts", os.path.join(out2, "stubborn_parts.txt"), "--out", cards_path, "--min-len", "20"])
            self.assertEqual(rc.returncode, 0, rc.stderr)
            with open(cards_path, "r", encoding="utf-8") as f:
                cards_txt = f.read()
            self.assertIn("## Card 01 | 原段编号 `P002` | 优先级 `HIGH / 跨轮顽固 P0`", cards_txt)
            self.assertIn("`350 ℃`", cards_txt)
            self.assertIn("`[1]`", cards_txt)

            # VIP r729 synthetic HTML
            vip_spans = {
                "a1b2c3d4": {"final_risk": 0.72, "category": "ai", "section_title": "中文摘要", "ai_intervention_label": "解释性生成"},
                "e5f60708": {"final_risk": 0.12, "category": "human", "section_title": "1 材料", "ai_intervention_label": ""},
            }
            vip_html = os.path.join(td, "vip.html")
            with open(vip_html, "w", encoding="utf-8") as f:
                f.write(
                    '<div class="r729-score-center"><b>38.50<span class="r729-score-percent">%</span></b></div>'
                    '<span data-span-id="a1b2c3d4">这是维普高风险解释性生成测试片段，长度超过十个中文字符。</span>'
                    '<span data-span-id="e5f60708">这是维普低风险人工撰写测试片段，长度同样超过十个中文字符。</span>'
                    f"<script>var R729_SPANS={json.dumps(vip_spans, ensure_ascii=False)};</script>"
                )
            rv = run_py("parse_aigc_report.py", ["--report", vip_html, "--out-dir", os.path.join(td, "out_vip")])
            self.assertEqual(rv.returncode, 0, rv.stderr)
            self.assertIn("VIP_RISK_SCORE: 38.50%", rv.stdout)
            self.assertIn("HIGH=1 | MED=0 | LOW=1", rv.stdout)

            # CNKI synthetic TXT
            cnki_txt = os.path.join(td, "cnki.txt")
            with open(cnki_txt, "w", encoding="utf-8") as f:
                f.write(
                    "知网AIGC检测报告\nAI特征显著\n"
                    "这是一段知网报告中被标记为高度疑似或者特征显著的中文学术测试段落，长度超过四十个字以确保被完整解析入库。\n"
                )
            rk = run_py("parse_aigc_report.py", ["--report", cnki_txt, "--out-dir", os.path.join(td, "out_cnki")])
            self.assertEqual(rk.returncode, 0, rk.stderr)
            self.assertIn("ENGINE_DETECTED: CNKI", rk.stdout)
            self.assertIn("HIGH=1", rk.stdout)

    def test_05_rewrite_docx_safe_and_styled_run_guard(self):
        with tempfile.TemporaryDirectory() as td:
            docx_path = os.path.join(td, "clean_paper.docx")
            make_synthetic_docx(docx_path, include_subscript=True)

            # 1) Cross-run plain replacement succeeds cleanly
            rep_ok = os.path.join(td, "rep_ok.json")
            with open(rep_ok, "w", encoding="utf-8") as f:
                json.dump(
                    [{"search_key": "市政污泥在", "old_text": "市政污泥在350 ℃条件下热解", "new_text": "市政污泥经350 ℃热解处理"}],
                    f,
                    ensure_ascii=False,
                )
            r1 = run_py("rewrite_docx_safe.py", ["--docx", docx_path, "--replacements", rep_ok])
            self.assertEqual(r1.returncode, 0, r1.stdout + r1.stderr)
            self.assertIn("Applied=1/1 | Failed=0 | XMLValid=True | BackslashPaths=0", r1.stdout)
            self.assertTrue(os.path.isfile(docx_path + ".bak"))

            # 2) Crossing subscript run ('2' in CO2) MUST be blocked by default styled-run guard!
            rep_bad = os.path.join(td, "rep_bad.json")
            with open(rep_bad, "w", encoding="utf-8") as f:
                json.dump(
                    [{"search_key": "市政污泥经", "old_text": "含CO2工业烟气", "new_text": "含CO2工业尾气"}],
                    f,
                    ensure_ascii=False,
                )
            r2 = run_py("rewrite_docx_safe.py", ["--docx", docx_path, "--replacements", rep_bad])
            self.assertEqual(r2.returncode, 2)
            self.assertIn("SKIPPED_STYLED_RUN", r2.stderr)

            # 3) Audit rewritten DOCX hygiene
            ra = run_py("audit_style_and_fidelity.py", ["--target", docx_path])
            self.assertEqual(ra.returncode, 0, ra.stderr)
            self.assertIn("[PASS] Pure Black (#000000)   : NonBlackHits=0", ra.stdout)
            self.assertIn("Native OMML Equations : 1", ra.stdout)


if __name__ == "__main__":
    unittest.main(verbosity=2)
