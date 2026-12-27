# Chinese Paper AIGC Reduction Skill (`v2.2.0`)

[![Cross-Platform CI](https://github.com/chenananpingan-cyber/chinese-paper-aigc-reduction/actions/workflows/ci.yml/badge.svg)](https://github.com/chenananpingan-cyber/chinese-paper-aigc-reduction/actions/workflows/ci.yml)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-Antigravity%20%7C%20Claude%20Code%20%7C%20Cursor%20%7C%20Codex-black)](#快速安装)
[![Cross-Platform](https://img.shields.io/badge/Zero%20Deps-PowerShell%205.1%2B%20%7C%20Python%203%20Stdlib-blue)](#跨平台脚本命令行用法)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](./LICENSE)

面向**中文学术论文（期刊论文 / 学位论文 / 课程论文）**的**预防性写作 + 无报告热力预检 + 数据驱动降 AIGC 率 + 协同降查重 + 防上下标/引文域/超链接破坏的原生 OOXML 无损 `.docx` 改写**全链路 Agent Skill。

本技能提炼自真实论文在 **PaperYY + 维普（VIP `r729`）+ 核心期刊真人样本（`8.3%`）** 下的多轮实测逆向实验，并融合了 GitHub 开源学术去 AI 化生态的工程实践，同时提供 **Windows 原生 PowerShell** 与 **macOS / Linux / Windows 跨平台 Python 3 标准库**两套完全零外部依赖的自动化脚本（均通过 Linux/POSIX + Windows GitHub Actions CI 全脚本回归验证）：

1. **三合一全周期**：起草前提供“预防性写作 8 法则”，送测前提供 **19 项风格/英文摘要/相邻同构句审计 + Top N 段落本地高危热力预检（`--top-risks` / `--json-out`）**，送测后执行“报告驱动锁绿打红修复”；
2. **三平台全覆盖 + 跨轮 4-gram 顽固段追踪**：支持解析 **PaperYY / 维普（VIP `r729`）/ 知网（CNKI）** 报告（内置 Zip-Slip 安全校验与 PaperYY 流式 JSON 解析），支持对比上一轮报告用前缀 + 中文 4-gram 重叠率精准追踪连续标红的 `STUBBORN_PERSISTENT` 顽固段与双字词频 Log-Odds；
3. **企业级原生 OOXML 无损 `.docx` 改写**：手里只有排好版的 Word 文件也能原地精准替换非嵌套 `<w:t>` 文本节点（跨 `<w:r>` 匹配，不误吞文本框 `<w:txbxContent>`），主动拦截跨越**化学式下标/引文上标（`<w:vertAlign>`）、EndNote/NoteExpress/Zotero 引文与交叉引用域（`<w:fldChar>`）、超链接（`<w:hyperlink>`）**的危险替换；内置 `--dry-run` 预演、`--strict` 原子门禁、多段歧义告警与**不覆写初稿的 `.bak` 时间戳备份**；
4. **XML DOM 零内容损耗回归 + Word 终稿卫生门禁**：基于 XML DOM 解析 `.docx`（彻底排除表格、公式、`<w:delText>` 修订删除线与 `<w:instrText>` 域代码污染），支持 **`.docx`-to-`.docx` 原生表格与 OMML 公式回归**及标准 Markdown 表/公式回归；精准限定渲染层纯黑与非白底纹检查（零误报），并新增**残留批注（`word/comments.xml`）与未接受修订（`<w:ins>`/`<w:del>`）门禁**，硬拦截零宽/西里尔作弊字符；
5. **平台期 10 分钟人机协同 + 一键校验回填闭环**：自动导出带“锁定数值/标准号/引文锚点”的 Top N 顽固红段手改卡片，作者填完后通过 `--to-json --strict` 自动核对锚点零丢失并直接生成可供 `rewrite_docx_safe` 执行的 `replacements.json`。

---

## 实测下降曲线（匿名脱敏工科论文多轮追踪）

| 迭代阶段 | 策略 | PaperYY 总 AIGC 率 | 高风险 (`HIGH`) | 低风险 (`LOW`) |
| :--- | :--- | :---: | :---: | :---: |
| 初始压缩版 | 传统反效果误区（短句压缩、高括号 `31.6/千字`、低`的` `13.5`） | `44.2%` | `95` | `9` |
| 第 1 轮 | 对标核心期刊真人样本（`8.3%`）展开自然平实学术句 | `28.8%` (`-15.4%`) | `60` | `76` |
| 第 2 轮 | 锁绿打红，清零 LLM 书面压缩动词 | `21.3%` (`-7.5%`) | `43` | `82` |
| 第 3 轮 | 删去一次性冗余括号缩写，拆离 `式中：` 附加说明 | `19.3%` (`-2.0%`) | `40` | `110` |
| 第 4 轮 | 清零 LLM 过渡套话与多段同构模板（英文摘要降至 `0%` 红） | `18.4%` (`-0.9%`) | `37` | `107` |
| 第 5 轮 / 收口 | 精简复述三线表的冗余红段 + 双字平实词 + 顽固红段手改卡 | 冲刺 `< 10%` | — | — |

---

## 目录结构

```text
chinese-paper-aigc-reduction/
├── SKILL.md                                   # Agent Skill 主指令（三模式路由 + 6步双平台闭环）
├── README.md                                  # 开源说明文档
├── CHANGELOG.md                               # 版本迭代日志
├── LICENSE                                    # MIT 协议
├── .github/workflows/ci.yml                   # Linux (POSIX) + Windows 全 4 脚本自动化 CI
├── references/
│   ├── empirical-fingerprint-guide.md         # 三平台矩阵、量化靶心、8大高危句式与红绿词表
│   ├── plagiarism-and-cnki-guide.md           # 预防写作8法则、协同降查重与Word防穿帮规范
│   └── human-polish-handoff.md                # 跨轮交叉定位、10分钟手改与一键校验回填流程
├── examples/
│   ├── sample_ai_before.md                    # 脱敏教学样稿（高危 AI 特征对照）
│   ├── sample_human_after.md                  # 脱敏教学样稿（零损耗去 AI 改写后，19/19 PASS）
│   └── replacements.example.json              # OOXML 无损改写 JSON 示例
├── tests/
│   └── test_suite.py                          # 全功能零依赖单元测试（覆盖 DOM/域保护/回填/Zip-Slip）
└── scripts/
    ├── parse_aigc_report.ps1                  # [Windows] PaperYY/维普/知网解析 + 4-gram 跨轮对比
    ├── audit_style_and_fidelity.ps1           # [Windows] 19项审计 + 段落热力 + DOM 回归 + Word卫生
    ├── rewrite_docx_safe.ps1                  # [Windows] 原生 OOXML 改写（上下标/域/超链接/DryRun）
    ├── generate_handoff_cards.ps1             # [Windows] 顽固红段手改卡导出 & 锚点校验转 JSON
    └── py/                                    # [macOS / Linux / Windows] 零依赖 Python 3 标准库等价套件
        ├── parse_aigc_report.py
        ├── audit_style_and_fidelity.py
        ├── rewrite_docx_safe.py
        └── generate_handoff_cards.py
```

---

## 快速安装

### 1. Google Antigravity（全局生效）
```powershell
# Windows (PowerShell)
git clone https://github.com/chenananpingan-cyber/chinese-paper-aigc-reduction.git "$env:USERPROFILE\.gemini\config\skills\chinese-paper-aigc-reduction"
```
```bash
# macOS / Linux
git clone https://github.com/chenananpingan-cyber/chinese-paper-aigc-reduction.git ~/.gemini/config/skills/chinese-paper-aigc-reduction
```

### 2. 项目级安装（适配 Antigravity / Claude Code / Cursor / Codex / Cline）
将本仓库放入目标论文项目的 `.agents/skills/chinese-paper-aigc-reduction/`（或 `.claude/skills/chinese-paper-aigc-reduction/`）目录即可自动加载。

---

## 跨平台脚本命令行用法

### 方式 A：macOS / Linux / Windows（Python 3 标准库，零 `pip` 依赖）
```bash
# 1. 解析 PaperYY / 维普 / 知网报告（含 Zip-Slip 校验与 4-gram 跨轮比对）
python3 scripts/py/parse_aigc_report.py --report ./report_r2.zip --out-dir ./parsed_r2 --prev-parts ./parsed_r1/parts.txt

# 2. 19 项风格/英文摘要/同构句体检 + 段落热力 + 零损耗与限定词回归 + DOCX 卫生审计 + JSON 导出
python3 scripts/py/audit_style_and_fidelity.py --target ./examples/sample_human_after.md --baseline ./examples/sample_ai_before.md --check-citations --top-risks 5 --strict --json-out ./audit.json

# 3. 原生 OOXML 无损改写 .docx（先 --dry-run 预演，再 --strict 落盘）
python3 scripts/py/rewrite_docx_safe.py --docx ./paper.docx --replacements ./examples/replacements.example.json --dry-run
python3 scripts/py/rewrite_docx_safe.py --docx ./paper.docx --replacements ./examples/replacements.example.json --strict

# 4. 导出顽固红段手改卡片 -> 作者填完后一键校验锚点并转回 replacements.json
python3 scripts/py/generate_handoff_cards.py --parts ./parsed_r2/stubborn_parts.txt --out ./human_polish_cards.md --max-cards 10
python3 scripts/py/generate_handoff_cards.py --to-json ./human_polish_cards.md --out ./replacements.json --strict

# 5. 运行全套单元测试
python3 -m unittest discover -s tests -p "test_*.py" -v
```

### 方式 B：Windows 原生 PowerShell 5.1+（无需安装 Python）
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\parse_aigc_report.ps1 -ReportPath ".\report_r2.zip" -OutDir ".\parsed_r2" -PrevPartsPath ".\parsed_r1\parts.txt"
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\audit_style_and_fidelity.ps1 -TargetPath ".\examples\sample_human_after.md" -BaselinePath ".\examples\sample_ai_before.md" -CheckCitations -TopRisks 5 -Strict -JsonOut ".\audit.json"
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\rewrite_docx_safe.ps1 -DocxPath ".\paper.docx" -ReplacementsPath ".\examples\replacements.example.json" -DryRun
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\rewrite_docx_safe.ps1 -DocxPath ".\paper.docx" -ReplacementsPath ".\examples\replacements.example.json" -Strict
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\generate_handoff_cards.ps1 -PartsPath ".\parsed_r2\stubborn_parts.txt" -OutPath ".\human_polish_cards.md" -MaxCards 10
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\generate_handoff_cards.ps1 -ToJson ".\human_polish_cards.md" -OutPath ".\replacements.json" -Strict
```

---

## 开源参考与致谢

本项目在自身实证迭代的基础上，研读并吸收了以下优秀开源项目的架构思路与编辑纪律，特此致谢：
- [op7418/Humanizer-zh](https://github.com/op7418/Humanizer-zh)（事实与不确定性限定词守恒的编辑优先级设计）
- [junbolian/Academic-Humanizer](https://github.com/junbolian/Academic-Humanizer)（中文 8 大实证 AI 句式、拼凑标签与确定性回归核验思路）
- [qingshanliuci/cnki-aigc---skill](https://github.com/qingshanliuci/cnki-aigc---skill)（知网 5 大语言模式、术语句法位置挪动与 `<800` 字交互/批量路由）
- [houlaisan/deai-academic-zh](https://github.com/houlaisan/deai-academic-zh)（维普章节降率 ROI 排序与五问信息密度自检法）
- [ChHsiching/chhsich-thesis-aigc-skills](https://github.com/ChHsiching/chhsich-thesis-aigc-skills)（预防性写作双模式、跨报告交叉比对与 OOXML `<w:t>` 级无损改写思路）
- [free-revalution/AIGC-Detector-Pro](https://github.com/free-revalution/AIGC-Detector-Pro)（多维语义剖析与中英双语改写技法）

---

## 学术诚信声明

本工具仅用于辅助研究者改进学术表达清晰度、消除润色阶段引入的机械化措辞与排版瑕疵、并验证修改过程中的数据、公式、限定词与文献引用守恒性。使用者应严格遵守所在高校、期刊及学术机构的学术规范与 AI 使用披露要求，切勿用于任何形式的学术不端行为。
