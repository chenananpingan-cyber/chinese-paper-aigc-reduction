# Chinese Paper AIGC Reduction Skill (`v2.0.0`)

[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-Antigravity%20%7C%20Claude%20Code%20%7C%20Cursor%20%7C%20Codex-black)](#快速安装)
[![PowerShell](https://img.shields.io/badge/Scripts-Windows%20PowerShell%205.1%2B%20(Zero%20Deps)-blue)](#内置脚本命令行用法windows-powershell-51)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](./LICENSE)

面向**中文学术论文（期刊论文 / 学位论文 / 课程论文）**的**预防性写作 + 数据驱动降 AIGC 率 + 协同降查重 + 原生 OOXML 无损 `.docx` 改写**全链路 Agent Skill。

本技能提炼自真实论文在 **PaperYY + 维普（VIP `r729`）+ 核心期刊真人样本（`8.3%`）** 下的多轮实测逆向实验，并在 `v2.0.0` 中系统融合了 GitHub 开源学术去 AI 化生态的最佳实践，内置 **4 个零外部依赖的 PowerShell 自动化脚本**（无需安装 Python 或第三方库）：

1. **双模式全周期**：起草前提供“预防性写作 8 法则”，成稿后提供“报告驱动锁绿打红修复”与“单段/整节自适应路由”；
2. **三平台全覆盖 + 跨轮交叉定位**：支持解析 **PaperYY / 维普（VIP `r729`）/ 知网（CNKI）** 报告，支持对比上一轮报告自动锁定连续标红的 `STUBBORN_PERSISTENT` 顽固段与双字词频 Log-Odds；
3. **原生 OOXML 无损 `.docx` 改写**：手里只有排好版的 Word 文件也能原地精准替换 `<w:t>` 文本节点（跨 `<w:r>` 匹配），不破坏任何三线表、OMML 公式、图片与页眉页脚；
4. **零内容损耗 + 限定词守恒 + 防作弊红线**：确定性脚本强制核验数值、公式、表体、引文 `[1]→[N]` 顺次与不确定性限定词（“可能/通常/约”）守恒，拦截零宽字符/西里尔同形字符，排查 Word 元数据 `core.xml` 与纯黑排版穿帮；
5. **模型收敛平台期 10 分钟人机协同收口**：自动导出带“锁定数字与引文锚点”的 Top N 顽固红段手改卡片，避免无效刷检测费。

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
├── SKILL.md                                   # Agent Skill 主指令（双模式 + 6步闭环）
├── README.md                                  # 开源说明文档
├── CHANGELOG.md                               # 版本迭代日志
├── LICENSE                                    # MIT 协议
├── references/
│   ├── empirical-fingerprint-guide.md         # 三平台矩阵、量化靶心、8大高危句式与红绿词表
│   ├── plagiarism-and-cnki-guide.md           # 预防写作8法则、协同降查重与Word防穿帮规范
│   └── human-polish-handoff.md                # 跨轮交叉定位与平台期10分钟人机协同模板
└── scripts/
    ├── parse_aigc_report.ps1                  # PaperYY / 维普 r729 / 知网报告解析与跨轮对比
    ├── audit_style_and_fidelity.ps1           # 风格体检 + 限定词与零损耗回归 + DOCX卫生审计
    ├── rewrite_docx_safe.ps1                  # 原生 OOXML 无损 DOCX 原地文本替换（零Python依赖）
    └── generate_handoff_cards.ps1             # 顽固红段手改卡片生成（自动锁定数值与引文）
```

---

## 快速安装

### 1. Google Antigravity（全局生效）
```powershell
git clone https://github.com/chenananpingan-cyber/chinese-paper-aigc-reduction.git "$env:USERPROFILE\.gemini\config\skills\chinese-paper-aigc-reduction"
```

### 2. 项目级安装（适配 Antigravity / Claude Code / Cursor / Codex / Cline）
将本仓库克隆或复制到目标论文项目的 `.agents/skills/chinese-paper-aigc-reduction/`（或 `.claude/skills/chinese-paper-aigc-reduction/`）目录即可自动加载。

---

## 内置脚本命令行用法（Windows PowerShell 5.1+）

### 1. 解析 PaperYY / 维普 / 知网报告（支持跨轮对比）
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\parse_aigc_report.ps1 `
  -ReportPath ".\检测报告.zip" `
  -OutDir ".\parsed_r2" `
  -PrevPartsPath ".\parsed_r1\parts.txt"
```

### 2. 全维度风格体检 + 零损耗与限定词守恒回归 + Word 卫生审计
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\audit_style_and_fidelity.ps1 `
  -TargetPath ".\paper.md" `
  -BaselinePath ".\paper_baseline.md" `
  -DocxPath ".\paper.docx" `
  -CheckCitations
```

### 3. 原生 OOXML 无损改写 Word（`.docx`）
准备 `replacements.json`（格式：`[{"search_key":"唯一子串","old_text":"原文","new_text":"改写后"}]`）：
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\rewrite_docx_safe.ps1 `
  -DocxPath ".\论文.docx" `
  -ReplacementsPath ".\replacements.json"
```

### 4. 生成顽固红段 10 分钟人机协同手改卡片
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\generate_handoff_cards.ps1 `
  -PartsPath ".\parsed_r2\parts.txt" `
  -OutPath ".\human_polish_cards.md" `
  -MaxCards 10
```

---

## 开源参考与致谢

本项目 `v2.0.0` 在自身实证迭代的基础上，研读并吸收了以下优秀开源项目的架构思路与编辑纪律，特此致谢：
- [op7418/Humanizer-zh](https://github.com/op7418/Humanizer-zh)（事实与不确定性限定词守恒的编辑优先级设计）
- [junbolian/Academic-Humanizer](https://github.com/junbolian/Academic-Humanizer)（中文 8 大实证 AI 句式、拼凑标签与确定性回归核验思路）
- [qingshanliuci/cnki-aigc---skill](https://github.com/qingshanliuci/cnki-aigc---skill)（知网 5 大语言模式、术语句法位置挪动与 `<800字` 交互/批量路由）
- [houlaisan/deai-academic-zh](https://github.com/houlaisan/deai-academic-zh)（维普章节降率 ROI 排序与五问信息密度自检法）
- [ChHsiching/chhsich-thesis-aigc-skills](https://github.com/ChHsiching/chhsich-thesis-aigc-skills)（预防性写作双模式、跨报告交叉比对与 OOXML `<w:t>` 级无损改写思路）
- [free-revalution/AIGC-Detector-Pro](https://github.com/free-revalution/AIGC-Detector-Pro)（多维语义剖析与中英双语改写技法）

---

## 学术诚信声明

本工具仅用于辅助研究者改进学术表达清晰度、消除润色阶段引入的机械化措辞与排版瑕疵、并验证修改过程中的数据、公式、限定词与文献引用守恒性。使用者应严格遵守所在高校、期刊及学术机构的学术规范与 AI 使用披露要求，切勿用于任何形式的学术不端行为。
