# Chinese Paper AIGC Reduction Skill

[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-Antigravity%20%7C%20Claude%20Code%20%7C%20Cursor-black)](#快速安装)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](./LICENSE)

面向**中文学术论文（期刊论文 / 学位论文 / 课程论文）**的数据驱动降 AIGC 率与协同降查重 Agent Skill。

这套工作流提炼自真实论文在 **PaperYY + 维普（VIP `r729`）+ 核心期刊真人样本（8.3%）** 下的多轮实测逆向实验，内置 3 个可直接运行的 PowerShell 自动化审计脚本，解决三大痛点：
1. **避免越改越高**：用实证数据纠正“狂缩句子、删‘的’字、换生僻书面动词、狂加括号”的经典反效果坑；
2. **锁绿打红、零内容损耗**：精准解析检测报告，绝不误伤已通过绿段，并通过回归脚本强制保证**全部数值、公式、三线表与参考文献 `[1]→[N]` 顺序零漂移**；
3. **兼顾降查重、版式防穿帮与 10 分钟人机协同收口**：避开同义词硬替导致的 AIGC 反弹，排查 Word 元数据与纯黑排版细节，并在模型收敛平台期自动导出顽固红段“手改卡片”。

---

## 实测下降曲线（匿名脱敏工科论文多轮追踪）

| 迭代阶段 | 策略 | PaperYY 总 AIGC 率 | 高风险段数 (`HIGH`) | 低风险段数 (`LOW`) |
| :--- | :--- | :---: | :---: | :---: |
| 初始压缩版 | 传统思路（短句压缩、高括号密度 `31.6/千字`、低`的`密度 `13.5`） | `44.2%` | `95` | `9` |
| 第 1 轮 | 对标核心期刊真人样本（`8.3%`）展开自然平实学术句 | `28.8%` (`-15.4%`) | `60` | `76` |
| 第 2 轮 | 锁绿打红，清理 LLM 书面压缩动词 | `21.3%` (`-7.5%`) | `43` | `82` |
| 第 3 轮 | 清除多余一次性括号缩写，拆分公式 `式中：` 附加说明 | `19.3%` (`-2.0%`) | `40` | `110` |
| 第 4 轮 | 清零 LLM 过渡连接套话与多段同构模板（英文摘要降至 `0%` 红） | `18.4%` (`-0.9%`) | `37` | `107` |
| 第 5 轮 / 收口 | 精简与三线表重复的红段 + 切换双字平实词 + 顽固红段手改卡 | 冲刺 `< 10%` | — | — |

> **关键发现**：在 100+ 绿段与 37 段顽固红段的双字 Log-Odds 统计中，`按照`、`但是`、`由于`、`或者`、`产生`、`形成`、`超过`、`主要`、`到` 显著偏向低风险，而单字书面词（`若`/`便`/`至`/`按`/`但`/`不过`/`或`/`以防`）与 LLM 过渡套话（`针对这一问题`/`在此基础上`/`不仅...而且`）显著推高风险。

---

## 目录结构

```text
chinese-paper-aigc-reduction/
├── SKILL.md                                   # Agent Skill 主指令（六步标准工作流）
├── README.md                                  # 仓库说明文档
├── LICENSE                                    # MIT 协议
├── references/
│   ├── empirical-fingerprint-guide.md         # 量化靶心表、红绿词表、7大模块改写范例
│   ├── plagiarism-and-cnki-guide.md           # 降查重协同策略与 Word 防穿帮红线
│   └── human-polish-handoff.md                # 平台期 10 分钟人机协同收口模板
└── scripts/
    ├── parse_aigc_report.ps1                  # PaperYY / 维普 ZIP 报告一键解析与双字统计
    ├── audit_style_and_fidelity.ps1           # 风格体检 + 零损耗回归比对 + DOCX 元数据检查
    └── generate_handoff_cards.ps1             # 顽固红段“手改卡片”（自动锁定数值与引用）
```

---

## 快速安装

### 1. Google Antigravity（全局生效）
```powershell
git clone https://github.com/chenananpingan-cyber/chinese-paper-aigc-reduction.git "$env:USERPROFILE\.gemini\config\skills\chinese-paper-aigc-reduction"
```

### 2. 项目级安装（适配 Antigravity / Claude Code / Cursor / Codex）
将本仓库放入目标论文项目的 `.agents/skills/chinese-paper-aigc-reduction/`（或 `.claude/skills/chinese-paper-aigc-reduction/`）目录即可被自动发现。

---

## 内置脚本命令行用法（Windows PowerShell 5.1+）

### 1. 解析 PaperYY / 维普 AIGC 报告压缩包
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\parse_aigc_report.ps1 `
  -ReportPath ".\检测报告.zip" `
  -OutDir ".\parsed_report"
```

### 2. 运行风格体检 + 基线零损耗回归 + Word 卫生检查
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\audit_style_and_fidelity.ps1 `
  -TargetPath ".\paper.md" `
  -BaselinePath ".\paper_baseline.md" `
  -DocxPath ".\paper.docx" `
  -CheckCitations
```

### 3. 平台期自动生成顽固红段手改卡片
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\generate_handoff_cards.ps1 `
  -PartsPath ".\parsed_report\parts.txt" `
  -OutPath ".\human_polish_cards.md" `
  -MaxCards 10
```

---

## 学术诚信声明

本工具仅用于辅助研究者改进学术表达清晰度、消除润色阶段引入的机械化措辞与排版瑕疵、并验证修改过程中的数据与文献引用守恒性。使用者应严格遵守所在高校、期刊及学术机构的学术规范与 AI 使用披露要求，切勿用于学术不端行为。
