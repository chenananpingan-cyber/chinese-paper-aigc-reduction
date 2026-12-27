---
name: chinese-paper-aigc-reduction
description: >-
  中文学术论文系统化降 AIGC 率与协同降查重工作流（v2.1.0，Windows/macOS/Linux 跨平台零依赖）。融合 PaperYY、维普（VIP r729）与知网（CNKI）三大平台实证特征及真人核心期刊对照基线，提供“预防性起草规则 + 报告驱动锁绿打红修复 + 防上下标误伤的原生 OOXML 无损 DOCX 改写 + 跨轮交叉定位 + 零内容损耗与限定词守恒回归 + 平台期人机协同收口”。当用户需要降低中文论文 AI 率、解析 AIGC 检测报告（ZIP/HTML）、安全改写 Word 论文且不破坏格式/数据/公式/表格/引文、或从源头起草低 AI 痕迹论文段落时使用本技能。
---

# 中文学术论文降 AIGC 与协同降查重工作流（v2.1.0）

本技能面向中文期刊论文、学位论文与课程论文，提供**预防性写作 + 数据驱动事后修复**双模式、**零内容损耗**的降 AIGC 与协同降查重闭环。

> **学术诚信与安全红线**：本技能仅用于消除润色/辅助写作引入的机械腔、规范学术语域与版式细节；**严禁**伪造实验数据、篡改文献归属、删改实质论证、编造检测结果，**严禁**使用零宽字符（`\u200B`）或西里尔同形字符等作弊手段（主流检测器已可识别且属学术不端）。

---

## 模式自动路由（根据用户场景选择）

| 使用模式 | 触发条件 | 执行路径 |
| :--- | :--- | :--- |
| **模式 A：预防性起草** | 用户正在写新段落/新章节，希望从源头避免高 AI 率 | 直接遵循 [降查重与预防写作指南](./references/plagiarism-and-cnki-guide.md) 的 8 条源头写作法则，写完跑本地风格体检 |
| **模式 B：全稿/报告驱动修复** | 用户上传 PaperYY / 维普 / 知网报告，或提交整篇 `.md`/`.docx` | 执行下方**六步标准闭环**（支持跨轮交叉定位与原生 OOXML 无损 `.docx` 替换） |
| **模式 C：交互式片段精修** | 用户直接粘贴单段（`<800` 字）或单节（`>800` 字）标红文本 | `<800` 字直接输出“高危诊断 + 改写版 + 锁定未动项自检”；`>800` 字先按高危密度排序待用户选段再改 |

---

## 五条不可违反的编辑纪律

1. **绝不走“过度压缩”反效果弯路**：把句子压短、删“的”字、狂塞括号、换生僻书面动词（如“阻滞、掣肘、骤降、剥离”）会**反向推高**神经网络检测率（实测曾导致 PaperYY 从 `42.1%` 升至 `44.2%`）。应采用真人核心期刊的**自然舒展平实学术体**。
2. **锁绿打红、按 ROI 优先**：有检测报告时**严禁改动已判低风险（`LOW`/白色）片段**；优先改写字数大、AI 率高且最易见效的**方法、实验分析与系统设计章**，避免在占比 `<3%` 的结构化摘要/展望里过度消耗轮次。
3. **零事实损耗 + 限定词守恒**：全部数值、统计量、公式、三线表数据、专业术语、标准号及参考文献 `[1]→[N]` 顺序一字不动；**不得擅自删去表达真实不确定性的限定词**（“可能”“通常”“在一定条件下”“约”），防止将谨慎推论错误强化为绝对断言；严禁编造原文不存在的细节或数字。
4. **保持学术语域，避免极端摇摆**：不搞全局机械单词替换（会把所有“并不是”变成新的统一 AI 模板），也不过度口语化变成“博客腔”（每段仍保留正常学术连接与客观语气）。**10% 左右通常是中文学术语体的合理下限**，低于 10% 后再硬压往往损害论文严谨度。
5. **诚实汇报验证分级**：严禁猜测或虚报外部平台实时检测分；交付时明确区分“本地脚本已实测通过”与“待外部平台实测”。

---

## 六步标准闭环（模式 B 全稿修复）

### 第 1 步：锁定基线原稿
改写前先备份用户原稿（`.md`/`.txt`/`.docx`）作为回归基线，用于后续每轮自动化核对数值、公式、表格、引文与限定词的守恒性。

### 第 2 步：解析检测报告与跨轮交叉定位
运行报告解析脚本（支持 **PaperYY / 维普 `r729` / 知网 CNKI**；若有多轮报告，传入 `-PrevPartsPath` 自动识别连续标红的顽固 P0 段落）：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "./scripts/parse_aigc_report.ps1" `
  -ReportPath "<报告.zip或.html或目录>" `
  -OutDir "<输出目录>" `
  -PrevPartsPath "<上一轮parts.txt（可选）>"
```

脚本输出：总分与近似权重公式、逐段标注 `parts.txt`、章节红字热力表、跨轮变化统计（`STUBBORN_PERSISTENT` / `FIXED_GREEN` / `NEW_HIGH`），以及本稿专属的**红段 vs 绿段中文双字 Log-Odds 表**。

### 第 3 步：本地量化风格与 AI 句式体检
对目标文稿执行 v2.0.0 全维度体检：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "./scripts/audit_style_and_fidelity.ps1" `
  -TargetPath "<文稿.md/.txt/.docx>" `
  -CheckCitations
```

核查核心靶心（详解见 [实证特征库与改写指南](./references/empirical-fingerprint-guide.md)）：
- 括号密度 `≤ 9.0/千字`、`的` 密度 `32–44/千字`、平实学术词 `≥ 40/千字`、低风险双字词 `≥ 12/千字`、句长标准差 `SentLenSD ≥ 14`；
- 零 LLM 书面压缩动词、零维普 `r729` 点评触发词、零翻案腔（`不是…而是…` 超频）、零提示语冒号、零元叙事预告、零未定义拼凑标签、**零宽字符/西里尔伪字符 `0`**。

### 第 4 步：锁绿打红改写（兼顾降查重 + 原生 DOCX 安全回填）
1. **文本层改写**：
   - 优先精简正文里大段复述三线表的冗余参数叙述（保留全部数据与边界限定）；
   - 清理单字书面连接词（`若/便/至/按/但/不过/或/以防`）与 LLM 过渡套话，替换为实测高绿红比的双字平实词（`按照/但是/由于/或者/产生/形成/超过/主要/到`）；
   - 运用知网/维普通用的**句法重构技巧**：打散三/四项同构排比、挪动术语的句法位置（从主语挪到宾语或话题，不动术语本身）、把 `式中：` 附加说明独立成段、制造长短句自然交替；
   - 若同时降查重，遵循 [降查重与预防写作指南](./references/plagiarism-and-cnki-guide.md) 的 5 种安全重构法。
2. **仅持有 `.docx` Word 稿件时的无损原地回填（内置上下标/角标防误伤保护）**：
   - 将本轮改写整理为 `replacements.json`（参考 [examples/replacements.example.json](./examples/replacements.example.json)，单批建议 `10–20` 条），调用原生 OOXML 安全替换脚本（**零外部依赖，只改 `<w:t>` 文本节点；若替换跨过化学式下标或引用上标 `<w:vertAlign>` 将自动拦截并提示分段绕开**）：

```powershell
# Windows (PowerShell 5.1+, 零依赖)
powershell -NoProfile -ExecutionPolicy Bypass -File "./scripts/rewrite_docx_safe.ps1" `
  -DocxPath "<论文.docx>" `
  -ReplacementsPath "<replacements.json>"

# macOS / Linux / Windows (Python 3 标准库, 零依赖)
python3 ./scripts/py/rewrite_docx_safe.py --docx "<论文.docx>" --replacements "<replacements.json>"
```

### 第 5 步：零损耗 + 限定词守恒回归与 Word 卫生门禁
每轮改写后必须执行全量回归审计：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "./scripts/audit_style_and_fidelity.ps1" `
  -TargetPath "<改后文稿>" `
  -BaselinePath "<基线原稿>" `
  -DocxPath "<改后.docx（可选）>" `
  -CheckCitations
```

强制通过条件：
- `Numbers OnlyInBaseline = 0` 且 `OnlyNew = 0`；公式、表格体与参考文献列表零差异；引文 `[1]→[N]` 零乱序；
- `QualifierConservation` 告警复核无误（未擅自把“可能/通常”改成绝对断言）；
- DOCX 卫生全绿：纯黑 `#000000`、零表格底纹 `<w:shd>`、零 Unicode 伪上下标、零盘古空格、零作弊隐藏字符、文件名与 `docProps/core.xml` 不含 `AIGC/AI/降重` 字样。

### 第 6 步：平台期识别与 10 分钟人机协同收口
当纯模型迭代进入收敛平台期（分数落入 `12%–18%` 且单轮降幅 `< 2%`，剩余高危集中在纯概念/讨论段）时，立即调用手改卡生成脚本（支持将跨轮顽固红段自动置顶）：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "./scripts/generate_handoff_cards.ps1" `
  -PartsPath "<parse脚本输出的parts.txt>" `
  -OutPath "./human_polish_cards.md" `
  -MaxCards 10
```

按 [人机协同收口模板](./references/human-polish-handoff.md) 将 5–10 张带“锁定数值与引用锚点”的卡片交由作者按口语习惯重述，回填后重跑第 5 步即可一步压至 `< 10%`。

---

## 参考文档、脚本与示例索引

- 实证特征库、三大平台对照与改写范例：[references/empirical-fingerprint-guide.md](./references/empirical-fingerprint-guide.md)
- 协同降查重、预防性写作 8 法则与排版防穿帮：[references/plagiarism-and-cnki-guide.md](./references/plagiarism-and-cnki-guide.md)
- 跨轮交叉定位与平台期人机协同收口：[references/human-polish-handoff.md](./references/human-polish-handoff.md)
- 脱敏改写对照示例：[examples/sample_ai_before.md](./examples/sample_ai_before.md) → [examples/sample_human_after.md](./examples/sample_human_after.md)
- Windows PowerShell 原生脚本（零依赖）：[parse_aigc_report.ps1](./scripts/parse_aigc_report.ps1)、[audit_style_and_fidelity.ps1](./scripts/audit_style_and_fidelity.ps1)、[rewrite_docx_safe.ps1](./scripts/rewrite_docx_safe.ps1)、[generate_handoff_cards.ps1](./scripts/generate_handoff_cards.ps1)
- macOS / Linux / Windows 跨平台 Python 3 标准库脚本（零依赖）：[parse_aigc_report.py](./scripts/py/parse_aigc_report.py)、[audit_style_and_fidelity.py](./scripts/py/audit_style_and_fidelity.py)、[rewrite_docx_safe.py](./scripts/py/rewrite_docx_safe.py)、[generate_handoff_cards.py](./scripts/py/generate_handoff_cards.py)
