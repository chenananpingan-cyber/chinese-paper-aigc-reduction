---
name: chinese-paper-aigc-reduction
description: >-
  中文学术论文系统化降 AIGC 率与协同降查重工作流。基于 PaperYY、维普（VIP r729）及知网通用特征与真人核心期刊对照基线，执行“报告解析 → 量化体检 → 锁绿打红定点改写 → 零内容损耗守恒回归 → Word排版与元数据去痕 → 平台期人机协同收口”。当用户需要降低中文论文 AI 痕迹、解析 AIGC 检测报告（ZIP/HTML）、同步降查重且不丢失实验数据/公式/表格/文献引用，或排查论文版式与元数据穿帮时使用本技能。
---

# 中文学术论文降 AIGC 与协同降查重工作流

本技能用于对中文期刊论文、课程论文及学位论文执行**数据驱动、零内容损耗**的降 AIGC 与协同降查重迭代，覆盖从检测报告解析、句法词汇去痕、内容守恒回归到 Word 版式卫生检查的全链路。

> **合规与诚信边界**：本技能仅用于消除润色或辅助写作引入的机器腔、优化句法可读性并规范学术版式；**严禁**编造实验数据、篡改文献出处、删改实质论证或伪造检测结果。

---

## 核心原则与反直觉避坑红线

1. **铁律一：严禁“过度压缩”（已实测反效果）**
   - 常见误区是把句子越写越短、删掉“的”字、大量使用括号塞参数、替换为生僻书面短动词（如“阻滞、掣肘、骤降、折算、剥离”）。实测表明这种做法会**反向推高**神经网络 AIGC 检测率（实测曾导致 PaperYY 从 `42.1%` 反弹至 `44.2%`）。
   - 正确方向是对标真人已发表核心期刊的**自然舒展平实学术体**：展开括号内容、恢复合理的“的”字密度、用双字常用学术连接词替代单字书面连接词。
2. **铁律二：锁绿打红，绝不破坏已通过片段**
   - 拿到检测报告后，**严禁触碰任何已判为低风险（`LOW` / 绿色）的片段**，仅对高风险（`HIGH`）与中风险（`MEDIUM`）片段执行外科手术式定点改写。
3. **铁律三：零内容损耗守恒**
   - 无论迭代多少轮，必须通过脚本回归校验保证：**正文与摘要全部数值零增减、所有数学/化学公式零改动、表格数据单元格零改动、参考文献 `[1]→[N]` 顺次编号零乱序、核心方法学边界与严谨限定零丢失**。
4. **铁律四：客观汇报，识别模型收敛下限**
   - 绝不预测或虚报外部在线检测平台的实时分数；每次改写后明确区分“已本地脚本实测通过”与“待外部平台实测”。当模型自改进入平台期（通常 `12%–18%`、单轮降幅 `<2%`）时，主动转入第 6 步“人机协同收口”，避免无意义消耗检测费用。

---

## 六步标准执行流程

### 第 1 步：锁定基线原稿
在开始任何改写前，先将用户原始定稿复制一份作为回归基线（如 `baseline_source.md` 或原 `.docx` 备份），确保后续每轮改写都能自动核对数值、公式、表格与引用的守恒性。

### 第 2 步：解析检测报告（有报告时必做）
若用户提供了 PaperYY 或维普（VIP）导出的检测报告压缩包（`.zip`）或解压目录，运行解析脚本：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "./scripts/parse_aigc_report.ps1" `
  -ReportPath "<报告.zip或目录路径>" `
  -OutDir "<输出目录>"
```

脚本将自动识别报告类型（`PaperYY` / `VIP`），输出：
- 总 AIGC 风险值与 `HIGH / MEDIUM / LOW / UNCHECKED` 字符占比；
- 逐段标注清单 `parts.txt`（供精确锁绿打红）；
- 章节/位置红字分布热力表（快速识别最重灾区）；
- 本稿专属的**红段 vs 绿段中文双字 Log-Odds 统计表**（直接暴露哪些高频词在本稿里正触发高风险）。

### 第 3 步：运行本地量化风格体检
对当前待改文稿（支持 `.md` / `.txt` / `.docx`）执行体检脚本：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "./scripts/audit_style_and_fidelity.ps1" `
  -TargetPath "<当前文稿路径>" `
  -CheckCitations
```

重点对照真人核心期刊低风险靶心（详见 [实证特征与去痕指南](./references/empirical-fingerprint-guide.md)）：
- 括号密度：`≤ 9 / 千字`
- 结构助词 `的` 密度：`33–42 / 千字`
- 双字平实常用学术词密度：`≥ 42 / 千字`
- LLM 书面压缩动词：`0`；维普 `r729` 点评修辞触发词：`0`；LLM 过渡连接套话：`≤ 1`
- 句长标准差 `SentLenSD`：`≥ 14`

### 第 4 步：锁绿打红与协同降查重改写
仅针对第 2 步定位出的 `[high]` / `[medium]` 片段（无报告时针对第 3 步指标异常的段落）执行改写：
1. **结构减冗**：检查正文是否大段复述了三线表已列全的参数（常见于方法/情景设定、边界清单），精简重复叙述并将必要严谨限定保留在表注或精炼段内，同时保留全部关键数值与文献引用。
2. **词汇与句法重构**：按 [实证特征与去痕指南](./references/empirical-fingerprint-guide.md) 清除单字书面连接词与 LLM 过渡套话，替换为实测高绿红比的双字平实连接词；拆分多段同构模板（如连用多段相同起句、多联分号排比）；将公式下方 `式中：` 块中夹带的附加说明拆为独立段落。
3. **降查重协同**：若用户同时面临知网/维普查重压力，遵循 [降查重与排版防穿帮指南](./references/plagiarism-and-cnki-guide.md) 采用“语态主语切换 + 因果倒置 + 图表分流 + 横向综述归类”，严禁破坏术语、标准号与原数据。

### 第 5 步：零损耗回归校验与 Word 卫生检查
每轮改写完成后，必须运行回归审计并全部通过后再交付：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "./scripts/audit_style_and_fidelity.ps1" `
  -TargetPath "<改后文稿路径>" `
  -BaselinePath "<基线原稿路径>" `
  -DocxPath "<生成的DOCX路径（可选）>" `
  -CheckCitations
```

强制验收标准：
- `REGRESSION_NUMS`：`OnlyOld = 0` 且 `OnlyNew = 0`（数值零增减）；
- 公式数、表格结构、参考文献列表零异常，正文引用严格按 `1 → N` 顺次出现；
- 无中英盘古空格、无 Unicode 伪上下标（`₀₁₂³`）、无 AI 正文内联加粗（`**`）；
- 若提供 `-DocxPath`：检查 `docProps/core.xml` 无 `AIGC/AI` 残留字样、确认纯黑字体（`#000000`）与零单元格底纹，且外部提交文件名不包含 `_降AIGC`、`_改写`、`_AI` 等敏感标签。

### 第 6 步：平台期判断与 10 分钟人机协同收口
若连续两轮实测后出现以下任一信号：
- AIGC 率已降至 `12%–18%` 且单轮降幅 `< 2%`；
- 剩余高风险仅集中在摘要前半、研究边界与讨论等纯概念阐述段；

则说明单靠同一大模型自改已触及分布下限。此时立即运行手改卡片生成脚本：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "./scripts/generate_handoff_cards.ps1" `
  -PartsPath "<parse脚本输出的parts.txt>" `
  -OutPath "./human_polish_cards.md" `
  -MaxCards 10
```

按 [人机协同收口模板](./references/human-polish-handoff.md) 将仅剩的 5–10 个高权重红段（附每段自动抽取的“锁定数值与引用清单”）交给作者用个人习惯快速重述，回填后重跑第 5 步零损耗回归校验，即可一步将 PaperYY / 维普 / 知网稳定压至 `< 10%`。

---

## 参考文档与脚本索引

- 实证特征、红绿词表与分模块改写范例：[references/empirical-fingerprint-guide.md](./references/empirical-fingerprint-guide.md)
- 协同降查重与 Word 防穿帮规范：[references/plagiarism-and-cnki-guide.md](./references/plagiarism-and-cnki-guide.md)
- 平台期人机协同手改收口模板：[references/human-polish-handoff.md](./references/human-polish-handoff.md)
- 报告解析脚本：[scripts/parse_aigc_report.ps1](./scripts/parse_aigc_report.ps1)
- 风格体检与零损耗回归脚本：[scripts/audit_style_and_fidelity.ps1](./scripts/audit_style_and_fidelity.ps1)
- 顽固红段手改卡生成脚本：[scripts/generate_handoff_cards.ps1](./scripts/generate_handoff_cards.ps1)
