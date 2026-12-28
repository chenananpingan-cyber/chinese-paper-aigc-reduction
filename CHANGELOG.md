# Changelog

## [2.3.0] - 2026-12-28

基于真实维普（VIP `r729`）`46.18% → 6.59%`（A级低风险）终检报告的深度逆向与实测校验，全面修复维普解析器 4 处边界缺陷、沉淀最新跨平台实证盲区，并补齐 macOS 一等公民支持与三端自动化 CI：

### Fixed
- **维普 `r729` 摘要防图例污染（`parse_aigc_report.py` / `.ps1`）**：优先精准解析 `<div class="r729-analysis-text">` 并将内联 `<strong>` 标签无缝合并，彻底消除隐藏弹窗 `r729-grade-popover` 里 D 级图例文字混入 A 级低风险报告摘要的问题。
- **维普多段合并片段去重聚合**：按 `data-span-id` 首次出现顺序合并归属同一检测片段的多段 `<span data-span-id="...">`，解决跨段合并导致的 `Total/HIGH/MED/LOW` 重复计数及章节/干预统计失真问题。
- **维普片段分档阈值精确对齐 `R729_RULES`**：改用维普官方严格阈值 `final_risk > 0.50`（AI 生成）/`0.30 < final_risk <= 0.50`（混合润色）/`<= 0.30`（低风险），并改用平衡大括号 / `JSONDecoder.raw_decode` 解析 `R729_SPANS` 与 `R729_IMAGES`。

### Added
- **维普官方章节表 + 片段风险明细 + 插图 AI 检测与声明状态**：自动解析 `<section id="r729-chapters">` 章节占比表、输出每条高/中危片段的 `risk% / ai_prob% / 干预类型 / 论述角色`、解析 `R729_IMAGES` 论文插图 AI 特征告警及“AI 使用说明”检测状态。
- **macOS 真机 CI 与三端指南**：`.github/workflows/ci.yml` 新增 `macos-latest` 测试矩阵（覆盖 `ubuntu-latest` + `macos-latest` + `windows-latest`）；`SKILL.md` 与 `README.md` 优先展示三端通用的 `python3` 命令并补充 macOS 环境检查与 `.docx` 转 PDF 指南。
- **最新维普 `r729` 实证知识与回归测试**：在 `references/` 记录 `46.18% → 6.59%` 终检曲线、PaperYY 与维普英文摘要判别差异、孤立短 `式中：` 块触发 `改写` 边缘分规避法及 `R729_IMAGES` 插图防雷；在 `tests/test_suite.py` 与 `ci.yml` 补充脱敏构造的维普 `r729` 全特性回归测试。

## [2.2.0] - 2026-12-27

深度修复真实 Word（`.docx`）XML 解析与误报问题，补齐企业级 OOXML 安全保护与手改卡自动回填闭环：

### Fixed
- **真实 `.docx` XML DOM 洁净解析（`audit_style_and_fidelity.py` / `.ps1`）**：改掉直接剥离 `<[^>]+>` 的旧逻辑，改为通过 XML DOM 仅提取正文段落的 `<w:t>`，彻底排除 `<w:tbl>` 表格体、`<m:oMath>` 公式、修订删除线 `<w:delText>` 及 EndNote/NoteExpress/Zotero/交叉引用域代码 `<w:instrText>` 对正文统计与数字守恒集合的污染。
- **消除 Word/WPS 纯黑与底纹误报**：将非纯黑与单元格底纹检查精准限定至正文/页眉/页脚/脚注实际渲染 XML（`<w:color>` 非 `000000`/`auto`、`<w:shd>` 非 `auto`/`FFFFFF`），不再受未使用 `styles.xml`/`theme1.xml` 或透明底纹影响；同步修复 PowerShell 版遗漏 `$docxCheat` 触发退出码 `3` 的问题。
- **嵌套文本框防误吞（`rewrite_docx_safe.py` / `.ps1`）**：仅操作归属当前段落的非嵌套 `<w:t>`，避免外层段落吞并 `<w:txbxContent>` 文本框内容；Python 版补齐完整 `<w:document>` 命名空间扫描并保留原 ZIP 条目压缩属性。
- **PaperYY 健壮 JSON 提取与 ZIP 解压安全**：改用 `JSONDecoder.raw_decode` / 平衡大括号提取 JSON（兼容 `<script>` 尾部附带 JS 语句），并为 `.zip` 报告解压新增 Zip-Slip 路径穿越拦截。
- **跨区域 Windows PowerShell 5.1 编码兼容修复**：为全部 4 个 `.ps1` 脚本统一写入 UTF-8 BOM（`EF BB BF`）并在 `tests/test_suite.py` 加入 BOM 守护测试，彻底修复英文区域 Windows（`cp1252`）运行含中文正则 PowerShell 脚本时的解析乱码问题。

### Added
- **`.docx`-to-`.docx` 与标准 Markdown 原生表格/公式回归 + Word 终稿卫生门禁**：直接对比两份 `.docx` 的 `<m:oMath>` 公式与 `<w:tbl>` 表格体（以及标准 Markdown 管道表与 `$$...$$` 公式）；新增**残留审阅批注（`word/comments.xml`）**与**未接受修订（`<w:ins>`/`<w:del>`）**审计；新增 `--strict` / `-Strict`（回归失真返回码 `4`）与 `--json-out` / `-JsonOut` 结构化输出。
- **无报告本地高危段落热力 + 新指纹规则**：`audit_style_and_fidelity` 新增 `--top-risks N` 段落级 AI 风险排序、**相邻句同构起句（`ParallelStart`）**与**英文摘要高频 AI 词/分词链（`EnAbstractAi`）**检测。
- **OOXML 域边界/超链接保护与预演/防覆写备份**：`rewrite_docx_safe` 在 `<w:vertAlign>` 之外新增 **Word 引文/交叉引用域（`<w:fldChar>`/`<w:fldSimple>`）与超链接（`<w:hyperlink>`）边界保护**；新增 `--dry-run` / `-DryRun` 预演、`--strict` / `-Strict` 全有或全无原子门禁、多段命中歧义告警及首次 `.bak` 永不覆写保护（后续自动生成带时间戳 `.bak.<YYYYMMDD_HHMMSS>`）。
- **手改卡一键校验转 JSON 闭环**：`generate_handoff_cards` 新增 `--to-json` / `-ToJson` 与 `--strict` / `-Strict`，自动核对作者手改版是否完整保留锁定数值、标准号与 `[1]` 引用角标，并直接生成可供 `rewrite_docx_safe` 执行的 `replacements.json`。
- **跨轮 4-gram 模糊顽固段追踪与三平台对齐**：`parse_aigc_report` 在跨轮比对中引入中文 4-gram 重叠率（`≥ 0.25`），为知网（CNKI）补充总 AI 率提取与双字 Log-Odds，为 Python 维普分支补齐 `vip_summary.txt` 输出。
- **全场景自动化单测与双引擎全 4 脚本 CI**：`tests/test_suite.py` 扩充至 9 大端到端测试组，`.github/workflows/ci.yml` 的 Windows PowerShell 套件升级为覆盖全部 4 个 `.ps1` 脚本。

## [2.1.0] - 2026-12-27

补齐跨平台支持、OOXML 上下标防误伤保护、脱敏教学示例与三系统自动化 CI：

### Added
- **全套零依赖跨平台 Python 3 标准库脚本（`scripts/py/`）**：`parse_aigc_report.py`、`audit_style_and_fidelity.py`、`rewrite_docx_safe.py`、`generate_handoff_cards.py`，与 Windows PowerShell 脚本功能 100% 对等，支持 macOS / Linux / Windows 开箱即用（零 `pip` 依赖）。
- **OOXML 上下标/角标防误伤保护**：`rewrite_docx_safe.ps1` 与 `scripts/py/rewrite_docx_safe.py` 均新增 `<w:vertAlign>` 检测，若替换跨过化学式下标（如 `CO₂`）或引用上标（如 `[1]`），默认拦截并输出 `SKIPPED_STYLED_RUN` 提示（仅显式传入 `-AllowStyledCross` / `--allow-styled-cross` 时放行）。
- **脱敏教学对照示例（`examples/`）**：新增 `sample_ai_before.md`、`sample_human_after.md`（17 项体检 + 零数值/公式/表格/引文/限定词损耗回归全绿）与 `replacements.example.json`。
- **全自动单元测试与双引擎跨平台 CI**：新增 `tests/test_suite.py` 与 `.github/workflows/ci.yml`（覆盖 `ubuntu-latest` + `windows-latest` Python 3 标准库测试矩阵及 Windows PowerShell 审计/OOXML 守卫实测；同步修复知网长段关键词误判与 Windows 终端 UTF-8 流编码问题）。

## [2.0.0] - 2026-12-27

基于对 GitHub 开源学术降 AIGC 与中文去 AI 味生态代表项目的深入研读与方法融合，完成架构级升级：

### Added
- **双模式 + 长度自适应路由（`SKILL.md`）**：新增“模式 A：预防性起草 8 法则”、“模式 B：报告驱动全稿修复”与“模式 C：短段 `<800` 字交互精修 / 整节 `>800` 字排序批处理”。
- **原生 OOXML 无损 DOCX 改写脚本（`scripts/rewrite_docx_safe.ps1`）**：纯 PowerShell/.NET 实现（零 Python/`lxml` 依赖），仅修改 `<w:t>` 文本节点并跨 `<w:r>` 匹配，完整保留 Word 样式、三线表、图片、OMML 公式与页眉页脚，支持自动 `.bak` 备份与原子替换。
- **跨轮报告交叉比对与知网（CNKI）支持（`scripts/parse_aigc_report.ps1`）**：支持 `-PrevPartsPath` 自动区分 `STUBBORN_PERSISTENT`（连续顽固红段）/ `NEW_HIGH` / `FIXED_GREEN`，并新增知网文本/HTML 报告解析分支。
- **确定性语言指纹与限定词守恒审计（`scripts/audit_style_and_fidelity.ps1`）**：新增翻案腔、提示语冒号、元叙事预告、未定义拼凑标签检测，新增**零宽字符/西里尔同形作弊字符强拦截**，新增 `-BaselinePath` **限定词守恒检查（`QualifierConservation`）** 防止将谨慎科学结论误改为绝对断言。
- **三大平台特征矩阵与八大高危句式指南（`references/`）**：增补 PaperYY / 维普 `r729` / 知网 CNKI 横向对比、章节 ROI 优先级、术语句法位置挪动法、五问信息密度自检法与“伪 AI 特征避坑表”。

### Changed
- **手改卡片脚本优化（`scripts/generate_handoff_cards.ps1`）**：支持优先排序跨轮顽固红段并自动提取锁定数值、标准号与引用角标。
- **开源文档完善（`README.md`）**：补充 v2.0.0 四脚本用法、多平台适配说明与开源社区致谢。

## [1.0.0] - 2026-12-27

- 首次发布中文学术论文降 AIGC 与协同降查重 Agent Skill。
- 包含 PaperYY / 维普 `r729` 报告解析、量化风格体检与零损耗回归校验、顽固红段人机协同手改卡片生成。
