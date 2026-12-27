# Changelog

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
