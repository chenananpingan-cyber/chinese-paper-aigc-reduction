# Changelog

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
