# Changelog

## 0.3.0 - 2026-12-12

- **独立单文件离线 HTML 小工具（手机 / 电脑双端自适应）**：新增 `scripts/build_web_tool.py` 从单一事实源生成 100% 零外链 CDN 的 `docs/index.html`、`skills/legal-writing-deai/assets/legal-writing-deai.html` 与 Release 下载件 `legal-writing-deai.html`（约 40 KB，断网双击即用）。完整内嵌：12 类体例与三档力度选择、前置本地隐私脱敏/还原、BYOK 多厂商直连（含本机 Ollama）与免 Key 一键复制双轨、与 `verify_deai.py` 同源的改前扫雷/改后硬核验引擎、中文语义去碎片行内红线 Diff，以及纯原生 JS `.docx` 读写与真 Word 原生修订版 `.docx` / 干净定稿 `.docx` 本地导出。
- **SkillHub 规范全面适配**：按腾讯 `skillhub` CLI 源码解析规则升级 `SKILL.md` 为单行双向兼容 YAML frontmatter（补齐 `slug`、`displayName`、`version`、`summary`、`tags`、`license`、`homepage` 并消除多行 `>-` 解析截断问题）；`pack_skill.py` 同步产出 `legal-writing-deai-skillhub.zip` 与独立 `legal-writing-deai.html`，并已通过 `skillhub publish --dry-run` 实机目录与 ZIP 双重预检。

## 0.2.0 - 2026-12-12

- **模块 A（实务规则与范例深化）**：新增「AI 法律逻辑滑坡」专项防线（禁把主张/辩称写为既定事实、禁互换法定模态词 `应当/必须/不得/禁止/可以/有权`、禁伪权威空背书、禁法定术语简称与跨部门混用）；扩充至 8 组全虚构前后对照示例（新增「轻改/标准/精简」三档对照、最高法要素式起诉状短格、庭审书面质证意见、二审民事上诉状）。
- **模块 B（改前打标 + 高危盲区核验）**：`verify_deai.py`（仍纯 Python 标准库零依赖）新增 `--audit-only` 单文件改前扫雷模式（自动输出 AI 味定位与第 0 步待锁定清单）；新增书名号 `《...》` 全称守恒、中文数字期限守恒（自动掩码日期防误判）、法定模态词频次审计、法定术语禁简写守卫、扩充版中国大模型 AI 味指纹库（忽略直接引文内字句）、`ai_cleanup_rate` 清零率统计及 `--allow-term` / `--extra-ai-word` / `--config` 自定义词表支持。
- **模块 C（Word 原生审阅跃升）**：`docx_track_changes.py` 新增中文修订语义去碎片合并（默认合并孤立 1–2 字虚字/标点桥，支持 `--raw-diff` 关闭）、安全解锁合并单元格表格（支持最高法要素式起诉状 `.docx` 表格修订且不破坏 `gridSpan`/`vMerge`），以及通过 `--notes-json` 或内联 `note` 将实质修改清单直接写入 Microsoft Word 原生批注（`word/comments.xml`，支持向已有批注文档无损追加并附完整 OOXML 校验）。
- **模块 D（单一事实源导出）**：新增 `references/genres.json` 与 `scripts/export_prompts.py`，支持一键导出网页大模型直贴 Prompt（已同步提交 [prompts/standalone-web-prompt.md](prompts/standalone-web-prompt.md)）及严格兼容 `cn-lawyer-ai-toolbox` `AI-02` 的 JSON / TypeScript 片段。

## 0.1.0 - 2026-12-12

- 独立拆分并整合中国法律文书去 AI 化改稿 Skill（`skills/legal-writing-deai/`），逐字保留核心 7 条原始规则并按渐进披露拆分为 `SKILL.md` + `references/` + `scripts/`。
- 融合 12 类全领域中文法律文书体例路由（民商事、知产、刑事、行政、执行仲裁、非诉函件、企业常法与通用文本），新增轻改/标准/精简三档力度与排版结构型 AI 味清理规则。
- 修正早期示例中“综上所述”保留规则与示范不一致的问题，补充民商/刑事/行政/非诉 4 组全虚构对照范例。
- 新增零第三方依赖的确定性校验脚本 `verify_deai.py`（支持 `.txt` / `.md` / `.docx` 输入，拦截脱敏占位符、案号、法条、证据编号、日期金额、直接引文与偷懒省略等风险）。
- 新增 Microsoft Word 原生修订生成器 `docx_track_changes.py`（OOXML `<w:ins>` / `<w:del>` + 双向全拒绝/全接受完整性校验 + 可选干净稿同步输出）。
- 补齐虚构端到端演示、可复现 `.skill` 打包脚本、隐私防泄密守卫及跨平台 CI。
