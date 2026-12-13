# Changelog

## 0.3.6 - 2026-12-13

紧急热修第三方交叉审计（Claude Opus 5.5）发现的 P0 崩溃 Bug 及页码/对齐边界缺陷：

- **热修 `--edits-json` 删段 `NameError` 崩溃（P0，`docx_track_changes.py`）**：
  - 移除 `generate_redline_from_edits` 删除分支误入的 `deleted_style_templates[eidx]` 残留引用，并新增 `--edits-json` 删段回归测试；
  - 文本对齐跳过受保护不可删段时不再占用删插替换配对名额；
  - 收紧标题前缀正则，避免 `2025.5.12` 等日期开头段落被误判为编号标题。
- **补全卷宗页码范围与中文页码核验（P1，`verify_deai.py` & `web/template.html`）**：
  - 支持 `卷宗第12页至第28页`（重复「第」字区间）、`证据卷第5页`（无卷序号）及 `卷宗第十二页`（中文页码），Python 与浏览器端保持行为一致且零后行断言。

## 0.3.5 - 2026-12-13

修补独立交叉审计实测暴露的 4 项确定性核验盲区与 Word 修订批注锚点缺陷（Python 与单文件 HTML 工具双端同步）：

- **确定性核验盲区补齐（`verify_deai.py` & `web/template.html`）**：
  - 支持带小数点的合同/规章条款号（如 `第7.2条`、`第7.2.1条`）及「之一/之二」条号锁定与归一化；
  - 支持 `卷宗第12–28页`、`案卷第5页`、`证据册第3-8页` 及短破折号 `–` / 波浪号 `~～` 卷宗页码范围拦截；
  - 支持无年份月日（如 `同年5月12日`、`5月20日`）独立进入 `dates` 校验并在期限提取前掩码，杜绝 `12日`/`20日` 误归入 `durations` 且精准拦截改错月份/日期；
  - 浏览器离线版继续保持零正则后行断言（兼容 Safari / iOS 15–16.3）。
- **Word 原生修订段落对齐与批注锚点加固（`docx_track_changes.py`）**：
  - 对齐 DP 新增同编号小标题前缀（如 `四、` / `（一）` / `1.`）结构加权，确保改写后的同号标题原地修订并完整保留原黑体/加粗样式；
  - 文本对齐发生相邻删插替换时，自动继承被替换原段的排版样式，并将指向已删除原段的 `--notes-json` 批注自动重绑至存活的新段落，防止接受修订后批注失锚。

## 0.3.4 - 2026-12-13

清零终审复核报告中的全部 3 项 P0、10 项 P1 与 6 项 P2：

- **网页本地脱敏与还原安全闭环（W-F1 ~ W-F4）**：
  - 既有占位符识别限定 1–3 位短序号，彻底拦截 `[联系电话138-…]` / `［银行账号…］` 标记伪装绕过（W-F1）；
  - 重叠敏感区间改为并集合并，杜绝长自定义词截断手机号暴露尾号（W-F2）；
  - 会话批次改为 `crypto.getRandomValues` 生成的不可预测随机标识，且严格还原模式下只要存在任何跨会话/未解析标记或超量次数即拒绝替换、不改动正文（W-F3）；
  - 支持零宽空格（`\u200B`–`\u200D`）分隔手机号与 NFD 组合音标邮箱脱敏（W-F4）。
- **OOXML 修订、段落对齐与容器安全加固（A1 ~ A2, A5, S-F1 ~ S-F4, S-F6 ~ S-F7, W-F5 ~ W-F8, P-1）**：
  - 预算内窗口直接走最优 DP，消除唯一锚点跨过重复条款导致干净稿丢加粗的新回归（A1）；网页 `replace_whole` 与 `pair` 分别按原稿/改稿生成 `rPr` 并在段落样式变化时补 `w:pPrChange`（A2）；网页导出将 `U+2028` 保留为段内软换行 `<w:br/>` 而非拆段（A5）；
  - 补全 `zlib.error` / `LZMAError` / `EOFError` 等解压异常受控捕获（S-F1）；双输出发布移除原位覆盖兜底并在恢复失败时完整保留磁盘备份与可恢复路径（S-F2）；共享临时文件清理作用域避免空文件残留（S-F6）；
  - 浏览器与工具箱 ZIP64 解析改为 fail-closed（校验 EOCD 注释长度、单盘不变式、ZIP64 记录长度、非哨兵字段一致、严格 `cdOff + cdSize` 边界与必需 `0x0001` 扩展字段）（S-F3）；`verify_deai.py` 通过 ASCII 小写映射读取单份大小写变体 `WORD/DOCUMENT.XML`（S-F4）；四端统一 OPC 部件名语法校验与 ASCII 折叠（S-F7）；
  - 浏览器引文别名 8 字窗口改按 Unicode 码点切片对齐 Python（W-F5）；网页超预算重复段窗口新增有界 Myers 精确对齐（W-F6）；360px 移动端 Tab 防「验」单字成行（W-F7）；单字法定模态词「应」纳入语义去碎片保护（W-F8）；新增 Release 发布后自动重建比对 SHA-256 验签 workflow（P-1）。

## 0.3.3 - 2026-12-13

- **独立单文件 HTML 移动端窄屏 Tab 适配修复**：在 `<=600px` 手机窄屏下将顶部三段式导航栏切换为三等分自适应网格折行布局，彻底解决 390px 手机屏幕下标签文字碰撞与右侧截断问题，同步更新 GitHub Release 单文件离线 HTML、GitHub Pages、`.skill` 与 SkillHub 归档。

## 0.3.2 - 2026-12-12

全面清零独立复审报告发现的全部 5 项 P0、15 项 P1 与 3 项 P2，并在 9/9 跨平台 CI 全绿基线上发布：

- **独立 HTML 脱敏盾与还原加固（N-P0-1 ~ N-P0-3）**：
  - 仅保护语法明确的既有占位符，彻底封堵 `[手机号：138-0000-0001]` / `［邮箱：…］` 方括号绕过；结构化 PII 与自定义词条重叠时按最长匹配（且结构化优先）仲裁，杜绝短词条截断完整手机号；
  - 支持连续短分隔符、NBSP（`\u00A0`）及非常规分组手机号/银行卡与含中文/Unicode 本地部分的邮箱，界面补齐脱敏覆盖边界说明；
  - 每次复制/直连会话分配不可跨稿冲突的独立批次标记（`[联系电话-S1-1]` 等），关闭脱敏立即清理旧映射，还原前先校验批次、正文出现次数守恒及全角数字损坏，备注专有标记按可选处理，杜绝连续复制两份草稿后还原错绑。
- **OOXML 原生修订引擎全面加固（R1 ~ R9, NEW-P1-1 ~ NEW-P1-3）**：
  - 表格单元格清空守卫仅计真实块级内容（`<w:p>`/`<w:tbl>`），拦截含书签/范围标记单元格被删空（R1）；
  - 文本对齐读取改稿 `.docx` 严格复用与原稿一致的 `include_tables` 范围，彻底消除带表格文档无修改却将表格段重复插入正文的问题（R2）；
  - OPC 部件名改用 ASCII 小写规范映射并防大小写冲突（R3）；新建 `word/_rels/document.xml.rels` 时同步确保其有效 Content Type（R4）；禁止整段删除含 `<w:sectPr>` 的分节锚点段（R5）；
  - 统一 JSON 与文本模式的 `partial` 语义，跳过明确请求编辑时 CLI 默认返回独立退出码 `3`（配 `--allow-partial` 可返回 `0`）（R6）；
  - 语义去碎片合并收紧为单字偶然重叠（避让否定限定字）与纯虚字/标点短桥，扩展保护「自认」等核心法律实词（R7）；插段剥除 `pPrChange`/`rPrChange` 历史修订且修订 ID 校验覆盖全部 `*Change` 元素（R8）；
  - 相同段落序列直接短路配对，不同序列先用唯一相同段 LIS 锚定，仅对未锚定窗口计预算（R9）；透传拷贝加密/损坏部件受控退出（NEW-P1-1）；红线稿与干净稿双输出发布增加失败自动回滚事务（NEW-P1-2）。
- **跨端核验一致、ZIP64、网页红线与可复现打包（NEW-P1-3 ~ 4, N-P1-1 ~ 3, N1 ~ 2, R10, N-P2-1）**：
  - Python 与浏览器两端统一拒绝 ZIP 重名及 OPC 大小写冲突条目（NEW-P1-3）；浏览器原生支持 ZIP64 EOCD 解析并沿用相同安全上限（NEW-P1-4）；
  - 双端统一 ASCII `[0-9]`、Unicode 空白/BOM/NEL/行分隔符策略与码点计长（N-P1-1），并补齐大写金额单字元与角分识别（`壹元`/`人民币壹佰元伍角`）（N-P1-2）；
  - 网页段落对齐升级为唯一相同段锚定 + 锚点间独立 DP 预算（超大无锚块粗粒度增删，杜绝 400+ 段伪修订）（N-P1-3）；末尾整段增删改用段内替换/前移段界修订消除尾空段（R10）；流式还原/计字/预览合并进单帧 `requestAnimationFrame`（N-P2-1）；
  - `pack_skill.py` 改用 `ZIP_STORED`（约 330 KB，远低于 SkillHub 10 MB 限额），实现跨 OS / Python 3.10–3.14 / zlib vs zlib-ng 100% 逐字节可复现 SHA-256（N1），并修复 Python 3.10–3.12 兼容后在全绿提交上切发 `v0.3.2`（N2）。

## 0.3.1 - 2026-12-12

根据独立代码与安全审计报告（P0/P1/高价值 P2）完成全链路加固与一致性升级：

- **独立单文件离线 HTML 工具加固（Safari/iOS 兼容 + 隐私盾 + Word 合规导出）**：
  - 全面移除 4 处正则后行断言（`(?<!...)`），修复 Safari / iOS 15–16.3 全页脚本解析失败；
  - 隐私脱敏盾支持带空格/连字符手机号（如 `138-0000-0001`）、15/18 位身份证、分组银行卡、全角数字/符号/IDN 邮箱，并同步脱敏「补充特别要求（`customNote`）」；改用每次请求独立的不可变脱敏映射快照并预先避让原文已有 `[类别N]` 占位符，还原时兼容全角括号并对未命中/未解析占位符给出告警；
  - Diff 分词与字数统计改为 Unicode 码点安全（完整保留 `𠮷`/`𠮶` 等增补区汉字与 `U+2028`），长段 diff 先裁公共前后缀再进 LCS，段落对齐预缓存字符集并修正低相似度惩罚防止无关条款强行配对，消除双次 diff 渲染与流式预览卡顿；
  - 浏览器导出 `.docx` 严格校验并拦截 XML 1.0 禁止控制字符与孤立代理项、按 Transitional WML 顺序排列 `w:spacing` → `w:ind` → `w:jc`、补齐 `w:pgMar` 必需属性（`header`/`footer`/`gutter`）与合法 DOS ZIP 日期（`1980-01-01`）；导入 `.docx` 增设 30 MB 压缩体积与 20 MB 流式解压上限，并校验 `DOMParser` `parsererror` 与 `w:document`/`w:body` 根节点；
  - 浏览器端离线核验补齐 `……略` 省略截断 FAIL、全角数字/字母归一化、`人民币壹佰元整` 大写金额、CJK 邻接 ISO 日期/哈希边界以及改前扫雷的司解文号与证明/责任词，与 `verify_deai.py` 达成完全一致。
- **Python 引擎与 OOXML 修订加固（`verify_deai.py` / `docx_track_changes.py`）**：
  - 两脚本全部升级为有界 ZIP/XML 读取（防压缩炸弹与深层嵌套）、受控输入错误处理（`verify_deai.py` 输入异常统一退出码 `3`，`docx_track_changes.py` 统一退出码 `2`，无裸 traceback）、输入输出同路径防覆盖校验及原子临时文件写回（校验通过后再 `os.replace` 落盘）；
  - `docx_track_changes.py` 新增整格清空前拦截（防止损坏 Word 表格 `<w:tc>`）、有符号十进制修订/批注 ID 归一防碰撞、自动补建缺失的 `word/_rels/document.xml.rels`、动态解析非默认批注部件路径与内容类型、插入段落剥离 `<w:sectPr>` 并严格排序 `<w:pPr>` 子节点、保护法定模态与责任词（`不得`/`连带`等）免被语义去碎片吞并样式，并在跳过不可编辑段时如实返回 `status: "partial"` 与 `accept_matches_revised_input` 标志；
  - `verify_deai.py` 修复 `人民币壹佰元整` 漏检、全角数字/符号归一化、CJK 邻接 ISO 日期/哈希匹配、bare `\r` 换行及未舍入字数比例阈值比较。
- **打包、规范兼容与隐私守卫升级（`SKILL.md` / `pack_skill.py` / CI）**：
  - `skills/legal-writing-deai/SKILL.md` 恢复严格符合 Anthropic Agent Skills 规范的顶层字段（`name`/`description`/`license`/`metadata`），`scripts/pack_skill.py` 在生成 `legal-writing-deai-skillhub.zip` 时自动合成 SkillHub 单行顶层 frontmatter，兼顾双平台规范；
  - 修复 `pack_skill.py` 在含 `evals/` 的父路径下误排所有运行时文件的缺陷、新增 4 处版本号跨文件一致性校验、强制仓库与归档文本 LF 行尾（配合 `.gitattributes` 实现跨平台可复现 SHA-256），并在 CI 中验证标签版本与 `SHA256SUMS.txt`；
  - 重构 `tests/test_skill_and_privacy.py` 移除硬编码本机路径字面量，改用通用路径正则 + `git ls-files` + 已跟踪 `.docx` XML/元数据扫描。

## 0.3.0 - 2026-12-12

- **独立单文件离线 HTML 小工具（手机 / 电脑双端自适应）**：新增 `scripts/build_web_tool.py` 从单一事实源生成 100% 零外链 CDN 的 `docs/index.html`、`skills/legal-writing-deai/assets/legal-writing-deai.html` 与 Release 下载件 `legal-writing-deai.html`（约 100 KB，断网双击即用）。完整内嵌：12 类体例与三档力度选择、前置本地隐私脱敏/还原、BYOK 多厂商直连（含本机 Ollama）与免 Key 一键复制双轨、与 `verify_deai.py` 同源的改前扫雷/改后硬核验引擎、中文语义去碎片行内红线 Diff，以及纯原生 JS `.docx` 读写与真 Word 原生修订版 `.docx` / 干净定稿 `.docx` 本地导出。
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
