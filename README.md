[简体中文](README.md) | [English](README.en.md)

# legal-writing-deai

[![CI](https://github.com/qwertyzhu/legal-writing-deai/actions/workflows/ci.yml/badge.svg)](https://github.com/qwertyzhu/legal-writing-deai/actions/workflows/ci.yml)
[![最新版本](https://img.shields.io/github/v/release/qwertyzhu/legal-writing-deai)](https://github.com/qwertyzhu/legal-writing-deai/releases/latest)
[![License](https://img.shields.io/badge/license-Apache_2.0-1B3A5C)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776AB)](pyproject.toml)

**中文法律文书「去 AI 味」本地优先 Agent Skill：12 类全领域法律文书体例规则 + 零依赖确定性核验门 + Microsoft Word (`.docx`) 原生修订（Track Changes）对比生成。**

将 AI 生成的法律分析报告腔改写为资深中国执业律师的实务笔法——**只改表达，不改法律含义**；先交付完整改稿，再以 7 列表格单列可能影响法律含义的修改交律师确认，并用本地脚本硬核验数字、案号、法条、证据编号与直接引文零丢失、零编造。

> **早期预览版**：本工具为律师效率辅助 Skill，不替代执业律师的独立法律判断；所有校验通过不等于法律观点正确，提交前须由主办律师人工复核。

---

## 为什么需要专门的「法律文书去 AI 味」Skill？

通用润色提示词改法律文书常踩四个坑：
1. **顺手改偏法律含义**：把“初步证据”改写成“充分证明”，删掉惩罚性赔偿要件里的“情节严重/主观恶意”，或把“连带责任”顺成“相应责任”；
2. **乱删程序性结构语**：把承担段落收束或立场归属的“综上所述”“为此”“代理人认为”“辩护人认为”当成废话全删，导致事实陈述与代理意见混为一谈；
3. **只改词、不改排版腔**：仍残留满篇 `**加粗小标题**：一句话` 咨询报告列表、“三个维度/赋能/抓手/闭环”黑话，甚至在长文里偷偷摘要缩水、丢证据编号；
4. **纯靠模型口头自检**：长文书下肉眼对照极耗精力，难以及时发现被改动的金额、日期、案号、脱敏占位符或引号内原话。

本仓库用「**全领域规则 + 本地确定性校验门 + Word 原生修订**」把这四道风险全部拦在交付之前：

```mermaid
flowchart LR
    A["法律文书初稿 (.txt/.md/.docx)"] --> B["第0步：判定12类体例 + 锁定8类敏感要素"]
    B --> C["第1–2步：按体例改表达（词汇+排版双清理，保护程序套语）"]
    C --> D["交付三部分：完整改稿 + 7列实质修改表 + 待核验项"]
    D --> E{"verify_deai.py 零依赖硬校验"}
    E -->|"FAIL 拦截"| C
    E -->|"PASS / 人工确认 WARN"| F["可选：docx_track_changes.py 生成 Word 原生修订版 + 干净稿"]
    F --> G["双向校验：全拒绝=原稿 / 全接受=改稿"]
```

---

## 核心能力

### 1. 12 类全领域中文法律文书体例路由

覆盖民事/民商事（起诉/上诉/再审、答辩/代理词、质证/程序申请）、知识产权与竞争、刑事（辩护词、取保/不诉程序申请、控告自诉）、行政（起诉/复议/代理）、执行与仲裁、非诉律师函/催告函、企业常法报告、通用法律文本：
- 诉讼论证类按「争议焦点—事实与证据—法律依据—具体结论」推进；
- 非诉函件、常法报告、情况说明严格**保留固有体例**，不强行套四段式；
- 提供 **轻改 / 标准（默认）/ 精简** 三档力度，兼顾“临开庭微调”与“AI 报告腔重构”。

### 2. 零第三方依赖的确定性校验门（`verify_deai.py`）

纯 Python 3.10+ 标准库实现（连 `.docx` 读取都走标准库 `zipfile` + XML 解析），不装任何第三方包即可运行：
- **FAIL 红线拦截**：脱敏占位符（如 `[公司主体A]`、`[当事人甲]`）丢失/变更、案号丢失或疑似编造新增、法条/司法解释文号丢失或新增、证据编号/卷宗页码/公证号/哈希丢失、日期/金额/大写金额/比例变化、引号内直接引文被篡改、新出现“同上/此处省略”偷懒截断；
- **WARN 复核预警**：法条中文/阿拉伯数字写法变化、期限数字变化、证明程度/责任形态/否定限定词频次偏移、固定程序性表述减少、残留 AI 词或 `**加粗**：` 清单排版腔、长文异常缩水（防摘要化丢事实）。

### 3. Microsoft Word 原生修订（`docx_track_changes.py`）

直接操作原 `.docx` 的 OOXML（`word/document.xml`），保留原文档字体、字号、页边距、对齐与样式：
- 生成包含标准 `<w:del>` / `<w:ins>` 修订标记的红线对比版 `.docx`，打开 Word 即可按「审阅 → 接受/拒绝」逐条确认；
- 可同步生成排版一致的干净定稿 `.docx`；
- 内置双向数学校验：**拒绝全部修订 == 原文档文本、接受全部修订 == 改稿文本（== 干净定稿）**；
- 遇到已有未接受修订、域代码、超链接或内嵌图片的段落自动安全跳过并报告，绝不静默破坏原件。

---

## 安装与使用

### 安装 Skill

Skill 完整自包含在 [`skills/legal-writing-deai/`](skills/legal-writing-deai/)（入口文件 [`SKILL.md`](skills/legal-writing-deai/SKILL.md)）：

- **Claude Code / Antigravity / OpenCode / DeepSeek Harness**：将 `skills/legal-writing-deai/` 复制到对应平台的全局 `skills/` 目录（或项目 `.claude/skills/`），或通过 `magpie library` 统一分发。
- **Codex**：直接指向本仓库的 `skills/legal-writing-deai` 目录安装，或下载 Release 中的 `legal-writing-deai.skill` 归档（配合 `SHA256SUMS.txt` 校验）。

### 本地运行演示（60 秒验收）

```bash
git clone https://github.com/qwertyzhu/legal-writing-deai.git
cd legal-writing-deai

# 仅用零依赖校验脚本（无需 pip install）
python skills/legal-writing-deai/scripts/verify_deai.py \
  examples/civil-brief-ai-draft.md \
  examples/civil-brief-revised.md \
  --strip-sections

# 安装可选 Word 修订与测试依赖并运行完整虚构样例
python -m pip install -e ".[dev]"
python -m pytest
python scripts/run_demo.py --clean
```

演示产物输出在 `demo-output/`：
- `demo-output/verify_deai.json`：Markdown 原稿 vs 改稿的确定性核验报告；
- `demo-output/civil-brief-redline.docx`：保留仿宋公文排版的 Word 原生修订版（可直接在 Word / WPS / LibreOffice 打开逐条接受或拒绝）；
- `demo-output/civil-brief-clean.docx`：对应干净定稿；
- `demo-output/redline_verify.json`：双向接受/拒绝文本完整性校验报告（`status: "ok"`）。

### 常用命令行用法

```bash
# 1. 核验改稿（支持 .txt / .md / .docx，纯标准库零依赖）
python skills/legal-writing-deai/scripts/verify_deai.py original.docx revised.md --strip-sections --strict

# 2. 对 Word 原件生成原生修订版 + 干净稿（不覆盖原件）
python skills/legal-writing-deai/scripts/docx_track_changes.py original.docx revised.md \
  --strip-sections \
  --output original_去AI味修订版.docx \
  --clean-output original_去AI味干净稿.docx \
  --author "Legal-DeAI" \
  --verify-json redline_verify.json

# 3. 精确段落映射模式（先导出段落索引，按 paragraph_index 精准生成修订）
python skills/legal-writing-deai/scripts/docx_track_changes.py original.docx --dump-paragraphs paragraphs.json
python skills/legal-writing-deai/scripts/docx_track_changes.py original.docx --edits-json edits.json -o redline.docx
```

---

## 目录结构

```text
legal-writing-deai/
├── skills/legal-writing-deai/
│   ├── SKILL.md                        # 主 Skill 规范（原始7条规则、3档力度、4步流、3条红线）
│   ├── agents/openai.yaml              # Agent 平台展示元数据
│   ├── references/
│   │   ├── genres.md                   # 12 类全领域法律文书体例路由表
│   │   ├── patterns.md                 # AI 词汇腔/排版腔黑名单 & 程序套语白名单
│   │   └── examples.md                 # 民商/刑事/行政/非诉 4 组虚构前后对照示例
│   ├── scripts/
│   │   ├── verify_deai.py              # 零依赖确定性核验脚本（Python 标准库）
│   │   └── docx_track_changes.py       # Word 原生修订生成器 + 双向校验器
│   └── evals/evals.json                # 回归评测场景定义
├── examples/                           # 完全虚构的演示样例（零真实案件隐私）
├── scripts/
│   ├── run_demo.py                     # 一键端到端演示脚本
│   └── pack_skill.py                   # 可复现 .skill 归档与 SHA256SUMS 打包脚本
└── tests/                              # 校验门、Word 修订与防隐私泄露单元测试
```

---

## 关联项目

- [cn-lawyer-ai-toolbox](https://github.com/qwertyzhu/cn-lawyer-ai-toolbox)：离线优先中国律师 AI 工具箱（PWA，内置 `AI-02` 网页版文书去 AI 味专席）
- [legal-redactor](https://github.com/qwertyzhu/legal-redactor)：中国法律文书本地脱敏助手（本 Skill 原样保护其生成的脱敏占位符，可直接串联使用）
- [openlawkit](https://github.com/qwertyzhu/openlawkit)：面向中国法律实务的本地优先 Agent Skills 集合

---

## 安全与许可

- 严禁在公开 Issue 中提交真实案件卷宗、当事人信息或案号；详见 [SECURITY.md](SECURITY.md)。
- 本项目采用 [Apache License 2.0](LICENSE) 开源，再分发请保留 [NOTICE](NOTICE) 版权署名。
- 原作者：**lawyer朱思浩（[@qwertyzhu](https://github.com/qwertyzhu)）**。
