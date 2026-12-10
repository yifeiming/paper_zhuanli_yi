---
name: patent-disclosure-skill
description: "Use when converting an academic paper draft (LaTeX/PDF/Word/Markdown) into a CNIPA-submittable Chinese invention patent application package, or when mining patentable points, drafting invention claims/specification/abstract/figures, searching prior art, or responding to CNIPA office actions. Focuses on invention patents only (excludes utility model and design patents)."
version: "6.0.0-paper-invention"
user-invocable: true
argument-hint: "[论文初稿路径(.tex/.pdf/.docx/.md) / 发明专利撰写 / 论文改专利 / 专利检索 / 审查答复]"
allowed-tools: Read, Write, Edit, Grep, Glob, WebSearch, Bash
---

# 论文转中国发明专利技能（定制版）

本技能专为**「给定小论文初稿 → 做出技术与保护范围取舍 → 产出可直接导入国知局电子申请系统的发明专利全套文件」**设计。暂不处理实用新型与外观设计专利。

## 默认主路径（优先触发）

当用户提供论文初稿（`.tex` / `.pdf` / `.docx` / `.md`）或要求将论文/算法/研究工作改写为发明专利时，**直接 `Read` 并执行**：

- **`skills/paper-to-invention/SKILL.md`**（小论文初稿 → 全量解构 → 专利取舍决策 → 双轨查新 → 发明专利可提交全套文件）

不要停留在“只写交底书”，也不要把用户论文误判为现有技术。

## 辅助子技能（仅用户明确点名时进入）

| 触发词 | 做什么 | 入口 |
|--------|--------|------|
| 著录检索 / 海外检索 / `/patent-search` | 按发明人/申请人/分类号/权要查国知局公布站或 Google Patents | `skills/patent-search/SKILL.md` |
| 读专利 / `/patent-read` | 公开号或专利 PDF → 通俗笔记与权要拆解 | `skills/patent-reader/SKILL.md` |
| 专利蒸馏 / 蒸文风 / `/patent-distill` | 从已有授权/公开专利提取文风与权要切法 | `skills/patent-distill/SKILL.md` |
| 专利布局 / 1+N / `/patent-layout` | 核心专利 + 外围防御布局 | `skills/patent-layout/SKILL.md` |
| 审查意见 / OA / `/oa` | 审查意见拆解与答复意见陈述书草稿 | `skills/patent-oa/SKILL.md` |
| 政策简报 / `/patent-brief` | 对照国知局最新审查口径核查写法 | `skills/patent-exam-policy/SKILL.md` |

## 通用约定

- **语言**：面向用户与国知局的正式文件全部使用简体中文；无统一中文译文的科技术语首次出现写 `中文全称（缩写）`，后文用缩写。
- **脚本路径**：相对本技能安装目录（`<SKILL_DIR>`，如 `~/.agents/skills/patent-disclosure-skill/`）。调用脚本时以用户工作区根目录为 `cwd`，产出写入当前工作区的 `outputs/paper-invention/{案件标识}_{时间戳}/`。
- **禁止事项**：
  - 禁止处理实用新型与外观设计流程（除非用户后续显式要求恢复）。
  - 禁止将用户提供的论文初稿当作“现有技术”排除。
  - 禁止跳过论文的 `Introduction`、`Related Work`、`Experiment`、`Ablation` 章节。
  - 禁止把论文的 `Limitations / Future Work` 照搬进专利说明书。
  - 禁止宣称文件“已通过国知局审查或必然授权”。
