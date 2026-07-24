---
name: paper-writing
description: 从零生成中英文学术论文（课程论文 / 期刊科研论文），覆盖选题、论证蓝图、各部分写作、配图生成、反AI检测风格控制、自动自检，并按规定排版格式导出为 .docx。当用户要求“写论文 / 生成课程论文 / 写期刊论文 / 写综述 / 论文排版 / 导出论文 docx / 降AI味 / 论文配图 / 按格式生成论文”时使用。Use when the user wants to write or generate an academic course paper or journal research paper, generate figures, control anti-AI-detection writing style, lint a paper draft, format, or export a paper to docx.
---

# 论文写作 (Paper Writing)

从主题到成稿的完整学术论文生成 skill。内容先行（Markdown），排版双路径：**优先通过 Word MCP 直写 .docx**（跳过中间产物，利用 Word 原生 COM 排版）；MCP 不可用时回退传统脚本方案（paper.json → build_docx.py → 回读自检）。

## 工作前置：先路由，再写作

拿到任务**不要直接动笔**。先确认两件事（缺哪项就问，不要自行假设）：

1. **论文类型**
   - **课程论文**（本科/硕士作业、综述、议论、案例分析）→ 读 `references/course-paper.md`，按其工作流执行。
   - **期刊科研论文**（SCI/CSSCI/中文核心/EI、原创研究、综述、短通讯、方法论）→ 读 `references/research-paper.md`，按其 IMRaD 工作流执行。
   - 没说清时一句话问：“这篇是课程作业，还是要投期刊的科研论文？两者严谨度和结构要求差别很大。”
2. **基本参数**（任一缺失就问）：主题方向、写作语言、字数/词数（含 Word“字数”还是“字符数”口径）、引用格式、论文类型细分、参考文献数量、目标期刊层级（科研论文才需要）。

## 工作流（七步闭环）

复制下面的清单到回复里，逐步勾选推进：

```
- [ ] 1 路由+参数确认（类型/语言/字数口径/引用格式/文献数）
- [ ] 2 素材与文献收集（核心文献清单 + 可用数据/实景图线索）
- [ ] 3 论证蓝图（大纲+每章论点证据接口 + 图表计划），交用户确认
- [ ] 4 正文写作（Markdown）：起草→自我批判→重写
- [ ] 5 配图生成（figlib 自绘结构/数据图 + 网搜实景图）
- [ ] 6 导出 docx：① 反AI自检（lint 扫描禁用词）→ ② 探测 Word MCP → 可用则 MCP 直写 → 不可用则回退脚本（paper.json → build_docx → 回读自检）
- [ ] 7 交用户确认定稿 → 清理中间产物，只留 docx 与图片
```

- 第 2-4 步细则见对应工作流文件（course/research）。
- 第 5 步细则见 `references/figures.md`。
- 第 6 步细则见 `references/formatting-and-docx.md`。
- 全程叠加 `references/anti-ai-style.md`（**优先级最高**）。

## 协作节奏（遵守用户全局偏好）
- 默认**先 Markdown 出全文**，确认内容后再转 `paper.json` 生成 docx。
- 每完成一步（选题→蓝图→各章→定稿→排版）汇报一次，等确认再进入下一步；不在用户没要求处做额外修改。
- **交付定义**：反AI自检通过（lint 硬违规为 0）+ 排版达标（MCP 路径：Word 内核对格式；脚本路径：build_docx.py --readback 各项达标——字数按确认口径实测、图片完整、分页样式正确）。
- 定稿后删除全部中间文件（草稿 .md、`paper.json`、`make_figures.py`、`.lint.txt`、`.readback.txt`、`.bak`），**只保留最终 docx 与 `paper_figures/` 图片**。

## 参考文件索引（均一级直链，按需读取）

| 文件 | 内容 | 何时读 |
|---|---|---|
| `references/course-paper.md` | 课程论文工作流（选题/论证蓝图/各部分/自批判回路） | 写课程论文 |
| `references/research-paper.md` | 科研论文 IMRaD 工作流（定位/蓝图/各部分/文献要求） | 写期刊论文 |
| `references/anti-ai-style.md` | 反AI检测规则、禁用词清单、引用方式、弱→强改写范例 | **两种论文都必读** |
| `references/figures.md` | 配图工作流：图表计划、混合取材、figlib 用法、图片自检 | 准备/生成配图 |
| `references/formatting-and-docx.md` | 排版规格表 + MCP 直写流程 + paper.json 回退方案 + 编码避坑 + 回读自检 | 排版/导出 docx |

## docx 导出：双路径设计

步骤 6 采用 MCP 优先策略，排版规格见 `references/formatting-and-docx.md`。

**路径 A — Word MCP 直写（优先）**：
1. 用 Word MCP 的 `AvailableApps` / `RunningApps` 探测 Word 是否可用
2. 可用则通过 `RunPython` 调用 Word COM 逐段写入内容、应用格式（字体/字号/行距/缩进/分页），插入图片，生成目录域
3. 跳过 paper.json 中间格式，lint 仅扫描 Markdown 原文中的禁用词

**路径 B — 脚本回退（MCP 不可用时）**：
1. 内容转写为 paper.json → lint_paper.py 自检 → build_docx.py 渲染 → --readback 回读自检
2. 保留完整的脚本链路，不依赖外部 MCP 连接

## 脚本（执行，不需读入上下文；详细参数见各脚本头注释）

| 脚本 | 用途 | 调用 |
|---|---|---|
| `scripts/figlib.py` | 图表工具箱（流程框图/分类树/对比柱图/折线图） | 在 `make_figures.py` 中 import 调用 |
| `scripts/build_docx.py` | 读 `paper.json` 渲染排版 docx；`--readback` 回读自检 | `D:\Anaconda\python.exe scripts/build_docx.py paper.json 输出.docx` |
| `scripts/lint_paper.py` | 自动扫描禁用词/破折号/括号/序号引导/一句成段/图文一致/字数密度 | `D:\Anaconda\python.exe scripts/lint_paper.py paper.json` |
