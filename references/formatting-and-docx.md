# 排版格式规范 + docx 生成方法

本文件给出论文的**默认排版规格**和**生成 .docx 的两种方法**。
规格表只是默认模板，**动笔排版前必须先问用户有无自己的格式要求**（行距、分页、页码、加粗、字体等），用户口述要求覆盖本表。
**默认字体颜色黑色**（RGBColor(0,0,0)），未明确要求不得擅改。

配套脚本：`scripts/build_docx.py`（MCP 不可用时的回退方案）。
图片相关一律见 `references/figures.md`，本文件不再赘述。

## 目录
- 零、MCP 直写模式（优先）
- 一、排版规格表
- 二、生成 docx 的流程（脚本驱动·回退方案）
- 三、paper.json 内容结构
- 四、中文编码与常见报错避坑
- 五、导出后回读自检

---

## 零、MCP 直写模式（优先）

当 Word MCP 可用时，**跳过后面的脚本流程**，直接用 Word COM 原生写入 .docx——格式精确、无编码坑、所见即所得。

### 0.1 探测 Word MCP 是否可用

在步骤 6 开始时调用 Word MCP 工具：

1. 调用 `AvailableApps` — 确认 Word 已安装且 COM 注册正常
2. 调用 `RunningApps` — 确认 Word 正在运行（未运行则提示用户启动）

两个都返回成功 → 走 MCP 直写；任一失败 → 回退到第二节的脚本方案。

### 0.2 MCP 直写流程

通过 Word MCP 的 `RunPython` 工具逐段写入内容。以下是核心模板（自动适配第一节的排版规格）：

> **注意**：以下代码已适配实测中发现的兼容性问题——`CentimetersToPoints` 改用常量换算，样式名对中英文 Office 做 try/except 回退。

```python
# 注意：以下代码通过 Word MCP RunPython 执行时，Officer 已初始化 COM。
# 如果独立测试，用 gencache.EnsureDispatch("Word.Application") 替代 Dispatch。
# Dispatch late-binding 下 Collapse() / Paragraphs.Add() 行为不可靠，
# 导致段落覆盖而非追加——应采用 Selection.EndKey + TypeParagraph 模式。

from win32com.client import gencache
import pythoncom
pythoncom.CoInitialize()

word = gencache.EnsureDispatch("Word.Application")
word.Visible = False
doc = word.Documents.Add()
sel = word.Selection

# ---- 排版常量 ----
wdAlignCenter = 1; wdAlignLeft = 0; wdAlignRight = 2; wdAlignJustify = 3
wdLineExactly = 3; wdStory = 6; wdPaperA4 = 9
def cm_to_pt(cm): return cm * 28.3465

# ---- 页面设置：A4 + 页边距 ----
for sec in doc.Sections:
    sec.PageSetup.PaperSize = wdPaperA4
    sec.PageSetup.TopMargin = cm_to_pt(2.54)
    sec.PageSetup.BottomMargin = cm_to_pt(2.54)
    sec.PageSetup.LeftMargin = cm_to_pt(3.17)
    sec.PageSetup.RightMargin = cm_to_pt(3.17)

# ---- 页码 PAGE 域（五号宋体右下角） ----
sec = doc.Sections(1)
rng = sec.Footers(1).Range
rng.Font.Name = "宋体"; rng.Font.Size = 10.5
rng.ParagraphFormat.Alignment = wdAlignRight
rng.Fields.Add(Range=rng, Type=-1, Text="PAGE")

# ---- 核心：在文档末尾追加段落 ----
def append_para():
    """跳到文档末尾，新增空段落，选中该段"""
    sel.EndKey(Unit=wdStory)  # 跳到文档末尾
    sel.TypeParagraph()       # 新增空段落

def set_20pt():
    sel.ParagraphFormat.LineSpacingRule = wdLineExactly
    sel.ParagraphFormat.LineSpacing = 20

# ---- 排版函数 ----
def write_title(text):
    append_para()
    sel.Font.Name = "黑体"; sel.Font.Size = 18
    sel.ParagraphFormat.Alignment = wdAlignCenter
    set_20pt()
    sel.TypeText(text)

def write_h1(text, bold=False):
    append_para()
    try: sel.Style = doc.Styles("标题 1")
    except Exception: pass
    sel.Font.Name = "黑体"; sel.Font.Size = 16; sel.Font.Bold = bold
    sel.ParagraphFormat.Alignment = wdAlignCenter
    sel.ParagraphFormat.SpaceBefore = 12; sel.ParagraphFormat.SpaceAfter = 9
    sel.ParagraphFormat.PageBreakBefore = -1  # True in VBA
    set_20pt()
    sel.TypeText(text)

def write_h2(text):
    append_para()
    try: sel.Style = doc.Styles("标题 2")
    except Exception: pass
    sel.Font.Name = "黑体"; sel.Font.Size = 14
    sel.ParagraphFormat.Alignment = wdAlignLeft
    sel.ParagraphFormat.SpaceBefore = 2.5; sel.ParagraphFormat.SpaceAfter = 2.5
    set_20pt()
    sel.TypeText(text)

def write_body(text):
    append_para()
    sel.Font.Name = "宋体"; sel.Font.Size = 12
    sel.ParagraphFormat.Alignment = wdAlignJustify
    sel.ParagraphFormat.FirstLineIndent = 24
    sel.ParagraphFormat.SpaceBefore = 0; sel.ParagraphFormat.SpaceAfter = 0
    set_20pt()
    sel.TypeText(text)

def write_keywords(text):
    append_para()
    sel.Font.Name = "宋体"; sel.Font.Size = 12
    sel.ParagraphFormat.Alignment = wdAlignLeft
    sel.ParagraphFormat.SpaceBefore = 0; sel.ParagraphFormat.SpaceAfter = 0
    set_20pt()
    if "：" in text:
        pf, rst = text.split("：", 1)
        sel.Font.Bold = True; sel.TypeText(pf + "：")
        sel.Font.Bold = False; sel.TypeText(rst)
    elif ":" in text:
        pf, rst = text.split(":", 1)
        sel.Font.Bold = True; sel.TypeText(pf + ":")
        sel.Font.Bold = False; sel.TypeText(rst)
    else:
        sel.TypeText(text)

def write_ref(text):
    append_para()
    sel.Font.Name = "宋体"; sel.Font.Size = 12
    sel.ParagraphFormat.Alignment = wdAlignJustify
    sel.ParagraphFormat.LeftIndent = 24
    sel.ParagraphFormat.FirstLineIndent = -24
    sel.ParagraphFormat.SpaceBefore = 0; sel.ParagraphFormat.SpaceAfter = 0
    set_20pt()
    sel.TypeText(text)

# ---- 按结构顺序写入 ----
write_title("论文总标题")

# 目录域
rng = doc.Range(0, 0)
doc.TablesOfContents.Add(Range=rng, UseHeadingStyles=True,
                          LowerHeadingLevel=2, UpperHeadingLevel=1)

# 摘要
write_h1("摘  要", bold=True)
write_body("中文摘要正文……")
write_keywords("关键词：A；B；C")

# ABSTRACT
write_h1("ABSTRACT", bold=True)
write_body("English abstract...")
write_keywords("Keywords: a; b; c")

# 第一章
write_h1("第一章 绪论")
write_body("绪论正文……")

write_h2("1.1 小节标题")
write_body("小节正文……")

# 结论
write_h1("结论")
write_body("结论正文……")

# 参考文献
write_h1("参考文献")
write_ref("[1] 作者. 题名[J]. 期刊, 年, 卷(期): 页码.")

# 保存
doc.SaveAs(r"C:\Users\27377\Desktop\论文.docx")
doc.Close()
word.Quit()
pythoncom.CoUninitialize()
```

### 0.3 MCP 路径的交付检查

MCP 直写完成后，让用户打开 docx 确认：
- 格式与第一节规格表一致（字号/字体/行距/缩进/分页）
- 图片数量与图表计划一致
- 在 Word 中右键 TOC 域 → 更新域，确认目录生成正常
- 字数达到要求（Word 底部状态栏查看）

lint 自检在 MCP 路径下不需要 paper.json，改为直接扫描 Markdown 正文文本中的禁用词和句式。

---

---

## 一、排版规格表（务必逐项匹配）

> Word 的 `w:sz` 是"半磅"，磅值 = sz ÷ 2。常见中文字号：小二=18pt、三号=16pt、四号=14pt、小四=12pt。

| 元素 | 字体（中文 / 西文） | 字号 | 对齐 | 其他 |
|---|---|---|---|---|
| **页面** | — | — | — | A4（21×29.7cm）；上下边距 2.54cm，左右 3.17cm |
| **论文总标题** | 黑体 / Times New Roman | 小二 18pt | 居中 | 固定行距 20pt |
| **摘要/ABSTRACT/章标题/参考文献标题** | 黑体 / Times New Roman | 三号 16pt | 居中 | Heading 1 样式；摘要/ABSTRACT 标题加粗；每章及参考文献另起一页 |
| **节标题（2.1）** | 黑体 / Times New Roman | 四号 14pt | 左对齐 | Heading 2 样式；段前后约 2.5pt |
| **正文** | 宋体 / Times New Roman | 小四 12pt | 两端对齐 | 首行缩进 2 字符；固定行距 20pt；段前后 0 |
| **正文引用标注** | 同正文 | 小四 12pt | — | 编号制 [n] 设上标 |
| **关键词/Keywords** | 宋体 / Times New Roman | 小四 12pt | 左对齐 | "关键词："/"Keywords:" 前缀加粗，其余不加粗 |
| **图注/表注** | 仿宋 | 小四 12pt | 居中 | 加粗，紧贴图/表 |
| **参考文献条目** | 宋体 / Times New Roman | 小四 12pt | 两端对齐 | 悬挂缩进约 2 字符 |
| **页码** | 宋体 / Times New Roman | 五号 10.5pt | 页脚右下角 | PAGE 域 |

**全文结构顺序**：（目录）→ 摘要+关键词 → ABSTRACT+Keywords → 第一章 绪论 → 第二章…（节用 2.1/2.2）→ 结论 → 参考文献。
章标题写"第一章 绪论""第二章 ……"（中文章号）；节标题写"2.1 ……"。

以上规格已全部内置在 `build_docx.py`，无需手写排版代码；只要把内容填进 `paper.json` 即可。

## 二、生成 docx 的流程（脚本驱动·回退方案）

> 仅当 Word MCP 不可用时使用以下流程。MCP 可用时直接走第零节。

环境：`D:\Anaconda\python.exe`，python-docx 已装（1.2.0）。如缺：
`& 'D:\Anaconda\python.exe' -m pip install python-docx -i https://pypi.tuna.tsinghua.edu.cn/simple`

1. Markdown 全文经用户确认后，把内容转写成 `paper.json`（结构见第三节）。
2. 图片按 `references/figures.md` 准备好，路径填进 `figure` 块。
3. 生成 docx：
   `D:\Anaconda\python.exe scripts/build_docx.py paper.json "C:/Users/27377/Desktop/论文.docx"`
   - 脚本自动备份已有 docx（仅首次），自动设 A4/页边距/页码/目录域。
   - 报 `PermissionError`：多半文件正开在 Word 里（同目录有 `~$xxx.docx` 锁文件），提示用户关闭 Word 后重跑，不要改名另存。
4. 回读自检（见第五节）：
   `D:\Anaconda\python.exe scripts/build_docx.py --readback "C:/Users/27377/Desktop/论文.docx"`
5. 目录：`add_toc` 已自动插入 TOC 域，用户在 Word 中右键 → 更新域（或 F9）即可生成/刷新目录。

## 三、paper.json 内容结构

内容与排版分离：模型只产出 `paper.json`，它同时被 `build_docx.py`（渲染）和 `lint_paper.py`（校验）消费。

```json
{
  "title": "论文总标题",
  "out": "C:/Users/27377/Desktop/论文.docx",
  "blocks": [
    {"type": "toc"},
    {"type": "h1", "text": "摘  要", "bold": true},
    {"type": "body", "text": "中文摘要正文……"},
    {"type": "keywords", "text": "关键词：A；B；C"},
    {"type": "h1", "text": "ABSTRACT", "bold": true},
    {"type": "body", "text": "English abstract ..."},
    {"type": "keywords", "text": "Keywords: a; b; c"},
    {"type": "h1", "text": "第一章 绪论"},
    {"type": "body", "text": "引言正文……"},
    {"type": "h1", "text": "第二章 ……"},
    {"type": "h2", "text": "2.1 小节标题"},
    {"type": "body", "text": "正文……"},
    {"type": "figure", "image": "C:/Users/27377/Desktop/paper_figures/fig1.png", "caption": "图1 检测流程"},
    {"type": "h1", "text": "结论"},
    {"type": "body", "text": "结论正文……"},
    {"type": "h1", "text": "参考文献"},
    {"type": "ref", "text": "[1] 作者. 题名[J]. 期刊, 年, 卷(期): 页码."}
  ]
}
```

块类型：`toc`｜`h1`（章/摘要/参考文献，摘要与 ABSTRACT 加 `"bold": true`）｜`h2`（节）｜`body`（正文段，一段一块）｜`keywords`｜`figure`（`image`+`caption`，可选 `width_cm`）｜`ref`。
未知 type 会报错，避免静默漏内容。表格/公式暂留 Word 内编辑。

## 四、中文编码与常见报错避坑
- 脚本里**不要 `print` 中文**到终端，否则 `UnicodeEncodeError`（Windows 控制台 cp1252/GBK 无法编码中文，与 Python 路径无关）。`build_docx.py`/`lint_paper.py` 已只输出 ASCII 状态，中文写入报告文件。
- 需要调试中文时设 `PYTHONIOENCODING=utf-8`，或写入 UTF-8 文件。
- 脚本文件与 json 文件均存为 **UTF-8**。
- python-docx 设 `run.font.name` 只改西文，**中文字体必须同时设 `w:eastAsia`**——`build_docx.py` 的 `set_run_font` 已统一处理。

### ⚠️ 高频踩坑：JSON 文本字段内嵌 ASCII 双引号
**症状**：`json.JSONDecodeError: Expecting ',' delimiter`，报错行指向正文中含引号的句子。  
**原因**：正文里用了 `"概念"` 这样的 ASCII 双引号（U+0022），破坏了 `"text": "..."` 的 JSON 结构。  
**唯一可靠解法**：**不要手写 `paper.json`**，改用 Python 脚本 `_build_json.py` 构建，用 `json.dump(paper, f, ensure_ascii=False)` 输出——Python 会自动把 `"` 转义为 `\"`，彻底消除问题。  
**操作模板**：
```python
# _build_json.py
import json
blocks = []
blocks.append({"type": "body", "text": '正文内容，"引号"随意写，不会出错'})
paper = {"title": "...", "out": "C:/...", "blocks": blocks}
with open("paper.json", "w", encoding="utf-8") as f:
    json.dump(paper, f, ensure_ascii=False, indent=2)
```
此后正文字符串用单引号 `'...'` 界定，内部双引号（包括中文引号 `""`）均安全。

## 五、导出后回读自检（必做，不通过不交付）
用 `--readback` 重开 docx，向用户汇报并逐项核对：
- **字数默认以 Word字数口径（`Word字数口径` 字段）为准**；仅当用户明确说字符数时才用 `字符数口径`。中文论文两者相差约 30-40%，务必确认后再判断是否达标；
- 图片数量与图表计划一致；
- 分页正确（每章/参考文献 page_break_before）；
- 样式抽查：一级=Heading 1、二级=Heading 2、摘要/关键词前缀加粗、正文段前后 0+首行缩进、参考文献两端对齐+悬挂缩进。

**交付后清理**：用户确认定稿后，删除全部中间产物（草稿 .md、`paper.json`、`make_figures.py`、`.lint.txt`、`.readback.txt`、`.bak`），**只保留最终 docx 与 `paper_figures/` 图片**。
