# Paper Writing Skill

从零生成中英文学术论文的 Claude Code Skill，覆盖选题、论证蓝图、写作、配图、反 AI 检测、排版导出 .docx 全流程。

## 论文类型

- **课程论文**（本科/硕士作业、综述、议论、案例分析）
- **期刊科研论文**（SCI/CSSCI/中文核心/EI、原创研究、综述、短通讯、方法论）

## 功能

- 七步闭环工作流：选题 → 文献收集 → 论证蓝图 → 正文写作 → 配图生成 → 排版自检 → 交付
- 反 AI 检测风格控制（自动扫描禁用词、句式模板）
- 配图工具箱（流程框图 / 分类树 / 对比柱图 / 折线图）
- 内容排版分离：产出 Markdown → 结构化 paper.json → 渲染 .docx
- 机器自检：lint_paper.py 硬违规清零 + build_docx.py 回读自检

## 安装

```bash
# Claude Code 用户：复制到 skills 目录
git clone https://github.com/Leonyan322/paper-writing-skill.git
mkdir -p ~/.claude/skills/
cp -r paper-writing-skill ~/.claude/skills/paper-writing
```

## 依赖

- Python 3.9+（脚本运行在 `D:\Anaconda\python.exe`，可修改）
- pip: `python-docx`, `matplotlib`

## 使用

在 Claude Code 中直接说"写一篇关于 XXX 的课程论文"或"帮我写一篇期刊论文"，Skill 会自动触发七步工作流。

## 文件结构

```
├── SKILL.md                         # Skill 定义（Claude Code 读取的核心文件）
├── references/
│   ├── course-paper.md              # 课程论文工作流
│   ├── research-paper.md            # 科研论文 IMRaD 工作流
│   ├── anti-ai-style.md             # 反 AI 检测规则
│   ├── figures.md                   # 配图工作流
│   └── formatting-and-docx.md       # 排版规格与 paper.json 结构
├── scripts/
│   ├── build_docx.py                # paper.json → .docx 渲染
│   ├── lint_paper.py                # 自动扫描禁用词/硬规则
│   └── figlib.py                    # matplotlib 图表工具箱
└── README.md
```

## 许可证

MIT License
