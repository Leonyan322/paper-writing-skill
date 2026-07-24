# Paper Writing Skill

从零生成中英文学术论文的 Skill，**同时支持 Claude Code 和 Codex**。七步闭环工作流覆盖选题、论证蓝图、写作、配图、反 AI 检测、排版导出 .docx 全流程。

## 论文类型

- **课程论文**（本科/硕士作业、综述、议论、案例分析）
- **期刊科研论文**（SCI/CSSCI/中文核心/EI、原创研究、综述、短通讯、方法论）

## 功能

- 七步闭环工作流：选题 → 文献收集 → 论证蓝图 → 正文写作 → 配图生成 → 排版自检 → 交付
- 反 AI 检测风格控制（自动扫描禁用词、句式模板）
- 配图工具箱（流程框图 / 分类树 / 对比柱图 / 折线图）
- 内容排版分离：Markdown → paper.json → .docx
- 机器自检：lint_paper.py 硬违规清零 + build_docx.py 回读自检

---

## 选你的平台

### 我是 Claude Code 用户

```powershell
git clone https://github.com/Leonyan322/paper-writing-skill.git
mkdir -p $env:USERPROFILE\.claude\skills\
Copy-Item -Recurse paper-writing-skill $env:USERPROFILE\.claude\skills\paper-writing
```

重启 Claude Code，直接说"写一篇关于 XXX 的课程论文"即可触发。

### 我是 Codex 用户

```powershell
git clone https://github.com/Leonyan322/paper-writing-skill.git
Set-Location .\paper-writing-skill

# 以本地目录方式添加 Marketplace
codex plugin marketplace add --source directory --path .
codex plugin add paper-writing@paper-writing-skill
```

或者直接从 GitHub 安装：

```powershell
codex plugin marketplace add Leonyan322/paper-writing-skill
codex plugin add paper-writing@paper-writing-skill
```

重启 Codex 并新建任务，Skill 自动激活。

---

## 依赖

- Python 3.9+（脚本默认调用 `D:\Anaconda\python.exe`，可在脚本头部修改）
- pip: `python-docx`, `matplotlib`

## 工作流

```
[1] 路由+参数确认 → [2] 素材与文献收集 → [3] 论证蓝图 → [4] 正文写作
→ [5] 配图生成 → [6] 转写 paper.json → lint 自检 → build docx → [7] 交付
```

## 文件结构

```
├── SKILL.md                         # Skill 定义（核心）
├── .codex-plugin/
│   └── plugin.json                  # Codex 插件清单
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
