# -*- coding: utf-8 -*-
# 论文自动自检：读取 paper.json，机械扫描反AI风格与结构硬规则，输出报告。
# 定位：把人工自查清单里"能机器判定"的项自动化；判定不了的（如数字是否有出处）
#       只做提取并标"需人工核对"。配合"跑校验→改→重跑，过了才交付"的反馈回路。
# 运行：D:\Anaconda\python.exe lint_paper.py paper.json
#       退出码 0=无硬违规；1=有硬违规（HARD）。报告写入 paper.json.lint.txt（UTF-8）。
# 注意：不要 print 中文到终端，状态只输出 ASCII；中文报告写文件。

import sys
import os
import re
import json

# ---- 禁用词清单（与 references/anti-ai-style.md 同步）----
BANNED_CN = [
    "在当今社会", "蓬勃发展", "众所周知", "不可否认",
    "综上所述", "总而言之", "由此可见", "值得注意的是", "不难发现",
    "具有重要的理论意义和实践价值", "具有深远影响", "至关重要", "不可或缺",
    "引发了广泛关注", "展望未来", "有理由相信",
    "取得了显著成效", "经实验验证", "实验结果充分表明", "在此基础上",
    "这提醒我们", "不难看出", "值得玩味", "值得一提的是", "显而易见",
    "毋庸置疑", "可以预见", "综合来看", "笔者",
]
BANNED_EN = [
    "in today's rapidly evolving", "in today's changing world",
    "it is worth noting", "it is worth mentioning",
    "this paper aims to", "this study aims to",
    "plays a crucial role", "plays a pivotal role", "plays a vital role",
    "a comprehensive approach", "a holistic approach",
    "delve into", "dive deep into", "the landscape of",
    "leverage", "utilize", "a myriad of", "it is imperative that",
    "in conclusion, it can be said that", "paradigm shift",
    "foster", "facilitate", "bolster",
    "our experimental results clearly demonstrate",
    "it can be concluded that",
]
# 自我指涉/文体暴露
BANNED_SELF = ["本文定位为", "作为一篇课程论文", "作为一篇作业", "本文是一篇综述"]

# 序号式/分点引导（正文段内禁止）
SEQ_LEADERS = ["第一，", "第二，", "第三，", "首先，", "其次，", "再次，",
               "最后，", "其一", "其二", "其三", "一方面", "另一方面",
               "路径一", "路径二", "方面一"]

SEC_MIN_DEFAULT = 1000   # 每个二级标题下正文最少字数（按总字数等比折算后传入）
PARA_MIN = 150           # 正文单段最少字数（禁一句成段）


def _norm_body_blocks(data):
    # 功能：抽出正文类块（body）与小节归属，便于按节统计
    # 返回：sections 列表 [{"h2": 标题或None, "bodies": [文本...]}]，及全部 body 文本
    sections = []
    cur = {"h2": None, "bodies": []}
    started = False
    for blk in data.get("blocks", []):
        t = blk.get("type")
        if t == "h2":
            if started:
                sections.append(cur)
            cur = {"h2": blk.get("text", ""), "bodies": []}
            started = True
        elif t == "h1":
            if started:
                sections.append(cur)
            cur = {"h2": None, "bodies": []}
            started = True
        elif t == "body":
            cur["bodies"].append(blk.get("text", ""))
    if started:
        sections.append(cur)
    return sections


def lint(json_path, sec_min=SEC_MIN_DEFAULT):
    # 功能：执行全部检查，返回 (hard, soft, info) 三类问题列表
    # 参数：json_path-内容文件；sec_min-每节最低字数阈值
    with open(json_path, "r", encoding="utf-8") as f:
        data = json.load(f)
    blocks = data.get("blocks", [])
    hard, soft, info = [], [], []

    # 收集正文文本（body）与图注、引用
    body_blocks = [(i, b.get("text", "")) for i, b in enumerate(blocks) if b.get("type") == "body"]
    captions = [b.get("caption", "") for b in blocks if b.get("type") == "figure"]
    all_body_text = "\n".join(t for _, t in body_blocks)

    # 标题/摘要/图注一并纳入禁用字符扫描的文本（除关键词、参考文献）
    scan_text_units = []
    for b in blocks:
        if b.get("type") in ("body", "h1", "h2"):
            scan_text_units.append(b.get("text", ""))
        if b.get("type") == "figure":
            scan_text_units.append(b.get("caption", ""))
    title = data.get("title", "")
    scan_text_units.append(title)
    joined_scan = "\n".join(scan_text_units)

    # 1) 禁用词
    low = joined_scan.lower()
    for w in BANNED_CN + BANNED_SELF:
        if w in joined_scan:
            hard.append(f"[禁用词] 出现『{w}』")
    for w in BANNED_EN:
        if w in low:
            hard.append(f"[banned] '{w}'")

    # 2) 破折号解释（—— 或 单 —）：标题/正文/图注禁止
    for unit in scan_text_units:
        if "——" in unit or "—" in unit:
            hard.append(f"[破折号] 『{unit[:30]}…』含破折号，改为独立成句")
            break  # 提示一次即可，避免刷屏；详见报告需逐查

    # 3) 括号解释：正文/标题/图注禁全角（）；参考文献[n] 与缩写首定义除外
    paren_hits = []
    for b in blocks:
        if b.get("type") in ("body", "h1", "h2"):
            txt = b.get("text", "")
            for m in re.finditer(r"（[^）]*）", txt):
                paren_hits.append(m.group(0))
        if b.get("type") == "figure":
            for m in re.finditer(r"（[^）]*）", b.get("caption", "")):
                paren_hits.append(m.group(0))
    if paren_hits:
        hard.append(f"[括号] 发现 {len(paren_hits)} 处全角括号解释，示例：{paren_hits[:3]}")

    # 4) 一句成段 / 段落过短
    for i, t in body_blocks:
        if len(t) < PARA_MIN:
            soft.append(f"[短段] 第{i}块正文仅 {len(t)} 字（<{PARA_MIN}）：{t[:25]}…")

    # 5) 序号词/分点引导（检测句首：段首或 。！？；换行 之后，避免误伤"第一章/第一次"）
    for i, t in body_blocks:
        for lead in SEQ_LEADERS:
            if t.lstrip().startswith(lead) or re.search(r"[。！？；\n]\s*" + re.escape(lead), t):
                hard.append(f"[序号引导] 第{i}块出现『{lead}』，改为语义衔接")
                break
        if re.search(r"(^|\n)\s*[①②③④⑤]", t) or re.search(r"(^|\n)\s*（[一二三四1234]）", t):
            hard.append(f"[分点] 第{i}块出现分点符号，须熔成连贯段落")

    # 6) 段首句式重复：相邻 body 段开头 4 字相同；"这/该/此"连续>2
    starts = [t.lstrip()[:4] for _, t in body_blocks]
    for i in range(1, len(starts)):
        if starts[i] and starts[i] == starts[i - 1]:
            soft.append(f"[段首雷同] 相邻正文段以『{starts[i]}』开头")
    run = 0
    for s in starts:
        if s[:1] in ("这", "该", "此"):
            run += 1
            if run > 2:
                soft.append("[段首] 连续超过2段以 这/该/此 开头")
                break
        else:
            run = 0

    # 7) 精确数字提取（无法机器判定出处，列出供人工核对）
    nums = re.findall(r"\d+\.\d+%?|\d+%", all_body_text)
    if nums:
        info.append(f"[需人工核对] 正文含 {len(nums)} 个精确数值，须逐一确认有文献出处：{nums[:10]}")

    # 8) 图文引用一致性
    fig_ids = []
    for c in captions:
        m = re.match(r"\s*图\s*(\d+)", c)
        if m:
            fig_ids.append(m.group(1))
    referenced = set(re.findall(r"图\s*(\d+)", all_body_text))
    for fid in fig_ids:
        if fid not in referenced:
            hard.append(f"[图未引用] 图{fid} 有图注但正文未出现『图{fid}』")
    for rid in referenced:
        if rid not in fig_ids:
            soft.append(f"[引用悬空] 正文提到图{rid} 但无对应图注")

    # 9) 各节字数密度
    for sec in _norm_body_blocks(data):
        if sec["h2"]:
            chars = sum(len(b) for b in sec["bodies"])
            if chars < sec_min:
                soft.append(f"[节偏短] 『{sec['h2']}』正文约 {chars} 字（<{sec_min}），考虑扩写或并节")

    return hard, soft, info


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("usage: lint_paper.py paper.json [sec_min]")
        sys.exit(2)
    jp = sys.argv[1]
    smin = int(sys.argv[2]) if len(sys.argv) > 2 else SEC_MIN_DEFAULT
    hard, soft, info = lint(jp, smin)
    rpt = jp + ".lint.txt"
    with open(rpt, "w", encoding="utf-8") as f:
        f.write("=== 硬违规（必须修正）===\n")
        f.write("\n".join(hard) if hard else "无")
        f.write("\n\n=== 软提醒（建议优化）===\n")
        f.write("\n".join(soft) if soft else "无")
        f.write("\n\n=== 需人工核对 ===\n")
        f.write("\n".join(info) if info else "无")
        f.write("\n")
    # 状态只输出 ASCII
    print(f"lint done: hard={len(hard)} soft={len(soft)} info={len(info)} -> {os.path.basename(rpt)}")
    sys.exit(1 if hard else 0)
