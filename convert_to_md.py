#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
法答网精选答问 · 脱敏版 docx → Markdown 转换器

三个动作（一次完成）：
  1. docx → Markdown：保留标题、元信息、问题/答疑/点评结构；
  2. <人物N> → 【人物N】：避免尖括号被 Obsidian/Markdown 当 HTML 标签吞掉；
  3. 加 YAML Front Matter 元信息头。

输入：脱敏版/*.docx
输出：工作区根目录/*.md（与用户目录约定一致：原版→脱敏版→根目录MD）
不修改任何输入文件。

用法：
  python3 convert_to_md.py
  python3 convert_to_md.py --force     # 覆盖已存在的 .md
"""

import os
import re
import sys
import glob

try:
    from docx import Document
except ImportError:
    sys.exit("[错误] 缺少 python-docx，请先安装：pip install python-docx")

WORKSPACE = os.path.dirname(os.path.abspath(__file__))
SRC_DIR = os.path.join(WORKSPACE, "脱敏版")
OUT_DIR = WORKSPACE  # 最终 MD 直接输出到根目录

# 标题层级标签
H3_LABELS = ("开栏的话", "开栏语", "开栏的话：")
BODY_LABELS = ("问题", "答疑意见", "咨询人", "答疑专家", "点评专家", "点评意见", "责任编辑")

# 元信息行解析：发布时间 / 来源 / 原文
META_RE = re.compile(r"发布时间[：:]\s*(.+?)\s{2,}来源[：:]\s*(.+?)\s{2,}原文[：:]\s*(\S+)")
# 尖括号编号
PERSON_TAG_RE = re.compile(r"<人物\s*(\d+)\s*>")
# 无编号掩码（元典部分批次输出为【人物】），按出现顺序补编号
PLAIN_MASK = "【人物】"
PLAIN_MASK_START = 98  # 全库 1~97 已占用，从 98 起分配，避免冲突
_plain_mask_counter = {"n": PLAIN_MASK_START}


def assign_plain_mask(text: str) -> str:
    """把无编号的【人物】按出现顺序替换为【人物N】（全库连续，从98起）"""
    def repl(_m):
        n = _plain_mask_counter["n"]
        _plain_mask_counter["n"] += 1
        return f"【人物{n}】"
    return re.sub(re.escape(PLAIN_MASK), repl, text)


def yaml_str(s: str) -> str:
    """转义为 YAML 双引号字符串"""
    return '"' + s.replace("\\", "\\\\").replace('"', '\\"').replace("\n", " ") + '"'


def mask_person(text: str) -> str:
    """<人物N> → 【人物N】，统一掩码形态"""
    return PERSON_TAG_RE.sub(lambda m: f"【人物{m.group(1)}】", text)


def parse_meta(line: str) -> dict:
    m = META_RE.search(line)
    if m:
        return {
            "date": m.group(1).strip(),
            "source": m.group(2).strip(),
            "url": m.group(3).strip(),
        }
    return {"date": "", "source": "", "url": ""}


def parse_batch(title: str) -> str:
    m = re.search(r"（第([一二三四五六七八九十百]+)批）", title)
    return f"第{m.group(1)}批" if m else ""


# 合并段落的标签切分点：空白 + 标签词
SPLIT_LABEL_RE = re.compile(
    r"\s+(问题\s*\d+[：:]|答疑意见[：:]|点评专家[：:]|点评意见[：:]|"
    r"咨询人[：:]|答疑专家[：:]|责任编辑[：:]|开栏的话[：:]?)"
)


def normalize_text(text: str) -> str:
    """
    清洗单段文本中的排版噪声（针对重新抓取的批次）：
      - 段首/段尾全角空格 U+3000、不换行空格 U+00A0
      - 段内换行符（问题与答疑意见同段时用换行分隔）
    不改变实质内容，仅规范空白。
    """
    text = text.replace("\u3000", " ").replace("\xa0", " ")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    # 每行去首尾空白，去掉空行
    lines = [ln.strip() for ln in text.split("\n")]
    lines = [ln for ln in lines if ln]
    return "\n".join(lines)


def split_merged_paragraph(text: str) -> list[str]:
    """
    部分批次整篇正文被抓取脚本合并进单个超长段落（空格分隔）。
    本函数按标签切分还原为独立片段；普通段落原样返回单元素列表。
    支持段内换行：先按换行拆成多行，每行再按标签切分。
    """
    # 先处理段内换行：每行独立成为一个片段
    lines = text.split("\n")
    result = []
    for line in lines:
        line = line.strip()
        if not line:
            continue
        parts = SPLIT_LABEL_RE.split(line)
        if len(parts) <= 1:
            result.append(line)
            continue
        head = parts[0].strip()
        if head:
            result.append(head)
        for i in range(1, len(parts) - 1, 2):
            label = parts[i].strip()
            content = parts[i + 1].strip()
            result.append(f"{label}{content}" if content else label)
    return result if result else [text]


def convert(src: str, force: bool = False) -> tuple[str, int]:
    _plain_mask_counter["n"] = PLAIN_MASK_START  # 每份文件独立重置编号
    doc = Document(src)

    # 标题：取第一段
    title = doc.paragraphs[0].text.strip() if doc.paragraphs else os.path.basename(src)

    # 元信息：从第二段解析
    meta_line = doc.paragraphs[1].text.strip() if len(doc.paragraphs) > 1 else ""
    meta = parse_meta(meta_line)

    # YAML Front Matter
    batch = parse_batch(title)
    yaml_lines = [
        "---",
        f"title: {yaml_str(title)}",
        f"batch: {yaml_str(batch)}",
        f"date: {yaml_str(meta['date'])}",
        f"source: {yaml_str(meta['source'])}",
        f"url: {yaml_str(meta['url'])}",
        "desensitized: true",
        "method: 元典本地版脱敏（自然人姓名→顺序编号）",
        "---",
        "",
    ]

    # 正文：从第二段之后开始（跳过标题与元信息行）
    body = []
    for p in doc.paragraphs[2:]:
        raw = normalize_text(p.text)
        if not raw:
            continue
        # 跳过重复元信息行（新抓取批次在标题后又重复了来源/发布时间）
        if re.match(r"^(来源|发布时间)[：:]", raw) and not re.match(r"^(咨询人|答疑专家|点评专家|责任编辑|问题|答疑意见|开栏的话)", raw):
            continue

        # 合并段落先按标签切分，再逐片段处理
        for text in split_merged_paragraph(raw):
            if not text:
                continue
            text = mask_person(text)      # <人物N> → 【人物N】
            text = assign_plain_mask(text)  # 【人物】 → 【人物N】(98起)

            # 开栏的话 → 三级标题
            if any(text.startswith(h) for h in H3_LABELS):
                body.append(f"### {text}")
            # 问题N → 二级标题
            elif re.match(r"^问题\s*\d+[：:]", text):
                body.append(f"## {text}")
            # 答疑意见/咨询人/答疑专家/点评专家/点评意见/责任编辑 → 加粗标签
            elif any(text.startswith(l) for l in BODY_LABELS):
                m = re.match(r"^([^：:]+[：:])\s*(.*)$", text, re.S)
                if m and m.group(2):
                    body.append(f"**{m.group(1)}**{m.group(2)}")
                else:
                    body.append(text)
            else:
                body.append(text)

    # 输出文件名：去掉"脱敏版"后缀
    base = os.path.basename(src)
    stem = base.replace(".docx", "").replace("脱敏版", "").strip()
    if not stem.endswith(".md"):
        stem += ".md"
    out = os.path.join(OUT_DIR, stem)
    os.makedirs(OUT_DIR, exist_ok=True)

    if os.path.exists(out) and not force:
        return out, -1  # 跳过

    content = "\n".join(yaml_lines) + "\n".join(body) + "\n"
    with open(out, "w", encoding="utf-8") as f:
        f.write(content)

    return out, len(body)


def main():
    force = "--force" in sys.argv[1:]

    if not os.path.isdir(SRC_DIR):
        sys.exit(f"[错误] 源目录不存在: {SRC_DIR}")

    os.makedirs(OUT_DIR, exist_ok=True)
    files = sorted(glob.glob(os.path.join(SRC_DIR, "*.docx")))
    files = [f for f in files if not os.path.basename(f).startswith("~$")]

    if not files:
        print(f"[提示] {SRC_DIR} 下未找到 .docx")
        return

    print(f"源目录: {SRC_DIR}")
    print(f"输出目录: {OUT_DIR}")
    print(f"文件数: {len(files)}；模式: {'覆盖' if force else '跳过已存在'}")
    print("=" * 60)

    converted = 0
    skipped = 0
    for f in files:
        try:
            out, n = convert(f, force=force)
            if n == -1:
                skipped += 1
                print(f"[跳过] {os.path.basename(out)}（已存在）")
            else:
                converted += 1
                print(f"[OK] {os.path.basename(f)} -> {os.path.basename(out)}（{n} 段）")
        except Exception as e:
            print(f"[失败] {os.path.basename(f)} -> {e}")

    print("=" * 60)
    print(f"完成：转换 {converted} 份，跳过 {skipped} 份。")


if __name__ == "__main__":
    main()
