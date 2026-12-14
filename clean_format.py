#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
法答网精选答问 · 格式清理脚本（脱敏前置步骤 / 老师三层清洗框架中的 sed 层）

作用：在 docx 阶段消除姓名中的字间空格（如"陈 汉" → "陈汉"），
      使后续元典脱敏的姓名词典只需导入规范姓名，无需维护空格变体。

设计依据（实测 38 份文档）：
  - 共 176 处"汉字 + 空白 + 汉字"，空白 100% 为半角空格 U+0020、单个；
  - 全部位于单一 run 内，无跨 run 情况；
  - 全部位于四类标签行（咨询人／答疑专家／点评专家／责任编辑）。

安全边界：
  - 仅处理行首为四类标签的段落，不碰正文、元信息、英文与法条编号；
  - 仅在 run 文本内部替换，不改动字体、字号、颜色等格式；
  - 默认原地覆盖、文件名不变（目录里只留清理后版本，无 *_cleaned 副本）；
  - 如需留副本，加 --backup，另存为 *_cleaned.docx。

输入目录：原版/（脚本下载的原始 docx）
用法：
  python3 clean_format.py                # 原地覆盖 原版/ 下所有 .docx（默认）
  python3 clean_format.py --backup       # 另存 *_cleaned.docx，保留原文件
  python3 clean_format.py <某文件.docx>  # 只处理指定文件
  注意：清理为幂等操作，重复运行不会二次改动。
"""

import os
import re
import sys
import glob

try:
    from docx import Document
except ImportError:
    sys.exit("[错误] 缺少 python-docx，请先安装：pip install python-docx")

OUTPUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "原版")

# 四类标签行；姓名位于行尾
LABEL_RE = re.compile(r"^(咨询人|答疑专家|点评专家|责任编辑)[：:]")
# 只匹配"姓 + 单个半角空格 + 单字名 + 行尾"，即单字姓名内部的空格。
# 实测：所有带内部空格的姓名都是单字名（陈 汉、毛 洁、宋 杨、苏 蓓），
# 而双字姓名一律连写（李燕、万挺、沈建峰）。
# 行尾锚定 + 名限 1 字是关键，可同时避免两类误伤：
#   - "副教授 陈 汉" 的分隔空格（右侧还有内容）不匹配，保留；
#   - "庭 李燕" 的分隔空格（名 2 字）不匹配，保留。
NAME_GAP_RE = re.compile(r"([\u4e00-\u9fa5]) ([\u4e00-\u9fa5])$")


def clean_name_spaces(text: str) -> str:
    """只删除行尾单字姓名内部的单个半角空格，保留其余分隔空格。"""
    return NAME_GAP_RE.sub(r"\1\2", text)


def clean_docx(src: str, backup: bool = False) -> tuple[str, int]:
    """清理单个 docx，返回 (输出路径, 替换次数)。默认原地覆盖，文件名不变。"""
    doc = Document(src)
    changed = 0

    for para in doc.paragraphs:
        if not LABEL_RE.match(para.text.strip()):
            continue
        for run in para.runs:
            new_text = clean_name_spaces(run.text)
            if new_text != run.text:
                changed += 1
                run.text = new_text

    if backup:
        base = os.path.basename(src)
        stem, ext = os.path.splitext(base)
        out = os.path.join(OUTPUT_DIR, f"{stem}_cleaned{ext}")
    else:
        out = src

    if changed > 0 or backup:
        doc.save(out)
    return out, changed


def main():
    args = sys.argv[1:]
    backup = "--backup" in args
    args = [a for a in args if a != "--backup"]

    if args:
        files = args
    else:
        files = sorted(glob.glob(os.path.join(OUTPUT_DIR, "*.docx")))
        files = [f for f in files if not os.path.basename(f).endswith("_cleaned.docx")]

    if not files:
        print("[提示] 未找到待处理 .docx 文件。")
        return

    print(f"共 {len(files)} 个文件待清理；模式：{'另存 *_cleaned.docx' if backup else '原地覆盖（文件名不变）'}")
    print("=" * 60)

    total_changed = 0
    for f in files:
        try:
            out, n = clean_docx(f, backup=backup)
            total_changed += n
            flag = f"替换 {n} 处" if n else "无改动"
            print(f"[OK] {os.path.basename(f)}（{flag}）")
        except Exception as e:
            print(f"[失败] {os.path.basename(f)} -> {e}")

    print("=" * 60)
    print(f"完成。共替换姓名空格 {total_changed} 处。")
    if backup:
        print("已另存 *_cleaned.docx，原始文件保留。")
    else:
        print("已原地覆盖，目录内仅保留清理后版本，文件名不变。")


if __name__ == "__main__":
    main()

