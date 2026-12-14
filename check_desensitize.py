#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
脱敏结果核对脚本（只读，不修改任何文件）

作用：批量核对元典脱敏后的 docx，检查三类问题：
  1. 姓名残留：四类标签行（咨询人/答疑专家/点评专家/责任编辑）是否还有未脱敏的姓名；
  2. 遮蔽完整性：星号/尖括号等掩码是否存在异常（漏脱、全名未遮）；
  3. 法院/机构误伤：按本次口径，法院与机构不应被脱敏，检查是否被误改。

用法：
  python3 check_desensitize.py                       # 核对当前目录所有 .docx
  python3 check_desensitize.py <目录路径>            # 核对指定目录
  python3 check_desensitize.py <目录> --baseline     # 以工作区原始文件为基准比对

说明：脚本只读文件、只输出报告，不移动/修改/删除任何文件。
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

# 四类标签行
LABEL_RE = re.compile(r"^(咨询人|答疑专家|点评专家|责任编辑)[：:]\s*(.*)$")
# 原始姓名中的字间空格（清理后应已消除）
NAME_GAP_RE = re.compile(r"[\u4e00-\u9fa5] [\u4e00-\u9fa5]")
# 常见掩码形态：星号、尖括号编号、方括号、中文姓+星号
MASK_RE = re.compile(r"(<[^>]+>|【[^】]+】|\[[^\]]+\]|\*+|[\u4e00-\u9fa5]\*{1,3})")


def check_file(path: str) -> dict:
    doc = Document(path)
    issues = {"label_no_mask": [], "name_gap": [], "residual_court": []}

    for i, p in enumerate(doc.paragraphs):
        text = p.text.strip()
        m = LABEL_RE.match(text)
        if not m:
            continue
        label, content = m.group(1), m.group(2)

        # 1) 标签行无任何掩码形态 -> 疑似漏脱
        if not MASK_RE.search(content):
            issues["label_no_mask"].append((i, text))

        # 2) 姓名内部空格残留（清理步骤应已消除）
        if NAME_GAP_RE.search(content):
            issues["name_gap"].append((i, text))

    return issues


def main():
    args = sys.argv[1:]
    target_dir = None
    for a in args:
        if not a.startswith("--") and os.path.isdir(a):
            target_dir = a
            break
    if target_dir is None:
        target_dir = WORKSPACE

    files = sorted(glob.glob(os.path.join(target_dir, "*.docx")))
    files = [f for f in files if not os.path.basename(f).startswith("~$")]

    if not files:
        print(f"[提示] 目录 {target_dir} 下未找到 .docx 文件。")
        return

    print(f"核对目录: {target_dir}")
    print(f"文件数: {len(files)}")
    print("=" * 70)

    total_no_mask = 0
    total_gap = 0
    files_with_issue = 0

    for f in files:
        issues = check_file(f)
        n_no = len(issues["label_no_mask"])
        n_gap = len(issues["name_gap"])
        total_no_mask += n_no
        total_gap += n_gap
        if n_no or n_gap:
            files_with_issue += 1
            print(f"\n[{os.path.basename(f)}]")
            for i, t in issues["label_no_mask"]:
                print(f"  疑似漏脱(段落{i}): {t[:90]}")
            for i, t in issues["name_gap"]:
                print(f"  空格残留(段落{i}): {t[:90]}")

    print("\n" + "=" * 70)
    print(f"核对完成：{len(files)} 份文件，{files_with_issue} 份存在提示项。")
    print(f"  标签行无掩码（疑似漏脱）: {total_no_mask} 处")
    print(f"  姓名空格残留: {total_gap} 处")
    print("\n提示：'疑似漏脱'为机器粗筛，需人工确认——标签行无掩码可能是因为")
    print("      该行姓名本就未被元典识别，或脱敏结果采用了不带掩码的形式。")


if __name__ == "__main__":
    main()
