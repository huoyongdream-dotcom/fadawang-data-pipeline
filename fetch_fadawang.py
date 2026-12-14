#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
最高人民法院官网「法答网精选答问」批量抓取与 Word 整理脚本
目标网址: https://www.court.gov.cn/search.html?content=%E6%B3%95%E7%AD%94%E7%BD%91%E7%B2%BE%E9%80%89%E7%AD%94%E9%97%AE
保存目录: /Users/donhuo/兰迪/个人知识库/法答网精选问答/原版
文件命名: YYYYMMDD+文章标题.docx (如 20261029法答网精选答问（第三十九批）——立案审判专题.docx)
"""

import os
import re
import time
import random
from urllib.parse import urljoin, quote

import requests
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

# ==================== 配置区 ====================
BASE_URL = "https://www.court.gov.cn"
INDEX_URL = "https://www.court.gov.cn/index.html"
SEARCH_KEYWORD = "法答网精选答问"
OUTPUT_DIR = "/Users/donhuo/兰迪/个人知识库/法答网精选问答/原版"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8",
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
    "Connection": "keep-alive",
}
# ================================================


def sanitize_filename(name: str) -> str:
    """移除 macOS/Windows 文件名中的非法字符"""
    name = re.sub(r'[\\/:*?"<>|\r\n\t]+', "", name)
    return name.strip()


def init_session() -> requests.Session:
    """初始化带 Referer 和 Cookie 的会话，避免直接请求 search.html 被拦截"""
    session = requests.Session()
    session.headers.update(HEADERS)
    try:
        resp = session.get(INDEX_URL, timeout=15)
        resp.encoding = resp.apparent_encoding or "utf-8"
    except requests.RequestException as e:
        print(f"[提示] 访问首页预热 Cookie 失败（将继续尝试搜索页）: {e}")
    session.headers["Referer"] = INDEX_URL
    return session


def fetch_html(session: requests.Session, url: str, retries: int = 3) -> str:
    """带重试的网页抓取"""
    for attempt in range(1, retries + 1):
        try:
            resp = session.get(url, timeout=20)
            if resp.status_code == 200:
                resp.encoding = "utf-8"
                if "无权限" in resp.text and len(resp.text) < 2000:
                    raise RuntimeError("站点返回无权限提示，可能需要刷新首页 Cookie")
                return resp.text
            print(f"[警告] 请求 {url} 返回状态码 {resp.status_code} (第 {attempt}/{retries} 次)")
        except Exception as e:
            print(f"[警告] 请求 {url} 出错: {e} (第 {attempt}/{retries} 次)")
        time.sleep(1.5 * attempt)
    raise RuntimeError(f"无法获取页面内容: {url}")


def collect_article_links(session: requests.Session) -> list[dict]:
    """遍历搜索结果分页，收集所有法答网精选答问文章链接"""
    encoded_kw = quote(SEARCH_KEYWORD)
    page = 1
    seen_urls = set()
    articles = []

    while True:
        search_url = f"{BASE_URL}/search.html?content={encoded_kw}&page={page}"
        print(f"正在抓取搜索结果第 {page} 页: {search_url}")
        html = fetch_html(session, search_url)
        soup = BeautifulSoup(html, "html.parser")

        page_new_count = 0
        # 匹配详情页链接 /zixun/xiangqing/<数字>.html
        for a in soup.find_all("a", href=True):
            href = a["href"].strip()
            if not re.search(r"/zixun/xiangqing/\d+\.html", href):
                continue
            full_url = urljoin(BASE_URL, href)
            title = a.get_text(" ", strip=True)
            if not title or "法答网" not in title:
                continue
            if full_url not in seen_urls:
                seen_urls.add(full_url)
                articles.append({"title": title, "url": full_url})
                page_new_count += 1

        print(f"  -> 本页新增 {page_new_count} 篇文章（累计 {len(articles)} 篇）")

        # 检查是否存在下一页链接
        next_link = None
        for a in soup.find_all("a", href=True):
            if "下一页" in a.get_text(strip=True):
                next_href = a["href"].strip()
                if f"page={page + 1}" in next_href:
                    next_link = next_href
                    break

        if not next_link or page_new_count == 0:
            break

        page += 1
        time.sleep(random.uniform(0.8, 1.6))

    return articles


def parse_article(session: requests.Session, url: str, fallback_title: str) -> dict:
    """解析单篇文章详情页的标题、发布时间、来源与正文段落"""
    html = fetch_html(session, url)
    soup = BeautifulSoup(html, "html.parser")

    # 1. 提取标题
    title = ""
    for selector in ["h1", ".title", ".art_title", ".news_title"]:
        el = soup.select_one(selector)
        if el and el.get_text(strip=True):
            title = el.get_text(" ", strip=True)
            break
    if not title:
        title = fallback_title

    # 2. 提取发布时间与来源
    page_text = soup.get_text("\n", strip=True)
    pub_date_full = ""
    pub_date_compact = "未知日期"

    m_time = re.search(r"发布时间[：:]\s*(\d{4}-\d{2}-\d{2}(?:\s+\d{2}:\d{2}:\d{2})?)", page_text)
    if not m_time:
        m_time = re.search(r"(\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2})", page_text)
    if m_time:
        pub_date_full = m_time.group(1).strip()
        pub_date_compact = pub_date_full[:10].replace("-", "")

    m_source = re.search(r"来源[：:]\s*([^\s\n]+)", page_text)
    source = m_source.group(1).strip() if m_source else "最高人民法院官网"

    # 3. 提取正文容器 (优先 div.txt.big)
    content_box = (
        soup.select_one("div.txt.big")
        or soup.select_one("div.txt")
        or soup.select_one("#zoom")
        or soup.select_one(".detail_content")
    )

    paragraphs = []
    if content_box:
        p_tags = content_box.find_all(["p", "div"], recursive=True)
        if p_tags:
            seen_p = set()
            for tag in p_tags:
                # 仅提取叶子文本块，避免父子 div 重复
                if tag.name == "div" and tag.find(["p", "div"]):
                    continue
                text = tag.get_text(" ", strip=True)
                text = re.sub(r"\s+", " ", text).strip()
                if text and text not in seen_p:
                    seen_p.add(text)
                    paragraphs.append(text)
        else:
            for line in content_box.get_text("\n", strip=True).splitlines():
                line = line.strip()
                if line:
                    paragraphs.append(line)

    return {
        "title": title,
        "pub_date_full": pub_date_full,
        "pub_date_compact": pub_date_compact,
        "source": source,
        "url": url,
        "paragraphs": paragraphs,
    }


def set_run_font(run, font_name: str = "仿宋", size_pt: float = 12, bold: bool = False, color: RGBColor = None):
    """统一设置中英文字体"""
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color:
        run.font.color.rgb = color


def save_to_docx(article: dict, filepath: str):
    """将单批次文章排版并保存为 Word 文档"""
    doc = Document()

    # 页面边距设置
    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.1)
        section.right_margin = Inches(1.1)

    # 标题
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(8)
    r_title = p_title.add_run(article["title"])
    set_run_font(r_title, font_name="黑体", size_pt=16, bold=True, color=RGBColor(0x1A, 0x1A, 0x1A))

    # 元信息（发布时间、来源、原文链接）
    p_meta = doc.add_paragraph()
    p_meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_meta.paragraph_format.space_after = Pt(14)
    meta_parts = []
    if article["pub_date_full"]:
        meta_parts.append(f"发布时间：{article['pub_date_full']}")
    if article["source"]:
        meta_parts.append(f"来源：{article['source']}")
    meta_parts.append(f"原文：{article['url']}")
    r_meta = p_meta.add_run("    ".join(meta_parts))
    set_run_font(r_meta, font_name="仿宋", size_pt=10, color=RGBColor(0x66, 0x66, 0x66))

    # 正文段落智能排版
    for text in article["paragraphs"]:
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.5

        if text in ("开栏语", "开栏的话", "开栏的话："):
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(text)
            set_run_font(r, font_name="黑体", size_pt=12.5, bold=True, color=RGBColor(0x1F, 0x4E, 0x79))

        elif re.match(r"^问题\s*\d+[：:]", text):
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(text)
            set_run_font(r, font_name="黑体", size_pt=12, bold=True, color=RGBColor(0x1F, 0x4E, 0x79))

        elif re.match(r"^答疑意见[：:]", text):
            p.paragraph_format.first_line_indent = Pt(24)
            p.paragraph_format.space_after = Pt(4)
            idx = text.find("：") if "：" in text[:6] else text.find(":")
            label = text[: idx + 1]
            rest = text[idx + 1 :]
            r_label = p.add_run(label)
            set_run_font(r_label, font_name="仿宋", size_pt=12, bold=True)
            r_rest = p.add_run(rest)
            set_run_font(r_rest, font_name="仿宋", size_pt=12, bold=False)

        elif re.match(r"^(咨询人|答疑专家|责任编辑)[：:]", text):
            p.paragraph_format.first_line_indent = Pt(24)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(text)
            set_run_font(r, font_name="楷体", size_pt=11.5, bold=False, color=RGBColor(0x44, 0x44, 0x44))

        else:
            p.paragraph_format.first_line_indent = Pt(24)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(text)
            set_run_font(r, font_name="仿宋", size_pt=12, bold=False)

    doc.save(filepath)


def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    print(f"输出目录: {OUTPUT_DIR}")
    print("=" * 60)

    session = init_session()
    articles = collect_article_links(session)
    print(f"\n共发现 {len(articles)} 篇「法答网精选答问」文章，开始逐篇抓取与整理...\n")

    saved_count = 0
    skipped_count = 0
    failed_count = 0

    for idx, item in enumerate(articles, 1):
        try:
            detail = parse_article(session, item["url"], item["title"])
            safe_title = sanitize_filename(detail["title"])
            filename = f"{detail['pub_date_compact']}{safe_title}.docx"
            filepath = os.path.join(OUTPUT_DIR, filename)

            if os.path.exists(filepath):
                print(f"[{idx}/{len(articles)}] 已存在，跳过: {filename}")
                skipped_count += 1
                continue

            if not detail["paragraphs"]:
                print(f"[{idx}/{len(articles)}] 警告：正文为空，跳过: {detail['title']} ({item['url']})")
                failed_count += 1
                continue

            save_to_docx(detail, filepath)
            print(f"[{idx}/{len(articles)}] 已保存: {filename}")
            saved_count += 1
            time.sleep(random.uniform(0.6, 1.2))

        except Exception as e:
            print(f"[{idx}/{len(articles)}] 处理失败: {item['title']} -> {e}")
            failed_count += 1

    print("\n" + "=" * 60)
    print(f"全部完成！新增保存 {saved_count} 篇，跳过已存在 {skipped_count} 篇，失败 {failed_count} 篇。")
    print(f"文件保存在: {OUTPUT_DIR}")


if __name__ == "__main__":
    main()