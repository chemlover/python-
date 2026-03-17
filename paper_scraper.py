#!/usr/bin/env python3
"""
Paper Scraper - 从CrossRef、arXiv、bioRxiv抓取论文
用法: python paper_scraper.py --keywords "machine learning" --days 7 --output papers.docx
"""

import argparse
import time
import sys
import os
from datetime import datetime, timedelta
from typing import Optional

import requests
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from deep_translator import GoogleTranslator


# ─────────────────────────── 翻译工具 ───────────────────────────

def translate_to_chinese(text: str, max_retries: int = 3) -> str:
    """将英文文本翻译为中文，依次尝试Google和MyMemory，失败时返回原文"""
    if not text or not text.strip():
        return ""
    # 截断过长文本（翻译服务限制约5000字符）
    text = text[:4800]

    # 方法1: Google翻译
    for attempt in range(max_retries):
        try:
            translator = GoogleTranslator(source="en", target="zh-CN")
            result = translator.translate(text)
            if result and result != text:
                return result
            break  # 返回了原文，尝试下一个方法
        except Exception:
            if attempt < max_retries - 1:
                time.sleep(2 ** attempt)

    # 方法2: MyMemory翻译（免费API，无需密钥）
    for attempt in range(max_retries):
        try:
            from deep_translator import MyMemoryTranslator
            translator = MyMemoryTranslator(source="en-GB", target="zh-CN")
            result = translator.translate(text[:500])  # MyMemory限制500字符
            if result and result != text[:500]:
                return result
            break
        except Exception:
            if attempt < max_retries - 1:
                time.sleep(2 ** attempt)

    print(f"  [警告] 翻译失败，返回英文原文")
    return text


# ─────────────────────────── CrossRef ───────────────────────────

def fetch_crossref(keywords: str, from_date: str, until_date: str, max_results: int = 100) -> list:
    """从CrossRef API抓取论文"""
    print(f"[CrossRef] 搜索中: {keywords}  ({from_date} ~ {until_date})")
    papers = []
    rows = min(max_results, 100)
    offset = 0

    while len(papers) < max_results:
        url = "https://api.crossref.org/works"
        params = {
            "query": keywords,
            "filter": f"from-pub-date:{from_date},until-pub-date:{until_date}",
            "rows": rows,
            "offset": offset,
            "select": "DOI,title,abstract,author,published,container-title,URL",
            "mailto": "scraper@example.com",  # polite pool
        }
        try:
            resp = requests.get(url, params=params, timeout=30)
            resp.raise_for_status()
            data = resp.json()
        except Exception as e:
            print(f"  [CrossRef 错误] {e}")
            break

        items = data.get("message", {}).get("items", [])
        if not items:
            break

        for item in items:
            title_list = item.get("title", [])
            title = title_list[0] if title_list else "无标题"
            abstract = item.get("abstract", "")
            # 去除XML标签
            abstract = _strip_jats(abstract)
            doi = item.get("DOI", "")
            url_link = item.get("URL", f"https://doi.org/{doi}" if doi else "")
            pub_date = _extract_crossref_date(item)
            journal_list = item.get("container-title", [])
            journal = journal_list[0] if journal_list else ""
            authors = _extract_crossref_authors(item)

            papers.append({
                "source": "CrossRef",
                "title": title,
                "abstract": abstract,
                "authors": authors,
                "date": pub_date,
                "journal": journal,
                "url": url_link,
            })

        offset += len(items)
        if len(items) < rows:
            break
        time.sleep(0.5)   # rate limit

    print(f"  → 获取 {len(papers)} 篇")
    return papers[:max_results]


def _strip_jats(text: str) -> str:
    """移除 JATS XML 标签"""
    import re
    return re.sub(r"<[^>]+>", "", text).strip()


def _extract_crossref_date(item: dict) -> str:
    try:
        parts = item["published"]["date-parts"][0]
        return "-".join(str(p).zfill(2) for p in parts)
    except Exception:
        return ""


def _extract_crossref_authors(item: dict) -> str:
    authors = item.get("author", [])
    names = []
    for a in authors[:5]:
        given = a.get("given", "")
        family = a.get("family", "")
        names.append(f"{given} {family}".strip())
    result = "; ".join(names)
    if len(authors) > 5:
        result += " et al."
    return result


# ─────────────────────────── arXiv ───────────────────────────────

def fetch_arxiv(keywords: str, from_date: str, until_date: str, max_results: int = 100) -> list:
    """从arXiv API抓取论文"""
    print(f"[arXiv] 搜索中: {keywords}  ({from_date} ~ {until_date})")
    papers = []

    # 转换日期格式 YYYY-MM-DD → YYYYMMDD
    from_dt = from_date.replace("-", "") + "0000"
    until_dt = until_date.replace("-", "") + "2359"

    base_url = "http://export.arxiv.org/api/query"
    # 使用空格而非+号，requests会自动做URL编码
    query = keywords.replace(" ", " AND ")
    search_query = f"all:{query} AND submittedDate:[{from_dt} TO {until_dt}]"

    start = 0
    batch = min(max_results, 100)

    while len(papers) < max_results:
        params = {
            "search_query": search_query,
            "start": start,
            "max_results": batch,
            "sortBy": "submittedDate",
            "sortOrder": "descending",
        }
        try:
            resp = requests.get(base_url, params=params, timeout=30)
            resp.raise_for_status()
        except Exception as e:
            print(f"  [arXiv 错误] {e}")
            break

        entries = _parse_arxiv_xml(resp.text)
        if not entries:
            break

        papers.extend(entries)
        start += len(entries)
        if len(entries) < batch:
            break
        time.sleep(1)

    print(f"  → 获取 {len(papers)} 篇")
    return papers[:max_results]


def _parse_arxiv_xml(xml_text: str) -> list:
    """解析 arXiv Atom XML"""
    import xml.etree.ElementTree as ET
    ns = {
        "atom": "http://www.w3.org/2005/Atom",
        "arxiv": "http://arxiv.org/schemas/atom",
    }
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError:
        return []

    papers = []
    for entry in root.findall("atom:entry", ns):
        title_el = entry.find("atom:title", ns)
        title = title_el.text.strip().replace("\n", " ") if title_el is not None else "无标题"

        summary_el = entry.find("atom:summary", ns)
        abstract = summary_el.text.strip().replace("\n", " ") if summary_el is not None else ""

        published_el = entry.find("atom:published", ns)
        pub_date = published_el.text[:10] if published_el is not None else ""

        id_el = entry.find("atom:id", ns)
        url = id_el.text.strip() if id_el is not None else ""

        authors = []
        for author in entry.findall("atom:author", ns)[:5]:
            name_el = author.find("atom:name", ns)
            if name_el is not None:
                authors.append(name_el.text.strip())
        author_str = "; ".join(authors)
        if len(entry.findall("atom:author", ns)) > 5:
            author_str += " et al."

        papers.append({
            "source": "arXiv",
            "title": title,
            "abstract": abstract,
            "authors": author_str,
            "date": pub_date,
            "journal": "arXiv preprint",
            "url": url,
        })
    return papers


# ─────────────────────────── bioRxiv ─────────────────────────────

def fetch_biorxiv(keywords: str, from_date: str, until_date: str, max_results: int = 100) -> list:
    """从bioRxiv API抓取论文（同时查询 biorxiv 和 medrxiv）"""
    papers = []
    for server in ("biorxiv", "medrxiv"):
        print(f"[{server}] 搜索中: {keywords}  ({from_date} ~ {until_date})")
        cursor = 0
        while len(papers) < max_results:
            url = f"https://api.biorxiv.org/details/{server}/{from_date}/{until_date}/{cursor}"
            try:
                resp = requests.get(url, timeout=30)
                resp.raise_for_status()
                data = resp.json()
            except Exception as e:
                print(f"  [{server} 错误] {e}")
                break

            collection = data.get("collection", [])
            if not collection:
                break

            kw_terms = [kw.strip().lower() for kw in keywords.split(",") if kw.strip()]
            for item in collection:
                title = item.get("title", "")
                abstract = item.get("abstract", "")
                # 关键词过滤（bioRxiv API不支持全文检索，需本地过滤）
                combined = (title + " " + abstract).lower()
                if any(kw in combined for kw in kw_terms):
                    authors_raw = item.get("authors", "")
                    authors = "; ".join(authors_raw.split(";")[:5])
                    if len(authors_raw.split(";")) > 5:
                        authors += " et al."
                    papers.append({
                        "source": server,
                        "title": title,
                        "abstract": abstract,
                        "authors": authors,
                        "date": item.get("date", ""),
                        "journal": f"{server} preprint",
                        "url": f"https://doi.org/{item.get('doi', '')}",
                    })

            cursor += len(collection)
            total = data.get("messages", [{}])[0].get("total", 0)
            if cursor >= total or cursor >= max_results * 5:
                break
            time.sleep(0.5)
        print(f"  → 获取 {len([p for p in papers if p['source']==server])} 篇")

    return papers[:max_results]


# ─────────────────────────── Word文档 ────────────────────────────

def create_word_document(papers: list, keywords: str, from_date: str, until_date: str, output_path: str):
    """生成包含论文信息的Word文档"""
    doc = Document()

    # ── 页面设置 ──
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)

    # ── 标题 ──
    heading = doc.add_heading(f'文献检索报告', level=0)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # ── 摘要信息 ──
    info = doc.add_paragraph()
    info.add_run(f"检索关键词：").bold = True
    info.add_run(keywords)
    info.add_run(f"\n检索时间范围：").bold = True
    info.add_run(f"{from_date}  至  {until_date}")
    info.add_run(f"\n检索来源：").bold = True
    info.add_run("CrossRef、arXiv、bioRxiv、medRxiv")
    info.add_run(f"\n共找到论文：").bold = True
    info.add_run(f"{len(papers)} 篇")
    info.add_run(f"\n生成时间：").bold = True
    info.add_run(datetime.now().strftime("%Y-%m-%d %H:%M:%S"))

    doc.add_paragraph()

    # ── 按来源统计 ──
    source_counts: dict = {}
    for p in papers:
        source_counts[p["source"]] = source_counts.get(p["source"], 0) + 1
    stats_para = doc.add_paragraph()
    stats_para.add_run("来源分布：").bold = True
    for src, cnt in source_counts.items():
        stats_para.add_run(f"  {src}: {cnt} 篇")

    doc.add_page_break()

    # ── 逐篇输出 ──
    for idx, paper in enumerate(papers, 1):
        print(f"  [文档] 处理第 {idx}/{len(papers)} 篇: {paper['title'][:60]}...")

        # 论文编号标题
        h = doc.add_heading(f"{idx}. {paper['title']}", level=2)
        h.runs[0].font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)

        # 元数据表格
        table = doc.add_table(rows=4, cols=2)
        table.style = "Table Grid"
        _set_table_row(table, 0, "来源", paper.get("source", ""))
        _set_table_row(table, 1, "发表日期", paper.get("date", ""))
        _set_table_row(table, 2, "作者", paper.get("authors", ""))
        _set_table_row(table, 3, "链接", paper.get("url", ""))

        doc.add_paragraph()

        # 英文摘要
        abs_en = paper.get("abstract", "")
        p_en = doc.add_paragraph()
        run_label = p_en.add_run("【英文摘要】")
        run_label.bold = True
        run_label.font.color.rgb = RGBColor(0x70, 0xAD, 0x47)
        if abs_en:
            p_en.add_run(f"\n{abs_en}")
        else:
            p_en.add_run("\n（该论文暂无摘要）")

        # 中文摘要
        p_zh = doc.add_paragraph()
        run_label2 = p_zh.add_run("【中文摘要】")
        run_label2.bold = True
        run_label2.font.color.rgb = RGBColor(0xC0, 0x50, 0x20)
        if abs_en:
            abs_zh = translate_to_chinese(abs_en)
            p_zh.add_run(f"\n{abs_zh}")
        else:
            p_zh.add_run("\n（无摘要可翻译）")

        doc.add_paragraph("─" * 80)

    doc.save(output_path)
    print(f"\n[完成] 文档已保存: {output_path}")


def _set_table_row(table, row_idx: int, label: str, value: str):
    row = table.rows[row_idx]
    cell0 = row.cells[0]
    cell1 = row.cells[1]
    cell0.text = label
    cell0.paragraphs[0].runs[0].bold = True
    cell1.text = value
    # 设置列宽
    cell0.width = Inches(1.2)
    cell1.width = Inches(5.3)


# ─────────────────────────── 主程序 ──────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="论文抓取工具 - 从CrossRef/arXiv/bioRxiv检索论文并生成Word文档"
    )
    parser.add_argument(
        "--keywords", "-k",
        required=True,
        help='搜索关键词（英文），多个词用逗号分隔，例如: "CRISPR,gene editing"'
    )
    parser.add_argument(
        "--days", "-d",
        type=int,
        default=7,
        help="检索最近N天内的论文（默认: 7）"
    )
    parser.add_argument(
        "--output", "-o",
        default="papers.docx",
        help="输出Word文档路径（默认: papers.docx）"
    )
    parser.add_argument(
        "--max-per-source", "-m",
        type=int,
        default=50,
        help="每个数据源最多抓取论文数（默认: 50）"
    )
    parser.add_argument(
        "--sources",
        default="crossref,arxiv,biorxiv",
        help="数据源，逗号分隔，可选: crossref,arxiv,biorxiv（默认: 全部）"
    )
    args = parser.parse_args()

    # 计算日期范围
    until_date = datetime.today().strftime("%Y-%m-%d")
    from_date = (datetime.today() - timedelta(days=args.days)).strftime("%Y-%m-%d")

    print("=" * 60)
    print("  论文抓取工具")
    print("=" * 60)
    print(f"  关键词  : {args.keywords}")
    print(f"  时间范围: {from_date} ~ {until_date} ({args.days} 天)")
    print(f"  数据源  : {args.sources}")
    print(f"  每源上限: {args.max_per_source} 篇")
    print(f"  输出文件: {args.output}")
    print("=" * 60)

    sources = [s.strip().lower() for s in args.sources.split(",")]
    all_papers = []

    if "crossref" in sources:
        all_papers += fetch_crossref(args.keywords, from_date, until_date, args.max_per_source)

    if "arxiv" in sources:
        all_papers += fetch_arxiv(args.keywords, from_date, until_date, args.max_per_source)

    if "biorxiv" in sources:
        all_papers += fetch_biorxiv(args.keywords, from_date, until_date, args.max_per_source)

    # 去重（按标题）
    seen_titles: set = set()
    unique_papers = []
    for p in all_papers:
        t = p["title"].lower().strip()
        if t not in seen_titles:
            seen_titles.add(t)
            unique_papers.append(p)

    print(f"\n[汇总] 去重后共 {len(unique_papers)} 篇论文")

    if not unique_papers:
        print("[警告] 未找到论文，请尝试更宽泛的关键词或更长的时间范围")
        sys.exit(0)

    # 按日期排序（最新在前）
    unique_papers.sort(key=lambda x: x.get("date", ""), reverse=True)

    print("\n[翻译] 开始翻译摘要（可能需要一些时间）...")
    create_word_document(unique_papers, args.keywords, from_date, until_date, args.output)


if __name__ == "__main__":
    main()
