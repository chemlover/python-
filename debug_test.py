#!/usr/bin/env python3
"""
调试测试脚本 - 使用模拟数据测试所有模块
"""
import sys
import os
sys.path.insert(0, os.path.dirname(__file__))

from paper_scraper import (
    _strip_jats, _parse_arxiv_xml, _extract_crossref_date,
    _extract_crossref_authors, create_word_document, translate_to_chinese
)

# ─── 1. 测试 JATS 标签清理 ───────────────────────────────────────
def test_strip_jats():
    text = "<jats:p>This is <jats:bold>bold</jats:bold> text.</jats:p>"
    result = _strip_jats(text)
    assert result == "This is bold text.", f"Expected clean text, got: {result}"
    print("[OK] JATS strip test")

# ─── 2. 测试 CrossRef 日期提取 ────────────────────────────────────
def test_crossref_date():
    item = {"published": {"date-parts": [[2026, 3, 15]]}}
    result = _extract_crossref_date(item)
    assert result == "2026-03-15", f"Expected 2026-03-15, got: {result}"

    item_no_date = {}
    result2 = _extract_crossref_date(item_no_date)
    assert result2 == "", "Expected empty string for missing date"
    print("[OK] CrossRef date extraction test")

# ─── 3. 测试 CrossRef 作者提取 ───────────────────────────────────
def test_crossref_authors():
    item = {
        "author": [
            {"given": "John", "family": "Doe"},
            {"given": "Jane", "family": "Smith"},
        ]
    }
    result = _extract_crossref_authors(item)
    assert "John Doe" in result, f"Expected John Doe in: {result}"
    assert "Jane Smith" in result, f"Expected Jane Smith in: {result}"
    print("[OK] CrossRef author extraction test")

# ─── 4. 测试 arXiv XML 解析 ──────────────────────────────────────
ARXIV_SAMPLE_XML = """<?xml version="1.0" encoding="UTF-8"?>
<feed xmlns="http://www.w3.org/2005/Atom" xmlns:arxiv="http://arxiv.org/schemas/atom">
  <entry>
    <id>http://arxiv.org/abs/2601.00001v1</id>
    <title>CRISPR-Cas9 Gene Editing Advances</title>
    <summary>This paper describes recent advances in CRISPR gene editing technology
    for therapeutic applications in genetic diseases.</summary>
    <published>2026-03-15T00:00:00Z</published>
    <author><name>Alice Johnson</name></author>
    <author><name>Bob Lee</name></author>
  </entry>
</feed>"""

def test_arxiv_parser():
    papers = _parse_arxiv_xml(ARXIV_SAMPLE_XML)
    assert len(papers) == 1, f"Expected 1 paper, got: {len(papers)}"
    p = papers[0]
    assert p["title"] == "CRISPR-Cas9 Gene Editing Advances"
    assert "CRISPR" in p["abstract"]
    assert p["date"] == "2026-03-15"
    assert "Alice Johnson" in p["authors"]
    print("[OK] arXiv XML parsing test")

# ─── 5. 测试 Word 文档生成 ───────────────────────────────────────
MOCK_PAPERS = [
    {
        "source": "CrossRef",
        "title": "Advances in CRISPR Gene Editing for Therapeutic Applications",
        "abstract": (
            "CRISPR-Cas9 has revolutionized genome editing by enabling precise "
            "modifications to DNA sequences. This study demonstrates its application "
            "in treating sickle cell disease in a clinical trial with 45 patients. "
            "Results show 94% correction efficiency with minimal off-target effects."
        ),
        "authors": "Alice Johnson; Bob Lee; Carol Wang",
        "date": "2026-03-15",
        "journal": "Nature Biotechnology",
        "url": "https://doi.org/10.1000/test.001",
    },
    {
        "source": "arXiv",
        "title": "Machine Learning Approaches for Protein Structure Prediction",
        "abstract": (
            "We present a deep learning framework that achieves state-of-the-art "
            "accuracy in predicting protein 3D structures from amino acid sequences. "
            "Our model outperforms existing methods on the CASP14 benchmark."
        ),
        "authors": "David Kim; Emma Chen",
        "date": "2026-03-14",
        "journal": "arXiv preprint",
        "url": "https://arxiv.org/abs/2601.00002",
    },
    {
        "source": "biorxiv",
        "title": "Novel Biomarkers for Early Cancer Detection",
        "abstract": "",  # 测试空摘要的处理
        "authors": "Frank Zhang",
        "date": "2026-03-13",
        "journal": "bioRxiv preprint",
        "url": "https://doi.org/10.1101/test.003",
    },
]

def test_word_generation():
    output_path = "/tmp/test_papers.docx"
    try:
        create_word_document(
            MOCK_PAPERS,
            keywords="CRISPR,gene editing",
            from_date="2026-03-10",
            until_date="2026-03-17",
            output_path=output_path,
        )
        assert os.path.exists(output_path), "Word file was not created"
        size = os.path.getsize(output_path)
        assert size > 1000, f"File too small ({size} bytes), likely empty"
        print(f"[OK] Word document generation test  ({size} bytes)")
    except Exception as e:
        print(f"[FAIL] Word generation failed: {e}")
        raise

# ─── 6. 测试翻译（使用网络，可能失败）────────────────────────────
def test_translation():
    text = "This is a test sentence for translation."
    result = translate_to_chinese(text)
    if result == text:
        print("[WARN] Translation returned original text (network may be restricted)")
    else:
        print(f"[OK] Translation test: '{result}'")

# ─── 运行所有测试 ─────────────────────────────────────────────────
if __name__ == "__main__":
    print("=" * 50)
    print("  Paper Scraper - Debug Tests")
    print("=" * 50)

    tests = [
        ("JATS Strip", test_strip_jats),
        ("CrossRef Date", test_crossref_date),
        ("CrossRef Authors", test_crossref_authors),
        ("arXiv Parser", test_arxiv_parser),
        ("Word Generation", test_word_generation),
        ("Translation", test_translation),
    ]

    failed = 0
    for name, fn in tests:
        try:
            fn()
        except Exception as e:
            print(f"[FAIL] {name}: {e}")
            failed += 1

    print("=" * 50)
    if failed == 0:
        print(f"  所有 {len(tests)} 项测试通过！")
    else:
        print(f"  {failed}/{len(tests)} 项测试失败")
    print("=" * 50)
    sys.exit(failed)
