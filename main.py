#!/usr/bin/env python3
"""
RedDoc - 学习强国文章自动采集与排版系统
Main entry point.
"""
import json
import os
import sys
from datetime import date, datetime

import yaml

from scraper import scrape_all_articles, CATEGORY_DATA_IDS, fetch_page_data, parse_article_date
from docgen import generate_document


def load_config(config_path: str = "config.yaml") -> dict:
    """Load configuration from YAML file."""
    with open(config_path, "r", encoding="utf-8") as f:
        config = yaml.safe_load(f)
    return config


def parse_date(date_str: str) -> date:
    """Parse date string (YYYY-MM-DD) to date object."""
    return datetime.strptime(date_str.strip(), "%Y-%m-%d").date()


def generate_run_report(
    page_data: dict,
    articles_by_category: dict,
    start_date: date,
    end_date: date,
    output_filename: str,
) -> dict:
    """
    Generate a detailed JSON run report with intermediate results.

    Includes:
    - All categories and their dataIds
    - Latest articles per category (top 5)
    - Articles matching the date filter
    - Final article ordering (chronological, matching output)
    """
    report = {
        "run_time": datetime.now().isoformat(),
        "date_range": {
            "start": start_date.isoformat(),
            "end": end_date.isoformat(),
        },
        "output_file": output_filename,

        # ── Category data from API ──
        "categories_raw": {},

        # ── Filtered articles ──
        "filtered_articles_by_category": {},

        # ── Final ordering (chronological) ──
        "final_article_order": [],
    }

    # Raw category data: all articles available per category
    for cat_name, data_id in CATEGORY_DATA_IDS.items():
        items = page_data.get(data_id, [])
        cat_info = {
            "data_id": data_id,
            "total_items_available": len(items),
            "latest_articles": [],
        }
        for item in items[:5]:
            if isinstance(item, dict):
                title_info = item.get("title", {})
                extra_info = item.get("extra", {})
                if isinstance(title_info, dict):
                    cat_info["latest_articles"].append({
                        "title": title_info.get("text", ""),
                        "date": extra_info.get("text", "") if isinstance(extra_info, dict) else "",
                        "item_id": item.get("itemId", ""),
                    })
        report["categories_raw"][cat_name] = cat_info

    # Filtered articles per category
    for cat_name, articles in articles_by_category.items():
        filtered = []
        for art in articles:
            filtered.append({
                "title": art.get("title", ""),
                "date": art.get("date_str", ""),
                "date_parsed": art["date"].isoformat() if art.get("date") else None,
                "article_id": art.get("id", ""),
                "footnote": art.get("footnote", ""),
                "body_paragraph_count": len(art.get("body_paragraphs", [])),
                "title_lines": art.get("title_lines", []),
                "category": cat_name,
            })
        report["filtered_articles_by_category"][cat_name] = {
            "count": len(filtered),
            "articles": filtered,
        }

    # Final ordering: all articles sorted by date (matching document output)
    all_articles = []
    for cat_name, articles in articles_by_category.items():
        for art in articles:
            all_articles.append({
                "title": art.get("title", ""),
                "date": art["date"].isoformat() if art.get("date") else None,
                "category": cat_name,
                "article_id": art.get("id", ""),
            })
    all_articles.sort(key=lambda x: x.get("date") or "")
    report["final_article_order"] = all_articles
    report["total_articles_in_output"] = len(all_articles)

    return report


def main():
    # Load config
    config_path = sys.argv[1] if len(sys.argv) > 1 else "config.yaml"
    print(f"Loading config from: {config_path}")
    config = load_config(config_path)

    # Parse date range
    start_date = parse_date(config["date_range"]["start"])
    end_date = parse_date(config["date_range"]["end"])
    print(f"Date range: {start_date} to {end_date}")

    # Determine output filename
    output_filename = config.get("output_filename", "").strip()
    if not output_filename:
        output_filename = (
            f"学习参考资料_{start_date.month}月{start_date.day}日"
            f"-{end_date.month}月{end_date.day}日.docx"
        )
    elif not output_filename.endswith(".docx"):
        output_filename += ".docx"
    print(f"Output file: {output_filename}")

    # Get enabled categories
    categories = config.get("categories", {})
    enabled_cats = {k: v for k, v in categories.items() if v}
    print(f"Enabled categories: {list(enabled_cats.keys())}")

    request_delay = config.get("request_delay", 0.5)

    # ── Step 1: Scrape articles ──
    print("\n" + "=" * 60)
    print("STEP 1: Scraping articles from xuexi.cn")
    print("=" * 60)

    articles_by_category = scrape_all_articles(
        categories=enabled_cats,
        start_date=start_date,
        end_date=end_date,
        request_delay=request_delay,
    )

    # Summary
    total = sum(len(arts) for arts in articles_by_category.values())
    print(f"\nTotal articles collected: {total}")
    for cat, arts in articles_by_category.items():
        if arts:
            print(f"  {cat}: {len(arts)} articles")

    if total == 0:
        print("\nNo articles found in the given date range. Exiting.")
        return

    # ── Step 2: Generate run report ──
    print("\n" + "=" * 60)
    print("STEP 2: Generating run report")
    print("=" * 60)

    # Fetch page_data again for the report (or we could cache it from scraper)
    print("Fetching page data for report...")
    page_data = fetch_page_data()

    report = generate_run_report(
        page_data=page_data,
        articles_by_category=articles_by_category,
        start_date=start_date,
        end_date=end_date,
        output_filename=output_filename,
    )

    # Save report to storage folder
    os.makedirs("storage", exist_ok=True)
    report_filename = (
        f"storage/run_report_{start_date.isoformat()}_{end_date.isoformat()}"
        f"_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
    )
    with open(report_filename, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print(f"Run report saved to: {report_filename}")

    # Print ordering summary
    print("\n--- Final Article Order (chronological) ---")
    for i, art in enumerate(report["final_article_order"], 1):
        print(f"  {i}. [{art['date']}] [{art['category']}] {art['title'][:50]}")

    # ── Step 3: Generate Word document ──
    print("\n" + "=" * 60)
    print("STEP 3: Generating Word document")
    print("=" * 60)

    generate_document(
        articles_by_category=articles_by_category,
        start_date=start_date,
        end_date=end_date,
        output_path=output_filename,
    )

    print("\n" + "=" * 60)
    print("DONE!")
    print(f"Output: {output_filename}")
    print(f"Report: {report_filename}")
    print("=" * 60)
    print("\nNote: Open the document in Word and press Ctrl+A, then F9")
    print("to update the page numbers in the table of contents.")


if __name__ == "__main__":
    main()
