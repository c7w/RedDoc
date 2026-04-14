"""
RedDoc Web Application
Flask backend providing APIs for article selection, configuration, and document generation.
"""
import json
import os
import time
from datetime import date, datetime
from pathlib import Path

from flask import Flask, jsonify, request, send_file

from scraper import (
    fetch_page_data,
    get_articles_for_category,
    fetch_headline_news,
    fetch_article_detail,
    extract_source_footnote,
    extract_article_titles,
    extract_body_paragraphs,
    normalize_quotes,
    CATEGORY_DATA_IDS,
    ALL_CATEGORY_NAMES,
)
from docgen import generate_document

app = Flask(__name__)

CONFIG_PATH = Path(__file__).parent / "web_config.json"
OUTPUT_DIR = Path(__file__).parent / "output"
OUTPUT_DIR.mkdir(exist_ok=True)

DEFAULT_CONFIG = {
    "period_number": "",
    "total_period": "",
    "reviewer": "徐特威",
    "editors": "林萍 徐铭拥",
    "website": "www.dangjian.tsinghua.edu.cn",
    "phone": "010-62772161",
}


def _load_config() -> dict:
    if CONFIG_PATH.exists():
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    return dict(DEFAULT_CONFIG)


def _save_config(cfg: dict):
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


# ─── Pages ───────────────────────────────────────────

@app.route("/")
def index():
    return send_file("templates/index.html")


# ─── API: Fetch articles ─────────────────────────────

@app.route("/api/fetch-articles")
def api_fetch_articles():
    """
    Fetch articles from all categories within the given date range.
    Query params: start_date, end_date (YYYY-MM-DD)
    """
    start_str = request.args.get("start_date", "")
    end_str = request.args.get("end_date", "")

    if not start_str or not end_str:
        return jsonify({"error": "start_date and end_date are required"}), 400

    try:
        start_date = date.fromisoformat(start_str)
        end_date = date.fromisoformat(end_str)
    except ValueError:
        return jsonify({"error": "Invalid date format, use YYYY-MM-DD"}), 400

    page_data = fetch_page_data()

    result = {}

    for cat_name in ALL_CATEGORY_NAMES:
        if cat_name == "头条新闻":
            articles = fetch_headline_news(start_date, end_date)
        else:
            articles = get_articles_for_category(
                page_data, cat_name, start_date, end_date
            )

        result[cat_name] = [
            {
                "id": a["id"],
                "title": a["title"],
                "date": a["date"].isoformat(),
                "date_str": a["date_str"],
                "link": a.get("link", ""),
                "category": cat_name,
            }
            for a in articles
        ]

    return jsonify(result)


# ─── API: Configuration ──────────────────────────────

@app.route("/api/config", methods=["GET"])
def api_get_config():
    return jsonify(_load_config())


@app.route("/api/config", methods=["POST"])
def api_save_config():
    cfg = request.get_json(force=True)
    _save_config(cfg)
    return jsonify({"ok": True})


# ─── API: Generate document ──────────────────────────

@app.route("/api/generate", methods=["POST"])
def api_generate():
    """
    Generate the Word document.
    Body JSON: {
        articles: [{id, title, category, date, ...}, ...],
        start_date: "YYYY-MM-DD",
        end_date: "YYYY-MM-DD",
        config: {reviewer, editors, website, phone}
    }
    """
    payload = request.get_json(force=True)
    articles_input = payload.get("articles", [])
    start_str = payload.get("start_date", "")
    end_str = payload.get("end_date", "")
    config = payload.get("config", {})

    if not articles_input:
        return jsonify({"error": "No articles selected"}), 400
    if not start_str or not end_str:
        return jsonify({"error": "start_date and end_date are required"}), 400

    try:
        start_date = date.fromisoformat(start_str)
        end_date = date.fromisoformat(end_str)
    except ValueError:
        return jsonify({"error": "Invalid date format"}), 400

    # Save config for next time
    if config:
        _save_config(config)

    # Fetch full article details for each selected article
    enriched = []
    for i, art_input in enumerate(articles_input):
        article_id = art_input["id"]
        print(f"  [{i+1}/{len(articles_input)}] Fetching detail: {art_input['title'][:40]}...")

        detail = fetch_article_detail(article_id)
        art = {
            "id": article_id,
            "title": normalize_quotes(art_input["title"]),
            "date": date.fromisoformat(art_input["date"]),
            "date_str": art_input.get("date_str", ""),
            "link": art_input.get("link", ""),
            "category": art_input.get("category", ""),
        }

        if detail:
            content = detail.get("content", "")
            art["detail"] = detail
            art["footnote"] = extract_source_footnote(content)
            art["title_lines"] = extract_article_titles(content)
            art["body_paragraphs"] = extract_body_paragraphs(
                content, source_footnote=art["footnote"]
            )
            if not art["title_lines"]:
                art["title_lines"] = [art["title"]]
        else:
            art["detail"] = None
            art["footnote"] = ""
            art["title_lines"] = [art["title"]]
            art["body_paragraphs"] = []

        enriched.append(art)
        time.sleep(0.3)

    # Build articles_by_category dict in the order provided by user
    # We use a single pseudo-category to preserve the user's ordering
    articles_by_category = {"_ordered": enriched}

    # Generate output filename
    period_num = config.get("period_number", "")
    total_per = config.get("total_period", "")
    if period_num and total_per:
        output_filename = (
            f"第一议题学习参考资料（{start_date.year}年第{period_num}期"
            f"+总第{total_per}期）.docx"
        )
    else:
        output_filename = (
            f"学习参考资料_{start_date.month}月{start_date.day}日"
            f"-{end_date.month}月{end_date.day}日.docx"
        )
    output_path = str(OUTPUT_DIR / output_filename)

    generate_document(
        articles_by_category=articles_by_category,
        start_date=start_date,
        end_date=end_date,
        output_path=output_path,
        preserve_order=True,
        last_page_config=config,
        period_number=period_num,
        total_period=total_per,
    )

    return jsonify({
        "ok": True,
        "filename": output_filename,
        "download_url": f"/download/{output_filename}",
        "article_count": len(enriched),
    })


@app.route("/download/<path:filename>")
def download_file(filename):
    filepath = OUTPUT_DIR / filename
    if not filepath.exists():
        return jsonify({"error": "File not found"}), 404
    return send_file(str(filepath), as_attachment=True)


if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=30002)
