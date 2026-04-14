"""
Scraper module: fetch article lists and details from xuexi.cn
"""
import re
import json
import time
import requests
from datetime import datetime, date
from typing import Optional
from bs4 import BeautifulSoup

# Category name -> dataId mapping (from 第一议题 page)
CATEGORY_DATA_IDS = {
    "重要活动": "e7f6d094e",
    "重要会议": "ebaba4de4",
    "重要讲话": "bb50028f2",
    "重要文章": "09500d720",
    "出国访问": "032726f81",
    "指示批示": "892fa4328",
    "函电贺词": "2f909f64e",
    "命令": "181d0427e",
}

ALL_CATEGORY_NAMES = list(CATEGORY_DATA_IDS.keys()) + ["头条新闻"]

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/javascript, */*; q=0.01",
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
    "Referer": "https://www.xuexi.cn/",
}

PAGE_DATA_URL = "https://www.xuexi.cn/lgdata/e55ff0028ab0406e948cb0be9a8cae28.json"
HEADLINE_NEWS_URL = "https://www.xuexi.cn/lgdata/1crqb964p71.json"
ARTICLE_DETAIL_URL = "https://boot-source.xuexi.cn/data/app/{article_id}.js?callback=callback"

# Regex to match reporter credits at the end of text, e.g. （记者梅常伟）
RE_REPORTER = re.compile(r"[（\(]\s*记者[^）\)]{1,30}[）\)]\s*$")


def normalize_quotes(text: str) -> str:
    """Replace half-width ASCII quotes with full-width Chinese quotes."""
    result = []
    open_dq = True
    open_sq = True
    for ch in text:
        if ch == '"':
            result.append("\u201c" if open_dq else "\u201d")
            open_dq = not open_dq
        elif ch == "'":
            result.append("\u2018" if open_sq else "\u2019")
            open_sq = not open_sq
        else:
            result.append(ch)
    return "".join(result)


def fetch_page_data() -> dict:
    """Fetch the main page data JSON containing all category articles."""
    resp = requests.get(PAGE_DATA_URL, headers=HEADERS, timeout=15)
    resp.raise_for_status()
    data = resp.json()
    return data.get("pageData", {})


def parse_article_date(date_str: str) -> Optional[date]:
    """Parse date string like '2026-01-20 15:30:00' to date object."""
    try:
        return datetime.strptime(date_str.strip(), "%Y-%m-%d %H:%M:%S").date()
    except (ValueError, AttributeError):
        return None


def get_articles_for_category(
    page_data: dict,
    category_name: str,
    start_date: date,
    end_date: date,
) -> list[dict]:
    """
    Get articles for a specific category within the date range.
    Returns list of dicts: {id, title, link, date_str, date}
    """
    data_id = CATEGORY_DATA_IDS.get(category_name)
    if not data_id:
        print(f"  [WARN] Unknown category: {category_name}")
        return []

    items = page_data.get(data_id, [])
    if not items:
        print(f"  [WARN] No items found for category {category_name} (dataId={data_id})")
        return []

    articles = []
    for item in items:
        if not isinstance(item, dict):
            continue

        title_info = item.get("title", {})
        extra_info = item.get("extra", {})

        if not isinstance(title_info, dict):
            continue

        title = normalize_quotes(title_info.get("text", "").strip())
        link = title_info.get("link", "")
        date_str = extra_info.get("text", "") if isinstance(extra_info, dict) else ""
        article_id = item.get("itemId", "")

        if not title or not article_id:
            continue

        article_date = parse_article_date(date_str)
        if article_date is None:
            continue

        if start_date <= article_date <= end_date:
            articles.append({
                "id": article_id,
                "title": title,
                "link": link,
                "date_str": date_str,
                "date": article_date,
            })

    # Sort by date ascending
    articles.sort(key=lambda a: a["date"])
    return articles


def fetch_headline_news(start_date: date, end_date: date) -> list[dict]:
    """
    Fetch articles from 头条新闻 (headline news) channel within the date range.
    This channel uses a flat JSON array format different from the main page data.
    """
    try:
        resp = requests.get(HEADLINE_NEWS_URL, headers=HEADERS, timeout=30)
        resp.raise_for_status()
        items = resp.json()
    except Exception as e:
        print(f"  [ERROR] Failed to fetch headline news: {e}")
        return []

    articles = []
    for item in items:
        if not isinstance(item, dict):
            continue

        title = normalize_quotes(item.get("title", "").strip())
        article_id = str(item.get("itemId", ""))
        date_str = item.get("publishTime", "")
        link = item.get("url", "")

        if not title or not article_id:
            continue

        article_date = parse_article_date(date_str)
        if article_date is None:
            continue

        if start_date <= article_date <= end_date:
            articles.append({
                "id": article_id,
                "title": title,
                "link": link,
                "date_str": date_str,
                "date": article_date,
            })

    articles.sort(key=lambda a: a["date"])
    return articles


def fetch_article_detail(article_id: str) -> Optional[dict]:
    """
    Fetch article detail via JSONP API.
    Returns dict with keys: title, content, publish_time, source, orig_source, etc.
    """
    url = ARTICLE_DETAIL_URL.format(article_id=article_id)
    try:
        resp = requests.get(url, headers=HEADERS, timeout=15)
        resp.raise_for_status()
        text = resp.text

        # Strip JSONP callback wrapper
        match = re.search(r"callback\((.*)\)", text, re.DOTALL)
        if not match:
            print(f"  [WARN] Failed to parse JSONP for article {article_id}")
            return None

        data = json.loads(match.group(1))
        return data
    except Exception as e:
        print(f"  [ERROR] Failed to fetch article {article_id}: {e}")
        return None


def extract_source_footnote(content_html: str) -> str:
    """
    Extract the source/footnote text from article HTML content.
    Typically looks like '新华社北京1月20日电' at the start of the first paragraph.
    """
    if not content_html:
        return ""

    soup = BeautifulSoup(content_html, "lxml")

    # Find all <p> tags
    for p in soup.find_all("p"):
        text = p.get_text(strip=True)
        if not text:
            continue

        # Skip title-like paragraphs (centered, bold-only)
        strong_tags = p.find_all("strong")
        if strong_tags and all(
            child.name == "strong" or (isinstance(child, str) and not child.strip())
            for child in p.children
        ):
            continue

        # Try to extract source pattern like "新华社北京1月20日电"
        # Common patterns:
        # - 新华社北京X月X日电
        # - 新华社XXX月X日电  (with city name)
        # - 人民日报北京X月X日电
        pattern = r"((?:新华社|人民日报|光明日报|中新社|中央广播电视总台).{0,10}?\d{1,2}月\d{1,2}日电)"
        match = re.search(pattern, text)
        if match:
            return normalize_quotes(match.group(1))

        # Also try: "《人民日报》（XXXX年XX月XX日 XX版）"
        pattern2 = r"(《.+?》（\d{4}年\d{1,2}月\d{1,2}日.+?）)"
        match2 = re.search(pattern2, text)
        if match2:
            return normalize_quotes(match2.group(1))

        # If no pattern matched but this is the first real content paragraph
        break

    return ""


def extract_article_text_paragraphs(content_html: str) -> list[str]:
    """
    Extract plain text paragraphs from article HTML content.
    Skips title/subtitle paragraphs (which are typically centered and bold).
    Returns list of paragraph strings.
    """
    if not content_html:
        return []

    soup = BeautifulSoup(content_html, "lxml")
    paragraphs = []

    for p in soup.find_all("p"):
        text = p.get_text(strip=False)
        # Clean up whitespace but preserve meaningful content
        text = re.sub(r"\s+", " ", text).strip()
        if text:
            paragraphs.append(normalize_quotes(text))

    return paragraphs


def extract_article_titles(content_html: str) -> list[str]:
    """
    Extract title lines from article HTML.
    Title paragraphs are typically centered and contain only <strong> tags.
    Returns list of title lines (may be multiple for multi-line titles).
    """
    if not content_html:
        return []

    soup = BeautifulSoup(content_html, "lxml")
    title_lines = []

    for p in soup.find_all("p"):
        # Check if this paragraph is centered (has text_align-center class)
        classes = p.get("class", [])
        is_centered = any("center" in c.lower() for c in classes)

        if not is_centered:
            # Stop collecting titles once we hit a non-centered paragraph
            if title_lines:
                break
            continue

        # Check if it contains only strong/bold content
        text = p.get_text(strip=True)
        if text:
            title_lines.append(normalize_quotes(text))

    return title_lines


def _parse_segments(element) -> list[dict]:
    """
    Walk an element's children and return a list of text segments,
    each with {"text": str, "bold": bool}.
    """
    from bs4 import NavigableString

    segments = []
    for child in element.children:
        if isinstance(child, NavigableString):
            t = normalize_quotes(re.sub(r"\s+", " ", str(child)))
            if t:
                segments.append({"text": t, "bold": False})
        elif child.name in ("strong", "b"):
            t = normalize_quotes(re.sub(r"\s+", " ", child.get_text()))
            if t:
                segments.append({"text": t, "bold": True})
        else:
            # Recurse into other inline elements (span, a, etc.)
            # and inherit bold if the parent is <strong>/<b>
            segments.extend(_parse_segments(child))

    return segments


def _merge_segments(segments: list[dict]) -> list[dict]:
    """Merge consecutive segments with the same bold flag."""
    if not segments:
        return []
    merged = [dict(segments[0])]
    for seg in segments[1:]:
        if seg["bold"] == merged[-1]["bold"]:
            merged[-1]["text"] += seg["text"]
        else:
            merged.append(dict(seg))
    # Strip leading/trailing whitespace on the overall text
    if merged:
        merged[0]["text"] = merged[0]["text"].lstrip()
        merged[-1]["text"] = merged[-1]["text"].rstrip()
    return [s for s in merged if s["text"].strip()]


def extract_body_paragraphs(content_html: str, source_footnote: str = "") -> list[list[dict]]:
    """
    Extract body paragraphs (non-title, non-image) from article HTML.
    Strips the source/footnote text from the beginning of the first body paragraph.

    Returns list of paragraphs, where each paragraph is a list of segments:
        [{"text": str, "bold": bool}, ...]
    A plain paragraph has a single segment with bold=False.
    """
    if not content_html:
        return []

    soup = BeautifulSoup(content_html, "lxml")
    body_paragraphs = []
    found_body = False

    for p in soup.find_all("p"):
        classes = p.get("class", [])
        is_centered = any("center" in c.lower() for c in classes)

        text = p.get_text(strip=False)
        text = re.sub(r"\s+", " ", text).strip()

        if not text:
            continue

        if is_centered and not found_body:
            continue

        found_body = True

        segments = _merge_segments(_parse_segments(p))
        if not segments:
            continue

        # Strip the source/footnote text from the first body paragraph
        if not body_paragraphs and source_footnote:
            first_text = segments[0]["text"]
            if first_text.startswith(source_footnote):
                segments[0]["text"] = first_text[len(source_footnote):].lstrip()
                if not segments[0]["text"]:
                    segments.pop(0)
                if not segments:
                    continue

        body_paragraphs.append(segments)

    # Strip reporter credits from the last paragraph, e.g. （记者梅常伟）
    if body_paragraphs:
        last_seg = body_paragraphs[-1][-1]
        cleaned = RE_REPORTER.sub("", last_seg["text"]).rstrip()
        if cleaned:
            last_seg["text"] = cleaned
        else:
            body_paragraphs[-1].pop()
            if not body_paragraphs[-1]:
                body_paragraphs.pop()

    return body_paragraphs


def scrape_all_articles(
    categories: dict[str, bool],
    start_date: date,
    end_date: date,
    request_delay: float = 0.5,
) -> dict[str, list[dict]]:
    """
    Main scraping function. Fetches articles for all enabled categories.

    Returns: {category_name: [article_dict, ...]}
    Each article_dict contains:
        - id, title, link, date_str, date (from list)
        - detail: full article detail dict (from API)
        - footnote: extracted footnote source text
        - title_lines: list of title lines
        - body_paragraphs: list of body paragraph texts
    """
    print("Fetching category page data...")
    page_data = fetch_page_data()
    print(f"  Got {len(page_data)} data sections")

    result = {}

    for category_name, enabled in categories.items():
        if not enabled:
            continue

        print(f"\nProcessing category: {category_name}")

        if category_name == "头条新闻":
            articles = fetch_headline_news(start_date, end_date)
        else:
            articles = get_articles_for_category(
                page_data, category_name, start_date, end_date
            )
        print(f"  Found {len(articles)} articles in date range")

        for i, article in enumerate(articles):
            print(f"  [{i+1}/{len(articles)}] Fetching: {article['title'][:40]}...")
            detail = fetch_article_detail(article["id"])

            if detail:
                content = detail.get("content", "")
                article["detail"] = detail
                article["footnote"] = extract_source_footnote(content)
                article["title_lines"] = extract_article_titles(content)
                article["body_paragraphs"] = extract_body_paragraphs(
                    content, source_footnote=article["footnote"]
                )

                # Use the detailed title if available, fallback to list title
                if not article["title_lines"]:
                    article["title_lines"] = [normalize_quotes(article["title"])]

                print(f"    Footnote: {article['footnote'] or '(none)'}")
                print(f"    Body paragraphs: {len(article['body_paragraphs'])}")
            else:
                article["detail"] = None
                article["footnote"] = ""
                article["title_lines"] = [normalize_quotes(article["title"])]
                article["body_paragraphs"] = []

            if request_delay > 0:
                time.sleep(request_delay)

        result[category_name] = articles

    return result
