"""
ScaleX Market Intelligence — Signal Fetcher v4 (ACCUMULATING DATABASE)

NEW in v4 (per reviewer feedback):
- Signals now ACCUMULATE — old signals are KEPT, only NEW ones are ADDED
- The Excel becomes a growing database, never overwritten
- Delta monitoring ensures no duplicates
- Each signal keeps its FirstSeenDate so you know when it entered the database
- Old signals can be archived after X days (configurable)

This is the "maintain a database, only add the delta" approach.

Install:
python -m pip install feedparser openpyxl requests beautifulsoup4 lxml

Run:
python fetch_signals_v4.py
"""

import feedparser
import json
import requests
import openpyxl
import os
import time
from datetime import datetime, timedelta
from urllib.parse import urljoin
from bs4 import BeautifulSoup

# ============================================================
# CONFIGURATION
# ============================================================

GROQ_API_KEY = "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"
EXCEL_PATH = r"C:\Users\jayti.gokharu\Downloads\HealthCare.xlsx"
DOMAIN = "Healthcare"

SOURCES_FILE = "sources.json"
HISTORY_FILE = "fetched_history.json"
LINKEDIN_FILE = "linkedin_posts.txt"

MAX_PER_SOURCE = 5

# NEW v4: How many signals to keep total, and archive settings
MAX_TOTAL_SIGNALS = 100   # Keep up to 100 signals in the database
ARCHIVE_AFTER_DAYS = 90   # Signals older than 90 days get archived (not deleted)
SHOW_TOP_IN_APP = 30      # Show top 30 by trend score in the app JSON

# ============================================================
# DEFAULT SOURCES
# ============================================================

DEFAULT_SOURCES = {
    "level1_open_discovery": {
        "enabled": True,
        "topics": ["AI automation healthcare", "FHIR interoperability", "healthcare revenue cycle"]
    },
    "level2_website_sections": [
        {"url": "https://www.healthcareitnews.com/rss.xml", "source": "Healthcare IT News", "type": "rss"},
        {"url": "https://www.beckershospitalreview.com/feed", "source": "Becker's Healthcare", "type": "rss"},
        {"url": "https://medcitynews.com/feed/", "source": "MedCity News", "type": "rss"}
    ],
    "level3_specific_urls": [
        {"url": "https://www2.deloitte.com/us/en/insights/industry/health-care.html", "source": "Deloitte Healthcare", "type": "webpage"},
        {"url": "https://www.himssconference.com/education/session-catalog", "source": "HIMSS 2026", "type": "event"}
    ],
    "linkedin_influencers": []
}


def load_sources():
    if os.path.exists(SOURCES_FILE):
        try:
            with open(SOURCES_FILE, "r", encoding="utf-8") as f:
                print(f"  Loaded sources from {SOURCES_FILE} (website-configured)")
                return json.load(f)
        except Exception as e:
            print(f"  Error reading {SOURCES_FILE}: {e}, using defaults")
    else:
        with open(SOURCES_FILE, "w", encoding="utf-8") as f:
            json.dump(DEFAULT_SOURCES, f, indent=2)
        print(f"  Created {SOURCES_FILE} with defaults")
    return DEFAULT_SOURCES


def load_history():
    if os.path.exists(HISTORY_FILE):
        try:
            with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                return set(json.load(f))
        except:
            return set()
    return set()


def save_history(urls):
    with open(HISTORY_FILE, "w", encoding="utf-8") as f:
        json.dump(list(urls), f, indent=2)


# ============================================================
# NEW v4: LOAD EXISTING SIGNALS FROM EXCEL (the database)
# ============================================================

def load_existing_signals():
    """Read all signals already in the Excel so we don't lose them"""
    if not os.path.exists(EXCEL_PATH):
        return []
    try:
        wb = openpyxl.load_workbook(EXCEL_PATH)
        if "HealthcareMarketSignals" not in wb.sheetnames:
            return []
        ws = wb["HealthcareMarketSignals"]
        headers = [cell.value for cell in ws[1]]
        existing = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if any(cell for cell in row):
                signal = dict(zip(headers, row))
                if signal.get("Title"):
                    existing.append(signal)
        print(f"  Loaded {len(existing)} existing signals from database")
        return existing
    except Exception as e:
        print(f"  Could not load existing signals: {e}")
        return []


# ============================================================
# GROQ AI
# ============================================================

def call_groq(prompt, max_tokens=700):
    try:
        response = requests.post(
            "https://api.groq.com/openai/v1/chat/completions",
            headers={"Authorization": f"Bearer {GROQ_API_KEY}", "Content-Type": "application/json"},
            json={"model": "llama-3.3-70b-versatile", "max_tokens": max_tokens,
                  "messages": [{"role": "user", "content": prompt}]},
            timeout=30
        )
        return response.json()["choices"][0]["message"]["content"].strip()
    except Exception as e:
        print(f"    Groq API error: {e}")
        return None


def summarize_to_signal(title, content, source, source_url, author, content_type="article"):
    prompt = f"""
You are a healthcare IT market intelligence analyst.
Summarize this {content_type} into a structured market signal for IT services sales teams.

Title: {title}
Source: {source}
Author: {author}
URL: {source_url}
Content: {content[:2000]}
Today's date: {datetime.now().strftime('%Y-%m-%d')}

Return ONLY this exact JSON object — no preamble, no markdown:
{{
    "Title": "sharp specific signal title max 8 words",
    "Source": "{source}",
    "Summary": "2 sentences — what is happening and why it matters for IT",
    "PublishedDate": "{datetime.now().strftime('%Y-%m-%d')}",
    "Category": "pick ONE: AI Automation | Interoperability | Cloud Migration | Analytics | Claims Automation | Customer Experience | Security | Generative AI | Revenue Cycle | Workflow Automation",
    "BuyerPersona": "2-3 specific job titles e.g. CIO VP Operations CMIO",
    "WhyNow": "1 sentence citing a specific regulation deadline statistic or named event",
    "TrendScore": 85,
    "WhyThisSignal": "1 sentence explaining how this signal was derived from the source"
}}

Rules:
- TrendScore: 90-100 if regulatory mandate, 80-89 if strong trend, 70-79 if emerging
- WhyNow must cite a specific rule number, dollar amount, percentage, or named event
- Never use: cutting-edge, transformative, game-changing
- Return ONLY the JSON object
"""
    result = call_groq(prompt)
    if not result:
        return None
    try:
        clean = result.replace("```json", "").replace("```", "").strip()
        start, end = clean.find("{"), clean.rfind("}") + 1
        if start >= 0 and end > start:
            signal = json.loads(clean[start:end])
            signal["SourceURL"] = source_url
            signal["Author"] = author
            signal["SourceArticles"] = title
            signal["InputLevel"] = ""
            # NEW v4: track when this signal first entered the database
            signal["FirstSeenDate"] = datetime.now().strftime('%Y-%m-%d')
            return signal
    except Exception as e:
        print(f"    JSON parse error: {e}")
    return None


# ============================================================
# FETCHERS (Level 1, 2, 3, LinkedIn) — same as v3
# ============================================================

def fetch_level1_open(sources, history):
    signals, new_urls = [], set()
    config = sources.get("level1_open_discovery", {})
    if not config.get("enabled", False):
        print("\nLEVEL 1 (Open Discovery): disabled")
        return signals, new_urls
    print("\nLEVEL 1 — OPEN DISCOVERY...")
    for topic in config.get("topics", []):
        print(f"  -> Topic: {topic}")
        prompt = f"""
You are a healthcare IT market analyst. Generate 2 current market signals about: {topic}
Return ONLY a JSON array of 2 objects with:
{{ "Title", "Source": "AI Market Analysis", "Summary", "PublishedDate": "{datetime.now().strftime('%Y-%m-%d')}",
"Category", "BuyerPersona", "WhyNow", "TrendScore": 82,
"WhyThisSignal": "AI-generated trend on topic: {topic}" }}
Return ONLY the JSON array.
"""
        result = call_groq(prompt, max_tokens=1000)
        if result:
            try:
                clean = result.replace("```json", "").replace("```", "").strip()
                s, e = clean.find("["), clean.rfind("]") + 1
                if s >= 0:
                    for sig in json.loads(clean[s:e]):
                        sig.update({"SourceURL": "", "Author": "AI Market Analysis",
                                    "SourceArticles": f"AI discovery: {topic}",
                                    "InputLevel": "Level 1 - Open Discovery",
                                    "FirstSeenDate": datetime.now().strftime('%Y-%m-%d')})
                        signals.append(sig)
                    print(f"    OK: signals added")
            except Exception as e:
                print(f"    Parse error: {e}")
        time.sleep(1)
    return signals, new_urls


def fetch_level2_websites(sources, history):
    signals, new_urls = [], set()
    site_list = sources.get("level2_website_sections", [])
    if not site_list:
        print("\nLEVEL 2 (Website Sections): none configured")
        return signals, new_urls
    print("\nLEVEL 2 — WEBSITE SECTIONS...")
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
    for src in site_list:
        print(f"  -> {src['source']}")
        try:
            if src.get("type") == "rss":
                feed = feedparser.parse(src["url"])
                count = 0
                for entry in feed.entries[:MAX_PER_SOURCE]:
                    title = entry.get("title", "")
                    article_url = entry.get("link", src["url"])
                    if article_url in history or len(title) < 10:
                        continue
                    content = BeautifulSoup(entry.get("summary", title), "html.parser").get_text(separator=" ", strip=True)
                    signal = summarize_to_signal(title, content, src["source"], article_url,
                                                 entry.get("author", src["source"]), "blog article")
                    if signal:
                        signal["InputLevel"] = "Level 2 - Website Section"
                        signals.append(signal)
                        new_urls.add(article_url)
                        count += 1
                        print(f"    OK: {signal['Title']} ({signal['TrendScore']})")
                    time.sleep(1)
                print(f"  Done: {count} new")
        except Exception as e:
            print(f"  Failed {src['source']}: {e}")
    return signals, new_urls


def fetch_level3_specific(sources, history):
    signals, new_urls = [], set()
    url_list = sources.get("level3_specific_urls", [])
    if not url_list:
        print("\nLEVEL 3 (Specific URLs): none configured")
        return signals, new_urls
    print("\nLEVEL 3 — SPECIFIC URLS...")
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
    for src in url_list:
        print(f"  -> {src['source']}")
        if src["url"] in history and src.get("type") == "event":
            print(f"    (skip - already processed)")
            continue
        try:
            resp = requests.get(src["url"], headers=headers, timeout=15)
            soup = BeautifulSoup(resp.text, "html.parser")
            if src.get("type") == "event":
                sessions = [t.get_text(strip=True) for t in soup.find_all(["h2","h3","h4","li"], limit=30)
                            if 15 < len(t.get_text(strip=True)) < 200]
                if sessions:
                    prompt = f"""
Session titles from {src['source']} ({src['url']}):
{chr(10).join(sessions[:20])}
Generate 4 market signals. Return ONLY a JSON array of 4 objects with:
{{ "Title", "Source": "{src['source']}", "Summary", "PublishedDate": "{datetime.now().strftime('%Y-%m-%d')}",
"Category", "BuyerPersona", "WhyNow", "TrendScore": 88,
"WhyThisSignal": "Derived from {src['source']} sessions" }}
Return ONLY the JSON array.
"""
                    result = call_groq(prompt, max_tokens=1500)
                    if result:
                        clean = result.replace("```json","").replace("```","").strip()
                        s, e = clean.find("["), clean.rfind("]")+1
                        if s >= 0:
                            for sig in json.loads(clean[s:e]):
                                sig.update({"SourceURL": src["url"], "Author": src["source"],
                                            "SourceArticles": f"{src['source']} agenda",
                                            "InputLevel": "Level 3 - Specific URL (Event)",
                                            "FirstSeenDate": datetime.now().strftime('%Y-%m-%d')})
                                signals.append(sig)
                            new_urls.add(src["url"])
                            print(f"    OK: signals from event")
            else:
                count = 0
                for tag in soup.find_all(["h2","h3","h4"], limit=15):
                    text = tag.get_text(strip=True)
                    if len(text) < 20:
                        continue
                    link = tag.find("a") or (tag.parent.find("a") if tag.parent else None)
                    article_url = link.get("href") if link else src["url"]
                    if article_url and article_url.startswith("/"):
                        article_url = urljoin(src["url"], article_url)
                    if article_url in history:
                        continue
                    content = tag.parent.get_text(separator=" ", strip=True)[:500] if tag.parent else text
                    signal = summarize_to_signal(text, content, src["source"], article_url, src["source"], "report")
                    if signal:
                        signal["InputLevel"] = "Level 3 - Specific URL"
                        signals.append(signal)
                        new_urls.add(article_url)
                        count += 1
                        print(f"    OK: {signal['Title']} ({signal['TrendScore']})")
                    if count >= MAX_PER_SOURCE:
                        break
                    time.sleep(1)
                print(f"  Done: {count} new")
        except Exception as e:
            print(f"  Failed {src['source']}: {e}")
    return signals, new_urls


def fetch_linkedin(sources, history):
    signals = []
    print("\nLINKEDIN PROCESSING...")
    if os.path.exists(LINKEDIN_FILE):
        with open(LINKEDIN_FILE, "r", encoding="utf-8") as f:
            content = f.read()
        blocks = [b.strip() for b in content.split("---") if len(b.strip()) > 50 and not b.strip().startswith("#")]
        print(f"  Found {len(blocks)} manual posts")
        for i, block in enumerate(blocks[:5]):
            # NEW: extract URL if the block starts with "URL:"
            post_url = "https://www.linkedin.com"
            post_text = block
            lines = block.split("\n", 1)
            if lines[0].strip().lower().startswith("url:"):
                post_url = lines[0].split(":", 1)[1].strip()
                post_text = lines[1].strip() if len(lines) > 1 else ""
            
            signal = summarize_to_signal(f"LinkedIn Insight {i+1}", post_text, "LinkedIn",
                                         post_url, "LinkedIn Influencer", "LinkedIn post")
            if signal:
                signal["Source"] = "LinkedIn"
                signal["InputLevel"] = "LinkedIn - Manual"
                signal["SourceArticles"] = f"LinkedIn post: {post_text[:60]}..."
                signals.append(signal)
                print(f"    OK: {signal['Title']} ({signal['TrendScore']})")
            time.sleep(1)
    return signals


# ============================================================
# NEW v4: MERGE — combine existing + new, no duplicates, archive old
# ============================================================

def merge_signals(existing, new_signals):
    """
    Reviewer's approach: keep all existing signals, ADD only new ones.
    - Dedupe by Title (case-insensitive)
    - Archive signals older than ARCHIVE_AFTER_DAYS
    - Cap total at MAX_TOTAL_SIGNALS (keep highest trend scores)
    """
    print(f"\nMERGING: {len(existing)} existing + {len(new_signals)} new...")

    # Build a map of existing signals by title
    by_title = {}
    for sig in existing:
        title = (sig.get("Title") or "").lower().strip()
        if title:
            by_title[title] = sig

    # Add new signals (only if title not already present)
    added = 0
    for sig in new_signals:
        title = (sig.get("Title") or "").lower().strip()
        if title and title not in by_title:
            by_title[title] = sig
            added += 1

    print(f"  Added {added} genuinely new signals")
    print(f"  Skipped {len(new_signals) - added} duplicates (already in database)")

    merged = list(by_title.values())

    # Archive old signals (older than ARCHIVE_AFTER_DAYS)
    cutoff = datetime.now() - timedelta(days=ARCHIVE_AFTER_DAYS)
    active, archived = [], []
    for sig in merged:
        first_seen = sig.get("FirstSeenDate", "")
        try:
            seen_date = datetime.strptime(str(first_seen), '%Y-%m-%d')
            if seen_date < cutoff:
                archived.append(sig)
            else:
                active.append(sig)
        except:
            active.append(sig)  # if no date, keep it active

    if archived:
        print(f"  Archived {len(archived)} signals older than {ARCHIVE_AFTER_DAYS} days")
        save_archive(archived)

    # Sort by trend score, cap total
    active.sort(key=lambda x: x.get("TrendScore", 0), reverse=True)
    if len(active) > MAX_TOTAL_SIGNALS:
        overflow = active[MAX_TOTAL_SIGNALS:]
        save_archive(overflow)
        active = active[:MAX_TOTAL_SIGNALS]
        print(f"  Capped at {MAX_TOTAL_SIGNALS}, archived {len(overflow)} lower-score signals")

    print(f"  DATABASE NOW: {len(active)} active signals")
    return active


def save_archive(signals):
    """Save archived signals to a separate file (never deleted, just moved)"""
    archive_path = os.path.join(os.path.dirname(EXCEL_PATH), "signals_archive.json")
    existing_archive = []
    if os.path.exists(archive_path):
        try:
            with open(archive_path, "r", encoding="utf-8") as f:
                existing_archive = json.load(f)
        except:
            pass
    existing_archive.extend(signals)
    with open(archive_path, "w", encoding="utf-8") as f:
        json.dump(existing_archive, f, indent=2, default=str)


# ============================================================
# EXCEL WRITER
# ============================================================

def update_excel(signals):
    print(f"\nWRITING {len(signals)} signals to database...")
    try:
        wb = openpyxl.load_workbook(EXCEL_PATH)
    except FileNotFoundError:
        wb = openpyxl.Workbook()
        wb.active.title = "HealthcareMarketSignals"
    ws = wb["HealthcareMarketSignals"] if "HealthcareMarketSignals" in wb.sheetnames else wb.create_sheet("HealthcareMarketSignals")

    headers = ["Title", "Source", "Summary", "PublishedDate", "Category",
               "BuyerPersona", "WhyNow", "TrendScore",
               "SourceURL", "Author", "SourceArticles", "WhyThisSignal", "InputLevel", "FirstSeenDate"]
    for col, header in enumerate(headers, start=1):
        ws.cell(row=1, column=col, value=header)
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.value = None
    for i, s in enumerate(signals, start=2):
        for col, key in enumerate(headers, start=1):
            ws.cell(row=i, column=col, value=s.get(key, ""))
    wb.save(EXCEL_PATH)
    print(f"  Excel saved: {EXCEL_PATH}")


def save_as_json(signals):
    # Show only top N in app, but keep full database in Excel
    top = sorted(signals, key=lambda x: x.get("TrendScore", 0), reverse=True)[:SHOW_TOP_IN_APP]
    json_path = os.path.join(os.path.dirname(EXCEL_PATH), "signals_latest.json")
    try:
        wb = openpyxl.load_workbook(EXCEL_PATH)
        result = {"HealthcareMarketSignals": top}
        for sn in ["CompanyCapabilities", "HealthcareThemes"]:
            if sn in wb.sheetnames:
                ws = wb[sn]
                hdrs = [c.value for c in ws[1]]
                rows = [dict(zip(hdrs, r)) for r in ws.iter_rows(min_row=2, values_only=True) if any(r)]
                result[sn] = rows
        with open(json_path, "w", encoding="utf-8") as f:
            json.dump(result, f, indent=2, default=str)
        print(f"  JSON saved (top {len(top)} for app): {json_path}")
    except Exception as e:
        print(f"  JSON skipped: {e}")


# ============================================================
# MAIN
# ============================================================

def main():
    print("=" * 60)
    print("  ScaleX Signal Fetcher v4 — ACCUMULATING DATABASE")
    print(f"  Running: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 60)

    if GROQ_API_KEY == "your_gsk_key_here":
        print("\nERROR: Set GROQ_API_KEY at top of file")
        return

    sources = load_sources()
    history = load_history()
    existing = load_existing_signals()   # NEW: load the current database
    print(f"  History: {len(history)} URLs tracked")

    new_signals = []
    all_new_urls = set()

    for fetcher in [fetch_level1_open, fetch_level2_websites, fetch_level3_specific]:
        try:
            s, urls = fetcher(sources, history)
            new_signals.extend(s)
            all_new_urls.update(urls)
        except Exception as e:
            print(f"  Fetcher failed: {e}")
    try:
        new_signals.extend(fetch_linkedin(sources, history))
    except Exception as e:
        print(f"  LinkedIn failed: {e}")

    print(f"\n  Fetched {len(new_signals)} signals this run")

    # NEW v4: MERGE instead of overwrite
    final = merge_signals(existing, new_signals)

    update_excel(final)
    save_as_json(final)
    history.update(all_new_urls)
    save_history(history)

    print(f"\n{'='*60}")
    print(f"  DONE! Database now has {len(final)} signals (old + new)")
    print(f"  Top {SHOW_TOP_IN_APP} shown in app, full database in Excel")
    print(f"  No data lost — old signals preserved, only new ones added")
    print(f"{'='*60}")


if __name__ == "__main__":
    main()
