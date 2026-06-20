from datetime import datetime
from bs4 import BeautifulSoup
import itertools
import os
import pandas as pd
from pathlib import Path
import re
import time
import urllib.parse

import undetected_chromedriver as uc
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    TimeoutException,
)

from util import (
    logger, 
    build_chrome_driver, wait_for_login, url_fingerprint, is_zero_results_page,
    score_relevance
)
log = logger()

INPUT_FILE = 'data/search_terms.xlsx'
OUTPUT_SEARCH_LINKS = "data/search/nexi_uni_search_links.xlsx"
OUTPUT_ARTICLE_METADATA = "data/nexis_market_sentiment_articles.xlsx"

TOP_N_RESULTS = 5
TOPIC_CONTEXT = (
    "market sentiment for carbon credit transition, coal phase-out credits, "
    "transition finance, voluntary carbon market integrity, Article 6, "
    "coal-to-clean, energy transition credits"
)


def generate_strict_nexis_link(actor, core_term, search_type="news"):
    base_url = "https://advance.lexis.com/api/search"
    date_filter = "AND date(>=2024-01-01 AND <=2026-12-31)"
    exclusions = (
        'AND NOT "anonymous commenter" '
        'AND NOT "public comment" '
        'AND NOT "consultation draft" '
        'AND NOT "repost"'
    )
    raw_query = f'("{actor}") AND ("{core_term}") {date_filter} {exclusions}'
    encoded_query = urllib.parse.quote(raw_query)
    return f"{base_url}?q={encoded_query}&collection={search_type}"

def save_nexis_search_links():
    if not os.path.exists(INPUT_FILE):
        log.error(f"[Nexis Search] {INPUT_FILE} not found.")
        return
    log.info(f"[Nexis Search] Reading target definitions from {INPUT_FILE}...")
    xls = pd.ExcelFile(INPUT_FILE)
    actors = pd.read_excel(xls, 'Actor Terms')['actor'].dropna().unique().tolist()
    direct_terms = pd.read_excel(xls, 'Direct Terms')['term'].dropna().unique().tolist()
    
    log.info(f"[Nexis Search] Loaded {len(actors)} unique Actors and {len(direct_terms)} Direct Terms.")
    
    records = []
    permutations = list(itertools.product(actors, direct_terms))
    log.info(f"[Nexis Search] Generating {len(permutations)} permutations...")
    
    for actor, term in permutations:        
        records.append({
            "Target_Actor": actor,
            "Indicator_Term": term,
            "Temporal_Range": "2024–2026",
            "Filter_Protocol": "Strict (Temporal + Quality Exclusions Embedded)",
            "Nexis_Uni_DeepLink": generate_strict_nexis_link(actor, term, search_type="news")
        })
        
    # Export to your Evidence Queue pipeline
    output_df = pd.DataFrame(records)
    output_df.to_excel(OUTPUT_SEARCH_LINKS, index=False)
    log.info(f"[Nexis Search] Successfully generated matrix and exported to: {OUTPUT_SEARCH_LINKS}")





def _extract_page_session_params(soup: BeautifulSoup) -> tuple[str, str]:
    pdmfid = ""
    crid   = ""
    all_hrefs = [a.get("href", "") for a in soup.find_all("a", href=True)]
    pdmfid_hits = re.findall(r'pdmfid=(\d+)', " ".join(all_hrefs))
    if pdmfid_hits:
        from collections import Counter
        pdmfid = Counter(pdmfid_hits).most_common(1)[0][0]

    # crid: from the home/nav link which holds the active search session
    home_a = soup.find("a", href=re.compile(r'/bisnexishome/'))
    if home_a:
        m = re.search(r'crid=([a-f0-9\-]{30,})', home_a.get("href", ""))
        if m:
            crid = m.group(1)
    return pdmfid, crid


def _build_article_url(docid: str, compid: str, pdmfid: str, crid: str) -> str:
    encoded_docid = urllib.parse.quote(docid, safe="")
    return (
        f"https://advance.lexis.com/document/"
        f"?pdmfid={pdmfid}"
        f"&crid={crid}"
        f"&docid={encoded_docid}"
        f"&pdcontentcomponentid={compid}"
        f"&pdactiontype=getdoccontents"
    )


def _parse_results_from_page(driver: uc.Chrome, actor: str, term: str, n: int, seen_fingerprints: set, source_counter: int,) -> list[dict]:
    rows = []
    html = driver.page_source
    soup = BeautifulSoup(html, "html.parser")

    pdmfid, crid = _extract_page_session_params(soup)

    ol = soup.find("ol", class_="bisnexis-result-list")
    if not ol:
        log.warning("[Nexis Search] bisnexis-result-list not found on page.")
        return rows

    collected = 0
    for li in ol.find_all("li", recursive=False):
        if collected >= n:
            break

        # ── Required anchors ──────────────────────────────────────────────
        preview_a = li.find("a", class_="ddPreviewBtn")
        h2        = li.find("h2", class_="doc-title")
        if not preview_a or not h2:
            continue  # separator / breadcrumb row — skip

        docid  = preview_a.get("data-docid", "")
        compid = preview_a.get("data-contentcomponentid", "")

        # ── Title ─────────────────────────────────────────────────────────
        title_a = h2.find("a")
        title   = title_a.get_text(strip=True)[:300] if title_a else ""

        # ── Article URL (constructed, not scraped) ─────────────────────────
        art_url = _build_article_url(docid, compid, pdmfid, crid) if docid else ""

        # ── Deduplication by docid fingerprint ────────────────────────────
        fp = url_fingerprint(docid or art_url)
        if fp in seen_fingerprints:
            log.info(f"[Nexis Search] SKIP (duplicate): {title[:60]}")
            continue
        seen_fingerprints.add(fp)

        # ── Date ──────────────────────────────────────────────────────────
        date_span = li.find("span", {"data-type": "nexis-props-date"})
        date      = date_span.get_text(strip=True)[:50] if date_span else ""

        # ── Source / publication name ──────────────────────────────────────
        src_span    = li.find("span", {"data-type": "nexis-props-source"})
        source_name = src_span.get_text(strip=True)[:200] if src_span else ""

        # ── Author ────────────────────────────────────────────────────────
        author = ""
        author_li = li.find("li", class_="nexis-author")
        if author_li:
            author_a = author_li.find("a")
            if author_a:
                author = author_a.get_text(strip=True)[:200]

        # ── Snippet (teaser hit text) ──────────────────────────────────────
        snippet = ""
        art_el  = li.find("article", class_="item")
        if art_el:
            parts   = [a.get_text(strip=True) for a in art_el.find_all("a")]
            snippet = " ".join(parts)[:600]

        # ── Relevance score ───────────────────────────────────────────────
        score, matched = score_relevance(title, snippet)
        if score >= 2:
            action = "include_scoring"
        elif score == 1:
            action = "manual_review"
        else:
            action = "exclude"

        source_id = f"ART_{source_counter:04d}"
        source_counter += 1
        collected += 1

        rows.append({
            # Stage 8 standard columns
            "source_id":          source_id,
            "title":              title,
            "date":               date,
            "source_name":        source_name,
            "source_type":        "news_database",
            "actor_detected":     actor,
            "actor_type":         "",
            "query_used":         f'"{actor}" AND "{term}"',
            "url_or_database":    art_url,
            "relevance_score":    score,
            "matched_terms":      "; ".join(matched),
            "full_text_path":     "",
            "recommended_action": action,
            "manual_decision":    "",
            "notes":              "",
            # Convenience columns
            "author":             author,
            "snippet":            snippet,
            "indicator_term":     term,
            "topic_context":      TOPIC_CONTEXT,
            "extracted_at":       datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        })
        log.info(f"[Nexis Search] OK [{source_id}] score={score} | action={action} | '{title[:60]}'")
    return rows

def save_nexis_articles_from_search_links():
    """
    Full Nexis Uni browser-automation pipeline:
      1. Load search links from OUTPUT_SEARCH_LINKS.
      2. Open Chrome → pause for manual login → press Enter to continue.
      3. For each search URL, load the results page and parse metadata
         directly from the page DOM (no per-article navigation needed).
      4. Deduplicate by docid fingerprint.
      5. Save to OUTPUT_ARTICLE_METADATA with Stage 8 column schema.
    """
    if not Path(OUTPUT_SEARCH_LINKS).exists():
        log.error(f"[Nexis Search] {OUTPUT_SEARCH_LINKS} not found. Run save_nexis_search_links() first.")
        return None

    links_df = pd.read_excel(OUTPUT_SEARCH_LINKS)
    log.info(f"[Nexis Search] Loaded {len(links_df)} search links.")

    # ── Load existing records for deduplication ────────────────────────────
    seen_fingerprints: set[str] = set()
    existing_rows: list[dict]  = []
    if Path(OUTPUT_ARTICLE_METADATA).exists():
        existing_df   = pd.read_excel(OUTPUT_ARTICLE_METADATA)
        existing_rows = existing_df.to_dict("records")
        for row in existing_rows:
            seen_fingerprints.add(url_fingerprint(str(row.get("url_or_database", ""))))
        log.info(f"[Nexis Search] {len(existing_rows)} existing entries loaded for deduplication.")

    # ── Launch Chrome ──────────────────────────────────────────────────────
    driver = build_chrome_driver()
    wait_for_login(driver, login_url="https://advance.lexis.com/")

    new_rows: list[dict] = []
    source_counter = len(existing_rows) + 1

    try:
        for idx, row in links_df.iterrows():
            actor      = row.get("Target_Actor", "")
            term       = row.get("Indicator_Term", "")
            search_url = row.get("Nexis_Uni_DeepLink", "")
            if not search_url:
                continue

            log.info(f"[Nexis Search] Query {idx+1}/{len(links_df)} ({(idx+1)/len(links_df)}): actor='{actor}' term='{term}'")
            try:
                driver.get(search_url)
                time.sleep(5)
                WebDriverWait(driver, 15).until(
                    EC.presence_of_element_located((By.TAG_NAME, "body"))
                )
            except TimeoutException:
                log.warning(f"[Nexis Search] Timeout loading: {search_url}")
                continue

            if is_zero_results_page(driver):
                log.info("[Nexis Search] Zero results – skipping.")
                continue

            # Wait for the result list to render
            try:
                WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located(
                        (By.CSS_SELECTOR, "ol.bisnexis-result-list")
                    )
                )
            except TimeoutException:
                log.warning("[Nexis Search] Result list did not appear – skipping.")
                continue

            batch = _parse_results_from_page(
                driver, actor, term, TOP_N_RESULTS,
                seen_fingerprints, source_counter,
            )
            source_counter += len(batch)
            new_rows.extend(batch)

    finally:
        driver.quit()

    # ── Save ───────────────────────────────────────────────────────────────
    all_rows = existing_rows + new_rows
    if not all_rows:
        log.warning("[Nexis Search] No articles extracted.")
        return None

    out_df = pd.DataFrame(all_rows)
    stage8_cols = [
        "source_id", "title", "date", "source_name", "source_type",
        "actor_detected", "actor_type", "query_used", "url_or_database",
        "relevance_score", "matched_terms", "full_text_path",
        "recommended_action", "manual_decision", "notes",
    ]
    extra_cols = [c for c in out_df.columns if c not in stage8_cols]
    out_df = out_df.reindex(columns=stage8_cols + extra_cols)
    out_df.to_excel(OUTPUT_ARTICLE_METADATA, index=False)
    log.info(f"[Nexis Search] Done: {len(new_rows)} new | {len(out_df)} total → {OUTPUT_ARTICLE_METADATA}")
