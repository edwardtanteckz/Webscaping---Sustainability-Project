from datetime import datetime
import os
import re
import pandas as pd
from pathlib import Path
import time

from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.select import Select
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException
from bs4 import BeautifulSoup

from util import (
    logger,
    build_chrome_driver, wait_for_login, url_fingerprint, is_zero_results_page,
    score_relevance, python_recommendation,
)
log = logger(name="proquest_app")

INPUT_FILE              = 'data/search_terms.xlsx'
OUTPUT_SEARCH_LINKS     = "data/search/proquest_search_links.xlsx"
OUTPUT_ARTICLE_METADATA = "data/proquest_market_sentiment_articles.xlsx"

PROQUEST_BASE       = "https://www.proquest.com"
LOGIN_URL           = f"{PROQUEST_BASE}/central/index"
ADVANCED_SEARCH_URL = f"{PROQUEST_BASE}/central/advanced"

# Period filter – covers the full overlay window (doc §15)
DATE_FROM_YEAR  = "2024"
DATE_TO_YEAR    = "2026"
DATE_FROM_MONTH = "JANUARY"
DATE_TO_MONTH   = "JUNE"

# Source types to tick (doc §17: Reports, Trade Journals, Newspapers, Magazines,
# Scholarly Journals, Wire Feeds)
SOURCE_TYPES_TO_CHECK = [
    "SourceType_Reports",
    "SourceType_Trade_Journals",
    "SourceType_Newspapers",
    "SourceType_Magazines",
    "SourceType_Scholarly_Journals",
    "SourceType_Wire_Feeds",
]

TOP_N_RESULTS = 5
TOPIC_CONTEXT = (
    "market sentiment for carbon credit transition, coal phase-out credits, "
    "transition finance, voluntary carbon market integrity, Article 6, "
    "coal-to-clean, energy transition credits"
)

# ── Actor group codes (same as Proquest_search.py) ──────────────────────────
BUYER_GROUPS = {
    "AO_2024_top_retirement_buyers",
    "AO_2025_top_retirement_buyers",
    "Quantum_2024_top_retirement_buyers",
    "Quantum_2025_top_retirement_buyers",
    "Quantum_2026_Q1_top_retirement_buyers",
}
OFFTAKE_BUYER_GROUPS    = {"Quantum_2025_top_offtake_buyers"}
INTERMEDIARY_GROUPS     = {"Quantum_2024_intermediaries", "Quantum_2026_Q1_intermediaries"}
CAPITAL_PROVIDER_GROUPS = {"capital_provider", "transition_credit_purposive"}
SOVEREIGN_GROUPS        = {"sovereign_buyer_public_procurer"}

# ── DOM selectors from sample.html ─────────────────────────────────────────
_ROW0_TEXTAREA      = "textarea#queryTermField"
_ADD_ROW_LINK       = "a#addRowLink"
_DATE_RANGE_SELECT  = "select#select_multiDateRange"
_START_MONTH_SEL    = "select#month2"
_START_YEAR_INPUT   = "input#year2"
_END_MONTH_SEL      = "select#month2_0"
_END_YEAR_INPUT     = "input#year2_0"
_LANG_ENGLISH       = "input#Language_ENG"
_SUBMIT_LINK        = "a#searchToResultPage"


def _load_col(xls: pd.ExcelFile, sheet: str, col: str) -> list[str]:
    try:
        return pd.read_excel(xls, sheet)[col].dropna().unique().tolist()
    except Exception as e:
        log.warning(f"[ProQuest Search] Could not load '{sheet}'['{col}']: {e}")
        return []

def _pq_quote(term: str) -> str:
    if '"' in term or ' AND ' in term or ' OR ' in term:
        return term
    return f'"{term}"'

def _actors_by_group(actor_df: pd.DataFrame, groups: set) -> list[dict]:
    mask = actor_df['actor_group'].isin(groups)
    return actor_df[mask][['actor_id', 'actor_name', 'actor_group']].dropna(subset=['actor_name']).to_dict('records')

def _add_rec(records, layer, evidence_family, actor, term, row0, row1=None):
    display_q = f'{_pq_quote(row0)} AND {_pq_quote(row1)}' if row1 else _pq_quote(row0)
    records.append({
        "Layer":            layer,
        "Evidence_Family":  evidence_family,
        "Actor_ID":         actor.get("actor_id", "") if actor else "",
        "Target_Actor":     actor.get("actor_name", "") if actor else "",
        "Actor_Group":      actor.get("actor_group", "") if actor else "",
        "Indicator_Term":   term,
        "Search_Query":     display_q,
        "Row0_Text":        row0,
        "Row1_Text":        row1 or "",
        "f_searched":       0,
    })

def save_proquest_search_links() -> None:
    if not os.path.exists(INPUT_FILE):
        log.error(f"[ProQuest Search] {INPUT_FILE} not found.")
        return

    xls = pd.ExcelFile(INPUT_FILE)

    actor_df = pd.read_excel(xls, 'Actor Terms')
    actor_df = actor_df[actor_df['actor_name'].notna() &
                        ~actor_df['actor_name'].astype(str).str.startswith('[to come')]

    buyers         = _actors_by_group(actor_df, BUYER_GROUPS)
    offtake_buyers = _actors_by_group(actor_df, OFFTAKE_BUYER_GROUPS)
    cap_providers  = _actors_by_group(actor_df, CAPITAL_PROVIDER_GROUPS)
    sovereigns     = _actors_by_group(actor_df, SOVEREIGN_GROUPS)
    direct_actors  = actor_df[~actor_df['actor_group'].isin(INTERMEDIARY_GROUPS)]
    direct_actors  = direct_actors[['actor_id', 'actor_name', 'actor_group']].dropna(subset=['actor_name']).to_dict('records')

    log.info(f"[ProQuest Search] Actors – direct:{len(direct_actors)} "
             f"buyers:{len(buyers)} cap_providers:{len(cap_providers)} sovereigns:{len(sovereigns)}")

    grp_A      = _load_col(xls, 'Direct Terms',            'term')
    grp_B_df   = pd.read_excel(xls, 'Named Methodology Terms')
    grp_B_exact= grp_B_df[grp_B_df['search_type'] == 'exact']['term'].dropna().unique().tolist()
    grp_B_bool = grp_B_df[grp_B_df['search_type'] == 'boolean']['term'].dropna().unique().tolist()
    grp_C      = _load_col(xls, 'Attribute Terms',         'term')
    grp_D_df   = pd.read_excel(xls, 'Just Transition Terms')
    grp_D_simple = grp_D_df[grp_D_df['term_group'] != 'boolean_priority']['term'].dropna().unique().tolist()
    grp_D_bool   = grp_D_df[grp_D_df['term_group'] == 'boolean_priority']['term'].dropna().unique().tolist()
    grp_E      = _load_col(xls, 'Retirement Demand Terms', 'term')
    grp_F      = _load_col(xls, 'Forward Market Terms',    'term')
    grp_G      = _load_col(xls, 'Paradox Terms',           'term')

    grp_C_priority = [t for t in grp_C if any(
        kw in t.lower() for kw in [
            'additionality', 'article 6', 'itmo', 'corresponding', 'bankab',
            'vcmi', 'sbti', 'high integrity', 'high-integrity', 'quality'
        ]
    )]

    records: list[dict] = []

    log.info("[Proquest Search] Layer 1 – direct actors × Group A…")
    for actor in direct_actors:
        for term in grp_A:
            _add_rec(records, "L1_actor_x_direct", "A_market_analytics",
                     actor, term, actor["actor_name"], term)

    log.info("[Proquest Search] Layer 2 – Group B exact phrases…")
    for term in grp_B_exact:
        _add_rec(records, "L2_methodology_exact", "C_standards_methodology", None, term, term)

    log.info("[Proquest Search] Layer 3 – Group B Boolean pairs…")
    for term in grp_B_bool:
        _add_rec(records, "L3_methodology_boolean", "C_standards_methodology", None, term, term)

    log.info("[Proquest Search] Layer 4 – direct actors × Group C priority…")
    for actor in direct_actors:
        for term in grp_C_priority:
            _add_rec(records, "L4_actor_x_attribute", "C_standards_methodology",
                     actor, term, actor["actor_name"], term)

    log.info("[Proquest Search] Layer 5 – Group D standalone…")
    for term in grp_D_simple:
        _add_rec(records, "L5_just_transition_standalone", "B_primary_actor", None, term, term)

    log.info("[Proquest Search] Layer 5b – Group D Boolean pairs…")
    for term in grp_D_bool:
        _add_rec(records, "L5b_just_transition_boolean", "B_primary_actor", None, term, term)

    log.info("[Proquest Search] Layer 6 – Group E standalone…")
    for term in grp_E:
        _add_rec(records, "L6_retirement_demand", "A_market_analytics", None, term, term)

    log.info("[Proquest Search] Layer 6b – retirement buyers × Group E…")
    for actor in buyers:
        for term in grp_E:
            _add_rec(records, "L6b_buyer_x_retirement", "A_market_analytics",
                     actor, term, actor["actor_name"], term)

    log.info("[Proquest Search] Layer 7 – Group F standalone…")
    for term in grp_F:
        _add_rec(records, "L7_forward_market_standalone", "A_market_analytics", None, term, term)

    log.info("[Proquest Search] Layer 7b – financiers × Group F…")
    forward_actors = cap_providers + sovereigns + offtake_buyers
    for actor in forward_actors:
        for term in grp_F:
            _add_rec(records, "L7b_financier_x_forward", "B_primary_actor",
                     actor, term, actor["actor_name"], term)

    log.info("[Proquest Search] Layer 8 – Group G paradox terms standalone…")
    for term in grp_G:
        _add_rec(records, "L8_paradox_standalone", "A_market_analytics", None, term, term)

    # Deduplicate on display query
    seen: set[str] = set()
    deduped = []
    for r in records:
        key = r["Search_Query"].strip().lower()
        if key not in seen:
            seen.add(key)
            deduped.append(r)

    df = pd.DataFrame(deduped)
    df.to_excel(OUTPUT_SEARCH_LINKS, index=False)
    log.info(
        f"[ProQuest Search] Generated {len(df)} unique queries "
        f"across {df['Layer'].nunique()} layers → {OUTPUT_SEARCH_LINKS}"
    )


def _wait_for(driver, css: str, timeout: int = 2):
    try:
        return WebDriverWait(driver, timeout).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, css))
        )
    except TimeoutException:
        return None

def _clickable(driver, css: str, timeout: int = 2):
    try:
        return WebDriverWait(driver, timeout).until(
            EC.element_to_be_clickable((By.CSS_SELECTOR, css))
        )
    except TimeoutException:
        return None

def _clear_and_type(el, text: str) -> None:
    el.click()
    el.send_keys(Keys.CONTROL + "a")
    el.send_keys(Keys.DELETE)
    time.sleep(0.2)
    el.clear()
    el.send_keys(text)

def _select_option(driver, css: str, value: str) -> bool:
    try:
        el = driver.find_element(By.CSS_SELECTOR, css)
        Select(el).select_by_value(value)
        return True
    except Exception:
        return False

def _load_advanced_search_page(driver) -> bool:
    try:
        driver.get(ADVANCED_SEARCH_URL)
        time.sleep(0.5)
        WebDriverWait(driver, 2).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, _ROW0_TEXTAREA))
        )
        return True
    except TimeoutException:
        log.warning("[ProQuest Search] Timeout loading advanced search page.")
        return False

def _dismiss_autocomplete(driver) -> None:
    """Press Escape to close any open autocomplete dropdown before interacting."""
    try:
        from selenium.webdriver.common.keys import Keys as _Keys
        active = driver.switch_to.active_element
        active.send_keys(_Keys.ESCAPE)
        time.sleep(0.4)
    except Exception:
        pass

def _add_second_row(driver) -> bool:
    # Dismiss any autocomplete dropdown that would intercept the click
    _dismiss_autocomplete(driver)

    add_link = _clickable(driver, _ADD_ROW_LINK, timeout=5)
    if not add_link:
        return False
    try:
        add_link.click()
    except Exception:
        # Fallback: JS click bypasses overlay interception entirely
        driver.execute_script("arguments[0].click();", add_link)
    time.sleep(0.5)
    return _wait_for(driver, "textarea#queryTermField_0", timeout=5) is not None

def _set_date_range(driver) -> None:
    if not _select_option(driver, _DATE_RANGE_SELECT, "RANGE"):
        log.warning("[ProQuest Search] Could not set date range selector.")
        return
    time.sleep(0.8)
    _select_option(driver, _START_MONTH_SEL, DATE_FROM_MONTH)
    yr_start = _wait_for(driver, _START_YEAR_INPUT, timeout=5)
    if yr_start:
        _clear_and_type(yr_start, DATE_FROM_YEAR)
    _select_option(driver, _END_MONTH_SEL, DATE_TO_MONTH)
    yr_end = _wait_for(driver, _END_YEAR_INPUT, timeout=5)
    if yr_end:
        _clear_and_type(yr_end, DATE_TO_YEAR)
    log.info(f"[ProQuest Search] Date range: {DATE_FROM_MONTH} {DATE_FROM_YEAR} → {DATE_TO_MONTH} {DATE_TO_YEAR}")

def _set_source_type_filters(driver) -> None:
    for checkbox_id in SOURCE_TYPES_TO_CHECK:
        try:
            el = driver.find_element(By.CSS_SELECTOR, f"input#{checkbox_id}")
            if not el.is_selected():
                driver.execute_script("arguments[0].scrollIntoView(true);", el)
                el.click()
                time.sleep(0.2)
        except NoSuchElementException:
            log.warning(f"[ProQuest Search] Source type checkbox not found: {checkbox_id}")

def _set_language_english(driver) -> None:
    try:
        el = driver.find_element(By.CSS_SELECTOR, _LANG_ENGLISH)
        if not el.is_selected():
            driver.execute_script("arguments[0].scrollIntoView(true);", el)
            el.click()
            time.sleep(0.2)
    except NoSuchElementException:
        log.warning("[ProQuest Search] English language checkbox not found.")

def _perform_search(driver, row0_text: str, row1_text: str) -> bool:
    if not _load_advanced_search_page(driver):
        return False

    row0 = _wait_for(driver, _ROW0_TEXTAREA, timeout=10)
    if not row0:
        log.warning("[ProQuest Search] Row 0 textarea not found.")
        return False
    _clear_and_type(row0, f'"{row0_text}"' if row0_text and '"' not in row0_text else row0_text)
    log.info(f"[ProQuest Search] Row 0: {row0_text!r}")
    _dismiss_autocomplete(driver)  # close any dropdown before clicking addRowLink

    if row1_text:
        if not _add_second_row(driver):
            combined = f'"{row0_text}" AND "{row1_text}"'
            _clear_and_type(row0, combined)
            log.info(f"[ProQuest Search] Fallback combined: {combined!r}")
        else:
            _select_option(driver, "select#opsSelect", "AND")
            row1 = _wait_for(driver, "textarea#queryTermField_0", timeout=5)
            if row1:
                _clear_and_type(row1, f'"{row1_text}"' if '"' not in row1_text else row1_text)
                log.info(f"[ProQuest Search] Row 1 (AND): {row1_text!r}")

    _set_date_range(driver)

    driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
    time.sleep(1.0)
    _set_source_type_filters(driver)
    _set_language_english(driver)

    submit = _clickable(driver, _SUBMIT_LINK, timeout=8)
    if submit:
        driver.execute_script("arguments[0].scrollIntoView(true);", submit)
        submit.click()
        log.info("[ProQuest Search] Search submitted.")
    else:
        row0.send_keys(Keys.RETURN)
        log.warning("[ProQuest Search] Submit link not found – ENTER fallback.")

    try:
        WebDriverWait(driver, 2).until(
            EC.presence_of_element_located(
                (By.CSS_SELECTOR,
                 "div[id^='rd_'], div.resultItem, li.resultItem, div#citationsContentDiv")
            )
        )
    except TimeoutException:
        pass
    return True

def _docid_from_card(card_div) -> str:
    card_id = card_div.get("id", "")
    if card_id.startswith("rd_"):
        return card_id[3:]
    a = card_div.find("a", class_="previewTitle") or \
        card_div.find("a", href=re.compile(r"/docview/"))
    if a:
        m = re.search(r"/docview/(\d+)/", a.get("href", ""))
        if m:
            return m.group(1)
    return ""

def _build_doc_url(docid: str) -> str:
    return f"{PROQUEST_BASE}/central/docview/{docid}/abstract"

def _period_tag(date_str: str) -> str:
    if not date_str:
        return "2024_2026_full"
    s = str(date_str)[:10]
    if s >= "2026-04-01":
        return "2026_Q2"
    if s >= "2026-01-01":
        return "2026_Q1"
    if s >= "2024-01-01":
        return "2024_2026_full"
    return "foundational_pre_2024"

def _parse_results_from_page(driver, actor: dict | None, term: str, query: str, layer: str, evidence_family: str, n: int, seen_fingerprints: set, source_counter: int,) -> list[dict]:
    rows: list[dict] = []
    soup = BeautifulSoup(driver.page_source, "html.parser")

    cards = soup.find_all("div", id=re.compile(r"^rd_\d+"))
    if not cards:
        cards = soup.find_all("div", class_=re.compile(r"resultItem"))
    if not cards:
        cards = soup.find_all("li", class_=re.compile(r"resultItem"))
    if not cards:
        log.warning("[ProQuest Search] No result cards found – markup may have changed.")
        return rows

    collected = 0
    for card in cards:
        if collected >= n:
            break

        docid   = _docid_from_card(card)
        art_url = _build_doc_url(docid) if docid else ""

        fp = url_fingerprint(docid or art_url)
        if fp in seen_fingerprints:
            continue
        seen_fingerprints.add(fp)

        title = ""
        for sel in ["a.previewTitle", "a[href*='/docview/']", "h3.title a", "h2.title a"]:
            el = card.select_one(sel)
            if el:
                title = el.get_text(strip=True)[:300]
                break

        author = ""
        for sel in ["span.author", "a.author", ".authorField", "div.author"]:
            el = card.select_one(sel)
            if el:
                author = el.get_text(strip=True)[:200]
                break

        date = ""
        for sel in ["span.pubdate", "span.displaydate", "[data-date]", ".pubdate"]:
            el = card.select_one(sel)
            if el:
                date = el.get("data-date") or el.get_text(strip=True)
                date = date[:50]
                break

        source_name = ""
        for sel in ["span.source", "span.jnlTitle", ".sourceTitle", "span.pubTitle"]:
            el = card.select_one(sel)
            if el:
                source_name = el.get_text(strip=True)[:200]
                break

        snippet = ""
        for sel in ["div.abstract", "div.snippet", "p.abstract",
                    "div#abstractHighlights", ".abstract_txt"]:
            el = card.select_one(sel)
            if el:
                t = el.get_text(strip=True)
                if len(t) > 40:
                    snippet = t[:600]
                    break

        score, matched_terms, matched_conds, matched_actors, paradox = \
            score_relevance(title, snippet)
        action = python_recommendation(score, matched_terms)

        source_id = f"ART_{source_counter:04d}"
        source_counter += 1
        collected += 1

        rows.append({
            # Stage 8 standard columns
            "source_id":                 source_id,
            "title":                     title,
            "date":                      date,
            "period_tag":                _period_tag(date),
            "source_name":               source_name,
            "source_type":               "academic_database",
            "actor_detected":            actor["actor_name"] if actor else "",
            "actor_type":                "",
            "query_used":                query,
            "url_or_database":           art_url,
            "relevance_score":           score,
            "matched_terms":             "; ".join(matched_terms),
            "matched_condition_phrases": "; ".join(matched_conds),
            "matched_actors":            "; ".join(matched_actors),
            "paradox_tag":               paradox,
            "full_text_path":            "",
            "python_recommendation":     action,
            "ai_recommendation":         "",
            "manual_decision":           "",
            "notes":                     "",
            # Provenance columns
            "actor_id":           actor["actor_id"]    if actor else "",
            "actor_group":        actor["actor_group"] if actor else "",
            "layer":              layer,
            "evidence_family":    evidence_family,
            "author":             author,
            "snippet":            snippet,
            "indicator_term":     term,
            "topic_context":      TOPIC_CONTEXT,
            "extracted_at":       datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        })
        log.info(f"[ProQuest Search] SUCCESS [{source_id}] score={score} | action={action} | '{title[:60]}'")
    return rows

def save_proquest_articles_from_search_links() -> None:
    if not Path(OUTPUT_SEARCH_LINKS).exists():
        log.error(f"[ProQuest Search] {OUTPUT_SEARCH_LINKS} not found. Run save_proquest_search_links() first.")
        return

    links_df = pd.read_excel(OUTPUT_SEARCH_LINKS)
    if "f_searched" not in links_df.columns:
        links_df["f_searched"] = 0

    pending_mask  = links_df["f_searched"] == 0
    pending_count = pending_mask.sum()
    log.info(f"[ProQuest Search] {pending_count} pending | {(~pending_mask).sum()} done.")
    if pending_count == 0:
        log.info("[ProQuest Search] Nothing to do.")
        return

    seen_fingerprints: set[str] = set()
    existing_rows: list[dict]   = []
    if Path(OUTPUT_ARTICLE_METADATA).exists():
        existing_df   = pd.read_excel(OUTPUT_ARTICLE_METADATA)
        existing_rows = existing_df.to_dict("records")
        for row in existing_rows:
            seen_fingerprints.add(url_fingerprint(str(row.get("url_or_database", ""))))
        log.info(f"[ProQuest Search] {len(existing_rows)} existing entries loaded.")

    driver = build_chrome_driver()
    wait_for_login(driver, login_url=LOGIN_URL)

    new_rows: list[dict] = []
    source_counter        = len(existing_rows) + 1
    queries_done          = 0

    try:
        for idx, row in links_df[pending_mask].iterrows():
            actor_id   = str(row.get("Actor_ID",       "") or "")
            actor_name = str(row.get("Target_Actor",   "") or "")
            actor_group= str(row.get("Actor_Group",    "") or "")
            term       = str(row.get("Indicator_Term", "") or "")
            query      = str(row.get("Search_Query",   "") or "")
            row0_txt   = str(row.get("Row0_Text",      "") or "")
            row1_txt   = str(row.get("Row1_Text",      "") or "")
            layer      = str(row.get("Layer",          "") or "")
            ev_fam     = str(row.get("Evidence_Family","") or "")

            if not row0_txt:
                links_df.at[idx, "f_searched"] = 1
                continue

            actor_dict = {"actor_id": actor_id, "actor_name": actor_name, "actor_group": actor_group} \
                         if actor_name else None

            log.info(f"[ProQuest Search] Row {idx} [{layer}] ({queries_done+1}/{pending_count}): actor='{actor_name}' | term='{term}'")

            loaded = _perform_search(driver, row0_txt, row1_txt)
            if not loaded:
                log.warning(f"[ProQuest Search] Search failed row {idx} — skipping.")
                continue

            if is_zero_results_page(driver):
                log.info("[ProQuest Search] Zero results – skipping.")
            else:
                batch = _parse_results_from_page(
                    driver, actor_dict, term, query, layer, ev_fam,
                    TOP_N_RESULTS, seen_fingerprints, source_counter
                )
                source_counter += len(batch)
                new_rows.extend(batch)

            links_df.at[idx, "f_searched"] = 1
            queries_done += 1

            if queries_done % 100 == 0:
                _save_checkpoint(links_df, existing_rows, new_rows)
                log.info(f"[ProQuest Search] Checkpoint saved at {queries_done} queries.")

    finally:
        driver.quit()
        _save_checkpoint(links_df, existing_rows, new_rows)
        log.info(f"[ProQuest Search] Done: {len(new_rows)} new | {len(existing_rows)+len(new_rows)} total.")


def _save_checkpoint(links_df, existing_rows, new_rows) -> None:
    links_df.to_excel(OUTPUT_SEARCH_LINKS, index=False)
    all_rows = existing_rows + new_rows
    if not all_rows:
        return
    out_df = pd.DataFrame(all_rows)
    stage8_cols = [
        "source_id", "title", "date", "period_tag", "source_name", "source_type",
        "actor_detected", "actor_type", "query_used", "url_or_database",
        "relevance_score", "matched_terms", "matched_condition_phrases",
        "matched_actors", "paradox_tag", "full_text_path",
        "python_recommendation", "ai_recommendation", "manual_decision", "notes",
    ]
    extra_cols = [c for c in out_df.columns if c not in stage8_cols]
    out_df     = out_df.reindex(columns=stage8_cols + extra_cols)
    out_df.to_excel(OUTPUT_ARTICLE_METADATA, index=False)