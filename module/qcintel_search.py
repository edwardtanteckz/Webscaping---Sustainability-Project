from datetime import datetime
import itertools
import numpy as np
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
    NoSuchElementException,
)

from util import (
    logger,
    build_chrome_driver, wait_for_login, url_fingerprint, safe_text,
    score_relevance, python_recommendation,
)
log = logger(name="qcintel_app")

class _SessionTimeout(Exception):
    """Raised when QCIntel appears to have timed out the session."""

INPUT_FILE             = 'data/search_terms.xlsx'
OUTPUT_SEARCH_LINKS    = "data/search/qcintel_search_links.xlsx"
OUTPUT_ARTICLE_METADATA = "data/qcintel_market_sentiment_articles.xlsx"

TOP_N_RESULTS = 5
TOPIC_CONTEXT = (
    "market sentiment for carbon credit transition, coal phase-out credits, "
    "transition finance, voluntary carbon market integrity, Article 6, "
    "coal-to-clean, energy transition credits"
)

# ── Actor group codes from workbook actor_list ─────────────────────────────
# Groups whose members count as "direct corporate buyers" for L1 and L6b
BUYER_GROUPS = {
    "AO_2024_top_retirement_buyers",
    "AO_2025_top_retirement_buyers",
    "Quantum_2024_top_retirement_buyers",
    "Quantum_2025_top_retirement_buyers",
    "Quantum_2026_Q1_top_retirement_buyers",
}
# Groups whose members count as "offtake / forward demand" buyers for L7b
OFFTAKE_BUYER_GROUPS = {"Quantum_2025_top_offtake_buyers"}
# Groups whose members count as intermediaries — NOT crossed with term groups
INTERMEDIARY_GROUPS = {
    "Quantum_2024_intermediaries",
    "Quantum_2026_Q1_intermediaries",
}
# Capital providers for L7b
CAPITAL_PROVIDER_GROUPS = {"capital_provider", "transition_credit_purposive"}
# Sovereign actors for L7b
SOVEREIGN_GROUPS = {"sovereign_buyer_public_procurer"}


def _generate_qcintel_search_link(query: str) -> str:
    base_url = "https://www.qcintel.com/carbon/search"
    return f"{base_url}?q={urllib.parse.quote(query)}"

def _load_term_sheet(xls: pd.ExcelFile, sheet: str, col: str) -> list[str]:
    try:
        return pd.read_excel(xls, sheet)[col].dropna().unique().tolist()
    except Exception as e:
        log.warning(f"[QCIntel Search] Could not load '{sheet}'['{col}']: {e}")
        return []

def _make_boolean(term: str) -> str:
    if '"' in term or ' AND ' in term or ' OR ' in term:
        return term
    return f'"{term}"'

def _build_records(actors: list[dict], terms: list[str], layer: str, evidence_family: str, pairing_mode: str = "actor_x_term",) -> list[dict]:
    records = []
    if pairing_mode == "standalone":
        for term in terms:
            query = _make_boolean(term)
            records.append({
                "Layer":           layer,
                "Evidence_Family": evidence_family,
                "Actor_ID":        "",
                "Target_Actor":    "",
                "Actor_Group":     "",
                "Indicator_Term":  term,
                "Search_Query":    query,
                "QCIntel_Link":    _generate_qcintel_search_link(query),
            })
    elif pairing_mode == "actor_x_term":
        for actor, term in itertools.product(actors, terms):
            query = f'"{actor["actor_name"]}" AND {_make_boolean(term)}'
            records.append({
                "Layer":           layer,
                "Evidence_Family": evidence_family,
                "Actor_ID":        actor["actor_id"],
                "Target_Actor":    actor["actor_name"],
                "Actor_Group":     actor["actor_group"],
                "Indicator_Term":  term,
                "Search_Query":    query,
                "QCIntel_Link":    _generate_qcintel_search_link(query),
            })
    return records

def _actors_by_group(actor_df: pd.DataFrame, groups: set) -> list[dict]:
    """Return list of actor dicts filtered to the given actor_group codes."""
    mask = actor_df['actor_group'].isin(groups)
    return actor_df[mask][['actor_id', 'actor_name', 'actor_group']].dropna(subset=['actor_name']).to_dict('records')

def save_qcintel_search_links():
    if not os.path.exists(INPUT_FILE):
        log.error(f"[QCIntel Search] {INPUT_FILE} not found.")
        return

    xls = pd.ExcelFile(INPUT_FILE)

    # ── Load actor list with proper group codes ────────────────────────────
    actor_df = pd.read_excel(xls, 'Actor Terms')
    # Filter out any placeholder rows
    actor_df = actor_df[actor_df['actor_name'].notna() &
                        ~actor_df['actor_name'].astype(str).str.startswith('[to come')]

    all_actors      = actor_df[['actor_id', 'actor_name', 'actor_group']].dropna(subset=['actor_name']).to_dict('records')
    buyers          = _actors_by_group(actor_df, BUYER_GROUPS)
    # offtake buyers included in L7b (forward signal) alongside capital providers
    offtake_buyers  = _actors_by_group(actor_df, OFFTAKE_BUYER_GROUPS)
    cap_providers   = _actors_by_group(actor_df, CAPITAL_PROVIDER_GROUPS)
    sovereigns      = _actors_by_group(actor_df, SOVEREIGN_GROUPS)
    direct_actors   = actor_df[~actor_df['actor_group'].isin(INTERMEDIARY_GROUPS)]
    direct_actors   = direct_actors[['actor_id', 'actor_name', 'actor_group']].dropna(subset=['actor_name']).to_dict('records')

    log.info(f"[QCIntel Search] Actors loaded — total:{len(all_actors)} buyers:{len(buyers)} direct:{len(direct_actors)} cap_providers:{len(cap_providers)} sovereigns:{len(sovereigns)}")

    # ── Load term groups ───────────────────────────────────────────────────
    grp_A      = _load_term_sheet(xls, 'Direct Terms',            'term')
    grp_B_df   = pd.read_excel(xls, 'Named Methodology Terms')
    grp_B_exact= grp_B_df[grp_B_df['search_type'] == 'exact']['term'].dropna().unique().tolist()
    grp_B_bool = grp_B_df[grp_B_df['search_type'] == 'boolean']['term'].dropna().unique().tolist()
    grp_C      = _load_term_sheet(xls, 'Attribute Terms',         'term')
    grp_D_df   = pd.read_excel(xls, 'Just Transition Terms')
    grp_D_simple = grp_D_df[grp_D_df['term_group'] != 'boolean_priority']['term'].dropna().unique().tolist()
    grp_D_bool   = grp_D_df[grp_D_df['term_group'] == 'boolean_priority']['term'].dropna().unique().tolist()
    grp_E      = _load_term_sheet(xls, 'Retirement Demand Terms', 'term')
    grp_F      = _load_term_sheet(xls, 'Forward Market Terms',    'term')
    grp_G      = _load_term_sheet(xls, 'Paradox Terms',           'term')

    records: list[dict] = []
    log.info("[QCIntel Search] Layer 1 – direct actors × Group A…")
    records += _build_records(direct_actors, grp_A, "L1_actor_x_direct", "A_market_analytics", "actor_x_term")

    log.info("[QCIntel Search] Layer 2 – Group B exact phrases…")
    records += _build_records([], grp_B_exact, "L2_methodology_exact", "C_standards_methodology", "standalone")

    log.info("[QCIntel Search] Layer 3 – Group B Boolean pairs…")
    records += _build_records([], grp_B_bool, "L3_methodology_boolean", "C_standards_methodology", "standalone")

    log.info("[QCIntel Search] Layer 4 – direct actors × Group C priority…")
    grp_C_priority = [t for t in grp_C if any(
        kw in t.lower() for kw in [
            'additionality', 'article 6', 'itmo', 'corresponding', 'bankab',
            'vcmi', 'sbti', 'high integrity', 'high-integrity', 'quality'
        ]
    )]
    records += _build_records(direct_actors, grp_C_priority, "L4_actor_x_attribute", "C_standards_methodology", "actor_x_term")

    log.info("[QCIntel Search] Layer 5 – Group D standalone…")
    records += _build_records([], grp_D_simple, "L5_just_transition_standalone", "B_primary_actor", "standalone")

    log.info("[QCIntel Search] Layer 5b – Group D Boolean pairs…")
    records += _build_records([], grp_D_bool, "L5b_just_transition_boolean", "B_primary_actor", "standalone")

    log.info("[QCIntel Search] Layer 6 – Group E standalone…")
    records += _build_records([], grp_E, "L6_retirement_demand", "A_market_analytics", "standalone")

    log.info("[QCIntel Search] Layer 6b – retirement buyers × Group E…")
    records += _build_records(buyers, grp_E, "L6b_buyer_x_retirement", "A_market_analytics", "actor_x_term")

    log.info("[QCIntel Search] Layer 7 – Group F standalone…")
    records += _build_records([], grp_F, "L7_forward_market_standalone", "A_market_analytics", "standalone")

    log.info("[QCIntel Search] Layer 7b – financiers × Group F…")
    forward_actors = cap_providers + sovereigns + offtake_buyers
    records += _build_records(forward_actors, grp_F, "L7b_financier_x_forward", "B_primary_actor", "actor_x_term")

    log.info("[QCIntel Search] Layer 8 – Group G paradox terms standalone…")
    records += _build_records([], grp_G, "L8_paradox_standalone", "A_market_analytics", "standalone")

    # Deduplicate on query string
    seen: set[str] = set()
    deduped = []
    for r in records:
        key = r["Search_Query"].strip().lower()
        if key not in seen:
            seen.add(key)
            deduped.append(r)

    df = pd.DataFrame(deduped)
    df['f_searched'] = 0
    df.to_excel(OUTPUT_SEARCH_LINKS, index=False)
    log.info(
        f"[QCIntel Search] Generated {len(df)} unique queries "
        f"across {df['Layer'].nunique()} layers → {OUTPUT_SEARCH_LINKS}"
    )


def _extract_article_metadata(driver: uc.Chrome, rng: np.random.default_rng, url: str) -> dict:
    meta = {
        "title":       "",
        "date":        "",
        "author":      "",
        "source_name": "QCIntel",
        "article_url": url,
        "snippet":     "",
    }
    try:
        driver.get(url)
        time.sleep(rng.uniform(0.5, 2.0))
        WebDriverWait(driver, rng.uniform(1.0, 3.0)).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )
    except TimeoutException:
        log.warning(f"[QCIntel Search] Timeout loading {url}")
        return meta

    for sel in ["h1.article-title", "h1.post-title", "h1.entry-title", "article h1", "h1", "title"]:
        t = safe_text(driver, sel)
        if t:
            meta["title"] = t[:300]
            break

    for sel in [
        ".news-block .news-date", ".news-date", "time[datetime]", ".article-date", ".post-date"
    ]:
        try:
            el = driver.find_element(By.CSS_SELECTOR, sel)
            # Check for an attribute first, then fallback to visible text
            dt = el.get_attribute("datetime") or el.text.strip()
            
            # Guard against picking up relative sidebar dates (e.g., "1h ago", "25min ago")
            if dt and not any(x in dt.lower() for x in ["ago", "min", "hour"]):
                meta["date"] = dt[:50]
                break
        except NoSuchElementException:
            pass

    for sel in [
        ".article-author", ".byline", ".author-name", ".author",
        "meta[name='author']", "[rel='author']",
        "span.by-author", "a[class*='author']",
    ]:
        try:
            el  = driver.find_element(By.CSS_SELECTOR, sel)
            a   = el.get_attribute("content") or el.text.strip()
            if a:
                meta["author"] = a[:200]
                break
        except NoSuchElementException:
            pass

    for sel in [
        ".article-summary", ".article-intro", ".article-excerpt",
        "article p:first-of-type", "p.lead", "p",
    ]:
        s = safe_text(driver, sel)
        if s and len(s) > 40:
            meta["snippet"] = s[:600]
            break
    return meta

def _get_top_result_links(driver: uc.Chrome, rng: np.random.default_rng, search_url: str, n: int = TOP_N_RESULTS) -> list[str]:
    links: list[str] = []
    try:
        driver.get(search_url)
        time.sleep(rng.uniform(0.5, 2.0))
        WebDriverWait(driver, rng.uniform(0.5, 3.0)).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )
    except TimeoutException:
        log.warning(f"[QCIntel Search] Timeout loading search page: {search_url}")
        raise _SessionTimeout(f"Page load timed out: {search_url}")

    candidate_selectors = [
        "a.search-result-link",
        "a.result-title",
        ".search-results a[href*='/article']",
        ".search-results a[href*='/news']",
        ".search-results a",
        "article a",
        "a[href*='qcintel.com/carbon/article']",
        "a[href*='qcintel.com/carbon/news']",
        ".card a",
        "main a[href]",
    ]
    for sel in candidate_selectors:
        els = driver.find_elements(By.CSS_SELECTOR, sel)
        candidate_links: list[str] = []
        for el in els:
            href = el.get_attribute("href") or ""
            if href.startswith("http") and (
                "/article" in href or "/news" in href
                or "/analysis" in href or "/report" in href
            ):
                if href not in candidate_links:
                    candidate_links.append(href)
        if candidate_links:
            links = candidate_links[:n]
            log.info(f"[QCIntel Search] Found {len(links)} result links via '{sel}'")
            break

    if not links:
        log.warning("[QCIntel Search] No result links found – markup may have changed.")
    return links

def _period_tag(date_str: str) -> str:
    """Infer period_tag from a date string."""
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

def save_qcintel_articles_from_search_links():
    rng = np.random.default_rng(seed=406289901)
    if not Path(OUTPUT_SEARCH_LINKS).exists():
        log.error(
            f"[QCIntel Search] {OUTPUT_SEARCH_LINKS} not found. "
            "Run save_qcintel_search_links() first."
        )
        return None

    links_df = pd.read_excel(OUTPUT_SEARCH_LINKS)
    if "f_searched" not in links_df.columns:
        links_df["f_searched"] = 0

    pending_mask  = links_df["f_searched"] == 0
    pending_count = pending_mask.sum()
    log.info(f"[QCIntel Search] {pending_count} pending | {(~pending_mask).sum()} done.")
    if pending_count == 0:
        log.info("[QCIntel Search] Nothing to do.")
        return

    seen_fingerprints: set[str] = set()
    existing_rows: list[dict]  = []
    if Path(OUTPUT_ARTICLE_METADATA).exists():
        existing_df   = pd.read_excel(OUTPUT_ARTICLE_METADATA)
        existing_rows = existing_df.to_dict("records")
        for row in existing_rows:
            fp = url_fingerprint(str(row.get("url_or_database", "")))
            seen_fingerprints.add(fp)
        log.info(f"[QCIntel Search] Loaded {len(existing_rows)} existing entries.")

    driver = build_chrome_driver()
    wait_for_login(driver, login_url="https://www.qcintel.com/client/login-step2/")

    new_rows: list[dict] = []
    source_counter = len(existing_rows) + 1
    queries_done   = 0

    try:
        for idx, row in links_df[pending_mask].iterrows():
            query      = row.get("Search_Query",    "")
            actor      = row.get("Target_Actor",    "")
            actor_id   = row.get("Actor_ID",        "")
            actor_group= row.get("Actor_Group",     "")
            term       = row.get("Indicator_Term",  "")
            layer      = row.get("Layer",           "")
            ev_family  = row.get("Evidence_Family", "")
            search_url = row.get("QCIntel_Link",    "")

            if not search_url:
                continue
            log.info(f"[QCIntel Search] Query {queries_done+1}/{pending_count} ({((queries_done+1)/pending_count):.2%}) [{layer}]: {query}")

            article_links = []
            try:
                article_links = _get_top_result_links(driver, rng, search_url, TOP_N_RESULTS)
            except _SessionTimeout:
                log.error(
                    f"[QCIntel Search] Session timed out at row {idx} — "
                    "saving progress and quitting driver."
                )
                driver.quit()
                _save_checkpoint(links_df, existing_rows, new_rows)
                log.info(
                    f"[QCIntel Search] Saved. {queries_done} queries done | "
                    f"{len(new_rows)} new articles. Re-run to resume."
                )
                return

            for art_url in article_links:
                fp = url_fingerprint(art_url)
                if fp in seen_fingerprints:
                    log.info(f"[QCIntel Search] SKIP (duplicate): {art_url}")
                    continue
                seen_fingerprints.add(fp)

                log.info(f"[QCIntel Search] Extracting: {art_url}")
                meta = _extract_article_metadata(driver, rng, art_url)

                score, matched_terms, matched_conds, matched_actors, paradox = \
                    score_relevance(meta["title"], meta["snippet"])
                action = python_recommendation(score, matched_terms)

                source_id = f"ART_{source_counter:04d}"
                source_counter += 1

                log_row = {
                    # Stage 8 standard columns
                    "source_id":                 source_id,
                    "title":                     meta["title"],
                    "date":                      meta["date"],
                    "period_tag":                _period_tag(meta["date"]),
                    "source_name":               meta["source_name"],
                    "source_type":               "market_intelligence",
                    "actor_detected":            actor,
                    "actor_type":                "",
                    "url_or_database":           art_url,
                    "relevance_score":           score,
                    "matched_terms":             "; ".join(matched_terms),
                    "matched_condition_phrases": "; ".join(matched_conds),
                    "matched_actors":            "; ".join(matched_actors),
                    "paradox_tag":               paradox,
                    "python_recommendation":     action,
                    "ai_recommendation":         "",
                    "manual_decision":           "",
                    "notes":                     "",
                    # Provenance columns
                    "actor_id":           actor_id,
                    "actor_group":        actor_group,
                    "layer":              layer,
                    "evidence_family":    ev_family,
                    "author":             meta["author"],
                    "snippet":            meta["snippet"],
                    "indicator_term":     term,
                    "topic_context":      TOPIC_CONTEXT,
                    "extracted_at":       datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                }
                new_rows.append(log_row)
                log.info(f"[QCIntel Search] SUCCESS [{source_id}] score={score} | action={action} | title='{meta['title'][:60]}'")

            links_df.at[idx, "f_searched"] = 1
            queries_done += 1

            if queries_done % 100 == 0:
                _save_checkpoint(links_df, existing_rows, new_rows)
                log.info(f"[QCIntel Search] Checkpoint saved at {queries_done} queries.")
    finally:
        driver.quit()
        _save_checkpoint(links_df, existing_rows, new_rows)
        log.info(f"[QCIntel Search] Done: {len(new_rows)} new | {len(existing_rows)+len(new_rows)} total.")
    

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



# ── update_qcintel_data helpers ────────────────────────────────────────────

# Mechanism keyword map — evaluated against matched_terms + indicator_term + snippet
_MECHANISM_KEYWORDS: list[tuple[str, list[str]]] = [
    ("coal_plant_retirement", [
        "coal retirement", "coal phase-out", "phase-out of coal", "early retirement",
        "coal-fired power plant", "cfpp", "coal decommission", "coal-to-clean",
        "vm0052", "traction", "coal phase out", "accelerated retirement",
        "coal transition credit", "transition credit",
    ]),
    ("article6", [
        "article 6", "itmo", "corresponding adjustment", "authorisation",
        "article6", "paris agreement transfer",
    ]),
    ("upstream_coal", [
        "upstream coal", "coal mine", "coal extraction", "coal reserve",
        "sterilisation", "coal sterilization", "stranded asset",
    ]),
    ("nature_based", [
        "redd+", "redd", "arr", "afforestation", "reforestation", "nature-based",
        "forest carbon", "blue carbon", "peatland", "mangrove",
    ]),
    ("general_vcm", [
        "voluntary carbon market", "vcm", "carbon credit", "carbon offset",
        "registry", "verra", "gold standard", "ic-vcm", "ccp",
    ]),
]

def _infer_mechanism_fit(row: pd.Series) -> str:
    """
    Classify the article's mechanism fit from matched_terms, indicator_term,
    and the beginning of the snippet.  First matching category wins.
    """
    text = " ".join([
        str(row.get("matched_terms",   "") or ""),
        str(row.get("indicator_term",  "") or ""),
        str(row.get("snippet",         "") or "")[:300],
        str(row.get("title",           "") or ""),
    ]).lower()

    for category, keywords in _MECHANISM_KEYWORDS:
        if any(kw in text for kw in keywords):
            return category
    return "other"


def _infer_python_relevance_reason(row: pd.Series) -> str:
    """
    Build a human-readable explanation of why Python gave the relevance score.
    Uses existing columns only — no scrape needed.
    """
    score   = row.get("relevance_score", 0)
    terms   = str(row.get("matched_terms",             "") or "")
    conds   = str(row.get("matched_condition_phrases", "") or "")
    actors  = str(row.get("matched_actors",            "") or "")
    paradox = str(row.get("paradox_tag",               "") or "")
    rec     = str(row.get("python_recommendation",     "") or "")

    parts: list[str] = []

    if terms:
        parts.append(f"Matched terms: {terms}")
    else:
        parts.append("No indicator terms matched")

    if conds:
        parts.append(f"Condition phrases: {conds}")

    if actors:
        parts.append(f"Actors detected: {actors}")

    if paradox and str(paradox).upper() not in ("FALSE", "NAN", ""):
        parts.append(f"Paradox signal: {paradox}")

    # Explain the score band
    try:
        s = float(score)
        if s >= 3:
            parts.append(f"Score {s}: high — multiple strong term matches")
        elif s == 2:
            parts.append(f"Score {s}: medium — two term matches or one strong condition phrase")
        elif s == 1:
            parts.append(f"Score {s}: low — single term match, weak signal")
        else:
            parts.append(f"Score {s}: zero — no terms matched; included for actor context only")
    except (TypeError, ValueError):
        pass

    if "duplicate" in rec:
        parts.append("Flagged as duplicate URL across queries")
    elif "no_matched" in rec:
        parts.append("Excluded: no matched terms found")

    return " | ".join(parts)


def _extract_news_body_paragraphs(driver: uc.Chrome) -> list[str]:
    """Return cleaned paragraph strings from .news-body on the current page."""
    try:
        el = driver.find_element(By.CSS_SELECTOR, ".news-body")
        html = el.get_attribute("innerHTML") or ""
        from bs4 import BeautifulSoup
        soup = BeautifulSoup(html, "html.parser")
        return [p.get_text(separator=" ", strip=True) for p in soup.find_all("p") if p.get_text(strip=True)]
    except NoSuchElementException:
        return []


def _find_evidence_excerpt(paragraphs: list[str], matched_terms: str, snippet: str) -> str:
    """
    Return the paragraph(s) that contain the most matched indicator terms.
    Falls back to the first non-byline paragraph if nothing matches.
    Maximum 600 characters returned.
    """
    if not paragraphs:
        return ""

    terms = [t.strip().lower() for t in str(matched_terms or "").split(";") if t.strip()]

    if not terms:
        # No matched terms — return the first substantive paragraph (skip QCI byline)
        for para in paragraphs:
            if len(para) > 80 and "quantum commodity" not in para.lower():
                return para[:600]
        return paragraphs[0][:600] if paragraphs else ""

    # Score each paragraph by how many matched terms it contains
    best_para, best_score = "", 0
    for para in paragraphs:
        para_lower = para.lower()
        score = sum(1 for t in terms if t in para_lower)
        if score > best_score:
            best_score, best_para = score, para

    if best_para:
        return best_para[:600]

    # Terms not in body text — fall back to snippet
    return str(snippet or "")[:600]


def _infer_main_actor(
    paragraphs: list[str],
    actor_detected: str,
    title: str,
) -> tuple[str, str]:
    """
    Returns (main_actor, actor_mention_type).

    actor_mention_type values:
      main_actor          — actor is subject of the article (title or first 2 paras)
      side_mention        — actor appears in body but not as main subject
      historical_reference— actor only appears in past-tense / historical context
      list_match_only     — actor only matched via search query, not found in body
    """
    if not actor_detected or str(actor_detected).lower() in ("nan", ""):
        return "", "list_match_only"

    actor = str(actor_detected).strip()
    actor_lower = actor.lower()
    title_lower = str(title or "").lower()

    # Check title first — strongest signal
    if actor_lower in title_lower:
        return actor, "main_actor"

    # Check first two substantive paragraphs
    body_paras = [p for p in paragraphs if "quantum commodity" not in p.lower()]
    for para in body_paras[:2]:
        if actor_lower in para.lower():
            return actor, "main_actor"

    # Check rest of body
    for para in body_paras[2:]:
        para_lower = para.lower()
        # Historical reference signals
        if actor_lower in para_lower:
            historical_signals = [
                "previously", "formerly", "in 20", "last year",
                "announced in", "said in", "back in", "at the time"
            ]
            if any(sig in para_lower for sig in historical_signals):
                return actor, "historical_reference"
            return actor, "side_mention"

    # Actor not found in body at all — was only the search query actor
    return actor, "list_match_only"


def _infer_needs_review(
    actor_mention_type: str,
    evidence_excerpt: str,
    relevance_score,
    mechanism_fit: str,
) -> tuple[str, str]:
    """
    Returns (needs_human_review: 'yes'/'no', review_priority: 'high'/'medium'/'low').
    """
    try:
        score = float(relevance_score)
    except (TypeError, ValueError):
        score = 0.0

    # Always review if no evidence excerpt could be found
    no_excerpt = not evidence_excerpt or len(evidence_excerpt.strip()) < 30

    # Priority signals
    high_signals = (
        score >= 2
        and actor_mention_type == "main_actor"
        and mechanism_fit in ("coal_plant_retirement", "article6")
    )
    medium_signals = (
        score >= 1
        or actor_mention_type in ("main_actor", "side_mention")
        or mechanism_fit != "other"
    )

    if no_excerpt or actor_mention_type == "list_match_only":
        return "yes", "low"

    if high_signals:
        return "yes", "high"

    if medium_signals:
        return "yes", "medium"

    return "no", "low"


# ── New columns initialiser ────────────────────────────────────────────────

_NEW_COLS = [
    "python_relevance_reason",
    "main_actor",
    "actor_mention_type",
    "mechanism_fit",
    "evidence_excerpt",
    "needs_human_review",
    "review_priority",
]

def _ensure_new_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Add new columns with empty strings if they don't exist yet."""
    for col in _NEW_COLS:
        if col not in df.columns:
            df[col] = ""
    return df


def _row_needs_update(row: pd.Series) -> bool:
    """
    Return True if the row still needs scraping.
    A row is complete when evidence_excerpt is populated AND date is a real date.
    """
    excerpt = str(row.get("evidence_excerpt", "") or "").strip()
    date    = str(row.get("date",             "") or "").strip()
    date_ok = date and date != "nan" and not any(x in date.lower() for x in ["ago", "min", "hour"])
    return not excerpt or not date_ok


def update_qcintel_data():
    rng = np.random.default_rng(seed=406289901)

    if not Path(OUTPUT_ARTICLE_METADATA).exists():
        log.error(f"[Temp Update] {OUTPUT_ARTICLE_METADATA} not found. Please run the main scraper first.")
        return

    df = pd.read_excel(OUTPUT_ARTICLE_METADATA)
    if "url_or_database" not in df.columns:
        log.error("[Temp Update] Column 'url_or_database' missing from metadata sheet.")
        return

    df = _ensure_new_columns(df)

    # ── Compute no-scrape columns immediately for all rows ─────────────────
    log.info("[Temp Update] Computing no-scrape columns (python_relevance_reason, mechanism_fit, review fields) ...")
    for idx, row in df.iterrows():
        df.at[idx, "python_relevance_reason"] = _infer_python_relevance_reason(row)
        df.at[idx, "mechanism_fit"]           = _infer_mechanism_fit(row)

    total_rows   = len(df)
    pending_idxs = [i for i, row in df.iterrows() if _row_needs_update(row)]
    log.info(
        f"[Temp Update] {len(pending_idxs)} rows need scraping (date or evidence_excerpt missing) | "
        f"{total_rows - len(pending_idxs)} already complete."
    )

    if not pending_idxs:
        # Still compute review fields for all rows even if no scraping needed
        for idx, row in df.iterrows():
            needs, priority = _infer_needs_review(
                str(row.get("actor_mention_type", "")),
                str(row.get("evidence_excerpt",   "")),
                row.get("relevance_score", 0),
                str(row.get("mechanism_fit",       "")),
            )
            df.at[idx, "needs_human_review"] = needs
            df.at[idx, "review_priority"]    = priority
        df.to_excel(OUTPUT_ARTICLE_METADATA, index=False)
        log.info("[Temp Update] No scraping required. Columns saved.")
        return

    driver = build_chrome_driver()
    try:
        wait_for_login(driver, login_url="https://www.qcintel.com/client/login-step2/")

        for position, idx in enumerate(pending_idxs, start=1):
            row = df.iloc[idx] if isinstance(idx, int) else df.loc[idx]
            url   = str(row.get("url_or_database", "") or "")
            title = str(row.get("title",           "") or "")

            if not url.startswith("http"):
                continue

            log.info(f"[Temp Update] [{position}/{len(pending_idxs)}] {title[:70]}")

            try:
                driver.get(url)
                time.sleep(rng.uniform(0.5, 2.0))
                WebDriverWait(driver, 3).until(
                    EC.presence_of_element_located((By.TAG_NAME, "body"))
                )

                # ── Session expiry check ───────────────────────────────────
                if "/login" in driver.current_url or "login-step2" in driver.current_url:
                    log.warning("[Temp Update] Session expired — pausing for re-login.")
                    print("\n" + "=" * 60)
                    print("  Session expired. Please log in again in Chrome,")
                    print("  then press  ENTER  to resume ...")
                    print("=" * 60 + "\n")
                    input()

                paragraphs = _extract_news_body_paragraphs(driver)

                # ── 1. Publish date ────────────────────────────────────────
                current_date = str(df.at[idx, "date"] or "")
                date_missing = (
                    not current_date or current_date == "nan"
                    or any(x in current_date.lower() for x in ["ago", "min", "hour"])
                )
                if date_missing:
                    dt = ""
                    # Primary: .news-date with class 'd' (full date, not relative)
                    for sel in ["div.news-date.d", ".news-date", "time[datetime]"]:
                        try:
                            el  = driver.find_element(By.CSS_SELECTOR, sel)
                            val = el.get_attribute("datetime") or el.text.strip()
                            if val and not any(x in val.lower() for x in ["ago", "min", "hour"]):
                                dt = val
                                break
                        except NoSuchElementException:
                            pass
                    if dt:
                        df.at[idx, "date"]       = dt[:50]
                        df.at[idx, "period_tag"] = _period_tag(dt)
                        log.info(f"[Temp Update]   date → {dt}")
                    else:
                        log.warning(f"[Temp Update]   date not found on page")

                # ── 2. evidence_excerpt ────────────────────────────────────
                excerpt = _find_evidence_excerpt(
                    paragraphs,
                    str(row.get("matched_terms", "") or ""),
                    str(row.get("snippet",       "") or ""),
                )
                df.at[idx, "evidence_excerpt"] = excerpt
                log.info(f"[Temp Update]   excerpt → {excerpt[:80]}..." if excerpt else "[Temp Update]   excerpt not found")

                # ── 3. main_actor + actor_mention_type ────────────────────
                main_actor, mention_type = _infer_main_actor(
                    paragraphs,
                    str(row.get("actor_detected", "") or ""),
                    title,
                )
                df.at[idx, "main_actor"]        = main_actor
                df.at[idx, "actor_mention_type"] = mention_type
                log.info(f"[Temp Update]   actor → {main_actor!r} ({mention_type})")

                # ── 4. needs_human_review + review_priority ────────────────
                needs, priority = _infer_needs_review(
                    mention_type,
                    excerpt,
                    row.get("relevance_score", 0),
                    str(df.at[idx, "mechanism_fit"]),
                )
                df.at[idx, "needs_human_review"] = needs
                df.at[idx, "review_priority"]    = priority

            except TimeoutException:
                log.warning(f"[Temp Update] Timeout for: {url}")
            except Exception as row_err:
                log.error(f"[Temp Update] Error at row {idx}: {row_err}")

            # Checkpoint every 10 rows
            if position % 10 == 0:
                df.to_excel(OUTPUT_ARTICLE_METADATA, index=False)
                log.info(f"[Temp Update] Checkpoint saved at {position}/{len(pending_idxs)}.")

    finally:
        df.to_excel(OUTPUT_ARTICLE_METADATA, index=False)
        driver.quit()
        log.info(f"[Temp Update] Done. Saved → {OUTPUT_ARTICLE_METADATA}")

def download_qcintel_article_contents():
    rng = np.random.default_rng(seed=406289901)
    output_dir = Path("data/qcintel_content")
    output_dir.mkdir(parents=True, exist_ok=True)

    if not Path(OUTPUT_ARTICLE_METADATA).exists():
        log.error(f"[Content Downloader] {OUTPUT_ARTICLE_METADATA} not found.")
        return

    df = pd.read_excel(OUTPUT_ARTICLE_METADATA)
    if "url_or_database" not in df.columns or "title" not in df.columns:
        log.error("[Content Downloader] Missing 'url_or_database' or 'title' columns.")
        return

    valid_rows = []
    for idx, row in df.iterrows():
        url = row.get("url_or_database", "")
        title = row.get("title", "")
        if isinstance(url, str) and url.startswith("http") and isinstance(title, str) and title.strip():
            clean_title = re.sub(r'[\\/*?:"<>|]', "", title.strip())
            id = row.get("source_id", "")
            file_path = output_dir / f"{id}_{clean_title}.txt"
            
            if not file_path.exists():
                valid_rows.append((idx, url, file_path))

    if not valid_rows:
        log.info("[Content Downloader] All articles already exist in folder. Nothing to download!")
        return

    log.info(f"[Content Downloader] Found {len(valid_rows)} missing articles to download.")
    driver = build_chrome_driver()
    try:
        wait_for_login(driver, login_url="https://www.qcintel.com/client/login-step2/")

        for idx, url, file_path in valid_rows:
            log.info(f"[Content Downloader] Scraping: {url}")
            try:
                driver.get(url)
                time.sleep(rng.uniform(0.5, 2.0)) # Polite scraping delay
                
                # Wait until body is present
                WebDriverWait(driver, 3).until(
                    EC.presence_of_element_located((By.TAG_NAME, "body"))
                )

                # Step 3: Extract text contents inside class="news-body"
                try:
                    news_body_element = driver.find_element(By.CSS_SELECTOR, ".news-body")
                    article_text = news_body_element.text.strip()
                    
                    if article_text:
                        # Save the text into the file path
                        file_path.write_text(article_text, encoding="utf-8")
                        log.info(f"[Content Downloader] SAVED -> {file_path.name}")
                    else:
                        log.warning(f"[Content Downloader] Element '.news-body' was empty for: {url}")
                        
                except NoSuchElementException:
                    log.error(f"[Content Downloader] Could not find '.news-body' element on page: {url}")

            except TimeoutException:
                log.warning(f"[Content Downloader] Timeout loading page: {url}")
            except Exception as e:
                log.error(f"[Content Downloader] Error processing row {idx}: {e}")

    finally:
        driver.quit()
        log.info("[Content Downloader] Execution finished.")