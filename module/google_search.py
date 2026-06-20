from datetime import datetime
from bs4 import BeautifulSoup
import itertools
import os
import pandas as pd
from pathlib import Path
import random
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
    build_chrome_driver, url_fingerprint, score_relevance,
    is_zero_results_page, python_recommendation,
)
log = logger("google_app")

INPUT_FILE               = 'data/search_terms.xlsx'
OUTPUT_SEARCH_LINKS      = "data/search/google_search_links.xlsx"
OUTPUT_ARTICLE_METADATA  = "data/google_market_sentiment_articles.xlsx"

TOP_N_RESULTS    = 5
CHECKPOINT_EVERY = 100
TOPIC_CONTEXT = (
    "market sentiment for carbon credit transition, coal phase-out credits, "
    "transition finance, voluntary carbon market integrity, Article 6, "
    "coal-to-clean, energy transition credits"
)

PERIODS = [
    {
        "tag":          "2024_2026_full",
        "date_filter":  "after:2023-12-31 before:2026-07-01",
    },
    {
        "tag":          "2026_Q1",
        "date_filter":  "after:2025-12-31 before:2026-04-01",
    },
    {
        "tag":          "2026_Q2",
        "date_filter":  "after:2026-03-31 before:2026-07-01",
    },
]

# ── Actor group definitions (mirrors qcintel_search.py) ───────────────────
BUYER_GROUPS = {
    "AO_2024_top_retirement_buyers",
    "AO_2025_top_retirement_buyers",
    "Quantum_2024_top_retirement_buyers",
    "Quantum_2025_top_retirement_buyers",
    "Quantum_2026_Q1_top_retirement_buyers",
}
OFFTAKE_BUYER_GROUPS  = {"Quantum_2025_top_offtake_buyers"}
INTERMEDIARY_GROUPS   = {
    "Quantum_2024_intermediaries",
    "Quantum_2026_Q1_intermediaries",
}
CAPITAL_PROVIDER_GROUPS = {"capital_provider", "transition_credit_purposive"}
SOVEREIGN_GROUPS        = {"sovereign_buyer_public_procurer"}

# Standard Google exclusion tokens appended to every actor/domain query
_EXCLUSIONS = '-"anonymous commenter" -"generic carbon credit" -site:twitter.com'


def _generate_google_url(query: str) -> str:
    return f"https://www.google.com/search?q={urllib.parse.quote(query)}"

def _load_term_sheet(xls: pd.ExcelFile, sheet: str, col: str) -> list[str]:
    try:
        return pd.read_excel(xls, sheet)[col].dropna().unique().tolist()
    except Exception as e:
        log.warning(f"[Google Search] Could not load '{sheet}'['{col}']: {e}")
        return []

def _actors_by_group(actor_df: pd.DataFrame, groups: set) -> list[dict]:
    mask = actor_df['actor_group'].isin(groups)
    return (
        actor_df[mask][['actor_id', 'actor_name', 'actor_group']]
        .dropna(subset=['actor_name'])
        .to_dict('records')
    )

def _period_tag(date_str: str) -> str:
    """Infer period_tag from a date string."""
    if not date_str:
        return "2024_2026_full"
    s = str(date_str)[:10]
    if s >= "2026-04-01":
        return "2026_Q2_partial"
    if s >= "2026-01-01":
        return "2026_Q1"
    if s >= "2024-01-01":
        return "2024_2026_full"
    return "foundational_pre_2024"

def _build_actor_records(actors: list[dict], terms: list[str], layer: str, evidence_family: str, period: dict, use_quoted_cooccurrence: bool = True,) -> list[dict]:
    """Generate actor × term query records for one overlay period."""
    records = []
    for actor, term in itertools.product(actors, terms):
        if use_quoted_cooccurrence:
            # Google quoted co-occurrence style: "Actor" "term"
            query = f'"{actor["actor_name"]}" "{term}" {period["date_filter"]} {_EXCLUSIONS}'
        else:
            query = f'"{actor["actor_name"]}" "{term}" {period["date_filter"]} {_EXCLUSIONS}'
        records.append({
            "Layer":           layer,
            "Evidence_Family": evidence_family,
            "Period_Tag":      period["tag"],
            "Actor_ID":        actor["actor_id"],
            "Target_Actor":    actor["actor_name"],
            "Actor_Group":     actor["actor_group"],
            "Indicator_Term":  term,
            "Full_Query":      query,
            "Protocol":        f"Google quoted co-occurrence | {period['tag']}",
            "Browser_URL":     _generate_google_url(query),
        })
    return records

def _build_standalone_records(terms: list[str], layer: str, evidence_family: str, period: dict,) -> list[dict]:
    """Generate standalone term queries (no actor) for one overlay period."""
    records = []
    for term in terms:
        # Standalone: quoted phrase search
        query = f'"{term}" {period["date_filter"]} {_EXCLUSIONS}'
        records.append({
            "Layer":           layer,
            "Evidence_Family": evidence_family,
            "Period_Tag":      period["tag"],
            "Actor_ID":        "",
            "Target_Actor":    "",
            "Actor_Group":     "",
            "Indicator_Term":  term,
            "Full_Query":      query,
            "Protocol":        f"Google standalone phrase | {period['tag']}",
            "Browser_URL":     _generate_google_url(query),
        })
    return records

def _build_domain_records(domains: list[str], terms: list[str], layer: str, evidence_family: str, period: dict,) -> list[dict]:
    """Generate site: scoped official-document queries."""
    records = []
    for domain, term in itertools.product(domains, terms):
        query = f'site:{domain} "{term}" {period["date_filter"]}'
        records.append({
            "Layer":           layer,
            "Evidence_Family": evidence_family,
            "Period_Tag":      period["tag"],
            "Actor_ID":        "",
            "Target_Actor":    domain,
            "Actor_Group":     "official_domain",
            "Indicator_Term":  term,
            "Full_Query":      query,
            "Protocol":        f"Google site: official | {period['tag']}",
            "Browser_URL":     _generate_google_url(query),
        })
    return records

def save_google_search_links():
    if not os.path.exists(INPUT_FILE):
        log.error(f"[Google Search] {INPUT_FILE} not found.")
        return

    xls = pd.ExcelFile(INPUT_FILE)

    # ── Load actor list ────────────────────────────────────────────────────
    actor_df = pd.read_excel(xls, 'Actor Terms')
    actor_df = actor_df[
        actor_df['actor_name'].notna() &
        ~actor_df['actor_name'].astype(str).str.startswith('[to come')
    ]

    direct_actors   = actor_df[~actor_df['actor_group'].isin(INTERMEDIARY_GROUPS)]
    direct_actors   = direct_actors[['actor_id', 'actor_name', 'actor_group']].dropna(subset=['actor_name']).to_dict('records')
    buyers          = _actors_by_group(actor_df, BUYER_GROUPS)
    offtake_buyers  = _actors_by_group(actor_df, OFFTAKE_BUYER_GROUPS)
    cap_providers   = _actors_by_group(actor_df, CAPITAL_PROVIDER_GROUPS)
    sovereigns      = _actors_by_group(actor_df, SOVEREIGN_GROUPS)
    forward_actors  = cap_providers + sovereigns + offtake_buyers

    log.info(
        f"[Google Search] Actors — total direct:{len(direct_actors)} "
        f"buyers:{len(buyers)} forward:{len(forward_actors)}"
    )

    # ── Load term groups ───────────────────────────────────────────────────
    grp_A      = _load_term_sheet(xls, 'Direct Terms',            'term')

    grp_B_df   = pd.read_excel(xls, 'Named Methodology Terms')
    grp_B_exact = grp_B_df[grp_B_df['search_type'] == 'exact']['term'].dropna().unique().tolist()
    grp_B_bool  = grp_B_df[grp_B_df['search_type'] == 'boolean']['term'].dropna().unique().tolist()

    grp_C      = _load_term_sheet(xls, 'Attribute Terms',         'term')
    grp_C_priority = [t for t in grp_C if any(
        kw in t.lower() for kw in [
            'additionality', 'article 6', 'itmo', 'corresponding', 'bankab',
            'vcmi', 'sbti', 'high integrity', 'high-integrity', 'quality'
        ]
    )]

    grp_D_df     = pd.read_excel(xls, 'Just Transition Terms')
    grp_D_simple = grp_D_df[grp_D_df['term_group'] != 'boolean_priority']['term'].dropna().unique().tolist()
    grp_D_bool   = grp_D_df[grp_D_df['term_group'] == 'boolean_priority']['term'].dropna().unique().tolist()

    grp_E = _load_term_sheet(xls, 'Retirement Demand Terms', 'term')
    grp_F = _load_term_sheet(xls, 'Forward Market Terms',    'term')

    # Group G (Paradox Terms) — graceful fallback if sheet not present
    try:
        grp_G = _load_term_sheet(xls, 'Paradox Terms', 'term')
    except Exception:
        grp_G = []

    # Official search domains
    domains_df = pd.read_excel(xls, 'Search Domains')
    domains    = domains_df['domain'].dropna().unique().tolist()

    full_period = PERIODS[0]
    records: list[dict] = []

    log.info("[Google Search] L1 – direct actors × Group A …")
    for period in PERIODS:
        records += _build_actor_records(
            direct_actors, grp_A, "L1_actor_x_direct", "A_market_analytics", period
        )
    log.info("[Google Search] L2 – Group B exact phrases …")
    records += _build_standalone_records(
        grp_B_exact, "L2_methodology_exact", "C_standards_methodology", full_period
    )

    log.info("[Google Search] L3 – Group B Boolean pairs …")
    # Boolean pair terms already contain AND syntax; use as-is with date filter
    for term in grp_B_bool:
        query = f'{term} {full_period["date_filter"]} {_EXCLUSIONS}'
        records.append({
            "Layer":           "L3_methodology_boolean",
            "Evidence_Family": "C_standards_methodology",
            "Period_Tag":      full_period["tag"],
            "Actor_ID":        "",
            "Target_Actor":    "",
            "Actor_Group":     "",
            "Indicator_Term":  term,
            "Full_Query":      query,
            "Protocol":        f"Google Boolean | {full_period['tag']}",
            "Browser_URL":     _generate_google_url(query),
        })

    log.info("[Google Search] L4 – direct actors × Group C priority …")
    records += _build_actor_records(
        direct_actors, grp_C_priority, "L4_actor_x_attribute",
        "C_standards_methodology", full_period
    )
    log.info("[Google Search] L5 – Group D just-transition standalone …")
    records += _build_standalone_records(
        grp_D_simple, "L5_just_transition_standalone", "B_primary_actor", full_period
    )

    log.info("[Google Search] L5b – Group D Boolean pairs …")
    for term in grp_D_bool:
        query = f'{term} {full_period["date_filter"]} {_EXCLUSIONS}'
        records.append({
            "Layer":           "L5b_just_transition_boolean",
            "Evidence_Family": "B_primary_actor",
            "Period_Tag":      full_period["tag"],
            "Actor_ID":        "",
            "Target_Actor":    "",
            "Actor_Group":     "",
            "Indicator_Term":  term,
            "Full_Query":      query,
            "Protocol":        f"Google Boolean | {full_period['tag']}",
            "Browser_URL":     _generate_google_url(query),
        })

    log.info("[Google Search] L6 – Group E retirement standalone …")
    records += _build_standalone_records(
        grp_E, "L6_retirement_demand", "A_market_analytics", full_period
    )
    log.info("[Google Search] L6b – buyers × Group E …")
    for period in PERIODS:
        records += _build_actor_records(
            buyers, grp_E, "L6b_buyer_x_retirement", "A_market_analytics", period
        )

    log.info("[Google Search] L7 – Group F forward standalone …")
    records += _build_standalone_records(
        grp_F, "L7_forward_market_standalone", "A_market_analytics", full_period
    )
    log.info("[Google Search] L7b – forward actors × Group F …")
    for period in PERIODS:
        records += _build_actor_records(
            forward_actors, grp_F, "L7b_financier_x_forward", "B_primary_actor", period
        )

    if grp_G:
        log.info("[Google Search] L8 – Group G paradox standalone …")
        records += _build_standalone_records(
            grp_G, "L8_paradox_standalone", "A_market_analytics", full_period
        )

    log.info("[Google Search] L9 – official site: domain searches …")
    priority_terms = [
        t for t in grp_A if any(kw in t.lower() for kw in [
            "transition credit", "coal retirement", "coal decommissioning",
            "coal phase", "vm0052", "traction", "just coal"
        ])
    ] + grp_B_exact[:10]  # top exact methodology terms
    records += _build_domain_records(
        domains, priority_terms, "L9_domain_official",
        "C_standards_methodology", full_period
    )

    seen: set[str] = set()
    deduped = []
    for r in records:
        key = r["Full_Query"].strip().lower()
        if key not in seen:
            seen.add(key)
            deduped.append(r)

    df = pd.DataFrame(deduped)
    df.to_excel(OUTPUT_SEARCH_LINKS, index=False)
    log.info(f"[Google Search] Generated {len(df)} unique queries across {df['Layer'].nunique()} layers → {OUTPUT_SEARCH_LINKS}")


_GOOGLE_NAV_BLOCKLIST = [
    "google.com/search",
    "google.com/preferences",
    "google.com/intl",
    "google.com/webhp",
    "google.com/advanced_search",
    "accounts.google.com",
    "support.google.com",
    "maps.google.com",
    "translate.google.com",
    "webcache.googleusercontent.com",
    "#",
    "javascript:",
]

def _is_valid_result_url(href: str) -> bool:
    if not href or not href.startswith("http"):
        return False
    if any(blocked in href for blocked in _GOOGLE_NAV_BLOCKLIST):
        return False
    return True

def _dismiss_consent_if_present(driver: uc.Chrome) -> None:
    try:
        btn = WebDriverWait(driver, 1).until(
            EC.element_to_be_clickable(
                (By.XPATH, '//button[contains(., "Accept") or contains(., "Agree") or contains(., "I agree")]')
            )
        )
        btn.click()
        time.sleep(0.5)
        log.info("[Google Search] Dismissed consent banner.")
    except TimeoutException:
        pass

def _parse_results_from_page(driver: uc.Chrome, actor: str, actor_id: str, actor_group: str, term: str, layer: str, evidence_family: str, period_tag: str, n: int, seen_fingerprints: set, source_counter: int,) -> list[dict]:
    rows = []
    html = driver.page_source
    soup = BeautifulSoup(html, "html.parser")
    seen_in_batch: set[str] = set()

    title_anchors = [
        a for a in soup.find_all("a", href=True)
        if a.find("h3") and _is_valid_result_url(a.get("href", ""))
    ]

    for a in title_anchors:
        if len(rows) >= n:
            break

        href = a.get("href", "")
        fp   = url_fingerprint(href)

        if fp in seen_fingerprints or fp in seen_in_batch:
            log.info(f"[Google Search] SKIP (duplicate): {href[:80]}")
            continue
        seen_in_batch.add(fp)

        # ── Title ─────────────────────────────────────────────────────────
        h3    = a.find("h3")
        title = h3.get_text(strip=True)[:300] if h3 else ""

        # ── Walk up to the result card container ───────────────────────────
        card = a
        for _ in range(6):
            card = card.parent
            if not card or card.name in ("body", "html"):
                break
            if card.name == "div" and card.get("class"):
                cls = " ".join(card.get("class", []))
                if "g " in cls or cls.strip() == "g" or "tF2Cxc" in cls or "MjjYud" in cls:
                    break

        # ── Source / domain ───────────────────────────────────────────────
        source_name = ""
        cite = card.find("cite") if card else None
        if cite:
            source_name = cite.get_text(strip=True)[:200]
        if not source_name:
            m = re.search(r'https?://(?:www\.)?([^/]+)', href)
            if m:
                source_name = m.group(1)

        # ── Date ──────────────────────────────────────────────────────────
        date = ""
        if card:
            for date_sel in ["span.LEwnzc", "span.r0bn4c", "span.f", ".ZE0LJd span"]:
                d_el = card.select_one(date_sel)
                if d_el:
                    date = d_el.get_text(strip=True)[:50]
                    break
        if not date and card:
            m = re.search(
                r'\b(\d{4}[-/]\d{2}[-/]\d{2}|\w+ \d{1,2},? \d{4})\b',
                card.get_text()
            )
            if m:
                date = m.group(1)[:50]

        # ── Snippet ───────────────────────────────────────────────────────
        snippet = ""
        if card:
            for snip_sel in [
                "[data-sncf]", "div.VwiC3b", "div.s3v9rd",
                "span.aCOpRe", "div.IsZvec", "div.lEBKkf",
            ]:
                snip_el = card.select_one(snip_sel)
                if snip_el:
                    snippet = snip_el.get_text(strip=True)[:600]
                    break
        if not snippet and card:
            all_text = card.get_text(separator=" ", strip=True)
            snippet  = all_text.replace(title, "").strip()[:600]

        # ── Relevance scoring (5-tuple: score, terms, conds, actors, paradox)
        score, matched_terms, matched_conds, matched_actors, paradox = \
            score_relevance(title, snippet)
        action = python_recommendation(score, matched_terms)

        source_id = f"ART_{source_counter:04d}"
        source_counter += 1
        seen_fingerprints.add(fp)

        rows.append({
            # Stage 8 standard columns
            "source_id":                 source_id,
            "title":                     title,
            "date":                      date,
            "period_tag":                _period_tag(date) if date else period_tag,
            "source_name":               source_name,
            "source_type":               f"web_search_{layer.lower().replace('-', '_')}",
            "actor_detected":            actor,
            "actor_type":                "",        # populated downstream via actor_list
            "query_used":                f'"{actor}" AND "{term}"' if actor else f'"{term}"',
            "url_or_database":           href,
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
            "evidence_family":    evidence_family,
            "author":             "",        # not available on SERP
            "snippet":            snippet,
            "indicator_term":     term,
            "topic_context":      TOPIC_CONTEXT,
            "extracted_at":       datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        })
        log.info(f"[Google Search] OK [{source_id}] score={score} | action={action} | '{title[:60]}'")
    return rows

def _save_checkpoint(links_df: pd.DataFrame, new_rows: list, existing_rows: list) -> None:
    links_df.to_excel(OUTPUT_SEARCH_LINKS, index=False)
    all_rows = existing_rows + new_rows
    if all_rows:
        out_df = pd.DataFrame(all_rows)
        stage8_cols = [
            "source_id", "title", "date", "period_tag", "source_name", "source_type",
            "actor_detected", "actor_type", "query_used", "url_or_database",
            "relevance_score", "matched_terms", "matched_condition_phrases",
            "matched_actors", "paradox_tag", "python_recommendation",
            "ai_recommendation", "manual_decision", "notes",
        ]
        extra_cols = [c for c in out_df.columns if c not in stage8_cols]
        out_df = out_df.reindex(columns=stage8_cols + extra_cols)
        out_df.to_excel(OUTPUT_ARTICLE_METADATA, index=False)
        log.info(f"[Google Search] Checkpoint saved: {len(new_rows)} new rows | {len(out_df)} total articles.")

def save_google_articles_from_search_links():
    if not Path(OUTPUT_SEARCH_LINKS).exists():
        log.error(
            f"[Google Search] {OUTPUT_SEARCH_LINKS} not found. "
            "Run save_google_search_links() first."
        )
        return None

    # ── Load link file; add flag column if missing (backward compat) ───────
    links_df = pd.read_excel(OUTPUT_SEARCH_LINKS)
    if "f_searched" not in links_df.columns:
        links_df["f_searched"] = 0
        log.info("[Google Search] f_searched column added to link file.")

    pending_mask  = links_df["f_searched"] == 0
    pending_count = pending_mask.sum()
    log.info(
        f"[Google Search] {pending_count} pending queries "
        f"(skipping {(~pending_mask).sum()} already done)."
    )
    if pending_count == 0:
        log.info("[Google Search] Nothing to do — all queries already searched.")
        return None

    seen_fingerprints: set[str] = set()
    existing_rows: list[dict]   = []
    if Path(OUTPUT_ARTICLE_METADATA).exists():
        existing_df   = pd.read_excel(OUTPUT_ARTICLE_METADATA)
        existing_rows = existing_df.to_dict("records")
        for row in existing_rows:
            seen_fingerprints.add(url_fingerprint(str(row.get("url_or_database", ""))))
        log.info(f"[Google Search] {len(existing_rows)} existing article entries loaded.")

    # ── Main loop ──────────────────────────────────────────────────────────
    new_rows: list[dict]   = []
    source_counter         = len(existing_rows) + 1
    queries_this_session   = 0
    driver                 = build_chrome_driver()

    try:
        for idx, row in links_df[pending_mask].iterrows():
            actor        = row.get("Target_Actor",    "")
            actor_id     = row.get("Actor_ID",        "")
            actor_group  = row.get("Actor_Group",     "")
            term         = row.get("Indicator_Term",  "")
            layer        = row.get("Layer",           "")
            ev_family    = row.get("Evidence_Family", "")
            period_tag   = row.get("Period_Tag",      "2024_2026_full")
            search_url   = row.get("Browser_URL",     "")
            if not search_url:
                links_df.at[idx, "f_searched"] = 1
                continue

            log.info(f"[Google Search] Query {queries_this_session + 1} (row {idx}) [{layer}|{period_tag}]: actor='{actor}' term='{term}'")
            try:
                driver.get(search_url)
                time.sleep(0.5)
                WebDriverWait(driver, 2).until(
                    EC.presence_of_element_located((By.TAG_NAME, "body"))
                )
            except TimeoutException:
                log.warning(f"[Google Search] Timeout: {search_url}")
                continue

            _dismiss_consent_if_present(driver)
            if "sorry/index" in driver.current_url or "consent.google" in driver.current_url:
                log.warning("[Google Search] CAPTCHA detected — pausing for manual solve.")
                print("\n" + "=" * 60)
                print("  Google CAPTCHA detected.")
                print("  Solve it in the browser, then press ENTER to continue.")
                print("=" * 60 + "\n")
                input()

            if is_zero_results_page(driver):
                log.info("[Google Search] Zero results – skipping.")
            else:
                batch = _parse_results_from_page(
                    driver,
                    actor, actor_id, actor_group,
                    term, layer, ev_family, period_tag,
                    TOP_N_RESULTS,
                    seen_fingerprints, source_counter,
                )
                source_counter += len(batch)
                new_rows.extend(batch)

            # ── Mark row as done ───────────────────────────────────────────
            links_df.at[idx, "f_searched"] = 1
            queries_this_session += 1

            # ── Checkpoint every CHECKPOINT_EVERY queries ──────────────────
            if queries_this_session % CHECKPOINT_EVERY == 0:
                log.info(
                    f"[Google Search] Checkpoint at {queries_this_session} queries "
                    "— saving and recycling driver …"
                )
                _save_checkpoint(links_df, new_rows, existing_rows)
                driver.quit()
                log.info("[Google Search] Driver closed. Waiting 2 s before reopening …")
                time.sleep(2)
                driver = build_chrome_driver()
                log.info("[Google Search] Fresh driver ready. Resuming …")
            else:
                time.sleep(random.uniform(0.5, 2.0))
    finally:
        try:
            driver.quit()
        except Exception:
            pass

    log.info("[Google Search] Final save …")
    _save_checkpoint(links_df, new_rows, existing_rows)
    log.info(f"[Google Search] Complete. {queries_this_session} queries run | {len(new_rows)} new articles | {len(existing_rows) + len(new_rows)} total.")
