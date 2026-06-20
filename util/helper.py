import hashlib
import re

import undetected_chromedriver as uc
from selenium.webdriver.common.by import By
from selenium.common.exceptions import (
    NoSuchElementException,
)

from util import logger
log = logger()

_GROUP_A: list[tuple[str, re.Pattern]] = [(label, re.compile(pattern, re.I)) for label, pattern in [
    ("transition credit(s)",               r"\btransition credits?\b"),
    ("energy transition credit(s)",        r"\benergy transition credits?\b"),
    ("coal transition credit(s)",          r"\bcoal transition credits?\b"),
    ("coal phaseout credit(s)",            r"\bcoal\s*phase-?out credits?\b"),
    ("coal-to-clean credit(s)",            r"\bcoal[- ]to[- ]clean credits?\b"),
    ("high-integrity transition credit(s)",r"\bhigh[- ]integrity transition credits?\b"),
    ("transition credit methodology",      r"\btransition credit methodology\b"),
    ("transition credit pilot",            r"\btransition credit pilot\b"),
    ("transition credit demand",           r"\btransition credit demand\b"),
    ("transition credit offtake",          r"\btransition credit offtake\b"),
    ("transition credit procurement",      r"\btransition credit procurement\b"),
    ("coal retirement carbon credit(s)",   r"\bcoal retirement carbon credits?\b"),
    ("coal plant retirement carbon credit(s)", r"\bcoal plant retirement carbon credits?\b"),
    ("early coal retirement",              r"\bearly coal retirement\b"),
    ("early retirement of coal",           r"\bearly retirement of coal\b"),
    ("accelerated coal retirement",        r"\baccelerated (coal retirement|retirement of coal)\b"),
    ("carbon credits for coal retirement", r"\bcarbon (credits?|finance) for coal retirement\b"),
    ("coal decommissioning",               r"\bcoal (plant |power plant )?decommissioning\b"),
    ("coal plant shutdown",                r"\bcoal (plant |power plant )?shut[- ]?down\b"),
    ("coal phase-out",                     r"\bcoal\s*phase[- ]?out\b"),
    ("phase-out of coal-fired power plants",r"\bphase[- ]?out of coal[- ]fired power plants\b"),
    ("fossil fuel phase-out carbon finance",r"\bfossil fuel (generator )?phase[- ]?out (carbon finance|methodology)\b"),
    ("coal-to-renewables carbon credits",  r"\bcoal[- ]to[- ]renewables? carbon credits?\b"),
    ("coal retirement renewable replacement",r"\bcoal (plant )?(closure|retirement) renewable replacement\b"),
]]

# ── Group B: named methodologies and initiatives ──────────────────────────────
_GROUP_B: list[tuple[str, re.Pattern]] = [(label, re.compile(pattern, re.I)) for label, pattern in [
    ("VM0052",                             r"\bVM0052\b"),
    ("Verra coal retirement methodology",  r"\bVerra (VM0052|coal retirement|accelerated retirement)\b"),
    ("Gold Standard JUST Coal Decommissioning", r"\bGold Standard (JUST Coal Decommissioning|coal decommissioning|coal phaseout)\b"),
    ("JUST Coal Decommissioning",          r"\bJUST Coal Decommissioning\b"),
    ("TRACTION",                           r"\bTRACTION\b"),
    ("Coal to Clean Credit Initiative",    r"\b(CCCI|Coal to Clean Credit Initiative)\b"),
    ("Rockefeller transition credits",     r"\bRockefeller.{0,30}(transition credits?|carbon credits?)\b"),
    ("GFANZ coal phase-out",               r"\bGFANZ.{0,30}(coal|phase[- ]?out)\b"),
    ("managed coal phase-out",             r"\bmanaged (phaseout|phase[- ]?out) (of )?coal\b"),
    ("ICVCM",                              r"\bICVCM\b"),
    ("CORSIA",                             r"\bCORSIA\b"),
    ("MAS transition credits",             r"\bMAS.{0,40}transition credits?\b"),
]]

# ── Group C: underlying attribute / integrity terms ───────────────────────────
_GROUP_C: list[tuple[str, re.Pattern]] = [(label, re.compile(pattern, re.I)) for label, pattern in [
    ("high integrity carbon credits",      r"\bhigh[- ]integrity carbon credits?\b"),
    ("carbon credit quality",              r"\bcarbon credit (quality|integrity)\b"),
    ("voluntary carbon market integrity",  r"\bvoluntary carbon market integrity\b"),
    ("additionality",                      r"\badditionality\b"),
    ("credible baseline",                  r"\b(credible|baseline credibility)\b"),
    ("Article 6",                          r"\bArticle 6\b"),
    ("corresponding adjustment",           r"\bcorresponding adjustment\b"),
    ("ITMO",                               r"\bITMOs?\b"),
    ("host country authorisation",         r"\bhost country authori[sz]ation\b"),
    ("authorised carbon credits",          r"\bauthori[sz]ed carbon credits?\b"),
    ("VCMI claims code",                   r"\bVCMI (claims code|carbon credits?)\b"),
    ("SBTi carbon credits",               r"\bSBTi.{0,30}carbon credits?\b"),
    ("bankability",                        r"\bbankab(le|ility)\b"),
    ("carbon credit procurement",          r"\bcarbon credit procurement\b"),
    ("carbon market confidence",           r"\bcarbon market (confidence|trust)\b"),
    ("buyer confidence carbon credits",    r"\bbuyer confidence.{0,30}carbon credits?\b"),
]]

# ── Group D: just transition terms ───────────────────────────────────────────
_GROUP_D: list[tuple[str, re.Pattern]] = [(label, re.compile(pattern, re.I)) for label, pattern in [
    ("just transition",                    r"\bjust transition\b"),
    ("social safeguards",                  r"\bsocial safeguards?\b"),
    ("labour/labor safeguards",            r"\bla[bv]ou?r safeguards?\b"),
    ("worker transition/retraining",       r"\bworker (transition|retraining|reskilling)\b"),
    ("community compensation",             r"\bcommunity (compensation|consent)\b"),
    ("coal communities",                   r"\b(coal|affected) communities\b"),
    ("stakeholder engagement",             r"\bstakeholder (engagement|consultation)\b"),
    ("grievance mechanism",                r"\bgrievance mechanism\b"),
    ("livelihood restoration",             r"\blivelihood (restoration|compensation)\b"),
    ("energy affordability",               r"\benergy affordability\b"),
    ("energy security",                    r"\benergy security\b"),
    ("social licence",                     r"\bsocial licen[cs]e\b"),
    ("do no harm",                         r"\bdo no harm\b"),
    ("inclusive transition",               r"\binclusive transition\b"),
    ("reskilling/retraining",              r"\b(reskilling|retraining)\b"),
]]

# ── Group E: retirement / demand terms ───────────────────────────────────────
_GROUP_E: list[tuple[str, re.Pattern]] = [(label, re.compile(pattern, re.I)) for label, pattern in [
    ("carbon credit retirements",          r"\b(carbon (credit|offset) retirements?|credits? retired|retired (offsets?|carbon credits?))\b"),
    ("retirement volume",                  r"\bretirement volume\b"),
    ("retirement activity",                r"\bretirement activity\b"),
    ("VCM demand",                         r"\b(VCM demand|voluntary carbon market demand|buyer demand)\b"),
    ("top/largest buyers",                 r"\b(top|largest|first[- ]time|new) buyers?\b"),
    ("retirement trends",                  r"\bretirement trends?\b"),
    ("retirements by project type",        r"\bretirements? by (project type|registry|vintage|beneficiary)\b"),
    ("corporate demand retirements",       r"\bcorporate (demand|retirements?)\b"),
]]

# ── Group F: forward market signal terms ────────────────────────────────────
_GROUP_F: list[tuple[str, re.Pattern]] = [(label, re.compile(pattern, re.I)) for label, pattern in [
    ("carbon credit offtake",              r"\bcarbon (credit|removal) offtake\b"),
    ("carbon credit forward purchase",     r"\bcarbon credit (forward (purchase|transaction)|purchase agreement)\b"),
    ("advance purchase carbon credits",    r"\badvance purchase.{0,30}carbon credits?\b"),
    ("VCM offtake",                        r"\bVCM offtake\b"),
    ("carbon project investment",          r"\bcarbon project (investment|funding|finance|acquisition)\b"),
    ("carbon credit fund",                 r"\bcarbon (credit|market) fund\b"),
    ("carbon credit grants",               r"\bcarbon (credit|project) grants?\b"),
    ("carbon credit equity/debt",          r"\bcarbon credit (equity investment|debt financing|credit facility)\b"),
    ("carbon project M&A",                 r"\bcarbon project (M&A|merger|acquisition)\b"),
    ("primary carbon market",              r"\bprimary (carbon market|offsets? market)\b"),
]]

# ── Group G: paradox / counter-signal terms (for matching, not search) ────────
_GROUP_G: list[tuple[str, re.Pattern]] = [(label, re.compile(pattern, re.I)) for label, pattern in [
    ("non-additional",                     r"\bnon[- ]?additional\b"),
    ("no additionality",                   r"\bno additionality\b"),
    ("would have happened anyway",         r"\bwould have happened anyway\b"),
    ("business as usual",                  r"\bbusiness as usual\b"),
    ("economically unviable",              r"\beconomically unviable\b"),
    ("stranded asset",                     r"\bstranded assets?\b"),
    ("declining utilisation",              r"\bdeclining utili[sz]ation\b"),
    ("market forces",                      r"\bmarket forces\b"),
    ("renewables penetration",             r"\brenewables? penetration\b"),
    ("policy tightening",                  r"\bpolicy tightening\b"),
    ("political inertia",                  r"\bpolitical inertia\b"),
    ("contractual lock-in",                r"\bcontractual lock[- ]?in\b"),
    ("delayed decommissioning",            r"\bdelayed decommissioning\b"),
    ("formalise irreversible retirement",  r"\bformali[sz]e irreversible retirement\b"),
    ("young/old coal fleet",               r"\b(young|old) coal fleet\b"),
    ("remaining useful life",              r"\bremaining useful life\b"),
    ("carbon lock-in",                     r"\bcarbon lock[- ]?in\b"),
    ("avoided emissions",                  r"\b(avoided emissions?|emissions? avoidance)\b"),
    ("buyer preference for removals",      r"\bbuyer preference for removals?\b"),
    ("durable removals",                   r"\bdurable removals?\b"),
    ("implementation risk",                r"\bimplementation risks?\b"),
    ("governance risk",                    r"\bgovernance risks?\b"),
    ("investment risk",                    r"\binvestment risks?\b"),
    ("just transition risk",               r"\bjust transition risks?\b"),
    ("high-impact jurisdictions",          r"\bhigh[- ]impact jurisdictions?\b"),
]]

# ── Key actor names (used to boost score when found alongside term matches) ───
# §6, §7, §8, §9, §10
_ACTOR_PATTERNS: list[tuple[str, re.Pattern]] = [(label, re.compile(pattern, re.I)) for label, pattern in [
    # Corporate buyers
    ("Shell",             r"\bShell\b"),
    ("Eni",               r"\bEni\b"),
    ("Terpel",            r"\bTerpel\b"),
    ("Lenovo",            r"\bLenovo\b"),
    ("VistaJet",          r"\bVistaJet\b"),
    ("Yamato Transport",  r"\bYamato (Transport)?\b"),
    ("EY",                r"\bEY\b|\bErnst & Young\b"),
    ("Guacolda",          r"\bGuacolda\b"),
    ("PRIMAX",            r"\bPRIMAX\b"),
    # Purposive / capital providers
    ("GenZero",           r"\bGenZero\b"),
    ("Temasek",           r"\bTemasek\b"),
    ("ADB",               r"\bADB\b|\bAsian Development Bank\b"),
    ("South Pole",        r"\bSouth Pole\b"),
    ("DBS",               r"\bDBS Bank?\b"),
    ("Standard Chartered",r"\bStandard Chartered\b"),
    ("HSBC",              r"\bHSBC\b"),
    ("MUFG",              r"\bMUFG\b|\bMitsubishi UFJ\b"),
    ("Mizuho",            r"\bMizuho\b"),
    ("World Bank",        r"\bWorld Bank\b|\bIFC\b"),
    ("GFANZ",             r"\bGFANZ\b"),
    # Standards / registries
    ("Verra",             r"\bVerra\b"),
    ("Gold Standard",     r"\bGold Standard\b"),
    ("VCMI",              r"\bVCMI\b"),
    ("SBTi",              r"\bSBTi\b"),
    ("MAS",               r"\bMAS\b|\bMonetary Authority of Singapore\b"),
]]

# ── §23 Condition phrases ─────────────────────────────────────────────────────
# Grouped by condition type for matched_condition_phrases output.
_CONDITION_GROUPS: dict[str, re.Pattern] = {
    "requirement": re.compile(
        r"\b(requires?|required|requirements?|must\b.{0,60}|"
        r"necessary conditions?|prerequisite|non[- ]negotiable|"
        r"minimum (standard|requirement)|essential|critical|a must|"
        r"needs? to)\b",
        re.I
    ),
    "conditionality": re.compile(
        r"\b(only if|provided that|subject to|conditional on|contingent on|"
        r"dependent on|depends? on|depending on|hinges? on|rests? on|"
        r"will depend on|acceptable only where|eligible only if|"
        r"credible only if|viable only if|bankable only if|"
        r"(high[- ])?quality (only if|depends? on)|"
        r"integrity depends? on|confidence depends? on|"
        r"market acceptance depends? on|considered (high[- ]quality|credible) (if|when|where)|"
        r"credible (when|where)|acceptable (when|where)|eligible (when|where))\b",
        re.I
    ),
    "exclusion_rejection": re.compile(
        r"\b(will not (support|accept|buy|finance|recognis[e|z]e?|recognize|be eligible)|"
        r"should be excluded|must be excluded|not (eligible|acceptable|credible|bankable|aligned)|"
        r"considered low[- ]quality|low (quality|integrity)|rejected as|shunned?|"
        r"buyers? shun|investors? shun|risks? (quality|integrity|credibility|claims?|greenwashing)|"
        r"(quality|integrity|credibility|claims?) risks?|"
        r"over[- ]crediting risks?|double[- ]counting risks?|"
        r"not considered (high[- ]quality|credible|additional)|"
        r"fails? to meet|does not (meet|satisfy)|falls? short|"
        r"raises? red flags?|undermines? (integrity|confidence)|"
        r"deters? (buyers?|investors?)|buyer reluctance|investor reluctance|"
        r"greenwashing risks?)\b",
        re.I
    ),
    "market_preference": re.compile(
        r"\b(buyers? (prefer|require|are demanding|are increasingly focused on)|"
        r"corporates? are prioritis[ei]ng|market participants? expect|"
        r"investors? require|financiers? require|banks? will need|"
        r"credit buyers? are wary of|demand is (shifting toward|concentrated in)|"
        r"premium for|discount for|flight to quality|quality premium|"
        r"integrity concerns?|market (confidence|trust)|claims? usability|"
        r"reputational risks?)\b",
        re.I
    ),
}

# Pre-compile all term groups into a flat list for efficient iteration
_ALL_TERM_GROUPS: list[tuple[str, str, re.Pattern]] = (
    [(lbl, "A", pat) for lbl, pat in _GROUP_A] +
    [(lbl, "B", pat) for lbl, pat in _GROUP_B] +
    [(lbl, "C", pat) for lbl, pat in _GROUP_C] +
    [(lbl, "D", pat) for lbl, pat in _GROUP_D] +
    [(lbl, "E", pat) for lbl, pat in _GROUP_E] +
    [(lbl, "F", pat) for lbl, pat in _GROUP_F]
)

# Group G kept separate — contributes paradox_tag, not relevance score
_PARADOX_TERMS: list[tuple[str, re.Pattern]] = _GROUP_G

# Actor patterns contribute to actor_detected boost only
_ACTOR_LIST: list[tuple[str, re.Pattern]] = _ACTOR_PATTERNS


# ── Browser setup ───────────────────────────────────────────────────────────

def build_chrome_driver() -> uc.Chrome:
    opts = uc.ChromeOptions()
    # opts.add_argument(f"--user-data-dir={profile_dir}")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    driver = uc.Chrome(options=opts, version_main=148)
    # driver.set_page_load_timeout(30)
    return driver

def wait_for_login(driver: uc.Chrome, login_url: str) -> None:
    log.info(f"Opening login page: {login_url}")
    driver.get(login_url)

    print("=" * 60 + "\n")
    print("  Login page has opened in Chrome.")
    print("  Please log in with your credentials.")
    print("  When you are fully logged in, come back here and")
    print("  press  ENTER  to continue the script …")
    print("=" * 60 + "\n")
    input()
    log.info("Login confirmed – continuing …")

def url_fingerprint(url: str) -> str:
    """Canonical URL hash used for deduplication."""
    # Strip tracking parameters and normalise
    clean = re.sub(r"[?#].*$", "", url.strip().rstrip("/")).lower()
    return hashlib.md5(clean.encode()).hexdigest()

def safe_text(driver: uc.Chrome, selector: str, by=By.CSS_SELECTOR) -> str:
    """Return element text or '' if the element doesn't exist."""
    try:
        return driver.find_element(by, selector).text.strip()
    except NoSuchElementException:
        return ""

def safe_attr(driver: uc.Chrome, selector: str, attr: str, by=By.CSS_SELECTOR) -> str:
    """Return element attribute value or '' if the element doesn't exist."""
    try:
        return driver.find_element(by, selector).get_attribute(attr) or ""
    except NoSuchElementException:
        return ""

def is_zero_results_page(driver: uc.Chrome) -> bool:
    signals = ["No documents found", "no document found", "0 results", "returned 0",
               "No results found", "did not find any results", "0 results", "no documents were found",
               "did not match any documents", "No results found for", "no results found", "Your search - "]
    try:
        body = driver.find_element(By.TAG_NAME, "body").text.lower()
        return any(s.lower() in body for s in signals)
    except Exception:
        return False


# ── Article Score ───────────────────────────────────────────────────────────

def score_relevance(title: str, snippet: str) -> tuple[int, list[str], list[str], list[str], bool]:
    """
    Score an article for relevance to the market confidence overlay research.
    Calibrated to the 0–3 evidence-value scale from the 69-article human review set.

    Score meanings (doc article-type table):
      3 — Direct coal-plant retirement / VM0052 / CCCI / renewable replacement /
          transition-credit methodology.  Confirmed coal-to-clean signal.
      2 — Article 6 / LoA / CA / registry readiness, carbon-market financing,
          buyer integrity criteria, forward offtake — but NOT coal-specific.
      1 — General buyer retirements, weekly VCM demand, CDR offtakes, REDD+,
          cookstoves, methane, palm offsets without coal / ETC link.
      0 — Pure allowance-market, shipping, unrelated sector policy; or no
          term matches at all.

    Key calibration rules (from doc):
      R1. Score 3 requires ≥1 Group A or Group B hit (coal-specific signal).
          Articles that only match Groups C–F are capped at 2 regardless of
          how many terms or boosts they accumulate.
      R2. CDR / removal / nature-based articles (no Group A/B hit) are capped
          at 1 because they are adjacent but not coal-transition evidence.
      R3. Actor boost is only applied when the actor appears in the TITLE or
          within the first 300 chars of the snippet — not anywhere in the text
          (prevents "senior" → Eni false positives). All actor patterns already
          use \\b word-boundary anchors.
      R4. Paradox terms (Group G) do NOT reduce the score — they are a flag
          only.  An article about "stranded assets" can still be direct evidence.
      R5. The cross-group boost is removed.  Hitting Groups C + E + F is normal
          for any generic VCM article; rewarding it inflated scores for non-coal
          material.

    Return signature is unchanged from v1 for full backward compatibility.

    Returns
    -------
    score                    : int          0–3
    matched_terms            : list[str]    term labels matched (Groups A–F)
    matched_condition_phrases: list[str]    condition types detected (§23)
    matched_actors           : list[str]    named actors found in title/snippet
    paradox_tag              : bool         True if any Group G term matched
    """
    combined = title + " " + snippet

    actor_scope = title + " " + snippet[:300]

    matched_terms:  list[str] = []
    groups_hit:     set[str]  = set()
    coal_hit:       bool      = False
    cdr_only:       bool      = False

    for label, group, pattern in _ALL_TERM_GROUPS:
        if pattern.search(combined):
            matched_terms.append(label)
            groups_hit.add(group)
            if group in ("A", "B"):
                coal_hit = True

    _CDR_PAT = re.compile(
        r"\b(carbon dioxide removal|CDR\b|BECCS|DAC\b|biochar|enhanced weathering|"
        r"ERW\b|mineralisation|direct air capture|removals? only|"
        r"removal credits?|REDD\+?|cookstove|methane offset|palm offset)\b",
        re.I,
    )
    if _CDR_PAT.search(combined) and not coal_hit:
        cdr_only = True

    n_terms = len(matched_terms)
    matched_actors: list[str] = [
        label for label, pat in _ACTOR_LIST
        if pat.search(actor_scope)
    ]

    matched_condition_phrases: list[str] = [
        ctype for ctype, pat in _CONDITION_GROUPS.items()
        if pat.search(combined)
    ]

    paradox_tag: bool = any(pat.search(combined) for _, pat in _PARADOX_TERMS)
    if n_terms == 0:
        base_score = 0

    elif coal_hit:
        coal_terms = [l for l, g, _ in _ALL_TERM_GROUPS
                      if g in ("A", "B") and any(p.search(combined)
                      for ll, gg, p in _ALL_TERM_GROUPS if ll == l and gg == g)]
        n_coal = sum(
            1 for l, g, p in _ALL_TERM_GROUPS
            if g in ("A", "B") and p.search(combined)
        )
        base_score = 3 if n_coal >= 2 else 2

    else:
        if cdr_only:
            base_score = 1
        else:
            quality_groups = groups_hit & {"C", "F"}
            if quality_groups and n_terms >= 2:
                base_score = 2
            elif n_terms >= 3 and len(groups_hit) >= 2:
                base_score = 2
            else:
                base_score = 1

    actor_boost = 1 if (matched_actors and coal_hit) else 0
    condition_boost = 1 if (matched_condition_phrases and coal_hit) else 0
    raw_score = base_score + actor_boost + condition_boost

    if not coal_hit:
        raw_score = min(raw_score, 2)

    if cdr_only:
        raw_score = min(raw_score, 1)

    score = min(raw_score, 3)
    return score, matched_terms, matched_condition_phrases, matched_actors, paradox_tag


def python_recommendation(score: int, is_duplicate: bool = False) -> str:
    """
    Map a relevance score to an evidence-queue action label.

    Labels align to doc §20 include_status values:
      likely_include          → score 2–3  (goes to evidence queue)
      needs_review            → score 1    (borderline; human decides)
      exclude_no_matched_terms→ score 0    (no signal; excluded)
      exclude_duplicate       → duplicate URL detected
    """
    if is_duplicate:
        return "exclude_duplicate"
    if score == 0:
        return "exclude_no_matched_terms"
    if score == 1:
        return "needs_review"
    return "likely_include"