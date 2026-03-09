#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
JAXA sample-related paper finder (Ryugu / Bennu / Itokawa)
==========================================================

Goal
----
Summarize papers related to JAXA-handled samples for:
- Ryugu
- Bennu
- Itokawa

Important change in this version
--------------------------------
The script no longer restricts itself to "allocated" / "on-loan" / AO-only samples.

Instead, it does:
1. Ryugu / Bennu:
   - collect ALL sample IDs from DARTS all.php (and supplement with other pages if available)
2. Itokawa:
   - crawl the Hayabusa sample-catalog site under the Itokawa curation domain
   - collect ALL sample IDs that appear in internal pages
3. search literature using:
   - exact sample-ID search
   - broad body-level search (body name + sample-analysis keywords)
4. keep only papers that are plausibly relevant to planetary/sample science
5. export one workbook with sheets:
   - Summary
   - Quicklook
   - Ryugu
   - Bennu
   - Itokawa

Quicklook columns
-----------------
- Asteroid
- Matched sample IDs
- Paper
- URL

Notes
-----
- This script intentionally favors recall.
- It may still include some papers using non-JAXA-distributed Bennu samples, because that distinction
  is often impossible to determine reliably from public metadata alone.
- However, exact sample-ID matching is constrained by the ID inventory collected from JAXA-hosted pages.

Recommended
-----------
Set ADS_API_TOKEN if possible, because ADS full-text search often improves recall.

Output
------
C:\\Users\\iamra\\Desktop\\jaxa_sample_papers_YYYYMMDD_HHMMSS.xlsx
"""

from __future__ import annotations

import argparse
import datetime as dt
import html
import os
import re
import sys
import time
from collections import deque
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from typing import Any, Dict, Iterable, List, Optional, Sequence, Set, Tuple
from urllib.parse import urljoin, urlparse, urldefrag

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


# ============================================================
# User defaults (used automatically in Jupyter)
# ============================================================

DEFAULT_MONTHS = 12
DEFAULT_DATE_FROM = ""   # e.g. "2025-03-01"
DEFAULT_DATE_TO = ""     # e.g. "2026-03-01"
DEFAULT_EMAIL = os.getenv("CROSSREF_MAILTO", "your_email@example.com").strip()
DEFAULT_ADS_TOKEN = os.getenv("ADS_API_TOKEN", "").strip()
OUTPUT_DIR = r"C:\Users\iamra\Desktop"

MAX_WORKERS = 8
REQUEST_TIMEOUT = 45

CROSSREF_ROWS_GENERIC = 100
CROSSREF_MAX_ITEMS_PER_QUERY = 400
CROSSREF_ROWS_EXACT = 12

ADS_ROWS_GENERIC = 100
ADS_ROWS_EXACT = 20

# Itokawa crawl limits
ITOKAWA_CRAWL_MAX_PAGES = 300
ITOKAWA_CRAWL_DELAY_SEC = 0.03


# ============================================================
# Time utilities
# ============================================================

UTC = getattr(dt, "UTC", dt.timezone.utc)


def now_utc() -> dt.datetime:
    return dt.datetime.now(UTC)


def today_utc() -> dt.date:
    return now_utc().date()


def timestamp_utc_str() -> str:
    return now_utc().strftime("%Y%m%d_%H%M%S")


def created_utc_str() -> str:
    return now_utc().strftime("%Y-%m-%d %H:%M:%S")


# ============================================================
# APIs / roots
# ============================================================

USER_AGENT_BASE = "JAXA-sample-paper-finder/5.1"
CROSSREF_API = "https://api.crossref.org/works"
ADS_API = "https://api.adsabs.harvard.edu/v1/search/query"

RYUGU_ROOT = "https://darts.isas.jaxa.jp/app/curation/ryugu/"
BENNU_ROOT = "https://darts.isas.jaxa.jp/app/curation/bennu/"
ITOKAWA_ROOT = "https://curation.isas.jaxa.jp/curation/hayabusa/"

STATIC_PAGE_CANDIDATES = {
    "Ryugu": {
        "all": ["all.php"],
        "onloan": ["onLoanSamples.php", "onLoan.php"],
        "history": ["loanHistory.php"],
    },
    "Bennu": {
        "all": ["all.php"],
        "onloan": ["onLoanSamples.php", "onLoan.php"],
        "history": ["loanHistory.php"],
    },
}

BODY_CONFIG = {
    "Ryugu": {
        "root": RYUGU_ROOT,
        "sample_regex": re.compile(r"\b[A-C]\d{4}(?:-\d{2})?(?:_[A-Za-z0-9]+)?\b(?![+0-9A-Za-z])"),
        "body_terms": ["Ryugu", "Hayabusa2"],
        "generic_queries": [
            '"Ryugu" sample',
            '"Ryugu" samples',
            '"Ryugu" particle',
            '"Ryugu" particles',
            '"Ryugu" grain',
            '"Ryugu" grains',
            '"Ryugu" regolith',
            '"Ryugu" returned sample',
            '"Hayabusa2" sample',
            '"Ryugu" isotope',
            '"Ryugu" isotopes',
            '"Ryugu" spectral',
            '"Ryugu" alteration',
            '"Ryugu" fluid',
            '"Ryugu" mineral',
            '"Ryugu" organic',
            '"Ryugu" infrared',
            '"Ryugu" constituent',
        ],
    },
    "Bennu": {
        "root": BENNU_ROOT,
        "sample_regex": re.compile(r"\bORX-\d{5}(?:-\d{2})?\b(?![+0-9A-Za-z])"),
        "body_terms": ["Bennu", "OSIRIS-REx"],
        "generic_queries": [
            '"Bennu" sample',
            '"Bennu" samples',
            '"Bennu" particle',
            '"Bennu" particles',
            '"Bennu" grain',
            '"Bennu" grains',
            '"Bennu" regolith',
            '"Bennu" returned sample',
            '"OSIRIS-REx" sample',
            '"Bennu" isotope',
            '"Bennu" isotopes',
            '"Bennu" spectral',
            '"Bennu" alteration',
            '"Bennu" fluid',
            '"Bennu" mineral',
            '"Bennu" organic',
            '"Bennu" infrared',
            '"Bennu" constituent',
        ],
    },
    "Itokawa": {
        "root": ITOKAWA_ROOT,
        # Examples such as RA-QD02-0194, RB-CV-0022, RA-QD02-0246-02
        "sample_regex": re.compile(r"\bR[A-Z]-[A-Z]{2}(?:\d{2})?-\d{4}(?:-\d{2})?\b"),
        "body_terms": ["Itokawa", "Hayabusa", "25143 Itokawa"],
        "generic_queries": [
            '"Itokawa" sample',
            '"Itokawa" samples',
            '"Itokawa" particle',
            '"Itokawa" particles',
            '"Itokawa" grain',
            '"Itokawa" grains',
            '"Itokawa" regolith',
            '"Hayabusa" sample "Itokawa"',
            '"Itokawa" isotope',
            '"Itokawa" isotopes',
            '"Itokawa" spectral',
            '"Itokawa" alteration',
            '"Itokawa" mineral',
            '"Itokawa" organic',
            '"Itokawa" infrared',
            '"Itokawa" constituent',
            '"25143 Itokawa" sample',
        ],
    },
}

BLACKLIST_IDS = {"AO2025"}

NEGATIVE_JOURNAL_TERMS = [
    "urology",
    "vacunas",
    "vaccine",
    "vaccines",
    "clinical",
    "medicine",
    "medical",
    "oncology",
    "cancer",
    "nursing",
    "public health",
    "epidemiology",
    "virology",
    "microbiology",
    "psychiatry",
    "cardiology",
    "neurology",
    "pediatrics",
    "gynecology",
    "obstetrics",
    "infectious disease",
    "transplant",
]

NEGATIVE_TEXT_TERMS = [
    "patient",
    "patients",
    "clinical trial",
    "covid",
    "sars-cov-2",
    "vaccination",
    "urolog",
    "tumor",
    "carcinoma",
    "cancer",
    "pregnan",
    "hospital",
    "therapy",
    "survival analysis",
]

POSITIVE_JOURNAL_TERMS = [
    "meteorit",
    "planet",
    "icarus",
    "geochim",
    "cosmochim",
    "earth and planetary",
    "earth, planets and space",
    "nature astronomy",
    "science advances",
    "science",
    "nature",
    "mineral",
    "geoscience",
    "chemical geology",
    "american mineralogist",
    "acs earth and space chemistry",
    "journal of geophysical research",
    "geophysical research letters",
    "nature communications",
    "planetary science journal",
    "scientific reports",
    "geochemical journal",
]

POSITIVE_TEXT_TERMS = [
    "asteroid",
    "sample return",
    "sample-return",
    "returned sample",
    "returned samples",
    "sample",
    "samples",
    "particle",
    "particles",
    "grain",
    "grains",
    "regolith",
    "extraterrestrial",
    "hayabusa",
    "hayabusa2",
    "osiris-rex",
    "ryugu",
    "bennu",
    "itokawa",
    "25143 itokawa",
    "carbonaceous",
    "ordinary chondrite",
    "ll chondrite",
    "chondrite",
    "curation",
    "phyllosilicate",
    "organic matter",
    "organics",
    "isotope",
    "isotopes",
    "spectroscopy",
    "infrared",
    "near-infrared",
    "raman",
    "tof-sims",
    "synchrotron",
    "meteorite",
    "primitive asteroid",
    "aqueous alteration",
    "space weathering",
    "fluid flow",
    "constituent",
    "constituents",
    "lu-hf",
    "alteration",
]

SAMPLE_ANALYSIS_TERMS = [
    "sample",
    "samples",
    "particle",
    "particles",
    "grain",
    "grains",
    "regolith",
    "returned sample",
    "returned samples",
    "curation",
    "constituent",
    "constituents",
    "isotope",
    "isotopes",
    "spectral",
    "infrared",
    "organic",
    "mineral",
    "alteration",
    "fluid",
    "weathering",
]


# ============================================================
# Data class
# ============================================================

@dataclass
class PaperRecord:
    source_db: str
    body: str
    search_mode: str                 # "exact_sample" or "generic_body"
    queried_term: str               # sample ID or generic query
    queried_sample_id: str
    matched_sample_ids: List[str]
    title: str
    authors: str
    journal: str
    publication_date: str
    doi: str
    url: str
    abstract: str
    bibcode: str = ""
    relevance_score: float = 0.0
    reasons: str = ""


# ============================================================
# Generic helpers
# ============================================================

def eprint(*args: Any, **kwargs: Any) -> None:
    print(*args, file=sys.stderr, **kwargs)


def normalize_whitespace(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def strip_html_tags(text: str) -> str:
    if not text:
        return ""
    text = html.unescape(text)
    text = re.sub(r"<[^>]+>", " ", text)
    return normalize_whitespace(text)


def normalize_doi(doi: str) -> str:
    doi = (doi or "").strip()
    doi = doi.replace("https://doi.org/", "").replace("http://doi.org/", "")
    return doi.lower()


def doi_to_url(doi: str) -> str:
    doi = normalize_doi(doi)
    return f"https://doi.org/{doi}" if doi else ""


def unique_preserve_order(items: Iterable[str]) -> List[str]:
    seen: Set[str] = set()
    out: List[str] = []
    for x in items:
        if x not in seen:
            seen.add(x)
            out.append(x)
    return out


def build_session(user_agent: str) -> requests.Session:
    session = requests.Session()
    retry = Retry(
        total=5,
        connect=5,
        read=5,
        backoff_factor=1.1,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=("GET",),
        raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retry, pool_connections=50, pool_maxsize=50)
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    session.headers.update({"User-Agent": user_agent})
    return session


def safe_get(session: requests.Session, url: str, quiet_404: bool = False, **kwargs: Any) -> Optional[requests.Response]:
    try:
        r = session.get(url, timeout=REQUEST_TIMEOUT, **kwargs)
        if r.status_code == 200:
            return r
        if not (quiet_404 and r.status_code == 404):
            eprint(f"[WARN] GET {url} -> HTTP {r.status_code}")
        return None
    except requests.RequestException as exc:
        eprint(f"[WARN] GET failed: {url} ({exc})")
        return None


def parse_iso_date(value: str) -> dt.date:
    return dt.date.fromisoformat(value)


def days_in_month(year: int, month: int) -> int:
    if month == 12:
        nxt = dt.date(year + 1, 1, 1)
    else:
        nxt = dt.date(year, month + 1, 1)
    return (nxt - dt.timedelta(days=1)).day


def months_ago_date(months: int, ref: Optional[dt.date] = None) -> dt.date:
    if months < 0:
        raise ValueError("months must be >= 0")
    ref = ref or today_utc()
    y = ref.year
    m = ref.month - months
    while m <= 0:
        y -= 1
        m += 12
    d = min(ref.day, days_in_month(y, m))
    return dt.date(y, m, d)


def compute_date_range(months: int, date_from_str: str, date_to_str: str) -> Tuple[dt.date, dt.date]:
    if date_from_str:
        date_from = parse_iso_date(date_from_str)
    else:
        date_from = months_ago_date(months)

    if date_to_str:
        date_to = parse_iso_date(date_to_str)
    else:
        date_to = today_utc()

    if date_from > date_to:
        raise ValueError("date_from must be <= date_to")
    return date_from, date_to


def record_date_to_sortable(date_str: str) -> dt.date:
    s = (date_str or "").strip()
    if not s:
        return dt.date(1900, 1, 1)
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
    if m:
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m = re.match(r"^(\d{4})-(\d{2})", s)
    if m:
        return dt.date(int(m.group(1)), int(m.group(2)), 1)
    m = re.match(r"^(\d{4})", s)
    if m:
        return dt.date(int(m.group(1)), 1, 1)
    return dt.date(1900, 1, 1)


def record_is_in_range(date_str: str, date_from: dt.date, date_to: dt.date) -> bool:
    if not date_str:
        return True
    try:
        d = record_date_to_sortable(date_str)
        return date_from <= d <= date_to
    except Exception:
        return True


def count_term_hits(text: str, terms: Sequence[str]) -> int:
    text_l = text.lower()
    return sum(1 for term in terms if term.lower() in text_l)


# ============================================================
# Inventory collection from JAXA pages
# ============================================================

def extract_ids_from_text(text: str, pattern: re.Pattern[str]) -> Set[str]:
    return {x for x in pattern.findall(text) if x not in BLACKLIST_IDS}


def parse_html_table_rows(html_text: str) -> List[str]:
    soup = BeautifulSoup(html_text, "html.parser")
    rows: List[str] = []
    for tr in soup.find_all("tr"):
        cells = [normalize_whitespace(td.get_text(" ", strip=True)) for td in tr.find_all(["th", "td"])]
        row_text = " | ".join([c for c in cells if c])
        if row_text:
            rows.append(row_text)
    return rows


def fetch_first_available_page(session: requests.Session, root: str, candidate_names: Sequence[str]) -> Tuple[Optional[str], str]:
    first_url = root + candidate_names[0]
    for idx, name in enumerate(candidate_names):
        url = root + name
        r = safe_get(session, url, quiet_404=(idx < len(candidate_names) - 1))
        if r is not None:
            r.encoding = r.apparent_encoding or r.encoding
            return r.text, url
    return "", first_url


def collect_ryugu_or_bennu_all_ids(session: requests.Session, body: str) -> Dict[str, Any]:
    """
    Collect ALL sample IDs from DARTS pages, not only allocated-status rows.
    Priority is all.php, but we also merge IDs from on-loan/history if available.
    """
    cfg = BODY_CONFIG[body]
    root = cfg["root"]
    pattern = cfg["sample_regex"]
    page_cfg = STATIC_PAGE_CANDIDATES[body]

    all_ids: Set[str] = set()
    page_summary: Dict[str, Dict[str, Any]] = {}

    html_text, url_used = fetch_first_available_page(session, root, page_cfg["all"])
    ids_all = set()
    if html_text:
        soup = BeautifulSoup(html_text, "html.parser")
        text = soup.get_text("\n", strip=True)
        ids_all = extract_ids_from_text(text, pattern)
        all_ids.update(ids_all)
    page_summary["all"] = {"url": url_used, "sample_count": len(ids_all)}

    html_text, url_used = fetch_first_available_page(session, root, page_cfg["onloan"])
    ids_onloan = set()
    if html_text:
        soup = BeautifulSoup(html_text, "html.parser")
        text = soup.get_text("\n", strip=True)
        ids_onloan = extract_ids_from_text(text, pattern)
        all_ids.update(ids_onloan)
    page_summary["onloan"] = {"url": url_used, "sample_count": len(ids_onloan)}

    html_text, url_used = fetch_first_available_page(session, root, page_cfg["history"])
    ids_hist = set()
    if html_text:
        soup = BeautifulSoup(html_text, "html.parser")
        text = soup.get_text("\n", strip=True)
        ids_hist = extract_ids_from_text(text, pattern)
        all_ids.update(ids_hist)
    page_summary["history"] = {"url": url_used, "sample_count": len(ids_hist)}

    return {
        "sample_ids": sorted(all_ids),
        "page_summary": page_summary,
    }


def is_internal_itokawa_link(base_root: str, href: str) -> bool:
    if not href:
        return False
    href, _frag = urldefrag(href)
    if not href:
        return False
    parsed = urlparse(urljoin(base_root, href))
    if parsed.scheme not in ("http", "https"):
        return False
    return parsed.netloc == urlparse(base_root).netloc and parsed.path.startswith(urlparse(base_root).path)


def collect_itokawa_all_ids(session: requests.Session) -> Dict[str, Any]:
    """
    Crawl the Hayabusa/Itokawa curation site and collect ALL sample IDs
    that appear in internal pages.

    This is intentionally broader than AO-only pages.
    """
    root = ITOKAWA_ROOT
    pattern = BODY_CONFIG["Itokawa"]["sample_regex"]

    visited: Set[str] = set()
    queue: deque[str] = deque([root, urljoin(root, "index.html")])
    sample_ids: Set[str] = set()
    page_summary: Dict[str, Dict[str, Any]] = {}

    page_count = 0

    while queue and page_count < ITOKAWA_CRAWL_MAX_PAGES:
        url = queue.popleft()
        url, _frag = urldefrag(url)
        if url in visited:
            continue
        visited.add(url)

        r = safe_get(session, url, quiet_404=True)
        if r is None:
            continue

        content_type = (r.headers.get("Content-Type") or "").lower()
        if "text/html" not in content_type and "<html" not in (r.text[:500].lower() if r.text else ""):
            continue

        r.encoding = r.apparent_encoding or r.encoding
        html_text = r.text
        soup = BeautifulSoup(html_text, "html.parser")
        text = soup.get_text("\n", strip=True)

        ids_here = extract_ids_from_text(text, pattern)
        if ids_here:
            page_summary[url] = {"sample_count": len(ids_here)}
            sample_ids.update(ids_here)

        page_count += 1

        for a in soup.find_all("a", href=True):
            href = a.get("href", "").strip()
            if not is_internal_itokawa_link(root, href):
                continue
            next_url = urljoin(url, href)
            next_url, _frag = urldefrag(next_url)
            if next_url not in visited:
                queue.append(next_url)

        time.sleep(ITOKAWA_CRAWL_DELAY_SEC)

    return {
        "sample_ids": sorted(sample_ids),
        "page_summary": {
            "root": {"url": root, "sample_count": len(sample_ids)},
            "crawled_pages": {"count": page_count},
        },
    }


def collect_all_sample_ids(session: requests.Session) -> Dict[str, Dict[str, Any]]:
    out: Dict[str, Dict[str, Any]] = {}
    out["Ryugu"] = collect_ryugu_or_bennu_all_ids(session, "Ryugu")
    out["Bennu"] = collect_ryugu_or_bennu_all_ids(session, "Bennu")
    out["Itokawa"] = collect_itokawa_all_ids(session)
    return out


# ============================================================
# Sample-ID extraction constrained by collected inventory
# ============================================================

def extract_valid_sample_ids(text: str, body: str, known_id_set: Set[str]) -> List[str]:
    pattern = BODY_CONFIG[body]["sample_regex"]
    raw = pattern.findall(text or "")
    valid = [x for x in raw if x in known_id_set]
    return unique_preserve_order(valid)


# ============================================================
# Relevance scoring
# ============================================================

def score_relevance(
    *,
    source_db: str,
    search_mode: str,
    sample_id: str,
    body: str,
    title: str,
    abstract: str,
    journal: str,
    extra_text: str,
    matched_sample_ids: Sequence[str],
) -> Tuple[float, str]:
    cfg = BODY_CONFIG[body]
    combined = normalize_whitespace(" ".join([title, abstract, journal, extra_text]))
    title_l = (title or "").lower()
    abstract_l = (abstract or "").lower()
    score = 0.0
    reasons: List[str] = []

    if matched_sample_ids:
        score += 6.0
        reasons.append("known_sample_id_matched")

    if sample_id and sample_id in combined:
        score += 2.0
        reasons.append("query_sample_id_present")
    elif source_db.startswith("ads") and search_mode == "exact_sample":
        score += 1.0
        reasons.append("ads_exact_fulltext_query")

    body_hits = count_term_hits(combined, cfg["body_terms"])
    if body_hits > 0:
        score += 3.0 + min(1.0, 0.5 * (body_hits - 1))
        reasons.append("body_term")

    pos_j = count_term_hits(journal, POSITIVE_JOURNAL_TERMS)
    if pos_j > 0:
        score += 2.5
        reasons.append("positive_journal")

    pos_t = count_term_hits(combined, POSITIVE_TEXT_TERMS)
    if pos_t > 0:
        score += min(3.5, 0.4 * pos_t)
        reasons.append("planetary_terms")

    sample_context_hits = count_term_hits(combined, SAMPLE_ANALYSIS_TERMS)
    if sample_context_hits > 0:
        score += min(3.0, 0.6 * sample_context_hits)
        reasons.append("sample_analysis_terms")

    if any(term.lower() in title_l for term in cfg["body_terms"]):
        score += 1.8
        reasons.append("body_in_title")

    if any(t in title_l for t in ["sample", "samples", "particle", "particles", "grain", "grains", "regolith"]):
        score += 1.3
        reasons.append("sample_word_in_title")

    if search_mode == "generic_body":
        if any(term.lower() in title_l for term in cfg["body_terms"]) and sample_context_hits >= 1:
            score += 1.5
            reasons.append("generic_body_title_plus_context")
        if any(term.lower() in abstract_l for term in cfg["body_terms"]) and sample_context_hits >= 1:
            score += 1.0
            reasons.append("generic_body_abstract_plus_context")

    neg_j = count_term_hits(journal, NEGATIVE_JOURNAL_TERMS)
    if neg_j > 0:
        score -= 8.0
        reasons.append("negative_journal")

    neg_t = count_term_hits(combined, NEGATIVE_TEXT_TERMS)
    if neg_t > 0:
        score -= min(8.0, 2.0 * neg_t)
        reasons.append("negative_text")

    if body_hits == 0:
        score -= 4.0
        reasons.append("no_body_term")

    if abstract:
        score += 0.5
    if journal:
        score += 0.3

    return score, ";".join(reasons)


def keep_record(
    *,
    body: str,
    search_mode: str,
    score: float,
    title: str,
    abstract: str,
    matched_sample_ids: Sequence[str],
) -> bool:
    combined = normalize_whitespace(" ".join([title, abstract])).lower()
    body_terms_l = [t.lower() for t in BODY_CONFIG[body]["body_terms"]]

    if not any(t in combined for t in body_terms_l):
        return False

    if search_mode == "generic_body":
        if matched_sample_ids:
            return score >= 5.0
        ctx_hits = count_term_hits(combined, SAMPLE_ANALYSIS_TERMS)
        return (ctx_hits >= 1 and score >= 5.0) or (score >= 7.5)

    return bool(matched_sample_ids) or score >= 8.5


# ============================================================
# Crossref parsing and search
# ============================================================

def parse_crossref_date(item: Dict[str, Any]) -> str:
    preferred_keys = [
        "published-print",
        "published-online",
        "published",
        "issued",
        "created",
    ]
    for key in preferred_keys:
        parts = item.get(key, {}).get("date-parts")
        if parts and parts[0]:
            vals = parts[0]
            try:
                if len(vals) >= 3:
                    return f"{vals[0]:04d}-{vals[1]:02d}-{vals[2]:02d}"
                if len(vals) == 2:
                    return f"{vals[0]:04d}-{vals[1]:02d}"
                if len(vals) == 1:
                    return f"{vals[0]:04d}"
            except Exception:
                pass
    return ""


def parse_crossref_authors(item: Dict[str, Any]) -> str:
    authors = []
    for a in item.get("author", []):
        given = (a.get("given") or "").strip()
        family = (a.get("family") or "").strip()
        name = " ".join(x for x in [given, family] if x).strip()
        if name:
            authors.append(name)
    return "; ".join(authors)


def crossref_fetch_cursor(
    session: requests.Session,
    *,
    params: Dict[str, Any],
    rows: int,
    max_items: int,
) -> List[Dict[str, Any]]:
    items: List[Dict[str, Any]] = []
    cursor = "*"

    while True:
        p = dict(params)
        p["rows"] = rows
        p["cursor"] = cursor

        r = safe_get(session, CROSSREF_API, params=p)
        if r is None:
            break

        try:
            payload = r.json()
            batch = payload.get("message", {}).get("items", [])
            cursor_next = payload.get("message", {}).get("next-cursor", "")
        except Exception as exc:
            eprint(f"[WARN] Crossref JSON parse failed: {exc}")
            break

        items.extend(batch)

        if len(batch) < rows:
            break
        if len(items) >= max_items:
            break
        if not cursor_next:
            break

        cursor = cursor_next
        time.sleep(0.05)

    return items[:max_items]


def build_crossref_record(
    *,
    body: str,
    search_mode: str,
    queried_term: str,
    queried_sample_id: str,
    item: Dict[str, Any],
    known_id_set: Set[str],
    source_db: str,
) -> Optional[PaperRecord]:
    title = " ".join(item.get("title", [])).strip()
    abstract = strip_html_tags(item.get("abstract", ""))
    journal = html.unescape(" ".join(item.get("container-title", [])).strip())
    pub_date = parse_crossref_date(item)
    doi = normalize_doi(item.get("DOI", "") or "")
    url = item.get("URL", "") or doi_to_url(doi)
    authors = parse_crossref_authors(item)

    combined = normalize_whitespace(" ".join([title, abstract, journal]))
    matched_ids = extract_valid_sample_ids(combined, body, known_id_set)

    score, reasons = score_relevance(
        source_db=source_db,
        search_mode=search_mode,
        sample_id=queried_sample_id,
        body=body,
        title=title,
        abstract=abstract,
        journal=journal,
        extra_text="",
        matched_sample_ids=matched_ids,
    )

    if not keep_record(
        body=body,
        search_mode=search_mode,
        score=score,
        title=title,
        abstract=abstract,
        matched_sample_ids=matched_ids,
    ):
        return None

    return PaperRecord(
        source_db=source_db,
        body=body,
        search_mode=search_mode,
        queried_term=queried_term,
        queried_sample_id=queried_sample_id,
        matched_sample_ids=matched_ids,
        title=title,
        authors=authors,
        journal=journal,
        publication_date=pub_date,
        doi=doi,
        url=url,
        abstract=abstract,
        relevance_score=score,
        reasons=reasons,
    )


def search_crossref_exact_sample(
    session: requests.Session,
    *,
    sample_id: str,
    body: str,
    date_from: dt.date,
    date_to: dt.date,
    email: str,
    known_id_set: Set[str],
) -> List[PaperRecord]:
    cfg = BODY_CONFIG[body]
    body_terms = cfg["body_terms"][:2]
    body_q = " ".join([f'"{t}"' for t in body_terms])

    params = {
        "query.bibliographic": f'"{sample_id}" {body_q}',
        "filter": f"from-pub-date:{date_from.isoformat()},until-pub-date:{date_to.isoformat()},type:journal-article",
        "mailto": email,
        "select": ",".join([
            "DOI",
            "title",
            "author",
            "container-title",
            "published-print",
            "published-online",
            "published",
            "issued",
            "created",
            "URL",
            "abstract",
        ]),
    }

    items = crossref_fetch_cursor(
        session,
        params=params,
        rows=CROSSREF_ROWS_EXACT,
        max_items=CROSSREF_ROWS_EXACT,
    )

    out: List[PaperRecord] = []
    for item in items:
        rec = build_crossref_record(
            body=body,
            search_mode="exact_sample",
            queried_term=sample_id,
            queried_sample_id=sample_id,
            item=item,
            known_id_set=known_id_set,
            source_db="crossref",
        )
        if rec and record_is_in_range(rec.publication_date, date_from, date_to):
            out.append(rec)

    return out


def search_crossref_generic_query(
    session: requests.Session,
    *,
    query_text: str,
    body: str,
    date_from: dt.date,
    date_to: dt.date,
    email: str,
    known_id_set: Set[str],
) -> List[PaperRecord]:
    params = {
        "query.bibliographic": query_text,
        "filter": f"from-pub-date:{date_from.isoformat()},until-pub-date:{date_to.isoformat()},type:journal-article",
        "mailto": email,
        "select": ",".join([
            "DOI",
            "title",
            "author",
            "container-title",
            "published-print",
            "published-online",
            "published",
            "issued",
            "created",
            "URL",
            "abstract",
        ]),
    }

    items = crossref_fetch_cursor(
        session,
        params=params,
        rows=CROSSREF_ROWS_GENERIC,
        max_items=CROSSREF_MAX_ITEMS_PER_QUERY,
    )

    out: List[PaperRecord] = []
    for item in items:
        rec = build_crossref_record(
            body=body,
            search_mode="generic_body",
            queried_term=query_text,
            queried_sample_id="",
            item=item,
            known_id_set=known_id_set,
            source_db="crossref",
        )
        if rec and record_is_in_range(rec.publication_date, date_from, date_to):
            out.append(rec)

    return out


# ============================================================
# ADS parsing and search
# ============================================================

def parse_ads_date(doc: Dict[str, Any]) -> str:
    for key in ("date", "pubdate"):
        if doc.get(key):
            return str(doc[key])
    if doc.get("year"):
        return str(doc["year"])
    return ""


def ads_pubdate_bounds(date_from: dt.date, date_to: dt.date) -> Tuple[str, str]:
    return f"{date_from.year:04d}-{date_from.month:02d}", f"{date_to.year:04d}-{date_to.month:02d}"


def build_ads_record(
    *,
    body: str,
    search_mode: str,
    queried_term: str,
    queried_sample_id: str,
    doc: Dict[str, Any],
    known_id_set: Set[str],
    source_db: str,
) -> Optional[PaperRecord]:
    title = " ".join(doc.get("title", [])) if isinstance(doc.get("title"), list) else str(doc.get("title", "") or "")
    authors = "; ".join(doc.get("author", [])) if isinstance(doc.get("author"), list) else str(doc.get("author", "") or "")
    journal = html.unescape(str(doc.get("pub", "") or ""))
    abstract = normalize_whitespace(doc.get("abstract", "") or "")
    bibcode = str(doc.get("bibcode", "") or "")
    pub_date = parse_ads_date(doc)

    keywords = "; ".join(doc.get("keyword", [])) if isinstance(doc.get("keyword"), list) else str(doc.get("keyword", "") or "")
    identifiers = "; ".join(doc.get("identifier", [])) if isinstance(doc.get("identifier"), list) else str(doc.get("identifier", "") or "")

    doi = ""
    if isinstance(doc.get("doi"), list) and doc["doi"]:
        doi = normalize_doi(doc["doi"][0])
    elif isinstance(doc.get("doi"), str):
        doi = normalize_doi(doc["doi"])

    url = doi_to_url(doi) if doi else (f"https://ui.adsabs.harvard.edu/abs/{bibcode}/abstract" if bibcode else "")

    combined = normalize_whitespace(" ".join([title, abstract, journal, keywords, identifiers]))
    matched_ids = extract_valid_sample_ids(combined, body, known_id_set)

    score, reasons = score_relevance(
        source_db=source_db,
        search_mode=search_mode,
        sample_id=queried_sample_id,
        body=body,
        title=title,
        abstract=abstract,
        journal=journal,
        extra_text=" ".join([keywords, identifiers]),
        matched_sample_ids=matched_ids,
    )

    if not keep_record(
        body=body,
        search_mode=search_mode,
        score=score,
        title=title,
        abstract=abstract,
        matched_sample_ids=matched_ids,
    ):
        return None

    return PaperRecord(
        source_db=source_db,
        body=body,
        search_mode=search_mode,
        queried_term=queried_term,
        queried_sample_id=queried_sample_id,
        matched_sample_ids=matched_ids,
        title=title,
        authors=authors,
        journal=journal,
        publication_date=pub_date,
        doi=doi,
        url=url,
        abstract=abstract,
        bibcode=bibcode,
        relevance_score=score,
        reasons=reasons,
    )


def search_ads_exact_sample(
    session: requests.Session,
    *,
    sample_id: str,
    body: str,
    date_from: dt.date,
    date_to: dt.date,
    ads_token: str,
    known_id_set: Set[str],
) -> List[PaperRecord]:
    if not ads_token:
        return []

    cfg = BODY_CONFIG[body]
    body_clause = " OR ".join([f'"{t}"' for t in cfg["body_terms"][:3]])
    start_m, end_m = ads_pubdate_bounds(date_from, date_to)

    query = (
        f'full:"{sample_id}" '
        f'AND full:({body_clause}) '
        f'AND pubdate:[{start_m} TO {end_m}] '
        f'AND property:refereed'
    )

    params = {
        "q": query,
        "fl": ",".join([
            "title",
            "author",
            "pub",
            "doi",
            "abstract",
            "bibcode",
            "date",
            "pubdate",
            "year",
            "keyword",
            "identifier",
        ]),
        "rows": ADS_ROWS_EXACT,
        "sort": "date desc",
    }
    headers = {"Authorization": f"Bearer {ads_token}"}

    r = safe_get(session, ADS_API, params=params, headers=headers)
    if r is None:
        return []

    try:
        payload = r.json()
        docs = payload.get("response", {}).get("docs", [])
    except Exception as exc:
        eprint(f"[WARN] ADS JSON parse failed for exact sample {sample_id}: {exc}")
        return []

    out: List[PaperRecord] = []
    for doc in docs:
        rec = build_ads_record(
            body=body,
            search_mode="exact_sample",
            queried_term=sample_id,
            queried_sample_id=sample_id,
            doc=doc,
            known_id_set=known_id_set,
            source_db="ads",
        )
        if rec and record_is_in_range(rec.publication_date, date_from, date_to):
            out.append(rec)

    return out


def search_ads_generic_query(
    session: requests.Session,
    *,
    query_text: str,
    body: str,
    date_from: dt.date,
    date_to: dt.date,
    ads_token: str,
    known_id_set: Set[str],
) -> List[PaperRecord]:
    if not ads_token:
        return []

    start_m, end_m = ads_pubdate_bounds(date_from, date_to)

    query = (
        f'({query_text}) '
        f'AND pubdate:[{start_m} TO {end_m}] '
        f'AND property:refereed'
    )

    params = {
        "q": query,
        "fl": ",".join([
            "title",
            "author",
            "pub",
            "doi",
            "abstract",
            "bibcode",
            "date",
            "pubdate",
            "year",
            "keyword",
            "identifier",
        ]),
        "rows": ADS_ROWS_GENERIC,
        "sort": "date desc",
    }
    headers = {"Authorization": f"Bearer {ads_token}"}

    r = safe_get(session, ADS_API, params=params, headers=headers)
    if r is None:
        return []

    try:
        payload = r.json()
        docs = payload.get("response", {}).get("docs", [])
    except Exception as exc:
        eprint(f"[WARN] ADS JSON parse failed for generic query {query_text}: {exc}")
        return []

    out: List[PaperRecord] = []
    for doc in docs:
        rec = build_ads_record(
            body=body,
            search_mode="generic_body",
            queried_term=query_text,
            queried_sample_id="",
            doc=doc,
            known_id_set=known_id_set,
            source_db="ads",
        )
        if rec and record_is_in_range(rec.publication_date, date_from, date_to):
            out.append(rec)

    return out


# ============================================================
# Deduplication / sorting
# ============================================================

def deduplicate_records_per_body(records: Sequence[PaperRecord]) -> List[PaperRecord]:
    grouped: Dict[Tuple[str, str], PaperRecord] = {}

    for rec in records:
        if rec.doi:
            key2 = f"doi:{normalize_doi(rec.doi)}"
        elif rec.bibcode:
            key2 = f"bib:{rec.bibcode}"
        else:
            key2 = f"title:{normalize_whitespace(strip_html_tags(rec.title)).lower()}|date:{rec.publication_date}"

        key = (rec.body, key2)

        if key not in grouped:
            grouped[key] = rec
            continue

        old = grouped[key]
        old.matched_sample_ids = unique_preserve_order(old.matched_sample_ids + rec.matched_sample_ids)

        old_sources = set(old.source_db.split("+"))
        if rec.source_db not in old_sources:
            old.source_db = old.source_db + "+" + rec.source_db

        if rec.search_mode != old.search_mode:
            old.search_mode = old.search_mode + "+" + rec.search_mode

        if rec.relevance_score > old.relevance_score:
            old.relevance_score = rec.relevance_score
            old.reasons = rec.reasons

        if not old.abstract and rec.abstract:
            old.abstract = rec.abstract
        if not old.doi and rec.doi:
            old.doi = rec.doi
            old.url = rec.url or old.url
        if not old.bibcode and rec.bibcode:
            old.bibcode = rec.bibcode
        if not old.authors and rec.authors:
            old.authors = rec.authors
        if not old.journal and rec.journal:
            old.journal = rec.journal

    return list(grouped.values())


def deduplicate_records_global(records: Sequence[PaperRecord]) -> List[PaperRecord]:
    """
    Merge the same paper across different asteroid sheets for Quicklook.
    """
    grouped: Dict[str, PaperRecord] = {}

    for rec in records:
        if rec.doi:
            key = f"doi:{normalize_doi(rec.doi)}"
        elif rec.bibcode:
            key = f"bib:{rec.bibcode}"
        else:
            key = f"title:{normalize_whitespace(strip_html_tags(rec.title)).lower()}|date:{rec.publication_date}"

        if key not in grouped:
            grouped[key] = PaperRecord(
                source_db=rec.source_db,
                body=rec.body,
                search_mode=rec.search_mode,
                queried_term=rec.queried_term,
                queried_sample_id=rec.queried_sample_id,
                matched_sample_ids=list(rec.matched_sample_ids),
                title=rec.title,
                authors=rec.authors,
                journal=rec.journal,
                publication_date=rec.publication_date,
                doi=rec.doi,
                url=rec.url,
                abstract=rec.abstract,
                bibcode=rec.bibcode,
                relevance_score=rec.relevance_score,
                reasons=rec.reasons,
            )
            continue

        old = grouped[key]

        # body / source / search_mode は複数併記
        old_body_set = set(old.body.split(" / "))
        if rec.body not in old_body_set:
            old.body = " / ".join(sorted(old_body_set | {rec.body}, key=lambda x: ["Itokawa", "Ryugu", "Bennu"].index(x) if x in ["Itokawa", "Ryugu", "Bennu"] else 999))

        old_source_set = set(old.source_db.split("+"))
        if rec.source_db not in old_source_set:
            old.source_db = old.source_db + "+" + rec.source_db

        old_mode_set = set(old.search_mode.split("+"))
        if rec.search_mode not in old_mode_set:
            old.search_mode = old.search_mode + "+" + rec.search_mode

        old.matched_sample_ids = unique_preserve_order(old.matched_sample_ids + rec.matched_sample_ids)

        if rec.relevance_score > old.relevance_score:
            old.relevance_score = rec.relevance_score
            old.reasons = rec.reasons

        if not old.url and rec.url:
            old.url = rec.url
        if not old.doi and rec.doi:
            old.doi = rec.doi
        if not old.abstract and rec.abstract:
            old.abstract = rec.abstract
        if not old.authors and rec.authors:
            old.authors = rec.authors
        if not old.journal and rec.journal:
            old.journal = rec.journal

    return list(grouped.values())


def sort_records_desc(records: Sequence[PaperRecord]) -> List[PaperRecord]:
    return sorted(
        records,
        key=lambda r: (record_date_to_sortable(r.publication_date), r.relevance_score, strip_html_tags(r.title).lower()),
        reverse=True,
    )


def sort_records_asc(records: Sequence[PaperRecord]) -> List[PaperRecord]:
    return sorted(
        records,
        key=lambda r: (record_date_to_sortable(r.publication_date), strip_html_tags(r.title).lower()),
    )


# ============================================================
# Search orchestration
# ============================================================

def search_all_papers(
    *,
    date_from: dt.date,
    date_to: dt.date,
    email: str,
    ads_token: str,
    use_crossref: bool = True,
    use_ads: bool = True,
) -> Tuple[List[PaperRecord], Dict[str, Any]]:
    user_agent = f"{USER_AGENT_BASE} ({email})"
    session = build_session(user_agent)

    inventory = collect_all_sample_ids(session)

    summary: Dict[str, Any] = {
        "date_from": date_from.isoformat(),
        "date_to": date_to.isoformat(),
        "search_settings": {
            "crossref": use_crossref,
            "ads": use_ads and bool(ads_token),
        },
        "inventory": {},
    }

    all_records: List[PaperRecord] = []
    futures = []

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
        for body, info in inventory.items():
            sample_ids = info["sample_ids"]
            known_id_set = set(sample_ids)

            summary["inventory"][body] = {
                "sample_count": len(sample_ids),
                "sample_ids": sample_ids,
                "page_summary": info["page_summary"],
            }

            eprint(f"[INFO] {body}: all sample IDs = {len(sample_ids)}")

            # 1) exact sample-id search for ALL collected sample IDs
            for sid in sample_ids:
                if use_crossref:
                    futures.append(
                        ex.submit(
                            search_crossref_exact_sample,
                            session,
                            sample_id=sid,
                            body=body,
                            date_from=date_from,
                            date_to=date_to,
                            email=email,
                            known_id_set=known_id_set,
                        )
                    )
                if use_ads and ads_token:
                    futures.append(
                        ex.submit(
                            search_ads_exact_sample,
                            session,
                            sample_id=sid,
                            body=body,
                            date_from=date_from,
                            date_to=date_to,
                            ads_token=ads_token,
                            known_id_set=known_id_set,
                        )
                    )

            # 2) broad body-level search
            for q in BODY_CONFIG[body]["generic_queries"]:
                if use_crossref:
                    futures.append(
                        ex.submit(
                            search_crossref_generic_query,
                            session,
                            query_text=q,
                            body=body,
                            date_from=date_from,
                            date_to=date_to,
                            email=email,
                            known_id_set=known_id_set,
                        )
                    )
                if use_ads and ads_token:
                    if body == "Itokawa":
                        ads_q = f'full:("{q}" OR "Itokawa" OR "Hayabusa")'
                    else:
                        ads_q = f'full:("{q}")'
                    futures.append(
                        ex.submit(
                            search_ads_generic_query,
                            session,
                            query_text=ads_q,
                            body=body,
                            date_from=date_from,
                            date_to=date_to,
                            ads_token=ads_token,
                            known_id_set=known_id_set,
                        )
                    )

        total = len(futures)
        for i, fut in enumerate(as_completed(futures), start=1):
            try:
                recs = fut.result()
                all_records.extend(recs)
            except Exception as exc:
                eprint(f"[WARN] worker failed: {exc}")

            if i % 50 == 0 or i == total:
                eprint(f"[INFO] completed {i}/{total} search jobs")

    per_body = deduplicate_records_per_body(all_records)
    per_body = [r for r in per_body if record_is_in_range(r.publication_date, date_from, date_to)]
    per_body = sort_records_desc(per_body)

    summary["raw_hits"] = len(all_records)
    summary["deduplicated_hits_per_body"] = len(per_body)
    for body in ("Ryugu", "Bennu", "Itokawa"):
        summary[f"{body.lower()}_papers"] = sum(1 for r in per_body if r.body == body)

    return per_body, summary


# ============================================================
# Quicklook / citation formatting
# ============================================================

def year_from_publication_date(date_str: str) -> str:
    m = re.match(r"^(\d{4})", date_str or "")
    return m.group(1) if m else "n.d."


def clean_title_for_citation(title: str) -> str:
    return normalize_whitespace(html.unescape(strip_html_tags(title)))


def citation_like_string(rec: PaperRecord) -> str:
    authors = rec.authors if rec.authors else ""
    year = year_from_publication_date(rec.publication_date)
    title = clean_title_for_citation(rec.title)
    journal = html.unescape(rec.journal or "").strip()

    parts = []
    if authors:
        parts.append(authors)
    parts.append(f"({year})")
    parts.append(f'"{title}"')
    if journal:
        parts.append(journal)

    return ", ".join(parts) + "."


def asteroid_display_from_body(body_value: str) -> str:
    """
    body_value may be:
    - 'Ryugu'
    - 'Bennu'
    - 'Itokawa'
    - 'Ryugu / Bennu'
    etc.
    Return standardized order.
    """
    order = ["Itokawa", "Ryugu", "Bennu"]
    parts = [x.strip() for x in body_value.split("/") if x.strip()]
    uniq = []
    for name in order:
        if name in parts:
            uniq.append(name)
    for name in parts:
        if name not in uniq:
            uniq.append(name)
    return " / ".join(uniq)


def matched_ids_display(matched_ids: Sequence[str]) -> str:
    return "; ".join(matched_ids) if matched_ids else "No"


# ============================================================
# Excel output
# ============================================================

def style_header(ws, row_num: int = 1) -> None:
    fill = PatternFill(fill_type="solid", fgColor="1F4E78")
    font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="D9E1F2")
    border = Border(bottom=thin)

    for cell in ws[row_num]:
        cell.fill = fill
        cell.font = font
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def autosize_worksheet(ws, min_width: int = 12, max_width: int = 60) -> None:
    dims: Dict[int, int] = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            val = str(cell.value)
            width = min(max(len(val) + 2, min_width), max_width)
            dims[cell.column] = max(dims.get(cell.column, min_width), width)
    for col_idx, width in dims.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def freeze_and_filter(ws) -> None:
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_summary_sheet(wb: Workbook, summary: Dict[str, Any], output_path: str) -> None:
    ws = wb.active
    ws.title = "Summary"

    rows = [
        ["Output file", output_path],
        ["Created (UTC)", created_utc_str()],
        ["Date from", summary.get("date_from", "")],
        ["Date to", summary.get("date_to", "")],
        ["Crossref enabled", summary.get("search_settings", {}).get("crossref", False)],
        ["ADS enabled", summary.get("search_settings", {}).get("ads", False)],
        ["Raw hits", summary.get("raw_hits", 0)],
        ["Deduplicated hits (per-body)", summary.get("deduplicated_hits_per_body", 0)],
        ["Ryugu papers", summary.get("ryugu_papers", 0)],
        ["Bennu papers", summary.get("bennu_papers", 0)],
        ["Itokawa papers", summary.get("itokawa_papers", 0)],
        [],
        ["Body", "All sample count", "Sample IDs (semicolon-separated)"],
    ]

    for row in rows:
        ws.append(row)

    style_header(ws, 13)

    for body in ("Ryugu", "Bennu", "Itokawa"):
        info = summary.get("inventory", {}).get(body, {})
        ws.append([
            body,
            info.get("sample_count", 0),
            "; ".join(info.get("sample_ids", [])),
        ])

    autosize_worksheet(ws)
    ws.freeze_panes = "A13"


def write_quicklook_sheet(wb: Workbook, records: Sequence[PaperRecord]) -> None:
    ws = wb.create_sheet(title="Quicklook")
    ws.append(["Asteroid", "Matched sample IDs", "Paper", "URL"])
    style_header(ws, 1)

    global_unique = deduplicate_records_global(records)

    for rec in sort_records_asc(global_unique):
        citation = citation_like_string(rec)
        url = rec.url or doi_to_url(rec.doi)
        asteroid = asteroid_display_from_body(rec.body)
        matched_ids = matched_ids_display(rec.matched_sample_ids)
        ws.append([asteroid, matched_ids, citation, url])

    freeze_and_filter(ws)

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        # no wrap text as requested
        row[0].alignment = Alignment(wrap_text=False, vertical="top")
        row[1].alignment = Alignment(wrap_text=False, vertical="top")
        row[2].alignment = Alignment(wrap_text=False, vertical="top")
        row[3].alignment = Alignment(wrap_text=False, vertical="top")
        if row[3].value:
            row[3].hyperlink = str(row[3].value)
            row[3].style = "Hyperlink"

    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 35
    ws.column_dimensions["C"].width = 140
    ws.column_dimensions["D"].width = 60


def write_body_sheet(wb: Workbook, body: str, records: Sequence[PaperRecord]) -> None:
    ws = wb.create_sheet(title=body)
    headers = [
        "publication_date",
        "title",
        "authors",
        "journal",
        "doi",
        "url",
        "source_db",
        "search_mode",
        "queried_term",
        "queried_sample_id",
        "matched_sample_ids",
        "relevance_score",
        "reasons",
        "bibcode",
        "abstract",
    ]
    ws.append(headers)
    style_header(ws, 1)

    for rec in sort_records_desc([r for r in records if r.body == body]):
        ws.append([
            rec.publication_date,
            clean_title_for_citation(rec.title),
            rec.authors,
            html.unescape(rec.journal),
            rec.doi,
            rec.url,
            rec.source_db,
            rec.search_mode,
            rec.queried_term,
            rec.queried_sample_id,
            "; ".join(rec.matched_sample_ids),
            rec.relevance_score,
            rec.reasons,
            rec.bibcode,
            rec.abstract,
        ])

    freeze_and_filter(ws)
    autosize_worksheet(ws)

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        row[11].number_format = "0.0"

    for col_letter in ("B", "C", "D", "O"):
        for cell in ws[col_letter]:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        doi_cell = row[4]
        url_cell = row[5]
        if doi_cell.value:
            doi_cell.hyperlink = doi_to_url(str(doi_cell.value))
            doi_cell.style = "Hyperlink"
        if url_cell.value:
            url_cell.hyperlink = str(url_cell.value)
            url_cell.style = "Hyperlink"


def save_xlsx(records: Sequence[PaperRecord], summary: Dict[str, Any], output_dir: str) -> str:
    os.makedirs(output_dir, exist_ok=True)
    output_path = os.path.join(output_dir, f"jaxa_sample_papers_{timestamp_utc_str()}.xlsx")

    wb = Workbook()
    write_summary_sheet(wb, summary, output_path)
    write_quicklook_sheet(wb, records)
    for body in ("Ryugu", "Bennu", "Itokawa"):
        write_body_sheet(wb, body, records)

    wb.save(output_path)
    return output_path


# ============================================================
# Console summary
# ============================================================

def print_console_summary(records: Sequence[PaperRecord], summary: Dict[str, Any], output_path: str) -> None:
    print("=" * 88)
    print(f"Date from               : {summary['date_from']}")
    print(f"Date to                 : {summary['date_to']}")
    print(f"Crossref enabled        : {summary['search_settings']['crossref']}")
    print(f"ADS enabled             : {summary['search_settings']['ads']}")
    print(f"Raw hits                : {summary['raw_hits']}")
    print(f"Deduplicated hits/body  : {summary['deduplicated_hits_per_body']}")
    print(f"Ryugu papers            : {summary['ryugu_papers']}")
    print(f"Bennu papers            : {summary['bennu_papers']}")
    print(f"Itokawa papers          : {summary['itokawa_papers']}")
    print("-" * 88)

    for body in ("Ryugu", "Bennu", "Itokawa"):
        info = summary["inventory"][body]
        print(f"{body} all sample IDs     : {info['sample_count']}")
        print(f"{body} source pages      : {info['page_summary']}")
    print("-" * 88)

    preview = sort_records_desc(records)[:30]
    if preview:
        for i, rec in enumerate(preview, start=1):
            print(f"[{i}] {rec.publication_date} | {rec.body} | {clean_title_for_citation(rec.title)}")
            print(f"    journal={html.unescape(rec.journal)}")
            print(f"    sample={'; '.join(rec.matched_sample_ids)}")
            print(f"    score={rec.relevance_score:.1f} | source={rec.source_db} | mode={rec.search_mode}")
            print(f"    url={rec.url}")
            print()
    else:
        print("No papers matched the current filters.")

    print("=" * 88)
    print(f"Saved workbook          : {output_path}")

    if summary["search_settings"]["ads"] is False:
        print()
        print("[NOTE] ADS token was not provided, so Crossref-only mode was used.")
        print("       For sample-based literature, ADS often improves recall substantially.")


# ============================================================
# Args
# ============================================================

def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Find papers related to JAXA-handled Ryugu/Bennu/Itokawa samples."
    )
    parser.add_argument("--months", type=int, default=DEFAULT_MONTHS, help="Recent N months to search if date range is not given.")
    parser.add_argument("--date-from", type=str, default=DEFAULT_DATE_FROM, help="Publication start date YYYY-MM-DD.")
    parser.add_argument("--date-to", type=str, default=DEFAULT_DATE_TO, help="Publication end date YYYY-MM-DD.")
    parser.add_argument("--email", type=str, default=DEFAULT_EMAIL, help="Email for Crossref polite pool.")
    parser.add_argument("--ads-token", type=str, default=DEFAULT_ADS_TOKEN, help="NASA ADS API token.")
    parser.add_argument("--no-ads", action="store_true", help="Disable ADS.")
    parser.add_argument("--no-crossref", action="store_true", help="Disable Crossref.")
    parser.add_argument("--output-dir", type=str, default=OUTPUT_DIR, help="Output directory for XLSX.")

    if "ipykernel" in sys.modules:
        return parser.parse_args([])
    return parser.parse_args()


# ============================================================
# Main
# ============================================================

def main() -> int:
    args = parse_args()

    use_ads = not args.no_ads
    use_crossref = not args.no_crossref

    if not use_ads and not use_crossref:
        print("[ERROR] Both ADS and Crossref are disabled.")
        return 2

    if use_crossref and (not args.email or "@" not in args.email):
        print("[ERROR] Please set a valid email for Crossref via --email or CROSSREF_MAILTO.")
        return 2

    try:
        date_from, date_to = compute_date_range(
            months=args.months,
            date_from_str=args.date_from,
            date_to_str=args.date_to,
        )
    except Exception as exc:
        print(f"[ERROR] Invalid date settings: {exc}")
        return 2

    records, summary = search_all_papers(
        date_from=date_from,
        date_to=date_to,
        email=args.email,
        ads_token=args.ads_token,
        use_crossref=use_crossref,
        use_ads=use_ads,
    )

    output_path = save_xlsx(records, summary, args.output_dir)
    print_console_summary(records, summary, output_path)
    return 0


if __name__ == "__main__":
    exit_code = main()
    if "ipykernel" not in sys.modules and exit_code != 0:
        sys.exit(exit_code)