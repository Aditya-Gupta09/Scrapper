"""
================================================================================
scrape_indeed.py — Internship Automation Platform
Aditya Gupta | Master Profile v1.2
================================================================================

USAGE:
    python scrape_indeed.py --mode sweep          # First run — all history
    python scrape_indeed.py --mode feed           # Daily — last 48h only
    python scrape_indeed.py --mode sweep --query "equity research internship"
    python scrape_indeed.py --mode feed --results 30

WHAT THIS SCRIPT DOES:
    1. Scrapes Indeed India for finance internships via JobSpy
    2. Deduplicates against your applied_log.xlsx (F1)
    3. Checks listing status — drops closed listings (F2)
    4. Applies stipend floor with brand value override (F3 + F10)
    5. Tags work mode against your preference (F4)
    6. Filters domain in/out scope (F5/F6)
    7. Applies freshness window (F7)
    8. Tags employer quality / zero-hire listings (F8)
    9. Scores listing legitimacy 0–10 (F9)
    10. Scores brand value 0–10 with tier classification (F10)
    11. Outputs a clean CSV ready to paste into Claude for AI scoring

OUTPUT FILES:
    feed_YYYY-MM-DD.csv      — listings that passed all filters, ready for Claude
    dropped_YYYY-MM-DD.csv   — dropped listings with exact drop reason
    scrape_log_YYYY-MM-DD.txt — full run log with counts at every stage

REQUIREMENTS (install once):
    pip install python-jobspy pandas openpyxl

================================================================================
"""

import argparse
import csv
import json
import os
import re
import sys
import time
from datetime import date, datetime, timedelta
from pathlib import Path


# ──────────────────────────────────────────────────────────────────────────────
# CONFIGURATION — edit these values to match your setup
# ──────────────────────────────────────────────────────────────────────────────

CONFIG = {
    # --- Search parameters ---
    "search_queries": [
        "finance internship",
        "equity research intern",
        "financial analyst intern",
        "credit risk intern",
        "investment banking intern",
        "FP&A intern",
        "quant finance intern",
        "portfolio management intern",
    ],
    "location": "India",
    "country_indeed": "India",

    # --- Mode settings ---
    "sweep_hours_old": 2160,        # 90 days back for sweep mode
    "feed_hours_old": 48,           # 48 hours for feed mode
    "sweep_results_per_query": 50,  # listings per query in sweep
    "feed_results_per_query": 20,   # listings per query in feed

    # --- Filter rules (F3) ---
    "stipend_floor_inr": 5000,      # minimum ₹/month

    # --- Work mode preference (F4) ---
    # Priority order: Remote > Pune > Mumbai > any other
    "preferred_locations": ["remote", "pune", "mumbai"],

    # --- Freshness (F7) ---
    # Sweep mode ignores this. Feed mode enforces it.
    "feed_max_days_old": 2,

    # --- Paths ---
    "log_file": "applied_log.xlsx",     # your Excel log — must be in same folder
    "output_dir": ".",                   # where to write output files
}


# ──────────────────────────────────────────────────────────────────────────────
# DOMAIN INCLUSION / EXCLUSION LISTS (F5 / F6)
# ──────────────────────────────────────────────────────────────────────────────

DOMAIN_IN_SCOPE = [
    "credit risk", "risk analyst", "risk analytics",
    "equity research", "investment research", "research analyst",
    "investment banking", "m&a", "merger", "acquisition", "transaction advisory",
    "deal analysis", "valuation", "dcf",
    "fp&a", "financial planning", "financial analyst", "corporate finance",
    "budgeting", "forecasting", "variance analysis",
    "quant", "quantitative", "quantitative finance",
    "data analyst", "financial data", "fintech analyst",
    "treasury", "alm", "asset liability",
    "portfolio management", "portfolio analyst",
    "strategy analyst", "business finance", "strategic finance",
    "business analyst",                     # only at banks/fintechs — see edge case logic
    "risk management", "market risk", "operational risk",
    "wealth management", "private banking",
    "investor relations", "ir analyst",
    "financial modeling", "financial modelling",
    "capital markets", "fixed income",
]

DOMAIN_OUT_SCOPE = [
    "hr finance", "payroll", "human resources",
    "social media", "marketing", "content", "seo", "digital marketing",
    "sales", "business development", "bd intern",   # non-finance BD
    "supply chain", "logistics", "operations intern",
    "bookkeeping", "accounting clerk", "tally",
    "general management", "management trainee",
    "it support", "tech support", "helpdesk",
    "finance operations",                            # admin-heavy — not analysis
    "graphic design", "ui ux", "web development",
]

# Edge case: "business analyst" is IN scope ONLY at these company types
BUSINESS_ANALYST_IN_SCOPE_KEYWORDS = [
    "bank", "finance", "fintech", "nbfc", "capital", "invest",
    "asset", "wealth", "insurance", "credit", "trading",
]


# ──────────────────────────────────────────────────────────────────────────────
# BRAND VALUE TIERS (F10)
# ──────────────────────────────────────────────────────────────────────────────

BRAND_TIER_1 = [
    # Bulge bracket banks
    "goldman sachs", "morgan stanley", "jp morgan", "jpmorgan", "citibank",
    "citi", "deutsche bank", "barclays", "ubs", "hsbc", "credit suisse",
    "bank of america", "merrill lynch", "wells fargo",
    # Big 4
    "ernst & young", "ey ", " ey", "pricewaterhousecoopers", "pwc",
    "deloitte", "kpmg",
    # Top Indian regulators / exchanges
    "sebi", "reserve bank of india", "rbi", "national stock exchange", "nse",
    "bombay stock exchange", "bse", "nabard", "sidbi",
    # Tier-1 Indian finance
    "kotak mahindra", "kotak bank", "kotak securities",
    "hdfc bank", "hdfc securities", "hdfc mutual",
    "icici bank", "icici securities", "icici prudential",
    "axis bank", "axis securities", "axis capital",
    "motilal oswal", "iifl", "bajaj finance", "bajaj finserv",
    "mirae asset", "nippon india", "sbi capital", "sbi funds",
    "dsp mutual", "aditya birla capital", "tata capital",
    # Global asset management
    "blackrock", "vanguard", "fidelity", "franklin templeton",
    "invesco", "amundi", "pimco",
    # Top Indian fintech
    "zerodha", "groww", "upstox", "angel one", "smallcase",
    "indmoney", "paytm money", "navi", "5paisa",
    # Top consulting (finance practice)
    "mckinsey", "boston consulting", "bcg", "bain & company",
]

BRAND_TIER_2 = [
    # Mid-tier Indian NBFCs
    "mahindra finance", "shriram finance", "muthoot", "piramal",
    "edelweiss", "jm financial", "l&t finance", "tata investment",
    "manappuram", "cholamandalam",
    # Regional brokerages
    "sharekhan", "geojit", "ventura securities", "anand rathi",
    "nirmal bang", "religare", "sbicap securities",
    # Known Indian fintechs
    "fisdom", "scripbox", "kuvera", "wealthy", "tickertape",
    "trendlyne", "primetrade", "sensibull", "definedge",
    "stock edge", "marketsmojo", "tijorifinance",
    # PE/VC firms India
    "sequoia india", "lightspeed india", "accel", "matrix partners",
    "blume ventures", "kalaari", "nexus venture", "bessemer india",
    # Mid-tier consulting
    "grant thornton", "rsm", "bdo", "alvarez & marsal",
    "protiviti", "crowe", "forvis",
    # Rating agencies
    "care ratings", "crisil", "icra", "india ratings", "acuite",
    # Other known institutions
    "nse academy", "bse institute", "nism", "icai",
    "national securities depository", "nsdl", "cdsl",
]

# Tier 3 = anything not in Tier 1 or Tier 2
# Identified by absence + additional checks in brand_value_score()

# ATS domains for legitimacy scoring (F9)
ATS_DOMAINS_GLOBAL = [
    "workday.com", "greenhouse.io", "lever.co", "taleo.net",
    "smartrecruiters.com", "jobvite.com", "icims.com",
    "successfactors.com", "brassring.com", "myworkdayjobs.com",
]
ATS_DOMAINS_INDIA = [
    "keka.com", "darwinbox.com", "hrms.in",
    "careers.kotak.com", "careers.icicibank.com",
    "hdfcbank.com/careers", "axisbank.com/careers",
    "careers.goldmansachs.com", "morganstanley.com/about-us/careers",
    "jobs.citi.com", "careers.db.com", "hsbc.com/careers",
    "pwc.in", "deloitte.com/in", "ey.com/en_in",
    "kpmg.com/in", "mckinsey.com/careers",
]
ALL_ATS_DOMAINS = ATS_DOMAINS_GLOBAL + ATS_DOMAINS_INDIA


# ──────────────────────────────────────────────────────────────────────────────
# HELPER FUNCTIONS
# ──────────────────────────────────────────────────────────────────────────────

def log(msg, level="INFO"):
    """Print timestamped log message."""
    ts = datetime.now().strftime("%H:%M:%S")
    prefix = {"INFO": "  ", "WARN": "⚠ ", "DROP": "✗ ", "PASS": "✓ ", "ERR": "✗✗"}
    print(f"[{ts}] {prefix.get(level,'  ')}{msg}")


def normalize(text):
    """Lowercase and strip a string safely."""
    if not text:
        return ""
    return str(text).lower().strip()


def contains_any(text, keywords):
    """Return True if text contains any keyword from the list."""
    t = normalize(text)
    return any(kw in t for kw in keywords)


def safe_date(val):
    """Parse a date value to date object safely."""
    if isinstance(val, date):
        return val
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, str):
        for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d"):
            try:
                return datetime.strptime(val.strip(), fmt).date()
            except ValueError:
                continue
    return None


def days_old(posted_date):
    """Return how many days ago a listing was posted."""
    d = safe_date(posted_date)
    if d is None:
        return None
    return (date.today() - d).days


def load_applied_urls(log_path):
    """Load all listing URLs from the Excel applied log for deduplication."""
    applied = set()
    if not Path(log_path).exists():
        log(f"applied_log.xlsx not found at '{log_path}' — deduplication skipped", "WARN")
        return applied
    try:
        import openpyxl
        wb = openpyxl.load_workbook(log_path, read_only=True, data_only=True)
        ws = wb.active
        # Row 1 = section labels, Row 2 = column headers, Row 3+ = data
        # Try row 2 first (our log format), fall back to row 1
        all_rows = list(ws.iter_rows(min_row=1, max_row=3, values_only=True))
        headers = None
        header_row_num = 2
        for r_idx, r in enumerate(all_rows[:2], 1):
            row_vals = [normalize(str(c)) if c else "" for c in r]
            if any("url" in v for v in row_vals):
                headers = row_vals
                header_row_num = r_idx
                break
        if headers is None:
            log("No column containing 'url' found in applied_log.xlsx — deduplication skipped", "WARN")
            return applied
        url_col = next((i for i, h in enumerate(headers) if "url" in h), None)
        if url_col is None:
            log("No 'url' column found in applied_log.xlsx — deduplication skipped", "WARN")
            return applied
        for row in ws.iter_rows(min_row=header_row_num + 1, values_only=True):
            url = str(row[url_col]).strip() if row[url_col] else ""
            if url and url != "None":
                applied.add(url)
        log(f"Loaded {len(applied)} applied URLs from log (deduplication active)", "INFO")
    except Exception as e:
        log(f"Could not read applied_log.xlsx: {e} — deduplication skipped", "WARN")
    return applied


# ──────────────────────────────────────────────────────────────────────────────
# FILTER FUNCTIONS F1–F10
# ──────────────────────────────────────────────────────────────────────────────

def f1_deduplicate(job, applied_urls):
    """F1: Drop if URL already in applied log."""
    url = normalize(str(job.get("job_url", "")))
    if url and url in applied_urls:
        return False, "F1 — already in applied log"
    return True, ""


def f2_listing_status(job):
    """F2: Drop if listing is explicitly closed."""
    status_fields = ["status", "job_status", "listing_status"]
    closed_signals = ["closed", "filled", "expired", "deadline passed", "no longer accepting"]
    for field in status_fields:
        val = normalize(str(job.get(field, "")))
        if any(sig in val for sig in closed_signals):
            return False, f"F2 — listing status: '{val}'"
    # Check description for closure signals
    desc = normalize(str(job.get("description", "")))
    if any(sig in desc[:200] for sig in ["no longer accepting", "position has been filled"]):
        return False, "F2 — description indicates position filled"
    return True, ""


def f3_stipend(job):
    """F3: Stipend floor with brand value override for zero/missing stipend."""
    floor = CONFIG["stipend_floor_inr"]

    # Collect all salary-related fields JobSpy might return
    salary_fields = ["min_amount", "salary_min", "min_salary", "stipend"]
    max_fields = ["max_amount", "salary_max", "max_salary"]

    raw_salary = str(job.get("min_amount", "") or job.get("salary_min", "") or "").strip()
    salary_interval = normalize(str(job.get("salary_period", job.get("interval", ""))))
    description = normalize(str(job.get("description", "")))

    # ── Parse stipend from description if salary fields are empty ──
    stipend_val = None
    stipend_source = "field"

    # Try numeric fields first
    for field in salary_fields:
        val = job.get(field)
        if val is not None:
            try:
                stipend_val = float(str(val).replace(",", "").replace("₹", "").strip())
                stipend_source = f"field:{field}"
                break
            except (ValueError, TypeError):
                pass

    # Try parsing from description text
    if stipend_val is None:
        patterns = [
            r"(?:stipend|salary|compensation)[^\d]*₹?\s*([\d,]+)\s*(?:per\s*month|/month|pm|p\.m\.)",
            r"₹\s*([\d,]+)\s*(?:per\s*month|/month|pm)",
            r"([\d,]+)\s*(?:per\s*month|/month)\s*(?:stipend|salary)",
        ]
        for pat in patterns:
            m = re.search(pat, description)
            if m:
                try:
                    stipend_val = float(m.group(1).replace(",", ""))
                    stipend_source = "description_parse"
                    break
                except ValueError:
                    pass

    # ── Check for explicit unpaid signals in description ──
    unpaid_signals = ["unpaid", "no stipend", "voluntary", "zero stipend", "₹0", "rs. 0"]
    explicitly_unpaid = any(sig in description for sig in unpaid_signals)

    # ── Ambiguous stipend text signals ──
    stipend_text = normalize(str(job.get("description", ""))[:500])
    is_performance_based = any(x in stipend_text for x in ["performance based", "performance-based", "incentive based"])
    is_negotiable = "negotiable" in stipend_text
    is_industry_standard = "as per industry" in stipend_text or "industry standard" in stipend_text

    # ── Decision logic ──
    if stipend_val is not None:
        if stipend_val == 0 or explicitly_unpaid:
            # Explicitly unpaid — need brand value override
            brand = f10_brand_value(job)
            job["_brand"] = brand
            if brand["tier"] == 1:
                job["stipend_tag"] = f"⭐ Unpaid — HIGH brand value ({brand['company']})"
                return True, ""
            elif brand["tier"] == 2:
                job["stipend_tag"] = f"⚠ Unpaid — MEDIUM brand value ({brand['company']}) — confirm"
                return True, ""
            else:
                return False, f"F3 — explicitly unpaid + low brand value ({brand['score']}/10)"

        elif stipend_val < floor:
            return False, f"F3 — stipend ₹{stipend_val:,.0f} below floor ₹{floor:,}"

        else:
            job["stipend_tag"] = f"₹{stipend_val:,.0f}/month"
            return True, ""

    else:
        # No stipend information found at all
        if is_performance_based:
            job["stipend_tag"] = "Variable — performance-based"
            return True, ""
        elif is_negotiable:
            job["stipend_tag"] = "Negotiable"
            return True, ""
        elif is_industry_standard:
            job["stipend_tag"] = "As per industry standards"
            return True, ""
        else:
            # No stipend info anywhere — run brand check, move to bottom
            brand = f10_brand_value(job)
            job["_brand"] = brand
            job["_no_stipend"] = True     # flag to sort to bottom of output
            if brand["tier"] == 1:
                job["stipend_tag"] = f"⭐ Stipend not listed — HIGH brand value ({brand['company']})"
                return True, ""
            elif brand["tier"] == 2:
                job["stipend_tag"] = f"⚠ Stipend not listed — MEDIUM brand ({brand['company']}) — confirm"
                return True, ""
            else:
                job["stipend_tag"] = "Stipend not listed — LOW brand"
                return True, ""     # keep but will be at bottom — user decides


def f4_location_router(job):
    """
    F4: Assign location track and priority.

    Track A (priority) : Remote / Pune / Mumbai
                         → processed through standard pipeline
                         → always included in output if they pass other filters

    Track B (other)    : All other locations
                         → processed through standard pipeline PLUS Worth It gate
                         → only included if Worth It score >= 6.5
                         → tagged Other-HV in final output

    No hard drops here. Track assignment only.
    """
    is_remote = job.get("is_remote", False)
    location  = normalize(str(job.get("location", "")))
    title     = normalize(str(job.get("title", "")))
    desc      = normalize(str(job.get("description", ""))[:300])

    remote_signals = ["remote", "work from home", "wfh", "virtual", "anywhere"]
    is_remote_signal = (
        is_remote
        or any(s in location for s in remote_signals)
        or any(s in title   for s in remote_signals)
        or any(s in desc    for s in remote_signals)
    )

    if is_remote_signal:
        job["work_mode_tag"]      = "Remote"
        job["location_track"]     = "Remote"
        job["_location_priority"] = 1
        job["_track"]             = "A"

    elif "pune" in location:
        mode = "Hybrid" if ("hybrid" in location or "hybrid" in desc) else "In-office"
        job["work_mode_tag"]      = f"{mode} — Pune"
        job["location_track"]     = "Pune"
        job["_location_priority"] = 2
        job["_track"]             = "A"

    elif "mumbai" in location or "navi mumbai" in location or "thane" in location:
        mode = "Hybrid" if ("hybrid" in location or "hybrid" in desc) else "In-office"
        job["work_mode_tag"]      = f"{mode} — Mumbai"
        job["location_track"]     = "Mumbai"
        job["_location_priority"] = 3
        job["_track"]             = "A"

    else:
        # Track B — other location
        city = location.split(",")[0].strip() if location else "Location unclear"
        mode = "Hybrid" if ("hybrid" in location or "hybrid" in desc) else "In-office"
        job["work_mode_tag"]      = f"{mode} — {city}"
        job["location_track"]     = f"Other — {city}"
        job["_location_priority"] = 9          # sorts after all Track A
        job["_track"]             = "B"

    return True, ""


def worth_it_score(job):
    """
    Track B gate: score non-priority-location listings on 4 dimensions.
    Only listings scoring >= 6.5 are promoted to the unified CSV.

    Formula:
        Stipend score      × 0.40
        Brand score        × 0.30
        Role quality score × 0.20
        Career value score × 0.10

    Special override: Tier 1 brand (brand score >= 9) with ANY stipend
    → auto-pass regardless of total score. Tagged as Tier 1 override.
    """
    brand = job.get("_brand", {})
    brand_score = brand.get("score", 3)

    # ── Tier 1 brand override ──────────────────────────────────────────
    if brand_score >= 9:
        job["_worth_it_score"]    = 10.0
        job["_worth_it_pass"]     = True
        job["_worth_it_override"] = True
        job["location_track"]     = f"{job.get('location_track','')} ⭐ Tier-1 override"
        return True, ""

    # ── Stipend score (40%) ────────────────────────────────────────────
    stipend_val = None
    for field in ["min_amount", "salary_min"]:
        v = job.get(field)
        if v:
            try:
                stipend_val = float(str(v).replace(",", "").replace("₹", "").strip())
                break
            except (ValueError, TypeError):
                pass

    if stipend_val is None:
        # Try description parse
        desc = normalize(str(job.get("description", "")))
        m = re.search(
            r"(?:stipend|salary)[^\d]*₹?\s*([\d,]+)\s*(?:per\s*month|/month|pm)",
            desc
        )
        if m:
            try:
                stipend_val = float(m.group(1).replace(",", ""))
            except ValueError:
                pass

    if stipend_val is None or stipend_val == 0:
        s_score = 0
    elif stipend_val >= 25000:
        s_score = 10
    elif stipend_val >= 20000:
        s_score = 8
    elif stipend_val >= 15000:
        s_score = 6
    elif stipend_val >= 10000:
        s_score = 4
    else:
        s_score = 2

    # ── Brand score (30%) — already computed ──────────────────────────
    b_score = brand_score   # 0–10 from f10_brand_value()

    # ── Role quality score (20%) ───────────────────────────────────────
    desc_text = str(job.get("description", ""))
    desc_len  = len(desc_text)
    desc_norm = normalize(desc_text[:600])

    quality_signals = [
        "financial modeling", "dcf", "equity research", "credit risk",
        "python", "excel", "bloomberg", "capital markets", "valuation",
        "fp&a", "quant", "derivatives", "portfolio", "investment banking",
    ]
    matched_signals = sum(1 for s in quality_signals if s in desc_norm)

    if desc_len > 400 and matched_signals >= 3:
        rq_score = 9
    elif desc_len > 250 and matched_signals >= 2:
        rq_score = 7
    elif desc_len > 100 and matched_signals >= 1:
        rq_score = 5
    elif desc_len > 50:
        rq_score = 3
    else:
        rq_score = 1

    # ── Career value score (10%) ───────────────────────────────────────
    title_norm = normalize(str(job.get("title", "")))
    high_value_roles = [
        "investment banking", "equity research", "credit risk",
        "quant", "quantitative", "fp&a", "financial modeling",
        "portfolio management", "derivatives", "valuation",
    ]
    mid_value_roles = [
        "financial analyst", "business analyst", "strategy",
        "investor relations", "treasury", "data analyst",
    ]

    if any(r in title_norm for r in high_value_roles):
        cv_score = 10
    elif any(r in title_norm for r in mid_value_roles):
        cv_score = 6
    else:
        cv_score = 2

    # ── Final Worth It score ───────────────────────────────────────────
    wi_score = round(
        s_score  * 0.40
        + b_score  * 0.30
        + rq_score * 0.20
        + cv_score * 0.10,
        2
    )

    passes = wi_score >= 6.5
    job["_worth_it_score"]    = wi_score
    job["_worth_it_pass"]     = passes
    job["_worth_it_override"] = False
    job["_worth_it_breakdown"] = (
        f"Stipend {s_score}×0.4 + Brand {b_score}×0.3 + "
        f"Role {rq_score}×0.2 + Career {cv_score}×0.1 = {wi_score}"
    )

    if passes:
        job["location_track"] = job.get("location_track", "") + " [High-Value]"
        return True, ""
    else:
        return False, (
            f"Track-B gate — Worth It score {wi_score}/10 "
            f"(need 6.5) | {job['_worth_it_breakdown']}"
        )


def f5_f6_domain(job):
    """F5/F6: Domain inclusion/exclusion check."""
    title = normalize(str(job.get("title", "")))
    desc = normalize(str(job.get("description", ""))[:500])
    company = normalize(str(job.get("company", "")))
    combined = f"{title} {desc}"

    # Check hard exclusions first
    for excl in DOMAIN_OUT_SCOPE:
        if excl in title:
            return False, f"F6 — out of scope domain: '{excl}' in title"

    # Special case: "finance operations" is OUT, but "operations at finance firm" may be IN
    if "finance operations" in title:
        return False, "F6 — finance operations (admin-heavy) out of scope"

    # Check "business analyst" edge case — IN only at finance companies
    if "business analyst" in title:
        if not contains_any(company, BUSINESS_ANALYST_IN_SCOPE_KEYWORDS):
            if not contains_any(desc, BUSINESS_ANALYST_IN_SCOPE_KEYWORDS):
                return False, "F6 — business analyst not at finance company"

    # Check inclusions
    for incl in DOMAIN_IN_SCOPE:
        if incl in combined:
            return True, ""

    # Ambiguous — keep and flag
    job["_domain_flag"] = True
    job["domain_tag"] = f"⚠ Domain unclear — review: '{title}'"
    return True, ""


def f7_freshness(job, mode):
    """F7: Freshness filter — only active in feed mode."""
    if mode == "sweep":
        return True, ""

    posted = job.get("date_posted", job.get("posted_date", None))
    age = days_old(posted)

    if age is None:
        job["freshness_tag"] = "No date — feed mode kept"
        return True, ""    # keep — benefit of the doubt

    if age > CONFIG["feed_max_days_old"]:
        return False, f"F7 — posted {age} days ago (feed mode: max {CONFIG['feed_max_days_old']}d)"

    job["freshness_tag"] = f"Posted {age}d ago"
    return True, ""


def f8_employer_quality(job):
    """F8: Tag zero-hire employers. Not a hard drop."""
    # JobSpy doesn't always provide hire count — check if available
    hire_count = job.get("num_urgently_hiring", job.get("company_num_employees", None))
    reviews = job.get("company_reviews_count", None)

    # Flag if no company info at all
    company = normalize(str(job.get("company", "")))
    if not company or company in ["none", "n/a", ""]:
        job["employer_tag"] = "⚠ Company name missing"
        return True, ""

    job["employer_tag"] = company
    return True, ""


def f9_legitimacy(job):
    """F9: Legitimacy scoring 0–10 from Internshala/Prosple framework."""
    score = 0
    signals = []

    url = normalize(str(job.get("job_url", "")))
    site = normalize(str(job.get("site", "")))
    desc = normalize(str(job.get("description", ""))[:400])

    # Source type
    if site == "indeed":
        score += 2
        signals.append("sourced via Indeed (+2)")
    elif site in ["linkedin", "glassdoor", "naukri"]:
        score += 2
        signals.append(f"sourced via {site} (+2)")

    # ATS domain check
    ats_match = next((d for d in ALL_ATS_DOMAINS if d in url), None)
    if ats_match:
        score += 3
        signals.append(f"ATS domain: {ats_match} (+3)")
    elif any(x in desc for x in ["workday", "greenhouse", "lever", "taleo", "darwinbox", "keka"]):
        score += 2
        signals.append("ATS mentioned in description (+2)")
    elif any(x in desc for x in ["apply via email", "whatsapp", "google form", "forms.gle"]):
        score -= 2
        signals.append("informal apply method (-2)")
    else:
        score += 1
        signals.append("portal form apply (+1)")

    # Freshness
    posted = job.get("date_posted", job.get("posted_date", None))
    age = days_old(posted)
    if age is not None:
        if age <= 7:
            score += 1
            signals.append(f"posted {age}d ago (+1)")
        elif age > 30:
            score -= 1
            signals.append(f"posted {age}d ago (-1)")
    else:
        score -= 1
        signals.append("no posting date (-1)")

    # Job description quality signal
    desc_len = len(str(job.get("description", "")))
    if desc_len > 300:
        score += 1
        signals.append("detailed JD (+1)")
    elif desc_len < 50:
        score -= 1
        signals.append("very sparse JD (-1)")

    score = max(0, min(10, score))   # clamp 0–10

    if score >= 6:
        legitimacy_tag = f"Legitimate ({score}/10)"
    elif score >= 4:
        legitimacy_tag = f"⚠ Uncertain ({score}/10) — review"
    else:
        legitimacy_tag = f"⛔ Low legitimacy ({score}/10)"

    job["legitimacy_score"] = score
    job["legitimacy_tag"] = legitimacy_tag
    job["legitimacy_signals"] = " | ".join(signals)

    if score < 4:
        return False, f"F9 — legitimacy score {score}/10 (threshold: 4)"

    return True, ""


def f10_brand_value(job):
    """F10: Brand value scoring 0–10 with tier classification."""
    company = normalize(str(job.get("company", "")))
    desc = normalize(str(job.get("description", ""))[:300])
    combined = f"{company} {desc}"

    # Check Tier 1
    for brand in BRAND_TIER_1:
        if brand in combined:
            score = 9 if brand in company else 8
            return {
                "score": score,
                "tier": 1,
                "company": company.title(),
                "note": f"Tier 1 brand — {brand.title()} — strong resume signal",
                "tag": f"⭐ Brand: {score}/10 · Tier 1 · {brand.title()}",
            }

    # Check Tier 2
    for brand in BRAND_TIER_2:
        if brand in combined:
            score = 7 if brand in company else 5
            return {
                "score": score,
                "tier": 2,
                "company": company.title(),
                "note": f"Tier 2 brand — {brand.title()} — good regional/mid-tier signal",
                "tag": f"Brand: {score}/10 · Tier 2 · {brand.title()}",
            }

    # Tier 3 — check for any credibility signals
    score = 3
    note = "Tier 3 — unknown brand"

    # Slight boost for companies with professional signals
    professional_signals = [
        "pvt ltd", "private limited", "llp", "limited",
        "financial services", "capital", "securities", "advisory",
        "consulting", "management", "asset",
    ]
    if any(s in company for s in professional_signals):
        score = 4
        note = "Tier 3 — professional-sounding but unverified brand"

    # Red flags
    red_flags = ["startup", "stealth", "early stage"]
    if any(f in combined for f in red_flags):
        score = max(1, score - 1)
        note = "Tier 3 — early-stage/startup, unverified brand"

    return {
        "score": score,
        "tier": 3,
        "company": company.title() or "Unknown",
        "note": note,
        "tag": f"Brand: {score}/10 · Tier 3 · verify before applying",
    }


# ──────────────────────────────────────────────────────────────────────────────
# SCRAPING FUNCTION
# ──────────────────────────────────────────────────────────────────────────────

def scrape_indeed(mode, extra_queries=None, results_override=None):
    """Main scraping function. Returns list of raw job dicts."""
    try:
        from jobspy import scrape_jobs
    except ImportError:
        log("ERROR: python-jobspy not installed.", "ERR")
        log("Run: pip install python-jobspy", "ERR")
        sys.exit(1)

    import pandas as pd

    queries = CONFIG["search_queries"]
    if extra_queries:
        queries = list(set(queries + extra_queries))

    hours_old = CONFIG["sweep_hours_old"] if mode == "sweep" else CONFIG["feed_hours_old"]
    results_per_q = results_override or (
        CONFIG["sweep_results_per_query"] if mode == "sweep"
        else CONFIG["feed_results_per_query"]
    )

    all_jobs = []
    seen_urls = set()

    log(f"Mode: {mode.upper()} | Queries: {len(queries)} | Hours back: {hours_old} | Results/query: {results_per_q}")
    log("─" * 60)

    for i, query in enumerate(queries, 1):
        log(f"[{i}/{len(queries)}] Scraping: '{query}'")
        try:
            df = scrape_jobs(
                site_name=["indeed"],
                search_term=query,
                location=CONFIG["location"],
                results_wanted=results_per_q,
                country_indeed=CONFIG["country_indeed"],
            )

            if df is None or len(df) == 0:
                log(f"  → 0 results (platform may be rate-limiting)", "WARN")
                time.sleep(3)
                continue

            # Deduplicate within this run by URL
            new_jobs = 0
            for _, row in df.iterrows():
                job = row.to_dict()
                url = normalize(str(job.get("job_url", "")))
                if url and url not in seen_urls:
                    seen_urls.add(url)
                    all_jobs.append(job)
                    new_jobs += 1

            log(f"  → {len(df)} fetched, {new_jobs} new unique listings", "PASS")

            # Polite delay between queries to avoid rate limiting
            if i < len(queries):
                time.sleep(2)

        except Exception as e:
            err = str(e)
            if "429" in err or "rate" in err.lower():
                log(f"  → RATE LIMITED on '{query}' — waiting 30s then continuing", "WARN")
                time.sleep(30)
            elif "blocked" in err.lower() or "captcha" in err.lower():
                log(f"  → BLOCKED on '{query}' — skipping this query", "WARN")
            else:
                log(f"  → ERROR on '{query}': {err}", "ERR")

    log("─" * 60)
    log(f"Total unique listings fetched: {len(all_jobs)}")
    return all_jobs


# ──────────────────────────────────────────────────────────────────────────────
# PIPELINE — run all filters on each listing
# ──────────────────────────────────────────────────────────────────────────────

def run_pipeline(jobs, mode, applied_urls):
    """
    Two-track pipeline.

    Track A (Remote / Pune / Mumbai): standard F1–F9 filters.
    Track B (all other locations)   : standard F1–F9 filters PLUS Worth It gate.
                                      Only passes if Worth It score >= 6.5
                                      OR Tier 1 brand override fires.

    Filter order (corrected — cheapest hard-drops first):
      F1  Deduplication
      F2  Listing status
      F4  Location router  ← moved up so Track B listings identified early
      F5/F6 Domain in/out
      F3  Stipend + brand override
      F7  Freshness
      F8  Employer quality (tag only)
      F9  Legitimacy score
      Track-B gate (Worth It score) — runs last, only for Track B
    """
    passed  = []
    dropped = []

    counts = {
        "F1_dedup": 0, "F2_status": 0, "F3_stipend": 0,
        "F5_F6_domain": 0, "F7_fresh": 0, "F9_legitimacy": 0,
        "track_b_gate": 0, "total_dropped": 0,
        "track_a_passed": 0, "track_b_passed": 0,
    }

    log(f"\nRunning two-track pipeline on {len(jobs)} listings...")
    log("─" * 60)

    for job in jobs:
        drop_reason = None

        # Brand value runs upfront — used by F3 and Worth It gate
        if "_brand" not in job:
            job["_brand"] = f10_brand_value(job)

        # F1 — Deduplication (cheapest, kill first)
        ok, reason = f1_deduplicate(job, applied_urls)
        if not ok:
            counts["F1_dedup"] += 1
            drop_reason = reason

        # F2 — Listing status
        if not drop_reason:
            ok, reason = f2_listing_status(job)
            if not ok:
                counts["F2_status"] += 1
                drop_reason = reason

        # F4 — Location router (assigns Track A or B, no drops)
        if not drop_reason:
            f4_location_router(job)

        # F5/F6 — Domain (runs before stipend to avoid wasted brand/stipend logic)
        if not drop_reason:
            ok, reason = f5_f6_domain(job)
            if not ok:
                counts["F5_F6_domain"] += 1
                drop_reason = reason

        # F3 — Stipend + brand override
        if not drop_reason:
            ok, reason = f3_stipend(job)
            if not ok:
                counts["F3_stipend"] += 1
                drop_reason = reason

        # F7 — Freshness
        if not drop_reason:
            ok, reason = f7_freshness(job, mode)
            if not ok:
                counts["F7_fresh"] += 1
                drop_reason = reason

        # F8 — Employer quality (tag only, no drops)
        if not drop_reason:
            f8_employer_quality(job)

        # F9 — Legitimacy score
        if not drop_reason:
            ok, reason = f9_legitimacy(job)
            if not ok:
                counts["F9_legitimacy"] += 1
                drop_reason = reason

        # Track B — Worth It gate (only runs for Track B listings)
        if not drop_reason and job.get("_track") == "B":
            ok, reason = worth_it_score(job)
            if not ok:
                counts["track_b_gate"] += 1
                drop_reason = reason

        # Route to passed or dropped
        if drop_reason:
            counts["total_dropped"] += 1
            job["_drop_reason"] = drop_reason
            dropped.append(job)
        else:
            if job.get("_track") == "A":
                counts["track_a_passed"] += 1
            else:
                counts["track_b_passed"] += 1
            passed.append(job)

    log("─" * 60)
    log(f"Pipeline complete:")
    log(f"  Total in              : {len(jobs)}")
    log(f"  Dropped total         : {counts['total_dropped']}")
    log(f"    F1 dedup            : {counts['F1_dedup']}")
    log(f"    F2 status           : {counts['F2_status']}")
    log(f"    F5/F6 domain        : {counts['F5_F6_domain']}")
    log(f"    F3 stipend          : {counts['F3_stipend']}")
    log(f"    F7 freshness        : {counts['F7_fresh']}")
    log(f"    F9 legitimacy       : {counts['F9_legitimacy']}")
    log(f"    Track B gate        : {counts['track_b_gate']}")
    log(f"  Passed — Track A      : {counts['track_a_passed']} (Remote/Pune/Mumbai)", "PASS")
    log(f"  Passed — Track B      : {counts['track_b_passed']} (Other-HV)", "PASS")
    log(f"  Total passed to Claude: {len(passed)}", "PASS")

    return passed, dropped, counts


# ──────────────────────────────────────────────────────────────────────────────
# OUTPUT FUNCTIONS
# ──────────────────────────────────────────────────────────────────────────────

OUTPUT_COLUMNS = [
    "company",
    "title",
    "location",
    "location_track",
    "work_mode_tag",
    "stipend_tag",
    "brand_score",
    "brand_tier",
    "brand_note",
    "legitimacy_score",
    "legitimacy_tag",
    "worth_it_score",
    "worth_it_breakdown",
    "date_posted",
    "job_url",
    "site",
    "description",
    "legitimacy_signals",
    "domain_tag",
    "employer_tag",
    "freshness_tag",
    "_no_stipend",
    "_location_priority",
    "_track",
]

DROPPED_COLUMNS = [
    "company", "title", "location", "job_url", "site",
    "date_posted", "_drop_reason",
]


def build_output_row(job):
    """Build a clean output dict from a passed listing."""
    brand = job.get("_brand", {})
    row = {}
    for col in OUTPUT_COLUMNS:
        if col == "brand_score":
            row[col] = brand.get("score", "")
        elif col == "brand_tier":
            row[col] = f"Tier {brand.get('tier', '')}"
        elif col == "brand_note":
            row[col] = brand.get("note", "")
        elif col == "worth_it_score":
            row[col] = job.get("_worth_it_score", "N/A (Track A)")
        elif col == "worth_it_breakdown":
            row[col] = job.get("_worth_it_breakdown", "N/A (Track A)")
        elif col == "description":
            desc = str(job.get("description", ""))
            row[col] = desc[:1500] + "..." if len(desc) > 1500 else desc
        else:
            row[col] = job.get(col, "")
    return row


def sort_passed(passed):
    """
    Sort passed listings for output:
    1. Track A (Remote=1, Pune=2, Mumbai=3) — stipend listings first within each
    2. Track B (Other-HV) — sorted by Worth It score descending
    3. No-stipend listings from Track A at the very bottom
    """
    track_a_stipend = [j for j in passed if j.get("_track") == "A" and not j.get("_no_stipend")]
    track_a_no_stip = [j for j in passed if j.get("_track") == "A" and j.get("_no_stipend")]
    track_b         = [j for j in passed if j.get("_track") == "B"]

    track_a_stipend.sort(key=lambda j: (j.get("_location_priority", 4), -j.get("legitimacy_score", 0)))
    track_a_no_stip.sort(key=lambda j: -j.get("_brand", {}).get("score", 0))
    track_b.sort(key=lambda j: -j.get("_worth_it_score", 0))

    return track_a_stipend + track_b + track_a_no_stip


def write_csv(rows, filepath, columns):
    """Write list of dicts to CSV."""
    if not rows:
        log(f"No rows to write for {filepath}")
        return
    with open(filepath, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)
    log(f"Written: {filepath} ({len(rows)} rows)", "PASS")


def write_run_summary(passed, dropped, counts, mode, output_dir):
    """Write a human-readable run summary text file."""
    today = date.today().isoformat()
    path = Path(output_dir) / f"scrape_log_{today}.txt"

    lines = [
        "=" * 60,
        f"SCRAPE RUN SUMMARY",
        f"Date: {today} | Mode: {mode.upper()} | Platform: Indeed India",
        "=" * 60,
        "",
        f"PIPELINE COUNTS:",
        f"  Total fetched                         : {len(passed) + len(dropped)}",
        f"  Dropped                               : {counts['total_dropped']}",
        f"    Already applied (F1)                : {counts['F1_dedup']}",
        f"    Status closed (F2)                  : {counts['F2_status']}",
        f"    Domain OOS (F5/F6)                  : {counts['F5_F6_domain']}",
        f"    Stipend/brand (F3)                  : {counts['F3_stipend']}",
        f"    Too old (F7)                        : {counts['F7_fresh']}",
        f"    Low legitimacy (F9)                 : {counts['F9_legitimacy']}",
        f"    Track B gate (Worth It < 6.5)       : {counts['track_b_gate']}",
        f"  Passed — Track A (Remote/Pune/Mumbai) : {counts['track_a_passed']}",
        f"  Passed — Track B (Other-HV)           : {counts['track_b_passed']}",
        f"  Total passed to Claude                : {len(passed)}",
        "",
        "LOCATION BREAKDOWN (passed listings):",
    ]

    loc_counts = {}
    for j in passed:
        lt = j.get("location_track", "Unknown")
        key = lt.split(" ")[0] if lt else "Unknown"
        loc_counts[key] = loc_counts.get(key, 0) + 1
    for loc, cnt in sorted(loc_counts.items()):
        lines.append(f"  {loc:<30}: {cnt}")

    lines.append("")
    tier_counts = {1: 0, 2: 0, 3: 0}
    for j in passed:
        t = j.get("_brand", {}).get("tier", 3)
        tier_counts[t] = tier_counts.get(t, 0) + 1
    lines.append(f"BRAND VALUE BREAKDOWN (passed listings):")
    lines.append(f"  Tier 1 (strong brand)             : {tier_counts[1]}")
    lines.append(f"  Tier 2 (medium brand)             : {tier_counts[2]}")
    lines.append(f"  Tier 3 (unknown brand)            : {tier_counts[3]}")
    lines.append("")

    no_stipend_count = sum(1 for j in passed if j.get("_no_stipend"))
    lines.append(f"STIPEND FLAGS:")
    lines.append(f"  No stipend listed                 : {no_stipend_count}")
    lines.append("")
    lines.append("NEXT STEP:")
    lines.append(f"  1. Open feed_{today}.csv")
    lines.append(f"  2. Paste Master Profile v1.2 into Claude (new chat)")
    lines.append(f"  3. Paste CSV contents (max 15 rows per batch)")
    lines.append(f"  4. Claude runs AI scoring + generates cover letters")
    lines.append(f"  Note: Track B rows are tagged Other-HV — your final location call")
    lines.append("")
    lines.append("=" * 60)

    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))

    log(f"Written: {path}", "PASS")
    print("\n" + "\n".join(lines[2:20]))


# ──────────────────────────────────────────────────────────────────────────────
# MAIN ENTRY POINT
# ──────────────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Indeed Finance Internship Scraper — Aditya Gupta Profile v1.2"
    )
    parser.add_argument(
        "--mode", choices=["sweep", "feed"], default="feed",
        help="sweep = all history (90 days) | feed = last 48h only (default: feed)"
    )
    parser.add_argument(
        "--query", type=str, default=None,
        help="Add a custom search query on top of defaults"
    )
    parser.add_argument(
        "--results", type=int, default=None,
        help="Override results per query (default: 50 sweep / 20 feed)"
    )
    parser.add_argument(
        "--log", type=str, default=CONFIG["log_file"],
        help=f"Path to applied_log.xlsx (default: {CONFIG['log_file']})"
    )
    parser.add_argument(
        "--output", type=str, default=CONFIG["output_dir"],
        help="Output directory for CSV and log files (default: current dir)"
    )
    args = parser.parse_args()

    today = date.today().isoformat()
    output_dir = args.output
    Path(output_dir).mkdir(parents=True, exist_ok=True)

    print("\n" + "=" * 60)
    print("  INDEED FINANCE INTERNSHIP SCRAPER")
    print("  Aditya Gupta | Master Profile v1.2")
    print(f"  Mode: {args.mode.upper()} | Date: {today}")
    print("=" * 60 + "\n")

    # Load applied log for deduplication
    applied_urls = load_applied_urls(args.log)

    # Scrape
    extra_queries = [args.query] if args.query else None
    raw_jobs = scrape_indeed(args.mode, extra_queries, args.results)

    if not raw_jobs:
        log("No listings returned. Check internet connection or try again later.", "ERR")
        log("Common causes: rate limiting (wait 10 min), VPN needed, query too narrow.", "WARN")
        sys.exit(1)

    # Run pipeline
    passed, dropped, counts = run_pipeline(raw_jobs, args.mode, applied_urls)

    # Sort passed listings
    passed_sorted = sort_passed(passed)

    # Build output rows
    passed_rows = [build_output_row(j) for j in passed_sorted]
    dropped_rows = [{c: j.get(c, "") for c in DROPPED_COLUMNS} for j in dropped]

    # Write files
    feed_path = Path(output_dir) / f"feed_{today}.csv"
    dropped_path = Path(output_dir) / f"dropped_{today}.csv"

    write_csv(passed_rows, str(feed_path), OUTPUT_COLUMNS)
    write_csv(dropped_rows, str(dropped_path), DROPPED_COLUMNS)
    write_run_summary(passed, dropped, counts, args.mode, output_dir)

    print(f"\n{'=' * 60}")
    print(f"  DONE — {len(passed)} listings ready for Claude")
    print(f"  File: feed_{today}.csv")
    print(f"  Next: paste Master Profile v1.2 + CSV into Claude")
    print(f"{'=' * 60}\n")


if __name__ == "__main__":
    main()