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
# V2 DOMAIN / BRAND / ATS CONFIG
# ──────────────────────────────────────────────────────────────────────────────

FINANCE_CORE_KEYWORDS = [
    "financial analyst", "equity research", "investment banking", "valuation",
    "financial modeling", "financial modelling", "fp&a", "corporate finance",
    "credit risk", "risk analyst", "risk analytics", "treasury",
    "portfolio management", "portfolio analyst", "quant finance", "quantitative finance",
    "capital markets", "fixed income", "derivatives", "asset management",
    "wealth management", "private banking", "investor relations", "ir analyst",
    "deal analysis", "m&a", "merger", "acquisition", "transaction advisory",
    "financial planning", "forecasting", "variance analysis", "business finance",
    "strategic finance", "finance analyst", "investment analyst"
]

FINANCE_ADJACENT_KEYWORDS = [
    "strategy analyst", "business analyst", "operations analyst",
    "finance operations", "commercial finance", "supply chain finance",
    "finance transformation", "finance automation", "data analyst",
    "business analytics", "risk", "analyst", "consulting", "advisory"
]

HARD_NON_FINANCE_KEYWORDS = [
    "content", "social media", "marketing", "seo", "digital marketing",
    "graphic design", "ui ux", "web development", "software engineer",
    "developer", "tech support", "helpdesk", "hr", "human resources",
    "payroll", "recruitment", "talent acquisition", "sales",
    "business development", "bd intern", "customer support",
    "bookkeeping", "accounting clerk", "accountant", "accounts payable",
    "accounts receivable", "tax", "gst", "audit", "internal audit",
]

SOFT_NON_FINANCE_KEYWORDS = [
    "operations intern", "admin", "assistant", "coordination",
    "logistics", "supply chain", "procurement"
]

BUSINESS_ANALYST_FINANCE_CONTEXT = [
    "bank", "finance", "fintech", "nbfc", "capital", "invest",
    "asset", "wealth", "insurance", "credit", "trading",
    "securities", "mutual fund", "asset management"
]

BRAND_TIER_1_V2 = [
    "goldman sachs", "morgan stanley", "jpmorgan", "jp morgan", "citi", "citibank",
    "deutsche bank", "barclays", "ubs", "hsbc", "bank of america", "merrill lynch",
    "wells fargo", "bnp paribas", "société générale", "societe generale", "ing",
    "ey", "ernst & young", "pwc", "pricewaterhousecoopers", "deloitte", "kpmg",
    "rbi", "reserve bank of india", "sebi", "nse", "national stock exchange",
    "bse", "bombay stock exchange", "nabard", "sidbi",
    "kotak", "hdfc", "icici", "axis bank", "axis securities",
    "motilal oswal", "bajaj finance", "bajaj finserv", "aditya birla capital",
    "tata capital", "sbi capital", "sbi funds", "mirae asset",
    "nippon india", "hdfc securities", "icici securities", "icici prudential",
    "blackrock", "vanguard", "fidelity", "franklin templeton",
    "invesco", "amundi", "pimco", "morningstar", "kroll", "spencer stuart",
    "oliver wyman", "mercers", "mercer", "roland berger", "kearney",
    "mckinsey", "bcg", "bain", "bain & company",
    "amazon", "electronic arts", "ea", "colgate-palmolive",
    "microsoft", "google", "alphabet", "apple", "meta",
    "oracle", "salesforce", "adobe", "intuit", "paypal", "visa", "mastercard"
]

BRAND_TIER_2_V2 = [
    "mahindra finance", "shriram finance", "muthoot", "piramal", "edelweiss",
    "jm financial", "l&t finance", "tata investment", "manappuram",
    "cholamandalam", "sharekhan", "geojit", "ventura securities", "anand rathi",
    "nirmal bang", "religare", "sbicap securities", "fisdom", "scripbox",
    "kuvera", "wealthy", "tickertape", "trendlyne", "primetrade", "sensibull",
    "definedge", "stock edge", "marketsmojo", "tijorifinance",
    "sequoia", "lightspeed", "accel", "matrix partners", "blume ventures",
    "kalaari", "nexus venture", "bessemer", "grant thornton", "rsm", "bdo",
    "alvarez & marsal", "protiviti", "crowe", "forvis", "crisil", "icra",
    "care ratings", "india ratings", "acuite", "nse academy", "bse institute",
    "nism", "icai", "nsdl", "cdsl"
]

CORE_FINANCE_ROLE_HINTS = [
    "financial analyst", "equity research", "investment analyst", "investment banking",
    "valuation", "financial modeling", "fp&a", "corporate finance", "credit risk",
    "risk analyst", "portfolio management", "quant", "treasury", "capital markets",
    "derivatives", "wealth management", "private banking", "investor relations"
]

ADJACENT_ROLE_HINTS = [
    "business analyst", "strategy analyst", "operations analyst",
    "finance operations", "commercial finance", "data analyst",
    "finance transformation", "finance automation", "supply chain finance"
]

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
    """
    V2: stipend is no longer a hard drop in pipeline 1.
    It is only tagged here; pipeline 2 can use it softly in the final score.
    """
    floor = CONFIG["stipend_floor_inr"]

    description = normalize(str(job.get("description", "")))
    stipend_val = None

    for field in ["min_amount", "salary_min", "stipend"]:
        val = job.get(field)
        if val is not None:
            try:
                stipend_val = float(str(val).replace(",", "").replace("₹", "").strip())
                break
            except (ValueError, TypeError):
                pass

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
                    break
                except ValueError:
                    pass

    job["_stipend_numeric"] = stipend_val

    if stipend_val is None:
        if any(x in description for x in ["unpaid", "no stipend", "voluntary"]):
            job["stipend_tag"] = "Unpaid / no stipend"
        else:
            job["stipend_tag"] = "Stipend not listed"
        return True, ""

    if stipend_val == 0:
        job["stipend_tag"] = "Unpaid / ₹0"
    elif stipend_val < floor:
        job["stipend_tag"] = f"₹{stipend_val:,.0f}/month (below floor)"
    else:
        job["stipend_tag"] = f"₹{stipend_val:,.0f}/month"

    return True, ""


def f4_location_router(job):
    """
    V2: location is only a preference tag.
    No Track-B penalty anymore.
    """
    is_remote = job.get("is_remote", False)
    location = normalize(str(job.get("location", "")))
    title = normalize(str(job.get("title", "")))
    desc = normalize(str(job.get("description", ""))[:300])

    remote_signals = ["remote", "work from home", "wfh", "virtual", "anywhere"]
    is_remote_signal = (
        is_remote
        or any(s in location for s in remote_signals)
        or any(s in title for s in remote_signals)
        or any(s in desc for s in remote_signals)
    )

    if is_remote_signal:
        job["work_mode_tag"] = "Remote"
        job["location_track"] = "Remote"
        job["_location_priority"] = 1
        job["_track"] = "A"
    elif "pune" in location:
        mode = "Hybrid" if "hybrid" in location or "hybrid" in desc else "In-office"
        job["work_mode_tag"] = f"{mode} — Pune"
        job["location_track"] = "Pune"
        job["_location_priority"] = 2
        job["_track"] = "A"
    elif "mumbai" in location or "navi mumbai" in location or "thane" in location:
        mode = "Hybrid" if "hybrid" in location or "hybrid" in desc else "In-office"
        job["work_mode_tag"] = f"{mode} — Mumbai"
        job["location_track"] = "Mumbai"
        job["_location_priority"] = 3
        job["_track"] = "A"
    else:
        city = location.split(",")[0].strip() if location else "Location unclear"
        mode = "Hybrid" if "hybrid" in location or "hybrid" in desc else "In-office"
        job["work_mode_tag"] = f"{mode} — {city}"
        job["location_track"] = f"Other — {city}"
        job["_location_priority"] = 9
        job["_track"] = "B"

    return True, ""


def f5_f6_domain(job):
    """
    V2: context-aware domain filter.
    Hard reject only when the role is clearly non-finance.
    """
    title = normalize(str(job.get("title", "")))
    desc = normalize(str(job.get("description", ""))[:800])
    company = normalize(str(job.get("company", "")))
    combined = f"{title} {desc} {company}"

    if any(x in title for x in [
        "content", "social media", "marketing", "seo", "digital marketing",
        "graphic design", "ui ux", "web development", "software engineer",
        "developer", "hr", "human resources", "payroll", "sales",
        "business development", "bd intern", "bookkeeping", "accounting clerk",
        "accountant", "accounts payable", "accounts receivable", "tax",
        "gst", "internal audit"
    ]):
        if not any(x in combined for x in FINANCE_CORE_KEYWORDS) and not any(x in combined for x in BUSINESS_ANALYST_FINANCE_CONTEXT):
            return False, "F6 — clearly non-finance role keyword"

    if "business analyst" in title and not any(x in combined for x in BUSINESS_ANALYST_FINANCE_CONTEXT) and not any(x in combined for x in FINANCE_CORE_KEYWORDS):
        return False, "F6 — business analyst without finance context"

    if "supply chain" in title or "operations" in title:
        if any(x in combined for x in FINANCE_CORE_KEYWORDS) or any(x in combined for x in BUSINESS_ANALYST_FINANCE_CONTEXT):
            job["_domain_flag"] = True
            job["domain_tag"] = "⚠ Finance-adjacent ops/supply-chain role — review"
            return True, ""
        job["_domain_flag"] = True
        job["domain_tag"] = "⚠ Operations role — review"
        return True, ""

    if any(x in combined for x in FINANCE_CORE_KEYWORDS):
        return True, ""

    if any(x in combined for x in FINANCE_ADJACENT_KEYWORDS):
        job["_domain_flag"] = True
        job["domain_tag"] = "⚠ Finance-adjacent role — review"
        return True, ""

    job["_domain_flag"] = True
    job["domain_tag"] = "⚠ Domain unclear — review"
    return True, ""


def f7_freshness(job, mode):
    """
    V2 freshness:
    - sweep mode: no hard freshness drop
    - feed mode: tag old jobs but do not hard-drop missing dates
    """
    if mode == "sweep":
        return True, ""

    posted = job.get("date_posted", job.get("posted_date", None))
    age = days_old(posted)

    if age is None:
        job["freshness_tag"] = "No date — feed mode kept"
        return True, ""

    job["freshness_tag"] = f"Posted {age}d ago"

    if age > CONFIG["feed_max_days_old"]:
        job["_freshness_penalty"] = True

    return True, ""


def f8_employer_quality(job):
    """V2: tag-only employer quality layer."""
    company = normalize(str(job.get("company", "")))
    if not company or company in ["none", "n/a", ""]:
        job["employer_tag"] = "⚠ Company name missing"
    else:
        job["employer_tag"] = company
    return True, ""


def f9_legitimacy(job):
    """
    V2 replacement for legitimacy scoring.
    This checks 'real vs suspicious', not 'good vs bad'.
    """
    score = 0
    signals = []

    url = normalize(str(job.get("job_url", "")))
    site = normalize(str(job.get("site", "")))
    desc = normalize(str(job.get("description", ""))[:700])
    company = normalize(str(job.get("company", "")))

    if site == "indeed":
        score += 2
        signals.append("Indeed source +2")
    elif site in ["linkedin", "glassdoor", "naukri"]:
        score += 2
        signals.append(f"{site} source +2")
    else:
        score += 1
        signals.append("generic source +1")

    ats_match = next((d for d in ALL_ATS_DOMAINS if d in url), None)
    if ats_match:
        score += 3
        signals.append(f"ATS domain {ats_match} +3")
    elif any(x in desc for x in ["workday", "greenhouse", "lever", "taleo", "darwinbox", "keka", "apply through portal"]):
        score += 2
        signals.append("ATS mentioned +2")
    elif any(x in desc for x in ["whatsapp", "telegram", "google form", "forms.gle", "gmail.com", "@gmail.com"]):
        score -= 2
        signals.append("informal apply signal -2")
    else:
        score += 1
        signals.append("normal application flow +1")

    desc_len = len(str(job.get("description", "")))
    if desc_len > 300:
        score += 1
        signals.append("detailed JD +1")
    elif desc_len < 60:
        score -= 1
        signals.append("sparse JD -1")

    if company and company not in ["none", "n/a"]:
        score += 1
        signals.append("company named +1")

    posted = job.get("date_posted", job.get("posted_date", None))
    age = days_old(posted)
    if age is None:
        score -= 1
        signals.append("no posting date -1")
    elif age <= 7:
        score += 1
        signals.append(f"fresh post {age}d +1")
    elif age > 30:
        score -= 1
        signals.append(f"old post {age}d -1")

    score = max(0, min(10, score))
    job["authenticity_score"] = score
    job["authenticity_signals"] = " | ".join(signals)

    if score >= 6:
        job["authenticity_tag"] = f"Legitimate ({score}/10)"
        return True, ""
    elif score >= 4:
        job["authenticity_tag"] = f"⚠ Uncertain ({score}/10)"
        return True, ""
    else:
        job["authenticity_tag"] = f"⛔ Low authenticity ({score}/10)"
        return False, "F9 — low authenticity score"

    return True, ""


def f10_brand_value(job):
    """V2: Brand value scoring 0–10 with expanded tiers."""
    company = normalize(str(job.get("company", "")))
    desc = normalize(str(job.get("description", ""))[:300])
    combined = f"{company} {desc}"

    for brand in BRAND_TIER_1_V2:
        if brand in combined:
            score = 9 if brand in company else 8
            return {
                "score": score,
                "tier": 1,
                "company": company.title() or "Unknown",
                "note": f"Tier 1 brand — {brand.title()} — strong resume signal",
                "tag": f"⭐ Brand {score}/10 · Tier 1 · {brand.title()}",
            }

    for brand in BRAND_TIER_2_V2:
        if brand in combined:
            score = 7 if brand in company else 5
            return {
                "score": score,
                "tier": 2,
                "company": company.title() or "Unknown",
                "note": f"Tier 2 brand — {brand.title()} — good regional/mid-tier signal",
                "tag": f"Brand {score}/10 · Tier 2 · {brand.title()}",
            }

    score = 3
    note = "Tier 3 — unknown brand"

    professional_signals = [
        "pvt ltd", "private limited", "llp", "limited",
        "financial services", "capital", "securities", "advisory",
        "consulting", "management", "asset",
    ]
    if any(s in company for s in professional_signals):
        score = 4
        note = "Tier 3 — professional-sounding but unverified brand"

    red_flags = ["startup", "stealth", "early stage"]
    if any(f in combined for f in red_flags):
        score = max(1, score - 1)
        note = "Tier 3 — early-stage/startup, unverified brand"

    return {
        "score": score,
        "tier": 3,
        "company": company.title() or "Unknown",
        "note": note,
        "tag": f"Brand {score}/10 · Tier 3 · verify before applying",
    }


def classify_finance_relevance(job):
    """Classify a job into finance_core / finance_adjacent / non_finance."""
    title = normalize(str(job.get("title", "")))
    company = normalize(str(job.get("company", "")))
    desc = normalize(str(job.get("description", ""))[:1200])
    combined = f"{title} {company} {desc}"

    hard_hits = [kw for kw in HARD_NON_FINANCE_KEYWORDS if kw in title]
    core_hits = [kw for kw in FINANCE_CORE_KEYWORDS if kw in combined]
    adj_hits = [kw for kw in FINANCE_ADJACENT_KEYWORDS if kw in combined]
    finance_context = any(ctx in combined for ctx in BUSINESS_ANALYST_FINANCE_CONTEXT)

    score = 0
    reasons = []

    if core_hits:
        score += min(6, len(core_hits) * 2)
        reasons.append(f"core finance hits: {', '.join(core_hits[:3])}")

    if adj_hits:
        score += min(3, len(adj_hits))
        reasons.append(f"adjacent finance hits: {', '.join(adj_hits[:3])}")

    if any(tok in title for tok in ["analyst", "intern", "associate", "trainee"]):
        score += 1

    if finance_context:
        score += 1
        reasons.append("finance context detected")

    if "business analyst" in title:
        if finance_context:
            score += 2
            reasons.append("business analyst at finance-context company")
        else:
            score -= 3
            reasons.append("business analyst without finance context")

    if "operations" in title and finance_context:
        score += 1
        reasons.append("operations role in finance context")

    if hard_hits and not core_hits and not finance_context:
        return {
            "bucket": "non_finance",
            "score": max(0, score - 4),
            "reason": f"hard non-finance title keywords: {', '.join(hard_hits[:3])}",
        }

    if score >= 6:
        bucket = "finance_core"
    elif score >= 3:
        bucket = "finance_adjacent"
    else:
        bucket = "non_finance"

    return {
        "bucket": bucket,
        "score": max(0, min(10, score)),
        "reason": "; ".join(reasons) if reasons else "weak finance signal",
    }


def opportunity_score_v2(job):
    """
    Final quality score used in Pipeline 2.
    No hard Track-B penalty. Just a routing score.
    """
    finance = classify_finance_relevance(job)
    brand = job.get("_brand", f10_brand_value(job))
    auth_score = job.get("authenticity_score", 0)

    desc = normalize(str(job.get("description", ""))[:1000])
    title = normalize(str(job.get("title", "")))

    quality_signals = [
        "financial modeling", "dcf", "equity research", "credit risk",
        "python", "excel", "bloomberg", "capital markets", "valuation",
        "fp&a", "quant", "derivatives", "portfolio", "investment banking",
        "forecasting", "variance analysis", "budgeting"
    ]
    matched = sum(1 for s in quality_signals if s in desc)

    if len(desc) > 500 and matched >= 3:
        role_quality = 9
    elif len(desc) > 300 and matched >= 2:
        role_quality = 7
    elif len(desc) > 120 and matched >= 1:
        role_quality = 5
    elif len(desc) > 50:
        role_quality = 3
    else:
        role_quality = 1

    if finance["bucket"] == "finance_core":
        rel_score = 10
    elif finance["bucket"] == "finance_adjacent":
        rel_score = 6
    else:
        rel_score = 0

    stipend_val = job.get("_stipend_numeric", None)
    if stipend_val is None:
        stipend_score = 3
    elif stipend_val >= 25000:
        stipend_score = 10
    elif stipend_val >= 15000:
        stipend_score = 7
    elif stipend_val >= 10000:
        stipend_score = 5
    elif stipend_val > 0:
        stipend_score = 3
    else:
        stipend_score = 1

    loc_bonus = 1 if job.get("_track") == "A" else 0

    final_score = round(
        rel_score * 0.40 +
        role_quality * 0.20 +
        brand.get("score", 3) * 0.20 +
        auth_score * 0.15 +
        stipend_score * 0.05 +
        loc_bonus * 0.25,
        2
    )

    job["_finance_relevance"] = finance
    job["_brand"] = brand
    job["_opportunity_score"] = final_score

    if finance["bucket"] == "non_finance":
        decision = "REJECT"
        reason = f"non-finance: {finance['reason']}"
    elif auth_score < 4:
        decision = "REJECT"
        reason = f"low authenticity: {auth_score}/10"
    elif final_score >= 7.0 and finance["bucket"] == "finance_core":
        decision = "KEEP / APPLY"
        reason = "strong finance-core opportunity"
    elif final_score >= 5.0:
        decision = "BORDERLINE / REVIEW"
        reason = "mixed signals; manual review"
    else:
        decision = "REJECT"
        reason = "low opportunity score"

    job["_final_decision"] = decision
    job["_final_reason"] = reason
    job["_final_score"] = final_score

    return decision, reason


def worth_it_score(job):
    """
    Compatibility wrapper for old references.
    V2 no longer uses Track-B hard gating; it routes through the new scoring engine.
    """
    return opportunity_score_v2(job)



# ──────────────────────────────────────────────────────────────────────────────
# SCRAPING FUNCTION
# ──────────────────────────────────────────────────────────────────────────────# ──────────────────────────────────────────────────────────────────────────────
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
    V2 two-pipeline workflow.

    Pipeline 1 (pre-filter):
      F1 Deduplication
      F2 Listing status
      F4 Location router
      F5/F6 Domain in/out
      F3 Stipend tagging only

    Pipeline 2 (decision engine):
      F7 Freshness tagging
      F8 Employer quality tagging
      F9 Authenticity
      F10 Brand value
      Final opportunity score → KEEP / REVIEW / REJECT
    """
    passed = []
    review = []
    dropped = []

    counts = {
        "F1_dedup": 0,
        "F2_status": 0,
        "F5_F6_domain": 0,
        "F9_authenticity": 0,
        "keep": 0,
        "review": 0,
        "reject": 0,
        "total_dropped": 0,
    }

    log(f"\nRunning V2 pipeline on {len(jobs)} listings...")
    log("─" * 60)

    for job in jobs:
        drop_reason = None

        if "_brand" not in job:
            job["_brand"] = f10_brand_value(job)

        ok, reason = f1_deduplicate(job, applied_urls)
        if not ok:
            counts["F1_dedup"] += 1
            drop_reason = reason

        if not drop_reason:
            ok, reason = f2_listing_status(job)
            if not ok:
                counts["F2_status"] += 1
                drop_reason = reason

        if not drop_reason:
            f4_location_router(job)

        if not drop_reason:
            ok, reason = f5_f6_domain(job)
            if not ok:
                counts["F5_F6_domain"] += 1
                drop_reason = reason

        if not drop_reason:
            ok, reason = f3_stipend(job)
            if not ok:
                drop_reason = reason

        if not drop_reason:
            f7_freshness(job, mode)

        if not drop_reason:
            f8_employer_quality(job)

        if not drop_reason:
            ok, reason = f9_legitimacy(job)
            if not ok:
                counts["F9_authenticity"] += 1
                drop_reason = reason

        if not drop_reason:
            decision, reason = opportunity_score_v2(job)

            if decision == "KEEP / APPLY":
                counts["keep"] += 1
                passed.append(job)
            elif decision == "BORDERLINE / REVIEW":
                counts["review"] += 1
                review.append(job)
            else:
                counts["reject"] += 1
                job["_drop_reason"] = reason
                dropped.append(job)
                counts["total_dropped"] += 1
        else:
            counts["reject"] += 1
            counts["total_dropped"] += 1
            job["_drop_reason"] = drop_reason
            dropped.append(job)

    log("─" * 60)
    log("V2 pipeline complete:")
    log(f"  Total in             : {len(jobs)}")
    log(f"  Keep / Apply         : {counts['keep']}")
    log(f"  Borderline / Review   : {counts['review']}")
    log(f"  Rejected             : {counts['reject']}")
    log(f"    F1 dedup           : {counts['F1_dedup']}")
    log(f"    F2 status          : {counts['F2_status']}")
    log(f"    F5/F6 domain       : {counts['F5_F6_domain']}")
    log(f"    F9 authenticity    : {counts['F9_authenticity']}")
    log(f"  Total dropped        : {counts['total_dropped']}", "PASS")

    return passed, review, dropped, counts



# ──────────────────────────────────────────────────────────────────────────────
# OUTPUT FUNCTIONS
# ──────────────────────────────────────────────────────────────────────────────# ──────────────────────────────────────────────────────────────────────────────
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
    "authenticity_score",
    "authenticity_tag",
    "opportunity_score",
    "final_decision",
    "final_reason",
    "date_posted",
    "job_url",
    "site",
    "description",
    "authenticity_signals",
    "domain_tag",
    "employer_tag",
    "freshness_tag",
    "_track",
]

REVIEW_COLUMNS = OUTPUT_COLUMNS.copy()

DROPPED_COLUMNS = [
    "company", "title", "location", "job_url", "site",
    "date_posted", "_drop_reason",
]


def build_output_row(job):
    """Build a clean output dict from a passed or review listing."""
    brand = job.get("_brand", {})
    row = {}
    for col in OUTPUT_COLUMNS:
        if col == "brand_score":
            row[col] = brand.get("score", "")
        elif col == "brand_tier":
            row[col] = f"Tier {brand.get('tier', '')}"
        elif col == "brand_note":
            row[col] = brand.get("note", "")
        elif col == "authenticity_score":
            row[col] = job.get("authenticity_score", "")
        elif col == "opportunity_score":
            row[col] = job.get("_opportunity_score", "")
        elif col == "final_decision":
            row[col] = job.get("_final_decision", "")
        elif col == "final_reason":
            row[col] = job.get("_final_reason", "")
        elif col == "description":
            desc = str(job.get("description", ""))
            row[col] = desc[:1500] + "..." if len(desc) > 1500 else desc
        else:
            row[col] = job.get(col, "")
    return row


def sort_passed(passed):
    """
    Sort passed listings for output:
    1. Track A (Remote=1, Pune=2, Mumbai=3) first
    2. Then Track B
    3. Within groups, higher opportunity score and brand score first
    """
    passed.sort(
        key=lambda j: (
            j.get("_track") != "A",
            -j.get("_opportunity_score", 0),
            -j.get("_brand", {}).get("score", 0),
        )
    )
    return passed


def sort_review(review):
    review.sort(
        key=lambda j: (
            j.get("_track") != "A",
            -j.get("_opportunity_score", 0),
            -j.get("_brand", {}).get("score", 0),
        )
    )
    return review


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


def write_run_summary(passed, review, dropped, counts, mode, output_dir):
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
        f"  Total fetched                         : {len(passed) + len(review) + len(dropped)}",
        f"  Keep / Apply                         : {counts['keep']}",
        f"  Borderline / Review                  : {counts['review']}",
        f"  Rejected                              : {counts['reject']}",
        f"    Already applied (F1)               : {counts['F1_dedup']}",
        f"    Status closed (F2)                 : {counts['F2_status']}",
        f"    Domain OOS (F5/F6)                 : {counts['F5_F6_domain']}",
        f"    Low authenticity (F9)              : {counts['F9_authenticity']}",
        f"  Total dropped                         : {counts['total_dropped']}",
        "",
        "LOCATION BREAKDOWN (kept listings):",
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
    lines.append(f"BRAND VALUE BREAKDOWN (kept listings):")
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
    lines.append(f"  2. Review review_{today}.csv for manual verification")
    lines.append(f"  3. Paste Master Profile v1.2 into Claude (new chat)")
    lines.append(f"  4. Paste CSV contents (max 15 rows per batch)")
    lines.append(f"  Note: Track A/B now only affects sorting and review priority")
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
    passed, review, dropped, counts = run_pipeline(raw_jobs, args.mode, applied_urls)

    # Sort output listings
    passed_sorted = sort_passed(passed)
    review_sorted = sort_review(review)

    # Build output rows
    passed_rows = [build_output_row(j) for j in passed_sorted]
    review_rows = [build_output_row(j) for j in review_sorted]
    dropped_rows = [{c: j.get(c, "") for c in DROPPED_COLUMNS} for j in dropped]

    # Write files
    feed_path = Path(output_dir) / f"feed_{today}.csv"
    review_path = Path(output_dir) / f"review_{today}.csv"
    dropped_path = Path(output_dir) / f"dropped_{today}.csv"

    write_csv(passed_rows, str(feed_path), OUTPUT_COLUMNS)
    write_csv(review_rows, str(review_path), REVIEW_COLUMNS)
    write_csv(dropped_rows, str(dropped_path), DROPPED_COLUMNS)
    write_run_summary(passed, review, dropped, counts, args.mode, output_dir)

    print(f"\n{'=' * 60}")
    print(f"  DONE — {len(passed)} listings ready for Claude")
    print(f"  File: feed_{today}.csv")
    print(f"  Review: review_{today}.csv")
    print(f"  Next: paste Master Profile v1.2 + CSV into Claude")
    print(f"{'=' * 60}\n")


if __name__ == "__main__":
    main()