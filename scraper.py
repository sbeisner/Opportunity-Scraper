#!/usr/bin/env python3
"""
Opportunity Scraper — SAM.gov edition.

Pulls federal contract opportunities from SAM.gov, scores them against your
team's competencies (knowledge graphs, semantic web, ontologies, data science,
Spring, OSGi, software engineering), filters out clearance-required work,
and writes:

  - data/opportunities.json   (full structured data)
  - data/opportunities.xlsx   (filterable spreadsheet)
  - dashboard.html            (interactive dashboard with embedded data)

Usage:
    python3 scraper.py                       # full run
    python3 scraper.py --demo                # skip API, generate sample data
    python3 scraper.py --lookback-days 30    # override settings.yaml
    python3 scraper.py --no-descriptions     # title-only, much faster

Get a SAM.gov API key:
    1. Register at https://sam.gov
    2. Go to Account Details → API Key
    3. Save it to a `.env` file in this directory as:
         SAM_API_KEY=your_key_here
"""

from __future__ import annotations

import argparse
import json
import logging
import os
import re
import sys
import time
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field, asdict
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

import requests
import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# -----------------------------------------------------------------------------
# Paths
# -----------------------------------------------------------------------------
ROOT = Path(__file__).resolve().parent
CONFIG_DIR = ROOT / "config"
DATA_DIR = ROOT / "data"
DATA_DIR.mkdir(exist_ok=True)

# -----------------------------------------------------------------------------
# Logging
# -----------------------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-7s | %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("scraper")


# -----------------------------------------------------------------------------
# .env loader (no python-dotenv dependency)
# -----------------------------------------------------------------------------
def load_env_file(path: Path) -> None:
    if not path.exists():
        return
    for raw in path.read_text().splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, val = line.partition("=")
        os.environ.setdefault(key.strip(), val.strip().strip('"').strip("'"))


# -----------------------------------------------------------------------------
# Data model
# -----------------------------------------------------------------------------
@dataclass
class Opportunity:
    notice_id: str
    title: str
    solicitation_number: str
    agency: str
    posted_date: str
    response_deadline: str | None
    procurement_type: str
    base_type: str
    set_aside: str | None
    naics_code: str | None
    classification_code: str | None
    place_of_performance: str | None
    ui_link: str
    description_url: str | None
    description_text: str = ""  # filled in by fetch_descriptions

    # Computed
    fit_score: float = 0.0
    raw_score: float = 0.0
    matched_keywords: list[str] = field(default_factory=list)
    category_scores: dict[str, float] = field(default_factory=dict)
    effort_label: str = ""
    effort_days: int | None = None
    days_to_deadline: int | None = None
    estimated_value_usd: int | None = None
    fit_tier: str = ""  # "Strong", "Good", "Possible", "Weak"


# -----------------------------------------------------------------------------
# Scoring engine
# -----------------------------------------------------------------------------
class Scorer:
    def __init__(self, kw_cfg: dict, title_mult: int = 3):
        self.kw_cfg = kw_cfg
        self.title_mult = title_mult

        # Pre-compile term lookups for performance
        self.scoring_groups: list[tuple[str, str, int, list[str]]] = []
        for section in ("core_competencies", "platform_strengths",
                        "general_engineering", "domain_bonuses",
                        "soft_negatives"):
            for cat_name, cat in (kw_cfg.get(section) or {}).items():
                weight = cat["weight"]
                terms = [t.lower() for t in cat.get("terms", [])]
                self.scoring_groups.append((section, cat_name, weight, terms))

        self.exclude_terms: list[str] = []
        for cat in (kw_cfg.get("hard_excludes") or {}).values():
            self.exclude_terms.extend(t.lower() for t in cat.get("terms", []))

    def is_excluded(self, text: str) -> tuple[bool, str | None]:
        text_lower = text.lower()
        for term in self.exclude_terms:
            if term in text_lower:
                return True, term
        return False, None

    def score(self, title: str, description: str) -> dict[str, Any]:
        """Score one opportunity. Returns a dict of:
            raw_score, matched_keywords, category_scores
        """
        title_lower = title.lower()
        desc_lower = description.lower()

        matched = []
        category_scores: dict[str, float] = defaultdict(float)
        raw_score = 0.0

        for section, cat_name, weight, terms in self.scoring_groups:
            for term in terms:
                t_hits = title_lower.count(term)
                d_hits = desc_lower.count(term)
                if t_hits == 0 and d_hits == 0:
                    continue
                contribution = weight * (t_hits * self.title_mult + d_hits)
                raw_score += contribution
                category_scores[cat_name] += contribution
                matched.append(term)

        return {
            "raw_score": raw_score,
            "matched_keywords": sorted(set(matched)),
            "category_scores": dict(category_scores),
        }


# -----------------------------------------------------------------------------
# SAM.gov client
# -----------------------------------------------------------------------------
class SamClient:
    BASE = "https://api.sam.gov/opportunities/v2/search"

    def __init__(self, api_key: str):
        self.api_key = api_key
        self.session = requests.Session()
        self.session.headers["User-Agent"] = "OpportunityScraper/1.0"

    def search(
        self,
        posted_from: str,
        posted_to: str,
        ptypes: list[str],
        naics_codes: list[str],
        page_size: int = 500,
        max_records: int = 3000,
    ) -> list[dict]:
        """Page through SAM.gov, returning a list of raw opportunity dicts."""
        all_records: list[dict] = []

        # SAM.gov's API doesn't let us pass multiple NAICS in one call cleanly;
        # we iterate. ptype is multi-valued (joined with commas).
        ptype_param = ",".join(ptypes)

        for ncode in naics_codes:
            offset = 0
            log.info("Searching NAICS %s ...", ncode)
            while len(all_records) < max_records:
                params = {
                    "api_key": self.api_key,
                    "postedFrom": posted_from,
                    "postedTo": posted_to,
                    "limit": page_size,
                    "offset": offset,
                    "ptype": ptype_param,
                    "ncode": ncode,
                }
                try:
                    r = self.session.get(self.BASE, params=params, timeout=45)
                except requests.RequestException as e:
                    log.warning("Request failed for NAICS %s: %s", ncode, e)
                    break

                if r.status_code == 429:
                    log.warning("Rate limited. Sleeping 30s ...")
                    time.sleep(30)
                    continue
                if r.status_code != 200:
                    log.warning(
                        "NAICS %s offset %s returned %s: %s",
                        ncode, offset, r.status_code, r.text[:200],
                    )
                    break

                try:
                    payload = r.json()
                except ValueError:
                    log.warning("Bad JSON for NAICS %s", ncode)
                    break

                batch = payload.get("opportunitiesData") or []
                total = payload.get("totalRecords", 0)
                log.info("  NAICS %s: got %d records (total: %d, offset: %d)",
                         ncode, len(batch), total, offset)
                if not batch:
                    break
                all_records.extend(batch)

                offset += page_size
                if offset >= total:
                    break

                # Polite throttle
                time.sleep(0.3)

        return all_records

    def fetch_description(self, desc_url: str) -> str:
        """Fetch the long description for a single notice."""
        if not desc_url or desc_url == "null":
            return ""
        sep = "&" if "?" in desc_url else "?"
        url = f"{desc_url}{sep}api_key={self.api_key}"
        try:
            r = self.session.get(url, timeout=30)
            if r.status_code != 200:
                return ""
            try:
                # Newer endpoint returns JSON with "description" field
                data = r.json()
                if isinstance(data, dict) and "description" in data:
                    return strip_html(data["description"] or "")
            except ValueError:
                pass
            # Fallback: treat body as HTML / text
            return strip_html(r.text)
        except requests.RequestException:
            return ""


def strip_html(html: str) -> str:
    """Crude HTML stripper. Good enough for keyword scoring."""
    if not html:
        return ""
    text = re.sub(r"<script[^>]*>.*?</script>", " ", html, flags=re.S | re.I)
    text = re.sub(r"<style[^>]*>.*?</style>", " ", text, flags=re.S | re.I)
    text = re.sub(r"<[^>]+>", " ", text)
    text = re.sub(r"&nbsp;", " ", text)
    text = re.sub(r"&amp;", "&", text)
    text = re.sub(r"&lt;", "<", text)
    text = re.sub(r"&gt;", ">", text)
    text = re.sub(r"&quot;", '"', text)
    text = re.sub(r"\s+", " ", text)
    return text.strip()


# -----------------------------------------------------------------------------
# Normalization: raw SAM record -> Opportunity
# -----------------------------------------------------------------------------
def normalize(raw: dict) -> Opportunity:
    pop = raw.get("placeOfPerformance") or {}
    state = ""
    city = ""
    if isinstance(pop, dict):
        st = pop.get("state") or {}
        if isinstance(st, dict):
            state = st.get("name") or st.get("code") or ""
        ct = pop.get("city") or {}
        if isinstance(ct, dict):
            city = ct.get("name") or ""
    pop_str = ", ".join(p for p in (city, state) if p)

    return Opportunity(
        notice_id=raw.get("noticeId", ""),
        title=(raw.get("title") or "").strip(),
        solicitation_number=(raw.get("solicitationNumber") or "").strip(),
        agency=(raw.get("fullParentPathName") or
                raw.get("department") or "").replace(".", " / "),
        posted_date=(raw.get("postedDate") or "")[:10],
        response_deadline=(raw.get("responseDeadLine") or "")[:10] or None,
        procurement_type=raw.get("type") or "",
        base_type=raw.get("baseType") or "",
        set_aside=raw.get("typeOfSetAsideDescription"),
        naics_code=raw.get("naicsCode"),
        classification_code=raw.get("classificationCode"),
        place_of_performance=pop_str or None,
        ui_link=raw.get("uiLink") or "",
        description_url=raw.get("description"),
    )


# -----------------------------------------------------------------------------
# Heuristics: effort, days-to-deadline, estimated value
# -----------------------------------------------------------------------------
def apply_heuristics(op: Opportunity, settings: dict) -> None:
    # days_to_deadline
    if op.response_deadline:
        try:
            dl = datetime.strptime(op.response_deadline, "%Y-%m-%d")
            op.days_to_deadline = (dl - datetime.now()).days
        except ValueError:
            pass

    # effort bucket (uses days_to_deadline as a *very* rough proxy for PoP)
    buckets = settings.get("effort_buckets") or []
    proxy_days = op.days_to_deadline if op.days_to_deadline is not None else 30
    proxy_days = max(proxy_days, 0)
    # Rough: assume PoP ~ 3x lead time for solicitations
    effort_days = proxy_days * 3 if op.procurement_type != "Sources Sought" else proxy_days * 6
    op.effort_days = effort_days
    for bucket in buckets:
        if effort_days <= bucket["max_days"]:
            op.effort_label = bucket["label"]
            break

    # estimated value (placeholder — SAM.gov rarely exposes value on open opps)
    roi_proxy = settings.get("type_roi_proxy") or {}
    op.estimated_value_usd = roi_proxy.get(op.procurement_type, 100000)


def assign_tier(op: Opportunity) -> None:
    s = op.fit_score
    if s >= 70:
        op.fit_tier = "Strong"
    elif s >= 45:
        op.fit_tier = "Good"
    elif s >= 20:
        op.fit_tier = "Possible"
    else:
        op.fit_tier = "Weak"


# -----------------------------------------------------------------------------
# Excel export
# -----------------------------------------------------------------------------
def write_excel(ops: list[Opportunity], path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Opportunities"

    headers = [
        "Fit Score", "Fit Tier", "Title", "Agency", "Type", "Set-Aside",
        "Posted", "Deadline", "Days Left", "Effort", "Est. Value (USD)",
        "NAICS", "Place of Perf", "Matched Keywords", "Notice ID", "Link",
    ]
    ws.append(headers)

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1F2937")
    for col_idx, _ in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(vertical="center", horizontal="left")

    tier_colors = {
        "Strong": "D1FAE5",
        "Good": "DBEAFE",
        "Possible": "FEF3C7",
        "Weak": "F3F4F6",
    }

    for op in ops:
        row = [
            round(op.fit_score, 1),
            op.fit_tier,
            op.title,
            op.agency,
            op.procurement_type,
            op.set_aside or "",
            op.posted_date,
            op.response_deadline or "",
            op.days_to_deadline if op.days_to_deadline is not None else "",
            op.effort_label,
            op.estimated_value_usd or "",
            op.naics_code or "",
            op.place_of_performance or "",
            ", ".join(op.matched_keywords[:10]),
            op.notice_id,
            op.ui_link,
        ]
        ws.append(row)
        r = ws.max_row
        fill_color = tier_colors.get(op.fit_tier, "FFFFFF")
        for c in range(1, len(headers) + 1):
            ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=fill_color)
        # link cell
        link_cell = ws.cell(row=r, column=len(headers))
        if op.ui_link:
            link_cell.hyperlink = op.ui_link
            link_cell.font = Font(color="2563EB", underline="single")

    # Autosize
    widths = [10, 10, 60, 40, 22, 22, 12, 12, 10, 18, 16, 10, 24, 50, 30, 30]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(path)


# -----------------------------------------------------------------------------
# Dashboard renderer
# -----------------------------------------------------------------------------
def render_dashboard(ops: list[Opportunity], template_path: Path,
                     out_path: Path, run_meta: dict) -> None:
    """Inject the scrape payload into the dashboard template.

    The template marks the injection zone with `/*__OPP_DATA_START__*/` and
    `/*__OPP_DATA_END__*/` markers. Everything between them (the default
    placeholder JSON) is replaced. The markers themselves are preserved so
    re-renders are idempotent.
    """
    template = template_path.read_text()
    payload = {
        "generated_at": run_meta["generated_at"],
        "total_records_scanned": run_meta["scanned"],
        "total_after_filter": len(ops),
        "lookback_days": run_meta["lookback_days"],
        "opportunities": [asdict(op) for op in ops],
    }
    embedded = json.dumps(payload, default=str, indent=2)
    pattern = re.compile(
        r"/\*__OPP_DATA_START__\*/.*?/\*__OPP_DATA_END__\*/",
        re.DOTALL,
    )
    replacement = f"/*__OPP_DATA_START__*/{embedded}/*__OPP_DATA_END__*/"
    # Use a lambda so backslash-escapes in the JSON (e.g. é in titles)
    # aren't interpreted as regex escape sequences during substitution.
    new_html, n = pattern.subn(lambda _m: replacement, template, count=1)
    if n == 0:
        raise RuntimeError(
            "Dashboard template is missing the OPP_DATA_START / OPP_DATA_END "
            "markers — cannot inject scrape data."
        )
    out_path.write_text(new_html)


# -----------------------------------------------------------------------------
# Demo data
# -----------------------------------------------------------------------------
def demo_opportunities() -> list[dict]:
    """Synthetic opportunities used when no API key is set. Lets you try the
    pipeline end-to-end without registering with SAM.gov first."""
    today = datetime.now()
    base = today - timedelta(days=10)
    samples = [
        {
            "noticeId": "demo-001",
            "title": "Knowledge Graph Platform for Intelligence Data Fusion",
            "solicitationNumber": "DEMO-KG-2026-001",
            "fullParentPathName": "DEPT OF DEFENSE.DEFENSE ADVANCED RESEARCH PROJECTS AGENCY",
            "postedDate": (base + timedelta(days=2)).strftime("%Y-%m-%d"),
            "responseDeadLine": (today + timedelta(days=21)).strftime("%Y-%m-%d") + "T17:00:00",
            "type": "Sources Sought",
            "baseType": "Sources Sought",
            "typeOfSetAsideDescription": "Total Small Business Set-Aside",
            "naicsCode": "541715",
            "uiLink": "https://sam.gov/opp/demo-001/view",
            "description": None,
            "_demo_desc": (
                "DARPA is seeking sources for development of a knowledge graph platform "
                "that fuses multi-source intelligence using RDF triplestores and SPARQL. "
                "Solution should support ontology mapping, entity resolution, and SHACL "
                "validation. Spring Boot microservices preferred. NLP for entity extraction."
            ),
        },
        {
            "noticeId": "demo-002",
            "title": "Ontology Development for Healthcare Data Harmonization",
            "solicitationNumber": "DEMO-ONT-2026-002",
            "fullParentPathName": "DEPT OF HEALTH AND HUMAN SERVICES.NATIONAL INSTITUTES OF HEALTH",
            "postedDate": (base + timedelta(days=5)).strftime("%Y-%m-%d"),
            "responseDeadLine": (today + timedelta(days=14)).strftime("%Y-%m-%d") + "T17:00:00",
            "type": "Solicitation",
            "baseType": "Solicitation",
            "typeOfSetAsideDescription": None,
            "naicsCode": "541512",
            "uiLink": "https://sam.gov/opp/demo-002/view",
            "description": None,
            "_demo_desc": (
                "NIH requires ontology development services for harmonizing clinical "
                "data across multiple FHIR endpoints. Contractor should have experience "
                "with SNOMED, OWL 2, SKOS, and linked data principles. Java/Spring stack."
            ),
        },
        {
            "noticeId": "demo-003",
            "title": "Janitorial Services for Federal Building, Baltimore MD",
            "solicitationNumber": "DEMO-JAN-2026-003",
            "fullParentPathName": "GENERAL SERVICES ADMINISTRATION.PUBLIC BUILDINGS SERVICE",
            "postedDate": (base + timedelta(days=1)).strftime("%Y-%m-%d"),
            "responseDeadLine": (today + timedelta(days=18)).strftime("%Y-%m-%d") + "T17:00:00",
            "type": "Solicitation",
            "baseType": "Solicitation",
            "typeOfSetAsideDescription": "Service-Disabled Veteran-Owned Small Business",
            "naicsCode": "541990",
            "uiLink": "https://sam.gov/opp/demo-003/view",
            "description": None,
            "_demo_desc": (
                "Janitorial services for the John Smith Federal Building in Baltimore, MD. "
                "Daily cleaning, trash removal, restroom servicing, and floor maintenance."
            ),
        },
        {
            "noticeId": "demo-004",
            "title": "Cleared Cyber Analyst Support - TS/SCI Required",
            "solicitationNumber": "DEMO-CYB-2026-004",
            "fullParentPathName": "DEPT OF DEFENSE.NATIONAL SECURITY AGENCY",
            "postedDate": (base + timedelta(days=3)).strftime("%Y-%m-%d"),
            "responseDeadLine": (today + timedelta(days=10)).strftime("%Y-%m-%d") + "T17:00:00",
            "type": "Solicitation",
            "baseType": "Solicitation",
            "typeOfSetAsideDescription": None,
            "naicsCode": "541512",
            "uiLink": "https://sam.gov/opp/demo-004/view",
            "description": None,
            "_demo_desc": (
                "Cyber analyst support requiring active TS/SCI clearance with full scope poly. "
                "Contractors must have active Top Secret clearance and SCI access. "
                "Counter-intel analysis."
            ),
        },
        {
            "noticeId": "demo-005",
            "title": "Custom Software Development - Data Pipeline Modernization",
            "solicitationNumber": "DEMO-SWD-2026-005",
            "fullParentPathName": "DEPT OF AGRICULTURE.FOOD SAFETY AND INSPECTION SERVICE",
            "postedDate": (base + timedelta(days=6)).strftime("%Y-%m-%d"),
            "responseDeadLine": (today + timedelta(days=28)).strftime("%Y-%m-%d") + "T17:00:00",
            "type": "Combined Synopsis/Solicitation",
            "baseType": "Combined Synopsis/Solicitation",
            "typeOfSetAsideDescription": "Total Small Business Set-Aside",
            "naicsCode": "541511",
            "uiLink": "https://sam.gov/opp/demo-005/view",
            "description": None,
            "_demo_desc": (
                "USDA FSIS needs to modernize its data pipeline. ETL, microservices, "
                "RESTful APIs, Docker containerization. Java Spring Boot preferred. "
                "Data integration with legacy COBOL systems. CI/CD pipeline build-out."
            ),
        },
        {
            "noticeId": "demo-006",
            "title": "Semantic Web Tools for Scientific Literature Discovery",
            "solicitationNumber": "DEMO-SEM-2026-006",
            "fullParentPathName": "NATIONAL SCIENCE FOUNDATION",
            "postedDate": (base + timedelta(days=4)).strftime("%Y-%m-%d"),
            "responseDeadLine": (today + timedelta(days=35)).strftime("%Y-%m-%d") + "T17:00:00",
            "type": "Solicitation",
            "baseType": "Solicitation",
            "typeOfSetAsideDescription": "Total Small Business Set-Aside",
            "naicsCode": "541715",
            "uiLink": "https://sam.gov/opp/demo-006/view",
            "description": None,
            "_demo_desc": (
                "NSF seeks semantic web tooling for scientific literature discovery. "
                "Embeddings, RAG, vector database, knowledge graph integration, "
                "named entity recognition, ontology alignment. OWL, SPARQL endpoints."
            ),
        },
    ]
    return samples


# -----------------------------------------------------------------------------
# Re-render from existing JSON (no API call)
# -----------------------------------------------------------------------------
def rerender_from_json() -> None:
    """Regenerate dashboard.html and opportunities.xlsx from data/opportunities.json.

    Useful when you've edited the dashboard template or want to swap themes
    without paying the cost of a fresh API scrape.
    """
    settings = yaml.safe_load((CONFIG_DIR / "settings.yaml").read_text())
    outputs = settings["outputs"]
    json_path = ROOT / outputs["json"]
    xlsx_path = ROOT / outputs["xlsx"]
    dash_path = ROOT / outputs["dashboard"]
    template_path = ROOT / "dashboard_template.html"

    if not json_path.exists():
        log.error("No existing %s — run a full scrape first.", json_path)
        sys.exit(2)

    data = json.loads(json_path.read_text())
    meta = data.get("meta", {})
    raw_ops = data.get("opportunities", [])

    # Reconstruct Opportunity objects from the JSON dicts
    field_names = {f.name for f in Opportunity.__dataclass_fields__.values()}
    ops: list[Opportunity] = []
    for d in raw_ops:
        kwargs = {k: v for k, v in d.items() if k in field_names}
        ops.append(Opportunity(**kwargs))

    run_meta = {
        "generated_at": meta.get("generated_at", datetime.now().isoformat()),
        "scanned": meta.get("scanned", len(ops)),
        "lookback_days": meta.get("lookback_days", 0),
    }

    write_excel(ops, xlsx_path)
    log.info("Wrote %s", xlsx_path)

    if template_path.exists():
        render_dashboard(ops, template_path, dash_path, run_meta)
        log.info("Wrote %s", dash_path)
    else:
        log.error("Dashboard template missing.")
        sys.exit(3)

    log.info("Re-rendered %d opportunities from cached JSON.", len(ops))


# -----------------------------------------------------------------------------
# Key self-check
# -----------------------------------------------------------------------------
def check_api_key() -> None:
    """Make one minimal API call and report whether the key works.

    Picks a 4-day window ending today, one NAICS code, limit=1. Costs ~1
    request out of the daily quota.
    """
    key = os.environ.get("SAM_API_KEY", "").strip()
    if not key:
        log.error("No SAM_API_KEY found in .env or environment.")
        sys.exit(2)
    log.info("Testing key length=%d, ends in ...%s", len(key), key[-4:])
    posted_to = datetime.now()
    posted_from = posted_to - timedelta(days=4)
    params = {
        "api_key": key,
        "postedFrom": posted_from.strftime("%m/%d/%Y"),
        "postedTo": posted_to.strftime("%m/%d/%Y"),
        "limit": 1,
        "offset": 0,
        "ptype": "o",
        "ncode": "541511",
    }
    try:
        r = requests.get(
            "https://api.sam.gov/opportunities/v2/search",
            params=params, timeout=30,
        )
    except requests.RequestException as e:
        log.error("Network error: %s", e)
        sys.exit(3)

    log.info("Status: %d", r.status_code)
    if r.status_code == 200:
        try:
            payload = r.json()
            total = payload.get("totalRecords", "?")
            log.info("OK — API returned totalRecords=%s. Key works.", total)
            return
        except ValueError:
            log.warning("Got 200 but non-JSON body: %s", r.text[:200])
            sys.exit(4)
    elif r.status_code == 401:
        log.error("401 Unauthorized — key was rejected. Likely truncated or mis-pasted.")
        log.error("Response: %s", r.text[:300])
        sys.exit(5)
    elif r.status_code == 429:
        log.error("429 Rate limited. Wait a minute and re-try.")
        sys.exit(6)
    else:
        log.error("Unexpected %d. Response: %s", r.status_code, r.text[:300])
        sys.exit(7)


# -----------------------------------------------------------------------------
# Main
# -----------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser(description="SAM.gov opportunity scraper")
    parser.add_argument("--demo", action="store_true",
                        help="Skip API calls, use synthetic data.")
    parser.add_argument("--lookback-days", type=int, default=None,
                        help="Override lookback_days from settings.")
    parser.add_argument("--no-descriptions", action="store_true",
                        help="Skip description fetching (faster, less accurate).")
    parser.add_argument("--keep-low-fit", action="store_true",
                        help="Keep all opportunities, even below min_fit_score.")
    parser.add_argument("--check-key", action="store_true",
                        help="Make one small API call to verify the key works, then exit.")
    parser.add_argument("--render-only", action="store_true",
                        help="Re-render dashboard.html and opportunities.xlsx from "
                             "data/opportunities.json without re-scraping. Useful "
                             "after editing dashboard_template.html or keywords.yaml "
                             "if you only need to regenerate the view.")
    args = parser.parse_args()

    load_env_file(ROOT / ".env")

    if args.check_key:
        check_api_key()
        return

    if args.render_only:
        rerender_from_json()
        return

    settings = yaml.safe_load((CONFIG_DIR / "settings.yaml").read_text())
    keywords = yaml.safe_load((CONFIG_DIR / "keywords.yaml").read_text())

    lookback_days = args.lookback_days or settings["lookback_days"]
    fetch_descriptions = (not args.no_descriptions) and settings.get(
        "fetch_descriptions", True)
    min_fit_score = 0 if args.keep_low_fit else settings.get("min_fit_score", 0)

    scorer = Scorer(keywords, title_mult=settings.get("title_weight_multiplier", 3))
    api_key = os.environ.get("SAM_API_KEY", "").strip()
    use_demo = args.demo or not api_key

    if use_demo:
        if not api_key:
            log.warning("No SAM_API_KEY found; generating demo data instead.")
        raw_records = demo_opportunities()
    else:
        log.info("Using SAM.gov API (key ends in ...%s)", api_key[-4:])
        client = SamClient(api_key)
        posted_to = datetime.now()
        posted_from = posted_to - timedelta(days=lookback_days)
        raw_records = client.search(
            posted_from=posted_from.strftime("%m/%d/%Y"),
            posted_to=posted_to.strftime("%m/%d/%Y"),
            ptypes=keywords["procurement_types"],
            naics_codes=keywords["naics_codes"],
            page_size=settings.get("page_size", 500),
            max_records=settings.get("max_records", 3000),
        )

    log.info("Fetched %d raw records. Normalizing...", len(raw_records))

    # Deduplicate by noticeId (a record can appear under multiple NAICS in our flow)
    seen: dict[str, dict] = {}
    for r in raw_records:
        nid = r.get("noticeId")
        if nid and nid not in seen:
            seen[nid] = r
    raw_records = list(seen.values())
    log.info("After dedup: %d records.", len(raw_records))

    opportunities = [normalize(r) for r in raw_records]

    # Description fetching
    if fetch_descriptions and not use_demo and api_key:
        log.info("Fetching descriptions for %d opps (concurrency=%d)...",
                 len(opportunities), settings.get("description_workers", 8))
        with ThreadPoolExecutor(
            max_workers=settings.get("description_workers", 8)
        ) as ex:
            futs = {
                ex.submit(client.fetch_description, op.description_url): op
                for op in opportunities if op.description_url
            }
            done = 0
            for fut in as_completed(futs):
                op = futs[fut]
                op.description_text = fut.result() or ""
                done += 1
                if done % 50 == 0:
                    log.info("  Descriptions: %d/%d", done, len(futs))
    elif use_demo:
        # Demo records carry their description inline under "_demo_desc"
        by_id = {r["noticeId"]: r for r in raw_records}
        for op in opportunities:
            op.description_text = by_id[op.notice_id].get("_demo_desc", "")

    # Score everything
    log.info("Scoring %d opportunities...", len(opportunities))
    scored: list[Opportunity] = []
    excluded_count = 0
    for op in opportunities:
        combined = f"{op.title}\n\n{op.description_text}"
        is_excl, reason = scorer.is_excluded(combined)
        if is_excl:
            excluded_count += 1
            continue
        result = scorer.score(op.title, op.description_text)
        op.raw_score = result["raw_score"]
        op.matched_keywords = result["matched_keywords"]
        op.category_scores = result["category_scores"]
        scored.append(op)

    log.info("Excluded %d opportunities (clearance/etc.).", excluded_count)

    # Normalize fit_score to 0-100 against the run's max
    if scored:
        max_raw = max(op.raw_score for op in scored) or 1.0
        for op in scored:
            op.fit_score = round(min(100.0, (op.raw_score / max_raw) * 100.0), 1)

    # Apply effort/ROI heuristics & tier
    for op in scored:
        apply_heuristics(op, settings)
        assign_tier(op)

    # Filter by min_fit_score
    filtered = [op for op in scored if op.raw_score >= min_fit_score]
    filtered.sort(key=lambda o: o.fit_score, reverse=True)
    log.info("Kept %d opportunities (raw_score >= %s).",
             len(filtered), min_fit_score)

    # Outputs
    outputs = settings["outputs"]
    json_path = ROOT / outputs["json"]
    xlsx_path = ROOT / outputs["xlsx"]
    dash_path = ROOT / outputs["dashboard"]

    run_meta = {
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "scanned": len(opportunities),
        "lookback_days": lookback_days,
    }

    json_path.parent.mkdir(exist_ok=True)
    json_path.write_text(json.dumps(
        {"meta": run_meta, "opportunities": [asdict(op) for op in filtered]},
        default=str, indent=2,
    ))
    log.info("Wrote %s", json_path)

    write_excel(filtered, xlsx_path)
    log.info("Wrote %s", xlsx_path)

    template_path = ROOT / "dashboard_template.html"
    if template_path.exists():
        render_dashboard(filtered, template_path, dash_path, run_meta)
        log.info("Wrote %s", dash_path)
    else:
        log.warning("Dashboard template missing — skipping HTML render.")

    log.info("Done. %d strong/good opportunities surfaced.",
             sum(1 for o in filtered if o.fit_tier in ("Strong", "Good")))


if __name__ == "__main__":
    main()
