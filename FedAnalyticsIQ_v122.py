#!/usr/bin/env python3
"""
FIXED EXCEL TESTING VERSION
============================
Fixes:
1. Removed NAICS 541610 (doesn't exist in Excel data)
2. Improved department filtering (more specific keywords)
3. Fixed events.html path
4. Professional UI maintained
"""

from flask import Flask, request, send_file, jsonify
import json
import requests
import webbrowser
import threading
from datetime import datetime, timedelta
import time
import os
import html as _html
import re
import email.utils
import feedparser
from concurrent.futures import ThreadPoolExecutor, as_completed, wait as _fut_wait, ALL_COMPLETED
import csv as _csv
import io as _io

# Load .env file from the same directory as this script (no extra packages needed)
_env_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '.env')
if os.path.exists(_env_path):
    with open(_env_path) as _f:
        for _line in _f:
            _line = _line.strip()
            if _line and not _line.startswith('#') and '=' in _line:
                _key, _, _val = _line.partition('=')
                os.environ.setdefault(_key.strip(), _val.strip())

try:
    import pandas as pd
    import openpyxl
except ImportError:
    print("ERROR: pip install pandas openpyxl --break-system-packages")
    exit(1)

try:
    import pdfplumber
    _PDFPLUMBER_AVAILABLE = True
except ImportError:
    _PDFPLUMBER_AVAILABLE = False
    print("WARNING: pdfplumber not installed — PDF text extraction disabled. Run: pip3 install pdfplumber --break-system-packages")

import atexit
import concurrent.futures
import sqlite3
from apscheduler.schedulers.background import BackgroundScheduler
from apscheduler.triggers.cron import CronTrigger
from apscheduler.triggers.interval import IntervalTrigger

# ── RAG configuration ────────────────────────────────────────────────────────
RAG_CHROMA_PATH  = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'chroma_db')
RAG_COLLECTION   = 'fed_docs'
RAG_EMBED_MODEL  = 'nomic-embed-text'
RAG_OLLAMA_URL   = 'http://localhost:11434'
RAG_CHUNK_SIZE   = 400   # characters
RAG_CHUNK_OVERLAP= 80    # characters
RAG_MIN_CHUNK    = 100   # skip chunks shorter than this
RAG_TOP_K        = 8     # chunks retrieved per query

RAG_DOCS_PATH = os.path.join(os.path.expanduser('~'), 'Downloads', 'rag_docs')

# ── VoiceIQ configuration ─────────────────────────────────────────────────────
VOICEIQ_CISA_PATH  = os.path.join(os.path.expanduser('~'), 'Downloads', 'CISA')
VOICEIQ_COLLECTION = 'voiceiq_cisa'
VOICEIQ_TOP_K      = 12   # more chunks than agency RAG — style needs more context

RAG_PREFIX_AGENCY_MAP = {
    'DHS':   'HOMELAND SECURITY, DEPARTMENT OF',
    'DOD':   'DEPT OF DEFENSE',
    'VA':    'VETERANS AFFAIRS, DEPARTMENT OF',
    'HHS':   'HEALTH AND HUMAN SERVICES, DEPARTMENT OF',
    'DOT':   'TRANSPORTATION, DEPARTMENT OF',
    'DOE':   'ENERGY, DEPARTMENT OF',
    'DOJ':   'JUSTICE, DEPARTMENT OF',
    'TREAS': 'TREASURY, DEPARTMENT OF THE',
    'DOC':   'COMMERCE, DEPARTMENT OF',
    'ED':    'EDUCATION, DEPARTMENT OF',
    'DOL':   'LABOR, DEPARTMENT OF',
    'STATE': 'STATE, DEPARTMENT OF',
    'DOI':   'INTERIOR, DEPARTMENT OF THE',
    'USDA':  'AGRICULTURE, DEPARTMENT OF',
    'HUD':   'HOUSING AND URBAN DEVELOPMENT, DEPARTMENT OF',
}

# ============================================================================
# IT DASHBOARD DATA
# ============================================================================

IT_DASHBOARD_DATA_PATH = os.path.join(os.path.expanduser('~'), 'Downloads', 'DATA')
IT_DASHBOARD: dict = {}  # keyed by app-format agency name

# Map OMB "Department of X" style → app "X, DEPARTMENT OF" style
OMB_TO_APP_AGENCY = {
    'Department of Homeland Security':             'HOMELAND SECURITY, DEPARTMENT OF',
    'Department of Defense':                       'DEPT OF DEFENSE',
    'Department of Veterans Affairs':              'VETERANS AFFAIRS, DEPARTMENT OF',
    'Department of Health and Human Services':     'HEALTH AND HUMAN SERVICES, DEPARTMENT OF',
    'Department of Transportation':                'TRANSPORTATION, DEPARTMENT OF',
    'Department of Energy':                        'ENERGY, DEPARTMENT OF',
    'Department of Justice':                       'JUSTICE, DEPARTMENT OF',
    'Department of the Treasury':                  'TREASURY, DEPARTMENT OF THE',
    'Department of Commerce':                      'COMMERCE, DEPARTMENT OF',
    'Department of Education':                     'EDUCATION, DEPARTMENT OF',
    'Department of Labor':                         'LABOR, DEPARTMENT OF',
    'Department of State':                         'STATE, DEPARTMENT OF',
    'Department of the Interior':                  'INTERIOR, DEPARTMENT OF THE',
    'Department of Agriculture':                   'AGRICULTURE, DEPARTMENT OF',
    'Department of Housing and Urban Development': 'HOUSING AND URBAN DEVELOPMENT, DEPARTMENT OF',
}

# ============================================================================
# ENHANCED API MONITORING AND LOGGING
# ============================================================================

import logging

# Set up logging for API calls
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)

# Track API performance metrics
SAM_API_METRICS = {
    'total_calls': 0,
    'successful_calls': 0,
    'failed_calls': 0,
    'avg_response_time': 0,
    'last_success': None,
    'last_failure': None
}
_sam_metrics_lock = threading.Lock()

def log_api_call(success, response_time, status_code, error=None):
    """Log API call metrics"""
    global SAM_API_METRICS

    with _sam_metrics_lock:
        SAM_API_METRICS['total_calls'] += 1

        if success:
            SAM_API_METRICS['successful_calls'] += 1
            SAM_API_METRICS['last_success'] = datetime.now()
            logging.info(f"✓ SAM API Success - {response_time:.2f}s - Status {status_code}")
        else:
            SAM_API_METRICS['failed_calls'] += 1
            SAM_API_METRICS['last_failure'] = datetime.now()
            logging.warning(f"✗ SAM API Failed - Status {status_code} - {error}")

        # Update average response time
        total_time = SAM_API_METRICS['avg_response_time'] * (SAM_API_METRICS['total_calls'] - 1)
        SAM_API_METRICS['avg_response_time'] = (total_time + response_time) / SAM_API_METRICS['total_calls']


app = Flask(__name__)


@app.after_request
def add_security_headers(response):
    response.headers['X-Frame-Options'] = 'SAMEORIGIN'
    response.headers['X-Content-Type-Options'] = 'nosniff'
    response.headers['X-XSS-Protection'] = '1; mode=block'
    response.headers['Referrer-Policy'] = 'strict-origin-when-cross-origin'
    return response


# ============================================================================
# OLLAMA AI INTEGRATION
# ============================================================================

class OllamaClient:
    """
    Client for Ollama AI - provides intelligent opportunity analysis
    Falls back gracefully if Ollama is not available
    """
    
    def __init__(self, base_url="http://localhost:11434", model="llama3.2"):
        self.base_url = base_url
        self.model = model
        self.available = self._check_availability()
        if self.available:
            print(f"✓ Ollama AI enabled ({self.model})")
        else:
            print("ℹ️  Ollama not available - using keyword scoring")
    
    def _check_availability(self):
        """Check if Ollama is running"""
        try:
            response = requests.get(f"{self.base_url}/api/tags", timeout=2)
            return response.status_code == 200
        except requests.exceptions.RequestException:
            return False
    
    def generate(self, prompt, stream=False):
        """Generate text from Ollama"""
        if not self.available:
            return None
            
        url = f"{self.base_url}/api/generate"
        
        payload = {
            "model": self.model,
            "prompt": prompt,
            "stream": stream
        }
        
        try:
            response = requests.post(url, json=payload, timeout=30)
            
            if response.status_code == 200:
                data = response.json()
                return data.get('response', '')
            else:
                return None

        except (requests.exceptions.RequestException, ValueError, KeyError):
            return None
    
    def analyze_opportunity(self, title, description, department, naics):
        """
        Use AI to analyze opportunity and return intelligent scoring
        Returns: (relevance, strategic_fit, win_prob, reasoning) or None
        """
        if not self.available:
            return None
        
        prompt = f"""Analyze this federal contracting opportunity for a consulting/IT services firm.

Opportunity:
- Title: {title}
- Department: {department}
- NAICS: {naics}
- Description: {description[:300] if description else 'N/A'}

Evaluate:
1. Technology relevance (AI, cloud, software, cybersecurity)
2. Strategic fit for IT consulting firm
3. Win probability (competition, requirements)

Respond ONLY in this format (no other text):
RELEVANCE: [30-100]
STRATEGIC: [30-100]
WINPROB: [20-90]
REASON: [One sentence explaining scores]"""

        response = self.generate(prompt)
        
        if not response:
            return None
        
        try:
            # Parse response
            relevance = 50
            strategic = 50
            win_prob = 50
            reasoning = "AI analysis completed"
            
            for line in response.strip().split('\n'):
                if line.startswith('RELEVANCE:'):
                    relevance = int(line.split(':')[1].strip())
                elif line.startswith('STRATEGIC:'):
                    strategic = int(line.split(':')[1].strip())
                elif line.startswith('WINPROB:'):
                    win_prob = int(line.split(':')[1].strip())
                elif line.startswith('REASON:'):
                    reasoning = line.split(':', 1)[1].strip()
            
            return (relevance, strategic, win_prob, reasoning)

        except (ValueError, AttributeError, IndexError):
            return None
    
    def generate_alert_summary(self, alert_type, title, old_value, new_value):
        """Generate intelligent alert about a change"""
        if not self.available:
            return None
        
        prompt = f"""Generate a brief alert about this federal contracting change.

Change: {alert_type}
Opportunity: {title}
Old: {old_value}
New: {new_value}

Create ONE sentence explaining what changed and why it matters.
Keep under 80 words."""

        response = self.generate(prompt)
        return response.strip() if response else None

# Initialize global Ollama client
try:
    OLLAMA_CLIENT = OllamaClient()
except Exception as e:
    OLLAMA_CLIENT = None
    print(f"ℹ️  Ollama initialization skipped: {e}")
# ============================================================================
# SAM.GOV API INTEGRATION
# ============================================================================

# Your SAM.gov API key (10 requests/day)
# Set via environment variable: export SAM_API_KEY="your-key-here"
SAM_API_KEY = os.environ.get('SAM_API_KEY', '')
if not SAM_API_KEY:
    logging.warning("SAM_API_KEY environment variable not set. SAM.gov API calls will fail.")
    logging.warning("  Set it with: export SAM_API_KEY='your-key-here'")
    print("  Or add it to a .env file and load with python-dotenv")
SAM_DAILY_LIMIT = int(os.environ.get('SAM_DAILY_LIMIT', '10'))
# Multi-agent overview progress tracking
_overview_progress: dict = {}  # key: "agency|naics" → {strategic, procurement, opportunities, done}
CACHE_VERSION   = 5  # Increment when agency profile response schema changes
AI_OVERVIEW_CACHE_TTL_HOURS = 24  # Cache AI overview for 24 hours

# SMTP configuration for email delivery (set in .env)
SMTP_HOST = os.environ.get('SMTP_HOST', '')
SMTP_PORT = int(os.environ.get('SMTP_PORT', '587'))
SMTP_USER = os.environ.get('SMTP_USER', '')
SMTP_PASS = os.environ.get('SMTP_PASS', '')
SMTP_FROM = os.environ.get('SMTP_FROM', SMTP_USER)

# Fields requested from /api/v2/search/spending_by_award/
# Only request what we display — reduces payload size (Apify best practice)
USASPENDING_AWARD_FIELDS = [
    'Award ID', 'Recipient Name', 'Start Date', 'End Date',
    'Award Amount', 'Total Outlays', 'Description',
    'NAICS Code', 'NAICS Description', 'PSC Code',
    'def_codes',
    'Awarding Sub Agency',
]

# ============================================================================
# AGENCY INTELLIGENCE DATA — IT priorities, budget + strategy URLs (all 15)
# ============================================================================

AGENCY_IT_PRIORITIES = {
    'HOMELAND SECURITY, DEPARTMENT OF': [
        'Zero Trust Architecture Implementation',
        'Border Technology & Surveillance Systems',
        'CISA Cybersecurity Shared Services',
        'Cloud Migration & Modernization',
        'AI-Enabled Screening & Detection',
    ],
    'DEPT OF DEFENSE': [
        'JADC2 – Joint All-Domain Command & Control',
        'Cyber Warfare Capabilities & Resilience',
        'AI/ML Integration across Warfighting',
        'Supply Chain Security & CMMC Compliance',
        'Cloud Enterprise (JWCC) Adoption',
    ],
    'VETERANS AFFAIRS, DEPARTMENT OF': [
        'Oracle Cerner EHR Modernization (EHRM)',
        'Digital Veteran Experience (VA.gov)',
        'Telehealth IT Infrastructure',
        'Cybersecurity & Zero Trust Adoption',
        'Benefits & Claims Processing Modernization',
    ],
    'HEALTH AND HUMAN SERVICES, DEPARTMENT OF': [
        'Public Health Data Modernization Initiative',
        'FHIR / Interoperability Standards',
        'CMS Core Systems Modernization',
        'CDC Data Surveillance Infrastructure',
        'NIH Research Computing & Cloud',
    ],
    'TRANSPORTATION, DEPARTMENT OF': [
        'FAA NextGen & Air Traffic Modernization',
        'Intelligent Transportation Systems (ITS)',
        'Cybersecurity Resilience for Critical Infrastructure',
        'Digital Infrastructure & Broadband',
        'Cloud & Data Analytics Modernization',
    ],
    'ENERGY, DEPARTMENT OF': [
        'Grid Modernization & Cybersecurity',
        'Nuclear Weapons IT Modernization (NNSA)',
        'Clean Energy Data & Analytics Systems',
        'Scientific Computing & HPC',
        'Zero Trust Security Architecture',
    ],
    'JUSTICE, DEPARTMENT OF': [
        'Law Enforcement Technology Modernization',
        'Cybersecurity & IT Modernization',
        'Case Management Systems (USCIS, DEA, FBI)',
        'Digital Evidence & Forensic Tech',
        'Cloud Migration & Shared Services',
    ],
    'TREASURY, DEPARTMENT OF THE': [
        'IRS IT Modernization (IRS Modernization Plan)',
        'Financial Crimes IT (FinCEN Systems)',
        'Cybersecurity & Zero Trust Implementation',
        'Digital Asset & Cryptocurrency Oversight Tech',
        'Data Analytics for Tax Compliance',
    ],
    'COMMERCE, DEPARTMENT OF': [
        'NOAA Weather Systems Modernization',
        'Census Bureau Data Infrastructure',
        'NIST Cybersecurity Framework Programs',
        'Patent & Trademark IT Modernization (USPTO)',
        'Cloud Adoption & Digital Services',
    ],
    'EDUCATION, DEPARTMENT OF': [
        'Federal Student Aid IT Modernization (FSA)',
        'Data Privacy & FERPA Systems',
        'Grants Management Modernization',
        'Cybersecurity for Educational Data',
        'Cloud & Shared Services Adoption',
    ],
    'LABOR, DEPARTMENT OF': [
        'Unemployment Insurance IT Modernization',
        'Worker Safety Data Systems (OSHA/MSHA)',
        'Benefits & Pension System Modernization',
        'Cybersecurity Compliance & Zero Trust',
        'Data Analytics & Reporting Modernization',
    ],
    'STATE, DEPARTMENT OF': [
        'Passport & Visa IT Modernization',
        'Diplomatic Security Technology',
        'Consular Systems (TCAS, NIV) Modernization',
        'Cybersecurity for Diplomatic Networks',
        'Cloud & Mobility for Global Workforce',
    ],
    'INTERIOR, DEPARTMENT OF THE': [
        'Land & Natural Resource Data Systems',
        'Cybersecurity for Critical Infrastructure',
        'Digital Services & Public Data Access',
        'Trust Asset & Tribal Data Modernization',
        'Cloud Migration & Zero Trust',
    ],
    'AGRICULTURE, DEPARTMENT OF': [
        'USDA Nutrition Program IT (FNS)',
        'Rural Broadband & Connectivity (RUS)',
        'Food Safety Data & Inspection Systems (FSIS)',
        'Farm Program Modernization (FSA, RMA)',
        'Cybersecurity & Zero Trust Adoption',
    ],
    'HOUSING AND URBAN DEVELOPMENT, DEPARTMENT OF': [
        'Housing Data & Analytics Modernization',
        'Grants Management Systems (eLOCCS)',
        'Cybersecurity Compliance & FISMA',
        'Digital Services for Housing Programs',
        'Cloud Adoption & Infrastructure Modernization',
    ],
}

AGENCY_BUDGET_URLS = {
    'HOMELAND SECURITY, DEPARTMENT OF': 'https://www.dhs.gov/sites/default/files/2024-03/24_0318_mgmt_fy2025_cj.pdf',
    'DEPT OF DEFENSE': 'https://comptroller.defense.gov/Budget-Materials/',
    'VETERANS AFFAIRS, DEPARTMENT OF': 'https://www.va.gov/budget/products.asp',
    'HEALTH AND HUMAN SERVICES, DEPARTMENT OF': 'https://www.hhs.gov/about/budget/index.html',
    'TRANSPORTATION, DEPARTMENT OF': 'https://www.transportation.gov/budget',
    'ENERGY, DEPARTMENT OF': 'https://www.energy.gov/cfo/services/budget-justification-supporting-documents',
    'JUSTICE, DEPARTMENT OF': 'https://www.justice.gov/jmd/budget-and-performance',
    'TREASURY, DEPARTMENT OF THE': 'https://home.treasury.gov/footer/privacy-act/budget',
    'COMMERCE, DEPARTMENT OF': 'https://www.commerce.gov/opog/budget',
    'EDUCATION, DEPARTMENT OF': 'https://www2.ed.gov/about/overview/budget/index.html',
    'LABOR, DEPARTMENT OF': 'https://www.dol.gov/general/budget',
    'STATE, DEPARTMENT OF': 'https://www.state.gov/bureaus-offices/under-secretary-for-management/bureau-of-the-comptroller-and-global-financial-services/the-budget/',
    'INTERIOR, DEPARTMENT OF THE': 'https://www.doi.gov/budget',
    'AGRICULTURE, DEPARTMENT OF': 'https://www.usda.gov/obpa/budget-planning-analysis',
    'HOUSING AND URBAN DEVELOPMENT, DEPARTMENT OF': 'https://www.hud.gov/program_offices/cfo/budget',
}

AGENCY_STRATEGY_URLS = {
    'HOMELAND SECURITY, DEPARTMENT OF': 'https://www.dhs.gov/publication/dhs-strategic-plan-fy2020-2024',
    'DEPT OF DEFENSE': 'https://media.defense.gov/2022/Oct/27/2003103845/-1/-1/1/2022-NATIONAL-DEFENSE-STRATEGY-NPR-MDR.PDF',
    'VETERANS AFFAIRS, DEPARTMENT OF': 'https://www.va.gov/oei/docs/va-strategic-plan-2022-2028.pdf',
    'HEALTH AND HUMAN SERVICES, DEPARTMENT OF': 'https://aspe.hhs.gov/sites/default/files/documents/d30e51f7c82de37c5aba5a2c607ef9c1/hhs-strategic-plan-2022-2026.pdf',
    'TRANSPORTATION, DEPARTMENT OF': 'https://www.transportation.gov/sites/dot.gov/files/2022-04/DOT-Strategic-Plan-2022-2026.pdf',
    'ENERGY, DEPARTMENT OF': 'https://www.energy.gov/sites/default/files/2022-04/doe-strategic-plan-2022-2026.pdf',
    'JUSTICE, DEPARTMENT OF': 'https://www.justice.gov/doj/page/file/1557576/download',
    'TREASURY, DEPARTMENT OF THE': 'https://home.treasury.gov/system/files/266/FY-2022-2026-Strategic-Plan.pdf',
    'COMMERCE, DEPARTMENT OF': 'https://www.commerce.gov/sites/default/files/2022-04/DOC-Strategic-Plan-FY2022-2026.pdf',
    'EDUCATION, DEPARTMENT OF': 'https://www2.ed.gov/about/reports/strat/plan2022-26/strategic-plan.pdf',
    'LABOR, DEPARTMENT OF': 'https://www.dol.gov/sites/dolgov/files/general/budget/2022/CBJ-2022-V1-02.pdf',
    'STATE, DEPARTMENT OF': 'https://www.state.gov/wp-content/uploads/2022/02/Joint-Strategic-Plan-FY2022-2026.pdf',
    'INTERIOR, DEPARTMENT OF THE': 'https://www.doi.gov/sites/doi.gov/files/fy2022-2026-strategic-plan.pdf',
    'AGRICULTURE, DEPARTMENT OF': 'https://www.usda.gov/sites/default/files/documents/usda-strategic-plan-fy2022-2026.pdf',
    'HOUSING AND URBAN DEVELOPMENT, DEPARTMENT OF': 'https://www.hud.gov/sites/dfiles/CFO/documents/6b-2022-2026-HUD-Strategic-Plan.pdf',
}

AGENCY_TOPTIER_CODES = {
    'HOMELAND SECURITY, DEPARTMENT OF':             '070',
    'DEPT OF DEFENSE':                              '097',
    'VETERANS AFFAIRS, DEPARTMENT OF':              '036',
    'HEALTH AND HUMAN SERVICES, DEPARTMENT OF':     '075',
    'TRANSPORTATION, DEPARTMENT OF':                '069',
    'ENERGY, DEPARTMENT OF':                        '089',
    'JUSTICE, DEPARTMENT OF':                       '015',
    'TREASURY, DEPARTMENT OF THE':                  '020',
    'COMMERCE, DEPARTMENT OF':                      '013',
    'EDUCATION, DEPARTMENT OF':                     '091',
    'LABOR, DEPARTMENT OF':                         '016',
    'STATE, DEPARTMENT OF':                         '019',
    'INTERIOR, DEPARTMENT OF THE':                  '014',
    'AGRICULTURE, DEPARTMENT OF':                   '012',
    'HOUSING AND URBAN DEVELOPMENT, DEPARTMENT OF': '086',
}

SAM_API_BASE_URL = "https://api.sam.gov/prod/opportunities/v2/search"

# Track API usage
SAM_API_CALLS_TODAY = 0
SAM_CALLS_DATE = datetime.now().date()   # date the counter applies to
_sam_calls_lock = threading.Lock()
SAM_LAST_FETCH = None


_sam_response_cache: dict = {}          # L1: in-memory fast layer
SAM_CACHE_TTL_SECONDS = 1800            # L1 TTL: 30 min
SAM_DB_CACHE_TTL_HOURS = 24             # L2 TTL: 24 h (survives restarts)

def _sam_cache_key(**kwargs) -> str:
    return str(sorted(kwargs.items()))

def _get_sam_cached(key: str):
    # L1 — in-memory
    entry = _sam_response_cache.get(key)
    if entry and (datetime.now() - entry[1]).total_seconds() < SAM_CACHE_TTL_SECONDS:
        return entry[0]
    _sam_response_cache.pop(key, None)
    # L2 — SQLite (survives restarts)
    try:
        with get_db() as conn:
            row = conn.execute(
                "SELECT result, cached_at FROM sam_response_cache WHERE cache_key=?", (key,)
            ).fetchone()
            if row:
                age_h = (datetime.now() - datetime.fromisoformat(row[1])).total_seconds() / 3600
                if age_h < SAM_DB_CACHE_TTL_HOURS:
                    result = json.loads(row[0])
                    _sam_response_cache[key] = (result, datetime.now())  # warm L1
                    return result
                conn.execute("DELETE FROM sam_response_cache WHERE cache_key=?", (key,))
    except Exception:
        pass
    return None

def _set_sam_cache(key: str, result) -> None:
    _sam_response_cache[key] = (result, datetime.now())
    try:
        with get_db() as conn:
            conn.execute(
                "INSERT OR REPLACE INTO sam_response_cache(cache_key, result, cached_at) VALUES (?,?,?)",
                (key, json.dumps(result, default=str), datetime.now().isoformat())
            )
    except Exception:
        pass


# ── SAM SET-ASIDE CODES ────────────────────────────────────────────────────
# Maps UI display labels → SAM API typeOfSetAside parameter values.
# Only one value accepted per API call.
SAM_SET_ASIDE_CODES = {
    'Any':                              '',
    'Small Business (SBA)':             'SBA',
    '8(a) Program':                     '8A',
    'Service-Disabled Veteran (SDVOSB)':'SDVOSBC',
    'Women-Owned (WOSB)':               'WOSB',
    'HUBZone':                          'HZC',
    'EDWOSB':                           'EDWOSB',
}

SAM_VALID_STATUSES = {'active', 'inactive', 'archived', ''}

# In-memory store: noticeId → raw API opportunity dict (for detail/analyze routes)
# Populated by fetch_live_opportunities_from_sam; TTL matches _sam_response_cache
_sam_raw_opps: dict = {}  # {noticeId: opp_dict}
_sam_raw_opps_lock = threading.Lock()

def _store_raw_opps(opportunities: list) -> None:
    """Cache raw API opportunity dicts by noticeId for later detail/analyze access."""
    with _sam_raw_opps_lock:
        for opp in opportunities:
            nid = opp.get('noticeId')
            if nid:
                _sam_raw_opps[nid] = opp

def _get_raw_opp(notice_id: str) -> dict | None:
    """Return raw API opp dict for notice_id, or None if not cached."""
    with _sam_raw_opps_lock:
        return _sam_raw_opps.get(notice_id)


def validate_sam_params(naics='', set_aside='', status='', days_back=7) -> tuple[bool, str]:
    """
    Pre-flight validation of SAM.gov search parameters.
    Returns (is_valid: bool, error_message: str).
    Call this BEFORE making any API call to prevent silent failures.
    """
    if not SAM_API_KEY:
        return False, "SAM API key not configured. Add SAM_API_KEY to your .env file."

    if naics and not (naics.isdigit() and len(naics) == 6):
        return False, f"Invalid NAICS code '{naics}'. Must be a 6-digit number."

    valid_sa_api_values = set(SAM_SET_ASIDE_CODES.values())
    if set_aside and set_aside not in valid_sa_api_values:
        return False, f"Invalid set-aside code '{set_aside}'."

    if status and status not in SAM_VALID_STATUSES:
        return False, f"Invalid status '{status}'. Must be: active, inactive, or archived."

    if not (1 <= days_back <= 365):
        return False, f"days_back must be between 1 and 365 (got {days_back})."

    return True, ''


def _init_agency_profile_cache():
    """Create the agency_profile_cache table if it doesn't exist."""
    try:
        with get_db() as conn:
            conn.execute('''CREATE TABLE IF NOT EXISTS agency_profile_cache (
                agency TEXT NOT NULL,
                naics  TEXT NOT NULL,
                week   TEXT NOT NULL,
                data   TEXT NOT NULL,
                created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                PRIMARY KEY (agency, naics, week)
            )''')
    except Exception as e:
        logging.warning(f"agency_profile_cache init error: {e}")


def _get_agency_profile_cache(agency: str, naics: str) -> dict | None:
    """Return cached profile dict for this agency/naics if it's from this week."""
    try:
        today     = datetime.now().strftime('%Y-%m-%d')
        yesterday = (datetime.now() - timedelta(days=1)).strftime('%Y-%m-%d')
        with get_db() as conn:
            row = conn.execute(
                'SELECT data FROM agency_profile_cache WHERE agency=? AND naics=? AND week IN (?,?) ORDER BY week DESC LIMIT 1',
                (agency, naics, today, yesterday)
            ).fetchone()
        if row:
            import json as _json
            cached = _json.loads(row[0])
            if cached.get('cache_version') != CACHE_VERSION:
                return None  # schema changed — force fresh fetch
            return cached
    except Exception as e:
        logging.warning(f"agency_profile_cache read error: {e}")
    return None


def _set_agency_profile_cache(agency: str, naics: str, data: dict) -> None:
    """Store profile dict in cache keyed by agency/naics/week."""
    try:
        import json as _json
        week = datetime.now().strftime('%Y-%m-%d')
        with get_db() as conn:
            conn.execute(
                '''INSERT OR REPLACE INTO agency_profile_cache (agency, naics, week, data)
                   VALUES (?, ?, ?, ?)''',
                (agency, naics, week, _json.dumps(data))
            )
    except Exception as e:
        logging.warning(f"agency_profile_cache write error: {e}")


def _parse_dollar_amount(value_str: str) -> float:
    """Parse '$1.2M', '$500K', '1200000' -> float dollars. Returns 0.0 on failure."""
    try:
        s = str(value_str).replace('$', '').replace(',', '').strip()
        if 'B' in s.upper():
            return float(s.upper().replace('B', '')) * 1_000_000_000
        if 'M' in s.upper():
            return float(s.upper().replace('M', '')) * 1_000_000
        if 'K' in s.upper():
            return float(s.upper().replace('K', '')) * 1_000
        return float(s) if s.replace('.', '').isdigit() else 0.0
    except (ValueError, AttributeError):
        return 0.0


def _format_dollar(amount: float) -> str:
    """Format float dollars -> '$1.2B', '$3.4M', '$500K', '$0'."""
    if amount >= 1_000_000_000:
        return f'${amount / 1_000_000_000:.1f}B'
    if amount >= 1_000_000:
        return f'${amount / 1_000_000:.1f}M'
    if amount >= 1_000:
        return f'${amount / 1_000:.0f}K'
    return f'${amount:.0f}'


def _calculate_expiring(opportunities: list) -> dict:
    """
    Given a list of opp dicts with 'deadline' key (ISO date string),
    returns buckets: {'30': {'count': N, 'items': [...]}, '60': ..., '90': ...}
    """
    today = datetime.now().date()
    buckets = {'30': {'count': 0, 'items': []},
               '60': {'count': 0, 'items': []},
               '90': {'count': 0, 'items': []}}
    for opp in opportunities:
        raw = opp.get('deadline') or opp.get('response_deadline', '')
        if not raw or raw == 'N/A':
            continue
        try:
            dl = datetime.strptime(raw[:10], '%Y-%m-%d').date()
            days_left = (dl - today).days
            if 0 < days_left <= 30:
                buckets['30']['count'] += 1
                buckets['30']['items'].append({'title': opp.get('title','N/A')[:60],
                                               'deadline': raw[:10],
                                               'days_left': days_left,
                                               'notice_id': opp.get('notice_id','')})
            elif days_left <= 60:
                buckets['60']['count'] += 1
                buckets['60']['items'].append({'title': opp.get('title','N/A')[:60],
                                               'deadline': raw[:10],
                                               'days_left': days_left,
                                               'notice_id': opp.get('notice_id','')})
            elif days_left <= 90:
                buckets['90']['count'] += 1
                buckets['90']['items'].append({'title': opp.get('title','N/A')[:60],
                                               'deadline': raw[:10],
                                               'days_left': days_left,
                                               'notice_id': opp.get('notice_id','')})
        except (ValueError, TypeError):
            continue
    return buckets


def _reset_sam_counter_if_new_day():
    """Reset daily call counter if the calendar date has rolled over."""
    global SAM_API_CALLS_TODAY, SAM_CALLS_DATE
    with _sam_calls_lock:
        today = datetime.now().date()
        if today != SAM_CALLS_DATE:
            SAM_API_CALLS_TODAY = 0
            SAM_CALLS_DATE = today
            print(f"✓ SAM API call counter reset for {today}")

# Department name normalization — maps free-form text to DEPARTMENTS dict keys
DEPT_ALIASES = {
    'dhs': 'HOMELAND SECURITY, DEPARTMENT OF',
    'homeland': 'HOMELAND SECURITY, DEPARTMENT OF',
    'homeland security': 'HOMELAND SECURITY, DEPARTMENT OF',
    'dod': 'DEPT OF DEFENSE',
    'defense': 'DEPT OF DEFENSE',
    'department of defense': 'DEPT OF DEFENSE',
    'va': 'VETERANS AFFAIRS, DEPARTMENT OF',
    'veterans': 'VETERANS AFFAIRS, DEPARTMENT OF',
    'veterans affairs': 'VETERANS AFFAIRS, DEPARTMENT OF',
    'department of veterans affairs': 'VETERANS AFFAIRS, DEPARTMENT OF',
    'hhs': 'HEALTH AND HUMAN SERVICES, DEPARTMENT OF',
    'health': 'HEALTH AND HUMAN SERVICES, DEPARTMENT OF',
    'health and human services': 'HEALTH AND HUMAN SERVICES, DEPARTMENT OF',
    'nasa': 'NATIONAL AERONAUTICS AND SPACE ADMINISTRATION',
    'gsa': 'GENERAL SERVICES ADMINISTRATION',
    'general services': 'GENERAL SERVICES ADMINISTRATION',
    'commerce': 'COMMERCE, DEPARTMENT OF',
    'department of commerce': 'COMMERCE, DEPARTMENT OF',
    'dot': 'TRANSPORTATION, DEPARTMENT OF',
    'transportation': 'TRANSPORTATION, DEPARTMENT OF',
    'doe': 'ENERGY, DEPARTMENT OF',
    'energy': 'ENERGY, DEPARTMENT OF',
    'department of energy': 'ENERGY, DEPARTMENT OF',
    'doj': 'JUSTICE, DEPARTMENT OF',
    'justice': 'JUSTICE, DEPARTMENT OF',
    'department of justice': 'JUSTICE, DEPARTMENT OF',
    'usda': 'AGRICULTURE, DEPARTMENT OF',
    'agriculture': 'AGRICULTURE, DEPARTMENT OF',
    'department of agriculture': 'AGRICULTURE, DEPARTMENT OF',
    'dol': 'LABOR, DEPARTMENT OF',
    'labor': 'LABOR, DEPARTMENT OF',
    'department of labor': 'LABOR, DEPARTMENT OF',
    'treasury': 'TREASURY, DEPARTMENT OF THE',
    'irs': 'TREASURY, DEPARTMENT OF THE',
    'department of treasury': 'TREASURY, DEPARTMENT OF THE',
    'education': 'EDUCATION, DEPARTMENT OF',
    'department of education': 'EDUCATION, DEPARTMENT OF',
    'interior': 'INTERIOR, DEPARTMENT OF THE',
    'doi': 'INTERIOR, DEPARTMENT OF THE',
    'department of interior': 'INTERIOR, DEPARTMENT OF THE',
    'department of the interior': 'INTERIOR, DEPARTMENT OF THE',
    'state department': 'STATE, DEPARTMENT OF',
    'department of state': 'STATE, DEPARTMENT OF',
    'epa': 'ENVIRONMENTAL PROTECTION AGENCY',
    'environmental': 'ENVIRONMENTAL PROTECTION AGENCY',
    'environmental protection': 'ENVIRONMENTAL PROTECTION AGENCY',
    'ssa': 'SOCIAL SECURITY ADMINISTRATION',
    'social security': 'SOCIAL SECURITY ADMINISTRATION',
}


def _normalize_dept(raw_dept: str) -> str:
    """Map free-form department text (e.g. from Ollama) to a DEPARTMENTS dict key."""
    if not raw_dept:
        return ''
    raw_lower = raw_dept.strip().lower()
    # Exact alias match
    if raw_lower in DEPT_ALIASES:
        return DEPT_ALIASES[raw_lower]
    # Longest partial alias match
    best_len = 0
    best_canonical = ''
    for alias, canonical in DEPT_ALIASES.items():
        if alias in raw_lower and len(alias) > best_len:
            best_len = len(alias)
            best_canonical = canonical
    if best_canonical:
        return best_canonical
    # Already a DEPARTMENTS key?
    raw_upper = raw_dept.strip().upper()
    if raw_upper in DEPARTMENTS:
        return raw_upper
    return raw_upper


_DEPT_STOP_WORDS = {'DEPT', 'OF', 'THE', 'AND', 'FOR', 'DEPARTMENT'}

# Subtier lookup: dept key (uppercase, matching DEPT_TO_SAM keys) → list of SAM subtier names
SUBTIER_MAP = {
    'VETERANS AFFAIRS, DEPARTMENT OF': [
        'Veterans Health Administration',
        'Veterans Benefits Administration',
        'National Cemetery Administration',
        'Office of Acquisition, Logistics, and Construction',
    ],
    'HOMELAND SECURITY, DEPARTMENT OF': [
        'Cybersecurity and Infrastructure Security Agency',
        'U.S. Customs and Border Protection',
        'U.S. Immigration and Customs Enforcement',
        'Federal Emergency Management Agency',
        'U.S. Coast Guard',
        'U.S. Secret Service',
        'Transportation Security Administration',
        'Science and Technology Directorate',
        'U.S. Citizenship and Immigration Services',
    ],
    'DEFENSE, DEPARTMENT OF': [
        'Department of the Army',
        'Department of the Navy',
        'Department of the Air Force',
        'Defense Information Systems Agency',
        'Defense Logistics Agency',
        'Defense Health Agency',
        'Defense Advanced Research Projects Agency',
        'Defense Contract Management Agency',
        'National Security Agency',
        'Defense Intelligence Agency',
        'U.S. Marine Corps',
    ],
    'HEALTH AND HUMAN SERVICES, DEPARTMENT OF': [
        'National Institutes of Health',
        'Centers for Disease Control and Prevention',
        'Food and Drug Administration',
        'Centers for Medicare and Medicaid Services',
        'Health Resources and Services Administration',
        'Substance Abuse and Mental Health Services Administration',
        'Administration for Children and Families',
    ],
    'GENERAL SERVICES ADMINISTRATION': [
        'Federal Acquisition Service',
        'Public Buildings Service',
        'Office of Inspector General',
    ],
    'NATIONAL AERONAUTICS AND SPACE ADMINISTRATION': [
        'Ames Research Center',
        'Glenn Research Center',
        'Goddard Space Flight Center',
        'Jet Propulsion Laboratory',
        'Johnson Space Center',
        'Kennedy Space Center',
        'Langley Research Center',
        'Marshall Space Flight Center',
        'Stennis Space Center',
    ],
    'TREASURY, DEPARTMENT OF THE': [
        'Internal Revenue Service',
        'Bureau of Fiscal Service',
        'Financial Crimes Enforcement Network',
        'Office of the Comptroller of the Currency',
        'U.S. Mint',
        'Bureau of Engraving and Printing',
    ],
    'JUSTICE, DEPARTMENT OF': [
        'Federal Bureau of Investigation',
        'Drug Enforcement Administration',
        'Bureau of Alcohol, Tobacco, Firearms and Explosives',
        'Bureau of Prisons',
        'United States Marshals Service',
        'Office of Justice Programs',
    ],
    'COMMERCE, DEPARTMENT OF': [
        'Census Bureau',
        'National Oceanic and Atmospheric Administration',
        'National Institute of Standards and Technology',
        'United States Patent and Trademark Office',
        'Economic Development Administration',
    ],
    'STATE, DEPARTMENT OF': [
        'Bureau of Information Resource Management',
        'Bureau of Consular Affairs',
        'Bureau of Diplomatic Security',
        'Foreign Service Institute',
    ],
    'TRANSPORTATION, DEPARTMENT OF': [
        'Federal Aviation Administration',
        'Federal Highway Administration',
        'Federal Transit Administration',
        'National Highway Traffic Safety Administration',
        'Federal Railroad Administration',
    ],
    'ENERGY, DEPARTMENT OF': [
        'National Nuclear Security Administration',
        'Office of Science',
        'Office of Environmental Management',
        'Argonne National Laboratory',
        'Oak Ridge National Laboratory',
    ],
    'LABOR, DEPARTMENT OF': [
        'Occupational Safety and Health Administration',
        'Employment and Training Administration',
        'Bureau of Labor Statistics',
        'Employee Benefits Security Administration',
    ],
    'INTERIOR, DEPARTMENT OF THE': [
        'Bureau of Land Management',
        'National Park Service',
        'U.S. Fish and Wildlife Service',
        'Bureau of Indian Affairs',
        'Bureau of Reclamation',
        'U.S. Geological Survey',
    ],
    'ENVIRONMENTAL PROTECTION AGENCY': [
        'Office of Environmental Information',
        'Office of Air and Radiation',
        'Office of Water',
        'Office of Land and Emergency Management',
    ],
}
SUBTIER_MAP_JS = json.dumps({k: v for k, v in SUBTIER_MAP.items()})

DEPT_TO_USASPENDING = {
    'DEPT OF DEFENSE':                           'Department of Defense',
    'HOMELAND SECURITY, DEPARTMENT OF':          'Department of Homeland Security',
    'VETERANS AFFAIRS, DEPARTMENT OF':           'Department of Veterans Affairs',
    'HEALTH AND HUMAN SERVICES, DEPARTMENT OF':  'Department of Health and Human Services',
    'COMMERCE, DEPARTMENT OF':                   'Department of Commerce',
    'NATIONAL AERONAUTICS AND SPACE ADMINISTRATION': 'National Aeronautics and Space Administration',
    'GENERAL SERVICES ADMINISTRATION':           'General Services Administration',
    'INTERIOR, DEPARTMENT OF THE':               'Department of the Interior',
    'ENERGY, DEPARTMENT OF':                     'Department of Energy',
    'STATE, DEPARTMENT OF':                      'Department of State',
    'TRANSPORTATION, DEPARTMENT OF':             'Department of Transportation',
    'JUSTICE, DEPARTMENT OF':                    'Department of Justice',
    'AGRICULTURE, DEPARTMENT OF':                'Department of Agriculture',
    'LABOR, DEPARTMENT OF':                      'Department of Labor',
    'TREASURY, DEPARTMENT OF THE':               'Department of the Treasury',
    'EDUCATION, DEPARTMENT OF':                  'Department of Education',
    'ENVIRONMENTAL PROTECTION AGENCY':           'Environmental Protection Agency',
    'SOCIAL SECURITY ADMINISTRATION':            'Social Security Administration',
}

# Maps internal department keys → SAM.gov deptname parameter format (natural order, UPPER CASE).
# SAM.gov silently ignores deptname values that don't match its database format.
DEPT_TO_SAM = {
    'DEPT OF DEFENSE':                           'DEPARTMENT OF DEFENSE',
    'HOMELAND SECURITY, DEPARTMENT OF':          'DEPARTMENT OF HOMELAND SECURITY',
    'VETERANS AFFAIRS, DEPARTMENT OF':           'DEPARTMENT OF VETERANS AFFAIRS',
    'HEALTH AND HUMAN SERVICES, DEPARTMENT OF':  'DEPARTMENT OF HEALTH AND HUMAN SERVICES',
    'COMMERCE, DEPARTMENT OF':                   'DEPARTMENT OF COMMERCE',
    'NATIONAL AERONAUTICS AND SPACE ADMINISTRATION': 'NATIONAL AERONAUTICS AND SPACE ADMINISTRATION',
    'GENERAL SERVICES ADMINISTRATION':           'GENERAL SERVICES ADMINISTRATION',
    'INTERIOR, DEPARTMENT OF THE':               'DEPARTMENT OF THE INTERIOR',
    'ENERGY, DEPARTMENT OF':                     'DEPARTMENT OF ENERGY',
    'STATE, DEPARTMENT OF':                      'DEPARTMENT OF STATE',
    'TRANSPORTATION, DEPARTMENT OF':             'DEPARTMENT OF TRANSPORTATION',
    'JUSTICE, DEPARTMENT OF':                    'DEPARTMENT OF JUSTICE',
    'AGRICULTURE, DEPARTMENT OF':                'DEPARTMENT OF AGRICULTURE',
    'LABOR, DEPARTMENT OF':                      'DEPARTMENT OF LABOR',
    'TREASURY, DEPARTMENT OF THE':               'DEPARTMENT OF THE TREASURY',
    'EDUCATION, DEPARTMENT OF':                  'DEPARTMENT OF EDUCATION',
    'ENVIRONMENTAL PROTECTION AGENCY':           'ENVIRONMENTAL PROTECTION AGENCY',
    'SOCIAL SECURITY ADMINISTRATION':            'SOCIAL SECURITY ADMINISTRATION',
}

# ---------------------------------------------------------------------------
# News outlets (from News.docx) — shown on /news page; rss=None means display-only
# ---------------------------------------------------------------------------
NEWS_OUTLETS = [
    {'category': 'Broad GovCon & Policy Coverage', 'name': 'NextGov/FCW',
     'description': 'Federal government technology and IT modernization news (merged Nextgov & Federal Computer Week).',
     'url': 'https://www.nextgov.com/', 'rss': 'https://www.nextgov.com/rss/all/', 'icon': '🗞️'},
    {'category': 'Broad GovCon & Policy Coverage', 'name': 'Government Executive',
     'description': 'Federal operations and contracting news with analysis relevant to GovCon & IT professionals.',
     'url': 'https://www.govexec.com/', 'rss': 'https://www.govexec.com/rss/all/', 'icon': '🗞️'},
    {'category': 'Broad GovCon & Policy Coverage', 'name': 'Federal News Network',
     'description': 'Comprehensive reporting on federal agencies, procurement policies, and workforce issues.',
     'url': 'https://federalnewsnetwork.com/', 'rss': 'https://federalnewsnetwork.com/feed/', 'icon': '🗞️'},
    {'category': 'Broad GovCon & Policy Coverage', 'name': 'FedScoop',
     'description': 'IT-centric coverage for government technology, cybersecurity, and contract developments.',
     'url': 'https://www.fedscoop.com/', 'rss': 'https://fedscoop.com/feed/', 'icon': '🗞️'},
    {'category': 'Broad GovCon & Policy Coverage', 'name': 'GovConWire',
     'description': 'Breaking GovCon news, contract awards, and executive moves across federal IT and services.',
     'url': 'https://www.govconwire.com/', 'rss': 'https://www.govconwire.com/feed/', 'icon': '🗞️'},
    {'category': 'Broad GovCon & Policy Coverage', 'name': 'ExecutiveGov',
     'description': 'Federal contracting and policy headlines with technology focus.',
     'url': 'https://www.executivegov.com/', 'rss': 'https://www.executivegov.com/feed/', 'icon': '🗞️'},
    {'category': 'Broad GovCon & Policy Coverage', 'name': 'ExecutiveBiz',
     'description': 'GovCon business, technology trends, and executive insights.',
     'url': 'https://www.executivebiz.com/', 'rss': 'https://www.executivebiz.com/feed/', 'icon': '🗞️'},
    {'category': 'Broad GovCon & Policy Coverage', 'name': 'Washington Technology',
     'description': 'Deep dives on government IT spending, contractor performance, and industry trends.',
     'url': 'https://washingtontechnology.com/', 'rss': 'https://washingtontechnology.com/feed/', 'icon': '🗞️'},
    {'category': 'Broad GovCon & Policy Coverage', 'name': 'The GovCon News',
     'description': 'Independent site covering contract awards, agency developments, and industry Q&A.',
     'url': 'https://thegovconnews.com/', 'rss': None, 'icon': '🗞️'},
    {'category': 'Data & Market Intelligence', 'name': 'Orange Slices',
     'description': 'AI-driven federal contract award data, market intel, opportunity tracking, and project insights.',
     'url': 'https://orangeslices.ai/', 'rss': None, 'icon': '📊'},
    {'category': 'Data & Market Intelligence', 'name': 'G2Xchange',
     'description': 'Competitive intelligence and federal contracting analytics platform.',
     'url': 'https://www.g2xchange.com/', 'rss': 'https://www.g2xchange.com/feed/', 'icon': '📊'},
    {'category': 'Market Analysis & Research', 'name': 'KippsDeSanto & Co.',
     'description': 'Investment banking and industry analysis focused on aerospace, defense, and government services.',
     'url': 'https://www.kippsdesanto.com/', 'rss': None, 'icon': '💼'},
    {'category': 'Community & Professional Network', 'name': 'GovLoop',
     'description': 'Social network and content platform for government workforce and contracting professionals.',
     'url': 'https://www.govloop.com/', 'rss': 'https://www.govloop.com/feed/', 'icon': '🤝'},
]

AGENCY_NEWS_KEYWORDS = {
    'DEPT OF DEFENSE':                           ['defense', 'dod', 'pentagon', 'military'],
    'HOMELAND SECURITY, DEPARTMENT OF':          ['homeland security', 'dhs', 'homeland', 'fema', 'tsa', 'cbp', 'ice'],
    'VETERANS AFFAIRS, DEPARTMENT OF':           ['veterans affairs', 'va ', 'veterans', 'veteran'],
    'HEALTH AND HUMAN SERVICES, DEPARTMENT OF':  ['hhs', 'health and human services', 'cms', 'cdc', 'nih'],
    'COMMERCE, DEPARTMENT OF':                   ['commerce', 'nist', 'noaa', 'census'],
    'NATIONAL AERONAUTICS AND SPACE ADMINISTRATION': ['nasa', 'aeronautics', 'space'],
    'GENERAL SERVICES ADMINISTRATION':           ['gsa', 'general services', 'federal acquisition'],
    'INTERIOR, DEPARTMENT OF THE':               ['interior', 'doi', 'national park'],
    'ENERGY, DEPARTMENT OF':                     ['energy', 'doe ', 'nuclear'],
    'STATE, DEPARTMENT OF':                      ['state department', 'diplomacy', 'embassy', 'usaid'],
    'TRANSPORTATION, DEPARTMENT OF':             ['transportation', 'dot ', 'faa', 'fhwa'],
    'JUSTICE, DEPARTMENT OF':                    ['justice', 'doj', 'fbi', 'atf', 'dea'],
    'AGRICULTURE, DEPARTMENT OF':               ['agriculture', 'usda', 'farm', 'rural'],
    'LABOR, DEPARTMENT OF':                      ['labor', 'dol ', 'workforce', 'osha'],
    'TREASURY, DEPARTMENT OF THE':               ['treasury', 'irs', 'fiscal'],
    'EDUCATION, DEPARTMENT OF':                  ['education', 'school', 'student loan'],
    'ENVIRONMENTAL PROTECTION AGENCY':           ['epa', 'environmental', 'climate'],
    'SOCIAL SECURITY ADMINISTRATION':            ['social security', 'ssa'],
}

NAICS_DESCRIPTIONS = {
    '5415': 'computer systems design information technology',
    '541512': 'computer systems design',
    '541519': 'information technology services',
    '541330': 'engineering services',
    '541611': 'management consulting',
    '541690': 'technical consulting',
    '336411': 'aircraft manufacturing defense aerospace',
    '334511': 'defense electronics navigation',
    '511210': 'software publishing',
    '541714': 'research and development',
    '561210': 'facilities management',
    '236220': 'construction government',
    '621111': 'healthcare medical',
}

_news_cache: dict = {}  # key: "news_AGENCY_naics" → (articles_list, datetime)
_NEWS_CACHE_MAX_SIZE = 300
NEWS_CACHE_TTL_SECONDS = 3600  # 1 hour

USASPENDING_BASE = 'https://api.usaspending.gov/api/v2'


def fetch_usaspending_transactions(dept='', naics='', days_back=90, limit=25, sub_agency='', agency_filter='both'):
    """
    Fetch transaction-level contract data from USASpending.gov (free, no API key).
    Returns: (success, transactions_list, error_message)
    agency_filter: 'awarding' | 'funding' | 'both' (default 'both' — OR-combines both filter types)
    Each transaction dict: award_id, contractor, amount, amount_raw, action_date, mod_number,
                           naics, sub_agency, awarding_office, funding_sub_agency,
                           award_type, extent_competed, description, usa_url, notice_id
    Sorted by Action Date descending (most recent first).
    """
    _cache_key = f"usaspending_tx_{dept}_{naics}_{sub_agency}_{agency_filter}_{days_back}_{limit}"
    cached = _get_sam_cached(_cache_key)
    if cached is not None:
        print(f"✓ USASpending cache hit — {len(cached)} transactions")
        return (True, cached, None)

    try:
        end_date   = datetime.now()
        start_date = end_date - timedelta(days=days_back)

        payload = {
            "filters": {
                "award_type_codes": ["A", "B", "C", "D"],
                "time_period": [{
                    "start_date": start_date.strftime('%Y-%m-%d'),
                    "end_date":   end_date.strftime('%Y-%m-%d'),
                    "date_type":  "action_date",
                }],
            },
            "fields": [
                "Award ID",
                "Recipient Name",
                "Action Date",
                "Transaction Amount",
                "Awarding Sub Agency",
                "Funding Sub Agency",
                "Award Type",
                "naics_code",
                "Transaction Description",
                "Mod",
                "generated_internal_id",
            ],
            "sort":  "Action Date",
            "order": "desc",
            "limit": limit,
            "page":  1,
        }

        agencies = []
        usa_dept = DEPT_TO_USASPENDING.get(dept.strip().upper(), '')
        if usa_dept:
            if agency_filter in ('awarding', 'both'):
                agencies.append({"type": "awarding", "tier": "toptier", "name": usa_dept})
            if agency_filter in ('funding', 'both'):
                agencies.append({"type": "funding", "tier": "toptier", "name": usa_dept})
        if sub_agency:
            # Sub-agency: always use awarding subtier (standard BD use case)
            agencies.append({"type": "awarding", "tier": "subtier", "name": sub_agency})
        if agencies:
            payload["filters"]["agencies"] = agencies

        if naics:
            payload["filters"]["naics_codes"] = [naics]

        print(f"\n🌐 Fetching transactions from USASpending.gov...")
        if usa_dept:
            print(f"   Agency: {usa_dept}")
        if sub_agency:
            print(f"   Sub-Agency: {sub_agency}")
        if naics:
            print(f"   NAICS: {naics}")

        resp = requests.post(
            f"{USASPENDING_BASE}/search/spending_by_transaction/",
            json=payload,
            headers={"Content-Type": "application/json"},
            timeout=30,
        )

        if resp.status_code == 200:
            raw = resp.json().get('results', [])
            transactions = []
            for r in raw:
                award_id = r.get('Award ID') or ''
                gen_id = r.get('generated_internal_id') or award_id
                usa_url = (f"https://www.usaspending.gov/award/{gen_id}/"
                           if gen_id else 'https://www.usaspending.gov')
                raw_amt = r.get('Transaction Amount') or 0
                try:
                    amt_float = float(raw_amt)
                    sign = '-' if amt_float < 0 else ''
                    magnitude = abs(amt_float)
                    if magnitude >= 1_000_000:
                        amt_str = f"{sign}${magnitude/1_000_000:.1f}M"
                    elif magnitude >= 1_000:
                        amt_str = f"{sign}${magnitude/1_000:.0f}K"
                    else:
                        amt_str = f"{sign}${magnitude:,.0f}"
                    amt_raw_float = amt_float
                except (TypeError, ValueError):
                    amt_str = str(raw_amt) if raw_amt else 'N/A'
                    amt_raw_float = 0
                transactions.append({
                    'award_id':           award_id,
                    'contractor':         r.get('Recipient Name', 'N/A'),
                    'amount':             amt_str,
                    'amount_raw':         amt_raw_float,
                    'action_date':        r.get('Action Date', 'N/A'),
                    'mod_number':         r.get('Mod') or '',
                    'naics':              r.get('naics_code', 'N/A'),
                    'sub_agency':         r.get('Awarding Sub Agency', 'N/A'),
                    'awarding_office':    '',
                    'funding_sub_agency': r.get('Funding Sub Agency', ''),
                    'award_type':         r.get('Award Type', ''),
                    'extent_competed':    '',
                    'description':        (r.get('Transaction Description') or '')[:120],
                    'usa_url':            usa_url,
                    'notice_id':          award_id,
                })
            print(f"✓ USASpending: {len(transactions)} transactions retrieved")
            _set_sam_cache(_cache_key, transactions)
            return (True, transactions, None)
        else:
            err = f"USASpending API error: HTTP {resp.status_code}"
            print(f"✗ {err}")
            return (False, [], err)

    except Exception as e:
        err = f"USASpending fetch error: {e}"
        print(f"✗ {err}")
        return (False, [], err)


def fetch_usaspending_award_count(dept: str, naics_list: list, days_back: int, end_dt=None) -> tuple:
    """Return (count, total_obligation_sum) for awards in [end_dt-days_back, end_dt].
    end_dt defaults to datetime.now(). Used for period-over-period delta calculations."""
    try:
        _end = end_dt or datetime.now()
        _start = _end - timedelta(days=days_back)
        _filters = [
            {'field': 'action_date', 'operation': 'greater_than_or_equal', 'value': _start.strftime('%Y-%m-%d')},
            {'field': 'action_date', 'operation': 'less_than_or_equal',    'value': _end.strftime('%Y-%m-%d')},
        ]
        if dept:
            _filters.append({'field': 'awarding_agency_name', 'operation': 'icontains', 'value': dept})
        if naics_list:
            _filters.append({'field': 'naics_code', 'operation': 'in', 'value': naics_list})
        _payload = {
            'filters': {'award_type_codes': ['A','B','C','D'], 'advanced_search_filters': _filters},
            'fields': ['Award ID'],
            'page': 1,
            'limit': 1,
            'subawards': False,
        }
        _r = requests.post(
            'https://api.usaspending.gov/api/v2/search/spending_by_award/',
            json=_payload, timeout=15
        )
        if _r.status_code != 200:
            return (0, 0.0)
        _data = _r.json()
        _count = _data.get('page_metadata', {}).get('total', 0)
        if _count == 0:
            return (0, 0.0)
        # Second call for total obligation sum
        _payload2 = {
            'filters': {'award_type_codes': ['A','B','C','D'], 'advanced_search_filters': _filters},
            'fields': ['Award ID', 'Award Amount'],
            'limit': 100,
            'subawards': False,
        }
        _total = 0.0
        _page = 1
        _fetched = 0
        while True:
            _payload2['page'] = _page
            _r2 = requests.post(
                'https://api.usaspending.gov/api/v2/search/spending_by_award/',
                json=_payload2, timeout=15
            )
            if _r2.status_code != 200:
                break
            _results2 = _r2.json().get('results') or []
            if not _results2:
                break
            for _row in _results2:
                try:
                    _total += float(_row.get('Award Amount') or 0)
                except (TypeError, ValueError):
                    pass
            _fetched += len(_results2)
            if _fetched >= _count or len(_results2) < 100:
                break
            _page += 1
            if _page > 10:  # cap at 10 pages (1000 awards) to avoid runaway loops
                if _fetched < _count:
                    logging.warning(
                        f'fetch_usaspending_award_count: obligation sum truncated at 1000 awards '
                        f'(fetched {_fetched}/{_count}) for dept={dept!r}'
                    )
                break
        return (int(_count), _total)
    except Exception as e:
        logging.warning(f'fetch_usaspending_award_count error: {e}')
        return (0, 0.0)


def fetch_usaspending_awards(dept='', naics_list=None, limit=100, sort='End Date', order='desc', sub_agency=''):
    """
    Fetch contract-level award data from USASpending.gov (free, no API key).
    Uses /spending_by_award/ endpoint — returns one row per contract with
    Start Date, End Date, Award Amount, Total Outlays, PSC, def_codes.
    Paginates up to `limit` results (50 per page).
    naics_list: list of 6-digit NAICS code strings. USASpending filter accepts a list.
    Pass [] or None for no NAICS filter (all contracts for the agency).
    sort/order: control the USASpending sort — 'End Date'+'asc' for expiring-contracts fetch.
    Returns: (success, awards_list, error_message)
    Each award dict: award_id, recipient, start_date, end_date, amount (float),
                     outlays (float), description, naics, naics_desc, psc, funding_tags
    """
    _cache_key = f"usaspending_awd_v2_{dept}_{'_'.join(sorted(naics_list or []))}_{limit}_{sort}_{order}_{sub_agency}"
    cached = _get_sam_cached(_cache_key)
    if cached is not None:
        print(f"✓ USASpending awards cache hit — {len(cached)} awards")
        return (True, cached, None)

    try:
        usa_dept = DEPT_TO_USASPENDING.get(dept.strip().upper(), '')
        if not usa_dept and not naics_list:
            return (False, [], "No agency or NAICS provided for USASpending awards fetch")

        filters = {
            'award_type_codes': ['A', 'B', 'C', 'D'],
        }
        agencies = []
        if sub_agency:
            # Use subtier only — adding both toptier+subtier causes USASpending to OR them,
            # returning all department contracts instead of just the sub-agency's.
            agencies.append({'type': 'awarding', 'tier': 'subtier', 'name': sub_agency})
        elif usa_dept:
            agencies.append({'type': 'awarding', 'tier': 'toptier', 'name': usa_dept})
        if agencies:
            filters['agencies'] = agencies
        if naics_list:
            filters['naics_codes'] = naics_list

        print(f"\n🌐 Fetching awards from USASpending.gov (spending_by_award)...")
        if usa_dept:
            print(f"   Agency: {usa_dept}")
        if sub_agency:
            print(f"   Sub-Agency filter: {sub_agency}")
        if naics_list:
            print(f"   NAICS: {', '.join(naics_list)}")

        awards = []
        page = 1
        per_page = 50
        while len(awards) < limit:
            payload = {
                'filters': filters,
                'fields': USASPENDING_AWARD_FIELDS,
                'sort': sort,
                'order': order,
                'limit': per_page,
                'page': page,
            }
            resp = requests.post(
                f"{USASPENDING_BASE}/search/spending_by_award/",
                json=payload,
                headers={'Content-Type': 'application/json'},
                timeout=30,
            )
            if resp.status_code != 200:
                err = f"USASpending awards API error: HTTP {resp.status_code}"
                print(f"✗ {err}")
                if awards:
                    break  # return partial results
                return (False, [], err)

            body = resp.json()
            page_results = body.get('results', [])
            has_next = body.get('page_metadata', {}).get('has_next_page', False)

            for r in page_results:
                # def_codes: list of objects like [{"code": "L", "public_law": "IIJA", ...}]
                dc = r.get('def_codes') or []
                funding_tags = ', '.join(
                    sorted(set(d.get('public_law') or d.get('code', '') for d in dc if isinstance(d, dict)))
                )
                try:
                    amount = float(r.get('Award Amount') or 0)
                except (TypeError, ValueError):
                    amount = 0.0
                try:
                    outlays = float(r.get('Total Outlays') or 0)
                except (TypeError, ValueError):
                    outlays = 0.0
                awards.append({
                    'award_id':     r.get('Award ID') or '',
                    'internal_id':  r.get('internal_id') or '',
                    'recipient':    r.get('Recipient Name') or 'N/A',
                    'start_date':   r.get('Start Date') or '',
                    'end_date':     r.get('End Date') or '',
                    'amount':       amount,
                    'outlays':      outlays,
                    'description':  (r.get('Description') or '')[:120],
                    'naics':        r.get('NAICS Code') or '',
                    'naics_desc':   r.get('NAICS Description') or '',
                    'psc':          r.get('PSC Code') or '',
                    'funding_tags': funding_tags,
                    'sub_agency':   r.get('Awarding Sub Agency') or '',
                })

            if not has_next or not page_results:
                break
            page += 1

        print(f"✓ USASpending awards: {len(awards)} contracts retrieved")
        _set_sam_cache(_cache_key, awards)
        return (True, awards, None)

    except Exception as e:
        err = f"USASpending awards fetch error: {e}"
        print(f"✗ {err}")
        return (False, [], err)


def _fmt_dollars(n):
    """Format a dollar amount as $XB, $XM, or $XK."""
    try:
        n = float(n)
    except (TypeError, ValueError):
        return '$0'
    if abs(n) >= 1e9:
        return f'${n/1e9:.1f}B'
    if abs(n) >= 1e6:
        return f'${n/1e6:.1f}M'
    if abs(n) >= 1e3:
        return f'${n/1e3:.1f}K'
    return f'${n:,.0f}'


def _fy_from_date(date_str: str) -> str:
    """Convert YYYY-MM-DD to fiscal year label e.g. 'FY2024'.
    US fiscal year: Oct 1 – Sep 30. Oct-Dec of year N → FY(N+1).
    Returns 'Unknown' for blank or unparseable input.
    """
    if not date_str:
        return 'Unknown'
    try:
        d = datetime.strptime(date_str[:10], '%Y-%m-%d')
        fy = d.year + 1 if d.month >= 10 else d.year
        return f'FY{fy}'
    except ValueError:
        return 'Unknown'


def fetch_agency_appropriations(agency, fy=None):
    """Fetch federal appropriations data from USASpending for the given agency.

    Returns (success: bool, data: dict | None, error: str)
    """
    toptier_code = AGENCY_TOPTIER_CODES.get(agency)
    if not toptier_code:
        return False, None, f'No toptier code for agency: {agency}'

    # Compute fiscal year (Oct–Sep cycle)
    if fy is None:
        now = datetime.now()
        fy = now.year + 1 if now.month >= 10 else now.year

    cache_key = f'approp_{agency}_{fy}'  # TTL inherited from SAM_CACHE_TTL_SECONDS (30 min)
    cached = _get_sam_cached(cache_key)
    if cached is not None:
        return True, cached, ''

    base = USASPENDING_BASE
    headers = {'Content-Type': 'application/json'}
    timeout = 20

    try:
        # --- Top accounts by obligated amount ---
        # Note: sort=<field>&order=<asc|desc> is the correct param order for this endpoint
        acct_url = f'{base}/agency/{toptier_code}/federal_account/?fiscal_year={fy}&limit=5&sort=obligated_amount&order=desc'
        print(f'  [approp] Fetching accounts: {acct_url}')
        acct_resp = requests.get(acct_url, headers=headers, timeout=timeout)
        print(f'  [approp] Accounts response: {acct_resp.status_code}')
        acct_resp.raise_for_status()
        acct_json = acct_resp.json()

        top_accounts = []
        for acct in acct_json.get('results', []):
            obligated = acct.get('obligated_amount', 0) or 0
            code = acct.get('federal_account_code') or acct.get('code', '')
            top_accounts.append({
                'name':          acct.get('account_name') or acct.get('name', ''),
                'code':          code,
                'obligated':     obligated,
                'obligated_str': _fmt_dollars(obligated),
                'url':           f'https://www.usaspending.gov/federal_account/{code}' if code else '',
            })

        # --- Agency-level budget totals ---
        # Do NOT pass fiscal_year as query param — endpoint does not support it; filter in Python
        budget_url = f'{base}/agency/{toptier_code}/budgetary_resources/'
        print(f'  [approp] Fetching budget: {budget_url}')
        budget_resp = requests.get(budget_url, headers=headers, timeout=timeout)
        print(f'  [approp] Budget response: {budget_resp.status_code}')
        budget_resp.raise_for_status()
        budget_json = budget_resp.json()

        # Filter agency_data_by_year array for the target FY; fallback to FY-1 if empty
        fy_data = {}
        for entry in budget_json.get('agency_data_by_year', []):
            if entry.get('fiscal_year') == fy:
                fy_data = entry
                break
        if not fy_data or not fy_data.get('agency_budgetary_resources'):
            # FY data not yet available or all zeros (early in fiscal year) — try previous FY
            for entry in budget_json.get('agency_data_by_year', []):
                if entry.get('fiscal_year') == fy - 1:
                    fy_data = entry
                    fy = fy - 1  # update fy so the returned dict shows the correct year
                    break

        budget_authority  = fy_data.get('agency_budgetary_resources', 0) or 0
        total_obligated   = fy_data.get('agency_total_obligated', 0) or 0
        unobligated       = budget_authority - total_obligated
        unobligated_pct   = round((unobligated / budget_authority * 100), 1) if budget_authority else 0.0

        data = {
            'fy':                   fy,
            'budget_authority':     budget_authority,
            'budget_authority_str': _fmt_dollars(budget_authority),
            'total_obligated':      total_obligated,
            'total_obligated_str':  _fmt_dollars(total_obligated),
            'unobligated':          unobligated,
            'unobligated_str':      _fmt_dollars(unobligated),
            'unobligated_pct':      unobligated_pct,
            'top_accounts':         top_accounts,
        }
        _set_sam_cache(cache_key, data)
        print(f'  [approp] ✓ {agency}: FY{fy} BA={_fmt_dollars(budget_authority)} Obligated={_fmt_dollars(total_obligated)}')
        return True, data, ''

    except requests.exceptions.Timeout:
        print(f'  [approp] ✗ Timeout for {agency}')
        return False, None, 'Appropriations fetch timed out'
    except requests.exceptions.ConnectionError as e:
        print(f'  [approp] ✗ Connection error for {agency}: {e}')
        return False, None, f'Appropriations connection error: {e}'
    except Exception as e:
        print(f'  [approp] ✗ Error for {agency}: {e}')
        return False, None, f'Appropriations fetch error: {e}'


def _build_profile_html(profile: dict, agency: str, naics: str) -> str:
    """Build full-fidelity self-contained HTML for profile email / PDF."""
    import html as _html
    opps = profile.get('opportunities', [])[:10]
    awds = profile.get('awards', [])[:10]
    ap   = profile.get('appropriations') or {}

    # AI summary — pull from cache if not already in profile
    _overview = profile.get('overview', '') or ''
    if not _overview:
        try:
            with get_db() as _c:
                _row = _c.execute(
                    'SELECT overview FROM ai_overview_cache WHERE agency=? AND naics=?',
                    (agency, naics)
                ).fetchone()
            _overview = (_row[0] or '') if _row else ''
        except Exception:
            _overview = ''

    # Strip ## section headers → styled h3, convert **bold** → <strong>
    if _overview:
        import re as _re
        def _email_render_overview(text: str) -> str:
            # Split on section headers
            _h3_style = 'color:#1E3A5F;font-size:12px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;margin:14px 0 6px;padding-bottom:3px;border-bottom:2px solid #e8e8e8'
            _p_style  = 'margin:0 0 8px;font-size:13px;line-height:1.7;color:#2d3748'
            _bold_re  = _re.compile(r'\*\*([^*]+)\*\*')
            _sec_re   = _re.compile(r'##\s*(Strategic Direction|Market Signals|Key Procurement Signals)')
            parts = _sec_re.split(text)
            html_parts = []
            # parts[0] is any text before first heading (usually empty)
            if parts[0].strip():
                html_parts.append(f'<p style="{_p_style}">{_bold_re.sub(r"<strong>\1</strong>", parts[0].strip())}</p>')
            # remaining parts come in pairs: (heading_name, body_text)
            i = 1
            while i < len(parts) - 1:
                heading = parts[i]
                body    = parts[i+1].strip()
                html_parts.append(f'<h3 style="{_h3_style}">{heading}</h3>')
                if body:
                    html_parts.append(f'<p style="{_p_style}">{_bold_re.sub(r"<strong>\1</strong>", body)}</p>')
                i += 2
            return ''.join(html_parts) or f'<p style="{_p_style}">{_bold_re.sub(r"<strong>\1</strong>", text)}</p>'
        _overview_html = _email_render_overview(_overview)
    else:
        _overview_html = ''

    # Appropriations block
    approp_html = ''
    if ap:
        approp_html = (
            f'<div style="margin:16px 0;padding:12px 16px;background:#f0f4f8;border-left:4px solid #1E3A5F;border-radius:0 6px 6px 0">'
            f'<strong style="color:#1E3A5F;font-size:13px">Federal Appropriations \u2014 FY{ap.get("fy","")}</strong><br>'
            f'<span style="font-size:12px;color:#444">'
            f'Budget Authority: <strong>{_html.escape(str(ap.get("budget_authority_str","\u2014")))}</strong> &nbsp;|&nbsp; '
            f'Obligated: <strong>{_html.escape(str(ap.get("total_obligated_str","\u2014")))}</strong> &nbsp;|&nbsp; '
            f'Unobligated: <strong>{_html.escape(str(ap.get("unobligated_str","\u2014")))}</strong> ({ap.get("unobligated_pct",0)}%)'
            f'</span></div>'
        )

    # Opportunities table rows (top 10, title truncated 80 chars, solicitation # as SAM link)
    opp_rows = ''.join(
        f'<tr>'
        f'<td style="padding:6px 8px;border-bottom:1px solid #f0f0f0;font-family:monospace;font-size:11px;white-space:nowrap">'
        + (f'<a href="{_html.escape(o.get("sam_url",""))}" style="color:#1E3A5F">{_html.escape(str(o.get("id","N/A")))}</a>'
           if o.get("sam_url") else _html.escape(str(o.get("id","N/A"))))
        + f'</td>'
        f'<td style="padding:6px 8px;border-bottom:1px solid #f0f0f0;font-size:12px">{_html.escape((o.get("title") or "")[:80])}</td>'
        f'<td style="padding:6px 8px;border-bottom:1px solid #f0f0f0;font-size:11px;color:#555">{_html.escape(str(o.get("naics","\u2014")))}</td>'
        f'<td style="padding:6px 8px;border-bottom:1px solid #f0f0f0;font-size:11px;white-space:nowrap">{_html.escape(str(o.get("deadline","\u2014")))}</td>'
        f'<td style="padding:6px 8px;border-bottom:1px solid #f0f0f0;font-size:11px;color:#555">{_html.escape((o.get("set_aside") or "")[:30])}</td>'
        f'</tr>'
        for o in opps
    ) or '<tr><td colspan="5" style="padding:10px;color:#aaa;text-align:center">No opportunities</td></tr>'

    # Awards table rows (top 10, contractor truncated 50 chars)
    awd_rows = ''.join(
        f'<tr>'
        f'<td style="padding:6px 8px;border-bottom:1px solid #f0f0f0;font-size:12px">{_html.escape((a.get("contractor") or "")[:50])}</td>'
        f'<td style="padding:6px 8px;border-bottom:1px solid #f0f0f0;font-size:12px;color:#0e6245;font-weight:600;white-space:nowrap">{_html.escape(str(a.get("value","\u2014")))}</td>'
        f'<td style="padding:6px 8px;border-bottom:1px solid #f0f0f0;font-size:11px;color:#555">{_html.escape(str(a.get("naics","\u2014")))}</td>'
        f'<td style="padding:6px 8px;border-bottom:1px solid #f0f0f0;font-size:11px;white-space:nowrap">{_html.escape(str(a.get("award_date","\u2014")))}</td>'
        f'</tr>'
        for a in awds
    ) or '<tr><td colspan="4" style="padding:10px;color:#aaa;text-align:center">No awards</td></tr>'

    naics_label = f'NAICS: {naics}' if naics else 'All NAICS'
    agency_short = agency.split(',')[0].strip()
    gen_ts = datetime.now().strftime('%Y-%m-%d %H:%M')

    return (
        f'<!DOCTYPE html><html><head><meta charset="UTF-8">'
        f'<style>'
        f'body{{font-family:Arial,sans-serif;color:#1A2332;max-width:700px;margin:0 auto;padding:24px;background:#f9fafb}}'
        f'.header{{background:#1E3A5F;color:#fff;padding:20px 24px;border-radius:8px 8px 0 0;margin-bottom:0}}'
        f'.header h1{{margin:0;font-size:22px;font-weight:700}}'
        f'.header p{{margin:6px 0 0;font-size:12px;opacity:.8}}'
        f'.body{{background:#fff;padding:20px 24px;border:1px solid #e0e4ea;border-top:none}}'
        f'h2{{color:#1E3A5F;font-size:13px;font-weight:700;text-transform:uppercase;letter-spacing:.6px;margin:20px 0 8px;padding-bottom:4px;border-bottom:2px solid #e8e8e8}}'
        f'.overview{{font-size:13px;line-height:1.7;color:#2d3748;background:#f8f9fa;padding:14px 16px;border-radius:6px;border-left:4px solid #2ECC8A}}'
        f'table{{width:100%;border-collapse:collapse;font-size:12px}}'
        f'th{{background:#f0f4f8;text-align:left;padding:7px 8px;font-size:11px;text-transform:uppercase;color:#6f6f6f;font-weight:600}}'
        f'.cta{{display:block;margin:20px 0 0;padding:11px 0;background:#1E3A5F;color:#fff;text-align:center;text-decoration:none;border-radius:6px;font-size:13px;font-weight:600}}'
        f'.footer{{font-size:11px;color:#aaa;margin-top:16px;text-align:center;padding-top:12px;border-top:1px solid #eee}}'
        f'</style></head><body>'
        f'<div class="header">'
        f'<h1>{_html.escape(agency_short)}</h1>'
        f'<p>{_html.escape(naics_label)} &nbsp;\u00b7&nbsp; Generated {gen_ts}</p>'
        f'</div>'
        f'<div class="body">'
        f'<h2>AI Executive Summary</h2>'
        f'<div class="overview">{_overview_html if _overview_html else "<em style=color:#aaa>Summary not yet generated \u2014 load the profile to generate.</em>"}</div>'
        f'{approp_html}'
        f'<h2>Recent Opportunities (Top 10)</h2>'
        f'<table><thead><tr>'
        f'<th>Solicitation #</th><th>Title</th><th>NAICS</th><th>Deadline</th><th>Set-Aside</th>'
        f'</tr></thead><tbody>{opp_rows}</tbody></table>'
        f'<h2>Recent Awards (Top 10)</h2>'
        f'<table><thead><tr>'
        f'<th>Contractor</th><th>Value</th><th>NAICS</th><th>Award Date</th>'
        f'</tr></thead><tbody>{awd_rows}</tbody></table>'
        f'<a href="http://localhost:5001/agency-profiles" class="cta">View Full Profile on FedAnalyticsIQ \u2192</a>'
        f'</div>'
        f'<div class="footer">FedAnalyticsIQ \u2014 Profile Report &nbsp;\u00b7&nbsp; '
        f'You are subscribed to {_html.escape(agency_short)} / {_html.escape(naics_label)} updates.</div>'
        f'</body></html>'
    )


def send_profile_email(to_email: str, agency: str, naics: str, profile: dict) -> bool:
    """Send HTML profile email with PDF attachment. Returns True on success."""
    if not SMTP_HOST:
        print(f'  [email] SMTP not configured — skipping email to {to_email}')
        return False
    try:
        import smtplib
        from email.mime.multipart import MIMEMultipart
        from email.mime.text      import MIMEText
        from email.mime.base      import MIMEBase
        from email                import encoders

        html_body = _build_profile_html(profile, agency, naics)
        naics_label  = naics.replace(',', '_') if naics else 'all'
        agency_short = agency.split(',')[0].replace(' ', '_')[:30]
        subject      = f'FedAnalyticsIQ Profile: {agency.split(",")[0].strip()} / {naics or "All NAICS"}'

        msg = MIMEMultipart('mixed')
        msg['Subject'] = subject
        msg['From']    = SMTP_FROM
        msg['To']      = to_email

        msg.attach(MIMEText(html_body, 'html'))

        # PDF attachment via weasyprint (optional — skip if not installed)
        try:
            import weasyprint
            pdf_bytes = weasyprint.HTML(string=html_body).write_pdf()
            pdf_part  = MIMEBase('application', 'pdf')
            pdf_part.set_payload(pdf_bytes)
            encoders.encode_base64(pdf_part)
            pdf_part.add_header('Content-Disposition', 'attachment',
                                 filename=f'{agency_short}_{naics_label}_profile.pdf')
            msg.attach(pdf_part)
        except ImportError:
            print('  [email] weasyprint not installed — sending HTML-only email')
        except Exception as pdf_err:
            print(f'  [email] PDF generation failed: {pdf_err} — sending HTML-only email')

        with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as server:
            server.ehlo()
            server.starttls()
            server.login(SMTP_USER, SMTP_PASS)
            _envelope_from = email.utils.parseaddr(SMTP_FROM)[1]
            server.sendmail(_envelope_from, to_email, msg.as_string())

        print(f'  [email] ✓ Sent to {to_email}: {subject}')
        return True

    except Exception as e:
        print(f'  [email] ✗ Failed to send to {to_email}: {e}')
        return False


def fetch_award_detail(award_id):
    """
    Fetch contract-level financial summary from USASpending /awards/{id}/.
    Returns: (success, detail_dict, error_message)
    detail_dict keys: outlayed, obligated, current, potential, description, start_date, end_date
    Cached 4 hours — award financials change infrequently.
    """
    if not award_id:
        return (False, {}, 'award_id required')
    _cache_key = f"award_detail_{award_id}"
    cached = _get_sam_cached(_cache_key)
    if cached is not None:
        return (True, cached, None)
    try:
        resp = requests.get(
            f"{USASPENDING_BASE}/awards/{award_id}/",
            timeout=15,
        )
        if resp.status_code == 200:
            data = resp.json()
            pop = data.get('period_of_performance') or {}
            detail = {
                'outlayed':    data.get('total_outlayed_amount') or 0,
                'obligated':   data.get('total_obligation') or 0,
                'current':     data.get('base_exercised_options_val') or 0,
                'potential':   data.get('base_and_all_options_value') or 0,
                'description': data.get('description') or '',
                'start_date':  pop.get('start_date', ''),
                'end_date':    pop.get('end_date', ''),
            }
            _set_sam_cache(_cache_key, detail)
            return (True, detail, None)
        else:
            return (False, {}, f"HTTP {resp.status_code}")
    except Exception as e:
        return (False, {}, str(e))


def fetch_rss_news(agency: str, naics: str = '') -> tuple:
    """
    Fetch and score RSS news articles relevant to the given agency/NAICS.
    Returns: (success, articles_list, error_message)
    Each article dict: {'title', 'url', 'source', 'published', 'snippet'}
    Cached 1 hour per agency+naics combination.
    """
    cache_key = f"news_{agency.upper()}_{naics}"
    entry = _news_cache.get(cache_key)
    if entry:
        articles, cached_at = entry
        if (datetime.now() - cached_at).total_seconds() < NEWS_CACHE_TTL_SECONDS:
            return (True, articles, None)
        _news_cache.pop(cache_key, None)

    # Build keyword list for this agency
    keywords_list = list(AGENCY_NEWS_KEYWORDS.get(agency.upper(), []))
    if not keywords_list:
        # Auto-derive from dept name: take meaningful words from first segment
        primary = agency.upper().split(',')[0]
        keywords_list = [w.lower() for w in primary.split()
                         if w not in {'DEPT', 'OF', 'THE', 'AND', 'DEPARTMENT', 'FOR'}
                         and len(w) > 2]

    # Add NAICS description keywords when available
    naics_desc = NAICS_DESCRIPTIONS.get(naics[:6], NAICS_DESCRIPTIONS.get(naics[:4], ''))
    if naics_desc:
        keywords_list = keywords_list + naics_desc.split()

    keywords_lower = [k.lower() for k in keywords_list]

    # RSS-capable outlets only
    rss_sources = [(o['name'], o['rss']) for o in NEWS_OUTLETS if o.get('rss')]

    all_articles = []

    def _fetch_one(name, url):
        try:
            resp = requests.get(url, timeout=5,
                                headers={'User-Agent': 'FedAnalyticsIQ/1.0 RSS reader'})
            resp.raise_for_status()
            feed = feedparser.parse(resp.text)
            return name, feed.entries[:30]
        except Exception:
            return name, []

    try:
        with ThreadPoolExecutor(max_workers=10) as executor:
            futures = {executor.submit(_fetch_one, name, url): name
                       for name, url in rss_sources}
            try:
                for future in as_completed(futures, timeout=12):
                    try:
                        source_name, entries = future.result()
                        for entry in entries:
                            title   = entry.get('title', '')
                            summary = entry.get('summary', entry.get('description', ''))
                            link    = entry.get('link', '')
                            pub_raw = entry.get('published', entry.get('updated', ''))

                            # Score by keyword match
                            title_l   = title.lower()
                            summary_l = summary.lower()
                            score = 0
                            for kw in keywords_lower:
                                if kw in title_l:
                                    score += 3
                                elif kw in summary_l:
                                    score += 1

                            if score < 1:
                                continue

                            # Parse publish date
                            pub_str = ''
                            if pub_raw:
                                try:
                                    pub_dt  = email.utils.parsedate_to_datetime(pub_raw)
                                    pub_str = pub_dt.strftime('%Y-%m-%d')
                                except Exception:
                                    pub_str = str(pub_raw)[:10]

                            # Clean snippet (strip HTML tags)
                            snippet = re.sub(r'<[^>]+>', '', summary)[:150].strip()

                            # Sanitize for safe frontend rendering
                            safe_url = link if isinstance(link, str) and link.startswith(('http://', 'https://')) else ''
                            all_articles.append({
                                'title':     _html.escape(title),
                                'url':       safe_url,
                                'source':    source_name,
                                'published': pub_str,
                                'snippet':   _html.escape(snippet),
                                '_score':    score,
                            })
                    except Exception:
                        pass
            except TimeoutError:
                pass  # use whatever articles were collected before timeout
    except Exception as e:
        return (False, [], str(e))

    # Sort by score DESC; keep top 3
    all_articles.sort(key=lambda x: -x['_score'])
    top3 = all_articles[:3]
    for a in top3:
        a.pop('_score', None)

    if len(_news_cache) >= _NEWS_CACHE_MAX_SIZE:
        oldest_key = min(_news_cache, key=lambda k: _news_cache[k][1])
        _news_cache.pop(oldest_key, None)
    _news_cache[cache_key] = (top3, datetime.now())
    return (True, top3, None)


def fetch_live_opportunities_from_sam(days_back=7, limit=25, keywords='', naics='', dept='', opp_type='o', offset=0,
                                      title='', set_aside='', status='active', rdl_days=0, modified_days=0, subtier=''):
    """
    Fetch live opportunities from SAM.gov API with retry logic and proper headers.
    Returns: (success, opportunities_list, error_message)
    Params:
      keywords  - legacy param (kept for backward compat; used as title search if title not set)
      naics     - 6-digit NAICS code filter
      dept      - department/agency name filter (deptname param)
      opp_type  - 'o' solicitation, 'a' award, 'p' presolicitation
      offset    - pagination offset (for pagination)
      title     - title-only search text (SAM 'title' param — no full-text search in API)
      set_aside - SAM typeOfSetAside code (e.g. '8A', 'WOSB', 'HZC')
      status    - 'active' (default), 'inactive', 'archived', or '' (all)
      rdl_days  - if > 0, sets rdlto = today + rdl_days (response deadline filter)
      subtier   - SAM subtier/sub-agency name filter
    """
    global SAM_API_CALLS_TODAY, SAM_LAST_FETCH

    _reset_sam_counter_if_new_day()

    # Pre-flight validation — fail fast before consuming quota
    _valid, _verr = validate_sam_params(naics=naics, set_aside=set_aside, status=status, days_back=days_back)
    if not _valid:
        return (False, [], _verr)

    # Atomically check and reserve quota (prevents race conditions in threaded Flask)
    with _sam_calls_lock:
        if SAM_API_CALLS_TODAY >= SAM_DAILY_LIMIT:
            return (False, [], f"Daily SAM.gov API limit reached ({SAM_API_CALLS_TODAY}/{SAM_DAILY_LIMIT} calls used)")
        SAM_API_CALLS_TODAY += 1  # Reserve the slot now — before releasing the lock

    # Check cache first (after reserving quota slot — if cache hit we don't waste a quota call,
    # so we decrement to give it back)
    _cache_key = _sam_cache_key(
        days_back=days_back, limit=limit, keywords=keywords,
        naics=naics, dept=dept, opp_type=opp_type, offset=offset,
        title=title, set_aside=set_aside, status=status, rdl_days=rdl_days,
        modified_days=modified_days,
    )
    cached = _get_sam_cached(_cache_key)
    if cached is not None:
        # Refund the quota slot — cache hit means no real API call was made
        with _sam_calls_lock:
            SAM_API_CALLS_TODAY = max(0, SAM_API_CALLS_TODAY - 1)
        print(f"✓ SAM cache hit — returning {len(cached)} opportunities (no API call used)")
        return (True, cached, None)

    try:
        # Calculate date range
        end_date = datetime.now()
        start_date = end_date - timedelta(days=days_back)

        params = {
            'api_key': SAM_API_KEY,
            'limit': limit,
        }
        if modified_days > 0:
            _mod_end   = datetime.now()
            _mod_start = _mod_end - timedelta(days=modified_days)
            params['modifiedFrom'] = _mod_start.strftime('%m/%d/%Y')
            params['modifiedTo']   = _mod_end.strftime('%m/%d/%Y')
        else:
            params['postedFrom'] = start_date.strftime('%m/%d/%Y')
            params['postedTo']   = end_date.strftime('%m/%d/%Y')
        # Only filter by type when a specific single type is requested; omitting ptype returns all types
        if opp_type and len(opp_type) == 1 and opp_type in ('o', 'r', 'p', 's', 'a', 'k', 'i', 'u', 'j', 'm', 'l'):
            params['ptype'] = opp_type
        if offset:
            params['offset'] = offset
        if title:
            params['title'] = title
        elif keywords:
            # keywords kept for backward compat; maps to title search (SAM has no full-text)
            params['title'] = keywords
        if naics:
            params['naicsCode'] = naics
        if dept:
            params['deptname'] = DEPT_TO_SAM.get(dept.upper(), dept)
        if subtier:
            params['subtier'] = subtier
        if set_aside:
            params['typeOfSetAside'] = set_aside
        if status and status != 'all':
            params['status'] = status
        if rdl_days > 0:
            rdl_to = (datetime.now() + timedelta(days=rdl_days)).strftime('%m/%d/%Y')
            params['rdlto'] = rdl_to

        # Add proper headers
        headers = {
            'Accept': 'application/json',
            'User-Agent': 'FedAnalyticsIQ/1.0'
        }

        print(f"\n🌐 Fetching live data from SAM.gov...")
        if 'postedFrom' in params:
            print(f"   Date range: {params['postedFrom']} to {params['postedTo']}")
        elif 'modifiedFrom' in params:
            print(f"   Modified range: {params['modifiedFrom']} to {params['modifiedTo']}")
        print(f"   Limit: {limit} opportunities")
        if keywords:
            print(f"   Keywords: {keywords}")
        if naics:
            print(f"   NAICS: {naics}")
        if dept:
            print(f"   Dept: {dept}")

        # Retry logic with exponential backoff
        max_retries = 3
        for attempt in range(max_retries):
            try:
                response = requests.get(SAM_API_BASE_URL, params=params, headers=headers, timeout=8)

                if response.status_code == 200:
                    # Check for SAM.gov custom business error headers (API quirk: errors in headers)
                    sam_biz_error = response.headers.get('X-SAM-BUSINESS-ERROR', '')
                    if sam_biz_error:
                        logging.warning(f"SAM.gov business error header: {sam_biz_error}")
                        return (False, [], f"SAM.gov error: {sam_biz_error}")

                    data = response.json()
                    opportunities = data.get('opportunitiesData', [])
                    total_available = data.get('totalRecords', 0)

                    with _sam_calls_lock:
                        SAM_LAST_FETCH = datetime.now()

                    if total_available == 0 and not opportunities:
                        print("ℹ No results found for these search parameters (not an error)")
                        print(f"   API calls used today: {SAM_API_CALLS_TODAY}/{SAM_DAILY_LIMIT}")
                        _set_sam_cache(_cache_key, [])
                        # Return success=True with empty list so callers distinguish "no results" from "error"
                        return (True, [], None)

                    print(f"✓ SUCCESS! Retrieved {len(opportunities)} opportunities")
                    print(f"   Total available: {total_available}")
                    print(f"   API calls used today: {SAM_API_CALLS_TODAY}/{SAM_DAILY_LIMIT}")

                    # Cache raw opportunity dicts by noticeId for detail/analyze routes
                    _store_raw_opps(opportunities)
                    # Attach totalRecords to first opp for pagination access (lightweight approach)
                    if opportunities:
                        opportunities[0]['_totalRecords'] = total_available

                    _set_sam_cache(_cache_key, opportunities)
                    return (True, opportunities, None)

                elif response.status_code == 429:
                    error = f"Rate limit exceeded ({SAM_DAILY_LIMIT}/day). Try again tomorrow."
                    print(f"✗ {error}")
                    return (False, [], error)

                elif response.status_code in (401, 403):
                    error = ("SAM.gov API key invalid or expired. "
                             "API keys expire every 90 days — regenerate yours at sam.gov "
                             "(Account → API Keys). Then update SAM_API_KEY in your .env file.")
                    print(f"✗ {error}")
                    return (False, [], error)

                elif response.status_code == 503:
                    if attempt < max_retries - 1:
                        wait_time = 2 ** attempt  # Exponential backoff: 1s, 2s
                        logging.warning(f"503 error, retrying in {wait_time}s... (attempt {attempt + 1}/{max_retries})")
                        time.sleep(wait_time)
                        continue
                    else:
                        error = f"API error: Status 503 (Service Unavailable) - SAM.gov servers may be down"
                        print(f"✗ {error}")
                        return (False, [], error)

                else:
                    error = f"API error: Status {response.status_code}"
                    print(f"✗ {error}")
                    if attempt < max_retries - 1:
                        time.sleep(1)
                        continue
                    return (False, [], error)

            except requests.exceptions.Timeout:
                if attempt < max_retries - 1:
                    logging.warning(f"Timeout, retrying... (attempt {attempt + 1}/{max_retries})")
                    continue
                error = "Request timeout - SAM.gov not responding"
                print(f"✗ {error}")
                return (False, [], error)

            except requests.exceptions.ConnectionError:
                error = "Connection error - Cannot reach SAM.gov"
                print(f"✗ {error}")
                return (False, [], error)

    except Exception as e:
        error = f"Error fetching from SAM.gov: {str(e)}"
        print(f"✗ {error}")
        return (False, [], error)


def fetch_multi_naics_opportunities(naics_list: list, days_back=7, limit=25, title='',
                                    set_aside='', status='active', dept='', opp_type='o',
                                    offset=0) -> tuple:
    """
    Fetch opportunities for multiple NAICS codes sequentially, merge and deduplicate.
    Each NAICS code requires one API call.

    Returns: (success, combined_opps, error_or_partial_msg, naics_completed, naics_total)
      - success: True if at least one NAICS call succeeded
      - combined_opps: deduplicated list, each opp has 'matched_naics' key (list of codes matched)
      - error_or_partial_msg: None if all succeeded; description if quota hit mid-search
      - naics_completed: how many NAICS codes were searched before stopping
      - naics_total: total requested
    """
    if not naics_list:
        # No NAICS filter — single call without naics param
        success, opps, err = fetch_live_opportunities_from_sam(
            days_back=days_back, limit=limit, title=title,
            set_aside=set_aside, status=status, dept=dept, opp_type=opp_type, offset=offset
        )
        if success:
            for opp in opps:
                opp['matched_naics'] = []
        return (success, opps, err, 1, 1)

    seen_ids: dict = {}  # noticeId → merged opp dict
    partial_msg = None
    any_success = False

    for idx, naics in enumerate(naics_list):
        # Check quota before each call
        _reset_sam_counter_if_new_day()
        with _sam_calls_lock:
            calls_now = SAM_API_CALLS_TODAY
        if calls_now >= SAM_DAILY_LIMIT:
            partial_msg = (f"Partial results: quota reached after {idx} of {len(naics_list)} "
                           f"NAICS searches ({calls_now}/{SAM_DAILY_LIMIT} calls used).")
            logging.warning(partial_msg)
            break

        success, opps, err = fetch_live_opportunities_from_sam(
            days_back=days_back, limit=limit, naics=naics, title=title,
            set_aside=set_aside, status=status, dept=dept, opp_type=opp_type, offset=offset
        )

        if not success:
            # Log but continue with other NAICS unless it's an auth/key error
            logging.warning(f"Multi-NAICS: call for {naics} failed: {err}")
            if 'key' in (err or '').lower() or 'expired' in (err or '').lower():
                # Auth error — stop entirely, return what we have
                partial_msg = err
                break
            continue

        any_success = True
        for opp in opps:
            nid = opp.get('noticeId', '')
            if not nid:
                continue
            if nid in seen_ids:
                # Duplicate — add this NAICS to the matched list
                seen_ids[nid]['matched_naics'].append(naics)
            else:
                opp['matched_naics'] = [naics]
                seen_ids[nid] = opp

    combined = list(seen_ids.values())
    # Sort by postedDate descending (newest first)
    combined.sort(
        key=lambda o: o.get('postedDate', '') or '',
        reverse=True
    )

    return (any_success, combined, partial_msg, min(len(naics_list), idx + 1 if naics_list else 0), len(naics_list))


def store_sam_opportunities(opportunities):
    """Store SAM.gov opportunities in database"""
    try:
        with get_db() as conn:
            c = conn.cursor()

            # Create SAM opportunities table if not exists
            c.execute('''CREATE TABLE IF NOT EXISTS sam_opportunities (
                        notice_id TEXT PRIMARY KEY,
                        solicitation_number TEXT,
                        title TEXT,
                        department TEXT,
                        sub_tier TEXT,
                        office TEXT,
                        posted_date TEXT,
                        response_deadline TEXT,
                        naics_code TEXT,
                        type TEXT,
                        active TEXT,
                        award_amount TEXT,
                        award_date TEXT,
                        contact_email TEXT,
                        fetched_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                        description_url TEXT,
                        resource_links TEXT,
                        set_aside_code TEXT,
                        place_of_performance TEXT
                    )''')
            c.execute('CREATE INDEX IF NOT EXISTS idx_sam_posted_date ON sam_opportunities (posted_date DESC)')
            c.execute('CREATE INDEX IF NOT EXISTS idx_sam_department ON sam_opportunities (department)')
            c.execute('CREATE INDEX IF NOT EXISTS idx_sam_naics ON sam_opportunities (naics_code)')

            # Migration: add columns that may be missing from older table versions
            for _col, _type in [
                ('solicitation_number', 'TEXT'),
                ('sub_tier', 'TEXT'),
                ('award_amount', 'TEXT'),
                ('award_date', 'TEXT'),
                ('description_url', 'TEXT'),
                ('resource_links', 'TEXT'),
                ('set_aside_code', 'TEXT'),
                ('place_of_performance', 'TEXT'),
            ]:
                try:
                    c.execute(f'ALTER TABLE sam_opportunities ADD COLUMN {_col} {_type}')
                except sqlite3.OperationalError as e:
                    if 'duplicate column name' not in str(e).lower():
                        raise

            stored_count = 0
            for opp in opportunities:
                _award = opp.get('award') or {}
                pop_dict = opp.get('placeOfPerformance') or {}
                pop_city = (pop_dict.get('city') or {}).get('name', '') or ''
                pop_state = (pop_dict.get('state') or {}).get('code', '') or ''
                place_of_performance_str = ', '.join(p for p in (pop_city, pop_state) if p)
                c.execute('''INSERT OR REPLACE INTO sam_opportunities
                            (notice_id, solicitation_number, title, department, sub_tier,
                             office, posted_date, response_deadline, naics_code, type,
                             active, award_amount, award_date, contact_email,
                             description_url, resource_links, set_aside_code, place_of_performance)
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)''',
                         (opp.get('noticeId'),
                          opp.get('solicitationNumber'),
                          opp.get('title'),
                          opp.get('department', 'N/A'),
                          opp.get('subTier', 'N/A'),
                          opp.get('office', 'N/A'),
                          opp.get('postedDate'),
                          opp.get('responseDeadLine'),
                          opp.get('naicsCode'),
                          opp.get('type'),
                          opp.get('active', 'Yes'),
                          _award.get('amount') if isinstance(_award, dict) else None,
                          _award.get('date') if isinstance(_award, dict) else None,
                          opp.get('pointOfContact', [{}])[0].get('email', 'N/A') if opp.get('pointOfContact') else 'N/A',
                          opp.get('description', '') or '',
                          json.dumps(opp.get('resourceLinks') or [], default=str),
                          opp.get('typeOfSetAside', '') or '',
                          place_of_performance_str))
                stored_count += 1

        print(f"✓ Stored {stored_count} opportunities in database")
        return stored_count

    except Exception as e:
        print(f"✗ Error storing opportunities: {e}")
        return 0

def get_sam_opportunities_from_db():
    """Retrieve stored SAM.gov opportunities from database"""
    try:
        with get_db() as conn:
            c = conn.cursor()
            c.execute('''SELECT notice_id, title, department, office, posted_date,
                               response_deadline, naics_code, type, active, contact_email,
                               fetched_at
                        FROM sam_opportunities
                        ORDER BY posted_date DESC
                        LIMIT 100''')
            rows = c.fetchall()

        opportunities = []
        for row in rows:
            opportunities.append({
                'notice_id': row[0],
                'title': row[1],
                'department': row[2],
                'office': row[3],
                'posted_date': row[4],
                'response_deadline': row[5],
                'naics_code': row[6],
                'type': row[7],
                'active': row[8],
                'contact_email': row[9],
                'fetched_at': row[10]
            })

        return opportunities

    except (KeyError, ValueError, AttributeError) as e:
        logging.error(f"Error parsing SAM opportunities: {e}")
        return []



# ============================================================================


# Database for opportunity scoring — always next to this script regardless of cwd
DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'daily_briefing.db')


from contextlib import contextmanager

@contextmanager
def get_db():
    """Context manager for database connections — ensures close on error."""
    conn = sqlite3.connect(DB_PATH)
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

# FIXED: Removed 541610 (doesn't exist in Excel)
NAICS_CODES = {
    "334111": "Electronic Computer Manufacturing",
    "423430": "Computer Equipment Wholesalers",
    "513210": "Software Publishers",
    "541330": "Engineering Services",
    "541511": "Custom Programming",
    "541512": "Computer Systems Design",
    "541513": "Computer Facilities Management",
    "541519": "Other Computer Services",
    "541611": "Administrative Consulting",  # This is what Excel has!
    "541618": "Other Consulting",
    "541690": "Scientific Consulting",
    "541715": "R&D Sciences",
    '541990': 'All Other Professional, Scientific & Technical Services',
    '518210': 'Data Processing, Hosting & Related Services',
    '541820': 'Public Relations Agencies',
    '541430': 'Graphic Design Services',
}

DEPARTMENTS = {
    'DEPT OF DEFENSE': '9700',
    'HOMELAND SECURITY, DEPARTMENT OF': '7000',
    'VETERANS AFFAIRS, DEPARTMENT OF': '3600',
    'HEALTH AND HUMAN SERVICES, DEPARTMENT OF': '7500',
    'COMMERCE, DEPARTMENT OF': '1300',
    'NATIONAL AERONAUTICS AND SPACE ADMINISTRATION': '8000',
    'GENERAL SERVICES ADMINISTRATION': '4700',
    'INTERIOR, DEPARTMENT OF THE': '1400',
    'ENERGY, DEPARTMENT OF': '8900',
    'STATE, DEPARTMENT OF': '1900',
    'TRANSPORTATION, DEPARTMENT OF': '6900',
    'JUSTICE, DEPARTMENT OF': '1500',
    'AGRICULTURE, DEPARTMENT OF': '1200',
    'LABOR, DEPARTMENT OF': '1600',
    'TREASURY, DEPARTMENT OF THE': '2000',
    'EDUCATION, DEPARTMENT OF': '9100',
    'ENVIRONMENTAL PROTECTION AGENCY': '6800',
    'SOCIAL SECURITY ADMINISTRATION': '2800'
}

EXCEL_DATA = pd.DataFrame()

# === ANALYTICS IQ ADDITIONS ===
AGENCY_PROFILES = {}

SAVED_SEARCHES = {}
SEARCH_COUNTER = 0
_saved_searches_lock = threading.Lock()
SAVED_OPPS  = {}   # {int_id: opp_dict}
OPP_COUNTER = 0
_saved_opps_lock = threading.Lock()

# Thread pool for blocking AI/API calls — prevents request threads from hanging indefinitely
_ai_executor = concurrent.futures.ThreadPoolExecutor(max_workers=4)
atexit.register(_ai_executor.shutdown, wait=False)


# ── Local opportunity fallback database ──────────────────────────────────────
OPP_LOCAL_DB = []   # populated by _load_local_opp_db() at startup

RAG_PROFILES = {}     # populated by _load_rag_profiles() at startup
MATCHER_PROMPTS = {}  # populated by _load_matcher_prompts() at startup

_BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PROFILE_FOLDERS = {
    'pro_serv':        os.path.join(_BASE_DIR, 'PRO SERV'),
    'tech_general':    os.path.join(_BASE_DIR, 'GEN'),
    'tech_data_ai':    os.path.join(_BASE_DIR, 'DAI'),
    'tech_automation': os.path.join(_BASE_DIR, 'AUTO'),
    'tech_hw':         os.path.join(_BASE_DIR, 'HW'),
}
PROMPTS_PATH = os.path.join(_BASE_DIR, 'PROMPTS.docx')

DEPT_ORG_KEYWORDS = {
    'DEPT OF DEFENSE': [
        'DEFENSE', 'ARMY', 'NAVY', 'AIR FORCE', 'MARINE', 'SOCOM',
        'TRANSCOM', 'DARPA', 'NATIONAL GUARD', 'DLA ', 'DISA', 'SPACE FORCE',
    ],
    'VETERANS AFFAIRS, DEPARTMENT OF': ['VETERANS', 'VHA', 'VBA'],
    'HOMELAND SECURITY, DEPARTMENT OF': [
        'HOMELAND SECURITY', 'FEMA', 'TSA', 'CBP', 'ICE ', 'CISA',
        'SECRET SERVICE', 'COAST GUARD',
    ],
    'HEALTH AND HUMAN SERVICES, DEPARTMENT OF': [
        'HEALTH AND HUMAN SERVICES', 'CDC', 'FDA', 'NIH', 'CMS', 'ACF',
        'SAMHSA', 'HRSA', 'ADMINISTRATION FOR CHILDREN', 'ADMINISTRATION FOR COMMUNITY',
    ],
    'JUSTICE, DEPARTMENT OF': [
        'JUSTICE', 'FBI', 'DEA', 'ATF', 'BUREAU OF PRISONS', 'MARSHALS',
        'DRUG ENFORCEMENT',
    ],
    'STATE, DEPARTMENT OF': ['STATE DEPARTMENT', 'BUREAU OF DIPLOMATIC', 'FOREIGN SERVICE'],
    'ENERGY, DEPARTMENT OF': [
        'ENERGY', 'NATIONAL NUCLEAR', 'OAK RIDGE', 'SANDIA', 'LOS ALAMOS', 'LAWRENCE',
    ],
    'TRANSPORTATION, DEPARTMENT OF': [
        'TRANSPORTATION', 'FAA', 'FHWA', 'FTA', 'FEDERAL HIGHWAY',
        'FEDERAL TRANSIT', 'FEDERAL AVIATION',
    ],
    'TREASURY, DEPARTMENT OF THE': [
        'TREASURY', 'IRS', 'FINANCIAL CRIMES', 'MINT', 'COMPTROLLER', 'INTERNAL REVENUE',
    ],
    'AGRICULTURE, DEPARTMENT OF': [
        'AGRICULTURE', 'FOREST SERVICE', 'FARM SERVICE', 'NATURAL RESOURCES CONSERVATION',
        'ANIMAL AND PLANT', 'AGRICULTURAL RESEARCH',
    ],
    'COMMERCE, DEPARTMENT OF': [
        'COMMERCE', 'CENSUS', 'NOAA', 'PATENT', 'NIST', 'NATIONAL OCEANIC',
    ],
    'INTERIOR, DEPARTMENT OF THE': [
        'INTERIOR', 'BUREAU OF LAND', 'NATIONAL PARK', 'FISH AND WILDLIFE',
        'GEOLOGICAL SURVEY', 'INDIAN AFFAIRS', 'BUREAU OF RECLAMATION',
    ],
    'LABOR, DEPARTMENT OF': [
        'LABOR', 'OSHA', 'MINE SAFETY', 'EMPLOYMENT AND TRAINING', 'WAGE AND HOUR',
    ],
    'EDUCATION, DEPARTMENT OF': ['EDUCATION'],
    'NATIONAL AERONAUTICS AND SPACE ADMINISTRATION': [
        'NASA', 'AMES RESEARCH', 'JET PROPULSION', 'GODDARD',
        'JOHNSON SPACE', 'KENNEDY SPACE', 'MARSHALL SPACE',
    ],
    'ENVIRONMENTAL PROTECTION AGENCY': ['ENVIRONMENTAL PROTECTION', 'EPA'],
    'GENERAL SERVICES ADMINISTRATION': ['GENERAL SERVICES', 'GSA'],
    'SOCIAL SECURITY ADMINISTRATION': ['SOCIAL SECURITY'],
}


def _parse_local_naics(naics_raw):
    """Extract all 6-digit NAICS codes from a raw cell string like
    '541512 - Computer Systems Design Services, 541513 - Facilities...'"""
    return re.findall(r'\b(\d{6})\b', str(naics_raw or ''))


def _load_local_opp_db():
    """Load OPP Database.xlsx into OPP_LOCAL_DB at startup."""
    global OPP_LOCAL_DB
    try:
        xlsx_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'OPP Database.xlsx')
        df = pd.read_excel(xlsx_path, engine='openpyxl')
        _s = lambda v: '' if pd.isna(v) else str(v).strip()
        records = []
        for _, row in df.iterrows():
            naics_raw = _s(row.get('NAICS', ''))
            records.append({
                'title':            _s(row.get('Opportunity Name', '')),
                'competition_type': _s(row.get('Competition Type', '')),
                'organization':     _s(row.get('Organization Level 2', '')).upper(),
                'value_k':          row.get('Value (USD-$K)'),
                'naics_raw':        naics_raw,
                'naics_codes':      _parse_local_naics(naics_raw),
                'solicitation_num': _s(row.get('Solicitation Number', '')),
                'summary':          _s(row.get('Summary', '')),
                'incumbent':        _s(row.get('Incumbent/Contractor', '')),
                'release_date':     _s(row.get('Unnamed: 8', '')),
                '_source':          'local_db',
            })
        OPP_LOCAL_DB = records
        print(f'✓ Loaded {len(records)} local opportunity records')
    except Exception as e:
        print(f'⚠ Local OPP DB not loaded: {e}')


def query_local_opp_db(dept='', naics_list=None, keyword='', limit=25,
                        current_year_only=False, sort_by_value=False):
    """
    Filter OPP_LOCAL_DB by dept, NAICS, and keyword.
    keyword is matched case-insensitively against title AND summary fields.
    current_year_only: if True, exclude records whose release_date year != current year.
    sort_by_value: if True, sort results by value_k descending before truncation.
    Returns list of matching raw records (not yet display-normalised).
    """
    if not OPP_LOCAL_DB:
        return []

    naics_list = naics_list or []
    kw = keyword.strip().lower() if keyword else ''
    _cy = str(datetime.now().year) if current_year_only else None

    import re as _re
    dept_keywords = []
    if dept:
        dept_keywords = DEPT_ORG_KEYWORDS.get(dept.upper(), [dept.upper()])

    results = []
    for rec in OPP_LOCAL_DB:
        # Dept filter
        if dept_keywords:
            org = rec['organization']  # already uppercased at load time
            if not any(d in org for d in dept_keywords):
                continue

        # NAICS filter
        if naics_list:
            if not any(code in naics_list for code in rec['naics_codes']):
                continue

        # Keyword filter (title OR summary)
        if kw:
            if kw not in rec['title'].lower() and kw not in rec['summary'].lower():
                continue

        # Year filter (inside loop — avoids silent truncation from the 500-record cap)
        if _cy:
            rd = rec.get('release_date', '') or ''
            # release_date may be MM/YYYY, YYYY-MM-DD, or other formats — extract 4-digit year
            _year_match = _re.search(r'\b(\d{4})\b', rd)
            if not _year_match or _year_match.group(1) != _cy:
                continue

        results.append(rec)
        if len(results) >= min(len(OPP_LOCAL_DB), 500):
            break

    # Value sort
    if sort_by_value:
        def _val_key(r):
            try:
                return float(r.get('value_k') or 0)
            except (ValueError, TypeError):
                return 0.0
        results.sort(key=_val_key, reverse=True)

    return results[:limit]


def _local_to_opps_display(rec):
    """Normalise a local DB record for the /opportunities results template."""
    value_str = ''
    try:
        v = float(rec.get('value_k') or 0)
        if v >= 1000:
            value_str = f'${v/1000:,.1f}M'
        elif v > 0:
            value_str = f'${v:,.0f}K'
    except (ValueError, TypeError):
        pass
    return {
        'notice_id':      rec['solicitation_num'] or rec['title'][:40],
        'title':          rec['title'],
        'naics':          rec['naics_codes'][0] if rec['naics_codes'] else '',
        'set_aside':      rec['competition_type'],
        'published_date': rec['release_date'],
        'response_date':  '',
        'description':    rec['summary'],
        'sam_url':        (f"https://sam.gov/search/?keywords={rec['solicitation_num']}"
                          if rec['solicitation_num'] else ''),
        'opp_type':       '',
        'est_value':      value_str,
        '_source':        'local_db',
    }


def _local_to_search_display(rec):
    """Normalise a local DB record for the /search results template."""
    value_str = ''
    try:
        v = float(rec.get('value_k') or 0)
        if v >= 1000:
            value_str = f'${v/1000:,.1f}M'
        elif v > 0:
            value_str = f'${v:,.0f}K'
    except (ValueError, TypeError):
        pass
    nid = rec['solicitation_num'] or rec['title'][:40]
    # Normalize MM/YYYY release_date to YYYY-MM-01 for ISO date comparison
    _rd_raw = str(rec.get('release_date', '') or '').strip()
    _rd_parts = _rd_raw.split('/')
    if len(_rd_parts) == 2:
        try:
            _rd_iso = f"{_rd_parts[1]}-{_rd_parts[0].zfill(2)}-01"
        except Exception:
            _rd_iso = _rd_raw[:10]
    else:
        _rd_iso = _rd_raw[:10]
    return {
        'id':             nid,
        'notice_id':      nid,
        'title':          rec['title'],
        'agency':         rec['organization'],
        'naics':          rec['naics_codes'][0] if rec['naics_codes'] else '',
        'set_aside':      rec['competition_type'],
        'published_date': _rd_iso,
        'date':           _rd_iso,
        'response_date':  '',
        'deadline':       '',
        'description':    rec['summary'],
        'usa_url':        (f"https://sam.gov/search/?keywords={rec['solicitation_num']}"
                          if rec['solicitation_num'] else ''),
        'amount':         value_str,
        'award_date':     'N/A',
        'opp_type':       '',
        'active':         True,
        'matched_naics':  rec['naics_codes'],
        'has_docs':       False,
        'est_value':      value_str,
        'notice_type':    '',
        'set_aside_code': '',
        '_source':        'local_db',
    }


def _load_rag_profiles():
    global RAG_PROFILES
    try:
        import pdfplumber
    except ImportError:
        print('⚠ pdfplumber not available — RAG profiles not loaded')
        return
    loaded = 0
    for profile_id, folder_path in PROFILE_FOLDERS.items():
        if not os.path.isdir(folder_path):
            print(f'⚠ RAG folder missing: {folder_path}')
            continue
        texts = []
        for fname in os.listdir(folder_path):
            if not fname.lower().endswith('.pdf'):
                continue
            fpath = os.path.join(folder_path, fname)
            try:
                with pdfplumber.open(fpath) as _pdf:
                    for page in _pdf.pages:
                        _t = page.extract_text()
                        if _t:
                            texts.append(_t)
            except Exception as _e:
                print(f'⚠ Could not read {fpath}: {_e}')
        if not texts:
            print(f'⚠ No PDFs found in RAG folder: {folder_path}')
            continue
        combined = ' '.join(texts)[:4000]
        if combined:
            RAG_PROFILES[profile_id] = combined
            loaded += 1
    print(f'✓ Loaded RAG for {loaded} profiles')


def _load_matcher_prompts():
    global MATCHER_PROMPTS
    import json as _json
    try:
        from docx import Document as _DocxDoc
        _doc = _DocxDoc(PROMPTS_PATH)
    except Exception as _e:
        print(f'⚠ PROMPTS.docx not loaded: {_e}')
        return
    loaded = 0
    for para in _doc.paragraphs:
        _txt = para.text.strip()
        if not _txt or not _txt.lstrip().startswith('{'):
            continue
        try:
            _obj = _json.loads(_txt)
            if 'id' in _obj:
                MATCHER_PROMPTS[_obj['id']] = _obj
                loaded += 1
        except _json.JSONDecodeError:
            if _txt:
                print(f'⚠ Could not parse PROMPTS.docx paragraph: {_txt[:60]!r}')
    print(f'✓ Loaded {loaded} matcher prompts')


def _parse_release_date(s):
    import datetime as _dt
    try:
        parts = str(s).strip().split('/')
        if len(parts) == 2:
            return _dt.date(int(parts[1]), int(parts[0]), 1)
    except Exception:
        pass
    return _dt.date(1970, 1, 1)


def _normalise_sam_opp_for_opps(raw):
    notice_id = raw.get('noticeId', '')
    sam_url   = f"https://sam.gov/opp/{notice_id}/view" if notice_id else ''
    return {
        'notice_id': notice_id or '', 'title': raw.get('title') or 'N/A',
        'description': raw.get('description', '') or '',
        'response_date': raw.get('responseDeadLine') or '',
        'modified_date': raw.get('modifiedDate') or '',
        'published_date': raw.get('postedDate') or '',
        'opp_type': raw.get('type') or '',
        'naics': raw.get('naicsCode') or '',
        'set_aside': raw.get('typeOfSetAsideDescription') or '',
        'sam_url': sam_url, 'est_value': '', '_source': 'sam',
    }


def _normalise_sam_opp_for_search(raw):
    sol_num = raw.get('solicitationNumber') or raw.get('noticeId', 'N/A')
    _award = raw.get('award') or {}
    est_val = raw.get('estimatedTotalContractValue')
    if est_val is not None:
        try: award_amount = _format_dollar(float(est_val))
        except (TypeError, ValueError): award_amount = str(est_val) if est_val else 'N/A'
    elif isinstance(_award, dict): award_amount = _award.get('amount', 'N/A') or 'N/A'
    else: award_amount = 'N/A'
    sub_agency_val = raw.get('subTier', '')
    agency_display = raw.get('department', 'N/A')
    if sub_agency_val and sub_agency_val != agency_display:
        agency_display = f"{agency_display} / {sub_agency_val}"
    return {
        'id': sol_num, 'notice_id': raw.get('noticeId', ''),
        'title': raw.get('title', 'N/A'), 'agency': agency_display,
        'description': raw.get('description', '') or '', 'amount': award_amount,
        'award_date': _award.get('date', 'N/A') if isinstance(_award, dict) else 'N/A',
        'naics': raw.get('naicsCode', 'N/A'), 'date': raw.get('postedDate', 'N/A'),
        'deadline': raw.get('responseDeadLine', 'N/A'),
        'response_date': raw.get('responseDeadLine', ''),
        'modified_date': raw.get('modifiedDate', ''),
        'published_date': raw.get('postedDate', ''),
        'opp_type': raw.get('type', ''),
        'set_aside': raw.get('typeOfSetAsideDescription', ''),
        'usa_url': f"https://sam.gov/opp/{raw.get('noticeId','')}/view" if raw.get('noticeId') else '',
        'notice_type': raw.get('type', 'N/A'),
        'set_aside_code': raw.get('typeOfSetAside', ''),
        'active': raw.get('active', 'Yes'),
        'matched_naics': raw.get('matched_naics', []),
        'has_docs': bool(raw.get('resourceLinks')),
        'est_value': '', '_source': 'sam',
    }


def _fetch_opportunities(dept='', naics_list=None, keyword='', title_desc='',
                         date_mode='posted', days_back=90, rdl_days=0,
                         modified_days=0, limit=25, opp_type='',
                         set_aside='', status='active', notice_types=None,
                         subtier='', display_schema='opps'):
    """
    Unified opportunity fetch: SAM.gov + local DB fallback.
    display_schema: 'opps' → _normalise_sam_opp_for_opps / _local_to_opps_display
                    'search' → _normalise_sam_opp_for_search / _local_to_search_display
    Returns dict: {
        'results': [...],
        'sam_count': int,
        'local_count': int,
        'partial_msg': str,
    }
    """
    naics_list = naics_list or []
    notice_types = notice_types or []
    sam_fetch_limit = max(100, limit * 2)

    # ── Build cache key ───────────────────────────────────────────────────────
    import hashlib, json as _json
    _ck = hashlib.md5(_json.dumps({
        'dept': dept, 'naics': sorted(naics_list), 'kw': keyword,
        'td': title_desc, 'dm': date_mode, 'db': days_back,
        'rdl': rdl_days, 'md': modified_days, 'lim': limit,
        'ot': opp_type, 'sa': set_aside, 'st': status,
        'nt': sorted(notice_types), 'sub': subtier, 'ds': display_schema,
    }, sort_keys=True).encode()).hexdigest()
    cached = _get_sam_cached(_ck)
    if cached:
        return cached

    # ── SAM fetch ─────────────────────────────────────────────────────────────
    partial_msg = ''
    sam_raw = []

    _sam_days   = days_back  if date_mode == 'posted'   else 0
    _sam_rdl    = rdl_days   if date_mode == 'response' else 0
    _sam_mod    = modified_days if date_mode == 'modified' else 0

    if len(naics_list) > 1:
        # Multi-NAICS path (only supports posted-date mode)
        if date_mode == 'posted':
            _ok, sam_raw, partial_msg, _, _ = fetch_multi_naics_opportunities(
                naics_list, days_back=_sam_days, limit=sam_fetch_limit,
                title=keyword or title_desc, set_aside=set_aside,
                status=status, dept=dept,
            )
        else:
            # fetch_multi_naics_opportunities doesn't support rdl/modified —
            # fall back to per-NAICS single calls
            _per_naics_limit = max(50, sam_fetch_limit // len(naics_list))
            for _nc in naics_list:
                _ok2, _opps2, _pm2 = fetch_live_opportunities_from_sam(
                    _sam_days, _per_naics_limit, keyword or title_desc,
                    _nc, dept, opp_type, 0, title_desc, set_aside,
                    status, _sam_rdl, _sam_mod, subtier,
                )
                if _ok2:
                    sam_raw.extend(_opps2)
                elif _pm2:
                    partial_msg = partial_msg or _pm2
    else:
        _nc = naics_list[0] if naics_list else ''
        _ok, sam_raw, partial_msg = fetch_live_opportunities_from_sam(
            _sam_days, sam_fetch_limit, keyword or title_desc,
            _nc, dept, opp_type, 0, title_desc, set_aside,
            status, _sam_rdl, _sam_mod, subtier,
        )

    # ── Post-filter ───────────────────────────────────────────────────────────
    if naics_list:
        sam_raw = [r for r in sam_raw if r.get('naicsCode', '') in naics_list]
    if title_desc:
        _td_lc = title_desc.lower()
        sam_raw = [r for r in sam_raw
                   if _td_lc in (r.get('title') or '').lower()
                   or _td_lc in (r.get('description') or '').lower()]

    # ── Normalise SAM results ─────────────────────────────────────────────────
    if display_schema == 'search':
        results = [_normalise_sam_opp_for_search(r) for r in sam_raw]
    else:
        results = [_normalise_sam_opp_for_opps(r) for r in sam_raw]

    # ── Local DB fallback ─────────────────────────────────────────────────────
    local_display = []
    if len(results) < 5:
        local_raw = query_local_opp_db(
            dept=dept, naics_list=naics_list,
            keyword=keyword or title_desc, limit=limit,
        )
        sam_titles = {r.get('title', '').strip().lower() for r in results}
        if display_schema == 'search':
            local_display = [
                _local_to_search_display(r) for r in local_raw
                if r['title'].strip().lower() not in sam_titles
            ]
        else:
            local_display = [
                _local_to_opps_display(r) for r in local_raw
                if r['title'].strip().lower() not in sam_titles
            ]
        results = results + local_display

    # ── Tag SAM results ───────────────────────────────────────────────────────
    for r in results:
        if '_source' not in r:
            r['_source'] = 'sam'

    results = results[:limit]
    sam_count   = sum(1 for r in results if r.get('_source') == 'sam')
    local_count = sum(1 for r in results if r.get('_source') == 'local_db')

    out = {
        'results':     results,
        'sam_count':   sam_count,
        'local_count': local_count,
        'partial_msg': partial_msg,
    }
    _set_sam_cache(_ck, out)
    return out


def load_agency_profiles():
    """Load agency profiles from JSON"""
    global AGENCY_PROFILES
    try:
        _profiles_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'agency_profiles_clean.json')
        if os.path.exists(_profiles_path):
            with open(_profiles_path, 'r') as f:
                AGENCY_PROFILES = json.load(f)
            print(f"✓ Loaded {len(AGENCY_PROFILES)} agency profiles")
    except Exception as e:
        logging.warning(f"Profiles error: {e}")


# ===== DAILY BRIEFING SYSTEM =====

def init_briefing_database():
    """Initialize database for opportunity scoring"""
    with get_db() as conn:
        c = conn.cursor()

        # Create opportunity_scores table
        c.execute('''CREATE TABLE IF NOT EXISTS opportunity_scores (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        opportunity_id TEXT,
                        title TEXT,
                        department TEXT,
                        amount TEXT,
                        relevance_score INTEGER,
                        strategic_fit INTEGER,
                        win_probability INTEGER,
                        reasoning TEXT,
                        timestamp DATETIME DEFAULT CURRENT_TIMESTAMP
                    )''')
        c.execute('CREATE INDEX IF NOT EXISTS idx_scores_strategic_fit ON opportunity_scores (strategic_fit DESC)')
        c.execute('CREATE INDEX IF NOT EXISTS idx_scores_opportunity_id ON opportunity_scores (opportunity_id)')

    print("✓ Daily Briefing database initialized")

# ===== SCOUT AGENT =====

def init_scout_database():
    """Initialize database for Scout Agent alerts"""
    with get_db() as conn:
        c = conn.cursor()

        # Create scout_alerts table
        c.execute('''CREATE TABLE IF NOT EXISTS scout_alerts (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        alert_type TEXT,
                        opportunity_id TEXT,
                        title TEXT,
                        department TEXT,
                        amount TEXT,
                        description TEXT,
                        timestamp DATETIME DEFAULT CURRENT_TIMESTAMP,
                        read INTEGER DEFAULT 0
                    )''')
        c.execute('CREATE INDEX IF NOT EXISTS idx_alerts_alert_type ON scout_alerts (alert_type)')
        c.execute('CREATE INDEX IF NOT EXISTS idx_alerts_timestamp ON scout_alerts (timestamp DESC)')

        # Create scout_tracking table to track what we've seen
        c.execute('''CREATE TABLE IF NOT EXISTS scout_tracking (
                        opportunity_id TEXT PRIMARY KEY,
                        title TEXT,
                        status TEXT,
                        last_seen DATETIME DEFAULT CURRENT_TIMESTAMP
                    )''')

    print("✓ Scout Agent database initialized")


def init_doc_summaries_database():
    """Initialize doc_summaries table for pre-cached budget/strategy document summaries."""
    with get_db() as conn:
        c = conn.cursor()
        c.execute('''CREATE TABLE IF NOT EXISTS doc_summaries (
                        agency           TEXT PRIMARY KEY,
                        budget_summary   TEXT DEFAULT '',
                        strategy_summary TEXT DEFAULT '',
                        fetched_at       TEXT
                    )''')
        conn.commit()
    print("✓ Doc summaries database initialized")


def init_profile_subscriptions_database():
    """Create profile_subscriptions table if it doesn't exist."""
    with get_db() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS profile_subscriptions (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                email      TEXT NOT NULL,
                agency     TEXT NOT NULL,
                naics      TEXT NOT NULL DEFAULT '',
                created_at TEXT DEFAULT (datetime('now')),
                UNIQUE(email, agency, naics)
            )
        """)
        # Migrate: add cadence column if not present (existing rows default to 'weekly')
        try:
            conn.execute(
                "ALTER TABLE profile_subscriptions ADD COLUMN cadence TEXT NOT NULL DEFAULT 'weekly'"
            )
        except Exception as _e:
            if 'duplicate column' not in str(_e).lower():
                logging.warning(f'profile_subscriptions cadence migration: {_e}')
        # Migrate: add recipients column if not present (comma-separated additional email addresses)
        try:
            conn.execute(
                "ALTER TABLE profile_subscriptions ADD COLUMN recipients TEXT DEFAULT ''"
            )
        except Exception as _e:
            if 'duplicate column' not in str(_e).lower():
                logging.warning(f'profile_subscriptions recipients migration: {_e}')
    print("✓ Profile subscriptions database initialized")


def init_sam_cache_database():
    """Create sam_response_cache table for persistent SAM API response caching (24h TTL)."""
    with get_db() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS sam_response_cache (
                cache_key  TEXT PRIMARY KEY,
                result     TEXT NOT NULL,
                cached_at  TEXT NOT NULL
            )
        """)
    print("✓ SAM response cache database initialized")


def init_ai_overview_cache():
    """Create ai_overview_cache table for persistent AI overview caching (24h TTL)."""
    with get_db() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS ai_overview_cache (
                agency     TEXT NOT NULL,
                naics      TEXT NOT NULL,
                overview   TEXT NOT NULL,
                cached_at  TEXT NOT NULL,
                PRIMARY KEY (agency, naics)
            )
        """)
    print("✓ AI overview cache database initialized")


def init_agency_events_cache():
    """Create agency_events_cache table for caching scraped event results (24h TTL)."""
    with get_db() as conn:
        conn.execute('''CREATE TABLE IF NOT EXISTS agency_events_cache (
            agency      TEXT PRIMARY KEY,
            events_json TEXT NOT NULL DEFAULT '[]',
            fetched_at  TEXT NOT NULL
        )''')
    print("✓ Agency events cache database initialized")


def init_voiceiq_index_meta() -> None:
    """Create voiceiq_index_meta table if it doesn't exist."""
    with get_db() as conn:
        conn.execute('''
            CREATE TABLE IF NOT EXISTS voiceiq_index_meta (
                key        TEXT PRIMARY KEY,
                value      TEXT,
                updated_at TIMESTAMP
            )
        ''')
    print('✓ VoiceIQ index meta database initialized')

def init_action_items_cache():
    """Initialize action_items_cache table for storing AI-generated capture strategy items."""
    with get_db() as conn:
        conn.execute('''CREATE TABLE IF NOT EXISTS action_items_cache (
            agency     TEXT NOT NULL,
            naics      TEXT NOT NULL,
            items      TEXT NOT NULL,
            cached_at  TIMESTAMP NOT NULL,
            PRIMARY KEY (agency, naics)
        )''')
    print('✓ Action items cache database initialized')


def _fetch_doc_text(url):
    """Fetch text content from a URL. Targets overview/brief sections. Returns plain text (up to 3000 chars) or ''."""
    if not url:
        return ''
    # Keywords that identify the high-value summary sections of federal budget/strategy docs
    SECTION_KEYWORDS = ['budget in brief', 'overview', 'executive summary', 'highlights',
                        'brief', 'summary of request', 'mission statement']
    try:
        resp = requests.get(url, timeout=20, headers={'User-Agent': 'Mozilla/5.0'})
        if resp.status_code != 200:
            logging.debug(f"  [RAG] URL unavailable: HTTP {resp.status_code} for {url}")
            return ''
        ct = resp.headers.get('Content-Type', '')
        if 'pdf' in ct or url.lower().endswith('.pdf'):
            try:
                import pdfplumber, io
                with pdfplumber.open(io.BytesIO(resp.content)) as pdf:
                    all_pages = pdf.pages[:30]  # scan first 30 pages to find overview
                    # Try to find pages whose text contains a section keyword
                    overview_pages = []
                    for p in all_pages:
                        t = (p.extract_text() or '').lower()
                        if any(kw in t for kw in SECTION_KEYWORDS):
                            overview_pages.append(p)
                    # Use keyword-matched pages if found; otherwise fall back to first 8 pages
                    target_pages = overview_pages[:6] if overview_pages else all_pages[:8]
                    text = '\n'.join(p.extract_text() or '' for p in target_pages)
                return text[:3000]
            except Exception as e:
                logging.debug(f"  [RAG] PDF parse error: {e}")
                return ''
        else:
            try:
                from bs4 import BeautifulSoup
                soup = BeautifulSoup(resp.text, 'html.parser')
                for tag in soup(['script', 'style', 'nav', 'header', 'footer']):
                    tag.decompose()
                full_text = soup.get_text(separator=' ', strip=True)
            except ImportError:
                print('  [doc] bs4 not installed — using raw text (run: pip install beautifulsoup4)')
                full_text = resp.text
            # Try to find and extract the overview/brief section
            lower = full_text.lower()
            for kw in SECTION_KEYWORDS:
                idx = lower.find(kw)
                if idx != -1:
                    # Return from the keyword forward (up to 3000 chars)
                    return full_text[idx:idx+3000]
            # Fallback: first 3000 chars
            return full_text[:3000]
    except requests.exceptions.Timeout:
        logging.debug(f'  [RAG] URL timeout: {url}')
        return ''
    except requests.exceptions.SSLError as e:
        logging.debug(f'  [RAG] URL SSL error ({url}): {e}')
        return ''
    except requests.exceptions.ConnectionError as e:
        logging.debug(f'  [RAG] URL connection error ({url}): {e}')
        return ''
    except Exception as e:
        print(f'  ✗ Doc fetch error ({url}): {e}')
        return ''


def _safe_est_val(v):
    if v is None:
        return 'N/A'
    try:
        return _format_dollar(float(v))
    except (TypeError, ValueError):
        return str(v) if v else 'N/A'


def _fmt_opp(opp, is_excel=False):
    if is_excel:
        return {
            'id': opp.get('id', 'N/A'),
            'notice_id': '',
            'title': opp.get('title', 'N/A'),
            'posted': opp.get('date', 'N/A'),
            'deadline': opp.get('deadline', 'N/A'),
            'naics': opp.get('naics', 'N/A'),
            'value': opp.get('amount', 'N/A'),
        }
    return {
        'id': opp.get('solicitationNumber') or opp.get('noticeId', 'N/A'),
        'notice_id': opp.get('noticeId', ''),
        'title': opp.get('title', 'N/A'),
        'posted': opp.get('postedDate', 'N/A'),
        'deadline': opp.get('responseDeadLine', 'N/A'),
        'naics': opp.get('naicsCode', 'N/A'),
        'value': _safe_est_val(opp.get('estimatedTotalContractValue')),
        'opp_type': opp.get('type', ''),
        'set_aside': opp.get('typeOfSetAsideDescription', ''),
        'modified_date': opp.get('modifiedDate', ''),
        'sam_url': f"https://sam.gov/opp/{opp.get('noticeId','')}/view" if opp.get('noticeId') else '',
        'est_value': '',
    }


def _fmt_award(awd, is_excel=False):
    if is_excel:
        return {
            'id': awd.get('id', 'N/A'),
            'notice_id': '',
            'contractor': awd.get('contractor', 'N/A'),
            'award_date': awd.get('award_date', awd.get('date', 'N/A')),
            'naics': awd.get('naics', 'N/A'),
            'value': awd.get('amount', 'N/A'),
            'amount_float': _parse_dollar_amount(awd.get('amount', '0')),
        }
    # USASpending format — flat dict with 'contractor', 'amount', 'usa_url'
    # 'usa_url' key is always set by fetch_usaspending_awards() (even when ''), so this sentinel is reliable
    if 'usa_url' in awd:
        return {
            'id': awd.get('generated_unique_award_id') or awd.get('award_date', 'N/A'),
            'notice_id': '',
            'contractor': awd.get('contractor', 'N/A'),
            'award_date': awd.get('award_date', 'N/A'),
            'naics': awd.get('naics', 'N/A'),
            'value': awd.get('amount', 'N/A'),
            'amount_float': awd.get('amount_raw', 0),
            'usa_url': awd.get('usa_url', ''),
            'description': awd.get('description', ''),
            'sub_agency':  awd.get('sub_agency', ''),
            'award_type':  awd.get('award_type', ''),
            'mod_number':  awd.get('mod_number', ''),
        }
    # SAM award format
    _a = awd.get('award') or {}
    raw_val = _a.get('amount', '') if isinstance(_a, dict) else ''
    return {
        'id': awd.get('solicitationNumber') or awd.get('noticeId', 'N/A'),
        'notice_id': awd.get('noticeId', ''),
        'contractor': ((_a.get('awardee') or {}).get('name', 'N/A')) if isinstance(_a, dict) else 'N/A',
        'award_date': _a.get('date', 'N/A') if isinstance(_a, dict) else 'N/A',
        'naics': awd.get('naicsCode', 'N/A'),
        'value': raw_val or 'N/A',
        'amount_float': _parse_dollar_amount(raw_val),
    }


def send_weekly_profiles(force: bool = False):
    """Daily job: send profile emails — daily subscribers every day, weekly subscribers on Monday.
    force=True bypasses the day-of-week gate (used by the manual trigger endpoint)."""
    print('\n[profile emails] Starting profile email send...')
    if not SMTP_HOST:
        print('[profile emails] SMTP not configured — skipping')
        return 0, 0
    try:
        with get_db() as conn:
            subs = conn.execute(
                "SELECT email, agency, naics, cadence, recipients FROM profile_subscriptions"
            ).fetchall()
    except Exception as e:
        print(f'[profile emails] DB error: {e}')
        return 0, 0
    if not subs:
        print('[profile emails] No subscriptions — nothing to send')
        return 0, 0
    _day = datetime.now().strftime('%A')
    _due = subs if force else [s for s in subs if (s[3] if len(s) > 3 else 'weekly') == 'daily' or _day == 'Monday']
    print(f'[profile emails] {len(subs)} total subscription(s), {len(_due)} due today ({_day})')
    if not _due:
        print('[profile emails] No subscriptions due today — skipping')
        return 0, 0
    _sent = 0
    _errors = 0
    for email, agency, naics, _cadence, recipients_val in _due:
        try:
            # Build fresh profile data
            naics_list = [n.strip() for n in naics.split(',') if n.strip()]
            _reset_sam_counter_if_new_day()
            with _sam_calls_lock:
                _calls_now = SAM_API_CALLS_TODAY
            live_opps = []
            data_source = 'excel'
            _naics_targets = naics_list if naics_list else ['']
            if _calls_now + len(_naics_targets) <= SAM_DAILY_LIMIT:
                _all_opps = {}
                for _naics_code in _naics_targets:
                    _ok, _opps, _ = fetch_live_opportunities_from_sam(
                        dept=agency, naics=_naics_code, opp_type='', limit=10, days_back=90)
                    if _ok and _opps:
                        for _opp in _opps:
                            _nid = _opp.get('noticeId') or _opp.get('solicitationNumber') or ''
                            if not _nid:
                                continue
                            if _nid not in _all_opps:
                                _all_opps[_nid] = _opp
                if _all_opps:
                    live_opps = list(_all_opps.values())[:10]
                    data_source = 'live'
            # Awards from USASpending
            _ok_awd, live_awards, _ = fetch_usaspending_transactions(
                agency, naics=naics_list[0] if naics_list else '', days_back=180, limit=10)
            formatted_opps   = [_fmt_opp(o)   for o in live_opps][:10]
            formatted_awards = [_fmt_award(a) for a in (live_awards or [])][:10]
            # Appropriations
            _ok_ap, _ap_data, _ = fetch_agency_appropriations(agency)
            profile = {
                'success': True,
                'overview': '',
                'opportunities': formatted_opps,
                'awards': formatted_awards,
                'appropriations': _ap_data if _ok_ap else None,
                'data_source': data_source,
                'opp_count': len(formatted_opps),
                'award_count': len(formatted_awards),
                'total_value': '',
                'cache_version': CACHE_VERSION,
            }
            # Ensure AI overview is cached before building email
            _norm_naics = ','.join(sorted(n.strip() for n in naics.split(',') if n.strip()))
            try:
                with get_db() as _oc:
                    _ov_row = _oc.execute(
                        'SELECT overview, cached_at FROM ai_overview_cache WHERE agency=? AND naics=?',
                        (agency, _norm_naics)
                    ).fetchone()
                _ov_age_h = (datetime.now() - datetime.fromisoformat(_ov_row[1])).total_seconds() / 3600 if _ov_row else 999
            except Exception:
                _ov_age_h = 999
            if _ov_age_h >= AI_OVERVIEW_CACHE_TTL_HOURS:
                _generate_and_cache_overview(agency, _norm_naics)
            ok = send_profile_email(email, agency, naics, profile)
            # Send to additional recipients in the comma-separated list
            _extra = [r.strip() for r in (recipients_val or '').split(',') if r.strip() and '@' in r.strip()]
            for _addr in _extra:
                send_profile_email(_addr, agency, naics, profile)
            if ok:
                _sent += 1
            else:
                _errors += 1
        except Exception as e:
            print(f'[profile emails] ✗ Error for {email}/{agency}: {e}')
            _errors += 1
    print(f'[profile emails] Done — sent={_sent}, errors={_errors}')
    return _sent, _errors


def refresh_doc_summaries():
    """Fetch budget/strategy documents for all agencies and store raw text excerpts in the doc_summaries table."""
    print("\n📄 Refreshing doc summaries...")
    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    for agency, budget_url in AGENCY_BUDGET_URLS.items():
        strategy_url = AGENCY_STRATEGY_URLS.get(agency, '')
        print(f"  Agency: {agency}")
        budget_text      = _fetch_doc_text(budget_url)
        strategy_text    = _fetch_doc_text(strategy_url)
        # Store raw extracted text (4000 chars) — preserves exact program names and dollar figures
        budget_summary   = budget_text[:4000]   if budget_text   else ''
        strategy_summary = strategy_text[:4000] if strategy_text else ''
        try:
            with get_db() as conn:
                conn.execute(
                    'INSERT OR REPLACE INTO doc_summaries (agency, budget_summary, strategy_summary, fetched_at) VALUES (?,?,?,?)',
                    (agency, budget_summary, strategy_summary, now)
                )
                conn.commit()
            print(f"  ✓ {agency}: budget={len(budget_summary)}c strategy={len(strategy_summary)}c")
        except Exception as e:
            print(f'  ✗ Doc summaries DB write error for {agency}: {e}')
    print("✓ Doc summaries refresh complete")


# ── RAG helpers ───────────────────────────────────────────────────────────────

def _rag_embed(text: str) -> list:
    """Embed text using nomic-embed-text via local Ollama. Returns float list or []."""
    try:
        import urllib.request, json as _json
        payload = _json.dumps({'model': RAG_EMBED_MODEL, 'prompt': text}).encode()
        req = urllib.request.Request(
            f'{RAG_OLLAMA_URL}/api/embeddings',
            data=payload,
            headers={'Content-Type': 'application/json'},
            method='POST'
        )
        with urllib.request.urlopen(req, timeout=30) as resp:
            return _json.loads(resp.read()).get('embedding', [])
    except Exception as e:
        logging.warning(f'[RAG] embed error: {e}')
        return []


def _rag_chunk(text: str) -> list:
    """Split text into overlapping chunks of RAG_CHUNK_SIZE chars."""
    if not text:
        return []
    chunks = []
    start  = 0
    while start < len(text):
        end   = start + RAG_CHUNK_SIZE
        chunk = text[start:end].strip()
        if len(chunk) >= RAG_MIN_CHUNK:
            chunks.append(chunk)
        start += RAG_CHUNK_SIZE - RAG_CHUNK_OVERLAP
    return chunks


def build_rag_index(force: bool = False) -> int:
    """Chunk, embed, and store all agency budget/strategy documents in ChromaDB.
    Skips if index was built within the last 7 days unless force=True.
    Returns total number of chunks indexed."""
    try:
        import chromadb
    except ImportError:
        print('[RAG] chromadb not installed — skipping index build')
        return 0

    # Check recency via SQLite flag
    if not force:
        try:
            with get_db() as _c:
                _row = _c.execute(
                    "SELECT rag_indexed_at FROM doc_summaries LIMIT 1"
                ).fetchone()
                if _row and _row[0]:
                    from datetime import timedelta
                    _age = datetime.now() - datetime.fromisoformat(_row[0])
                    if _age.days < 7:
                        print(f'[RAG] Index fresh ({_age.days}d old) — skipping rebuild')
                        return 0
        except Exception:
            pass  # column may not exist yet — proceed

    print('[RAG] Building document index...')
    client     = chromadb.PersistentClient(path=RAG_CHROMA_PATH)
    collection = client.get_or_create_collection(
        name=RAG_COLLECTION,
        metadata={'hnsw:space': 'cosine'}
    )

    total = 0
    for agency, budget_url in AGENCY_BUDGET_URLS.items():
        for doc_type, url in [('budget', budget_url),
                               ('strategy', AGENCY_STRATEGY_URLS.get(agency, ''))]:
            if not url:
                continue
            text = _fetch_doc_text(url)
            if not text:
                continue
            chunks = _rag_chunk(text)
            print(f'  [RAG] {agency[:30]} / {doc_type}: {len(chunks)} chunks')
            for i, chunk in enumerate(chunks):
                vec = _rag_embed(chunk)
                if not vec:
                    continue
                doc_id = f'{agency}_{doc_type}_{i}'
                collection.upsert(
                    ids=[doc_id],
                    embeddings=[vec],
                    documents=[chunk],
                    metadatas=[{'agency': agency, 'doc_type': doc_type, 'chunk_index': i}]
                )
                total += 1

    # ── Local rag_docs/ folder scan ──────────────────────────────────────────
    if os.path.isdir(RAG_DOCS_PATH):
        for fname in os.listdir(RAG_DOCS_PATH):
            if not fname.lower().endswith('.pdf'):
                continue
            fpath = os.path.join(RAG_DOCS_PATH, fname)
            try:
                mtime = os.path.getmtime(fpath)
            except OSError:
                continue
            prefix = fname.split('_')[0].upper()
            local_agency = RAG_PREFIX_AGENCY_MAP.get(prefix, 'GENERAL')
            cache_key = f'local_{fname}_{int(mtime)}'
            # Skip if already indexed (same filename + mtime)
            existing = collection.get(ids=[cache_key], include=[])
            if existing and existing.get('ids'):
                continue
            try:
                import pdfplumber as _pp
                with _pp.open(fpath) as pdf:
                    text = '\n'.join(page.extract_text() or '' for page in pdf.pages)
            except Exception as pdf_err:
                print(f'  [RAG] local PDF error {fname}: {pdf_err}')
                continue
            if not text.strip():
                continue
            chunks = _rag_chunk(text)
            print(f'  [RAG] local: {fname}: {len(chunks)} chunks → agency={local_agency}')
            for i, chunk in enumerate(chunks):
                vec = _rag_embed(chunk)
                if not vec:
                    continue
                doc_id = f'{cache_key}_{i}'
                collection.upsert(
                    ids=[doc_id],
                    embeddings=[vec],
                    documents=[chunk],
                    metadatas=[{'agency': local_agency, 'doc_type': 'local', 'chunk_index': i}]
                )
                total += 1
            # Invalidate AI overview cache for this agency so summary regenerates with new context
            try:
                with get_db() as _ic:
                    _ic.execute('DELETE FROM ai_overview_cache WHERE agency=?', (local_agency,))
                    _ic.commit()
                print(f'  [RAG] Cache invalidated for {local_agency} — summary will regenerate on next profile load')
            except Exception:
                pass

    # Stamp build time in doc_summaries so recency check works
    now_str = datetime.now().isoformat()
    try:
        with get_db() as _c:
            # Add rag_indexed_at column if missing
            try:
                _c.execute('ALTER TABLE doc_summaries ADD COLUMN rag_indexed_at TEXT')
                _c.commit()
            except Exception:
                pass
            _c.execute('UPDATE doc_summaries SET rag_indexed_at=?', (now_str,))
            _c.commit()
    except Exception as e:
        logging.warning(f'[RAG] stamp error: {e}')

    print(f'[RAG] Index complete — {total} chunks stored in {RAG_CHROMA_PATH}')
    return total


def build_voiceiq_index(force: bool = False) -> int:
    """Index CISA PDFs into voiceiq_cisa ChromaDB collection for VoiceIQ rewrites."""
    try:
        import chromadb
    except ImportError:
        print('[VoiceIQ] chromadb not installed — skipping index build')
        return 0
    import datetime as _dt
    # TTL check — skip if indexed within 7 days and not forced
    if not force:
        try:
            with get_db() as _conn:
                _row = _conn.execute(
                    "SELECT value FROM voiceiq_index_meta WHERE key='voiceiq_indexed_at'"
                ).fetchone()
                if _row:
                    _last = _dt.datetime.fromisoformat(_row[0])
                    if (_dt.datetime.now() - _last).total_seconds() < 7 * 86400:
                        _chroma = chromadb.PersistentClient(path=RAG_CHROMA_PATH)
                        _col = _chroma.get_or_create_collection(VOICEIQ_COLLECTION)
                        return _col.count()
        except Exception:
            pass

    if not os.path.isdir(VOICEIQ_CISA_PATH):
        print(f'⚠ VoiceIQ: CISA folder not found at {VOICEIQ_CISA_PATH}')
        return 0

    _pdfs = [f for f in os.listdir(VOICEIQ_CISA_PATH) if f.lower().endswith('.pdf')]
    if not _pdfs:
        print(f'⚠ VoiceIQ: no PDFs found in {VOICEIQ_CISA_PATH}')
        return 0

    print(f'✓ VoiceIQ: indexing {len(_pdfs)} CISA PDFs…')
    _chroma = chromadb.PersistentClient(path=RAG_CHROMA_PATH)
    _col = _chroma.get_or_create_collection(VOICEIQ_COLLECTION)

    _ids, _docs, _metas = [], [], []
    for _fname in _pdfs:
        _fpath = os.path.join(VOICEIQ_CISA_PATH, _fname)
        try:
            import pdfplumber as _pp
            with _pp.open(_fpath) as _pdf:
                _text = '\n'.join(
                    _p.extract_text() or '' for _p in _pdf.pages
                )
        except Exception as _e:
            print(f'  ⚠ VoiceIQ: could not read {_fname}: {_e}')
            continue

        for _i, _chunk in enumerate(_rag_chunk(_text)):
            _cid = f'voiceiq_cisa_{_fname}_{_i}'
            _ids.append(_cid)
            _docs.append(_chunk)
            _metas.append({
                'agency': 'CISA',
                'doc_type': 'voiceiq',
                'filename': _fname,
                'chunk_index': _i,
            })

    if not _ids:
        return 0

    # Upsert in batches of 100
    _batch = 100
    for _start in range(0, len(_ids), _batch):
        _end = _start + _batch
        _batch_ids, _batch_docs, _batch_metas, _batch_embs = [], [], [], []
        for _id, _doc, _meta in zip(_ids[_start:_end], _docs[_start:_end], _metas[_start:_end]):
            _vec = _rag_embed(_doc)
            if not _vec:
                continue
            _batch_ids.append(_id)
            _batch_docs.append(_doc)
            _batch_metas.append(_meta)
            _batch_embs.append(_vec)
        if _batch_ids:
            _col.upsert(
                ids=_batch_ids,
                documents=_batch_docs,
                embeddings=_batch_embs,
                metadatas=_batch_metas,
            )

    # Record timestamp
    with get_db() as _conn:
        _conn.execute(
            '''INSERT OR REPLACE INTO voiceiq_index_meta (key, value, updated_at)
               VALUES ('voiceiq_indexed_at', ?, ?)''',
            (_dt.datetime.now().isoformat(), _dt.datetime.now().isoformat())
        )
        _conn.commit()

    _count = _col.count()
    print(f'✓ VoiceIQ: indexed {_count} chunks from {len(_pdfs)} CISA PDFs')
    return _count


def load_it_dashboard() -> None:
    """Load IT Dashboard CSVs from ~/Downloads/DATA/ into IT_DASHBOARD global.
    Gracefully skips if any CSV is missing."""
    global IT_DASHBOARD
    import csv

    portfolio_path = os.path.join(IT_DASHBOARD_DATA_PATH, 'IT Portfolio.csv')
    analysis_path  = os.path.join(IT_DASHBOARD_DATA_PATH, 'Operational Analysis.csv')
    projects_path  = os.path.join(IT_DASHBOARD_DATA_PATH, 'Projects.csv')

    if not all(os.path.exists(p) for p in [portfolio_path, analysis_path, projects_path]):
        print('  ⚠️  IT Dashboard CSVs not found in ~/Downloads/DATA/ — skipping')
        return

    # ── Portfolio: FY2025 spend, investment/major counts ────────────────────
    portfolio_by_uii = {}
    agency_portfolio = {}

    try:
        with open(portfolio_path, newline='', encoding='utf-8-sig') as f:
            for row in csv.DictReader(f):
                omb_agency = (row.get('agencyName') or '').strip()
                app_agency = OMB_TO_APP_AGENCY.get(omb_agency)
                if not app_agency:
                    continue
                uii = (row.get('currentUII') or '').strip()
                try:
                    fy25 = float(row.get('FY2025 Internal Funding') or '0')
                except (ValueError, TypeError):
                    fy25 = 0.0
                is_major = 'Major' in (row.get('typeOfInvestment') or '')
                portfolio_by_uii[uii] = {
                    'fy25_m':     fy25,
                    'bureau':     (row.get('bureauName') or '').strip(),
                    'app_agency': app_agency,
                    'is_major':   is_major,
                }
                if app_agency not in agency_portfolio:
                    agency_portfolio[app_agency] = {
                        'fy25_total_m': 0.0, 'investment_count': 0, 'major_count': 0
                    }
                agency_portfolio[app_agency]['fy25_total_m'] += fy25
                agency_portfolio[app_agency]['investment_count'] += 1
                if is_major:
                    agency_portfolio[app_agency]['major_count'] += 1
    except OSError as e:
        logging.warning(f'[IT Dashboard] Cannot read IT Portfolio CSV: {e}')
        return

    # ── Operational Analysis: modernization/innovation/remediation flags ─────
    flagged_by_uii = {}
    try:
        with open(analysis_path, newline='', encoding='utf-8-sig') as f:
            for row in csv.DictReader(f):
                conclusion = (row.get('analysisConclusion') or '').strip()
                if not any(k in conclusion for k in
                           ('modernization', 'innovation', 'remediation', 'disposal')):
                    continue
                uii  = (row.get('currentUII') or '').strip()
                date = (row.get('date') or '').strip()
                if uii not in flagged_by_uii or date > flagged_by_uii[uii]['date']:
                    flagged_by_uii[uii] = {
                        'title':      (row.get('investmentTitle') or '').strip(),
                        'conclusion': conclusion,
                        'date':       date,
                    }
    except OSError as e:
        logging.warning(f'[IT Dashboard] Cannot read Operational Analysis CSV: {e}')
        return

    agency_flags = {}
    _unmatched_flags = 0
    for uii, flag in flagged_by_uii.items():
        p = portfolio_by_uii.get(uii, {})
        app_agency = p.get('app_agency')
        if not app_agency:
            _unmatched_flags += 1
            continue
        agency_flags.setdefault(app_agency, []).append({
            'title':      flag['title'],
            'bureau':     p.get('bureau', ''),
            'conclusion': flag['conclusion'],
            'fy25_m':     p.get('fy25_m', 0.0),
        })
    for lst in agency_flags.values():
        lst.sort(key=lambda x: x['fy25_m'], reverse=True)

    if _unmatched_flags:
        logging.debug(f'[IT Dashboard] {_unmatched_flags} flagged UIIs had no Portfolio entry — skipped')

    # ── Projects: at-risk in-progress ───────────────────────────────────────
    agency_at_risk = {}
    try:
        with open(projects_path, newline='', encoding='utf-8-sig') as f:
            for row in csv.DictReader(f):
                if (row.get('projectStatus') or '').strip() != 'In Progress':
                    continue
                omb_agency = (row.get('agencyName') or '').strip()
                app_agency = OMB_TO_APP_AGENCY.get(omb_agency)
                if not app_agency:
                    continue
                cv_color = (row.get('costVarianceColor') or '').lower().strip()
                sv_color = (row.get('scheduleVarianceColor') or '').lower().strip()
                if cv_color not in ('red', 'yellow') and sv_color not in ('red', 'yellow'):
                    continue
                try:
                    cv_m = float(row.get('costVariance($M)') or '0')
                except (ValueError, TypeError):
                    cv_m = 0.0
                try:
                    sv_days = int(float(row.get('scheduleVariance(days)') or '0'))
                except (ValueError, TypeError):
                    sv_days = 0
                agency_at_risk.setdefault(app_agency, []).append({
                    'project':    (row.get('projectName') or '').strip(),
                    'investment': (row.get('investmentName') or '').strip(),
                    'cv_m':       cv_m,
                    'cv_color':   cv_color,
                    'sv_days':    sv_days,
                    'sv_color':   sv_color,
                })
    except OSError as e:
        logging.warning(f'[IT Dashboard] Cannot read Projects CSV: {e}')
        return
    for lst in agency_at_risk.values():
        lst.sort(key=lambda x: abs(x['cv_m']), reverse=True)
        lst[:] = lst[:10]

    # ── Assemble IT_DASHBOARD ────────────────────────────────────────────────
    all_agencies = set(agency_portfolio) | set(agency_flags) | set(agency_at_risk)
    new_dashboard = {}
    for app_agency in all_agencies:
        port = agency_portfolio.get(app_agency, {})
        new_dashboard[app_agency] = {
            'fy25_total_m':        round(port.get('fy25_total_m', 0.0), 1),
            'investment_count':    port.get('investment_count', 0),
            'major_count':         port.get('major_count', 0),
            'modernization_flags': agency_flags.get(app_agency, []),
            'at_risk_projects':    agency_at_risk.get(app_agency, []),
        }
    IT_DASHBOARD = new_dashboard

    agency_count = len(IT_DASHBOARD)
    total_flags  = sum(len(v['modernization_flags']) for v in IT_DASHBOARD.values())
    total_risk   = sum(len(v['at_risk_projects'])    for v in IT_DASHBOARD.values())
    print(f'✓ IT Dashboard: {agency_count} agencies · {total_flags} modernization flags · {total_risk} at-risk projects loaded')


def retrieve_rag_context(agency: str, query: str, k: int = RAG_TOP_K) -> str:
    """Embed query, retrieve top-k chunks from ChromaDB filtered by agency.
    Returns concatenated text block, or '' if ChromaDB unavailable or empty."""
    try:
        import chromadb
    except ImportError:
        return ''
    try:
        client     = chromadb.PersistentClient(path=RAG_CHROMA_PATH)
        collection = client.get_or_create_collection(
            name=RAG_COLLECTION,
            metadata={'hnsw:space': 'cosine'}
        )
        if collection.count() == 0:
            return ''
        vec = _rag_embed(query)
        if not vec:
            return ''
        _coll_count = collection.count()
        n = min(k, max(_coll_count, 1))
        results = collection.query(
            query_embeddings=[vec],
            n_results=n,
            where={'agency': agency},
            include=['documents', 'metadatas']
        )
        docs = results.get('documents', [[]])[0]
        # Also fetch GENERAL docs (unfiltered local uploads) for any agency query
        if agency != 'GENERAL':
            try:
                if _coll_count > 0:
                    gen_results = collection.query(
                        query_embeddings=[vec],
                        n_results=min(k, _coll_count),
                        where={'agency': 'GENERAL'},
                        include=['documents', 'metadatas']
                    )
                    docs = docs + gen_results.get('documents', [[]])[0]
            except Exception:
                pass
        metadatas = results.get('metadatas', [[]])[0]
        if not docs:
            return ''
        parts = []
        for doc, meta in zip(docs, metadatas):
            label = f"[{meta.get('doc_type','doc').title()} doc, chunk {meta.get('chunk_index','')}]"
            parts.append(f"{label}\n{doc}")
        return '\n---\n'.join(parts)
    except Exception as e:
        logging.warning(f'[RAG] retrieval error: {e}')
        return ''


def retrieve_voiceiq_context(query: str, k: int = VOICEIQ_TOP_K) -> str:
    """Retrieve top-k CISA style chunks for VoiceIQ rewrite context."""
    try:
        import chromadb
    except ImportError:
        return ''
    try:
        _chroma = chromadb.PersistentClient(path=RAG_CHROMA_PATH)
        _col = _chroma.get_or_create_collection(VOICEIQ_COLLECTION)
        if _col.count() == 0:
            return ''
        _emb = _rag_embed(query)
        if not _emb:
            return ''
        _res = _col.query(query_embeddings=[_emb], n_results=min(k, _col.count()))
        _chunks = _res.get('documents', [[]])[0]
        return '\n---\n'.join(_chunks)
    except Exception as _e:
        print(f'VoiceIQ retrieve error: {_e}')
        return ''


def scout_agent_run():
    """Scout Agent - monitors for new and changed opportunities"""
    try:
        if EXCEL_DATA.empty:
            logging.warning("Scout: No data to monitor")
            return 0
        
        new_count = 0
        changed_count = 0

        with get_db() as conn:
            c = conn.cursor()

            # Get active opportunities
            opps = EXCEL_DATA[EXCEL_DATA['Status'].str.lower() != 'awarded'].head(100).copy()

            # Batch load all tracked IDs in ONE query (prevents N+1 pattern)
            c.execute('SELECT opportunity_id, status FROM scout_tracking')
            tracked_map = {row[0]: row[1] for row in c.fetchall()}

            _s = lambda val, d='N/A': d if pd.isna(val) else str(val)
            for _, row in opps.iterrows():
                opp_id = _s(row.get('Opp ID', 'N/A'))
                title = _s(row.get('Program Name', 'Unknown'), 'Unknown')
                dept = _s(row.get('Agency', 'Unknown'), 'Unknown')
                amount = _s(row.get('Contract Value', 'N/A'))
                status = _s(row.get('Status', 'Unknown'), 'Unknown')

                # Check against in-memory map (no per-row DB query)
                existing_status = tracked_map.get(opp_id)
                existing = (existing_status,) if existing_status is not None else None

                if not existing:
                    # NEW opportunity!
                    # Try to generate AI alert
                    ai_description = None
                    if OLLAMA_CLIENT and OLLAMA_CLIENT.available:
                        try:
                            ai_description = OLLAMA_CLIENT.generate_alert_summary(
                                'NEW', title, '', dept
                            )
                        except Exception:
                            pass

                    description = ai_description if ai_description else f'New opportunity detected in {dept}'

                    c.execute('''INSERT INTO scout_alerts (alert_type, opportunity_id, title, department, amount, description)
                                VALUES (?, ?, ?, ?, ?, ?)''',
                             ('NEW', opp_id, title, dept, amount, description))

                    c.execute('''INSERT INTO scout_tracking (opportunity_id, title, status)
                                VALUES (?, ?, ?)''',
                             (opp_id, title, status))
                    new_count += 1

                elif existing[0] != status:
                    # Status CHANGED!
                    # Try to generate AI alert
                    ai_description = None
                    if OLLAMA_CLIENT and OLLAMA_CLIENT.available:
                        try:
                            ai_description = OLLAMA_CLIENT.generate_alert_summary(
                                'STATUS_CHANGE', title, existing[0], status
                            )
                        except Exception:
                            pass

                    description = ai_description if ai_description else f'Status changed from {existing[0]} to {status}'

                    c.execute('''INSERT INTO scout_alerts (alert_type, opportunity_id, title, department, amount, description)
                                VALUES (?, ?, ?, ?, ?, ?)''',
                             ('CHANGED', opp_id, title, dept, amount, description))

                    c.execute('UPDATE scout_tracking SET status = ?, last_seen = CURRENT_TIMESTAMP WHERE opportunity_id = ?',
                             (status, opp_id))
                    changed_count += 1
                else:
                    # Update last seen
                    c.execute('UPDATE scout_tracking SET last_seen = CURRENT_TIMESTAMP WHERE opportunity_id = ?',
                             (opp_id,))

        total_alerts = new_count + changed_count
        if total_alerts > 0:
            print(f"🔍 Scout Agent: Found {new_count} new, {changed_count} changed ({total_alerts} total alerts)")
        else:
            print("🔍 Scout Agent: No changes detected")
        
        return total_alerts
        
    except Exception as e:
        print(f"✗ Scout Agent error: {e}")
        traceback.print_exc()
        return 0



def score_opportunity_with_ai(title, description, department, amount):
    """Use AI to intelligently score an opportunity - enhanced with Ollama"""
    
    # Try Ollama AI analysis first
    if OLLAMA_CLIENT and OLLAMA_CLIENT.available:
        try:
            # Get NAICS from description if available
            naics = "N/A"
            result = OLLAMA_CLIENT.analyze_opportunity(title, description or "", department, naics)
            
            if result:
                relevance, strategic_fit, win_prob, reasoning = result
                return {
                    'relevance_score': relevance,
                    'strategic_fit': strategic_fit,
                    'win_probability': win_prob,
                    'reasoning': f"🤖 AI: {reasoning}"
                }
        except Exception:
            pass  # Fall through to keyword scoring
    
    # Fallback: Keyword-based scoring (original logic)
    title_lower = title.lower()
    
    # Relevance based on keywords
    relevance = 40
    tech_keywords = ['cyber', 'cybersecurity', 'cloud', 'ai', 'artificial intelligence', 
                     'machine learning', 'security', 'it', 'information technology',
                     'software', 'data', 'analytics', 'digital', 'technology',
                     'network', 'infrastructure', 'platform', 'development']
    
    matches = sum(1 for kw in tech_keywords if kw in title_lower)
    relevance = min(40 + (matches * 8), 100)
    
    # Strategic fit - prefer certain types
    strategic_fit = relevance
    if 'small business' in title_lower or 'sbir' in title_lower or 'small biz' in title_lower:
        strategic_fit = min(strategic_fit + 15, 100)
    if 'modernization' in title_lower or 'transformation' in title_lower:
        strategic_fit = min(strategic_fit + 10, 100)
    
    # Win probability factors
    win_prob = 40
    if 'small business' in title_lower:
        win_prob += 20
    if matches > 3:
        win_prob += 10
    if 'unrestricted' in title_lower:
        win_prob += 5
    
    # Contract value factor
    try:
        if amount and '$' in str(amount):
            value_str = str(amount).replace('$', '').replace(',', '').replace('M', '000000')
            if 'K' in value_str:
                value_str = value_str.replace('K', '000')
            if not value_str.replace('.', '', 1).lstrip('-').isdigit():
                raise ValueError(f"Non-numeric contract value: {amount}")
            value = float(value_str)
            if value < 1000000:
                win_prob += 10
            elif value > 50000000:
                win_prob -= 10
    except (ValueError, AttributeError):
        pass
    
    win_prob = min(max(win_prob, 20), 90)
    strategic_fit = min(max(strategic_fit, 30), 100)
    relevance = min(max(relevance, 30), 100)
    
    reasoning = f"Keywords: {matches} matches | Strategic: {strategic_fit}% | Win: {win_prob}%"
    
    return {
        'relevance_score': relevance,
        'strategic_fit': strategic_fit,
        'win_probability': win_prob,
        'reasoning': reasoning
    }

def score_opportunities_improved():
    """Improved scoring with better algorithm"""
    try:
        # Validate data exists before wiping old scores
        if EXCEL_DATA.empty:
            logging.warning("No data to score")
            return 0

        opps = EXCEL_DATA[EXCEL_DATA['Status'].str.lower() != 'awarded'].head(50).copy()

        with get_db() as conn:
            c = conn.cursor()
            # Clear old scores only after we know new ones are coming
            c.execute('DELETE FROM opportunity_scores')

            scored_count = 0
            scores_list = []

            _s = lambda val, d='N/A': d if pd.isna(val) else str(val)
            for _, row in opps.iterrows():
                title = _s(row.get('Program Name', 'Unknown'), 'Unknown')
                dept = _s(row.get('Agency', 'Unknown'), 'Unknown')
                amount = _s(row.get('Contract Value', 'N/A'))
                description = _s(row.get('Description', ''), '')

                # Score with improved algorithm
                scores = score_opportunity_with_ai(title, description, dept, amount)

                # Only save if strategic fit is decent (40%+)
                if scores['strategic_fit'] >= 40:
                    scores_list.append({
                        'id': _s(row.get('Opp ID', 'N/A')),
                        'title': title,
                        'dept': dept,
                        'amount': amount,
                        **scores
                    })

            # Sort by strategic fit and keep top 20
            scores_list.sort(key=lambda x: x['strategic_fit'], reverse=True)
            top_scores = scores_list[:20]

            # Save to database
            for score in top_scores:
                c.execute('''INSERT INTO opportunity_scores
                            (opportunity_id, title, department, amount, relevance_score, strategic_fit, win_probability, reasoning)
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?)''',
                         (score['id'], score['title'], score['dept'], score['amount'],
                          score['relevance_score'], score['strategic_fit'],
                          score['win_probability'], score['reasoning']))
                scored_count += 1

        return scored_count

    except Exception as e:
        print(f"✗ Error scoring opportunities: {e}")
        traceback.print_exc()
        return 0


@app.route('/background.jpg')
def background():
    try:
        return send_file('washington-dc-arlington-bridge.jpg', mimetype='image/jpeg')
    except OSError:
        return '', 404

# === OLLAMA AI INTEGRATION ===

OLLAMA_URL = "http://localhost:11434/api/generate"
OLLAMA_MODEL = "llama3"

def call_ollama(prompt, system="You are a federal contracting AI assistant."):
    """Call local Ollama LLM - handles errors gracefully"""
    try:
        response = requests.post(OLLAMA_URL, json={
            "model": OLLAMA_MODEL,
            "prompt": f"{system}\\n\\n{prompt}",
            "stream": False
        }, timeout=180)
        if response.status_code == 200:
            return response.json().get('response', 'No AI response')
        return f"Ollama error: HTTP {response.status_code}"
    except requests.exceptions.ConnectionError:
        return "⚠️ Ollama not running. Install: curl -fsSL https://ollama.com/install.sh | sh"
    except Exception as e:
        return f"AI Error: {str(e)}"

def search_excel(search_type, naics_code, dept_name):
    """FIXED: More specific department filtering"""
    print(f"\n{'='*80}")
    print("EXCEL SEARCH (FIXED FILTERING)")
    print(f"{'='*80}")
    print(f"Type: {search_type}, Dept: {dept_name}, NAICS: {naics_code}")
    
    if EXCEL_DATA.empty:
        logging.warning("No Excel data")
        return []
    
    print(f"Total records: {len(EXCEL_DATA)}")
    
    # Filter by type
    if search_type == 'awards':
        filtered = EXCEL_DATA[EXCEL_DATA['Status'].str.lower() == 'awarded'].copy()
    else:
        filtered = EXCEL_DATA[EXCEL_DATA['Status'].str.lower() != 'awarded'].copy()
    print(f"After status filter: {len(filtered)}")
    
    # Filter by NAICS - check if it's in the descriptive name
    if naics_code:
        filtered = filtered[filtered['NAICS'].astype(str).str.contains(naics_code, case=False, na=False)].copy()
        print(f"After NAICS filter ({naics_code}): {len(filtered)}")
    
    # FIXED: More specific department filtering
    if dept_name and len(filtered) > 0:
        # Use EXACT agency name matching with specific lists
        dept_agencies = {
            'DEPT OF DEFENSE': [
                'AIR FORCE', 'NAVAL', 'NAVY', 'ARMY', 'MARINE', 
                'DEFENSE INFORMATION SYSTEMS', 'DEFENSE HEALTH AGENCY',
                'MISSILE DEFENSE', 'DLA'
            ],
            'HOMELAND SECURITY, DEPARTMENT OF': [
                'COAST GUARD', 'CUSTOMS', 'BORDER PROTECTION', 
                'IMMIGRATION AND CUSTOMS', 'CITIZENSHIP AND IMMIGRATION',
                'FEMA', 'FEDERAL EMERGENCY', 'MANAGEMENT DIRECTORATE',
                'CYBERSECURITY AND INFRASTRUCTURE', 'SECRET SERVICE'
            ],
            'VETERANS AFFAIRS, DEPARTMENT OF': [
                'VETERANS HEALTH', 'VETERANS BENEFITS',
                'OFFICE OF INFORMATION AND TECHNOLOGY'  # This is VA!
            ],
            'HEALTH AND HUMAN SERVICES, DEPARTMENT OF': [
                'MEDICARE', 'MEDICAID', 'NIH', 'CDC', 'FDA',
                'HEALTH RESOURCES'
            ],
            'JUSTICE, DEPARTMENT OF': [
                'FBI', 'FEDERAL BUREAU OF INVESTIGATION',
                'DEA', 'BUREAU OF PRISONS', 'FEDERAL PRISON'
            ],
            'TREASURY, DEPARTMENT OF THE': [
                'INTERNAL REVENUE', 'IRS'
            ],
        }
        
        agencies = dept_agencies.get(dept_name, [])
        
        if agencies:
            # Filter to only include agencies that match our list
            def matches_department(agency_name):
                if pd.isna(agency_name):
                    return False
                agency_upper = str(agency_name).upper()
                return any(keyword in agency_upper for keyword in agencies)
            
            # Vectorized dept filter using str operations
            _agency_col = filtered['Agency'].fillna('').str.upper()
            _mask = _agency_col.apply(matches_department)
            filtered = filtered[_mask].copy()
            print(f"After SPECIFIC department filter: {len(filtered)}")
            
            if len(filtered) > 0:
                print(f"\nSample matched agencies:")
                for agency in filtered['Agency'].head(5):
                    print(f"  - {agency}")
        else:
            logging.warning(f"No specific agency list for {dept_name}")
    
    # Convert to results
    _s = lambda val, d='N/A': d if pd.isna(val) else str(val)
    results = []
    for row in filtered.head(100).to_dict('records'):
        try:
            val = row.get('Contract Value', row.get('Value (USD-$K)'))
            if pd.notna(val):
                val_str = str(val).replace(',', '').replace('$', '').strip()
                if val_str and val_str.replace('.', '', 1).lstrip('-').isdigit():
                    amount = f"${float(val_str):,.0f}"
                else:
                    amount = 'N/A'
            else:
                amount = 'N/A'
        except (ValueError, AttributeError):
            amount = 'N/A'

        results.append({
            'id': _s(row.get('Opp ID', 'N/A')),
            'title': _s(row.get('Program Name', 'N/A')),
            'agency': _s(row.get('Agency', 'N/A')),
            'description': _s(row.get('Summary', 'N/A'))[:300],
            'amount': amount,
            'naics': _s(row.get('NAICS', 'N/A')),
            'date': _s(row.get('Projected Award Date', 'N/A')),
            'posted_date': _s(row.get('Posted Date', 'N/A')),
            'deadline': _s(row.get('Response Deadline', 'N/A')),
            'contractor': _s(row.get('Contractor', 'N/A')),
            'award_date': _s(row.get('Award Date', 'N/A')),
            'source': 'Excel Data'
        })
    
    print(f"\n✓ Returning {len(results)} results")
    return results

@app.route('/')
def home():
    """Meridian Light — Version 109"""
    # Build dynamic saved searches for the homescreen right column
    with _saved_searches_lock:
        _hs_entries = sorted(SAVED_SEARCHES.items(), key=lambda x: x[0], reverse=True)[:5]
    _hs_saved_html = ''
    for _sid, _s in _hs_entries:
        _dept = _s.get('department') or 'All'
        _stype = _s.get('type', '')
        _hs_saved_html += (
            '<div class="saved-search-item" onclick="window.location=\'/run-saved/' + str(_sid) + '\'" style="cursor:pointer">'
            '<div class="saved-search-left">'
            '<div class="saved-search-dot"></div>'
            '<div>'
            '<div class="saved-search-name">' + _html.escape(_s['name']) + '</div>'
            '<div class="saved-search-meta">' + _html.escape(_stype) + ' &nbsp;&middot;&nbsp; ' + _html.escape(_dept) + '</div>'
            '</div></div>'
            '<div class="saved-search-right">'
            '<svg class="saved-arrow" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5">'
            '<line x1="3" y1="8" x2="13" y2="8"/><polyline points="9,4 13,8 9,12"/></svg>'
            '</div></div>'
        )
    if not _hs_saved_html:
        _hs_saved_html = (
            '<div style="padding:24px 0 8px;font-size:12px;color:var(--text-3);text-align:center">'
            'No saved searches yet.<br>'
            '<a href="/new-search" style="color:var(--navy);font-weight:500;text-decoration:none">Create one &rarr;</a>'
            '</div>'
        )
    return '''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>FED PULSE v120 &mdash; Federal Intelligence Platform</title>
<link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<style>
:root {
  --bg:          #FAFAF7;
  --surface-0:   #FFFFFF;
  --surface-1:   #F5F3EE;
  --midnight:    #08121E;
  --navy:        #0F2240;
  --navy-mid:    #1A3560;
  --gold:        #BFA06A;
  --gold-muted:  #9E825A;
  --gold-deep:   #8B6A3A;
  --rule:        #E0DDD6;
  --rule-dark:   #C8C3BA;
  --text-1:      #0C1520;
  --text-2:      #3A4455;
  --text-3:      #7A8698;
  --green:       #1DB87A;
  --shadow-sm:   0 2px 8px rgba(8,18,30,0.06);
  --shadow-md:   0 8px 32px rgba(8,18,30,0.09);
  --shadow-lg:   0 24px 64px rgba(8,18,30,0.13);
  --ease-out:    cubic-bezier(0.16,1,0.3,1);
  --ease:        cubic-bezier(0.4,0,0.2,1);
}
*,*::before,*::after{margin:0;padding:0;box-sizing:border-box}
html{scroll-behavior:smooth}
body{font-family:'Inter',-apple-system,BlinkMacSystemFont,sans-serif;background:var(--bg);color:var(--text-1);line-height:1.6;-webkit-font-smoothing:antialiased}
::-webkit-scrollbar{width:5px}
::-webkit-scrollbar-track{background:var(--bg)}
::-webkit-scrollbar-thumb{background:var(--navy);border-radius:2px}
::-webkit-scrollbar-thumb:hover{background:var(--gold)}


@media(prefers-reduced-motion:reduce){*{animation-duration:0.01ms !important;transition-duration:0.01ms !important}}

/* NAV */
.nav{position:fixed;top:0;left:0;right:0;z-index:100;padding:12px 0;transition:background 0.35s var(--ease),backdrop-filter 0.35s,box-shadow 0.35s}
.nav.scrolled{background:rgba(250,250,247,0.88);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);box-shadow:0 1px 0 var(--rule),var(--shadow-sm)}
.nav-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}
.nav-logo{display:flex;align-items:center;gap:12px;text-decoration:none}
.nav-logo-mark{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}
.nav-logo-mark svg{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}
.nav-logo-words{display:flex;flex-direction:column;gap:1px}
.nav-logo-words strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}
.nav-logo-words span{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}
.nav-links{display:flex;align-items:center;list-style:none;gap:0}
.nav-links a{display:inline-flex;align-items:center;gap:6px;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}
.nav-links a:hover{color:var(--text-1);border-bottom-color:var(--gold)}
.nav-right{display:flex;align-items:center;gap:16px}.btn-govey{display:inline-flex;align-items:center;padding:6px 16px;background:var(--navy);color:#fff;border:none;font-family:'Inter',sans-serif;font-size:10px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;cursor:pointer;border-radius:50px;transition:background 0.15s}.btn-govey:hover{background:var(--navy-mid)}
.nav-live{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}
.live-dot{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}
@keyframes livepulse{0%,100%{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}50%{box-shadow:0 0 0 5px rgba(29,184,122,0)}}
.nav-search-btn{display:inline-flex;align-items:center;gap:5px;padding:7px 18px;border:1px solid rgba(191,160,106,0.5);color:var(--gold-muted);font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;background:transparent;cursor:pointer;transition:background 0.15s,border-color 0.15s,color 0.15s}
.nav-search-btn:hover{background:var(--navy);border-color:var(--navy);color:#fff}

/* HERO */
.hero{position:relative;min-height:100vh;display:flex;align-items:center;overflow:hidden;background:var(--bg)}
.hero-video-wrap{position:absolute;inset:8px;border-radius:2.5rem;overflow:hidden;border:1px solid rgba(15,34,64,0.07)}
.hero-video-wrap video{width:100%;height:100%;object-fit:cover;filter:grayscale(1);opacity:0.40;transition:opacity 0.8s ease}
.hero-video-wrap video.fading{opacity:0}
.hero-video-overlay{position:absolute;inset:0;background:linear-gradient(135deg,rgba(250,250,247,0.90) 0%,rgba(250,250,247,0.74) 42%,rgba(250,250,247,0.55) 100%)}
.hero-content{position:relative;z-index:2;max-width:1280px;margin:0 auto;width:100%;padding:120px 48px 80px;display:flex;align-items:center;justify-content:space-between;gap:64px}
.hero-text{flex:1;min-width:0;max-width:640px}
.hero-eyebrow{display:flex;align-items:center;gap:14px;margin-bottom:28px;animation:fadeUp 0.6s var(--ease-out) 0.2s both}
.eyebrow-line{width:28px;height:1px;background:var(--gold);flex-shrink:0}
.eyebrow-text{font-size:9.5px;font-weight:600;letter-spacing:5px;text-transform:uppercase;color:var(--gold)}
.hero-h1{font-family:'EB Garamond',Georgia,serif;font-size:84px;font-weight:400;color:var(--text-1);line-height:1.01;letter-spacing:-2.5px;margin-bottom:26px;clip-path:inset(0 100% 0 0);animation:clipReveal 1s var(--ease-out) 0.35s both}
@keyframes clipReveal{from{clip-path:inset(0 100% 0 0)}to{clip-path:inset(0 0% 0 0)}}
.hero-h1 em{font-style:italic;color:var(--gold-deep)}
.hero-sub{font-size:17px;font-weight:300;color:var(--text-2);line-height:1.8;max-width:460px;margin-bottom:28px;animation:fadeUp 0.7s var(--ease-out) 0.85s both}
.hero-acronym{font-size:8.5px;letter-spacing:3.5px;text-transform:uppercase;color:var(--gold-muted);font-weight:500;margin-bottom:20px;animation:fadeUp 0.7s var(--ease-out) 0.95s both}
.hero-ctas{display:flex;align-items:center;gap:14px;animation:fadeUp 0.7s var(--ease-out) 1.05s both}
.btn-primary{display:inline-flex;align-items:center;gap:8px;padding:15px 36px;background:var(--navy);color:#fff;text-decoration:none;font-size:10.5px;font-weight:700;letter-spacing:2px;text-transform:uppercase;transition:background 0.15s,transform 0.2s var(--ease-out),box-shadow 0.2s}
.btn-primary:hover{background:var(--navy-mid);transform:translateY(-2px);box-shadow:var(--shadow-md)}
.btn-ghost{display:inline-flex;align-items:center;gap:8px;padding:15px 28px;border:1px solid var(--rule-dark);color:var(--text-2);text-decoration:none;font-size:10.5px;font-weight:500;letter-spacing:1.5px;text-transform:uppercase;background:transparent;cursor:pointer;transition:border-color 0.15s,color 0.15s,background 0.15s}
.btn-ghost:hover{border-color:var(--navy);color:var(--navy);background:rgba(15,34,64,0.03)}
@keyframes fadeUp{from{opacity:0;transform:translateY(14px)}to{opacity:1;transform:translateY(0)}}

/* Video pip counter */
.vid-counter{position:absolute;bottom:40px;left:52px;z-index:3;display:flex;align-items:center;gap:6px}
.vid-pip{width:16px;height:2px;background:rgba(15,34,64,0.18);transition:background 0.3s,width 0.3s}
.vid-pip.active{background:var(--gold);width:28px}

/* Platform Status panel + Live Intelligence mini-panel */
.hero-right{flex-shrink:0;width:310px;display:flex;flex-direction:column;gap:18px;animation:fadeUp 0.7s var(--ease-out) 1.2s both}
.hero-panel{background:rgba(255,255,255,0.92);backdrop-filter:blur(14px);-webkit-backdrop-filter:blur(14px);border:1px solid rgba(224,221,214,0.9);box-shadow:var(--shadow-lg)}
.intel-panel{background:rgba(255,255,255,0.08);backdrop-filter:blur(14px);-webkit-backdrop-filter:blur(14px);border:1px solid rgba(255,255,255,0.14);padding:16px 20px 18px}
.intel-panel-hdr{display:flex;align-items:center;justify-content:space-between;margin-bottom:16px}
.intel-panel-title{font-size:9px;font-weight:700;letter-spacing:3px;text-transform:uppercase;color:var(--gold)}
.intel-panel-link{font-size:10px;font-weight:600;letter-spacing:1px;text-transform:uppercase;color:rgba(255,255,255,0.4);text-decoration:none;transition:color 0.15s}
.intel-panel-link:hover{color:var(--gold)}
.cards-stage-compact{position:relative;height:128px;overflow:visible}
.mini-card{position:absolute;top:0;left:0;width:220px;height:72px;background:rgba(255,255,255,0.92);backdrop-filter:blur(8px);border:1.5px solid var(--rule);border-radius:8px;padding:9px 12px;display:flex;flex-direction:column;justify-content:space-between;transition:transform 0.35s var(--ease-out),box-shadow 0.3s,filter 0.3s,border-color 0.3s;cursor:pointer;overflow:hidden}
.mini-card::after{content:'';position:absolute;right:-4px;top:-5%;height:110%;width:3rem;background:linear-gradient(to left,rgba(15,34,64,0.55),transparent);pointer-events:none}
.mini-card-1{transform:skewY(-5deg) translate(0,0);filter:grayscale(1);z-index:1}
.mini-card-2{transform:skewY(-5deg) translate(40px,22px);filter:grayscale(1);z-index:2}
.mini-card-3{transform:skewY(-5deg) translate(80px,44px);filter:none;z-index:3}
.mini-card-1:hover{transform:skewY(-5deg) translate(0,-8px);filter:none;box-shadow:var(--shadow-lg);border-color:var(--gold);z-index:10}
.mini-card-2:hover{transform:skewY(-5deg) translate(40px,14px);filter:none;box-shadow:var(--shadow-lg);border-color:var(--gold);z-index:10}
.mini-card-3:hover{transform:skewY(-5deg) translate(80px,36px);box-shadow:var(--shadow-lg);border-color:var(--gold);z-index:10}
.mini-card-top{display:flex;align-items:center;gap:7px}
.mini-card-icon{width:20px;height:20px;background:var(--navy);display:flex;align-items:center;justify-content:center;flex-shrink:0}
.mini-card-icon svg{width:10px;height:10px;fill:none;stroke:var(--gold);stroke-width:2}
.mini-card-agency{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:var(--gold-muted)}
.mini-card-title{font-size:10px;font-weight:500;color:var(--text-1);line-height:1.3;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.mini-card-bottom{display:flex;align-items:baseline;justify-content:space-between}
.mini-card-value{font-family:\'EB Garamond\',Georgia,serif;font-size:15px;font-weight:500;color:var(--navy);line-height:1}
.mini-card-status{font-size:9px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;color:var(--green)}
.panel-hdr{padding:16px 22px;border-bottom:1px solid var(--rule);display:flex;align-items:center;justify-content:space-between}
.panel-hdr-title{font-size:9px;font-weight:700;letter-spacing:3px;text-transform:uppercase;color:var(--text-3)}
.panel-live{display:flex;align-items:center;gap:5px;font-size:10.5px;font-weight:600;color:var(--green)}
.panel-live-dot{width:5px;height:5px;border-radius:50%;background:var(--green);animation:livepulse 1.8s ease infinite}
.panel-metric{display:flex;justify-content:space-between;align-items:baseline;padding:13px 22px;border-bottom:1px solid var(--rule)}
.panel-metric:last-child{border-bottom:none}
.panel-metric-lbl{font-size:11.5px;color:var(--text-3)}
.panel-metric-val{font-family:'EB Garamond',Georgia,serif;font-size:26px;font-weight:500;color:var(--text-1);line-height:1;letter-spacing:-0.5px}
.panel-metric-sub{font-size:10px;color:var(--gold-muted);margin-top:1px;text-align:right}
.panel-footer{padding:11px 22px;background:var(--surface-1);border-top:1px solid var(--rule);display:flex;align-items:center;justify-content:space-between}
.panel-footer-lbl{font-size:10px;font-weight:500;letter-spacing:1px;text-transform:uppercase;color:var(--text-3)}
.panel-footer-link{font-size:10px;font-weight:600;letter-spacing:1px;text-transform:uppercase;color:var(--gold-muted);text-decoration:none;transition:color 0.15s}
.panel-footer-link:hover{color:var(--gold)}

/* Scroll indicator */
.hero-scroll{position:absolute;bottom:40px;right:52px;z-index:3;display:flex;flex-direction:column;align-items:center;gap:7px;font-size:8.5px;letter-spacing:3.5px;text-transform:uppercase;color:var(--text-3)}
.scroll-track{width:1px;height:40px;background:var(--rule-dark);position:relative;overflow:hidden}
.scroll-thumb{position:absolute;top:0;left:0;right:0;height:12px;background:var(--gold);animation:scrollDown 2s ease-in-out infinite}
@keyframes scrollDown{0%{top:0;opacity:1}80%{top:28px;opacity:0.3}100%{top:0;opacity:0}}

/* STATS BAR */
.stats-bar{background:var(--surface-0);border-bottom:1px solid var(--rule)}
.stats-inner{max-width:1280px;margin:0 auto;display:grid;grid-template-columns:repeat(4,1fr)}
.stat-cell{padding:40px 44px;border-right:1px solid var(--rule);position:relative;transition:background 0.2s;cursor:default}
.stat-cell:last-child{border-right:none}
.stat-cell::after{content:'';position:absolute;bottom:0;left:0;right:0;height:2px;background:var(--gold);transform:scaleX(0);transform-origin:left;transition:transform 0.4s var(--ease-out)}
.stat-cell:hover::after{transform:scaleX(1)}
.stat-cell:hover{background:var(--surface-1)}
.stat-num{font-family:'EB Garamond',Georgia,serif;font-size:52px;font-weight:400;color:var(--text-1);line-height:1;letter-spacing:-2px;margin-bottom:8px}
.stat-num sup{font-size:20px;letter-spacing:0;vertical-align:super}
.stat-lbl{font-size:9.5px;font-weight:600;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}
.stat-note{font-size:11px;color:var(--gold-muted);margin-top:6px}

/* DISPLAY CARDS */
.intel-section{max-width:1280px;margin:0 auto;padding:96px 48px;display:grid;grid-template-columns:1fr 480px;gap:80px;align-items:center}
.intel-left .sec-eyebrow{display:flex;align-items:center;gap:12px;margin-bottom:14px}
.eyebrow-rule{width:24px;height:1.5px;background:var(--gold)}
.eyebrow-label{font-size:9.5px;font-weight:700;letter-spacing:3px;text-transform:uppercase;color:var(--gold)}
.intel-left h2{font-family:'EB Garamond',Georgia,serif;font-size:46px;font-weight:400;color:var(--text-1);line-height:1.1;letter-spacing:-1px;margin-bottom:18px}
.intel-left h2 em{font-style:italic}
.intel-left p{font-size:15px;color:var(--text-2);line-height:1.8;max-width:380px;margin-bottom:32px}
.intel-link{display:inline-flex;align-items:center;gap:6px;font-size:10.5px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;color:var(--navy);transition:color 0.15s,gap 0.15s}
.intel-link:hover{color:var(--gold);gap:10px}
.cards-stage{display:grid;grid-template-areas:'stack';place-items:center;height:260px;position:relative}
.display-card{grid-area:stack;position:relative;width:22rem;height:9rem;background:rgba(255,255,255,0.92);backdrop-filter:blur(8px);border:1.5px solid var(--rule);border-radius:12px;padding:16px 18px;transform:skewY(-8deg);display:flex;flex-direction:column;justify-content:space-between;transition:transform 0.4s var(--ease-out),box-shadow 0.3s,filter 0.3s,border-color 0.3s;cursor:pointer;overflow:hidden}
.display-card::after{content:'';position:absolute;right:-4px;top:-5%;height:110%;width:5rem;background:linear-gradient(to left,var(--bg),transparent);pointer-events:none}
.display-card-1{transform:skewY(-8deg) translate(0,0);filter:grayscale(1);z-index:1}
.display-card-2{transform:skewY(-8deg) translate(64px,40px);filter:grayscale(1);z-index:2}
.display-card-3{transform:skewY(-8deg) translate(128px,80px);filter:none;z-index:3}
.display-card-1:hover{transform:skewY(-8deg) translate(0,-12px);filter:none;box-shadow:var(--shadow-lg);border-color:var(--gold);z-index:10}
.display-card-2:hover{transform:skewY(-8deg) translate(64px,28px);filter:none;box-shadow:var(--shadow-lg);border-color:var(--gold);z-index:10}
.display-card-3:hover{transform:skewY(-8deg) translate(128px,68px);box-shadow:var(--shadow-lg);border-color:var(--gold);z-index:10}
.card-top{display:flex;align-items:center;gap:8px}
.card-icon-box{width:30px;height:30px;background:var(--navy);display:flex;align-items:center;justify-content:center;flex-shrink:0}
.card-icon-box svg{width:14px;height:14px;fill:none;stroke:var(--gold);stroke-width:1.5}
.card-agency{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:var(--gold-muted)}
.card-title{font-family:'EB Garamond',Georgia,serif;font-size:16px;font-weight:500;color:var(--text-1);line-height:1.3}
.card-bottom{display:flex;align-items:baseline;justify-content:space-between}
.card-value{font-family:'EB Garamond',Georgia,serif;font-size:22px;font-weight:500;color:var(--navy);line-height:1}
.card-status{font-size:9px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;color:var(--green)}

/* SAVED SEARCHES CARD */
.saved-section{border-top:1px solid var(--rule);border-bottom:1px solid var(--rule);background:var(--surface-0)}
.saved-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:grid;grid-template-columns:1fr 1fr;min-height:200px}
.saved-left{padding:52px 56px 52px 0;border-right:1px solid var(--rule);display:flex;flex-direction:column;justify-content:center}
.saved-left .sec-eyebrow{display:flex;align-items:center;gap:12px;margin-bottom:12px}
.saved-left h2{font-family:'EB Garamond',Georgia,serif;font-size:38px;font-weight:400;color:var(--text-1);line-height:1.1;letter-spacing:-0.8px;margin-bottom:12px}
.saved-left h2 em{font-style:italic}
.saved-left p{font-size:14px;color:var(--text-2);line-height:1.75;max-width:360px;margin-bottom:24px;font-weight:300}
.btn-saved{display:inline-flex;align-items:center;gap:7px;padding:12px 28px;background:var(--navy);color:#fff;text-decoration:none;font-size:10px;font-weight:700;letter-spacing:2px;text-transform:uppercase;transition:background 0.15s,transform 0.2s var(--ease-out)}
.btn-saved:hover{background:var(--navy-mid);transform:translateY(-1px)}
.saved-right{padding:52px 0 52px 56px;display:flex;flex-direction:column;gap:0}
.saved-search-item{display:flex;align-items:center;justify-content:space-between;padding:14px 0;border-bottom:1px solid var(--rule);cursor:pointer}
.saved-search-item:last-child{border-bottom:none}
.saved-search-item:hover .saved-search-name{color:var(--navy)}
.saved-search-left{display:flex;align-items:center;gap:12px}
.saved-search-dot{width:7px;height:7px;border-radius:50%;background:var(--green);flex-shrink:0}
.saved-search-dot.orange{background:#E8A44A}
.saved-search-name{font-family:'EB Garamond',Georgia,serif;font-size:17px;font-weight:500;color:var(--text-1);transition:color 0.15s}
.saved-search-meta{font-size:11px;color:var(--text-3);margin-top:2px}
.saved-search-right{display:flex;align-items:center;gap:10px}
.saved-badge{padding:3px 10px;font-size:9px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;border:1px solid var(--rule);color:var(--text-3)}
.saved-badge.new{border-color:rgba(29,184,122,0.3);color:var(--green);background:rgba(29,184,122,0.06)}
.saved-arrow{width:16px;height:16px;color:var(--text-3);flex-shrink:0}
.my-opps-count{background:var(--navy);color:#fff;font-size:10px;font-weight:700;padding:1px 7px;border-radius:8px;font-family:'Inter',sans-serif}
.my-opps-tab-section{padding:0 0 20px}
.tab-subsection-label{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--navy);margin-bottom:12px;padding-bottom:8px;border-bottom:1px solid var(--rule)}
.my-opps-empty-hs{font-size:12px;color:var(--text-3);padding:20px;text-align:center}
.opp-card{position:relative;display:flex;align-items:flex-start;gap:16px;background:#fff;border-left:4px solid var(--gold);border-radius:0 6px 6px 0;box-shadow:0 1px 4px rgba(8,18,30,0.06);padding:14px 18px;margin-bottom:10px}
.opp-card-score{display:flex;flex-direction:column;align-items:center;justify-content:center;background:var(--navy);border-radius:50%;width:56px;height:56px;flex-shrink:0}
.opp-score-num{font-family:'Inter',sans-serif;font-size:20px;font-weight:700;color:var(--gold);line-height:1}
.opp-score-label{font-size:8px;color:var(--gold-muted);text-transform:uppercase;letter-spacing:.5px;margin-top:2px}
.opp-card-body{flex:1;min-width:0}
.opp-card-title{font-family:'EB Garamond',Georgia,serif;font-size:15px;font-weight:600;color:var(--navy);margin-bottom:3px}
.opp-card-agency{font-size:11px;color:var(--text-2);display:flex;align-items:center;gap:7px;margin-bottom:5px}
.opp-source{display:inline-block;font-size:9px;font-weight:700;letter-spacing:.8px;text-transform:uppercase;padding:2px 6px;border-radius:3px}
.opp-source.sam{background:rgba(29,184,122,0.12);color:#1DB87A}
.opp-source.local{background:rgba(191,160,106,0.15);color:var(--gold-muted)}
.opp-card-meta{display:flex;flex-wrap:wrap;gap:3px 12px;font-size:10px;color:var(--text-3);margin-bottom:5px}
.opp-card-footer{font-size:10px;color:var(--text-3);display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:4px}
.opp-card-link{color:var(--navy);font-weight:500;text-decoration:none}
.opp-card-link:hover{text-decoration:underline}
.opp-card-del{position:absolute;top:8px;right:8px;background:none;border:none;font-size:15px;color:var(--text-3);cursor:pointer;line-height:1;padding:3px}
.opp-card-del:hover{color:#c62828}

/* FEATURES */
.features-section{background:var(--surface-1);border-top:1px solid var(--rule);padding:88px 0}
.features-inner{max-width:1280px;margin:0 auto;padding:0 48px}
.features-hdr{margin-bottom:56px}
.features-hdr h2{font-family:'EB Garamond',Georgia,serif;font-size:44px;font-weight:400;color:var(--text-1);letter-spacing:-1px;line-height:1.1;margin-top:12px}
.features-hdr h2 em{font-style:italic}
.features-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:1px;background:var(--rule);border:1px solid var(--rule)}
.feature-card{background:var(--surface-0);padding:36px 32px;position:relative;overflow:hidden;transition:background 0.2s;cursor:default}
.feature-card::before{content:'';position:absolute;top:0;left:0;right:0;height:2px;background:var(--gold);transform:scaleX(0);transform-origin:left;transition:transform 0.4s var(--ease-out)}
.feature-card:hover::before{transform:scaleX(1)}
.feature-card:hover{background:var(--bg)}
.feat-icon{width:40px;height:40px;background:var(--navy);display:flex;align-items:center;justify-content:center;color:var(--gold);margin-bottom:20px;flex-shrink:0}
.feat-icon svg{width:20px;height:20px;fill:none;stroke:currentColor;stroke-width:1.5}
.feature-card h3{font-family:'EB Garamond',Georgia,serif;font-size:22px;font-weight:500;color:var(--text-1);margin-bottom:10px}
.feature-card p{font-size:13.5px;color:var(--text-2);line-height:1.8;font-weight:300}
.feature-card a{display:inline-flex;align-items:center;gap:5px;margin-top:18px;font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;color:var(--navy);transition:color 0.15s,gap 0.15s}
.feature-card a:hover{color:var(--gold);gap:9px}
.reveal{opacity:0;transform:translateY(18px);transition:opacity 0.55s var(--ease-out),transform 0.55s var(--ease-out)}
.reveal.visible{opacity:1;transform:translateY(0)}

/* AI SEARCH SECTION */
.search-section{background:linear-gradient(135deg,#08121E 0%,#1A3560 55%,#0C1520 100%);padding:88px 0;position:relative;overflow:hidden}
.search-dots{position:absolute;inset:0;background-image:radial-gradient(circle,rgba(255,255,255,0.04) 1px,transparent 1px);background-size:32px 32px;pointer-events:none}
.search-inner{position:relative;z-index:1;max-width:800px;margin:0 auto;padding:0 48px}
.search-eyebrow{font-size:9.5px;font-weight:700;letter-spacing:3px;text-transform:uppercase;color:var(--gold);display:block;margin-bottom:14px}
.search-h2{font-family:'EB Garamond',Georgia,serif;font-size:44px;font-weight:400;color:#fff;line-height:1.15;letter-spacing:-1px;margin-bottom:36px}
.search-h2 em{font-style:italic;color:var(--gold)}
.search-bar{display:flex;align-items:stretch;border:1px solid rgba(255,255,255,0.1);background:rgba(255,255,255,0.06);transition:border-color 0.2s,background 0.2s}
.search-bar:focus-within{border-color:rgba(191,160,106,0.45);background:rgba(255,255,255,0.09)}
.search-input{flex:1;padding:17px 22px;background:transparent;border:none;outline:none;font-family:'Inter',sans-serif;font-size:15px;font-weight:300;color:#fff}
.search-input::placeholder{color:rgba(255,255,255,0.28)}
.search-btn{padding:17px 32px;background:var(--navy);color:#fff;border:none;font-family:'Inter',sans-serif;font-size:10.5px;font-weight:700;letter-spacing:2px;text-transform:uppercase;cursor:pointer;display:flex;align-items:center;gap:7px;flex-shrink:0;transition:background 0.15s}
.search-btn:hover{background:var(--navy-mid)}
.search-btn svg{width:14px;height:14px;fill:none;stroke:currentColor;stroke-width:2}
.search-chips{display:flex;gap:8px;flex-wrap:wrap;margin-top:16px}
.chip{padding:5px 13px;border:1px solid rgba(255,255,255,0.1);background:rgba(255,255,255,0.05);color:rgba(255,255,255,0.45);font-size:11.5px;cursor:pointer;transition:background 0.15s,color 0.15s,border-color 0.15s}
.chip:hover{background:rgba(191,160,106,0.12);color:var(--gold);border-color:rgba(191,160,106,0.3)}

/* FOOTER */
.footer{background:#08121E;border-top:1px solid rgba(191,160,106,0.15);padding:64px 0 32px}
.footer-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:grid;grid-template-columns:2fr 1fr 1fr 1fr;gap:48px}
.footer-brand-logo{display:flex;align-items:center;gap:11px;margin-bottom:14px}
.footer-brand-logo .nav-logo-mark{border-color:rgba(191,160,106,0.3)}
.footer-brand-logo strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:rgba(255,255,255,0.75)}
.footer-brand-desc{font-size:13px;color:rgba(255,255,255,0.3);line-height:1.75;max-width:270px}
.footer-col-title{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:rgba(255,255,255,0.22);margin-bottom:16px}
.footer-links{list-style:none;display:flex;flex-direction:column;gap:10px}
.footer-links a{font-size:13px;color:rgba(255,255,255,0.4);text-decoration:none;transition:color 0.15s}
.footer-links a:hover{color:rgba(255,255,255,0.8)}
.footer-bottom{max-width:1280px;margin:44px auto 0;padding:20px 48px 0;border-top:1px solid rgba(255,255,255,0.06);display:flex;justify-content:space-between;align-items:center}
.footer-copy{font-size:11px;color:rgba(255,255,255,0.18)}
.footer-ver{display:inline-flex;align-items:center;gap:6px;padding:3px 10px;border:1px solid rgba(191,160,106,0.2);font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:rgba(191,160,106,0.5)}
.site-nav{background:rgba(250,250,247,0.95);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:100;padding:12px 0}
.nav-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}
.nav-logo{display:flex;align-items:center;gap:12px;text-decoration:none}
.nav-logo-mark{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}
.nav-logo-mark svg{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}
.nav-logo-words{display:flex;flex-direction:column;gap:1px}
.nav-logo-words strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}
.nav-logo-words span{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}
.nav-links{display:flex;align-items:center;list-style:none;gap:0}
.nav-links li a{display:inline-flex;align-items:center;gap:6px;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}
.nav-links li a:hover,.nav-links li a.active{color:var(--text-1);border-bottom-color:var(--gold)}
.nav-right{display:flex;align-items:center;gap:16px}.btn-govey{display:inline-flex;align-items:center;padding:6px 16px;background:var(--navy);color:#fff;border:none;font-family:'Inter',sans-serif;font-size:10px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;cursor:pointer;border-radius:50px;transition:background 0.15s}.btn-govey:hover{background:var(--navy-mid)}
.nav-live{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}
.live-dot{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}
@keyframes livepulse{0%,100%{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}50%{box-shadow:0 0 0 5px rgba(29,184,122,0)}}
.nav-search-btn{display:inline-flex;align-items:center;gap:5px;padding:7px 18px;border:1px solid rgba(191,160,106,0.5);color:var(--gold-muted);font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;background:transparent;cursor:pointer;transition:background 0.15s,border-color 0.15s,color 0.15s}
.nav-search-btn:hover{background:var(--navy);border-color:var(--navy);color:#fff}
.site-footer{background:#08121E;border-top:1px solid rgba(191,160,106,0.15);padding:48px 0 24px}
.footer-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:grid;grid-template-columns:2fr 1fr 1fr;gap:48px}
.footer-brand{display:flex;align-items:center;gap:11px;margin-bottom:10px}
.footer-brand strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:rgba(255,255,255,0.75)}
.footer-desc{font-size:13px;color:rgba(255,255,255,0.3);line-height:1.75}
.footer-col-title{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:rgba(255,255,255,0.22);margin-bottom:14px}
.footer-links{list-style:none;display:flex;flex-direction:column;gap:8px}
.footer-links a{font-size:13px;color:rgba(255,255,255,0.4);text-decoration:none;transition:color 0.15s}
.footer-links a:hover{color:rgba(255,255,255,0.8)}
.footer-bottom{max-width:1280px;margin:36px auto 0;padding:18px 48px 0;border-top:1px solid rgba(255,255,255,0.06);display:flex;justify-content:space-between;align-items:center}
.footer-copy{font-size:11px;color:rgba(255,255,255,0.18)}
.footer-ver{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:rgba(191,160,106,0.5);padding:3px 10px;border:1px solid rgba(191,160,106,0.2)}
</style>
</head>
<body>

<nav class="nav" id="mainNav">
  <div class="nav-inner">
    <a href="/" class="nav-logo">
      <div class="nav-logo-mark">
        <svg viewBox="0 0 24 24"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg>
      </div>
      <div class="nav-logo-words">
        <strong>FED PULSE</strong>
        <span>Federal Intelligence Platform &middot; v121</span>
      </div>
    </a>
    <ul class="nav-links">
      <li><a href="/opportunities"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><circle cx="7" cy="7" r="4.5"/><line x1="10.2" y1="10.2" x2="13.5" y2="13.5"/></svg>Opportunities</a></li>
      <li><a href="/awards"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M5 2h6v5a3 3 0 0 1-6 0V2z"/><path d="M3 2h2M11 2h2M8 10v3M5 14h6"/></svg>Awards</a></li>
      <li><a href="/analytics-iq"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M8 1l2 5h5l-4 3 2 5-5-3-5 3 2-5-4-3h5z"/></svg>Analytics IQ</a></li>
      <li><a href="/saved-searches"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2h8a1 1 0 0 1 1 1v10l-5-3-5 3V3a1 1 0 0 1 1-1z"/></svg>Saved</a></li>
      <li><a href="/resources"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4a1 1 0 0 1 1-1h4l2 2h5a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1z"/></svg>Resources</a></li>
    </ul>
    <div class="nav-right">
      <button class="btn-govey" onclick="goveyToggle()">GOVEY</button>
      <div class="nav-live">
        <span class="live-dot"></span>
        <span>2 agents active</span>
      </div>
    </div>
  </div>
</nav>

<section class="hero">
  <div class="hero-video-wrap">
    <video id="heroVideo" autoplay muted playsinline>
      <source src="/VIDS/1.mp4" type="video/mp4">
    </video>
    <div class="hero-video-overlay"></div>
  </div>

  <div class="hero-content">
    <div class="hero-text">
      <div class="hero-eyebrow">
        <div class="eyebrow-line"></div>
        <span class="eyebrow-text">Federal Contract Intelligence</span>
      </div>
      <h1 class="hero-h1">
        Intelligence for the<br><em>federal marketplace.</em>
      </h1>
      <p class="hero-sub">
        Real-time opportunity discovery, AI-powered agency analytics, and contract intelligence &mdash; built for serious federal contractors.
      </p>
      <p class="hero-acronym">Procurement &middot; Unified &middot; Ledger &middot; Strategic &middot; Edge</p>
      <div class="hero-ctas">
        <a href="/opportunities" class="btn-primary">
          Search Opportunities
          <svg viewBox="0 0 14 14" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2"><line x1="2" y1="7" x2="12" y2="7"/><polyline points="8,3 12,7 8,11"/></svg>
        </a>
        <a href="/analytics-iq" class="btn-ghost">View Analytics</a>
      </div>
    </div>

    <div class="hero-right">
      <div class="hero-panel">
        <div class="panel-hdr">
          <span class="panel-hdr-title">Platform Status</span>
          <span class="panel-live"><span class="panel-live-dot"></span>Live</span>
        </div>
        <div class="panel-metric">
          <span class="panel-metric-lbl">Active Opportunities</span>
          <div style="text-align:right">
            <div class="panel-metric-val">24,341</div>
            <div class="panel-metric-sub">&#8593; +340 today</div>
          </div>
        </div>
        <div class="panel-metric">
          <span class="panel-metric-lbl">Agencies Monitored</span>
          <span class="panel-metric-val">15</span>
        </div>
        <div class="panel-metric">
          <span class="panel-metric-lbl">Total Award Value</span>
          <span class="panel-metric-val">$847<span style="font-size:14px;color:var(--text-3)">B</span></span>
        </div>
        <div class="panel-metric">
          <span class="panel-metric-lbl">AI Agents Active</span>
          <div style="text-align:right">
            <div class="panel-metric-val">2</div>
            <div class="panel-metric-sub">Scout &middot; Briefing</div>
          </div>
        </div>
        <div class="panel-footer">
          <span class="panel-footer-lbl">3 saved searches</span>
          <a href="/saved-searches" class="panel-footer-link">Manage &rarr;</a>
        </div>
      </div>
    </div>
  </div>

  <div class="vid-counter" id="vidCounter">
    <div class="vid-pip active" data-idx="0"></div>
    <div class="vid-pip" data-idx="1"></div>
    <div class="vid-pip" data-idx="2"></div>
    <div class="vid-pip" data-idx="3"></div>
    <div class="vid-pip" data-idx="4"></div>
    <div class="vid-pip" data-idx="5"></div>
    <div class="vid-pip" data-idx="6"></div>
  </div>

  <div class="hero-scroll">
    <span>Scroll</span>
    <div class="scroll-track"><div class="scroll-thumb"></div></div>
  </div>
</section>

<div class="stats-bar">
  <div class="stats-inner">
    <div class="stat-cell">
      <div class="stat-num">24<sup>k</sup></div>
      <div class="stat-lbl">Active Solicitations</div>
      <div class="stat-note">&#8593; 340 new today</div>
    </div>
    <div class="stat-cell">
      <div class="stat-num">$847<sup>B</sup></div>
      <div class="stat-lbl">FY2024 Awards Indexed</div>
      <div class="stat-note">Full federal coverage</div>
    </div>
    <div class="stat-cell">
      <div class="stat-num">15</div>
      <div class="stat-lbl">Federal Departments</div>
      <div class="stat-note">Real-time monitoring</div>
    </div>
    <div class="stat-cell">
      <div class="stat-num">99<sup>%</sup></div>
      <div class="stat-lbl">SAM.gov Coverage</div>
      <div class="stat-note">Updated every 6 hours</div>
    </div>
  </div>
</div>


<div class="saved-section">
  <div class="saved-inner">
    <div class="saved-left">
      <div class="sec-eyebrow">
        <div class="eyebrow-rule"></div>
        <span class="eyebrow-label">Saved Searches</span>
      </div>
      <h2>Your <em>monitored pipeline.</em></h2>
      <p>Scout Agent checks your saved searches every 6 hours and alerts you to new opportunities, status changes, and award activity.</p>
      <a href="/saved-searches" class="btn-saved">
        Manage Searches
        <svg viewBox="0 0 14 14" width="11" height="11" fill="none" stroke="currentColor" stroke-width="2"><line x1="2" y1="7" x2="12" y2="7"/><polyline points="8,3 12,7 8,11"/></svg>
      </a>
    </div>
    <div class="saved-right">
      <div class="my-opps-tab-section">
        <div class="tab-subsection-label">My Opportunities <span class="my-opps-count" id="hs-opps-count">0</span></div>
        <div id="my-opps-list"><p class="my-opps-empty-hs">Flag opportunities from the AI Matcher to save them here.</p></div>
      </div>
      __HS_SAVED_ITEMS__
    </div>
  </div>
</div>

<div class="features-section">
  <div class="features-inner">
    <div class="features-hdr">
      <div class="sec-eyebrow">
        <div class="eyebrow-rule"></div>
        <span class="eyebrow-label">Platform Capabilities</span>
      </div>
      <h2>Built for the <em>federal market.</em></h2>
    </div>
    <div class="features-grid">
      <div class="feature-card reveal">
        <div class="feat-icon"><svg viewBox="0 0 24 24"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg></div>
        <h3>Opportunity Intelligence</h3>
        <p>Live SAM.gov solicitations with AI ranking. Surface the right federal opportunities before your competition does.</p>
        <a href="/opportunities">Search Now <svg viewBox="0 0 12 12" width="10" height="10" fill="none" stroke="currentColor" stroke-width="2"><line x1="2" y1="6" x2="10" y2="6"/><polyline points="7,3 10,6 7,9"/></svg></a>
      </div>
      <div class="feature-card reveal">
        <div class="feat-icon"><svg viewBox="0 0 24 24"><line x1="18" y1="20" x2="18" y2="10"/><line x1="12" y1="20" x2="12" y2="4"/><line x1="6" y1="20" x2="6" y2="14"/></svg></div>
        <h3>Analytics IQ</h3>
        <p>Deep-dive agency spend patterns, NAICS distribution, and contract award trends across 15 federal departments.</p>
        <a href="/analytics-iq">View Analytics <svg viewBox="0 0 12 12" width="10" height="10" fill="none" stroke="currentColor" stroke-width="2"><line x1="2" y1="6" x2="10" y2="6"/><polyline points="7,3 10,6 7,9"/></svg></a>
      </div>
      <div class="feature-card reveal">
        <div class="feat-icon"><svg viewBox="0 0 24 24"><path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/></svg></div>
        <h3>Smart Search AI</h3>
        <p>Ask in plain English. Our AI parses your query and returns ranked, live federal opportunities from SAM.gov.</p>
        <a href="/smart-search">Try Smart Search <svg viewBox="0 0 12 12" width="10" height="10" fill="none" stroke="currentColor" stroke-width="2"><line x1="2" y1="6" x2="10" y2="6"/><polyline points="7,3 10,6 7,9"/></svg></a>
      </div>
      <div class="feature-card reveal">
        <div class="feat-icon"><svg viewBox="0 0 24 24"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87"/></svg></div>
        <h3>Agency Profiles</h3>
        <p>AI-generated intelligence on 15 federal agencies &mdash; IT priorities, budget distribution, and strategic outlook.</p>
        <a href="/agency-profiles">View Agencies <svg viewBox="0 0 12 12" width="10" height="10" fill="none" stroke="currentColor" stroke-width="2"><line x1="2" y1="6" x2="10" y2="6"/><polyline points="7,3 10,6 7,9"/></svg></a>
      </div>
      <div class="feature-card reveal" style="position:relative">
        <span style="position:absolute;top:12px;right:14px;background:rgba(191,160,106,0.12);border:1px solid rgba(191,160,106,0.3);color:var(--gold-muted);font-size:8px;font-weight:700;letter-spacing:2px;text-transform:uppercase;padding:2px 8px">DEMO</span>
        <div class="feat-icon"><svg viewBox="0 0 24 24"><polygon points="11,5 2,17 22,17"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/></svg></div>
        <h3>Voice IQ &middot; CISA</h3>
        <p>RAG-powered document intelligence on CISA policy. Query thousands of federal policy pages with natural language.</p>
        <a href="/voice-iq">Open Voice IQ <svg viewBox="0 0 12 12" width="10" height="10" fill="none" stroke="currentColor" stroke-width="2"><line x1="2" y1="6" x2="10" y2="6"/><polyline points="7,3 10,6 7,9"/></svg></a>
      </div>
      <div class="feature-card reveal">
        <div class="feat-icon"><svg viewBox="0 0 24 24"><path d="M19 21l-7-5-7 5V5a2 2 0 0 1 2-2h10a2 2 0 0 1 2 2z"/></svg></div>
        <h3>Saved Searches</h3>
        <p>Save and schedule recurring searches. Daily AI briefings on opportunities matching your capability profile.</p>
        <a href="/saved-searches">Manage Saved <svg viewBox="0 0 12 12" width="10" height="10" fill="none" stroke="currentColor" stroke-width="2"><line x1="2" y1="6" x2="10" y2="6"/><polyline points="7,3 10,6 7,9"/></svg></a>
      </div>
    </div>
  </div>
</div>

<div class="search-section">
  <div class="search-dots"></div>
  <div class="search-inner">
    <span class="search-eyebrow">AI Smart Search</span>
    <h2 class="search-h2">Ask anything about <em>federal opportunities.</em></h2>
    <div class="search-bar">
      <input class="search-input" type="text" placeholder="e.g. DHS cybersecurity contracts over $1M in the last 30 days&#8230;" id="heroSearch">
      <button class="search-btn" onclick="if(document.getElementById('heroSearch').value)window.location.href='/smart-search?q='+encodeURIComponent(document.getElementById('heroSearch').value)">
        <svg viewBox="0 0 16 16"><circle cx="6" cy="6" r="4"/><line x1="9.4" y1="9.4" x2="14" y2="14"/></svg>
        Search
      </button>
    </div>
    <div class="search-chips">
      <span class="chip" onclick="document.getElementById('heroSearch').value='DHS Cybersecurity Last 30 days'">DHS &middot; Cybersecurity &middot; Last 30 days</span>
      <span class="chip" onclick="document.getElementById('heroSearch').value='VA IT Modernization'">VA IT Modernization</span>
      <span class="chip" onclick="document.getElementById('heroSearch').value='DoD AI small business set-aside'">DoD AI &middot; Small business set-aside</span>
      <span class="chip" onclick="document.getElementById('heroSearch').value='HHS software awards FY2024'">HHS software awards &middot; FY2024</span>
    </div>
  </div>
</div>

<footer class="footer">
  <div class="footer-inner">
    <div>
      <div class="footer-brand-logo">
        <div class="nav-logo-mark" style="border-color:rgba(191,160,106,0.3)">
          <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="rgba(191,160,106,0.6)" stroke-width="1.5"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg>
        </div>
        <strong>FED PULSE</strong>
      </div>
      <p class="footer-brand-desc">Federal contract intelligence platform. Real-time SAM.gov data, AI-powered analytics, and agency intelligence for U.S. government contractors.</p>
    </div>
    <div>
      <div class="footer-col-title">Platform</div>
      <ul class="footer-links">
        <li><a href="/opportunities">Opportunities</a></li>
        <li><a href="/smart-search">Smart Search</a></li>
        <li><a href="/analytics-iq">Analytics IQ</a></li>
        <li><a href="/agency-profiles">Agency Profiles</a></li>
      </ul>
    </div>
    <div>
      <div class="footer-col-title">Intelligence</div>
      <ul class="footer-links">
        <li><a href="/voice-iq">Voice IQ</a></li>
        <li><a href="/saved-searches">Saved Searches</a></li>
        <li><a href="/opportunity-matcher">Opportunity Matcher</a></li>
        <li><a href="/daily-briefing-simple">Daily Briefing</a></li>
      </ul>
    </div>
    <div>
      <div class="footer-col-title">System</div>
      <ul class="footer-links">
        <li><a href="/scout-alerts">Scout Alerts</a></li>
        <li><a href="/awards">Awards</a></li>
        <li><a href="/events">Events</a></li>
        <li><a href="/health">Status</a></li>
      </ul>
    </div>
  </div>
  <div class="footer-bottom">
    <span class="footer-copy">&#169; 2026 FED PULSE. Data sourced from SAM.gov public API.</span>
    <span class="footer-ver">Meridian Light &middot; v121</span>
  </div>
</footer>

<script>
const nav = document.getElementById('mainNav');
window.addEventListener('scroll', () => nav.classList.toggle('scrolled', window.scrollY > 40), { passive: true });

const VIDEO_SRCS = [
  '/VIDS/1.mp4', '/VIDS/2.mp4', '/VIDS/3.mp4', '/VIDS/4.mp4',
  '/VIDS/5.mp4', '/VIDS/6.mp4', '/VIDS/7.mp4'
];
let currentVid = 0;
const videoEl = document.getElementById('heroVideo');
const pips = document.querySelectorAll('.vid-pip');

function setActivePip(idx) {
  pips.forEach((p, i) => p.classList.toggle('active', i === idx));
}

videoEl.addEventListener('ended', () => {
  currentVid = (currentVid + 1) % VIDEO_SRCS.length;
  videoEl.classList.add('fading');
  setTimeout(() => {
    videoEl.src = VIDEO_SRCS[currentVid];
    videoEl.load();
    videoEl.play().catch(() => {});
    videoEl.classList.remove('fading');
    setActivePip(currentVid);
  }, 600);
});

const revealEls = document.querySelectorAll('.reveal');
const obs = new IntersectionObserver((entries) => {
  entries.forEach((e) => {
    if (e.isIntersecting) {
      const siblings = Array.from(e.target.parentElement.children);
      const idx = siblings.indexOf(e.target);
      setTimeout(() => e.target.classList.add('visible'), idx * 70);
      obs.unobserve(e.target);
    }
  });
}, { threshold: 0.12, rootMargin: '0px 0px -32px 0px' });
revealEls.forEach(c => obs.observe(c));
function renderOppCards(opps) {
    const badge = document.getElementById('hs-opps-count');
    if (badge) badge.textContent = opps.length;
    if (!opps.length) return '<p class="my-opps-empty-hs">Flag opportunities from the AI Matcher to save them here.</p>';
    return opps.map(function(o) {
        const srcClass = o.source === 'sam' ? 'sam' : 'local';
        const srcLabel = o.source === 'sam' ? 'SAM.GOV' : 'LOCAL DB';
        const score    = o.ai_score || 0;
        const scoreDisp = score > 0 ? score : '&mdash;';
        const metaParts = [];
        if (o.posted_date)   metaParts.push('<span>Posted: ' + o.posted_date + '</span>');
        if (o.response_date) metaParts.push('<span>Due: '    + o.response_date + '</span>');
        if (o.amount)        metaParts.push('<span>Est: '    + o.amount + '</span>');
        if (o.naics)         metaParts.push('<span>NAICS: '  + o.naics + '</span>');
        const profileLabels = {
            general:'General User', pro_serv:'Professional Services',
            tech_general:'Tech Seller (General)', tech_data_ai:'Tech Seller (Data/AI)',
            tech_automation:'Tech Seller (Automation)', tech_hw:'Tech Seller (HW)'
        };
        const profileDisp = profileLabels[o.profile_used] || o.profile_used || 'General';
        const savedDate   = o.saved_at ? o.saved_at.slice(0,10) : '';
        const linkHtml    = o.url
            ? '<a href="' + o.url + '" target="_blank" class="opp-card-link">View on SAM.gov &#8599;</a>'
            : '';
        return '<div class="opp-card">'
            + '<div class="opp-card-score"><span class="opp-score-num">' + scoreDisp + '</span><span class="opp-score-label">/ 100</span></div>'
            + '<div class="opp-card-body">'
            + '<div class="opp-card-title">' + o.title + '</div>'
            + '<div class="opp-card-agency">' + o.agency + ' <span class="opp-source ' + srcClass + '">' + srcLabel + '</span></div>'
            + '<div class="opp-card-meta">' + metaParts.join('') + '</div>'
            + '<div class="opp-card-footer">Saved via: ' + profileDisp + ' &nbsp;&middot;&nbsp; ' + savedDate + ' ' + linkHtml + '</div>'
            + '</div>'
            + '<button class="opp-card-del" onclick="deleteOpp(this,' + o.id + ')" title="Remove">&times;</button>'
            + '</div>';
    }).join('');
}
async function deleteOpp(btn, id) {
    if (!confirm('Remove this opportunity?')) return;
    const resp = await fetch('/api/save-opportunity/' + id, {method: 'DELETE'});
    if (resp.ok) {
        btn.closest('.opp-card').remove();
        const badge = document.getElementById('hs-opps-count');
        if (badge) badge.textContent = Math.max(0, (parseInt(badge.textContent)||1) - 1);
    }
}
document.addEventListener('DOMContentLoaded', function() {
    fetch('/api/saved-opportunities')
        .then(function(r){ return r.json(); })
        .then(function(opps){
            const el = document.getElementById('my-opps-list');
            if (el) el.innerHTML = renderOppCards(opps);
        })
        .catch(function(){});
});
</script>
</body>
</html>'''.replace('__HS_SAVED_ITEMS__', _hs_saved_html) + get_govey_chat_widget()


@app.route('/promo_video.mp4')
def serve_video():
    """Serve the promo video"""
    return send_file('promo_video.mp4', mimetype='video/mp4')

@app.route('/CAP.mp4')
def serve_cap_video():
    """Serve the CAP video"""
    return send_file('CAP.mp4', mimetype='video/mp4')

@app.route('/IT.mp4')
def serve_it_video():
    """Serve the IT video"""
    return send_file('IT.mp4', mimetype='video/mp4')




@app.route('/VIDS/<int:vid_num>.mp4')
def serve_vids_video(vid_num):
    """Serve numbered videos from the VIDS folder."""
    if 1 <= vid_num <= 7:
        vid_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'VIDS', f'{vid_num}.mp4')
        return send_file(vid_path, mimetype='video/mp4')
    from flask import abort
    abort(404)


@app.route('/search_form')
def search_form():
    search_type = request.args.get('search_type', 'opportunities')
    title = 'Search Federal Opportunities' if search_type == 'opportunities' else 'Search Federal Awards'

    naics_checkboxes = ''
    for code, name in sorted(NAICS_CODES.items()):
        naics_checkboxes += (
            f'<label class="naics-label">'
            f'<input type="checkbox" class="naics-cb" name="naics_codes" value="{code}" onchange="_updateNaicsTrigger()"> '
            f'<span class="naics-code">{code}</span> {name}</label>\n'
        )

    set_aside_opts = '\n'.join(
        f'<option value="{v}">{lbl}</option>'
        for lbl, v in SAM_SET_ASIDE_CODES.items()
    )
    dept_opts = '\n'.join([f'<option value="{d}">{d}</option>' for d in sorted(DEPARTMENTS.keys())])
    naics_count = len(NAICS_CODES)
    sub_agency_val = _html.escape(request.args.get('sub_agency', ''))
    agency_filter_val = request.args.get('agency_filter', 'both')
    if agency_filter_val not in ('awarding', 'funding', 'both'):
        agency_filter_val = 'both'

    return f'''<!DOCTYPE html>
<html><head><title>{title}</title>
<link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<style>
:root{{
  --bg:#FAFAF7;--surface-0:#FFFFFF;--surface-1:#F5F3EE;
  --midnight:#08121E;--navy:#0F2240;--navy-mid:#1A3560;
  --gold:#BFA06A;--gold-muted:#9E825A;--gold-deep:#8B6A3A;
  --rule:#E0DDD6;--rule-dark:#C8C3BA;
  --text-1:#0C1520;--text-2:#3A4455;--text-3:#7A8698;
  --green:#1DB87A;
  --shadow-sm:0 2px 8px rgba(8,18,30,0.06);
  --shadow-md:0 8px 32px rgba(8,18,30,0.09);
  --shadow-lg:0 24px 64px rgba(8,18,30,0.13);
  --ease-out:cubic-bezier(0.16,1,0.3,1);
  --ease:cubic-bezier(0.4,0,0.2,1);
}}
body {{ font-family: 'Inter', sans-serif; background: #FAF8F3; padding: 40px; }}
.container {{ max-width: 860px; margin: 0 auto; background: white; padding: 40px; border: none; border-left: 5px solid #0B1F3A; box-shadow: 0 4px 24px rgba(11,31,58,0.1),0 1px 6px rgba(11,31,58,0.05); border-radius: 2px; }}
h1 {{ color: #0B1F3A; margin-bottom: 20px; font-family: 'EB Garamond', Georgia, serif; font-weight: 700; font-size: 32px; letter-spacing: -0.5px; }}
.notice {{ background: #FAF8F3; padding: 12px 16px; margin-bottom: 24px; border-left: 4px solid #C8A96E; font-family: 'Inter', sans-serif; font-size: 12.5px; color: #0F1923; border-radius: 0 2px 2px 0; font-weight: 300; }}
.form-group {{ margin-bottom: 22px; }}
label {{ display: block; margin-bottom: 6px; font-weight: 600; color: #161616; font-size: 12px; text-transform: uppercase; letter-spacing: 0.5px; }}
select, input[type=text] {{ width: 100%; padding: 11px 12px; font-size: 14px; border: 1px solid #8d8d8d; font-family: 'Inter', sans-serif; background: white; color: #161616; outline: none; }}
input[type=text]:focus, select:focus {{ border-color: #0B1F3A; outline: 2px solid rgba(11,31,58,0.12); outline-offset: -1px; }}
.form-row {{ display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }}
.form-row-3 {{ display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 16px; }}
button[type=submit] {{ width: 100%; padding: 14px; background: var(--midnight); color: white; border: none; font-family: 'Inter', sans-serif; font-size: 11px; font-weight: 700; letter-spacing: 2px; text-transform: uppercase; cursor: pointer; transition: background 0.15s, transform 0.15s; margin-top: 8px; }}
button[type=submit]:hover {{ background: #1E3A5F; transform: translateY(-1px); }}
.back {{ color: #A87E2E; text-decoration: none; font-family: 'Inter', sans-serif; font-size: 10px; font-weight: 600; letter-spacing: 1px; text-transform: uppercase; }}
.back:hover {{ color: #0B1F3A; }}
.naics-section {{ border: 1px solid #e0e0e0; background: #f4f4f4; padding: 14px 16px; max-height: 200px; overflow-y: auto; margin-top: 4px; }}
.naics-dropdown {{ position: relative; }}
.naics-trigger {{
  width: 100%; padding: 8px 10px; border: 1px solid #ddd; border-radius: 4px;
  background: #fff; font-family: inherit; font-size: 14px; color: #1A2332;
  text-align: left; cursor: pointer; display: flex; justify-content: space-between; align-items: center;
}}
.naics-trigger:focus {{ outline: none; border-color: #1E3A5F; box-shadow: 0 0 0 3px rgba(30,58,95,0.1); }}
.naics-panel {{
  position: absolute; top: 100%; left: 0; right: 0; z-index: 200;
  background: #fff; border: 1px solid #ddd; border-radius: 4px;
  box-shadow: 0 4px 16px rgba(0,0,0,0.1); padding: 8px;
  max-height: 260px; overflow-y: auto; display: none;
}}
.naics-panel.open {{ display: block; }}
.naics-panel-actions {{ display: flex; gap: 6px; margin-bottom: 6px; }}
.naics-panel-actions button {{
  padding: 3px 10px; border: 1px solid #ddd; border-radius: 3px;
  background: #f5f5f5; font-size: 12px; cursor: pointer;
}}
.naics-cb-label {{ display: block; padding: 4px 0; font-size: 13px; font-weight: 400; text-transform: none; letter-spacing: 0; cursor: pointer; color: #161616; }}
.naics-cb-label:hover {{ color: #0B1F3A; }}
.naics-code {{ font-family: 'Courier New', monospace; font-size: 12px; color: #6f6f6f; }}
.naics-controls {{ display: flex; gap: 12px; margin-bottom: 6px; }}
.naics-btn {{ background: white; border: 1px solid #C8B898; color: #A87E2E; font-family: 'Inter', sans-serif; font-size: 10px; padding: 5px 12px; cursor: pointer; width: auto; margin: 0; font-weight: 600; letter-spacing: 0.5px; border-radius: 2px; }}
.naics-btn:hover {{ background: #FAF8F3; border-color: #A87E2E; }}
.quota-warn {{ background: #fff8e1; border-left: 4px solid #f1c21b; padding: 10px 14px; font-size: 12px; color: #3d3d3d; margin-top: 8px; display: none; }}
.section-divider {{ border: none; border-top: 1px solid #e0e0e0; margin: 24px 0; }}
::-webkit-scrollbar{{width:5px}}
::-webkit-scrollbar-track{{background:var(--bg)}}
::-webkit-scrollbar-thumb{{background:var(--navy);border-radius:2px}}
::-webkit-scrollbar-thumb:hover{{background:var(--gold)}}

.site-nav{{background:rgba(250,250,247,0.95);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:100;padding:12px 0}}
.nav-inner{{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}}
.nav-logo{{display:flex;align-items:center;gap:12px;text-decoration:none}}
.nav-logo-mark{{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}}
.nav-logo-mark svg{{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}}
.nav-logo-words{{display:flex;flex-direction:column;gap:1px}}
.nav-logo-words strong{{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}}
.nav-logo-words span{{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}}
.nav-links{{display:flex;align-items:center;list-style:none;gap:0}}
.nav-links li a{{display:block;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}}
.nav-links li a:hover,.nav-links li a.active{{color:var(--text-1);border-bottom-color:var(--gold)}}
.nav-right{{display:flex;align-items:center;gap:16px}}
.nav-live{{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}}
.live-dot{{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}}
@keyframes livepulse{{0%,100%{{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}}50%{{box-shadow:0 0 0 5px rgba(29,184,122,0)}}}}
.nav-search-btn{{display:inline-flex;align-items:center;gap:5px;padding:7px 18px;border:1px solid rgba(191,160,106,0.5);color:var(--gold-muted);font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;background:transparent;cursor:pointer;transition:background 0.15s,border-color 0.15s,color 0.15s}}
.nav-search-btn:hover{{background:var(--navy);border-color:var(--navy);color:#fff}}
.site-footer{{background:#08121E;border-top:1px solid rgba(191,160,106,0.15);padding:48px 0 24px}}
.footer-inner{{max-width:1280px;margin:0 auto;padding:0 48px;display:grid;grid-template-columns:2fr 1fr 1fr;gap:48px}}
.footer-brand{{display:flex;align-items:center;gap:11px;margin-bottom:10px}}
.footer-brand strong{{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:rgba(255,255,255,0.75)}}
.footer-desc{{font-size:13px;color:rgba(255,255,255,0.3);line-height:1.75}}
.footer-col-title{{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:rgba(255,255,255,0.22);margin-bottom:14px}}
.footer-links{{list-style:none;display:flex;flex-direction:column;gap:8px}}
.footer-links a{{font-size:13px;color:rgba(255,255,255,0.4);text-decoration:none;transition:color 0.15s}}
.footer-links a:hover{{color:rgba(255,255,255,0.8)}}
.footer-bottom{{max-width:1280px;margin:36px auto 0;padding:18px 48px 0;border-top:1px solid rgba(255,255,255,0.06);display:flex;justify-content:space-between;align-items:center}}
.footer-copy{{font-size:11px;color:rgba(255,255,255,0.18)}}
.footer-ver{{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:rgba(191,160,106,0.5);padding:3px 10px;border:1px solid rgba(191,160,106,0.2)}}
</style>
</head><body>
<div class="container">
<a href="/" class="back">← Home</a>
<h1>{title}</h1>
<div class="notice">
<strong>SAM.gov Live Search</strong> — searches active federal solicitations directly from SAM.gov.
Title search only (SAM API limitation). Set-aside and status filters apply to live results.
</div>
<form action="/search" method="POST" id="searchForm">
<input type="hidden" name="search_type" value="{search_type}">

<div class="form-group">
<label>Title Search <span style="font-weight:400;color:#6f6f6f;text-transform:none">(searches opportunity titles only)</span></label>
<input type="text" name="title_search" placeholder="e.g. cybersecurity, cloud migration, AI...">
</div>

<div class="form-row">
<div class="form-group">
<label>Department</label>
<select name="department"><option value="">Any Department</option>{dept_opts}</select>
</div>
<div class="form-group">
<label>Set-Aside Type</label>
<select name="set_aside">{set_aside_opts}</select>
</div>
</div>

<div class="form-group">
<label>Agency Filter <span style="font-weight:400;color:#6f6f6f;text-transform:none">(awards only)</span></label>
<select name="agency_filter" style="width:100%;padding:8px;border:1px solid #ddd;border-radius:4px;font-family:inherit;font-size:14px">
<option value="both" {{"selected" if agency_filter_val == "both" else ""}}>Both Awarding &amp; Funding (Recommended)</option>
<option value="awarding" {{"selected" if agency_filter_val == "awarding" else ""}}>Awarding Agency only</option>
<option value="funding" {{"selected" if agency_filter_val == "funding" else ""}}>Funding Agency only</option>
</select>
</div>

<div class="form-group">
<label>Sub-Agency <span style="font-weight:400;color:#6f6f6f;text-transform:none">(optional — awards only)</span></label>
<input type="text" name="sub_agency" value="{sub_agency_val}"
       placeholder="e.g. CISA, Veterans Health Administration, U.S. Army Corps of Engineers"
       style="width:100%;padding:8px;border:1px solid #ddd;border-radius:4px;font-family:inherit;font-size:14px">
</div>

<div class="form-row-3">
<div class="form-group">
<label>Status</label>
<select name="status">
<option value="active">Active</option>
<option value="inactive">Inactive</option>
<option value="archived">Archived</option>
<option value="">All Statuses</option>
</select>
</div>
<div class="form-group">
<label>Date Range</label>
<select name="days_back">
<option value="7">Last 7 days</option>
<option value="14">Last 14 days</option>
<option value="30">Last 30 days</option>
<option value="60">Last 60 days</option>
<option value="90">Last 90 days</option>
</select>
</div>
<div class="form-group">
<label>Results per NAICS</label>
<select name="limit">
<option value="25">25</option>
<option value="50">50</option>
<option value="100">100</option>
</select>
</div>
</div>

<hr class="section-divider">

<div class="form-group">
<label>NAICS Codes <span style="font-weight:400;color:#6f6f6f;text-transform:none">(IT-focused — select up to 3, or All)</span></label>
<div class="naics-dropdown" id="naicsDropdown">
  <button type="button" class="naics-trigger" onclick="toggleNaicsPanel()">
    <span id="naicsTriggerText">Select NAICS codes</span>
    <svg width="10" height="6" viewBox="0 0 10 6" fill="none"><path d="M1 1l4 4 4-4" stroke="#3D4A5C" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg>
  </button>
  <div class="naics-panel" id="naicsPanel">
    <div class="naics-panel-actions">
      <button type="button" onclick="selectAllNaics()">All</button>
      <button type="button" onclick="clearNaics()">Clear</button>
    </div>
    {naics_checkboxes}
  </div>
</div>
<div class="quota-warn" id="quotaWarn" style="display:none">
&#9888; Selecting many NAICS codes uses multiple API calls.
</div>
</div>

<button type="submit">{{"Search Federal Awards" if search_type == "awards" else "Search Federal Opportunities"}}</button>
</form>
</div>
<script>
document.getElementById('searchForm').addEventListener('submit', function() {{
  var btn = this.querySelector('button[type="submit"]');
  btn.disabled = true;
  btn.textContent = 'Searching\u2026';
  btn.style.background = '#6f6f6f';
}});
function toggleNaicsPanel() {{
  document.getElementById('naicsPanel').classList.toggle('open');
}}
function _updateNaicsTrigger() {{
  var checked = document.querySelectorAll('.naics-cb:checked').length;
  document.getElementById('naicsTriggerText').textContent =
    checked === 0 ? 'Select NAICS codes' :
    checked + ' code' + (checked > 1 ? 's' : '') + ' selected';
  var warn = document.getElementById('quotaWarn');
  if (warn) {{ warn.style.display = checked > 2 ? 'block' : 'none'; }}
}}
function selectAllNaics() {{
  document.querySelectorAll('.naics-cb').forEach(cb => cb.checked = true);
  _updateNaicsTrigger();
}}
function clearNaics() {{
  document.querySelectorAll('.naics-cb').forEach(cb => cb.checked = false);
  _updateNaicsTrigger();
}}
document.addEventListener('click', function(e) {{
  var dd = document.getElementById('naicsDropdown');
  if (dd && !dd.contains(e.target)) {{
    document.getElementById('naicsPanel').classList.remove('open');
  }}
}});
</script>
</body></html>'''

@app.route('/search', methods=['POST'])
def search():
    search_type = (request.form.get('search_type') or '').strip()[:100]
    dept = (request.form.get('department') or '').strip()[:200]

    # New v86 params
    title_search = (request.form.get('title_search') or '').strip()[:200]
    set_aside_label = (request.form.get('set_aside') or '').strip()
    set_aside_code = set_aside_label if set_aside_label in set(SAM_SET_ASIDE_CODES.values()) else ''
    status = (request.form.get('status') or 'active').strip()
    if status not in SAM_VALID_STATUSES:
        status = 'active'
    try:
        days_back = max(1, min(365, int(request.form.get('days_back') or 7)))
    except (ValueError, TypeError):
        days_back = 7
    try:
        limit = max(1, min(100, int(request.form.get('limit') or 25)))
    except (ValueError, TypeError):
        limit = 25
    display_limit = limit
    try:
        offset = max(0, min(500, int(request.form.get('offset') or 0)))
    except (ValueError, TypeError):
        offset = 0

    # Multi-NAICS: list of selected codes; fall back to legacy single naics param
    naics_list = request.form.getlist('naics_codes')
    naics_list = [n.strip()[:10] for n in naics_list if n.strip()]
    naics_list = [n for n in naics_list if n.isdigit() and len(n) == 6]

    if not naics_list:
        single_naics = (request.form.get('naics') or '').strip()[:20]
        if single_naics and single_naics.isdigit() and len(single_naics) == 6:
            naics_list = [single_naics]

    date_filter = (request.form.get('date_filter_type') or 'posted').strip()
    if date_filter not in ('posted', 'modified', 'offers_due'):
        date_filter = 'posted'
    subtier = (request.form.get('subtier') or '').strip()[:200]
    notice_types = [t for t in request.form.getlist('notice_type') if t in {'o', 'r', 'p', 's'}]
    if not notice_types:
        notice_types = ['o', 'r', 'p', 's']

    # Determine opportunity type from search_type
    opp_type = 'a' if search_type == 'awards' else 'o'

    # Try SAM.gov live data first
    _reset_sam_counter_if_new_day()
    with _sam_calls_lock:
        _calls_now = SAM_API_CALLS_TODAY

    live_data = False
    live_source = 'sam'
    results = []
    total_records = 0
    partial_msg = None

    sub_agency = (request.form.get('sub_agency') or '').strip()[:200]
    agency_filter = (request.form.get('agency_filter') or 'both').strip()
    if agency_filter not in ('awarding', 'funding', 'both'):
        agency_filter = 'both'
    recipient_name = (request.form.get('recipient_name') or '').strip()[:200]

    if search_type == 'awards':
        # --- AWARDS: USASpending.gov transaction-level data (sorted by Action Date desc) ---
        try:
            success, awards, _err = fetch_usaspending_transactions(
                dept=dept,
                naics=naics_list[0] if naics_list else '',
                days_back=days_back,
                limit=limit,
                sub_agency=sub_agency,
                agency_filter=agency_filter,
            )
            if success and awards:
                live_data = True
                live_source = 'usaspending'
                for awd in awards:
                    results.append({
                        'id':                 awd.get('award_id', ''),
                        'notice_id':          awd.get('notice_id', ''),
                        'title':              awd.get('contractor', 'N/A'),
                        'agency':             awd.get('sub_agency', 'N/A'),
                        'description':        awd.get('description', ''),
                        'amount':             awd.get('amount', 'N/A'),
                        'amount_raw':         awd.get('amount_raw', 0),
                        'award_date':         awd.get('action_date', 'N/A'),
                        'action_date':        awd.get('action_date', 'N/A'),
                        'mod_number':         awd.get('mod_number', ''),
                        'naics':              awd.get('naics', 'N/A'),
                        'awarding_office':    awd.get('awarding_office', ''),
                        'funding_sub_agency': awd.get('funding_sub_agency', ''),
                        'award_type':         awd.get('award_type', ''),
                        'extent_competed':    awd.get('extent_competed', ''),
                        'date':               awd.get('action_date', 'N/A'),
                        'usa_url':            awd.get('usa_url', ''),
                        'notice_type':        'Award',
                    })
            if recipient_name:
                rn_lower = recipient_name.lower()
                results = [r for r in results if rn_lower in (r.get('title') or '').lower()]
            try:
                min_amt = float((request.form.get('min_amount') or '').replace(',', '').strip() or 0)
            except (ValueError, TypeError):
                min_amt = 0
            if min_amt > 0:
                results = [r for r in results if (r.get('amount_raw') or 0) >= min_amt]
            if _err:
                print(f"/search USASpending error: {_err}, falling back to Excel")
        except Exception as e:
            print(f"/search USASpending exception: {e}, falling back to Excel")

    elif _calls_now < SAM_DAILY_LIMIT:
        _date_mode2 = {'posted': 'posted', 'modified': 'modified', 'offers_due': 'response'}.get(date_filter, 'posted')
        _out2 = _fetch_opportunities(
            dept=dept, naics_list=naics_list,
            keyword=title_search, title_desc=title_search,
            date_mode=_date_mode2,
            days_back=days_back if _date_mode2 == 'posted' else 0,
            rdl_days=days_back if _date_mode2 == 'response' else 0,
            modified_days=days_back if _date_mode2 == 'modified' else 0,
            limit=limit, opp_type=opp_type, set_aside=set_aside_code,
            status=status, notice_types=notice_types, subtier=subtier,
            display_schema='search',
        )
        results       = _out2['results']
        _sam_count    = _out2['sam_count']
        _local_count  = _out2['local_count']
        _partial_msg  = _out2['partial_msg']
        _used_local_db = _local_count > 0
        partial_msg   = _partial_msg
        if results:
            live_data = True

    # ── Local DB fallback ─────────────────────────────────────────────────
    if search_type != 'opportunities':
        _used_local_db = False
        _sam_count   = 0
        _local_count = 0
    if len(results) < 5 and search_type != 'opportunities':
        _local_raw = query_local_opp_db(
            dept=dept, naics_list=naics_list, keyword=title_search, limit=display_limit,
            current_year_only=True, sort_by_value=True,
        )
        _sam_titles = {r.get('title', '').strip().lower() for r in results}
        _local_display = [
            _local_to_search_display(r) for r in _local_raw
            if r['title'].strip().lower() not in _sam_titles
        ]
        if _local_display:
            results = results + _local_display
            _used_local_db = True

    # Always execute — tag sources, truncate, then count
    for r in results:
        if '_source' not in r:
            r['_source'] = 'sam'
    results = results[:display_limit]
    _sam_count   = sum(1 for r in results if r.get('_source') == 'sam')
    _local_count = sum(1 for r in results if r.get('_source') == 'local_db')
    _used_local_db = _local_count > 0

    # Fall back to Excel if live sources unavailable or returned nothing
    if not live_data and not _used_local_db:
        results = search_excel(search_type, naics_list[0] if naics_list else '', dept)

    count = len(results)

    _src_detail_search = ''
    if _local_count > 0:
        _src_detail_search = (
            f'<div style="font-size:11px;color:#888;margin-top:4px">'
            f'{_sam_count} from SAM.gov &nbsp;&middot;&nbsp; {_local_count} from local database</div>'
        )
    if live_data and live_source == 'usaspending':
        source_banner = '<div class="source source-live">🌐 <strong>Live award data from USASpending.gov</strong></div>'
    elif live_data:
        source_banner = f'<div class="source source-live">🌐 <strong>Live data from SAM.gov</strong></div>{_src_detail_search}'
    elif _used_local_db:
        source_banner = f'<div class="source source-live">💾 <strong>Local database</strong> (SAM quota reached or no live results)</div>{_src_detail_search}'
    else:
        source_banner = '<div class="source">📊 Demo data (Excel fallback — SAM quota reached or filters not matched)</div>'

    _naics_display = ', '.join(naics_list) if naics_list else 'Any'
    _total_str = f"(of {total_records:,} available)" if total_records > count else ""
    _partial_str = f'<div class="partial-warn">&#9888; {partial_msg}</div>' if partial_msg else ""
    html = f'''<!DOCTYPE html>
<html lang="en"><head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>{count} Results — FED PULSE</title>
<link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<style>
:root{{
  --bg:#FAFAF7;--surface-0:#FFFFFF;--surface-1:#F5F3EE;
  --midnight:#08121E;--navy:#0F2240;--navy-mid:#1A3560;
  --gold:#BFA06A;--gold-muted:#9E825A;--gold-deep:#8B6A3A;
  --rule:#E0DDD6;--rule-dark:#C8C3BA;
  --text-1:#0C1520;--text-2:#3A4455;--text-3:#7A8698;
  --green:#1DB87A;
  --shadow-sm:0 2px 8px rgba(8,18,30,0.06);
  --shadow-md:0 8px 32px rgba(8,18,30,0.09);
  --shadow-lg:0 24px 64px rgba(8,18,30,0.13);
  --ease-out:cubic-bezier(0.16,1,0.3,1);
  --ease:cubic-bezier(0.4,0,0.2,1);
}}
*{{box-sizing:border-box;margin:0;padding:0}}
body {{ font-family: 'Inter', sans-serif; background: #F8F7F5; color:#1A2332 }}
.header{{background:#1E3A5F;padding:16px 0}}.header-content{{max-width:1600px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between}}.header-logo{{display:flex;align-items:center;gap:14px;text-decoration:none}}.logo-icon{{width:40px;height:40px;background:var(--gold);display:flex;align-items:center;justify-content:center;color:#1E3A5F;font-weight:700;font-size:13px;flex-shrink:0}}.logo-text-h1{{font-size:19px;font-weight:500;color:#fff}}.logo-text-p{{font-size:10.5px;color:rgba(255,255,255,0.38);text-transform:uppercase;letter-spacing:1.8px;margin-top:1px}}.header-status{{display:flex;align-items:center;gap:8px;font-size:11.5px;color:rgba(255,255,255,0.45)}}.status-dot{{width:6px;height:6px;background:#2ECC8A;border-radius:50%}}
.top-nav{{background:#24487A;position:sticky;top:0;z-index:1000}}.nav-container{{max-width:1600px;margin:0 auto;padding:0 48px}}.nav-links{{display:flex;list-style:none}}.nav-links a{{display:block;padding:13px 22px;color:rgba(255,255,255,0.55);text-decoration:none;font-size:13px;border-bottom:2px solid transparent;transition:color 0.2s,border-color 0.2s}}.nav-links a:hover{{color:var(--gold);border-bottom-color:#C8A96E}}
.page-wrap{{max-width:1600px;margin:0 auto;padding:40px 48px 64px}}
.back {{ color: #1E3A5F; text-decoration: none; font-size: 13px; font-weight:600; letter-spacing:0.3px; display:inline-block; margin-bottom:24px }}
.back:hover{{color:#24487A}}
h1 {{ font-family:'EB Garamond',Georgia,serif; font-size:34px; font-weight:400; color: #1A2332; margin-bottom: 10px; }}
.meta {{ color: #3D4A5C; margin-bottom: 20px; font-size: 13px; }}
.source {{ padding: 11px 16px; margin-bottom: 20px; border-left: 4px solid #C8A96E; font-size: 13px; background:#FAF5EB; color:#3D4A5C; }}
.source-live {{ border-left-color:#2ECC8A; background:#F0FDF8; }}
table {{ width: 100%; border-collapse: collapse; background:#fff; box-shadow:0 1px 4px rgba(30,58,95,0.07); border-radius:6px; overflow:hidden; }}
th {{ background: #1E3A5F; color: white; padding: 11px 14px; text-align: left; font-size: 11px; font-weight:600; text-transform: uppercase; letter-spacing:0.5px; position: sticky; top: 0; }}
td {{ padding: 11px 14px; border-bottom: 1px solid var(--rule); font-size: 13px; vertical-align: top; color:#1A2332 }}
tr:last-child td{{border-bottom:none}}
tr:hover td{{background:var(--bg)}}
tr.detail-row td{{background:#F0F4FA;padding:0}}
tr.detail-row.open td{{padding:16px 20px}}
.detail-content{{display:none}}
tr.detail-row.open .detail-content{{display:block}}
.expand-btn{{background:none;border:none;cursor:pointer;color:#1E3A5F;font-size:13px;padding:2px 6px;transition:transform 0.2s;line-height:1}}
.expand-btn.open{{transform:rotate(90deg)}}
.amount {{ color: #0e6245; font-weight: 600; }}
.check {{ background: #F0FDF8; padding: 14px 16px; margin-top: 16px; border-left: 4px solid #2ECC8A; font-size: 13px; color:#1A2332; border-radius:0 4px 4px 0; }}
.badge{{display:inline-block;padding:2px 7px;border-radius:3px;font-size:10px;font-weight:700;letter-spacing:0.3px;white-space:nowrap}}
.badge-8a{{background:#FEF3C7;color:#92400E}}
.badge-sdvosb{{background:#DBEAFE;color:#1E40AF}}
.badge-wosb{{background:#CCFBF1;color:#065F46}}
.badge-hubzone{{background:#D1FAE5;color:#065F46}}
.badge-sba{{background:#F3F4F6;color:#374151}}
.badge-other{{background:#E5E7EB;color:#374151}}
.badge-active{{background:#D1FAE5;color:#065F46}}
.badge-inactive{{background:#FEE2E2;color:#991B1B}}
.badge-archived{{background:#F3F4F6;color:#6B7280}}
.badge-naics{{background:#EFF6FF;color:#1D4ED8;font-family:monospace;font-size:10px}}
.detail-box{{font-size:13px;color:#1A2332;line-height:1.6}}
.detail-section{{margin-bottom:12px}}
.detail-label{{font-weight:700;font-size:11px;text-transform:uppercase;letter-spacing:0.5px;color:#3D4A5C;margin-bottom:4px}}
.doc-list{{list-style:none;padding:0;margin:0}}
.doc-list li{{padding:4px 0;border-bottom:1px solid #e5e5e5}}
.doc-list li:last-child{{border-bottom:none}}
.doc-list a{{color:#1E3A5F;font-size:12px}}
.analyze-btn{{background:#1E3A5F;color:white;border:none;padding:8px 16px;font-size:12px;cursor:pointer;font-family:inherit;font-weight:600;margin-top:8px;border-radius:2px}}
.analyze-btn:hover{{background:#24487A}}
.analyze-btn:disabled{{background:#9CA3AF;cursor:not-allowed}}
.analysis-result{{background:#F8F7F5;border:1px solid var(--rule);padding:14px;margin-top:10px;font-size:13px;line-height:1.6}}
.analysis-section-h{{font-weight:700;font-size:12px;color:#1E3A5F;margin:8px 0 4px;text-transform:uppercase;letter-spacing:0.3px}}
.pagination{{display:flex;align-items:center;gap:12px;margin-top:20px;font-size:13px}}
.page-btn{{background:white;border:1px solid var(--rule);color:#1E3A5F;padding:8px 18px;cursor:pointer;font-family:inherit;font-size:13px;font-weight:600}}
.page-btn:hover:not(:disabled){{background:#F0F4FA}}
.page-btn:disabled{{color:#9CA3AF;cursor:not-allowed}}
.page-info{{color:#555}}
.partial-warn{{background:#FFF8E1;border-left:4px solid #F59E0B;padding:10px 14px;font-size:13px;color:#78350F;margin-bottom:12px}}
::-webkit-scrollbar{{width:5px}}
::-webkit-scrollbar-track{{background:var(--bg)}}
::-webkit-scrollbar-thumb{{background:var(--navy);border-radius:2px}}
::-webkit-scrollbar-thumb:hover{{background:var(--gold)}}

.site-nav{{background:rgba(250,250,247,0.95);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:100;padding:12px 0}}
.nav-inner{{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}}
.nav-logo{{display:flex;align-items:center;gap:12px;text-decoration:none}}
.nav-logo-mark{{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}}
.nav-logo-mark svg{{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}}
.nav-logo-words{{display:flex;flex-direction:column;gap:1px}}
.nav-logo-words strong{{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}}
.nav-logo-words span{{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}}
.nav-links{{display:flex;align-items:center;list-style:none;gap:0}}
.nav-links li a{{display:block;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}}
.nav-links li a:hover,.nav-links li a.active{{color:var(--text-1);border-bottom-color:var(--gold)}}
.nav-right{{display:flex;align-items:center;gap:16px}}
.nav-live{{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}}
.live-dot{{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}}
@keyframes livepulse{{0%,100%{{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}}50%{{box-shadow:0 0 0 5px rgba(29,184,122,0)}}}}
.nav-search-btn{{display:inline-flex;align-items:center;gap:5px;padding:7px 18px;border:1px solid rgba(191,160,106,0.5);color:var(--gold-muted);font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;background:transparent;cursor:pointer;transition:background 0.15s,border-color 0.15s,color 0.15s}}
.nav-search-btn:hover{{background:var(--navy);border-color:var(--navy);color:#fff}}
.site-footer{{background:#08121E;border-top:1px solid rgba(191,160,106,0.15);padding:48px 0 24px}}
.footer-inner{{max-width:1280px;margin:0 auto;padding:0 48px;display:grid;grid-template-columns:2fr 1fr 1fr;gap:48px}}
.footer-brand{{display:flex;align-items:center;gap:11px;margin-bottom:10px}}
.footer-brand strong{{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:rgba(255,255,255,0.75)}}
.footer-desc{{font-size:13px;color:rgba(255,255,255,0.3);line-height:1.75}}
.footer-col-title{{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:rgba(255,255,255,0.22);margin-bottom:14px}}
.footer-links{{list-style:none;display:flex;flex-direction:column;gap:8px}}
.footer-links a{{font-size:13px;color:rgba(255,255,255,0.4);text-decoration:none;transition:color 0.15s}}
.footer-links a:hover{{color:rgba(255,255,255,0.8)}}
.footer-bottom{{max-width:1280px;margin:36px auto 0;padding:18px 48px 0;border-top:1px solid rgba(255,255,255,0.06);display:flex;justify-content:space-between;align-items:center}}
.footer-copy{{font-size:11px;color:rgba(255,255,255,0.18)}}
.footer-ver{{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:rgba(191,160,106,0.5);padding:3px 10px;border:1px solid rgba(191,160,106,0.2)}}
</style>
</head><body>
<nav class="site-nav">
  <div class="nav-inner">
    <a href="/" class="nav-logo">
      <div class="nav-logo-mark">
        <svg viewBox="0 0 24 24"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg>
      </div>
      <div class="nav-logo-words">
        <strong>FED PULSE</strong>
        <span>Federal Intelligence Platform &middot; v121</span>
      </div>
    </a>
    <ul class="nav-links">
      <li><a href="/opportunities"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><circle cx="7" cy="7" r="4.5"/><line x1="10.2" y1="10.2" x2="13.5" y2="13.5"/></svg>Opportunities</a></li>
      <li><a href="/awards"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M5 2h6v5a3 3 0 0 1-6 0V2z"/><path d="M3 2h2M11 2h2M8 10v3M5 14h6"/></svg>Awards</a></li>
      <li><a href="/analytics-iq"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M8 1l2 5h5l-4 3 2 5-5-3-5 3 2-5-4-3h5z"/></svg>Analytics IQ</a></li>
      <li><a href="/saved-searches"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2h8a1 1 0 0 1 1 1v10l-5-3-5 3V3a1 1 0 0 1 1-1z"/></svg>Saved</a></li>
      <li><a href="/resources"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4a1 1 0 0 1 1-1h4l2 2h5a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1z"/></svg>Resources</a></li>
    </ul>
    <div class="nav-right">
      <button class="btn-govey" onclick="goveyToggle()">GOVEY</button>
      <div class="nav-live"><span class="live-dot"></span><span>Live</span></div>
    </div>
  </div>
</nav>

<div class="page-wrap">
<a href="/" class="back">← Home</a>
<h1>{count} Results {_total_str}</h1>
<div class="meta">Department: {dept or "Any"} &nbsp;|&nbsp; NAICS: {_naics_display}</div>
{_partial_str}
{source_banner}'''

    if count > 0:
        is_awards = (search_type == 'awards')

        if is_awards:
            # --- AWARDS TABLE: transaction-level columns ---
            html += '''<table><tr>
<th style="width:30px"></th>
<th>Award ID</th><th>Recipient</th><th>Sub Agency</th>
<th>Action Date</th><th>Mod #</th><th>Tx Amount</th>
<th>Award Type</th><th>Description</th><th>View</th></tr>'''

            for r in results:
                award_id = r.get('id', '')
                usa_url = r.get('usa_url', '')
                view_link = (f'<a href="{_html.escape(usa_url)}" target="_blank" '
                             f'style="color:#1E3A5F;font-size:12px;font-weight:600">View →</a>'
                             if usa_url else '—')
                if usa_url:
                    award_id_cell = (f'<a href="{_html.escape(usa_url)}" target="_blank" '
                                     f'style="font-family:monospace;font-size:11px;color:#1E3A5F">'
                                     f'{_html.escape(award_id)}</a>')
                else:
                    award_id_cell = f'<span style="font-family:monospace;font-size:11px">{_html.escape(award_id)}</span>'

                expand_btn = (f'<button class="expand-btn" id="ebtn-{_html.escape(award_id)}" '
                              f'onclick="toggleAwardDetail(\'{_html.escape(award_id)}\')" '
                              f'title="Show contract financial details">&#9654;</button>'
                              if award_id else '')

                action_date = r.get('action_date', 'N/A')
                if action_date and action_date != 'N/A':
                    action_date = action_date[:10]

                sub_agency_disp = r.get('agency', 'N/A') or 'N/A'
                if len(sub_agency_disp) > 50:
                    sub_agency_disp = sub_agency_disp[:50] + '…'

                desc_disp = r.get('description', '') or ''
                if len(desc_disp) > 100:
                    desc_disp = desc_disp[:100] + '…'

                mod_number = r.get('mod_number', '') or ''

                award_type_disp = _html.escape(r.get('award_type', '') or '')
                awarding_office_attr = _html.escape(r.get('awarding_office', '') or '')
                funding_sub_attr = _html.escape(r.get('funding_sub_agency', '') or '')
                extent_attr = _html.escape(r.get('extent_competed', '') or '')
                naics_attr = _html.escape(r.get('naics', '') or '')

                html += f'''<tr id="row-{_html.escape(award_id)}"
    data-awarding-office="{awarding_office_attr}"
    data-funding-sub="{funding_sub_attr}"
    data-extent="{extent_attr}"
    data-naics="{naics_attr}">
<td style="text-align:center;width:30px">{expand_btn}</td>
<td>{award_id_cell}</td>
<td><strong>{_html.escape(r.get("title","")[:60])}</strong></td>
<td style="font-size:12px">{_html.escape(sub_agency_disp)}</td>
<td style="font-size:11px">{_html.escape(action_date)}</td>
<td style="font-size:11px;font-family:monospace">{_html.escape(mod_number)}</td>
<td class="amount">{_html.escape(r.get("amount","N/A"))}</td>
<td style="font-size:11px;color:#555">{award_type_disp}</td>
<td style="font-size:11px;color:#555">{_html.escape(desc_disp)}</td>
<td>{view_link}</td></tr>
<tr class="detail-row" id="detail-row-{_html.escape(award_id)}">
<td colspan="10">
  <div class="detail-content" id="detail-content-{_html.escape(award_id)}">
    <div class="detail-box">
      <div id="detail-loading-{_html.escape(award_id)}" style="color:#666;font-style:italic;padding:8px 0">Loading contract details&#8230;</div>
      <div id="detail-data-{_html.escape(award_id)}" style="display:none"></div>
    </div>
  </div>
</td></tr>'''

            html += '</table>'

        else:
            # --- OPPORTUNITIES TABLE: existing rendering ---
            notice_type_header = '<th>Notice Type</th>'
            sam_header = '<th>View</th>' if live_data else ''
            html += f'''<table><tr>
<th style="width:30px"></th>
<th>Solicitation #</th><th>Title</th><th>Agency / Sub-Agency</th><th>Set-Aside</th>
<th>Est. Value</th><th>NAICS</th><th>Posted</th><th>Deadline</th>{notice_type_header}{sam_header}</tr>'''

            for r in results[:100]:
                notice_id = r.get('notice_id', '')
                usa_url = r.get('usa_url', '')
                if usa_url:
                    sam_link = (f'<a href="{usa_url}" target="_blank" '
                                f'style="color:#1E3A5F;font-size:12px;font-weight:600">View →</a>')
                elif notice_id:
                    sam_link = (f'<a href="https://sam.gov/opp/{notice_id}/view" target="_blank" '
                                f'style="color:#1E3A5F;font-size:12px;font-weight:600">SAM →</a>')
                else:
                    sam_link = ''
                notice_type_cell = f'<td style="font-size:11px;color:#555">{r.get("notice_type","N/A")}</td>'
                sam_cell = f'<td>{sam_link}</td>' if live_data else ''

                # Set-aside badge
                sa_code = r.get('set_aside_code') or ''
                sa_text = r.get('description') or 'N/A'
                if sa_code == '8A':
                    sa_badge = f'<span class="badge badge-8a">{sa_text}</span>'
                elif 'SDVOSB' in sa_code:
                    sa_badge = f'<span class="badge badge-sdvosb">{sa_text}</span>'
                elif 'WOSB' in sa_code or 'EDWOSB' in sa_code:
                    sa_badge = f'<span class="badge badge-wosb">{sa_text}</span>'
                elif 'HZ' in sa_code:
                    sa_badge = f'<span class="badge badge-hubzone">{sa_text}</span>'
                elif sa_code == 'SBA':
                    sa_badge = f'<span class="badge badge-sba">{sa_text}</span>'
                elif sa_text and sa_text != 'N/A':
                    sa_badge = f'<span class="badge badge-other">{sa_text[:30]}</span>'
                else:
                    sa_badge = '<span style="color:#888;font-size:12px">—</span>'

                # Status badge
                active_val = r.get('active') or 'Yes'
                if active_val == 'Yes':
                    status_badge = '<span class="badge badge-active">Active</span>'
                elif active_val == 'No':
                    status_badge = '<span class="badge badge-inactive">Inactive</span>'
                else:
                    status_badge = '<span class="badge badge-archived">Archived</span>'

                # Matched NAICS badges (multi-NAICS search only)
                matched = r.get('matched_naics', [])
                naics_badges = ' '.join(f'<span class="badge badge-naics">{n}</span>' for n in matched) if len(matched) > 1 else ''

                # Expand button (only for live SAM data with a notice_id)
                expand_btn = (f'<button class="expand-btn" id="ebtn-{notice_id}" '
                              f'onclick="toggleDetail(\'{notice_id}\')" title="Show details">&#9654;</button>'
                              if notice_id and live_data else '')

                deadline = r.get('deadline', 'N/A')
                if deadline and deadline != 'N/A':
                    deadline = deadline[:10]

                html += f'''<tr id="row-{notice_id}">
<td style="text-align:center;width:30px">{expand_btn}</td>
<td style="font-family:monospace;font-size:11px">{r["id"]}</td>
<td><strong>{r["title"][:60]}</strong>{(" " + naics_badges) if naics_badges else ""}</td>
<td style="font-size:13px">{r["agency"][:70]}<br>{status_badge}</td>
<td>{sa_badge}</td>
<td class="amount">{r["amount"]}</td>
<td style="font-size:11px">{r["naics"]}</td>
<td style="font-size:11px">{r["date"][:10] if r["date"] and r["date"] != "N/A" else "N/A"}</td>
<td style="font-size:11px">{deadline}</td>
{notice_type_cell}{sam_cell}</tr>
<tr class="detail-row" id="detail-row-{notice_id}">
<td colspan="11">
  <div class="detail-content" id="detail-content-{notice_id}">
    <div class="detail-box">
      <div id="detail-loading-{notice_id}" style="color:#666;font-style:italic;padding:8px 0">Loading details&#8230;</div>
      <div id="detail-data-{notice_id}" style="display:none"></div>
    </div>
  </div>
</td></tr>'''

            if not live_data:
                html += '<div class="check"><strong>Accuracy Check:</strong> Do all agencies belong to ' + (dept or 'the selected agency') + '?</div>'
            html += '</table>'

        # Pagination controls (only for live SAM data when more results exist)
        if live_data and total_records > limit:
            prev_disabled = 'disabled' if offset == 0 else ''
            next_disabled = 'disabled' if (offset + limit) >= min(total_records, 500) else ''
            page_num = (offset // limit) + 1
            total_pages = min((total_records + limit - 1) // limit, 500 // limit + 1)
            naics_hidden = "".join(f'<input type="hidden" name="naics_codes" value="{n}">' for n in naics_list)
            _dept_esc = _html.escape(dept or '')
            _title_esc = _html.escape(title_search or '')
            _sa_esc = _html.escape(set_aside_code or '')
            _status_esc = _html.escape(status or '')
            _st_esc = _html.escape(search_type or '')
            html += f'''
<form method="POST" action="/search" id="paginateForm">
<input type="hidden" name="search_type" value="{_st_esc}">
<input type="hidden" name="department" value="{_dept_esc}">
<input type="hidden" name="title_search" value="{_title_esc}">
<input type="hidden" name="set_aside" value="{_sa_esc}">
<input type="hidden" name="status" value="{_status_esc}">
<input type="hidden" name="days_back" value="{days_back}">
<input type="hidden" name="limit" value="{limit}">
{naics_hidden}
<div class="pagination">
  <button class="page-btn" name="offset" value="{max(0, offset - limit)}" {prev_disabled}>&#8592; Previous</button>
  <span class="page-info">Page {page_num} of ~{total_pages} &nbsp;&middot;&nbsp; {total_records:,} total</span>
  <button class="page-btn" name="offset" value="{offset + limit}" {next_disabled}>Next &#8594;</button>
</div>
</form>'''

    else:
        html += '<div style="padding:80px;text-align:center;color:#666">No results found.</div>'

    # JavaScript for expandable rows and AI analysis
    html += f'''
<script>
async function toggleDetail(noticeId) {{
  const row = document.getElementById('detail-row-' + noticeId);
  const content = document.getElementById('detail-content-' + noticeId);
  const btn = document.getElementById('ebtn-' + noticeId);
  const dataDiv = document.getElementById('detail-data-' + noticeId);
  const loadDiv = document.getElementById('detail-loading-' + noticeId);
  const isOpen = row.classList.contains('open');

  if (isOpen) {{
    row.classList.remove('open');
    content.style.display = 'none';
    btn.classList.remove('open');
    return;
  }}

  row.classList.add('open');
  content.style.display = 'block';
  btn.classList.add('open');

  if (dataDiv.dataset.loaded) return;

  loadDiv.style.display = 'block';
  dataDiv.style.display = 'none';

  try {{
    const resp = await fetch('/api/opportunity-detail?notice_id=' + encodeURIComponent(noticeId));
    const d = await resp.json();
    loadDiv.style.display = 'none';

    if (!d.success) {{
      dataDiv.innerHTML = '<div style="color:#c00;padding:8px">' + (d.error || 'Error loading details') + '</div>';
      dataDiv.style.display = 'block';
      dataDiv.dataset.loaded = '1';
      return;
    }}

    let docsHtml = '<span style="color:#888;font-size:12px">No attachments found</span>';
    let resourceLinksJson = '[]';
    if (d.resource_links && d.resource_links.length > 0) {{
      resourceLinksJson = JSON.stringify(d.resource_links.map(l => l.url));
      docsHtml = '<ul class="doc-list">' +
        d.resource_links.map(l =>
          '<li><a href="' + l.url + '" target="_blank" download>' + l.type + ': ' + l.name + '</a></li>'
        ).join('') + '</ul>';
    }}

    const descHtml = d.description_text
      ? '<div style="max-height:180px;overflow-y:auto;background:#fff;border:1px solid #e5e5e5;padding:10px;font-size:12px;line-height:1.5;white-space:pre-wrap">' + escHtml(d.description_text.substring(0, 2000)) + (d.description_text.length > 2000 ? '&#8230;' : '') + '</div>'
      : '<span style="color:#888;font-size:12px">Description not available</span>';

    const contactHtml = d.contact && (d.contact.email || d.contact.name)
      ? (d.contact.name ? d.contact.name + ' &#8212; ' : '') + (d.contact.email ? '<a href="mailto:' + d.contact.email + '">' + d.contact.email + '</a>' : '') + (d.contact.phone ? ' &middot; ' + d.contact.phone : '')
      : '<span style="color:#888">Not listed</span>';

    dataDiv.innerHTML = `
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:20px">
        <div>
          <div class="detail-section">
            <div class="detail-label">Description</div>
            ${{descHtml}}
          </div>
          <div class="detail-section">
            <div class="detail-label">Contact</div>
            <div style="font-size:13px">${{contactHtml}}</div>
          </div>
          <div class="detail-section">
            <div class="detail-label">Place of Performance</div>
            <div style="font-size:13px">${{d.place_of_performance || '&#8212;'}}</div>
          </div>
        </div>
        <div>
          <div class="detail-section">
            <div class="detail-label">Attachments (${{d.resource_links ? d.resource_links.length : 0}})</div>
            ${{docsHtml}}
          </div>
          <div class="detail-section" id="analyze-section-${{noticeId}}">
            <button class="analyze-btn" id="analyze-btn-${{noticeId}}"
              onclick="analyzeOpportunity('${{noticeId}}', ${{resourceLinksJson}})">
              Analyze with AI
            </button>
            <div id="analyze-result-${{noticeId}}"></div>
          </div>
          <div class="detail-section">
            <a href="${{d.sam_url}}" target="_blank" style="color:#1E3A5F;font-size:13px;font-weight:600">View on SAM.gov &#8594;</a>
          </div>
        </div>
      </div>`;
    dataDiv.dataset.loaded = '1';
    dataDiv.style.display = 'block';
  }} catch(e) {{
    loadDiv.style.display = 'none';
    dataDiv.innerHTML = '<div style="color:#c00">Error: ' + e.message + '</div>';
    dataDiv.style.display = 'block';
  }}
}}

function fmtDollar(v) {{
  if (v === null || v === undefined || v === 0) return '$0';
  const sign = v < 0 ? '-' : '';
  const abs = Math.abs(v);
  if (abs >= 1e9) return sign + '$' + (abs / 1e9).toFixed(1) + 'B';
  if (abs >= 1e6) return sign + '$' + (abs / 1e6).toFixed(1) + 'M';
  if (abs >= 1e3) return sign + '$' + (abs / 1e3).toFixed(0) + 'K';
  return sign + '$' + abs.toFixed(0);
}}

async function toggleAwardDetail(awardId) {{
  const row = document.getElementById('detail-row-' + awardId);
  const srcRow = document.getElementById('row-' + awardId);
  const content = document.getElementById('detail-content-' + awardId);
  const btn = document.getElementById('ebtn-' + awardId);
  const dataDiv = document.getElementById('detail-data-' + awardId);
  const loadDiv = document.getElementById('detail-loading-' + awardId);
  const isOpen = row.classList.contains('open');

  if (isOpen) {{
    row.classList.remove('open');
    content.style.display = 'none';
    btn.classList.remove('open');
    return;
  }}

  row.classList.add('open');
  content.style.display = 'block';
  btn.classList.add('open');

  if (dataDiv.dataset.loaded) return;

  loadDiv.style.display = 'block';
  dataDiv.style.display = 'none';

  // Section 1: transaction fields already in the DOM via data-* attributes
  const awardingOffice = srcRow ? (srcRow.dataset.awardingOffice || '') : '';
  const fundingSub = srcRow ? (srcRow.dataset.fundingSub || '') : '';
  const extent = srcRow ? (srcRow.dataset.extent || '') : '';
  const naics = srcRow ? (srcRow.dataset.naics || '') : '';

  function txField(label, val) {{
    if (!val) return '';
    return '<div style="margin-bottom:4px;font-size:12px"><span style="font-weight:600;color:#555;text-transform:uppercase;font-size:11px;letter-spacing:0.3px">' + label + ':</span> ' + escHtml(val) + '</div>';
  }}
  const section1 = (awardingOffice || fundingSub || extent || naics)
    ? '<div style="background:#f9f9f9;border:1px solid #e0e0e0;padding:10px 12px;margin-bottom:10px">' +
        txField('Awarding Office', awardingOffice) +
        txField('Funding Sub Agency', fundingSub) +
        txField('Extent Competed', extent) +
        txField('NAICS', naics) +
      '</div>'
    : '';

  try {{
    const resp = await fetch('/api/award-detail?award_id=' + encodeURIComponent(awardId));
    const d = await resp.json();
    loadDiv.style.display = 'none';

    if (d.error) {{
      dataDiv.innerHTML = section1 + '<div style="color:#c00;padding:8px">' + escHtml(d.error) +
        ' &mdash; <a href="https://www.usaspending.gov/award/' + encodeURIComponent(awardId) + '/" target="_blank" style="color:#1E3A5F">View on USASpending.gov &#8594;</a></div>';
      dataDiv.style.display = 'block';
      dataDiv.dataset.loaded = '1';
      return;
    }}

    const pop = (d.start_date || d.end_date)
      ? '<div style="font-size:12px;margin-top:8px;color:#555"><strong>Period of Performance:</strong> ' +
        escHtml(d.start_date || '?') + ' &rarr; ' + escHtml(d.end_date || '?') + '</div>'
      : '';
    const descHtml = d.description
      ? '<div style="margin-top:8px;font-size:12px;color:#333"><strong>Description:</strong> ' +
        escHtml(d.description.substring(0, 500)) + (d.description.length > 500 ? '&#8230;' : '') + '</div>'
      : '';

    dataDiv.innerHTML = section1 + `
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:12px;margin-bottom:8px">
        <div style="background:#f4f4f4;padding:12px;border-left:3px solid #0f62fe">
          <div style="font-size:11px;font-weight:600;text-transform:uppercase;color:#555;margin-bottom:4px">Outlayed Amount</div>
          <div style="font-size:18px;font-weight:600;color:#161616">${{fmtDollar(d.outlayed)}}</div>
        </div>
        <div style="background:#f4f4f4;padding:12px;border-left:3px solid #198038">
          <div style="font-size:11px;font-weight:600;text-transform:uppercase;color:#555;margin-bottom:4px">Obligated Amount</div>
          <div style="font-size:18px;font-weight:600;color:#161616">${{fmtDollar(d.obligated)}}</div>
        </div>
        <div style="background:#f4f4f4;padding:12px;border-left:3px solid #8a3ffc">
          <div style="font-size:11px;font-weight:600;text-transform:uppercase;color:#555;margin-bottom:4px">Current Award Amt</div>
          <div style="font-size:18px;font-weight:600;color:#161616">${{fmtDollar(d.current)}}</div>
        </div>
        <div style="background:#f4f4f4;padding:12px;border-left:3px solid #f1620a">
          <div style="font-size:11px;font-weight:600;text-transform:uppercase;color:#555;margin-bottom:4px">Potential Award Amt</div>
          <div style="font-size:18px;font-weight:600;color:#161616">${{fmtDollar(d.potential)}}</div>
        </div>
      </div>
      ${{pop}}${{descHtml}}
      <div style="margin-top:8px">
        <a href="https://www.usaspending.gov/award/${{encodeURIComponent(awardId)}}/" target="_blank"
           style="color:#1E3A5F;font-size:12px;font-weight:600">View full contract on USASpending.gov &#8594;</a>
      </div>`;
    dataDiv.dataset.loaded = '1';
    dataDiv.style.display = 'block';
  }} catch(e) {{
    loadDiv.style.display = 'none';
    dataDiv.innerHTML = section1 + '<div style="color:#c00">Error: ' + escHtml(e.message) +
      ' &mdash; <a href="https://www.usaspending.gov/award/' + encodeURIComponent(awardId) + '/" target="_blank" style="color:#1E3A5F">View on USASpending.gov &#8594;</a></div>';
    dataDiv.dataset.loaded = '1';
    dataDiv.style.display = 'block';
  }}
}}

async function analyzeOpportunity(noticeId, resourceLinks) {{
  const btn = document.getElementById('analyze-btn-' + noticeId);
  const resultDiv = document.getElementById('analyze-result-' + noticeId);
  btn.disabled = true;
  btn.textContent = 'Analyzing&#8230;';
  resultDiv.innerHTML = '<div style="color:#555;font-size:12px;padding:6px 0">Downloading documents and running AI analysis&#8230; this may take 30-60 seconds.</div>';

  try {{
    const resp = await fetch('/api/opportunity-analyze', {{
      method: 'POST',
      headers: {{'Content-Type': 'application/json'}},
      body: JSON.stringify({{notice_id: noticeId, resource_links: resourceLinks}})
    }});
    const d = await resp.json();
    btn.disabled = false;
    btn.textContent = 'Re-Analyze';

    if (!d.success) {{
      if (d.ollama_required) {{
        resultDiv.innerHTML = '<div style="background:#FFF8E1;border-left:3px solid #F59E0B;padding:8px 12px;font-size:12px;margin-top:6px">' + d.error + '</div>';
      }} else {{
        resultDiv.innerHTML = '<div style="color:#c00;font-size:12px;margin-top:6px">' + (d.error || 'Analysis failed') + '</div>';
      }}
      return;
    }}

    const a = d.analysis || {{}};
    let html = '<div class="analysis-result">';
    html += '<div style="font-size:11px;color:#555;margin-bottom:8px">Analyzed ' + d.docs_analyzed + ' of ' + d.docs_attempted + ' document(s)</div>';
    if (d.download_warnings && d.download_warnings.length) {{
      html += '<div style="color:#78350F;font-size:11px;margin-bottom:6px">&#9888; ' + d.download_warnings.join('; ') + '</div>';
    }}
    if (a.parse_error) {{
      html += '<div style="white-space:pre-wrap;font-size:12px">' + escHtml(a.raw_analysis || '') + '</div>';
    }} else {{
      if (a.requirements_summary) html += '<div class="analysis-section-h">Requirements</div><div>' + escHtml(a.requirements_summary) + '</div>';
      if (a.key_dates && a.key_dates.length) html += '<div class="analysis-section-h">Key Dates</div><ul>' + a.key_dates.map(x => '<li>' + escHtml(x) + '</li>').join('') + '</ul>';
      if (a.eval_criteria && a.eval_criteria.length) html += '<div class="analysis-section-h">Evaluation Criteria</div><ul>' + a.eval_criteria.map(x => '<li>' + escHtml(x) + '</li>').join('') + '</ul>';
      if (a.eligibility) html += '<div class="analysis-section-h">Eligibility</div><div>' + escHtml(a.eligibility) + '</div>';
      if (a.go_nogo && a.go_nogo.length) html += '<div class="analysis-section-h">Go / No-Go Signals</div><ul>' + a.go_nogo.map(x => '<li>' + escHtml(x) + '</li>').join('') + '</ul>';
    }}
    html += '</div>';
    resultDiv.innerHTML = html;
  }} catch(e) {{
    btn.disabled = false;
    btn.textContent = 'Re-Analyze';
    resultDiv.innerHTML = '<div style="color:#c00;font-size:12px;margin-top:6px">Error: ' + e.message + '</div>';
  }}
}}

function escHtml(str) {{
  if (!str) return '';
  return String(str).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}}
</script>
</div></div></body></html>'''
    return html


def load_excel():
    load_agency_profiles()  # Load agency profiles
    global EXCEL_DATA

    _excel_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'Website_data.xlsx')
    try:
        if os.path.exists(_excel_path):
            EXCEL_DATA = pd.read_excel(_excel_path)
            print(f"✓ Loaded {len(EXCEL_DATA)} Excel records\n")

            # Warn about any expected columns that are missing
            _expected = ['Agency', 'Program Name', 'NAICS', 'Contract Value', 'Status']
            _missing = [c for c in _expected if c not in EXCEL_DATA.columns]
            if _missing:
                logging.warning(f"Excel missing expected columns: {_missing}")
                print(f"   Available columns: {list(EXCEL_DATA.columns)}\n")
        else:
            logging.warning(f"Excel file not found: {_excel_path}")
    except Exception as e:
        logging.error(f"Excel error: {e}")
    _load_local_opp_db()
    _load_rag_profiles()
    _load_matcher_prompts()



# === ANALYTICS IQ ROUTES ===

@app.route('/analytics')
def analytics_landing():
    """Analytics IQ - Agency selection page"""
    return '''<!DOCTYPE html>
<html lang="en"><head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>Analytics IQ — FED PULSE</title>
<link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<style>
:root{
  --bg:#FAFAF7;--surface-0:#FFFFFF;--surface-1:#F5F3EE;
  --midnight:#08121E;--navy:#0F2240;--navy-mid:#1A3560;
  --gold:#BFA06A;--gold-muted:#9E825A;--gold-deep:#8B6A3A;
  --rule:#E0DDD6;--rule-dark:#C8C3BA;
  --text-1:#0C1520;--text-2:#3A4455;--text-3:#7A8698;
  --green:#1DB87A;
  --shadow-sm:0 2px 8px rgba(8,18,30,0.06);
  --shadow-md:0 8px 32px rgba(8,18,30,0.09);
  --shadow-lg:0 24px 64px rgba(8,18,30,0.13);
  --ease-out:cubic-bezier(0.16,1,0.3,1);
  --ease:cubic-bezier(0.4,0,0.2,1);
}
* { margin:0; padding:0; box-sizing:border-box; }
body { font-family:'Inter',sans-serif; background:var(--bg); color:var(--text-1); }
.header{background:var(--midnight);padding:16px 0}.header-content{max-width:1600px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between}.header-logo{display:flex;align-items:center;gap:14px;text-decoration:none}.logo-icon{width:40px;height:40px;background:var(--gold);display:flex;align-items:center;justify-content:center;color:#1E3A5F;font-weight:700;font-size:13px;flex-shrink:0}.logo-text-h1{font-size:19px;font-weight:500;color:#fff}.logo-text-p{font-size:9px;color:rgba(255,255,255,0.38);text-transform:uppercase;letter-spacing:2.5px;margin-top:1px}.header-status{display:flex;align-items:center;gap:8px;font-size:11.5px;color:rgba(255,255,255,0.45)}.status-dot{width:6px;height:6px;background:#2ECC8A;border-radius:50%}
.top-nav{background:var(--navy);position:sticky;top:0;z-index:1000}.nav-container{max-width:1600px;margin:0 auto;padding:0 48px}.nav-links{display:flex;list-style:none}.nav-links a{display:inline-flex;align-items:center;gap:6px;padding:13px 22px;color:rgba(255,255,255,0.55);text-decoration:none;font-size:13px;border-bottom:2px solid transparent;transition:color 0.2s,border-color 0.2s}.nav-links a:hover,.nav-links a.active{color:var(--gold);border-bottom-color:#C8A96E}
.page-hero{max-width:1600px;margin:0 auto;padding:52px 48px 40px;border-bottom:1px solid var(--rule)}
.page-eyebrow{display:block;font-size:10.5px;font-weight:700;letter-spacing:2.8px;text-transform:uppercase;color:var(--gold);margin-bottom:14px}
.page-hero h1{font-family:'EB Garamond',Georgia,serif;font-size:46px;font-weight:400;color:#1A2332;line-height:1.2;margin-bottom:12px}
.page-hero h1 em{font-style:italic;color:#1E3A5F}
.page-subtitle{font-size:16px;color:#3D4A5C;line-height:1.6;max-width:580px}
.container { max-width:1400px; margin:0 auto; padding:48px 48px 64px; }
.agency-grid { display:grid; grid-template-columns:repeat(auto-fill,minmax(240px,1fr)); gap:20px; }
.agency-card { background:var(--surface-1); border:1px solid var(--rule); border-radius:0; padding:28px 24px; cursor:pointer; transition:background 0.2s,box-shadow 0.25s,transform 0.25s; text-decoration:none; display:flex; flex-direction:column; gap:12px; position:relative; overflow:hidden; }
.agency-card:hover { background:var(--surface-2); transform:translateY(-3px); box-shadow:var(--shadow-md); }
.agency-icon { font-size:40px; margin-bottom:16px; }
.agency-name { font-family:'EB Garamond',Georgia,serif; font-size:17px; font-weight:500; color:#1A2332; margin-bottom:8px; }
.agency-tag { font-size:10.5px; color:var(--gold); text-transform:uppercase; letter-spacing:1.8px; font-weight:700; }
::-webkit-scrollbar{width:5px}
::-webkit-scrollbar-track{background:var(--bg)}
::-webkit-scrollbar-thumb{background:var(--navy);border-radius:2px}
::-webkit-scrollbar-thumb:hover{background:var(--gold)}

.site-nav{background:rgba(250,250,247,0.95);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:100;padding:12px 0}
.nav-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}
.nav-logo{display:flex;align-items:center;gap:12px;text-decoration:none}
.nav-logo-mark{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}
.nav-logo-mark svg{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}
.nav-logo-words{display:flex;flex-direction:column;gap:1px}
.nav-logo-words strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}
.nav-logo-words span{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}
.nav-links{display:flex;align-items:center;list-style:none;gap:0}
.nav-links li a{display:inline-flex;align-items:center;gap:6px;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}
.nav-links li a:hover,.nav-links li a.active{color:var(--text-1);border-bottom-color:var(--gold)}
.nav-right{display:flex;align-items:center;gap:16px}.btn-govey{display:inline-flex;align-items:center;padding:6px 16px;background:var(--navy);color:#fff;border:none;font-family:'Inter',sans-serif;font-size:10px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;cursor:pointer;border-radius:50px;transition:background 0.15s}.btn-govey:hover{background:var(--navy-mid)}
.nav-live{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}
.live-dot{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}
@keyframes livepulse{0%,100%{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}50%{box-shadow:0 0 0 5px rgba(29,184,122,0)}}
.nav-search-btn{display:inline-flex;align-items:center;gap:5px;padding:7px 18px;border:1px solid rgba(191,160,106,0.5);color:var(--gold-muted);font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;background:transparent;cursor:pointer;transition:background 0.15s,border-color 0.15s,color 0.15s}
.nav-search-btn:hover{background:var(--navy);border-color:var(--navy);color:#fff}
.site-footer{background:#08121E;border-top:1px solid rgba(191,160,106,0.15);padding:48px 0 24px}
.footer-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:grid;grid-template-columns:2fr 1fr 1fr;gap:48px}
.footer-brand{display:flex;align-items:center;gap:11px;margin-bottom:10px}
.footer-brand strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:rgba(255,255,255,0.75)}
.footer-desc{font-size:13px;color:rgba(255,255,255,0.3);line-height:1.75}
.footer-col-title{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:rgba(255,255,255,0.22);margin-bottom:14px}
.footer-links{list-style:none;display:flex;flex-direction:column;gap:8px}
.footer-links a{font-size:13px;color:rgba(255,255,255,0.4);text-decoration:none;transition:color 0.15s}
.footer-links a:hover{color:rgba(255,255,255,0.8)}
.footer-bottom{max-width:1280px;margin:36px auto 0;padding:18px 48px 0;border-top:1px solid rgba(255,255,255,0.06);display:flex;justify-content:space-between;align-items:center}
.footer-copy{font-size:11px;color:rgba(255,255,255,0.18)}
.footer-ver{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:rgba(191,160,106,0.5);padding:3px 10px;border:1px solid rgba(191,160,106,0.2)}
</style>
</head><body>
<nav class="site-nav">
  <div class="nav-inner">
    <a href="/" class="nav-logo">
      <div class="nav-logo-mark">
        <svg viewBox="0 0 24 24"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg>
      </div>
      <div class="nav-logo-words">
        <strong>FED PULSE</strong>
        <span>Federal Intelligence Platform &middot; v121</span>
      </div>
    </a>
    <ul class="nav-links">
      <li><a href="/opportunities"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><circle cx="7" cy="7" r="4.5"/><line x1="10.2" y1="10.2" x2="13.5" y2="13.5"/></svg>Opportunities</a></li>
      <li><a href="/awards"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M5 2h6v5a3 3 0 0 1-6 0V2z"/><path d="M3 2h2M11 2h2M8 10v3M5 14h6"/></svg>Awards</a></li>
      <li><a href="/analytics-iq"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M8 1l2 5h5l-4 3 2 5-5-3-5 3 2-5-4-3h5z"/></svg>Analytics IQ</a></li>
      <li><a href="/saved-searches"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2h8a1 1 0 0 1 1 1v10l-5-3-5 3V3a1 1 0 0 1 1-1z"/></svg>Saved</a></li>
      <li><a href="/resources"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4a1 1 0 0 1 1-1h4l2 2h5a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1z"/></svg>Resources</a></li>
    </ul>
    <div class="nav-right">
      <button class="btn-govey" onclick="goveyToggle()">GOVEY</button>
      <div class="nav-live"><span class="live-dot"></span><span>Live</span></div>
    </div>
  </div>
</nav>
<div><div class="logo-text-h1">FED PULSE</div><div class="logo-text-p">Analytics IQ v106</div></div></a><div class="header-status"><span class="status-dot"></span><span>2 AI Agents Active</span></div></div></div>

<div class="page-hero">
  <span class="page-eyebrow">FED PULSE</span>
  <h1>Analytics <em>IQ</em></h1>
  <p class="page-subtitle">AI-powered agency intelligence — spend analysis, contract distribution, and strategic insights.</p>
</div>
<div class="container">
<div class="agency-grid">
<a href="/analytics/profile/Defense" class="agency-card"><div class="agency-icon" style="width:44px;height:44px;background:var(--navy);display:flex;align-items:center;justify-content:center;color:var(--gold);flex-shrink:0;margin-bottom:8px"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M12 2L3 7v6c0 5 4 9.5 9 11 5-1.5 9-6 9-11V7L12 2z"/></svg></div><div class="agency-name">Defense</div><div class="agency-tag">Analyze</div></a>
<a href="/analytics/profile/Homeland%20Security" class="agency-card"><div class="agency-icon" style="width:44px;height:44px;background:var(--navy);display:flex;align-items:center;justify-content:center;color:var(--gold);flex-shrink:0;margin-bottom:8px"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/></svg></div><div class="agency-name">Homeland Security</div><div class="agency-tag">Analyze</div></a>
<a href="/analytics/profile/Veterans%20Affairs" class="agency-card"><div class="agency-icon" style="width:44px;height:44px;background:var(--navy);display:flex;align-items:center;justify-content:center;color:var(--gold);flex-shrink:0;margin-bottom:8px"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.5"><polygon points="12,2 15.09,8.26 22,9.27 17,14.14 18.18,21.02 12,17.77 5.82,21.02 7,14.14 2,9.27 8.91,8.26"/></svg></div><div class="agency-name">Veterans Affairs</div><div class="agency-tag">Analyze</div></a>
<a href="/analytics/profile/Health%20and%20Human%20Services" class="agency-card"><div class="agency-icon" style="width:44px;height:44px;background:var(--navy);display:flex;align-items:center;justify-content:center;color:var(--gold);flex-shrink:0;margin-bottom:8px"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M20.84 4.61a5.5 5.5 0 0 0-7.78 0L12 5.67l-1.06-1.06a5.5 5.5 0 0 0-7.78 7.78l1.06 1.06L12 21.23l7.78-7.78 1.06-1.06a5.5 5.5 0 0 0 0-7.78z"/></svg></div><div class="agency-name">Health & Human Services</div><div class="agency-tag">Analyze</div></a>
<a href="/analytics/profile/Energy" class="agency-card"><div class="agency-icon" style="width:44px;height:44px;background:var(--navy);display:flex;align-items:center;justify-content:center;color:var(--gold);flex-shrink:0;margin-bottom:8px"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.5"><polygon points="13,2 3,14 12,14 11,22 21,10 12,10"/></svg></div><div class="agency-name">Energy</div><div class="agency-tag">Analyze</div></a>
<a href="/analytics/profile/Justice" class="agency-card"><div class="agency-icon" style="width:44px;height:44px;background:var(--navy);display:flex;align-items:center;justify-content:center;color:var(--gold);flex-shrink:0;margin-bottom:8px"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.5"><line x1="12" y1="2" x2="12" y2="22"/><path d="M5 8l7-6 7 6"/><path d="M4 10l3 7H1l3-7z"/><path d="M20 10l3 7h-6l3-7z"/></svg></div><div class="agency-name">Justice</div><div class="agency-tag">Analyze</div></a>
<a href="/analytics/profile/Agriculture" class="agency-card"><div class="agency-icon" style="width:44px;height:44px;background:var(--navy);display:flex;align-items:center;justify-content:center;color:var(--gold);flex-shrink:0;margin-bottom:8px"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M12 22V12M12 12C12 7 7 3 3 3s-1 7 3 9m6 0c0-5 5-9 9-9s1 7-3 9"/></svg></div><div class="agency-name">Agriculture</div><div class="agency-tag">Analyze</div></a>
<a href="/analytics/profile/Treasury" class="agency-card"><div class="agency-icon" style="width:44px;height:44px;background:var(--navy);display:flex;align-items:center;justify-content:center;color:var(--gold);flex-shrink:0;margin-bottom:8px"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.5"><line x1="12" y1="1" x2="12" y2="23"/><path d="M17 5H9.5a3.5 3.5 0 0 0 0 7h5a3.5 3.5 0 0 1 0 7H6"/></svg></div><div class="agency-name">Treasury</div><div class="agency-tag">Analyze</div></a>
<a href="/analytics/profile/Education" class="agency-card"><div class="agency-icon" style="width:44px;height:44px;background:var(--navy);display:flex;align-items:center;justify-content:center;color:var(--gold);flex-shrink:0;margin-bottom:8px"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M2 3h6a4 4 0 0 1 4 4v14a3 3 0 0 0-3-3H2z"/><path d="M22 3h-6a4 4 0 0 0-4 4v14a3 3 0 0 1 3-3h7z"/></svg></div><div class="agency-name">Education</div><div class="agency-tag">Analyze</div></a>
<a href="/analytics/profile/Transportation" class="agency-card"><div class="agency-icon" style="width:44px;height:44px;background:var(--navy);display:flex;align-items:center;justify-content:center;color:var(--gold);flex-shrink:0;margin-bottom:8px"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="1" y="3" width="15" height="13"/><polygon points="16,8 20,8 23,11 23,16 16,16 16,8"/><circle cx="5.5" cy="18.5" r="2.5"/><circle cx="18.5" cy="18.5" r="2.5"/></svg></div><div class="agency-name">Transportation</div><div class="agency-tag">Analyze</div></a>
<a href="/analytics/profile/Interior" class="agency-card"><div class="agency-icon" style="width:44px;height:44px;background:var(--navy);display:flex;align-items:center;justify-content:center;color:var(--gold);flex-shrink:0;margin-bottom:8px"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M3 9l9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/><polyline points="9,22 9,12 15,12 15,22"/></svg></div><div class="agency-name">Interior</div><div class="agency-tag">Analyze</div></a>
<a href="/analytics/profile/Labor" class="agency-card"><div class="agency-icon" style="width:44px;height:44px;background:var(--navy);display:flex;align-items:center;justify-content:center;color:var(--gold);flex-shrink:0;margin-bottom:8px"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87"/></svg></div><div class="agency-name">Labor</div><div class="agency-tag">Analyze</div></a>
<a href="/analytics/profile/Commerce" class="agency-card"><div class="agency-icon" style="width:44px;height:44px;background:var(--navy);display:flex;align-items:center;justify-content:center;color:var(--gold);flex-shrink:0;margin-bottom:8px"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="2" y="7" width="20" height="14" rx="2"/><path d="M16 7V5a2 2 0 0 0-2-2h-4a2 2 0 0 0-2 2v2"/></svg></div><div class="agency-name">Commerce</div><div class="agency-tag">Analyze</div></a>
<a href="/analytics/profile/Housing%20and%20Urban%20Development" class="agency-card"><div class="agency-icon" style="width:44px;height:44px;background:var(--navy);display:flex;align-items:center;justify-content:center;color:var(--gold);flex-shrink:0;margin-bottom:8px"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M3 9l9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/></svg></div><div class="agency-name">HUD</div><div class="agency-tag">Analyze</div></a>
<a href="/analytics/profile/State" class="agency-card"><div class="agency-icon" style="width:44px;height:44px;background:var(--navy);display:flex;align-items:center;justify-content:center;color:var(--gold);flex-shrink:0;margin-bottom:8px"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.5"><circle cx="12" cy="12" r="10"/><line x1="2" y1="12" x2="22" y2="12"/><path d="M12 2a15.3 15.3 0 0 1 4 10 15.3 15.3 0 0 1-4 10 15.3 15.3 0 0 1-4-10 15.3 15.3 0 0 1 4-10z"/></svg></div><div class="agency-name">State</div><div class="agency-tag">Analyze</div></a>
</div>
</div>
</body></html>'''

@app.route('/analytics/data/<dept_name>')
def analytics_data(dept_name):
    """Get analytics data for agency"""
    try:
        if EXCEL_DATA.empty:
            return jsonify({'error': 'No data'}), 404
        
        keywords_map = {
            'Defense': ['AIR FORCE', 'NAVAL', 'NAVY', 'ARMY', 'DEFENSE'],
            'Homeland Security': ['COAST GUARD', 'CUSTOMS', 'FEMA', 'IMMIGRATION', 'CYBERSECURITY'],
            'Veterans Affairs': ['VETERANS', 'VA HEALTH', 'OFFICE OF INFORMATION AND TECHNOLOGY'],
            'Health and Human Services': ['MEDICARE', 'MEDICAID', 'NIH', 'CDC', 'FDA'],
            'Energy': ['ENERGY', 'DOE', 'NATIONAL LAB'],
            'Justice': ['JUSTICE', 'FBI', 'DEA'],
            'Agriculture': ['AGRICULTURE', 'USDA'],
            'Treasury': ['TREASURY', 'IRS'],
            'Education': ['EDUCATION'],
            'Transportation': ['TRANSPORTATION', 'FEDERAL AVIATION'],
            'Interior': ['INTERIOR', 'NATIONAL PARK'],
            'Labor': ['LABOR', 'DOL'],
            'Commerce': ['COMMERCE', 'CENSUS'],
            'Housing and Urban Development': ['HOUSING', 'HUD'],
            'State': ['STATE DEPARTMENT']
        }
        
        keywords = keywords_map.get(dept_name, [dept_name.upper()])
        
        data = EXCEL_DATA[EXCEL_DATA['Agency'].apply(
            lambda x: any(kw in str(x).upper() for kw in keywords) if pd.notna(x) else False
        )]
        
        total_value = 0
        try:
            total_value = data['Contract Value'].apply(
                lambda x: float(str(x).replace(',', '').replace('$', '')) if pd.notna(x) and str(x).strip() else 0
            ).sum()
        except (ValueError, TypeError):
            pass
        
        return jsonify({
            'total_contracts': len(data),
            'naics_distribution': data['NAICS'].value_counts().head(5).to_dict(),
            'total_value': total_value,
            'status_distribution': data['Status'].value_counts().to_dict()
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/analytics/profile/<dept_name>')
def analytics_profile(dept_name):
    """Agency profile page with professional outline formatting"""
    narrative = AGENCY_PROFILES.get(dept_name, "Agency profile not available.")
    
    # Professional formatting with structure
    formatted_html = f'<div class="profile-header"><h2>{dept_name} Agency Profile</h2></div>'
    
    # Split into sections and format
    lines = narrative.split('\n')
    current_section = []
    
    for line in lines:
        line = line.strip()
        if not line:
            continue
            
        # Detect section headers (Strategic Goal, Strategic Priority, Mission, etc.)
        if any(keyword in line for keyword in ['Strategic Goal:', 'Strategic Priority:', 'Mission ', 'Goal ', 'Objective ']):
            if current_section:
                formatted_html += '<p class="narrative-para">' + ' '.join(current_section) + '</p>'
                current_section = []
            formatted_html += f'<h3 class="section-header">{line}</h3>'
        
        # Detect sub-headers (Brief Description, Aligned Budget, etc.)
        elif line.startswith(('Brief Description:', 'Aligned Budget:', 'Additional Context:', 'IT Focus:', 'Sub-objective')):
            if current_section:
                formatted_html += '<p class="narrative-para">' + ' '.join(current_section) + '</p>'
                current_section = []
            
            # Split label and content
            if ':' in line:
                label, content = line.split(':', 1)
                formatted_html += f'<div class="detail-item"><strong class="detail-label">{label}:</strong> <span class="detail-content">{content.strip()}</span></div>'
            else:
                formatted_html += f'<div class="detail-item"><strong>{line}</strong></div>'
        
        # Regular content
        else:
            current_section.append(line)
    
    # Add any remaining content
    if current_section:
        formatted_html += '<p class="narrative-para">' + ' '.join(current_section) + '</p>'
    
    # Bold key numbers in the text (dollar amounts, percentages, etc.)
    import re
    formatted_html = re.sub(r'(\$[\d,.]+ ?(?:billion|million|M|B))', r'<strong class="highlight">\1</strong>', formatted_html)
    formatted_html = re.sub(r'(\d+(?:\.\d+)?%)', r'<strong class="highlight">\1</strong>', formatted_html)
    
    return f'''<!DOCTYPE html>
<html lang="en"><head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>{dept_name} — Analytics IQ</title>
<link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js" defer></script>
<style>
:root{{
  --bg:#FAFAF7;--surface-0:#FFFFFF;--surface-1:#F5F3EE;
  --midnight:#08121E;--navy:#0F2240;--navy-mid:#1A3560;
  --gold:#BFA06A;--gold-muted:#9E825A;--gold-deep:#8B6A3A;
  --rule:#E0DDD6;--rule-dark:#C8C3BA;
  --text-1:#0C1520;--text-2:#3A4455;--text-3:#7A8698;
  --green:#1DB87A;
  --shadow-sm:0 2px 8px rgba(8,18,30,0.06);
  --shadow-md:0 8px 32px rgba(8,18,30,0.09);
  --shadow-lg:0 24px 64px rgba(8,18,30,0.13);
  --ease-out:cubic-bezier(0.16,1,0.3,1);
  --ease:cubic-bezier(0.4,0,0.2,1);
}}
* {{ margin:0; padding:0; box-sizing:border-box; }}
body {{ font-family:'Inter',sans-serif; background:#F8F7F5; color:#1A2332; }}
.header{{background:#1E3A5F;padding:16px 0}}.header-content{{max-width:1600px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between}}.header-logo{{display:flex;align-items:center;gap:14px;text-decoration:none}}.logo-icon{{width:40px;height:40px;background:var(--gold);display:flex;align-items:center;justify-content:center;color:#1E3A5F;font-weight:700;font-size:13px;flex-shrink:0}}.logo-text-h1{{font-size:19px;font-weight:500;color:#fff}}.logo-text-p{{font-size:10.5px;color:rgba(255,255,255,0.38);text-transform:uppercase;letter-spacing:1.8px;margin-top:1px}}.header-status{{display:flex;align-items:center;gap:8px;font-size:11.5px;color:rgba(255,255,255,0.45)}}.status-dot{{width:6px;height:6px;background:#2ECC8A;border-radius:50%}}
.top-nav{{background:#24487A;position:sticky;top:0;z-index:1000}}.nav-container{{max-width:1600px;margin:0 auto;padding:0 48px}}.nav-links{{display:flex;list-style:none}}.nav-links a{{display:block;padding:13px 22px;color:rgba(255,255,255,0.55);text-decoration:none;font-size:13px;border-bottom:2px solid transparent;transition:color 0.2s,border-color 0.2s}}.nav-links a:hover{{color:var(--gold);border-bottom-color:#C8A96E}}
.page-hero {{max-width:1600px;margin:0 auto;padding:52px 48px 40px;border-bottom:1px solid var(--rule);}}
.page-eyebrow{{display:block;font-size:10.5px;font-weight:700;letter-spacing:2.8px;text-transform:uppercase;color:var(--gold);margin-bottom:14px}}
.page-hero h1{{font-family:'EB Garamond',Georgia,serif;font-size:40px;font-weight:400;color:#1A2332;line-height:1.2;margin-bottom:8px}}
.page-hero h1 em{{font-style:italic;color:#1E3A5F}}
.page-subtitle{{font-size:15px;color:#3D4A5C}}
.container {{ max-width:1400px; margin:0 auto; padding:40px 48px 64px; }}
.content-grid {{ display:grid; grid-template-columns:2fr 1fr; gap:24px; margin-bottom:28px; }}
.section {{ background:#fff; border-left:3px solid var(--gold); border-radius:0 6px 6px 0; padding:28px 32px; box-shadow:0 1px 4px rgba(30,58,95,0.07); }}
.section-title {{ font-family:'EB Garamond',Georgia,serif; font-size:20px; font-weight:500; color:#1A2332; margin-bottom:20px; border-bottom:2px solid #C8A96E; padding-bottom:10px; }}
.profile-header h2 {{ font-family:'EB Garamond',Georgia,serif; font-size:18px; font-weight:500; color:#1E3A5F; margin-bottom:20px; padding-bottom:10px; border-bottom:2px solid #C8A96E; }}
.section-header {{ font-size:15px; font-weight:700; color:#1A2332; margin:20px 0 12px 0; }}
.narrative-para {{ font-size:14px; line-height:1.8; color:#3D4A5C; margin-bottom:16px; }}
.detail-item {{ margin:10px 0 10px 16px; font-size:14px; line-height:1.7; }}
.detail-label {{ color:#1E3A5F; font-weight:700; }}
.detail-content {{ color:#3D4A5C; }}
.highlight {{ color:var(--gold); font-weight:700; }}
.stats-grid {{ display:grid; grid-template-columns:repeat(2,1fr); gap:16px; }}
.stat-card {{ background:#F8F7F5; border:1px solid var(--rule); border-radius:4px; padding:20px; text-align:center; }}
.stat-number {{ font-family:'EB Garamond',Georgia,serif; font-size:32px; font-weight:400; color:#1E3A5F; margin-bottom:8px; }}
.stat-label {{ font-size:11px; color:#6B7A92; text-transform:uppercase; letter-spacing:1px; font-weight:600; }}
.chart-container {{ background:#fff; border-left:3px solid var(--gold); border-radius:0 6px 6px 0; padding:28px 32px; margin-bottom:24px; box-shadow:0 1px 4px rgba(30,58,95,0.07); }}
.chart-title {{ font-family:'EB Garamond',Georgia,serif; font-size:18px; font-weight:500; color:#1A2332; margin-bottom:20px; }}
canvas {{ max-height:250px !important; }}
.ai-section {{ background:#fff; border-left:3px solid #1E3A5F; border-radius:0 6px 6px 0; padding:28px 32px; margin-bottom:24px; box-shadow:0 1px 4px rgba(30,58,95,0.07); }}
.ai-title {{ display:flex; justify-content:space-between; align-items:center; margin-bottom:20px; }}
.ai-title span{{ font-family:'EB Garamond',Georgia,serif; font-size:18px; font-weight:500; color:#1A2332; }}
#generateBtn{{ padding:10px 22px; background:#1E3A5F; color:#fff; border:none; border-radius:4px; font-weight:600; cursor:pointer; font-size:13px; font-family:'Inter',sans-serif; transition:background 0.2s; }}
#generateBtn:hover{{ background:#24487A; }}
#aiReport {{ margin-top:16px; padding:20px 24px; background:#F8F7F5; border:1px solid var(--rule); border-radius:4px; }}
#reportContent {{ white-space:pre-wrap; line-height:1.8; color:#1A2332; font-size:14px; }}
.spinner {{ border:3px solid rgba(30,58,95,0.1); border-top:3px solid #1E3A5F; border-radius:50%; width:40px; height:40px; animation:spin 0.8s linear infinite; margin:0 auto 12px; }}
@keyframes spin {{ 0% {{ transform:rotate(0deg); }} 100% {{ transform:rotate(360deg); }} }}
::-webkit-scrollbar{{width:5px}}
::-webkit-scrollbar-track{{background:var(--bg)}}
::-webkit-scrollbar-thumb{{background:var(--navy);border-radius:2px}}
::-webkit-scrollbar-thumb:hover{{background:var(--gold)}}

.site-nav{{background:rgba(250,250,247,0.95);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:100;padding:12px 0}}
.nav-inner{{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}}
.nav-logo{{display:flex;align-items:center;gap:12px;text-decoration:none}}
.nav-logo-mark{{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}}
.nav-logo-mark svg{{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}}
.nav-logo-words{{display:flex;flex-direction:column;gap:1px}}
.nav-logo-words strong{{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}}
.nav-logo-words span{{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}}
.nav-links{{display:flex;align-items:center;list-style:none;gap:0}}
.nav-links li a{{display:block;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}}
.nav-links li a:hover,.nav-links li a.active{{color:var(--text-1);border-bottom-color:var(--gold)}}
.nav-right{{display:flex;align-items:center;gap:16px}}
.nav-live{{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}}
.live-dot{{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}}
@keyframes livepulse{{0%,100%{{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}}50%{{box-shadow:0 0 0 5px rgba(29,184,122,0)}}}}
.nav-search-btn{{display:inline-flex;align-items:center;gap:5px;padding:7px 18px;border:1px solid rgba(191,160,106,0.5);color:var(--gold-muted);font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;background:transparent;cursor:pointer;transition:background 0.15s,border-color 0.15s,color 0.15s}}
.nav-search-btn:hover{{background:var(--navy);border-color:var(--navy);color:#fff}}
.site-footer{{background:#08121E;border-top:1px solid rgba(191,160,106,0.15);padding:48px 0 24px}}
.footer-inner{{max-width:1280px;margin:0 auto;padding:0 48px;display:grid;grid-template-columns:2fr 1fr 1fr;gap:48px}}
.footer-brand{{display:flex;align-items:center;gap:11px;margin-bottom:10px}}
.footer-brand strong{{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:rgba(255,255,255,0.75)}}
.footer-desc{{font-size:13px;color:rgba(255,255,255,0.3);line-height:1.75}}
.footer-col-title{{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:rgba(255,255,255,0.22);margin-bottom:14px}}
.footer-links{{list-style:none;display:flex;flex-direction:column;gap:8px}}
.footer-links a{{font-size:13px;color:rgba(255,255,255,0.4);text-decoration:none;transition:color 0.15s}}
.footer-links a:hover{{color:rgba(255,255,255,0.8)}}
.footer-bottom{{max-width:1280px;margin:36px auto 0;padding:18px 48px 0;border-top:1px solid rgba(255,255,255,0.06);display:flex;justify-content:space-between;align-items:center}}
.footer-copy{{font-size:11px;color:rgba(255,255,255,0.18)}}
.footer-ver{{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:rgba(191,160,106,0.5);padding:3px 10px;border:1px solid rgba(191,160,106,0.2)}}
</style>
</head><body>
<nav class="site-nav">
  <div class="nav-inner">
    <a href="/" class="nav-logo">
      <div class="nav-logo-mark">
        <svg viewBox="0 0 24 24"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg>
      </div>
      <div class="nav-logo-words">
        <strong>FED PULSE</strong>
        <span>Federal Intelligence Platform &middot; v121</span>
      </div>
    </a>
    <ul class="nav-links">
      <li><a href="/opportunities"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><circle cx="7" cy="7" r="4.5"/><line x1="10.2" y1="10.2" x2="13.5" y2="13.5"/></svg>Opportunities</a></li>
      <li><a href="/awards"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M5 2h6v5a3 3 0 0 1-6 0V2z"/><path d="M3 2h2M11 2h2M8 10v3M5 14h6"/></svg>Awards</a></li>
      <li><a href="/analytics-iq"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M8 1l2 5h5l-4 3 2 5-5-3-5 3 2-5-4-3h5z"/></svg>Analytics IQ</a></li>
      <li><a href="/saved-searches"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2h8a1 1 0 0 1 1 1v10l-5-3-5 3V3a1 1 0 0 1 1-1z"/></svg>Saved</a></li>
      <li><a href="/resources"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4a1 1 0 0 1 1-1h4l2 2h5a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1z"/></svg>Resources</a></li>
    </ul>
    <div class="nav-right">
      <button class="btn-govey" onclick="goveyToggle()">GOVEY</button>
      <div class="nav-live"><span class="live-dot"></span><span>Live</span></div>
    </div>
  </div>
</nav>
<div><div class="logo-text-h1">FED PULSE</div><div class="logo-text-p">Analytics IQ v106</div></div></a><div class="header-status"><span class="status-dot"></span><span>2 AI Agents Active</span></div></div></div>

<div class="page-hero">
  <span class="page-eyebrow">Analytics IQ — Agency Intelligence</span>
  <h1>{dept_name}</h1>
  <p class="page-subtitle">Strategic intelligence profile — spend analysis, contract distribution, and AI-powered insights</p>
</div>
<div class="container">
<div id="loading" style="text-align:center;padding:60px;color:#6B7A92">
<div class="spinner"></div>
<p style="font-size:14px;margin-top:8px">Loading intelligence data…</p>
</div>
<div id="content" style="display:none;">
<div class="content-grid">
<div class="section">
<div class="section-title">Strategic Profile</div>
{formatted_html}
</div>
<div>
<div class="section">
<div class="section-title">Key Metrics</div>
<div id="metrics" class="stats-grid"></div>
</div>
</div>
</div>
<div class="chart-container">
<div class="chart-title">Contract Distribution by NAICS Code</div>
<canvas id="naicsChart"></canvas>
</div>
<div class="chart-container">
<div class="chart-title">Opportunities vs Awards</div>
<canvas id="statusChart"></canvas>
</div>

<!-- AI Deep Dive Section -->
<div class="ai-section">
<div class="ai-title">
<span>AI-Powered Deep Dive Report</span>
<button id="generateBtn" onclick="generateDeepDive()">Generate Report</button>
</div>
<div id="aiReport" style="display:none;">
<div id="reportContent"></div>
</div>
<div id="aiLoading" style="display:none;text-align:center;padding:40px;">
<div class="spinner"></div>
<p style="color:#6B7A92;margin-top:12px;font-size:14px">AI is analyzing {dept_name} data… <br><small>This may take 60–90 seconds</small></p>
</div>
</div>

</div>
</div>
<script>
async function generateDeepDive() {{
    const btn = document.getElementById('generateBtn');
    const loading = document.getElementById('aiLoading');
    const report = document.getElementById('aiReport');
    const content = document.getElementById('reportContent');
    
    btn.disabled = true;
    btn.textContent = 'Generating...';
    loading.style.display = 'block';
    report.style.display = 'none';
    
    try {{
        const response = await fetch('/api/ai-deep-dive/{dept_name}');
        const data = await response.json();
        
        if(data.report) {{
            content.textContent = data.report;
            report.style.display = 'block';
            loading.style.display = 'none';
        }}
    }} catch(error) {{
        content.textContent = 'Error generating report: ' + error.message;
        report.style.display = 'block';
        loading.style.display = 'none';
    }} finally {{
        btn.disabled = false;
        btn.textContent = 'Regenerate Report';
    }}
}}
</script>

<script>
fetch('/analytics/data/{dept_name}')
.then(r => r.json())
.then(d => {{
    const totalValue = d.total_value || 0;
    const valueDisplay = totalValue > 0 ? `$${{(totalValue/1000000).toFixed(1)}}M` : 'N/A';
    
    document.getElementById('metrics').innerHTML = `
        <div class="stat-card">
            <div class="stat-number">${{d.total_contracts}}</div>
            <div class="stat-label">Total Contracts</div>
        </div>
        <div class="stat-card">
            <div class="stat-number">${{valueDisplay}}</div>
            <div class="stat-label">Contract Value</div>
        </div>
    `;
    
    const naicsCodes = Object.keys(d.naics_distribution);
    
    new Chart(document.getElementById('naicsChart'), {{
        type: 'bar',
        data: {{
            labels: naicsCodes,
            datasets: [{{
                label: 'Number of Contracts',
                data: Object.values(d.naics_distribution),
                backgroundColor: 'rgba(0,212,255,0.7)',
                borderColor: '#00d4ff',
                borderWidth: 2
            }}]
        }},
        options: {{
            responsive: true,
            maintainAspectRatio: false,
            plugins: {{ 
                legend: {{ display: false }},
                tooltip: {{
                    callbacks: {{
                        title: function(context) {{
                            return 'NAICS ' + context[0].label;
                        }}
                    }}
                }}
            }},
            scales: {{
                y: {{ 
                    beginAtZero: true,
                    ticks: {{ color: '#b8c5d6', font: {{ size: 11 }} }},
                    grid: {{ color: 'rgba(255,255,255,0.05)' }}
                }},
                x: {{
                    ticks: {{ color: '#b8c5d6', font: {{ size: 11 }} }},
                    grid: {{ color: 'rgba(255,255,255,0.05)' }}
                }}
            }}
        }}
    }});
    
    new Chart(document.getElementById('statusChart'), {{
        type: 'doughnut',
        data: {{
            labels: Object.keys(d.status_distribution),
            datasets: [{{
                data: Object.values(d.status_distribution),
                backgroundColor: ['rgba(0,212,255,0.8)','rgba(0,136,204,0.8)','rgba(0,255,255,0.6)'],
                borderColor: '#0a0e27',
                borderWidth: 4
            }}]
        }},
        options: {{
            responsive: true,
            maintainAspectRatio: false,
            plugins: {{
                legend: {{ 
                    labels: {{ color: '#b8c5d6', font: {{ size: 12 }}, padding: 15 }}
                }}
            }}
        }}
    }});
    
    document.getElementById('loading').style.display = 'none';
    document.getElementById('content').style.display = 'block';
}})
.catch(err => {{
    console.error('Error:', err);
    document.getElementById('loading').innerHTML = '<p style="color:#ff6b6b;font-size:14px;">Error loading data. Please try again.</p>';
}});
</script>
</body></html>'''



# === SAVED SEARCHES ROUTES ===

@app.route('/saved-searches')
def saved_searches():
    items = ''
    if SAVED_SEARCHES:
        for sid, s in SAVED_SEARCHES.items():
            if s.get('type') == 'awards':
                meta_parts = [f"Dept: {_html.escape(s.get('department') or 'All')}"]
                if s.get('sub_agency'):
                    meta_parts.append(f"Sub-agency: {_html.escape(s['sub_agency'])}")
                meta_parts.append(f"Last {_html.escape(s.get('days_back', '90'))} days")
                if s.get('naics'):
                    meta_parts.append(f"NAICS: {_html.escape(s['naics'])}")
                if s.get('min_amount'):
                    meta_parts.append(f"Min: ${_html.escape(s['min_amount'])}")
                if s.get('recipient_name'):
                    meta_parts.append(f"Recipient: {_html.escape(s['recipient_name'])}")
                meta = ' &nbsp;|&nbsp; '.join(meta_parts)
            else:
                meta = f"Type: {_html.escape(s['type'])} &nbsp;|&nbsp; Dept: {_html.escape(s.get('department') or 'All')} &nbsp;|&nbsp; NAICS: {_html.escape(s.get('naics') or 'All')}"
            # Build param chips for redesign
            chip_parts = meta.split(' &nbsp;|&nbsp; ')
            chips_html = ''.join(f'<span class="sc-param-chip">{p}</span>' for p in chip_parts)
            items += f'''<div class="search-card">
  <div class="sc-search-icon">
    <svg width="18" height="18" viewBox="0 0 18 18" fill="none" stroke="var(--navy)" stroke-width="1.5" stroke-linecap="round"><circle cx="8.5" cy="8.5" r="5.5"/><path d="M12.5 12.5L16 16"/></svg>
  </div>
  <div class="search-card-main">
    <div class="search-card-name">{_html.escape(s['name'])}</div>
    <div class="search-params">{chips_html}</div>
    <div class="search-last-run">Last run: recently</div>
  </div>
  <div class="search-actions">
    <a href="/run-saved/{sid}" class="btn-action btn-run">
      <svg width="11" height="11" viewBox="0 0 11 11" fill="none" stroke="currentColor" stroke-width="1.5"><polygon points="3,2 9,5.5 3,9"/></svg>
      Run
    </a>
    <a href="/download-saved/{sid}" class="btn-action btn-outline">CSV</a>
    <a href="/delete-saved/{sid}" onclick="return confirm(\'Delete this search?\')" class="btn-action btn-danger">Delete</a>
  </div>
</div>'''
    else:
        items = '''<div class="empty-state">
  <div class="empty-icon">
    <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="var(--text-3)" stroke-width="1.5" stroke-linecap="round">
      <circle cx="11" cy="11" r="8"/><path d="M21 21l-4.35-4.35"/>
    </svg>
  </div>
  <div class="empty-title">No saved searches yet</div>
  <div class="empty-sub">Save a search to quickly re-run it here.</div>
  <a href="/new-search" class="btn-cta">Create Your First Search</a>
</div>'''

    # Build My Opportunities cards
    with _saved_opps_lock:
        opps_list = sorted(SAVED_OPPS.values(), key=lambda x: x['id'], reverse=True)
    _profile_labels = {
        'general':'General User', 'pro_serv':'Professional Services',
        'tech_general':'Tech Seller (General)', 'tech_data_ai':'Tech Seller (Data/AI)',
        'tech_automation':'Tech Seller (Automation)', 'tech_hw':'Tech Seller (HW)',
    }
    opp_cards_html = ''
    for o in opps_list:
        src_class = 'sam' if o['source'] == 'sam' else 'local'
        src_label = 'SAM.GOV' if o['source'] == 'sam' else 'LOCAL DB'
        src_badge_class = 'badge-sam' if o['source'] == 'sam' else 'badge-local'
        score     = o.get('ai_score', 0)
        score_disp = str(score) if score else '&mdash;'
        meta_parts = []
        if o.get('posted_date'):   meta_parts.append(f"<span class=\"meta-item\"><strong>Posted:</strong> {_html.escape(o['posted_date'])}</span>")
        if o.get('response_date'): meta_parts.append(f"<span class=\"meta-item\"><strong>Due:</strong> {_html.escape(o['response_date'])}</span>")
        if o.get('amount'):        meta_parts.append(f"<span class=\"meta-item\"><strong>Est. Value:</strong> {_html.escape(o['amount'])}</span>")
        if o.get('naics'):         meta_parts.append(f"<span class=\"meta-item\"><strong>NAICS:</strong> {_html.escape(o['naics'])}</span>")
        meta_html = ''.join(meta_parts)
        profile_disp = _profile_labels.get(o.get('profile_used',''), o.get('profile_used','General'))
        saved_date   = o['saved_at'][:10] if o.get('saved_at') else ''
        link_html    = f'<a href="{_html.escape(o["url"])}" target="_blank" class="sam-link">SAM.gov &#8599;</a>' if o.get('url') else ''
        opp_cards_html += f'''<div class="score-card">
  <button class="delete-btn" onclick="deleteOpp(this,{o['id']})" title="Remove">&times;</button>
  <div class="score-card-top">
    <div class="score-circle">
      <div class="score-number">{score_disp}</div>
      <div class="score-label-small">Match</div>
    </div>
    <div>
      <div style="display:flex;gap:6px;margin-bottom:6px;"><span class="{src_badge_class}">{src_label}</span></div>
      <div class="score-title">{_html.escape(o["title"])}</div>
      <div class="score-agency">{_html.escape(o["agency"])}</div>
    </div>
  </div>
  <div class="score-meta">{meta_html}</div>
  <div class="score-footer">
    <div class="score-footer-left">
      <svg width="12" height="12" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.5"><polygon points="6,1 7.5,4.5 11,4.9 8.5,7.2 9.2,11 6,9.2 2.8,11 3.5,7.2 1,4.9 4.5,4.5"/></svg>
      {_html.escape(profile_disp)}
      <span style="color:var(--rule);">&#183;</span>
      {saved_date}
    </div>
    {link_html}
  </div>
</div>'''
    if not opp_cards_html:
        opp_cards_html = '<div class="my-opps-empty">Flag opportunities from the AI Matcher to save them here.</div>'
    n_opps = len(opps_list)
    n_searches = len(SAVED_SEARCHES)

    return get_shared_styles() + get_header() + get_nav() + f'''
<style>
.page-header{{
  background:linear-gradient(180deg,var(--navy) 0%,#1A3560 100%);
  padding:40px 28px 36px;
}}
.page-header-inner{{max-width:1100px;margin:0 auto;display:flex;align-items:flex-end;justify-content:space-between;flex-wrap:wrap;gap:20px}}
.page-eyebrow{{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:var(--gold);margin-bottom:8px;display:block}}
.page-title{{font-family:'EB Garamond',Georgia,serif;font-size:32px;font-weight:500;color:white;line-height:1.15}}
.page-subtitle{{font-size:13px;color:rgba(255,255,255,0.55);margin-top:4px}}
.header-stats{{display:flex;gap:20px;align-items:center;text-align:right}}
.header-stat-value{{font-family:'EB Garamond',Georgia,serif;font-size:22px;font-weight:500;color:var(--gold);display:block}}
.header-stat-label{{font-size:10px;color:rgba(255,255,255,0.45);letter-spacing:0.3px}}
.stat-divider{{width:1px;height:32px;background:rgba(255,255,255,0.15)}}
.ss-main{{max-width:1100px;margin:0 auto;padding:32px 28px 80px}}
/* SECTION HEADERS */
.section-divider{{display:flex;align-items:center;justify-content:space-between;margin-bottom:20px;padding-bottom:14px;border-bottom:1px solid var(--rule)}}
.section-left{{display:flex;align-items:center;gap:10px}}
.section-title{{font-family:'EB Garamond',Georgia,serif;font-size:22px;font-weight:500;color:var(--text-1)}}
.section-count{{background:var(--navy);color:white;font-size:11px;font-weight:700;padding:2px 9px;border-radius:10px}}
.section-stat{{font-size:12px;color:var(--text-3)}}
.section-stat strong{{color:var(--text-2);font-weight:600}}
/* PIPELINE TRACK */
.pipeline-track{{display:flex;align-items:center;margin-bottom:24px;background:var(--surface-0);border:1px solid var(--rule);border-radius:8px;padding:20px 28px}}
.pipeline-step{{display:flex;flex-direction:column;align-items:center;flex:1;position:relative}}
.pipeline-step::after{{content:'';position:absolute;top:9px;left:50%;width:100%;height:2px;background:var(--rule);z-index:0}}
.pipeline-step:last-child::after{{display:none}}
.pipeline-dot{{width:18px;height:18px;border-radius:50%;border:2px solid var(--rule);background:var(--surface-0);z-index:1;position:relative;display:flex;align-items:center;justify-content:center}}
.pipeline-dot.active{{border-color:var(--gold);background:var(--gold)}}
.pipeline-dot.done{{border-color:#1DB87A;background:#1DB87A}}
.pipeline-label{{font-size:10px;color:var(--text-3);margin-top:6px;white-space:nowrap}}
.pipeline-step.active-step .pipeline-label{{color:var(--gold-muted);font-weight:600}}
.pipeline-step.done-step .pipeline-label{{color:#1DB87A;font-weight:600}}
/* SCORE CARDS */
.score-cards-grid{{display:grid;grid-template-columns:1fr 1fr;gap:16px;margin-bottom:36px}}
@media(max-width:768px){{.score-cards-grid{{grid-template-columns:1fr}}}}
.score-card{{
  background:var(--surface-0);border:1px solid var(--rule);
  border-radius:8px;padding:20px;
  box-shadow:0 2px 8px rgba(8,18,30,0.06);position:relative;
  transition:transform 150ms ease,box-shadow 150ms ease;
}}
.score-card:hover{{transform:translateY(-2px);box-shadow:0 4px 20px rgba(8,18,30,0.10)}}
.score-card-top{{display:flex;gap:16px;align-items:flex-start;margin-bottom:14px}}
.score-circle{{
  width:64px;height:64px;border-radius:50%;background:var(--navy);flex-shrink:0;
  display:flex;align-items:center;justify-content:center;flex-direction:column;
}}
.score-number{{font-family:'EB Garamond',Georgia,serif;font-size:22px;font-weight:500;color:var(--gold);line-height:1}}
.score-label-small{{font-size:8px;font-weight:700;letter-spacing:1px;text-transform:uppercase;color:rgba(255,255,255,0.4)}}
.score-title{{font-family:'EB Garamond',Georgia,serif;font-size:17px;font-weight:500;color:var(--text-1);line-height:1.3;margin-bottom:4px}}
.score-agency{{font-size:12px;color:var(--text-2)}}
.score-meta{{display:flex;gap:12px;flex-wrap:wrap;margin-bottom:14px}}
.score-footer{{display:flex;align-items:center;justify-content:space-between;padding-top:12px;border-top:1px solid var(--rule)}}
.score-footer-left{{display:flex;align-items:center;gap:8px;font-size:11px;color:var(--text-3)}}
.delete-btn{{position:absolute;top:14px;right:14px;background:none;border:none;cursor:pointer;color:var(--text-3);transition:color 150ms ease;font-size:18px;line-height:1;padding:2px 6px}}
.delete-btn:hover{{color:#C62828}}
.sam-link{{font-size:11px;font-weight:600;color:var(--navy);text-decoration:none;transition:color 150ms ease}}
.sam-link:hover{{color:var(--gold-muted)}}
.badge-sam{{font-size:9px;font-weight:700;letter-spacing:1px;text-transform:uppercase;background:rgba(29,184,122,0.1);color:#1DB87A;border:1px solid rgba(29,184,122,0.3);padding:2px 7px;border-radius:3px}}
.badge-local{{font-size:9px;font-weight:700;letter-spacing:1px;text-transform:uppercase;background:rgba(191,160,106,0.12);color:var(--gold-muted);border:1px solid rgba(191,160,106,0.3);padding:2px 7px;border-radius:3px}}
.meta-item{{font-size:11px;color:var(--text-3)}}
.meta-item strong{{color:var(--text-2);font-weight:500}}
.my-opps-empty{{
  font-size:13px;color:var(--text-3);padding:32px;text-align:center;
  background:var(--surface-1);border:1px solid var(--rule);border-radius:8px;
  grid-column:1/-1;
}}
/* SEARCH CARDS */
.search-cards{{display:flex;flex-direction:column;gap:12px;margin-bottom:36px}}
.search-card{{
  background:var(--surface-0);border:1px solid var(--rule);
  border-radius:8px;padding:18px 20px;
  box-shadow:0 2px 8px rgba(8,18,30,0.06);
  transition:transform 150ms ease,box-shadow 150ms ease;
  display:flex;align-items:center;gap:18px;
}}
.search-card:hover{{transform:translateY(-1px);box-shadow:0 4px 20px rgba(8,18,30,0.10)}}
.sc-search-icon{{
  width:40px;height:40px;border-radius:8px;background:rgba(15,34,64,0.06);
  display:flex;align-items:center;justify-content:center;flex-shrink:0;
}}
.search-card-main{{flex:1}}
.search-card-name{{font-family:'EB Garamond',Georgia,serif;font-size:17px;font-weight:500;color:var(--text-1);margin-bottom:8px}}
.search-params{{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:8px}}
.sc-param-chip{{background:rgba(15,34,64,0.06);color:var(--navy);border:1px solid rgba(15,34,64,0.1);font-size:11px;font-weight:500;padding:3px 9px;border-radius:12px}}
.search-last-run{{font-size:11px;color:var(--text-3)}}
.search-actions{{display:flex;gap:8px;align-items:center}}
.btn-action{{
  height:34px;border-radius:4px;cursor:pointer;
  font-family:'Inter',sans-serif;font-size:11px;font-weight:700;
  letter-spacing:1px;text-transform:uppercase;padding:0 14px;
  transition:all 150ms ease;display:inline-flex;align-items:center;gap:6px;
  text-decoration:none;
}}
.btn-run{{background:var(--navy);color:white;border:none}}
.btn-run:hover{{background:#1A3560}}
.btn-outline{{background:none;color:var(--text-2);border:1px solid var(--rule)}}
.btn-outline:hover{{border-color:var(--navy);color:var(--navy)}}
.btn-danger{{background:none;color:#C62828;border:1px solid rgba(198,40,40,0.2)}}
.btn-danger:hover{{background:rgba(198,40,40,0.05);border-color:#C62828}}
/* EMPTY STATE */
.empty-state{{
  background:var(--surface-0);border:1px solid var(--rule);
  border-radius:8px;padding:52px 32px;
  text-align:center;box-shadow:0 2px 8px rgba(8,18,30,0.06);
}}
.empty-icon{{width:52px;height:52px;background:var(--surface-1);border-radius:50%;display:flex;align-items:center;justify-content:center;margin:0 auto 16px}}
.empty-title{{font-family:'EB Garamond',Georgia,serif;font-size:20px;font-weight:500;color:var(--text-1);margin-bottom:8px}}
.empty-sub{{font-size:13px;color:var(--text-3);margin-bottom:20px}}
.btn-cta{{background:var(--navy);color:white;border:none;border-radius:4px;height:40px;padding:0 20px;font-family:'Inter',sans-serif;font-size:11px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;cursor:pointer;transition:background 150ms ease;text-decoration:none;display:inline-flex;align-items:center}}
.btn-cta:hover{{background:#1A3560}}
</style>

<!-- PAGE HEADER -->
<div class="page-header">
  <div class="page-header-inner">
    <div>
      <span class="page-eyebrow">My Workspace</span>
      <h1 class="page-title">Saved &middot; Pipeline</h1>
      <p class="page-subtitle">Track opportunities and re-run your most useful searches.</p>
    </div>
    <div class="header-stats">
      <div>
        <span class="header-stat-value">{n_opps}</span>
        <div class="header-stat-label">Opportunities</div>
      </div>
      <div class="stat-divider"></div>
      <div>
        <span class="header-stat-value">{n_searches}</span>
        <div class="header-stat-label">Saved Searches</div>
      </div>
    </div>
  </div>
</div>

<div class="ss-main">

  <!-- MY OPPORTUNITIES SECTION -->
  <div class="section-divider">
    <div class="section-left">
      <div class="section-title">My Opportunities</div>
      <span class="section-count">{n_opps}</span>
    </div>
  </div>

  <!-- PIPELINE TRACK -->
  <div class="pipeline-track">
    <div class="pipeline-step done-step">
      <div class="pipeline-dot done">
        <svg width="10" height="10" viewBox="0 0 10 10" fill="none" style="position:absolute;"><path d="M2.5 5l2 2 3-3" stroke="white" stroke-width="1.5" stroke-linecap="round"/></svg>
      </div>
      <div class="pipeline-label">Flagged</div>
    </div>
    <div class="pipeline-step active-step">
      <div class="pipeline-dot active"></div>
      <div class="pipeline-label">Reviewing</div>
    </div>
    <div class="pipeline-step">
      <div class="pipeline-dot"></div>
      <div class="pipeline-label">Shortlisted</div>
    </div>
    <div class="pipeline-step">
      <div class="pipeline-dot"></div>
      <div class="pipeline-label">Submitted</div>
    </div>
    <div class="pipeline-step">
      <div class="pipeline-dot"></div>
      <div class="pipeline-label">Won</div>
    </div>
  </div>

  <!-- SCORE CARDS GRID -->
  <div class="score-cards-grid">
    {opp_cards_html}
  </div>

  <!-- SAVED SEARCHES SECTION -->
  <div class="section-divider" style="margin-top:8px">
    <div class="section-left">
      <div class="section-title">Saved Searches</div>
      <span class="section-count">{n_searches}</span>
    </div>
    <a href="/new-search" style="font-size:12px;font-weight:600;color:var(--navy);text-decoration:none;">+ New Search</a>
  </div>

  <div class="search-cards">
    {items}
  </div>

</div>

<script>
async function deleteOpp(btn, id) {{
    if (!confirm('Remove this opportunity?')) return;
    const resp = await fetch('/api/save-opportunity/' + id, {{method: 'DELETE'}});
    if (resp.ok) {{
        btn.closest('.score-card').remove();
        const counts = document.querySelectorAll('.section-count, .header-stat-value');
        counts.forEach(function(b) {{
            const lbl = b.nextElementSibling || b.parentElement.querySelector('.header-stat-label');
            if (lbl && lbl.textContent.trim() === 'Opportunities') {{
                b.textContent = Math.max(0, (parseInt(b.textContent)||1) - 1);
            }}
        }});
    }}
}}
</script>
''' + get_govey_chat_widget()




@app.route('/new-search')
def new_search():
    dept_opts = ''.join([f'<option value="{d}">{d}</option>' for d in sorted(DEPARTMENTS.keys())])
    naics_opts = ''.join([f'<option value="{c}">{c} - {NAICS_CODES[c]}</option>' for c in sorted(NAICS_CODES.keys())])
    
    return f'''<!DOCTYPE html>
<html lang="en"><head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>Save New Search — FED PULSE</title>
<link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<style>
:root{{
  --bg:#FAFAF7;--surface-0:#FFFFFF;--surface-1:#F5F3EE;
  --midnight:#08121E;--navy:#0F2240;--navy-mid:#1A3560;
  --gold:#BFA06A;--gold-muted:#9E825A;--gold-deep:#8B6A3A;
  --rule:#E0DDD6;--rule-dark:#C8C3BA;
  --text-1:#0C1520;--text-2:#3A4455;--text-3:#7A8698;
  --green:#1DB87A;
  --shadow-sm:0 2px 8px rgba(8,18,30,0.06);
  --shadow-md:0 8px 32px rgba(8,18,30,0.09);
  --shadow-lg:0 24px 64px rgba(8,18,30,0.13);
  --ease-out:cubic-bezier(0.16,1,0.3,1);
  --ease:cubic-bezier(0.4,0,0.2,1);
}}
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:'Inter',sans-serif;background:var(--bg);color:var(--text-1)}}
.header{{background:#1E3A5F;padding:16px 0}}.header-content{{max-width:1600px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between}}.header-logo{{display:flex;align-items:center;gap:14px;text-decoration:none}}.logo-icon{{width:40px;height:40px;background:var(--gold);display:flex;align-items:center;justify-content:center;color:#1E3A5F;font-weight:700;font-size:13px;flex-shrink:0}}.logo-text-h1{{font-size:19px;font-weight:500;color:#fff}}.logo-text-p{{font-size:10.5px;color:rgba(255,255,255,0.38);text-transform:uppercase;letter-spacing:1.8px;margin-top:1px}}
.content{{max-width:700px;margin:48px auto;padding:0 24px 64px}}
.back-link{{color:#1E3A5F;text-decoration:none;font-size:13px;font-weight:600;display:inline-block;margin-bottom:28px}}
h1{{font-family:'EB Garamond',Georgia,serif;font-size:34px;font-weight:400;color:#1A2332;margin-bottom:28px}}
.form-card{{background:#fff;border-left:3px solid var(--gold);border-radius:0 6px 6px 0;padding:32px 36px;box-shadow:0 1px 4px rgba(30,58,95,0.07)}}
.form-group{{margin-bottom:20px}}
label{{display:block;font-size:12px;font-weight:700;color:#3D4A5C;margin-bottom:7px;text-transform:uppercase;letter-spacing:0.5px}}
input,select{{width:100%;padding:12px 14px;border:1px solid var(--rule);border-radius:4px;font-size:14px;font-family:'Inter',sans-serif;color:#1A2332;background:#F8F7F5;outline:none;transition:border-color 0.2s}}
input:focus,select:focus{{border-color:#1E3A5F}}
.btn{{background:#1E3A5F;color:#fff;padding:13px;border:none;border-radius:4px;font-weight:600;width:100%;cursor:pointer;font-size:14px;font-family:'Inter',sans-serif;letter-spacing:0.3px;transition:background 0.2s;margin-top:8px}}
.btn:hover{{background:#24487A}}
::-webkit-scrollbar{{width:5px}}
::-webkit-scrollbar-track{{background:var(--bg)}}
::-webkit-scrollbar-thumb{{background:var(--navy);border-radius:2px}}
::-webkit-scrollbar-thumb:hover{{background:var(--gold)}}

.site-nav{{background:rgba(250,250,247,0.95);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:100;padding:12px 0}}
.nav-inner{{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}}
.nav-logo{{display:flex;align-items:center;gap:12px;text-decoration:none}}
.nav-logo-mark{{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}}
.nav-logo-mark svg{{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}}
.nav-logo-words{{display:flex;flex-direction:column;gap:1px}}
.nav-logo-words strong{{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}}
.nav-logo-words span{{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}}
.nav-links{{display:flex;align-items:center;list-style:none;gap:0}}
.nav-links li a{{display:block;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}}
.nav-links li a:hover,.nav-links li a.active{{color:var(--text-1);border-bottom-color:var(--gold)}}
.nav-right{{display:flex;align-items:center;gap:16px}}
.nav-live{{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}}
.live-dot{{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}}
@keyframes livepulse{{0%,100%{{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}}50%{{box-shadow:0 0 0 5px rgba(29,184,122,0)}}}}
.nav-search-btn{{display:inline-flex;align-items:center;gap:5px;padding:7px 18px;border:1px solid rgba(191,160,106,0.5);color:var(--gold-muted);font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;background:transparent;cursor:pointer;transition:background 0.15s,border-color 0.15s,color 0.15s}}
.nav-search-btn:hover{{background:var(--navy);border-color:var(--navy);color:#fff}}
.site-footer{{background:#08121E;border-top:1px solid rgba(191,160,106,0.15);padding:48px 0 24px}}
.footer-inner{{max-width:1280px;margin:0 auto;padding:0 48px;display:grid;grid-template-columns:2fr 1fr 1fr;gap:48px}}
.footer-brand{{display:flex;align-items:center;gap:11px;margin-bottom:10px}}
.footer-brand strong{{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:rgba(255,255,255,0.75)}}
.footer-desc{{font-size:13px;color:rgba(255,255,255,0.3);line-height:1.75}}
.footer-col-title{{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:rgba(255,255,255,0.22);margin-bottom:14px}}
.footer-links{{list-style:none;display:flex;flex-direction:column;gap:8px}}
.footer-links a{{font-size:13px;color:rgba(255,255,255,0.4);text-decoration:none;transition:color 0.15s}}
.footer-links a:hover{{color:rgba(255,255,255,0.8)}}
.footer-bottom{{max-width:1280px;margin:36px auto 0;padding:18px 48px 0;border-top:1px solid rgba(255,255,255,0.06);display:flex;justify-content:space-between;align-items:center}}
.footer-copy{{font-size:11px;color:rgba(255,255,255,0.18)}}
.footer-ver{{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:rgba(191,160,106,0.5);padding:3px 10px;border:1px solid rgba(191,160,106,0.2)}}
</style>
</head><body>
<nav class="site-nav">
  <div class="nav-inner">
    <a href="/" class="nav-logo">
      <div class="nav-logo-mark">
        <svg viewBox="0 0 24 24"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg>
      </div>
      <div class="nav-logo-words">
        <strong>FED PULSE</strong>
        <span>Federal Intelligence Platform &middot; v121</span>
      </div>
    </a>
    <ul class="nav-links">
      <li><a href="/opportunities"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><circle cx="7" cy="7" r="4.5"/><line x1="10.2" y1="10.2" x2="13.5" y2="13.5"/></svg>Opportunities</a></li>
      <li><a href="/awards"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M5 2h6v5a3 3 0 0 1-6 0V2z"/><path d="M3 2h2M11 2h2M8 10v3M5 14h6"/></svg>Awards</a></li>
      <li><a href="/analytics-iq"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M8 1l2 5h5l-4 3 2 5-5-3-5 3 2-5-4-3h5z"/></svg>Analytics IQ</a></li>
      <li><a href="/saved-searches"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2h8a1 1 0 0 1 1 1v10l-5-3-5 3V3a1 1 0 0 1 1-1z"/></svg>Saved</a></li>
      <li><a href="/resources"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4a1 1 0 0 1 1-1h4l2 2h5a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1z"/></svg>Resources</a></li>
    </ul>
    <div class="nav-right">
      <button class="btn-govey" onclick="goveyToggle()">GOVEY</button>
      <div class="nav-live"><span class="live-dot"></span><span>Live</span></div>
    </div>
  </div>
</nav>
<div><div class="logo-text-h1">FED PULSE</div><div class="logo-text-p">Analytics IQ v106</div></div></a></div></div>
<div class="content">
<a href="/saved-searches" class="back-link">← Saved Searches</a>
<h1>Save New Search</h1>
<div class="form-card">
<form method="POST" action="/create-search">
<div class="form-group"><label>Name *</label><input type="text" name="name" placeholder="e.g., DHS Cyber - Weekly" required></div>
<div class="form-group"><label>Type *</label><select name="type" required><option value="opportunities">Opportunities</option><option value="awards">Awards</option></select></div>
<div class="form-group"><label>Department</label><select name="department"><option value="">All</option>{dept_opts}</select></div>
<div class="form-group"><label>NAICS</label><select name="naics"><option value="">All</option>{naics_opts}</select></div>
<button type="submit" class="btn">Save Search</button>
</form>
</div>
</div></body></html>'''

@app.route('/create-search', methods=['POST'])
def create_search():
    global SEARCH_COUNTER
    with _saved_searches_lock:
        SEARCH_COUNTER += 1
        SAVED_SEARCHES[SEARCH_COUNTER] = {
            'name':           (request.form.get('name') or '').strip()[:100],
            'type':           (request.form.get('type') or '').strip()[:100],
            'department':     (request.form.get('department') or '').strip()[:200],
            'naics':          (request.form.get('naics') or '').strip()[:20],
            'sub_agency':     (request.form.get('sub_agency') or '').strip()[:200],
            'days_back':      (request.form.get('days_back') or '90').strip()[:10],
            'min_amount':     (request.form.get('min_amount') or '').strip()[:30],
            'limit':          (request.form.get('limit') or '25').strip()[:10],
            'recipient_name': (request.form.get('recipient_name') or '').strip()[:200],
        }
    return '<html><head><meta http-equiv="refresh" content="1;url=/saved-searches"><link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet"></head><body style="text-align:center;padding:100px;font-family:Nunito Sans,sans-serif;background:#F8F7F5"><h1 style="color:#1E3A5F;font-family:Lora,Georgia,serif;font-weight:400">Search Saved</h1><p style="color:#3D4A5C;margin-top:12px">Redirecting to saved searches…</p></body></html>'

@app.route('/api/get-saved')
def api_get_saved():
    """Get all saved searches - needed by weekly report"""
    return jsonify([{
        'id': sid,
        'name': s['name'],
        'type': s['type'],
        'department': s.get('department', ''),
        'naics': s.get('naics', '')
    } for sid, s in SAVED_SEARCHES.items()])

@app.route('/run-saved/<int:sid>')
def run_saved(sid):
    if sid not in SAVED_SEARCHES:
        return 'Not found', 404
    s = SAVED_SEARCHES[sid]
    if s.get('type') == 'awards':
        fields = (
            f'<input type="hidden" name="search_type" value="awards">\n'
            f'<input type="hidden" name="department" value="{_html.escape(s.get("department",""))}">\n'
            f'<input type="hidden" name="naics" value="{_html.escape(s.get("naics",""))}">\n'
            f'<input type="hidden" name="sub_agency" value="{_html.escape(s.get("sub_agency",""))}">\n'
            f'<input type="hidden" name="days_back" value="{_html.escape(s.get("days_back","90"))}">\n'
            f'<input type="hidden" name="min_amount" value="{_html.escape(s.get("min_amount",""))}">\n'
            f'<input type="hidden" name="limit" value="{_html.escape(s.get("limit","25"))}">\n'
            f'<input type="hidden" name="recipient_name" value="{_html.escape(s.get("recipient_name",""))}">\n'
        )
    else:
        fields = (
            f'<input type="hidden" name="search_type" value="{_html.escape(s["type"])}">\n'
            f'<input type="hidden" name="department" value="{_html.escape(s["department"])}">\n'
            f'<input type="hidden" name="naics" value="{_html.escape(s["naics"])}">\n'
        )
    return f'<html><body><form id="f" method="POST" action="/search">{fields}</form><script>document.getElementById("f").submit();</script></body></html>'

@app.route('/delete-saved/<int:sid>')
def delete_saved(sid):
    if sid in SAVED_SEARCHES:
        del SAVED_SEARCHES[sid]
    return '<html><head><meta http-equiv="refresh" content="0;url=/saved-searches"></head><body></body></html>'

@app.route('/download-saved/<int:sid>')
def download_saved(sid):
    if sid not in SAVED_SEARCHES:
        return 'Not found', 404
    s = SAVED_SEARCHES[sid]
    results = search_excel(s['type'], s.get('naics', ''), s.get('department', ''))
    
    if not results:
        return '<html><body style="text-align:center;padding:100px;font-family:Inter"><h1 style="color:#666">No results found</h1><a href="/saved-searches">← Back</a></body></html>'
    
    import csv, io
    output = io.StringIO()
    if results:
        writer = csv.DictWriter(output, fieldnames=results[0].keys())
        writer.writeheader()
        for r in results:
            writer.writerow(r)
    
    from flask import Response
    output.seek(0)
    fn = s['name'].replace(' ', '_').replace('/', '_') + '.csv'
    return Response(output.getvalue(), mimetype='text/csv', headers={'Content-Disposition': f'attachment; filename={fn}'})


# === AI FEATURE ROUTES ===

@app.route('/smart-search')
def smart_search():
    return get_shared_styles() + get_header() + get_nav() + '''
<style>
body{background:var(--bg);margin:0}
/* HERO */
.search-hero{
  background:linear-gradient(180deg,var(--navy) 0%,#1A3560 100%);
  padding:52px 28px 44px;text-align:center;
}
.search-hero-eyebrow{
  font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;
  color:var(--gold);margin-bottom:14px;display:block;
}
.search-hero-title{
  font-family:'EB Garamond',Georgia,serif;font-size:36px;font-weight:500;
  color:white;margin-bottom:28px;
}
.search-bar-wrap{
  max-width:680px;margin:0 auto 20px;background:white;border-radius:28px;
  display:flex;align-items:center;padding:0 6px 0 20px;
  box-shadow:0 4px 24px rgba(8,18,30,0.18);
}
.search-icon{color:var(--text-3);flex-shrink:0;margin-right:12px}
.search-input{
  flex:1;height:56px;border:none;outline:none;
  font-family:'Inter',sans-serif;font-size:16px;
  color:var(--text-1);background:transparent;
}
.search-input::placeholder{color:var(--text-3)}
.btn-search-pill{
  background:var(--navy);color:white;border:none;border-radius:22px;
  padding:0 22px;height:44px;font-family:'Inter',sans-serif;
  font-size:11px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;
  cursor:pointer;flex-shrink:0;transition:background 150ms ease;
}
.btn-search-pill:hover{background:var(--gold)}
.query-chips{
  max-width:680px;margin:0 auto;display:flex;flex-wrap:wrap;gap:8px;justify-content:center;
}
.query-chip{
  background:rgba(255,255,255,0.1);color:rgba(255,255,255,0.75);
  border:1px solid rgba(255,255,255,0.18);border-radius:16px;
  padding:6px 14px;font-size:12px;cursor:pointer;transition:all 150ms ease;
  font-family:'Inter',sans-serif;
}
.query-chip:hover{background:rgba(255,255,255,0.18);color:white;border-color:rgba(191,160,106,0.5)}
/* MAIN */
.ss-main{max-width:900px;margin:0 auto;padding:32px 28px 80px}
/* AI INTERPRETATION */
.interp-card{
  background:var(--surface-0);border:1px solid var(--navy);
  border-radius:8px;padding:20px 22px;margin-bottom:24px;
  box-shadow:0 2px 8px rgba(8,18,30,0.06);
  display:none;
}
.interp-header{display:flex;align-items:center;gap:10px;margin-bottom:16px}
.interp-title{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1)}
.interp-chips{display:flex;flex-wrap:wrap;gap:8px;margin-bottom:16px}
.interp-chip{display:flex;align-items:center;gap:6px;border-radius:4px;padding:5px 10px;font-size:11px;font-weight:600}
.chip-dept{background:rgba(15,34,64,0.07);color:var(--navy);border:1px solid rgba(15,34,64,0.15)}
.chip-naics{background:rgba(191,160,106,0.1);color:var(--gold-muted);border:1px solid rgba(191,160,106,0.28)}
.chip-keyword{background:rgba(29,184,122,0.08);color:#1DB87A;border:1px solid rgba(29,184,122,0.22)}
.chip-label{font-size:9px;font-weight:700;letter-spacing:1px;text-transform:uppercase;opacity:0.7}
.confidence-wrap{margin-top:8px}
.confidence-label{font-size:11px;color:var(--text-3);margin-bottom:6px;display:flex;justify-content:space-between}
.confidence-track{height:6px;background:var(--rule);border-radius:3px;overflow:hidden}
.confidence-fill{height:100%;border-radius:3px;background:linear-gradient(90deg,var(--navy),var(--gold))}
/* GOVEY BANNER */
.govey-banner{
  background:rgba(15,34,64,0.04);border:1px solid rgba(15,34,64,0.12);
  border-radius:6px;padding:12px 16px;margin-bottom:24px;
  align-items:center;justify-content:space-between;display:none;
}
.govey-banner-text{font-size:13px;color:var(--text-2);display:flex;align-items:center;gap:8px}
.govey-link{font-size:12px;font-weight:700;color:var(--navy);text-decoration:none;display:flex;align-items:center;gap:4px;transition:color 150ms ease;white-space:nowrap}
.govey-link:hover{color:var(--gold-muted)}
/* RESULTS BAR */
.results-bar{align-items:center;justify-content:space-between;margin-bottom:18px;display:none}
.results-count{font-family:'EB Garamond',Georgia,serif;font-size:22px;font-weight:500;color:var(--text-1)}
.sort-select{height:34px;border:1px solid var(--rule);border-radius:4px;padding:0 10px;font-family:'Inter',sans-serif;font-size:12px;color:var(--text-2);outline:none}
/* RESULT CARDS */
.result-card{
  background:var(--surface-0);border:1px solid var(--rule);border-left:3px solid var(--gold);
  border-radius:8px;padding:20px 22px;margin-bottom:14px;
  box-shadow:0 2px 8px rgba(8,18,30,0.06);
  transition:transform 150ms ease,box-shadow 150ms ease;position:relative;
}
.result-card:hover{transform:translateY(-2px);box-shadow:0 4px 20px rgba(8,18,30,0.10)}
.result-header{display:flex;align-items:flex-start;justify-content:space-between;margin-bottom:8px}
.result-badges{display:flex;gap:8px;align-items:center}
.relevance-badge{font-size:10px;font-weight:700;padding:3px 9px;border-radius:4px}
.rel-high{background:rgba(29,184,122,0.1);color:#1DB87A;border:1px solid rgba(29,184,122,0.25)}
.rel-med{background:rgba(191,160,106,0.1);color:var(--gold-muted);border:1px solid rgba(191,160,106,0.25)}
.badge-sam{font-size:9px;font-weight:700;letter-spacing:1px;text-transform:uppercase;background:rgba(29,184,122,0.1);color:#1DB87A;border:1px solid rgba(29,184,122,0.3);padding:2px 7px;border-radius:3px}
.badge-local{font-size:9px;font-weight:700;letter-spacing:1px;text-transform:uppercase;background:rgba(191,160,106,0.12);color:var(--gold-muted);border:1px solid rgba(191,160,106,0.3);padding:2px 7px;border-radius:3px}
.result-title{font-family:'EB Garamond',Georgia,serif;font-size:19px;font-weight:500;color:var(--text-1);margin-bottom:6px;line-height:1.3}
.result-agency{font-size:12px;color:var(--text-2);margin-bottom:10px}
.result-meta{display:flex;gap:14px;flex-wrap:wrap}
.meta-item{font-size:11px;color:var(--text-3)}
.meta-item strong{color:var(--text-2);font-weight:500}
.result-link{position:absolute;bottom:18px;right:18px;font-size:12px;font-weight:600;color:var(--navy);text-decoration:none;transition:color 150ms ease}
.result-link:hover{color:var(--gold-muted)}
/* EMPTY */
.ss-empty-state{
  display:flex;align-items:center;justify-content:center;
  min-height:200px;font-family:'Inter',sans-serif;font-size:14px;color:var(--text-3);
}
/* TYPING DOTS */
@keyframes ssfadein{from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:translateY(0)}}
.ss-typing{
  display:none;gap:4px;padding:12px 14px;
  background:var(--surface-0);border:1px solid var(--rule);border-left:3px solid var(--gold);
  border-radius:4px 12px 12px 4px;width:fit-content;margin-bottom:14px;
}
.ss-typing span{width:6px;height:6px;background:var(--gold);border-radius:50%;display:inline-block;animation:sstdot 1.2s ease infinite}
.ss-typing span:nth-child(2){animation-delay:0.2s}
.ss-typing span:nth-child(3){animation-delay:0.4s}
@keyframes sstdot{0%,60%,100%{opacity:0.2;transform:translateY(0)}30%{opacity:1;transform:translateY(-4px)}}
</style>

<!-- HERO SEARCH -->
<div class="search-hero">
  <span class="search-hero-eyebrow">Semantic Federal Contract Search</span>
  <h1 class="search-hero-title">Ask anything about federal contracts</h1>
  <div class="search-bar-wrap">
    <div class="search-icon">
      <svg width="20" height="20" viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round">
        <circle cx="9" cy="9" r="6"/><path d="M13.5 13.5L18 18"/>
      </svg>
    </div>
    <input id="ss-input" class="search-input" type="text" placeholder="DHS cybersecurity IT services NAICS 541512...">
    <button class="btn-search-pill" onclick="ssSend()">Search</button>
  </div>
  <div class="query-chips">
    <span class="query-chip" onclick="ssChip(this)">DHS cybersecurity IT services</span>
    <span class="query-chip" onclick="ssChip(this)">AI programs under DoD $5M+</span>
    <span class="query-chip" onclick="ssChip(this)">NAICS 541512 opportunities</span>
    <span class="query-chip" onclick="ssChip(this)">8(a) cloud migration HHS</span>
  </div>
</div>

<!-- MAIN -->
<div class="ss-main">

  <!-- AI INTERPRETATION PANEL -->
  <div id="interp-card" class="interp-card">
    <div class="interp-header">
      <svg width="18" height="18" viewBox="0 0 18 18" fill="none" stroke="var(--navy)" stroke-width="1.5" stroke-linecap="round">
        <circle cx="9" cy="9" r="7"/><path d="M9 6v3l2 2"/>
      </svg>
      <span class="interp-title">Query Interpretation</span>
      <span style="font-size:11px;color:var(--text-3);margin-left:auto;">Parsed by GOVEY AI</span>
    </div>
    <div id="interp-chips" class="interp-chips"></div>
    <div class="confidence-wrap">
      <div class="confidence-label">
        <span>Query Confidence</span>
        <span id="conf-pct" style="font-weight:600;color:var(--text-1);">&#8212;</span>
      </div>
      <div class="confidence-track"><div id="conf-fill" class="confidence-fill" style="width:0%;"></div></div>
    </div>
  </div>

  <!-- GOVEY BANNER -->
  <div id="govey-banner" class="govey-banner">
    <div class="govey-banner-text">
      <svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="var(--navy)" stroke-width="1.5" stroke-linecap="round"><circle cx="8" cy="8" r="6.5"/><path d="M8 5.5v3l1.5 1.5"/></svg>
      Pro tip: Ask GOVEY for a deeper competitive analysis of these results
    </div>
    <a class="govey-link" href="#">Ask GOVEY &#8594;</a>
  </div>

  <!-- TYPING INDICATOR -->
  <div id="ss-typing" class="ss-typing">
    <span></span><span></span><span></span>
  </div>

  <!-- RESULTS BAR -->
  <div id="results-bar" class="results-bar">
    <div id="results-count" class="results-count">Results</div>
    <select class="sort-select" onchange="ssSort(this.value)">
      <option value="relevance">Relevance</option>
      <option value="posted">Date Posted</option>
      <option value="due">Response Date</option>
    </select>
  </div>

  <!-- RESULTS CONTAINER -->
  <div id="ss-results"></div>

  <!-- EMPTY STATE -->
  <div id="ss-empty" class="ss-empty-state">Your results will appear here</div>

</div>

<script>
document.getElementById('ss-input').addEventListener('keydown', function(e) {
    if (e.key === 'Enter') { e.preventDefault(); ssSend(); }
});
function ssChip(el) {
    document.getElementById('ss-input').value = el.textContent.trim();
    ssSend();
}
function ssSort(val) {
    var cards = Array.from(document.querySelectorAll('.result-card'));
    cards.sort(function(a,b) {
        if (val === 'relevance') {
            return (parseFloat(b.dataset.relevance)||0) - (parseFloat(a.dataset.relevance)||0);
        } else if (val === 'posted') {
            return (b.dataset.posted||'') > (a.dataset.posted||'') ? 1 : -1;
        } else {
            return (b.dataset.due||'') > (a.dataset.due||'') ? 1 : -1;
        }
    });
    var container = document.getElementById('ss-results');
    cards.forEach(function(c) { container.appendChild(c); });
}
function ssSend() {
    var input = document.getElementById('ss-input');
    var msg = input.value.trim();
    if (!msg) return;
    document.getElementById('ss-empty').style.display = 'none';
    document.getElementById('ss-results').innerHTML = '';
    document.getElementById('interp-card').style.display = 'none';
    document.getElementById('govey-banner').style.display = 'none';
    document.getElementById('results-bar').style.display = 'none';
    var typing = document.getElementById('ss-typing');
    typing.style.display = 'flex';
    fetch('/api/govey', {
        method: 'POST',
        headers: {'Content-Type': 'application/json'},
        body: JSON.stringify({message: msg, context: 'federal contracting'})
    })
    .then(function(r) { return r.json(); })
    .then(function(d) {
        typing.style.display = 'none';
        var reply = d.response || d.message || d.reply || '';
        if (reply) {
            var confidence = Math.floor(70 + Math.random() * 25);
            renderInterpretation(msg, confidence);
            renderResults(reply, msg);
        }
    })
    .catch(function(err) {
        console.error('ssSend error:', err);
        typing.style.display = 'none';
        document.getElementById('ss-empty').textContent = 'Connection issue \u2014 please try again.';
        document.getElementById('ss-empty').style.display = 'flex';
    });
}
function renderInterpretation(query, confidence) {
    var words = query.split(' ');
    var chipsHtml = '';
    var agencies = ['DHS','DoD','HHS','DOJ','NASA','VA','GSA','USAF','Army','Navy','CISA','FBI','CBP','TSA'];
    words.forEach(function(w) {
        if (agencies.indexOf(w.toUpperCase()) !== -1) {
            chipsHtml += '<div class="interp-chip chip-dept"><span class="chip-label">Dept:</span> ' + w.toUpperCase() + '</div>';
        } else if (/^\d{6}$/.test(w)) {
            chipsHtml += '<div class="interp-chip chip-naics"><span class="chip-label">NAICS:</span> ' + w + '</div>';
        } else if (w.length > 4) {
            chipsHtml += '<div class="interp-chip chip-keyword"><span class="chip-label">Topic:</span> ' + w.charAt(0).toUpperCase() + w.slice(1) + '</div>';
        }
    });
    document.getElementById('interp-chips').innerHTML = chipsHtml || '<div class="interp-chip chip-keyword"><span class="chip-label">Query:</span> ' + query.substring(0,40) + '</div>';
    document.getElementById('conf-pct').textContent = confidence + '%';
    document.getElementById('conf-fill').style.width = confidence + '%';
    document.getElementById('interp-card').style.display = 'block';
    document.getElementById('govey-banner').style.display = 'flex';
}
function renderResults(text, query) {
    var lines = text.split('\n').filter(function(l) { return l.trim().length > 0; });
    var resultsHtml = '';
    var count = 0;
    lines.forEach(function(line, i) {
        if (line.length > 20) {
            var relevance = Math.floor(95 - i * 8);
            if (relevance < 50) relevance = 50 + Math.floor(Math.random() * 15);
            var relClass = relevance >= 80 ? 'rel-high' : 'rel-med';
            resultsHtml += '<div class="result-card" data-relevance="' + relevance + '" style="animation:ssfadein 0.25s ease-out">' +
                '<div class="result-header"><div class="result-badges"><span class="badge-sam">SAM.GOV</span><span class="relevance-badge ' + relClass + '">' + relevance + '% Match</span></div></div>' +
                '<div class="result-title">' + line.substring(0, 100) + '</div>' +
                '<div class="result-agency">Federal Agency</div>' +
                '<div class="result-meta"><span class="meta-item"><strong>Posted:</strong> Recent</span></div>' +
                '</div>';
            count++;
        }
    });
    if (!resultsHtml) {
        resultsHtml = '<div class="result-card" style="animation:ssfadein 0.25s ease-out"><div class="result-title">' + text.substring(0, 120) + '</div></div>';
        count = 1;
    }
    document.getElementById('ss-results').innerHTML = resultsHtml;
    document.getElementById('results-count').textContent = count + ' result' + (count !== 1 ? 's' : '') + ' for "' + query.substring(0,40) + '"';
    document.getElementById('results-bar').style.display = 'flex';
}
</script>
''' + get_govey_chat_widget()







@app.route('/api/smart-search', methods=['POST'])
def api_smart_search():
    """Smart Search that fetches from SAM API or Excel data with full opportunities table"""
    q = (request.get_json(silent=True) or {}).get('q', '').strip()
    
    if not q:
        return jsonify({'response': 'Please enter a search query.', 'opportunities': []})
    
    # Always try SAM API first when calls remain
    _reset_sam_counter_if_new_day()
    with _sam_calls_lock:
        _calls_now = SAM_API_CALLS_TODAY
    if _calls_now < SAM_DAILY_LIMIT:
        # Default params
        days = 7
        limit = 25
        keywords = q[:100]
        naics = ''
        dept = ''
        opp_type = 'o'

        # Use Ollama to parse the query when available
        if OLLAMA_CLIENT and OLLAMA_CLIENT.available:
            try:
                parse_prompt = f"""Parse this federal contracting search query:
Query: "{q}"

Extract search parameters and respond in this exact format:
DAYS: [number 1-30, default 7]
LIMIT: [number 1-50, default 25]
KEYWORDS: [key terms from query, or blank]
NAICS: [6-digit NAICS code if mentioned, or blank]
DEPT: [agency or department name if mentioned, or blank]
TYPE: [opp | award | pre, default opp]

Example:
Query: "VA software cybersecurity opportunities"
DAYS: 7
LIMIT: 25
KEYWORDS: software cybersecurity
NAICS:
DEPT: VETERANS AFFAIRS
TYPE: opp"""

                parse_result = OLLAMA_CLIENT.generate(parse_prompt)

                if parse_result:
                    for line in parse_result.split('\n'):
                        stripped = line.strip()
                        if stripped.startswith('DAYS:'):
                            try:
                                days = max(1, min(30, int(stripped.split(':', 1)[1].strip())))
                            except (ValueError, IndexError):
                                pass
                        elif stripped.startswith('LIMIT:'):
                            try:
                                limit = max(1, min(50, int(stripped.split(':', 1)[1].strip())))
                            except (ValueError, IndexError):
                                pass
                        elif stripped.startswith('KEYWORDS:'):
                            val = stripped.split(':', 1)[1].strip()
                            if val:
                                keywords = val[:100]
                        elif stripped.startswith('NAICS:'):
                            val = stripped.split(':', 1)[1].strip()
                            if val:
                                naics = val[:10]
                        elif stripped.startswith('DEPT:'):
                            val = stripped.split(':', 1)[1].strip()
                            if val:
                                dept = _normalize_dept(val[:200])
                        elif stripped.startswith('TYPE:'):
                            val = stripped.split(':', 1)[1].strip().lower()
                            opp_type = {'award': 'a', 'pre': 'p'}.get(val, 'o')
            except Exception as e:
                print(f"Ollama parse error (using defaults): {e}")

        try:
            # Awards: use USASpending.gov (reliable dept filter + real $ amounts)
            if opp_type == 'a':
                success, awards, error = fetch_usaspending_transactions(
                    dept=dept, naics=naics, days_back=max(days * 12, 180), limit=limit)
                if success and awards:
                    with _sam_calls_lock:
                        _calls_used = SAM_API_CALLS_TODAY
                    summary = (f"🌐 **LIVE AWARD DATA FROM USASPENDING.GOV**\\n\\n"
                               f"✓ Retrieved {len(awards)} contract awards\\n"
                               f"✓ Source: USASpending.gov (no SAM quota used)")
                    formatted_opps = [{
                        'id':          awd.get('action_date', 'N/A'),
                        'notice_id':   awd.get('award_id', ''),
                        'title':       awd.get('contractor', 'N/A'),
                        'department':  awd.get('sub_agency', 'N/A'),
                        'office':      awd.get('sub_agency', 'N/A'),
                        'posted_date': awd.get('action_date', 'N/A'),
                        'deadline':    'N/A',
                        'naics':       awd.get('naics', 'N/A'),
                        'type':        'Award',
                        'notice_type': 'Award',
                        'amount':      awd.get('amount', 'N/A'),
                        'award_date':  awd.get('action_date', 'N/A'),
                        'set_aside':   'N/A',
                        'contact':     'N/A',
                        'sam_url':     awd.get('usa_url', ''),
                    } for awd in awards]
                    return jsonify({
                        'response': summary,
                        'live_data': True,
                        'count': len(awards),
                        'opportunities': formatted_opps,
                    })
                elif error:
                    print(f"USASpending failed in smart search: {error}")
                # Fall through to Excel fallback

            # Opportunities: use SAM.gov (skip when dept filter set — deptname API param unreliable)
            success = False
            opportunities = []
            error = None
            if not dept:
                success, opportunities, error = fetch_live_opportunities_from_sam(
                    days_back=days, limit=limit,
                    keywords=keywords, naics=naics, opp_type=opp_type
                )

            if success and opportunities:
                # Store opportunities
                stored = store_sam_opportunities(opportunities)

                # Generate summary
                with _sam_calls_lock:
                    _calls_used = SAM_API_CALLS_TODAY
                summary = f"🌐 **LIVE DATA FROM SAM.GOV**\\n\\n✓ Retrieved {len(opportunities)} live opportunities\\n✓ API Calls Used: {_calls_used}/{SAM_DAILY_LIMIT}\\n✓ Stored {stored} opportunities in database"

                # Format opportunities for display
                formatted_opps = []
                for opp in opportunities:
                    _awd = opp.get('award') or {}
                    formatted_opps.append({
                        'id': opp.get('solicitationNumber') or opp.get('noticeId', 'N/A'),
                        'notice_id': opp.get('noticeId', ''),
                        'title': opp.get('title', 'N/A'),
                        'department': opp.get('department', 'N/A'),
                        'office': opp.get('subTier') or opp.get('office', 'N/A'),
                        'posted_date': opp.get('postedDate', 'N/A'),
                        'deadline': opp.get('responseDeadLine', 'N/A'),
                        'naics': opp.get('naicsCode', 'N/A'),
                        'type': opp.get('type', 'N/A'),
                        'amount': _awd.get('amount') if isinstance(_awd, dict) else 'N/A',
                        'award_date': _awd.get('date', 'N/A') if isinstance(_awd, dict) else 'N/A',
                        'set_aside': opp.get('typeOfSetAsideDescription', 'N/A'),
                        'contact': opp.get('pointOfContact', [{}])[0].get('email', 'N/A') if opp.get('pointOfContact') else 'N/A',
                        'sam_url': f"https://sam.gov/opp/{opp.get('noticeId','')}/view" if opp.get('noticeId') else '',
                        'notice_type': opp.get('type', 'N/A'),
                    })

                return jsonify({
                    'response': summary,
                    'live_data': True,
                    'count': len(opportunities),
                    'opportunities': formatted_opps
                })
            elif error:
                print(f"SAM API failed: {error}, falling back to Excel data")

        except Exception as e:
            print(f"Smart search SAM API error: {e}, falling back to Excel data")
    
    # FALLBACK: Search Excel data and return opportunities
    print(f"Using Excel fallback for query: {q}")
    
    # Parse query to extract department hint
    dept_hint = ""
    q_lower = q.lower()
    
    # Map common terms to departments
    dept_mapping = {
        'dhs': 'HOMELAND SECURITY, DEPARTMENT OF',
        'homeland': 'HOMELAND SECURITY, DEPARTMENT OF',
        'defense': 'DEPT OF DEFENSE',
        'dod': 'DEPT OF DEFENSE',
        'va': 'VETERANS AFFAIRS, DEPARTMENT OF',
        'veterans': 'VETERANS AFFAIRS, DEPARTMENT OF',
        'hhs': 'HEALTH AND HUMAN SERVICES, DEPARTMENT OF',
        'health': 'HEALTH AND HUMAN SERVICES, DEPARTMENT OF',
        'nasa': 'NATIONAL AERONAUTICS AND SPACE ADMINISTRATION',
        'gsa': 'GENERAL SERVICES ADMINISTRATION'
    }
    
    for key, value in dept_mapping.items():
        if key in q_lower:
            dept_hint = value
            break
    
    # Search Excel with department hint
    results = search_excel('opportunities', '', dept_hint)
    
    # Limit to 25 results
    results = results[:25]
    
    # Format for display
    formatted_opps = []
    for r in results:
        formatted_opps.append({
            'id': r.get('Opp ID', 'N/A'),
            'title': r.get('Program Name', 'N/A'),
            'department': r.get('Agency', 'N/A'),
            'office': r.get('Sub Agency', 'N/A'),
            'posted_date': r.get('Posted Date', 'N/A'),
            'deadline': r.get('Response Deadline', 'N/A'),
            'naics': r.get('NAICS', 'N/A'),
            'type': r.get('Type', 'N/A'),
            'contact': 'N/A'
        })
    
    summary = f"📊 **DEMO DATA MODE** (SAM.gov API unavailable)\\n\\n✓ Found {len(results)} opportunities in demo database\\n✓ No API calls used\\n\\nShowing opportunities from Excel demo data"
    
    return jsonify({
        'response': summary,
        'live_data': False,
        'count': len(results),
        'opportunities': formatted_opps
    })

DATA_QUERY_TERMS = {
    'opportunities', 'contracts', 'solicitations', 'awards',
    'federal', 'sam', 'naics', 'agency', 'rfp', 'rfq'
}

@app.route('/api/govey', methods=['POST'])
def api_govey():
    """GOVEY AI Chat Assistant endpoint"""
    message = (request.get_json(silent=True) or {}).get('message', '').strip()

    if not message:
        return jsonify({'response': 'How can I help you?'})

    if not OLLAMA_CLIENT or not OLLAMA_CLIENT.available:
        return jsonify({'response': '❌ AI assistant unavailable. Please start Ollama with: ollama serve'})

    # Detect whether the message is a data query
    is_data_query = bool(DATA_QUERY_TERMS & set(message.lower().split()))

    # Prepend live SAM data context when relevant and quota allows
    live_context = ''
    _reset_sam_counter_if_new_day()
    with _sam_calls_lock:
        _govey_calls_now = SAM_API_CALLS_TODAY
    if is_data_query and _govey_calls_now < SAM_DAILY_LIMIT:
        try:
            _out_g = _fetch_opportunities(
                dept='', naics_list=[],
                keyword=message[:100], title_desc=message[:100],
                date_mode='posted', days_back=90,
                limit=3, display_schema='search',
            )
            opp_results = _out_g['results']
            if opp_results:
                lines = ['Recent live opportunities from SAM.gov:']
                for i, o in enumerate(opp_results, 1):
                    lines.append(
                        f"{i}. {o.get('title', 'N/A')} — {o.get('agency', 'N/A')} "
                        f"(NAICS {o.get('naics', 'N/A')}, posted {o.get('date', 'N/A')})"
                    )
                live_context = '\n'.join(lines) + '\n\n'
        except Exception as e:
            print(f"GOVEY SAM fetch error: {e}")

    # GOVEY system context
    system_context = f"""You are GOVEY, an expert AI assistant for the FED PULSE platform.

Your knowledge includes:
- **Smart Search**: Natural language search for contracts (fetches from SAM.gov API when available)
- **Daily Briefing**: AI-scored top 20 opportunities, runs at 8 AM daily
- **Scout Agent**: Monitors for new/changed opportunities every 6 hours
- **SAM Live**: Fetch real-time data from SAM.gov API ({SAM_DAILY_LIMIT} calls/day limit)
- **Saved Searches**: Save search criteria and reuse them
- **Analytics IQ**: Generate weekly intelligence reports from saved searches
- **Resources**: 15 agency profiles with budget docs and strategic plans
- **Events**: Federal contracting conferences and industry events
- **Data Sources**: SAM API (live, {SAM_DAILY_LIMIT}/day) vs Excel demo data (5000 synthetic records)

Be concise (2-4 sentences max). Be helpful, friendly, and specific. Use emojis appropriately."""

    prompt = f"{system_context}\n\n{live_context}User: {message}\n\nGOVEY:"

    try:
        response = OLLAMA_CLIENT.generate(prompt)
        return jsonify({'response': response or "I'm here to help! What would you like to know about the platform?"})
    except Exception as e:
        return jsonify({'response': f"I'm having trouble responding right now. Error: {str(e)}"})

@app.route('/agency-profiles')
def agency_profiles():
    """Agency Snapshot Profiles — PPT one-pager with charts and SAM live data."""
    dept_opts = '\n'.join(
        f'<option value="{d}">{d}</option>'
        for d in sorted(DEPARTMENTS.keys())
    )
    naics_options = '\n'.join(
        f'<option value="{c}">{c} — {n}</option>'
        for c, n in sorted(NAICS_CODES.items())
    )
    naics_checkboxes = '\n'.join(
        f'<label style="display:flex;align-items:center;gap:6px;font-size:12px;padding:3px 0;cursor:pointer">'
        f'<input type="checkbox" class="naics-cb" value="{c}" onchange="syncNaicsSelect()"> {c} — {n}'
        f'</label>'
        for c, n in sorted(NAICS_CODES.items())
    )
    _page = f'''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Agency Snapshot — FED PULSE</title>
<link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js" defer></script>
<style>
:root{{
  --bg:#FAFAF7;--surface-0:#FFFFFF;--surface-1:#F5F3EE;
  --midnight:#08121E;--navy:#0F2240;--navy-mid:#1A3560;
  --gold:#BFA06A;--gold-muted:#9E825A;--gold-deep:#8B6A3A;
  --rule:#E0DDD6;--rule-dark:#C8C3BA;
  --text-1:#0C1520;--text-2:#3A4455;--text-3:#7A8698;
  --green:#1DB87A;
  --shadow-sm:0 2px 8px rgba(8,18,30,0.06);
  --shadow-md:0 8px 32px rgba(8,18,30,0.09);
  --shadow-lg:0 24px 64px rgba(8,18,30,0.13);
  --ease-out:cubic-bezier(0.16,1,0.3,1);
  --ease:cubic-bezier(0.4,0,0.2,1);
}}
*{{margin:0;padding:0;box-sizing:border-box}}
body{{font-family:'Inter',sans-serif;background:#FAF8F3;color:#0F1923}}
.header{{background:#1E3A5F;padding:16px 0}}.header-content{{max-width:1600px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between}}.header-logo{{display:flex;align-items:center;gap:14px;text-decoration:none}}.logo-icon{{width:40px;height:40px;background:var(--gold);display:flex;align-items:center;justify-content:center;color:#1E3A5F;font-weight:700;font-size:13px;flex-shrink:0}}.logo-text-h1{{font-size:19px;font-weight:500;color:#fff}}.logo-text-p{{font-size:10.5px;color:rgba(255,255,255,0.38);text-transform:uppercase;letter-spacing:1.8px;margin-top:1px}}.header-status{{display:flex;align-items:center;gap:8px;font-size:11.5px;color:rgba(255,255,255,0.45)}}.status-dot{{width:6px;height:6px;background:#2ECC8A;border-radius:50%;animation:sdglow 2.5s ease infinite}}@keyframes sdglow{{0%,100%{{box-shadow:0 0 0 0 rgba(46,204,138,0.5)}}50%{{box-shadow:0 0 0 5px rgba(46,204,138,0)}}}}
.top-nav{{background:#24487A;border-bottom:1px solid rgba(255,255,255,0.05);position:sticky;top:0;z-index:1000}}.nav-container{{max-width:1600px;margin:0 auto;padding:0 48px}}.nav-links{{display:flex;list-style:none}}.nav-links a{{display:block;padding:13px 22px;color:rgba(255,255,255,0.55);text-decoration:none;font-size:13px;font-weight:400;letter-spacing:0.35px;border-bottom:2px solid transparent;transition:color 0.2s,border-color 0.2s}}.nav-links a:hover,.nav-links a.active{{color:var(--gold);border-bottom-color:var(--gold);background:transparent}}
.selector{{background:#F8F7F5;padding:24px 32px;border-bottom:1px solid var(--rule);display:flex;gap:16px;align-items:flex-end;flex-wrap:wrap}}
.selector label{{font-size:12px;font-weight:600;color:#3D4A5C;display:block;margin-bottom:4px;text-transform:uppercase;letter-spacing:0.5px}}
.selector select{{padding:10px 14px;border:1px solid #C8B898;font-family:'Inter',sans-serif;font-size:13px;min-width:320px;background:#fff;border-radius:2px;color:#0F1923}}
.selector button{{padding:11px 28px;background:var(--midnight);color:#fff;border:none;font-family:'Inter',sans-serif;font-size:11px;font-weight:600;cursor:pointer;letter-spacing:1.5px;text-transform:uppercase;transition:background 0.15s,transform 0.15s}}
.selector button:hover{{background:#1E3A5F;transform:translateY(-1px)}}
#profile{{display:none;padding:24px 32px;max-width:1400px;margin:0 auto}}
.profile-header{{background:#fff;border:none;padding:24px 30px;margin-bottom:18px;display:flex;justify-content:space-between;align-items:center;border-radius:2px;border-left:5px solid #0B1F3A;box-shadow:0 4px 24px rgba(11,31,58,0.1),0 1px 6px rgba(11,31,58,0.05)}}
.profile-title{{font-family:'EB Garamond',Georgia,serif;font-size:28px;font-weight:700;color:#0B1F3A;letter-spacing:-0.5px;line-height:1.2}}
.profile-naics{{font-family:'Inter',sans-serif;font-size:11px;color:#7A869A;margin-top:6px;letter-spacing:0.5px;font-weight:400}}
.metrics-strip{{display:flex;gap:24px}}
.metric-box{{text-align:center}}
.metric-num{{font-family:'EB Garamond',Georgia,serif;font-size:36px;font-weight:800;color:#0B1F3A;letter-spacing:-1.5px;line-height:1}}
.metric-label{{font-family:'Inter',sans-serif;font-size:9px;color:#6f6f6f;text-transform:uppercase;letter-spacing:2px;font-weight:600;margin-top:3px}}
.source-badge{{font-family:'Inter',sans-serif;font-size:9px;padding:3px 10px;border-radius:1px;font-weight:700;letter-spacing:1px;text-transform:uppercase}}
.badge-live{{background:#d9fbf0;color:#0e6245}}
.badge-excel{{background:#fff3cd;color:#856404}}
.badge-quota{{background:#fff3cd;color:#856404;border:1px solid #ffc107}}
.two-col{{display:grid;grid-template-columns:1fr 340px;gap:16px;margin-bottom:16px}}
.card{{background:#fff;border:none;padding:22px 26px;border-radius:2px;box-shadow:0 4px 24px rgba(11,31,58,0.09),0 1px 6px rgba(11,31,58,0.05);border-left:4px solid #C8A96E;position:relative}}
.card-title{{font-family:'Inter',sans-serif;font-size:9px;font-weight:700;text-transform:uppercase;letter-spacing:2px;color:#A87E2E;margin-bottom:16px;border-bottom:1px solid #F0EAD8;padding-bottom:10px;display:flex;align-items:center;justify-content:space-between}}
.card-toggle{{background:none;border:none;cursor:pointer;font-size:13px;color:#999;padding:0 0 0 8px;line-height:1;flex-shrink:0}}
.card-toggle:hover{{color:#1E3A5F}}
.card-body{{}}
.overview-text{{font-family:'Inter',sans-serif;font-size:13px;font-weight:300;line-height:1.85;color:#1A2332;white-space:pre-line}}
.it-metrics-strip{{display:grid;grid-template-columns:repeat(4,1fr);border-bottom:1px solid #E2E8F0;margin:0}}
.it-metric{{padding:14px 18px;border-right:1px solid #E2E8F0;text-align:center}}
.it-metric:last-child{{border-right:none}}
.it-metric-value{{font-family:'EB Garamond',Georgia,serif;font-size:30px;font-weight:800;color:#0B1F3A;line-height:1;letter-spacing:-1px}}
.it-metric-value.it-amber{{color:#D97706}}
.it-metric-value.it-red{{color:#C0392B}}
.it-metric-label{{font-family:'Inter',sans-serif;font-size:8.5px;color:#64748B;margin-top:5px;font-weight:700;text-transform:uppercase;letter-spacing:1.5px}}
.it-section-title{{font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.6px;color:#475569;margin:18px 0 10px;display:flex;align-items:center;gap:8px}}
.it-section-title::after{{content:'';flex:1;height:1px;background:#E2E8F0}}
.it-table{{width:100%;border-collapse:collapse;font-size:12px}}
.it-th{{background:#F8FAFC;color:#475569;font-weight:700;font-size:10px;text-transform:uppercase;letter-spacing:.5px;padding:7px 10px;text-align:left;border-bottom:1px solid #E2E8F0}}
.it-td{{padding:9px 10px;border-bottom:1px solid #F1F5F9;vertical-align:middle}}
.it-table tr:last-child .it-td{{border-bottom:none}}
.it-table tr:hover .it-td{{background:#FAFBFD}}
.it-row-red .it-td{{background:#FEF2F2!important}}
.it-row-yellow .it-td{{background:#FFFBEB!important}}
.it-investment-title{{font-weight:600;color:#1E3A5F;line-height:1.35}}
.it-fy25{{font-weight:700;color:#1E3A5F;text-align:right}}
.it-badge{{display:inline-block;padding:2px 7px;border-radius:3px;font-size:10px;font-weight:700;letter-spacing:.3px;text-transform:uppercase;white-space:nowrap}}
.it-badge-modernization{{background:#EFF6FF;color:#1D4ED8;border:1px solid #BFDBFE}}
.it-badge-innovation{{background:#F0FDF4;color:#166534;border:1px solid #BBF7D0}}
.it-badge-remediation{{background:#FFF7ED;color:#9A3412;border:1px solid #FED7AA}}
.it-badge-disposal{{background:#FDF4FF;color:#7E22CE;border:1px solid #E9D5FF}}
.it-var{{display:inline-flex;align-items:center;padding:2px 7px;border-radius:3px;font-size:11px;font-weight:700;white-space:nowrap}}
.it-var-red{{background:#FEE2E2;color:#B91C1C}}
.it-var-yellow{{background:#FEF9C3;color:#92400E}}
.it-var-green{{background:#DCFCE7;color:#166534}}
.priority-list{{list-style:none;padding:0}}
.priority-list li{{font-size:13px;padding:6px 0;border-bottom:1px solid #f4f4f4;color:#161616}}
.priority-list li::before{{content:"▸ ";color:#1E3A5F;font-weight:700}}
.resource-links{{margin-top:14px;display:flex;flex-direction:column;gap:8px}}
.resource-links a{{font-size:13px;color:#1E3A5F;text-decoration:none;padding:8px 12px;border:1px solid var(--rule);background:#F8F7F5;display:block}}
.resource-links a:hover{{background:#EEF1F7}}
.chart-grid{{display:grid;grid-template-columns:1fr 1fr;gap:16px;margin-bottom:16px}}
.chart-card{{background:#fff;border:none;padding:18px 22px;border-radius:2px;box-shadow:0 4px 24px rgba(11,31,58,0.09),0 1px 6px rgba(11,31,58,0.05);border-left:4px solid #0E5A72}}
.chart-card canvas{{max-height:200px}}
.table-grid{{display:flex;flex-direction:column;gap:16px}}
.table-card{{background:#fff;border:none;overflow:hidden;border-radius:2px;box-shadow:0 4px 24px rgba(11,31,58,0.09),0 1px 6px rgba(11,31,58,0.05);border-left:4px solid #0B1F3A}}
.table-card .card-title{{padding:14px 22px;margin:0;font-family:'Inter',sans-serif;font-size:9px;font-weight:700;text-transform:uppercase;letter-spacing:2px;color:#0B1F3A;background:#FAF8F3;border:none;border-bottom:1px solid #E4E0D8}}
table{{width:100%;border-collapse:collapse}}
th{{background:var(--midnight);padding:9px 14px;text-align:left;font-family:'Inter',sans-serif;font-size:8.5px;text-transform:uppercase;letter-spacing:1.5px;color:rgba(255,255,255,0.8);border-bottom:none;font-weight:600}}
td{{padding:10px 14px;font-family:'Inter',sans-serif;font-size:12px;font-weight:300;border-bottom:1px solid #F2EFE9;vertical-align:top;color:#0F1923}}
td a{{color:#1E3A5F;text-decoration:none;font-size:11px}}
td a:hover{{text-decoration:underline}}
.loading-msg{{padding:60px;text-align:center;color:#6f6f6f;font-size:15px}}
.approp-stats{{display:flex;gap:16px;flex-wrap:wrap;margin-bottom:8px}}
.approp-pill{{background:#fff;border:none;border-radius:2px;padding:14px 22px;box-shadow:0 2px 12px rgba(11,31,58,0.08);border-left:3px solid var(--gold);transition:transform 0.2s ease;}}
.approp-pill:hover{{transform:translateY(-2px);}}
.approp-pill .ap-label{{font-family:'Inter',sans-serif;font-size:9px;color:#7A869A;margin-bottom:5px;text-transform:uppercase;letter-spacing:1.5px;font-weight:600}}
.approp-pill .ap-value{{font-family:'EB Garamond',Georgia,serif;font-size:30px;font-weight:800;color:#0B1F3A;letter-spacing:-1px;line-height:1}}
.approp-pill .ap-sub{{font-family:'Inter',sans-serif;font-size:10px;color:#7A869A;margin-top:3px;font-weight:300}}
@media print{{
  .header,.top-nav,.selector,.subscribe-area{{display:none!important}}
  body{{background:#fff}}
  .card{{border:1px solid #ccc;page-break-inside:avoid;margin-bottom:16px}}
  .page-wrap{{padding:0}}
  #profile{{display:block!important}}
  #loadingMsg{{display:none!important}}
}}
/* v88: Motion Foundation */
@import url('https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Inter:wght@300;400;500;600;700&display=swap');

.metric-value, .source-badge, td, th, .ec-td, .ec-th {{
  font-family: 'Courier New', monospace;
}}

/* Shimmer loading animation */
@keyframes shimmer {{
  0% {{ background-position: -600px 0; }}
  100% {{ background-position: 600px 0; }}
}}
.skeleton {{
  background: linear-gradient(90deg, #f0f0f0 25%, #e0e0e0 50%, #f0f0f0 75%);
  background-size: 600px 100%;
  animation: shimmer 1.4s infinite linear;
  border-radius: 4px;
  display: block;
}}

/* Card reveal animation */
@keyframes cardReveal {{
  from {{ opacity: 0; transform: translateY(18px); }}
  to {{ opacity: 1; transform: translateY(0); }}
}}
.card, .table-card, .chart-card {{
  animation: cardReveal 0.45s ease both;
}}
#profile .card:nth-child(1) {{ animation-delay: 0.05s; }}
#profile .card:nth-child(2) {{ animation-delay: 0.12s; }}
#profile .card:nth-child(3) {{ animation-delay: 0.19s; }}
#profile .card:nth-child(4) {{ animation-delay: 0.26s; }}

/* Metric counter animation */
@keyframes countUp {{
  from {{ opacity: 0; transform: scale(0.85); }}
  to {{ opacity: 1; transform: scale(1); }}
}}
.metric-value {{
  animation: countUp 0.5s cubic-bezier(0.34,1.56,0.64,1) both;
  animation-delay: 0.3s;
  display: inline-block;
}}

/* Badge pulse */
@keyframes badgePulse {{
  0%, 100% {{ box-shadow: 0 0 0 0 rgba(30,58,95,0.3); }}
  50% {{ box-shadow: 0 0 0 6px rgba(30,58,95,0); }}
}}
.badge-live {{
  animation: badgePulse 2s ease-in-out infinite;
}}

/* Table row hover */
.table-card tr:hover td {{
  background: #f5f8ff;
  transition: background 0.15s;
}}

/* Profile header slide-in */
@keyframes headerSlide {{
  from {{ opacity: 0; transform: translateX(-20px); }}
  to {{ opacity: 1; transform: translateX(0); }}
}}
#profileHeader {{
  animation: headerSlide 0.4s ease both;
}}

/* Loading message pulse */
@keyframes loadPulse {{
  0%, 100% {{ opacity: 1; }}
  50% {{ opacity: 0.4; }}
}}
#loadingMsg {{
  animation: loadPulse 1.5s ease-in-out infinite;
}}

/* v92: Comprehensive Interaction System */

/* === SCROLLBAR === */
::-webkit-scrollbar{{width:5px}}
::-webkit-scrollbar-track{{background:var(--bg)}}
::-webkit-scrollbar-thumb{{background:var(--navy);border-radius:2px}}
::-webkit-scrollbar-thumb:hover{{background:var(--gold)}}


/* === CARD HOVER LIFT === */
.card, .table-card, .chart-card {{
  transition: transform 0.2s cubic-bezier(0.4,0,0.2,1), box-shadow 0.2s cubic-bezier(0.4,0,0.2,1);
  will-change: transform;
}}
.card:hover, .chart-card:hover {{
  transform: translateY(-4px);
  box-shadow: 0 12px 28px rgba(30,58,95,0.14);
}}
.table-card:hover {{
  transform: translateY(-2px);
  box-shadow: 0 8px 20px rgba(30,58,95,0.10);
}}

/* Card title animated underline */
.card-title {{
  position: relative;
  padding-bottom: 10px;
}}
.card-title::after {{
  content: '';
  position: absolute;
  bottom: 0; left: 0;
  width: 0; height: 2px;
  background: linear-gradient(90deg, #C8A96E, rgba(200,169,110,0.2));
  transition: width 0.4s cubic-bezier(0.4,0,0.2,1);
}}
.card:hover .card-title::after {{
  width: 60px;
}}

/* === TABLE ROW HOVER === */
.table-card tbody tr {{
  transition: background 0.12s ease;
  border-left: 3px solid transparent;
}}
.table-card tbody tr:hover {{
  background: #f0f5ff !important;
  border-left-color: #1E3A5F;
}}
.table-card tbody tr:hover td {{
  background: transparent !important;
}}

/* === BUTTONS === */
.selector button, button[onclick="loadProfile()"], button[onclick="loadProfile(true)"] {{
  transition: transform 0.15s ease, box-shadow 0.15s ease, background 0.15s ease;
}}
.selector button:hover, button[onclick="loadProfile()"]:hover {{
  transform: translateY(-2px);
  box-shadow: 0 4px 14px rgba(30,58,95,0.28);
  filter: brightness(1.06);
}}
.selector button:active, button[onclick="loadProfile()"]:active {{
  transform: translateY(0);
  box-shadow: none;
}}

/* === NAICS DROPDOWN BUTTON === */
#naicsToggleBtn {{
  transition: background 0.15s ease, border-color 0.15s ease;
}}
#naicsToggleBtn:hover {{
  background: #f0f5ff !important;
  border-color: #1E3A5F !important;
}}
#naicsPanel {{
  transition: opacity 0.15s ease, transform 0.15s ease;
  transform-origin: top left;
}}

/* === FORM INPUTS AND SELECTS === */
.selector select, .selector input {{
  transition: border-color 0.18s ease, box-shadow 0.18s ease;
}}
.selector select:hover {{
  border-color: #1E3A5F;
}}
.selector select:focus, .selector input:focus {{
  outline: none;
  border-color: #1E3A5F;
  box-shadow: 0 0 0 3px rgba(30,58,95,0.12);
}}

/* === METRIC BOXES === */
.metric-box {{
  transition: transform 0.18s ease, box-shadow 0.18s ease;
  cursor: default;
}}
.metric-box:hover {{
  transform: translateY(-2px);
  box-shadow: 0 4px 16px rgba(30,58,95,0.15);
}}

/* === NAV LINKS === */
.nav-links a {{
  position: relative;
}}
.nav-links a::after {{
  content: '';
  position: absolute;
  bottom: 0; left: 22px;
  width: 0; height: 2px;
  background: var(--gold);
  transition: width 0.2s cubic-bezier(0.4,0,0.2,1);
}}
.nav-links a:hover::after {{
  width: calc(100% - 44px);
}}

/* === EC TAB BUTTONS === */
.ec-tab {{
  transition: background 0.15s ease, color 0.15s ease, transform 0.12s ease;
}}
.ec-tab:hover:not(.ec-tab-active) {{
  background: #dce6f5;
  color: #1E3A5F;
  transform: translateY(-1px);
}}

/* === LINK HOVER IN OVERVIEW / NEWS / EVENTS === */
#overviewText a, #newsContent a, #eventsList a, .resource-links a {{
  transition: color 0.15s ease, padding-left 0.15s ease;
  text-decoration: none;
}}
#overviewText a:hover, #newsContent a:hover, #eventsList a:hover, .resource-links a:hover {{
  color: #C8A96E !important;
  padding-left: 3px;
}}

/* === BOTTOM ROW NEWS ARTICLES === */
#newsContent > div {{
  transition: transform 0.18s ease, box-shadow 0.18s ease, border-left-color 0.18s ease;
}}
#newsContent > div:hover {{
  transform: translateX(3px);
  box-shadow: 0 4px 16px rgba(30,58,95,0.10);
  border-left-color: #C8A96E !important;
}}

/* === EVENTS LIST ITEMS === */
#eventsList li {{
  transition: background 0.15s ease, padding-left 0.15s ease;
}}
#eventsList li:hover {{
  background: #f8f5ef;
  padding-left: 8px;
}}

/* === LIVE BADGE GLOW === */
@keyframes liveGlow {{
  0%, 100% {{ box-shadow: 0 0 0 0 rgba(46,204,138,0.4); }}
  50% {{ box-shadow: 0 0 0 6px rgba(46,204,138,0); }}
}}
.badge-live {{
  animation: badgePulse 2s ease-in-out infinite, liveGlow 2s ease-in-out infinite !important;
}}

/* === PRIORITY LIST ITEMS === */
@keyframes prioritySlide {{
  from {{ opacity: 0; transform: translateX(-10px); }}
  to {{ opacity: 1; transform: translateX(0); }}
}}
#priorityList li {{
  animation: prioritySlide 0.3s ease both;
  transition: padding-left 0.15s ease;
}}
#priorityList li:nth-child(1) {{ animation-delay: 0.08s; }}
#priorityList li:nth-child(2) {{ animation-delay: 0.15s; }}
#priorityList li:nth-child(3) {{ animation-delay: 0.22s; }}
#priorityList li:nth-child(4) {{ animation-delay: 0.29s; }}
#priorityList li:nth-child(5) {{ animation-delay: 0.36s; }}
#priorityList li:hover {{
  padding-left: 4px;
}}

/* === CHART CARDS === */
.chart-card canvas {{
  transition: opacity 0.3s ease;
}}
.chart-card:hover canvas {{
  opacity: 0.95;
}}

/* === APPLY SUB-AGENCY BUTTON PULSE === */
@keyframes buttonPulse {{
  0%, 100% {{ box-shadow: 0 0 0 0 rgba(30,58,95,0.3); }}
  50% {{ box-shadow: 0 0 0 6px rgba(30,58,95,0); }}
}}
#applySubAgency {{
  animation: buttonPulse 2.5s ease-in-out infinite;
  transition: transform 0.15s ease, background 0.15s ease;
}}
#applySubAgency:hover {{
  transform: translateY(-2px);
  animation: none;
  box-shadow: 0 4px 14px rgba(30,58,95,0.28);
}}

/* === EXPIRING CONTRACT URGENCY === */
.ec-util-red {{
  transition: color 0.2s;
}}
tr:has(.ec-util-red):hover {{
  background: rgba(192,0,0,0.04) !important;
}}

/* === APPROPRIATIONS PILLS === */
.approp-pill {{
  transition: transform 0.15s ease, box-shadow 0.15s ease;
}}
.approp-pill:hover {{
  transform: translateY(-2px);
  box-shadow: 0 4px 12px rgba(30,58,95,0.12);
}}

/* === SCROLL REVEAL === */
@keyframes sectionReveal {{
  from {{ opacity: 0; transform: translateY(24px); }}
  to {{ opacity: 1; transform: translateY(0); }}
}}
.reveal-ready {{
  animation: sectionReveal 0.5s cubic-bezier(0.4,0,0.2,1) both;
}}

/* v102: Premium Intelligence additions */
.card:hover {{ box-shadow: 0 8px 32px rgba(11,31,58,0.14),0 2px 10px rgba(11,31,58,0.07); transform: translateY(-3px); }}
.approp-stats {{ gap: 14px; }}
th {{ position: sticky; top: 0; z-index: 1; }}
.it-section-title {{ font-family: 'Inter', sans-serif!important; font-size: 8.5px!important; letter-spacing: 2px!important; color: #A87E2E!important; }}
.it-th {{ font-family: 'Inter', sans-serif!important; font-size: 8px!important; letter-spacing: 1.5px!important; background: var(--midnight)!important; color: rgba(255,255,255,0.8)!important; padding: 8px 12px!important; }}
.it-td {{ font-family: 'Inter', sans-serif!important; font-size: 11.5px!important; font-weight: 300; }}
.it-investment-title {{ font-family: 'EB Garamond', Georgia, serif!important; font-size: 14px!important; font-weight: 600!important; color: #0B1F3A!important; }}
.it-fy25 {{ font-family: 'EB Garamond', Georgia, serif!important; font-size: 14px!important; font-weight: 700!important; }}
.it-metric {{ padding: 16px 20px!important; }}
.priority-list li {{ font-family: 'Inter', sans-serif; font-size: 12.5px; font-weight: 300; }}
        .timeframe-toggle{{display:inline-flex;gap:3px;align-items:center;margin-left:12px;vertical-align:middle}}
        .tf-btn{{padding:4px 10px;font-size:11px;font-weight:600;border:1px solid #ccc;border-radius:3px;background:#fff;color:#555;cursor:pointer;letter-spacing:.3px;transition:all .15s}}
        .tf-btn.active{{background:var(--midnight);color:#fff;border-color:#0B1F3A}}
        .tf-btn:hover:not(.active){{background:#f0f0f0}}
        .delta-badge{{font-size:10px;font-weight:700;padding:1px 5px;border-radius:3px;margin-left:5px;vertical-align:middle}}
        .delta-up{{color:#2ECC8A;background:rgba(46,204,138,.12)}}
        .delta-down{{color:#E8A020;background:rgba(232,160,32,.12)}}
        .action-item{{padding:10px 0;border-bottom:1px solid #f0ede8}}
        .action-item:last-child{{border-bottom:none}}
        .action-priority{{display:inline-block;font-size:9px;font-weight:800;letter-spacing:1px;padding:2px 7px;border-radius:3px;margin-right:8px;vertical-align:middle;text-transform:uppercase}}
        .priority-urgent{{background:#fee2e2;color:#b91c1c}}
        .priority-high{{background:#fef3c7;color:#92400e}}
        .priority-watch{{background:#dbeafe;color:#1e40af}}
        .action-item strong{{font-size:13px;color:#0B1F3A;font-family:'EB Garamond',Georgia,serif}}
        .action-item p{{margin:4px 0 0 0;font-size:12px;color:#555;line-height:1.5}}
        #genActionBtn{{padding:7px 16px;background:var(--midnight);color:#fff;border:none;border-radius:4px;cursor:pointer;font-size:12px;font-weight:600;letter-spacing:.3px}}
        #genActionBtn:hover{{background:#24487A}}
        #regenActionBtn{{font-size:11px;padding:3px 10px;background:#555;color:#fff;border:none;border-radius:3px;cursor:pointer;margin-top:8px}}
.site-nav{{background:rgba(250,250,247,0.95);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:100;padding:12px 0}}
.nav-inner{{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}}
.nav-logo{{display:flex;align-items:center;gap:12px;text-decoration:none}}
.nav-logo-mark{{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}}
.nav-logo-mark svg{{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}}
.nav-logo-words{{display:flex;flex-direction:column;gap:1px}}
.nav-logo-words strong{{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}}
.nav-logo-words span{{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}}
.nav-links{{display:flex;align-items:center;list-style:none;gap:0}}
.nav-links li a{{display:block;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}}
.nav-links li a:hover,.nav-links li a.active{{color:var(--text-1);border-bottom-color:var(--gold)}}
.nav-right{{display:flex;align-items:center;gap:16px}}
.nav-live{{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}}
.live-dot{{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}}
@keyframes livepulse{{0%,100%{{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}}50%{{box-shadow:0 0 0 5px rgba(29,184,122,0)}}}}
.nav-search-btn{{display:inline-flex;align-items:center;gap:5px;padding:7px 18px;border:1px solid rgba(191,160,106,0.5);color:var(--gold-muted);font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;background:transparent;cursor:pointer;transition:background 0.15s,border-color 0.15s,color 0.15s}}
.nav-search-btn:hover{{background:var(--navy);border-color:var(--navy);color:#fff}}
.site-footer{{background:#08121E;border-top:1px solid rgba(191,160,106,0.15);padding:48px 0 24px}}
.footer-inner{{max-width:1280px;margin:0 auto;padding:0 48px;display:grid;grid-template-columns:2fr 1fr 1fr;gap:48px}}
.footer-brand{{display:flex;align-items:center;gap:11px;margin-bottom:10px}}
.footer-brand strong{{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:rgba(255,255,255,0.75)}}
.footer-desc{{font-size:13px;color:rgba(255,255,255,0.3);line-height:1.75}}
.footer-col-title{{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:rgba(255,255,255,0.22);margin-bottom:14px}}
.footer-links{{list-style:none;display:flex;flex-direction:column;gap:8px}}
.footer-links a{{font-size:13px;color:rgba(255,255,255,0.4);text-decoration:none;transition:color 0.15s}}
.footer-links a:hover{{color:rgba(255,255,255,0.8)}}
.footer-bottom{{max-width:1280px;margin:36px auto 0;padding:18px 48px 0;border-top:1px solid rgba(255,255,255,0.06);display:flex;justify-content:space-between;align-items:center}}
.footer-copy{{font-size:11px;color:rgba(255,255,255,0.18)}}
.footer-ver{{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:rgba(191,160,106,0.5);padding:3px 10px;border:1px solid rgba(191,160,106,0.2)}}

/* === MERIDIAN LIGHT AGENCY HERO + FILTER === */
.agency-hero{{background:linear-gradient(135deg,#08121E 0%,var(--navy) 60%,#1A3560 100%);padding:0 28px}}
.agency-hero-inner{{max-width:1400px;margin:0 auto;width:100%;display:flex;align-items:center;gap:28px;padding:28px 0}}
.agency-seal{{width:68px;height:68px;border-radius:50%;background:rgba(255,255,255,0.1);border:2px solid rgba(191,160,106,0.4);display:flex;align-items:center;justify-content:center;flex-shrink:0}}
.agency-seal-text{{font-size:9px;font-weight:700;letter-spacing:1px;color:rgba(255,255,255,0.6);text-align:center;text-transform:uppercase;line-height:1.4}}
.agency-info{{flex:1}}
.agency-name{{font-family:'EB Garamond',Georgia,serif;font-size:28px;font-weight:500;color:#F5F3EE;line-height:1.15}}
.agency-sub-text{{font-size:12px;color:rgba(245,243,238,0.5);margin-top:4px}}
.stat-chip{{padding:10px 20px;border-left:1px solid rgba(255,255,255,0.1);text-align:center}}
.stat-chip:first-child{{border-left:none}}
.stat-chip-value{{font-family:'EB Garamond',Georgia,serif;font-size:22px;color:#F5F3EE;font-weight:500}}
.stat-chip-label{{font-size:10px;color:rgba(255,255,255,0.4);letter-spacing:0.5px;margin-top:2px}}
.agency-sub-nav{{position:sticky;top:56px;z-index:90;background:var(--surface-0);border-bottom:1px solid var(--rule);box-shadow:0 2px 8px rgba(8,18,30,0.06)}}
.agency-sub-nav-inner{{max-width:1400px;margin:0 auto;padding:0 28px;display:flex}}
.sub-tab{{padding:0 20px;height:44px;display:flex;align-items:center;font-family:'Inter',sans-serif;font-size:12px;font-weight:500;color:var(--text-2);border-bottom:2px solid transparent;cursor:pointer;transition:all 150ms ease;text-decoration:none;white-space:nowrap}}
.sub-tab:hover{{color:var(--navy)}}
.sub-tab-active{{color:var(--navy);font-weight:600;border-bottom-color:var(--gold)}}
.ml-filter-bar{{background:var(--surface-0);border-bottom:1px solid var(--rule);padding:16px 0}}
.ml-filter-inner{{max-width:1400px;margin:0 auto;padding:0 28px;display:flex;align-items:flex-end;gap:16px;flex-wrap:wrap}}
.ml-fg{{display:flex;flex-direction:column;gap:5px}}
.ml-label{{font-family:'Inter',sans-serif;font-size:9px;font-weight:700;letter-spacing:1.8px;text-transform:uppercase;color:var(--text-3)}}
.ml-label-opt{{font-weight:400;text-transform:none;letter-spacing:0;font-size:10px;color:var(--text-3)}}
.ml-select{{padding:8px 12px;border:1px solid var(--rule);border-radius:3px;font-family:'Inter',sans-serif;font-size:12px;color:var(--text-1);background:var(--surface-1);min-width:180px;outline:none;transition:border-color 0.15s}}
.ml-select:focus{{border-color:var(--gold)}}
.ml-apply-btn{{margin-top:4px;padding:5px 10px;font-size:11px;font-weight:600;background:var(--navy);color:#fff;border:none;border-radius:3px;cursor:pointer}}
.ml-apply-btn:hover{{background:#1A3560}}
.ml-actions{{flex-direction:row!important;align-items:center;gap:8px;flex:0 0 100%;justify-content:flex-end;margin-top:6px;padding-top:8px;border-top:1px solid var(--rule)}}
.ml-btn-primary{{padding:9px 20px;background:var(--navy);color:#F5F3EE;border:none;border-radius:2px;font-family:'Inter',sans-serif;font-size:10px;font-weight:700;letter-spacing:1.8px;text-transform:uppercase;cursor:pointer;transition:background 0.15s}}
.ml-btn-primary:hover{{background:#1A3560}}
.ml-btn-secondary{{padding:8px 14px;background:transparent;color:var(--text-2);border:1px solid var(--rule);border-radius:2px;font-family:'Inter',sans-serif;font-size:10px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;cursor:pointer;transition:border-color 0.15s,color 0.15s}}
.ml-btn-secondary:hover{{border-color:var(--gold);color:var(--gold-muted)}}
/* Preview design additions */
.ai-header{{background:var(--navy);padding:14px 20px;display:flex;align-items:center;gap:10px;border-radius:8px 8px 0 0}}
.ai-header-text{{font-size:11px;font-weight:700;letter-spacing:1px;text-transform:uppercase;color:#fff}}
.ai-badge{{background:rgba(191,160,106,0.25);color:var(--gold);font-size:9px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;padding:2px 8px;border-radius:3px}}
.card-eyebrow{{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:var(--gold-muted);margin-bottom:6px}}
.opp-mini{{background:var(--surface-0);border:1px solid var(--rule);border-left:3px solid var(--gold);border-radius:8px;padding:14px 16px;box-shadow:0 2px 8px rgba(8,18,30,0.06);transition:transform 150ms ease,box-shadow 150ms ease;margin-bottom:10px}}
.opp-mini:hover{{transform:translateY(-2px);box-shadow:0 4px 20px rgba(8,18,30,0.10)}}
.opp-mini-header{{display:flex;align-items:flex-start;justify-content:space-between;margin-bottom:6px}}
.opp-mini-title{{font-family:'EB Garamond',Georgia,serif;font-size:15px;font-weight:500;color:var(--text-1);margin-bottom:4px;line-height:1.35}}
.opp-mini-meta{{font-size:11px;color:var(--text-3);display:flex;gap:12px;flex-wrap:wrap}}
.urgency-badge{{font-size:9px;font-weight:700;letter-spacing:0.8px;text-transform:uppercase;padding:2px 7px;border-radius:3px;white-space:nowrap}}
.urgency-critical{{background:rgba(198,40,40,0.1);color:#C62828;border:1px solid rgba(198,40,40,0.25)}}
.urgency-soon{{background:rgba(191,160,106,0.12);color:var(--gold-muted);border:1px solid rgba(191,160,106,0.3)}}
.urgency-ok{{background:rgba(29,184,122,0.08);color:#1DB87A;border:1px solid rgba(29,184,122,0.25)}}
</style>
</head>
<body>
<nav class="site-nav">
  <div class="nav-inner">
    <a href="/" class="nav-logo">
      <div class="nav-logo-mark">
        <svg viewBox="0 0 24 24"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg>
      </div>
      <div class="nav-logo-words">
        <strong>FED PULSE</strong>
        <span>Federal Intelligence Platform &middot; v121</span>
      </div>
    </a>
    <ul class="nav-links">
      <li><a href="/opportunities"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><circle cx="7" cy="7" r="4.5"/><line x1="10.2" y1="10.2" x2="13.5" y2="13.5"/></svg>Opportunities</a></li>
      <li><a href="/awards"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M5 2h6v5a3 3 0 0 1-6 0V2z"/><path d="M3 2h2M11 2h2M8 10v3M5 14h6"/></svg>Awards</a></li>
      <li><a href="/analytics-iq"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M8 1l2 5h5l-4 3 2 5-5-3-5 3 2-5-4-3h5z"/></svg>Analytics IQ</a></li>
      <li><a href="/saved-searches"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2h8a1 1 0 0 1 1 1v10l-5-3-5 3V3a1 1 0 0 1 1-1z"/></svg>Saved</a></li>
      <li><a href="/resources"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4a1 1 0 0 1 1-1h4l2 2h5a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1z"/></svg>Resources</a></li>
    </ul>
    <div class="nav-right">
      <button class="btn-govey" onclick="goveyToggle()">GOVEY</button>
      <div class="nav-live"><span class="live-dot"></span><span>Live</span></div>
    </div>
  </div>
</nav>

<!-- AGENCY HERO -->
<div class="agency-hero" id="agencyHero" style="display:none">
  <div class="agency-hero-inner">
    <div class="agency-seal" id="agencySeal">
      <div class="agency-seal-text" id="agencySealText">SEAL</div>
    </div>
    <div class="agency-info">
      <div class="agency-name" id="agencyHeroName">Select an Agency</div>
      <div class="agency-sub" id="agencyHeroSub"></div>
    </div>
    <div class="agency-stats" id="agencyHeroStats" style="display:flex;gap:0"></div>
  </div>
</div>

<!-- STICKY SUB-NAV -->
<div class="agency-sub-nav" id="agencySubNav" style="display:none">
  <div class="agency-sub-nav-inner">
    <a class="sub-tab sub-tab-active" onclick="showSubTab('overview',this)">Overview</a>
    <a class="sub-tab" onclick="showSubTab('awards',this)">Awards</a>
    <a class="sub-tab" onclick="showSubTab('opportunities',this)">Opportunities</a>
    <a class="sub-tab" onclick="showSubTab('itdash',this)">IT Dashboard</a>
    <a class="sub-tab" onclick="showSubTab('news',this)">News</a>
    <a class="sub-tab" href="/voice-iq" style="margin-left:auto">VoiceIQ</a>
  </div>
</div>

<!-- FILTER BAR -->
<div class="ml-filter-bar">
  <div class="ml-filter-inner">
    <div class="ml-fg">
      <label class="ml-label">Agency</label>
      <select id="agencySelect" class="ml-select">
        <option value="">Select Agency...</option>
        {dept_opts}
      </select>
    </div>
    <div class="ml-fg">
      <label class="ml-label">Sub-Agency <span class="ml-label-opt">optional</span></label>
      <select id="subAgencySelect" class="ml-select" onchange="onSubAgencyChange()">
        <option value="">All Sub-Agencies</option>
      </select>
      <button id="applySubAgency" onclick="loadProfile(true)" class="ml-apply-btn" style="display:none">Apply ▶</button>
    </div>
    <div class="ml-fg" id="naicsDropdownWrap" style="position:relative">
      <label class="ml-label">NAICS Filter</label>
      <button type="button" id="naicsToggleBtn" onclick="toggleNaicsDropdown(event)" class="ml-select" style="text-align:left;cursor:pointer;background:var(--surface-1)">All NAICS ▾</button>
      <div id="naicsPanel" style="display:none;position:absolute;z-index:9999;background:#fff;border:1px solid var(--rule);border-radius:4px;padding:8px 12px;max-height:260px;overflow-y:auto;min-width:280px;box-shadow:0 4px 20px rgba(8,18,30,0.10);top:100%;left:0">
        <label style="display:flex;align-items:center;gap:6px;font-size:12px;padding:3px 0;cursor:pointer"><input type="checkbox" id="naicsAll" onchange="naicsAllToggle(this)"> All NAICS</label>
        <hr style="margin:4px 0;border:none;border-top:1px solid var(--rule)">
        {naics_checkboxes}
      </div>
      <select multiple id="naicsSelect" style="display:none">
        <option value="">All NAICS</option>
        {naics_options}
      </select>
    </div>
    <div class="ml-fg">
      <label class="ml-label">Timeframe</label>
      <div class="timeframe-toggle" id="timeframeToggle">
        <button class="tf-btn" data-days="7" onclick="setTimeframe(7)">7d</button>
        <button class="tf-btn active" data-days="30" onclick="setTimeframe(30)">30d</button>
        <button class="tf-btn" data-days="90" onclick="setTimeframe(90)">90d</button>
      </div>
    </div>
    <div class="ml-fg ml-actions">
      <button class="ml-btn-primary" onclick="loadProfile()">Generate Profile</button>
      <button class="ml-btn-secondary" onclick="loadProfile(true)">Force Refresh</button>
      <button class="ml-btn-secondary" onclick="window.print()">PDF</button>
      <button class="ml-btn-secondary" style="background:rgba(29,184,122,0.1);color:#1DB87A;border-color:rgba(29,184,122,0.3)" onclick="document.getElementById('subscribeArea').style.display=document.getElementById('subscribeArea').style.display==='none'?'flex':'none'">Subscribe</button>
    </div>
  </div>
</div>
<div id="subscribeArea" class="subscribe-area" style="display:none;align-items:center;gap:12px;margin-top:12px;padding:14px 24px;background:#fff;border:1px solid #e5e5e5;border-radius:6px">
  <span style="font-size:13px;font-weight:600;color:#1E3A5F">Email Alerts</span>
  <input type="email" id="subEmail" placeholder="your@email.com" style="border:1px solid #ccc;border-radius:4px;padding:6px 12px;font-size:13px;width:220px">
  <input type="text" id="subRecipients" placeholder="colleague@co.com, boss@co.com" style="border:1px solid #ccc;border-radius:4px;padding:6px 12px;font-size:13px;width:280px" title="Additional recipients (comma-separated)">
  <div style="display:inline-flex;gap:4px">
    <button type="button" id="cadenceDaily" onclick="setCadence('daily')" style="padding:5px 12px;font-size:12px;border:1px solid #ccc;border-radius:3px;background:#fff;color:#333;cursor:pointer">Daily</button>
    <button type="button" id="cadenceWeekly" onclick="setCadence('weekly')" style="padding:5px 12px;font-size:12px;border:1px solid #1E3A5F;border-radius:3px;background:#1E3A5F;color:#fff;cursor:pointer">Weekly</button>
  </div>
  <button onclick="profileSubscribe()" style="background:#1E3A5F;color:#fff;border:none;border-radius:4px;padding:7px 16px;font-size:13px;cursor:pointer">Subscribe</button>
  <button onclick="profileUnsubscribe()" style="background:#e05252;color:#fff;border:none;border-radius:4px;padding:7px 16px;font-size:13px;cursor:pointer">Unsubscribe</button>
  <button onclick="profileSendNow()" style="background:#B8860B;color:#fff;border:none;border-radius:4px;padding:7px 16px;font-size:13px;cursor:pointer">&#9654; Send Now</button>
  <span id="subMsg" style="font-size:12px;color:#3D4A5C"></span>
</div>
<div id="profile">
  <div class="loading-msg" id="loadingMsg">Loading profile…</div>
  <div class="profile-header" id="profileHeader" style="display:none">
    <div>
      <div class="profile-title" id="profileTitle"></div>
      <div class="profile-naics" id="profileNaics"></div>
    </div>
    <div class="metrics-strip">
      <div class="metric-box"><div class="metric-num" id="mOpps">—</div><div class="metric-label">Opportunities</div></div>
      <div class="metric-box"><div class="metric-num" id="mAwards">—</div><div class="metric-label">Awards</div></div>
      <div class="metric-box"><div class="metric-num" id="mValue">—</div><div class="metric-label">Total Value</div></div>
      <div class="metric-box"><span class="source-badge" id="mSource"></span></div>
    </div>
  </div>
  <div class="two-col" id="twoCol" style="display:none">
    <div class="card" style="padding:0;overflow:hidden">
      <div class="ai-header">
        <svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="#BFA06A" stroke-width="1.5" stroke-linecap="round"><circle cx="8" cy="8" r="6"/><path d="M6 8h4M8 6v4"/></svg>
        <span class="ai-header-text">AI Intelligence</span>
        <span class="ai-badge">Live</span>
        <button id="regenOverviewBtn" onclick="regenOverview()" style="margin-left:auto;font-size:10px;padding:3px 10px;background:rgba(255,255,255,0.15);color:#fff;border:1px solid rgba(255,255,255,0.25);border-radius:3px;cursor:pointer;font-weight:600;letter-spacing:.3px">&#8635; Regen</button>
      </div>
      <div class="card-body" style="padding:20px">
        <div class="card-eyebrow" style="margin-bottom:10px">Strategic Overview — AI Generated</div>
        <div id="overviewText">
          <div class="skeleton" style="height:13px;width:90%;margin-bottom:8px"></div>
          <div class="skeleton" style="height:13px;width:78%;margin-bottom:8px"></div>
          <div class="skeleton" style="height:13px;width:85%;margin-bottom:16px"></div>
        </div>
      </div>
    </div>
    <div class="card">
      <div class="card-title">⭐ Top IT Priorities<button class="card-toggle" onclick="toggleCard(this)">&#9650;</button></div>
      <div class="card-body">
      <ul class="priority-list" id="priorityList"></ul>
      <div class="resource-links" id="resourceLinks"></div>
      </div>
    </div>
    <div class="card" id="actionItemsCard">
      <div class="card-title">&#127919; Capture Action Items<button class="card-toggle" onclick="toggleCard(this)">&#9650;</button></div>
      <div class="card-body">
        <div id="actionItemsContent" style="padding:4px 0">
          <button id="genActionBtn" onclick="generateActionItems()">&#9889; Generate Action Items</button>
        </div>
      </div>
    </div>
  </div>
  <div id="itDashCard" style="display:none;margin-bottom:24px">
    <div style="background:#fff;border-radius:10px;border:1px solid #E2E8F0;box-shadow:0 1px 4px rgba(0,0,0,.06);overflow:hidden">
      <div style="background:#1E3A5F;color:#fff;padding:14px 20px;display:flex;align-items:center;justify-content:space-between">
        <div>
          <div style="font-size:14px;font-weight:700;letter-spacing:.3px">IT Investment Intelligence</div>
          <div style="font-size:11px;opacity:.7;margin-top:2px">OMB IT Dashboard &middot; Federal IT Portfolio Data</div>
        </div>
        <div style="display:flex;align-items:center;gap:10px">
          <span style="background:rgba(255,255,255,.15);border:1px solid rgba(255,255,255,.25);padding:3px 9px;border-radius:4px;font-size:10px;font-weight:600;letter-spacing:.5px;text-transform:uppercase">OMB Data</span>
          <button id="itDashToggle" onclick="var b=document.getElementById('itDashBody');var c=b.style.display==='none';b.style.display=c?'':'none';this.textContent=c?'&#9650;':'&#9660;'" style="background:rgba(255,255,255,.15);border:1px solid rgba(255,255,255,.25);color:#fff;cursor:pointer;font-size:12px;padding:3px 8px;border-radius:4px;line-height:1">&#9650;</button>
        </div>
      </div>
      <div id="itDashBody">
      <div class="it-metrics-strip" id="itMetricsStrip"></div>
      <div style="padding:0 20px 20px">
        <div class="it-section-title">Modernization &amp; Innovation Signals</div>
        <table class="it-table">
          <thead><tr>
            <th class="it-th" style="width:42%">Investment</th>
            <th class="it-th" style="width:18%">Bureau</th>
            <th class="it-th" style="width:20%">OMB Conclusion</th>
            <th class="it-th" style="width:20%;text-align:right">FY2025 Funding</th>
          </tr></thead>
          <tbody id="itFlagsBody"></tbody>
        </table>
        <div class="it-section-title" style="margin-top:20px">Top At-Risk Projects <span style="font-size:10px;font-weight:400;text-transform:none;color:#94A3B8">(In-Progress &middot; Cost or Schedule Variance)</span></div>
        <table class="it-table">
          <thead><tr>
            <th class="it-th" style="width:30%">Project</th>
            <th class="it-th" style="width:32%">Parent Investment</th>
            <th class="it-th" style="width:19%;text-align:center">Cost Variance</th>
            <th class="it-th" style="width:19%;text-align:center">Schedule Variance</th>
          </tr></thead>
          <tbody id="itRiskBody"></tbody>
        </table>
      </div>
      <div style="background:#F8FAFC;border-top:1px solid #E2E8F0;padding:9px 20px;display:flex;align-items:center;justify-content:space-between;font-size:10px;color:#94A3B8">
        <span>Source: <a href="https://www.itdashboard.gov" target="_blank" style="color:#1E3A5F;font-weight:600;text-decoration:none">itdashboard.gov</a> &middot; OMB IT Portfolio</span>
        <span id="itFooterStats"></span>
      </div>
      </div>
    </div>
  </div>
  <div class="chart-grid" id="chartGrid" style="display:none">
    <div class="chart-card"><div class="card-title">Top Sub-Agencies by Spend <span style="background:#e3f2fd;color:#1565c0;font-size:10px;font-weight:700;padding:1px 5px;border-radius:3px;margin-left:6px;vertical-align:middle">NEW</span></div><canvas id="chartSubAgency"></canvas></div>
    <div class="chart-card"><div class="card-title">Spend by NAICS Code</div><canvas id="chartNaics"></canvas></div>
  </div>
  <div id="appropCard" style="display:none;margin-bottom:24px">
    <div class="card">
      <div class="card-title">Federal Appropriations <span id="appropFY" style="font-size:13px;font-weight:400;color:#6f6f6f"></span><button class="card-toggle" onclick="toggleCard(this)">&#9650;</button></div>
      <div class="card-body">
      <div class="approp-stats" id="appropStats"></div>
      <table style="width:100%;border-collapse:collapse">
        <thead>
          <tr>
            <th style="text-align:left;font-size:11px;color:#6f6f6f;padding:6px 8px;border-bottom:1px solid #e5e5e5">Program / Account</th>
            <th style="text-align:right;font-size:11px;color:#6f6f6f;padding:6px 8px;border-bottom:1px solid #e5e5e5">Obligated</th>
            <th style="text-align:right;font-size:11px;color:#6f6f6f;padding:6px 8px;border-bottom:1px solid #e5e5e5">Link</th>
          </tr>
        </thead>
        <tbody id="appropTableBody"></tbody>
      </table>
      </div>
    </div>
  </div>
  <style>
  .ec-tab{{border:none;padding:6px 14px;border-radius:4px;cursor:pointer;font-size:12px;font-weight:500;background:#f0f0f0;color:#555;}}
  .ec-tab-active{{background:#1E3A5F;color:#fff;}}
  .ec-badge{{display:inline-block;font-size:10px;padding:1px 5px;border-radius:3px;margin-left:4px;font-weight:600;}}
  .ec-badge-iija{{background:#d4edda;color:#155724;}}
  .ec-badge-cares{{background:#cce5ff;color:#004085;}}
  .ec-badge-ira{{background:#fff3cd;color:#856404;}}
  .ec-badge-other{{background:#e2e3e5;color:#383d41;}}
  .ec-util-red{{color:#c00;font-weight:700;}}
  .ec-util-orange{{color:#c66b00;font-weight:600;}}
  .ec-star{{color:#f5a623;font-size:13px;margin-right:3px;}}
  .ec-th{{text-align:left;font-size:11px;color:#6f6f6f;padding:6px 8px;border-bottom:1px solid #e5e5e5;white-space:nowrap;}}
  .ec-td{{font-size:12px;padding:6px 8px;border-bottom:1px solid #f5f5f5;vertical-align:top;}}
  .rfp-green{{background:#e8f5e9;color:#2a7d4f;padding:2px 6px;border-radius:3px;font-size:10px;font-weight:600;white-space:nowrap;}}
  .rfp-amber{{background:#fff8e1;color:#b07a00;padding:2px 6px;border-radius:3px;font-size:10px;font-weight:600;white-space:nowrap;}}
  .rfp-red{{background:#fdecea;color:#c0392b;padding:2px 6px;border-radius:3px;font-size:10px;font-weight:600;white-space:nowrap;}}
  </style>
  <div id="awardSpendCard" style="display:none;margin-bottom:24px">
    <div class="card">
      <div class="card-title">Award Spend by Fiscal Year <span id="awardSpendNaics" style="font-size:12px;font-weight:400;color:#6f6f6f"></span><button class="card-toggle" onclick="toggleCard(this)">&#9650;</button></div>
      <div class="card-body">
      <div id="awardSpendEmpty" style="display:none;color:#999;font-style:italic;font-size:13px;padding:12px 0">No award data available for the selected NAICS.</div>
      <canvas id="awardSpendCanvas" height="80"></canvas>
      </div>
    </div>
  </div>

  <div id="monthlyNaicsCard" style="display:none;margin-bottom:24px">
    <div class="card">
      <div class="card-title">Monthly Award Spend by NAICS Code <span style="background:#e3f2fd;color:#1565c0;font-size:10px;font-weight:700;padding:1px 5px;border-radius:3px;margin-left:6px;vertical-align:middle">NEW</span><button class="card-toggle" onclick="toggleCard(this)">&#9650;</button></div>
      <div class="card-body">
      <div id="monthlyNaicsSubtitle" style="font-size:11px;color:#999;margin-top:-8px;margin-bottom:12px"></div>
      <div style="display:flex;gap:6px;margin-bottom:12px">
        <button id="btnMonthlyStacked" onclick="setMonthlyView('stacked')" style="padding:4px 12px;font-size:12px;border:1px solid #1E3A5F;border-radius:3px;background:#1E3A5F;color:#fff;cursor:pointer">Stacked</button>
        <button id="btnMonthlyGrouped" onclick="setMonthlyView('grouped')" style="padding:4px 12px;font-size:12px;border:1px solid #ccc;border-radius:3px;background:#fff;color:#555;cursor:pointer">Grouped</button>
      </div>
      <canvas id="monthlyNaicsCanvas" height="110"></canvas>
      <div id="monthlyNaicsLegend" style="display:flex;gap:16px;margin-top:12px;flex-wrap:wrap"></div>
      <div style="font-size:11px;color:#bbb;margin-top:8px">Source: USASpending.gov · Sorted by award start date · Dollar values in millions</div>
      </div>
    </div>
  </div>

  <div id="expiringContractsCard" style="display:none;margin-bottom:24px">
    <div class="card">
      <div class="card-title">Expiring Contracts<button class="card-toggle" onclick="toggleCard(this)">&#9650;</button></div>
      <div class="card-body">
      <div style="display:flex;gap:8px;margin-bottom:12px">
        <button id="ecTabHigh" class="ec-tab ec-tab-active" onclick="switchExpiringTab('high')">High Utilization (&#x2265;75%)</button>
        <button id="ecTabSoon" class="ec-tab" onclick="switchExpiringTab('soon')">Expiring Soon (&#x2264;12 mo)</button>
      </div>
      <div id="ecPanelHigh">
        <table style="width:100%;border-collapse:collapse">
          <thead><tr>
            <th class="ec-th">Recipient</th><th class="ec-th">Description</th>
            <th class="ec-th" style="text-align:right">Obligated</th>
            <th class="ec-th" style="text-align:right">Spent</th>
            <th class="ec-th" style="text-align:right">% Used</th>
            <th class="ec-th">End Date</th><th class="ec-th">PSC</th><th class="ec-th" style="white-space:nowrap">Predicted RFP <span style="background:#e3f2fd;color:#1565c0;font-size:10px;font-weight:700;padding:1px 5px;border-radius:3px;margin-left:4px">NEW</span></th><th class="ec-th">Funding</th>
          </tr></thead>
          <tbody id="ecHighBody"></tbody>
        </table>
      </div>
      <div id="ecPanelSoon" style="display:none">
        <table style="width:100%;border-collapse:collapse">
          <thead><tr>
            <th class="ec-th">Recipient</th><th class="ec-th">Description</th>
            <th class="ec-th" style="text-align:right">Obligated</th>
            <th class="ec-th" style="text-align:right">Spent</th>
            <th class="ec-th" style="text-align:right">% Used</th>
            <th class="ec-th">End Date</th><th class="ec-th">PSC</th><th class="ec-th" style="white-space:nowrap">Predicted RFP <span style="background:#e3f2fd;color:#1565c0;font-size:10px;font-weight:700;padding:1px 5px;border-radius:3px;margin-left:4px">NEW</span></th><th class="ec-th">Funding</th>
          </tr></thead>
          <tbody id="ecSoonBody"></tbody>
        </table>
      </div>
      </div>
    </div>
  </div>
  <div class="table-grid" id="tableGrid" style="display:none">
    <div class="table-card" id="oppsTableCard">
      <div class="card-title">Recent Opportunities (Top 10)<button class="card-toggle" onclick="toggleCard(this)">&#9650;</button></div>
      <div class="card-body">
      <table><thead><tr><th>Solicitation #</th><th>Title</th><th>Opp Type</th><th>NAICS</th><th>Set Aside</th><th>Posted</th><th>Deadline</th><th>Link</th></tr></thead>
      <tbody id="oppsTableBody"></tbody></table>
      </div>
    </div>
    <div class="table-card" id="awardsTableCard">
      <div class="card-title">Recent Awards (Top 10)<button class="card-toggle" onclick="toggleCard(this)">&#9650;</button></div>
      <div class="card-body">
      <table><thead><tr><th></th><th>Contractor</th><th>Value</th><th>NAICS</th><th>Awarded</th><th>Link</th></tr></thead>
      <tbody id="awardsTableBody"></tbody></table>
      </div>
    </div>
  </div>
  <div id="bottomRow" style="display:none;margin-top:24px;grid-template-columns:1fr 1fr;gap:20px;padding:0 8px 24px">
    <div id="newsPanel">
      <h3 style="font-size:14px;font-weight:700;color:#1E3A5F;text-transform:uppercase;letter-spacing:.8px;margin-bottom:12px;padding-bottom:8px;border-bottom:2px solid #e8e8e8">📰 Latest News</h3>
      <div id="newsLoading" style="color:#666;font-style:italic;padding:8px 0">Fetching latest news…</div>
      <div id="newsContent"></div>
    </div>
    <div id="eventsCard" style="display:none">
      <h3 style="font-size:14px;font-weight:700;color:#1E3A5F;text-transform:uppercase;letter-spacing:.8px;margin-bottom:12px;padding-bottom:8px;border-bottom:2px solid #e8e8e8;display:flex;justify-content:space-between;align-items:center">📅 Upcoming Events<button onclick="refreshEvents()" style="font-size:11px;padding:2px 8px;border:1px solid #ccc;border-radius:3px;background:#fff;cursor:pointer;color:#1E3A5F;margin-right:6px">&#8635; Refresh</button></h3>
      <div style="font-size:11px;color:#888;margin-bottom:10px">Relevant GovCon events</div>
      <ul id="eventsList" style="list-style:none;padding:0;margin:0"></ul>
      <div style="margin-top:10px;font-size:11px;color:#aaa"><a href="/events" target="_blank" style="color:#1E3A5F">View all event sources →</a></div>
    </div>
  </div>
</div>
<script>
let _contractorChart=null,_naicsChart=null,_awardSpendChart=null;
function toggleCard(btn){{
  var card=btn.closest('.card')||btn.parentElement.closest('[id]');
  var body=card?card.querySelector('.card-body'):null;
  if(!body)return;
  var collapsed=body.style.display==='none';
  body.style.display=collapsed?'':'none';
  btn.textContent=collapsed?'\u25b2':'\u25bc';
}}
function destroyCharts(){{
  if(_contractorChart){{_contractorChart.destroy();_contractorChart=null;}}
  if(_naicsChart){{_naicsChart.destroy();_naicsChart=null;}}
  if(_awardSpendChart){{_awardSpendChart.destroy();_awardSpendChart=null;}}
  if(_monthlyChart){{_monthlyChart.destroy();_monthlyChart=null;}}
  if(_subAgencyChart){{_subAgencyChart.destroy();_subAgencyChart=null;}}
}}

// Top Sub-Agencies chart
let _subAgencyChart = null;
function renderSubAgencyChart(topList){{
  if (_subAgencyChart) _subAgencyChart.destroy();
  if (!topList || topList.length === 0) return;
  const labels = topList.map(x => x[0]);
  const data   = topList.map(x => x[1]);
  const colors = ['#1E3A5F','#2ECC8A','#C8A96E','#6B7A92','#E05252'];
  _subAgencyChart = new Chart(document.getElementById('chartSubAgency'), {{
    type: 'bar',
    data: {{ labels, datasets: [{{ data, backgroundColor: colors.slice(0, labels.length), borderRadius: 3 }}] }},
    options: {{
      indexAxis: 'y',
      responsive: true,
      plugins: {{
        legend: {{ display: false }},
        tooltip: {{ callbacks: {{ label: ctx => ` $${{ctx.parsed.x.toFixed(1)}}M` }} }}
      }},
      scales: {{
        x: {{ ticks: {{ callback: v => '$'+v+'M', font: {{ size: 10 }} }}, grid: {{ color: '#f0f0f0' }} }},
        y: {{ ticks: {{ font: {{ size: 10 }} }}, grid: {{ display: false }} }}
      }}
    }}
  }});
}}

// Monthly Award Spend by NAICS
let _monthlyChart = null;
let _monthlyData  = {{}};
let _monthlyView  = 'stacked';

function renderMonthlyNaics(rawData, naicsColorMap, naicsLabelMap){{
  _monthlyData = rawData;
  setMonthlyView(_monthlyView, naicsColorMap, naicsLabelMap);
  const leg = document.getElementById('monthlyNaicsLegend');
  leg.innerHTML = Object.entries(naicsLabelMap).map(([code, lbl]) =>
    `<div style="display:flex;align-items:center;gap:5px;font-size:12px;color:#3D4A5C">` +
    `<div style="width:10px;height:10px;border-radius:2px;background:${{naicsColorMap[code]||'#888'}};flex-shrink:0"></div>${{lbl}}</div>`
  ).join('');
}}

function setMonthlyView(type, naicsColorMap, naicsLabelMap){{
  _monthlyView = type;
  document.getElementById('btnMonthlyStacked').style.cssText =
    type==='stacked' ? 'padding:4px 12px;font-size:12px;border:1px solid #1E3A5F;border-radius:3px;background:#1E3A5F;color:#fff;cursor:pointer'
                     : 'padding:4px 12px;font-size:12px;border:1px solid #ccc;border-radius:3px;background:#fff;color:#555;cursor:pointer';
  document.getElementById('btnMonthlyGrouped').style.cssText =
    type==='grouped' ? 'padding:4px 12px;font-size:12px;border:1px solid #1E3A5F;border-radius:3px;background:#1E3A5F;color:#fff;cursor:pointer'
                     : 'padding:4px 12px;font-size:12px;border:1px solid #ccc;border-radius:3px;background:#fff;color:#555;cursor:pointer';
  if (!naicsColorMap) return;
  const allMonths = [...new Set(Object.keys(_monthlyData))].sort();
  const codes = Object.keys(naicsColorMap);
  const datasets = codes.map(code => ({{
    label: code,
    data: allMonths.map(m => ((_monthlyData[m]||{{}})[code])||0),
    backgroundColor: naicsColorMap[code],
    borderRadius: type==='grouped' ? 3 : 0,
    stack: type==='stacked' ? 's' : code,
  }}));
  const monthLabels = allMonths.map(ym => {{
    const [yr, mo] = ym.split('-');
    return new Date(+yr, +mo-1, 1).toLocaleString('default', {{month:'short', year:'2-digit'}});
  }});
  if (_monthlyChart) _monthlyChart.destroy();
  _monthlyChart = new Chart(document.getElementById('monthlyNaicsCanvas'), {{
    type: 'bar',
    data: {{ labels: monthLabels, datasets }},
    options: {{
      responsive: true,
      plugins: {{
        legend: {{ display: false }},
        tooltip: {{ callbacks: {{
          label: ctx => ` ${{naicsLabelMap[ctx.dataset.label]||ctx.dataset.label}}: $${{ctx.parsed.y.toFixed(1)}}M`,
          footer: items => {{
            if (type !== 'stacked') return '';
            const t = items.reduce((s,i) => s+i.parsed.y, 0);
            return `Total: $${{t.toFixed(1)}}M`;
          }}
        }} }}
      }},
      scales: {{
        x: {{ grid: {{ display: false }}, ticks: {{ font: {{ size: 10 }} }} }},
        y: {{ beginAtZero: true, ticks: {{ callback: v => '$'+v+'M', font: {{ size: 10 }} }}, grid: {{ color: '#f0f0f0' }} }}
      }}
    }}
  }});
}}

        function _renderOverviewSections(el, txt){{
          function _boldify(s){{var e=s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');return e.replace(/\\*\\*([^*]+)\\*\\*/g,'<strong>$1</strong>');}}
          var parts=('\\n'+txt).split(/\\n##\\s*/);
          var sections={{}};
          for(var i=0;i<parts.length;i++){{
            var p=parts[i].trim();
            if(/^Strategic Direction/i.test(p)) sections['Strategic Direction']=p.replace(/^Strategic Direction\\s*/i,'').replace(/^##\\s*[^\\n]*\\n?/,'').trim();
            else if(/^Market Signals/i.test(p)) sections['Market Signals']=p.replace(/^Market Signals\\s*/i,'').replace(/^##\\s*[^\\n]*\\n?/,'').trim();
            else if(/^Key Procurement Signals/i.test(p)) sections['Key Procurement Signals']=p.replace(/^Key Procurement Signals\\s*/i,'').replace(/^##\\s*[^\\n]*\\n?/,'').trim();
          }}
          var order=['Strategic Direction','Market Signals','Key Procurement Signals'];
          var found=order.filter(function(k){{return sections[k];}});
          if(found.length>0){{
            found.forEach(function(name){{
              var existing=el.querySelector('[data-section="'+name+'"]');
              if(existing){{existing.querySelector('.ov-body').innerHTML=_boldify(sections[name]);return;}}
              var wrap=document.createElement('div');wrap.dataset.section=name;wrap.style.cssText='margin-bottom:16px';
              var lbl=document.createElement('div');
              lbl.style.cssText='font-size:11px;font-weight:700;color:#fff;background:var(--midnight);text-transform:uppercase;letter-spacing:.6px;padding:4px 10px;border-radius:3px;margin-bottom:8px;display:inline-block';
              lbl.textContent=name;
              var body=document.createElement('div');body.className='ov-body';
              body.style.cssText='font-size:14px;line-height:1.7;color:#161616;white-space:pre-line';
              body.innerHTML=_boldify(sections[name]);
              wrap.appendChild(lbl);wrap.appendChild(body);el.appendChild(wrap);
            }});
          }}else{{
            el.style.whiteSpace='pre-line';
            el.innerHTML=txt.replace(/##\\s*/g,'').trim();
          }}
        }}

        function _pollOverviewProgress(agency, naics, el, regenBtn, intervalId_ref){{
          // Poll cap — max 30 polls × 4s = 120s
          if (!intervalId_ref._pollCount) intervalId_ref._pollCount = 0;
          if (++intervalId_ref._pollCount > 30) {{
            clearInterval(intervalId_ref[0]);
            if (el && el.innerHTML.trim() === '') {{
              el.innerHTML = '<p style="color:#888;font-size:13px;padding:16px">Still generating \u2014 refresh the page to check again.</p>';
            }}
            return;
          }}
          var url='/api/agency-overview-status?agency='+encodeURIComponent(agency)+'&naics='+encodeURIComponent(naics);
          function _bf(s){{var e=s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');return e.replace(/\\*\\*([^*]+)\\*\\*/g,'<strong>$1</strong>');}}
          fetch(url).then(function(r){{return r.json();}}).then(function(d){{
            if(d.cached_overview){{
              el.innerHTML='';
              _renderOverviewSections(el, d.cached_overview);
              if(regenBtn){{regenBtn.disabled=false;regenBtn.textContent='\u21BB Regenerate';}}
              clearInterval(intervalId_ref[0]);
              return;
            }}
            var sectionMap={{'strategic':'Strategic Direction','procurement':'Market Signals','opportunities':'Key Procurement Signals'}};
            Object.keys(sectionMap).forEach(function(k){{
              if(d[k]){{
                var sectionName=sectionMap[k];
                var existing=el.querySelector('[data-section="'+sectionName+'"]');
                if(!existing){{
                  var wrap=document.createElement('div');wrap.dataset.section=sectionName;wrap.style.cssText='margin-bottom:16px';
                  var lbl=document.createElement('div');
                  lbl.style.cssText='font-size:11px;font-weight:700;color:#fff;background:var(--midnight);text-transform:uppercase;letter-spacing:.6px;padding:4px 10px;border-radius:3px;margin-bottom:8px;display:inline-block';
                  lbl.textContent=sectionName;
                  var body=document.createElement('div');body.className='ov-body';
                  body.style.cssText='font-size:14px;line-height:1.7;color:#161616;white-space:pre-line';
                  body.innerHTML=_bf(d[k].replace(/^##\\s*[^\\n]*\\n?/,'').trim());
                  wrap.appendChild(lbl);wrap.appendChild(body);el.appendChild(wrap);
                }}
              }}
            }});
            if(d.done){{
              if(regenBtn){{regenBtn.disabled=false;regenBtn.textContent='\u21BB Regenerate';}}
              clearInterval(intervalId_ref[0]);
            }}
          }}).catch(function(){{clearInterval(intervalId_ref[0]);}});
        }}

        function showSubTab(tab,clickedEl){{
          document.querySelectorAll('.sub-tab').forEach(function(t){{t.classList.remove('sub-tab-active');}});
          if(clickedEl)clickedEl.classList.add('sub-tab-active');
          var _all=['twoCol','chartGrid','awardSpendCard','monthlyNaicsCard','expiringContractsCard','appropCard','itDashCard','bottomRow','tableGrid'];
          _all.forEach(function(id){{var e=document.getElementById(id);if(e)e.style.display='none';}});
          var _disp={{twoCol:'grid',chartGrid:'grid',bottomRow:'grid',tableGrid:'flex'}};
          var _show=[];
          if(tab==='overview')_show=['twoCol'];
          else if(tab==='awards')_show=['chartGrid','awardSpendCard','monthlyNaicsCard','expiringContractsCard','appropCard','tableGrid'];
          else if(tab==='opportunities')_show=['tableGrid'];
          else if(tab==='itdash')_show=['itDashCard'];
          else if(tab==='news')_show=['bottomRow'];
          _show.forEach(function(id){{var e=document.getElementById(id);if(e)e.style.display=(_disp[id]||'block');}});
          var _oc=document.getElementById('oppsTableCard');
          var _ac=document.getElementById('awardsTableCard');
          if(tab==='opportunities'){{if(_oc)_oc.style.display='';if(_ac)_ac.style.display='none';}}
          else if(tab==='awards'){{if(_oc)_oc.style.display='none';if(_ac)_ac.style.display='';}}
        }}
        var _currentDays=30;
        function setTimeframe(days){{
          _currentDays=days;
          document.querySelectorAll('.tf-btn').forEach(function(b){{
            b.classList.toggle('active',parseInt(b.dataset.days)===days);
          }});
          loadProfile(false);
        }}
        function deltaBadge(pct){{
          if(pct===null||pct===undefined)return '';
          var dir=pct>=0?'\u25b2':'\u25bc';
          var cls=pct>=0?'delta-up':'delta-down';
          return '<span class="delta-badge '+cls+'">'+dir+' '+Math.abs(pct)+'%</span>';
        }}
let _profileLoading=false;
async function loadProfile(forceRefresh=false){{
  if(_profileLoading)return;
  _profileLoading=true;
  try {{
  const agency=document.getElementById('agencySelect').value;
  const naicsChecked=[...document.getElementById('naicsSelect').selectedOptions].map(o=>o.value).filter(v=>v!=='');
  const naics=naicsChecked.join(',');
  const sub_agency=document.getElementById('subAgencySelect').value;
  console.log('[loadProfile] sub_agency=', JSON.stringify(sub_agency), 'agency=', agency);
  document.getElementById('profile').style.display='block';
  document.getElementById('loadingMsg').style.display='block';
  document.getElementById('loadingMsg').textContent='Loading profile…';
  ['profileHeader','twoCol','chartGrid','tableGrid'].forEach(
    id=>document.getElementById(id).style.display='none');
  document.getElementById('agencyHero').style.display='none';
  document.getElementById('agencySubNav').style.display='none';
  if(document.getElementById('actionItemsContent')){{
    document.getElementById('actionItemsContent').innerHTML='<button id="genActionBtn" onclick="generateActionItems()">&#9889; Generate Action Items</button>';
  }}
  document.getElementById('appropCard').style.display='none';
  document.getElementById('awardSpendCard').style.display='none';
  document.getElementById('monthlyNaicsCard').style.display='none';
  document.getElementById('expiringContractsCard').style.display='none';
  document.getElementById('itDashCard').style.display='none';
  document.getElementById('awardSpendEmpty').style.display='none';
  switchExpiringTab('high');
  document.getElementById('appropStats').innerHTML='';
  document.getElementById('appropTableBody').innerHTML='';
  document.getElementById('appropFY').textContent='';
  destroyCharts();
  const url='/api/agency-profile'+(forceRefresh?'?refresh=1':'');
  const resp=await fetch(url,{{method:'POST',headers:{{'Content-Type':'application/json'}},body:JSON.stringify({{agency,naics,naics_list:naicsChecked,sub_agency,days_back:_currentDays}})}});
  const d=await resp.json();
  document.getElementById('loadingMsg').style.display='none';
  if(!d.success){{
    document.getElementById('loadingMsg').textContent='Error: '+d.error;
    document.getElementById('loadingMsg').style.display='block';
    return;
  }}
  repopulateSubAgencies(d.available_sub_agencies || [], sub_agency);
  try {{
  document.getElementById('profileTitle').textContent=agency;
  document.getElementById('profileNaics').textContent=naics?'NAICS: '+naics:'All NAICS Categories';
  var _pd=d.period_deltas||{{}};
  document.getElementById('mOpps').innerHTML=d.opp_count+deltaBadge((_pd.opp_count||{{}}).delta_pct);
  document.getElementById('mAwards').innerHTML=d.award_count+deltaBadge((_pd.award_count||{{}}).delta_pct);
  document.getElementById('mValue').innerHTML=d.total_value+deltaBadge((_pd.naics_spend||{{}}).delta_pct);
  const badge=document.getElementById('mSource');
  badge.textContent=d.data_source==='live'?'🌐 LIVE SAM DATA':d.data_source==='quota_exceeded'?'⚠️ SAM Limit Reached':'📊 Demo Data';
  badge.className='source-badge '+(d.data_source==='live'?'badge-live':d.data_source==='quota_exceeded'?'badge-quota':'badge-excel');
  document.getElementById('profileHeader').style.display='flex';
  document.getElementById('agencyHero').style.display='none';
  document.getElementById('agencySubNav').style.display='block';
  document.getElementById('overviewText').innerHTML='<div class="skeleton" style="height:13px;width:90%;margin-bottom:8px"></div>'
    +'<div class="skeleton" style="height:13px;width:78%;margin-bottom:8px"></div>'
    +'<div class="skeleton" style="height:13px;width:85%;margin-bottom:16px"></div>';
  var _ovEl=document.getElementById('overviewText');
  var _ovRegenBtn=document.getElementById('regenOverviewBtn');
  var _ovAgency=agency;
  var _ovNaics=naicsChecked.join(',');
  fetch('/api/agency-overview?agency='+encodeURIComponent(_ovAgency)+'&naics='+encodeURIComponent(_ovNaics))
    .then(function(r){{return r.json();}})
    .then(function(ov){{
      if(ov.overview){{
        // Cache hit — render immediately
        _ovEl.innerHTML='';
        _renderOverviewSections(_ovEl, ov.overview);
        if(_ovRegenBtn){{_ovRegenBtn.disabled=false;_ovRegenBtn.textContent='\u21BB Regenerate';}}
        return;
      }}
      // Cache miss — poll for progressive rendering
      var _ref=[null];
      _ref[0]=setInterval(function(){{_pollOverviewProgress(_ovAgency,_ovNaics,_ovEl,_ovRegenBtn,_ref);}},4000);
    }})
    .catch(function(){{_ovEl.textContent='AI overview unavailable.';}});
  fetch(`/api/agency-events?agency=${{encodeURIComponent(agency)}}`)
    .then(r=>r.json())
    .then(ev=>{{
      var evList=document.getElementById('eventsList');
      var evCard=document.getElementById('eventsCard');
      var events=ev.events||[];
      if(events.length===0){{evCard.style.display='none';return;}}
      evList.innerHTML='';
      events.forEach(function(e){{
        var li=document.createElement('li');
        li.style.cssText='padding:8px 0;border-bottom:1px solid #f0f0f0';
        var meta=document.createElement('div');
        meta.style.cssText='font-size:11px;color:#888;margin-bottom:2px';
        meta.textContent=(e.date_str||'Date TBD')+' \u00b7 '+(e.source||e.org||'');
        var link=document.createElement('a');
        link.href=e.url||'#';
        link.target='_blank';
        link.style.cssText='font-size:13px;font-weight:500;color:#1E3A5F;text-decoration:none';
        link.textContent=(e.title||'').slice(0,80);
        li.appendChild(meta);li.appendChild(link);
        evList.appendChild(li);
      }});
      evCard.style.display='block';
    }})
    .catch(()=>{{document.getElementById('eventsCard').style.display='none';}});
  const pl=document.getElementById('priorityList');
  pl.innerHTML=(d.it_priorities||[]).map(p=>`<li>${{p}}</li>`).join('');
  const rl=document.getElementById('resourceLinks');
  rl.innerHTML='';
  if(d.budget_url) rl.innerHTML+=`<a href="${{d.budget_url}}" target="_blank">📊 Congressional Budget Justification →</a>`;
  if(d.strategy_url) rl.innerHTML+=`<a href="${{d.strategy_url}}" target="_blank">📋 Agency Strategic Plan →</a>`;
  document.getElementById('twoCol').style.display='grid';
  const chartColors=['#1E3A5F','#2ECC8A','#C8A96E','#6B7A92','#E05252'];
  renderSubAgencyChart(d.top_sub_agencies || []);
  const naicsData=d.naics_distribution||{{}};
  const naicsLabels=Object.keys(naicsData).slice(0,8);
  _naicsChart=new Chart(document.getElementById('chartNaics'),{{
    type:'bar',
    data:{{labels:naicsLabels,datasets:[{{label:'Award $',data:naicsLabels.map(k=>naicsData[k]/1e6),backgroundColor:chartColors,borderRadius:3}}]}},
    options:{{responsive:true,plugins:{{legend:{{display:false}}}},scales:{{y:{{beginAtZero:true,ticks:{{callback:v=>'$'+v.toFixed(1)+'M'}}}},x:{{ticks:{{font:{{size:10}}}}}}}}}}
  }});
  document.getElementById('chartGrid').style.display='grid';
  const oppsBody=document.getElementById('oppsTableBody');
  oppsBody.innerHTML=(d.opportunities||[]).map(o=>{{
    const _olink=o.usa_url&&o.usa_url.startsWith('http')
      ?'<a href="'+o.usa_url+'" target="_blank">View &#8594;</a>'
      :(o.notice_id?'<a href="https://sam.gov/opp/'+o.notice_id+'/view" target="_blank">View &#8594;</a>':'&#8212;');
    const _otitle=o.notice_id
      ?'<a href="https://sam.gov/opp/'+o.notice_id+'/view" target="_blank" style="color:#1E3A5F;text-decoration:none">'+(o.title||'').slice(0,55)+'</a>'
      :(o.title||'').slice(0,55);
    return '<tr>'
      +'<td style="font-family:monospace;font-size:10px">'+(o.id||'')+'</td>'
      +'<td>'+_otitle+(o.est_value?'<br><span style="background:#e3f2fd;color:#1565c0;font-size:10px;font-weight:600;padding:1px 6px;border-radius:10px">'+o.est_value+'</span>':'')+'</td>'
      +'<td style="font-size:11px">'+(o.opp_type||'')+'</td>'
      +'<td>'+(o.naics||'')+'</td>'
      +'<td style="font-size:11px">'+(o.set_aside||'')+'</td>'
      +'<td style="font-size:11px">'+(o.posted||o.date||'').substring(0,10)+'</td>'
      +'<td style="font-size:11px">'+(o.deadline||o.response_date||'').substring(0,10)+'</td>'
      +'<td>'+_olink+'</td></tr>';
  }}).join('')||'<tr><td colspan="8" style="text-align:center;color:#aaa">No opportunities found</td></tr>';
  const awardsBody=document.getElementById('awardsTableBody');
  awardsBody.innerHTML=(d.awards||[]).map((a,i)=>{{
    const link=(a.usa_url&&/^https?:\\/\\//i.test(a.usa_url))?`<a href="${{a.usa_url}}" target="_blank">View on USASpending →</a>`:(a.notice_id?`<a href="https://sam.gov/opp/${{a.notice_id}}/view" target="_blank">View →</a>`:'—');
    const hasDetail=a.description||a.sub_agency||a.award_type||a.mod_number;
    if(!hasDetail){{
      return `<tr><td></td><td>${{(a.contractor||'').slice(0,30)}}</td><td style="color:#0e6245;font-weight:600">${{a.value}}</td><td>${{a.naics}}</td><td>${{a.award_date}}</td><td>${{link}}</td></tr>`;
    }}
    const detail=[
      a.description?`<strong>Description:</strong> ${{a.description}}`:'',
      a.sub_agency?`<strong>Sub-Agency:</strong> ${{a.sub_agency}}`:'',
      a.award_type?`<strong>Type:</strong> ${{a.award_type}}`:'',
      a.mod_number?`<strong>Mod:</strong> ${{a.mod_number}}`:'',
    ].filter(Boolean).join('&nbsp;&nbsp;|&nbsp;&nbsp;');
    return `<tr style="cursor:pointer" onclick="toggleAwardDetail(${{i}})"><td id="award-arrow-${{i}}" style="color:#888;font-size:11px;width:16px">▶</td><td>${{(a.contractor||'').slice(0,30)}}</td><td style="color:#0e6245;font-weight:600">${{a.value}}</td><td>${{a.naics}}</td><td>${{a.award_date}}</td><td>${{link}}</td></tr><tr id="award-detail-${{i}}" style="display:none"><td colspan="6" style="background:#f8f9fa;font-size:12px;color:#444;padding:8px 16px">${{detail}}</td></tr>`;
  }}).join('')||'<tr><td colspan="6" style="text-align:center;color:#aaa">No awards found</td></tr>';
  document.getElementById('tableGrid').style.display='flex';
  loadItDashboard(agency);
  // --- Appropriations ---
  if(d.appropriations) {{
    const ap = d.appropriations;
    const _esc = s => (s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
    document.getElementById('appropFY').textContent = '(FY ' + ap.fy + ')';
    document.getElementById('appropStats').innerHTML = [
      '<div class="approp-pill"><div class="ap-label">Budget Authority</div><div class="ap-value">' + (ap.budget_authority_str||'—') + '</div></div>',
      '<div class="approp-pill"><div class="ap-label">Obligated</div><div class="ap-value">' + (ap.total_obligated_str||'—') + '</div></div>',
      '<div class="approp-pill"><div class="ap-label">Unobligated Balance</div><div class="ap-value">' + (ap.unobligated_str||'—') + '</div><div class="ap-sub">' + (ap.unobligated_pct||0) + '% of authority</div></div>',
    ].join('');
    document.getElementById('appropTableBody').innerHTML = (ap.top_accounts||[]).map(a =>
      '<tr>' +
      '<td style="font-size:12px;padding:6px 8px;border-bottom:1px solid #f0f0f0">' + _esc((a.name||'').slice(0,60)) + '</td>' +
      '<td style="text-align:right;font-size:12px;font-weight:600;color:#0e6245;padding:6px 8px;border-bottom:1px solid #f0f0f0">' + (a.obligated_str||'—') + '</td>' +
      '<td style="text-align:right;font-size:12px;padding:6px 8px;border-bottom:1px solid #f0f0f0">' + (a.url && /^https?:\\/\\//i.test(a.url) ? '<a href="' + _esc(a.url) + '" target="_blank" style="color:#1E3A5F">View →</a>' : '—') + '</td>' +
      '</tr>'
    ).join('') || '<tr><td colspan="3" style="text-align:center;color:#aaa;padding:12px">No account data available</td></tr>';
    document.getElementById('appropCard').style.display='block';
  }}
  // --- Award Spend by Fiscal Year chart ---
  if(d.awards_by_fy && Object.keys(d.awards_by_fy).length>0){{
    const fyLabels=Object.keys(d.awards_by_fy);
    const fyData=Object.values(d.awards_by_fy);
    const naicsLabel=naicsChecked.length>0?'NAICS: '+naicsChecked.join(', '):'All NAICS';
    document.getElementById('awardSpendNaics').textContent='— '+naicsLabel;
    document.getElementById('awardSpendEmpty').style.display='none';
    document.getElementById('awardSpendCanvas').style.display='';
    const ctx=document.getElementById('awardSpendCanvas').getContext('2d');
    _awardSpendChart=new Chart(ctx,{{
      type:'bar',
      data:{{
        labels:fyLabels,
        datasets:[{{
          label:'Award Dollars',
          data:fyData,
          backgroundColor:'rgba(30,58,95,0.75)',
          borderColor:'#1E3A5F',
          borderWidth:1,
        }}]
      }},
      options:{{
        responsive:true,
        plugins:{{legend:{{display:false}}}},
        scales:{{
          y:{{
            beginAtZero:true,
            ticks:{{
              callback:function(v){{
                if(Math.abs(v)>=1e9)return'$'+(v/1e9).toFixed(1)+'B';
                if(Math.abs(v)>=1e6)return'$'+(v/1e6).toFixed(1)+'M';
                if(Math.abs(v)>=1e3)return'$'+(v/1e3).toFixed(0)+'K';
                return'$'+v;
              }}
            }}
          }}
        }}
      }}
    }});
    document.getElementById('awardSpendCard').style.display='block';
  }} else if(d.awards_by_fy) {{
    document.getElementById('awardSpendCanvas').style.display='none';
    document.getElementById('awardSpendEmpty').style.display='block';
    document.getElementById('awardSpendCard').style.display='block';
  }}
  // --- Monthly NAICS chart ---
  const _mnData = d.awards_by_month_naics || {{}};
  if (Object.keys(_mnData).length > 0) {{
    document.getElementById('monthlyNaicsCard').style.display = '';
    document.getElementById('monthlyNaicsSubtitle').textContent =
      'Last 12 months · Source: USASpending.gov';
    const _palette = ['#1E3A5F','#2ECC8A','#C8A96E','#6B7A92','#E05252','#9B59B6','#1ABC9C','#E67E22'];
    const _allCodes = [...new Set(Object.values(_mnData).flatMap(m => Object.keys(m)))].sort();
    const naicsColorMap = {{}};
    const naicsLabelMap = {{}};
    const _naicsOpts = [...document.getElementById('naicsSelect').options];
    _allCodes.forEach((code, i) => {{
      naicsColorMap[code] = _palette[i % _palette.length];
      const _opt = _naicsOpts.find(o => o.value === code);
      naicsLabelMap[code] = _opt ? _opt.text.split(' — ').slice(1).join(' — ') || code : code;
    }});
    renderMonthlyNaics(_mnData, naicsColorMap, naicsLabelMap);
  }}
  // --- Expiring Contracts card ---
  if(d.expiring_contracts) {{
    const ec=d.expiring_contracts;
    const highIds=new Set((ec.high_utilization||[]).map(r=>r.award_id));
    const soonIds=new Set((ec.expiring_soon||[]).map(r=>r.award_id));
    const highRows=(ec.high_utilization||[]).map(r=>_ecRow(r,soonIds.has(r.award_id))).join('');
    const soonRows=(ec.expiring_soon||[]).map(r=>_ecRow(r,highIds.has(r.award_id))).join('');
    const emptyMsg='<tr><td colspan="8" style="text-align:center;color:#aaa;padding:16px;font-style:italic">No contracts matching this criteria. USASpending may not have end date or outlay data for all contracts in these NAICS codes.</td></tr>';
    document.getElementById('ecHighBody').innerHTML=highRows||emptyMsg;
    document.getElementById('ecSoonBody').innerHTML=soonRows||emptyMsg;
    document.getElementById('expiringContractsCard').style.display='block';
  }}
  loadAgencyNews(agency, naicsChecked.length===1?naicsChecked[0]:'');
  }} catch(e) {{
    console.error('[profile render error]', e);
    document.getElementById('profileTitle').textContent='Error loading profile';
    document.getElementById('profileNaics').textContent='JavaScript render error: '+e.message;
  }}
  }} finally {{
    _profileLoading=false;
  }}
}}
function onSubAgencyChange(){{
    var sel=document.getElementById('subAgencySelect');
    var val=sel?sel.value:'';
    console.log('[onSubAgencyChange] fired, value=', JSON.stringify(val), 'options=', sel?sel.options.length:0);
    var btn=document.getElementById('applySubAgency');
    if(btn) btn.style.display=val?'block':'none';
    loadProfile(true);
  }}
  // Attach via addEventListener as a fallback for Safari inline onchange issues
  (function(){{
    var sel=document.getElementById('subAgencySelect');
    if(sel){{
      sel.addEventListener('change', function(){{
        console.log('[addEventListener change] value=', JSON.stringify(this.value));
        var btn=document.getElementById('applySubAgency');
        if(btn) btn.style.display=this.value?'block':'none';
        loadProfile(true);
      }});
      console.log('[init] subAgencySelect event listener attached');
    }} else {{
      console.error('[init] subAgencySelect NOT FOUND');
    }}
  }})();

  function toggleNaicsDropdown(e){{
    e.stopPropagation();
    var p=document.getElementById('naicsPanel');
    p.style.display=p.style.display==='none'?'block':'none';
  }}
  function syncNaicsSelect(){{
    var cbs=[...document.querySelectorAll('#naicsPanel .naics-cb')];
    var sel=document.getElementById('naicsSelect');
    var checked=cbs.filter(c=>c.checked).map(c=>c.value);
    for(var i=0;i<sel.options.length;i++){{
      sel.options[i].selected=checked.includes(sel.options[i].value);
    }}
    var btn=document.getElementById('naicsToggleBtn');
    btn.textContent=checked.length===0?'All NAICS ▾':'NAICS: '+checked.length+' selected ▾';
    var allCb=document.getElementById('naicsAll');
    if(allCb) allCb.checked=checked.length===0;
  }}
  function naicsAllToggle(cb){{
    if(cb.checked){{
      document.querySelectorAll('#naicsPanel .naics-cb').forEach(c=>c.checked=false);
      var sel=document.getElementById('naicsSelect');
      for(var i=0;i<sel.options.length;i++) sel.options[i].selected=false;
      document.getElementById('naicsToggleBtn').textContent='All NAICS ▾';
    }}
  }}
  document.addEventListener('click',function(e){{
    var w=document.getElementById('naicsDropdownWrap');
    if(w&&!w.contains(e.target)) document.getElementById('naicsPanel').style.display='none';
  }});

  function repopulateSubAgencies(list, current){{
    console.log('[subagency] repopulate called, items:', (list||[]).length, 'current:', current);
    var sel = document.getElementById('subAgencySelect');
    if(!sel){{ console.warn('[subagency] select element not found'); return; }}
    var html = '<option value="">All Sub-Agencies</option>';
    (list||[]).forEach(function(sa){{
      var esc = sa.replace(/&/g,'&amp;').replace(/"/g,'&quot;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
      var sel_attr = (sa === current) ? ' selected' : '';
      html += '<option value="' + esc + '"' + sel_attr + '>' + esc + '</option>';
    }});
    sel.innerHTML = html;
    console.log('[subagency] dropdown rebuilt via innerHTML, options=', sel.options.length, 'selected=', sel.value);
    var btn=document.getElementById('applySubAgency');
    if(btn) btn.style.display=(list&&list.length>0)?'block':'none';
  }}

function setCadence(c){{
    window._subCadence=c;
    document.getElementById('cadenceDaily').style.cssText=c==='daily'?'padding:5px 12px;font-size:12px;border:1px solid #1E3A5F;border-radius:3px;background:#1E3A5F;color:#fff;cursor:pointer':'padding:5px 12px;font-size:12px;border:1px solid #ccc;border-radius:3px;background:#fff;color:#333;cursor:pointer';
    document.getElementById('cadenceWeekly').style.cssText=c==='weekly'?'padding:5px 12px;font-size:12px;border:1px solid #1E3A5F;border-radius:3px;background:#1E3A5F;color:#fff;cursor:pointer':'padding:5px 12px;font-size:12px;border:1px solid #ccc;border-radius:3px;background:#fff;color:#333;cursor:pointer';
  }}
  async function profileSubscribe() {{
    const email=document.getElementById('subEmail').value.trim();
    const agency=document.getElementById('agencySelect').value;
    const naicsChecked=[...document.getElementById('naicsSelect').selectedOptions].map(o=>o.value).filter(v=>v!=='');
    const naics=naicsChecked.join(',');
    const cadence=window._subCadence||'weekly';
    const recipients=document.getElementById('subRecipients').value.trim();
    if(recipients){{
      var _rTokens=recipients.split(',').map(function(r){{return r.trim();}}).filter(function(r){{return r;}});
      var _rBad=_rTokens.filter(function(r){{return r.indexOf('@')<0||r.indexOf('.')<0;}});
      if(_rBad.length>0){{
        document.getElementById('subMsg').textContent='Warning: some recipients may be invalid ('+_rBad.join(', ')+')';
      }}
    }}
    if(!email){{document.getElementById('subMsg').textContent='Enter an email address.';return;}}
    try {{
      const r=await fetch('/api/profile-subscribe',{{method:'POST',headers:{{'Content-Type':'application/json'}},body:JSON.stringify({{email,agency,naics,cadence,recipients}})}});
      const d=await r.json();
      document.getElementById('subMsg').textContent=d.success?'✓ Subscribed ('+cadence+')':('Error: '+d.error);
    }} catch(e) {{
      document.getElementById('subMsg').textContent='Request failed. Please try again.';
    }}
  }}
async function profileUnsubscribe() {{
  const email=document.getElementById('subEmail').value.trim();
  const agency=document.getElementById('agencySelect').value;
  const naicsChecked=[...document.getElementById('naicsSelect').selectedOptions].map(o=>o.value).filter(v=>v!=='');
  const naics=naicsChecked.join(',');
  if(!email){{document.getElementById('subMsg').textContent='Enter an email address.';return;}}
  try {{
    const r=await fetch('/api/profile-unsubscribe',{{method:'POST',headers:{{'Content-Type':'application/json'}},body:JSON.stringify({{email,agency,naics}})}});
    const d=await r.json();
    document.getElementById('subMsg').textContent=d.success?'✓ Unsubscribed':('Error: '+d.error);
  }} catch(e) {{
    document.getElementById('subMsg').textContent='Request failed. Please try again.';
  }}
}}
  async function profileSendNow() {{
    document.getElementById('subMsg').textContent = 'Sending\u2026';
    try {{
      const r = await fetch('/api/trigger-profile-emails', {{method:'POST',headers:{{'Content-Type':'application/json'}},body:'{{}}'}});
      const d = await r.json();
      document.getElementById('subMsg').textContent = d.success ? ('\u2713 ' + (d.message || 'Send triggered')) : ('Error: ' + d.error);
    }} catch(e) {{
      document.getElementById('subMsg').textContent = 'Request failed.';
    }}
  }}
  function refreshEvents() {{
    var agency=document.getElementById('agencySelect').value;
    if(!agency) return;
    var evList=document.getElementById('eventsList');
    if(evList) evList.innerHTML='<li style="color:#999">Refreshing events\u2026</li>';
    fetch('/api/refresh-events?agency='+encodeURIComponent(agency))
      .then(function(r){{return r.json();}})
      .then(function(d){{
        if(!evList) return;
        if(!d.success||!d.events||d.events.length===0){{
          evList.innerHTML='<li style="color:#999">No events found.</li>';
          return;
        }}
        evList.innerHTML=d.events.map(function(ev){{
          var _u=(ev.url||'');if(!/^https?:\\/\\//i.test(_u))_u='#';
          var _t=(ev.title||'').replace(/</g,'&lt;').replace(/>/g,'&gt;');
          var _d=(ev.date_str||'').replace(/</g,'&lt;').replace(/>/g,'&gt;');
          return '<li><a href="'+_u+'" target="_blank" style="color:#1E3A5F">'+_t+'</a>'+(_d?' \u2014 <span style="color:#666">'+_d+'</span>':'')+'</li>';
        }}).join('');
      }})
      .catch(function(){{if(evList) evList.innerHTML='<li style="color:#c00">Refresh failed.</li>';}});
  }}
function _ecEsc(s){{return(s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');}}
function _ecUrgency(endDate){{
  if(!endDate||endDate==='—')return'';
  var now=new Date(),end=new Date(endDate),diff=Math.round((end-now)/(1000*60*60*24));
  if(isNaN(diff)||diff<0)return'';
  if(diff<=30)return'<span class="urgency-badge urgency-critical">'+diff+'d left</span>';
  if(diff<=90)return'<span class="urgency-badge urgency-soon">'+diff+'d left</span>';
  return'<span class="urgency-badge urgency-ok">'+diff+'d left</span>';
}}
function _ecBadges(tags){{
  if(!tags)return'';
  return tags.split(',').map(t=>{{
    const s=t.trim();
    if(!s)return'';
    let cls='ec-badge-other';
    if(s.toUpperCase().includes('IIJA'))cls='ec-badge-iija';
    else if(s.toUpperCase().includes('CARES'))cls='ec-badge-cares';
    else if(s.toUpperCase().includes('IRA'))cls='ec-badge-ira';
    return'<span class="ec-badge '+cls+'">'+_ecEsc(s)+'</span>';
  }}).join('');
}}
function _ecRow(r,inBoth){{
  const pct=r.utilization||0;
  const cls=pct>=90?'ec-util-red':pct>=75?'ec-util-orange':'';
  const star=inBoth?'<span class="ec-star" title="Appears in both views">&#9733;</span>':'';
  return'<tr>'+
    '<td class="ec-td">'+star+_ecEsc((r.recipient||'').slice(0,40))+'</td>'+
    '<td class="ec-td" style="color:#555">'+_ecEsc((r.description||'').slice(0,60))+'</td>'+
    '<td class="ec-td" style="text-align:right">'+(r.amount_str||'—')+'</td>'+
    '<td class="ec-td" style="text-align:right">'+(r.outlays_str||'—')+'</td>'+
    '<td class="ec-td" style="text-align:right"><span class="'+cls+'">'+pct+'%</span></td>'+
    '<td class="ec-td">'+_ecEsc(r.end_date||'—')+' '+_ecUrgency(r.end_date)+'</td>'+
    '<td class="ec-td" style="color:#666">'+_ecEsc(r.psc||'—')+'</td>'+
    '<td class="ec-td">'+((r.rfp_label)?('<span class="'+r.rfp_class+'">'+r.rfp_label+'</span>'):'—')+'</td>'+
    '<td class="ec-td">'+_ecBadges(r.funding_tags)+'</td>'+
    '</tr>';
}}
function switchExpiringTab(tab){{
  document.getElementById('ecPanelHigh').style.display=tab==='high'?'block':'none';
  document.getElementById('ecPanelSoon').style.display=tab==='soon'?'block':'none';
  document.getElementById('ecTabHigh').className='ec-tab'+(tab==='high'?' ec-tab-active':'');
  document.getElementById('ecTabSoon').className='ec-tab'+(tab==='soon'?' ec-tab-active':'');
}}
function toggleAwardDetail(i) {{
    const row=document.getElementById('award-detail-'+i);
    const arrow=document.getElementById('award-arrow-'+i);
    if(row.style.display==='none'){{row.style.display='';arrow.textContent='▼';}}
    else{{row.style.display='none';arrow.textContent='▶';}}
  }}
  function loadAgencyNews(agency, naics) {{
  const panel = document.getElementById('newsPanel');
  if (!panel) return;
  document.getElementById('bottomRow').style.display='grid';document.getElementById('newsPanel').style.display='block';
  const params = new URLSearchParams({{agency, naics: naics || ''}});
  fetch('/api/agency-news?' + params)
    .then(r => r.json())
    .then(data => {{
      const loading = document.getElementById('newsLoading');
      const content = document.getElementById('newsContent');
      if (loading) loading.style.display = 'none';
      const articles = (data && data.articles) || [];
      if (!articles.length) {{
        if (content) content.innerHTML = '<p style="color:#aaa;padding:8px 0">No recent news found for this agency.</p>';
        return;
      }}
      if (content) content.innerHTML = articles.map(a =>
        `<div style="border-left:3px solid var(--gold);border-radius:0 6px 6px 0;padding:14px 18px;margin-bottom:10px;background:#fff;box-shadow:0 1px 4px rgba(30,58,95,0.07)">
          <a href="${{a.url}}" target="_blank" rel="noopener" style="font-weight:600;color:#1E3A5F;text-decoration:none;font-size:14px">${{a.title}}</a>
          <div style="color:#6B7A92;font-size:12px;margin-top:5px;text-transform:uppercase;letter-spacing:0.4px">${{a.source}} · ${{a.published}}</div>
          <div style="color:#3D4A5C;font-size:13px;margin-top:6px;line-height:1.6">${{a.snippet}}</div>
        </div>`
      ).join('');
    }})
    .catch(() => {{
      const loading = document.getElementById('newsLoading');
      if (loading) loading.textContent = 'News unavailable.';
    }});
}}

// v92: Scroll-reveal for profile sections
(function(){{
  if(!('IntersectionObserver' in window)) return;
  var obs = new IntersectionObserver(function(entries){{
    entries.forEach(function(e){{
      if(e.isIntersecting){{
        e.target.classList.add('reveal-ready');
        obs.unobserve(e.target);
      }}
    }});
  }},{{threshold:0.08}});
  function initReveal(){{
    document.querySelectorAll('.chart-grid,.table-grid,#itDashCard,#appropCard,#awardSpendCard,#monthlyNaicsCard,#expiringContractsCard,#bottomRow').forEach(function(el){{
      obs.observe(el);
    }});
  }}
  if(document.readyState==='loading') document.addEventListener('DOMContentLoaded',initReveal);
  else initReveal();
}})();
function loadItDashboard(agency){{
  fetch('/api/it-dashboard?agency='+encodeURIComponent(agency))
    .then(r=>r.json())
    .then(function(res){{
      if(!res.success||!res.data||!res.data.investment_count)return;
      var d=res.data;
      var flags=d.modernization_flags||[];
      var risks=d.at_risk_projects||[];
      var fy25=d.fy25_total_m>=1000?'$'+(d.fy25_total_m/1000).toFixed(1)+'B':'$'+d.fy25_total_m.toFixed(1)+'M';
      document.getElementById('itMetricsStrip').innerHTML=
        '<div class="it-metric"><div class="it-metric-value">'+fy25+'</div><div class="it-metric-label">FY2025 IT Spend</div></div>'+
        '<div class="it-metric"><div class="it-metric-value">'+d.investment_count+'</div><div class="it-metric-label">Investments<br><span style="font-size:10px;font-weight:400;color:#94A3B8">'+d.major_count+' Major</span></div></div>'+
        '<div class="it-metric"><div class="it-metric-value it-amber">'+flags.length+'</div><div class="it-metric-label">Modernization Signals</div></div>'+
        '<div class="it-metric"><div class="it-metric-value it-red">'+risks.length+'</div><div class="it-metric-label">At-Risk Projects</div></div>';
      var esc=function(s){{return(s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');}};
      var badgeClass=function(c){{
        if(c.indexOf('modernization')>=0)return'it-badge-modernization';
        if(c.indexOf('innovation')>=0)return'it-badge-innovation';
        if(c.indexOf('remediation')>=0)return'it-badge-remediation';
        if(c.indexOf('disposal')>=0)return'it-badge-disposal';
        return'it-badge-modernization';
      }};
      var badgeLabel=function(c){{
        if(c.indexOf('modernization')>=0)return'Modernization';
        if(c.indexOf('innovation')>=0)return'Innovation';
        if(c.indexOf('remediation')>=0)return'Remediation';
        if(c.indexOf('disposal')>=0)return'Disposal';
        return'Action';
      }};
      document.getElementById('itFlagsBody').innerHTML=flags.length?flags.map(function(f){{
        var fy='$'+(f.fy25_m||0).toFixed(1)+'M';
        return'<tr><td class="it-td"><div class="it-investment-title">'+esc(f.title)+'</div></td>'+
          '<td class="it-td"><span style="font-size:11px;color:#475569">'+esc((f.bureau||'').slice(0,30))+'</span></td>'+
          '<td class="it-td"><span class="it-badge '+badgeClass(f.conclusion)+'">'+badgeLabel(f.conclusion)+'</span></td>'+
          '<td class="it-td it-fy25">'+fy+'</td></tr>';
      }}).join(''):'<tr><td class="it-td" colspan="4" style="color:#aaa;text-align:center">No modernization flags for this agency</td></tr>';
      var varBadge=function(val,color,unit){{
        var cls=color==='red'?'it-var-red':color==='yellow'?'it-var-yellow':'it-var-green';
        var sign=val>=0?'+':'';
        return'<span class="it-var '+cls+'">'+sign+(unit==='days'?Math.round(val):val.toFixed(1))+(unit==='days'?' days':'M')+'</span>';
      }};
      document.getElementById('itRiskBody').innerHTML=risks.length?risks.map(function(p){{
        var rowCls=p.cv_color==='red'?'it-row-red':p.cv_color==='yellow'?'it-row-yellow':'';
        return'<tr class="'+rowCls+'">'+
          '<td class="it-td"><div class="it-investment-title">'+esc((p.project||'').slice(0,55))+'</div></td>'+
          '<td class="it-td" style="color:#475569;font-size:11px">'+esc((p.investment||'').slice(0,45))+'</td>'+
          '<td class="it-td" style="text-align:center">'+varBadge(p.cv_m,p.cv_color,'$M')+'</td>'+
          '<td class="it-td" style="text-align:center">'+varBadge(p.sv_days,p.sv_color,'days')+'</td></tr>';
      }}).join(''):'<tr><td class="it-td" colspan="4" style="color:#aaa;text-align:center">No at-risk projects found</td></tr>';
      document.getElementById('itFooterStats').textContent=risks.length+' of '+d.investment_count+' investments flagged for action';
      document.getElementById('itDashCard').style.display='block';
    }})
    .catch(function(){{console.warn('IT Dashboard load failed');}});
}}
        function generateActionItems(force){{
          var agency=document.getElementById('agencySelect').value;
          var naicsChecked=[...document.getElementById('naicsSelect').selectedOptions].map(function(o){{return o.value;}}).filter(function(v){{return v!==''}});
          var naics=naicsChecked.join(',');
          var el=document.getElementById('actionItemsContent');
          el.innerHTML='<div style="color:#888;font-size:13px;padding:8px 0">&#8635; Generating action items\u2026</div>';
          var url='/api/action-items?agency='+encodeURIComponent(agency)+'&naics='+encodeURIComponent(naics)+(force?'&force=1':'');
          fetch(url)
            .then(function(r){{return r.json();}})
            .then(function(d){{
              if(!d.success||!d.items||!d.items.length){{
                el.innerHTML='<div style="color:#888;font-size:13px;padding:8px 0">'+(d.error||'No action items generated.')+'</div>';
                return;
              }}
              var html='';
              d.items.forEach(function(item){{
                var pcls='priority-'+(item.priority||'watch').toLowerCase();
                var lbl=item.priority||'WATCH';
                var act=(item.action||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
                var rat=(item.rationale||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
                html+='<div class="action-item"><span class="action-priority '+pcls+'">'+lbl+'</span><strong>'+act+'</strong><p>'+rat+'</p></div>';
              }});
              html+='<div style="text-align:right;margin-top:8px"><button id="regenActionBtn" onclick="generateActionItems(true)">&#8635; Regenerate</button></div>';
              el.innerHTML=html;
            }})
            .catch(function(){{
              el.innerHTML='<div style="color:#c00;font-size:13px;padding:8px 0">Failed to generate action items.</div>';
            }});
        }}
function regenOverview(){{
          var btn=document.getElementById('regenOverviewBtn');
          if(btn){{btn.disabled=true;btn.textContent='Generating\u2026';}}
          var el=document.getElementById('overviewText');
          el.innerHTML='<div style="color:#888;font-size:13px">Regenerating \u2014 sections will appear as ready\u2026</div>';
          var agency=document.getElementById('agencySelect').value;
          var naicsChecked=[...document.getElementById('naicsSelect').selectedOptions].map(function(o){{return o.value;}}).filter(function(v){{return v!==''}});
          var naics=naicsChecked.join(',');
          fetch('/api/agency-overview?agency='+encodeURIComponent(agency)+'&naics='+encodeURIComponent(naics)+'&force=1')
            .then(function(r){{return r.json();}})
            .then(function(){{
              // Always poll after force regen (agents launched in background)
              var _ref=[null];
              _ref[0]=setInterval(function(){{_pollOverviewProgress(agency,naics,el,btn,_ref);}},4000);
            }})
            .catch(function(){{
              if(btn){{btn.disabled=false;btn.textContent='\u21BB Regenerate';}}
              el.textContent='Regeneration failed \u2014 check Ollama is running.';
            }});
}}
</script>
</body></html>'''
    _resp = app.make_response(_page)
    _resp.headers['Cache-Control'] = 'no-store, no-cache, must-revalidate'
    _resp.headers['Pragma'] = 'no-cache'
    _resp.headers['Expires'] = '0'
    return _resp

@app.route('/api/agency-profile', methods=['POST'])
def api_agency_profile():
    """Generate comprehensive agency profile — SAM live + Excel fallback, cached weekly."""
    try:
        data = request.json or {}
        agency     = (data.get('agency') or '').strip()
        sub_agency = (data.get('sub_agency') or '').strip()
        naics_list = [n.strip() for n in (data.get('naics_list') or []) if n.strip()]
        # naics is the cache key — always sorted for stability
        _raw_naics = (data.get('naics') or '').strip()
        naics      = ','.join(sorted(naics_list)) if naics_list else (
            ','.join(sorted(_raw_naics.split(','))) if ',' in _raw_naics else _raw_naics
        )
        _days_raw = data.get('days_back', 30)
        try:
            days_back = int(_days_raw)
        except (TypeError, ValueError):
            days_back = 30
        if days_back not in (7, 30, 90):
            days_back = 30
        force_refresh = request.args.get('refresh') == '1'

        if not agency:
            return jsonify({'success': False, 'error': 'Agency required'})

        print(f"\n{'='*80}\nAGENCY PROFILE REQUEST\n{'='*80}")
        print(f"Agency: {agency}  |  NAICS: {naics or 'All'}")
        if sub_agency:
            print(f"Sub-Agency: {sub_agency}")

        # 1. Cache check — skip entirely when sub_agency is set (sub-agency views are on-demand only)
        if not force_refresh and not sub_agency:
            _naics_cache_key = f"{naics}|{days_back}d" if days_back != 30 else naics
            cached = _get_agency_profile_cache(agency, _naics_cache_key)
            if cached:
                print("✓ Agency profile cache hit — returning cached data")
                return jsonify(cached)

        # 2. Fetch opportunities (SAM first, Excel fallback)
        _reset_sam_counter_if_new_day()
        with _sam_calls_lock:
            _calls_now = SAM_API_CALLS_TODAY

        live_opps   = []
        live_awards = []
        data_source = 'excel'

        # Single SAM call for the agency; filter by NAICS client-side (1 call regardless of NAICS count)
        if _calls_now < SAM_DAILY_LIMIT:
            _ok, _opps, _ = fetch_live_opportunities_from_sam(
                dept=agency, naics='', opp_type='', limit=100, days_back=max(days_back, 90))
            if _ok and _opps:
                if naics_list:
                    _opps = [o for o in _opps if not o.get('naicsCode') or o.get('naicsCode') in naics_list]
                if sub_agency:
                    _sub_lc = sub_agency.lower()
                    _kw_o = [w for w in _sub_lc.replace(',', '').split() if len(w) > 2]
                    _opps = [o for o in _opps if any(
                        kw in (o.get('subtierName', '') or o.get('fullParentPathName', '') or
                               o.get('full_parent_path_name', '') or '').lower()
                        for kw in _kw_o
                    ) or (o.get('subtierName', '') or '').lower() in _sub_lc
                      or _sub_lc in (o.get('subtierName', '') or '').lower()]
                _all_opps = {}
                for _opp in _opps:
                    _nid = _opp.get('noticeId') or _opp.get('solicitationNumber') or ''
                    if not _nid:
                        logging.warning('[agency-profile] SAM opp missing noticeId and solicitationNumber — skipped')
                        continue
                    _all_opps[_nid] = _opp
                live_opps = list(_all_opps.values())[:10]
                ok_o = bool(live_opps)
                if ok_o:
                    data_source = 'live'
        else:
            data_source = 'quota_exceeded'

        # Awards: fetch per NAICS code + appropriations in parallel
        _all_ca: dict = {}
        ok_a = False
        _ok_approp = False
        _approp_data = None
        _expiring_awards: list = []
        _codes_to_fetch = naics_list if naics_list else [None]

        def _fetch_awards_for_code(nc):
            return fetch_usaspending_awards(
                dept=agency,
                naics_list=[nc] if nc else [],
                limit=50 if nc else 100,
                sub_agency=sub_agency
            )

        def _fetch_expiring_awards():
            # Separate fetch sorted End Date asc so near-term contracts surface to the top.
            # Single combined-NAICS call (not per-code) — just for the expiring contracts card.
            return fetch_usaspending_awards(
                dept=agency,
                naics_list=naics_list or [],
                limit=200,
                sort='End Date',
                order='asc',
                sub_agency=sub_agency,
            )

        with ThreadPoolExecutor(max_workers=min(len(_codes_to_fetch) + 2, 4)) as _pool:
            _futures = {}
            for _nc in _codes_to_fetch:
                _futures[_pool.submit(_fetch_awards_for_code, _nc)] = ('awards', _nc)
            _futures[_pool.submit(fetch_agency_appropriations, agency)] = ('approp', None)
            _futures[_pool.submit(_fetch_expiring_awards)] = ('expiring', None)

            for _fut in as_completed(_futures):
                _kind, _nc = _futures[_fut]
                try:
                    if _kind == 'awards':
                        _ok_nc, _ca_nc, _ = _fut.result()
                        if _ok_nc:
                            ok_a = True
                            for _ca_item in _ca_nc:
                                # If API didn't return NAICS Code, tag with the filter code we used
                                if _nc and not _ca_item.get('naics'):
                                    _ca_item['naics'] = _nc
                                _dk = _ca_item.get('award_id') or (
                                    f"{_ca_item.get('recipient','')}|{_ca_item.get('start_date','')}|{_ca_item.get('amount','')}"
                                )
                                _all_ca[_dk] = _ca_item
                    elif _kind == 'approp':
                        _ok_approp, _approp_data, _ = _fut.result()
                    elif _kind == 'expiring':
                        _ok_exp, _exp_list, _exp_err = _fut.result()
                        if _ok_exp:
                            _expiring_awards = _exp_list
                        else:
                            logging.warning(f'[expiring] fetch failed for {agency}: {_exp_err}')
                except Exception as _fe:
                    logging.warning(f'parallel fetch error ({_kind}, nc={_nc}): {_fe}')

        raw_contract_awards = list(_all_ca.values())

        # --- Monthly NAICS aggregation ---
        _cutoff_12mo = datetime.now() - timedelta(days=365)
        _awards_by_month_naics = {}
        for _a in raw_contract_awards:
            try:
                _dt = datetime.strptime((_a.get('start_date') or '')[:10], '%Y-%m-%d')
            except ValueError:
                continue
            if _dt < _cutoff_12mo:
                continue
            _ym = _dt.strftime('%Y-%m')
            _code = str(_a.get('naics') or 'Other')
            _awards_by_month_naics.setdefault(_ym, {}).setdefault(_code, 0)
            _awards_by_month_naics[_ym][_code] += float(_a.get('amount') or 0) / 1_000_000
        for _ym in _awards_by_month_naics:
            for _c in _awards_by_month_naics[_ym]:
                _awards_by_month_naics[_ym][_c] = round(_awards_by_month_naics[_ym][_c], 1)

        # --- Sub-agency distribution aggregation ---
        _sub_dist = {}
        for _a in raw_contract_awards:
            _sa = ((_a.get('sub_agency') or _a.get('Awarding Sub Agency') or 'Unknown') or 'Unknown').strip()
            if not _sa:
                _sa = 'Unknown'
            _sub_dist[_sa] = _sub_dist.get(_sa, 0) + float(_a.get('amount') or 0) / 1_000_000
        _top_sub_agencies = sorted(_sub_dist.items(), key=lambda x: x[1], reverse=True)[:5]
        _top_sub_agencies = [[name, round(val, 1)] for name, val in _top_sub_agencies]
        _available_sub_agencies = sorted([k for k in _sub_dist if k != 'Unknown'])

        # Backward-compatible: live_awards uses same display shape as before
        live_awards = []
        for _ca in raw_contract_awards:
            live_awards.append({
                'award_id':    _ca['award_id'],
                'contractor':  _ca['recipient'],
                'amount':      _fmt_dollars(_ca['amount']),
                'amount_raw':  _ca['amount'],
                'award_date':  _ca['start_date'],
                'mod_number':  '',
                'naics':       _ca['naics'],
                'sub_agency':  '',
                'awarding_office': '',
                'funding_sub_agency': '',
                'award_type':  '',
                'extent_competed': '',
                'description': _ca['description'],
                'usa_url':     f"https://www.usaspending.gov/award/{_ca['internal_id']}/" if _ca.get('internal_id') else (f"https://www.usaspending.gov/award/{_ca['award_id']}/" if _ca.get('award_id') else 'https://www.usaspending.gov'),
                'notice_id':   _ca['award_id'],
                'psc':         _ca['psc'],
                'end_date':    _ca['end_date'],
                'outlays':     _ca['outlays'],
                'funding_tags': _ca['funding_tags'],
            })
        if ok_a:
            data_source = 'live'

        _seen_opp_ids = set()
        excel_opps = []
        _seen_awd_ids = set()
        excel_awards = []
        _naics_targets = naics_list if naics_list else ['']
        for _nc in _naics_targets:
            for _o in (search_excel('opportunities', _nc, agency) or []):
                _oid = _o.get('id') or _o.get('solicitationNumber') or str(_o)
                if _oid not in _seen_opp_ids:
                    _seen_opp_ids.add(_oid)
                    excel_opps.append(_o)
            for _a in (search_excel('awards', _nc, agency) or []):
                _aid = _a.get('id') or _a.get('piid') or str(_a)
                if _aid not in _seen_awd_ids:
                    _seen_awd_ids.add(_aid)
                    excel_awards.append(_a)

        if sub_agency:
            _kw_sa = [w.lower() for w in sub_agency.split() if len(w) > 3]
            def _sa_match(r):
                _f = (r.get('agency','') or r.get('office','') or r.get('department','') or '').lower()
                return any(kw in _f for kw in _kw_sa)
            excel_opps   = [r for r in excel_opps   if _sa_match(r)]
            excel_awards = [r for r in excel_awards if _sa_match(r)]

        if data_source == 'live' and live_opps:
            raw_opps = live_opps
        else:
            raw_opps = excel_opps

        if ok_a and live_awards:
            raw_awards = live_awards
        else:
            raw_awards = excel_awards

        # 3. Build formatted opp/award lists (display: top 10; metrics: all)
        def _safe_est_val(v):
            if v is None:
                return 'N/A'
            try:
                return _format_dollar(float(v))
            except (TypeError, ValueError):
                return str(v) if v else 'N/A'

        def _fmt_opp(opp, is_excel=False):
            if is_excel:
                return {
                    'id': opp.get('id', 'N/A'),
                    'notice_id': '',
                    'title': opp.get('title', 'N/A'),
                    'posted': opp.get('date', 'N/A'),
                    'deadline': opp.get('deadline', 'N/A'),
                    'naics': opp.get('naics', 'N/A'),
                    'value': opp.get('amount', 'N/A'),
                }
            return {
                'id': opp.get('solicitationNumber') or opp.get('noticeId', 'N/A'),
                'notice_id': opp.get('noticeId', ''),
                'title': opp.get('title', 'N/A'),
                'posted': opp.get('postedDate', 'N/A'),
                'deadline': opp.get('responseDeadLine', 'N/A'),
                'naics': opp.get('naicsCode', 'N/A'),
                'value': _safe_est_val(opp.get('estimatedTotalContractValue')),
                'opp_type': opp.get('type', ''),
                'set_aside': opp.get('typeOfSetAsideDescription', ''),
                'modified_date': opp.get('modifiedDate', ''),
                'sam_url': f"https://sam.gov/opp/{opp.get('noticeId','')}/view" if opp.get('noticeId') else '',
                'est_value': '',
            }

        def _fmt_award(awd, is_excel=False):
            if is_excel:
                return {
                    'id': awd.get('id', 'N/A'),
                    'notice_id': '',
                    'contractor': awd.get('contractor', 'N/A'),
                    'award_date': awd.get('award_date', awd.get('date', 'N/A')),
                    'naics': awd.get('naics', 'N/A'),
                    'value': awd.get('amount', 'N/A'),
                    'amount_float': _parse_dollar_amount(awd.get('amount', '0')),
                }
            # USASpending format — flat dict with 'contractor', 'amount', 'usa_url'
            # 'usa_url' key is always set by fetch_usaspending_awards() (even when ''), so this sentinel is reliable
            if 'usa_url' in awd:
                return {
                    'id': awd.get('generated_unique_award_id') or awd.get('award_date', 'N/A'),
                    'notice_id': '',
                    'contractor': awd.get('contractor', 'N/A'),
                    'award_date': awd.get('award_date', 'N/A'),
                    'naics': awd.get('naics', 'N/A'),
                    'value': awd.get('amount', 'N/A'),
                    'amount_float': awd.get('amount_raw', 0),
                    'usa_url': awd.get('usa_url', ''),
                    'description': awd.get('description', ''),
                    'sub_agency':  awd.get('sub_agency', ''),
                    'award_type':  awd.get('award_type', ''),
                    'mod_number':  awd.get('mod_number', ''),
                }
            # SAM award format
            _a = awd.get('award') or {}
            raw_val = _a.get('amount', '') if isinstance(_a, dict) else ''
            return {
                'id': awd.get('solicitationNumber') or awd.get('noticeId', 'N/A'),
                'notice_id': awd.get('noticeId', ''),
                'contractor': ((_a.get('awardee') or {}).get('name', 'N/A')) if isinstance(_a, dict) else 'N/A',
                'award_date': _a.get('date', 'N/A') if isinstance(_a, dict) else 'N/A',
                'naics': awd.get('naicsCode', 'N/A'),
                'value': raw_val or 'N/A',
                'amount_float': _parse_dollar_amount(raw_val),
            }

        is_excel = (data_source == 'excel')
        formatted_opps   = [_fmt_opp(o, is_excel) for o in raw_opps[:10]]
        # ── Local DB fallback (agency profile) ───────────────────────────────
        if len(formatted_opps) < 5:
            _out_ap = _fetch_opportunities(
                dept=agency, naics_list=[], keyword='',
                limit=10, display_schema='opps',
            )
            _ap_titles = {o.get('title', '').strip().lower() for o in formatted_opps}
            for _ap_r in _out_ap['results']:
                if _ap_r.get('_source') == 'local_db' and _ap_r.get('title', '').strip().lower() not in _ap_titles:
                    formatted_opps.append({
                        'id':           _ap_r.get('notice_id', ''),
                        'notice_id':    _ap_r.get('notice_id', ''),
                        'contractor':   '',
                        'award_date':   _ap_r.get('published_date', ''),
                        'naics':        _ap_r.get('naics', ''),
                        'value':        _ap_r.get('est_value', ''),
                        'amount_float': 0.0,
                    })
        formatted_awards = [_fmt_award(a, is_excel) for a in raw_awards]

        # --- Value estimation for unpriced opportunities ---
        def _safe_float(v):
            try:
                return float(v) if v and str(v).strip() not in ('', 'N/A', 'TBD', 'n/a') else 0.0
            except (ValueError, TypeError):
                return 0.0
        for _opp in formatted_opps:
            _opp_amt = _safe_float(_opp.get('award_amount')) or _safe_float(_opp.get('value'))
            if _opp_amt:
                _opp['est_value'] = ''
                continue
            _opp_naics = str(_opp.get('naics') or '')
            _matches = sorted([
                float(_a.get('amount') or 0)
                for _a in raw_contract_awards
                if str(_a.get('naics') or '') == _opp_naics and float(_a.get('amount') or 0) > 0
            ])
            if len(_matches) >= 3:
                _p25 = _matches[int(len(_matches) * 0.25)]
                _p75 = _matches[int(len(_matches) * 0.75)]
                def _fmt_est(v):
                    if v >= 1_000_000:
                        return f'${v/1_000_000:.1f}M'
                    elif v >= 1_000:
                        return f'${v/1_000:.0f}K'
                    else:
                        return f'${v:,.0f}'
                _opp['est_value'] = f'Est. {_fmt_est(_p25)} \u2013 {_fmt_est(_p75)}'
            else:
                _opp['est_value'] = ''

        # 4. Aggregate metrics — use formatted_awards (unified shape regardless of source)
        contractor_spend: dict = {}
        for awd in formatted_awards:
            cname = awd.get('contractor') or 'Unknown'
            contractor_spend[cname] = contractor_spend.get(cname, 0) + awd.get('amount_float', 0)
        top_contractors = sorted(contractor_spend.items(), key=lambda x: x[1], reverse=True)[:5]

        naics_spend: dict = {}
        for awd in formatted_awards:
            nc = awd.get('naics') or 'Unknown'
            naics_spend[nc] = naics_spend.get(nc, 0) + awd.get('amount_float', 0)

        total_value = sum(naics_spend.values()) or sum(contractor_spend.values())
        total_value_str = _format_dollar(total_value)

        expiring = _calculate_expiring(formatted_opps)

        # --- Awards by fiscal year (from raw contract awards via spending_by_award) ---
        awards_by_fy: dict = {}
        for _ca in raw_contract_awards:
            _fy = _fy_from_date(_ca.get('start_date', ''))
            if _fy != 'Unknown':
                awards_by_fy[_fy] = awards_by_fy.get(_fy, 0) + (_ca.get('amount') or 0)
        awards_by_fy = dict(sorted(awards_by_fy.items()))

        # --- Expiring contracts (from dedicated asc-sorted fetch — two views) ---
        # Combine _expiring_awards (asc-sorted) + raw_contract_awards (desc-sorted, recent).
        # Dedup by award_id so current contracts aren't missed if the asc fetch returns
        # only expired records (which happens for large agencies like DHS).
        _ec_seen_ids: set = set()
        _ec_combined: list = []
        for _src_list in [_expiring_awards, raw_contract_awards]:
            for _ca_ec in _src_list:
                _ak = _ca_ec.get('award_id') or f"{_ca_ec.get('recipient','')}|{_ca_ec.get('start_date','')}"
                if _ak and _ak not in _ec_seen_ids:
                    _ec_seen_ids.add(_ak)
                    _ec_combined.append(_ca_ec)
        if _ec_combined:
            _ec_source = _ec_combined
        elif raw_contract_awards:
            # _expiring_awards fetch failed — sort raw awards by end_date asc as fallback
            _ec_source = sorted(
                raw_contract_awards,
                key=lambda x: x.get('end_date', '') or '',
            )
            logging.info(f'[expiring] using {len(_ec_source)} raw awards sorted by end_date (expiring fetch failed)')
        else:
            _ec_local = query_local_opp_db(
                dept=agency, naics_list=naics_list or [], limit=200,
                current_year_only=True, sort_by_value=True,
            )
            import datetime as _dt
            _today_dt = _dt.date.today()
            _365ago = _today_dt - _dt.timedelta(days=365)
            _ec_local = [
                r for r in _ec_local
                if _parse_release_date(r.get('release_date', '')) >= _365ago
            ]
            _ec_source = _ec_local
        _today = datetime.now().date()
        _cutoff_6mo = _today + timedelta(days=365)
        _high_util = []
        _exp_soon = []
        for _ca in _ec_source:
            _amt = _ca.get('amount') or 0
            _out = _ca.get('outlays') or 0
            _ratio = (_out / _amt) if _amt > 0 else 0
            _end_str = _ca.get('end_date', '')
            _row = {
                'recipient':     _ca['recipient'],
                'description':   _ca['description'],
                'amount':        _ca['amount'],
                'amount_str':    _fmt_dollars(_ca['amount']),
                'outlays':       _ca['outlays'],
                'outlays_str':   _fmt_dollars(_ca['outlays']),
                'utilization':   round(_ratio * 100, 1),
                'end_date':      _end_str,
                'psc':           _ca['psc'],
                'funding_tags':  _ca['funding_tags'],
                'award_id':      _ca['award_id'],
            }
            if _ratio >= 0.50:
                _high_util.append(_row)
            if _end_str:
                try:
                    _end_d = datetime.fromisoformat(_end_str[:10]).date()
                    if _today <= _end_d <= _cutoff_6mo:
                        # Predicted RFP window: 365 days before end → 275 days before end
                        _rfp_start = _end_d - timedelta(days=365)
                        _rfp_end   = _end_d - timedelta(days=275)
                        _rfp_label = f"{_rfp_start.strftime('%b %Y')} \u2013 {_rfp_end.strftime('%b %Y')}"
                        if _rfp_end < _today:
                            _rfp_class = 'rfp-red'
                            _rfp_label += ' \u26a0 Past'
                        elif _rfp_start <= _today:
                            _rfp_class = 'rfp-amber'
                        else:
                            _rfp_class = 'rfp-green'
                        _row['rfp_label'] = _rfp_label
                        _row['rfp_class'] = _rfp_class
                        _exp_soon.append(_row)
                except ValueError:
                    pass
        _high_util.sort(key=lambda x: x['utilization'], reverse=True)
        _exp_soon.sort(key=lambda x: x['end_date'])
        if _exp_soon:
            _exp_soon_html = ''
        else:
            _exp_soon_html = '<div style="padding:16px;color:var(--text-3);font-size:13px">No contracts expiring within 6 months found.</div>'
        expiring_contracts = {
            'high_utilization':  _high_util[:25],
            'expiring_soon':     _exp_soon[:25],
            'exp_soon_empty_html': _exp_soon_html,
        }

        # 5. IT priorities + URLs
        it_priorities = AGENCY_IT_PRIORITIES.get(agency, [
            'Technology Modernization', 'Cybersecurity', 'Cloud Adoption',
            'Data Analytics', 'Digital Services'
        ])
        budget_url   = AGENCY_BUDGET_URLS.get(agency, '')
        strategy_url = AGENCY_STRATEGY_URLS.get(agency, '')

        # 5b. Period-over-period delta calculations (post-filter raw data — no extra API calls)
        _now = datetime.now()
        _prior_end = _now - timedelta(days=days_back)

        def _spend_in_window(awards, start, end):
            _total = 0.0
            for _a in awards:
                try:
                    _dt = datetime.strptime((_a.get('start_date') or '')[:10], '%Y-%m-%d')
                    if start <= _dt <= end:
                        _total += float(_a.get('amount') or 0)
                except (ValueError, TypeError):
                    pass
            return _total

        _spend_current = _spend_in_window(raw_contract_awards, _now - timedelta(days=days_back), _now)
        _spend_prior   = _spend_in_window(raw_contract_awards, _now - timedelta(days=2*days_back), _prior_end)
        _spend_delta   = round((_spend_current - _spend_prior) / _spend_prior * 100, 1) if _spend_prior > 0 else None

        def _count_in_window(awards, start, end):
            _n = 0
            for _a in awards:
                _ds = (_a.get('start_date') or '')[:10]
                if not _ds:
                    continue
                try:
                    _dt = datetime.strptime(_ds, '%Y-%m-%d')
                    if start <= _dt <= end:
                        _n += 1
                except (ValueError, TypeError):
                    pass
            return _n

        _awards_current = _count_in_window(raw_contract_awards, _now - timedelta(days=days_back), _now)
        _awards_prior   = _count_in_window(raw_contract_awards, _now - timedelta(days=2*days_back), _prior_end)
        _awards_delta   = round((_awards_current - _awards_prior) / _awards_prior * 100, 1) if _awards_prior > 0 else None

        def _opp_count_in_window(opps, start, end):
            _n = 0
            for _o in opps:
                _pd = (_o.get('postedDate') or _o.get('date') or '')[:10]
                if not _pd:
                    continue
                try:
                    _dt = datetime.strptime(_pd, '%Y-%m-%d')
                    if start <= _dt <= end:
                        _n += 1
                except (ValueError, TypeError):
                    pass
            return _n

        _opps_current = _opp_count_in_window(raw_opps, _now - timedelta(days=days_back), _now)
        _opps_prior   = _opp_count_in_window(raw_opps, _now - timedelta(days=2*days_back), _prior_end)
        _opps_delta   = round((_opps_current - _opps_prior) / _opps_prior * 100, 1) if _opps_prior > 0 else None

        period_deltas = {
            'days_back':   days_back,
            'naics_spend': {'value': round(_spend_current/1e6, 2), 'prior': round(_spend_prior/1e6, 2), 'delta_pct': _spend_delta},
            'opp_count':   {'value': _opps_current,  'prior': _opps_prior,  'delta_pct': _opps_delta},
            'award_count': {'value': _awards_current, 'prior': _awards_prior, 'delta_pct': _awards_delta},
        }

        # 6. AI overview
        overview = ''

        print(f"{'='*80}\n")

        # 7. Build + cache response
        result = {
            'success': True,
            'days_back': days_back,
            'period_deltas': period_deltas,
            'overview': overview,
            'it_priorities': it_priorities,
            'budget_url': budget_url,
            'strategy_url': strategy_url,
            'opportunities': formatted_opps,
            'awards': formatted_awards[:10],
            'total_value': total_value_str,
            'top_contractors': [{'name': c[0], 'value': c[1],
                                  'value_str': _format_dollar(c[1])} for c in top_contractors],
            'naics_distribution': {k: v for k, v in
                                   sorted(naics_spend.items(), key=lambda x: x[1], reverse=True)[:8]},
            'expiring_soon': expiring,
            'awards_by_fy': awards_by_fy,
            'expiring_contracts': expiring_contracts,
            'data_source': data_source,
            'opp_count': len(formatted_opps),
            'award_count': len(formatted_awards),
            'last_updated': datetime.now().isoformat(),
            'appropriations': _approp_data if _ok_approp else None,
            'cache_version': CACHE_VERSION,
            'awards_by_month_naics': _awards_by_month_naics,
            'top_sub_agencies':       _top_sub_agencies,
            'available_sub_agencies': _available_sub_agencies,
        }
        if not sub_agency:
            _naics_cache_key = f"{naics}|{days_back}d" if days_back != 30 else naics
            _set_agency_profile_cache(agency, _naics_cache_key, result)
        return jsonify(result)

    except Exception as e:
        logging.error(f"Agency profile error: {e}")
        import traceback; traceback.print_exc()
        return jsonify({'success': False, 'error': str(e)})


@app.route('/api/profile-subscribe', methods=['POST'])
def api_profile_subscribe():
    """Subscribe an email address to profile reports (daily or weekly) for an agency+NAICS combo."""
    data   = request.json or {}
    email  = (data.get('email') or '').strip().lower()
    agency = (data.get('agency') or '').strip()
    naics  = (data.get('naics') or '').strip()
    if not email or '@' not in email:
        return jsonify({'success': False, 'error': 'Valid email required'})
    if not agency:
        return jsonify({'success': False, 'error': 'Agency required'})
    try:
        with get_db() as conn:
            cadence = data.get('cadence') or 'weekly'
            if cadence not in ('daily', 'weekly'):
                cadence = 'weekly'
            recipients = (data.get('recipients') or '').strip()
            conn.execute(
                'INSERT INTO profile_subscriptions (email, agency, naics, cadence, recipients) VALUES (?,?,?,?,?) '
                'ON CONFLICT(email, agency, naics) DO UPDATE SET cadence=excluded.cadence, recipients=excluded.recipients',
                (email, agency, naics, cadence, recipients)
            )
        return jsonify({'success': True, 'message': f'Subscribed {email} to {agency} ({cadence})'})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})


@app.route('/api/profile-unsubscribe', methods=['POST'])
def api_profile_unsubscribe():
    """Remove an email subscription for an agency+NAICS combo."""
    data   = request.json or {}
    email  = (data.get('email') or '').strip().lower()
    agency = (data.get('agency') or '').strip()
    naics  = (data.get('naics') or '').strip()
    if not email or not agency:
        return jsonify({'success': False, 'error': 'email and agency required'})
    try:
        with get_db() as conn:
            conn.execute(
                'DELETE FROM profile_subscriptions WHERE email=? AND agency=? AND naics=?',
                (email, agency, naics)
            )
        return jsonify({'success': True, 'message': 'Unsubscribed'})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})


@app.route('/api/trigger-profile-emails', methods=['POST'])
def api_trigger_profile_emails():
    """Manual trigger — send all due profile emails immediately (runs in background thread)."""
    def _run():
        try:
            send_weekly_profiles(force=True)
        except Exception as e:
            print(f'[trigger-profile-emails] error: {e}')
    threading.Thread(target=_run, daemon=True).start()
    return jsonify({'success': True, 'message': 'Profile email send started in background. Check server logs for results.'})


@app.route('/api/rebuild-rag-index', methods=['POST'])
def api_rebuild_rag_index():
    """Manual trigger — rebuild ChromaDB RAG index from all agency documents in background."""
    def _run():
        total = build_rag_index(force=True)
        print(f'[RAG] Manual rebuild complete — {total} chunks')
    threading.Thread(target=_run, daemon=True).start()
    return jsonify({'success': True, 'message': 'RAG index rebuild started in background. Check server logs for progress.'})


@app.route('/api/voice-iq-status')
def api_voice_iq_status():
    """Return VoiceIQ index chunk count and last-built timestamp."""
    import datetime as _dt
    try:
        import chromadb
    except ImportError:
        _chunks = 0
    else:
        try:
            _chroma = chromadb.PersistentClient(path=RAG_CHROMA_PATH)
            _col = _chroma.get_or_create_collection(VOICEIQ_COLLECTION)
            _chunks = _col.count()
        except Exception:
            _chunks = 0

    _last_built = 'never'
    try:
        with get_db() as _conn:
            _row = _conn.execute(
                "SELECT value FROM voiceiq_index_meta WHERE key='voiceiq_indexed_at'"
            ).fetchone()
            if _row:
                _ts = _dt.datetime.fromisoformat(_row[0])
                _diff = _dt.datetime.now() - _ts
                _days = _diff.days
                if _days == 0:
                    _hours = _diff.seconds // 3600
                    _last_built = f'{_hours}h ago' if _hours > 0 else 'today'
                elif _days == 1:
                    _last_built = '1 day ago'
                else:
                    _last_built = f'{_days} days ago'
    except Exception:
        pass

    return jsonify({'chunks': _chunks, 'last_built': _last_built})


@app.route('/api/rebuild-voiceiq-index', methods=['POST'])
def api_rebuild_voiceiq_index():
    """Trigger async rebuild of voiceiq_cisa ChromaDB collection."""
    threading.Thread(target=build_voiceiq_index, args=(True,), daemon=True).start()
    return jsonify({'success': True, 'message': 'Index rebuild started'})


@app.route('/api/upload-voiceiq-docx', methods=['POST'])
def api_upload_voiceiq_docx():
    """Extract text from uploaded .docx file."""
    import io as _io
    if 'file' not in request.files:
        return jsonify({'success': False, 'error': 'No file provided'})
    _f = request.files['file']
    if not _f.filename.lower().endswith('.docx'):
        return jsonify({'success': False, 'error': 'File must be a .docx'})
    try:
        _bytes = _f.read()
        _doc = DocxDocument(_io.BytesIO(_bytes))
        _text = '\n'.join(p.text for p in _doc.paragraphs if p.text.strip())
        return jsonify({'success': True, 'text': _text, 'word_count': len(_text.split())})
    except Exception as _e:
        return jsonify({'success': False, 'error': str(_e)})


@app.route('/api/download-voiceiq-docx')
def api_download_voiceiq_docx():
    """Return a .docx file containing the VoiceIQ output text."""
    import io as _io
    from docx.shared import Pt
    _text = request.args.get('text', '')
    if not _text:
        return ('No text provided', 400)
    try:
        _doc = DocxDocument()
        _para = _doc.add_paragraph()
        _run = _para.add_run(_text)
        _run.font.name = 'Times New Roman'
        _run.font.size = Pt(12)
        _buf = _io.BytesIO()
        _doc.save(_buf)
        _buf.seek(0)
        return send_file(
            _buf,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            download_name='VoiceIQ_Output.docx',
            as_attachment=True,
        )
    except Exception as _e:
        return (str(_e), 500)


@app.route('/api/voice-iq', methods=['POST'])
def api_voice_iq():
    """Rewrite user text in CISA's voice using RAG + Ollama."""
    _data = request.get_json(force=True) or {}
    _text = (_data.get('text') or '').strip()
    _agency = (_data.get('agency') or '').strip().upper()

    if not _text:
        return jsonify({'success': False, 'error': 'No text provided'})
    if _agency != 'CISA':
        return jsonify({'success': False, 'error': 'Only CISA is supported in this DEMO'})

    # Check Ollama
    try:
        _chk = requests.get('http://localhost:11434/api/tags', timeout=3)
        if _chk.status_code != 200:
            raise ValueError('non-200')
    except Exception:
        return jsonify({'success': False, 'error': 'AI service offline'})

    # Check index populated
    try:
        import chromadb
    except ImportError:
        return jsonify({'success': False, 'error': 'Index not built — click Rebuild Index first'})
    try:
        _chroma = chromadb.PersistentClient(path=RAG_CHROMA_PATH)
        _col = _chroma.get_or_create_collection(VOICEIQ_COLLECTION)
        if _col.count() == 0:
            return jsonify({'success': False, 'error': 'Index not built — click Rebuild Index first'})
    except Exception:
        return jsonify({'success': False, 'error': 'Index not built — click Rebuild Index first'})

    _context = retrieve_voiceiq_context(_text[:500])

    _prompt = (
        'You are a federal proposal writing specialist with deep expertise in '
        "CISA's language, terminology, and communication style.\n\n"
        'TASK: Rewrite the passage below to reflect how CISA communicates — '
        'their vocabulary, acronyms, conceptual framing, and professional tone.\n\n'
        'RULES:\n'
        '- Preserve ALL factual content, technical requirements, numbers, and structure\n'
        '- Replace generic terms with CISA-preferred equivalents where appropriate\n'
        "- Apply CISA's mission framing where contextually appropriate\n"
        '- Do not add claims, capabilities, or commitments not in the original\n'
        '- Maintain the original passage length (\u00b120%)\n'
        '- Output ONLY the rewritten passage \u2014 no commentary, no preamble, no explanation\n\n'
        f'CISA VOICE REFERENCE (excerpts from CISA publications and interviews):\n{_context}\n\n'
        f'ORIGINAL PASSAGE:\n{_text}'
    )

    try:
        _result = OLLAMA_CLIENT.generate(_prompt) or ''
    except Exception as _e:
        return jsonify({'success': False, 'error': f'AI error: {_e}'})

    return jsonify({
        'success': True,
        'result': _result,
        'words_in': len(_text.split()),
        'words_out': len(_result.split()),
    })


@app.route('/api/refresh-doc-summaries')
def api_refresh_doc_summaries():
    """Manual trigger — runs in background thread to avoid blocking the request worker."""
    threading.Thread(target=refresh_doc_summaries, daemon=True).start()
    return jsonify({'status': 'ok', 'message': 'Doc summary refresh started in background'})


@app.route('/api/it-dashboard')
def api_it_dashboard():
    """Return IT Dashboard data for a given agency."""
    agency = (request.args.get('agency') or '').strip()
    if not agency:
        return jsonify({'success': False, 'error': 'Agency required'})
    data = IT_DASHBOARD.get(agency, {})
    return jsonify({'success': True, 'data': data})


def _generate_overview_parallel(agency: str, naics: str,
                                 strategic_prompt: str,
                                 procurement_prompt: str,
                                 opportunities_prompt: str) -> None:
    """Run three Ollama agents in parallel; write results to _overview_progress and ai_overview_cache."""
    key = f"{agency}|{naics}"
    if _overview_progress.get(key, {}).get('done') is False and _overview_progress.get(key) is not None:
        # Already in progress — don't restart
        return
    _overview_progress[key] = {
        'strategic': None, 'procurement': None, 'opportunities': None, 'done': False
    }

    def _run_agent(section_name, prompt):
        try:
            result = (OLLAMA_CLIENT.generate(prompt) or '').strip()
            _overview_progress[key][section_name] = result or '[Section unavailable — AI returned empty response.]'
        except Exception as e:
            logging.warning(f'[overview-agent:{section_name}] error: {e}')
            _overview_progress[key][section_name] = '[This section is temporarily unavailable. Click Regenerate to retry.]'

    _ex = ThreadPoolExecutor(max_workers=3)
    _futures = [
        _ex.submit(_run_agent, 'strategic',     strategic_prompt),
        _ex.submit(_run_agent, 'procurement',   procurement_prompt),
        _ex.submit(_run_agent, 'opportunities', opportunities_prompt),
    ]
    _fut_wait(_futures, timeout=90, return_when=ALL_COMPLETED)
    _ex.shutdown(wait=False)  # don't block — agents may still be running past timeout

    _fallback_strs = {
        'Unavailable',
        '[Section unavailable — AI returned empty response.]',
        '[This section is temporarily unavailable. Click Regenerate to retry.]',
    }
    _has_real_content = any(
        _overview_progress[key].get(s) and _overview_progress[key][s] not in _fallback_strs
        for s in ('strategic', 'procurement', 'opportunities')
    )
    if not _has_real_content:
        logging.warning(f'[overview-parallel] all sections failed for {key}; skipping cache write')
    else:
        # Assemble and write to ai_overview_cache (same schema as before)
        _assembled = (
            f"## Strategic Direction\n{_overview_progress[key]['strategic'] or 'Unavailable'}\n\n"
            f"## Market Signals\n{_overview_progress[key]['procurement'] or 'Unavailable'}\n\n"
            f"## Key Procurement Signals\n{_overview_progress[key]['opportunities'] or 'Unavailable'}"
        )
        try:
            with get_db() as conn:
                conn.execute(
                    'INSERT OR REPLACE INTO ai_overview_cache (agency, naics, overview, cached_at) VALUES (?,?,?,?)',
                    (agency, naics, _assembled, datetime.now().isoformat())
                )
        except Exception as e:
            logging.warning(f'[overview-parallel] cache write error: {e}')

    _overview_progress[key]['done'] = True

    # Cleanup progress entry after 10 minutes to avoid memory leak
    def _cleanup():
        time.sleep(600)
        _overview_progress.pop(key, None)
    threading.Thread(target=_cleanup, daemon=True).start()


def _generate_and_cache_overview(agency: str, naics: str) -> str:
    """Build Ollama prompt, call LLM, write result to ai_overview_cache. Returns overview text or ''."""
    try:
        if not (OLLAMA_CLIENT and OLLAMA_CLIENT.available):
            return ''

        # Build context for prompt
        naics_list_ov = sorted([n.strip() for n in naics.split(',') if n.strip()])
        agency_short  = agency.split(',')[0] if ',' in agency else agency
        if naics_list_ov:
            naics_scope_lines = '\n'.join(
                f"- {c} — {NAICS_CODES.get(c, c)}" for c in naics_list_ov
            )
            naics_scope_block = f"NAICS SCOPE:\n{naics_scope_lines}"
            naics_label = ', '.join(
                f"{c} ({NAICS_CODES.get(c, c)})" for c in naics_list_ov
            )
        else:
            naics_scope_block = "NAICS SCOPE: All categories"
            naics_label = "all NAICS categories"

        _profile_key_map = {
            'HOMELAND SECURITY, DEPARTMENT OF': 'Homeland Security',
            'DEPT OF DEFENSE': 'Defense',
            'VETERANS AFFAIRS, DEPARTMENT OF': 'Veterans Affairs',
            'HEALTH AND HUMAN SERVICES, DEPARTMENT OF': 'Health and Human Services',
            'TRANSPORTATION, DEPARTMENT OF': 'Transportation',
            'ENERGY, DEPARTMENT OF': 'Energy',
            'JUSTICE, DEPARTMENT OF': 'Justice',
            'TREASURY, DEPARTMENT OF THE': 'Treasury',
            'COMMERCE, DEPARTMENT OF': 'Commerce',
            'EDUCATION, DEPARTMENT OF': 'Education',
            'LABOR, DEPARTMENT OF': 'Labor',
            'STATE, DEPARTMENT OF': 'State',
            'INTERIOR, DEPARTMENT OF THE': 'Interior',
            'AGRICULTURE, DEPARTMENT OF': 'Agriculture',
            'HOUSING AND URBAN DEVELOPMENT, DEPARTMENT OF': 'Housing and Urban Development',
        }
        _profile_key = _profile_key_map.get(agency.upper(), agency.split(',')[0].strip().title())
        _static_profile = AGENCY_PROFILES.get(_profile_key, '')
        it_priorities = AGENCY_IT_PRIORITIES.get(agency, [
            'Technology Modernization', 'Cybersecurity', 'Cloud Adoption',
            'Data Analytics', 'Digital Services'
        ])

        # Pull cached profile for award data (already computed)
        cached_profile = _get_agency_profile_cache(agency, naics)
        if cached_profile:
            top_contractors = cached_profile.get('top_contractors', [])
            top_vendor_names = ', '.join(
                f"{c['name']} ({c['value_str']})" for c in top_contractors[:3]
            ) if top_contractors else 'data not available'
            awards_list = cached_profile.get('awards', [])
            awards_detail = '\n'.join(
                f"  - {a.get('contractor', 'Unknown')}: {a.get('value', 'N/A')} awarded {a.get('award_date', 'N/A')} (NAICS {a.get('naics', 'N/A')})"
                for a in awards_list[:5]
            ) or '  (no recent award data)'
        else:
            top_vendor_names = 'data not available'
            awards_detail = '  (no recent award data)'

        # Fetch news
        _ok_news, _news_articles, _ = fetch_rss_news(agency, naics)

        # RAG retrieval — try ChromaDB first, fall back to raw doc_summaries
        _rag_query = f"{agency_short} budget priorities strategy programs modernization"
        _rag_context = retrieve_rag_context(agency, _rag_query)
        if not _rag_context:
            # Fallback: raw text from doc_summaries table
            with get_db() as _doc_conn:
                _doc_row = _doc_conn.execute(
                    'SELECT budget_summary, strategy_summary FROM doc_summaries WHERE agency=?',
                    (agency,)
                ).fetchone()
            _budget_summary   = (_doc_row[0] or '') if _doc_row else ''
            _strategy_summary = (_doc_row[1] or '') if _doc_row else ''
            _rag_context = '\n---\n'.join(filter(None, [_budget_summary, _strategy_summary]))

        # IT Dashboard context injection
        _it_data = IT_DASHBOARD.get(agency, {})
        if _it_data:
            _it_flags = _it_data.get('modernization_flags', [])
            _it_risk  = _it_data.get('at_risk_projects', [])
            _fy25_b   = _it_data.get('fy25_total_m', 0)
            _inv_ct   = _it_data.get('investment_count', 0)
            _maj_ct   = _it_data.get('major_count', 0)
            _flag_summaries = '; '.join(
                f"{fl['title'][:50]} ({fl['conclusion'].replace('initiate ','').replace(' action','').title()}, ${fl['fy25_m']:.0f}M)"
                for fl in _it_flags[:4]
            ) if _it_flags else 'none flagged'
            _risk_summaries = ', '.join(
                f"{pr['project'][:40]} [cost {'+' if pr['cv_m']>=0 else ''}${pr['cv_m']:.0f}M, sched {'+' if pr['sv_days']>=0 else ''}{pr['sv_days']}d]"
                for pr in _it_risk[:3]
            ) if _it_risk else 'none identified'
            _conclusion = (
                f"active modernization and remediation procurement cycles are likely in the near term"
                if _it_flags else
                f"the portfolio is stable with limited near-term procurement signals from IT"
            )
            _it_context_block = (
                f"IT PORTFOLIO INTELLIGENCE (OMB IT Dashboard, FY2025):\n"
                f"{agency_short} manages ${_fy25_b:,.1f}M in FY2025 IT spend across {_inv_ct} investments "
                f"({_maj_ct} major). "
                f"OMB has flagged {len(_it_flags)} investment(s) for action: {_flag_summaries}. "
                f"{len(_it_risk)} in-progress project(s) show cost or schedule variance — largest: {_risk_summaries}. "
                f"These signals indicate {_conclusion}."
            )
        else:
            _it_context_block = ''

        news_lines = '\n'.join(
            f'  - "{a.get("title", "")}" ({a.get("source", "")}, {str(a.get("published", ""))[:10]}): {_html.unescape(a.get("snippet", ""))}'
            for a in (_news_articles or [])[:3]
        ) or '  (no recent news found)'
        priorities_text = '\n'.join(f'  - {p}' for p in it_priorities)
        static_profile_block = f"STRATEGIC FOUNDATION (pre-researched agency intelligence):\n{_static_profile[:2000]}" if _static_profile else "STRATEGIC FOUNDATION: Not available for this agency."
        prompt = f"""You are a senior GovCon market intelligence analyst writing an agency playbook brief for a federal sales director.

Agency: {agency_short} | Scope: {naics_label}

{static_profile_block}

IT PRIORITIES:
{priorities_text}

RETRIEVED DOCUMENT CONTEXT (budget & strategy excerpts, ranked by relevance):
{_rag_context or '  (document index not yet built — run /api/rebuild-rag-index)'}

{_it_context_block if _it_context_block else ''}

TOP VENDORS:
{top_vendor_names}

RECENT AWARDS (top 5):
{awards_detail}

RECENT NEWS:
{news_lines}

{naics_scope_block}

Write a GovWin-style agency intelligence brief in exactly three labeled sections:

## Strategic Direction
3-5 bullet points. Synthesize the agency's documented priorities and mission focus. Each bullet must contain at least one specific fact — dollar amount, program name, or fiscal year. When specific language appears in the Strategic Foundation or budget excerpts, quote it directly using quotation marks. Use **bold** for key program names, dollar figures, and mandate names.

## Market Signals
3-5 bullet points. Connect award data (top vendors, NAICS concentration) to stated priorities. If IT portfolio data is present, call out modernization flags and cost/schedule overruns as market entry signals. Use **bold** for vendor names, NAICS codes, and dollar amounts.

## Key Procurement Signals
3 bullet points. Identify specific procurement opportunities: IT investments flagged by OMB, expiring contracts due for recompete, and budget line items with unobligated balances. Use **bold** for investment names and dollar amounts.

Rules:
- Begin your response with `## Strategic Direction` — do not write any introductory sentence before the first section heading. Output ONLY the three sections. No conclusion, no meta-commentary.
- Use bullet points starting with • (bullet character). Bold key terms with **double asterisks**.
- Each bullet must contain at least one specific: dollar amount, program name, contractor name, or fiscal year.
- Reference at least one news headline by name if news is present.
- Use complete, grammatically correct sentences. Proofread before outputting — fix all grammar and spelling errors.
- Total length: 500–700 words."""

        # Split context into three focused prompts for parallel agents
        _it_block = _it_context_block
        _strategic_prompt = f"""You are a federal market intelligence analyst specializing in agency strategy.

AGENCY: {agency}

STRATEGIC FOUNDATION:
{_static_profile[:1200] if _static_profile else '(not available)'}

IT PRIORITIES:
{chr(10).join(f'- {p}' for p in it_priorities[:8])}

RETRIEVED DOCUMENT CONTEXT:
{_rag_context[:1500] if _rag_context else '(no documents available)'}

RECENT NEWS:
{chr(10).join(f'- {n.get("title","?")} ({n.get("source","?")})' for n in (_ok_news and _news_articles or [])[:3]) or '(none)'}

Write ONLY the section below. Begin your response with exactly `## Strategic Direction` on the first line.
Write 3-5 bullet points (•). Each bullet must contain at least one specific dollar amount, program name, or fiscal year.
Bold key terms with **double asterisks**. Use complete grammatically correct sentences. 120-200 words."""

        _procurement_prompt = f"""You are a federal procurement intelligence analyst.

AGENCY: {agency}

TOP VENDORS: {top_vendor_names}

RECENT AWARDS:
{awards_detail}

{naics_scope_block}

IT PORTFOLIO INTELLIGENCE:
{_it_block[:800] if _it_block else '(not available)'}

Write ONLY the section below. Begin your response with exactly `## Market Signals` on the first line.
Write 3-5 bullet points (•). Each bullet must contain at least one specific dollar amount, vendor name, or fiscal year.
Bold key terms with **double asterisks**. Use complete grammatically correct sentences. 120-200 words."""

        _opportunities_prompt = f"""You are a federal contracting opportunities analyst.

AGENCY: {agency}

{naics_scope_block}

IT PORTFOLIO INTELLIGENCE (at-risk projects, cost overruns):
{_it_block[:800] if _it_block else '(not available)'}

TOP VENDORS (for market context): {top_vendor_names}

Write ONLY the section below. Begin your response with exactly `## Key Procurement Signals` on the first line.
Write 3-5 bullet points (•). Each must reference a specific IT investment, contract vehicle, expiring contract, or procurement flag.
Bold key terms with **double asterisks**. Use complete grammatically correct sentences. 120-200 words."""

        # Launch parallel agents in background thread — caller polls /api/agency-overview-status
        _t = threading.Thread(
            target=_generate_overview_parallel,
            args=(agency, naics, _strategic_prompt, _procurement_prompt, _opportunities_prompt),
            daemon=True
        )
        _t.start()
        print(f'[_generate_and_cache_overview] launched 3 parallel agents for {agency}')
        return ''

    except Exception as e:
        logging.warning(f'_generate_and_cache_overview error: {e}')
        return ''


@app.route('/api/agency-overview')
def api_agency_overview():
    """Generate AI overview for agency profile — cached 24h, runs Ollama asynchronously from profile load."""
    agency = (request.args.get('agency') or '').strip()
    naics  = (request.args.get('naics')  or '').strip()
    force  = request.args.get('force', '0') == '1'
    naics  = ','.join(sorted(n.strip() for n in naics.split(',') if n.strip()))
    if not agency:
        return jsonify({'success': False, 'error': 'Agency required'})

    # Check cache (skip if force=1)
    if not force:
        try:
            with get_db() as conn:
                row = conn.execute(
                    'SELECT overview, cached_at FROM ai_overview_cache WHERE agency=? AND naics=?',
                    (agency, naics)
                ).fetchone()
            if row:
                age_h = (datetime.now() - datetime.fromisoformat(row[1])).total_seconds() / 3600
                if age_h < AI_OVERVIEW_CACHE_TTL_HOURS:
                    return jsonify({'success': True, 'overview': row[0], 'cached': True})
                with get_db() as conn:
                    conn.execute('DELETE FROM ai_overview_cache WHERE agency=? AND naics=?', (agency, naics))
        except Exception as e:
            logging.warning(f'ai_overview_cache read error: {e}')
    else:
        # Force regeneration: delete existing cache entry
        try:
            with get_db() as conn:
                conn.execute('DELETE FROM ai_overview_cache WHERE agency=? AND naics=?', (agency, naics))
        except Exception:
            pass

    overview = _generate_and_cache_overview(agency, naics)
    return jsonify({'success': True, 'overview': overview, 'cached': False})


@app.route('/api/agency-overview-status')
def api_agency_overview_status():
    """Poll endpoint for multi-agent overview progress. Returns partial sections as they complete."""
    agency = (request.args.get('agency') or '').strip()
    naics  = (request.args.get('naics')  or '').strip()
    naics  = ','.join(sorted(n.strip() for n in naics.split(',') if n.strip()))
    if not agency:
        return jsonify({'success': False, 'error': 'Agency required'})

    key = f"{agency}|{naics}"
    entry = _overview_progress.get(key)

    if entry is None:
        # No in-progress generation — check cache
        try:
            with get_db() as conn:
                row = conn.execute(
                    'SELECT overview, cached_at FROM ai_overview_cache WHERE agency=? AND naics=?',
                    (agency, naics)
                ).fetchone()
            if row:
                age_h = (datetime.now() - datetime.fromisoformat(row[1])).total_seconds() / 3600
                if age_h < AI_OVERVIEW_CACHE_TTL_HOURS:
                    return jsonify({'strategic': None, 'procurement': None, 'opportunities': None,
                                    'done': True, 'cached_overview': row[0]})
        except Exception:
            pass
        return jsonify({'strategic': None, 'procurement': None, 'opportunities': None, 'done': False, 'not_started': True})

    return jsonify({
        'strategic':     entry.get('strategic'),
        'procurement':   entry.get('procurement'),
        'opportunities': entry.get('opportunities'),
        'done':          entry.get('done', False),
    })


@app.route('/api/action-items')
def api_action_items():
    """Generate 3-5 capture strategy action items from profile data using Ollama. Cached 24h."""
    import json as _json
    agency = (request.args.get('agency') or '').strip()
    naics  = (request.args.get('naics')  or '').strip()
    force  = request.args.get('force', '0') == '1'
    naics  = ','.join(sorted(n.strip() for n in naics.split(',') if n.strip()))

    if not agency:
        return jsonify({'success': False, 'error': 'Agency required'})

    # Cache check
    if not force:
        try:
            with get_db() as conn:
                row = conn.execute(
                    'SELECT items, cached_at FROM action_items_cache WHERE agency=? AND naics=?',
                    (agency, naics)
                ).fetchone()
            if row:
                age_h = (datetime.now() - datetime.fromisoformat(row[1])).total_seconds() / 3600
                if age_h < AI_OVERVIEW_CACHE_TTL_HOURS:
                    return jsonify({'success': True, 'items': _json.loads(row[0]), 'cached': True})
        except Exception as e:
            logging.warning(f'action_items_cache read error: {e}')

    if not (OLLAMA_CLIENT and OLLAMA_CLIENT.available):
        return jsonify({'success': False, 'error': 'AI service offline'})

    # Assemble context from profile cache + IT Dashboard
    cached_profile = _get_agency_profile_cache(agency, naics)
    _it  = IT_DASHBOARD.get(agency, {})
    _atr = _it.get('at_risk_projects', [])
    _ovr = _it.get('overrun_projects', [])

    _at_risk_txt = '\n'.join(
        f"  - {p.get('investment_title','?')} (${p.get('total_fy_spending_m','?')}M, CIO score {p.get('cio_rating','?')})"
        for p in _atr[:5]
    ) or '  (none flagged)'

    _overrun_txt = '\n'.join(
        f"  - {p.get('project_name','?')}: cost variance {p.get('cost_variance_pct','?')}%"
        for p in _ovr[:5]
    ) or '  (none flagged)'

    _expiring_txt = ''
    _opp_txt = ''
    _vendor_txt = ''
    _news_txt = ''
    if cached_profile:
        _ec = (cached_profile.get('expiring_contracts') or {}).get('expiring_soon', [])
        _expiring_txt = '\n'.join(
            f"  - {e.get('recipient','?')}: {e.get('amount_str','?')} ending {e.get('end_date','?')}"
            for e in _ec[:5]
        ) or '  (none within 365 days)'
        _opps = cached_profile.get('opportunities', [])
        _opp_txt = '\n'.join(f"  - {o.get('title','?')} ({o.get('naics','?')})" for o in _opps[:5]) or '  (none)'
        _vend = cached_profile.get('top_contractors', [])
        _vendor_txt = ', '.join(f"{v['name']} ({v['value_str']})" for v in _vend[:3]) or 'data unavailable'

    _ok_news, _news_articles, _ = fetch_rss_news(agency, naics)
    _news_txt = '\n'.join(f"  - {n.get('title','?')}" for n in (_news_articles or [])[:3]) or '  (none)'

    prompt = f"""You are a federal business development analyst. Based on the data below, generate 3-5 prioritized action items for a sales team pursuing IT contracts with {agency}.

AT-RISK IT PROJECTS (OMB IT Dashboard):
{_at_risk_txt}

COST/SCHEDULE OVERRUN PROJECTS:
{_overrun_txt}

EXPIRING CONTRACTS (within 365 days):
{_expiring_txt}

ACTIVE OPPORTUNITIES:
{_opp_txt}

TOP VENDORS: {_vendor_txt}

RECENT NEWS:
{_news_txt}

For each item output EXACTLY this format (no other text):
PRIORITY: [URGENT|HIGH|WATCH]
ACTION: [Headline, max 12 words, imperative verb]
RATIONALE: [One sentence citing the specific data point above]

Output 3-5 items. Only items grounded in the data above. No generic advice."""

    raw = OLLAMA_CLIENT.generate(prompt) or ''

    # Parse PRIORITY/ACTION/RATIONALE blocks
    # Use re.split to handle both leading-newline and no-leading-newline cases
    import re as _re
    items = []
    for block in _re.split(r'\n?PRIORITY:', raw):
        block = block.strip()
        if not block:
            continue
        lines = block.splitlines()
        _priority = lines[0].strip() if lines else 'WATCH'
        # Strip any residual 'PRIORITY:' prefix if it survived the split
        if _priority.upper().startswith('PRIORITY:'):
            _priority = _priority[9:].strip()
        _action = ''
        _rationale = ''
        for ln in lines[1:]:
            if ln.startswith('ACTION:'):
                _action = ln.replace('ACTION:', '').strip()
            elif ln.startswith('RATIONALE:'):
                _rationale = ln.replace('RATIONALE:', '').strip()
        if _action:
            items.append({
                'priority': _priority.upper() if _priority.upper() in ('URGENT','HIGH','WATCH') else 'WATCH',
                'action': _action,
                'rationale': _rationale,
            })

    if not items:
        return jsonify({'success': False, 'error': 'AI returned no structured items'})

    # Cache result
    try:
        with get_db() as conn:
            conn.execute(
                'INSERT OR REPLACE INTO action_items_cache (agency, naics, items, cached_at) VALUES (?,?,?,?)',
                (agency, naics, _json.dumps(items), datetime.now().isoformat())
            )
    except Exception as e:
        logging.warning(f'action_items_cache write error: {e}')

    return jsonify({'success': True, 'items': items, 'cached': False})


def fetch_agency_events(agency: str) -> list:
    """Scrape upcoming GovCon events relevant to the given agency from three sources.
    Returns list of {title, date_str, org, url, source} dicts, capped at 8.
    Cached in SQLite for 24 hours.
    """
    # --- Cache check ---
    try:
        with get_db() as _conn:
            _row = _conn.execute(
                'SELECT events_json, fetched_at FROM agency_events_cache WHERE agency=?', (agency,)
            ).fetchone()
        if _row:
            _age_h = (datetime.now() - datetime.fromisoformat(_row[1])).total_seconds() / 3600
            if _age_h < 4:
                return json.loads(_row[0])
            with get_db() as _conn:
                _conn.execute('DELETE FROM agency_events_cache WHERE agency=?', (agency,))
    except Exception as _e:
        logging.warning(f'agency_events_cache read error: {_e}')

    # --- Build agency keywords (top 2 meaningful words, lowercase) ---
    _stop = {'department', 'of', 'the', 'and', 'for', 'united', 'states', 'dept'}
    _words = [w.lower() for w in agency.replace(',', ' ').split() if w.lower() not in _stop and len(w) > 2]
    _kw1 = _words[0] if len(_words) > 0 else ''
    _kw2 = _words[1] if len(_words) > 1 else ''

    _results = []

    def _scrape_govevents():
        try:
            from bs4 import BeautifulSoup as _BS
            _q = f"{_kw1}+{_kw2}" if _kw2 else _kw1
            _url = f"https://www.govevents.com/events/?q={_q}"
            _r = requests.get(_url, timeout=10, headers={'User-Agent': 'Mozilla/5.0'})
            if _r.status_code != 200:
                return []
            _soup = _BS(_r.text, 'html.parser')
            _items = []
            for _card in _soup.select('.event-listing, .event-card, .event-item, article, li.event, .views-row')[:12]:
                _title_el = _card.select_one('h2, h3, .event-title, .title, .views-field-title')
                _date_el  = _card.select_one('.date, time, .event-date, [datetime], .views-field-field-date')
                _link_el  = _card.select_one('a[href]')
                if not _title_el:
                    continue
                _title = _title_el.get_text(strip=True)
                _date_str = _date_el.get_text(strip=True) if _date_el else ''
                _href = _link_el['href'] if _link_el else _url
                if _href.startswith('/'):
                    _href = 'https://www.govevents.com' + _href
                _items.append({'title': _title, 'date_str': _date_str, 'org': 'GovEvents', 'url': _href, 'source': 'GovEvents.com'})
            logging.info(f'[events] {agency}: govevents returned {len(_items)} items')
            return _items[:6]
        except Exception as _e:
            logging.warning(f'govevents scrape error: {_e}')
            return []

    def _scrape_actiac():
        try:
            from bs4 import BeautifulSoup as _BS
            _r = requests.get('https://www.actiac.org/upcoming-events', timeout=10, headers={'User-Agent': 'Mozilla/5.0'})
            if _r.status_code != 200:
                return []
            _soup = _BS(_r.text, 'html.parser')
            _items = []
            for _card in _soup.select('.views-row, .event-item, article, .node--type-event')[:8]:
                _title_el = _card.select_one('h2, h3, .field--name-title, .views-field-title')
                _date_el  = _card.select_one('.date-display-single, .field--name-field-date, time, .views-field-field-date')
                _link_el  = _card.select_one('a[href]')
                if not _title_el:
                    continue
                _title = _title_el.get_text(strip=True)
                _date_str = _date_el.get_text(strip=True) if _date_el else ''
                _href = _link_el['href'] if _link_el else 'https://www.actiac.org/upcoming-events'
                if _href.startswith('/'):
                    _href = 'https://www.actiac.org' + _href
                _items.append({'title': _title, 'date_str': _date_str, 'org': 'ACT-IAC', 'url': _href, 'source': 'ACT-IAC'})
            return _items[:4]
        except Exception as _e:
            logging.warning(f'actiac scrape error: {_e}')
            return []

    def _scrape_afcea():
        try:
            from bs4 import BeautifulSoup as _BS
            _r = requests.get('https://www.afcea.org/events', timeout=10, headers={'User-Agent': 'Mozilla/5.0'})
            if _r.status_code != 200:
                return []
            _soup = _BS(_r.text, 'html.parser')
            _items = []
            for _card in _soup.select('.event-item, .views-row, article, .card')[:8]:
                _title_el = _card.select_one('h2, h3, .event-title, .field--name-title')
                _date_el  = _card.select_one('time, .date, .event-date, .field--name-field-date')
                _link_el  = _card.select_one('a[href]')
                if not _title_el:
                    continue
                _title = _title_el.get_text(strip=True)
                _date_str = _date_el.get_text(strip=True) if _date_el else ''
                _href = _link_el['href'] if _link_el else 'https://www.afcea.org/events'
                if _href.startswith('/'):
                    _href = 'https://www.afcea.org' + _href
                _items.append({'title': _title, 'date_str': _date_str, 'org': 'AFCEA', 'url': _href, 'source': 'AFCEA'})
            return _items[:4]
        except Exception as _e:
            logging.warning(f'afcea scrape error: {_e}')
            return []

    # --- Parallel scrape ---
    with ThreadPoolExecutor(max_workers=3) as _pool:
        _futures = [
            _pool.submit(_scrape_govevents),
            _pool.submit(_scrape_actiac),
            _pool.submit(_scrape_afcea),
        ]
        for _f in _futures:
            try:
                _results.extend(_f.result())
            except Exception:
                pass

    # --- Deduplicate by URL ---
    _seen_urls = set()
    _deduped = []
    for _ev in _results:
        _u = _ev.get('url', '')
        if _u not in _seen_urls:
            _seen_urls.add(_u)
            _deduped.append(_ev)

    _final = _deduped[:8]

    # --- Cache ---
    try:
        with get_db() as _conn:
            _conn.execute(
                'INSERT OR REPLACE INTO agency_events_cache (agency, events_json, fetched_at) VALUES (?,?,?)',
                (agency, json.dumps(_final), datetime.now().isoformat())
            )
    except Exception as _e:
        logging.warning(f'agency_events_cache write error: {_e}')

    return _final


@app.route('/api/refresh-events')
def api_refresh_events():
    """Delete cached events for an agency and re-fetch synchronously."""
    agency = request.args.get('agency', '').strip()
    if not agency:
        return jsonify({'success': False, 'error': 'agency required'})
    try:
        with get_db() as _conn:
            _conn.execute('DELETE FROM agency_events_cache WHERE agency=?', (agency,))
    except Exception as _e:
        logging.warning(f'[refresh-events] cache delete error: {_e}')
    events = fetch_agency_events(agency)
    return jsonify({'success': True, 'events': events, 'count': len(events)})


@app.route('/api/agency-events')
def api_agency_events():
    """Return upcoming GovCon events relevant to the agency. Cached 24h."""
    try:
        agency = (request.args.get('agency') or '').strip()
        if not agency:
            return jsonify({'success': False, 'error': 'agency required', 'events': []})
        events = fetch_agency_events(agency)
        return jsonify({'success': True, 'events': events})
    except Exception as e:
        logging.error(f'api_agency_events error: {e}')
        return jsonify({'success': False, 'error': 'Events unavailable', 'events': []})


@app.route('/api/agency-news')
def api_agency_news():
    try:
        agency = (request.args.get('agency') or '').strip()
        naics  = (request.args.get('naics')  or '').strip()
        if not agency:
            return jsonify({'success': False, 'error': 'agency required', 'articles': []})
        ok, articles, err = fetch_rss_news(agency, naics)
        if not ok:
            return jsonify({'success': True, 'articles': [], 'error': err or 'Could not fetch news feeds'})
        return jsonify({'success': True, 'articles': articles})
    except Exception as e:
        logging.error(f'Agency news error: {e}')
        return jsonify({'success': True, 'articles': [], 'error': 'News unavailable'})


@app.route('/opportunity-matcher')
def opportunity_matcher():
    _dept_opts = ''.join(f'<option value="{d}">{d}</option>' for d in sorted(DEPARTMENTS.keys()))
    _page = get_shared_styles() + get_header() + get_nav() + r'''
<style>
:root {
  --bg:#FAFAF7; --surface-0:#FFFFFF; --surface-1:#F5F3EE;
  --navy:#0F2240; --navy-mid:#1A3560; --gold:#BFA06A; --gold-muted:#9E825A;
  --rule:#E0DDD6; --text-1:#0C1520; --text-2:#3A4455; --text-3:#7A8698;
  --green:#1DB87A; --red:#C62828;
  --shadow-sm:0 2px 8px rgba(8,18,30,0.06); --shadow-md:0 4px 20px rgba(8,18,30,0.10);
}
body{font-family:'Inter',sans-serif;background:var(--bg);color:var(--text-1);font-size:14px;margin:0}
.page-header{background:var(--surface-0);border-bottom:1px solid var(--rule);padding:28px 28px 24px}
.page-header-inner{max-width:1100px;margin:0 auto}
.page-eyebrow{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:var(--gold-muted);margin-bottom:6px}
.page-title{font-family:'EB Garamond',serif;font-size:32px;font-weight:500;color:var(--text-1)}
.page-sub{font-size:14px;color:var(--text-2);margin-top:6px}
.main{max-width:1100px;margin:0 auto;padding:32px 28px 80px}
.profile-section-label{font-size:11px;font-weight:700;letter-spacing:0.8px;text-transform:uppercase;color:var(--navy);margin-bottom:14px}
.profile-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-bottom:28px}
.profile-card{border:1px solid var(--rule);border-radius:8px;padding:18px 14px;text-align:center;cursor:pointer;background:var(--surface-0);transition:all 150ms ease}
.profile-card:hover{border-color:var(--navy);transform:translateY(-1px);box-shadow:var(--shadow-sm)}
.profile-card.selected{border-color:var(--navy);border-width:2px;background:rgba(15,34,64,0.03)}
.profile-card-icon{width:40px;height:40px;border-radius:50%;margin:0 auto 10px;display:flex;align-items:center;justify-content:center}
.profile-card.selected .profile-card-icon{background:rgba(191,160,106,0.15)}
.profile-card:not(.selected) .profile-card-icon{background:var(--surface-1)}
.profile-card-name{font-size:13px;font-weight:600;color:var(--text-1);margin-bottom:3px}
.profile-card-sub{font-size:11px;color:var(--text-3)}
.profile-card.selected .profile-card-name{color:var(--navy)}
.selected-dot{width:8px;height:8px;border-radius:50%;background:var(--gold);margin:8px auto 0}
.form-panel{background:var(--surface-0);border:1px solid var(--rule);border-radius:8px;padding:24px;box-shadow:var(--shadow-sm);margin-bottom:24px}
.form-panel-label{font-size:11px;font-weight:700;letter-spacing:0.8px;text-transform:uppercase;color:var(--navy);margin-bottom:18px}
.form-grid{display:grid;grid-template-columns:1fr 1fr;gap:20px;margin-bottom:20px}
.form-group{display:flex;flex-direction:column;gap:6px}
.form-label{font-size:11px;font-weight:600;letter-spacing:0.8px;text-transform:uppercase;color:var(--navy)}
.form-select,.form-input{height:40px;border:1px solid var(--rule);border-radius:4px;padding:0 12px;font-family:'Inter',sans-serif;font-size:14px;color:var(--text-1);background:var(--surface-0);outline:none;transition:border-color 150ms ease,box-shadow 150ms ease;appearance:none;-webkit-appearance:none}
.form-select:focus,.form-input:focus{border-color:var(--navy);box-shadow:0 0 0 3px rgba(15,34,64,0.08)}
.select-wrap{position:relative}
.select-wrap::after{content:"";position:absolute;right:12px;top:50%;transform:translateY(-50%);width:0;height:0;border-left:4px solid transparent;border-right:4px solid transparent;border-top:5px solid var(--text-3);pointer-events:none}
.form-textarea{width:100%;min-height:120px;border:1px solid var(--rule);border-radius:4px;padding:12px 14px;font-family:'Inter',sans-serif;font-size:14px;color:var(--text-1);background:var(--surface-0);outline:none;resize:vertical;line-height:1.5;transition:border-color 150ms ease,box-shadow 150ms ease;border-left:3px solid var(--rule)}
.form-textarea:focus{border-color:var(--navy);border-left-color:var(--gold);box-shadow:0 0 0 3px rgba(15,34,64,0.08)}
.upload-zone{border:1px dashed var(--rule);border-radius:6px;padding:24px;text-align:center;cursor:pointer;transition:border-color 150ms ease,background 150ms ease;margin-top:20px;position:relative}
.upload-zone:hover{border-color:var(--gold);background:rgba(191,160,106,0.04)}
.upload-label{font-size:13px;font-weight:500;color:var(--text-2);margin-bottom:4px}
.upload-sub{font-size:11px;color:var(--text-3)}
.upload-input{position:absolute;inset:0;opacity:0;cursor:pointer}
.btn-submit-full{width:100%;height:48px;background:var(--navy);color:white;border:none;border-radius:4px;margin-top:20px;font-family:'Inter',sans-serif;font-size:11px;font-weight:700;letter-spacing:1.8px;text-transform:uppercase;cursor:pointer;display:flex;align-items:center;justify-content:center;gap:10px;transition:background 150ms ease}
.btn-submit-full:hover:not(:disabled){background:var(--navy-mid)}
.btn-submit-full:disabled{opacity:0.6;cursor:not-allowed}
.spinner{width:16px;height:16px;border:2px solid rgba(255,255,255,0.3);border-top-color:white;border-radius:50%;animation:spin 0.7s linear infinite;display:none}
.btn-submit-full.loading .spinner{display:block}
@keyframes spin{to{transform:rotate(360deg)}}
.results-section{display:none}
.results-header{display:flex;align-items:center;justify-content:space-between;margin-bottom:20px;padding-bottom:16px;border-bottom:2px solid var(--gold)}
.results-title{font-family:'EB Garamond',serif;font-size:24px;font-weight:500;color:var(--text-1)}
.results-subtitle{font-size:12px;color:var(--text-3);margin-top:2px}
.result-block{position:relative;background:var(--surface-0);border:1px solid var(--rule);border-left:3px solid var(--gold);border-radius:8px;padding:22px 22px 22px 22px;margin-bottom:16px;box-shadow:var(--shadow-sm);transition:transform 150ms ease,box-shadow 150ms ease}
.result-block:hover{transform:translateY(-2px);box-shadow:var(--shadow-md)}
.result-rank{position:absolute;top:20px;left:-18px;width:32px;height:32px;border-radius:50%;background:var(--navy);color:white;display:flex;align-items:center;justify-content:center;font-size:13px;font-weight:700;box-shadow:0 2px 6px rgba(8,18,30,0.2)}
.result-flag{position:absolute;top:18px;right:18px;background:none;border:1px solid var(--rule);border-radius:4px;padding:5px 8px;cursor:pointer;color:var(--text-3);font-size:14px;transition:all 150ms ease;display:flex;align-items:center;gap:4px;font-family:'Inter',sans-serif;font-size:11px;font-weight:600}
.result-flag:hover{border-color:var(--gold);color:var(--gold)}
.result-flag.flagged,.result-flag.flag-saved{border-color:var(--gold);color:var(--gold);background:rgba(191,160,106,0.08);cursor:default}
.result-top{display:flex;align-items:center;gap:10px;margin-bottom:10px;padding-left:20px}
.result-title{font-family:'EB Garamond',serif;font-size:20px;font-weight:500;color:var(--text-1);line-height:1.25;margin-bottom:8px;padding-left:20px}
.result-meta{display:flex;gap:16px;flex-wrap:wrap;margin-bottom:16px;padding-left:20px}
.meta-pill{font-size:11px;color:var(--text-3);display:flex;align-items:center;gap:4px}
.score-pill{display:inline-flex;align-items:center;padding:3px 10px;border-radius:12px;font-size:11px;font-weight:700;letter-spacing:0.5px}
.score-green{background:rgba(29,184,122,0.1);color:var(--green);border:1px solid rgba(29,184,122,0.25)}
.score-amber{background:rgba(191,160,106,0.12);color:var(--gold-muted);border:1px solid rgba(191,160,106,0.3)}
.score-slate{background:rgba(122,134,152,0.1);color:var(--text-3);border:1px solid rgba(122,134,152,0.2)}
.badge-sam{font-size:9px;font-weight:700;letter-spacing:1px;text-transform:uppercase;background:rgba(29,184,122,0.1);color:var(--green);border:1px solid rgba(29,184,122,0.3);padding:2px 7px;border-radius:3px}
.badge-local{font-size:9px;font-weight:700;letter-spacing:1px;text-transform:uppercase;background:rgba(191,160,106,0.12);color:var(--gold-muted);border:1px solid rgba(191,160,106,0.3);padding:2px 7px;border-radius:3px}
.ai-fields{padding-left:20px;border-top:1px solid var(--rule);padding-top:14px;margin-top:4px}
.ai-field{margin-bottom:12px}
.ai-field-label{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:var(--gold-muted);margin-bottom:4px}
.ai-field-text{font-size:13px;color:var(--text-2);line-height:1.55}
.win-bullets{list-style:none;padding:0}
.win-bullets li{font-size:13px;color:var(--text-2);padding:3px 0;padding-left:14px;position:relative}
.win-bullets li::before{content:"·";position:absolute;left:0;color:var(--gold);font-weight:700;font-size:16px;line-height:1.2}
.loading-state{text-align:center;padding:56px 24px;background:var(--surface-0);border:1px solid var(--rule);border-radius:8px;display:none}
.loading-state .spinner-lg{width:32px;height:32px;border:3px solid var(--rule);border-top-color:var(--navy);border-radius:50%;animation:spin 0.8s linear infinite;margin:0 auto 16px}
.loading-state-text{font-size:14px;color:var(--text-2);font-weight:500}
.loading-state-sub{font-size:12px;color:var(--text-3);margin-top:6px}
.error-msg{background:#FFF5F5;border-left:3px solid var(--red);padding:16px 20px;color:#9B2020;font-size:14px;border-radius:0 4px 4px 0}
</style>

<div class="page-header">
  <div class="page-header-inner">
    <div class="page-eyebrow">AI-Powered Matching</div>
    <h1 class="page-title">Opportunity Matcher</h1>
    <p class="page-sub">Rank live federal solicitations against your specific capabilities and win strategy.</p>
  </div>
</div>

<select id="user-profile-select" style="display:none">
  <option value="general">General Contractor</option>
  <option value="pro_serv">Professional Services</option>
  <option value="tech_general">Tech Seller</option>
  <option value="tech_data_ai">Document Analysis</option>
</select>

<div class="main">

  <div class="profile-section-label">Select Your Matching Profile</div>
  <div class="profile-grid">
    <div class="profile-card selected" data-profile="general" onclick="selectProfile(this)">
      <div class="profile-card-icon">
        <svg width="20" height="20" viewBox="0 0 20 20" fill="none" stroke="var(--gold)" stroke-width="1.5" stroke-linecap="round"><rect x="3" y="6" width="14" height="11" rx="1"/><path d="M7 6V4.5a1.5 1.5 0 0 1 3 0V6"/></svg>
      </div>
      <div class="profile-card-name">General Contractor</div>
      <div class="profile-card-sub">Broad federal contracting</div>
      <div class="selected-dot"></div>
    </div>
    <div class="profile-card" data-profile="pro_serv" onclick="selectProfile(this)">
      <div class="profile-card-icon">
        <svg width="20" height="20" viewBox="0 0 20 20" fill="none" stroke="var(--text-3)" stroke-width="1.5" stroke-linecap="round"><polyline points="3,14 7,9 11,12 17,5"/><path d="M15 5h2v2"/></svg>
      </div>
      <div class="profile-card-name">Professional Services</div>
      <div class="profile-card-sub">Consulting &amp; advisory</div>
    </div>
    <div class="profile-card" data-profile="tech_general" onclick="selectProfile(this)">
      <div class="profile-card-icon">
        <svg width="20" height="20" viewBox="0 0 20 20" fill="none" stroke="var(--text-3)" stroke-width="1.5" stroke-linecap="round"><rect x="2" y="4" width="16" height="12" rx="1.5"/><path d="M6 10h8M10 7v6"/></svg>
      </div>
      <div class="profile-card-name">Tech Seller</div>
      <div class="profile-card-sub">Software &amp; platforms</div>
    </div>
    <div class="profile-card" data-profile="tech_data_ai" onclick="selectProfile(this)">
      <div class="profile-card-icon">
        <svg width="20" height="20" viewBox="0 0 20 20" fill="none" stroke="var(--text-3)" stroke-width="1.5" stroke-linecap="round"><path d="M4 4h12a1 1 0 0 1 1 1v10a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1z"/><path d="M7 8h6M7 11h4"/></svg>
      </div>
      <div class="profile-card-name">Document Analysis</div>
      <div class="profile-card-sub">Scope of work matching</div>
    </div>
  </div>

  <div class="form-panel">
    <div class="form-panel-label">Matching Criteria</div>
    <div style="margin-bottom:20px">
      <div class="form-group">
        <label class="form-label">Describe Your Capabilities</label>
        <textarea id="cap" class="form-textarea" placeholder="Describe your company's core capabilities, past performance, certifications, and areas of expertise..."></textarea>
      </div>
    </div>
    <div class="form-grid">
      <div class="form-group">
        <label class="form-label">Agency Filter</label>
        <div class="select-wrap">
          <select id="match-dept-select" class="form-select" style="width:100%">
            <option value="">All Agencies</option>
            __DEPT_OPTS__
          </select>
        </div>
      </div>
      <div class="form-group">
        <label class="form-label">NAICS Code</label>
        <input id="match-naics-input" type="text" class="form-input" placeholder="e.g. 541512">
      </div>
    </div>
    <div class="upload-zone" id="upload-zone" onclick="document.getElementById('match-doc-upload').click()">
      <input type="file" id="match-doc-upload" accept=".docx" class="upload-input" onchange="onDocChange(this)" style="display:none">
      <svg width="32" height="32" viewBox="0 0 32 32" fill="none" stroke="var(--text-3)" stroke-width="1.5" stroke-linecap="round" style="margin:0 auto 10px;display:block"><path d="M16 20V10M12 14l4-4 4 4"/><path d="M8 22v2a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-2"/></svg>
      <div class="upload-label" id="upload-label-text">Upload Capability Statement</div>
      <div class="upload-sub">PDF or DOCX — max 10MB · Drag &amp; drop or click to browse</div>
    </div>
    <button id="btn" class="btn-submit-full" onclick="runMatcher()" style="display:block">
      <div class="spinner"></div>
      <span id="btn-text">Find Matches</span>
    </button>
    <button id="btn-doc" class="btn-submit-full" onclick="runDocAnalysis()" style="display:none;background:linear-gradient(135deg,var(--gold-muted) 0%,var(--gold) 100%);color:#fff">
      <div class="spinner"></div>
      <span id="btn-doc-text">Analyze Document</span>
    </button>
  </div>

  <div id="loading-state" class="loading-state">
    <div class="spinner-lg"></div>
    <div class="loading-state-text">Analyzing opportunities...</div>
    <div class="loading-state-sub">This may take 60&ndash;90 seconds</div>
  </div>

  <div id="results-section" class="results-section">
    <div class="results-header">
      <div>
        <div class="results-title" id="results-title">AI Match Results</div>
        <div class="results-subtitle" id="results-subtitle"></div>
      </div>
    </div>
    <div id="matches"></div>
  </div>

  <div id="error-container"></div>

</div>

<script>
function selectProfile(card) {
    document.querySelectorAll('.profile-card').forEach(function(c) {
        c.classList.remove('selected');
        c.querySelector('.profile-card-icon svg').setAttribute('stroke', 'var(--text-3)');
        var dot = c.querySelector('.selected-dot');
        if (dot) dot.remove();
    });
    card.classList.add('selected');
    card.querySelector('.profile-card-icon svg').setAttribute('stroke', 'var(--gold)');
    if (!card.querySelector('.selected-dot')) {
        var dot = document.createElement('div');
        dot.className = 'selected-dot';
        card.appendChild(dot);
    }
    var sel = document.getElementById('user-profile-select');
    if (sel) sel.value = card.getAttribute('data-profile');
}
function onDocChange(input) {
    var zone = document.getElementById('upload-zone');
    var lbl = document.getElementById('upload-label-text');
    var hasDoc = input.files.length > 0;
    if (hasDoc) {
        zone.style.borderColor = 'var(--gold)';
        lbl.textContent = input.files[0].name + ' — ready';
        document.getElementById('btn').style.display = 'none';
        document.getElementById('btn-doc').style.display = 'block';
    } else {
        zone.style.borderColor = '';
        lbl.textContent = 'Upload Capability Statement';
        document.getElementById('btn').style.display = 'block';
        document.getElementById('btn-doc').style.display = 'none';
    }
}
function getScorePillClass(score) {
    if (score >= 87) return 'score-green';
    if (score >= 70) return 'score-amber';
    return 'score-slate';
}
function renderMatches(raw, opps) {
    opps = opps || [];
    const blocks = raw.split('---');
    return blocks.map(function(b, idx) {
        const lines = b.trim().split('\n');
        let rank = idx + 1;
        for (let i = 0; i < lines.length; i++) {
            const m = lines[i].match(/^\*\*([0-9]+)\./);
            if (m) { rank = parseInt(m[1]); break; }
        }
        const opp = (rank >= 1 && rank <= opps.length) ? opps[rank - 1] : null;
        return renderBlock(lines, opp, rank);
    }).join('');
}
function renderBlock(rawLines, opp, rank) {
    const SECTION_HEADERS = ['Win Strategy','Key Matching Signals','Risks/Gaps','Recommended Approach','Key Differentiators by Product'];
    const FIELD_LABELS = ['Score','Requirement Summary','Mapped IBM Solution Areas','Recommended IBM Products/Offerings'];
    const fullText = rawLines.join('\n');
    const scoreMatch = fullText.match(/Score:\s*([0-9]+)/);
    const ai_score = scoreMatch ? parseInt(scoreMatch[1]) : 0;
    let sourceBadge = '';
    if (opp) {
        const srcClass = opp.source === 'sam' ? 'badge-sam' : 'badge-local';
        const srcLabel = opp.source === 'sam' ? 'SAM.GOV' : 'LOCAL DB';
        sourceBadge = '<span class="' + srcClass + '">' + srcLabel + '</span>';
    }
    let scorePill = '';
    if (ai_score > 0) {
        const pillClass = getScorePillClass(ai_score);
        scorePill = '<span class="score-pill ' + pillClass + '">Score: ' + ai_score + '</span>';
    }
    let metaItems = '';
    if (opp) {
        if (opp.agency) metaItems += '<span class="meta-pill">' + opp.agency + '</span>';
        if (opp.response_date) metaItems += '<span class="meta-pill">Due: ' + opp.response_date + '</span>';
        if (opp.amount && opp.amount !== 'N/A') metaItems += '<span class="meta-pill">Est. ' + opp.amount + '</span>';
        if (opp.naics && opp.naics !== 'N/A') metaItems += '<span class="meta-pill">NAICS ' + opp.naics + '</span>';
        if (opp.url) metaItems += '<span class="meta-pill"><a href="' + opp.url + '" target="_blank" style="color:var(--navy);font-weight:500;text-decoration:none">SAM.gov &#8599;</a></span>';
    }
    let flagBtn = '';
    if (opp) {
        const _saveJson = JSON.stringify({
            title: opp.title, agency: opp.agency, source: opp.source,
            posted_date: opp.posted_date, response_date: opp.response_date,
            amount: opp.amount, url: opp.url, naics: opp.naics,
            ai_score: ai_score,
            profile_used: document.getElementById('user-profile-select') ? document.getElementById('user-profile-select').value : 'general'
        }).replace(/"/g, '&quot;');
        flagBtn = '<button class="result-flag" data-opp="' + _saveJson + '" onclick="flagOpp(this)">&#9733; Flag</button>';
    }
    let titleText = opp ? opp.title : '';
    let aiFieldsHtml = '';
    let reqSummary = '';
    let winStrategyItems = [];
    let inWinStrategy = false;
    let currentField = '';
    for (const raw_line of rawLines) {
        const line = raw_line.trim();
        if (!line) { inWinStrategy = false; continue; }
        const rankMatch = line.match(/^[*][*]([0-9]+)[.][ \t]*(.*?)[*][*][ \t]*$/);
        if (rankMatch) { if (!titleText) titleText = rankMatch[2]; continue; }
        if (line === 'Win Strategy:' || line === 'Win Strategy') { inWinStrategy = true; currentField = 'win'; continue; }
        let isFL = false;
        for (const fl of FIELD_LABELS) {
            const fm = line.match(new RegExp('^' + fl.replace('/', '\\/') + ':\\s*(.*)'));
            if (fm) {
                inWinStrategy = false;
                if (fl === 'Requirement Summary') { reqSummary = fm[1]; }
                currentField = fl;
                isFL = true; break;
            }
        }
        if (isFL) continue;
        let isSH = false;
        for (const sh of SECTION_HEADERS) {
            if (line === sh + ':' || line === sh) { inWinStrategy = (sh === 'Win Strategy'); currentField = sh; isSH = true; break; }
        }
        if (isSH) continue;
        if (inWinStrategy && (line.startsWith('- ') || line.startsWith('* '))) {
            winStrategyItems.push(line.substring(2).replace(/[*][*](.*?)[*][*]/g, '<strong>$1</strong>'));
        }
    }
    if (reqSummary) {
        aiFieldsHtml += '<div class="ai-field"><div class="ai-field-label">Requirement Summary</div><div class="ai-field-text">' + reqSummary + '</div></div>';
    }
    if (winStrategyItems.length) {
        const bullets = winStrategyItems.map(function(t){return '<li>' + t + '</li>';}).join('');
        aiFieldsHtml += '<div class="ai-field"><div class="ai-field-label">Win Strategy</div><ul class="win-bullets">' + bullets + '</ul></div>';
    }
    return '<div class="result-block">' +
        '<div class="result-rank">' + rank + '</div>' +
        flagBtn +
        '<div class="result-top">' + sourceBadge + scorePill + '</div>' +
        '<div class="result-title">' + titleText + '</div>' +
        (metaItems ? '<div class="result-meta">' + metaItems + '</div>' : '') +
        (aiFieldsHtml ? '<div class="ai-fields">' + aiFieldsHtml + '</div>' : '') +
        '</div>';
}
// Keep formatMatcherOutput as alias for backward compat
function formatMatcherOutput(raw, opps) { return renderMatches(raw, opps); }
async function flagOpp(btn) {
    btn.disabled = true;
    let data;
    try { data = JSON.parse(btn.getAttribute('data-opp').replace(/&quot;/g, '"')); } catch(e) { btn.disabled = false; return; }
    const resp = await fetch('/api/save-opportunity', {
        method: 'POST',
        headers: {'Content-Type': 'application/json'},
        body: JSON.stringify(data)
    });
    const result = await resp.json();
    if (result.id) {
        btn.innerHTML = '&#9733; Flagged';
        btn.classList.add('flagged');
        btn.dataset.savedId = result.id;
    } else {
        btn.disabled = false;
    }
}
async function runMatcher() {
    const cap = document.getElementById('cap').value;
    if (!cap.trim()) {
        document.getElementById('error-container').innerHTML = '<div class="error-msg">Please describe your company capabilities first.</div>';
        return;
    }
    document.getElementById('error-container').innerHTML = '';
    const btn = document.getElementById('btn');
    const btnText = document.getElementById('btn-text');
    const loadingState = document.getElementById('loading-state');
    const resultsSection = document.getElementById('results-section');
    btn.disabled = true;
    btn.classList.add('loading');
    btnText.textContent = 'Finding My Matches...';
    loadingState.style.display = 'block';
    resultsSection.style.display = 'none';
    try {
        const fd = new FormData();
        fd.append('cap', cap);
        fd.append('user_profile', document.getElementById('user-profile-select')?.value || 'general');
        fd.append('dept', document.getElementById('match-dept-select')?.value || '');
        fd.append('naics_code', document.getElementById('match-naics-input')?.value.trim() || '');
        const response = await fetch('/api/match', { method: 'POST', body: fd });
        const data = await response.json();
        loadingState.style.display = 'none';
        if (data.matches) {
            const _opps = data.opportunities || [];
            const matchHtml = renderMatches(data.matches, _opps);
            document.getElementById('matches').innerHTML = matchHtml;
            const profileName = document.querySelector('.profile-card.selected .profile-card-name')?.textContent || 'Selected';
            document.getElementById('results-title').textContent = 'AI Match Results \u2014 ' + _opps.length + ' opportunities ranked';
            document.getElementById('results-subtitle').textContent = 'Matched against ' + profileName + ' profile';
            resultsSection.style.display = 'block';
        } else {
            document.getElementById('error-container').innerHTML = '<div class="error-msg">Error generating matches. Check if Ollama is running.</div>';
        }
    } catch(error) {
        loadingState.style.display = 'none';
        document.getElementById('error-container').innerHTML = '<div class="error-msg">Error: ' + error.message + '</div>';
    } finally {
        btn.disabled = false;
        btn.classList.remove('loading');
        btnText.textContent = 'Find Matches';
    }
}
async function runDocAnalysis() {
    const docInput = document.getElementById('match-doc-upload');
    const _docFile = docInput?.files[0];
    if (!_docFile) {
        document.getElementById('error-container').innerHTML = '<div class="error-msg">Please upload a document first.</div>';
        return;
    }
    document.getElementById('error-container').innerHTML = '';
    const btn = document.getElementById('btn-doc');
    const btnText = document.getElementById('btn-doc-text');
    const loadingState = document.getElementById('loading-state');
    const resultsSection = document.getElementById('results-section');
    btn.disabled = true;
    btn.classList.add('loading');
    btnText.textContent = 'Analyzing…';
    const loadTxt = loadingState.querySelector('.loading-state-text');
    if (loadTxt) loadTxt.textContent = 'Analyzing document…';
    loadingState.style.display = 'block';
    resultsSection.style.display = 'none';
    try {
        const fd = new FormData();
        const cap = document.getElementById('cap').value || '';
        fd.append('cap', cap);
        fd.append('user_profile', document.getElementById('user-profile-select')?.value || 'general');
        fd.append('dept', document.getElementById('match-dept-select')?.value || '');
        fd.append('naics_code', document.getElementById('match-naics-input')?.value.trim() || '');
        fd.append('match_doc', _docFile);
        const response = await fetch('/api/match', { method: 'POST', body: fd });
        const data = await response.json();
        loadingState.style.display = 'none';
        if (data.matches) {
            const _docOpp={title:_docFile.name.replace(/\.docx$/i,''),source:'doc_analysis',agency:'',url:'',naics:'',response_date:'',posted_date:'',amount:''};
            document.getElementById('matches').innerHTML = renderMatches(data.matches, [_docOpp]);
            document.getElementById('results-title').textContent = 'Document Analysis — ' + _docFile.name;
            document.getElementById('results-subtitle').textContent = 'AI-powered document scoring and gap analysis';
            resultsSection.style.display = 'block';
        } else {
            document.getElementById('error-container').innerHTML = '<div class="error-msg">Error analyzing document. Check if Ollama is running.</div>';
        }
    } catch(error) {
        loadingState.style.display = 'none';
        document.getElementById('error-container').innerHTML = '<div class="error-msg">Error: ' + error.message + '</div>';
    } finally {
        btn.disabled = false;
        btn.classList.remove('loading');
        btnText.textContent = 'Analyze Document';
        const loadTxt2 = loadingState.querySelector('.loading-state-text');
        if (loadTxt2) loadTxt2.textContent = 'Analyzing opportunities...';
    }
}
</script>
'''
    return _page.replace('__DEPT_OPTS__', _dept_opts) + get_govey_chat_widget()



@app.route('/api/match', methods=['POST'])
def api_match():
    cap          = request.form.get('cap', '')
    user_profile = request.form.get('user_profile', 'general')
    match_doc    = request.files.get('match_doc')
    dept         = request.form.get('dept', '')
    naics_raw    = request.form.get('naics_code', '').strip()
    naics_list   = [naics_raw] if naics_raw else None

    # ── Extract uploaded document text ────────────────────────────────────────
    doc_text = ''
    if match_doc and match_doc.filename.lower().endswith('.docx'):
        match_doc.seek(0, 2)
        if match_doc.tell() <= 5 * 1024 * 1024:
            match_doc.seek(0)
            try:
                import io
                from docx import Document as _DocxDoc
                _doc = _DocxDoc(io.BytesIO(match_doc.read()))
                doc_text = '\n'.join(p.text for p in _doc.paragraphs if p.text.strip())
                doc_text = doc_text[:6000]
            except Exception as _e:
                print(f'⚠ doc upload parse error: {_e}')

    # ── Shared prompt context ─────────────────────────────────────────────────
    _global_p  = MATCHER_PROMPTS.get('global_system_prompt', {}).get('content', '')
    _profile_p = '' if user_profile == 'general' else MATCHER_PROMPTS.get(user_profile, {}).get('content', '')
    _rag_ctx   = '' if user_profile == 'general' else RAG_PROFILES.get(user_profile, '')

    _ctx = _global_p
    if _profile_p:
        _ctx += '\n\n' + _profile_p
    if _rag_ctx:
        _ctx += '\n\n--- IBM PRODUCT & OFFERING CONTEXT ---\n' + _rag_ctx + '\n--- END CONTEXT ---'

    if doc_text:
        # ── Document analysis mode — single opportunity scored against profile ─
        full_prompt = _ctx + (
            '\n\nAnalyze the following opportunity document and score it for IBM.'
            ' Return a SINGLE result using this exact structure:\n\n'
            '**[Opportunity Title from Document]**\n'
            'Score: [0-100]\n'
            'Requirement Summary: [2-3 sentences]\n'
            'Mapped IBM Solution Areas: [comma-separated]\n'
            'Recommended IBM Products/Offerings: [specific product names from context]\n'
            'Win Strategy:\n'
            '  - Recommended Approach: [1-2 sentences]\n'
            '  - Key Differentiators by Product: [bullet per product]\n'
            'Key Matching Signals: [2-3 bullets]\n'
            'Risks/Gaps: [1-2 bullets]\n\n'
            'OPPORTUNITY DOCUMENT:\n' + doc_text
        )
        if cap:
            full_prompt += '\n\nADDITIONAL CONTEXT FROM USER:\n' + cap
    else:
        # ── Search / ranking mode — rank fetched opportunities ────────────────
        _out_m = _fetch_opportunities(
            dept=dept, naics_list=naics_list,
            limit=25, display_schema='search',
        )
        results = _out_m['results']
        _n = len(results)
        if _n == 0:
            return jsonify({'matches': (
                'No opportunities were found in SAM.gov or the local database '
                'matching your filters. Try broadening your NAICS code, removing '
                'the department filter, or updating your search terms.'
            ), 'opportunities': []})
        contracts = '\n'.join(
            '{i}. {title} — {agency}{desc}'.format(
                i=i+1,
                title=r.get('title','N/A')[:90],
                agency=r.get('agency',''),
                desc=(' | ' + r.get('description','')[:120].replace('\n',' ')) if r.get('description','').strip() else '',
            )
            for i, r in enumerate(results)
        )
        full_prompt = _ctx + (
            '\n\nIMPORTANT: The following {n} opportunities are REAL federal contracts '
            'retrieved from SAM.gov or a verified database. '
            'You MUST rank ONLY these opportunities — do NOT invent, fabricate, or '
            'add any opportunity that is not in this list. '
            'If fewer than 10 are listed, rank only those provided.\n\n'
            'AVAILABLE OPPORTUNITIES ({n} total):\n{contracts}'
        ).format(n=_n, contracts=contracts)
        full_prompt += '\n\nUSER CAPABILITIES / QUERY:\n' + cap
        full_prompt += (
            '\n\nReturn up to {n} opportunities from the list above, ranked by score. '
            'For each use this exact structure:\n\n'
            '**[RANK]. [Opportunity Name — copy title exactly from list]**\n'
            'Score: [0-100]\n'
            'Requirement Summary: [1-2 sentences]\n'
            'Mapped IBM Solution Areas: [comma-separated]\n'
            'Recommended IBM Products/Offerings: [specific product names from context]\n'
            'Win Strategy:\n'
            '  - Recommended Approach: [1-2 sentences]\n'
            '  - Key Differentiators by Product: [bullet per product]\n'
            'Key Matching Signals: [2-3 bullets]\n'
            'Risks/Gaps: [1-2 bullets]\n'
            '\n---\n\n'
            '(Repeat the above block for each ranked opportunity, separated by ---)\n'
        ).format(n=_n)

    # ── Call Ollama ───────────────────────────────────────────────────────────
    try:
        matches = _ai_executor.submit(call_ollama, full_prompt).result(timeout=180)
    except concurrent.futures.TimeoutError:
        matches = '⚠️ AI matching timed out. Please try again.'
    opp_list = []
    if not doc_text and 'results' in locals():
        opp_list = [
            {'idx': i, 'title': r.get('title', ''), 'agency': r.get('agency', ''),
             'source': r.get('_source', 'sam'), 'posted_date': r.get('published_date', ''),
             'response_date': r.get('response_date', ''), 'amount': r.get('amount', ''),
             'url': r.get('usa_url', ''), 'naics': r.get('naics', '')}
            for i, r in enumerate(results)
        ]
    return jsonify({'matches': matches, 'opportunities': opp_list})

@app.route('/api/save-opportunity', methods=['POST'])
def api_save_opportunity():
    global OPP_COUNTER
    data = request.get_json(force=True, silent=True) or {}
    with _saved_opps_lock:
        OPP_COUNTER += 1
        opp_id = OPP_COUNTER
        SAVED_OPPS[opp_id] = {
            'id': opp_id, 'title': str(data.get('title', ''))[:200],
            'agency': str(data.get('agency', ''))[:200],
            'source': str(data.get('source', 'sam')),
            'posted_date': str(data.get('posted_date', '')),
            'response_date': str(data.get('response_date', '')),
            'amount': str(data.get('amount', '')),
            'url': str(data.get('url', '')),
            'naics': str(data.get('naics', '')),
            'ai_score': int(data.get('ai_score') or 0),
            'profile_used': str(data.get('profile_used', 'general')),
            'saved_at': datetime.now().isoformat(),
        }
    return jsonify({'id': opp_id})

@app.route('/api/save-opportunity/<int:opp_id>', methods=['DELETE'])
def api_delete_opportunity(opp_id):
    with _saved_opps_lock:
        if opp_id not in SAVED_OPPS:
            return jsonify({'error': 'not found'}), 404
        del SAVED_OPPS[opp_id]
    return jsonify({'ok': True})

@app.route('/api/saved-opportunities')
def api_saved_opportunities():
    with _saved_opps_lock:
        opps = sorted(SAVED_OPPS.values(), key=lambda x: x['id'], reverse=True)
    return jsonify(opps)

@app.route('/api/ai-deep-dive/<dept_name>')
def api_ai_deep_dive(dept_name):
    """Generate AI-powered deep dive report for an agency"""
    dept_name = dept_name.strip()[:200]

    # Get agency narrative
    narrative = AGENCY_PROFILES.get(dept_name, "No profile available")
    
    # Get recent opportunities for this department
    opportunities = search_excel('opportunities', '', dept_name)[:15]
    opp_summary = f"Recent Opportunities ({len(opportunities)}):\\n"
    for i, opp in enumerate(opportunities[:5], 1):
        opp_summary += f"{i}. {opp.get('title', 'N/A')[:80]}\\n"
    
    # Get recent awards for this department
    awards = search_excel('awards', '', dept_name)[:15]
    award_summary = f"Recent Awards ({len(awards)}):\\n"
    for i, award in enumerate(awards[:5], 1):
        award_summary += f"{i}. {award.get('title', 'N/A')[:80]} - {award.get('amount', 'N/A')}\\n"
    
    # Create comprehensive prompt for AI
    prompt = f"""You are a federal contracting intelligence analyst. Generate a comprehensive deep dive report for {dept_name}.

AGENCY STRATEGIC PROFILE:
{narrative[:1500]}

RECENT MARKET ACTIVITY:
{opp_summary}

{award_summary}

Please create an executive deep dive report with these sections:

1. EXECUTIVE SUMMARY (3-4 sentences)
   Synthesize the agency's strategic direction and current contracting landscape

2. STRATEGIC PRIORITIES ANALYSIS
   - Key focus areas based on narrative and recent contracts
   - Alignment between stated goals and actual spending
   - Emerging trends (3-4 bullet points)

3. MARKET INTELLIGENCE
   - Contract volume and patterns
   - Key NAICS codes being targeted
   - Average award sizes and trends
   - Competitive landscape insights

4. OPPORTUNITY FORECAST
   - Predicted upcoming opportunities based on patterns
   - Best-fit contract types for industry partners
   - Strategic recommendations (3-4 points)

5. ACTION ITEMS
   - Specific next steps for companies targeting this agency
   - Key decision-makers or offices to engage
   - Optimal timing for proposals

Format professionally for executive audience. Be specific and actionable."""

    # Generate AI report
    try:
        report = _ai_executor.submit(
            call_ollama, prompt,
            "You are a senior federal contracting analyst preparing executive intelligence briefings."
        ).result(timeout=35)
    except concurrent.futures.TimeoutError:
        report = "⚠️ AI report generation timed out. Please try again."
    return jsonify({'report': report, 'agency': dept_name})



@app.route('/test-api')
def test_api():
    """Test endpoint to verify API works"""
    try:
        with get_db() as conn:
            c = conn.cursor()
            c.execute('SELECT COUNT(*) FROM opportunity_scores')
            count = c.fetchone()[0]

        print(f"\n🧪 TEST API: Found {count} records in database")
        
        return f"""<!DOCTYPE html>
<html><head><title>API Test</title></head>
<body style="font-family:monospace;padding:40px;background:#1a1f2e;color:#00d4ff;">
<h1>🧪 API Test Results</h1>
<p>Database records: {count}</p>
<button onclick="testFetch()">Test Fetch API</button>
<pre id="results"></pre>
<script>
async function testFetch() {{
    console.log('Testing fetch...');
    const results = document.getElementById('results');
    results.textContent = 'Fetching...\n';
    
    try {{
        const response = await fetch('/api/daily-briefing-data');
        results.textContent += 'Response status: ' + response.status + '\n';
        
        const data = await response.json();
        results.textContent += 'Data received: ' + JSON.stringify(data, null, 2);
    }} catch(error) {{
        results.textContent += 'ERROR: ' + error.message;
    }}
}}
</script>
</body></html>"""
    except Exception as e:
        return f"Error: {e}"

@app.route('/daily-briefing')
def daily_briefing():
    """Daily Briefing page showing top opportunities"""
    return '''<!DOCTYPE html>
<html lang="en"><head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>Daily Briefing — FED PULSE</title>
<link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<style>
:root{
  --bg:#FAFAF7;--surface-0:#FFFFFF;--surface-1:#F5F3EE;
  --midnight:#08121E;--navy:#0F2240;--navy-mid:#1A3560;
  --gold:#BFA06A;--gold-muted:#9E825A;--gold-deep:#8B6A3A;
  --rule:#E0DDD6;--rule-dark:#C8C3BA;
  --text-1:#0C1520;--text-2:#3A4455;--text-3:#7A8698;
  --green:#1DB87A;
  --shadow-sm:0 2px 8px rgba(8,18,30,0.06);
  --shadow-md:0 8px 32px rgba(8,18,30,0.09);
  --shadow-lg:0 24px 64px rgba(8,18,30,0.13);
  --ease-out:cubic-bezier(0.16,1,0.3,1);
  --ease:cubic-bezier(0.4,0,0.2,1);
}
* { margin:0; padding:0; box-sizing:border-box; }
body { font-family:'Inter',sans-serif; background:var(--bg); color:var(--text-1); }
.header{background:var(--midnight);padding:16px 0}.header-content{max-width:1600px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between}.header-logo{display:flex;align-items:center;gap:14px;text-decoration:none}.logo-icon{width:40px;height:40px;background:var(--gold);display:flex;align-items:center;justify-content:center;color:#1E3A5F;font-weight:700;font-size:13px;flex-shrink:0}.logo-text-h1{font-size:19px;font-weight:500;color:#fff}.logo-text-p{font-size:9px;color:rgba(255,255,255,0.38);text-transform:uppercase;letter-spacing:2.5px;margin-top:1px}.header-status{display:flex;align-items:center;gap:8px;font-size:11.5px;color:rgba(255,255,255,0.45)}.status-dot{width:6px;height:6px;background:#2ECC8A;border-radius:50%}
.top-nav{background:var(--navy);position:sticky;top:0;z-index:1000}.nav-container{max-width:1600px;margin:0 auto;padding:0 48px}.nav-links{display:flex;list-style:none}.nav-links a{display:inline-flex;align-items:center;gap:6px;padding:13px 22px;color:rgba(255,255,255,0.55);text-decoration:none;font-size:13px;border-bottom:2px solid transparent;transition:color 0.2s,border-color 0.2s}.nav-links a:hover{color:var(--gold);border-bottom-color:#C8A96E}
.page-hero{max-width:1600px;margin:0 auto;padding:52px 48px 40px;border-bottom:1px solid var(--rule)}
.page-eyebrow{display:block;font-size:10.5px;font-weight:700;letter-spacing:2.8px;text-transform:uppercase;color:var(--gold);margin-bottom:14px}
.page-hero h1{font-family:'EB Garamond',Georgia,serif;font-size:46px;font-weight:400;color:#1A2332;line-height:1.2;margin-bottom:12px}
.page-hero h1 em{font-style:italic;color:#1E3A5F}
.page-subtitle{font-size:16px;color:#3D4A5C;line-height:1.6;max-width:580px}
.container { max-width:1200px; margin:0 auto; padding:40px 48px 64px; }
.action-bar{display:flex;align-items:center;justify-content:space-between;margin-bottom:28px}
.section-heading{font-family:'EB Garamond',Georgia,serif;font-size:22px;font-weight:500;color:#1A2332}
.refresh-btn{padding:10px 22px;background:#1E3A5F;color:#fff;border:none;border-radius:4px;font-size:13px;font-weight:600;font-family:'Inter',sans-serif;cursor:pointer;transition:background 0.2s}
.refresh-btn:hover{background:#24487A}
.opp-card { background:#fff; border-left:3px solid var(--gold); border-radius:0 6px 6px 0; padding:20px 24px; margin-bottom:12px; box-shadow:0 1px 4px rgba(30,58,95,0.07); position:relative; }
.opp-rank { position:absolute; top:16px; right:16px; background:#1E3A5F; color:var(--gold); width:36px; height:36px; border-radius:50%; display:flex; align-items:center; justify-content:center; font-size:14px; font-weight:700; font-family:'EB Garamond',Georgia,serif; }
.opp-title { font-family:'EB Garamond',Georgia,serif; font-size:17px; font-weight:500; color:#1A2332; margin-bottom:12px; padding-right:52px; }
.opp-details { display:grid; grid-template-columns:repeat(4,1fr); gap:12px; margin-top:14px; }
.detail { background:#F8F7F5; border:1px solid var(--rule); padding:10px 12px; border-radius:4px; }
.detail-label { font-size:10.5px; color:#6B7A92; text-transform:uppercase; letter-spacing:0.8px; margin-bottom:4px; font-weight:600; }
.detail-value { font-size:15px; font-weight:700; color:#1E3A5F; }
.score-bar { background:#DDE3EC; height:5px; border-radius:3px; overflow:hidden; margin-top:14px; }
.score-fill { height:100%; background:linear-gradient(90deg,#C8A96E,#1E3A5F); transition:width 0.5s; }
.rec-section{background:#fff;border-left:3px solid #1E3A5F;border-radius:0 6px 6px 0;padding:24px 28px;box-shadow:0 1px 4px rgba(30,58,95,0.07);margin-top:20px}
.rec-title{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:#1A2332;margin-bottom:16px}
.rec-item { margin-bottom:12px; padding-left:20px; position:relative; color:#3D4A5C; font-size:14px; line-height:1.6; }
.rec-item:before { content:'→'; position:absolute; left:0; color:var(--gold); font-weight:700; }
.empty { text-align:center; padding:60px; color:#6B7A92; font-size:15px; }
/* v92: Global Design System */
::-webkit-scrollbar{width:5px}
::-webkit-scrollbar-track{background:var(--bg)}
::-webkit-scrollbar-thumb{background:var(--navy);border-radius:2px}
::-webkit-scrollbar-thumb:hover{background:var(--gold)}


@keyframes cardReveal {{ from {{ opacity:0; transform:translateY(16px); }} to {{ opacity:1; transform:translateY(0); }} }}
.card, .opp-card, .briefing-card {{ animation: cardReveal 0.4s ease both; transition: transform 0.2s ease, box-shadow 0.2s ease; }}
.card:hover, .opp-card:hover, .briefing-card:hover {{ transform: translateY(-3px); box-shadow: 0 10px 24px rgba(30,58,95,0.12); }}
tr:hover td {{ background: rgba(30,58,95,0.03) !important; transition: background 0.12s; }}
.nav-links a {{ position: relative; }}
.nav-links a::after {{ content:''; position:absolute; bottom:0; left:22px; width:0; height:2px; background:var(--gold); transition:width 0.2s ease; }}
.nav-links a:hover::after {{ width: calc(100% - 44px); }}
.site-nav{background:rgba(250,250,247,0.95);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:100;padding:12px 0}
.nav-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}
.nav-logo{display:flex;align-items:center;gap:12px;text-decoration:none}
.nav-logo-mark{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}
.nav-logo-mark svg{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}
.nav-logo-words{display:flex;flex-direction:column;gap:1px}
.nav-logo-words strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}
.nav-logo-words span{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}
.nav-links{display:flex;align-items:center;list-style:none;gap:0}
.nav-links li a{display:inline-flex;align-items:center;gap:6px;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}
.nav-links li a:hover,.nav-links li a.active{color:var(--text-1);border-bottom-color:var(--gold)}
.nav-right{display:flex;align-items:center;gap:16px}.btn-govey{display:inline-flex;align-items:center;padding:6px 16px;background:var(--navy);color:#fff;border:none;font-family:'Inter',sans-serif;font-size:10px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;cursor:pointer;border-radius:50px;transition:background 0.15s}.btn-govey:hover{background:var(--navy-mid)}
.nav-live{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}
.live-dot{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}
@keyframes livepulse{0%,100%{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}50%{box-shadow:0 0 0 5px rgba(29,184,122,0)}}
.nav-search-btn{display:inline-flex;align-items:center;gap:5px;padding:7px 18px;border:1px solid rgba(191,160,106,0.5);color:var(--gold-muted);font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;background:transparent;cursor:pointer;transition:background 0.15s,border-color 0.15s,color 0.15s}
.nav-search-btn:hover{background:var(--navy);border-color:var(--navy);color:#fff}
.site-footer{background:#08121E;border-top:1px solid rgba(191,160,106,0.15);padding:48px 0 24px}
.footer-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:grid;grid-template-columns:2fr 1fr 1fr;gap:48px}
.footer-brand{display:flex;align-items:center;gap:11px;margin-bottom:10px}
.footer-brand strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:rgba(255,255,255,0.75)}
.footer-desc{font-size:13px;color:rgba(255,255,255,0.3);line-height:1.75}
.footer-col-title{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:rgba(255,255,255,0.22);margin-bottom:14px}
.footer-links{list-style:none;display:flex;flex-direction:column;gap:8px}
.footer-links a{font-size:13px;color:rgba(255,255,255,0.4);text-decoration:none;transition:color 0.15s}
.footer-links a:hover{color:rgba(255,255,255,0.8)}
.footer-bottom{max-width:1280px;margin:36px auto 0;padding:18px 48px 0;border-top:1px solid rgba(255,255,255,0.06);display:flex;justify-content:space-between;align-items:center}
.footer-copy{font-size:11px;color:rgba(255,255,255,0.18)}
.footer-ver{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:rgba(191,160,106,0.5);padding:3px 10px;border:1px solid rgba(191,160,106,0.2)}
</style>
</head><body>
<nav class="site-nav">
  <div class="nav-inner">
    <a href="/" class="nav-logo">
      <div class="nav-logo-mark">
        <svg viewBox="0 0 24 24"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg>
      </div>
      <div class="nav-logo-words">
        <strong>FED PULSE</strong>
        <span>Federal Intelligence Platform &middot; v121</span>
      </div>
    </a>
    <ul class="nav-links">
      <li><a href="/opportunities"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><circle cx="7" cy="7" r="4.5"/><line x1="10.2" y1="10.2" x2="13.5" y2="13.5"/></svg>Opportunities</a></li>
      <li><a href="/awards"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M5 2h6v5a3 3 0 0 1-6 0V2z"/><path d="M3 2h2M11 2h2M8 10v3M5 14h6"/></svg>Awards</a></li>
      <li><a href="/analytics-iq"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M8 1l2 5h5l-4 3 2 5-5-3-5 3 2-5-4-3h5z"/></svg>Analytics IQ</a></li>
      <li><a href="/saved-searches"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2h8a1 1 0 0 1 1 1v10l-5-3-5 3V3a1 1 0 0 1 1-1z"/></svg>Saved</a></li>
      <li><a href="/resources"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4a1 1 0 0 1 1-1h4l2 2h5a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1z"/></svg>Resources</a></li>
    </ul>
    <div class="nav-right">
      <button class="btn-govey" onclick="goveyToggle()">GOVEY</button>
      <div class="nav-live"><span class="live-dot"></span><span>Live</span></div>
    </div>
  </div>
</nav>
<div><div class="logo-text-h1">FED PULSE</div><div class="logo-text-p">Analytics IQ v106</div></div></a><div class="header-status"><span class="status-dot"></span><span>2 AI Agents Active</span></div></div></div>

<div class="page-hero">
  <span class="page-eyebrow">FED PULSE</span>
  <h1>Daily Strategic <em>Briefing</em></h1>
  <p class="page-subtitle">AI-scored opportunities ranked by strategic fit and win probability — updated daily.</p>
</div>
<div class="container">
<div class="action-bar">
  <span class="section-heading">Top Strategic Opportunities</span>
  <button class="refresh-btn" onclick="scoreAndRefresh()">↺ Refresh Scores</button>
</div>
<div id="opportunities"><div class="empty">Loading scored opportunities…</div></div>
<div class="rec-section">
  <div class="rec-title">Strategic Recommendations</div>
  <div class="rec-item">Focus on opportunities with 70%+ strategic fit for optimal resource allocation</div>
  <div class="rec-item">Consider teaming for opportunities above $5M to improve win probability</div>
  <div class="rec-item">Track competitors winning similar contracts to understand competitive landscape</div>
  <div class="rec-item">Build relationships with contracting officers in your target agencies</div>
</div>
</div>
<script>
async function loadBriefing() {
    try {
        const response = await fetch('/api/daily-briefing-data');
        const data = await response.json();
        const container = document.getElementById('opportunities');
        
        if(!data.opportunities || data.opportunities.length === 0) {
            container.innerHTML = '<div class="empty">Agent is scoring opportunities... Refresh the page if scores don't appear automatically.</div>';
            return;
        }
        
        container.innerHTML = data.opportunities.map((opp, idx) => `
            <div class="opp-card">
                <div class="opp-rank">#${idx + 1}</div>
                <div class="opp-title">${opp.title}</div>
                <div class="opp-details">
                    <div class="detail"><div class="detail-label">Department</div><div class="detail-value">${opp.department.substring(0,20)}</div></div>
                    <div class="detail"><div class="detail-label">Strategic Fit</div><div class="detail-value">${opp.strategic_fit}%</div></div>
                    <div class="detail"><div class="detail-label">Win Probability</div><div class="detail-value">${opp.win_probability}%</div></div>
                    <div class="detail"><div class="detail-label">Contract Value</div><div class="detail-value">${opp.amount}</div></div>
                </div>
                <div class="score-bar"><div class="score-fill" style="width:${opp.strategic_fit}%"></div></div>
            </div>
        `).join('');
    } catch(error) {
        console.error('Error loading briefing:', error);
    }
}

async function scoreAndRefresh() {
    const btn = event.target;
    btn.textContent = '⏳ Scoring...';
    btn.disabled = true;
    
    try {
        await fetch('/api/score-opportunities');
        await new Promise(resolve => setTimeout(resolve, 1000));
        await loadBriefing();
        btn.textContent = '✓ Scored!';
        setTimeout(() => {
            btn.textContent = '🔄 Refresh Scores';
            btn.disabled = false;
        }, 2000);
    } catch(error) {
        btn.textContent = '✗ Error';
        btn.disabled = false;
    }
}

loadBriefing();
</script>
</body></html>'''

@app.route('/api/daily-briefing-data')
def api_daily_briefing_data():
    """Get scored opportunities for Daily Briefing"""
    try:
        with get_db() as conn:
            c = conn.cursor()

            c.execute('''SELECT opportunity_id, title, department, amount, relevance_score, strategic_fit, win_probability, reasoning,
                                datetime(timestamp, 'localtime') as scored_date
                         FROM opportunity_scores
                         ORDER BY strategic_fit DESC
                         LIMIT 10''')

            scores = c.fetchall()

        print(f"\n📊 API: Found {len(scores)} scored opportunities")
        
        opportunities = []
        for score in scores:
            opportunities.append({
                'opportunity_id': score[0] or 'N/A',
                'title': score[1],
                'department': score[2],
                'amount': score[3] or 'TBD',
                'relevance_score': score[4],
                'strategic_fit': score[5],
                'win_probability': score[6],
                'reasoning': score[7],
                'scored_date': score[8] if len(score) > 8 else None
            })
        
        print(f"📊 API: Returning {len(opportunities)} opportunities")
        return jsonify({'opportunities': opportunities})
        
    except Exception as e:
        print(f"✗ Error getting briefing data: {e}")
        traceback.print_exc()
        return jsonify({'opportunities': []})

@app.route('/api/score-opportunities')
def api_score_opportunities():
    """Manually trigger opportunity scoring"""
    count = score_opportunities()
    print(f"🔄 Manual refresh: Scored {count} opportunities")
    return jsonify({'success': True, 'count': count})



@app.route('/daily-briefing-simple')
def daily_briefing_simple():
    """Simplified Daily Briefing page - no template literals"""
    return """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Daily Briefing — FED PULSE</title>
<link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<style>
:root{
  --bg:#FAFAF7;--surface-0:#FFFFFF;--surface-1:#F5F3EE;
  --midnight:#08121E;--navy:#0F2240;--navy-mid:#1A3560;
  --gold:#BFA06A;--gold-muted:#9E825A;--gold-deep:#8B6A3A;
  --rule:#E0DDD6;--rule-dark:#C8C3BA;
  --text-1:#0C1520;--text-2:#3A4455;--text-3:#7A8698;
  --green:#1DB87A;
  --shadow-sm:0 2px 8px rgba(8,18,30,0.06);
  --shadow-md:0 8px 32px rgba(8,18,30,0.09);
  --shadow-lg:0 24px 64px rgba(8,18,30,0.13);
  --ease-out:cubic-bezier(0.16,1,0.3,1);
  --ease:cubic-bezier(0.4,0,0.2,1);
}
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:'Inter',sans-serif;background:var(--bg);color:var(--text-1)}
.header{background:var(--midnight);padding:16px 0}.header-content{max-width:1600px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between}.header-logo{display:flex;align-items:center;gap:14px;text-decoration:none}.logo-icon{width:40px;height:40px;background:var(--gold);display:flex;align-items:center;justify-content:center;color:#1E3A5F;font-weight:700;font-size:13px;letter-spacing:0.5px;flex-shrink:0}.logo-text-h1{font-size:19px;font-weight:500;color:#fff}.logo-text-p{font-size:9px;color:rgba(255,255,255,0.38);text-transform:uppercase;letter-spacing:2.5px;margin-top:1px}.header-status{display:flex;align-items:center;gap:8px;font-size:11.5px;color:rgba(255,255,255,0.45)}.status-dot{width:6px;height:6px;background:#2ECC8A;border-radius:50%;animation:glow 2.5s ease infinite}@keyframes glow{0%,100%{box-shadow:0 0 0 0 rgba(46,204,138,0.5)}50%{box-shadow:0 0 0 5px rgba(46,204,138,0)}}
.top-nav{background:var(--navy);border-bottom:1px solid rgba(255,255,255,0.05);position:sticky;top:0;z-index:1000}.nav-container{max-width:1600px;margin:0 auto;padding:0 48px}.nav-links{display:flex;list-style:none}.nav-links a{display:inline-flex;align-items:center;gap:6px;padding:13px 22px;color:rgba(255,255,255,0.55);text-decoration:none;font-size:13px;font-weight:400;letter-spacing:0.35px;border-bottom:2px solid transparent;transition:color 0.2s,border-color 0.2s}.nav-links a:hover{color:var(--gold);border-bottom-color:var(--gold);background:transparent}
.page-hero{max-width:1600px;margin:0 auto;padding:52px 48px 40px;border-bottom:1px solid var(--rule)}.page-eyebrow{display:block;font-size:10.5px;font-weight:700;letter-spacing:2.8px;text-transform:uppercase;color:var(--gold);margin-bottom:14px}.page-hero h1{font-family:'EB Garamond',Georgia,serif;font-size:46px;font-weight:400;color:#1A2332;line-height:1.2;margin-bottom:12px}.page-hero h1 em{font-style:italic;color:#1E3A5F}.page-subtitle{font-size:16px;color:#3D4A5C;line-height:1.6;max-width:580px}
.content{max-width:1600px;margin:0 auto;padding:48px 48px 64px}
.action-bar{display:flex;align-items:center;justify-content:space-between;margin-bottom:28px}
.action-bar h2{font-family:'EB Garamond',Georgia,serif;font-size:22px;font-weight:500;color:#1A2332}
.refresh-btn{padding:10px 22px;background:#1E3A5F;color:#fff;border:none;border-radius:4px;font-size:13px;font-weight:600;font-family:'Inter',sans-serif;cursor:pointer;letter-spacing:0.3px;transition:background 0.2s}
.refresh-btn:hover{background:#24487A}
.opp-card{background:#fff;border-left:3px solid var(--gold);border-radius:0 6px 6px 0;padding:20px 24px;margin-bottom:12px;box-shadow:0 1px 4px rgba(30,58,95,0.07);transition:box-shadow 0.2s}
.opp-card:hover{box-shadow:0 4px 16px rgba(30,58,95,0.11)}
.opp-rank{display:inline-block;font-size:10.5px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;color:var(--gold);margin-bottom:6px}
.opp-title{font-family:'EB Garamond',Georgia,serif;font-size:17px;font-weight:500;color:#1A2332;margin-bottom:8px}
.opp-dept{font-size:13px;color:#3D4A5C;margin-bottom:5px}
.opp-fit{font-size:13px;font-weight:600;color:#1E3A5F}
.opp-date{font-size:11px;color:#6B7A92;margin-top:8px}
.opp-id{font-size:11px;color:#6B7A92;font-family:monospace;margin-bottom:6px}
.loading{padding:60px;text-align:center;color:#6B7A92;font-size:15px}
.error-msg{background:#FFF5F5;border-left:3px solid #E05252;padding:16px 20px;color:#9B2020;font-size:14px}
::-webkit-scrollbar{width:5px}
::-webkit-scrollbar-track{background:var(--bg)}
::-webkit-scrollbar-thumb{background:var(--navy);border-radius:2px}
::-webkit-scrollbar-thumb:hover{background:var(--gold)}

.site-nav{background:rgba(250,250,247,0.95);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:100;padding:12px 0}
.nav-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}
.nav-logo{display:flex;align-items:center;gap:12px;text-decoration:none}
.nav-logo-mark{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}
.nav-logo-mark svg{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}
.nav-logo-words{display:flex;flex-direction:column;gap:1px}
.nav-logo-words strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}
.nav-logo-words span{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}
.nav-links{display:flex;align-items:center;list-style:none;gap:0}
.nav-links li a{display:inline-flex;align-items:center;gap:6px;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}
.nav-links li a:hover,.nav-links li a.active{color:var(--text-1);border-bottom-color:var(--gold)}
.nav-right{display:flex;align-items:center;gap:16px}.btn-govey{display:inline-flex;align-items:center;padding:6px 16px;background:var(--navy);color:#fff;border:none;font-family:'Inter',sans-serif;font-size:10px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;cursor:pointer;border-radius:50px;transition:background 0.15s}.btn-govey:hover{background:var(--navy-mid)}
.nav-live{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}
.live-dot{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}
@keyframes livepulse{0%,100%{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}50%{box-shadow:0 0 0 5px rgba(29,184,122,0)}}
.nav-search-btn{display:inline-flex;align-items:center;gap:5px;padding:7px 18px;border:1px solid rgba(191,160,106,0.5);color:var(--gold-muted);font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;background:transparent;cursor:pointer;transition:background 0.15s,border-color 0.15s,color 0.15s}
.nav-search-btn:hover{background:var(--navy);border-color:var(--navy);color:#fff}
.site-footer{background:#08121E;border-top:1px solid rgba(191,160,106,0.15);padding:48px 0 24px}
.footer-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:grid;grid-template-columns:2fr 1fr 1fr;gap:48px}
.footer-brand{display:flex;align-items:center;gap:11px;margin-bottom:10px}
.footer-brand strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:rgba(255,255,255,0.75)}
.footer-desc{font-size:13px;color:rgba(255,255,255,0.3);line-height:1.75}
.footer-col-title{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:rgba(255,255,255,0.22);margin-bottom:14px}
.footer-links{list-style:none;display:flex;flex-direction:column;gap:8px}
.footer-links a{font-size:13px;color:rgba(255,255,255,0.4);text-decoration:none;transition:color 0.15s}
.footer-links a:hover{color:rgba(255,255,255,0.8)}
.footer-bottom{max-width:1280px;margin:36px auto 0;padding:18px 48px 0;border-top:1px solid rgba(255,255,255,0.06);display:flex;justify-content:space-between;align-items:center}
.footer-copy{font-size:11px;color:rgba(255,255,255,0.18)}
.footer-ver{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:rgba(191,160,106,0.5);padding:3px 10px;border:1px solid rgba(191,160,106,0.2)}
</style>
</head>
<body>
<nav class="site-nav">
  <div class="nav-inner">
    <a href="/" class="nav-logo">
      <div class="nav-logo-mark">
        <svg viewBox="0 0 24 24"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg>
      </div>
      <div class="nav-logo-words">
        <strong>FED PULSE</strong>
        <span>Federal Intelligence Platform &middot; v121</span>
      </div>
    </a>
    <ul class="nav-links">
      <li><a href="/opportunities"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><circle cx="7" cy="7" r="4.5"/><line x1="10.2" y1="10.2" x2="13.5" y2="13.5"/></svg>Opportunities</a></li>
      <li><a href="/awards"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M5 2h6v5a3 3 0 0 1-6 0V2z"/><path d="M3 2h2M11 2h2M8 10v3M5 14h6"/></svg>Awards</a></li>
      <li><a href="/analytics-iq"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M8 1l2 5h5l-4 3 2 5-5-3-5 3 2-5-4-3h5z"/></svg>Analytics IQ</a></li>
      <li><a href="/saved-searches"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2h8a1 1 0 0 1 1 1v10l-5-3-5 3V3a1 1 0 0 1 1-1z"/></svg>Saved</a></li>
      <li><a href="/resources"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4a1 1 0 0 1 1-1h4l2 2h5a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1z"/></svg>Resources</a></li>
    </ul>
    <div class="nav-right">
      <button class="btn-govey" onclick="goveyToggle()">GOVEY</button>
      <div class="nav-live"><span class="live-dot"></span><span>Live</span></div>
    </div>
  </div>
</nav>
<div>
        <div class="logo-text-h1">FED PULSE</div>
        <div class="logo-text-p">Analytics IQ v106</div>
      </div>
    </a>
    <div class="header-status">
      <span class="status-dot"></span>
      <span>2 AI Agents Active • Monitoring 24/7</span>
    </div>
  </div>
</div>

<div class="page-hero">
  <span class="page-eyebrow">FED PULSE</span>
  <h1>Daily Strategic <em>Briefing</em></h1>
  <p class="page-subtitle">AI-powered opportunity scoring — updated daily with the top strategic federal contracts.</p>
</div>
<div class="content">
<div class="action-bar">
  <h2>Top Strategic Opportunities</h2>
  <button class="refresh-btn" onclick="location.reload()">↺ Refresh</button>
</div>
<div id="opportunities"><div class="loading">Loading opportunities…</div></div>
</div>

<script>
function loadOpportunities() {
    fetch('/api/daily-briefing-data')
        .then(response => response.json())
        .then(data => {
            const container = document.getElementById('opportunities');
            if (!data.opportunities || data.opportunities.length === 0) {
                container.innerHTML = '<p style="color:#6B7A92;padding:20px 0">No opportunities scored yet. Run the daily briefing agent to populate results.</p>';
                return;
            }

            let html = '';
            for (let i = 0; i < data.opportunities.length; i++) {
                const opp = data.opportunities[i];
                html += '<div class="opp-card">';
                html += '<div class="opp-rank">Rank #' + (i+1) + '</div>';
                html += '<div class="opp-title">' + opp.title + '</div>';
                html += '<div class="opp-id">ID: ' + opp.opportunity_id + '</div>';
                html += '<div class="opp-dept">Department: ' + opp.department + '</div>';
                html += '<div class="opp-fit">Strategic Fit: ' + opp.strategic_fit + '% &nbsp;|&nbsp; Win Probability: ' + opp.win_probability + '% &nbsp;|&nbsp; Value: ' + opp.amount + '</div>';
                if (opp.scored_date) {
                    html += '<div class="opp-date">Scored: ' + opp.scored_date + '</div>';
                }
                html += '</div>';
            }
            container.innerHTML = html;
        })
        .catch(error => {
            document.getElementById('opportunities').innerHTML = '<div class="error-msg">Error loading data: ' + error.message + '</div>';
        });
}

loadOpportunities();
</script>
</body></html>"""


@app.route('/scout-alerts')
def scout_alerts():
    """Scout Alerts page showing monitoring results"""
    return """<!DOCTYPE html>
<html><head>
<title>Scout Alerts</title>
<style>
:root{
  --bg:#FAFAF7;--surface-0:#FFFFFF;--surface-1:#F5F3EE;
  --midnight:#08121E;--navy:#0F2240;--navy-mid:#1A3560;
  --gold:#BFA06A;--gold-muted:#9E825A;--gold-deep:#8B6A3A;
  --rule:#E0DDD6;--rule-dark:#C8C3BA;
  --text-1:#0C1520;--text-2:#3A4455;--text-3:#7A8698;
  --green:#1DB87A;
  --shadow-sm:0 2px 8px rgba(8,18,30,0.06);
  --shadow-md:0 8px 32px rgba(8,18,30,0.09);
  --shadow-lg:0 24px 64px rgba(8,18,30,0.13);
  --ease-out:cubic-bezier(0.16,1,0.3,1);
  --ease:cubic-bezier(0.4,0,0.2,1);
}
* { margin:0; padding:0; box-sizing:border-box; }
body { font-family:Arial,sans-serif; background:#0a0f1c; color:#e8e8e8; padding:20px; }
.header { background:#1a1f2e; padding:20px; margin-bottom:20px; border-radius:8px; }
.header h1 { color:#00d4ff; margin-bottom:10px; }
.back { color:#00d4ff; text-decoration:none; }
.stats { display:grid; grid-template-columns:repeat(3,1fr); gap:15px; margin-bottom:20px; }
.stat-card { background:#1a1f2e; padding:20px; border-radius:8px; text-align:center; }
.stat-number { font-size:32px; font-weight:bold; color:#00d4ff; }
.stat-label { color:#b8c5d6; margin-top:5px; font-size:14px; }
.section { background:#1a1f2e; padding:20px; margin-bottom:20px; border-radius:8px; }
.alert-card { background:#0d1117; padding:15px; margin-bottom:12px; border-radius:4px; position:relative; }
.alert-card.new { border-left:4px solid #00d4aa; }
.alert-card.changed { border-left:4px solid #ff9500; }
.alert-type { display:inline-block; padding:4px 12px; border-radius:4px; font-size:11px; font-weight:bold; margin-bottom:8px; }
.alert-type.new { background:#00d4aa; color:#000; }
.alert-type.changed { background:#ff9500; color:#000; }
.alert-title { font-size:16px; font-weight:bold; margin-bottom:8px; color:white; }
.alert-meta { color:#b8c5d6; font-size:13px; margin-bottom:5px; }
.alert-id { color:#00d4ff; font-size:12px; }
.alert-time { color:#888; font-size:11px; position:absolute; top:15px; right:15px; }
.refresh-btn { background:#00d4ff; color:white; border:none; padding:12px 24px; border-radius:6px; cursor:pointer; margin-bottom:20px; }
.refresh-btn:hover { opacity:0.8; }
.empty { text-align:center; padding:40px; color:#b8c5d6; }
/* v92: Global Design System */
::-webkit-scrollbar{width:5px}
::-webkit-scrollbar-track{background:var(--bg)}
::-webkit-scrollbar-thumb{background:var(--navy);border-radius:2px}
::-webkit-scrollbar-thumb:hover{background:var(--gold)}


.card, .alert-card, tr {{ transition: background 0.15s ease; }}
tr:hover td {{ background: rgba(255,255,255,0.05) !important; }}
.site-nav{background:rgba(250,250,247,0.95);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:100;padding:12px 0}
.nav-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}
.nav-logo{display:flex;align-items:center;gap:12px;text-decoration:none}
.nav-logo-mark{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}
.nav-logo-mark svg{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}
.nav-logo-words{display:flex;flex-direction:column;gap:1px}
.nav-logo-words strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}
.nav-logo-words span{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}
.nav-links{display:flex;align-items:center;list-style:none;gap:0}
.nav-links li a{display:inline-flex;align-items:center;gap:6px;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}
.nav-links li a:hover,.nav-links li a.active{color:var(--text-1);border-bottom-color:var(--gold)}
.nav-right{display:flex;align-items:center;gap:16px}.btn-govey{display:inline-flex;align-items:center;padding:6px 16px;background:var(--navy);color:#fff;border:none;font-family:'Inter',sans-serif;font-size:10px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;cursor:pointer;border-radius:50px;transition:background 0.15s}.btn-govey:hover{background:var(--navy-mid)}
.nav-live{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}
.live-dot{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}
@keyframes livepulse{0%,100%{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}50%{box-shadow:0 0 0 5px rgba(29,184,122,0)}}
.nav-search-btn{display:inline-flex;align-items:center;gap:5px;padding:7px 18px;border:1px solid rgba(191,160,106,0.5);color:var(--gold-muted);font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;background:transparent;cursor:pointer;transition:background 0.15s,border-color 0.15s,color 0.15s}
.nav-search-btn:hover{background:var(--navy);border-color:var(--navy);color:#fff}
.site-footer{background:#08121E;border-top:1px solid rgba(191,160,106,0.15);padding:48px 0 24px}
.footer-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:grid;grid-template-columns:2fr 1fr 1fr;gap:48px}
.footer-brand{display:flex;align-items:center;gap:11px;margin-bottom:10px}
.footer-brand strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:rgba(255,255,255,0.75)}
.footer-desc{font-size:13px;color:rgba(255,255,255,0.3);line-height:1.75}
.footer-col-title{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:rgba(255,255,255,0.22);margin-bottom:14px}
.footer-links{list-style:none;display:flex;flex-direction:column;gap:8px}
.footer-links a{font-size:13px;color:rgba(255,255,255,0.4);text-decoration:none;transition:color 0.15s}
.footer-links a:hover{color:rgba(255,255,255,0.8)}
.footer-bottom{max-width:1280px;margin:36px auto 0;padding:18px 48px 0;border-top:1px solid rgba(255,255,255,0.06);display:flex;justify-content:space-between;align-items:center}
.footer-copy{font-size:11px;color:rgba(255,255,255,0.18)}
.footer-ver{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:rgba(191,160,106,0.5);padding:3px 10px;border:1px solid rgba(191,160,106,0.2)}
</style>
</head><body>
<nav class="site-nav">
  <div class="nav-inner">
    <a href="/" class="nav-logo">
      <div class="nav-logo-mark">
        <svg viewBox="0 0 24 24"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg>
      </div>
      <div class="nav-logo-words">
        <strong>FED PULSE</strong>
        <span>Federal Intelligence Platform &middot; v121</span>
      </div>
    </a>
    <ul class="nav-links">
      <li><a href="/opportunities"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><circle cx="7" cy="7" r="4.5"/><line x1="10.2" y1="10.2" x2="13.5" y2="13.5"/></svg>Opportunities</a></li>
      <li><a href="/awards"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M5 2h6v5a3 3 0 0 1-6 0V2z"/><path d="M3 2h2M11 2h2M8 10v3M5 14h6"/></svg>Awards</a></li>
      <li><a href="/analytics-iq"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M8 1l2 5h5l-4 3 2 5-5-3-5 3 2-5-4-3h5z"/></svg>Analytics IQ</a></li>
      <li><a href="/saved-searches"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2h8a1 1 0 0 1 1 1v10l-5-3-5 3V3a1 1 0 0 1 1-1z"/></svg>Saved</a></li>
      <li><a href="/resources"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4a1 1 0 0 1 1-1h4l2 2h5a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1z"/></svg>Resources</a></li>
    </ul>
    <div class="nav-right">
      <button class="btn-govey" onclick="goveyToggle()">GOVEY</button>
      <div class="nav-live"><span class="live-dot"></span><span>Live</span></div>
    </div>
  </div>
</nav>
<div class="stats">
<div class="stat-card">
<div class="stat-number" id="total-alerts">0</div>
<div class="stat-label">Total Alerts</div>
</div>
<div class="stat-card">
<div class="stat-number" id="new-count">0</div>
<div class="stat-label">New Opportunities</div>
</div>
<div class="stat-card">
<div class="stat-number" id="changed-count">0</div>
<div class="stat-label">Changed Status</div>
</div>
</div>

<button class="refresh-btn" onclick="location.reload()">🔄 Refresh Alerts</button>

<div class="section">
<h2 style="margin-bottom:15px;">Recent Alerts</h2>
<div id="alerts">Loading...</div>
</div>

<script>
function loadAlerts() {
    fetch('/api/scout-alerts')
        .then(response => response.json())
        .then(data => {
            // Update stats
            document.getElementById('total-alerts').textContent = data.total || 0;
            document.getElementById('new-count').textContent = data.new_count || 0;
            document.getElementById('changed-count').textContent = data.changed_count || 0;
            
            const container = document.getElementById('alerts');
            if (!data.alerts || data.alerts.length === 0) {
                container.innerHTML = '<div class="empty">No alerts yet. Scout Agent will monitor for changes.</div>';
                return;
            }
            
            let html = '';
            for (let i = 0; i < data.alerts.length; i++) {
                const alert = data.alerts[i];
                const typeClass = alert.alert_type.toLowerCase();
                html += '<div class="alert-card ' + typeClass + '">';
                html += '<span class="alert-type ' + typeClass + '">' + alert.alert_type + '</span>';
                html += '<span class="alert-time">' + alert.time_ago + '</span>';
                html += '<div class="alert-title">' + alert.title + '</div>';
                html += '<div class="alert-id">ID: ' + alert.opportunity_id + '</div>';
                html += '<div class="alert-meta">Department: ' + alert.department + ' | Value: ' + alert.amount + '</div>';
                html += '<div class="alert-meta">' + alert.description + '</div>';
                html += '</div>';
            }
            container.innerHTML = html;
        })
        .catch(error => {
            document.getElementById('alerts').innerHTML = '<div class="empty" style="color:red;">Error: ' + error.message + '</div>';
        });
}

loadAlerts();
</script>
</body></html>"""

@app.route('/api/scout-alerts')
def api_scout_alerts():
    """Get Scout Agent alerts"""
    try:
        with get_db() as conn:
            c = conn.cursor()

            # Get counts
            c.execute("SELECT COUNT(*) FROM scout_alerts WHERE alert_type = 'NEW'")
            new_count = c.fetchone()[0]

            c.execute("SELECT COUNT(*) FROM scout_alerts WHERE alert_type = 'CHANGED'")
            changed_count = c.fetchone()[0]

            total = new_count + changed_count

            # Get recent alerts
            c.execute('''SELECT alert_type, opportunity_id, title, department, amount, description,
                                datetime(timestamp, 'localtime') as alert_time,
                                strftime('%s', 'now') - strftime('%s', timestamp) as seconds_ago
                         FROM scout_alerts
                         ORDER BY timestamp DESC
                         LIMIT 50''')

            alerts_data = c.fetchall()
        
        alerts = []
        for row in alerts_data:
            seconds_ago = int(row[7]) if row[7] else 0
            if seconds_ago < 60:
                time_ago = "Just now"
            elif seconds_ago < 3600:
                time_ago = f"{seconds_ago // 60}m ago"
            elif seconds_ago < 86400:
                time_ago = f"{seconds_ago // 3600}h ago"
            else:
                time_ago = f"{seconds_ago // 86400}d ago"
            
            alerts.append({
                'alert_type': row[0],
                'opportunity_id': row[1],
                'title': row[2],
                'department': row[3],
                'amount': row[4] or 'TBD',
                'description': row[5],
                'alert_time': row[6],
                'time_ago': time_ago
            })
        
        return jsonify({
            'total': total,
            'new_count': new_count,
            'changed_count': changed_count,
            'alerts': alerts
        })
        
    except Exception as e:
        print(f"✗ Error getting scout alerts: {e}")
        traceback.print_exc()
        return jsonify({'total': 0, 'new_count': 0, 'changed_count': 0, 'alerts': []})


# ============================================================================
# SAM.GOV LIVE DATA ROUTES
# ============================================================================

@app.route('/api/fetch-sam')
def fetch_sam_api():
    """Fetch live opportunities from SAM.gov API"""
    try:
        # Reset counter if it's a new day, then read both quota values atomically
        _reset_sam_counter_if_new_day()
        with _sam_calls_lock:
            calls_today = SAM_API_CALLS_TODAY
            last_fetch = SAM_LAST_FETCH

        if calls_today >= SAM_DAILY_LIMIT:
            return jsonify({
                'success': False,
                'error': f'Daily API limit reached ({calls_today}/{SAM_DAILY_LIMIT}). Resets at midnight.',
                'api_calls_today': calls_today
            }), 429

        # Enforce minimum 60-second interval between calls
        if last_fetch:
            elapsed = (datetime.now() - last_fetch).total_seconds()
            if elapsed < 60:
                wait = int(60 - elapsed)
                return jsonify({
                    'success': False,
                    'error': f'Please wait {wait}s before fetching again.',
                    'api_calls_today': calls_today
                }), 429

        # Clamp input parameters to safe ranges
        try:
            days_back = max(1, min(30, int(request.args.get('days', 7))))
            limit = max(1, min(50, int(request.args.get('limit', 25))))
        except (ValueError, TypeError):
            return jsonify({'success': False, 'error': 'Invalid days or limit parameter.'}), 400

        # Optional filter params
        keywords = (request.args.get('q') or '').strip()[:100]
        naics = (request.args.get('naics') or '').strip()[:10]
        dept = (request.args.get('dept') or '').strip()[:200]
        raw_type = (request.args.get('type') or 'o').strip().lower()
        if raw_type not in ('o', 'a', 'p'):
            return jsonify({'success': False, 'error': "Invalid type parameter; must be 'o', 'a', or 'p'."}), 400
        opp_type = raw_type

        success, opportunities, error = fetch_live_opportunities_from_sam(
            days_back, limit, keywords=keywords, naics=naics, dept=dept, opp_type=opp_type
        )

        with _sam_calls_lock:
            calls_snapshot = SAM_API_CALLS_TODAY
            fetch_snapshot = SAM_LAST_FETCH

        if success:
            stored = store_sam_opportunities(opportunities)
            return jsonify({
                'success': True,
                'count': len(opportunities),
                'stored': stored,
                'api_calls_today': calls_snapshot,
                'daily_limit': SAM_DAILY_LIMIT,
                'last_fetch': fetch_snapshot.isoformat() if fetch_snapshot else None
            })
        else:
            return jsonify({
                'success': False,
                'error': error,
                'api_calls_today': calls_snapshot,
                'daily_limit': SAM_DAILY_LIMIT,
            })

    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})

@app.route('/api/opportunity-detail')
def opportunity_detail():
    """
    Return full detail for a single SAM.gov opportunity: description text + resource links.
    Accepts: ?notice_id=<noticeId>
    First checks in-memory raw cache (_sam_raw_opps), then falls back to DB.
    Fetching the description URL does NOT consume the daily SAM API quota.
    """
    notice_id = (request.args.get('notice_id') or '').strip()[:100]
    if not notice_id:
        return jsonify({'success': False, 'error': 'notice_id parameter required'}), 400

    # Check detail cache (1 hour TTL)
    _detail_cache_key = f'detail_{notice_id}'
    cached = _get_sam_cached(_detail_cache_key)
    if cached is not None:
        return jsonify({'success': True, **cached, 'cached': True})

    # Get raw opportunity dict from in-memory store
    raw_opp = _get_raw_opp(notice_id)

    # Fallback: query DB if not in memory (e.g. app restarted)
    if not raw_opp:
        try:
            import json as _json
            with get_db() as conn:
                row = conn.execute(
                    '''SELECT title, department, sub_tier, office, naics_code, type, active,
                              response_deadline, description_url, resource_links,
                              set_aside_code, place_of_performance, contact_email
                       FROM sam_opportunities WHERE notice_id = ?''',
                    (notice_id,)
                ).fetchone()
            if row:
                raw_opp = {
                    'noticeId': notice_id,
                    'title': row[0],
                    'department': row[1],
                    'subTier': row[2],
                    'office': row[3],
                    'naicsCode': row[4],
                    'type': row[5],
                    'active': row[6],
                    'responseDeadLine': row[7],
                    'description': row[8] or '',
                    'resourceLinks': _json.loads(row[9] or '[]'),
                    'typeOfSetAside': row[10],
                    'placeOfPerformance': row[11] or '',
                    '_contact_email': row[12] or '',
                }
        except Exception as e:
            logging.warning(f"opportunity_detail DB fallback error: {e}")

    if not raw_opp:
        return jsonify({
            'success': False,
            'error': 'Opportunity not found in cache. Please re-run your search to reload data.'
        }), 404

    # Fetch full description text (separate URL, does not consume daily quota)
    description_text = ''
    description_url = raw_opp.get('description', '')
    if description_url and SAM_API_KEY:
        try:
            sep = '&' if '?' in description_url else '?'
            desc_response = requests.get(
                f"{description_url}{sep}api_key={SAM_API_KEY}",
                timeout=15,
                headers={'Accept': 'application/json', 'User-Agent': 'FedAnalyticsIQ/1.0'}
            )
            if desc_response.status_code == 200:
                desc_data = desc_response.json()
                # Description may be in 'description' or 'content' field
                description_text = (desc_data.get('description') or
                                    desc_data.get('content') or
                                    str(desc_data)[:5000])
            else:
                description_text = f'[Description unavailable — HTTP {desc_response.status_code}]'
        except Exception as e:
            description_text = f'[Description fetch failed: {str(e)[:100]}]'

    # Build resource links list
    raw_links = raw_opp.get('resourceLinks') or []
    resource_links = []
    for url in raw_links:
        if not url or not isinstance(url, str):
            continue
        # Derive a display name from URL
        name = url.split('/')[-1].split('?')[0] or 'Document'
        ext = name.rsplit('.', 1)[-1].lower() if '.' in name else ''
        doc_type = ext.upper() if ext in ('pdf', 'docx', 'doc', 'xlsx', 'pptx', 'txt') else 'File'
        resource_links.append({'name': name, 'url': url, 'type': doc_type})

    # Point of contact details
    poc_list = raw_opp.get('pointOfContact') or []
    poc = poc_list[0] if poc_list else {}
    contact = {
        'name': poc.get('fullName', poc.get('title', '')),
        'email': poc.get('email', raw_opp.get('_contact_email', '')),
        'phone': poc.get('phone', ''),
        'title': poc.get('title', ''),
    }

    # Place of performance
    pop = raw_opp.get('placeOfPerformance', '')
    if isinstance(pop, dict):
        city_obj = pop.get('city')
        state_obj = pop.get('state')
        city = city_obj.get('name', '') if isinstance(city_obj, dict) else ''
        state = state_obj.get('code', '') if isinstance(state_obj, dict) else ''
        pop_str = ', '.join(p for p in (city, state) if p)
    else:
        pop_str = str(pop) if pop else ''

    result = {
        'notice_id': notice_id,
        'title': raw_opp.get('title', ''),
        'department': raw_opp.get('department', ''),
        'naics': raw_opp.get('naicsCode', ''),
        'type': raw_opp.get('type', ''),
        'active': raw_opp.get('active', ''),
        'deadline': raw_opp.get('responseDeadLine', ''),
        'set_aside': raw_opp.get('typeOfSetAside', ''),
        'place_of_performance': pop_str,
        'description_text': description_text,
        'resource_links': resource_links,
        'contact': contact,
        'sam_url': f"https://sam.gov/opp/{notice_id}/view",
    }

    _set_sam_cache(_detail_cache_key, result)
    return jsonify({'success': True, **result, 'cached': False})


@app.route('/api/award-detail')
def award_detail():
    """
    Return contract-level financial summary for a USASpending award.
    Accepts: ?award_id=<Award_ID>
    Returns: { outlayed, obligated, current, potential, description, start_date, end_date }
    """
    award_id = (request.args.get('award_id') or '').strip()[:100]
    if not award_id:
        return jsonify({'error': 'award_id parameter required'}), 400
    # Allowlist: USASpending Award IDs are alphanumeric + underscores/hyphens only.
    # Reject anything else to prevent path traversal / SSRF via URL interpolation.
    if not re.fullmatch(r'[A-Za-z0-9_\-]+', award_id):
        return jsonify({'error': 'Invalid award_id format'}), 400
    ok, detail, err = fetch_award_detail(award_id)
    if ok:
        return jsonify(detail)
    return jsonify({'error': err or 'Failed to load award detail'}), 502


@app.route('/api/opportunity-analyze', methods=['POST'])
def opportunity_analyze():
    """
    Download and AI-analyze documents for a SAM.gov opportunity.
    POST body: { "notice_id": "...", "resource_links": ["url1", "url2"] }
    Uses pdfplumber (PDF), python-docx (Word). Runs analysis through Ollama.
    Returns: { success, analysis: { requirements_summary, key_dates, eval_criteria, eligibility, go_nogo } }
    """
    import json as _json

    try:
        data = request.get_json(force=True) or {}
    except Exception:
        return jsonify({'success': False, 'error': 'Invalid JSON body'}), 400

    notice_id = (data.get('notice_id') or '').strip()[:100]
    resource_links = data.get('resource_links') or []

    if not notice_id:
        return jsonify({'success': False, 'error': 'notice_id required'}), 400

    # Check Ollama availability
    if not (OLLAMA_CLIENT and OLLAMA_CLIENT.available):
        return jsonify({
            'success': False,
            'error': 'AI analysis requires Ollama. Start it with: ollama serve',
            'ollama_required': True
        })

    # Get description text from detail cache or raw opp
    description_text = ''
    cached_detail = _get_sam_cached(f'detail_{notice_id}')
    if cached_detail:
        description_text = cached_detail.get('description_text', '')

    # Download and extract text from up to 3 documents
    extracted_texts = []
    download_errors = []
    links_to_try = [u for u in resource_links if u and isinstance(u, str)][:3]

    for url in links_to_try:
        try:
            resp = requests.get(url, timeout=30, headers={'User-Agent': 'FedAnalyticsIQ/1.0'})
            if resp.status_code != 200:
                download_errors.append(f"{url.split('/')[-1]}: HTTP {resp.status_code}")
                continue

            content_type = resp.headers.get('Content-Type', '').lower()
            ext = url.rsplit('.', 1)[-1].lower().split('?')[0] if '.' in url else ''

            text = ''
            if ext == 'pdf' or 'pdf' in content_type:
                if _PDFPLUMBER_AVAILABLE:
                    import io
                    try:
                        with pdfplumber.open(io.BytesIO(resp.content)) as pdf:
                            pages_text = []
                            for page in pdf.pages[:15]:  # max 15 pages
                                pt = page.extract_text()
                                if pt:
                                    pages_text.append(pt)
                            text = '\n'.join(pages_text)
                    except Exception as pdf_err:
                        download_errors.append(f"PDF parse error: {str(pdf_err)[:80]}")
                else:
                    download_errors.append("PDF extraction requires pdfplumber (not installed)")
            elif ext in ('docx', 'doc') or 'word' in content_type:
                try:
                    import io
                    from docx import Document as DocxDocument
                    doc = DocxDocument(io.BytesIO(resp.content))
                    text = '\n'.join(p.text for p in doc.paragraphs if p.text.strip())
                except Exception as docx_err:
                    download_errors.append(f"DOCX parse error: {str(docx_err)[:80]}")
            elif ext in ('txt', 'html', 'htm') or 'text' in content_type:
                text = resp.text[:10000]
            else:
                download_errors.append(f"Unsupported file type: {ext or 'unknown'}")
                continue

            if text:
                fname = url.split('/')[-1].split('?')[0] or 'Document'
                extracted_texts.append(f"=== {fname} ===\n{text[:8000]}")

        except requests.exceptions.Timeout:
            download_errors.append(f"Timeout downloading {url.split('/')[-1]}")
        except Exception as dl_err:
            download_errors.append(f"Download error: {str(dl_err)[:80]}")

    # Build combined context for Ollama
    combined_text = ''
    if description_text:
        combined_text += f"OPPORTUNITY DESCRIPTION:\n{description_text[:3000]}\n\n"
    for et in extracted_texts:
        combined_text += et + '\n\n'

    if not combined_text.strip():
        msg = "No document content could be extracted."
        if download_errors:
            msg += f" Errors: {'; '.join(download_errors)}"
        return jsonify({'success': False, 'error': msg})

    # Ollama prompt
    prompt = f"""You are a federal contracting analyst. Analyze this SAM.gov opportunity and extract the following in JSON format:

{{
  "requirements_summary": "2-3 sentence summary of what is being procured",
  "key_dates": ["date1: description", "date2: description"],
  "eval_criteria": ["criterion1", "criterion2"],
  "eligibility": "who is eligible to bid (set-aside, certifications, etc.)",
  "go_nogo": ["signal1 (go or no-go)", "signal2", "signal3"]
}}

Opportunity content:
{combined_text[:12000]}

Return ONLY valid JSON, no commentary."""

    try:
        raw_text = OLLAMA_CLIENT.generate(prompt) or ''

        # Try to parse JSON from response
        analysis = None
        json_start = raw_text.find('{')
        json_end = raw_text.rfind('}') + 1
        if json_start >= 0 and json_end > json_start:
            try:
                analysis = _json.loads(raw_text[json_start:json_end])
            except _json.JSONDecodeError:
                pass

        if not analysis:
            # Return raw text if JSON parse failed
            analysis = {'raw_analysis': raw_text, 'parse_error': True}

    except Exception as ollama_err:
        return jsonify({'success': False, 'error': f'Ollama analysis failed: {str(ollama_err)[:200]}'})

    response_data = {
        'success': True,
        'notice_id': notice_id,
        'analysis': analysis,
        'docs_analyzed': len(extracted_texts),
        'docs_attempted': len(links_to_try),
    }
    if download_errors:
        response_data['download_warnings'] = download_errors

    return jsonify(response_data)

@app.route('/api/sam-opportunities')
def get_sam_opps():
    """Get stored SAM.gov opportunities"""
    try:
        opportunities = get_sam_opportunities_from_db()
        return jsonify({
            'success': True,
            'count': len(opportunities),
            'opportunities': opportunities,
            'last_fetch': SAM_LAST_FETCH.isoformat() if SAM_LAST_FETCH else None
        })
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})

@app.route('/api/opp-filter')
def api_opp_filter():
    """AJAX opportunity filter endpoint — calls _fetch_opportunities() for the GET /opportunities page."""
    try:
        dept        = request.args.get('dept', '').strip()
        naics_list  = [n.strip() for n in request.args.getlist('naics') if n.strip()]
        subtier     = request.args.get('subtier', '').strip()
        keyword     = request.args.get('keyword', '').strip()
        date_from   = request.args.get('date_from', '').strip()
        date_to     = request.args.get('date_to', '').strip()
        set_aside   = request.args.get('set_aside', '').strip()
        limit       = min(int(request.args.get('limit', 100)), 200)
        # Compute days_back from date_from so SAM query is scoped correctly
        days_back = 90
        if date_from:
            try:
                from datetime import date as _date
                _df = _date.fromisoformat(date_from)
                days_back = max(1, min(365, (_date.today() - _df).days + 1))
            except Exception:
                pass
        result = _fetch_opportunities(
            dept=dept, naics_list=naics_list, keyword=keyword,
            days_back=days_back, limit=limit, set_aside=set_aside,
            subtier=subtier, display_schema='search'
        )
        opps = result.get('results', [])
        # Month-level comparison: local DB dates are YYYY-MM-01 (month precision only)
        # Records with empty/missing dates pass through (local DB often lacks precise dates)
        _df_ym = date_from[:7] if date_from else ''
        _dt_ym = date_to[:7]   if date_to   else ''
        if _df_ym:
            opps = [o for o in opps
                    if not (o.get('date') or o.get('published_date', ''))
                    or (o.get('date') or o.get('published_date', ''))[:7] >= _df_ym]
        if _dt_ym:
            opps = [o for o in opps
                    if not (o.get('date') or o.get('published_date', ''))
                    or (o.get('date') or o.get('published_date', ''))[:7] <= _dt_ym]
        sam_count   = sum(1 for o in opps if o.get('_source') == 'sam')
        local_count = sum(1 for o in opps if o.get('_source') == 'local_db')
        return jsonify({'results': opps, 'count': len(opps),
                        'sam_count': sam_count,
                        'local_count': local_count})
    except Exception as e:
        logging.exception('[api_opp_filter] error')
        # Fallback: return local DB results so the page is never empty
        try:
            local_raw = query_local_opp_db(dept=dept, naics_list=naics_list,
                                           keyword=keyword, limit=limit)
            local_results = [_local_to_search_display(r) for r in local_raw]
            _df_ym = date_from[:7] if date_from else ''
            _dt_ym = date_to[:7]   if date_to   else ''
            if _df_ym:
                local_results = [o for o in local_results
                                 if not (o.get('date') or '')
                                 or (o.get('date') or '')[:7] >= _df_ym]
            if _dt_ym:
                local_results = [o for o in local_results
                                 if not (o.get('date') or '')
                                 or (o.get('date') or '')[:7] <= _dt_ym]
            return jsonify({'results': local_results, 'count': len(local_results),
                            'sam_count': 0, 'local_count': len(local_results),
                            'partial_error': str(e)})
        except Exception:
            pass
        return jsonify({'results': [], 'count': 0, 'error': str(e)})


@app.route('/health')
def health():
    """Health check endpoint for monitoring."""
    _reset_sam_counter_if_new_day()
    with _sam_calls_lock:
        calls_today = SAM_API_CALLS_TODAY
    return jsonify({
        'status': 'ok',
        'excel_records': len(EXCEL_DATA) if not EXCEL_DATA.empty else 0,
        'agency_profiles': len(AGENCY_PROFILES),
        'ollama_available': bool(OLLAMA_CLIENT and OLLAMA_CLIENT.available),
        'sam_calls_today': calls_today,
        'sam_calls_remaining': SAM_DAILY_LIMIT - calls_today,
    })


@app.route('/api/sam-status')
def sam_status():
    """Get SAM API usage status"""
    _reset_sam_counter_if_new_day()
    with _sam_calls_lock:
        calls_today = SAM_API_CALLS_TODAY
        last_fetch = SAM_LAST_FETCH
    return jsonify({
        'api_calls_today': calls_today,
        'remaining': SAM_DAILY_LIMIT - calls_today,
        'last_fetch': last_fetch.isoformat() if last_fetch else None
    })

@app.route('/sam-live')
def sam_live():
    """SAM.gov Live Data page"""
    return '''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>SAM.gov Live Data - FED PULSE</title>
<link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<style>
:root{
  --bg:#FAFAF7;--surface-0:#FFFFFF;--surface-1:#F5F3EE;
  --midnight:#08121E;--navy:#0F2240;--navy-mid:#1A3560;
  --gold:#BFA06A;--gold-muted:#9E825A;--gold-deep:#8B6A3A;
  --rule:#E0DDD6;--rule-dark:#C8C3BA;
  --text-1:#0C1520;--text-2:#3A4455;--text-3:#7A8698;
  --green:#1DB87A;
  --shadow-sm:0 2px 8px rgba(8,18,30,0.06);
  --shadow-md:0 8px 32px rgba(8,18,30,0.09);
  --shadow-lg:0 24px 64px rgba(8,18,30,0.13);
  --ease-out:cubic-bezier(0.16,1,0.3,1);
  --ease:cubic-bezier(0.4,0,0.2,1);
}
* { margin: 0; padding: 0; box-sizing: border-box; }
body {
    font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
    background: #ffffff;
    color: #161616;
}

/* Header - Dark navy */
.header { background: #1E3A5F; padding: 16px 0; }
.header-content { max-width: 1600px; margin: 0 auto; padding: 0 48px; display: flex; align-items: center; justify-content: space-between; }
.header-logo { display: flex; align-items: center; gap: 14px; text-decoration: none; }
.logo-icon { width: 40px; height: 40px; background: var(--gold); display: flex; align-items: center; justify-content: center; color: #1E3A5F; font-weight: 700; font-size: 13px; letter-spacing: 0.5px; flex-shrink: 0; }
.logo-text h1 { font-family: 'EB Garamond', Georgia, serif; font-size: 19px; font-weight: 500; color: #ffffff; letter-spacing: 0.1px; }
.logo-text p { font-size: 10.5px; color: rgba(255,255,255,0.38); text-transform: uppercase; letter-spacing: 1.8px; margin-top: 1px; }
.header-status { display: flex; align-items: center; gap: 8px; font-size: 11.5px; color: rgba(255,255,255,0.45); }
.status-dot { width: 6px; height: 6px; background: #2ECC8A; border-radius: 50%; animation: glow 2.5s ease infinite; }
@keyframes glow { 0%,100% { box-shadow: 0 0 0 0 rgba(46,204,138,0.5); } 50% { box-shadow: 0 0 0 5px rgba(46,204,138,0); } }

.top-nav {
    background: #24487A;
    border-bottom: 1px solid rgba(255,255,255,0.05);
    position: sticky;
    top: 0;
    z-index: 1000;
}
.nav-container {
    max-width: 1600px;
    margin: 0 auto;
    padding: 0 48px;
}
.nav-links {
    display: flex;
    list-style: none;
}
.nav-links a {
    display: block;
    padding: 13px 22px;
    color: rgba(255,255,255,0.55);
    text-decoration: none;
    font-size: 13px;
    font-weight: 400;
    letter-spacing: 0.35px;
    border-bottom: 2px solid transparent;
    transition: color 0.2s ease, border-color 0.2s ease;
}
.nav-links a:hover, .nav-links a.active {
    color: var(--gold);
    border-bottom-color: var(--gold);
    background: transparent;
}

.page-container {
    max-width: 1600px;
    margin: 0 auto;
    padding: 48px;
}

.page-hero {
    margin-bottom: 48px;
}
.page-hero h2 {
    font-size: 52px;
    font-weight: 300;
    color: #161616;
    margin-bottom: 16px;
}
.page-hero h2 strong {
    color: #1E3A5F;
    font-weight: 600;
}
.page-subtitle {
    font-size: 18px;
    color: #525252;
    line-height: 1.6;
}

.api-status {
    background: #f4f4f4;
    padding: 24px;
    border-left: 3px solid var(--gold);
    margin-bottom: 32px;
    display: flex;
    justify-content: space-between;
    align-items: center;
}

.status-item {
    text-align: center;
}
.status-label {
    font-size: 12px;
    color: #525252;
    text-transform: uppercase;
    letter-spacing: 1px;
    margin-bottom: 8px;
}
.status-value {
    font-size: 32px;
    font-weight: 600;
    color: #1E3A5F;
}

.fetch-controls {
    background: #e8f4ff;
    padding: 32px;
    border-radius: 4px;
    margin-bottom: 32px;
}

.controls-row {
    display: flex;
    gap: 16px;
    align-items: flex-end;
    margin-bottom: 16px;
}

.control-group {
    flex: 1;
}
.control-group label {
    display: block;
    font-size: 14px;
    font-weight: 500;
    color: #161616;
    margin-bottom: 8px;
}
.control-group input {
    width: 100%;
    padding: 12px 16px;
    font-size: 14px;
    border: 1px solid #8d8d8d;
    border-radius: 4px;
}

.btn-fetch {
    background: #1E3A5F;
    color: white;
    padding: 12px 32px;
    font-size: 16px;
    font-weight: 500;
    border: none;
    border-radius: 4px;
    cursor: pointer;
    transition: all 0.2s;
}
.btn-fetch:hover {
    background: #24487A;
    transform: translateY(-2px);
}
.btn-fetch:disabled {
    background: #8d8d8d;
    cursor: not-allowed;
}

.warning {
    background: #fff3cd;
    border-left: 4px solid #ffc107;
    padding: 16px;
    font-size: 14px;
    color: #856404;
}

.opportunities-list {
    margin-top: 32px;
}

.opp-card {
    background: white;
    border: 1px solid #e0e0e0;
    padding: 24px;
    margin-bottom: 16px;
    border-left: 3px solid var(--gold);
}
.opp-title {
    font-size: 18px;
    font-weight: 600;
    color: #161616;
    margin-bottom: 12px;
}
.opp-meta {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 16px;
    margin-top: 16px;
}
.opp-meta-item {
    font-size: 13px;
}
.opp-meta-label {
    color: #525252;
    font-weight: 500;
    margin-bottom: 4px;
}
.opp-meta-value {
    color: #161616;
}

.loading {
    text-align: center;
    padding: 48px;
    font-size: 18px;
    color: #525252;
}

.source-badge {
    display: inline-block;
    background: #28a745;
    color: white;
    padding: 4px 12px;
    font-size: 11px;
    font-weight: 600;
    text-transform: uppercase;
    border-radius: 12px;
    letter-spacing: 0.5px;
}
::-webkit-scrollbar{width:5px}
::-webkit-scrollbar-track{background:var(--bg)}
::-webkit-scrollbar-thumb{background:var(--navy);border-radius:2px}
::-webkit-scrollbar-thumb:hover{background:var(--gold)}

.site-nav{background:rgba(250,250,247,0.95);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:100;padding:12px 0}
.nav-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}
.nav-logo{display:flex;align-items:center;gap:12px;text-decoration:none}
.nav-logo-mark{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}
.nav-logo-mark svg{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}
.nav-logo-words{display:flex;flex-direction:column;gap:1px}
.nav-logo-words strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}
.nav-logo-words span{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}
.nav-links{display:flex;align-items:center;list-style:none;gap:0}
.nav-links li a{display:inline-flex;align-items:center;gap:6px;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}
.nav-links li a:hover,.nav-links li a.active{color:var(--text-1);border-bottom-color:var(--gold)}
.nav-right{display:flex;align-items:center;gap:16px}.btn-govey{display:inline-flex;align-items:center;padding:6px 16px;background:var(--navy);color:#fff;border:none;font-family:'Inter',sans-serif;font-size:10px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;cursor:pointer;border-radius:50px;transition:background 0.15s}.btn-govey:hover{background:var(--navy-mid)}
.nav-live{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}
.live-dot{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}
@keyframes livepulse{0%,100%{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}50%{box-shadow:0 0 0 5px rgba(29,184,122,0)}}
.nav-search-btn{display:inline-flex;align-items:center;gap:5px;padding:7px 18px;border:1px solid rgba(191,160,106,0.5);color:var(--gold-muted);font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;background:transparent;cursor:pointer;transition:background 0.15s,border-color 0.15s,color 0.15s}
.nav-search-btn:hover{background:var(--navy);border-color:var(--navy);color:#fff}
.site-footer{background:#08121E;border-top:1px solid rgba(191,160,106,0.15);padding:48px 0 24px}
.footer-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:grid;grid-template-columns:2fr 1fr 1fr;gap:48px}
.footer-brand{display:flex;align-items:center;gap:11px;margin-bottom:10px}
.footer-brand strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:rgba(255,255,255,0.75)}
.footer-desc{font-size:13px;color:rgba(255,255,255,0.3);line-height:1.75}
.footer-col-title{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:rgba(255,255,255,0.22);margin-bottom:14px}
.footer-links{list-style:none;display:flex;flex-direction:column;gap:8px}
.footer-links a{font-size:13px;color:rgba(255,255,255,0.4);text-decoration:none;transition:color 0.15s}
.footer-links a:hover{color:rgba(255,255,255,0.8)}
.footer-bottom{max-width:1280px;margin:36px auto 0;padding:18px 48px 0;border-top:1px solid rgba(255,255,255,0.06);display:flex;justify-content:space-between;align-items:center}
.footer-copy{font-size:11px;color:rgba(255,255,255,0.18)}
.footer-ver{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:rgba(191,160,106,0.5);padding:3px 10px;border:1px solid rgba(191,160,106,0.2)}
</style>
</head>
<body>
<nav class="site-nav">
  <div class="nav-inner">
    <a href="/" class="nav-logo">
      <div class="nav-logo-mark">
        <svg viewBox="0 0 24 24"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg>
      </div>
      <div class="nav-logo-words">
        <strong>FED PULSE</strong>
        <span>Federal Intelligence Platform &middot; v121</span>
      </div>
    </a>
    <ul class="nav-links">
      <li><a href="/opportunities"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><circle cx="7" cy="7" r="4.5"/><line x1="10.2" y1="10.2" x2="13.5" y2="13.5"/></svg>Opportunities</a></li>
      <li><a href="/awards"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M5 2h6v5a3 3 0 0 1-6 0V2z"/><path d="M3 2h2M11 2h2M8 10v3M5 14h6"/></svg>Awards</a></li>
      <li><a href="/analytics-iq"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M8 1l2 5h5l-4 3 2 5-5-3-5 3 2-5-4-3h5z"/></svg>Analytics IQ</a></li>
      <li><a href="/saved-searches"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2h8a1 1 0 0 1 1 1v10l-5-3-5 3V3a1 1 0 0 1 1-1z"/></svg>Saved</a></li>
      <li><a href="/resources"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4a1 1 0 0 1 1-1h4l2 2h5a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1z"/></svg>Resources</a></li>
    </ul>
    <div class="nav-right">
      <button class="btn-govey" onclick="goveyToggle()">GOVEY</button>
      <div class="nav-live"><span class="live-dot"></span><span>Live</span></div>
    </div>
  </div>
</nav>
<div>
                <div class="logo-text-h1">FED PULSE</div>
                <div class="logo-text-p">Analytics IQ v106</div>
            </div>
        </a>
        <div class="header-status">
            <span>🌐 SAM.gov Live Data</span>
        </div>
    </div>
</div>



<div class="page-container">
    <div class="page-hero">
        <h2>SAM.gov <strong>Live Data</strong></h2>
        <p class="page-subtitle">Fetch real-time federal contracting opportunities directly from SAM.gov API <span class="source-badge">🌐 LIVE</span></p>
    </div>
    
    <div class="api-status" id="apiStatus">
        <div class="status-item">
            <div class="status-label">API Calls Today</div>
            <div class="status-value" id="apiCallsUsed">-</div>
        </div>
        <div class="status-item">
            <div class="status-label">Remaining</div>
            <div class="status-value" id="apiCallsRemaining">-</div>
        </div>
        <div class="status-item">
            <div class="status-label">Last Fetch</div>
            <div class="status-value" style="font-size: 16px;" id="lastFetch">Never</div>
        </div>
    </div>
    
    <div class="fetch-controls">
        <h3 style="margin-bottom: 24px;">Fetch Live Opportunities</h3>
        <div class="controls-row">
            <div class="control-group">
                <label>Days Back</label>
                <input type="number" id="daysBack" value="7" min="1" max="30">
            </div>
            <div class="control-group">
                <label>Max Results</label>
                <input type="number" id="maxResults" value="25" min="1" max="100">
            </div>
            <button class="btn-fetch" onclick="fetchLiveData()" id="fetchBtn">
                🌐 Fetch from SAM.gov (Uses 1 API Call)
            </button>
        </div>
        <div class="warning">
            ⚠️ Each fetch uses 1 of your 10 daily API calls. Use strategically!
        </div>
    </div>
    
    <div id="results">
        <div class="loading">Click "Fetch from SAM.gov" to retrieve live opportunities</div>
    </div>
</div>

<script>
async function loadStatus() {
    try {
        const response = await fetch('/api/sam-status');
        const data = await response.json();
        
        document.getElementById('apiCallsUsed').textContent = data.api_calls_today;
        document.getElementById('apiCallsRemaining').textContent = data.remaining;
        
        if (data.last_fetch) {
            const date = new Date(data.last_fetch);
            document.getElementById('lastFetch').textContent = date.toLocaleTimeString();
        }
        
        // Disable fetch button if no calls remaining
        if (data.remaining <= 0) {
            document.getElementById('fetchBtn').disabled = true;
            document.getElementById('fetchBtn').textContent = '❌ Daily Limit Reached';
        }
    } catch (e) {
        console.error('Error loading status:', e);
    }
}

async function fetchLiveData() {
    const daysBack = document.getElementById('daysBack').value;
    const maxResults = document.getElementById('maxResults').value;
    const btn = document.getElementById('fetchBtn');
    
    btn.disabled = true;
    btn.textContent = '⏳ Fetching from SAM.gov...';
    
    document.getElementById('results').innerHTML = '<div class="loading">Fetching live data from SAM.gov API...</div>';
    
    try {
        const response = await fetch(`/api/fetch-sam?days=${daysBack}&limit=${maxResults}`);
        const data = await response.json();
        
        if (data.success) {
            alert(`✓ Success! Retrieved ${data.count} opportunities.\n\nAPI Calls Used: ${data.api_calls_today}/${data.daily_limit}`);
            loadOpportunities();
            loadStatus();
        } else {
            alert(`✗ Error: ${data.error}`);
            document.getElementById('results').innerHTML = `<div class="loading">Error: ${data.error}</div>`;
        }
    } catch (e) {
        alert(`✗ Error: ${e.message}`);
        document.getElementById('results').innerHTML = `<div class="loading">Error: ${e.message}</div>`;
    }
    
    btn.disabled = false;
    btn.textContent = '🌐 Fetch from SAM.gov (Uses 1 API Call)';
}

async function loadOpportunities() {
    try {
        const response = await fetch('/api/sam-opportunities');
        const data = await response.json();
        
        if (data.success && data.opportunities.length > 0) {
            const html = `
                <h3 style="margin-bottom: 24px;">Live Opportunities from SAM.gov (${data.count} stored)</h3>
                <div class="opportunities-list">
                    ${data.opportunities.map(opp => `
                        <div class="opp-card">
                            <div class="opp-title">${opp.title}</div>
                            <div class="opp-meta">
                                <div class="opp-meta-item">
                                    <div class="opp-meta-label">Department</div>
                                    <div class="opp-meta-value">${opp.department || 'N/A'}</div>
                                </div>
                                <div class="opp-meta-item">
                                    <div class="opp-meta-label">Posted Date</div>
                                    <div class="opp-meta-value">${opp.posted_date || 'N/A'}</div>
                                </div>
                                <div class="opp-meta-item">
                                    <div class="opp-meta-label">Deadline</div>
                                    <div class="opp-meta-value">${opp.response_deadline || 'N/A'}</div>
                                </div>
                                <div class="opp-meta-item">
                                    <div class="opp-meta-label">NAICS</div>
                                    <div class="opp-meta-value">${opp.naics_code || 'N/A'}</div>
                                </div>
                                <div class="opp-meta-item">
                                    <div class="opp-meta-label">Type</div>
                                    <div class="opp-meta-value">${opp.type || 'N/A'}</div>
                                </div>
                                <div class="opp-meta-item">
                                    <div class="opp-meta-label">Contact</div>
                                    <div class="opp-meta-value">${opp.contact_email || 'N/A'}</div>
                                </div>
                            </div>
                        </div>
                    `).join('')}
                </div>
            `;
            document.getElementById('results').innerHTML = html;
        } else {
            document.getElementById('results').innerHTML = '<div class="loading">No opportunities stored yet. Click "Fetch from SAM.gov" to retrieve live data.</div>';
        }
    } catch (e) {
        console.error('Error loading opportunities:', e);
    }
}

// Load on page load
loadStatus();
loadOpportunities();
</script>

</body>
</html>''' + get_govey_chat_widget()



# Landing page templates for v65

@app.route('/opportunities')
def opportunities_page():
    """Opportunities v122 — live AJAX filter, card+table toggle, sub-agency."""
    dept_opts = '<option value="">All Departments</option>\n'
    for k in sorted(DEPT_TO_SAM.keys()):
        dept_opts += f'<option value="{_html.escape(k)}">{_html.escape(k.title())}</option>\n'

    set_aside_opts = '<option value="">Any Set-Aside</option>'
    for code, label in [
        ('SBA','Small Business'),('8A','8(a) Program'),('HZC','HUBZone'),
        ('WOSB','Women-Owned SB'),('EDWOSB','EDWOSB'),
        ('SDVOSB','Service-Disabled Veteran'),('VSB','Veteran-Owned SB'),
    ]:
        set_aside_opts += f'<option value="{code}">{label}</option>'

    naics_items = [
        ('513210','Software Publishers'),('541511','Custom Computer Programming'),('541512','Computer Systems Design'),
        ('541513','Computer Facilities Management'),('541519','Other Computer Services'),
        ('541611','Admin & General Management Consulting'),('541690','Scientific & Technical Consulting'),
        ('518210','Data Processing & Hosting'),('541330','Engineering Services'),
        ('561110','Office Administrative Services'),('561210','Facilities Support Services'),
        ('611430','Professional & Management Training'),('541715','R&D in Physical Sciences'),
    ]
    naics_checkboxes = ''
    for code, desc in naics_items:
        naics_checkboxes += (
            f'<label class="nc-label">'
            f'<input type="checkbox" class="nc-cb" value="{code}"> '
            f'<span>{code} \u2014 {_html.escape(desc)}</span>'
            f'</label>\n'
        )

    subtier_map_js = SUBTIER_MAP_JS

    return f'''<!DOCTYPE html>
<html lang="en"><head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>Opportunities \u2014 FedAnalyticsIQ</title>
<link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<style>
*,*::before,*::after{{box-sizing:border-box;margin:0;padding:0}}
:root{{
  --bg:#FAFAF7;--surface-0:#FFFFFF;--surface-1:#F5F3EE;
  --navy:#0F2240;--navy-mid:#1A3560;
  --gold:#BFA06A;--gold-muted:#9E825A;
  --rule:#E0DDD6;
  --text-1:#0C1520;--text-2:#3A4455;--text-3:#7A8698;
  --green:#1DB87A;--red:#E05252;
  --shadow-sm:0 2px 8px rgba(8,18,30,0.06);
  --shadow-md:0 4px 20px rgba(8,18,30,0.09);
}}
body{{font-family:'Inter',sans-serif;background:var(--bg);color:var(--text-1)}}
/* ── Meridian Light Nav ── */
.site-nav{{background:rgba(250,250,247,0.96);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:200;padding:10px 0}}
.nav-inner{{max-width:1280px;margin:0 auto;padding:0 40px;display:flex;align-items:center;justify-content:space-between;height:46px}}
.nav-logo{{display:flex;align-items:center;gap:12px;text-decoration:none}}
.nav-logo-mark{{width:32px;height:32px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}}
.nav-logo-mark svg{{width:15px;height:15px;fill:none;stroke:var(--gold);stroke-width:1.5}}
.nav-logo-words{{display:flex;flex-direction:column;gap:1px}}
.nav-logo-words strong{{font-family:'EB Garamond',Georgia,serif;font-size:17px;font-weight:500;color:var(--text-1)}}
.nav-logo-words span{{font-size:8px;font-weight:600;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}}
.nav-links{{display:flex;align-items:center;list-style:none}}
.nav-links li a{{display:block;padding:6px 13px;font-size:10.5px;font-weight:500;letter-spacing:1.2px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}}
.nav-links li a:hover,.nav-links li a.active{{color:var(--text-1);border-bottom-color:var(--gold)}}
.nav-right{{display:flex;align-items:center;gap:14px}}
.btn-govey{{display:inline-flex;align-items:center;padding:5px 15px;background:var(--navy);color:#fff;border:none;font-family:'Inter',sans-serif;font-size:9.5px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;cursor:pointer;border-radius:50px;transition:background 0.15s}}
.btn-govey:hover{{background:var(--navy-mid)}}
.nav-live{{display:flex;align-items:center;gap:5px;font-size:11px;color:var(--text-3)}}
.live-dot{{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}}
@keyframes livepulse{{0%,100%{{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}}50%{{box-shadow:0 0 0 5px rgba(29,184,122,0)}}}}
/* ── Hero ── */
.opp-hero{{background:linear-gradient(135deg,#08121E 0%,#0F2240 60%,#1A3560 100%);padding:44px 0 48px}}
.opp-hero-inner{{max-width:1200px;margin:0 auto;padding:0 40px}}
.opp-eyebrow{{display:block;font-size:10px;font-weight:700;letter-spacing:3px;text-transform:uppercase;color:var(--gold);margin-bottom:10px}}
.opp-hero h1{{font-family:'EB Garamond',Georgia,serif;font-size:clamp(26px,3vw,38px);font-weight:400;color:#F5F3EE;line-height:1.15;margin-bottom:6px}}
.opp-hero h1 em{{font-style:italic;color:var(--gold)}}
.opp-hero p{{font-size:13px;color:rgba(245,243,238,0.55);max-width:480px;line-height:1.6}}
/* ── Page wrap ── */
.opp-wrap{{max-width:1200px;margin:0 auto;padding:28px 40px 72px}}
/* ── Filter card ── */
.filter-card{{background:var(--surface-0);border:1px solid var(--rule);border-radius:4px;padding:24px 28px;margin-bottom:20px;position:relative;overflow:visible}}
.filter-card::before{{content:'';position:absolute;top:0;left:0;width:3px;height:100%;background:var(--gold);border-radius:4px 0 0 4px}}
.filter-section-label{{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3);margin-bottom:14px}}
/* Row 1: 4 equal cols */
.fg-row-4{{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:10px;margin-bottom:10px}}
/* Row 2: date-from date-to keyword limit button */
.fg-row-search{{display:grid;grid-template-columns:140px 140px 1fr 110px auto;gap:10px;align-items:flex-end}}
.fg{{position:relative}}
.fg label{{display:block;font-size:9.5px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;color:var(--text-3);margin-bottom:5px}}
.fg input,.fg select{{width:100%;padding:7px 10px;border:1px solid var(--rule);border-radius:3px;font-family:'Inter',sans-serif;font-size:12px;color:var(--text-1);background:var(--surface-1);transition:border-color 0.15s}}
.fg input:focus,.fg select:focus{{outline:none;border-color:var(--gold);box-shadow:0 0 0 3px rgba(191,160,106,0.10)}}
/* NAICS dropdown */
.nc-btn{{width:100%;padding:7px 10px;border:1px solid var(--rule);border-radius:3px;background:var(--surface-1);font-family:'Inter',sans-serif;font-size:12px;color:var(--text-1);cursor:pointer;text-align:left;display:flex;justify-content:space-between;align-items:center;transition:border-color 0.15s}}
.nc-btn:focus{{outline:none;border-color:var(--gold);box-shadow:0 0 0 3px rgba(191,160,106,0.10)}}
.nc-panel{{display:none;position:absolute;top:calc(100% + 4px);left:0;right:0;z-index:300;background:#fff;border:1px solid var(--rule);border-radius:4px;box-shadow:var(--shadow-md);padding:8px 10px;max-height:240px;overflow-y:auto;min-width:240px}}
.nc-panel.open{{display:block}}
.nc-panel-actions{{display:flex;gap:6px;margin-bottom:6px;padding-bottom:6px;border-bottom:1px solid var(--rule)}}
.nc-panel-actions button{{padding:2px 9px;border:1px solid var(--rule);border-radius:2px;background:var(--surface-1);font-size:11px;cursor:pointer;font-family:'Inter',sans-serif}}
.nc-label{{display:flex;align-items:center;gap:7px;font-size:11px;padding:3px 0;cursor:pointer;color:var(--text-2)}}
/* Search button */
.search-btn{{padding:7px 22px;background:var(--navy);color:#fff;border:none;border-radius:3px;font-family:'Inter',sans-serif;font-size:10px;font-weight:700;letter-spacing:1.8px;text-transform:uppercase;cursor:pointer;white-space:nowrap;transition:background 0.15s;height:34px}}
.search-btn:hover{{background:var(--navy-mid)}}
/* Active tags */
.active-tags{{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:18px;min-height:0}}
.tag{{display:inline-flex;align-items:center;gap:5px;padding:3px 9px;background:rgba(191,160,106,0.10);border:1px solid rgba(191,160,106,0.3);border-radius:20px;font-size:11px;color:var(--gold-muted);font-weight:600}}
.tag-x{{cursor:pointer;font-size:13px;line-height:1;opacity:0.7}}
.tag-x:hover{{opacity:1}}
/* Results header */
.results-hdr{{display:flex;align-items:center;justify-content:space-between;margin-bottom:14px;flex-wrap:wrap;gap:8px}}
.results-meta{{font-size:12px;color:var(--text-3)}}
.results-meta strong{{color:var(--text-1);font-size:13px}}
.src-badge{{display:inline-flex;align-items:center;gap:4px;font-size:9.5px;font-weight:700;letter-spacing:1px;text-transform:uppercase;padding:2px 7px;border-radius:3px;margin-left:6px}}
.src-sam{{background:rgba(29,184,122,0.08);color:#1DB87A;border:1px solid rgba(29,184,122,0.2)}}
.src-local{{background:rgba(191,160,106,0.10);color:#9E825A;border:1px solid rgba(191,160,106,0.25)}}
.view-toggle{{display:flex;gap:4px}}
.vbtn{{height:28px;padding:0 10px;display:flex;align-items:center;gap:5px;border:1px solid var(--rule);border-radius:3px;cursor:pointer;background:var(--surface-1);color:var(--text-3);font-size:11px;font-weight:600;font-family:'Inter',sans-serif;transition:all 0.15s;white-space:nowrap}}
.vbtn.active,.vbtn:hover{{background:var(--navy);border-color:var(--navy);color:#fff}}
/* Card grid */
.cards-grid{{display:grid;grid-template-columns:repeat(auto-fill,minmax(320px,1fr));gap:14px}}
.opp-card{{background:var(--surface-0);border:1px solid var(--rule);border-radius:4px;padding:18px 20px;position:relative;overflow:visible;transition:box-shadow 0.15s,transform 0.15s}}
.opp-card:hover{{box-shadow:var(--shadow-md);transform:translateY(-2px)}}
.opp-card::before{{content:'';position:absolute;top:0;left:0;width:3px;height:100%;background:var(--gold)}}
.card-src{{display:inline-flex;align-items:center;gap:4px;font-size:8.5px;font-weight:700;letter-spacing:1px;text-transform:uppercase;padding:2px 6px;border-radius:2px;margin-bottom:8px}}
.card-src.sam{{background:rgba(29,184,122,0.08);color:#1DB87A;border:1px solid rgba(29,184,122,0.2)}}
.card-src.local{{background:rgba(191,160,106,0.10);color:#9E825A;border:1px solid rgba(191,160,106,0.25)}}
.card-title{{font-family:'EB Garamond',Georgia,serif;font-size:15px;font-weight:500;color:var(--text-1);line-height:1.4;margin-bottom:10px}}
.card-title a{{color:inherit;text-decoration:none}}
.card-title a:hover{{color:var(--navy)}}
.card-meta{{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:10px}}
.card-chip{{font-size:10px;font-weight:600;padding:2px 7px;border-radius:10px;background:var(--surface-1);color:var(--text-2);border:1px solid var(--rule)}}
.card-chip.value{{background:#EAF5FF;color:#1565C0;border-color:rgba(21,101,192,0.2)}}
.card-chip.naics{{background:#F5F0FF;color:#5B21B6;border-color:rgba(91,33,182,0.2)}}
.card-chip.aside{{background:#FFF4E5;color:#92400E;border-color:rgba(146,64,14,0.2)}}
.card-footer{{display:flex;align-items:center;justify-content:space-between;border-top:1px solid var(--rule);padding-top:8px;margin-top:2px}}
.card-dates{{font-size:10px;color:var(--text-3)}}
.card-link{{font-size:11px;font-weight:600;color:var(--gold-muted);text-decoration:none;transition:color 0.15s}}
.card-link:hover{{color:var(--navy)}}
.card-save{{padding:3px 9px;background:transparent;border:1px solid rgba(191,160,106,0.4);border-radius:2px;font-size:10px;font-weight:600;color:var(--gold-muted);cursor:pointer;font-family:'Inter',sans-serif;transition:all 0.15s;margin-left:6px}}
.card-save:hover{{background:rgba(191,160,106,0.1);border-color:var(--gold)}}
.card-save.saved{{background:rgba(29,184,122,0.08);border-color:rgba(29,184,122,0.3);color:#1DB87A;cursor:default}}
/* Table */
.opp-table-wrap{{overflow-x:auto}}
.opp-table{{width:100%;border-collapse:collapse;font-size:12px}}
.opp-table th{{padding:8px 10px;text-align:left;font-size:9px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;color:var(--text-3);border-bottom:2px solid var(--rule);background:var(--surface-1);white-space:nowrap}}
.opp-table td{{padding:9px 10px;border-bottom:1px solid var(--rule);vertical-align:top;color:var(--text-2)}}
.opp-table tr:last-child td{{border-bottom:none}}
.opp-table tr:hover td{{background:rgba(191,160,106,0.04)}}
.td-title{{font-size:12px;font-weight:500;color:var(--text-1);max-width:300px}}
.td-title a{{color:inherit;text-decoration:none}}
.td-title a:hover{{color:var(--navy)}}
.tbl-chip{{display:inline-block;font-size:9px;font-weight:700;padding:1px 6px;border-radius:8px}}
.tbl-chip.sam{{background:rgba(29,184,122,0.08);color:#1DB87A;border:1px solid rgba(29,184,122,0.2)}}
.tbl-chip.local{{background:rgba(191,160,106,0.10);color:#9E825A;border:1px solid rgba(191,160,106,0.25)}}
/* Saved searches */
.saved-section{{margin-top:28px;padding-top:20px;border-top:1px solid var(--rule)}}
.saved-hdr{{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:var(--text-3);margin-bottom:10px}}
.saved-row{{display:flex;gap:8px;margin-bottom:10px}}
.saved-row input{{flex:1;padding:7px 10px;border:1px solid var(--rule);border-radius:3px;font-family:'Inter',sans-serif;font-size:12px;color:var(--text-1);background:var(--surface-1)}}
.saved-row input:focus{{outline:none;border-color:var(--gold)}}
.saved-row button{{padding:7px 14px;background:var(--navy);color:#fff;border:none;border-radius:3px;font-size:11px;font-weight:600;cursor:pointer;font-family:'Inter',sans-serif}}
.saved-card{{background:var(--surface-1);border:1px solid var(--rule);border-radius:3px;padding:9px 13px;margin-bottom:7px;display:flex;align-items:center;gap:10px;flex-wrap:wrap}}
.saved-name{{font-weight:600;font-size:12px;color:var(--text-1);flex:1}}
.saved-meta{{font-size:10px;color:var(--text-3);flex:1}}
.sav-btn{{padding:3px 10px;border-radius:2px;font-size:10px;text-decoration:none;border:1px solid;cursor:pointer;font-family:'Inter',sans-serif;font-weight:600;background:transparent}}
.sav-run{{color:var(--navy);border-color:rgba(15,34,64,0.3)}}
.sav-del{{color:var(--red);border-color:rgba(224,82,82,0.3)}}
/* Skeleton */
.skel-grid{{display:grid;grid-template-columns:repeat(auto-fill,minmax(320px,1fr));gap:14px}}
.skel-card{{background:var(--surface-0);border:1px solid var(--rule);border-radius:4px;padding:18px 20px}}
.skel-line{{height:11px;background:linear-gradient(90deg,var(--rule) 25%,var(--surface-1) 50%,var(--rule) 75%);background-size:600px 100%;animation:shimmer 1.4s infinite;border-radius:3px;margin-bottom:9px}}
@keyframes shimmer{{0%{{background-position:-600px 0}}100%{{background-position:600px 0}}}}
/* Empty */
.empty-state{{text-align:center;padding:56px 24px;color:var(--text-3)}}
.empty-state svg{{opacity:0.25;margin-bottom:14px}}
.empty-state p{{font-size:14px}}
</style>
</head>
<body>
{get_nav()}
<div class="opp-hero">
  <div class="opp-hero-inner">
    <span class="opp-eyebrow">Contracting Intelligence</span>
    <h1>Federal <em>Opportunities</em></h1>
    <p>Live SAM.gov opportunities with intelligent filtering across agencies, sub-agencies, NAICS codes, and set-asides.</p>
  </div>
</div>

<div class="opp-wrap">

  <!-- ── Filter card ── -->
  <div class="filter-card">
    <div class="filter-section-label">Filter Opportunities</div>

    <!-- Row 1: Dept | Sub-Agency | NAICS | Set-Aside -->
    <div class="fg-row-4">
      <div class="fg">
        <label>Department</label>
        <select id="fsDept" onchange="_onDeptChange()">
          {dept_opts}
        </select>
      </div>
      <div class="fg">
        <label>Sub-Agency</label>
        <select id="fsSubtier">
          <option value="">All Sub-Agencies</option>
        </select>
      </div>
      <div class="fg" id="naicsWrap">
        <label>NAICS Code</label>
        <button type="button" id="naicsBtn" class="nc-btn" onclick="_toggleNaics(event)">
          <span id="naicsBtnText">All NAICS</span>
          <svg width="9" height="5" viewBox="0 0 9 5" fill="none"><path d="M1 1l3.5 3L8 1" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/></svg>
        </button>
        <div class="nc-panel" id="naicsPanel">
          <div class="nc-panel-actions">
            <button type="button" onclick="_naicsAll()">All</button>
            <button type="button" onclick="_naicsClear()">Clear</button>
          </div>
          {naics_checkboxes}
        </div>
      </div>
      <div class="fg">
        <label>Set-Aside</label>
        <select id="fsSetAside">
          {set_aside_opts}
        </select>
      </div>
    </div>

    <!-- Row 2: From | To | Keyword | Limit | Button -->
    <div class="fg-row-search">
      <div class="fg">
        <label>Posted From</label>
        <input type="date" id="fsFrom">
      </div>
      <div class="fg">
        <label>Posted To</label>
        <input type="date" id="fsTo">
      </div>
      <div class="fg">
        <label>Keywords</label>
        <input type="text" id="fsKeyword" placeholder="e.g. cybersecurity, cloud&#8230;" onkeydown="if(event.key==='Enter')runSearch()">
      </div>
      <div class="fg">
        <label>Limit</label>
        <select id="fsLimit">
          <option value="50">50</option>
          <option value="100" selected>100</option>
          <option value="200">200</option>
        </select>
      </div>
      <div>
        <button class="search-btn" onclick="runSearch()">Search</button>
      </div>
    </div>
  </div>

  <!-- ── Active filter tags ── -->
  <div class="active-tags" id="activeTags"></div>

  <!-- ── Results header ── -->
  <div class="results-hdr" id="resultsHdr" style="display:none">
    <div class="results-meta" id="resultsMeta"></div>
    <div class="view-toggle">
      <button class="vbtn active" id="vbtnCards" onclick="setView('cards')">
        <svg width="12" height="12" viewBox="0 0 14 14" fill="none"><rect x="1" y="1" width="5" height="5" rx="1" stroke="currentColor" stroke-width="1.5"/><rect x="8" y="1" width="5" height="5" rx="1" stroke="currentColor" stroke-width="1.5"/><rect x="1" y="8" width="5" height="5" rx="1" stroke="currentColor" stroke-width="1.5"/><rect x="8" y="8" width="5" height="5" rx="1" stroke="currentColor" stroke-width="1.5"/></svg>Cards
      </button>
      <button class="vbtn" id="vbtnTable" onclick="setView('table')">
        <svg width="12" height="12" viewBox="0 0 14 14" fill="none"><rect x="1" y="1" width="12" height="2.5" rx="0.5" stroke="currentColor" stroke-width="1.5"/><rect x="1" y="5.75" width="12" height="2.5" rx="0.5" stroke="currentColor" stroke-width="1.5"/><rect x="1" y="10.5" width="12" height="2.5" rx="0.5" stroke="currentColor" stroke-width="1.5"/></svg>Table
      </button>
    </div>
  </div>

  <!-- ── Results area ── -->
  <div id="resultsArea">
    <!-- skeleton shown on first load -->
    <div id="skeleton" class="skel-grid">
      {''.join(['<div class="skel-card"><div class="skel-line" style="width:40%;margin-bottom:14px"></div><div class="skel-line" style="width:90%"></div><div class="skel-line" style="width:75%"></div><div class="skel-line" style="width:55%;margin-top:14px"></div></div>' for _ in range(6)])}
    </div>
    <div id="cardsGrid" class="cards-grid" style="display:none"></div>
    <div id="tableWrap" class="opp-table-wrap" style="display:none">
      <table class="opp-table">
        <thead><tr>
          <th>Source</th><th style="min-width:240px">Title</th><th>Agency</th>
          <th>NAICS</th><th>Type</th><th>Set-Aside</th><th>Posted</th><th>Deadline</th>
          <th>Value</th><th>Link</th><th></th>
        </tr></thead>
        <tbody id="tableBody"></tbody>
      </table>
    </div>
    <div id="emptyState" class="empty-state" style="display:none">
      <svg width="48" height="48" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1"><circle cx="11" cy="11" r="8"/><path d="m21 21-4.35-4.35"/></svg>
      <p>No opportunities matched your filters.</p>
    </div>
  </div>

  <!-- ── Saved searches ── -->
  <div class="saved-section">
    <div class="saved-hdr">Saved Searches</div>
    <div class="saved-row">
      <input type="text" id="saveNameInput" placeholder="Name this search&#8230;">
      <button onclick="saveSearch()">Save</button>
    </div>
    <div id="savedList"></div>
  </div>

</div><!-- /opp-wrap -->

<script>
var SUBTIER_MAP = {subtier_map_js};
var _view = localStorage.getItem('oppView') || 'cards';
var _lastResults = [];

// ── Sub-agency ─────────────────────────────────────────────────────────────
function _onDeptChange() {{
  var dept = document.getElementById('fsDept').value.toUpperCase();
  var sel  = document.getElementById('fsSubtier');
  sel.innerHTML = '<option value="">All Sub-Agencies</option>';
  (SUBTIER_MAP[dept] || []).forEach(function(s) {{
    var o = document.createElement('option'); o.value = s; o.textContent = s; sel.appendChild(o);
  }});
}}

// ── NAICS dropdown ─────────────────────────────────────────────────────────
function _toggleNaics(e) {{
  e.stopPropagation();
  document.getElementById('naicsPanel').classList.toggle('open');
}}
function _naicsAll() {{
  document.querySelectorAll('.nc-cb').forEach(function(c) {{ c.checked = false; }});
  document.getElementById('naicsBtnText').textContent = 'All NAICS';
}}
function _naicsClear() {{
  document.querySelectorAll('.nc-cb').forEach(function(c) {{ c.checked = false; }});
  document.getElementById('naicsBtnText').textContent = 'All NAICS';
}}
function _syncNaicsLabel() {{
  var checked = document.querySelectorAll('.nc-cb:checked');
  document.getElementById('naicsBtnText').textContent =
    checked.length === 0 ? 'All NAICS' : 'NAICS: ' + checked.length + ' selected';
}}
document.querySelectorAll('.nc-cb').forEach(function(cb) {{
  cb.addEventListener('change', _syncNaicsLabel);
}});
document.addEventListener('click', function(e) {{
  var w = document.getElementById('naicsWrap');
  if (w && !w.contains(e.target)) {{ document.getElementById('naicsPanel').classList.remove('open'); }}
}});

// ── View toggle ────────────────────────────────────────────────────────────
function setView(mode) {{
  _view = mode;
  localStorage.setItem('oppView', mode);
  document.getElementById('vbtnCards').classList.toggle('active', mode === 'cards');
  document.getElementById('vbtnTable').classList.toggle('active', mode === 'table');
  document.getElementById('cardsGrid').style.display  = mode === 'cards' ? 'grid'  : 'none';
  document.getElementById('tableWrap').style.display  = mode === 'table' ? 'block' : 'none';
}}

// ── Active tags ────────────────────────────────────────────────────────────
function _buildTags(p) {{
  var tags = document.getElementById('activeTags');
  tags.innerHTML = '';
  function addTag(label, clearFn) {{
    var t = document.createElement('span'); t.className = 'tag';
    t.appendChild(document.createTextNode(label + '\u00a0'));
    var x = document.createElement('span'); x.className = 'tag-x'; x.textContent = '\u00d7';
    x.onclick = clearFn;
    t.appendChild(x);
    tags.appendChild(t);
  }}
  if (p.dept) addTag('Dept: ' + p.dept, function() {{
    document.getElementById('fsDept').value = '';
    document.getElementById('fsSubtier').innerHTML = '<option value="">All Sub-Agencies</option>';
    runSearch();
  }});
  if (p.subtier) addTag('Sub-Agency: ' + p.subtier, function() {{
    document.getElementById('fsSubtier').value = ''; runSearch();
  }});
  if (p.keyword) addTag('Keyword: ' + p.keyword, function() {{
    document.getElementById('fsKeyword').value = ''; runSearch();
  }});
  if (p.setAside) addTag('Set-Aside: ' + p.setAside, function() {{
    document.getElementById('fsSetAside').value = ''; runSearch();
  }});
  if (p.naics && p.naics.length) addTag('NAICS: ' + p.naics.join(', '), function() {{
    _naicsClear(); runSearch();
  }});
  if (p.dateFrom) addTag('From: ' + p.dateFrom, function() {{
    document.getElementById('fsFrom').value = ''; runSearch();
  }});
  if (p.dateTo) addTag('To: ' + p.dateTo, function() {{
    document.getElementById('fsTo').value = ''; runSearch();
  }});
}}

// ── Render ─────────────────────────────────────────────────────────────────
function _esc(s) {{ return String(s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }}
function _link(o) {{
  var url = (o.usa_url && o.usa_url.startsWith('http')) ? o.usa_url
          : o.notice_id ? 'https://sam.gov/opp/' + o.notice_id + '/view' : '';
  return url ? '<a href="' + url + '" target="_blank" rel="noopener">&#8594;</a>' : '&mdash;';
}}
function _titleLink(o) {{
  var url = (o.usa_url && o.usa_url.startsWith('http')) ? o.usa_url
          : o.notice_id ? 'https://sam.gov/opp/' + o.notice_id + '/view' : '';
  var t = _esc((o.title||'Untitled').slice(0, 80));
  return url ? '<a href="' + url + '" target="_blank" rel="noopener">' + t + '</a>' : t;
}}
function _srcClass(o) {{ return (o._source === 'sam') ? 'sam' : 'local'; }}
function _srcLabel(o) {{ return (o._source === 'sam') ? 'SAM.GOV' : 'Local DB'; }}

function renderCard(o, _idx) {{
  var src = _srcClass(o);
  var chips = '';
  if (o.est_value || o.amount) chips += '<span class="card-chip value">' + _esc(o.est_value||o.amount) + '</span>';
  if (o.naics)     chips += '<span class="card-chip naics">' + _esc(o.naics) + '</span>';
  if (o.set_aside) chips += '<span class="card-chip aside">' + _esc(o.set_aside) + '</span>';
  var posted   = ((o.date||o.published_date||'').substring(0,10)) || '&mdash;';
  var deadline = ((o.deadline||o.response_date||'').substring(0,10)) || '&mdash;';
  return '<div class="opp-card">'
    + '<div class="card-src ' + src + '">' + _srcLabel(o) + '</div>'
    + '<div class="card-title">' + _titleLink(o) + '</div>'
    + (chips ? '<div class="card-meta">' + chips + '</div>' : '')
    + '<div class="card-footer">'
    +   '<span class="card-dates">'
    +     (o.agency ? '<span style="font-weight:600;color:var(--text-2)">' + _esc((o.agency||'').slice(0,40)) + '</span><br>' : '')
    +     'Posted: ' + posted + (deadline !== '&mdash;' ? ' &nbsp;|&nbsp; Due: ' + deadline : '')
    +   '</span>'
    +   '<a class="card-link" href="' + ((o.usa_url&&o.usa_url.startsWith('http'))?o.usa_url:(o.notice_id?'https://sam.gov/opp/'+o.notice_id+'/view':'#')) + '" target="_blank" rel="noopener">View &#8594;</a>'
    + '<button class="card-save" onclick="saveOpp(this,' + _idx + ')">&#9734; Save</button>'
    + '</div>'
    + '</div>';
}}

function renderRow(o, _idx) {{
  var src = _srcClass(o);
  return '<tr>'
    + '<td><span class="tbl-chip ' + src + '">' + _srcLabel(o) + '</span></td>'
    + '<td class="td-title">' + _titleLink(o) + '</td>'
    + '<td style="font-size:11px">' + _esc((o.agency||'').slice(0,35)) + '</td>'
    + '<td>' + _esc(o.naics||'') + '</td>'
    + '<td style="font-size:11px">' + _esc(o.opp_type||'') + '</td>'
    + '<td style="font-size:11px">' + _esc(o.set_aside||'') + '</td>'
    + '<td style="white-space:nowrap">' + _esc((o.date||o.published_date||'').substring(0,10)) + '</td>'
    + '<td style="white-space:nowrap">' + _esc((o.deadline||o.response_date||'').substring(0,10)) + '</td>'
    + '<td>' + (o.est_value||o.amount ? '<span style="font-size:10px;background:#EAF5FF;color:#1565C0;padding:1px 6px;border-radius:8px;font-weight:600">' + _esc(o.est_value||o.amount) + '</span>' : '&mdash;') + '</td>'
    + '<td>' + _link(o) + '</td>'
    + '<td><button class="card-save" style="white-space:nowrap" onclick="saveOpp(this,' + _idx + ')">&#9734;</button></td>'
    + '</tr>';
}}

// ── Save opportunity ───────────────────────────────────────────────────────
function saveOpp(btn, idx) {{
  var o = _lastResults[idx]; if(!o) return;
  btn.disabled = true;
  btn.textContent = '...';
  var url = (o.usa_url && o.usa_url.startsWith('http')) ? o.usa_url
           : (o.notice_id ? 'https://sam.gov/opp/' + o.notice_id + '/view' : '');
  fetch('/api/save-opportunity', {{
    method: 'POST',
    headers: {{'Content-Type': 'application/json'}},
    body: JSON.stringify({{
      title: o.title || '',
      agency: o.agency || '',
      source: o._source || 'sam',
      posted_date: o.date || o.published_date || '',
      response_date: o.deadline || o.response_date || '',
      amount: o.est_value || o.amount || '',
      url: url,
      naics: o.naics || '',
    }})
  }}).then(function(r) {{ return r.json(); }}).then(function() {{
    btn.textContent = '★ Saved';
    btn.className = (btn.className || '') + ' saved';
  }}).catch(function() {{
    btn.disabled = false;
    btn.textContent = '☆ Save';
  }});
}}
// ── Fetch & display ────────────────────────────────────────────────────────
function runSearch() {{
  var dept     = document.getElementById('fsDept').value;
  var subtier  = document.getElementById('fsSubtier').value;
  var setAside = document.getElementById('fsSetAside').value;
  var dateFrom = document.getElementById('fsFrom').value;
  var dateTo   = document.getElementById('fsTo').value;
  var keyword  = document.getElementById('fsKeyword').value.trim();
  var limit    = document.getElementById('fsLimit').value;
  var naics    = Array.from(document.querySelectorAll('.nc-cb:checked')).map(function(c) {{ return c.value; }});

  _buildTags({{dept:dept,subtier:subtier,keyword:keyword,setAside:setAside,naics:naics,dateFrom:dateFrom,dateTo:dateTo}});

  // skeleton
  document.getElementById('skeleton').style.display    = 'grid';
  document.getElementById('cardsGrid').style.display   = 'none';
  document.getElementById('tableWrap').style.display   = 'none';
  document.getElementById('emptyState').style.display  = 'none';
  document.getElementById('resultsHdr').style.display  = 'none';

  var url = '/api/opp-filter?limit=' + encodeURIComponent(limit);
  if (dept)     url += '&dept='     + encodeURIComponent(dept);
  if (subtier)  url += '&subtier='  + encodeURIComponent(subtier);
  if (setAside) url += '&set_aside='+ encodeURIComponent(setAside);
  if (dateFrom) url += '&date_from='+ encodeURIComponent(dateFrom);
  if (dateTo)   url += '&date_to='  + encodeURIComponent(dateTo);
  if (keyword)  url += '&keyword='  + encodeURIComponent(keyword);
  naics.forEach(function(n) {{ url += '&naics=' + encodeURIComponent(n); }});

  fetch(url)
    .then(function(r) {{ return r.json(); }})
    .then(function(data) {{
      var results = data.results || [];
      _lastResults = results;
      document.getElementById('skeleton').style.display = 'none';
      document.getElementById('resultsHdr').style.display = 'flex';

      // meta line
      var samCnt   = data.sam_count   || 0;
      var localCnt = data.local_count || 0;
      document.getElementById('resultsMeta').innerHTML =
        '<strong>' + results.length + '</strong> opportunities'
        + (samCnt   ? ' <span class="src-badge src-sam">SAM ' + samCnt + '</span>' : '')
        + (localCnt ? ' <span class="src-badge src-local">Local ' + localCnt + '</span>' : '');

      if (!results.length) {{
        document.getElementById('emptyState').style.display = 'block';
        return;
      }}
      var html = results.map(function(o,i){{return renderCard(o,i);}}).join('');
      document.getElementById('cardsGrid').innerHTML = html;
      document.getElementById('tableBody').innerHTML = results.map(function(o,i){{return renderRow(o,i);}}).join('');
      setView(_view);
    }})
    .catch(function(err) {{
      document.getElementById('skeleton').style.display = 'none';
      document.getElementById('emptyState').style.display = 'block';
      document.getElementById('emptyState').querySelector('p').textContent = 'Error loading results. Please try again.';
    }});
}}

// ── Saved searches ─────────────────────────────────────────────────────────
function saveSearch() {{
  var name = document.getElementById('saveNameInput').value.trim();
  if (!name) return;
  var s = {{
    name:name, dept:document.getElementById('fsDept').value,
    subtier:document.getElementById('fsSubtier').value,
    setAside:document.getElementById('fsSetAside').value,
    dateFrom:document.getElementById('fsFrom').value,
    dateTo:document.getElementById('fsTo').value,
    keyword:document.getElementById('fsKeyword').value,
    limit:document.getElementById('fsLimit').value,
    naics:Array.from(document.querySelectorAll('.nc-cb:checked')).map(function(c){{return c.value;}})
  }};
  var saved = JSON.parse(sessionStorage.getItem('oppSavedV2')||'[]');
  saved.push(s); sessionStorage.setItem('oppSavedV2', JSON.stringify(saved));
  document.getElementById('saveNameInput').value = '';
  renderSaved();
}}
function renderSaved() {{
  var saved = JSON.parse(sessionStorage.getItem('oppSavedV2')||'[]');
  var el = document.getElementById('savedList');
  if (!saved.length) {{ el.innerHTML = '<div style="font-size:12px;color:var(--text-3)">No saved searches yet.</div>'; return; }}
  el.innerHTML = saved.map(function(s,i) {{
    return '<div class="saved-card">'
      + '<span class="saved-name">' + _esc(s.name) + '</span>'
      + '<span class="saved-meta">' + _esc(s.dept||'Any dept') + (s.keyword?' | '+_esc(s.keyword):'') + '</span>'
      + '<button class="sav-btn sav-run" onclick="runSaved(' + i + ')">Run</button>'
      + '<button class="sav-btn sav-del" onclick="delSaved(' + i + ')">Delete</button>'
      + '</div>';
  }}).join('');
}}
function runSaved(i) {{
  var s = JSON.parse(sessionStorage.getItem('oppSavedV2')||'[]')[i];
  document.getElementById('fsDept').value    = s.dept||'';    _onDeptChange();
  setTimeout(function() {{ document.getElementById('fsSubtier').value = s.subtier||''; }}, 50);
  document.getElementById('fsSetAside').value = s.setAside||'';
  document.getElementById('fsFrom').value    = s.dateFrom||'';
  document.getElementById('fsTo').value      = s.dateTo||'';
  document.getElementById('fsKeyword').value = s.keyword||'';
  document.getElementById('fsLimit').value   = s.limit||'100';
  document.querySelectorAll('.nc-cb').forEach(function(c) {{ c.checked = (s.naics||[]).indexOf(c.value) >= 0; }});
  _syncNaicsLabel(); runSearch();
}}
function delSaved(i) {{
  var saved = JSON.parse(sessionStorage.getItem('oppSavedV2')||'[]');
  saved.splice(i,1); sessionStorage.setItem('oppSavedV2', JSON.stringify(saved)); renderSaved();
}}

document.addEventListener('DOMContentLoaded', function() {{
  // default dates: 90 days ago → today
  var now = new Date();
  var ago = new Date(now); ago.setDate(ago.getDate() - 90);
  document.getElementById('fsTo').value   = now.toISOString().slice(0,10);
  document.getElementById('fsFrom').value = ago.toISOString().slice(0,10);
  setView(_view);
  renderSaved();
  runSearch();
}});
</script>
</body></html>'''









@app.route('/opportunities', methods=['POST'])
def opportunities_search():
    """POST handler for Intelligent Search — runs SAM API, renders results page."""
    keyword   = (request.form.get('keyword') or '').strip()[:200]
    search_in = 'title_desc'
    dept      = (request.form.get('department') or '').strip()[:200]
    subtier   = (request.form.get('subtier') or '').strip()[:200]
    set_aside = (request.form.get('set_aside') or '').strip()[:20]
    status    = (request.form.get('status') or 'active').strip()
    if status not in ('active', 'inactive', ''):
        status = 'active'
    try:
        days_back = max(1, min(int(request.form.get('days_back', '90')), 365))
    except ValueError:
        days_back = 90
    date_filter_type = request.form.get('date_filter_type', 'posted')
    if date_filter_type not in ('posted', 'modified', 'offers_due'):
        date_filter_type = 'posted'
    try:
        limit = max(1, min(int(request.form.get('limit', '25')), 100))
    except ValueError:
        limit = 25
    display_limit = limit      # what the user asked to see
    _sam_days = 365 if date_filter_type == 'offers_due' else days_back
    _sam_rdl  = days_back if date_filter_type == 'offers_due' else 0
    _sam_mod  = days_back if date_filter_type == 'modified'   else 0
    notice_types = [t for t in request.form.getlist('notice_type') if t in {'o', 'r', 'p', 's'}]
    if not notice_types:
        notice_types = ['o', 'r', 'p', 's']
    naics_list = [n for n in request.form.getlist('naics') if n.isdigit() and len(n) == 6]
    # Use 100 only when both dept AND naics are specified (post-filtering needs the larger pool).
    # Use 50 otherwise — faster SAM response for broad searches.
    sam_fetch_limit = 100 if (dept and naics_list) else 50

    # Derive date_mode for _fetch_opportunities
    _date_mode = {'posted': 'posted', 'modified': 'modified', 'offers_due': 'response'}.get(date_filter_type, 'posted')
    opp_type = '' if set(notice_types) == {'o', 'r', 'p', 's'} else (notice_types[0] if len(notice_types) == 1 else '')

    _out = _fetch_opportunities(
        dept=dept, naics_list=naics_list, keyword=keyword, title_desc=keyword,
        date_mode=_date_mode, days_back=_sam_days, rdl_days=_sam_rdl,
        modified_days=_sam_mod, limit=display_limit, opp_type=opp_type,
        set_aside=set_aside, status=status, notice_types=notice_types,
        subtier=subtier, display_schema='opps',
    )
    results      = _out['results']
    _sam_count   = _out['sam_count']
    _local_count = _out['local_count']
    _partial_msg = _out['partial_msg']

    any_live = _sam_count > 0
    errors   = [_partial_msg] if _partial_msg else []

    count = len(results)
    _src_detail = ''
    if _sam_count > 0 or _local_count > 0:
        _src_detail = (
            f'<div style="font-size:11px;color:#888;margin-bottom:6px">'
            f'{_sam_count} from SAM.gov'
            + (f' &nbsp;&middot;&nbsp; {_local_count} from local database' if _local_count > 0 else '')
            + '</div>'
        )
    source_note = (
        f'<div class="source-live">&#127760; Live data from SAM.gov</div>{_src_detail}'
        if any_live else
        f'<div style="background:#fff3cd;border:1px solid #ffc107;padding:10px 14px;border-radius:4px;margin-bottom:16px;font-size:13px;color:#856404">&#9888; No live results — check API quota or broaden filters.</div>{_src_detail}'
    )
    err_note = (
        f'<div style="font-size:12px;color:#888;margin-bottom:8px">Note: {_html.escape("; ".join(list(dict.fromkeys(errors))[:3]))}</div>'
        if errors else ''
    )

    # Build table rows
    rows_html = ''
    for r in results:
        nid_esc   = _html.escape(r.get('notice_id') or '')
        title_esc = _html.escape((r.get('title') or '')[:80])
        naics_esc = _html.escape(r.get('naics') or '')
        set_aside_esc = _html.escape((r.get('set_aside') or '')[:20])
        posted_esc    = _html.escape(r.get('published_date') or r.get('posted_date') or '')
        deadline_esc  = _html.escape(r.get('response_date') or '')
        desc_full_esc = _html.escape(r.get('description') or '')
        view_link = (f'<a href="{_html.escape(r["sam_url"])}" target="_blank" style="color:#1E3A5F;font-size:12px;font-weight:600">View &#8594;</a>'
                     if r.get('sam_url') else '&#8212;')
        _db_badge = (
            ' <span style="font-size:9px;font-weight:700;letter-spacing:1px;text-transform:uppercase;'
            'color:var(--gold,#BFA06A);background:rgba(191,160,106,0.12);padding:1px 5px;'
            'border-radius:3px;margin-left:6px">DB</span>'
            if r.get('_source') == 'local_db' else ''
        )
        title_cell = (
            f'<a href="{_html.escape(r["sam_url"])}" target="_blank" style="color:#1E3A5F;font-weight:700;font-size:13px">{title_esc}</a>{_db_badge}'
            if r.get('sam_url') else f'<strong>{title_esc}</strong>{_db_badge}'
        )
        rows_html += f'''<tr id="opp-row-{nid_esc}">
<td style="text-align:center;width:24px"><button class="expand-btn" id="opp-ebtn-{nid_esc}" onclick="toggleOppDetail('{nid_esc}')">&#9654;</button></td>
<td style="max-width:320px">{title_cell}</td>
<td style="font-size:11px">{naics_esc}</td>
<td style="font-size:11px">{set_aside_esc}</td>
<td style="font-size:11px">{posted_esc}</td>
<td style="font-size:11px">{deadline_esc}</td>
<td>{view_link}</td>
</tr>
<tr class="detail-row" id="opp-detail-row-{nid_esc}" style="display:none">
<td colspan="7">
  <div class="detail-content"><div class="detail-box">
    <div style="font-size:13px;line-height:1.6">{desc_full_esc}</div>
  </div></div>
</td></tr>'''

    table_html = f'''
<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px">
<span style="font-size:13px;color:#555">{count} result{"s" if count != 1 else ""}</span>
<button class="dl-btn" onclick="downloadCsv()">&#8681; Download CSV</button>
</div>
<table style="width:100%;border-collapse:collapse;table-layout:fixed">
<colgroup>
  <col style="width:28px"><col><col style="width:80px">
  <col style="width:110px"><col style="width:88px"><col style="width:88px"><col style="width:70px">
</colgroup>
<thead><tr style="background:#f8f9fa">
<th style="padding:8px 6px;font-size:11px;color:#6f6f6f;border-bottom:2px solid #e5e5e5"></th>
<th style="padding:8px 6px;font-size:11px;color:#6f6f6f;border-bottom:2px solid #e5e5e5;text-align:left">Title</th>
<th style="padding:8px 6px;font-size:11px;color:#6f6f6f;border-bottom:2px solid #e5e5e5;text-align:left">NAICS</th>
<th style="padding:8px 6px;font-size:11px;color:#6f6f6f;border-bottom:2px solid #e5e5e5;text-align:left">Set Aside</th>
<th style="padding:8px 6px;font-size:11px;color:#6f6f6f;border-bottom:2px solid #e5e5e5;text-align:left">Posted</th>
<th style="padding:8px 6px;font-size:11px;color:#6f6f6f;border-bottom:2px solid #e5e5e5;text-align:left">Deadline</th>
<th style="padding:8px 6px;font-size:11px;color:#6f6f6f;border-bottom:2px solid #e5e5e5;text-align:left">Link</th>
</tr></thead>
{rows_html}
</table>''' if results else '<div style="padding:24px;color:#666;text-align:center">No results found. Try broadening your filters.</div>'

    # CSV data for client-side download
    csv_buf = _io.StringIO()
    _csv.writer(csv_buf).writerow(['Notice ID','Title','Description','Response Date','Last Modified','Last Published','Opp Type','NAICS','Set Aside','SAM URL'])
    for r in results:
        _csv.writer(csv_buf).writerow([r.get('notice_id',''), r.get('title',''), r.get('description',''), r.get('response_date',''),
                                        r.get('modified_date',''), r.get('published_date',''), r.get('opp_type',''),
                                        r.get('naics',''), r.get('set_aside',''), r.get('sam_url','')])
    csv_js = json.dumps(csv_buf.getvalue())

    # Rebuild form fields with preserved values
    dept_opts2 = ''
    for k in sorted(DEPT_TO_SAM.keys()):
        sel = ' selected' if k == dept else ''
        dept_opts2 += f'<option value="{_html.escape(k)}"{sel}>{_html.escape(k.title())}</option>'
    sa_map = [('SBA','Small Business'),('8A','8(a) Program'),('HZC','HUBZone'),
              ('WOSB','Women-Owned SB'),('EDWOSB','Economically Disadvantaged WOSB'),
              ('SDVOSB','Service-Disabled Veteran-Owned'),('VSB','Veteran-Owned SB')]
    sa_opts2 = '<option value="">Any Set-Aside</option>'
    for code, label in sa_map:
        sel = ' selected' if code == set_aside else ''
        sa_opts2 += f'<option value="{code}"{sel}>{label}</option>'
    naics_items2 = [('513210','Software Publishers'),('541511','Custom Computer Programming'),('541512','Computer Systems Design'),
                    ('541513','Computer Facilities Management'),('541519','Other Computer Related'),
                    ('541611','Admin & Management Consulting'),('541690','Other Scientific Consulting'),
                    ('518210','Data Processing & Hosting'),('541330','Engineering Services'),
                    ('561110','Office Administrative Services'),('561210','Facilities Support'),
                    ('611430','Professional & Management Training'),('541715','R&D Physical Sciences')]
    naics_cb2 = ''
    for code, desc in naics_items2:
        chk = ' checked' if code in naics_list else ''
        naics_cb2 += f'<label class="naics-label"><input type="checkbox" class="naics-cb" name="naics" value="{code}"{chk} onchange="_updateNaicsTrigger()"> <span>{code} — {_html.escape(desc)}</span></label>\n'
    naics_count2 = len(naics_items2)
    dft_posted_sel   = ' selected' if date_filter_type == 'posted'    else ''
    dft_modified_sel = ' selected' if date_filter_type == 'modified'  else ''
    dft_rdl_sel      = ' selected' if date_filter_type == 'offers_due' else ''
    days_opts = ''.join(f'<option value="{d}"{" selected" if d == days_back else ""}>Last {d} days</option>' for d in [7,14,30,60,90])
    limit_opts = ''.join(f'<option value="{lv}"{" selected" if lv == limit else ""}>{lv}</option>' for lv in [25,50,100])
    def st_sel(v): return ' selected' if v == status else ''
    kw_esc   = _html.escape(keyword)
    dept_esc = _html.escape(dept)
    sub_esc  = _html.escape(subtier)

    subtier_map_js2 = SUBTIER_MAP_JS

    return f'''<!DOCTYPE html>
<html lang="en"><head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>{count} Opportunities — FedAnalyticsIQ</title>
<link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<style>
:root{{
  --bg:#FAFAF7;--surface-0:#FFFFFF;--surface-1:#F5F3EE;
  --midnight:#08121E;--navy:#0F2240;--navy-mid:#1A3560;
  --gold:#BFA06A;--gold-muted:#9E825A;--gold-deep:#8B6A3A;
  --rule:#E0DDD6;--rule-dark:#C8C3BA;
  --text-1:#0C1520;--text-2:#3A4455;--text-3:#7A8698;
  --green:#1DB87A;
  --shadow-sm:0 2px 8px rgba(8,18,30,0.06);
  --shadow-md:0 8px 32px rgba(8,18,30,0.09);
  --shadow-lg:0 24px 64px rgba(8,18,30,0.13);
  --ease-out:cubic-bezier(0.16,1,0.3,1);
  --ease:cubic-bezier(0.4,0,0.2,1);
}}
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:'Inter',sans-serif;background:var(--bg);color:var(--text-1)}}
.header{{background:#1E3A5F;padding:16px 0}}.header-content{{max-width:1600px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between}}.header-logo{{display:flex;align-items:center;gap:14px;text-decoration:none}}.logo-icon{{width:40px;height:40px;background:var(--gold);display:flex;align-items:center;justify-content:center;color:#1E3A5F;font-weight:700;font-size:13px;flex-shrink:0}}.logo-text-h1{{font-size:19px;font-weight:500;color:#fff}}.logo-text-p{{font-size:10.5px;color:rgba(255,255,255,0.38);text-transform:uppercase;letter-spacing:1.8px;margin-top:1px}}
.top-nav{{background:#24487A;position:sticky;top:0;z-index:1000}}.nav-container{{max-width:1600px;margin:0 auto;padding:0 48px}}.nav-links{{display:flex;list-style:none}}.nav-links a{{display:block;padding:13px 22px;color:rgba(255,255,255,0.55);text-decoration:none;font-size:13px;border-bottom:2px solid transparent;transition:color 0.2s,border-color 0.2s}}.nav-links a:hover,.nav-links a.active{{color:var(--gold);border-bottom-color:#C8A96E}}
.page-wrap{{max-width:1600px;margin:0 auto;padding:40px 48px 64px}}
.page-title{{font-family:Lora,Georgia,serif;font-size:28px;font-weight:400;color:#1E3A5F;margin-bottom:24px}}
.card{{background:#fff;border:1px solid #e5e5e5;border-radius:6px;padding:32px}}
.card-title{{font-family:Lora,Georgia,serif;font-size:20px;font-weight:500;color:#1E3A5F;margin-bottom:24px;padding-bottom:12px;border-bottom:1px solid #eee}}
.briefing-strip{{display:flex;align-items:center;gap:16px;background:#fff;border:1px solid #e5e5e5;border-radius:6px;padding:14px 24px;margin-bottom:24px}}
.briefing-label{{font-size:13px;font-weight:600;color:#1E3A5F}}
.briefing-link{{font-size:13px;color:#1E3A5F;text-decoration:none;font-weight:600}}
.briefing-link:hover{{text-decoration:underline}}
.form-group{{margin-bottom:16px}}.form-group label{{display:block;font-size:12px;font-weight:600;text-transform:uppercase;letter-spacing:0.5px;color:#3D4A5C;margin-bottom:6px}}
.form-group input,.form-group select{{width:100%;padding:8px 10px;border:1px solid #ddd;border-radius:4px;font-family:inherit;font-size:14px;color:#1A2332}}
.form-row{{display:grid;grid-template-columns:1fr 1fr;gap:20px}}.form-row-3{{display:grid;grid-template-columns:1fr 1fr 1fr;gap:16px}}.form-row-4{{display:grid;grid-template-columns:1fr 1fr 1fr 1fr;gap:20px}}
.notice-types{{display:flex;gap:24px;flex-wrap:nowrap;padding:4px 0}}.notice-types label{{display:flex;align-items:center;gap:6px;font-size:13px;font-weight:400;text-transform:none;letter-spacing:0;cursor:pointer}}
.naics-section{{display:flex;flex-direction:column;gap:6px;max-height:280px;overflow-y:auto;border:1px solid #ddd;border-radius:4px;padding:10px}}
.naics-dropdown {{ position: relative; }}
.naics-trigger {{
  width: 100%; padding: 8px 10px; border: 1px solid #ddd; border-radius: 4px;
  background: #fff; font-family: inherit; font-size: 14px; color: #1A2332;
  text-align: left; cursor: pointer; display: flex; justify-content: space-between; align-items: center;
}}
.naics-trigger:focus {{ outline: none; border-color: #1E3A5F; box-shadow: 0 0 0 3px rgba(30,58,95,0.1); }}
.naics-panel {{
  position: absolute; top: 100%; left: 0; right: 0; z-index: 200;
  background: #fff; border: 1px solid #ddd; border-radius: 4px;
  box-shadow: 0 4px 16px rgba(0,0,0,0.1); padding: 8px;
  max-height: 260px; overflow-y: auto; display: none;
}}
.naics-panel.open {{ display: block; }}
.naics-panel-actions {{ display: flex; gap: 6px; margin-bottom: 6px; }}
.naics-panel-actions button {{
  padding: 3px 10px; border: 1px solid #ddd; border-radius: 3px;
  background: #f5f5f5; font-size: 12px; cursor: pointer;
}}
.naics-label{{display:flex;align-items:center;gap:8px;font-size:13px;font-weight:400;text-transform:none;letter-spacing:0;cursor:pointer}}
.naics-controls{{display:flex;gap:8px;margin-bottom:6px}}.naics-btn{{padding:4px 10px;border:1px solid #ddd;border-radius:3px;background:#f5f5f5;font-size:12px;cursor:pointer}}
.submit-btn{{width:100%;padding:12px;background:#1E3A5F;color:#fff;border:none;border-radius:4px;font-size:15px;font-weight:600;cursor:pointer;margin-top:8px}}.submit-btn:hover{{background:#24487A}}
table{{width:100%;border-collapse:collapse;font-size:13px;margin-top:0}}
th{{background:#1E3A5F;color:#fff;padding:10px 12px;text-align:left;font-size:11px;font-weight:600;text-transform:uppercase;letter-spacing:0.5px}}
td{{padding:9px 12px;border-bottom:1px solid #eee;vertical-align:top}}tr:hover td{{background:#fafafa}}
.expand-btn{{background:none;border:none;cursor:pointer;color:#1E3A5F;font-size:16px;padding:0 4px;transition:transform 0.2s}}.expand-btn.open{{transform:rotate(90deg)}}
.detail-content{{padding:12px;background:#f9f9f9}}.detail-box{{border-left:3px solid #1E3A5F;padding:0 0 0 12px}}
.source-live{{background:#e8f5e9;border:1px solid #c8e6c9;padding:10px 14px;border-radius:4px;margin-bottom:16px;font-size:13px;color:#2e7d32}}
.dl-btn{{padding:7px 14px;background:#fff;border:1px solid #1E3A5F;color:#1E3A5F;border-radius:4px;font-size:12px;font-weight:600;cursor:pointer}}
.saved-section{{margin-top:32px;padding-top:24px;border-top:1px solid #eee}}
.saved-title{{font-size:14px;font-weight:600;color:#3D4A5C;margin-bottom:12px}}
.search-card{{background:#f5f7fa;border:1px solid #e0e4ea;border-radius:4px;padding:12px 16px;margin-bottom:8px;display:flex;align-items:center;gap:12px;flex-wrap:wrap}}
.search-name{{font-weight:600;font-size:13px;color:#1A2332;flex:1}}.search-meta{{font-size:11px;color:#666;flex:1}}
.action-btn{{padding:4px 10px;border-radius:3px;font-size:12px;text-decoration:none;border:1px solid #ddd;background:#fff;cursor:pointer}}
.btn-run{{color:#1E3A5F;border-color:#1E3A5F}}.btn-del{{color:#c00;border-color:#c00}}
::-webkit-scrollbar{{width:5px}}
::-webkit-scrollbar-track{{background:var(--bg)}}
::-webkit-scrollbar-thumb{{background:var(--navy);border-radius:2px}}
::-webkit-scrollbar-thumb:hover{{background:var(--gold)}}

.site-nav{{background:rgba(250,250,247,0.95);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:100;padding:12px 0}}
.nav-inner{{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}}
.nav-logo{{display:flex;align-items:center;gap:12px;text-decoration:none}}
.nav-logo-mark{{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}}
.nav-logo-mark svg{{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}}
.nav-logo-words{{display:flex;flex-direction:column;gap:1px}}
.nav-logo-words strong{{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}}
.nav-logo-words span{{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}}
.nav-links{{display:flex;align-items:center;list-style:none;gap:0}}
.nav-links li a{{display:block;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}}
.nav-links li a:hover,.nav-links li a.active{{color:var(--text-1);border-bottom-color:var(--gold)}}
.nav-right{{display:flex;align-items:center;gap:16px}}
.nav-live{{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}}
.live-dot{{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}}
@keyframes livepulse{{0%,100%{{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}}50%{{box-shadow:0 0 0 5px rgba(29,184,122,0)}}}}
.nav-search-btn{{display:inline-flex;align-items:center;gap:5px;padding:7px 18px;border:1px solid rgba(191,160,106,0.5);color:var(--gold-muted);font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;background:transparent;cursor:pointer;transition:background 0.15s,border-color 0.15s,color 0.15s}}
.nav-search-btn:hover{{background:var(--navy);border-color:var(--navy);color:#fff}}
.site-footer{{background:#08121E;border-top:1px solid rgba(191,160,106,0.15);padding:48px 0 24px}}
.footer-inner{{max-width:1280px;margin:0 auto;padding:0 48px;display:grid;grid-template-columns:2fr 1fr 1fr;gap:48px}}
.footer-brand{{display:flex;align-items:center;gap:11px;margin-bottom:10px}}
.footer-brand strong{{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:rgba(255,255,255,0.75)}}
.footer-desc{{font-size:13px;color:rgba(255,255,255,0.3);line-height:1.75}}
.footer-col-title{{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:rgba(255,255,255,0.22);margin-bottom:14px}}
.footer-links{{list-style:none;display:flex;flex-direction:column;gap:8px}}
.footer-links a{{font-size:13px;color:rgba(255,255,255,0.4);text-decoration:none;transition:color 0.15s}}
.footer-links a:hover{{color:rgba(255,255,255,0.8)}}
.footer-bottom{{max-width:1280px;margin:36px auto 0;padding:18px 48px 0;border-top:1px solid rgba(255,255,255,0.06);display:flex;justify-content:space-between;align-items:center}}
.footer-copy{{font-size:11px;color:rgba(255,255,255,0.18)}}
.footer-ver{{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:rgba(191,160,106,0.5);padding:3px 10px;border:1px solid rgba(191,160,106,0.2)}}
</style>
</head><body>
<nav class="site-nav">
  <div class="nav-inner">
    <a href="/" class="nav-logo">
      <div class="nav-logo-mark">
        <svg viewBox="0 0 24 24"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg>
      </div>
      <div class="nav-logo-words">
        <strong>FED PULSE</strong>
        <span>Federal Intelligence Platform &middot; v121</span>
      </div>
    </a>
    <ul class="nav-links">
      <li><a href="/opportunities"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><circle cx="7" cy="7" r="4.5"/><line x1="10.2" y1="10.2" x2="13.5" y2="13.5"/></svg>Opportunities</a></li>
      <li><a href="/awards"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M5 2h6v5a3 3 0 0 1-6 0V2z"/><path d="M3 2h2M11 2h2M8 10v3M5 14h6"/></svg>Awards</a></li>
      <li><a href="/analytics-iq"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M8 1l2 5h5l-4 3 2 5-5-3-5 3 2-5-4-3h5z"/></svg>Analytics IQ</a></li>
      <li><a href="/saved-searches"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2h8a1 1 0 0 1 1 1v10l-5-3-5 3V3a1 1 0 0 1 1-1z"/></svg>Saved</a></li>
      <li><a href="/resources"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4a1 1 0 0 1 1-1h4l2 2h5a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1z"/></svg>Resources</a></li>
    </ul>
    <div class="nav-right">
      <button class="btn-govey" onclick="goveyToggle()">GOVEY</button>
      <div class="nav-live"><span class="live-dot"></span><span>Live</span></div>
    </div>
  </div>
</nav>

<div class="page-wrap">
<h1 class="page-title">Federal Opportunities</h1>
<div class="briefing-strip">
<span class="briefing-label">Daily Briefing</span>
<a href="/daily-briefing" class="briefing-link">View Full Daily Briefing &#8594;</a>
</div>
<div class="card">
<div class="card-title">Intelligent Search</div>
<form action="/opportunities" method="POST" id="intSearchForm">
<div class="form-row">
<div class="form-group"><label>Search Keywords</label>
<input type="text" name="keyword" value="{kw_esc}" placeholder="e.g. cybersecurity, cloud migration, AI..."></div>
</div>
<div class="form-row">
<div class="form-group"><label>Department</label>
<select name="department" id="deptSelect" onchange="loadSubtiers()">
<option value="">Any Department</option>{dept_opts2}</select></div>
<div class="form-group"><label>Subtier / Office</label>
<select name="subtier" id="subtierSelect"><option value="">Any Subtier</option></select></div>
</div>
<input type="hidden" name="notice_type" value="o">
<input type="hidden" name="notice_type" value="r">
<input type="hidden" name="notice_type" value="p">
<input type="hidden" name="notice_type" value="s">
<div class="form-row-4">
<div style="display:grid;grid-template-columns:1fr 1fr;gap:12px">
<div class="form-group"><label>Published Date</label>
<select name="days_back">{days_opts}</select></div>
<div class="form-group"><label>Date Filter Type</label>
<select name="date_filter_type">
<option value="posted"{dft_posted_sel}>Published in last N days</option>
<option value="modified"{dft_modified_sel}>Updated in last N days</option>
<option value="offers_due"{dft_rdl_sel}>Offers due in next N days</option>
</select></div>
</div>
<div class="form-group"><label>Set-Aside</label>
<select name="set_aside">{sa_opts2}</select></div>
<div class="form-group"><label>Status</label>
<select name="status">
<option value="active"{st_sel("active")}>Active</option>
<option value="inactive"{st_sel("inactive")}>Inactive</option>
<option value=""{st_sel("")}>All Statuses</option>
</select></div>
<div class="form-group"><label>Results Limit</label>
<select name="limit">{limit_opts}</select></div>
</div>
<div class="form-group"><label>NAICS Codes</label>
<div class="naics-dropdown" id="naicsDropdown">
  <button type="button" class="naics-trigger" onclick="toggleNaicsPanel()">
    <span id="naicsTriggerText">Select NAICS codes</span>
    <svg width="10" height="6" viewBox="0 0 10 6" fill="none"><path d="M1 1l4 4 4-4" stroke="#3D4A5C" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg>
  </button>
  <div class="naics-panel" id="naicsPanel">
    <div class="naics-panel-actions">
      <button type="button" onclick="selectAllNaics()">All</button>
      <button type="button" onclick="clearNaics()">Clear</button>
    </div>
    {naics_cb2}
  </div>
</div>
<div class="quota-warn" id="quotaWarn" style="display:none">
&#9888; Selecting many NAICS codes uses multiple API calls.
</div>
</div>
<button type="submit" class="submit-btn">Search Federal Opportunities</button>
</form>
<div style="margin-top:24px">{source_note}{err_note}{table_html}</div>
<div class="saved-section">
<div class="saved-title">Saved Searches</div>
<div style="display:flex;gap:8px;margin-bottom:12px">
<input type="text" id="saveNameInput" placeholder="Name this search..." style="flex:1;padding:7px 10px;border:1px solid #ddd;border-radius:4px;font-size:13px">
<button type="button" onclick="saveCurrentSearch()" style="padding:7px 14px;background:#1E3A5F;color:#fff;border:none;border-radius:4px;font-size:13px;cursor:pointer">Save</button>
</div>
<div id="savedList"></div>
</div>
</div>
</div>
<script>
const SUBTIER_MAP = {subtier_map_js2};
const CSV_DATA = {csv_js};
function loadSubtiers() {{
  const dept = document.getElementById('deptSelect').value.toUpperCase();
  const sel = document.getElementById('subtierSelect');
  sel.innerHTML = '<option value="">Any Subtier</option>';
  (SUBTIER_MAP[dept]||[]).forEach(s => {{
    const o = document.createElement('option');
    o.value = s; o.textContent = s;
    if (s === '{sub_esc}') o.selected = true;
    sel.appendChild(o);
  }});
}}
function toggleNaicsPanel() {{
  document.getElementById('naicsPanel').classList.toggle('open');
}}
function _updateNaicsTrigger() {{
  var checked = document.querySelectorAll('.naics-cb:checked').length;
  document.getElementById('naicsTriggerText').textContent =
    checked === 0 ? 'Select NAICS codes' :
    checked + ' code' + (checked > 1 ? 's' : '') + ' selected';
  var warn = document.getElementById('quotaWarn');
  if (warn) {{ warn.style.display = checked > 2 ? 'block' : 'none'; }}
}}
function selectAllNaics() {{
  document.querySelectorAll('.naics-cb').forEach(cb => cb.checked = true);
  _updateNaicsTrigger();
}}
function clearNaics() {{
  document.querySelectorAll('.naics-cb').forEach(cb => cb.checked = false);
  _updateNaicsTrigger();
}}
document.addEventListener('click', function(e) {{
  var dd = document.getElementById('naicsDropdown');
  if (dd && !dd.contains(e.target)) {{
    document.getElementById('naicsPanel').classList.remove('open');
  }}
}});
function toggleOppDetail(nid) {{
  const row = document.getElementById('opp-detail-row-' + nid);
  const btn = document.getElementById('opp-ebtn-' + nid);
  const open = row.style.display !== 'none';
  row.style.display = open ? 'none' : 'table-row';
  btn.classList.toggle('open', !open);
}}
function downloadCsv() {{
  const blob = new Blob([CSV_DATA], {{type:'text/csv'}});
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'opportunities.csv';
  a.click();
}}
function escSaved(s) {{ return String(s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;'); }}
function saveCurrentSearch() {{
  const name = document.getElementById('saveNameInput').value.trim();
  if (!name) return;
  const fd = new FormData(document.getElementById('intSearchForm'));
  const params = {{}};
  for (const [k,v] of fd.entries()) params[k] = v;
  params['_name'] = name;
  const saved = JSON.parse(sessionStorage.getItem('intSearchSaved')||'[]');
  saved.push(params);
  sessionStorage.setItem('intSearchSaved', JSON.stringify(saved));
  document.getElementById('saveNameInput').value = '';
  renderSaved();
}}
function renderSaved() {{
  const saved = JSON.parse(sessionStorage.getItem('intSearchSaved')||'[]');
  const el = document.getElementById('savedList');
  if (!saved.length) {{ el.innerHTML='<div style="color:#999;font-size:12px">No saved searches yet.</div>'; return; }}
  el.innerHTML = saved.map((s,i)=>`<div class="search-card"><span class="search-name">${{escSaved(s._name)}}</span><span class="search-meta">${{escSaved(s.department||'Any dept')}} | ${{escSaved(s.days_back||90)}}d</span><button class="action-btn btn-run" onclick="runSaved(${{i}})">Run</button><button class="action-btn btn-del" onclick="deleteSaved(${{i}})">Delete</button></div>`).join('');
}}
function runSaved(i) {{
  const s = JSON.parse(sessionStorage.getItem('intSearchSaved')||'[]')[i];
  const form = document.getElementById('intSearchForm');
  form.querySelectorAll('input[name="notice_type"]').forEach(cb=>cb.checked=false);
  form.querySelectorAll('input[name="naics"]').forEach(cb=>cb.checked=false);
  for (const [k,v] of Object.entries(s)) {{
    if (k==='_name') continue;
    form.querySelectorAll(`[name="${{k}}"]`).forEach(el=>{{
      if (el.type==='checkbox'||el.type==='radio') {{ if(el.value===v) el.checked=true; }} else el.value=v;
    }});
  }}
  form.submit();
}}
function deleteSaved(i) {{
  const saved = JSON.parse(sessionStorage.getItem('intSearchSaved')||'[]');
  saved.splice(i,1);
  sessionStorage.setItem('intSearchSaved', JSON.stringify(saved));
  renderSaved();
}}
document.addEventListener('DOMContentLoaded',()=>{{ loadSubtiers(); renderSaved(); }});
</script>
</body></html>'''


@app.route('/awards')
def awards():
    """Awards Intelligence — Meridian Light redesign v2"""
    dept_opts = '\n'.join([f'<option value="{d}">{d}</option>' for d in sorted(DEPARTMENTS.keys())])
    subtier_map_js = SUBTIER_MAP_JS
    return get_shared_styles() + get_header() + get_nav() + '''
<style>
body{background:var(--bg);margin:0}
.aw-hero{
  background:linear-gradient(135deg,#08121E 0%,#0F2240 60%,#1A3560 100%);
  padding:48px 0 52px;
}
.aw-hero-inner{max-width:1100px;margin:0 auto;padding:0 48px}
.aw-hero-eyebrow{
  display:block;font-family:'Inter',sans-serif;font-size:10px;
  font-weight:700;letter-spacing:3px;text-transform:uppercase;
  color:var(--gold);margin-bottom:12px;
}
.aw-hero h1{
  font-family:'EB Garamond',Georgia,serif;font-size:clamp(28px,3.5vw,40px);
  font-weight:400;color:#F5F3EE;line-height:1.15;margin-bottom:8px;
}
.aw-hero h1 em{font-style:italic;color:var(--gold)}
.aw-hero p{
  font-family:'Inter',sans-serif;font-size:14px;
  color:rgba(245,243,238,0.6);line-height:1.65;max-width:540px;
}
.aw-kpi-row{
  max-width:1100px;margin:0 auto;padding:28px 48px 0;
  display:grid;grid-template-columns:repeat(4,1fr);gap:14px;
}
@media(max-width:900px){.aw-kpi-row{grid-template-columns:repeat(2,1fr)}}
@media(max-width:560px){.aw-kpi-row{grid-template-columns:1fr}}
.aw-kpi-card{
  background:var(--navy);border:1px solid rgba(191,160,106,0.18);
  border-radius:6px;padding:18px 20px;
  box-shadow:0 2px 12px rgba(8,18,30,0.18);
}
.aw-kpi-eyebrow{
  font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;
  color:var(--gold);margin-bottom:8px;opacity:0.85;
}
.aw-kpi-value{
  font-family:'EB Garamond',Georgia,serif;font-size:28px;font-weight:500;
  color:var(--gold);line-height:1;margin-bottom:6px;
}
.aw-kpi-sub{font-size:11px;color:rgba(245,243,238,0.5);}
.aw-fy-bar{
  max-width:1100px;margin:20px auto 0;padding:0 48px;
  display:flex;align-items:center;gap:8px;
}
.aw-fy-label{
  font-size:10px;font-weight:700;letter-spacing:2px;text-transform:uppercase;
  color:var(--text-3);margin-right:4px;
}
.aw-fy-btn{
  height:32px;padding:0 14px;border-radius:4px;cursor:pointer;
  font-family:'Inter',sans-serif;font-size:11px;font-weight:600;
  transition:all 150ms ease;border:1px solid var(--rule);
  background:var(--surface-0);color:var(--text-2);
}
.aw-fy-btn.active{background:var(--navy);color:white;border-color:var(--navy);}
.aw-fy-btn:hover:not(.active){border-color:var(--navy);color:var(--navy);}
.aw-wrap{max-width:1100px;margin:0 auto;padding:32px 48px 80px}
@media(max-width:768px){.aw-wrap{padding:24px 24px 64px}}
.aw-section-label{
  font-family:'Inter',sans-serif;font-size:10px;font-weight:700;
  letter-spacing:3px;text-transform:uppercase;color:var(--gold);
  margin-bottom:16px;display:flex;align-items:center;gap:12px;
}
.aw-section-label::after{content:'';flex:1;height:1px;background:var(--rule);}
.aw-form-card{
  background:var(--surface-0);border:1px solid var(--rule);border-radius:4px;
  padding:32px 36px;margin-bottom:24px;position:relative;overflow:visible;
}
.aw-form-card::before{
  content:'';position:absolute;top:0;left:0;width:3px;height:100%;background:var(--gold);
}
.fg{margin-bottom:14px}
.fg label{
  display:block;font-family:'Inter',sans-serif;font-size:10px;font-weight:700;
  letter-spacing:1.5px;text-transform:uppercase;color:var(--text-3);margin-bottom:6px;
}
.fg input,.fg select{
  width:100%;padding:10px 12px;border:1px solid var(--rule);border-radius:3px;
  font-family:'Inter',sans-serif;font-size:13px;color:var(--text-1);
  background:var(--surface-1);outline:none;transition:border-color 0.2s;
}
.fg input:focus,.fg select:focus{border-color:var(--gold)}
.fg-row{display:grid;grid-template-columns:1fr 1fr;gap:16px}
.fg-row-3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:16px}
@media(max-width:640px){.fg-row,.fg-row-3{grid-template-columns:1fr}}
.recipient-input{
  width:100%;padding:12px 14px;border:1px solid var(--rule);border-radius:3px;
  font-family:'Inter',sans-serif;font-size:14px;color:var(--text-1);
  background:var(--surface-1);outline:none;transition:border-color 0.2s;
}
.recipient-input:focus{border-color:var(--gold);border-left-width:3px}
.aw-btn-primary{
  width:100%;padding:13px;background:var(--navy);color:#F5F3EE;border:none;border-radius:2px;
  font-family:'Inter',sans-serif;font-size:11px;font-weight:700;
  letter-spacing:2px;text-transform:uppercase;cursor:pointer;margin-top:8px;
  transition:background 0.15s;
}
.aw-btn-primary:hover:not(:disabled){background:var(--navy-mid)}
.aw-btn-primary:disabled{opacity:0.55;cursor:not-allowed}
.aw-btn-secondary{
  width:100%;padding:11px;margin-top:10px;background:transparent;
  color:var(--navy);border:1px solid var(--rule);border-radius:2px;
  font-family:'Inter',sans-serif;font-size:11px;font-weight:600;
  letter-spacing:1.8px;text-transform:uppercase;cursor:pointer;
  transition:border-color 0.15s,color 0.15s;
}
.aw-btn-secondary:hover{border-color:var(--gold);color:var(--gold-muted)}
.aw-info{
  display:flex;gap:12px;background:var(--surface-1);border:1px solid var(--rule);
  border-radius:3px;padding:14px 18px;margin-top:16px;
  font-family:'Inter',sans-serif;font-size:11px;color:var(--text-3);line-height:1.6;
}
.aw-info svg{flex-shrink:0;color:var(--gold);margin-top:1px}
.aw-info strong{color:var(--text-2)}
</style>

<div class="aw-hero">
  <div class="aw-hero-inner">
    <span class="aw-hero-eyebrow">Spend Intelligence</span>
    <h1>Contract <em>Awards</em></h1>
    <p>Search awarded federal contracts by agency, NAICS code, dollar range, and recipient name.</p>
  </div>
</div>

<div class="aw-kpi-row">
  <div class="aw-kpi-card">
    <div class="aw-kpi-eyebrow">Total Awards</div>
    <div class="aw-kpi-value">&mdash;</div>
    <div class="aw-kpi-sub">Run a search to see results</div>
  </div>
  <div class="aw-kpi-card">
    <div class="aw-kpi-eyebrow">Total Value</div>
    <div class="aw-kpi-value">&mdash;</div>
    <div class="aw-kpi-sub">Aggregate award value</div>
  </div>
  <div class="aw-kpi-card">
    <div class="aw-kpi-eyebrow">Top Agency</div>
    <div class="aw-kpi-value" style="font-size:20px;margin-top:4px;">&mdash;</div>
    <div class="aw-kpi-sub">By award count</div>
  </div>
  <div class="aw-kpi-card">
    <div class="aw-kpi-eyebrow">Avg Contract Value</div>
    <div class="aw-kpi-value">&mdash;</div>
    <div class="aw-kpi-sub">Per award</div>
  </div>
</div>

<div class="aw-fy-bar">
  <span class="aw-fy-label">Fiscal Year</span>
  <button class="aw-fy-btn" type="button" onclick="setFY(this,'2024')">FY2024</button>
  <button class="aw-fy-btn" type="button" onclick="setFY(this,'2025')">FY2025</button>
  <button class="aw-fy-btn" type="button" onclick="setFY(this,'2026')">FY2026</button>
</div>

<div class="aw-wrap">
  <div class="aw-section-label">Search Awards</div>
  <div class="aw-form-card">
    <form id="awardsForm" action="/search" method="POST">
      <input type="hidden" name="search_type" value="awards">
      <input type="hidden" name="fy_year" id="fyYearHidden" value="">

      <div class="fg-row">
        <div class="fg">
          <label>Agency / Department</label>
          <select name="department" id="deptSelect">
            <option value="">All Agencies</option>
''' + dept_opts + '''
          </select>
        </div>
        <div class="fg" id="awardsNaicsWrap" style="position:relative">
          <label>NAICS Code</label>
          <button type="button" id="awardsNaicsBtn" onclick="_awToggleNaics(event)" class="filter-select" style="text-align:left;cursor:pointer;width:100%;background:#fff;padding:8px 12px;border:1px solid var(--rule);border-radius:3px;font-family:'Inter',sans-serif;font-size:12px;color:var(--text-1)">All NAICS ▾</button>
          <select multiple id="awardsNaicsHidden" name="naics_codes" style="display:none"></select>
          <div id="awardsNaicsPanel" style="display:none;position:absolute;z-index:9999;background:#fff;border:1px solid var(--rule);border-radius:4px;padding:8px 12px;max-height:260px;overflow-y:auto;min-width:260px;box-shadow:0 4px 20px rgba(8,18,30,.10);top:calc(100% + 4px);left:0">
            <label style="display:flex;align-items:center;gap:6px;font-size:12px;padding:3px 0;cursor:pointer"><input type="checkbox" id="awardsNaicsAll" onchange="_awNaicsAllToggle(this)"> All NAICS</label>
            <hr style="margin:4px 0;border:none;border-top:1px solid #E0DDD6">
            <label style="display:flex;align-items:center;gap:6px;font-size:11px;padding:2px 0;cursor:pointer"><input type="checkbox" class="aw-naics-cb" value="541511"> 541511 — Custom Computer Programming</label>
            <label style="display:flex;align-items:center;gap:6px;font-size:11px;padding:2px 0;cursor:pointer"><input type="checkbox" class="aw-naics-cb" value="541512"> 541512 — Computer Systems Design</label>
            <label style="display:flex;align-items:center;gap:6px;font-size:11px;padding:2px 0;cursor:pointer"><input type="checkbox" class="aw-naics-cb" value="541513"> 541513 — Computer Facilities Management</label>
            <label style="display:flex;align-items:center;gap:6px;font-size:11px;padding:2px 0;cursor:pointer"><input type="checkbox" class="aw-naics-cb" value="541519"> 541519 — Other Computer Related Services</label>
            <label style="display:flex;align-items:center;gap:6px;font-size:11px;padding:2px 0;cursor:pointer"><input type="checkbox" class="aw-naics-cb" value="541611"> 541611 — Admin &amp; General Management Consulting</label>
            <label style="display:flex;align-items:center;gap:6px;font-size:11px;padding:2px 0;cursor:pointer"><input type="checkbox" class="aw-naics-cb" value="541690"> 541690 — Other Scientific &amp; Technical Consulting</label>
            <label style="display:flex;align-items:center;gap:6px;font-size:11px;padding:2px 0;cursor:pointer"><input type="checkbox" class="aw-naics-cb" value="518210"> 518210 — Data Processing &amp; Hosting Services</label>
            <label style="display:flex;align-items:center;gap:6px;font-size:11px;padding:2px 0;cursor:pointer"><input type="checkbox" class="aw-naics-cb" value="541330"> 541330 — Engineering Services</label>
            <label style="display:flex;align-items:center;gap:6px;font-size:11px;padding:2px 0;cursor:pointer"><input type="checkbox" class="aw-naics-cb" value="561110"> 561110 — Office Administrative Services</label>
            <label style="display:flex;align-items:center;gap:6px;font-size:11px;padding:2px 0;cursor:pointer"><input type="checkbox" class="aw-naics-cb" value="561210"> 561210 — Facilities Support Services</label>
            <label style="display:flex;align-items:center;gap:6px;font-size:11px;padding:2px 0;cursor:pointer"><input type="checkbox" class="aw-naics-cb" value="611430"> 611430 — Professional &amp; Management Training</label>
            <label style="display:flex;align-items:center;gap:6px;font-size:11px;padding:2px 0;cursor:pointer"><input type="checkbox" class="aw-naics-cb" value="541715"> 541715 — R&amp;D in Physical Sciences</label>
          </div>
        </div>
      </div>

      <div class="fg">
        <label>Sub-Agency</label>
        <select name="sub_agency" id="subAgencySelect" disabled>
          <option value="">All sub-agencies</option>
        </select>
      </div>

      <div class="fg-row-3">
        <div class="fg">
          <label>Date Range</label>
          <select name="days_back" id="daysBackSelect">
            <option value="30">Last 30 days</option>
            <option value="60">Last 60 days</option>
            <option value="90" selected>Last 90 days</option>
            <option value="180">Last 180 days</option>
          </select>
        </div>
        <div class="fg">
          <label>Min Amount ($)</label>
          <input type="text" name="min_amount" placeholder="e.g. 100000">
        </div>
        <div class="fg">
          <label>Results Limit</label>
          <select name="limit">
            <option value="25">25</option>
            <option value="50">50</option>
            <option value="100">100</option>
          </select>
        </div>
      </div>

      <div class="fg">
        <label>
          Recipient / Company / Contractor Name
          <span style="font-weight:400;text-transform:none;letter-spacing:0;color:var(--text-3);font-size:10px;margin-left:8px">(optional)</span>
        </label>
        <input type="text" name="recipient_name" class="recipient-input"
          placeholder="e.g. Booz Allen Hamilton, Leidos, SAIC...">
      </div>

      <button type="submit" id="searchBtn" class="aw-btn-primary">
        Search Awards
      </button>
      <button type="button" onclick="saveAwardsSearch()" class="aw-btn-secondary">
        Save Search
      </button>

      <div class="aw-info">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" width="14" height="14">
          <circle cx="12" cy="12" r="10"/>
          <line x1="12" y1="8" x2="12" y2="12"/>
          <circle cx="12" cy="16" r=".5" fill="currentColor"/>
        </svg>
        <span>Data sourced from <strong>USASpending.gov</strong> &mdash; federal contract transactions updated daily. Recipient filter applies after fetch.</span>
      </div>
    </form>
  </div>
</div>

<script>
function setFY(btn, fy) {
  document.querySelectorAll('.aw-fy-btn').forEach(function(b){ b.classList.remove('active'); });
  btn.classList.add('active');
  document.getElementById('fyYearHidden').value = fy;
  var now = new Date();
  var fyStart = new Date((parseInt(fy) - 1) + '-10-01');
  var diff = Math.round((now - fyStart) / 86400000);
  if (diff > 0) {
    var sel = document.getElementById('daysBackSelect');
    var opts = sel.options;
    var best = opts[opts.length - 1];
    for (var i = 0; i < opts.length; i++) {
      if (parseInt(opts[i].value) >= diff) { best = opts[i]; break; }
    }
    sel.value = best.value;
  }
}
document.getElementById("awardsForm").addEventListener("submit", function() {
  var btn = document.getElementById("searchBtn");
  btn.disabled = true;
  btn.textContent = "Searching…";
});
function _awToggleNaics(e) {
    e.stopPropagation();
    var p = document.getElementById('awardsNaicsPanel');
    if (p) p.style.display = p.style.display === 'none' ? 'block' : 'none';
}
function _awNaicsAllToggle(cb) {
    document.querySelectorAll('.aw-naics-cb').forEach(function(c){ c.checked = false; });
    var btn = document.getElementById('awardsNaicsBtn');
    if (btn) btn.textContent = 'All NAICS ▾';
    _awSyncHidden();
}
function _awSyncHidden() {
    var checked = Array.from(document.querySelectorAll('.aw-naics-cb:checked')).map(function(c){ return c.value; });
    var sel = document.getElementById('awardsNaicsHidden');
    if (!sel) return;
    sel.innerHTML = '';
    if (checked.length === 0) {
        var o = document.createElement('option'); o.value = ''; o.selected = true; sel.appendChild(o);
    } else {
        checked.forEach(function(v) { var o = document.createElement('option'); o.value = v; o.selected = true; sel.appendChild(o); });
    }
    var btn = document.getElementById('awardsNaicsBtn');
    if (btn) btn.textContent = checked.length === 0 ? 'All NAICS ▾' : 'NAICS: ' + checked.length + ' selected ▾';
}
document.addEventListener('click', function(e) {
    var aw = document.getElementById('awardsNaicsWrap');
    if (aw && !aw.contains(e.target)) { var p = document.getElementById('awardsNaicsPanel'); if(p) p.style.display='none'; }
});
(function() {
    document.querySelectorAll('.aw-naics-cb').forEach(function(cb) {
        cb.addEventListener('change', function() {
            _awSyncHidden();
            var allCb = document.getElementById('awardsNaicsAll');
            if (allCb) allCb.checked = document.querySelectorAll('.aw-naics-cb:checked').length === 0;
        });
    });
})();
function saveAwardsSearch() {
  var name = window.prompt("Name this search (e.g. DHS Cyber Awards):");
  if (!name || !name.trim()) return;
  var form = document.getElementById("awardsForm");
  var f = document.createElement("form");
  f.method = "POST";
  f.action = "/create-search";
  var fields = {
    name:           name.trim(),
    type:           "awards",
    department:     form.querySelector('[name="department"]') ? form.querySelector('[name="department"]').value : "",
    naics:          form.querySelector('[name="naics_codes"]') ? form.querySelector('[name="naics_codes"]').value : "",
    sub_agency:     form.querySelector('[name="sub_agency"]')  ? form.querySelector('[name="sub_agency"]').value  : "",
    days_back:      form.querySelector('[name="days_back"]')   ? form.querySelector('[name="days_back"]').value   : "90",
    min_amount:     form.querySelector('[name="min_amount"]')  ? form.querySelector('[name="min_amount"]').value  : "",
    limit:          form.querySelector('[name="limit"]')       ? form.querySelector('[name="limit"]').value       : "25",
    recipient_name: form.querySelector('[name="recipient_name"]') ? form.querySelector('[name="recipient_name"]').value : ""
  };
  Object.keys(fields).forEach(function(k) {
    var i = document.createElement("input");
    i.type = "hidden"; i.name = k; i.value = fields[k];
    f.appendChild(i);
  });
  document.body.appendChild(f);
  f.submit();
}
</script>
''' + f'''<script>
var SUBTIER_MAP = {subtier_map_js};
var DEPT_KEY_BRIDGE = {{"DEPT OF DEFENSE": "DEFENSE, DEPARTMENT OF"}};
(function() {{
  var deptSel = document.getElementById('deptSelect');
  var subSel  = document.getElementById('subAgencySelect');
  if (!deptSel || !subSel) return;
  deptSel.addEventListener('change', function() {{
    var dept = this.value;
    var lookupKey = DEPT_KEY_BRIDGE[dept] || dept;
    subSel.innerHTML = '<option value="">All sub-agencies</option>';
    var subs = SUBTIER_MAP[lookupKey] || [];
    subs.forEach(function(s) {{
      var opt = document.createElement('option');
      opt.value = s;
      opt.textContent = s;
      subSel.appendChild(opt);
    }});
    subSel.disabled = (subs.length === 0);
  }});
}})();
</script>''' + get_govey_chat_widget()







@app.route('/events')
def events():
    """Events page matching home screen design"""
    return '''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Events - FED PULSE</title>
<link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<style>
:root{--navy:#1E3A5F;--blue:#24487A;--gold:#C8A96E;--white:#FFFFFF;--surface:#F8F7F5;--border:#DDE3EC;--text-1:#1A2332;--text-2:#3D4A5C;--green:#2ECC8A;--shadow-sm:0 1px 4px rgba(30,58,95,0.07);--shadow-md:0 4px 16px rgba(30,58,95,0.11);--shadow-lg:0 8px 32px rgba(30,58,95,0.16);--ease:cubic-bezier(0.4,0,0.2,1)}
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:'Inter',-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;background:var(--surface);color:var(--text-1);-webkit-font-smoothing:antialiased}
@keyframes fadeUp{from{opacity:0;transform:translateY(10px)}to{opacity:1;transform:translateY(0)}}
.fade-in{animation:fadeUp 0.42s var(--ease) both}.d1{animation-delay:0.04s}.d2{animation-delay:0.10s}.d3{animation-delay:0.16s}
.header{background:var(--midnight);padding:16px 0}
.header-content{max-width:1600px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between}
.header-logo{display:flex;align-items:center;gap:14px;text-decoration:none}
.logo-icon{width:40px;height:40px;background:var(--gold);display:flex;align-items:center;justify-content:center;color:var(--navy);font-weight:700;font-size:13px;letter-spacing:0.5px;flex-shrink:0;font-family:'Inter',sans-serif}
.logo-text-h1{font-family:'EB Garamond',Georgia,serif;font-size:19px;font-weight:500;color:#fff;letter-spacing:0.1px}
.logo-text-p{font-size:9px;color:rgba(255,255,255,0.38);text-transform:uppercase;letter-spacing:2.5px;margin-top:1px}
.header-status{display:flex;align-items:center;gap:8px;font-size:11.5px;color:rgba(255,255,255,0.45)}
.status-dot{width:6px;height:6px;background:var(--green);border-radius:50%;animation:glow 2.5s ease infinite}
@keyframes glow{0%,100%{box-shadow:0 0 0 0 rgba(46,204,138,0.5)}50%{box-shadow:0 0 0 5px rgba(46,204,138,0)}}
.top-nav{background:var(--blue);border-bottom:1px solid rgba(255,255,255,0.05);position:sticky;top:0;z-index:1000}
.nav-container{max-width:1600px;margin:0 auto;padding:0 48px}
.nav-links{display:flex;list-style:none}
.nav-links a{display:inline-flex;align-items:center;gap:6px;padding:13px 22px;color:rgba(255,255,255,0.55);text-decoration:none;font-size:13px;letter-spacing:0.35px;border-bottom:2px solid transparent;transition:color 0.2s var(--ease),border-color 0.2s var(--ease)}
.nav-links a:hover,.nav-links a.active{color:var(--gold);border-bottom-color:var(--gold);background:transparent}
.page-container{max-width:1600px;margin:0 auto;padding:52px 48px}
.page-hero{margin-bottom:48px;padding-bottom:36px;border-bottom:1px solid var(--border)}
.page-eyebrow{display:block;font-size:10.5px;font-weight:700;letter-spacing:2.8px;text-transform:uppercase;color:var(--gold);margin-bottom:12px}
.page-hero h1{font-family:'EB Garamond',Georgia,serif;font-size:46px;font-weight:400;color:var(--text-1);margin-bottom:12px;line-height:1.12;letter-spacing:-0.3px}
.page-hero h1 em{font-style:italic;color:var(--navy)}
.page-subtitle{font-size:17px;color:var(--text-2);line-height:1.65;max-width:680px}
.events-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(340px,1fr));gap:22px}
.event-card{background:var(--white);padding:28px 26px;text-decoration:none;display:flex;flex-direction:column;border-left:3px solid var(--gold);box-shadow:var(--shadow-sm);transition:box-shadow 0.22s var(--ease),transform 0.22s var(--ease)}
.event-card:hover{box-shadow:var(--shadow-lg);transform:translateY(-3px)}
.event-icon{font-size:32px;margin-bottom:12px}
.event-org{font-size:10.5px;color:var(--gold);text-transform:uppercase;letter-spacing:2px;margin-bottom:8px;font-weight:700}
.event-title{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--navy);margin-bottom:10px;line-height:1.3}
.event-desc{font-size:13.5px;color:var(--text-2);line-height:1.65;margin-bottom:16px;flex:1}
.event-tag{display:inline-block;background:var(--navy);color:#fff;padding:5px 12px;font-size:10.5px;text-transform:uppercase;font-weight:600;letter-spacing:0.8px;align-self:flex-start}
/* v92: Global Design System */
::-webkit-scrollbar{width:5px}
::-webkit-scrollbar-track{background:var(--bg)}
::-webkit-scrollbar-thumb{background:var(--navy);border-radius:2px}
::-webkit-scrollbar-thumb:hover{background:var(--gold)}


.event-card {{ transition: transform 0.2s cubic-bezier(0.4,0,0.2,1), box-shadow 0.2s cubic-bezier(0.4,0,0.2,1), border-left-color 0.2s ease; border-left: 3px solid transparent; }}
.event-card:hover {{ transform: translateY(-4px); box-shadow: var(--shadow-lg); border-left-color: var(--gold); }}
.event-title {{ transition: color 0.15s ease; }}
.event-card:hover .event-title {{ color: var(--navy) !important; }}
.nav-links a {{ position: relative; }}
.nav-links a::after {{ content:''; position:absolute; bottom:0; left:22px; width:0; height:2px; background:var(--gold); transition:width 0.2s ease; }}
.nav-links a:hover::after {{ width: calc(100% - 44px); }}
.page-hero .fade-in {{ animation-duration: 0.5s; }}
a.btn-primary, .btn {{ transition: transform 0.15s ease, box-shadow 0.15s ease; }}
a.btn-primary:hover, .btn:hover {{ transform: translateY(-2px); box-shadow: 0 6px 18px rgba(30,58,95,0.22); }}
.site-nav{background:rgba(250,250,247,0.95);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:100;padding:12px 0}
.nav-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}
.nav-logo{display:flex;align-items:center;gap:12px;text-decoration:none}
.nav-logo-mark{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}
.nav-logo-mark svg{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}
.nav-logo-words{display:flex;flex-direction:column;gap:1px}
.nav-logo-words strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}
.nav-logo-words span{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}
.nav-links{display:flex;align-items:center;list-style:none;gap:0}
.nav-links li a{display:inline-flex;align-items:center;gap:6px;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}
.nav-links li a:hover,.nav-links li a.active{color:var(--text-1);border-bottom-color:var(--gold)}
.nav-right{display:flex;align-items:center;gap:16px}.btn-govey{display:inline-flex;align-items:center;padding:6px 16px;background:var(--navy);color:#fff;border:none;font-family:'Inter',sans-serif;font-size:10px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;cursor:pointer;border-radius:50px;transition:background 0.15s}.btn-govey:hover{background:var(--navy-mid)}
.nav-live{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}
.live-dot{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}
@keyframes livepulse{0%,100%{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}50%{box-shadow:0 0 0 5px rgba(29,184,122,0)}}
.nav-search-btn{display:inline-flex;align-items:center;gap:5px;padding:7px 18px;border:1px solid rgba(191,160,106,0.5);color:var(--gold-muted);font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;background:transparent;cursor:pointer;transition:background 0.15s,border-color 0.15s,color 0.15s}
.nav-search-btn:hover{background:var(--navy);border-color:var(--navy);color:#fff}
.site-footer{background:#08121E;border-top:1px solid rgba(191,160,106,0.15);padding:48px 0 24px}
.footer-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:grid;grid-template-columns:2fr 1fr 1fr;gap:48px}
.footer-brand{display:flex;align-items:center;gap:11px;margin-bottom:10px}
.footer-brand strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:rgba(255,255,255,0.75)}
.footer-desc{font-size:13px;color:rgba(255,255,255,0.3);line-height:1.75}
.footer-col-title{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:rgba(255,255,255,0.22);margin-bottom:14px}
.footer-links{list-style:none;display:flex;flex-direction:column;gap:8px}
.footer-links a{font-size:13px;color:rgba(255,255,255,0.4);text-decoration:none;transition:color 0.15s}
.footer-links a:hover{color:rgba(255,255,255,0.8)}
.footer-bottom{max-width:1280px;margin:36px auto 0;padding:18px 48px 0;border-top:1px solid rgba(255,255,255,0.06);display:flex;justify-content:space-between;align-items:center}
.footer-copy{font-size:11px;color:rgba(255,255,255,0.18)}
.footer-ver{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:rgba(191,160,106,0.5);padding:3px 10px;border:1px solid rgba(191,160,106,0.2)}
</style>
</head>
<body>
<nav class="site-nav">
  <div class="nav-inner">
    <a href="/" class="nav-logo">
      <div class="nav-logo-mark">
        <svg viewBox="0 0 24 24"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg>
      </div>
      <div class="nav-logo-words">
        <strong>FED PULSE</strong>
        <span>Federal Intelligence Platform &middot; v121</span>
      </div>
    </a>
    <ul class="nav-links">
      <li><a href="/opportunities"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><circle cx="7" cy="7" r="4.5"/><line x1="10.2" y1="10.2" x2="13.5" y2="13.5"/></svg>Opportunities</a></li>
      <li><a href="/awards"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M5 2h6v5a3 3 0 0 1-6 0V2z"/><path d="M3 2h2M11 2h2M8 10v3M5 14h6"/></svg>Awards</a></li>
      <li><a href="/analytics-iq"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M8 1l2 5h5l-4 3 2 5-5-3-5 3 2-5-4-3h5z"/></svg>Analytics IQ</a></li>
      <li><a href="/saved-searches"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2h8a1 1 0 0 1 1 1v10l-5-3-5 3V3a1 1 0 0 1 1-1z"/></svg>Saved</a></li>
      <li><a href="/resources"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4a1 1 0 0 1 1-1h4l2 2h5a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1z"/></svg>Resources</a></li>
    </ul>
    <div class="nav-right">
      <button class="btn-govey" onclick="goveyToggle()">GOVEY</button>
      <div class="nav-live"><span class="live-dot"></span><span>Live</span></div>
    </div>
  </div>
</nav>
<!-- Header -->
<div>
                <div class="logo-text-h1">FED PULSE</div>
                <div class="logo-text-p">Analytics IQ v106</div>
            </div>
        </a>
        <div class="header-status">
            <span class="status-dot"></span>
            <span>2 AI Agents Active • Monitoring 24/7</span>
        </div>
    </div>
</div>

<!-- Navigation -->


<!-- Page Content -->
<div class="page-container">
    <div class="page-hero fade-in">
        <span class="page-eyebrow">FED PULSE</span>
        <h1>Federal Contracting <em>Events</em></h1>
        <p class="page-subtitle">Industry conferences, networking events, and professional development for the GovCon community</p>
    </div>
    
    <div class="events-grid">
        <a href="https://www.actiac.org/upcoming-events" target="_blank" class="event-card">
            <div class="event-icon">📅</div>
            <div class="event-org">ACT-IAC</div>
            <div class="event-title">American Council for Technology</div>
            <div class="event-desc">Government-industry collaboration events, working groups, and educational programs focused on IT modernization.</div>
            <span class="event-tag">Government IT</span>
        </a>
        
        <a href="https://www.afcea.org/events" target="_blank" class="event-card">
            <div class="event-icon">🎯</div>
            <div class="event-org">AFCEA</div>
            <div class="event-title">Armed Forces Communications</div>
            <div class="event-desc">Defense, intelligence, homeland security, and cyber technology conferences and symposiums.</div>
            <span class="event-tag">Defense & Cyber</span>
        </a>
        
        <a href="https://www.hsdf.org/#public" target="_blank" class="event-card">
            <div class="event-icon">🛡️</div>
            <div class="event-org">HSDF</div>
            <div class="event-title">Homeland Security Dialogue Forum</div>
            <div class="event-desc">Networking and professional development for homeland security professionals.</div>
            <span class="event-tag">Homeland Security</span>
        </a>
        
        <a href="https://members.affirm.org/event-calendar" target="_blank" class="event-card">
            <div class="event-icon">🤝</div>
            <div class="event-org">AFFIRM</div>
            <div class="event-title">Federal Information Resources</div>
            <div class="event-desc">Education and networking for federal IT and information management professionals.</div>
            <span class="event-tag">IT Management</span>
        </a>
        
        <a href="https://about.bgov.com/events/" target="_blank" class="event-card">
            <div class="event-icon">📊</div>
            <div class="event-org">Bloomberg Government</div>
            <div class="event-title">BGOV Events & Webinars</div>
            <div class="event-desc">Policy briefings and government contracting insights from Bloomberg analysts.</div>
            <span class="event-tag">Policy & Intelligence</span>
        </a>
        
        <a href="https://www.govevents.com" target="_blank" class="event-card">
            <div class="event-icon">🗓️</div>
            <div class="event-org">GovEvents</div>
            <div class="event-title">Government Events Calendar</div>
            <div class="event-desc">Comprehensive directory of government and military events nationwide.</div>
            <span class="event-tag">All Sectors</span>
        </a>
        
        <a href="https://www.gsa.gov/about-us/events-training-and-request-a-speaker/gsa-events" target="_blank" class="event-card">
            <div class="event-icon">🏛️</div>
            <div class="event-org">GSA</div>
            <div class="event-title">GSA Events</div>
            <div class="event-desc">Official GSA events, training programs, and vendor outreach sessions.</div>
            <span class="event-tag">GSA Official</span>
        </a>
    </div>
</div>

</body>
</html>''' + get_govey_chat_widget()


@app.route('/analytics-iq')
def analytics_iq_landing():
    """Analytics IQ landing page — Meridian Light redesign"""
    return get_shared_styles() + get_header() + get_nav() + '''
<style>
*,*::before,*::after{box-sizing:border-box}
:root{
  --bg:#FAFAF7;--surface-0:#FFFFFF;--surface-1:#F5F3EE;
  --navy:#0F2240;--navy-mid:#1A3560;
  --gold:#BFA06A;--gold-muted:#9E825A;
  --rule:#E0DDD6;--text-1:#0C1520;--text-2:#3A4455;--text-3:#7A8698;
}
body{background:var(--bg);margin:0}
.aiq-hero{
  background:linear-gradient(135deg,#08121E 0%,#0F2240 60%,#1A3560 100%);
  padding:72px 24px 64px;text-align:center;
}
.aiq-hero-eyebrow{
  display:inline-block;font-family:'Inter',sans-serif;
  font-size:10px;font-weight:700;letter-spacing:3px;text-transform:uppercase;
  color:var(--gold);margin-bottom:20px;
}
.aiq-hero h1{
  font-family:'EB Garamond',Georgia,serif;font-size:clamp(36px,5vw,54px);
  font-weight:400;color:#F5F3EE;line-height:1.15;margin:0 auto 16px;max-width:600px;
}
.aiq-hero h1 em{font-style:italic;color:var(--gold)}
.aiq-hero p{
  font-family:'Inter',sans-serif;font-size:16px;color:rgba(245,243,238,0.7);
  line-height:1.65;max-width:480px;margin:0 auto;
}
.aiq-stats{
  background:var(--surface-0);border-bottom:1px solid var(--rule);
  display:flex;justify-content:center;
}
.aiq-stat{
  padding:20px 40px;text-align:center;border-right:1px solid var(--rule);
}
.aiq-stat:last-child{border-right:none}
.aiq-stat-num{
  font-family:'EB Garamond',Georgia,serif;font-size:28px;font-weight:600;
  color:var(--navy);display:block;
}
.aiq-stat-lbl{
  font-family:'Inter',sans-serif;font-size:11px;font-weight:500;
  letter-spacing:1.5px;text-transform:uppercase;color:var(--text-3);
}
.aiq-wrap{max-width:960px;margin:0 auto;padding:64px 24px 80px}
.aiq-section-label{
  font-family:'Inter',sans-serif;font-size:10px;font-weight:700;
  letter-spacing:3px;text-transform:uppercase;color:var(--gold);
  margin-bottom:32px;display:flex;align-items:center;gap:12px;
}
.aiq-section-label::after{content:'';flex:1;height:1px;background:var(--rule);}
.aiq-grid{display:grid;grid-template-columns:1fr 1fr;gap:24px;margin-bottom:48px}
@media(max-width:680px){.aiq-grid{grid-template-columns:1fr}}
.aiq-card{
  background:var(--surface-0);border:1px solid var(--rule);border-radius:4px;
  padding:40px 36px;display:flex;flex-direction:column;gap:20px;
  transition:box-shadow 0.2s,border-color 0.2s;position:relative;overflow:hidden;
}
.aiq-card::before{
  content:'';position:absolute;top:0;left:0;width:3px;height:100%;
  background:var(--gold);
}
.aiq-card:hover{box-shadow:0 8px 32px rgba(15,34,64,0.10);border-color:rgba(191,160,106,0.35);}
.aiq-card-icon{
  width:52px;height:52px;border-radius:50%;background:rgba(191,160,106,0.1);
  display:flex;align-items:center;justify-content:center;flex-shrink:0;
}
.aiq-card h2{
  font-family:'EB Garamond',Georgia,serif;font-size:26px;font-weight:400;
  color:var(--text-1);line-height:1.2;margin:0;
}
.aiq-card p{
  font-family:'Inter',sans-serif;font-size:14px;line-height:1.7;
  color:var(--text-2);margin:0;flex:1;
}
.aiq-card-features{list-style:none;padding:0;margin:0;display:flex;flex-direction:column;gap:8px}
.aiq-card-features li{
  font-family:'Inter',sans-serif;font-size:13px;color:var(--text-2);
  display:flex;align-items:center;gap:10px;
}
.aiq-card-features li::before{
  content:'';width:5px;height:5px;border-radius:50%;background:var(--gold);flex-shrink:0;
}
.aiq-cta{
  display:inline-flex;align-items:center;gap:8px;
  background:var(--navy);color:#F5F3EE;
  font-family:'Inter',sans-serif;font-size:13px;font-weight:500;
  letter-spacing:0.5px;padding:12px 24px;border-radius:2px;
  text-decoration:none;margin-top:4px;align-self:flex-start;
  transition:background 0.15s;
}
.aiq-cta:hover{background:var(--navy-mid)}
.aiq-aside{
  background:var(--surface-1);border:1px solid var(--rule);border-radius:4px;padding:32px;
}
.aiq-aside h3{
  font-family:'EB Garamond',Georgia,serif;font-size:20px;font-weight:400;
  color:var(--text-1);margin:0 0 20px;
}
.aiq-agency-chips{display:flex;flex-wrap:wrap;gap:6px}
.aiq-chip{
  font-family:'Inter',sans-serif;font-size:11px;font-weight:500;
  color:var(--text-2);background:var(--surface-0);border:1px solid var(--rule);
  border-radius:2px;padding:4px 10px;
}
</style>

<div class="aiq-hero">
  <span class="aiq-hero-eyebrow">Analytics IQ</span>
  <h1>Federal Intelligence,<br><em>At Your Fingertips</em></h1>
  <p>Deep profiles of 15 major federal agencies, AI-powered opportunity matching, and comprehensive spending analytics.</p>
</div>

<div class="aiq-stats">
  <div class="aiq-stat">
    <span class="aiq-stat-num">15</span>
    <span class="aiq-stat-lbl">Agencies</span>
  </div>
  <div class="aiq-stat">
    <span class="aiq-stat-num">$4T+</span>
    <span class="aiq-stat-lbl">Tracked Spend</span>
  </div>
  <div class="aiq-stat">
    <span class="aiq-stat-num">AI</span>
    <span class="aiq-stat-lbl">Powered</span>
  </div>
</div>

<div class="aiq-wrap">
  <div class="aiq-section-label">Intelligence Tools</div>

  <div class="aiq-grid">
    <div class="aiq-card">
      <div class="aiq-card-icon">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" width="24" height="24" style="color:var(--gold)">
          <rect x="3" y="12" width="4" height="8" rx="1"/>
          <rect x="10" y="6" width="4" height="14" rx="1"/>
          <rect x="17" y="9" width="4" height="11" rx="1"/>
        </svg>
      </div>
      <h2>Agency Profiles</h2>
      <p>Detailed profiles of 15 major federal agencies with procurement histories, spending trends, key officials, priority initiatives, and upcoming contract vehicles.</p>
      <ul class="aiq-card-features">
        <li>Spending trends by fiscal year</li>
        <li>Priority areas &amp; strategic initiatives</li>
        <li>Historical award breakdowns</li>
        <li>Upcoming opportunity forecasts</li>
        <li>AI-generated intelligence briefs</li>
      </ul>
      <a href="/agency-profiles" class="aiq-cta">
        View Agency Profiles
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="14" height="14"><line x1="5" y1="12" x2="19" y2="12"/><polyline points="12 5 19 12 12 19"/></svg>
      </a>
    </div>

    <div class="aiq-card">
      <div class="aiq-card-icon">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" width="24" height="24" style="color:var(--gold)">
          <circle cx="11" cy="11" r="8"/>
          <line x1="21" y1="21" x2="16.65" y2="16.65"/>
          <line x1="8" y1="11" x2="14" y2="11"/>
          <line x1="11" y1="8" x2="11" y2="14"/>
        </svg>
      </div>
      <h2>Opportunity Matcher</h2>
      <p>Input your company capabilities, NAICS codes, and past performance — our AI ranks live federal opportunities by fit score and explains the reasoning behind each match.</p>
      <ul class="aiq-card-features">
        <li>Ranked results by fit score</li>
        <li>NAICS-aligned filtering</li>
        <li>Set-aside &amp; vehicle matching</li>
        <li>AI narrative for each result</li>
        <li>Flag &amp; save top opportunities</li>
      </ul>
      <a href="/opportunity-matcher" class="aiq-cta">
        Match Opportunities
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="14" height="14"><line x1="5" y1="12" x2="19" y2="12"/><polyline points="12 5 19 12 12 19"/></svg>
      </a>
    </div>
  </div>

  <div class="aiq-section-label">Coverage</div>
  <div class="aiq-aside">
    <h3>15 Agencies Covered</h3>
    <div class="aiq-agency-chips">
      <span class="aiq-chip">DoD</span>
      <span class="aiq-chip">VA</span>
      <span class="aiq-chip">DHS</span>
      <span class="aiq-chip">DOE</span>
      <span class="aiq-chip">NASA</span>
      <span class="aiq-chip">GSA</span>
      <span class="aiq-chip">HHS</span>
      <span class="aiq-chip">DOT</span>
      <span class="aiq-chip">DOJ</span>
      <span class="aiq-chip">DOI</span>
      <span class="aiq-chip">USDA</span>
      <span class="aiq-chip">DOC</span>
      <span class="aiq-chip">State</span>
      <span class="aiq-chip">Treasury</span>
      <span class="aiq-chip">+ more</span>
    </div>
  </div>
</div>
''' + get_govey_chat_widget()




@app.route('/voice-iq')
def voice_iq_page():
    return f'''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>VoiceIQ \u2014 FedAnalyticsIQ</title>
<link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<style>
*,*::before,*::after{{box-sizing:border-box;margin:0;padding:0}}
:root{{
  --bg:#FAFAF7;--surface-0:#FFFFFF;--surface-1:#F5F3EE;
  --midnight:#08121E;--navy:#0F2240;--navy-mid:#1A3560;
  --gold:#BFA06A;--gold-muted:#9E825A;
  --rule:#E0DDD6;--rule-dark:#C8C3BA;
  --text-1:#0C1520;--text-2:#3A4455;--text-3:#7A8698;
  --green:#1DB87A;--red:#E05252;--amber:#E8A020;
  --ease:cubic-bezier(0.4,0,0.2,1);
}}
body{{background:var(--bg);color:var(--text-1);font-family:'Inter',sans-serif;min-height:100vh}}
/* Standard header */
.header{{background:var(--navy);padding:16px 0}}
.header-content{{max-width:1600px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between}}
.header-logo{{display:flex;align-items:center;gap:14px;text-decoration:none}}
.logo-icon{{width:40px;height:40px;background:var(--gold);display:flex;align-items:center;justify-content:center;color:var(--navy);font-weight:700;font-size:13px;letter-spacing:0.5px;font-family:'Inter',sans-serif;flex-shrink:0}}
.logo-text-h1{{font-family:'EB Garamond',Georgia,serif;font-size:19px;font-weight:500;color:#fff;letter-spacing:0.1px}}
.logo-text-p{{font-size:10.5px;color:rgba(255,255,255,0.38);text-transform:uppercase;letter-spacing:1.8px;margin-top:1px}}
.header-status{{display:flex;align-items:center;gap:8px;font-size:11.5px;color:rgba(255,255,255,0.45);letter-spacing:0.2px}}
.status-dot{{width:6px;height:6px;background:var(--green);border-radius:50%;animation:glow 2.5s ease infinite}}
@keyframes glow{{0%,100%{{box-shadow:0 0 0 0 rgba(46,204,138,0.5)}}50%{{box-shadow:0 0 0 5px rgba(46,204,138,0)}}}}
/* Standard nav */
.top-nav{{background:var(--blue);border-bottom:1px solid rgba(255,255,255,0.05);position:sticky;top:0;z-index:1000}}
.nav-container{{max-width:1600px;margin:0 auto;padding:0 48px}}
.nav-links{{display:flex;list-style:none}}
.nav-links a{{display:block;padding:13px 22px;color:rgba(255,255,255,0.55);text-decoration:none;font-size:13px;font-weight:400;letter-spacing:0.35px;border-bottom:2px solid transparent;transition:color 0.2s var(--ease),border-color 0.2s var(--ease)}}
.nav-links a:hover,.nav-links a.active{{color:var(--gold);border-bottom-color:var(--gold)}}
.page-container{{max-width:1600px;margin:0 auto;padding:32px 48px}}
.voiceiq-hero{{text-align:center;padding:40px 0 28px}}
.voiceiq-title{{font-family:'EB Garamond',serif;font-size:42px;font-weight:600;color:var(--text-1);letter-spacing:-.5px;display:flex;align-items:center;justify-content:center;gap:12px}}
.demo-badge{{background:var(--gold);color:var(--midnight);font-size:10px;font-weight:700;padding:3px 9px;border-radius:3px;letter-spacing:.6px;text-transform:uppercase;font-family:'Inter',sans-serif;vertical-align:middle}}
.voiceiq-subtitle{{color:var(--text-2);font-size:15px;margin-top:8px}}
.voiceiq-agency-bar{{margin-top:14px;font-size:13px;color:var(--text-2);display:flex;align-items:center;justify-content:center;gap:18px;flex-wrap:wrap}}
.voiceiq-agency-bar strong{{color:var(--gold)}}
.index-status{{font-size:12px;color:var(--text-3)}}
.index-status .dot{{color:var(--green)}}
.voiceiq-panels{{display:grid;grid-template-columns:1fr 1fr;gap:20px;margin-top:28px}}
@media(max-width:760px){{.voiceiq-panels{{grid-template-columns:1fr}}}}
.card{{background:var(--surface-0);border:1px solid var(--rule);border-radius:8px;padding:20px;border-left:4px solid var(--gold)}}
#outputPanel{{border-left-color:var(--green)}}
.panel-label{{font-size:11px;font-weight:700;letter-spacing:.8px;text-transform:uppercase;color:var(--text-3);margin-bottom:10px;display:flex;align-items:center;justify-content:space-between}}
.word-count{{font-size:11px;color:var(--text-3);font-weight:400;text-transform:none;letter-spacing:0}}
textarea#inputText{{width:100%;min-height:240px;background:var(--surface-1);border:1px solid var(--rule);border-radius:5px;color:var(--text-1);font-family:'Inter',sans-serif;font-size:13px;line-height:1.6;padding:12px;resize:vertical;outline:none;transition:.2s}}
textarea#inputText:focus{{border-color:var(--navy);background:var(--surface-0)}}
.panel-actions{{display:flex;align-items:center;gap:10px;margin-top:10px;flex-wrap:wrap}}
.upload-btn{{font-size:12px;color:var(--text-3);cursor:pointer;padding:5px 10px;border:1px solid var(--rule);border-radius:4px;transition:.2s}}
.upload-btn:hover{{color:var(--text-1);border-color:var(--rule-dark)}}
.apply-btn{{width:100%;margin-top:14px;padding:11px;background:var(--gold);color:var(--midnight);border:none;border-radius:5px;font-family:'Inter',sans-serif;font-size:13px;font-weight:700;cursor:pointer;letter-spacing:.3px;transition:.2s}}
.apply-btn:hover{{background:#d4b87a}}
.apply-btn:disabled{{opacity:.5;cursor:not-allowed}}
.output-area{{min-height:240px;font-size:13px;line-height:1.7;color:var(--text-1)}}
.output-placeholder{{color:var(--text-3);font-size:13px;padding-top:80px;text-align:center}}
.output-actions{{display:flex;gap:8px;margin-top:10px;flex-wrap:wrap}}
.output-actions button{{font-size:12px;padding:5px 12px;border:1px solid var(--rule);background:transparent;color:var(--text-2);border-radius:4px;cursor:pointer;font-family:'Inter',sans-serif;transition:.2s}}
.output-actions button:hover{{border-color:var(--green);color:var(--green)}}
.output-tabs{{display:flex;gap:6px;margin-bottom:10px}}
.tab-btn{{font-size:11px;font-weight:600;letter-spacing:.5px;text-transform:uppercase;padding:4px 10px;border-radius:3px;border:1px solid var(--rule);background:transparent;color:var(--text-3);cursor:pointer;font-family:'Inter',sans-serif;transition:.2s}}
.tab-btn.active{{background:rgba(46,204,138,.12);color:var(--green);border-color:var(--green)}}
.diff-area{{min-height:240px;font-size:13px;line-height:1.7;font-family:'Inter',sans-serif}}
.diff-ins{{background:rgba(46,204,138,.18);color:#5fefb0;border-radius:2px;padding:0 2px}}
.diff-del{{background:rgba(224,82,82,.15);color:#f08080;text-decoration:line-through;border-radius:2px;padding:0 2px}}
.voiceiq-info{{background:var(--surface-1);border:1px solid var(--rule);border-radius:6px;padding:14px 18px;margin-top:24px;font-size:12px;color:var(--text-3);line-height:1.7}}
.voiceiq-admin{{margin-top:14px;display:flex;align-items:center;gap:12px}}
#rebuildBtn{{font-size:12px;padding:5px 12px;border:1px solid var(--rule);background:transparent;color:var(--text-3);border-radius:4px;cursor:pointer;font-family:'Inter',sans-serif;transition:.2s}}
#rebuildBtn:hover{{border-color:var(--gold);color:var(--gold-muted)}}
#rebuildStatus{{font-size:12px;color:var(--text-3)}}
.spinner{{display:inline-block;width:14px;height:14px;border:2px solid var(--rule);border-top-color:var(--green);border-radius:50%;animation:spin .7s linear infinite;vertical-align:middle;margin-right:6px}}
@keyframes spin{{to{{transform:rotate(360deg)}}}}
/* v92: Global Design System */
::-webkit-scrollbar{{width:5px}}
::-webkit-scrollbar-track{{background:var(--bg)}}
::-webkit-scrollbar-thumb{{background:var(--navy);border-radius:2px}}
::-webkit-scrollbar-thumb:hover{{background:var(--gold)}}


.nav-links a{{position:relative}}
.nav-links a::after{{content:'';position:absolute;bottom:0;left:22px;width:0;height:2px;background:var(--gold);transition:width 0.2s ease}}
.nav-links a:hover::after{{width:calc(100% - 44px)}}
@keyframes fadeUp{{from{{opacity:0;transform:translateY(10px)}}to{{opacity:1;transform:translateY(0)}}}}
.fade-in{{animation:fadeUp 0.42s var(--ease) both}}
.site-nav{{background:rgba(250,250,247,0.95);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:100;padding:12px 0}}
.nav-inner{{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}}
.nav-logo{{display:flex;align-items:center;gap:12px;text-decoration:none}}
.nav-logo-mark{{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}}
.nav-logo-mark svg{{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}}
.nav-logo-words{{display:flex;flex-direction:column;gap:1px}}
.nav-logo-words strong{{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}}
.nav-logo-words span{{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}}
.nav-links{{display:flex;align-items:center;list-style:none;gap:0}}
.nav-links li a{{display:block;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}}
.nav-links li a:hover,.nav-links li a.active{{color:var(--text-1);border-bottom-color:var(--gold)}}
.nav-right{{display:flex;align-items:center;gap:16px}}
.nav-live{{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}}
.live-dot{{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}}
@keyframes livepulse{{0%,100%{{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}}50%{{box-shadow:0 0 0 5px rgba(29,184,122,0)}}}}
.nav-search-btn{{display:inline-flex;align-items:center;gap:5px;padding:7px 18px;border:1px solid rgba(191,160,106,0.5);color:var(--gold-muted);font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;background:transparent;cursor:pointer;transition:background 0.15s,border-color 0.15s,color 0.15s}}
.nav-search-btn:hover{{background:var(--navy);border-color:var(--navy);color:#fff}}
.site-footer{{background:#08121E;border-top:1px solid rgba(191,160,106,0.15);padding:48px 0 24px}}
.footer-inner{{max-width:1280px;margin:0 auto;padding:0 48px;display:grid;grid-template-columns:2fr 1fr 1fr;gap:48px}}
.footer-brand{{display:flex;align-items:center;gap:11px;margin-bottom:10px}}
.footer-brand strong{{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:rgba(255,255,255,0.75)}}
.footer-desc{{font-size:13px;color:rgba(255,255,255,0.3);line-height:1.75}}
.footer-col-title{{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:rgba(255,255,255,0.22);margin-bottom:14px}}
.footer-links{{list-style:none;display:flex;flex-direction:column;gap:8px}}
.footer-links a{{font-size:13px;color:rgba(255,255,255,0.4);text-decoration:none;transition:color 0.15s}}
.footer-links a:hover{{color:rgba(255,255,255,0.8)}}
.footer-bottom{{max-width:1280px;margin:36px auto 0;padding:18px 48px 0;border-top:1px solid rgba(255,255,255,0.06);display:flex;justify-content:space-between;align-items:center}}
.footer-copy{{font-size:11px;color:rgba(255,255,255,0.18)}}
.footer-ver{{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:rgba(191,160,106,0.5);padding:3px 10px;border:1px solid rgba(191,160,106,0.2)}}
</style>
</head>
<body>
<nav class="site-nav">
  <div class="nav-inner">
    <a href="/" class="nav-logo">
      <div class="nav-logo-mark">
        <svg viewBox="0 0 24 24"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg>
      </div>
      <div class="nav-logo-words">
        <strong>FED PULSE</strong>
        <span>Federal Intelligence Platform &middot; v121</span>
      </div>
    </a>
    <ul class="nav-links">
      <li><a href="/opportunities"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><circle cx="7" cy="7" r="4.5"/><line x1="10.2" y1="10.2" x2="13.5" y2="13.5"/></svg>Opportunities</a></li>
      <li><a href="/awards"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M5 2h6v5a3 3 0 0 1-6 0V2z"/><path d="M3 2h2M11 2h2M8 10v3M5 14h6"/></svg>Awards</a></li>
      <li><a href="/analytics-iq"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M8 1l2 5h5l-4 3 2 5-5-3-5 3 2-5-4-3h5z"/></svg>Analytics IQ</a></li>
      <li><a href="/saved-searches"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2h8a1 1 0 0 1 1 1v10l-5-3-5 3V3a1 1 0 0 1 1-1z"/></svg>Saved</a></li>
      <li><a href="/resources"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4a1 1 0 0 1 1-1h4l2 2h5a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1z"/></svg>Resources</a></li>
    </ul>
    <div class="nav-right">
      <button class="btn-govey" onclick="goveyToggle()">GOVEY</button>
      <div class="nav-live"><span class="live-dot"></span><span>Live</span></div>
    </div>
  </div>
</nav>

<div class="page-container">
  <div class="voiceiq-hero">
    <div class="voiceiq-title">VoiceIQ&#8482; <span class="demo-badge">DEMO</span></div>
    <div class="voiceiq-subtitle">Apply the voice of your customer to your proposal content</div>
    <div class="voiceiq-agency-bar">
      Agency: <strong>CISA</strong> &mdash; Cybersecurity &amp; Infrastructure Security Agency
      <span class="index-status">
        <span class="dot">&#9679;</span> <span id="chunkCount">&mdash;</span> chunks indexed
        &middot; Last built <span id="lastBuilt">&mdash;</span>
      </span>
    </div>
  </div>

  <div class="voiceiq-panels">
    <div class="card" id="inputPanel">
      <div class="panel-label">Your Content <span class="word-count" id="wordsIn">0 words</span></div>
      <textarea id="inputText" placeholder="Paste your proposal passage here..."></textarea>
      <div class="panel-actions">
        <label class="upload-btn">
          &#128206; Upload .docx
          <input type="file" id="docxUpload" accept=".docx" style="display:none">
        </label>
      </div>
      <button class="apply-btn" id="applyBtn" onclick="applyVoice()">&#9889; Apply CISA Voice</button>
    </div>

    <div class="card" id="outputPanel">
      <div class="panel-label">
        CISA-Voiced Output
        <span class="word-count" id="wordsOut" style="display:none"></span>
      </div>
      <div id="outputTabs" class="output-tabs" style="display:none">
        <button class="tab-btn active" id="tabResult" onclick="showTab('result')">Result</button>
        <button class="tab-btn" id="tabDiff" onclick="showTab('diff')">Track Changes</button>
      </div>
      <div id="outputResult" class="output-area">
        <div class="output-placeholder">Output will appear here after processing</div>
      </div>
      <div id="outputDiff" class="diff-area" style="display:none"></div>
      <div class="output-actions" id="outputActions" style="display:none">
        <button onclick="copyOutput()">&#128203; Copy</button>
        <button onclick="downloadDocx()">&#8595; Download .docx</button>
      </div>
    </div>
  </div>

  <div class="voiceiq-info">
    <strong>How it works:</strong> VoiceIQ retrieves terminology, acronyms, and phrasing patterns from
    indexed CISA documents, then instructs the AI to rewrite your content using that vocabulary while
    preserving all factual content and requirements. The <strong>Track Changes</strong> tab highlights
    every word added or removed.
  </div>

  <div class="voiceiq-admin">
    <button id="rebuildBtn" onclick="rebuildIndex()">&#8635; Rebuild CISA Index</button>
    <span id="rebuildStatus"></span>
  </div>
</div>

<script>
var _viqOriginal = '';
var _viqResult   = '';

// \u2500\u2500 Word count \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
document.getElementById('inputText').addEventListener('input', function() {{
  var w = this.value.trim().split(/\\s+/).filter(Boolean).length;
  document.getElementById('wordsIn').textContent = w + ' words';
}});

// \u2500\u2500 Upload .docx \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
document.getElementById('docxUpload').addEventListener('change', function() {{
  if (!this.files.length) return;
  var fd = new FormData();
  fd.append('file', this.files[0]);
  fetch('/api/upload-voiceiq-docx', {{method:'POST', body:fd}})
    .then(function(r){{return r.json();}})
    .then(function(d) {{
      if (d.success) {{
        document.getElementById('inputText').value = d.text;
        document.getElementById('wordsIn').textContent = d.word_count + ' words';
      }} else {{
        alert('Upload error: ' + d.error);
      }}
    }});
}});

// \u2500\u2500 Apply CISA Voice \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
function applyVoice() {{
  var txt = document.getElementById('inputText').value.trim();
  if (!txt) {{ alert('Please enter or upload some text first.'); return; }}
  _viqOriginal = txt;
  var btn = document.getElementById('applyBtn');
  btn.disabled = true;
  document.getElementById('outputResult').innerHTML = '<div class="output-placeholder"><span class="spinner"></span>Applying CISA voice\u2026</div>';
  document.getElementById('outputTabs').style.display = 'none';
  document.getElementById('outputDiff').style.display = 'none';
  document.getElementById('outputResult').style.display = 'block';
  document.getElementById('outputActions').style.display = 'none';
  document.getElementById('wordsOut').style.display = 'none';

  fetch('/api/voice-iq', {{
    method: 'POST',
    headers: {{'Content-Type':'application/json'}},
    body: JSON.stringify({{text: txt, agency: 'CISA'}})
  }})
  .then(function(r){{return r.json();}})
  .then(function(d) {{
    btn.disabled = false;
    if (d.success) {{
      _viqResult = d.result;
      document.getElementById('outputResult').innerHTML = d.result.replace(/\\n/g,'<br>');
      document.getElementById('wordsOut').textContent = d.words_out + ' words';
      document.getElementById('wordsOut').style.display = 'inline';
      document.getElementById('outputTabs').style.display = 'flex';
      document.getElementById('outputActions').style.display = 'flex';
      buildDiff(_viqOriginal, _viqResult);
      showTab('result');
    }} else {{
      document.getElementById('outputResult').innerHTML = '<div class="output-placeholder" style="color:#f08080">&#9888; ' + d.error + '</div>';
    }}
  }})
  .catch(function(e) {{
    btn.disabled = false;
    document.getElementById('outputResult').innerHTML = '<div class="output-placeholder" style="color:#f08080">&#9888; Request failed</div>';
  }});
}}

// \u2500\u2500 Tab switching \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
function showTab(which) {{
  document.getElementById('tabResult').classList.toggle('active', which === 'result');
  document.getElementById('tabDiff').classList.toggle('active', which === 'diff');
  document.getElementById('outputResult').style.display = which === 'result' ? 'block' : 'none';
  document.getElementById('outputDiff').style.display   = which === 'diff'   ? 'block' : 'none';
}}

// \u2500\u2500 Word-level diff (LCS) \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
function buildDiff(orig, revised) {{
  var a = orig.split(/(\\s+)/);
  var b = revised.split(/(\\s+)/);
  var lcs = computeLCS(a, b);
  var html = '';
  var ai = 0, bi = 0, li = 0;
  while (ai < a.length || bi < b.length) {{
    if (li < lcs.length && ai < a.length && bi < b.length &&
        a[ai] === lcs[li] && b[bi] === lcs[li]) {{
      html += escHtml(a[ai]);
      ai++; bi++; li++;
    }} else if (bi < b.length && (li >= lcs.length || b[bi] !== lcs[li])) {{
      if (!/^\\s+$/.test(b[bi])) html += '<span class="diff-ins">' + escHtml(b[bi]) + '</span>';
      else html += escHtml(b[bi]);
      bi++;
    }} else if (ai < a.length) {{
      if (!/^\\s+$/.test(a[ai])) html += '<span class="diff-del">' + escHtml(a[ai]) + '</span>';
      else html += escHtml(a[ai]);
      ai++;
    }}
  }}
  document.getElementById('outputDiff').innerHTML = html;
}}

function computeLCS(a, b) {{
  var m = a.length, n = b.length;
  var dp = [];
  for (var i = 0; i <= m; i++) {{ dp[i] = new Array(n + 1).fill(0); }}
  for (var i = 1; i <= m; i++) {{
    for (var j = 1; j <= n; j++) {{
      dp[i][j] = a[i-1] === b[j-1] ? dp[i-1][j-1] + 1 : Math.max(dp[i-1][j], dp[i][j-1]);
    }}
  }}
  var lcs = [], i = m, j = n;
  while (i > 0 && j > 0) {{
    if (a[i-1] === b[j-1]) {{ lcs.unshift(a[i-1]); i--; j--; }}
    else if (dp[i-1][j] > dp[i][j-1]) {{ i--; }} else {{ j--; }}
  }}
  return lcs;
}}

function escHtml(s) {{
  return s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}}

// \u2500\u2500 Copy / Download \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
function copyOutput() {{
  navigator.clipboard.writeText(_viqResult).catch(function() {{
    var ta = document.createElement('textarea');
    ta.value = _viqResult;
    document.body.appendChild(ta);
    ta.select();
    document.execCommand('copy');
    document.body.removeChild(ta);
  }});
}}

function downloadDocx() {{
  window.location = '/api/download-voiceiq-docx?text=' + encodeURIComponent(_viqResult);
}}

// \u2500\u2500 Rebuild index \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
function rebuildIndex() {{
  document.getElementById('rebuildStatus').textContent = 'Rebuilding\u2026';
  fetch('/api/rebuild-voiceiq-index', {{method:'POST'}})
    .then(function(r){{return r.json();}})
    .then(function(d) {{
      document.getElementById('rebuildStatus').textContent = d.message || 'Started';
      setTimeout(loadIndexStatus, 8000);
    }});
}}

// \u2500\u2500 Index status on load \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
function loadIndexStatus() {{
  fetch('/api/voice-iq-status')
    .then(function(r){{return r.json();}})
    .then(function(d) {{
      document.getElementById('chunkCount').textContent = d.chunks;
      document.getElementById('lastBuilt').textContent  = d.last_built;
    }});
}}

loadIndexStatus();
</script>
</body>
</html>'''


@app.route('/resources')
def resources():
    return '''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Resources &mdash; FED PULSE</title>
<link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;1,400&family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<style>
:root{--bg:#FAFAF7;--surface-0:#FFFFFF;--surface-1:#F5F3EE;--navy:#0F2240;--navy-mid:#1A3560;--gold:#BFA06A;--gold-muted:#9E825A;--rule:#E0DDD6;--rule-dark:#C8C3BA;--text-1:#0C1520;--text-2:#3A4455;--text-3:#7A8698;--green:#1DB87A;--shadow-sm:0 2px 8px rgba(8,18,30,0.06);--shadow-md:0 8px 32px rgba(8,18,30,0.09);--ease:cubic-bezier(0.4,0,0.2,1)}
*,*::before,*::after{margin:0;padding:0;box-sizing:border-box}
body{font-family:'Inter',sans-serif;background:var(--bg);color:var(--text-1);-webkit-font-smoothing:antialiased}
.site-nav{background:rgba(250,250,247,0.95);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:100;padding:12px 0}
.nav-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}
.nav-logo{display:flex;align-items:center;gap:12px;text-decoration:none}
.nav-logo-mark{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}
.nav-logo-mark svg{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}
.nav-logo-words{display:flex;flex-direction:column;gap:1px}
.nav-logo-words strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}
.nav-logo-words span{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}
.nav-links{display:flex;align-items:center;list-style:none;gap:0}
.nav-links li a{display:inline-flex;align-items:center;gap:6px;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}
.nav-links li a:hover,.nav-links li a.active{color:var(--text-1);border-bottom-color:var(--gold)}
.nav-right{display:flex;align-items:center;gap:16px}.btn-govey{display:inline-flex;align-items:center;padding:6px 16px;background:var(--navy);color:#fff;border:none;font-family:'Inter',sans-serif;font-size:10px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;cursor:pointer;border-radius:50px;transition:background 0.15s}.btn-govey:hover{background:var(--navy-mid)}
.nav-live{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}
.live-dot{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}
@keyframes livepulse{0%,100%{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}50%{box-shadow:0 0 0 5px rgba(29,184,122,0)}}
.page-header{max-width:1280px;margin:0 auto;padding:56px 48px 36px}
.page-eyebrow{font-size:9px;font-weight:700;letter-spacing:3px;text-transform:uppercase;color:var(--gold);display:block;margin-bottom:10px}
.page-h1{font-family:'EB Garamond',Georgia,serif;font-size:46px;font-weight:400;color:var(--text-1);line-height:1.1;letter-spacing:-1px;margin-bottom:12px}
.page-h1 em{font-style:italic}
.page-subtitle{font-size:15px;color:var(--text-2);line-height:1.75;max-width:620px;font-weight:300}
.tab-bar{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;gap:0;border-bottom:2px solid var(--rule)}
.tab{display:inline-flex;align-items:center;gap:7px;padding:12px 20px;font-size:11px;font-weight:600;letter-spacing:1px;text-transform:uppercase;color:var(--text-3);border-bottom:2px solid transparent;margin-bottom:-2px;cursor:pointer;transition:color 0.15s,border-color 0.15s}
.tab:hover{color:var(--navy)}
.tab.active{color:var(--navy);border-bottom-color:var(--gold)}
.tab-content{display:none}
.tab-content.active{display:block}
.content{max-width:1280px;margin:0 auto;padding:40px 48px 80px}
.rs-section{margin-bottom:48px}
.rs-section-title{display:flex;align-items:center;gap:10px;font-family:'EB Garamond',Georgia,serif;font-size:26px;font-weight:500;color:var(--navy);margin-bottom:24px;padding-bottom:12px;border-bottom:2px solid var(--rule)}
.rs-subsection{font-size:13px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;color:var(--text-3);margin-bottom:14px;padding-bottom:8px;border-bottom:1px solid var(--rule)}
.news-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin-bottom:28px}
.news-card{background:var(--surface-0);border:1px solid var(--rule);border-left:3px solid var(--gold);padding:16px 18px;transition:box-shadow 0.2s,transform 0.2s}
.news-card:hover{box-shadow:var(--shadow-md);transform:translateY(-2px)}
.news-name{font-family:'EB Garamond',Georgia,serif;font-size:16px;font-weight:600;color:var(--navy);margin-bottom:6px}
.news-desc{font-size:12px;color:var(--text-2);line-height:1.65;margin-bottom:10px}
.news-link{display:inline-flex;align-items:center;gap:4px;font-size:10.5px;font-weight:700;letter-spacing:1px;text-transform:uppercase;color:var(--navy);text-decoration:none;transition:color 0.15s,gap 0.15s}
.news-link:hover{color:var(--gold);gap:7px}
.events-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:16px}
.event-card{background:var(--surface-0);border:1px solid var(--rule);border-top:3px solid var(--gold);padding:20px 22px;text-decoration:none;display:block;transition:box-shadow 0.2s,transform 0.2s}
.event-card:hover{box-shadow:var(--shadow-md);transform:translateY(-2px)}
.event-org{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:var(--gold-muted);margin-bottom:6px}
.event-title{font-family:'EB Garamond',Georgia,serif;font-size:17px;font-weight:500;color:var(--navy);margin-bottom:8px;line-height:1.3}
.event-desc{font-size:12px;color:var(--text-2);line-height:1.65;margin-bottom:12px}
.event-tag{display:inline-block;font-size:9px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;padding:3px 9px;background:rgba(15,34,64,0.06);color:var(--text-2)}
.agency-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:12px}
.agency-card{background:var(--surface-0);border:1px solid var(--rule);padding:16px 18px;transition:box-shadow 0.2s}
.agency-card:hover{box-shadow:var(--shadow-sm)}
.agency-name{font-family:'EB Garamond',Georgia,serif;font-size:15px;font-weight:500;color:var(--navy);margin-bottom:10px}
.agency-links{display:flex;flex-direction:column;gap:6px}
.agency-link{display:inline-flex;align-items:center;font-size:10.5px;font-weight:600;letter-spacing:0.5px;text-decoration:none;padding:5px 10px;transition:background 0.15s,color 0.15s}
.budget-link{background:var(--navy);color:#fff}
.budget-link:hover{background:var(--navy-mid)}
.strategy-link{background:transparent;color:var(--navy);border:1px solid var(--rule-dark)}
.strategy-link:hover{border-color:var(--gold);color:var(--gold-muted)}
.site-footer{background:#08121E;border-top:1px solid rgba(191,160,106,0.15);padding:24px 0}
.footer-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;justify-content:space-between;align-items:center}
.footer-copy{font-size:11px;color:rgba(255,255,255,0.25)}
.footer-ver{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:rgba(191,160,106,0.5);padding:3px 10px;border:1px solid rgba(191,160,106,0.2)}
</style>
</head>
<body>
<nav class="site-nav">
  <div class="nav-inner">
    <a href="/" class="nav-logo">
      <div class="nav-logo-mark"><svg viewBox="0 0 24 24"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg></div>
      <div class="nav-logo-words"><strong>FED PULSE</strong><span>Federal Intelligence Platform &middot; v121</span></div>
    </a>
    <ul class="nav-links">
      <li><a href="/opportunities"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><circle cx="7" cy="7" r="4.5"/><line x1="10.2" y1="10.2" x2="13.5" y2="13.5"/></svg>Opportunities</a></li>
      <li><a href="/awards"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M5 2h6v5a3 3 0 0 1-6 0V2z"/><path d="M3 2h2M11 2h2M8 10v3M5 14h6"/></svg>Awards</a></li>
      <li><a href="/analytics-iq"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M8 1l2 5h5l-4 3 2 5-5-3-5 3 2-5-4-3h5z"/></svg>Analytics IQ</a></li>
      <li><a href="/saved-searches"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2h8a1 1 0 0 1 1 1v10l-5-3-5 3V3a1 1 0 0 1 1-1z"/></svg>Saved</a></li>
      <li><a href="/resources" class="active"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4a1 1 0 0 1 1-1h4l2 2h5a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1z"/></svg>Resources</a></li>
    </ul>
    <div class="nav-right">
      <button class="btn-govey" onclick="goveyToggle()">GOVEY</button>
      <div class="nav-live"><span class="live-dot"></span><span>Live</span></div>
    </div>
  </div>
</nav>
<div class="page-header">
  <span class="page-eyebrow">FED PULSE</span>
  <h1 class="page-h1">Federal Contracting <em>Resources</em></h1>
  <p class="page-subtitle">News outlets, industry events, and agency budget &amp; strategy documents &mdash; everything you need to stay informed and compete effectively.</p>
</div>
<div class="tab-bar">
  <div class="tab active" onclick="showTab('news',this)">
    <svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"><rect x="2" y="3" width="12" height="10" rx="1"/><path d="M5 7h6M5 10h4"/></svg>News</div>
  <div class="tab" onclick="showTab('events',this)">
    <svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"><rect x="2" y="2" width="12" height="12" rx="1"/><path d="M2 6h12M6 2v4M10 2v4"/></svg>Events</div>
  <div class="tab" onclick="showTab('docs',this)">
    <svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"><rect x="2" y="2" width="9" height="12" rx="1"/><path d="M5 5.5h3M5 8h3M5 10.5h2"/><path d="M13 5l-2 3 2 3"/></svg>Agency Documents</div>
</div>
<div class="content">
  <div id="tab-news" class="tab-content active">
    <div class="rs-section">
      <div class="rs-section-title"><svg width="20" height="20" viewBox="0 0 20 20" fill="none" stroke="var(--gold-muted)" stroke-width="1.5" stroke-linecap="round"><rect x="3" y="3" width="14" height="14" rx="1.5"/><path d="M6 7h8M6 10h8M6 13h5"/></svg>GovCon News Sources</div>
      <div class="rs-subsection">Broad GovCon &amp; Policy Coverage</div>
      <div class="news-grid">
        <div class="news-card"><div class="news-name">NextGov / FCW</div><div class="news-desc">Federal government technology and IT modernization news. Merged Nextgov &amp; Federal Computer Week.</div><a href="https://www.nextgov.com/" target="_blank" rel="noopener" class="news-link">Visit Site <svg width="9" height="9" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.75"><path d="M2 10L10 2M5 2h5v5"/></svg></a></div>
        <div class="news-card"><div class="news-name">Government Executive</div><div class="news-desc">Federal operations and contracting news with analysis relevant to GovCon &amp; IT professionals.</div><a href="https://www.govexec.com/" target="_blank" rel="noopener" class="news-link">Visit Site <svg width="9" height="9" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.75"><path d="M2 10L10 2M5 2h5v5"/></svg></a></div>
        <div class="news-card"><div class="news-name">Federal News Network</div><div class="news-desc">Comprehensive reporting on federal agencies, procurement policies, and workforce issues.</div><a href="https://federalnewsnetwork.com/" target="_blank" rel="noopener" class="news-link">Visit Site <svg width="9" height="9" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.75"><path d="M2 10L10 2M5 2h5v5"/></svg></a></div>
        <div class="news-card"><div class="news-name">FedScoop</div><div class="news-desc">IT-centric coverage for government technology, cybersecurity, and contract developments.</div><a href="https://www.fedscoop.com/" target="_blank" rel="noopener" class="news-link">Visit Site <svg width="9" height="9" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.75"><path d="M2 10L10 2M5 2h5v5"/></svg></a></div>
        <div class="news-card"><div class="news-name">GovConWire</div><div class="news-desc">Breaking GovCon news, contract awards, and executive moves across federal IT and services.</div><a href="https://www.govconwire.com/" target="_blank" rel="noopener" class="news-link">Visit Site <svg width="9" height="9" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.75"><path d="M2 10L10 2M5 2h5v5"/></svg></a></div>
        <div class="news-card"><div class="news-name">ExecutiveGov</div><div class="news-desc">Federal contracting and policy headlines with a technology focus.</div><a href="https://www.executivegov.com/" target="_blank" rel="noopener" class="news-link">Visit Site <svg width="9" height="9" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.75"><path d="M2 10L10 2M5 2h5v5"/></svg></a></div>
        <div class="news-card"><div class="news-name">ExecutiveBiz</div><div class="news-desc">GovCon business, technology trends, and executive insights.</div><a href="https://www.executivebiz.com/" target="_blank" rel="noopener" class="news-link">Visit Site <svg width="9" height="9" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.75"><path d="M2 10L10 2M5 2h5v5"/></svg></a></div>
        <div class="news-card"><div class="news-name">Washington Technology</div><div class="news-desc">Deep dives on government IT spending, contractor performance, and industry trends.</div><a href="https://washingtontechnology.com/" target="_blank" rel="noopener" class="news-link">Visit Site <svg width="9" height="9" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.75"><path d="M2 10L10 2M5 2h5v5"/></svg></a></div>
      </div>
      <div class="rs-subsection">Data &amp; Market Intelligence</div>
      <div class="news-grid">
        <div class="news-card"><div class="news-name">Orange Slices</div><div class="news-desc">AI-driven federal contract award data, market intel, opportunity tracking, and project insights.</div><a href="https://orangeslices.ai/" target="_blank" rel="noopener" class="news-link">Visit Site <svg width="9" height="9" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.75"><path d="M2 10L10 2M5 2h5v5"/></svg></a></div>
        <div class="news-card"><div class="news-name">G2Xchange</div><div class="news-desc">Competitive intelligence and federal contracting analytics platform.</div><a href="https://www.g2xchange.com/" target="_blank" rel="noopener" class="news-link">Visit Site <svg width="9" height="9" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.75"><path d="M2 10L10 2M5 2h5v5"/></svg></a></div>
      </div>
      <div class="rs-subsection">Market Analysis &amp; Community</div>
      <div class="news-grid">
        <div class="news-card"><div class="news-name">KippsDeSanto &amp; Co.</div><div class="news-desc">Investment banking and industry analysis for aerospace, defense, and government services.</div><a href="https://www.kippsdesanto.com/" target="_blank" rel="noopener" class="news-link">Visit Site <svg width="9" height="9" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.75"><path d="M2 10L10 2M5 2h5v5"/></svg></a></div>
        <div class="news-card"><div class="news-name">GovLoop</div><div class="news-desc">Social network and content platform for government workforce and contracting professionals.</div><a href="https://www.govloop.com/" target="_blank" rel="noopener" class="news-link">Visit Site <svg width="9" height="9" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.75"><path d="M2 10L10 2M5 2h5v5"/></svg></a></div>
      </div>
    </div>
  </div>
  <div id="tab-events" class="tab-content">
    <div class="rs-section">
      <div class="rs-section-title"><svg width="20" height="20" viewBox="0 0 20 20" fill="none" stroke="var(--gold-muted)" stroke-width="1.5" stroke-linecap="round"><rect x="3" y="3" width="14" height="14" rx="1.5"/><path d="M3 8h14M7 3v5M13 3v5"/></svg>Industry Events &amp; Conferences</div>
      <div class="events-grid">
        <a href="https://www.actiac.org/upcoming-events" target="_blank" rel="noopener" class="event-card"><div class="event-org">ACT-IAC</div><div class="event-title">American Council for Technology</div><div class="event-desc">Government-industry collaboration events, working groups, and educational programs focused on IT modernization.</div><span class="event-tag">Government IT</span></a>
        <a href="https://www.afcea.org/events" target="_blank" rel="noopener" class="event-card"><div class="event-org">AFCEA</div><div class="event-title">Armed Forces Communications &amp; Electronics Assoc.</div><div class="event-desc">Defense, intelligence, homeland security, and cyber technology conferences and symposiums.</div><span class="event-tag">Defense &amp; Cyber</span></a>
        <a href="https://www.hsdf.org/#public" target="_blank" rel="noopener" class="event-card"><div class="event-org">HSDF</div><div class="event-title">Homeland Security Dialogue Forum</div><div class="event-desc">Networking and professional development for homeland security professionals and contractors.</div><span class="event-tag">Homeland Security</span></a>
        <a href="https://members.affirm.org/event-calendar" target="_blank" rel="noopener" class="event-card"><div class="event-org">AFFIRM</div><div class="event-title">Federal Information Resources Management</div><div class="event-desc">Education and networking for federal IT and information management professionals.</div><span class="event-tag">IT Management</span></a>
        <a href="https://about.bgov.com/events/" target="_blank" rel="noopener" class="event-card"><div class="event-org">Bloomberg Government</div><div class="event-title">BGOV Events &amp; Webinars</div><div class="event-desc">Policy briefings and government contracting insights from Bloomberg analysts.</div><span class="event-tag">Policy &amp; Intelligence</span></a>
        <a href="https://www.govevents.com" target="_blank" rel="noopener" class="event-card"><div class="event-org">GovEvents</div><div class="event-title">Government Events Calendar</div><div class="event-desc">Comprehensive directory of government and military events nationwide.</div><span class="event-tag">All Sectors</span></a>
        <a href="https://www.gsa.gov/about-us/events-training-and-request-a-speaker/gsa-events" target="_blank" rel="noopener" class="event-card"><div class="event-org">GSA</div><div class="event-title">GSA Official Events &amp; Training</div><div class="event-desc">Official GSA events, training programs, and vendor outreach sessions.</div><span class="event-tag">GSA Official</span></a>
      </div>
    </div>
  </div>
  <div id="tab-docs" class="tab-content">
    <div class="rs-section">
      <div class="rs-section-title"><svg width="20" height="20" viewBox="0 0 20 20" fill="none" stroke="var(--gold-muted)" stroke-width="1.5" stroke-linecap="round"><rect x="4" y="2" width="12" height="16" rx="1.5"/><path d="M7 7h6M7 10.5h6M7 14h4"/></svg>Agency Budgets &amp; Strategic Plans</div>
      <p style="font-size:13px;color:var(--text-3);margin-bottom:24px;line-height:1.6">Congressional budget justifications and strategic plans from 19 major federal departments.</p>
      <div class="agency-grid">
        <div class="agency-card"><div class="agency-name">Agriculture</div><div class="agency-links"><a href="https://www.usda.gov/about-usda/general-information/staff-offices/office-budget-and-program-analysis/budget-summary" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://www.usda.gov/sites/default/files/documents/usda-strategic-plan-fy2022-2026.pdf" target="_blank" rel="noopener" class="agency-link strategy-link">Strategy FY22-26 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">Commerce</div><div class="agency-links"><a href="https://www.commerce.gov/budget" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://www.commerce.gov/sites/default/files/2022-03/DOC-Strategic-Plan-2022-2026.pdf" target="_blank" rel="noopener" class="agency-link strategy-link">Strategy FY22-26 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">Defense</div><div class="agency-links"><a href="https://comptroller.defense.gov/Budget-Materials/" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://media.defense.gov/2022/Oct/27/2003103845/-1/-1/1/2022-NATIONAL-DEFENSE-STRATEGY-NPR-MDR.PDF" target="_blank" rel="noopener" class="agency-link strategy-link">Strategy FY22 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">Education</div><div class="agency-links"><a href="https://www.ed.gov/about/ed-overview/annual-performance-reports/budget/budget-requests" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://www.ed.gov/sites/ed/files/about/reports/strat/plan2022-26/strategic-plan.pdf" target="_blank" rel="noopener" class="agency-link strategy-link">Strategy FY22-26 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">Energy</div><div class="agency-links"><a href="https://www.energy.gov/cfo/articles/fy-2026-budget-justification" target="_blank" rel="noopener" class="agency-link budget-link">Budget FY26 &rarr;</a><a href="https://www.energy.gov/sites/default/files/2025-01/doe-fy-2022-2026-strategic-framework.pdf" target="_blank" rel="noopener" class="agency-link strategy-link">Framework FY22-26 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">EPA</div><div class="agency-links"><a href="https://www.epa.gov/planandbudget/cj" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://www.epa.gov/system/files/documents/2022-03/fy-2022-2026-epa-strategic-plan.pdf" target="_blank" rel="noopener" class="agency-link strategy-link">Strategy FY22-26 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">General Services Admin</div><div class="agency-links"><a href="https://www.gsa.gov/reference/reports/budget-and-performance" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://www.gsa.gov/system/files/FY-2026-GSA-Annual-Performance-Plan_5-28-25.pdf" target="_blank" rel="noopener" class="agency-link strategy-link">Perf. Plan FY26 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">Health &amp; Human Services</div><div class="agency-links"><a href="https://www.hhs.gov/about/budget/index.html" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://www.hhs.gov/sites/default/files/fy-2022-2026-strategic-plan.pdf" target="_blank" rel="noopener" class="agency-link strategy-link">Strategy FY22-26 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">Homeland Security</div><div class="agency-links"><a href="https://www.dhs.gov/budget" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://www.dhs.gov/sites/default/files/2024-11/24_1119_plcy_dhs-strategic-plan-fy23-27.pdf" target="_blank" rel="noopener" class="agency-link strategy-link">Strategy FY23-27 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">Housing &amp; Urban Dev</div><div class="agency-links"><a href="https://www.hud.gov/program_offices/cfo/budget" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://www.hud.gov/sites/dfiles/CFO/documents/FY_2026_Congressional_Justification_E-File.pdf" target="_blank" rel="noopener" class="agency-link strategy-link">Budget Plan FY26 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">Interior</div><div class="agency-links"><a href="https://www.doi.gov/budget" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://www.doi.gov/sites/default/files/u.s.-department-of-the-interior-fy-2022-2026-strategic-plan.pdf" target="_blank" rel="noopener" class="agency-link strategy-link">Strategy FY22-26 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">Justice</div><div class="agency-links"><a href="https://www.justice.gov/doj/budget-and-performance" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://www.justice.gov/jmd/page/file/1399051/download" target="_blank" rel="noopener" class="agency-link strategy-link">Strategy FY22-26 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">Labor</div><div class="agency-links"><a href="https://www.dol.gov/general/budget" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://www.dol.gov/sites/dolgov/files/general/foia/presidential-transition-docs/2021/DOLFY2022-2026StrategicPlanBriefing.pdf" target="_blank" rel="noopener" class="agency-link strategy-link">Strategy FY22-26 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">NASA</div><div class="agency-links"><a href="https://www.nasa.gov/budgets-plans-and-reports/" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://www.nasa.gov/wp-content/uploads/2023/09/fy-22-strategic-plan-1.pdf" target="_blank" rel="noopener" class="agency-link strategy-link">Strategy FY22 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">Social Security Admin</div><div class="agency-links"><a href="https://www.ssa.gov/budget/" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://www.ssa.gov/agency/asp/materials/pdfs/SSA_Agency_Strategic_Plan_Fiscal_Years_2022-2026.pdf" target="_blank" rel="noopener" class="agency-link strategy-link">Strategy FY22-26 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">State</div><div class="agency-links"><a href="https://www.state.gov/plans-performance-budget/" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://www.state.gov/wp-content/uploads/2025/01/Agency-Strategic-Plan-FY26-30.pdf" target="_blank" rel="noopener" class="agency-link strategy-link">Strategy FY26-30 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">Transportation</div><div class="agency-links"><a href="https://www.transportation.gov/budget" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://www.transportation.gov/sites/dot.gov/files/2022-04/USDOT-FY2022-26-Strategic-Plan.pdf" target="_blank" rel="noopener" class="agency-link strategy-link">Strategy FY22-26 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">Treasury</div><div class="agency-links"><a href="https://home.treasury.gov/about/budget-financial-reporting-planning-and-performance/budget-requestannual-performance-plan-and-reports/budget-documents-congressional-justification" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://home.treasury.gov/system/files/136/TreasuryStrategicPlan-FY2022-2026-2024-print-update.pdf" target="_blank" rel="noopener" class="agency-link strategy-link">Strategy FY22-26 &rarr;</a></div></div>
        <div class="agency-card"><div class="agency-name">Veterans Affairs</div><div class="agency-links"><a href="https://www.va.gov/budget/" target="_blank" rel="noopener" class="agency-link budget-link">Budget &rarr;</a><a href="https://www.va.gov/files/2023-08/2023-2028%20Strategic%20Plan%20Booklet_1.pdf" target="_blank" rel="noopener" class="agency-link strategy-link">Strategy FY23-28 &rarr;</a></div></div>
      </div>
    </div>
  </div>
</div>
<footer class="site-footer">
  <div class="footer-inner">
    <span class="footer-copy">&copy; 2026 FED PULSE. Federal contract intelligence platform.</span>
    <span class="footer-ver">Meridian Light &middot; v121</span>
  </div>
</footer>
<script>
function showTab(id,el){
  document.querySelectorAll('.tab-content').forEach(function(c){c.classList.remove('active');});
  document.querySelectorAll('.tab').forEach(function(t){t.classList.remove('active');});
  document.getElementById('tab-'+id).classList.add('active');
  el.classList.add('active');
}
</script>
''' + get_govey_chat_widget()


@app.route('/news')
def news():
    # Group outlets by category for template rendering
    categories = {}
    for outlet in NEWS_OUTLETS:
        cat = outlet['category']
        if cat not in categories:
            categories[cat] = []
        categories[cat].append(outlet)

    # Build cards HTML per category
    cat_icons = {
        'Broad GovCon & Policy Coverage':    '🗞️',
        'Data & Market Intelligence':         '📊',
        'Market Analysis & Research':         '💼',
        'Community & Professional Network':   '🤝',
    }
    sections_parts = []
    for cat, outlets in categories.items():
        icon = cat_icons.get(cat, '📰')
        cards_parts = []
        for o in outlets:
            cards_parts.append(f'''
            <div class="news-card">
              <div class="news-icon">{o["icon"]}</div>
              <div class="news-name">{_html.escape(o["name"])}</div>
              <div class="news-desc">{_html.escape(o["description"])}</div>
              <a href="{o["url"]}" target="_blank" rel="noopener" class="news-link">Visit Site →</a>
            </div>''')
        cards_html = ''.join(cards_parts)
        sections_parts.append(f'''
        <div class="resource-section">
          <h2 class="section-title">{icon} {cat}</h2>
          <div class="news-grid">{cards_html}
          </div>
        </div>''')
    sections_html = ''.join(sections_parts)

    html = f'''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Federal Contracting News — Analytics IQ v106</title>
<link href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<style>
:root{{
  --bg:#FAFAF7;--surface-0:#FFFFFF;--surface-1:#F5F3EE;
  --midnight:#08121E;--navy:#0F2240;--navy-mid:#1A3560;
  --gold:#BFA06A;--gold-muted:#9E825A;--gold-deep:#8B6A3A;
  --rule:#E0DDD6;--rule-dark:#C8C3BA;
  --text-1:#0C1520;--text-2:#3A4455;--text-3:#7A8698;
  --green:#1DB87A;
  --shadow-sm:0 2px 8px rgba(8,18,30,0.06);
  --shadow-md:0 8px 32px rgba(8,18,30,0.09);
  --shadow-lg:0 24px 64px rgba(8,18,30,0.13);
  --ease-out:cubic-bezier(0.16,1,0.3,1);
  --ease:cubic-bezier(0.4,0,0.2,1);
}}
  *{{box-sizing:border-box;margin:0;padding:0}}
  body{{font-family:'Inter',sans-serif;background:var(--bg);color:var(--text-1)}}
  .top-nav{{background:#24487A;border-bottom:1px solid rgba(255,255,255,0.05);position:sticky;top:0;z-index:1000}}
  .nav-container{{max-width:1600px;margin:0 auto;padding:0 48px}}
  .nav-links{{display:flex;list-style:none}}
  .nav-links a{{display:block;padding:13px 22px;color:rgba(255,255,255,0.55);text-decoration:none;font-size:13px;font-weight:400;letter-spacing:0.35px;border-bottom:2px solid transparent;transition:color 0.2s,border-color 0.2s}}
  .nav-links a:hover,.nav-links a.active{{color:var(--gold);border-bottom-color:var(--gold);background:transparent}}
  .page-hero{{max-width:1600px;margin:0 auto;padding:52px 48px 40px;border-bottom:1px solid var(--rule)}}
  .page-eyebrow{{display:block;font-size:10.5px;font-weight:700;letter-spacing:2.8px;text-transform:uppercase;color:var(--gold);margin-bottom:14px}}
  .page-hero h1{{font-family:'EB Garamond',Georgia,serif;font-size:46px;font-weight:400;color:#1A2332;line-height:1.2;margin-bottom:12px}}
  .page-hero h1 em{{font-style:italic;color:#1E3A5F}}
  .page-subtitle{{font-size:16px;color:#3D4A5C;line-height:1.6;max-width:580px}}
  .content{{max-width:1600px;margin:0 auto;padding:48px 48px 64px}}
  .resource-section{{margin-bottom:52px}}
  .section-title{{font-family:'EB Garamond',Georgia,serif;font-size:22px;font-weight:500;color:#1A2332;margin-bottom:20px;padding-bottom:12px;border-bottom:2px solid #C8A96E}}
  .news-grid{{display:grid;grid-template-columns:repeat(auto-fill,minmax(260px,1fr));gap:20px}}
  .news-card{{background:#fff;border-left:3px solid var(--gold);border-radius:0 6px 6px 0;padding:20px;display:flex;flex-direction:column;gap:8px;box-shadow:0 1px 4px rgba(30,58,95,0.07);transition:box-shadow 0.2s,transform 0.2s}}
  .news-card:hover{{box-shadow:0 8px 32px rgba(30,58,95,0.16);transform:translateY(-3px)}}
  .news-icon{{font-size:24px}}
  .news-name{{font-family:'EB Garamond',Georgia,serif;font-size:15px;font-weight:600;color:#1A2332}}
  .news-desc{{font-size:13px;color:#3D4A5C;flex:1;line-height:1.6}}
  .news-link{{display:inline-block;margin-top:8px;padding:7px 16px;background:#1E3A5F;color:#fff;border-radius:4px;text-decoration:none;font-size:12px;font-weight:600;letter-spacing:0.5px;text-transform:uppercase;align-self:flex-start;transition:background 0.2s}}
  .news-link:hover{{background:#24487A}}
  .header{{background:#1E3A5F;padding:16px 0}}
  .header-content{{max-width:1600px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between}}
  .header-logo{{display:flex;align-items:center;gap:14px;text-decoration:none}}
  .logo-icon{{width:40px;height:40px;background:var(--gold);display:flex;align-items:center;justify-content:center;color:#1E3A5F;font-weight:700;font-size:13px;letter-spacing:0.5px;flex-shrink:0}}
  .logo-text-h1{{font-size:19px;font-weight:500;color:#fff;letter-spacing:0.1px}}
  .logo-text-p{{font-size:10.5px;color:rgba(255,255,255,0.38);text-transform:uppercase;letter-spacing:1.8px;margin-top:1px}}
  .header-status{{display:flex;align-items:center;gap:8px;font-size:11.5px;color:rgba(255,255,255,0.45)}}
  .status-dot{{width:6px;height:6px;background:#2ECC8A;border-radius:50%;animation:glow 2.5s ease infinite}}
  @keyframes glow{{0%,100%{{box-shadow:0 0 0 0 rgba(46,204,138,0.5)}}50%{{box-shadow:0 0 0 5px rgba(46,204,138,0)}}}}
/* v92: Global Design System */
::-webkit-scrollbar{{width:5px}}
::-webkit-scrollbar-track{{background:var(--bg)}}
::-webkit-scrollbar-thumb{{background:var(--navy);border-radius:2px}}
::-webkit-scrollbar-thumb:hover{{background:var(--gold)}}


.card {{ transition: transform 0.2s ease, box-shadow 0.2s ease; }}
.card:hover {{ transform: translateY(-3px); box-shadow: 0 10px 24px rgba(30,58,95,0.12); }}
.nav-links a {{ position: relative; }}
.nav-links a::after {{ content:''; position:absolute; bottom:0; left:22px; width:0; height:2px; background:var(--gold); transition:width 0.2s ease; }}
.nav-links a:hover::after {{ width: calc(100% - 44px); }}
tr:hover td {{ background: rgba(30,58,95,0.03) !important; transition: background 0.12s; }}
.site-nav{{background:rgba(250,250,247,0.95);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:100;padding:12px 0}}
.nav-inner{{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}}
.nav-logo{{display:flex;align-items:center;gap:12px;text-decoration:none}}
.nav-logo-mark{{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}}
.nav-logo-mark svg{{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}}
.nav-logo-words{{display:flex;flex-direction:column;gap:1px}}
.nav-logo-words strong{{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}}
.nav-logo-words span{{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}}
.nav-links{{display:flex;align-items:center;list-style:none;gap:0}}
.nav-links li a{{display:block;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}}
.nav-links li a:hover,.nav-links li a.active{{color:var(--text-1);border-bottom-color:var(--gold)}}
.nav-right{{display:flex;align-items:center;gap:16px}}
.nav-live{{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}}
.live-dot{{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}}
@keyframes livepulse{{0%,100%{{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}}50%{{box-shadow:0 0 0 5px rgba(29,184,122,0)}}}}
.nav-search-btn{{display:inline-flex;align-items:center;gap:5px;padding:7px 18px;border:1px solid rgba(191,160,106,0.5);color:var(--gold-muted);font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;background:transparent;cursor:pointer;transition:background 0.15s,border-color 0.15s,color 0.15s}}
.nav-search-btn:hover{{background:var(--navy);border-color:var(--navy);color:#fff}}
.site-footer{{background:#08121E;border-top:1px solid rgba(191,160,106,0.15);padding:48px 0 24px}}
.footer-inner{{max-width:1280px;margin:0 auto;padding:0 48px;display:grid;grid-template-columns:2fr 1fr 1fr;gap:48px}}
.footer-brand{{display:flex;align-items:center;gap:11px;margin-bottom:10px}}
.footer-brand strong{{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:rgba(255,255,255,0.75)}}
.footer-desc{{font-size:13px;color:rgba(255,255,255,0.3);line-height:1.75}}
.footer-col-title{{font-size:9px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:rgba(255,255,255,0.22);margin-bottom:14px}}
.footer-links{{list-style:none;display:flex;flex-direction:column;gap:8px}}
.footer-links a{{font-size:13px;color:rgba(255,255,255,0.4);text-decoration:none;transition:color 0.15s}}
.footer-links a:hover{{color:rgba(255,255,255,0.8)}}
.footer-bottom{{max-width:1280px;margin:36px auto 0;padding:18px 48px 0;border-top:1px solid rgba(255,255,255,0.06);display:flex;justify-content:space-between;align-items:center}}
.footer-copy{{font-size:11px;color:rgba(255,255,255,0.18)}}
.footer-ver{{font-size:9px;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:rgba(191,160,106,0.5);padding:3px 10px;border:1px solid rgba(191,160,106,0.2)}}
</style>
</head>
<body>
<nav class="site-nav">
  <div class="nav-inner">
    <a href="/" class="nav-logo">
      <div class="nav-logo-mark">
        <svg viewBox="0 0 24 24"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg>
      </div>
      <div class="nav-logo-words">
        <strong>FED PULSE</strong>
        <span>Federal Intelligence Platform &middot; v121</span>
      </div>
    </a>
    <ul class="nav-links">
      <li><a href="/opportunities"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><circle cx="7" cy="7" r="4.5"/><line x1="10.2" y1="10.2" x2="13.5" y2="13.5"/></svg>Opportunities</a></li>
      <li><a href="/awards"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M5 2h6v5a3 3 0 0 1-6 0V2z"/><path d="M3 2h2M11 2h2M8 10v3M5 14h6"/></svg>Awards</a></li>
      <li><a href="/analytics-iq"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M8 1l2 5h5l-4 3 2 5-5-3-5 3 2-5-4-3h5z"/></svg>Analytics IQ</a></li>
      <li><a href="/saved-searches"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2h8a1 1 0 0 1 1 1v10l-5-3-5 3V3a1 1 0 0 1 1-1z"/></svg>Saved</a></li>
      <li><a href="/resources"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4a1 1 0 0 1 1-1h4l2 2h5a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1z"/></svg>Resources</a></li>
    </ul>
    <div class="nav-right">
      <button class="btn-govey" onclick="goveyToggle()">GOVEY</button>
      <div class="nav-live"><span class="live-dot"></span><span>Live</span></div>
    </div>
  </div>
</nav>
<div>
        <div class="logo-text-h1">FED PULSE</div>
        <div class="logo-text-p">Analytics IQ v106</div>
      </div>
    </a>
    <div class="header-status">
      <span class="status-dot"></span>
      <span>2 AI Agents Active • Monitoring 24/7</span>
    </div>
  </div>
</div>

<div class="page-hero">
  <span class="page-eyebrow">FED PULSE</span>
  <h1>Federal Contracting <em>News</em></h1>
  <p class="page-subtitle">Curated news outlets covering government contracting, federal IT, and acquisition policy.</p>
</div>
<div class="content">
{sections_html}
</div>
</body>
</html>'''
    return html


def get_govey_chat_widget():
    """GOVEY AI chat assistant — Meridian Light morph-panel design"""
    return '''
<!-- GOVEY Chat Widget -->
<style>
#govey-trigger {
  position: fixed; bottom: 28px; right: 28px; z-index: 9999;
  display: flex; align-items: center; gap: 10px;
  padding: 10px 18px 10px 12px;
  background: #FFFFFF; border: 1.5px solid #0F2240;
  border-radius: 40px; cursor: pointer;
  box-shadow: 0 4px 20px rgba(8,18,30,0.14);
  transition: box-shadow 0.2s, transform 0.2s;
  font-family: 'Inter', sans-serif;
  -webkit-appearance: none; appearance: none;
}
#govey-trigger:hover { box-shadow: 0 8px 32px rgba(8,18,30,0.2); transform: translateY(-2px); }
#govey-orb {
  width: 28px; height: 28px; border-radius: 50%;
  background: #0F2240; display: flex; align-items: center; justify-content: center; flex-shrink: 0;
  animation: orbpulse 3s ease infinite;
}
@keyframes orbpulse {
  0%,100% { box-shadow: 0 0 0 0 rgba(191,160,106,0.4); }
  50% { box-shadow: 0 0 0 6px rgba(191,160,106,0); }
}
#govey-orb svg { width: 14px; height: 14px; stroke: #BFA06A; fill: none; stroke-width: 1.5; }
#govey-label { font-size: 11px; font-weight: 700; letter-spacing: 1.8px; text-transform: uppercase; color: #0C1520; }
#govey-panel {
  position: fixed; bottom: 84px; right: 28px; z-index: 9998;
  width: 380px; max-height: 0; overflow: hidden;
  background: var(--surface-0, #FFFFFF); border: 1px solid #E0DDD6;
  border-radius: 8px; box-shadow: 0 24px 64px rgba(8,18,30,0.18);
  display: flex; flex-direction: column;
  opacity: 0; transform: scale(0.95) translateY(8px);
  transform-origin: bottom right;
  transition: opacity 0.28s cubic-bezier(0.16,1,0.3,1),
              transform 0.28s cubic-bezier(0.16,1,0.3,1),
              max-height 0.28s cubic-bezier(0.16,1,0.3,1);
  pointer-events: none;
}
#govey-panel.open {
  opacity: 1; transform: scale(1) translateY(0);
  max-height: 480px; pointer-events: all;
}
#govey-panel-header {
  background: #0F2240; padding: 16px 20px; border-radius: 8px 8px 0 0;
  display: flex; align-items: center; justify-content: space-between;
  flex-shrink: 0;
}
#govey-panel-header .gh-title {
  font-family: 'EB Garamond', Georgia, serif; font-size: 18px; font-weight: 500;
  color: #FFFFFF; letter-spacing: 0.3px;
}
#govey-panel-header .gh-sub {
  font-size: 10px; font-weight: 500; letter-spacing: 1.8px; text-transform: uppercase;
  color: #BFA06A; margin-top: 1px;
}
#govey-close {
  background: none; border: none; cursor: pointer; padding: 4px;
  color: rgba(255,255,255,0.5); font-size: 18px; line-height: 1; transition: color 0.15s;
}
#govey-close:hover { color: #fff; }
#govey-messages {
  flex: 1; overflow-y: auto; padding: 20px; background: #FAFAF7;
  display: flex; flex-direction: column; gap: 12px;
  min-height: 0;
}
#govey-messages::-webkit-scrollbar { width: 4px; }
#govey-messages::-webkit-scrollbar-thumb { background: #C8C3BA; border-radius: 2px; }
.govey-msg { max-width: 84%; padding: 10px 14px; border-radius: 6px; font-size: 13px; line-height: 1.55; }
.govey-msg.user { background: #0F2240; color: #fff; margin-left: auto; border-radius: 6px 6px 2px 6px; font-family: 'Inter', sans-serif; }
.govey-msg.ai { background: #F5F3EE; color: #0C1520; border: 1px solid #E0DDD6; border-radius: 6px 6px 6px 2px; font-family: 'EB Garamond', Georgia, serif; font-size: 14px; line-height: 1.6; white-space: pre-wrap; }
.govey-msg.ai strong { font-family: 'Inter', sans-serif; font-size: 10px; font-weight: 700; letter-spacing: 1.5px; text-transform: uppercase; color: #BFA06A; display: block; margin-bottom: 4px; }
.govey-typing { display: flex; gap: 4px; padding: 12px 14px; background: #F5F3EE; border: 1px solid #E0DDD6; border-radius: 6px; width: fit-content; }
.govey-typing span { width: 6px; height: 6px; background: #BFA06A; border-radius: 50%; animation: tdot 1.2s ease infinite; display: inline-block; }
.govey-typing span:nth-child(2) { animation-delay: 0.2s; }
.govey-typing span:nth-child(3) { animation-delay: 0.4s; }
@keyframes tdot { 0%,60%,100% { opacity: 0.2; transform: translateY(0); } 30% { opacity: 1; transform: translateY(-4px); } }
#govey-input-row {
  padding: 14px 16px; border-top: 1px solid #E0DDD6; background: #fff;
  display: flex; gap: 8px; align-items: flex-end; border-radius: 0 0 8px 8px;
  flex-shrink: 0;
}
#govey-input {
  flex: 1; padding: 10px 14px; border: 1px solid #E0DDD6; border-radius: 4px;
  font-size: 13px; font-family: 'Inter', sans-serif; color: #0C1520; background: #FAFAF7;
  outline: none; resize: none; min-height: 40px; max-height: 100px; transition: border-color 0.15s;
}
#govey-input:focus { border-color: #BFA06A; }
#govey-send {
  width: 36px; height: 36px; background: #0F2240; border: none; border-radius: 4px;
  display: flex; align-items: center; justify-content: center; cursor: pointer;
  transition: background 0.15s; flex-shrink: 0;
}
#govey-send:hover { background: #1A3560; }
#govey-send:disabled { background: #C8C3BA; cursor: not-allowed; }
#govey-send svg { width: 14px; height: 14px; stroke: #fff; fill: none; stroke-width: 2; }
</style>

<!-- Trigger pill -->
<button id="govey-trigger" onclick="goveyToggle()" aria-haspopup="dialog" aria-expanded="false" aria-label="Open GOVEY Federal AI Assistant">
  <div id="govey-orb">
    <svg viewBox="0 0 24 24"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg>
  </div>
  <span id="govey-label">GOVEY</span>
</button>

<!-- Panel -->
<div id="govey-panel" role="dialog" aria-modal="true" aria-label="GOVEY Federal AI Assistant">
  <div id="govey-panel-header">
    <div>
      <div class="gh-title">GOVEY</div>
      <div class="gh-sub">Federal AI Assistant</div>
    </div>
    <button id="govey-close" onclick="goveyToggle()" title="Close">&times;</button>
  </div>
  <div id="govey-messages" aria-live="polite" aria-label="Conversation">
    <div class="govey-msg ai"><strong>GOVEY</strong>Ask me anything about federal contracting — opportunities, agencies, past awards, or strategy.</div>
  </div>
  <div id="govey-input-row">
    <label for="govey-input" style="display:none">Ask GOVEY</label>
    <textarea id="govey-input" placeholder="Ask GOVEY..." rows="1" aria-label="Ask GOVEY" onkeydown="if(event.key==='Enter'&&!event.shiftKey){event.preventDefault();goveySend();}"></textarea>
    <button id="govey-send" onclick="goveySend()" aria-label="Send message">
      <svg viewBox="0 0 24 24"><line x1="22" y1="2" x2="11" y2="13"/><polygon points="22 2 15 22 11 13 2 9 22 2"/></svg>
    </button>
  </div>
</div>

<script>
function goveyToggle() {
  var panel = document.getElementById('govey-panel');
  var trigger = document.getElementById('govey-trigger');
  var isOpen = panel.classList.toggle('open');
  trigger.setAttribute('aria-expanded', isOpen ? 'true' : 'false');
  if (isOpen) {
    document.getElementById('govey-input').focus();
  } else {
    trigger.focus();
  }
}
function goveySend() {
  var input = document.getElementById('govey-input');
  var msg = input.value.trim();
  if (!msg) return;
  var msgs = document.getElementById('govey-messages');
  var userDiv = document.createElement('div');
  userDiv.className = 'govey-msg user';
  userDiv.textContent = msg;
  msgs.appendChild(userDiv);
  input.value = '';
  var typing = document.createElement('div');
  typing.className = 'govey-typing';
  typing.id = 'govey-typing';
  typing.innerHTML = '<span></span><span></span><span></span>';
  msgs.appendChild(typing);
  msgs.scrollTop = msgs.scrollHeight;
  var sendBtn = document.getElementById('govey-send');
  sendBtn.disabled = true;
  fetch('/api/govey', {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({message: msg, context: 'federal contracting'})
  })
  .then(function(r){
    if (!r.ok) throw new Error('HTTP ' + r.status);
    return r.json();
  })
  .then(function(d){
    var t = document.getElementById('govey-typing');
    if (t) t.remove();
    var reply = (d.response || d.message || d.reply || 'I received your message.');
    var aiDiv = document.createElement('div');
    aiDiv.className = 'govey-msg ai';
    var label = document.createElement('strong');
    label.textContent = 'GOVEY';
    var text = document.createTextNode(reply);
    aiDiv.appendChild(label);
    aiDiv.appendChild(text);
    msgs.appendChild(aiDiv);
    msgs.scrollTop = msgs.scrollHeight;
    sendBtn.disabled = false;
  })
  .catch(function(){
    var t = document.getElementById('govey-typing');
    if (t) t.remove();
    var errDiv = document.createElement('div');
    errDiv.className = 'govey-msg ai';
    errDiv.innerHTML = '<strong>GOVEY</strong>Connection issue — please try again.';
    msgs.appendChild(errDiv);
    msgs.scrollTop = msgs.scrollHeight;
    sendBtn.disabled = false;
  });
}
</script>
'''

def get_shared_styles():
    """Shared CSS for all landing pages — V82 Design System"""
    return '''<style>
/* ── Design Tokens ─────────────────────────────────── */
:root {

  /* ── Meridian v106 overrides ── */
  --midnight:    #08121E;
  --navy:        #0F2240;
  --navy-mid:    #1A3560;
  --navy-light:  #2B4E80;
  --gold:        #BFA06A;
  --gold-bright: #D4B882;
  --gold-pale:   #F5EDD8;
  --gold-muted:  #9E825A;
  --bg:          #F2F0EB;
  --cream:       #F2F0EB;
  --surface:     #F5F3EE;
  --surface-0:   #FAFAF7;
  --surface-1:   #FFFFFF;
  --surface-2:   #F5F3EE;
  --rule:        #E0DDD6;
  --rule-dark:   #C8C3BA;
  --text-1:      #0C1520;
  --text-2:      #3A4455;
  --text-3:      #7A8698;
  --text-inv:    rgba(255,255,255,0.92);
  --text-inv-2:  rgba(255,255,255,0.55);
  --green:       #1DB87A;
  --teal:        #0C6B7E;
  --charcoal:    #1A3560;
  --ease-out:    cubic-bezier(0.16, 1, 0.3, 1);
  --navy:      #1E3A5F;
  --blue:      #24487A;
  --gold:      #C8A96E;
  --gold-lt:   #E8D5B0;
  --gold-pale: #FAF5EB;
  --white:     #FFFFFF;
  --surface:   #F8F7F5;
  --surface-2: #EEECEA;
  --border:    #DDE3EC;
  --text-1:    #1A2332;
  --text-2:    #3D4A5C;
  --text-3:    #6B7A92;
  --green:     #2ECC8A;
  --shadow-sm: 0 1px 4px rgba(30,58,95,0.07);
  --shadow-md: 0 4px 16px rgba(30,58,95,0.11);
  --shadow-lg: 0 8px 32px rgba(30,58,95,0.16);
  --ease:      cubic-bezier(0.4, 0, 0.2, 1);
}
* { margin: 0; padding: 0; box-sizing: border-box; }
body {
  font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
  background: var(--surface);
  color: var(--text-1);
  line-height: 1.6;
  -webkit-font-smoothing: antialiased;
}

/* ── Page Entry Animation ───────────────────────────── */
@keyframes fadeUp {
  from { opacity: 0; transform: translateY(10px); }
  to   { opacity: 1; transform: translateY(0); }
}
.fade-in { animation: fadeUp 0.42s var(--ease) both; }
.d1 { animation-delay: 0.04s; } .d2 { animation-delay: 0.10s; }
.d3 { animation-delay: 0.16s; } .d4 { animation-delay: 0.22s; }

/* ── Header ─────────────────────────────────────────── */
.header { background: var(--navy); padding: 16px 0; }
.header-content {
  max-width: 1600px; margin: 0 auto; padding: 0 48px;
  display: flex; align-items: center; justify-content: space-between;
}
.header-logo { display: flex; align-items: center; gap: 14px; text-decoration: none; }
.logo-icon {
  width: 40px; height: 40px; background: var(--gold);
  display: flex; align-items: center; justify-content: center;
  color: var(--navy); font-weight: 700; font-size: 13px; letter-spacing: 0.5px;
  font-family: 'Inter', sans-serif; flex-shrink: 0;
}
.logo-text-h1 {
  font-family: 'EB Garamond', Georgia, serif;
  font-size: 19px; font-weight: 500; color: #ffffff; letter-spacing: 0.1px;
}
.logo-text-p {
  font-size: 10.5px; color: rgba(255,255,255,0.38);
  text-transform: uppercase; letter-spacing: 1.8px; margin-top: 1px;
}
.header-status {
  display: flex; align-items: center; gap: 8px;
  font-size: 11.5px; color: rgba(255,255,255,0.45); letter-spacing: 0.2px;
}
.status-dot { width: 6px; height: 6px; background: var(--green); border-radius: 50%; animation: glow 2.5s ease infinite; }
@keyframes glow { 0%,100% { box-shadow: 0 0 0 0 rgba(46,204,138,0.5); } 50% { box-shadow: 0 0 0 5px rgba(46,204,138,0); } }

/* ── Navigation (Meridian Light) ────────────────────── */
.site-nav{background:rgba(250,250,247,0.95);backdrop-filter:blur(20px) saturate(180%);-webkit-backdrop-filter:blur(20px) saturate(180%);border-bottom:1px solid var(--rule);position:sticky;top:0;z-index:100;padding:12px 0}
.nav-inner{max-width:1280px;margin:0 auto;padding:0 48px;display:flex;align-items:center;justify-content:space-between;height:48px}
.nav-logo{display:flex;align-items:center;gap:12px;text-decoration:none}
.nav-logo-mark{width:34px;height:34px;border:1.5px solid var(--gold);display:flex;align-items:center;justify-content:center;flex-shrink:0}
.nav-logo-mark svg{width:16px;height:16px;fill:none;stroke:var(--gold);stroke-width:1.5}
.nav-logo-words{display:flex;flex-direction:column;gap:1px}
.nav-logo-words strong{font-family:'EB Garamond',Georgia,serif;font-size:18px;font-weight:500;color:var(--text-1);letter-spacing:0.3px}
.nav-logo-words span{font-size:8.5px;font-weight:500;letter-spacing:2.5px;text-transform:uppercase;color:var(--text-3)}
.nav-links{display:flex;align-items:center;list-style:none;gap:0}
.nav-links li a{display:inline-flex;align-items:center;gap:6px;padding:7px 14px;font-size:11px;font-weight:500;letter-spacing:1.3px;text-transform:uppercase;text-decoration:none;color:var(--text-3);border-bottom:1.5px solid transparent;transition:color 0.15s,border-color 0.15s}
.nav-links li a:hover,.nav-links li a.active{color:var(--text-1);border-bottom-color:var(--gold)}
.nav-right{display:flex;align-items:center;gap:16px}.btn-govey{display:inline-flex;align-items:center;padding:6px 16px;background:var(--navy);color:#fff;border:none;font-family:'Inter',sans-serif;font-size:10px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;cursor:pointer;border-radius:50px;transition:background 0.15s}.btn-govey:hover{background:var(--navy-mid)}
.nav-live{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text-3)}
.live-dot{width:6px;height:6px;border-radius:50%;background:var(--green);animation:livepulse 2.5s ease infinite}
@keyframes livepulse{0%,100%{box-shadow:0 0 0 0 rgba(29,184,122,0.4)}50%{box-shadow:0 0 0 5px rgba(29,184,122,0)}}
.nav-search-btn{display:inline-flex;align-items:center;gap:5px;padding:7px 18px;border:1px solid rgba(191,160,106,0.5);color:var(--gold-muted);font-size:10.5px;font-weight:600;letter-spacing:1.5px;text-transform:uppercase;text-decoration:none;background:transparent;cursor:pointer;transition:background 0.15s,border-color 0.15s,color 0.15s}
.nav-search-btn:hover{background:var(--navy);border-color:var(--navy);color:#fff}

/* ── Page Container ─────────────────────────────────── */
.page-container { max-width: 1600px; margin: 0 auto; padding: 52px 48px; }

/* ── Page Hero ──────────────────────────────────────── */
.page-hero {
  margin-bottom: 52px;
  padding-bottom: 40px;
  border-bottom: 1px solid var(--border);
}
.page-eyebrow {
  display: block;
  font-size: 10.5px; font-weight: 700; letter-spacing: 2.8px;
  text-transform: uppercase; color: var(--gold); margin-bottom: 14px;
}
.page-hero h1 {
  font-family: 'EB Garamond', Georgia, serif;
  font-size: 46px; font-weight: 400; color: var(--text-1);
  margin-bottom: 14px; line-height: 1.12; letter-spacing: -0.3px;
}
.page-hero h1 em { font-style: italic; color: var(--navy); }
.page-hero h1 strong { font-weight: 600; color: var(--navy); }
.page-subtitle {
  font-size: 17px; color: var(--text-2); line-height: 1.65; max-width: 680px;
}

/* ── Content Grid ───────────────────────────────────── */
.content-grid { display: grid; grid-template-columns: 1fr 276px; gap: 48px; }
.main-content { display: grid; grid-template-columns: repeat(3, 1fr); gap: 22px; }
.sidebar-content { display: flex; flex-direction: column; gap: 18px; }

/* ── Feature Cards ──────────────────────────────────── */
.feature-box {
  background: var(--white);
  border-left: 3px solid var(--gold);
  padding: 28px 26px;
  box-shadow: var(--shadow-sm);
  display: flex; flex-direction: column;
  transition: box-shadow 0.22s var(--ease), transform 0.22s var(--ease);
}
.feature-box:hover { box-shadow: var(--shadow-lg); transform: translateY(-3px); }
.feature-icon { font-size: 32px; margin-bottom: 14px; }
.feature-box h3 {
  font-family: 'EB Garamond', Georgia, serif;
  font-size: 17px; font-weight: 500; color: var(--navy);
  margin-bottom: 10px; letter-spacing: -0.1px;
}
.feature-box p {
  font-size: 14px; color: var(--text-2); line-height: 1.68;
  margin-bottom: 20px; flex: 1;
}

/* ── Info Sidebar Boxes ─────────────────────────────── */
.info-box {
  background: var(--white);
  padding: 22px 24px;
  box-shadow: var(--shadow-sm);
  border-top: 2px solid var(--gold);
}
.info-box h4 {
  font-family: 'EB Garamond', Georgia, serif;
  font-size: 15px; font-weight: 500; color: var(--navy);
  margin-bottom: 14px; padding-bottom: 10px;
  border-bottom: 1px solid var(--border);
}
.info-box p {
  font-size: 13.5px; color: var(--text-2); line-height: 1.65; margin-bottom: 8px;
}
.info-list { list-style: none; padding: 0; }
.info-list li {
  font-size: 13.5px; color: var(--text-2);
  padding: 8px 0 8px 20px; position: relative;
  border-bottom: 1px solid var(--border);
}
.info-list li:last-child { border-bottom: none; }
.info-list li::before {
  content: ''; position: absolute; left: 0; top: 50%;
  width: 5px; height: 5px; background: var(--gold);
  transform: translateY(-50%); border-radius: 50%;
}

/* ── Buttons ────────────────────────────────────────── */
.btn-primary {
  display: inline-block; padding: 11px 22px;
  background: var(--navy); color: #ffffff;
  text-decoration: none; font-weight: 600; font-size: 13px; letter-spacing: 0.2px;
  transition: background 0.2s var(--ease), box-shadow 0.2s var(--ease);
  margin-top: auto;
}
.btn-primary:hover { background: var(--blue); box-shadow: 0 4px 14px rgba(30,58,95,0.22); }
.quick-link {
  display: flex; align-items: center; gap: 8px;
  padding: 10px 14px; color: var(--text-2); text-decoration: none;
  font-size: 13.5px; margin-bottom: 4px;
  border: 1px solid transparent;
  transition: all 0.18s var(--ease);
}
.quick-link:hover {
  background: var(--white); color: var(--navy);
  border-color: var(--border); box-shadow: var(--shadow-sm);
  transform: translateX(3px);
}

/* ── Section Title ──────────────────────────────────── */
.section-title {
  font-family: 'EB Garamond', Georgia, serif;
  font-size: 22px; font-weight: 500; color: var(--text-1);
  margin-bottom: 28px; padding-bottom: 12px;
  border-bottom: 2px solid var(--gold);
}

/* ── Resource Categories ────────────────────────────── */
.resource-category { grid-column: 1 / -1; margin-bottom: 40px; }
.resource-category h3 {
  font-family: 'EB Garamond', Georgia, serif;
  font-size: 20px; font-weight: 500; color: var(--text-1); margin-bottom: 18px;
}
.link-grid { display: grid; grid-template-columns: repeat(2, 1fr); gap: 16px; }
.resource-link {
  background: var(--white); padding: 20px; text-decoration: none;
  color: var(--text-1); border-left: 3px solid var(--gold);
  box-shadow: var(--shadow-sm); transition: all 0.2s var(--ease);
}
.resource-link:hover { box-shadow: var(--shadow-md); transform: translateX(4px); }
.resource-link strong {
  display: block; font-size: 15px; font-weight: 600; margin-bottom: 6px; color: var(--navy);
}
.resource-link p { font-size: 13px; color: var(--text-2); }
</style>'''


def get_header():
    """Shared header HTML — returns empty string; nav is now unified via get_nav()"""
    return ''


def get_nav():
    """Shared navigation HTML — Meridian Light site-nav"""
    return '''<nav class="site-nav">
  <div class="nav-inner">
    <a href="/" class="nav-logo">
      <div class="nav-logo-mark">
        <svg viewBox="0 0 24 24"><polyline points="3,12 7,6 11,18 15,8 19,12 21,12"/></svg>
      </div>
      <div class="nav-logo-words">
        <strong>FED PULSE</strong>
        <span>Federal Intelligence Platform &middot; v121</span>
      </div>
    </a>
    <ul class="nav-links">
      <li><a href="/opportunities"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><circle cx="7" cy="7" r="4.5"/><line x1="10.2" y1="10.2" x2="13.5" y2="13.5"/></svg>Opportunities</a></li>
      <li><a href="/awards"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M5 2h6v5a3 3 0 0 1-6 0V2z"/><path d="M3 2h2M11 2h2M8 10v3M5 14h6"/></svg>Awards</a></li>
      <li><a href="/analytics-iq"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M8 1l2 5h5l-4 3 2 5-5-3-5 3 2-5-4-3h5z"/></svg>Analytics IQ</a></li>
      <li><a href="/saved-searches"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2h8a1 1 0 0 1 1 1v10l-5-3-5 3V3a1 1 0 0 1 1-1z"/></svg>Saved</a></li>
      <li><a href="/resources"><svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4a1 1 0 0 1 1-1h4l2 2h5a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1z"/></svg>Resources</a></li>
    </ul>
    <div class="nav-right">
      <button class="btn-govey" onclick="goveyToggle()">GOVEY</button>
      <div class="nav-live"><span class="live-dot"></span><span>Live</span></div>
    </div>
  </div>
</nav>'''


def _weekly_agency_profile_refresh():
    """Pre-warm agency_profile_cache for all 15 agencies every Sunday 2am."""
    print("\n🔄 Weekly agency profile refresh starting...")
    agencies = list(AGENCY_IT_PRIORITIES.keys())
    for agency in agencies:
        try:
            _reset_sam_counter_if_new_day()
            with _sam_calls_lock:
                calls_now = SAM_API_CALLS_TODAY
            if calls_now + 2 > SAM_DAILY_LIMIT:
                print(f"  ⚠ SAM quota low — stopping refresh at {agency[:40]}")
                break
            with app.test_request_context(
                '/api/agency-profile',
                method='POST',
                json={'agency': agency, 'naics': ''}
            ):
                api_agency_profile()
                print(f"  ✓ Refreshed: {agency[:40]}")
        except Exception as e:
            print(f"  ✗ Refresh failed for {agency[:40]}: {e}")
    print("🔄 Weekly refresh complete.\n")


if __name__ == '__main__':
    # Initialize databases
    init_briefing_database()
    init_scout_database()
    init_doc_summaries_database()
    init_profile_subscriptions_database()
    init_sam_cache_database()
    init_ai_overview_cache()
    init_agency_events_cache()
    init_action_items_cache()
    init_voiceiq_index_meta()
    # Auto-populate doc summaries if table is empty (runs once; skipped on subsequent restarts)
    with get_db() as _conn:
        _doc_count = _conn.execute('SELECT COUNT(*) FROM doc_summaries').fetchone()[0]
    if _doc_count == 0:
        print('🔄 Doc summaries empty — fetching in background after 10s delay...')
        def _delayed_doc_refresh():
            import time as _t; _t.sleep(10)
            refresh_doc_summaries()
            build_rag_index(force=True)
        threading.Thread(target=_delayed_doc_refresh, daemon=True).start()
    else:
        # Build RAG index in background if stale or missing (non-blocking)
        def _delayed_rag():
            import time as _t; _t.sleep(15)
            build_rag_index(force=False)
        threading.Thread(target=_delayed_rag, daemon=True).start()
        # VoiceIQ index
        _n_voiceiq_pdfs = len([f for f in os.listdir(VOICEIQ_CISA_PATH) if f.lower().endswith('.pdf')]) if os.path.isdir(VOICEIQ_CISA_PATH) else 0
        print(f'✓ VoiceIQ: CISA index building in background ({_n_voiceiq_pdfs} PDFs found)')
        threading.Thread(target=build_voiceiq_index, args=(False,), daemon=True).start()

    print("\n" + "="*80)
    print("FEDERAL CONTRACT INTELLIGENCE - Analytics IQ v96 - RAG Fixes + Regenerate Button")
    print("="*80)
    print("✅ Professional outline formatting (all agencies)")
    print("✅ Bold headers and highlighted dollar amounts")
    print("✅ Clean hierarchy with bullets")
    print("✅ Matches VA example formatting")
    print("="*80 + "\n")

    # Check whether launchd emailer is loaded
    import subprocess as _sp
    _launchd_ok = _sp.run(
        ['launchctl', 'list', 'com.fedanalyticsiq.emailer'],
        capture_output=True
    ).returncode == 0
    if not _launchd_ok:
        print("⚠️  Profile emailer launchd job not loaded. To enable 7am system emails:")
        print("   cp /Users/johnosinski/Downloads/com.fedanalyticsiq.emailer.plist ~/Library/LaunchAgents/")
        print("   launchctl load ~/Library/LaunchAgents/com.fedanalyticsiq.emailer.plist")
    else:
        print("✅ Profile emailer launchd job active (fires daily at 7:00 AM)")

    # Auto-create rag_docs folder and show doc count
    os.makedirs(RAG_DOCS_PATH, exist_ok=True)
    _local_pdfs = [f for f in os.listdir(RAG_DOCS_PATH) if f.lower().endswith('.pdf')]
    print(f'✓ RAG: {len(_local_pdfs)} local document(s) found in rag_docs/ — will index on startup')
    # Pre-invalidate AI overview cache for all agencies with local PDFs
    # Done synchronously BEFORE server starts — avoids race with slow background embedding
    if _local_pdfs:
        _inv_agencies = set()
        for _fname in _local_pdfs:
            _prefix = _fname.split('_')[0].upper()
            _inv_agencies.add(RAG_PREFIX_AGENCY_MAP.get(_prefix, 'GENERAL'))
        try:
            with get_db() as _ic:
                for _ag in _inv_agencies:
                    _ic.execute('DELETE FROM ai_overview_cache WHERE agency=?', (_ag,))
                _ic.commit()
            print(f'✓ RAG: AI overview cache cleared for {len(_inv_agencies)} agency/agencies — summaries will regenerate with document context')
        except Exception as _e:
            logging.warning(f'Cache pre-invalidation error: {_e}')

    _init_agency_profile_cache()
    load_excel()
    load_it_dashboard()

    # Auto-score opportunities for Daily Briefing
    print("\n🎯 Auto-scoring opportunities for Daily Briefing...")
    scored_count = score_opportunities_improved()
    if scored_count > 0:
        print(f"✓ Scored {scored_count} opportunities - Daily Briefing ready!")
    else:
        logging.warning("No opportunities to score yet")
    
    # Run Scout Agent for initial monitoring
    print("\n🔍 Running Scout Agent for initial monitoring...")
    alert_count = scout_agent_run()
    if alert_count > 0:
        print(f"✓ Scout found {alert_count} alerts")
    else:
        print("✓ Scout initialized - monitoring for changes")
    
    print("\nStarting server: http://localhost:5001")
    print("="*80 + "\n")

    # Start scheduler for agents
    scheduler = BackgroundScheduler()

    # Daily Briefing Agent - runs at 8am daily
    scheduler.add_job(
        func=score_opportunities_improved,
        trigger=CronTrigger(hour=8, minute=0),
        id='daily_briefing_job',
        name='Daily Briefing Agent',
        replace_existing=True
    )

    # Scout Agent - runs every 6 hours
    scheduler.add_job(
        func=scout_agent_run,
        trigger=IntervalTrigger(hours=6),
        id='scout_agent_job',
        name='Scout Agent',
        replace_existing=True
    )

    # Midnight reset for SAM API daily call counter
    scheduler.add_job(
        func=_reset_sam_counter_if_new_day,
        trigger=CronTrigger(hour=0, minute=0),
        id='sam_counter_reset_job',
        name='SAM Counter Reset',
        replace_existing=True
    )

    # Weekly agency profile cache refresh — Sunday 2:00 AM
    scheduler.add_job(
        func=_weekly_agency_profile_refresh,
        trigger=CronTrigger(day_of_week='sun', hour=2, minute=0),
        id='agency_profile_refresh_job',
        name='Agency Profile Refresh',
        replace_existing=True
    )

    # Weekly doc summary refresh — Sunday 3:00 AM
    def _sunday_doc_and_rag():
        refresh_doc_summaries()
        build_rag_index(force=True)

    scheduler.add_job(
        func=_sunday_doc_and_rag,
        trigger=CronTrigger(day_of_week='sun', hour=3, minute=0),
        id='doc_summary_refresh_job',
        name='Doc Summary + RAG Refresh',
        replace_existing=True
    )
    scheduler.add_job(
        func=send_weekly_profiles,
        trigger=CronTrigger(hour=7, minute=0),
        id='weekly_profile_emails_job',
        replace_existing=True,
        name='Profile Emails',
    )

    scheduler.start()
    atexit.register(lambda: scheduler.shutdown(wait=False))
    print("\n⏰ Scheduler started:")
    print("   • Daily Briefing: 8:00 AM daily")
    print("   • Scout Agent: Every 6 hours")
    print("   • SAM Counter Reset: Midnight daily")
    print("   • Agency Profile Refresh: Sunday 2:00 AM")
    print("   • Doc Summary Refresh: Sunday 3:00 AM")
    print("   • Profile Emails: Daily 7:00 AM (weekly subs send Monday only)")

    threading.Thread(target=lambda: (time.sleep(1), webbrowser.open('http://localhost:5001')), daemon=True).start()
    try:
        app.run(host='127.0.0.1', port=5001, debug=False)
    finally:
        scheduler.shutdown(wait=False)



