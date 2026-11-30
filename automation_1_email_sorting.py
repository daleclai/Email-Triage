
"""
email_triage.py  --  Process 21.2 "Process emails" (JURI Benchmark) automation
 
What it does
  1. Reads emails (Gmail API, or a local .mbox export for testing / no-credentials use)
  2. Filters them with the search phrases + keyword variables in the CONFIG section
  3. Scores each email and sorts it into  RELEVANT / REVIEW / IRRELEVANT
       - REVIEW is the "Unsure -> review article" branch in the flowchart
  4. Pulls out the key data the flowchart asks for (Issuer, County, Election Date,
     PropNum, $ Req, Purpose, Purpose Description) so rows can be pre-populated
     in the Proposition Analysis spreadsheet
  5. Writes two CSVs (always) and, if --sheet-id is given, the same two tables
     into two tabs of a Google Sheet. Also (optionally) labels the emails in Gmail.
 
It never deletes anything. Irrelevant emails get a label so you can spot-check
them before deleting (the flowchart's "Delete Email" step stays a human call).
 
Setup (Gmail / Sheets mode)
  pip install google-api-python-client google-auth-oauthlib
  pip install requests beautifulsoup4        # only if you use --fetch-links
  Put credentials.json (OAuth desktop client, from Google Cloud Console) in this folder.
  In Google Cloud Console, enable both the Gmail API and the Google Sheets API
  for that OAuth client, or the Sheets calls will fail with a permission error.
 
Google Sheets output
  1. Create (or reuse) a Google Sheet and copy its ID out of the URL:
       https://docs.google.com/spreadsheets/d/<THIS LONG ID>/edit
  2. Run with --sheet-id <that ID>. The script creates the two tabs if they
     don't exist yet, and overwrites their contents each run (no duplicate rows).
 
Usage
  python email_triage.py --source gmail --days 30
  python email_triage.py --source gmail --days 30 --sheet-id 1AbC...xyz
  python email_triage.py --source gmail --days 30 --apply-labels
  python email_triage.py --source gmail --fetch-links        # also scan linked articles
  python email_triage.py --source mbox --mbox alerts.mbox --sheet-id 1AbC...xyz
"""
from __future__ import annotations
 
import argparse
import base64
import csv
import mailbox
import re
import sys
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta, timezone
from email import message_from_binary_file, policy
from email.utils import parsedate_to_datetime
from html import unescape
from pathlib import Path
from urllib.parse import parse_qs, urlparse
 
# =====================================================================
# CONFIG  --  edit these variables; nothing below needs to change
# =====================================================================
 
# --- Which emails to pull (the three Google Search alerts from 21.2) ---
SEARCH_PHRASES = ['"TX ISD Bonds"', '"TX ISD Vatre"', '"TX ISD Finance Attendance Credits"']
LOOKBACK_DAYS = 30
EXTRA_GMAIL_QUERY = ""            # e.g. 'from:googlealerts-noreply@google.com'
 
# --- Gmail labels applied with --apply-labels (flat names: no spaces or slashes) ---
LABELS = {"relevant": "ISD-Relevant", "review": "ISD-Review", "irrelevant": "ISD-Irrelevant"}
 
# --- Scoring thresholds ---
RELEVANT_MIN_SCORE = 10           # >= this (and Texas + election signals) -> RELEVANT
REVIEW_MIN_SCORE = 5              # >= this -> REVIEW, below -> IRRELEVANT
MAX_HITS_PER_TERM = 2             # a term repeated 10x doesn't count 10x
TEXAS_SCORE_CAP = 6               # "ISD" repeated shouldn't outweigh election signals
 
# --- Staleness: articles about old elections (flowchart: "1-2 years old") ---
# If the newest year mentioned in the email is earlier than the year of
# (email date - STALE_AFTER_DAYS), the email is treated as stale.
STALE_AFTER_DAYS = 120
STALE_PENALTY = 8
 
# --- Positive signals: (regex, weight, label). Case-insensitive unless it uses (?-i:...) ---
ELECTION_TERMS = [
    (r"\bbond election\b", 4, "bond election"),
    (r"\bvatre\b|voter[- ]approval tax rate election", 5, "VATRE"),
    (r"attendance credits?", 5, "attendance credits"),
    (r"\bproposition\b|\bprop\.?\s[A-Z0-9]\b", 2, "proposition"),
    (r"\bcalls?\b.{0,40}\belection\b|\bcalled\b.{0,20}\belection\b|\border(?:s|ed)\b.{0,20}\belection\b", 3, "election called"),
    (r"\bballot\b", 2, "ballot"),
    (r"\btax (?:rate|impact|increase)\b", 2, "tax rate/impact"),
    (r"\bbond\b", 1, "bond"),
    (r"\bearly voting\b|\belection day\b", 1, "early voting/election day"),
    (r"school (?:finance|funding)|recapture", 1, "school finance"),
]
TEXAS_TERMS = [
    (r"(?-i:\bC?ISD\b)", 4, "ISD"),
    (r"independent school district", 4, "independent school district"),
    (r"\btexas\b", 2, "Texas"),
    (r"(?-i:\bTX\b)", 1, "TX"),
    (r"(?-i:\bTEA\b)", 1, "TEA"),
]
 
# --- Negative signals: the "bogus emails" listed in the flowchart comments ---
# Status reports / bond ratings / construction progress on an EXISTING bond
SOFT_EXCLUDE_TERMS = [
    (r"bond rating|moody'?s|s&p global|\bfitch\b|rating (?:affirmed|upgrade|downgrade)", -4, "bond rating news"),
    (r"ribbon[- ]cutting|groundbreaking|grand opening|construction (?:update|progress)"
     r"|project (?:update|progress)|bond (?:program|projects?) (?:update|progress)"
     r"|substantial completion|now open", -4, "construction/project progress"),
]
# "People from the ISD who made bond" = criminal bail/bond, not a bond election
HARD_EXCLUDE_TERMS = [
    r"released on (?:a )?(?:\$[\d,]+ )?bond|posted bond|\bbail\b|arrested|indicted|\bsurety\b|\bjail\b|charged with",
]
# Out-of-state articles (flowchart: "articles from elections outside the state of Texas")
OUT_OF_STATE_PENALTY = -3
OUT_OF_STATE_CAP = -6
OTHER_STATES = [
    "Alabama", "Alaska", "Arizona", "Arkansas", "California", "Colorado", "Connecticut", "Delaware",
    "Florida", "Georgia", "Hawaii", "Idaho", "Illinois", "Indiana", "Iowa", "Kansas", "Kentucky",
    "Louisiana", "Maine", "Maryland", "Massachusetts", "Michigan", "Minnesota", "Mississippi",
    "Missouri", "Montana", "Nebraska", "Nevada", "New Hampshire", "New Jersey", "New Mexico",
    "New York", "North Carolina", "North Dakota", "Ohio", "Oklahoma", "Oregon", "Pennsylvania",
    "Rhode Island", "South Carolina", "South Dakota", "Tennessee", "Utah", "Vermont", "Virginia",
    "West Virginia", "Wisconsin", "Wyoming",
]
 
# --- Extraction ---
# Texas bond elections are held on uniform election dates: first Saturday in May,
# and the Tuesday after the first Monday in November. Used to pick the election date.
UNIFORM_DATE_RULES = [(5, 5), (11, 1)]   # (month, weekday) weekday: Mon=0 ... Sat=5
 
# --- Optional linked-article scanning (--fetch-links) ---
MAX_LINKS_PER_EMAIL = 3
MAX_ARTICLE_CHARS = 6000
SKIP_LINK_PARTS = ("unsubscribe", "google.com/alerts", "mailto:", "facebook.com", "twitter.com",
                   "linkedin.com", "support.google.com", "accounts.google.com")
 
# =====================================================================
# Data structures
# =====================================================================
 
 
@dataclass
class Email:
    id: str
    date: datetime
    sender: str
    subject: str
    plain: str = ""
    html: str = ""
 
 
@dataclass
class Result:
    email: Email
    bucket: str = "irrelevant"
    score: int = 0
    reasons: list = field(default_factory=list)
    fields: list = field(default_factory=list)   # one dict per election found (usually just one)
    links: list = field(default_factory=list)
 
 
# =====================================================================
# Text helpers
# =====================================================================
 
 
def html_to_text(html: str) -> str:
    html = re.sub(r"(?is)<(script|style).*?</\1>", " ", html)
    html = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>|</li>", "\n", html)
    return re.sub(r"[ \t]+", " ", unescape(re.sub(r"<[^>]+>", " ", html)))
 
 
def clean_link(url: str) -> str:
    """Unwrap Google redirect links (Google Alerts wraps every article URL)."""
    p = urlparse(url)
    if p.netloc.endswith("google.com") and p.path == "/url":
        q = parse_qs(p.query)
        for key in ("url", "q"):
            if key in q:
                return q[key][0]
    return url
 
 
def extract_links(*blobs: str) -> list:
    seen, out = set(), []
    for blob in blobs:
        for url in re.findall(r"https?://[^\s\"'<>)\]]+", unescape(blob)):
            url = clean_link(url.rstrip(".,;"))
            if url in seen or any(s in url.lower() for s in SKIP_LINK_PARTS):
                continue
            seen.add(url)
            out.append(url)
    return out
 
 
def strip_alert_labels(text: str) -> str:
    """Remove the alert names (e.g. 'TX ISD Bonds') so they don't inflate every score."""
    for phrase in SEARCH_PHRASES:
        text = re.sub(re.escape(phrase.strip('"')), " ", text, flags=re.I)
    return text
 
 
def fetch_article_text(url: str, timeout: int = 10) -> str:
    try:
        import requests
        from bs4 import BeautifulSoup
    except ImportError:
        print("  ! --fetch-links needs: pip install requests beautifulsoup4", file=sys.stderr)
        return ""
    try:
        r = requests.get(url, timeout=timeout, headers={"User-Agent": "Mozilla/5.0 (email-triage)"})
        if r.status_code != 200 or "html" not in r.headers.get("Content-Type", ""):
            return ""
        soup = BeautifulSoup(r.text, "html.parser")
        return " ".join(p.get_text(" ", strip=True) for p in soup.find_all("p"))[:MAX_ARTICLE_CHARS]
    except Exception:
        return ""   # paywalls, timeouts, etc. -- just skip
 
 
# =====================================================================
# Email sources
# =====================================================================
 
 
def build_gmail_query(days: int) -> str:
    phrases = " OR ".join(SEARCH_PHRASES)
    skip = " ".join(f"-label:{name}" for name in LABELS.values())   # don't reprocess labeled mail
    return f"newer_than:{days}d ({phrases}) {EXTRA_GMAIL_QUERY} {skip}".strip()
 
 
GMAIL_READONLY_SCOPE = "https://www.googleapis.com/auth/gmail.readonly"
GMAIL_MODIFY_SCOPE = "https://www.googleapis.com/auth/gmail.modify"
SHEETS_SCOPE = "https://www.googleapis.com/auth/spreadsheets"
 
 
def get_google_credentials(scopes: list):
    """One login that covers whatever mix of Gmail / Sheets access this run needs.
    The token is cached in token.json so you only approve access once."""
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials
    from google_auth_oauthlib.flow import InstalledAppFlow
 
    token_file = Path("token.json")
    creds = Credentials.from_authorized_user_file(str(token_file), scopes) if token_file.exists() else None
    # if a previous run only asked for a subset of these scopes, force a fresh login
    if creds and not set(scopes).issubset(set(creds.scopes or [])):
        creds = None
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            creds = InstalledAppFlow.from_client_secrets_file("credentials.json", scopes).run_local_server(port=0)
        token_file.write_text(creds.to_json())
    return creds
 
 
def gmail_service(creds):
    from googleapiclient.discovery import build
    return build("gmail", "v1", credentials=creds)
 
 
def sheets_service(creds):
    from googleapiclient.discovery import build
    return build("sheets", "v4", credentials=creds)
 
 
def _walk_parts(part):
    yield part
    for child in part.get("parts") or []:
        yield from _walk_parts(child)
 
 
def _b64(data: str) -> str:
    return base64.urlsafe_b64decode(data + "=" * (-len(data) % 4)).decode("utf-8", errors="replace")
 
 
def iter_gmail(service, query: str, limit: int = 0):
    token, count = None, 0
    while True:
        resp = service.users().messages().list(userId="me", q=query, pageToken=token, maxResults=100).execute()
        for ref in resp.get("messages", []):
            msg = service.users().messages().get(userId="me", id=ref["id"], format="full").execute()
            headers = {h["name"].lower(): h["value"] for h in msg["payload"].get("headers", [])}
            plain = html = ""
            for part in _walk_parts(msg["payload"]):
                data = part.get("body", {}).get("data")
                if not data:
                    continue
                if part["mimeType"] == "text/plain":
                    plain += _b64(data)
                elif part["mimeType"] == "text/html":
                    html += _b64(data)
            yield Email(
                id=msg["id"],
                date=datetime.fromtimestamp(int(msg["internalDate"]) / 1000, tz=timezone.utc),
                sender=headers.get("from", ""),
                subject=headers.get("subject", ""),
                plain=plain, html=html,
            )
            count += 1
            if limit and count >= limit:
                return
        token = resp.get("nextPageToken")
        if not token:
            return
 
 
def iter_mbox(path: str, limit: int = 0):
    box = mailbox.mbox(path, factory=lambda f: message_from_binary_file(f, policy=policy.default))
    for i, m in enumerate(box):
        if limit and i >= limit:
            return
        plain = html = ""
        for part in m.walk():
            try:
                if part.get_content_type() == "text/plain":
                    plain += part.get_content()
                elif part.get_content_type() == "text/html":
                    html += part.get_content()
            except Exception:
                continue
        try:
            when = parsedate_to_datetime(m["Date"])
        except Exception:
            when = datetime.now(timezone.utc)
        yield Email(id=str(i), date=when, sender=str(m["From"] or ""), subject=str(m["Subject"] or ""),
                    plain=plain, html=html)
 
 
# =====================================================================
# Scoring: relevant vs. irrelevant
# =====================================================================
 
 
def _score_group(text, terms, cap=None):
    total, reasons = 0, []
    for pattern, weight, label in terms:
        hits = min(len(re.findall(pattern, text, flags=re.I)), MAX_HITS_PER_TERM)
        if hits:
            total += weight * hits
            reasons.append(f"{weight * hits:+d} {label}")
    if cap is not None and total > cap:
        reasons.append(f"capped at {cap}")
        total = cap
    return total, reasons
 
 
def score_email(text: str, ref: date):
    """Returns (bucket, score, reasons)."""
    reasons = []
 
    if any(re.search(p, text, flags=re.I) for p in HARD_EXCLUDE_TERMS):
        return "irrelevant", -99, ["hard exclude: criminal bond/bail language"]
 
    texas, r1 = _score_group(text, TEXAS_TERMS, cap=TEXAS_SCORE_CAP)
    topic, r2 = _score_group(text, ELECTION_TERMS)
    soft, r3 = _score_group(text, SOFT_EXCLUDE_TERMS)
    reasons += r1 + r2 + r3
 
    states = [s for s in OTHER_STATES if re.search(rf"\b{s}\b", text)]
    state_pen = max(OUT_OF_STATE_PENALTY * len(states), OUT_OF_STATE_CAP) if states else 0
    if states:
        reasons.append(f"{state_pen:+d} out-of-state: {', '.join(states[:3])}")
 
    stale_pen = 0
    years = [int(y) for y in re.findall(r"\b(20[0-3]\d)\b", text)]
    if years:
        cutoff_year = (ref - timedelta(days=STALE_AFTER_DAYS)).year
        if max(years) < cutoff_year:
            stale_pen = -STALE_PENALTY
            reasons.append(f"{stale_pen:+d} stale (newest year mentioned: {max(years)})")
 
    score = texas + topic + soft + state_pen + stale_pen
    if topic > 0 and texas > 0 and score >= RELEVANT_MIN_SCORE:
        bucket = "relevant"
    elif topic > 0 and score >= REVIEW_MIN_SCORE and not (states and texas == 0):
        bucket = "review"
    else:
        bucket = "irrelevant"
    return bucket, score, reasons
 
 
# =====================================================================
# Key-data extraction (flowchart: IssuerName B, Type C, County D, Date E,
# PropNum F, $req H, Purpose I, Purpose Description J)
# =====================================================================
 
ISSUER_RE = re.compile(r"\b((?:[A-Z][\w'’\-\.]*\s+){1,4}(?:C?ISD|Independent School District))\b")
COUNTY_RE = re.compile(r"\b((?:[A-Z][a-z]+\s+){1,2}County)\b")
PROP_RE = re.compile(r"(?i:propositions?|props?\.?)\s+((?:[A-Z]|\d{1,2})(?:\s*(?:,|and|&)\s*(?:[A-Z]|\d{1,2})\b)*)\b")
DATE_RE = re.compile(r"\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+(\d{1,2})(?:st|nd|rd|th)?(?:,?\s+(20\d{2}))?\b", re.I)
MONEY_RE = re.compile(r"\$\s?(\d[\d,]*(?:\.\d+)?)\s?(million|billion|m|b)?\b", re.I)
LEADING_STOP = {"the", "in", "at", "of", "for", "and", "by", "from", "to", "near", "after", "with", "on"}
MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"]
 
# --- Tax impact (flowchart: Tax Impact = per proposition, Full Tax = if ALL propositions pass) ---
TAX_NO_INCREASE_RE = re.compile(
    r"no(?: new)? tax(?:es)?(?: rate)? increase|without raising (?:the )?tax(?:es)?"
    r"|no impact on (?:the )?tax rate|will not (?:raise|increase) (?:the )?tax(?:es)?", re.I)
TAX_CENTS_RE = re.compile(r"(\d+(?:\.\d+)?)[\s-]*cents?\b", re.I)
TAX_DOLLARS_PER_100_RE = re.compile(r"\$(\d+(?:\.\d+)?)\s*(?:per|/)\s*\$100", re.I)
 
# Each entry's own detection window when an article covers more than one district.
# Kept at 0: any backward overlap risks pulling the PREVIOUS district's county/amount
# into this one's segment (confirmed by testing against a real multi-district article).
ISSUER_SEGMENT_LOOKBEHIND = 0
 
 
def _clean_name(name: str) -> str:
    name = name.replace("Independent School District", "ISD")
    words = name.split()
    # drop leading words that are stopwords, OR that end in "." -- the latter catches a
    # sentence-starting word the regex swept up (e.g. "November. Frisco ISD" -> "Frisco ISD")
    while words and (words[0].lower().rstrip(".,;:") in LEADING_STOP or words[0].endswith(".")):
        words.pop(0)
    return " ".join(words)
 
 
def _top(counter: Counter, n=1):
    return [k for k, _ in counter.most_common(n)]
 
 
def extract_tax_impact(text: str):
    """Returns (TaxImpact, FullTax). Best-effort: we can't always tell a per-proposition
    figure apart from a combined total, so with only one figure found we use it for both;
    with several, the smallest is treated as Tax Impact and the largest as Full Tax."""
    if TAX_NO_INCREASE_RE.search(text):
        return "No increase", "No increase"
    found = [f"{v:g}\u00a2/$100" for v in sorted(set(float(x) for x in TAX_CENTS_RE.findall(text)))]
    found += [f"${v:g}/$100" for v in sorted(set(float(x) for x in TAX_DOLLARS_PER_100_RE.findall(text)))]
    if not found:
        return "", ""
    return found[0], found[-1]
 
 
def split_issuer_segments(text: str) -> list:
    """Splits one email's text into one chunk per DISTINCT school district mentioned,
    so an article covering several ISDs' elections extracts one row per district
    instead of merging all of them into a single row."""
    seen, starts = set(), []
    for m in ISSUER_RE.finditer(text):
        name = _clean_name(m.group(1))
        if len(name.split()) < 2 or name.split()[0].upper() in {"TX", "TEXAS"} or name in seen:
            continue
        seen.add(name)
        starts.append(m.start())
    if len(starts) <= 1:
        return [text]
    segments = []
    for i, start in enumerate(starts):
        end = starts[i + 1] if i + 1 < len(starts) else len(text)
        seg_start = max(0, start - ISSUER_SEGMENT_LOOKBEHIND)
        segments.append(text[seg_start:end])
    return segments
 
 
def _extract_fields_one(text: str, ref: date) -> dict:
    """Extraction for a single district's worth of text (one election)."""
    issuers = Counter(
        n for n in (_clean_name(m) for m in ISSUER_RE.findall(text))
        if len(n.split()) >= 2 and n.split()[0].upper() not in {"TX", "TEXAS"}
    )
    counties = Counter(c for c in (_clean_name(m) for m in COUNTY_RE.findall(text)) if len(c.split()) >= 2)
 
    # Election date: keep only Texas uniform election dates, pick the one nearest the email date
    candidates = set()
    for mon, day, yr in DATE_RE.findall(text):
        try:
            d = date(int(yr) if yr else ref.year, MONTHS.index(mon.lower()[:3]) + 1, int(day))
        except ValueError:
            continue
        if (d.month, d.weekday()) in UNIFORM_DATE_RULES:
            candidates.add(d)
    election_date = min(candidates, key=lambda d: abs((d - ref).days)).isoformat() if candidates else ""
 
    # Propositions: flowchart says use numbers, not letters
    props = set()
    for group in PROP_RE.findall(text):
        for tok in re.findall(r"[A-Z]|\d+", group):
            props.add(str(ord(tok) - 64) if tok.isalpha() else str(int(tok)))
    prop_nums = sorted(props, key=int) or ["1"]                 # default 1
 
    # Purpose: default Bond; VATRE / Attendance Credits -> Finance
    if re.search(r"\bvatre\b|voter[- ]approval tax rate", text, flags=re.I):
        purpose, desc = "Finance", "VATRE"
    elif re.search(r"attendance credits?", text, flags=re.I):
        purpose, desc = "Finance", "FAC"
    else:
        purpose, desc = "Bond", ""
 
    amounts = []
    for num, unit in MONEY_RE.findall(text):
        value = float(num.replace(",", ""))
        value *= {"million": 1e6, "m": 1e6, "billion": 1e9, "b": 1e9}.get(unit.lower(), 1)
        if value >= 100_000 and f"${value:,.0f}" not in amounts:
            amounts.append(f"${value:,.0f}")
 
    tax_impact, full_tax = extract_tax_impact(text)
 
    return {
        "IssuerName": (_top(issuers) or [""])[0],
        "OtherIssuers": "; ".join(_top(issuers, 5)[1:]),
        "IssuerType": "ISD" if issuers else "",
        "County": (_top(counties) or [""])[0],
        "ElectionDate": election_date,
        "PropNum": ";".join(prop_nums),
        "Purpose": purpose,
        "PurposeDescription": desc,
        "AmountsFound": "; ".join(amounts[:5]),
        "TaxImpact": tax_impact,
        "FullTax": full_tax,
    }
 
 
def extract_fields(text: str, ref: date) -> list:
    """Returns a LIST of field dicts: one per distinct school district found in the
    email, so a roundup article covering several ISDs' elections produces one row
    per district instead of merging everything into a single row."""
    segments = split_issuer_segments(text)
    results = [_extract_fields_one(seg, ref) for seg in segments]
    with_issuer = [r for r in results if r["IssuerName"]]
    return with_issuer or results[:1]
 
 
# =====================================================================
# Pipeline
# =====================================================================
 
 
def process(email: Email, fetch_links: bool) -> Result:
    body = email.plain if len(email.plain.strip()) > 80 else html_to_text(email.html) or email.plain
    links = extract_links(email.html, email.plain)
    text = strip_alert_labels(f"{email.subject}\n{body}")
 
    if fetch_links:
        for url in links[:MAX_LINKS_PER_EMAIL]:
            text += "\n" + fetch_article_text(url)
 
    bucket, score, reasons = score_email(text, email.date.date())
    fields = extract_fields(text, email.date.date()) if bucket != "irrelevant" else []
    return Result(email, bucket, score, reasons, fields, links)
 
 
def ensure_labels(service) -> dict:
    existing = {l["name"]: l["id"] for l in service.users().labels().list(userId="me").execute().get("labels", [])}
    ids = {}
    for bucket, name in LABELS.items():
        if name not in existing:
            existing[name] = service.users().labels().create(userId="me", body={"name": name}).execute()["id"]
        ids[bucket] = existing[name]
    return ids
 
 
def write_outputs(results: list, outdir: Path):
    outdir.mkdir(parents=True, exist_ok=True)
    order = {"relevant": 0, "review": 1, "irrelevant": 2}
 
    with open(outdir / "triage_all.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["bucket", "score", "date", "sender", "subject", "why", "first_link", "message_id"])
        for r in sorted(results, key=lambda r: (order[r.bucket], -r.score)):
            w.writerow([r.bucket, r.score, r.email.date.date(), r.email.sender, r.email.subject,
                        " | ".join(r.reasons), r.links[0] if r.links else "", r.email.id])
 
    cols = ["IssuerName", "IssuerType", "County", "ElectionDate", "PropNum", "AmountsFound",
            "Purpose", "PurposeDescription", "OtherIssuers"]
    with open(outdir / "proposition_analysis_rows.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Bucket", "Score"] + cols + ["SourceSubject", "SourceLink"])
        for r in sorted(results, key=lambda r: (order[r.bucket], -r.score)):
            if r.bucket == "irrelevant":
                continue
            w.writerow([r.bucket, r.score] + [r.fields.get(c, "") for c in cols]
                       + [r.email.subject, r.links[0] if r.links else ""])
 
 
def results_to_rows(results: list):
    """Build the two tables (as lists of rows) shared by the CSV writer and the Sheets writer."""
    order = {"relevant": 0, "review": 1, "irrelevant": 2}
    ordered = sorted(results, key=lambda r: (order[r.bucket], -r.score))
 
    all_rows = [["bucket", "score", "date", "sender", "subject", "why", "first_link", "message_id"]]
    for r in ordered:
        all_rows.append([r.bucket, r.score, str(r.email.date.date()), r.email.sender, r.email.subject,
                          " | ".join(r.reasons), r.links[0] if r.links else "", r.email.id])
 
    # Matches the client's existing Proposition Analysis header exactly, so this can be
    # pasted straight into their sheet with no reformatting.
    prop_header = ["IssuerName", "County", "ElecDate", "PropNum", "Results", "$req",
                   "PurposeDescription", "Comments", "VotesFor", "VotesAgainst",
                   "TAX Impact", "FULL TAX", "EYEAR", "PROP ID", "NEW COMMENTS", "URL"]
    prop_rows = [prop_header]
    for r in ordered:
        if r.bucket == "irrelevant":
            continue
        note = f"[{r.bucket.upper()} {r.score}] " + " | ".join(r.reasons)
        # one row PER ELECTION found in this email -- an article covering several
        # ISDs produces one row per ISD, not one merged row for the whole email
        for f in r.fields:
            elec_date = f.get("ElectionDate", "")
            eyear = elec_date[:4] if elec_date else str(r.email.date.year)
            purpose_desc = f.get("PurposeDescription") or f.get("Purpose", "")   # VATRE/FAC, else "Bond"
 
            prop_rows.append([
                f.get("IssuerName", ""),        # IssuerName
                f.get("County", ""),            # County
                elec_date,                      # ElecDate
                f.get("PropNum", ""),           # PropNum
                "",                              # Results        -- known only after the election
                f.get("AmountsFound", ""),      # $req
                purpose_desc,                    # PurposeDescription
                "",                              # Comments       -- left for the human reviewer
                "",                              # VotesFor       -- known only after the election
                "",                              # VotesAgainst   -- known only after the election
                f.get("TaxImpact", ""),         # TAX Impact
                f.get("FullTax", ""),           # FULL TAX
                eyear,                           # EYEAR
                "",                              # PROP ID        -- follows their own ID scheme
                note,                            # NEW COMMENTS   -- why the script flagged this email
                r.links[0] if r.links else "",  # URL
            ])
    return all_rows, prop_rows
 
 
def write_outputs(results: list, outdir: Path):
    outdir.mkdir(parents=True, exist_ok=True)
    all_rows, prop_rows = results_to_rows(results)
    with open(outdir / "triage_all.csv", "w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows(all_rows)
    with open(outdir / "proposition_analysis_rows.csv", "w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows(prop_rows)
 
 
def _cell(row: list, idx: int) -> str:
    return str(row[idx]).strip() if idx < len(row) and row[idx] is not None else ""
 
 
def _triage_row_key(row: list) -> str:
    """Dedup key for the Email Triage tab: the Gmail message_id (last column)."""
    return _cell(row, 7).upper()
 
 
def _prop_row_key(row: list) -> tuple:
    """Dedup key for the Proposition Rows tab: issuer + election date (or year if no
    date yet) + proposition number. Matches on the same election, not the exact text,
    so a re-run doesn't create a second row for something already logged by hand."""
    issuer = _cell(row, 0).upper()
    elec_date = _cell(row, 2)
    eyear = _cell(row, 12)
    prop_num = _cell(row, 3)
    return (issuer, elec_date or eyear, prop_num)
 
 
def read_sheet_rows(sheets_svc, sheet_id: str, tab_name: str) -> list:
    """Returns the tab's current rows (header included), or [] if the tab is new/empty."""
    try:
        resp = sheets_svc.spreadsheets().values().get(spreadsheetId=sheet_id, range=tab_name).execute()
        return resp.get("values", [])
    except Exception:
        return []   # tab doesn't exist yet, or has never had anything written to it
 
 
def write_to_sheet(sheets_svc, results: list, sheet_id: str, tab_all: str, tab_props: str):
    """Adds new rows to two tabs of an existing Google Sheet WITHOUT touching rows
    already there -- safe to run against a sheet someone is also entering data into
    by hand. Matching rows (by message ID for the triage log, by issuer+date+prop
    number for the proposition rows) are skipped instead of duplicated.
    sheet_id is the long ID in the sheet's URL:
      https://docs.google.com/spreadsheets/d/>>>THIS_PART<<</edit
    The sheet must already be shared with (or owned by) the Google account you log in with."""
    all_rows, prop_rows = results_to_rows(results)
 
    existing = {s["properties"]["title"] for s in
                sheets_svc.spreadsheets().get(spreadsheetId=sheet_id).execute()["sheets"]}
    missing = [name for name in (tab_all, tab_props) if name not in existing]
    if missing:
        sheets_svc.spreadsheets().batchUpdate(
            spreadsheetId=sheet_id,
            body={"requests": [{"addSheet": {"properties": {"title": n}}} for n in missing]},
        ).execute()
 
    for tab_name, rows, key_fn in ((tab_all, all_rows, _triage_row_key),
                                     (tab_props, prop_rows, _prop_row_key)):
        header, new_data = rows[0], rows[1:]
        existing_rows = read_sheet_rows(sheets_svc, sheet_id, tab_name)
 
        if not existing_rows:
            # brand-new / empty tab: write the header once, then the data
            sheets_svc.spreadsheets().values().update(
                spreadsheetId=sheet_id, range=f"{tab_name}!A1",
                valueInputOption="USER_ENTERED", body={"values": [header] + new_data},
            ).execute()
            continue
 
        already_there = {key_fn(r) for r in existing_rows[1:]}
        rows_to_add = [r for r in new_data if key_fn(r) not in already_there]
        if rows_to_add:
            sheets_svc.spreadsheets().values().append(
                spreadsheetId=sheet_id, range=tab_name,
                valueInputOption="USER_ENTERED", insertDataOption="INSERT_ROWS",
                body={"values": rows_to_add},
            ).execute()
 
 
def main():
    ap = argparse.ArgumentParser(description="Triage TX ISD bond/VATRE/FAC emails (Process 21.2)")
    ap.add_argument("--source", choices=["gmail", "mbox"], default="gmail")
    ap.add_argument("--mbox", help="path to .mbox file (with --source mbox)")
    ap.add_argument("--days", type=int, default=LOOKBACK_DAYS)
    ap.add_argument("--limit", type=int, default=0, help="stop after N emails (0 = all)")
    ap.add_argument("--fetch-links", action="store_true", help="also fetch and scan linked articles")
    ap.add_argument("--apply-labels", action="store_true", help="label emails in Gmail by bucket")
    ap.add_argument("--out", default="triage_output", help="folder for the CSV backup copies")
    ap.add_argument("--sheet-id", help="Google Sheet ID to write results into (from the sheet's URL)")
    ap.add_argument("--sheet-tab-all", default="Email Triage", help="tab name for the full email list")
    ap.add_argument("--sheet-tab-props", default="Proposition Rows", help="tab name for the extracted facts")
    args = ap.parse_args()
 
    # Work out which Google permissions this run actually needs, then log in once for all of them.
    scopes = []
    if args.source == "gmail":
        scopes.append(GMAIL_MODIFY_SCOPE if args.apply_labels else GMAIL_READONLY_SCOPE)
    if args.sheet_id:
        scopes.append(SHEETS_SCOPE)
    creds = get_google_credentials(scopes) if scopes else None
 
    gmail_svc = None
    if args.source == "gmail":
        gmail_svc = gmail_service(creds)
        query = build_gmail_query(args.days)
        print(f"Gmail query: {query}")
        emails = iter_gmail(gmail_svc, query, args.limit)
    else:
        if not args.mbox:
            ap.error("--mbox is required with --source mbox")
        emails = iter_mbox(args.mbox, args.limit)
 
    label_ids = ensure_labels(gmail_svc) if (gmail_svc and args.apply_labels) else {}
    results = []
    for em in emails:
        res = process(em, args.fetch_links)
        results.append(res)
        print(f"[{res.bucket.upper():10}] {res.score:>4}  {em.subject[:80]}")
        if label_ids:
            gmail_svc.users().messages().modify(
                userId="me", id=em.id, body={"addLabelIds": [label_ids[res.bucket]]}).execute()
 
    write_outputs(results, Path(args.out))          # CSV backup, always written
    if args.sheet_id:
        write_to_sheet(sheets_service(creds), results, args.sheet_id, args.sheet_tab_all, args.sheet_tab_props)
 
    counts = Counter(r.bucket for r in results)
    print(f"\nDone: {len(results)} emails -> relevant {counts['relevant']}, "
          f"review {counts['review']}, irrelevant {counts['irrelevant']}. "
          f"CSV backup in {args.out}/" + (f", Google Sheet updated." if args.sheet_id else ""))
 
 
if __name__ == "__main__":
    main()

