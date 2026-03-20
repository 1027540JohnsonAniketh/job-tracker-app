"""
Job Tracker App — FastAPI backend
Scrapes LinkedIn + Dice using the Voyager API, parses resume,
scores job matches, and outputs Excel + PDF reports.
"""
import asyncio, json, os, re, time, uuid, io, datetime, textwrap
import hashlib, shutil, sqlite3, subprocess, sys, base64, smtplib
from email.message import EmailMessage
from pathlib import Path
from typing import Optional

import uvicorn
from fastapi import FastAPI, UploadFile, File, Form, Request, BackgroundTasks
from fastapi.responses import HTMLResponse, FileResponse, JSONResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from fastapi.middleware.cors import CORSMiddleware

# ── optional heavy deps (imported lazily so startup is fast) ──────────────────
def _import(name):
    try:
        import importlib
        return importlib.import_module(name)
    except ImportError:
        return None

# ─────────────────────────────────────────────────────────────────────────────
BASE = Path(__file__).parent
OUTPUTS = BASE / "outputs"
OUTPUTS.mkdir(exist_ok=True)

app = FastAPI(title="Job Tracker")
app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_methods=["*"], allow_headers=["*"])

# Optional local .env loader (keeps deployment env vars as highest priority).
def _load_env_file(path: Path):
    if not path.exists():
        return
    try:
        for raw in path.read_text().splitlines():
            line = raw.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, val = line.split("=", 1)
            key = key.strip()
            val = val.strip().strip('"').strip("'")
            if key and key not in os.environ:
                os.environ[key] = val
    except Exception:
        pass


_load_env_file(BASE / ".env")

# In-memory job store keyed by session_id
SESSIONS: dict[str, dict] = {}
ENABLE_LINKEDIN_PERSONAL = os.getenv("ENABLE_LINKEDIN_PERSONAL", "true").strip().lower() not in {"0", "false", "no"}
DEFAULT_PUBLIC_MODE = os.getenv("DEFAULT_PUBLIC_MODE", "true").strip().lower() in {"1", "true", "yes"}

# Optional SMTP email delivery configuration (works well on Render).
SMTP_HOST = os.getenv("SMTP_HOST", "").strip()
SMTP_PORT = int(os.getenv("SMTP_PORT", "587"))
SMTP_USERNAME = os.getenv("SMTP_USERNAME", "").strip()
SMTP_PASSWORD = os.getenv("SMTP_PASSWORD", "").strip()
SMTP_FROM = os.getenv("SMTP_FROM", SMTP_USERNAME or "noreply@example.com").strip()
SMTP_USE_TLS = os.getenv("SMTP_USE_TLS", "true").strip().lower() not in {"0", "false", "no"}

# ── Known tech skills for extraction ─────────────────────────────────────────
TECH_SKILLS = [
    "python","java","javascript","typescript","go","golang","rust","c++","c#","ruby",
    "scala","kotlin","swift","php","r","matlab","bash","shell","powershell",
    "react","angular","vue","nextjs","nodejs","express","django","flask","fastapi",
    "spring","spring boot","hibernate","rails","laravel","graphql","rest","grpc",
    "aws","gcp","azure","kubernetes","docker","terraform","ansible","jenkins","github actions",
    "kafka","rabbitmq","redis","elasticsearch","solr","spark","hadoop","airflow","dbt",
    "postgresql","mysql","mongodb","dynamodb","cassandra","snowflake","bigquery","redshift",
    "machine learning","deep learning","pytorch","tensorflow","scikit-learn","mlops",
    "llm","langchain","rag","vector database","embeddings","transformers","hugging face",
    "microservices","distributed systems","system design","data structures","algorithms",
    "blockchain","solidity","ethereum","web3","defi","smart contracts",
    "ci/cd","devops","sre","observability","prometheus","grafana","datadog","splunk",
    "ios","android","react native","flutter","mobile",
    "security","penetration testing","oauth","iam","cryptography","zero trust",
    "data engineering","data pipeline","etl","data warehouse","analytics",
    "agile","scrum","product","leadership","architecture","cloud native",
]

# ── Sponsorship keywords ──────────────────────────────────────────────────────
NO_SPONSOR_KW  = ["will not sponsor","not able to sponsor","no sponsorship",
                   "us citizen","must be authorized","authorized to work without",
                   "no visa","citizen only","clearance required","us citizenship required"]
YES_SPONSOR_KW = ["will sponsor","visa sponsorship","h1b sponsor","h-1b sponsor",
                  "sponsorship available","immigration support","work authorization provided"]

# ── Known H1B sponsors ───────────────────────────────────────────────────────
KNOWN_SPONSORS = {"oracle","autodesk","john deere","allstate","anthropic","databricks",
                  "pagerduty","snowflake","hugging face","amazon","microsoft","google",
                  "meta","apple","ibm","intel","qualcomm","nvidia","cisco","salesforce",
                  "workday","servicenow","intuit","adobe","vmware","splunk","atlassian",
                  "crowdstrike","fortinet","paypal","ebay","linkedin","uber","lyft"}


# ═══════════════════════════════════════════════════════════════════════════════
# RESUME PARSER
# ═══════════════════════════════════════════════════════════════════════════════
def parse_resume(file_bytes: bytes, filename: str) -> dict:
    """Extract text + skills from uploaded resume."""
    text = ""
    filename_lower = filename.lower()

    if filename_lower.endswith(".pdf"):
        try:
            import fitz  # PyMuPDF
            doc = fitz.open(stream=file_bytes, filetype="pdf")
            text = "\n".join(page.get_text() for page in doc)
        except Exception as e:
            text = f"[PDF parse error: {e}]"

    elif filename_lower.endswith(".docx"):
        try:
            from docx import Document
            doc = Document(io.BytesIO(file_bytes))
            text = "\n".join(p.text for p in doc.paragraphs)
        except Exception as e:
            text = f"[DOCX parse error: {e}]"

    else:
        text = file_bytes.decode("utf-8", errors="ignore")

    text_lower = text.lower()

    # Extract matching skills
    found_skills = [s for s in TECH_SKILLS if s in text_lower]

    # Extract years of experience (rough)
    years_match = re.findall(r'(\d+)\+?\s*years?\s*(?:of\s*)?(?:experience|exp)', text_lower)
    max_years = max((int(y) for y in years_match), default=0)

    # Extract name (first two non-empty lines are usually name + contact)
    lines = [l.strip() for l in text.split("\n") if l.strip()]
    name = lines[0] if lines else "Candidate"

    # Extract email
    email_match = re.search(r'[\w.+-]+@[\w-]+\.[a-z]{2,}', text)
    email = email_match.group(0) if email_match else ""

    # Extract current/recent titles (look for Senior/Staff/Principal near Engineer/Developer)
    title_pattern = r'(senior|staff|principal|lead|sr\.?)\s+\w*\s*(?:software\s*)?(?:engineer|developer|architect|scientist|analyst)'
    title_matches = re.findall(title_pattern, text_lower)

    # Determine seniority level
    if any(s in text_lower for s in ["staff engineer","principal engineer","staff software"]):
        seniority = "Staff/Principal"
    elif any(s in text_lower for s in ["senior engineer","senior software","senior developer","sr. "]):
        seniority = "Senior"
    else:
        seniority = "Mid-Senior"

    return {
        "name": name,
        "email": email,
        "raw_text": text[:3000],  # keep for matching
        "skills": found_skills,
        "years_experience": max_years,
        "seniority": seniority,
        "title_keywords": list(set(title_matches[:5])),
    }


# ═══════════════════════════════════════════════════════════════════════════════
# LINKEDIN SCRAPER (Voyager API)
# ═══════════════════════════════════════════════════════════════════════════════
class LinkedInScraper:
    def __init__(self, csrf_token: str, li_at_cookie: str, extra_cookies: Optional[dict[str, str]] = None):
        self.csrf = self._normalize_csrf(csrf_token)
        self.li_at = li_at_cookie
        self.extra_cookies = extra_cookies or {}
        self._session = None
        self.last_diagnostics: dict = {}

    @staticmethod
    def _normalize_csrf(value: str) -> str:
        value = (value or "").strip().strip('"').strip("'")
        match = re.search(r'ajax:\d+', value)
        return match.group(0) if match else value

    @staticmethod
    def _jsession_cookie_value(csrf_token: str) -> str:
        csrf_token = LinkedInScraper._normalize_csrf(csrf_token)
        return f'"{csrf_token}"' if csrf_token else ""

    def _get_session(self):
        if self._session is None:
            import requests
            s = requests.Session()
            s.headers.update({
                "accept": "application/vnd.linkedin.normalized+json+2.1",
                "x-restli-protocol-version": "2.0.0",
                "csrf-token": self.csrf,
                "user-agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36",
                "x-li-lang": "en_US",
            })
            s.cookies.set("li_at", self.li_at, domain=".linkedin.com")
            jsessionid = self._jsession_cookie_value(self.csrf)
            if jsessionid:
                s.cookies.set("JSESSIONID", jsessionid, domain=".linkedin.com")
            # Add a safe subset of auxiliary LinkedIn cookies when available.
            # Some Voyager responses enforce stricter session checks than li_at + JSESSIONID alone.
            for name, value in self.extra_cookies.items():
                if name in {"li_at", "JSESSIONID"}:
                    continue
                safe_val = _sanitize_cookie_header_value(value)
                if safe_val:
                    s.cookies.set(name, safe_val, domain=".linkedin.com")
            self._session = s
        return self._session

    def fetch_profile(self, profile_url: str) -> dict:
        """Fetch LinkedIn profile data via Voyager API."""
        try:
            # Extract vanity name from URL
            vanity = profile_url.rstrip("/").split("/")[-1]
            if vanity.startswith("in/"):
                vanity = vanity[3:]

            s = self._get_session()
            url = f"https://www.linkedin.com/voyager/api/identity/dash/profiles?q=memberIdentity&memberIdentity={vanity}&decorationId=com.linkedin.voyager.dash.deco.identity.profile.FullProfile-91"
            resp = s.get(url, timeout=15)

            if resp.status_code != 200:
                return {"error": f"Profile fetch failed: {resp.status_code}", "vanity": vanity}

            data = resp.json()
            elements = data.get("elements", [])
            if not elements:
                return {"error": "No profile data found", "vanity": vanity}

            profile = elements[0]
            headline = profile.get("headline", "")
            summary  = profile.get("summary", "")

            # Extract skills from profile
            skills_data = profile.get("skills", {}).get("elements", [])
            profile_skills = [s.get("name", "") for s in skills_data if s.get("name")]

            # Extract positions
            positions = []
            for pos in profile.get("profilePositionGroups", {}).get("elements", [])[:5]:
                for p in pos.get("profilePositionInGroup", {}).get("elements", [])[:2]:
                    positions.append({
                        "title": p.get("title", ""),
                        "company": p.get("companyName", ""),
                        "description": (p.get("description") or "")[:200],
                    })

            return {
                "headline": headline,
                "summary": summary[:500],
                "skills": profile_skills,
                "positions": positions,
            }
        except Exception as e:
            return {"error": str(e)}

    def fetch_jobs(self, keywords: str, pages: int = 8, target_location: str = "United States") -> list[dict]:
        """Fetch jobs from Voyager API, paginating through pages."""
        import requests
        s = self._get_session()
        all_jobs = []
        seen_ids = set()
        self.last_diagnostics = {
            "pages_requested": pages,
            "pages_processed": 0,
            "last_status": None,
            "stop_reason": "",
            "last_redirect": "",
            "errors": [],
            "fallback_used": False,
            "fallback_jobs": 0,
        }

        for page in range(pages):
            start = page * 25
            url = (
                f"https://www.linkedin.com/voyager/api/voyagerJobsDashJobCards"
                f"?decorationId=com.linkedin.voyager.dash.deco.jobs.search.JobSearchCardsCollection-220"
                f"&count=25&q=jobSearch"
                f"&query=(origin:JOB_SEARCH_PAGE_OTHER_ENTRY,keywords:{requests.utils.quote(keywords)},"
                f"selectedFilters:(sortBy:List(DD),experience:List(4),workplaceType:List(2)),"
                f"spellCorrectionEnabled:true)&start={start}"
            )
            try:
                resp = s.get(url, timeout=15, allow_redirects=False)
                self.last_diagnostics["pages_processed"] = page + 1
                self.last_diagnostics["last_status"] = resp.status_code
                if resp.is_redirect:
                    self.last_diagnostics["stop_reason"] = "redirect_loop_or_auth_challenge"
                    self.last_diagnostics["last_redirect"] = resp.headers.get("location", "")[:240]
                    break
                if resp.status_code != 200:
                    self.last_diagnostics["stop_reason"] = f"http_{resp.status_code}"
                    break
                try:
                    data = resp.json()
                except Exception as e:
                    self.last_diagnostics["stop_reason"] = "invalid_json_response"
                    self.last_diagnostics["errors"].append(f"json_decode: {type(e).__name__}")
                    break
                cards = [
                    item for item in data.get("included", [])
                    if item.get("$type") == "com.linkedin.voyager.dash.jobs.JobPostingCard"
                    and item.get("jobPostingUrn") and item.get("title")
                ]
                for c in cards:
                    jid = c["jobPostingUrn"].split(":")[-1]
                    if jid in seen_ids:
                        continue
                    seen_ids.add(jid)

                    title    = (c.get("title") or {}).get("text", "").strip()
                    company  = (c.get("primaryDescription") or {}).get("text", "")
                    location = (c.get("secondaryDescription") or {}).get("text", "")
                    salary   = (c.get("tertiaryDescription") or {}).get("text", "")
                    ms = ((c.get("footerItems") or [{}])[0]).get("timeAt")
                    posted = datetime.datetime.fromtimestamp(ms/1000).strftime("%b %Y") if ms else "Mar 2026"

                    all_jobs.append({
                        "id": jid, "title": title, "company": company,
                        "location": location, "salary": salary, "posted": posted,
                        "source": "LinkedIn",
                    })
                time.sleep(0.3)  # polite delay
            except requests.exceptions.TooManyRedirects:
                self.last_diagnostics["stop_reason"] = "too_many_redirects"
                self.last_diagnostics["errors"].append("too_many_redirects")
                break
            except Exception as e:
                self.last_diagnostics["stop_reason"] = "request_exception"
                self.last_diagnostics["errors"].append(f"{type(e).__name__}: {str(e)[:180]}")
                break

        if not self.last_diagnostics["stop_reason"]:
            self.last_diagnostics["stop_reason"] = "completed"

        # Fallback path: Voyager can return redirect/auth challenges even with valid cookies.
        if (not all_jobs) and self.last_diagnostics["stop_reason"] in {
            "redirect_loop_or_auth_challenge", "too_many_redirects", "http_429", "http_999", "request_exception"
        }:
            fallback_jobs = fetch_linkedin_guest_jobs(keywords, pages=max(1, pages), target_location=target_location)
            self.last_diagnostics["fallback_used"] = True
            self.last_diagnostics["fallback_jobs"] = len(fallback_jobs)
            if fallback_jobs:
                all_jobs = fallback_jobs

        return all_jobs


def fetch_linkedin_guest_jobs(keywords: str, pages: int = 3, target_location: str = "United States") -> list[dict]:
    """
    Fallback LinkedIn fetch via public guest endpoint.
    Useful when Voyager API requests get redirected/challenged.
    """
    import requests
    from lxml import html

    jobs = []
    seen = set()
    headers = {
        "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36",
        "Accept": "text/html,application/xhtml+xml",
    }

    for page in range(max(1, pages)):
        start = page * 25
        url = "https://www.linkedin.com/jobs-guest/jobs/api/seeMoreJobPostings/search"
        search_location = (target_location or "United States").strip()
        if _normalize_location(search_location) in {"remote", "anywhere", "worldwide", "global"}:
            # LinkedIn guest endpoint often returns no rows when location is literal "Remote".
            search_location = "United States"
        params = {
            "keywords": keywords,
            "location": search_location,
            "f_WT": "2",  # remote
            "f_E": "4",   # senior level bias
            "start": start,
        }
        try:
            resp = requests.get(url, params=params, headers=headers, timeout=20)
            if resp.status_code != 200:
                break

            doc = html.fromstring(resp.text)
            cards = doc.xpath("//div[contains(@class,'base-card') and @data-entity-urn]")
            if not cards:
                break

            for card in cards:
                urn = card.attrib.get("data-entity-urn", "")
                jid = ""
                m = re.search(r"jobPosting:(\d+)", urn)
                if m:
                    jid = m.group(1)

                link = ""
                link_nodes = card.xpath(".//a[contains(@class,'base-card__full-link')]/@href")
                if link_nodes:
                    link = link_nodes[0].strip()
                    if "?" in link:
                        link = link.split("?", 1)[0]

                if not jid and link:
                    m2 = re.search(r"/jobs/view/(\d+)", link)
                    if m2:
                        jid = m2.group(1)

                if not jid:
                    jid = str(uuid.uuid4())
                if jid in seen:
                    continue
                seen.add(jid)

                title = " ".join(t.strip() for t in card.xpath(".//h3[contains(@class,'base-search-card__title')]//text()") if t.strip())
                company = " ".join(t.strip() for t in card.xpath(".//h4[contains(@class,'base-search-card__subtitle')]//text()") if t.strip())
                location = " ".join(t.strip() for t in card.xpath(".//*[contains(@class,'job-search-card__location')]//text()") if t.strip())
                posted_raw = ""
                time_dt = card.xpath(".//time/@datetime")
                if time_dt:
                    posted_raw = time_dt[0]
                else:
                    time_txt = " ".join(t.strip() for t in card.xpath(".//time//text()") if t.strip())
                    posted_raw = time_txt

                if not title or not company:
                    continue
                if not _location_matches(location, target_location):
                    continue

                jobs.append({
                    "id": jid,
                    "title": title,
                    "company": company,
                    "location": location or "Remote, United States",
                    "salary": "",
                    "posted": _posted_month(posted_raw),
                    "source": "LinkedIn",
                    "description": "",
                    "url": link,
                })

            time.sleep(0.25)
        except Exception:
            break

    return jobs


# ═══════════════════════════════════════════════════════════════════════════════
# DICE SCRAPER
# ═══════════════════════════════════════════════════════════════════════════════
def fetch_dice_jobs(keywords: str, pages: int = 3, target_location: str = "United States") -> list[dict]:
    """Fetch jobs from Dice."""
    import requests
    jobs = []
    seen = set()
    headers = {
        "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36",
        "Accept": "application/json",
    }
    for page in range(1, pages + 1):
        try:
            url = (
                f"https://job-search-api.svc.dhigroupinc.com/v1/dice/jobs/search"
                f"?q={requests.utils.quote(keywords)}&radius=30&radiusUnit=mi"
                f"&page={page}&pageSize=20&filters.workplaceTypes=Remote&filters.employmentType=FULLTIME"
                f"&language=en"
            )
            resp = requests.get(url, headers=headers, timeout=15)
            if resp.status_code != 200:
                # fallback to HTML scrape
                break
            data = resp.json()
            for item in data.get("data", []):
                jid = item.get("id", str(uuid.uuid4()))
                if jid in seen:
                    continue
                seen.add(jid)
                job_location = item.get("locationName", "Remote")
                if not _location_matches(job_location, target_location):
                    continue
                jobs.append({
                    "id": jid,
                    "title": item.get("title", ""),
                    "company": item.get("companyName", ""),
                    "location": job_location,
                    "salary": item.get("wage", "") or "",
                    "posted": item.get("postedDate", "Mar 2026")[:7].replace("-", " "),
                    "source": "Dice",
                    "description": (item.get("shortDescription") or "")[:500],
                })
            time.sleep(0.5)
        except Exception:
            break
    return jobs


def _strip_html(text: str) -> str:
    text = re.sub(r"<[^>]+>", " ", str(text or ""))
    text = re.sub(r"\s+", " ", text).strip()
    return text


KEYWORD_STOPWORDS = {
    "the", "and", "for", "with", "from", "your", "this", "that", "into", "over", "under",
    "senior", "sr", "staff", "principal", "lead", "remote", "full", "time", "job", "role",
}
SOFTWARE_POSITIVE_KW = {
    "software", "software engineer", "software developer", "developer", "programming",
    "backend", "backend engineer", "frontend", "front-end", "frontend engineer",
    "fullstack", "full stack", "web developer", "mobile", "ios", "android",
    "sre", "site reliability", "devops", "qa automation", "test automation",
    "machine learning", "ml engineer", "data engineer", "data platform",
}
SOFTWARE_NEGATIVE_KW = {
    "civil engineer", "mechanical engineer", "electrical engineer", "chemical engineer",
    "industrial engineer", "manufacturing engineer", "construction", "architectural",
    "process engineer", "field engineer", "sales engineer", "customer support engineer",
    "nursing", "teacher", "marketer", "account executive", "real estate", "logistics coordinator",
    "clinical", "medical", "pharmacist", "dentist", "warehouse", "truck driver",
}
SOFTWARE_TITLE_SIGNALS = {
    "software engineer", "software developer", "backend engineer", "frontend engineer",
    "full stack engineer", "fullstack engineer", "web developer", "mobile engineer",
    "ios engineer", "android engineer", "devops engineer", "site reliability engineer",
    "sre", "machine learning engineer", "ml engineer", "data engineer", "qa engineer",
    "automation engineer",
}


def _keyword_tokens(keywords: str) -> list[str]:
    return [
        t for t in re.split(r"[^a-z0-9+.#-]+", (keywords or "").lower())
        if len(t) >= 3 and t not in KEYWORD_STOPWORDS
    ]


def _keyword_match(keywords: str, haystack: str) -> bool:
    kw = (keywords or "").strip().lower()
    if not kw:
        return True
    h = (haystack or "").lower()
    if kw in h:
        return True

    tokens = _keyword_tokens(kw)
    if not tokens:
        return False

    hits = sum(1 for t in tokens if t in h)
    min_hits = 1 if len(tokens) == 1 else 2
    if hits < min_hits:
        return False

    if "software engineer" in kw:
        if not any(sig in h for sig in [
            "software engineer", "software developer", "swe", "backend engineer",
            "frontend engineer", "full stack engineer", "fullstack engineer",
        ]):
            return False
    elif "software" in tokens:
        if not any(sig in h for sig in [
            "software", "developer", "program", "backend", "frontend", "full stack", "fullstack", "devops", "sre"
        ]):
            return False

    return True


def _is_software_job(title: str, description: str, keywords: str) -> bool:
    title_l = (title or "").lower()
    desc_l = (description or "").lower()
    text = f"{title_l} {desc_l}".strip()
    if not _keyword_match(keywords, text):
        return False

    strong_title = any(k in title_l for k in SOFTWARE_TITLE_SIGNALS)
    positive = any(k in text for k in SOFTWARE_POSITIVE_KW)
    negative = any(k in text for k in SOFTWARE_NEGATIVE_KW)

    if negative and not strong_title:
        return False

    if "engineer" in title_l and not strong_title and not positive:
        return False

    kw_l = (keywords or "").lower()
    if any(x in kw_l for x in ["software", "swe", "developer", "backend", "frontend", "full stack", "fullstack"]):
        return strong_title or positive

    return strong_title or positive


def _normalize_location(val: str) -> str:
    return re.sub(r"\s+", " ", (val or "").strip().lower())


def _location_matches(job_location: str, target_location: str) -> bool:
    target = _normalize_location(target_location)
    if not target or target in {"any", "anywhere", "all", "worldwide", "global", "remote"}:
        return True

    loc = _normalize_location(job_location)
    if not loc:
        return False

    if target in loc:
        return True

    if "remote" in loc:
        if target in {"remote", "anywhere", "worldwide", "global"}:
            return True
        # Providers often only return "Remote" with no country; keep these by default.
        if loc == "remote":
            return True

    aliases = {
        "us": ["us", "usa", "u.s.", "united states"],
        "usa": ["us", "usa", "u.s.", "united states"],
        "united states": ["us", "usa", "u.s.", "united states"],
        "uk": ["uk", "united kingdom", "great britain"],
        "united kingdom": ["uk", "united kingdom", "great britain"],
        "india": ["india"],
        "canada": ["canada"],
        "australia": ["australia"],
    }
    if target in aliases and any(a in loc for a in aliases[target]):
        return True

    if "worldwide" in loc or "global" in loc:
        return target in {"remote", "anywhere", "worldwide", "global"}

    return False


def _posted_month(text: str, fallback: str = "Mar 2026") -> str:
    raw = (text or "").strip()
    if not raw:
        return fallback
    try:
        # Handles ISO timestamps like 2026-03-19T09:00:00+00:00 or ...Z
        if raw.endswith("Z"):
            raw = raw.replace("Z", "+00:00")
        dt = datetime.datetime.fromisoformat(raw)
        return dt.strftime("%b %Y")
    except Exception:
        pass
    m = re.search(r"(\d{4})-(\d{2})", raw)
    if m:
        return f"{datetime.date(int(m.group(1)), int(m.group(2)), 1):%b %Y}"
    return fallback


def fetch_remotive_jobs(keywords: str, pages: int = 2, target_location: str = "United States") -> list[dict]:
    """
    Fetch remote jobs from Remotive's public API.
    Note: the endpoint currently returns a capped list; `pages` is used as a result cap multiplier.
    """
    import requests
    jobs = []
    seen = set()
    try:
        url = "https://remotive.com/api/remote-jobs"
        resp = requests.get(url, timeout=20)
        if resp.status_code != 200:
            return jobs
        data = resp.json()
        raw_jobs = data.get("jobs", [])[: max(25, pages * 40)]
        for item in raw_jobs:
            title = (item.get("title") or "").strip()
            company = (item.get("company_name") or "").strip()
            description = _strip_html(item.get("description") or "")
            tags = " ".join(item.get("tags") or [])
            hay = f"{title} {company} {description} {tags} {item.get('category','')}"
            if not _is_software_job(title, f"{description} {tags} {item.get('category','')}", keywords):
                continue
            location = item.get("candidate_required_location") or "Remote"
            if not _location_matches(location, target_location):
                continue
            jid = str(item.get("id") or uuid.uuid4())
            if jid in seen:
                continue
            seen.add(jid)
            jobs.append({
                "id": jid,
                "title": title,
                "company": company,
                "location": location,
                "salary": item.get("salary") or "",
                "posted": _posted_month(item.get("publication_date", "")),
                "source": "Remotive",
                "description": description[:1200],
                "url": item.get("url") or "",
            })
    except Exception:
        return jobs
    return jobs


def fetch_arbeitnow_jobs(keywords: str, pages: int = 2, target_location: str = "United States") -> list[dict]:
    """Fetch jobs from Arbeitnow public API."""
    import requests
    jobs = []
    seen = set()
    for page in range(1, max(1, pages) + 1):
        try:
            url = f"https://www.arbeitnow.com/api/job-board-api?page={page}"
            resp = requests.get(url, timeout=20)
            if resp.status_code != 200:
                break
            data = resp.json()
            rows = data.get("data", [])
            if not rows:
                break
            for item in rows:
                title = (item.get("title") or "").strip()
                company = (item.get("company_name") or "").strip()
                description = _strip_html(item.get("description") or "")
                tags = " ".join(item.get("tags") or [])
                hay = f"{title} {company} {description} {tags}"
                if not _is_software_job(title, f"{description} {tags}", keywords):
                    continue
                remote = bool(item.get("remote", False))
                location = item.get("location") or ""
                if not remote and "remote" not in location.lower():
                    continue
                if not _location_matches(location or ("Remote" if remote else ""), target_location):
                    continue
                jid = (item.get("slug") or str(uuid.uuid4())).strip()
                if jid in seen:
                    continue
                seen.add(jid)
                jobs.append({
                    "id": jid,
                    "title": title,
                    "company": company,
                    "location": location or "Remote",
                    "salary": "",
                    "posted": _posted_month(item.get("created_at", "")),
                    "source": "Arbeitnow",
                    "description": description[:1200],
                    "url": item.get("url") or "",
                })
            time.sleep(0.3)
        except Exception:
            break
    return jobs


# ═══════════════════════════════════════════════════════════════════════════════
# JOB MATCHER
# ═══════════════════════════════════════════════════════════════════════════════
BLACKLIST = [
    "jobright","lensa","remotehunter","teksy","kforce","cybercoders","insight global",
    "staffware","staffing","mastech","recruiter","my3tech","unizon","taskforce","alignerr",
    "dice.com","ziprecruiter","hirect","talentify","jobot","hire it people","genesis10",
    "matrix resources","modis","apex","manpower","randstad","kelly services","adecco",
    "collabera","motion recruitment","vaco","syntel","revolent","amtex","ampcus","vsgi",
]

def is_blacklisted(company: str) -> bool:
    lc = company.lower()
    return any(b in lc for b in BLACKLIST)

def score_job(job: dict, profile: dict) -> tuple[int, str]:
    """Return (score 1-5, reason string)."""
    title_lower   = job["title"].lower()
    company_lower = job["company"].lower()
    desc          = job.get("description", "").lower()
    full_text     = title_lower + " " + company_lower + " " + desc

    resume_skills = set(profile.get("skills", []))
    resume_text   = profile.get("raw_text", "").lower()

    # Skill overlap score (0-3)
    skill_hits = sum(1 for s in resume_skills if s in full_text)
    skill_score = min(3, skill_hits)

    # Seniority match (0-1)
    seniority_keywords = ["senior","staff","principal","lead","sr.","sr "]
    sen_match = any(k in title_lower for k in seniority_keywords)

    # Company tier (0-1)
    top_tier = ["openai","anthropic","stripe","airbnb","netflix","google","meta","apple",
                "microsoft","amazon","coinbase","reddit","discord","figma","notion","linear",
                "vercel","databricks","snowflake","cloudflare","datadog","github","temporal",
                "pinecone","hugging face","weaviate","brex","ramp","mercury","samsara",
                "gusto","rippling","doordash","instacart","uber","lyft"]
    is_top = any(t in company_lower for t in top_tier)

    score = skill_score + (1 if sen_match else 0) + (1 if is_top else 0)
    score = max(1, min(5, score))

    # Build reason
    reasons = []
    if is_top:       reasons.append(f"Top-tier company ({job['company']})")
    if sen_match:    reasons.append("Seniority level matches your profile")
    if skill_hits:   reasons.append(f"{skill_hits} skill overlap with your resume")
    if not reasons:  reasons.append("Remote senior role matches your search criteria")

    stars = "⭐" * score
    return score, stars, " · ".join(reasons)


def detect_sponsorship(job: dict) -> str:
    desc = (job.get("description") or "").lower()
    company_lower = job["company"].lower()

    if any(kw in desc for kw in NO_SPONSOR_KW):
        return "No"
    if any(kw in desc for kw in YES_SPONSOR_KW):
        return "Yes"
    if any(sp in company_lower for sp in KNOWN_SPONSORS):
        return "Yes"
    return "Not Specified"


def infer_tech_stack(job: dict, profile: dict) -> str:
    title_lower = job["title"].lower()
    desc_lower  = (job.get("description") or "").lower()
    combined    = title_lower + " " + desc_lower

    stack = [s for s in TECH_SKILLS if s in combined]
    if not stack:
        # Infer from title
        if "backend" in title_lower or "back-end" in title_lower:
            stack = ["Python", "Java", "Go", "REST", "Kubernetes", "AWS"]
        elif "frontend" in title_lower or "front-end" in title_lower:
            stack = ["TypeScript", "React", "CSS", "GraphQL", "Node.js"]
        elif "full" in title_lower:
            stack = ["TypeScript", "React", "Node.js", "PostgreSQL", "AWS"]
        elif "data" in title_lower:
            stack = ["Python", "Spark", "dbt", "Snowflake", "Airflow"]
        elif "mobile" in title_lower:
            stack = ["Swift", "Kotlin", "React Native", "iOS", "Android"]
        elif "devops" in title_lower or "sre" in title_lower:
            stack = ["Kubernetes", "Terraform", "Docker", "Python", "AWS"]
        elif "security" in title_lower:
            stack = ["Python", "Go", "AWS", "IAM", "cryptography"]
        elif "ml" in title_lower or "machine learning" in title_lower:
            stack = ["Python", "PyTorch", "TensorFlow", "MLOps", "Kubernetes"]
        else:
            stack = ["Python", "Java", "AWS", "microservices", "REST APIs"]

    # Capitalize properly
    known_caps = {"python","java","go","rust","aws","gcp","azure","react","typescript",
                  "graphql","postgresql","mongodb","kubernetes","docker","terraform",
                  "kafka","spark","snowflake","elasticsearch","redis","dbt","airflow",
                  "pytorch","tensorflow","ios","android","node.js","nodejs","nextjs"}
    result = []
    for s in stack[:6]:
        caps = s.upper() if s in {"aws","gcp","llm","sql","api","iam","ci/cd","rest","grpc","mlops"} else s.title()
        result.append(caps)
    return ", ".join(result)


def clean_salary(raw: str) -> str:
    """Normalize salary string."""
    if not raw:
        return "Not Listed"
    match = re.search(r'\$[\d,.KMBk]+/?(?:yr|hr|year|hour)?(?:\s*-\s*\$[\d,.KMBk]+/?(?:yr|hr|year|hour)?)?', raw)
    if match:
        return match.group(0)
    if any(c.isdigit() for c in raw):
        return raw[:50]
    return "Not Listed"


def build_apply_url(job: dict) -> str:
    src = job.get("source", "")
    if job.get("url"):
        return job["url"]
    if src == "LinkedIn":
        return f"https://www.linkedin.com/jobs/view/{job.get('id','')}/"
    if src == "Dice":
        return f"https://www.dice.com/job-detail/{job.get('id','')}"
    return ""


def _smtp_ready() -> bool:
    return bool(SMTP_HOST and SMTP_PORT and SMTP_FROM)


def _is_valid_email_address(value: str) -> bool:
    email = (value or "").strip()
    return bool(re.match(r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$", email))


def send_excel_email(to_email: str, excel_path: str, sid: str, jobs_count: int, profile_name: str) -> tuple[bool, str]:
    """Send the generated Excel report as an email attachment."""
    to_email = (to_email or "").strip()
    if not to_email:
        return False, "Email not requested"
    if not _is_valid_email_address(to_email):
        return False, "Invalid recipient email"
    if not _smtp_ready():
        return False, "SMTP is not configured"

    subject = f"Job Tracker Results ({jobs_count} jobs)"
    body = textwrap.dedent(f"""
    Hi {profile_name or "there"},

    Your job tracker run is complete.
    Session ID: {sid}
    Jobs found: {jobs_count}

    The Excel tracker is attached to this email.
    """).strip()

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = SMTP_FROM
    msg["To"] = to_email
    msg.set_content(body)

    filename = Path(excel_path).name
    with open(excel_path, "rb") as f:
        file_bytes = f.read()
    msg.add_attachment(
        file_bytes,
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=filename,
    )

    try:
        with smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=30) as server:
            if SMTP_USE_TLS:
                server.starttls()
            if SMTP_USERNAME and SMTP_PASSWORD:
                server.login(SMTP_USERNAME, SMTP_PASSWORD)
            server.send_message(msg)
        return True, "Email sent"
    except Exception as e:
        return False, f"{type(e).__name__}: {str(e)[:180]}"


# ═══════════════════════════════════════════════════════════════════════════════
# EXCEL GENERATOR
# ═══════════════════════════════════════════════════════════════════════════════
LI_BLUE="FF0077B5"; DICE_RED="FFE3262F"; WHITE="FFFFFFFF"
HEADER_BG="FF0D1B2A"; GREEN_YES="FF1DB954"; RED_NO="FFE53935"; GREY_NS="FF9E9E9E"
LIGHT_ROW="FFF7F9FC"; ALT_ROW="FFEEF3F8"
STAR_COLORS={"⭐⭐⭐⭐⭐":"FF1DB954","⭐⭐⭐⭐":"FF66BB6A","⭐⭐⭐":"FFFDD835","⭐⭐":"FFEF6C00","⭐":"FFE53935"}
PRIORITY_COLORS={"🔥 High":"FFFF5722","⚡ Medium":"FFFFA000","📌 Low":"FF78909C"}
STATUS_COLORS={"Not Applied":"FF9E9E9E","Applied":"FF1976D2","Interviewing":"FFFFD600","Offer":"FF43A047","Rejected":"FFE53935"}

def mf(c):
    from openpyxl.styles import PatternFill
    return PatternFill("solid", fgColor=c)

def tb():
    from openpyxl.styles import Border, Side
    s = Side(style="thin", color="FFD0D7E0")
    return Border(left=s, right=s, top=s, bottom=s)

COLS=[("#",5),("Company",22),("Role",38),("Source",11),("Location",20),
      ("Salary Range",19),("Tech Stack",35),("Match",10),("Sponsorship",16),
      ("Why Apply",40),("Apply Link",15),("Status",14),("Priority",13),("Date Posted",13)]

def generate_excel(jobs_enriched: list[dict], profile: dict, out_path: str):
    import openpyxl
    from openpyxl.styles import Font, Alignment
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Job Tracker"
    ds = wb.create_sheet("Dashboard")

    ws.freeze_panes = "B2"
    for ci, (name, width) in enumerate(COLS, 1):
        c = ws.cell(1, ci, value=name)
        c.font = Font(bold=True, color=WHITE, size=11, name="Calibri")
        c.fill = mf(HEADER_BG)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = tb()
        ws.column_dimensions[get_column_letter(ci)].width = width
    ws.row_dimensions[1].height = 30
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLS))}1"

    for ri, job in enumerate(jobs_enriched, 2):
        src   = job["source"]
        stars = job.get("stars", "⭐⭐⭐")
        spon  = job.get("sponsorship", "Not Specified")
        pri   = "🔥 High" if "⭐⭐⭐⭐⭐" in stars else ("⚡ Medium" if "⭐⭐⭐⭐" in stars else "📌 Low")
        url = build_apply_url(job)
        row_data = [
            ri - 1, job["company"], job["title"], src,
            job.get("location","Remote, United States"),
            clean_salary(job.get("salary","")),
            job.get("tech_stack","Python, AWS, microservices"),
            stars, spon, job.get("reason","Matches your profile"),
            "Apply →" if url else "N/A", "Not Applied", pri, job.get("posted","Mar 2026"),
        ]
        bg = LIGHT_ROW if ri % 2 == 0 else ALT_ROW
        for ci, val in enumerate(row_data, 1):
            c = ws.cell(ri, ci, value=val)
            c.font = Font(size=10, name="Calibri")
            c.alignment = Alignment(vertical="center", wrap_text=(ci in (3,7,10)))
            c.border = tb()
            c.fill = mf(bg)
            if ci == 4:  # source badge
                src_colors = {
                    "LinkedIn": LI_BLUE,
                    "Dice": DICE_RED,
                    "Remotive": "FF5E35B1",
                    "Arbeitnow": "FF00897B",
                }
                c.fill = mf(src_colors.get(val, "FF455A64"))
                c.font = Font(bold=True, color=WHITE, size=10, name="Calibri")
                c.alignment = Alignment(horizontal="center", vertical="center")
            if ci == 8:  # stars
                col = STAR_COLORS.get(val, GREY_NS)
                c.fill = mf(col)
                c.font = Font(bold=True, color=WHITE, size=10, name="Calibri")
                c.alignment = Alignment(horizontal="center", vertical="center")
            if ci == 9:  # sponsorship
                col = GREEN_YES if val=="Yes" else (RED_NO if val=="No" else GREY_NS)
                c.fill = mf(col); c.font = Font(bold=True, color=WHITE, size=10, name="Calibri")
                c.alignment = Alignment(horizontal="center", vertical="center")
            if ci == 11:  # hyperlink
                if url:
                    c.hyperlink = url; c.value = "Apply →"
                    c.font = Font(color="FF1976D2", bold=True, underline="single", size=10, name="Calibri")
                    c.alignment = Alignment(horizontal="center", vertical="center")
            if ci == 12:  # status
                sc = STATUS_COLORS.get(val, GREY_NS)
                c.fill = mf(sc); c.font = Font(bold=True, color=WHITE, size=10, name="Calibri")
                c.alignment = Alignment(horizontal="center", vertical="center")
            if ci == 13:  # priority
                pc = PRIORITY_COLORS.get(val, GREY_NS)
                c.fill = mf(pc); c.font = Font(bold=True, color=WHITE, size=10, name="Calibri")
                c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[ri].height = 52

    # ── Dashboard sheet ──────────────────────────────────────────────────────
    ds.sheet_view.showGridLines = False
    from openpyxl.styles import Font, Alignment

    def big(text, row, col, bold=True, size=14, color=WHITE, bg=HEADER_BG, span=6):
        c = ds.cell(row, col, value=text)
        c.font = Font(bold=bold, size=size, color=color, name="Calibri")
        c.fill = mf(bg)
        c.alignment = Alignment(horizontal="center", vertical="center")
        if span > 1:
            ds.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col+span-1)

    for ci in range(1, 9):
        ds.column_dimensions[get_column_letter(ci)].width = 18

    name = profile.get("name","Candidate")
    big(f"🚀 Job Tracker — {name}", 1, 1, size=16, span=8)
    ds.row_dimensions[1].height = 38
    ts = datetime.datetime.now().strftime("%B %d, %Y %H:%M")
    big(f"Generated: {ts} | Resume skills detected: {len(profile.get('skills',[]))}", 2, 1,
        bold=False, size=10, color="FFBBDEFB", bg="FF0D1B2A", span=8)

    # KPI row
    li  = sum(1 for j in jobs_enriched if j["source"]=="LinkedIn")
    di  = sum(1 for j in jobs_enriched if j["source"]=="Dice")
    f5  = sum(1 for j in jobs_enriched if "⭐⭐⭐⭐⭐" in j.get("stars",""))
    spy = sum(1 for j in jobs_enriched if j.get("sponsorship")=="Yes")
    sal = sum(1 for j in jobs_enriched if "$" in (j.get("salary") or ""))

    def kpi(label, val, row, col, bg="FF1565C0"):
        c1 = ds.cell(row, col, value=label)
        c1.font = Font(size=10, color="FFBBDEFB", name="Calibri")
        c1.fill = mf(bg); c1.alignment = Alignment(horizontal="center", vertical="bottom")
        c2 = ds.cell(row+1, col, value=val)
        c2.font = Font(bold=True, size=22, color=WHITE, name="Calibri")
        c2.fill = mf(bg); c2.alignment = Alignment(horizontal="center", vertical="top")
        ds.row_dimensions[row].height = 20; ds.row_dimensions[row+1].height = 38

    kpi("Total Jobs",    len(jobs_enriched), 4, 1)
    kpi("LinkedIn",      li,                 4, 2, "FF0077B5")
    kpi("Dice",          di,                 4, 3, "FFB71C1C")
    kpi("5-Star Match",  f5,                 4, 4, "FF1B5E20")
    kpi("Sponsor YES",   spy,                4, 5, "FF2E7D32")
    kpi("Salary Listed", sal,                4, 6, "FF004D40")

    # Top picks
    big("⭐ Your Top Matches (5-Star)", 7, 1, size=12, span=8)
    top = [j for j in jobs_enriched if "⭐⭐⭐⭐⭐" in j.get("stars","")][:10]
    for ci, h in enumerate(["Company","Role","Salary","Sponsorship"], 1):
        c = ds.cell(8, ci, value=h)
        c.font = Font(bold=True, color=WHITE, size=10, name="Calibri")
        c.fill = mf("FF1565C0"); c.alignment = Alignment(horizontal="center")
    ri = 8  # default row if top is empty
    for ri, j in enumerate(top, 9):
        vals = [j["company"], j["title"][:55], clean_salary(j.get("salary","")), j.get("sponsorship","")]
        for ci, v in enumerate(vals, 1):
            c = ds.cell(ri, ci, value=v)
            c.font = Font(size=10, name="Calibri")
            c.fill = mf(LIGHT_ROW if ri%2==0 else ALT_ROW)
            if ci == 4:
                col = GREEN_YES if v=="Yes" else (RED_NO if v=="No" else GREY_NS)
                c.fill = mf(col); c.font = Font(bold=True, color=WHITE, size=10, name="Calibri")
                c.alignment = Alignment(horizontal="center")
        ds.row_dimensions[ri].height = 20

    # Skills
    skills_str = ", ".join(profile.get("skills",[])[:20]) or "Detected from your resume"
    big(f"💼 Skills detected from resume: {skills_str}", ri+2, 1, bold=False, size=10,
        color="FF1E2A3A", bg="FFFEF9C3", span=8)

    wb.active = ds
    wb.save(out_path)


# ═══════════════════════════════════════════════════════════════════════════════
# PDF GENERATOR
# ═══════════════════════════════════════════════════════════════════════════════
def generate_pdf(jobs_enriched: list[dict], profile: dict, out_path: str):
    try:
        from reportlab.lib.pagesizes import letter
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib import colors
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable
        from reportlab.lib.units import inch
        from reportlab.lib.enums import TA_CENTER, TA_LEFT

        doc = SimpleDocTemplate(out_path, pagesize=letter,
                                leftMargin=0.75*inch, rightMargin=0.75*inch,
                                topMargin=0.75*inch, bottomMargin=0.75*inch)
        styles = getSampleStyleSheet()
        story = []

        # Title
        title_style = ParagraphStyle("title", parent=styles["Title"],
                                     fontSize=22, textColor=colors.HexColor("#0D1B2A"),
                                     spaceAfter=4, alignment=TA_CENTER)
        sub_style   = ParagraphStyle("sub", parent=styles["Normal"],
                                     fontSize=11, textColor=colors.HexColor("#546E7A"),
                                     spaceAfter=12, alignment=TA_CENTER)
        section_style = ParagraphStyle("section", parent=styles["Heading2"],
                                       fontSize=13, textColor=colors.HexColor("#0D1B2A"),
                                       spaceBefore=14, spaceAfter=6,
                                       borderPad=4)
        body_style  = ParagraphStyle("body", parent=styles["Normal"], fontSize=9.5, leading=14)

        name = profile.get("name", "Candidate")
        ts   = datetime.datetime.now().strftime("%B %d, %Y")
        story.append(Paragraph(f"🚀 Remote SWE Job Report — {name}", title_style))
        story.append(Paragraph(f"Generated {ts} · {len(jobs_enriched)} Jobs Found", sub_style))
        story.append(HRFlowable(width="100%", thickness=2, color=colors.HexColor("#0D1B2A")))
        story.append(Spacer(1, 0.15*inch))

        # Summary stats
        li  = sum(1 for j in jobs_enriched if j["source"]=="LinkedIn")
        di  = sum(1 for j in jobs_enriched if j["source"]=="Dice")
        f5  = sum(1 for j in jobs_enriched if "⭐⭐⭐⭐⭐" in j.get("stars",""))
        spy = sum(1 for j in jobs_enriched if j.get("sponsorship")=="Yes")

        summary_data = [
            ["Metric", "Count"],
            ["Total Jobs Found", str(len(jobs_enriched))],
            ["LinkedIn Jobs", str(li)],
            ["Dice Jobs", str(di)],
            ["5-Star Matches", str(f5)],
            ["Sponsorship Available", str(spy)],
            ["Resume Skills Detected", str(len(profile.get("skills",[])))],
        ]
        t = Table(summary_data, colWidths=[3*inch, 1.5*inch])
        t.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#0D1B2A")),
            ("TEXTCOLOR",  (0,0), (-1,0), colors.white),
            ("FONTNAME",   (0,0), (-1,0), "Helvetica-Bold"),
            ("FONTSIZE",   (0,0), (-1,-1), 10),
            ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.HexColor("#F7F9FC"), colors.HexColor("#EEF3F8")]),
            ("GRID",       (0,0), (-1,-1), 0.5, colors.HexColor("#D0D7E0")),
            ("ALIGN",      (1,0), (1,-1), "CENTER"),
            ("VALIGN",     (0,0), (-1,-1), "MIDDLE"),
            ("TOPPADDING", (0,0), (-1,-1), 5),
            ("BOTTOMPADDING", (0,0), (-1,-1), 5),
        ]))
        story.append(t)
        story.append(Spacer(1, 0.2*inch))

        # Top 5-star matches
        story.append(Paragraph("⭐ Top Matches (5-Star Jobs)", section_style))
        top = [j for j in jobs_enriched if "⭐⭐⭐⭐⭐" in j.get("stars","")][:15]
        if top:
            job_data = [["#", "Company", "Role", "Salary", "Sponsor"]]
            for i, j in enumerate(top, 1):
                job_data.append([
                    str(i),
                    j["company"][:20],
                    j["title"][:45],
                    clean_salary(j.get("salary",""))[:18],
                    j.get("sponsorship","N/S")[:3],
                ])
            jt = Table(job_data, colWidths=[0.3*inch, 1.3*inch, 3.2*inch, 1.4*inch, 0.6*inch])
            jt.setStyle(TableStyle([
                ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#0077B5")),
                ("TEXTCOLOR",  (0,0), (-1,0), colors.white),
                ("FONTNAME",   (0,0), (-1,0), "Helvetica-Bold"),
                ("FONTSIZE",   (0,0), (-1,-1), 8.5),
                ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.HexColor("#F7F9FC"), colors.HexColor("#EEF3F8")]),
                ("GRID",       (0,0), (-1,-1), 0.3, colors.HexColor("#D0D7E0")),
                ("VALIGN",     (0,0), (-1,-1), "MIDDLE"),
                ("TOPPADDING", (0,0), (-1,-1), 4),
                ("BOTTOMPADDING", (0,0), (-1,-1), 4),
            ]))
            story.append(jt)

        # All jobs (abbreviated)
        story.append(Spacer(1, 0.15*inch))
        story.append(Paragraph("📋 All Jobs Found", section_style))
        all_data = [["#", "Company", "Role", "Source", "Salary", "Sponsor"]]
        for i, j in enumerate(jobs_enriched, 1):
            all_data.append([
                str(i), j["company"][:18], j["title"][:40],
                j["source"], clean_salary(j.get("salary",""))[:16],
                j.get("sponsorship","N/S")[:3],
            ])
        at = Table(all_data, colWidths=[0.3*inch, 1.2*inch, 2.9*inch, 0.8*inch, 1.2*inch, 0.4*inch])
        at.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#1E2A3A")),
            ("TEXTCOLOR",  (0,0), (-1,0), colors.white),
            ("FONTNAME",   (0,0), (-1,0), "Helvetica-Bold"),
            ("FONTSIZE",   (0,0), (-1,-1), 7.5),
            ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.HexColor("#F7F9FC"), colors.HexColor("#EEF3F8")]),
            ("GRID",       (0,0), (-1,-1), 0.2, colors.HexColor("#D0D7E0")),
            ("VALIGN",     (0,0), (-1,-1), "MIDDLE"),
            ("TOPPADDING", (0,0), (-1,-1), 3),
            ("BOTTOMPADDING", (0,0), (-1,-1), 3),
        ]))
        story.append(at)

        # Skills detected
        story.append(Spacer(1, 0.2*inch))
        skills = profile.get("skills", [])[:25]
        if skills:
            story.append(Paragraph("💼 Skills Detected from Your Resume", section_style))
            story.append(Paragraph(", ".join(s.title() for s in skills), body_style))

        doc.build(story)

    except ImportError:
        # Fallback: write a plain text PDF placeholder
        with open(out_path, "w") as f:
            f.write(f"PDF report for {profile.get('name','Candidate')}\n")
            f.write(f"Total jobs: {len(jobs_enriched)}\n")


# ═══════════════════════════════════════════════════════════════════════════════
# LOCAL BROWSER COOKIE EXTRACTOR
# Reads LinkedIn li_at + JSESSIONID directly from Chrome/Firefox on disk.
# Works on macOS, Windows, and Linux — no user action needed.
# ═══════════════════════════════════════════════════════════════════════════════

def _chrome_candidate_paths() -> list[Path]:
    home = Path.home()
    if sys.platform == "darwin":
        return [
            home / "Library/Application Support/Google/Chrome/Default/Cookies",
            home / "Library/Application Support/Google/Chrome/Profile 1/Cookies",
            home / "Library/Application Support/Chromium/Default/Cookies",
            home / "Library/Application Support/Brave Browser/Default/Cookies",
        ]
    elif sys.platform == "win32":
        base = Path(os.environ.get("LOCALAPPDATA", ""))
        return [
            base / "Google/Chrome/User Data/Default/Network/Cookies",
            base / "Google/Chrome/User Data/Default/Cookies",
            base / "BraveSoftware/Brave-Browser/User Data/Default/Network/Cookies",
        ]
    else:  # Linux
        return [
            home / ".config/google-chrome/Default/Cookies",
            home / ".config/chromium/Default/Cookies",
            home / "snap/chromium/current/.config/chromium/Default/Cookies",
        ]


def _firefox_candidate_paths() -> list[Path]:
    home = Path.home()
    if sys.platform == "darwin":
        base = home / "Library/Application Support/Firefox/Profiles"
    elif sys.platform == "win32":
        base = Path(os.environ.get("APPDATA", "")) / "Mozilla/Firefox/Profiles"
    else:
        base = home / ".mozilla/firefox"
    if not base.exists():
        return []
    paths = list(base.glob("*/cookies.sqlite"))
    paths.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return paths


def _chrome_key_mac() -> Optional[bytes]:
    """Fetch Chrome's AES key from macOS Keychain (multiple strategies)."""
    for service in ["Chrome Safe Storage", "Google Chrome Safe Storage", "Chromium Safe Storage", "Brave Safe Storage"]:
        # Strategy 1: security CLI tool
        try:
            r = subprocess.run(
                ["security", "find-generic-password", "-ws", service],
                capture_output=True, text=True, timeout=5,
            )
            if r.returncode == 0 and r.stdout.strip():
                password = r.stdout.strip().encode()
                return hashlib.pbkdf2_hmac("sha1", password, b"saltysalt", 1003, dklen=16)
        except Exception:
            pass
    return None


def _chrome_key_linux() -> bytes:
    """Chrome on Linux uses 'peanuts' as the default password, 1 iteration."""
    return hashlib.pbkdf2_hmac("sha1", b"peanuts", b"saltysalt", 1, dklen=16)


def _decrypt_aes_cbc(encrypted: bytes, key: bytes) -> str:
    """
    Decrypt Chrome macOS/Linux AES-128-CBC cookie.
    Tries two formats:
      Format A (classic): v10 + AES_CBC(key, iv=16_spaces, plaintext)
      Format B (embedded IV): v10 + IV(16 bytes) + AES_CBC(key, iv=embedded_IV, plaintext)
    Returns the best-looking plaintext (longest run of printable ASCII chars).
    """
    try:
        from cryptography.hazmat.primitives.ciphers import Cipher, algorithms, modes
        from cryptography.hazmat.backends import default_backend

        raw = encrypted[3:] if encrypted[:3] == b"v10" else encrypted

        def _try_decrypt(data: bytes, iv: bytes) -> str:
            try:
                cipher = Cipher(algorithms.AES(key), modes.CBC(iv), backend=default_backend())
                plain = cipher.decryptor().update(data)
                plain += cipher.decryptor().finalize() if False else b""  # finalize separately
            except Exception:
                return ""
            # Proper finalize
            try:
                dec = Cipher(algorithms.AES(key), modes.CBC(iv), backend=default_backend()).decryptor()
                plain = dec.update(data) + dec.finalize()
                pad = plain[-1]
                if 1 <= pad <= 16:
                    plain = plain[:-pad]
                return plain.decode("utf-8", errors="ignore")
            except Exception:
                return ""

        # Format A: fixed IV of 16 spaces
        result_a = _try_decrypt(raw, b" " * 16)
        # Format B: first 16 bytes of raw are the IV, rest is ciphertext
        result_b = _try_decrypt(raw[16:], raw[:16]) if len(raw) > 16 else ""

        # Pick whichever has the longer run of clean ASCII printable characters
        import re
        def _score(s: str) -> int:
            runs = re.findall(r'[\x20-\x7e]{4,}', s)
            return max((len(r) for r in runs), default=0)

        return result_a if _score(result_a) >= _score(result_b) else result_b
    except Exception:
        return ""


def _decrypt_chrome_win(encrypted: bytes, local_state_path: Path) -> str:
    """Decrypt Chrome Windows AES-256-GCM cookie (v10/v11 prefix)."""
    try:
        import win32crypt  # type: ignore
        from cryptography.hazmat.primitives.ciphers.aead import AESGCM
        with open(local_state_path, encoding="utf-8") as f:
            ls = json.load(f)
        enc_key = base64.b64decode(ls["os_crypt"]["encrypted_key"])[5:]  # strip DPAPI prefix
        key = win32crypt.CryptUnprotectData(enc_key, None, None, None, 0)[1]
        if encrypted[:3] in (b"v10", b"v11"):
            nonce, cipher_text = encrypted[3:15], encrypted[15:]
            return AESGCM(key).decrypt(nonce, cipher_text, None).decode("utf-8", errors="ignore")
        return win32crypt.CryptUnprotectData(encrypted, None, None, None, 0)[1].decode("utf-8", errors="ignore")
    except Exception:
        return ""


def _query_sqlite(db_path: Path, query: str, decrypt_fn=None) -> dict:
    """Copy the DB to /tmp (avoids lock), run query, return {name: value}."""
    tmp = Path("/tmp") / "li_cookies_tmp.db"
    try:
        shutil.copy2(db_path, tmp)
        conn = sqlite3.connect(str(tmp))
        rows = conn.execute(query).fetchall()
        conn.close()
        result = {}
        for name, value in rows:
            if isinstance(value, bytes):
                if decrypt_fn:
                    decrypted = decrypt_fn(value)
                    if decrypted:          # only store if decryption succeeded
                        result[name] = decrypted
                # if no decrypt_fn, encrypted bytes → skip (don't return garbled text)
            elif isinstance(value, str) and value:
                result[name] = value
        return result
    except Exception:
        return {}
    finally:
        try:
            tmp.unlink(missing_ok=True)
        except Exception:
            pass


def _sanitize_cookie_header_value(value: str) -> str:
    """Return a cookie/header-safe ASCII subset (prevents header encoding failures)."""
    txt = str(value or "")
    txt = "".join(ch for ch in txt if 32 <= ord(ch) <= 126)
    return txt.strip().strip('"')


def _clean_cookie(value: str, name: str) -> str:
    """
    Strip leading garbage bytes that can appear after AES-CBC decryption
    when the first block has IV issues. Extracts the meaningful ASCII portion.
    - JSESSIONID: always starts with  ajax:DIGITS  (optionally quoted)
    - li_at: long base64url-like string, typically starts with AQ
    """
    import re
    value = _sanitize_cookie_header_value(value)
    if not value:
        return ""
    if name == "JSESSIONID":
        m = re.search(r'ajax:\d+', value)
        return m.group(0) if m else ""
    if name == "li_at":
        # li_at is usually a long token that starts with AQ...
        runs = re.findall(r'[A-Za-z0-9._~+/%=-]{20,}', value)
        return runs[0] if runs else ""
    # For other cookies keep a printable run if present.
    runs = re.findall(r'[\x20-\x7e]{3,}', value)
    return runs[0] if runs else ""


def extract_linkedin_cookies() -> dict:
    """
    Auto-extract LinkedIn li_at and JSESSIONID cookies from the local browser.
    Tries Chrome first (with OS-appropriate decryption), then Firefox.
    Returns {'li_at': str, 'csrf': str, 'source': str} or {}.
    """
    extra_names = ["bcookie", "bscookie", "lidc", "li_gc", "lang", "li_mc", "li_rm"]
    wanted_names = ["li_at", "JSESSIONID"] + extra_names
    names_sql = ",".join(f"'{n}'" for n in wanted_names)
    CHROME_QUERY = (
        "SELECT name, encrypted_value FROM cookies "
        f"WHERE host_key LIKE '%linkedin.com%' AND name IN ({names_sql})"
    )
    FF_QUERY = (
        "SELECT name, value FROM moz_cookies "
        f"WHERE host LIKE '%linkedin.com%' AND name IN ({names_sql})"
    )

    # ── Chrome / Brave / Chromium ─────────────────────────────────────────────
    for path in _chrome_candidate_paths():
        if not path.exists():
            continue
        try:
            if sys.platform == "darwin":
                key = _chrome_key_mac()
                decrypt = (lambda v, k=key: _decrypt_aes_cbc(v, k)) if key else None
            elif sys.platform == "win32":
                local_state = path.parent.parent / "Local State"
                decrypt = (lambda v, ls=local_state: _decrypt_chrome_win(v, ls)) if local_state.exists() else None
            else:
                key = _chrome_key_linux()
                decrypt = lambda v, k=key: _decrypt_aes_cbc(v, k)

            cookies = _query_sqlite(path, CHROME_QUERY, decrypt)
            li_at = _clean_cookie(cookies.get("li_at", ""), "li_at")
            csrf  = _clean_cookie(cookies.get("JSESSIONID", ""), "JSESSIONID")
            extras = {}
            for name in extra_names:
                cleaned = _clean_cookie(cookies.get(name, ""), name)
                safe = _sanitize_cookie_header_value(cleaned)
                if safe:
                    extras[name] = safe
            if li_at or csrf:
                browser = "Chrome" if "Chrome" in str(path) else ("Brave" if "Brave" in str(path) else "Chromium")
                return {"li_at": li_at, "csrf": csrf, "source": browser, "extra_cookies": extras}
        except Exception:
            continue

    # ── Firefox ───────────────────────────────────────────────────────────────
    for path in _firefox_candidate_paths():
        try:
            cookies = _query_sqlite(path, FF_QUERY, None)
            li_at = _clean_cookie(cookies.get("li_at", ""), "li_at")
            csrf  = _clean_cookie(cookies.get("JSESSIONID", ""), "JSESSIONID")
            extras = {}
            for name in extra_names:
                cleaned = _clean_cookie(cookies.get(name, ""), name)
                safe = _sanitize_cookie_header_value(cleaned)
                if safe:
                    extras[name] = safe
            if li_at or csrf:
                return {"li_at": li_at, "csrf": csrf, "source": "Firefox", "extra_cookies": extras}
        except Exception:
            continue

    return {}


# ═══════════════════════════════════════════════════════════════════════════════
# API ROUTES
# ═══════════════════════════════════════════════════════════════════════════════
@app.get("/", response_class=HTMLResponse)
async def root():
    html_path = BASE / "index.html"
    if html_path.exists():
        return HTMLResponse(html_path.read_text())
    return HTMLResponse("<h1>Job Tracker</h1><p>index.html not found</p>")


@app.get("/api/providers")
async def get_providers():
    """Public metadata endpoint for web/mobile clients."""
    return {
        "public_default_mode": DEFAULT_PUBLIC_MODE,
        "personal_linkedin_enabled": ENABLE_LINKEDIN_PERSONAL,
        "email_delivery_enabled": _smtp_ready(),
        "start_public_endpoint": "/api/start-public",
        "start_personal_endpoint": "/api/start",
        "providers": [
            {"id": "dice", "label": "Dice", "public": True, "enabled": True},
            {"id": "remotive", "label": "Remotive", "public": True, "enabled": True},
            {"id": "arbeitnow", "label": "Arbeitnow", "public": True, "enabled": True},
            {"id": "linkedin", "label": "LinkedIn (Personal)", "public": False, "enabled": ENABLE_LINKEDIN_PERSONAL},
        ],
    }


@app.post("/api/start-public")
async def start_public_session(
    background_tasks: BackgroundTasks,
    resume: UploadFile = File(...),
    keywords: str      = Form("Senior Software Engineer"),
    target_location: str = Form("United States"),
    email_to: str      = Form(""),
    include_dice: bool = Form(True),
    include_remotive: bool = Form(True),
    include_arbeitnow: bool = Form(True),
    dice_pages: int    = Form(3),
    remotive_pages: int= Form(2),
    arbeitnow_pages: int= Form(2),
):
    """
    Start a public-safe job search session (no LinkedIn credentials required).
    Intended for hosted web/mobile usage.
    """
    sid = str(uuid.uuid4())[:8]
    file_bytes = await resume.read()
    filename   = resume.filename

    SESSIONS[sid] = {
        "status": "parsing",
        "progress": 0,
        "log": ["📄 Resume received, parsing..."],
        "jobs": [],
        "profile": {},
        "excel_path": None,
        "pdf_path": None,
        "error": None,
        "email_to": (email_to or "").strip(),
        "email_status": "pending" if (email_to or "").strip() else "not_requested",
        "email_error": None,
    }

    # Keep at least one allowed public provider active.
    if not any([include_dice, include_remotive, include_arbeitnow]):
        include_dice = True

    background_tasks.add_task(
        run_pipeline, sid, file_bytes, filename,
        "", "", "",  # linkedin_url, csrf_token, li_at_cookie
        keywords, target_location, email_to, 0, dice_pages, remotive_pages, arbeitnow_pages,
        True, False, include_dice, include_remotive, include_arbeitnow
    )
    return {
        "session_id": sid,
        "mode": "public",
        "providers_enabled": {
            "dice": include_dice,
            "remotive": include_remotive,
            "arbeitnow": include_arbeitnow,
            "linkedin": False,
        },
    }


@app.post("/api/start")
async def start_session(
    background_tasks: BackgroundTasks,
    resume: UploadFile = File(...),
    linkedin_url: str  = Form(""),
    csrf_token: str    = Form(""),
    li_at_cookie: str  = Form(""),
    public_mode: bool  = Form(DEFAULT_PUBLIC_MODE),
    include_linkedin: bool = Form(True),
    include_dice: bool = Form(True),
    include_remotive: bool = Form(True),
    include_arbeitnow: bool = Form(True),
    keywords: str      = Form("Senior Software Engineer"),
    target_location: str = Form("United States"),
    email_to: str      = Form(""),
    linkedin_pages: int= Form(8),
    dice_pages: int    = Form(3),
    remotive_pages: int= Form(2),
    arbeitnow_pages: int= Form(2),
):
    """Start a job search session. Returns session_id immediately; polling via /api/status/{sid}."""
    sid = str(uuid.uuid4())[:8]
    file_bytes = await resume.read()
    filename   = resume.filename

    SESSIONS[sid] = {
        "status": "parsing",
        "progress": 0,
        "log": ["📄 Resume received, parsing..."],
        "jobs": [],
        "profile": {},
        "excel_path": None,
        "pdf_path": None,
        "error": None,
        "email_to": (email_to or "").strip(),
        "email_status": "pending" if (email_to or "").strip() else "not_requested",
        "email_error": None,
    }

    background_tasks.add_task(
        run_pipeline, sid, file_bytes, filename,
        linkedin_url, csrf_token, li_at_cookie,
        keywords, target_location, email_to, linkedin_pages, dice_pages, remotive_pages, arbeitnow_pages,
        public_mode, include_linkedin, include_dice, include_remotive, include_arbeitnow
    )
    return {"session_id": sid}


async def run_pipeline(sid, file_bytes, filename, linkedin_url,
                        csrf_token, li_at_cookie, keywords, target_location, email_to, linkedin_pages, dice_pages, remotive_pages, arbeitnow_pages,
                        public_mode, include_linkedin, include_dice, include_remotive, include_arbeitnow):
    sess = SESSIONS[sid]
    try:
        # 1. Parse resume
        sess["status"] = "parsing"
        sess["log"].append("📄 Parsing resume...")
        sess["progress"] = 5
        profile = parse_resume(file_bytes, filename)
        sess["profile"] = profile
        sess["log"].append(f"✅ Resume parsed. Found {len(profile['skills'])} skills: {', '.join(profile['skills'][:8])}...")
        sess["progress"] = 15

        # Enrich keywords with resume skills
        search_kw = keywords or "Senior Software Engineer"
        target_loc = (target_location or "United States").strip()
        recipient_email = (email_to or "").strip()
        effective_public_mode = bool(public_mode or not ENABLE_LINKEDIN_PERSONAL)
        sess["mode"] = "public" if effective_public_mode else "personal"

        if recipient_email and not _is_valid_email_address(recipient_email):
            sess["email_status"] = "invalid"
            sess["email_error"] = "Invalid recipient email"
            sess["log"].append("⚠️ Email skipped: invalid email format.")
            recipient_email = ""
        elif recipient_email and not _smtp_ready():
            sess["email_status"] = "not_configured"
            sess["email_error"] = "SMTP is not configured"
            sess["log"].append("⚠️ Email is configured in request, but SMTP is not set on server.")

        # Ensure at least one provider is enabled
        if not any([include_dice, include_remotive, include_arbeitnow, include_linkedin]):
            include_dice = True
            sess["log"].append("ℹ️ No providers selected. Enabled Dice by default.")

        sess["log"].append(f"📍 Target location: {target_loc}")

        if effective_public_mode:
            sess["log"].append("🌐 Public mode enabled: using Dice + public APIs.")
        else:
            sess["log"].append("🧑‍💻 Personal mode enabled: LinkedIn allowed if credentials are valid.")

        # 2. Fetch providers
        sess["progress"] = 20
        total_steps = max(1, sum([
            1 if include_linkedin and not effective_public_mode else 0,
            1 if include_dice else 0,
            1 if include_remotive else 0,
            1 if include_arbeitnow else 0,
        ]))
        completed_steps = 0

        def _bump_fetch_progress():
            sess["progress"] = 20 + int((45 * completed_steps) / total_steps)

        li_jobs = []
        if include_linkedin and not effective_public_mode:
            sess["status"] = "fetching_linkedin"
            sess["log"].append(f"🔍 Searching LinkedIn for '{search_kw}' ({linkedin_pages} pages)...")
            if csrf_token and li_at_cookie:
                try:
                    # Pull extra local cookies for stronger LinkedIn session parity.
                    auto = extract_linkedin_cookies()
                    extra_cookies = auto.get("extra_cookies", {}) if auto else {}
                    scraper = LinkedInScraper(csrf_token, li_at_cookie, extra_cookies=extra_cookies)
                    li_jobs = scraper.fetch_jobs(search_kw, pages=linkedin_pages, target_location=target_loc)
                    sess["log"].append(f"✅ LinkedIn: {len(li_jobs)} raw jobs fetched")
                    diag = getattr(scraper, "last_diagnostics", {}) or {}
                    stop_reason = diag.get("stop_reason")
                    last_status = diag.get("last_status")
                    if stop_reason and stop_reason != "completed":
                        sess["log"].append(f"ℹ️ LinkedIn diagnostics: {stop_reason}")
                    if last_status and last_status != 200:
                        sess["log"].append(f"ℹ️ LinkedIn HTTP status: {last_status}")
                    if diag.get("last_redirect"):
                        sess["log"].append("ℹ️ LinkedIn redirected request (likely auth/challenge response).")
                    if diag.get("errors"):
                        sess["log"].append(f"ℹ️ LinkedIn error detail: {diag['errors'][0]}")
                    if diag.get("fallback_used"):
                        sess["log"].append(f"ℹ️ LinkedIn fallback: guest endpoint used ({diag.get('fallback_jobs', 0)} jobs).")
                except Exception as e:
                    sess["log"].append(f"⚠️ LinkedIn fetch error: {e} — using fallback data")
            else:
                sess["log"].append("⚠️ No LinkedIn credentials provided — skipping LinkedIn scrape")
            completed_steps += 1
            _bump_fetch_progress()

        # 3. Fetch Dice jobs
        dice_jobs = []
        if include_dice:
            sess["status"] = "fetching_dice"
            sess["log"].append(f"🎲 Searching Dice for '{search_kw}'...")
            try:
                dice_jobs = fetch_dice_jobs(search_kw, pages=dice_pages, target_location=target_loc)
                sess["log"].append(f"✅ Dice: {len(dice_jobs)} raw jobs fetched")
            except Exception as e:
                sess["log"].append(f"⚠️ Dice fetch error: {e}")
            completed_steps += 1
            _bump_fetch_progress()

        remotive_jobs = []
        if include_remotive:
            sess["status"] = "fetching_remotive"
            sess["log"].append(f"🛰️ Searching Remotive for '{search_kw}'...")
            try:
                remotive_jobs = fetch_remotive_jobs(search_kw, pages=remotive_pages, target_location=target_loc)
                sess["log"].append(f"✅ Remotive: {len(remotive_jobs)} raw jobs fetched")
            except Exception as e:
                sess["log"].append(f"⚠️ Remotive fetch error: {e}")
            completed_steps += 1
            _bump_fetch_progress()

        arbeitnow_jobs = []
        if include_arbeitnow:
            sess["status"] = "fetching_arbeitnow"
            sess["log"].append(f"🌍 Searching Arbeitnow for '{search_kw}'...")
            try:
                arbeitnow_jobs = fetch_arbeitnow_jobs(search_kw, pages=arbeitnow_pages, target_location=target_loc)
                sess["log"].append(f"✅ Arbeitnow: {len(arbeitnow_jobs)} raw jobs fetched")
            except Exception as e:
                sess["log"].append(f"⚠️ Arbeitnow fetch error: {e}")
            completed_steps += 1
            _bump_fetch_progress()

        sess["progress"] = max(sess["progress"], 65)

        # 4. Filter + merge
        sess["status"] = "scoring"
        sess["log"].append("🧠 Filtering and scoring jobs against your profile...")
        all_raw = li_jobs + dice_jobs + remotive_jobs + arbeitnow_jobs
        filtered = []
        dropped_relevance = 0
        dropped_location = 0
        for j in all_raw:
            if is_blacklisted(j["company"]) or not j["company"]:
                continue
            if not _is_software_job(j.get("title", ""), j.get("description", ""), search_kw):
                dropped_relevance += 1
                continue
            if not _location_matches(j.get("location", ""), target_loc):
                dropped_location += 1
                continue
            filtered.append(j)
        if dropped_relevance or dropped_location:
            sess["log"].append(
                f"🎯 Filtered out {dropped_relevance} non-software/low-match jobs and {dropped_location} location-mismatch jobs."
            )

        # Deduplicate
        seen = {}
        deduped = []
        for j in filtered:
            key = j["company"].lower() + "||" + j["title"].lower()
            if key not in seen:
                seen[key] = True
                deduped.append(j)

        sess["log"].append(f"🔎 {len(deduped)} unique quality jobs after filtering")

        # Score and enrich
        enriched = []
        for j in deduped:
            score, stars, reason = score_job(j, profile)
            j["stars"]       = stars
            j["score"]       = score
            j["reason"]      = reason
            j["sponsorship"] = detect_sponsorship(j)
            j["tech_stack"]  = infer_tech_stack(j, profile)
            enriched.append(j)

        # Sort: 5-star first, then 4-star, etc.
        enriched.sort(key=lambda j: (-j["score"], j["company"]))
        sess["jobs"] = enriched
        sess["log"].append(f"⭐ Scoring complete. {sum(1 for j in enriched if j['score']==5)} five-star matches found!")
        sess["progress"] = 80

        # 5. Generate Excel
        sess["status"] = "generating_excel"
        sess["log"].append("📊 Generating Excel tracker...")
        excel_path = str(OUTPUTS / f"JobTracker_{sid}.xlsx")
        generate_excel(enriched, profile, excel_path)
        sess["excel_path"] = excel_path
        sess["log"].append(f"✅ Excel generated: {len(enriched)} jobs")
        sess["progress"] = 90

        if recipient_email and _smtp_ready():
            sess["status"] = "sending_email"
            sess["log"].append(f"📧 Sending Excel report to {recipient_email}...")
            sent, message = send_excel_email(
                recipient_email, excel_path, sid, len(enriched), profile.get("name", "Candidate")
            )
            if sent:
                sess["email_status"] = "sent"
                sess["email_error"] = None
                sess["log"].append("✅ Email sent successfully.")
            else:
                sess["email_status"] = "failed"
                sess["email_error"] = message
                sess["log"].append(f"⚠️ Email delivery failed: {message}")
            sess["progress"] = max(sess["progress"], 93)

        # 6. Generate PDF
        sess["status"] = "generating_pdf"
        sess["log"].append("📄 Generating PDF report...")
        pdf_path = str(OUTPUTS / f"JobReport_{sid}.pdf")
        generate_pdf(enriched, profile, pdf_path)
        sess["pdf_path"] = pdf_path
        sess["log"].append("✅ PDF report generated")
        sess["progress"] = 100
        sess["status"] = "done"
        sess["log"].append(f"🎉 Done! {len(enriched)} jobs ready for you.")

    except Exception as e:
        import traceback
        sess["status"] = "error"
        sess["error"]  = str(e)
        sess["log"].append(f"❌ Error: {e}")
        sess["log"].append(traceback.format_exc()[:500])


@app.get("/api/status/{sid}")
async def get_status(sid: str):
    if sid not in SESSIONS:
        return JSONResponse({"error": "Session not found"}, status_code=404)
    sess = SESSIONS[sid]
    return {
        "status":    sess["status"],
        "status_message": (sess["log"][-1] if sess["log"] else ""),
        "progress":  sess["progress"],
        "log":       sess["log"],
        "job_count": len(sess["jobs"]),
        "error":     sess["error"],
        "done":      sess["status"] == "done",
        "excel_ready": bool(sess["excel_path"]),
        "pdf_ready":   bool(sess["pdf_path"]),
        "email_to": sess.get("email_to", ""),
        "email_status": sess.get("email_status", "not_requested"),
        "email_error": sess.get("email_error"),
    }


@app.get("/api/download/excel/{sid}")
async def download_excel(sid: str):
    if sid not in SESSIONS or not SESSIONS[sid].get("excel_path"):
        return JSONResponse({"error": "Not found"}, status_code=404)
    path = SESSIONS[sid]["excel_path"]
    name = SESSIONS[sid]["profile"].get("name","Candidate").replace(" ","_")
    return FileResponse(path, filename=f"{name}_Job_Tracker.xlsx",
                        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.get("/api/download/pdf/{sid}")
async def download_pdf(sid: str):
    if sid not in SESSIONS or not SESSIONS[sid].get("pdf_path"):
        return JSONResponse({"error": "Not found"}, status_code=404)
    path = SESSIONS[sid]["pdf_path"]
    name = SESSIONS[sid]["profile"].get("name","Candidate").replace(" ","_")
    return FileResponse(path, filename=f"{name}_Job_Report.pdf",
                        media_type="application/pdf")


@app.get("/api/jobs/{sid}")
async def get_jobs(sid: str):
    if sid not in SESSIONS:
        return JSONResponse({"error": "Not found"}, status_code=404)
    jobs = SESSIONS[sid]["jobs"]
    return {"jobs": jobs, "total": len(jobs)}


@app.get("/api/linkedin-cookies")
async def get_linkedin_cookies():
    """
    Auto-extract LinkedIn li_at + CSRF token from the local browser cookie store.
    Supports Chrome, Brave, Chromium, and Firefox on macOS, Windows, and Linux.
    Only works because this server runs locally on the same machine as the browser.
    Runs in a thread pool with a hard 8-second timeout so it never hangs the page.
    """
    try:
        loop = asyncio.get_event_loop()
        result = await asyncio.wait_for(
            loop.run_in_executor(None, extract_linkedin_cookies),
            timeout=8.0,
        )
        if result:
            # Keep API response minimal; extra cookies are used server-side for scraping only.
            return {
                "li_at": result.get("li_at", ""),
                "csrf": result.get("csrf", ""),
                "source": result.get("source", ""),
            }
        return JSONResponse(
            {"error": "No LinkedIn cookies found. Make sure you are logged in to LinkedIn in Chrome or Firefox."},
            status_code=404,
        )
    except asyncio.TimeoutError:
        return JSONResponse(
            {"error": "Cookie detection timed out. If prompted by macOS for Keychain access, click 'Always Allow'."},
            status_code=408,
        )
    except Exception as e:
        return JSONResponse({"error": str(e)}, status_code=500)


if __name__ == "__main__":
    port = int(os.getenv("PORT", "8888"))
    print("\n" + "="*55)
    print(f"  🚀 Job Tracker App — starting on http://localhost:{port}")
    print("="*55 + "\n")
    uvicorn.run(app, host="0.0.0.0", port=port, log_level="warning")
