import html
import io
import json
import re
import urllib.parse
import requests
from bs4 import BeautifulSoup
import streamlit as st
from pypdf import PdfReader
from docx import Document
from docx.oxml.ns import qn
from google import genai
from jobspy import scrape_jobs
from weasyprint import HTML

st.set_page_config(page_title="AI Job Scout & Application Studio", page_icon="🇨🇦", layout="wide")

MODEL = "gemini-3.5-flash-lite"

api_key = st.secrets.get("GEMINI_API_KEY", "")
if not api_key:
    st.error("Missing GEMINI_API_KEY in Streamlit Secrets. Add it under Manage app → Settings → Secrets.")
    st.stop()

client = genai.Client(api_key=api_key)

DEEP_QUESTIONS = [
    ("q1", "What is the hardest problem you solved that nobody asked you to solve—and what changed because of it?"),
    ("q2", "Pick one project where you took something messy, broken, or ambiguous and turned it into a repeatable system. What were the before/after numbers?"),
    ("q3", "What is a metric, dollar amount, time saving, or revenue impact from your career that you are genuinely proud of?"),
    ("q4", "When you disagree with a senior leader or stakeholder, how do you actually handle it—and give one real example where you changed their mind (or aligned)."),
    ("q5", "What do people on your team come to you for that isn't officially in your job description?"),
    ("q6", "Describe a time something went sideways or failed under your watch. What did you fix, and what rule do you follow now because of it?"),
    ("q7", "If a hiring manager had to describe your 'unfair advantage' in one sentence, what would it be?"),
    ("q8", "Which tools, frameworks, or technical workflows do you use at an advanced level (not just 'familiar with')?"),
    ("q9", "What kind of work drains your energy so much that you want to avoid roles centered on it?"),
    ("q10", "What kind of environment makes you perform at your peak (fast-moving ambiguity, structured enterprise, 0-to-1 build, cross-functional turnaround)?"),
    ("q11", "Give an example where you had to persuade people with no direct authority over them to hit a deadline or adopt a new process."),
    ("q12", "What are 2–3 concrete outcomes you want to be able to brag about 12 months into your next role?"),
]

DOMAIN_TIERS = {
    "banking": [
        (3, [
            "rbc", "royal bank", "td ", "toronto-dominion", "bmo", "bank of montreal",
            "scotiabank", "bank of nova scotia", "cibc", "national bank", "desjardins",
            "tangerine", "simplii", "eq bank", "laurentian", "hsbc", "jpmorgan",
            "jp morgan", "citibank", "citi", "bank of america", "capital one", "bank of canada",
        ]),
        (2, [
            "wealth", "asset management", "brokerage", "questrade", "wealthsimple",
            "fidelity", "manulife", "sun life", "intact", "aviva", "insurance",
            "oliver wyman", "bcg", "bain", "mckinsey", "deloitte", "pwc", "ey", "kpmg",
            "capco", "accenture", "financial services", "capital markets",
        ]),
        (1, [
            "payments", "fintech", "interac", "mastercard", "visa", "stripe", "adyen",
            "nuvei", "moneris", "lending", "credit", "treasury", "risk", "merchant",
        ]),
    ]
}

NEGATIVE_ROLE_TERMS = [
    "tax", "audit", "accountant", "cpa", "labour relations", "labor relations",
    "warehouse", "letter carrier", "forklift", "store manager", "retail associate",
    "nursing", "pharmacist", "dental", "truck driver",
]

for key, default in [
    ("jobs", []),
    ("source_counts", {}),
    ("last_query", ""),
    ("applied_ids", set()),
    ("gap_analysis", {}),
    ("gap_answers", {}),
    ("generated_pdfs", {}),
    ("profile_answers", {}),
    ("linkedin_text", ""),
    ("resume_text", ""),
    ("cover_text", ""),
    ("custom_gap", None),
    ("custom_gap_answers", {}),
    ("custom_pdf", None),
]:
    if key not in st.session_state:
        st.session_state[key] = default


def _iter_docx_blocks(doc: Document):
    def walk_xml_text(elm):
        return "".join(t.text for t in elm.iter(qn("w:t")) if t.text).strip()

    for section in doc.sections:
        for hdr in (section.header, section.first_page_header):
            for p in hdr.paragraphs:
                txt = walk_xml_text(p._p)
                if txt:
                    yield ("hdr", txt)

    for child in doc.element.body.iterchildren():
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            has_break = bool(child.xpath(".//w:br[@w:type='page']")) or bool(
                child.xpath(".//w:pPr/w:pageBreakBefore")
            )
            yield ("break" if has_break else "p", walk_xml_text(child))
        elif tag == "tbl":
            rows_out = []
            for tr in child.xpath(".//w:tr"):
                cells = [c for c in (walk_xml_text(tc) for tc in tr.xpath("./w:tc")) if c]
                if cells:
                    rows_out.append(" | ".join(cells))
            if rows_out:
                yield ("tbl", "\n".join(rows_out))


def extract_file_text(uploaded_file) -> str:
    if not uploaded_file:
        return ""
    try:
        name = uploaded_file.name.lower()
        data = uploaded_file.getvalue()
        if name.endswith(".docx"):
            doc = Document(io.BytesIO(data))
            return "\n".join(
                txt for kind, txt in _iter_docx_blocks(doc) if kind != "break" and txt
            ).strip()
        if name.endswith(".pdf"):
            reader = PdfReader(io.BytesIO(data))
            return "\n".join(page.extract_text() or "" for page in reader.pages).strip()
        return data.decode("utf-8", errors="ignore").strip()
    except Exception as e:
        st.warning(f"Could not read {uploaded_file.name}: {e}")
        return ""


def extract_combined_docx(uploaded_file) -> tuple[str, str]:
    if not uploaded_file:
        return "", ""
    doc = Document(io.BytesIO(uploaded_file.getvalue()))
    resume_parts, cover_parts = [], []
    in_cover = False
    for kind, txt in _iter_docx_blocks(doc):
        if kind == "hdr":
            continue
        upper = txt.upper()
        if kind == "break" and resume_parts:
            in_cover = True
            continue
        if resume_parts and (
            upper in {"COVER LETTER", "APPLICATION LETTER"}
            or upper.startswith(("COVER LETTER ", "DEAR HIRING", "DEAR "))
        ):
            in_cover = True
        if txt:
            (cover_parts if in_cover else resume_parts).append(txt)
    return "\n".join(resume_parts).strip(), "\n".join(cover_parts).strip()


def sanitize_filename_part(text: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]+', " ", (text or "").strip())
    return re.sub(r"\s+", " ", cleaned).strip()[:80] or "Role"


def get_candidate_context() -> str:
    qa_lines = [
        f"Q: {qtext}\nA: {(st.session_state.profile_answers.get(qid) or '').strip()}"
        for qid, qtext in DEEP_QUESTIONS
        if (st.session_state.profile_answers.get(qid) or "").strip()
    ]
    return (
        f"=== BASE RESUME (ONLY TRUE PAST EMPLOYERS & DATES) ===\n{st.session_state.resume_text or 'Not uploaded.'}\n\n"
        f"=== BASE COVER LETTER ===\n{st.session_state.cover_text or 'Not uploaded.'}\n\n"
        f"=== LINKEDIN PROFILE ===\n{st.session_state.linkedin_text or 'Not uploaded.'}\n\n"
        f"=== DEEP-DIVE Q&A BANK ===\n{chr(10).join(qa_lines) if qa_lines else 'None provided yet.'}"
    )


def fetch_serpapi_google_jobs(query: str, location: str) -> list[dict]:
    """Optional Google Jobs feed via SerpAPI (requires SERPAPI_KEY in Streamlit Secrets)."""
    serp_key = st.secrets.get("SERPAPI_KEY", "")
    if not serp_key:
        return []
    try:
        resp = requests.get(
            "https://serpapi.com/search.json",
            params={
                "engine": "google_jobs",
                "q": f"{query} {location}",
                "location": location,
                "gl": "ca",
                "hl": "en",
                "api_key": serp_key,
            },
            timeout=15,
        )
        resp.raise_for_status()
        rows = resp.json().get("jobs_results", [])
        out = []
        for i, r in enumerate(rows):
            apply_opts = r.get("apply_options") or []
            url = (apply_opts[0].get("link") if apply_opts else "") or r.get("share_link") or ""
            ext = r.get("detected_extensions") or {}
            out.append({
                "id": f"gjobs_{i}_{abs(hash(url or r.get('title', '')))}",
                "title": r.get("title", ""),
                "company": r.get("company_name", ""),
                "location": r.get("location", location),
                "is_remote": "work from home" in str(ext.get("schedule_type", "")).lower()
                or "remote" in str(r.get("location", "")).lower(),
                "posted": ext.get("posted_at") or "Recent",
                "salary_raw": ext.get("salary") or "",
                "source": f"Google Jobs ({r.get('via') or 'Web'})",
                "url": url,
                "description": (r.get("description") or "")[:1800],
            })
        return out
    except Exception:
        return []


def fetch_jsearch_jobs(query: str, location: str, date_filter: str) -> list[dict]:
    """Optional JSearch feed via RapidAPI (requires RAPIDAPI_KEY in Streamlit Secrets)."""
    rapid_key = st.secrets.get("RAPIDAPI_KEY", "")
    if not rapid_key:
        return []
    date_map = {"Last 24 hours": "today", "Last week": "week", "Last month": "month", "Anytime": "all"}
    try:
        resp = requests.get(
            "https://jsearch.p.rapidapi.com/search",
            headers={"X-RapidAPI-Key": rapid_key, "X-RapidAPI-Host": "jsearch.p.rapidapi.com"},
            params={
                "query": f"{query} in {location}",
                "page": "1",
                "num_pages": "1",
                "date_posted": date_map.get(date_filter, "week"),
            },
            timeout=15,
        )
        resp.raise_for_status()
        rows = resp.json().get("data", [])
        out = []
        for r in rows:
            min_s, max_s = r.get("job_min_salary"), r.get("job_max_salary")
            sal = f"{min_s}-{max_s}" if (min_s and max_s) else ""
            out.append({
                "id": f"js_{r.get('job_id', '')}",
                "title": r.get("job_title", ""),
                "company": r.get("employer_name", ""),
                "location": f"{r.get('job_city') or ''}, {r.get('job_state') or ''}".strip(", "),
                "is_remote": bool(r.get("job_is_remote")),
                "posted": (r.get("job_posted_at_datetime_utc") or "")[:10] or "Recent",
                "salary_raw": sal,
                "source": r.get("job_publisher") or "JSearch",
                "url": r.get("job_apply_link") or "",
                "description": (r.get("job_description") or "")[:1800],
            })
        return out
    except Exception:
        return []


def run_multi_query_scout(
    seniorities_raw: str,
    role_focus: str,
    industry: str,
    location: str,
    hours_old,
    remote_mode: str,
    date_filter: str,
) -> tuple[list[dict], dict]:
    seniorities = [s.strip() for s in seniorities_raw.split(",") if s.strip()] or ["Manager"]
    focus = (role_focus or "Strategy & Operations").strip()
    ind = (industry or "").strip()

    queries = [f"{s} {focus}" for s in seniorities[:3]]
    if "bank" in ind.lower():
        queries.extend([
            f"{seniorities[0]} Strategy Bank",
            f"{seniorities[0]} Transformation Financial Services",
            f"{seniorities[0]} Payments Operations",
        ])
    elif ind:
        queries.append(f"{seniorities[0]} {focus} {ind}")

    seen_keys = set()
    pool = []
    counts = {"google_jobs": 0, "jsearch": 0, "indeed": 0}

    def _add(items: list[dict], bucket: str):
        added = 0
        for j in items:
            url = (j.get("url") or "").split("?")[0].strip().lower()
            key = url or f"{(j.get('title') or '').lower()}|{(j.get('company') or '').lower()}"
            if key and key not in seen_keys:
                seen_keys.add(key)
                pool.append(j)
                added += 1
        counts[bucket] += added

    for q in queries[:2]:
        _add(fetch_serpapi_google_jobs(f"{q} {ind}".strip(), location), "google_jobs")
        _add(fetch_jsearch_jobs(f"{q} {ind}".strip(), location, date_filter), "jsearch")

    for q in list(dict.fromkeys(queries)):
        kw = {
            "site_name": ["indeed"],
            "search_term": q,
            "location": location,
            "results_wanted": 15,
            "country_indeed": "Canada",
        }
        if remote_mode == "Remote only":
            kw["is_remote"] = True
        if hours_old is not None:
            kw["hours_old"] = hours_old
        try:
            df = scrape_jobs(**kw)
        except Exception:
            df = None
        if df is None or df.empty:
            continue
        batch = []
        for idx, row in df.iterrows():
            is_rem = (
                bool(row.get("is_remote"))
                if str(row.get("is_remote", "")).lower() not in ("nan", "none", "")
                else False
            )
            if remote_mode == "On-site / Hybrid only" and is_rem:
                continue
            raw_date = str(row.get("date_posted", "")).strip()
            posted = (
                raw_date[:10]
                if raw_date and raw_date.lower() not in ("nan", "none", "nat")
                else "Recent"
            )
            min_a, max_a = row.get("min_amount"), row.get("max_amount")
            sal = (
                f"${float(min_a):,.0f} - ${float(max_a):,.0f}"
                if (min_a and max_a and str(min_a) != "nan" and str(max_a) != "nan")
                else ""
            )
            batch.append({
                "id": f"ind_{len(pool)}_{idx}",
                "title": str(row.get("title", "")),
                "company": str(row.get("company", "")),
                "location": str(row.get("location", location)),
                "is_remote": is_rem,
                "posted": posted,
                "salary_raw": sal,
                "source": "Indeed",
                "url": str(row.get("job_url", "")),
                "description": str(row.get("description", ""))[:1800],
            })
        _add(batch, "indeed")

    return pool, counts


def _parse_salary_band(band_str: str) -> tuple[float | None, float | None]:
    nums = [float(n.replace(",", "")) for n in re.findall(r"\d[\d,]{3,}", band_str or "")]
    if not nums:
        return None, None
    if len(nums) == 1:
        return nums[0], nums[0]
    return min(nums), max(nums)


def _domain_tier(job: dict, industry: str) -> int:
    ind_l = (industry or "").lower()
    if "bank" not in ind_l and "financ" not in ind_l:
        return 2
    blob = f"{job.get('company', '')} {job.get('title', '')} {job.get('description', '')}".lower()
    for tier_score, terms in DOMAIN_TIERS["banking"]:
        if any(t in blob for t in terms):
            return tier_score
    return 0


def score_and_rank_jobs(
    pool: list[dict],
    seniorities_raw: str,
    role_focus: str,
    industry: str,
    salary_band: str,
    max_results: int,
) -> tuple[list[dict], list[dict]]:
    """
    Deterministic cascade:
    Title/Seniority > Role Keywords (title 3x, desc 1x) > Domain Tier (Banking -> Adjacent -> Payments) > Salary Band.
    Returns (primary_matches, near_matches).
    """
    seniorities = [s.strip().lower() for s in seniorities_raw.split(",") if s.strip()]
    focus_terms = [t.strip().lower() for t in re.split(r"[,/&]+", role_focus or "") if t.strip()]
    sal_min, sal_max = _parse_salary_band(salary_band)

    scored = []
    for j in pool:
        title_l = (j.get("title") or "").lower()
        desc_l = (j.get("description") or "").lower()
        blob_l = f"{title_l} {desc_l}"

        neg_hit = any(term in blob_l for term in NEGATIVE_ROLE_TERMS)
        sen_hit = any(s in title_l for s in seniorities) if seniorities else True
        title_kw_hits = sum(1 for k in focus_terms if k in title_l)
        desc_kw_hits = sum(1 for k in focus_terms if k in desc_l)
        tier = _domain_tier(j, industry)

        sal_bonus = 0.0
        job_nums = [float(n.replace(",", "")) for n in re.findall(r"\d{2,3}[,.]?\d{0,3}", j.get("salary_raw") or "")]
        if sal_min and job_nums:
            avg_j = sum(job_nums) / len(job_nums)
            if avg_j < 1000:
                avg_j *= 1000
            if (sal_min * 0.8) <= avg_j <= ((sal_max or sal_min) * 1.35):
                sal_bonus = 8.0

        score = (
            (35.0 if sen_hit else 0.0)
            + (title_kw_hits * 18.0)
            + (desc_kw_hits * 5.0)
            + (tier * 12.0)
            + sal_bonus
            - (45.0 if neg_hit else 0.0)
        )
        reasons = []
        if sen_hit:
            reasons.append("Title seniority match")
        if title_kw_hits:
            reasons.append("Role in title")
        elif desc_kw_hits:
            reasons.append("Role in description")
        if "bank" in (industry or "").lower():
            tier_lbl = {3: "Core bank", 2: "Wealth/Ins./Consult.", 1: "Payments/Fintech"}.get(tier, "Broader")
            reasons.append(tier_lbl)
        item = dict(j)
        item["score"] = score
        item["tier"] = tier
        item["neg_hit"] = neg_hit
        item["match_reason"] = " • ".join(reasons) if reasons else "Expanded match"
        scored.append(item)

    scored.sort(key=lambda x: x["score"], reverse=True)

    # Tiered expansion if banking pool is sparse
    primary = [x for x in scored if not x["neg_hit"] and (x["tier"] >= 2 or (x["tier"] >= 1 and (x["title_kw_hits"] if "title_kw_hits" in x else True)))]
    if "bank" in (industry or "").lower():
        for min_tier in (3, 2, 1, 0):
            cand = [x for x in scored if not x["neg_hit"] and x["tier"] >= min_tier and x["score"] >= 25]
            if len(cand) >= min(5, max_results):
                primary = cand
                break
        if not primary:
            primary = [x for x in scored if not x["neg_hit"]][:max_results]

    primary_ids = {x["id"] for x in primary[:max_results]}
    near = [x for x in scored if x["id"] not in primary_ids][: min(5, max_results)]
    return primary[:max_results], near


def run_skill_gap_check(job_title: str, company: str, job_desc: str) -> dict:
    prompt = f"""
    Compare this job posting against the candidate's profile.
    TARGET ROLE: {job_title} at {company}
    JOB DESCRIPTION: {job_desc[:5000]}
    CANDIDATE CONTEXT: {get_candidate_context()[:14000]}

    Return ONLY valid JSON:
    {{
      "matched": ["proven skill 1", "proven skill 2"],
      "gaps": [{{"skill": "Missing/under-evidenced skill", "prompt": "Where have you used this?"}}]
    }}
    Limit gaps to 3-6 items.
    """
    resp = client.models.generate_content(model=MODEL, contents=prompt)
    cleaned = (resp.text or "").strip().removeprefix("```json").removesuffix("```").strip()
    return json.loads(cleaned)


def _header_html(hdr: dict) -> str:
    name = html.escape(hdr.get("name") or "Michael Armes, MBA")
    loc = html.escape(hdr.get("location") or "Toronto, ON")
    li = html.escape(hdr.get("linkedin") or "linkedin.com/in/michael-armes")
    email = html.escape(hdr.get("email") or "michael.a.armes@gmail.com")
    phone = html.escape(hdr.get("phone") or "416.877.8582")
    right_lines = "<br>".join(x for x in [loc, li] if x)
    contact_line = "  |  ".join(x for x in [email, phone] if x)
    return f"""
    <div class="doc-header">
      <div class="hdr-top">
        <div class="hdr-name">{name}</div>
        <div class="hdr-right">{right_lines}</div>
      </div>
      <div class="hdr-sub">{contact_line}</div>
    </div>
    """


def _trim_resume_for_one_page(data: dict) -> dict:
    trimmed = json.loads(json.dumps(data))
    exp = trimmed.get("experience") or []
    for i, job in enumerate(exp):
        bullets = [b.strip() for b in (job.get("bullets") or []) if str(b).strip()]
        job["bullets"] = bullets[: (3 if i == 0 else 2)]
    trimmed["experience"] = exp[:3]

    edu = trimmed.get("education") or []
    for ed in edu:
        ed["details"] = [d.strip() for d in (ed.get("details") or []) if str(d).strip()][:1]
    trimmed["education"] = edu[:2]

    lead = trimmed.get("leadership") or []
    for ld in lead:
        ld["bullets"] = [b.strip() for b in (ld.get("bullets") or []) if str(b).strip()][:1]
    trimmed["leadership"] = lead[:2]

    other = trimmed.get("other_info") or {}
    keep_keys = ["Languages", "Skills", "Computer", "Certifications"]
    trimmed["other_info"] = {k: other[k] for k in keep_keys if other.get(k)}
    return trimmed


def build_packet_pdf(data: dict, resume_pages: int = 1) -> bytes:
    payload = _trim_resume_for_one_page(data) if resume_pages == 1 else data
    hdr = _header_html(payload.get("header", {}))

    def render_entries(items: list[dict], org_key: str, role_key: str, detail_key: str) -> str:
        out = []
        for item in items or []:
            bullets = "".join(
                f"<li>{html.escape(b)}</li>"
                for b in (item.get(detail_key) or [])
                if str(b).strip()
            )
            ul = f"<ul>{bullets}</ul>" if bullets else ""
            out.append(f"""
            <div class="entry">
              <div class="row-1">
                <span class="bold">{html.escape(item.get(org_key, ''))}</span>
                <span class="bold right">{html.escape(item.get('location', ''))}</span>
              </div>
              <div class="row-2">
                <span class="italic">{html.escape(item.get(role_key, ''))}</span>
                <span class="italic right">{html.escape(item.get('dates', ''))}</span>
              </div>
              {ul}
            </div>
            """)
        return "".join(out)

    exp_html = render_entries(payload.get("experience", []), "company", "role", "bullets")
    edu_html = render_entries(payload.get("education", []), "school", "degree", "details")
    lead_html = render_entries(payload.get("leadership", []), "org", "role", "bullets")

    other_rows = "".join(
        f'<div class="other-row"><span class="other-k">{html.escape(k)}:</span> {html.escape(v)}</div>'
        for k, v in (payload.get("other_info") or {}).items()
        if str(v).strip()
    )

    cl_paras = "".join(
        f"<p>{html.escape(p.strip()).replace(chr(10), '<br>')}</p>"
        for p in (payload.get("cover_letter_paragraphs") or [])
        if str(p).strip()
    )

    if resume_pages == 1:
        page_margin = "0.34in 0.46in"
        res_fs, res_lh, entry_mb, sec_mt, sec_mb = "8.3pt", "1.14", "3.2pt", "7.5pt", "2.5pt"
        hdr_mb, li_mb = "6pt", "1.3pt"
    else:
        page_margin = "0.46in 0.52in"
        res_fs, res_lh, entry_mb, sec_mt, sec_mb = "9.8pt", "1.34", "8pt", "14pt", "4pt"
        hdr_mb, li_mb = "11pt", "2.2pt"

    html_doc = f"""<!DOCTYPE html>
    <html>
    <head>
      <meta charset="utf-8">
      <style>
        @page {{ size: letter; margin: {page_margin}; }}
        * {{ font-family: "Liberation Serif", "Times New Roman", Times, Georgia, serif; box-sizing: border-box; }}
        body {{ color: #111; margin: 0; }}
        .doc-header {{ margin-bottom: {hdr_mb}; }}
        .hdr-top {{
          display: flex; justify-content: space-between; align-items: flex-end;
          border-bottom: 1.4pt solid #111; padding-bottom: 2.5pt;
        }}
        .hdr-name {{ font-size: 16.5pt; font-weight: bold; }}
        .hdr-right {{ text-align: right; font-size: 8.4pt; line-height: 1.15; white-space: nowrap; }}
        .hdr-sub {{ display: flex; justify-content: space-between; font-size: 8.4pt; padding-top: 2pt; }}
        .resume-page {{
          font-size: {res_fs}; line-height: {res_lh};
          page-break-after: always; break-after: page;
        }}
        .section-block {{ margin-top: {sec_mt}; }}
        .section-block:first-of-type {{ margin-top: 4pt; }}
        h2 {{
          font-size: 9.2pt; font-weight: bold; text-transform: uppercase;
          text-decoration: underline; margin: 0 0 {sec_mb} 0; letter-spacing: 0.35pt;
          break-after: avoid;
        }}
        .entry {{ margin-bottom: {entry_mb}; break-inside: avoid; }}
        .row-1, .row-2 {{ display: flex; justify-content: space-between; gap: 10pt; }}
        .bold {{ font-weight: bold; }}
        .italic {{ font-style: italic; }}
        .right {{ white-space: nowrap; text-align: right; }}
        ul {{ margin: 1.5pt 0 0 0; padding-left: 14pt; }}
        li {{ margin-bottom: {li_mb}; orphans: 2; widows: 2; }}
        .other-row {{ font-size: {res_fs}; margin-bottom: 1.8pt; }}
        .other-k {{ font-style: italic; font-weight: bold; }}
        .cover-page {{ font-size: 10.2pt; line-height: 1.44; }}
        .cover-page p {{ margin: 0 0 9pt 0; orphans: 2; widows: 2; }}
      </style>
    </head>
    <body>
      <section class="resume-page">
        {hdr}
        <div class="section-block"><h2>EXPERIENCE</h2>{exp_html}</div>
        <div class="section-block"><h2>EDUCATION</h2>{edu_html}</div>
        <div class="section-block"><h2>LEADERSHIP EXPERIENCE</h2>{lead_html}</div>
        <div class="section-block"><h2>OTHER INFORMATION</h2>{other_rows}</div>
      </section>
      <section class="cover-page">
        {hdr}
        {cl_paras}
      </section>
    </body>
    </html>"""
    return HTML(string=html_doc).write_pdf()


def generate_application_packet(
    job_title: str, company: str, job_desc: str, extra_skill_proof: dict, resume_pages: int = 1
) -> tuple[bytes, str]:
    proof_lines = "\n".join(f"- {k}: {v}" for k, v in extra_skill_proof.items() if v and v.strip()) or "None added."
    prompt = f"""
    You are an executive Canadian career writer and ATS strategist.
    TARGET APPLICATION (do NOT treat {company} as a past employer):
    - Role: {job_title} at {company}
    - Job Description: {job_desc[:5000]}
    - Confirmed Gap Proof: {proof_lines}

    CANDIDATE SOURCES (ONLY TRUE FACTS ALLOWED):
    {get_candidate_context()[:15000]}

    RULES:
    1. Retain the candidate's REAL past employers, roles, locations, dates, education, and leadership history.
    2. Rewrite bullets with ATS keywords for {job_title}; never fabricate credentials or metrics.
    3. Write balanced bullets and paragraphs so lines fill nicely down the page without 1-word orphan trailing lines.
    4. Do NOT include "Tailored Resume", "Tailored Cover Letter", or "Tailored for:" labels.
    5. Do NOT repeat the candidate's location/LinkedIn inside cover_letter_paragraphs.

    Return ONLY valid JSON:
    {{
      "header": {{"name": "", "location": "", "linkedin": "", "email": "", "phone": ""}},
      "experience": [{{"company": "", "location": "", "role": "", "dates": "", "bullets": [""]}}],
      "education": [{{"school": "", "location": "", "degree": "", "dates": "", "details": [""]}}],
      "leadership": [{{"org": "", "location": "", "role": "", "dates": "", "bullets": [""]}}],
      "other_info": {{"Languages": "", "Skills": "", "Computer": "", "Certifications": "", "Interests": ""}},
      "cover_letter_paragraphs": ["Hiring Team\\n{company}", "Dear Hiring Team,", "..."]
    }}
    """
    resp = client.models.generate_content(model=MODEL, contents=prompt)
    cleaned = (resp.text or "").strip().removeprefix("```json").removesuffix("```").strip()
    data = json.loads(cleaned)
    pdf_bytes = build_packet_pdf(data, resume_pages=resume_pages)
    candidate_name = (data.get("header") or {}).get("name") or "Michael Armes"
    clean_name = re.sub(r",\s*MBA$", "", candidate_name).strip() or "Michael Armes"
    return pdf_bytes, f"{sanitize_filename_part(clean_name)}_{sanitize_filename_part(job_title)}.pdf"


def fetch_text_from_url(url: str) -> str:
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
    resp = requests.get(url, headers=headers, timeout=15)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")
    for tag in soup(["script", "style", "nav", "footer", "header"]):
        tag.decompose()
    return " ".join(soup.get_text(separator="\n").split())[:8000]


# --- Sidebar ---
with st.sidebar:
    st.header("1. Search Filters (Canada)")
    seniorities_raw = st.text_input(
        "Title / Seniority (comma-separated)",
        value="Manager, Senior Manager",
        placeholder="e.g., Manager, Senior Manager, Director, Analyst",
    )
    role_focus = st.text_input(
        "Role / Function",
        value="Strategy & Operations",
        placeholder="e.g., Strategy & Operations, Transformation",
    )
    industry = st.text_input(
        "Industry / Domain",
        value="Banking",
        placeholder="e.g., Banking, Tech, Healthcare",
    )

    location_options = ["Canada", "Toronto, ON", "Markham, ON", "Vancouver, BC", "Montreal, QC", "Calgary, AB", "Ottawa, ON", "Custom..."]
    loc_choice = st.selectbox("Location", location_options, index=1)
    location_input = st.text_input("Custom Location", value="Toronto, ON") if loc_choice == "Custom..." else loc_choice

    remote_mode = st.selectbox("Workplace Type", ["Any", "Remote only", "On-site / Hybrid only"], index=0)
    salary_range = st.text_input("Target Salary Band (soft)", placeholder="e.g., 130000-150000")

    c1, c2 = st.columns(2)
    with c1:
        max_results = st.selectbox("Jobs", [5, 10, 15, 20, 25, 40], index=2)
    with c2:
        date_filter = st.selectbox("Posted", ["Anytime", "Last 24 hours", "Last week", "Last month"], index=2)

    HOURS_MAP = {"Last 24 hours": 24, "Last week": 168, "Last month": 720, "Anytime": None}
    hours_old = HOURS_MAP[date_filter]
    find_btn = st.button("Find My Jobs", type="primary", use_container_width=True)

    st.divider()
    st.header("2. Base Documents")
    combined_doc = st.file_uploader("Combined Resume + Cover Letter (.docx)", type=["docx"])
    if combined_doc:
        r_txt, c_txt = extract_combined_docx(combined_doc)
        if not r_txt and c_txt:
            r_txt = c_txt
        st.session_state.resume_text = r_txt
        st.session_state.cover_text = c_txt
    with st.expander("Verify / Edit Extracted Text", expanded=False):
        st.session_state.resume_text = st.text_area("Resume Text", value=st.session_state.resume_text, height=130)
        st.session_state.cover_text = st.text_area("Cover Letter Text", value=st.session_state.cover_text, height=90)
    resume_pages = st.radio(
        "Resume Length in PDF",
        [1, 2],
        format_func=lambda x: f"{x}-page resume + cover letter",
        index=0,
    )

# --- Tabs ---
st.title("AI Job Scout & Application Studio")
tab_scout, tab_profile, tab_custom, tab_qa = st.tabs([
    "🔍 Job Scout & PDF Builder",
    "🧠 Profile, LinkedIn & Q&A",
    "🔗 Custom Job Link / Text",
    "💬 Application Q&A",
])

with tab_scout:
    if find_btn:
        with st.spinner("Running Google Jobs (if configured), JSearch (if configured) & multi-query Indeed fan-out..."):
            pool, counts = run_multi_query_scout(
                seniorities_raw, role_focus, industry, location_input, hours_old, remote_mode, date_filter
            )
            primary, near = score_and_rank_jobs(
                pool, seniorities_raw, role_focus, industry, salary_range, max_results
            )
            st.session_state.jobs = primary
            st.session_state.near_jobs = near
            st.session_state.source_counts = counts
            st.session_state.last_query = f"{seniorities_raw} {role_focus} {industry}".strip()
            st.rerun()

    q_gjobs = urllib.parse.quote(f"{seniorities_raw} {role_focus} {industry} {location_input}".strip())
    q_li = urllib.parse.quote(f"{seniorities_raw} {role_focus}".strip())
    loc_li = urllib.parse.quote(location_input)
    sc = st.session_state.source_counts
    counts_txt = (
        f"Feeds: Google Jobs ({sc.get('google_jobs', 0)}), JSearch ({sc.get('jsearch', 0)}), Indeed ({sc.get('indeed', 0)}). "
        if sc else ""
    )
    st.caption(
        f"{counts_txt}"
        f"[Open Google Jobs (udm=jobs)](https://www.google.com/search?udm=jobs&q={q_gjobs}) • "
        f"[Open LinkedIn Jobs](https://www.linkedin.com/jobs/search/?keywords={q_li}&location={loc_li})"
    )

    for job in st.session_state.jobs:
        jid = job["id"]
        with st.container(border=True):
            c1, c2 = st.columns([3.5, 1.5])
            with c1:
                st.markdown(f"### {job['title']}")
                sal_disp = f" • 💰 {job['salary_raw']}" if job.get("salary_raw") else ""
                st.caption(f"**{job['company']}** • 📍 {job['location']} • 📅 {job['posted']}{sal_disp} • 🌐 {job['source']}")
                if job.get("match_reason"):
                    st.write(job["match_reason"])
            with c2:
                if job.get("url"):
                    st.link_button("Open Posting", job["url"], use_container_width=True)
                if st.button("1) Check Skill Gaps", key=f"gap_{jid}", use_container_width=True):
                    st.session_state.gap_analysis[jid] = run_skill_gap_check(job["title"], job["company"], job["description"])

            if jid in st.session_state.gap_analysis:
                ga = st.session_state.gap_analysis[jid]
                with st.expander("Skill-Gap Check", expanded=True):
                    if ga.get("matched"):
                        st.success("Matched: " + ", ".join(ga["matched"]))
                    ans_map = st.session_state.gap_answers.setdefault(jid, {})
                    for i, g in enumerate(ga.get("gaps", [])):
                        sk = g.get("skill", f"Skill {i+1}")
                        ans_map[sk] = st.text_input(f"{sk}: {g.get('prompt', '')}", value=ans_map.get(sk, ""), key=f"ga_{jid}_{i}")
                    if st.button("2) Generate PDF Packet", key=f"gen_{jid}", type="primary"):
                        with st.spinner("Rendering PDF..."):
                            pdf_bytes, fname = generate_application_packet(
                                job["title"], job["company"], job["description"], ans_map, resume_pages=resume_pages
                            )
                            st.session_state.generated_pdfs[jid] = (pdf_bytes, fname)

            if jid in st.session_state.generated_pdfs:
                pdf_bytes, fname = st.session_state.generated_pdfs[jid]
                st.download_button(f"⬇️ Download {fname}", pdf_bytes, file_name=fname, mime="application/pdf", key=f"dl_{jid}")

    near_jobs = st.session_state.get("near_jobs") or []
    if near_jobs:
        with st.expander("Near Matches (Expanded Domain / Verify Fit)", expanded=False):
            for job in near_jobs:
                st.markdown(f"**{job['title']}** — {job['company']} ({job['location']}) • *{job['match_reason']}*")
                if job.get("url"):
                    st.link_button("Open Posting", job["url"], key=f"near_{job['id']}")

with tab_profile:
    li_file = st.file_uploader("Upload LinkedIn Profile PDF or TXT", type=["pdf", "txt"])
    if li_file:
        st.session_state.linkedin_text = extract_file_text(li_file)
    for qid, qtext in DEEP_QUESTIONS:
        st.session_state.profile_answers[qid] = st.text_area(qtext, value=st.session_state.profile_answers.get(qid, ""), key=f"qa_{qid}", height=75)

with tab_custom:
    c_title = st.text_input("Job Title", key="ct")
    c_company = st.text_input("Company", key="cc")
    c_url = st.text_input("Job URL (optional)", key="cu")
    c_raw = st.text_area("Raw Job Description", key="cr", height=180)
    if st.button("1) Check Skill Gaps", key="cgap"):
        txt = c_raw.strip() or (fetch_text_from_url(c_url.strip()) if c_url.strip() else "")
        if txt:
            st.session_state.custom_gap = run_skill_gap_check(c_title or "Role", c_company or "Company", txt)
    if st.session_state.custom_gap:
        for i, g in enumerate(st.session_state.custom_gap.get("gaps", [])):
            sk = g.get("skill", f"Skill {i+1}")
            st.session_state.custom_gap_answers[sk] = st.text_input(f"{sk}: {g.get('prompt', '')}", key=f"cga_{i}")
    if st.button("2) Generate PDF Packet", key="cgen", type="primary"):
        txt = c_raw.strip() or (fetch_text_from_url(c_url.strip()) if c_url.strip() else "")
        if txt:
            pdf_bytes, fname = generate_application_packet(
                c_title or "Role", c_company or "Company", txt, st.session_state.custom_gap_answers, resume_pages=resume_pages
            )
            st.session_state.custom_pdf = (pdf_bytes, fname)
    if st.session_state.custom_pdf:
        pdf_bytes, fname = st.session_state.custom_pdf
        st.download_button(f"⬇️ Download {fname}", pdf_bytes, file_name=fname, mime="application/pdf")

with tab_qa:
    app_q = st.text_area("Employer Application Question", height=100)
    if st.button("Draft Answer", type="primary") and app_q.strip():
        prompt = (
            f"Answer this job application question using ONLY truthful facts below. "
            f"If insufficient info exists, start with '### Not Enough Info Yet' and list what is missing.\n\n"
            f"QUESTION: {app_q}\n\nCONTEXT:\n{get_candidate_context()[:14000]}"
        )
        resp = client.models.generate_content(model=MODEL, contents=prompt)
        st.markdown(resp.text or "")
