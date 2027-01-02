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

BANKING_TIER_KEYWORDS = {
    "tier1_banks": [
        "rbc", "royal bank", "td", "toronto-dominion", "bmo", "bank of montreal",
        "scotiabank", "bank of nova scotia", "cibc", "national bank", "desjardins",
        "tangerine", "simplii", "eq bank", "laurentian", "hsbc", "jpmorgan", "jp morgan",
        "goldman sachs", "morgan stanley", "citibank", "citi", "bank of america",
        "capital one", "bank of canada",
    ],
    "tier2_adjacent": [
        "wealth", "asset management", "brokerage", "questrade", "wealthsimple",
        "fidelity", "manulife", "sun life", "intact", "aviva", "insurance",
        "oliver wyman", "bcg", "bain", "mckinsey", "deloitte", "pwc", "ey", "kpmg",
        "capco", "accenture", "financial services", "capital markets",
    ],
    "tier3_sphere": [
        "payments", "fintech", "interac", "mastercard", "visa", "stripe", "adyen",
        "nuvei", "moneris", "lending", "credit", "treasury", "risk",
    ],
}

for key, default in [
    ("jobs", []),
    ("industry_links", []),
    ("last_query", ""),
    ("last_industry", ""),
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
    ("custom_preview", ""),
]:
    if key not in st.session_state:
        st.session_state[key] = default


def _iter_docx_blocks(doc: Document):
    """Yields text from body paragraphs, tables (including nested), and headers/footers."""
    def walk_xml_text(elm):
        texts = [t.text for t in elm.iter(qn("w:t")) if t.text]
        return "".join(texts).strip()

    for section in doc.sections:
        for hdr in (section.header, section.first_page_header):
            for p in hdr.paragraphs:
                txt = walk_xml_text(p._p)
                if txt:
                    yield ("hdr", txt)

    body = doc.element.body
    for child in body.iterchildren():
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            has_break = bool(child.xpath(".//w:br[@w:type='page']")) or bool(child.xpath(".//w:pPr/w:pageBreakBefore"))
            txt = walk_xml_text(child)
            yield ("break" if has_break else "p", txt)
        elif tag == "tbl":
            rows_out = []
            for tr in child.xpath(".//w:tr"):
                cells = [walk_xml_text(tc) for tc in tr.xpath("./w:tc")]
                cells = [c for c in cells if c]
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
            parts = [txt for kind, txt in _iter_docx_blocks(doc) if kind != "break" and txt]
            return "\n".join(parts).strip()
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

    resume_txt = "\n".join(resume_parts).strip()
    cover_txt = "\n".join(cover_parts).strip()
    return resume_txt, cover_txt


def sanitize_filename_part(text: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]+', " ", (text or "").strip())
    return re.sub(r"\s+", " ", cleaned).strip()[:80] or "Role"


def get_candidate_context() -> str:
    qa_lines = [
        f"Q: {qtext}\nA: {(st.session_state.profile_answers.get(qid) or '').strip()}"
        for qid, qtext in DEEP_QUESTIONS
        if (st.session_state.profile_answers.get(qid) or "").strip()
    ]
    qa_block = "\n\n".join(qa_lines) if qa_lines else "None provided yet."
    return (
        f"=== BASE RESUME (SOURCE OF TRUTH FOR PAST EMPLOYERS & DATES) ===\n{st.session_state.resume_text or 'Not uploaded.'}\n\n"
        f"=== BASE COVER LETTER ===\n{st.session_state.cover_text or 'Not uploaded.'}\n\n"
        f"=== LINKEDIN PROFILE ===\n{st.session_state.linkedin_text or 'Not uploaded.'}\n\n"
        f"=== DEEP-DIVE Q&A BANK ===\n{qa_block}"
    )


def _banking_tier_score(job: dict) -> int:
    blob = f"{job.get('company', '')} {job.get('title', '')} {job.get('description', '')}".lower()
    if any(k in blob for k in BANKING_TIER_KEYWORDS["tier1_banks"]):
        return 3
    if any(k in blob for k in BANKING_TIER_KEYWORDS["tier2_adjacent"]):
        return 2
    if any(k in blob for k in BANKING_TIER_KEYWORDS["tier3_sphere"]):
        return 1
    return 0


def filter_and_rank_jobs(jobs: list[dict], seniority: str, role_focus: str, industry: str) -> list[dict]:
    if not jobs:
        return []
    sen = (seniority or "").strip().lower()
    focus_terms = [t.strip().lower() for t in re.split(r"[,/&]+", role_focus or "") if t.strip()]
    is_banking = "bank" in (industry or "").lower()

    def matches_criteria(j: dict, strict_seniority: bool, strict_focus: bool) -> bool:
        title_l = (j.get("title") or "").lower()
        blob_l = f"{title_l} {(j.get('description') or '').lower()}"
        if strict_seniority and sen and sen != "any":
            if sen not in title_l:
                return False
        if strict_focus and focus_terms:
            if not any(term in blob_l for term in focus_terms):
                return False
        return True

    # Tiered expansion: strict -> drop seniority -> drop focus -> all scraped
    tiers = [
        [j for j in jobs if matches_criteria(j, True, True)],
        [j for j in jobs if matches_criteria(j, False, True)],
        [j for j in jobs if matches_criteria(j, True, False)],
        list(jobs),
    ]
    chosen = next((t for t in tiers if t), list(jobs))

    if is_banking:
        tiered_banking = [
            [j for j in chosen if _banking_tier_score(j) == 3],
            [j for j in chosen if _banking_tier_score(j) >= 2],
            [j for j in chosen if _banking_tier_score(j) >= 1],
        ]
        bank_pool = next((t for t in tiered_banking if t), None)
        if bank_pool:
            chosen = bank_pool

    chosen.sort(key=lambda j: (-_banking_tier_score(j), j.get("posted", "")), reverse=False)
    return chosen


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


def build_packet_pdf(data: dict, resume_pages: int = 1) -> bytes:
    hdr = _header_html(data.get("header", {}))

    def render_entries(items: list[dict], org_key: str, role_key: str, detail_key: str) -> str:
        out = []
        for item in items or []:
            bullets = "".join(f"<li>{html.escape(b)}</li>" for b in (item.get(detail_key) or []) if str(b).strip())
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

    exp_html = render_entries(data.get("experience", []), "company", "role", "bullets")
    edu_html = render_entries(data.get("education", []), "school", "degree", "details")
    lead_html = render_entries(data.get("leadership", []), "org", "role", "bullets")

    other_rows = "".join(
        f'<div class="other-row"><span class="other-k">{html.escape(k)}:</span> {html.escape(v)}</div>'
        for k, v in (data.get("other_info") or {}).items()
        if str(v).strip()
    )

    cl_paras = "".join(
        f"<p>{html.escape(p.strip()).replace(chr(10), '<br>')}</p>"
        for p in data.get("cover_letter_paragraphs", [])
        if str(p).strip()
    )

    if resume_pages == 1:
        body_fs, line_h, entry_mb, sec_mt = "8.7pt", "1.18", "3.2pt", "6pt"
    else:
        body_fs, line_h, entry_mb, sec_mt = "9.8pt", "1.30", "6.5pt", "10pt"

    html_doc = f"""<!DOCTYPE html>
    <html>
    <head>
      <meta charset="utf-8">
      <style>
        @page {{ size: letter; margin: 0.40in 0.50in; }}
        body {{
          font-family: "Times New Roman", Times, Georgia, serif;
          color: #111;
          font-size: {body_fs};
          line-height: {line_h};
          margin: 0;
        }}
        .doc-header {{ margin-bottom: 7pt; }}
        .hdr-top {{
          display: flex;
          justify-content: space-between;
          align-items: flex-end;
          border-bottom: 1.4pt solid #111;
          padding-bottom: 2pt;
        }}
        .hdr-name {{ font-size: 17.5pt; font-weight: bold; }}
        .hdr-right {{ text-align: right; font-size: 8.6pt; line-height: 1.15; white-space: nowrap; }}
        .hdr-sub {{ display: flex; justify-content: space-between; font-size: 8.6pt; padding-top: 2pt; }}
        h2 {{
          font-size: 9.4pt; font-weight: bold; text-transform: uppercase;
          text-decoration: underline; margin: {sec_mt} 0 3pt 0; letter-spacing: 0.3pt;
          break-after: avoid;
        }}
        .entry {{ margin-bottom: {entry_mb}; break-inside: avoid; }}
        .row-1, .row-2 {{ display: flex; justify-content: space-between; gap: 12pt; }}
        .bold {{ font-weight: bold; }}
        .italic {{ font-style: italic; }}
        .right {{ white-space: nowrap; text-align: right; }}
        ul {{ margin: 1.5pt 0 0 0; padding-left: 15pt; }}
        li {{ margin-bottom: 1.2pt; orphans: 2; widows: 2; }}
        .other-row {{ font-size: 8.7pt; margin-bottom: 1.5pt; }}
        .other-k {{ font-style: italic; font-weight: bold; }}
        .cover-page {{ page-break-before: always; font-size: 10.2pt; line-height: 1.42; }}
        .cover-page p {{ margin: 0 0 9pt 0; orphans: 2; widows: 2; }}
      </style>
    </head>
    <body>
      <section class="resume-page">
        {hdr}
        <h2>EXPERIENCE</h2>{exp_html}
        <h2>EDUCATION</h2>{edu_html}
        <h2>LEADERSHIP EXPERIENCE</h2>{lead_html}
        <h2>OTHER INFORMATION</h2>{other_rows}
      </section>
      <section class="cover-page">
        {hdr}
        {cl_paras}
      </section>
    </body>
    </html>"""
    return HTML(string=html_doc).write_pdf()


def generate_application_packet(
    job_title: str,
    company: str,
    job_desc: str,
    extra_skill_proof: dict,
    resume_pages: int = 1,
) -> tuple[bytes, str]:
    proof_lines = "\n".join(
        f"- {k}: {v}" for k, v in extra_skill_proof.items() if v and v.strip()
    ) or "None added."

    prompt = f"""
    You are an executive Canadian career writer and ATS strategist.
    TARGET APPLICATION ONLY (do NOT treat {company} as a past employer):
    - Applying to Role: {job_title} at {company}
    - Job Description: {job_desc[:5000]}
    - Confirmed Gap Proof: {proof_lines}

    CANDIDATE SOURCES (ONLY TRUE FACTS ALLOWED):
    {get_candidate_context()[:15000]}

    STRICT RULES:
    1. Keep the candidate's REAL past employers, roles, locations, dates, education, and leadership history from BASE RESUME / LINKEDIN / Q&A. NEVER put {company} in experience unless already in BASE RESUME.
    2. Rewrite and reorder bullets with ATS keywords for {job_title} without fabricating metrics or credentials.
    3. Balance bullet/paragraph lengths so lines don't end with 1 orphan word.
    4. Do NOT include "Tailored Resume", "Tailored Cover Letter", or "Tailored for:" labels.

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
    filename = f"{sanitize_filename_part(clean_name)}_{sanitize_filename_part(job_title)}.pdf"
    return pdf_bytes, filename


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
    seniority = st.selectbox(
        "Title / Seniority Level",
        ["Manager", "Senior Manager", "Director", "Analyst", "Consultant", "VP", "Any"],
        index=0,
    )
    role_focus = st.text_input(
        "Role / Function",
        value="Strategy & Operations",
        placeholder="e.g., Strategy & Operations, Operations",
    )
    industry = st.text_input(
        "Industry (optional)",
        value="Banking",
        placeholder="e.g., Banking, Tech, Healthcare",
    )

    location_options = [
        "Canada", "Toronto, ON", "Markham, ON", "Vancouver, BC",
        "Montreal, QC", "Calgary, AB", "Ottawa, ON", "Custom...",
    ]
    loc_choice = st.selectbox("Location", location_options, index=1)
    location_input = st.text_input("Custom Location", value="Markham, ON") if loc_choice == "Custom..." else loc_choice

    remote_mode = st.selectbox("Workplace Type", ["Any", "Remote only", "On-site / Hybrid only"], index=0)
    salary_range = st.text_input("Target Salary (soft)", placeholder="e.g., 130000-150000")

    c1, c2 = st.columns(2)
    with c1:
        max_results = st.selectbox("Jobs", [5, 10, 15, 20, 25, 50], index=1)
    with c2:
        date_filter = st.selectbox("Posted", ["Anytime", "Last 24 hours", "Last week", "Last month"], index=2)

    extra_notes = st.text_area("Extra Preferences", height=60)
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
    with st.expander("Verify / Paste Extracted Resume & Cover Letter", expanded=False):
        st.session_state.resume_text = st.text_area("Extracted Resume Text", value=st.session_state.resume_text, height=130)
        st.session_state.cover_text = st.text_area("Extracted Cover Letter Text", value=st.session_state.cover_text, height=90)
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
        clean_focus = (role_focus or "").strip()
        clean_industry = (industry or "").strip()
        clean_sen = "" if seniority == "Any" else seniority.strip()
        query_parts = [p for p in [clean_sen, clean_focus, clean_industry] if p]
        search_q = " ".join(query_parts) or "Manager Strategy Operations"

        base_kwargs = {
            "search_term": search_q,
            "location": location_input,
            "results_wanted": min(max_results * 2, 50),
            "country_indeed": "Canada",
            "linkedin_fetch_description": False,
        }
        if remote_mode == "Remote only":
            base_kwargs["is_remote"] = True
        if hours_old is not None:
            base_kwargs["hours_old"] = hours_old

        with st.spinner("Scouting live jobs..."):
            df = None
            try:
                df = scrape_jobs(site_name=["indeed"], **base_kwargs)
            except Exception as e:
                st.warning(f"Board hiccup: {e}")

            jobs = []
            if df is not None and not df.empty:
                for idx, row in df.iterrows():
                    is_rem = bool(row.get("is_remote")) if str(row.get("is_remote", "")).lower() not in ("nan", "none", "") else False
                    if remote_mode == "On-site / Hybrid only" and is_rem:
                        continue
                    raw_date = str(row.get("date_posted", "")).strip()
                    posted = raw_date[:10] if raw_date and raw_date.lower() not in ("nan", "none", "nat") else "Date not listed"
                    jobs.append({
                        "id": str(idx),
                        "title": str(row.get("title", "")),
                        "company": str(row.get("company", "")),
                        "location": str(row.get("location", location_input)),
                        "is_remote": is_rem,
                        "posted": posted,
                        "source": str(row.get("site", "")).replace("_", " ").title(),
                        "url": str(row.get("job_url", "")),
                        "description": str(row.get("description", ""))[:1500],
                    })

            ranked = filter_and_rank_jobs(jobs, seniority, clean_focus, clean_industry)
            st.session_state.jobs = ranked[:max_results]
            st.session_state.last_query = search_q
            st.session_state.last_industry = clean_industry
            st.rerun()

    q_enc = urllib.parse.quote(st.session_state.last_query or f"{seniority} {role_focus}".strip())
    loc_enc = urllib.parse.quote(location_input)
    st.caption(
        f"LinkedIn blocks unauthenticated cloud scrapers (429). "
        f"[Open LinkedIn Jobs directly for {location_input}](https://www.linkedin.com/jobs/search/?keywords={q_enc}&location={loc_enc})"
    )

    for job in st.session_state.jobs:
        jid = job["id"]
        with st.container(border=True):
            c1, c2 = st.columns([3.5, 1.5])
            with c1:
                st.markdown(f"### {job['title']}")
                st.caption(f"**{job['company']}** • 📍 {job['location']} • 📅 {job['posted']} • 🌐 {job['source']}")
            with c2:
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
