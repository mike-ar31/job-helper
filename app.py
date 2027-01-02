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


def extract_file_text(uploaded_file) -> str:
    if not uploaded_file:
        return ""
    try:
        name = uploaded_file.name.lower()
        data = uploaded_file.getvalue()
        if name.endswith(".docx"):
            doc = Document(io.BytesIO(data))
            parts = [p.text for p in doc.paragraphs if p.text.strip()]
            for table in doc.tables:
                for row in table.rows:
                    parts.append(" | ".join(c.text.strip() for c in row.cells if c.text.strip()))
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

    for p in doc.paragraphs:
        txt = p.text.strip()
        upper = txt.upper()
        has_break = bool(p.paragraph_format.page_break_before) or any(
            br.get(qn("w:type")) == "page" for br in p._p.iter(qn("w:br"))
        )
        if resume_parts and (
            has_break
            or upper in {"COVER LETTER", "APPLICATION LETTER"}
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
    qa_block = "\n\n".join(qa_lines) if qa_lines else "None provided yet."
    return (
        f"=== BASE RESUME ===\n{st.session_state.resume_text or 'Not uploaded.'}\n\n"
        f"=== BASE COVER LETTER ===\n{st.session_state.cover_text or 'Not uploaded.'}\n\n"
        f"=== LINKEDIN PROFILE ===\n{st.session_state.linkedin_text or 'Not uploaded.'}\n\n"
        f"=== DEEP-DIVE Q&A BANK ===\n{qa_block}"
    )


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
    name = html.escape(hdr.get("name") or "Candidate")
    loc = html.escape(hdr.get("location") or "")
    li = html.escape(hdr.get("linkedin") or "")
    email = html.escape(hdr.get("email") or "")
    phone = html.escape(hdr.get("phone") or "")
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

    exp_blocks = []
    for item in data.get("experience", []):
        bullets = "".join(f"<li>{html.escape(b)}</li>" for b in item.get("bullets", []) if b.strip())
        exp_blocks.append(f"""
        <div class="entry">
          <div class="row-1">
            <span class="bold">{html.escape(item.get('company', ''))}</span>
            <span class="bold right">{html.escape(item.get('location', ''))}</span>
          </div>
          <div class="row-2">
            <span class="italic">{html.escape(item.get('role', ''))}</span>
            <span class="italic right">{html.escape(item.get('dates', ''))}</span>
          </div>
          <ul>{bullets}</ul>
        </div>
        """)

    edu_blocks = []
    for item in data.get("education", []):
        details = "".join(f"<li>{html.escape(d)}</li>" for d in item.get("details", []) if d.strip())
        ul = f"<ul>{details}</ul>" if details else ""
        edu_blocks.append(f"""
        <div class="entry">
          <div class="row-1">
            <span class="bold">{html.escape(item.get('school', ''))}</span>
            <span class="bold right">{html.escape(item.get('location', ''))}</span>
          </div>
          <div class="row-2">
            <span class="italic">{html.escape(item.get('degree', ''))}</span>
            <span class="italic right">{html.escape(item.get('dates', ''))}</span>
          </div>
          {ul}
        </div>
        """)

    lead_blocks = []
    for item in data.get("leadership", []):
        bullets = "".join(f"<li>{html.escape(b)}</li>" for b in item.get("bullets", []) if b.strip())
        lead_blocks.append(f"""
        <div class="entry">
          <div class="row-1">
            <span class="bold">{html.escape(item.get('org', ''))}</span>
            <span class="bold right">{html.escape(item.get('location', ''))}</span>
          </div>
          <div class="row-2">
            <span class="italic">{html.escape(item.get('role', ''))}</span>
            <span class="italic right">{html.escape(item.get('dates', ''))}</span>
          </div>
          <ul>{bullets}</ul>
        </div>
        """)

    other_rows = "".join(
        f'<div class="other-row"><span class="other-k">{html.escape(k)}:</span> {html.escape(v)}</div>'
        for k, v in (data.get("other_info") or {}).items()
        if str(v).strip()
    )

    cl_paras = "".join(
        f"<p>{html.escape(p.strip()).replace(chr(10), '<br>')}</p>"
        for p in data.get("cover_letter_paragraphs", [])
        if p.strip()
    )

    # Tune spacing slightly for 1-page vs 2-page resume
    if resume_pages == 1:
        body_fs, line_h, entry_mb, sec_mt = "8.8pt", "1.20", "3.5pt", "6.5pt"
    else:
        body_fs, line_h, entry_mb, sec_mt = "9.8pt", "1.30", "6.5pt", "10pt"

    html_doc = f"""<!DOCTYPE html>
    <html>
    <head>
      <meta charset="utf-8">
      <style>
        @page {{ size: letter; margin: 0.42in 0.5in; }}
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
        .hdr-sub {{
          display: flex;
          justify-content: space-between;
          font-size: 8.6pt;
          padding-top: 2pt;
        }}
        h2 {{
          font-size: 9.4pt;
          font-weight: bold;
          text-transform: uppercase;
          text-decoration: underline;
          margin: {sec_mt} 0 3pt 0;
          letter-spacing: 0.3pt;
          break-after: avoid;
        }}
        .entry {{ margin-bottom: {entry_mb}; break-inside: avoid; }}
        .row-1, .row-2 {{ display: flex; justify-content: space-between; gap: 12pt; }}
        .bold {{ font-weight: bold; }}
        .italic {{ font-style: italic; }}
        .right {{ white-space: nowrap; text-align: right; }}
        ul {{ margin: 1.5pt 0 0 0; padding-left: 15pt; }}
        li {{ margin-bottom: 1.5pt; orphans: 2; widows: 2; }}
        .other-row {{ font-size: 8.7pt; margin-bottom: 1.5pt; }}
        .other-k {{ font-style: italic; font-weight: bold; }}
        .cover-page {{ page-break-before: always; font-size: 10.2pt; line-height: 1.42; }}
        .cover-page p {{ margin: 0 0 9pt 0; orphans: 2; widows: 2; }}
      </style>
    </head>
    <body>
      <section class="resume-page">
        {hdr}
        <h2>EXPERIENCE</h2>
        {''.join(exp_blocks)}
        <h2>EDUCATION</h2>
        {''.join(edu_blocks)}
        <h2>LEADERSHIP EXPERIENCE</h2>
        {''.join(lead_blocks)}
        <h2>OTHER INFORMATION</h2>
        {other_rows}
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
) -> tuple[bytes, str, str]:
    proof_lines = "\n".join(
        f"- {k}: {v}" for k, v in extra_skill_proof.items() if v and v.strip()
    ) or "None added."

    prompt = f"""
    You are an executive Canadian career writer and ATS strategist.
    Using ONLY truthful facts from the candidate sources and confirmed skill-gap proof below,
    produce a tailored {resume_pages}-page RESUME and 1-page COVER LETTER for:
    - Role: {job_title} at {company}
    - Job Description: {job_desc[:5000]}
    - Confirmed Gap Proof: {proof_lines}
    - Candidate Sources: {get_candidate_context()[:15000]}

    STRICT RULES:
    1. Extract the candidate's real header (name, location, linkedin, email, phone) from the uploaded resume/LinkedIn.
    2. NEVER fabricate employers, degrees, certifications, or metrics.
    3. Rework bullets and keywords for strong ATS alignment with {job_title}.
    4. Avoid single-word trailing lines: write bullets and cover-letter paragraphs with balanced length so lines finish near the right margin.
    5. Do NOT include "Tailored Resume", "Tailored Cover Letter", or "Tailored for:" labels.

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
    candidate_name = (data.get("header") or {}).get("name") or "Candidate"
    clean_name = re.sub(r",\s*MBA$", "", candidate_name).strip() or "Candidate"
    filename = f"{sanitize_filename_part(clean_name)}_{sanitize_filename_part(job_title)}.pdf"
    preview = json.dumps(data, indent=2)[:4000]
    return pdf_bytes, filename, preview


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
    target_title = st.text_input("Target Job Title", placeholder="e.g., Strategy & Operations")
    industry = st.text_input("Industry (optional)", placeholder="e.g., Banking, Tech, Healthcare")

    location_options = [
        "Canada", "Markham, ON", "Toronto, ON", "Vancouver, BC",
        "Montreal, QC", "Calgary, AB", "Ottawa, ON", "Custom...",
    ]
    loc_choice = st.selectbox("Location", location_options, index=0)
    location_input = st.text_input("Custom Location", value="Markham, ON") if loc_choice == "Custom..." else loc_choice

    remote_mode = st.selectbox("Workplace Type", ["Any", "Remote only", "On-site / Hybrid only"], index=0)
    salary_range = st.text_input("Target Salary (soft)", placeholder="e.g., 130000-150000")

    c1, c2 = st.columns(2)
    with c1:
        max_results = st.selectbox("Jobs", [5, 10, 15, 20, 25, 50], index=1)
    with c2:
        date_filter = st.selectbox("Posted", ["Anytime", "Last 24 hours", "Last week", "Last month"], index=2)

    resume_pages = st.radio("Resume Length in PDF", [1, 2], format_func=lambda x: f"{x}-page resume + cover letter", index=0)
    extra_notes = st.text_area("Extra Preferences", height=65)
    HOURS_MAP = {"Last 24 hours": 24, "Last week": 168, "Last month": 720, "Anytime": None}
    hours_old = HOURS_MAP[date_filter]
    find_btn = st.button("Find My Jobs", type="primary", use_container_width=True)

    st.divider()
    st.header("2. Base Documents")
    combined_doc = st.file_uploader("Combined Resume + Cover Letter (.docx)", type=["docx"])
    if combined_doc:
        r_txt, c_txt = extract_combined_docx(combined_doc)
        st.session_state.resume_text = r_txt
        st.session_state.cover_text = c_txt
        st.caption(f"Resume: {len(r_txt)} chars • Cover: {len(c_txt)} chars")

# --- Tabs ---
st.title("AI Job Scout & Application Studio")
tab_scout, tab_profile, tab_custom, tab_qa = st.tabs([
    "🔍 Job Scout & PDF Builder",
    "🧠 Profile, LinkedIn & Q&A",
    "🔗 Custom Job Link / Text",
    "💬 Application Q&A",
])

with tab_scout:
    if find_btn and target_title.strip():
        clean_title = target_title.strip()
        clean_industry = (industry or "").strip()
        search_q = f"{clean_title} {clean_industry}".strip() if clean_industry else clean_title
        base_kwargs = {
            "search_term": search_q,
            "location": location_input,
            "results_wanted": max_results,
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
                df = scrape_jobs(site_name=["linkedin", "indeed"], **base_kwargs)
            except Exception:
                df = None
            if df is None or df.empty:
                try:
                    df = scrape_jobs(site_name=["indeed"], **base_kwargs)
                    if df is not None and not df.empty:
                        st.info("LinkedIn rate-limited this request; showing Indeed results.")
                except Exception as e:
                    st.warning(f"Board hiccup: {e}")
                    df = None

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
            st.session_state.jobs = jobs[:max_results]
            st.rerun()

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
                            pdf_bytes, fname, _ = generate_application_packet(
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
            pdf_bytes, fname, _ = generate_application_packet(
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
