import io
import json
import os
import re
import shutil
import subprocess
import tempfile
import urllib.parse
import requests
from bs4 import BeautifulSoup
import streamlit as st
from pypdf import PdfReader
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from google import genai
from jobspy import scrape_jobs

st.set_page_config(page_title="AI Job Scout & Application Studio", page_icon="🇨🇦", layout="wide")

MODEL = "gemini-3.5-flash-lite"

# --- Gemini Client ---
api_key = st.secrets.get("GEMINI_API_KEY", "")
if not api_key:
    st.error("Missing GEMINI_API_KEY in Streamlit Secrets. Add it under Manage app → Settings → Secrets.")
    st.stop()

client = genai.Client(api_key=api_key)

# --- Deep-Dive Profile Questions ---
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

# --- Session State Defaults ---
for key, default in [
    ("jobs", []),
    ("industry_links", []),
    ("last_query", ""),
    ("last_industry", ""),
    ("applied_ids", set()),
    ("gap_analysis", {}),       # job_id -> {"matched": [], "gaps": []}
    ("gap_answers", {}),        # job_id -> {skill: user_text}
    ("generated_packets", {}),  # job_id -> {"data": bytes, "filename": str, "mime": str, "preview": str}
    ("profile_answers", {}),
    ("linkedin_text", ""),
    ("resume_text", ""),
    ("cover_text", ""),
    ("custom_gap", None),
    ("custom_gap_answers", {}),
    ("custom_packet", None),
    ("custom_preview", ""),
]:
    if key not in st.session_state:
        st.session_state[key] = default


# --- Helper Functions ---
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
    """Splits a single .docx containing both Resume and Cover Letter into (resume_text, cover_text)."""
    if not uploaded_file:
        return "", ""

    doc = Document(io.BytesIO(uploaded_file.getvalue()))
    resume_parts: list[str] = []
    cover_parts: list[str] = []
    in_cover = False

    for p in doc.paragraphs:
        txt = p.text.strip()
        upper = txt.upper()

        has_page_break = bool(p.paragraph_format.page_break_before) or any(
            br.get(qn("w:type")) == "page" for br in p._p.iter(qn("w:br"))
        )

        if resume_parts and (
            has_page_break
            or upper in {"COVER LETTER", "APPLICATION LETTER"}
            or upper.startswith("COVER LETTER ")
            or upper.startswith("DEAR HIRING")
        ):
            in_cover = True

        if txt:
            if in_cover:
                cover_parts.append(txt)
            else:
                resume_parts.append(txt)

    for table in doc.tables:
        row_lines = [
            " | ".join(c.text.strip() for c in row.cells if c.text.strip())
            for row in table.rows
        ]
        table_txt = "\n".join(line for line in row_lines if line).strip()
        if table_txt:
            if in_cover:
                cover_parts.append(table_txt)
            else:
                resume_parts.append(table_txt)

    resume_txt = "\n".join(resume_parts).strip()
    cover_txt = "\n".join(cover_parts).strip()

    if resume_txt and not cover_txt:
        return resume_txt, ""
    return resume_txt, cover_txt


def sanitize_filename_part(text: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]+', " ", (text or "").strip())
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned[:80] or "Role"


def get_candidate_context() -> str:
    qa_lines = []
    for qid, qtext in DEEP_QUESTIONS:
        ans = (st.session_state.profile_answers.get(qid) or "").strip()
        if ans:
            qa_lines.append(f"Q: {qtext}\nA: {ans}")
    qa_block = "\n\n".join(qa_lines) if qa_lines else "None provided yet."

    return f"""
=== BASE RESUME ===
{st.session_state.resume_text or 'Not uploaded.'}

=== BASE COVER LETTER ===
{st.session_state.cover_text or 'Not uploaded.'}

=== LINKEDIN PROFILE ===
{st.session_state.linkedin_text or 'Not uploaded.'}

=== DEEP-DIVE Q&A BANK ===
{qa_block}
""".strip()


def run_skill_gap_check(job_title: str, company: str, job_desc: str) -> dict:
    context = get_candidate_context()
    prompt = f"""
    Compare this job posting against the candidate's resume, LinkedIn, and Q&A.
    TARGET ROLE: {job_title} at {company}
    JOB DESCRIPTION:
    {job_desc[:5000]}

    CANDIDATE CONTEXT:
    {context[:14000]}

    Return ONLY valid JSON:
    {{
      "matched": ["skill or requirement already clearly proven"],
      "gaps": [
        {{"skill": "Missing or under-evidenced skill", "prompt": "Short question asking where the candidate has used this"}}
      ]
    }}
    Limit gaps to the 3-6 most important missing/unclear keywords or skills.
    """
    resp = client.models.generate_content(model=MODEL, contents=prompt)
    cleaned = (resp.text or "").strip().removeprefix("```json").removesuffix("```").strip()
    return json.loads(cleaned)


def _add_bottom_border(paragraph, color="000000", sz="6"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom)
    pPr.append(pBdr)


def _add_matching_header_docx(doc: Document, name: str, location: str, linkedin: str, email: str, phone: str):
    """Creates a clean serif header table matching your resume's top bar for both pages."""
    tbl = doc.add_table(rows=1, cols=2)
    tbl.autofit = True
    left_cell, right_cell = tbl.rows[0].cells

    p_l = left_cell.paragraphs[0]
    p_l.paragraph_format.space_after = Pt(0)
    r_name = p_l.add_run(name)
    r_name.bold = True
    r_name.font.name = "Times New Roman"
    r_name.font.size = Pt(18)

    p_r = right_cell.paragraphs[0]
    p_r.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_r.paragraph_format.space_after = Pt(0)
    r_loc = p_r.add_run(f"{location}\n{linkedin}")
    r_loc.font.name = "Times New Roman"
    r_loc.font.size = Pt(9.5)

    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(6)
    r_em = p_sub.add_run(f"{email}    |    {phone}")
    r_em.font.name = "Times New Roman"
    r_em.font.size = Pt(9.5)
    _add_bottom_border(p_sub, sz="8")


def build_packet_docx(resume_text: str, cover_letter: str, job_title: str) -> bytes:
    """Page 1: 1-page Resume | Page 2: Cover Letter with identical top header."""
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.45)
        section.bottom_margin = Inches(0.45)
        section.left_margin = Inches(0.55)
        section.right_margin = Inches(0.55)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(9.5)

    name = "Michael Armes, MBA"
    location = "Toronto, ON"
    linkedin = "linkedin.com/in/michael-armes"
    email = "michael.a.armes@gmail.com"
    phone = "416.877.8582"

    # ---- PAGE 1: RESUME ----
    _add_matching_header_docx(doc, name, location, linkedin, email, phone)

    section_headers = {
        "EXPERIENCE", "PROFESSIONAL EXPERIENCE", "EDUCATION",
        "LEADERSHIP EXPERIENCE", "OTHER INFORMATION", "SKILLS", "CERTIFICATIONS",
    }

    for raw in resume_text.splitlines():
        line = re.sub(r"^#+\s*", "", raw.strip()).replace("**", "")
        if not line:
            continue
        if line.lower().startswith("michael armes") or "michael.a.armes@gmail.com" in line.lower():
            continue
        upper = line.upper().rstrip(":")

        if upper in section_headers:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(2)
            r = p.add_run(upper)
            r.bold = True
            r.font.name = "Times New Roman"
            r.font.size = Pt(10)
            _add_bottom_border(p, sz="6")
        elif line.startswith(("- ", "• ", "* ")):
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(1.5)
            p.paragraph_format.line_spacing = 1.05
            r = p.add_run(line[2:].strip())
            r.font.name = "Times New Roman"
            r.font.size = Pt(9.2)
        elif "|" in line and ("202" in line or "201" in line or "Present" in line):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(1)
            r = p.add_run(line)
            r.bold = True
            r.font.name = "Times New Roman"
            r.font.size = Pt(9.5)
        else:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(1.5)
            r = p.add_run(line)
            r.font.name = "Times New Roman"
            r.font.size = Pt(9.3)

    # ---- PAGE 2: COVER LETTER (MATCHING HEADER) ----
    doc.add_page_break()
    _add_matching_header_docx(doc, name, location, linkedin, email, phone)

    for raw in cover_letter.splitlines():
        line = re.sub(r"^#+\s*", "", raw.strip()).replace("**", "")
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(6 if line else 2)
        p.paragraph_format.line_spacing = 1.15
        if line:
            r = p.add_run(line)
            r.font.name = "Times New Roman"
            r.font.size = Pt(10.5)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def try_convert_docx_to_pdf(docx_bytes: bytes) -> tuple[bytes, str, str]:
    """Converts .docx to .pdf via LibreOffice if installed; otherwise returns .docx cleanly."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return docx_bytes, "docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

    with tempfile.TemporaryDirectory() as tmp:
        in_path = os.path.join(tmp, "packet.docx")
        out_path = os.path.join(tmp, "packet.pdf")
        with open(in_path, "wb") as f:
            f.write(docx_bytes)
        try:
            subprocess.run(
                [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, in_path],
                check=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=30,
            )
            if os.path.exists(out_path):
                with open(out_path, "rb") as f:
                    return f.read(), "pdf", "application/pdf"
        except Exception:
            pass
    return docx_bytes, "docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


def generate_application_packet(
    job_title: str,
    company: str,
    job_desc: str,
    extra_skill_proof: dict,
) -> tuple[bytes, str, str, str]:
    context = get_candidate_context()
    proof_lines = "\n".join(
        f"- {skill}: {ans}" for skill, ans in extra_skill_proof.items() if ans and ans.strip()
    ) or "None added."

    prompt = f"""
    You are an executive Canadian career writer and ATS strategist.
    Produce a complete, rewritten 1-page RESUME and 1-page COVER LETTER for Michael Armes.

    TARGET ROLE: {job_title}
    COMPANY: {company}
    JOB DESCRIPTION:
    {job_desc[:5000]}

    CANDIDATE CONFIRMED PROOF FOR MISSING/GAP SKILLS:
    {proof_lines}

    BASE CANDIDATE SOURCES (ONLY TRUE FACTS ALLOWED):
    {context[:15000]}

    STRICT RULES:
    1. NEVER invent employers, degrees, certifications, or fake metrics not in the sources or confirmed proof above.
    2. Heavily tailor and rewrite bullet phrasing, ordering, and keywords to mirror the job posting for ATS alignment.
    3. Keep the EXACT resume section order: EXPERIENCE, EDUCATION, LEADERSHIP EXPERIENCE, OTHER INFORMATION.
    4. Do NOT include any "Tailored Resume", "Tailored Cover Letter", or "Tailored for:" labels.
    5. Put NO extra header name/contact line inside the cover letter body (the app adds the matching top header automatically).
    6. Keep resume concise enough to fit cleanly on 1 page; keep cover letter concise enough to fit cleanly on 1 page.

    Return ONLY valid JSON:
    {{
      "resume": "Tailored 1-page resume text with section headers EXPERIENCE, EDUCATION, LEADERSHIP EXPERIENCE, OTHER INFORMATION.",
      "cover_letter": "Full 1-page cover letter text starting with addressee/salutation and ending with sign-off."
    }}
    """
    resp = client.models.generate_content(model=MODEL, contents=prompt)
    cleaned = (resp.text or "").strip().removeprefix("```json").removesuffix("```").strip()
    data = json.loads(cleaned)

    resume_txt = data.get("resume", "").strip()
    cover_txt = data.get("cover_letter", "").strip()

    docx_bytes = build_packet_docx(resume_txt, cover_txt, job_title)
    out_bytes, ext, mime = try_convert_docx_to_pdf(docx_bytes)
    filename = f"Michael Armes_{sanitize_filename_part(job_title)}.{ext}"
    preview = f"### Page 1 — Resume\n{resume_txt}\n\n---\n\n### Page 2 — Cover Letter\n{cover_txt}"
    return out_bytes, filename, mime, preview


def fetch_text_from_url(url: str) -> str:
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
    resp = requests.get(url, headers=headers, timeout=15)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")
    for tag in soup(["script", "style", "nav", "footer", "header"]):
        tag.decompose()
    return " ".join(soup.get_text(separator="\n").split())[:8000]


# --- Sidebar Controls ---
with st.sidebar:
    st.header("1. Search Filters (Canada)")
    target_title = st.text_input("Target Job Title", placeholder="e.g., Strategy & Operations, Program Manager")
    industry = st.text_input("Industry (optional — blank = all)", placeholder="e.g., Banking, Healthcare, Tech, Startups")

    location_options = [
        "Canada", "Toronto, ON", "Markham, ON", "Vancouver, BC",
        "Montreal, QC", "Calgary, AB", "Ottawa, ON", "Edmonton, AB",
        "Waterloo, ON", "Custom...",
    ]
    loc_choice = st.selectbox("Location in Canada", options=location_options, index=0)
    location_input = st.text_input("Enter City / Province", value="Toronto, ON") if loc_choice == "Custom..." else loc_choice

    remote_mode = st.selectbox("Workplace Type", options=["Any", "Remote only", "On-site / Hybrid only"], index=0)
    salary_range = st.text_input("Target Salary (soft preference)", placeholder="e.g., 130000-150000")

    col_lim, col_date = st.columns(2)
    with col_lim:
        max_results = st.selectbox("Jobs to show", options=[5, 10, 15, 20, 25, 50], index=1)
    with col_date:
        date_filter = st.selectbox("Posted Date", options=["Anytime", "Last 24 hours", "Last week", "Last month"], index=2)

    extra_notes = st.text_area("Extra Preferences", placeholder="Startups, fintech, specific tools...", height=70)
    HOURS_MAP = {"Last 24 hours": 24, "Last week": 168, "Last month": 720, "Anytime": None}
    hours_old = HOURS_MAP[date_filter]

    find_btn = st.button("Find My Jobs", type="primary", use_container_width=True)

    st.divider()
    st.header("2. Combined Base Document (.docx)")
    combined_doc = st.file_uploader(
        "Upload Resume + Cover Letter (one .docx)",
        type=["docx"],
        key="combined_docx_upload",
    )
    if combined_doc:
        res_txt, cov_txt = extract_combined_docx(combined_doc)
        st.session_state.resume_text = res_txt
        st.session_state.cover_text = cov_txt
        st.caption(f"Resume: {len(res_txt)} chars  •  Cover Letter: {len(cov_txt)} chars")
        if not cov_txt:
            st.info(
                "No page break or 'Cover Letter' heading was detected—stored the full file in Resume context. "
                "Add a page break in Word between them for cleaner splitting."
            )

# --- Main App Tabs ---
st.title("AI Job Scout & Application Studio")
tab_scout, tab_profile, tab_custom, tab_qa = st.tabs([
    "🔍 Job Scout & Skill-Gap Build",
    "🧠 Profile, LinkedIn & Deep-Dive Q&A",
    "🔗 Paste Job Link / Text",
    "💬 Application Question Answerer",
])

# =========================================================
# TAB 1: JOB SCOUT
# =========================================================
with tab_scout:
    st.caption(
        "Scouts live Canadian listings across **LinkedIn & Indeed** (tighter title matching) "
        "+ dynamically finds direct career portals for your industry."
    )

    if find_btn:
        if not target_title.strip():
            st.warning("Please enter a Target Job Title in the sidebar.")
        else:
            clean_title = target_title.strip()
            clean_industry = (industry or "").strip()

            with st.spinner(f"Scouting up to {max_results} jobs in {location_input} ({date_filter})..."):
                employers = []
                if clean_industry:
                    plan_prompt = f"""
                    You are a Canadian career strategist.
                    Given: Role: {clean_title} | Industry: {clean_industry} | Notes: {extra_notes}
                    Return ONLY valid JSON:
                    {{
                      "employers": [{{"name": "Company Name", "careers_domain": "careers.company.com"}}]
                    }}
                    Pick 6 to 8 major Canadian employers or remote-friendly employers hiring Canadians in {clean_industry}.
                    """
                    try:
                        plan_resp = client.models.generate_content(model=MODEL, contents=plan_prompt)
                        plan_txt = (plan_resp.text or "").strip().removeprefix("```json").removesuffix("```").strip()
                        employers = json.loads(plan_txt).get("employers", [])[:8]
                    except Exception:
                        pass

                st.session_state.industry_links = employers
                st.session_state.last_query = clean_title
                st.session_state.last_industry = clean_industry

                search_q = f"{clean_title} {clean_industry}".strip() if clean_industry else clean_title
                scrape_kwargs = {
                    "site_name": ["linkedin", "indeed"],
                    "search_term": search_q,
                    "location": location_input,
                    "results_wanted": max_results,
                    "country_indeed": "Canada",
                    "linkedin_fetch_description": False,
                }
                if remote_mode == "Remote only":
                    scrape_kwargs["is_remote"] = True
                if hours_old is not None:
                    scrape_kwargs["hours_old"] = hours_old

                try:
                    df = scrape_jobs(**scrape_kwargs)
                except Exception as e:
                    st.warning(f"Live board hiccup ({e}). Try again in a minute or use the direct links below.")
                    df = None

                if df is None or df.empty:
                    st.warning("No live results came back for those filters. Try 'Anytime', 'Canada', or a shorter title.")
                    st.session_state.jobs = []
                    st.rerun()

                compact_jobs = []
                for idx, row in df.iterrows():
                    is_row_remote = bool(row.get("is_remote")) if str(row.get("is_remote", "")).lower() not in ("nan", "none", "") else False
                    if remote_mode == "On-site / Hybrid only" and is_row_remote:
                        continue

                    min_a = row.get("min_amount")
                    max_a = row.get("max_amount")
                    sal = f"${float(min_a):,.0f} - ${float(max_a):,.0f}" if (min_a and max_a and str(min_a) != "nan" and str(max_a) != "nan") else "Not listed"
                    raw_date = str(row.get("date_posted", "")).strip()
                    posted_str = raw_date[:10] if raw_date and raw_date.lower() not in ("nan", "none", "nat") else "Date not listed"

                    compact_jobs.append({
                        "id": str(idx),
                        "title": str(row.get("title", "")),
                        "company": str(row.get("company", "")),
                        "location": str(row.get("location", location_input)),
                        "is_remote": is_row_remote,
                        "posted": posted_str,
                        "salary": sal,
                        "source": str(row.get("site", "")).replace("_", " ").title(),
                        "url": str(row.get("job_url", "")),
                        "description": str(row.get("description", ""))[:1500],
                    })

                st.session_state.jobs = compact_jobs[:max_results]

                rank_prompt = f"""
                You are a strict Canadian recruiter. Rank up to {max_results} best matching jobs for:
                - Target Role: {clean_title}
                - Industry: {clean_industry or 'ANY'}
                - Desired Salary: {salary_range or 'Any'} (DO NOT drop jobs just because salary is "Not listed")
                - Notes: {extra_notes}

                STRICT RULES:
                - Prioritize exact job-title and core-function overlap first.
                - Reject completely unrelated roles.
                - Return ONLY a valid JSON array of up to {max_results} objects with keys: "id", "match_reason" (1 short sentence).

                Jobs:
                {json.dumps([{"id": j["id"], "title": j["title"], "company": j["company"], "posted": j["posted"], "source": j["source"], "salary": j["salary"], "desc": j["description"][:500]} for j in compact_jobs])}
                """
                try:
                    ai_resp = client.models.generate_content(model=MODEL, contents=rank_prompt)
                    cleaned = (ai_resp.text or "").strip().removeprefix("```json").removesuffix("```").strip()
                    ranked = json.loads(cleaned)
                    by_id = {j["id"]: j for j in compact_jobs}
                    merged = []
                    for item in ranked[:max_results]:
                        base = by_id.get(str(item.get("id")))
                        if base:
                            base = dict(base)
                            base["match_reason"] = item.get("match_reason", "")
                            merged.append(base)
                    if merged:
                        st.session_state.jobs = merged
                except Exception as e:
                    st.warning(f"Showing {len(st.session_state.jobs)} matches without AI ranking ({e}).")

                st.rerun()

    if st.session_state.jobs:
        st.subheader(f"Showing {len(st.session_state.jobs)} Matching Jobs")
        for job in st.session_state.jobs:
            jid = job["id"]
            is_applied = jid in st.session_state.applied_ids
            remote_badge = "🏠 Remote" if job.get("is_remote") else "🏢 On-site/Hybrid"

            with st.container(border=True):
                c1, c2 = st.columns([3.5, 1.5])
                with c1:
                    title_label = f"~~{job['title']}~~ (Applied)" if is_applied else job["title"]
                    st.markdown(f"### {title_label}")
                    st.caption(
                        f"**{job['company']}**  •  📍 {job['location']} ({remote_badge})  •  "
                        f"📅 Posted: **{job['posted']}**  •  💰 {job['salary']}  •  🌐 {job['source']}"
                    )
                    if job.get("match_reason"):
                        st.write(job["match_reason"])

                with c2:
                    st.link_button("Open Job Posting", job["url"], use_container_width=True)

                    if st.button("1) Check Skill Gaps", key=f"gap_{jid}", use_container_width=True):
                        with st.spinner("Scanning posting for skill gaps..."):
                            try:
                                st.session_state.gap_analysis[jid] = run_skill_gap_check(
                                    job["title"], job["company"], job["description"]
                                )
                            except Exception as e:
                                st.error(f"Gap check error: {e}")

                    btn_label = "Undo Applied" if is_applied else "Mark Applied"
                    if st.button(btn_label, key=f"apply_{jid}", use_container_width=True):
                        if is_applied:
                            st.session_state.applied_ids.remove(jid)
                        else:
                            st.session_state.applied_ids.add(jid)
                        st.rerun()

                if jid in st.session_state.gap_analysis:
                    ga = st.session_state.gap_analysis[jid]
                    with st.expander("Skill-Gap Check (Fill in any real proof before generating)", expanded=True):
                        if ga.get("matched"):
                            st.success("**Already matched:** " + ", ".join(ga["matched"]))
                        answers = st.session_state.gap_answers.setdefault(jid, {})
                        for i, g in enumerate(ga.get("gaps", [])):
                            skill = g.get("skill", f"Skill {i+1}")
                            prompt_lbl = g.get("prompt", f"Where have you used {skill}?")
                            answers[skill] = st.text_input(
                                f"Gap: **{skill}** — {prompt_lbl}",
                                value=answers.get(skill, ""),
                                key=f"ans_{jid}_{i}",
                            )
                        if st.button("2) Generate Resume + Cover Letter", key=f"gen_{jid}", type="primary"):
                            with st.spinner(f"Building packet for {job['company']}..."):
                                try:
                                    out_bytes, fname, mime, preview = generate_application_packet(
                                        job["title"], job["company"], job["description"], answers
                                    )
                                    st.session_state.generated_packets[jid] = {
                                        "data": out_bytes, "filename": fname, "mime": mime, "preview": preview
                                    }
                                except Exception as e:
                                    st.error(f"Generation error: {e}")

                if jid in st.session_state.generated_packets:
                    pkt = st.session_state.generated_packets[jid]
                    st.download_button(
                        label=f"⬇️ Download {pkt['filename']}",
                        data=pkt["data"],
                        file_name=pkt["filename"],
                        mime=pkt["mime"],
                        key=f"dl_{jid}",
                    )
                    if pkt["filename"].endswith(".docx"):
                        st.caption("LibreOffice isn't installed on this cloud host, so you got the formatted `.docx` (open in Word/Google Docs → Save as PDF).")
                    with st.expander("Preview generated Resume (Page 1) & Cover Letter (Page 2)"):
                        st.markdown(pkt["preview"])

    q_display = st.session_state.last_query or target_title.strip() or "Strategy Operations"
    q_enc = urllib.parse.quote(q_display)
    loc_enc = urllib.parse.quote(location_input)
    ind_label = st.session_state.last_industry or "All Industries"

    with st.expander(f"🎯 Direct Career Portals ({ind_label}) & Canadian Boards", expanded=bool(st.session_state.industry_links)):
        if st.session_state.industry_links:
            for emp in st.session_state.industry_links:
                name = emp.get("name", "Employer")
                dom = emp.get("careers_domain", "")
                g_query = urllib.parse.quote(f'site:{dom} "{q_display}" careers OR jobs')
                st.markdown(f"* [{name} — Live {q_display} Roles](https://www.google.com/search?q={g_query})")
        st.markdown(
            f"* [LinkedIn Jobs ({location_input})](https://www.linkedin.com/jobs/search/?keywords={q_enc}&location={loc_enc})\n"
            f"* [Canada Job Bank](https://www.jobbank.gc.ca/jobsearch/jobsearch?searchstring={q_enc})\n"
            f"* [Workopolis](https://www.workopolis.com/jobsearch/find-jobs?ak={q_enc}&l={loc_enc})\n"
            f"* [ZipRecruiter Canada](https://www.ziprecruiter.ca/jobs-search?search={q_enc}&location={loc_enc})\n"
            f"* [Wellfound (Startups & Remote)](https://wellfound.com/jobs?q={q_enc})"
        )

# =========================================================
# TAB 2: PROFILE, LINKEDIN & DEEP-DIVE Q&A
# =========================================================
with tab_profile:
    st.subheader("Connect Your LinkedIn Profile (Safe & Free)")
    st.caption("On LinkedIn, open your profile → **More** → **Save to PDF**, then upload it below (or paste your profile text).")
    li_file = st.file_uploader("Upload LinkedIn Profile PDF or TXT", type=["pdf", "txt"], key="li_upload")
    if li_file:
        st.session_state.linkedin_text = extract_file_text(li_file)
        st.success(f"LinkedIn profile loaded ({len(st.session_state.linkedin_text)} characters).")

    li_paste = st.text_area("Or paste your LinkedIn About / Experience text here:", value=st.session_state.linkedin_text if not li_file else "", height=140)
    if li_paste.strip() and not li_file:
        st.session_state.linkedin_text = li_paste.strip()

    st.divider()
    st.subheader("Deep-Dive Personal Q&A Bank (12 Questions)")
    for qid, qtext in DEEP_QUESTIONS:
        st.session_state.profile_answers[qid] = st.text_area(
            label=qtext, value=st.session_state.profile_answers.get(qid, ""), key=f"qa_{qid}", height=80
        )

# =========================================================
# TAB 3: CUSTOM JOB LINK OR RAW TEXT (WITH SKILL-GAP CHECK)
# =========================================================
with tab_custom:
    st.subheader("Generate an Application from Any Job Link or Raw Text")
    c_title = st.text_input("Job Title", key="custom_title", placeholder="e.g., Senior Manager, Business Transformation")
    c_company = st.text_input("Company Name", key="custom_company", placeholder="e.g., BMO")
    c_url = st.text_input("Job Posting URL (optional)", key="custom_url", placeholder="https://...")
    c_raw = st.text_area("Or Paste Raw Job Description Text", key="custom_raw", height=220)

    if st.button("1) Check Skill Gaps", key="custom_gap_btn"):
        job_text = c_raw.strip()
        if not job_text and c_url.strip():
            try:
                job_text = fetch_text_from_url(c_url.strip())
            except Exception as e:
                st.error(f"Could not read link ({e}). Paste the raw job description instead.")
                st.stop()
        if not job_text:
            st.warning("Paste a job URL or description first.")
        else:
            with st.spinner("Scanning posting for skill gaps..."):
                try:
                    st.session_state.custom_gap = run_skill_gap_check(
                        c_title.strip() or "Target Role", c_company.strip() or "Target Company", job_text
                    )
                except Exception as e:
                    st.error(f"Gap check error: {e}")

    if st.session_state.custom_gap:
        ga = st.session_state.custom_gap
        if ga.get("matched"):
            st.success("**Already matched:** " + ", ".join(ga["matched"]))
        for i, g in enumerate(ga.get("gaps", [])):
            sk = g.get("skill", f"Skill {i+1}")
            st.session_state.custom_gap_answers[sk] = st.text_input(
                f"Gap: **{sk}** — {g.get('prompt', '')}",
                value=st.session_state.custom_gap_answers.get(sk, ""),
                key=f"c_gap_{i}",
            )

    if st.button("2) Generate Resume + Cover Letter", key="custom_gen_btn", type="primary"):
        job_text = c_raw.strip()
        if not job_text and c_url.strip():
            try:
                job_text = fetch_text_from_url(c_url.strip())
            except Exception as e:
                st.error(f"Could not read link ({e}). Paste raw text instead.")
                st.stop()
        if not job_text:
            st.warning("Paste a job URL or description first.")
        else:
            with st.spinner("Generating packet..."):
                try:
                    out_bytes, fname, mime, preview = generate_application_packet(
                        c_title.strip() or "Target Role",
                        c_company.strip() or "Target Company",
                        job_text,
                        st.session_state.custom_gap_answers,
                    )
                    st.session_state.custom_packet = (out_bytes, fname, mime)
                    st.session_state.custom_preview = preview
                except Exception as e:
                    st.error(f"Generation error: {e}")

    if st.session_state.custom_packet:
        out_bytes, fname, mime = st.session_state.custom_packet
        st.download_button(label=f"⬇️ Download {fname}", data=out_bytes, file_name=fname, mime=mime)
        with st.expander("Preview generated Resume (Page 1) & Cover Letter (Page 2)", expanded=True):
            st.markdown(st.session_state.custom_preview)

# =========================================================
# TAB 4: APPLICATION QUESTION ANSWERER
# =========================================================
with tab_qa:
    st.subheader("Employer Application Question Answerer")
    app_q = st.text_area("Employer's Application Question", height=110)
    app_role_ctx = st.text_input("Target Role / Company (optional)", placeholder="e.g., Senior Manager at BMO")
    word_limit = st.selectbox("Desired Length", ["Short (50-100 words)", "Medium (120-200 words)", "Detailed (200-300 words)"], index=1)

    if st.button("Draft Answer", key="draft_ans_btn", type="primary"):
        if not app_q.strip():
            st.warning("Paste a question first.")
        else:
            context = get_candidate_context()
            ans_prompt = f"""
            You are an honest, sharp career coach helping a candidate answer a job application question.
            TARGET ROLE / COMPANY: {app_role_ctx or 'Not specified'}
            QUESTION: {app_q}
            DESIRED LENGTH: {word_limit}
            CANDIDATE CONTEXT:
            {context[:15000]}

            STRICT HONESTY RULE:
            - If there are enough real facts/examples in the context, write the answer in first-person voice under "### Draft Answer" (no fabricated credentials or metrics).
            - If NOT, do NOT fabricate anything; start with "### Not Enough Info Yet" and list the exact facts/examples needed.
            """
            with st.spinner("Checking your profile & drafting..."):
                try:
                    resp = client.models.generate_content(model=MODEL, contents=ans_prompt)
                    st.markdown(resp.text or "No response returned.")
                except Exception as e:
                    st.error(f"Error: {e}")
