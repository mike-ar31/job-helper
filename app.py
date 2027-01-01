import io
import json
import re
import urllib.parse
import requests
from bs4 import BeautifulSoup
import streamlit as st
from pypdf import PdfReader
from fpdf import FPDF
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
    ("generated_pdfs", {}),       # job_id -> {"bytes": ..., "filename": ..., "preview": ...}
    ("profile_answers", {}),      # q_id -> text
    ("linkedin_text", ""),
    ("resume_text", ""),
    ("cover_text", ""),
    ("custom_job_pdf", None),
    ("custom_job_preview", ""),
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
        if name.endswith(".pdf"):
            reader = PdfReader(io.BytesIO(data))
            return "\n".join(page.extract_text() or "" for page in reader.pages).strip()
        return data.decode("utf-8", errors="ignore").strip()
    except Exception as e:
        st.warning(f"Could not read {uploaded_file.name}: {e}")
        return ""


def clean_pdf_text(text: str) -> str:
    """Normalize punctuation for FPDF core Latin-1 fonts."""
    replacements = {
        "\u2018": "'", "\u2019": "'", "\u201c": '"', "\u201d": '"',
        "\u2013": "-", "\u2014": "-", "\u2022": "-", "\u2026": "...",
        "\u00a0": " ", "\u00b7": "|",
    }
    for k, v in replacements.items():
        text = text.replace(k, v)
    return text.encode("latin-1", "replace").decode("latin-1")


def sanitize_filename_part(text: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]+', " ", (text or "").strip())
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned[:80] or "Role"


def _render_cover_letter_page(pdf: FPDF, body: str) -> None:
    pdf.add_page()
    pdf.set_margins(18, 16, 18)
    pdf.set_auto_page_break(auto=True, margin=16)
    w = pdf.epw

    pdf.set_font("Helvetica", size=10.2)
    for line in body.splitlines():
        s = clean_pdf_text(line.strip())
        pdf.set_x(pdf.l_margin)
        if not s:
            pdf.ln(3.5)
            continue
        # Strip any accidental markdown headers/bold markers
        s = re.sub(r"^#+\s*", "", s).replace("**", "")
        pdf.multi_cell(w, 5.2, s)


def _render_resume_page(pdf: FPDF, resume_text: str) -> None:
    """Renders a clean, single-page executive resume matching Michael Armes Resume.pdf."""
    pdf.add_page()
    pdf.set_margins(13, 11, 13)
    pdf.set_auto_page_break(auto=False)
    w = pdf.epw

    lines = [ln.strip() for ln in resume_text.splitlines()]
    non_empty = [ln for ln in lines if ln]

    # Header block (Name + Contact)
    name_line = clean_pdf_text(re.sub(r"^#+\s*", "", non_empty[0]).replace("**", "")) if non_empty else "Michael Armes, MBA"
    contact_line = ""
    start_idx = 1
    if len(non_empty) > 1 and ("@" in non_empty[1] or "linkedin" in non_empty[1].lower() or "|" in non_empty[1]):
        contact_line = clean_pdf_text(non_empty[1].replace("**", ""))
        start_idx = 2

    pdf.set_xy(pdf.l_margin, 11)
    pdf.set_font("Helvetica", "B", 15)
    pdf.set_text_color(20, 35, 60)
    pdf.cell(w, 6.5, name_line, ln=1, align="C")

    if contact_line:
        pdf.set_font("Helvetica", size=8.5)
        pdf.set_text_color(70, 80, 95)
        pdf.cell(w, 4.5, contact_line, ln=1, align="C")

    pdf.set_text_color(20, 20, 20)
    pdf.ln(1.5)

    section_headers = {
        "EXPERIENCE", "PROFESSIONAL EXPERIENCE", "EDUCATION",
        "LEADERSHIP EXPERIENCE", "OTHER INFORMATION", "SKILLS", "CERTIFICATIONS",
    }

    for raw in non_empty[start_idx:]:
        if pdf.get_y() > 266:
            break
        txt = clean_pdf_text(re.sub(r"^#+\s*", "", raw).replace("**", ""))
        upper = txt.upper().rstrip(":")

        pdf.set_x(pdf.l_margin)
        if upper in section_headers:
            pdf.ln(2.2)
            pdf.set_font("Helvetica", "B", 9.5)
            pdf.set_text_color(20, 35, 60)
            pdf.cell(w, 4.5, upper, ln=1)
            y = pdf.get_y()
            pdf.set_draw_color(20, 35, 60)
            pdf.line(pdf.l_margin, y, pdf.l_margin + w, y)
            pdf.ln(1.2)
            pdf.set_text_color(20, 20, 20)
        elif "|" in txt and ("202" in txt or "201" in txt or "Present" in txt):
            # Role / company subheader line
            pdf.set_font("Helvetica", "B", 8.8)
            pdf.multi_cell(w, 3.8, txt)
        elif txt.startswith(("- ", "* ")):
            bullet = "- " + txt[2:].strip()
            pdf.set_font("Helvetica", size=8.1)
            pdf.multi_cell(w, 3.55, bullet)
        else:
            pdf.set_font("Helvetica", size=8.2)
            pdf.multi_cell(w, 3.65, txt)


def _render_notes_page(pdf: FPDF, job_title: str, company: str, notes: str) -> None:
    pdf.add_page()
    pdf.set_margins(18, 16, 18)
    pdf.set_auto_page_break(auto=True, margin=16)
    w = pdf.epw

    pdf.set_font("Helvetica", "B", 12)
    pdf.multi_cell(w, 7, clean_pdf_text(f"Internal Application Notes - {company} ({job_title})"))
    pdf.ln(2)
    pdf.set_font("Helvetica", size=9.5)
    for line in notes.splitlines():
        s = clean_pdf_text(line.strip())
        pdf.set_x(pdf.l_margin)
        if not s:
            pdf.ln(2.5)
            continue
        pdf.multi_cell(w, 4.8, re.sub(r"^#+\s*", "", s).replace("**", ""))


def build_application_pdf(
    job_title: str,
    company: str,
    cover_letter: str,
    resume_text: str,
    notes_text: str = "",
    include_notes: bool = False,
) -> bytes:
    pdf = FPDF(format="letter")
    if cover_letter.strip():
        _render_cover_letter_page(pdf, cover_letter)
    if resume_text.strip():
        _render_resume_page(pdf, resume_text)
    if include_notes and notes_text.strip():
        _render_notes_page(pdf, job_title, company, notes_text)
    return bytes(pdf.output())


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


def generate_tailored_application(
    job_title: str,
    company: str,
    job_desc: str,
    job_url: str = "",
    include_notes: bool = False,
) -> tuple[bytes, str, str]:
    context = get_candidate_context()
    prompt = f"""
    You are an executive Canadian career writer.
    Create a tailored cover letter and 1-page resume for Michael Armes for this role.

    TARGET ROLE: {job_title}
    COMPANY: {company}
    JOB URL: {job_url}
    JOB DESCRIPTION:
    {job_desc[:5000]}

    SOURCE MATERIAL (ONLY TRUE FACTS ALLOWED):
    {context[:15000]}

    STRICT RULES:
    1. NEVER invent certifications, awards, client counts, dollar metrics, or employers not explicitly present in the source material above.
    2. Use LinkedIn + Resume + Deep-Dive Q&A to decide which experiences and bullets are MOST relevant to {job_title} and order/emphasize them accordingly.
    3. Do NOT include any "Tailored Cover Letter", "Tailored Resume", or "Tailored for:" banners or labels.
    4. Keep the cover letter to ~1 page (concise letter format matching the candidate's base cover letter style).
    5. Keep the resume tightly structured to fit 1 page with sections: Header (Name + contact line), EXPERIENCE, EDUCATION, LEADERSHIP EXPERIENCE, OTHER INFORMATION.

    Return ONLY valid JSON:
    {{
      "cover_letter": "Full letter text starting with date/addressee or salutation and ending with sign-off.",
      "resume": "Full 1-page resume text starting with 'Michael Armes, MBA' and contact info.",
      "notes": "Brief internal interview prep & any gaps vs. job description."
    }}
    """
    resp = client.models.generate_content(model=MODEL, contents=prompt)
    cleaned = (resp.text or "").strip().removeprefix("```json").removesuffix("```").strip()
    data = json.loads(cleaned)

    cover = data.get("cover_letter", "").strip()
    resume = data.get("resume", "").strip()
    notes = data.get("notes", "").strip()

    pdf_bytes = build_application_pdf(
        job_title=job_title,
        company=company,
        cover_letter=cover,
        resume_text=resume,
        notes_text=notes,
        include_notes=include_notes,
    )
    filename = f"Michael Armes_{sanitize_filename_part(job_title)}.pdf"
    preview = f"{cover}\n\n---\n\n{resume}" + (f"\n\n---\n\n**Notes:**\n{notes}" if notes else "")
    return pdf_bytes, filename, preview


def fetch_text_from_url(url: str) -> str:
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
    resp = requests.get(url, headers=headers, timeout=15)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")
    for tag in soup(["script", "style", "nav", "footer", "header"]):
        tag.decompose()
    text = " ".join(soup.get_text(separator="\n").split())
    return text[:8000]


# --- Sidebar Controls ---
with st.sidebar:
    st.header("1. Search Filters (Canada)")
    target_title = st.text_input(
        "Target Job Title",
        placeholder="e.g., Strategy & Operations, Program Manager",
    )
    industry = st.text_input(
        "Industry (optional — blank = all)",
        placeholder="e.g., Banking, Healthcare, Tech, Startups",
    )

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
    include_notes_pdf = st.checkbox("Include internal Notes page in PDF", value=False)

    HOURS_MAP = {"Last 24 hours": 24, "Last week": 168, "Last month": 720, "Anytime": None}
    hours_old = HOURS_MAP[date_filter]

    find_btn = st.button("Find My Jobs", type="primary", use_container_width=True)

    st.divider()
    st.header("2. Base Documents")
    resume_file = st.file_uploader("Upload Base Resume (PDF/TXT)", type=["pdf", "txt"])
    if resume_file:
        st.session_state.resume_text = extract_file_text(resume_file)
        st.caption(f"Loaded resume ({len(st.session_state.resume_text)} chars)")

    cover_file = st.file_uploader("Upload Base Cover Letter (PDF/TXT)", type=["pdf", "txt"])
    if cover_file:
        st.session_state.cover_text = extract_file_text(cover_file)
        st.caption(f"Loaded cover letter ({len(st.session_state.cover_text)} chars)")

# --- Main App Tabs ---
st.title("AI Job Scout & Application Studio")
tab_scout, tab_profile, tab_custom, tab_qa = st.tabs([
    "🔍 Job Scout & Generate PDFs",
    "🧠 Profile, LinkedIn & Deep-Dive Q&A",
    "🔗 Paste Job Link / Text",
    "💬 Application Question Answerer",
])

# =========================================================
# TAB 1: JOB SCOUT
# =========================================================
with tab_scout:
    st.caption(
        "Scouts live Canadian listings across **LinkedIn, Indeed, Glassdoor & ZipRecruiter** "
        "+ dynamically finds direct career portals for your industry."
    )

    if find_btn:
        if not target_title.strip():
            st.warning("Please enter a Target Job Title in the sidebar.")
        else:
            clean_title = target_title.strip()
            clean_industry = (industry or "").strip()
            label = clean_industry if clean_industry else "all industries"

            with st.spinner(f"Scouting up to {max_results} jobs across {label} in {location_input} ({date_filter})..."):
                search_q = clean_title
                employers = []

                if clean_industry:
                    plan_prompt = f"""
                    You are a Canadian career strategist.
                    Given: Role: {clean_title} | Industry: {clean_industry} | Notes: {extra_notes}
                    Return ONLY valid JSON:
                    {{
                      "search_query": "best 2-4 word search query for LinkedIn/Indeed",
                      "employers": [{{"name": "Company Name", "careers_domain": "careers.company.com"}}]
                    }}
                    Pick 6 to 8 major Canadian employers or remote-friendly employers hiring Canadians in {clean_industry}.
                    """
                    try:
                        plan_resp = client.models.generate_content(model=MODEL, contents=plan_prompt)
                        plan_txt = (plan_resp.text or "").strip().removeprefix("```json").removesuffix("```").strip()
                        plan = json.loads(plan_txt)
                        search_q = plan.get("search_query") or search_q
                        employers = plan.get("employers", [])[:8]
                    except Exception:
                        pass

                st.session_state.industry_links = employers
                st.session_state.last_query = search_q
                st.session_state.last_industry = clean_industry

                scrape_kwargs = {
                    "site_name": ["linkedin", "indeed", "glassdoor", "zip_recruiter"],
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
                    if min_a and max_a and str(min_a) != "nan" and str(max_a) != "nan":
                        sal = f"${float(min_a):,.0f} - ${float(max_a):,.0f}"
                    else:
                        sal = "Not listed"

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
                        "description": str(row.get("description", ""))[:1200],
                    })

                st.session_state.jobs = compact_jobs[:max_results]

                industry_rule = (
                    f"- Industry: {clean_industry} (prefer employers in this industry)"
                    if clean_industry
                    else "- Industry: ANY (do NOT restrict by industry)"
                )
                profile_hint = (st.session_state.linkedin_text or st.session_state.resume_text or "")[:1500]
                rank_prompt = f"""
                You are a strict Canadian recruiter. Rank up to {max_results} best matching jobs for:
                - Target Role: {clean_title}
                {industry_rule}
                - Desired Salary: {salary_range or 'Any'} (DO NOT drop jobs just because salary is "Not listed")
                - Notes: {extra_notes}
                - Candidate background summary: {profile_hint}

                STRICT RULES:
                - Reject completely unrelated roles.
                - Return ONLY a valid JSON array of up to {max_results} objects with keys: "id", "match_reason" (1 short sentence).

                Jobs:
                {json.dumps([{"id": j["id"], "title": j["title"], "company": j["company"], "posted": j["posted"], "source": j["source"], "salary": j["salary"], "desc": j["description"][:400]} for j in compact_jobs])}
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

                    if st.button("Generate Application PDF", key=f"gen_{jid}", type="primary", use_container_width=True):
                        if not st.session_state.resume_text and not st.session_state.linkedin_text:
                            st.warning("Upload your Resume (sidebar) or LinkedIn Profile (Tab 2) first for best results.")
                        with st.spinner(f"Building PDF for {job['company']}..."):
                            try:
                                pdf_bytes, fname, preview = generate_tailored_application(
                                    job["title"], job["company"], job["description"], job["url"],
                                    include_notes=include_notes_pdf,
                                )
                                st.session_state.generated_pdfs[jid] = {
                                    "bytes": pdf_bytes,
                                    "filename": fname,
                                    "preview": preview,
                                }
                            except Exception as e:
                                st.error(f"PDF generation error: {e}")

                    btn_label = "Undo Applied" if is_applied else "Mark Applied"
                    if st.button(btn_label, key=f"apply_{jid}", use_container_width=True):
                        if is_applied:
                            st.session_state.applied_ids.remove(jid)
                        else:
                            st.session_state.applied_ids.add(jid)
                        st.rerun()

                if jid in st.session_state.generated_pdfs:
                    pdf_info = st.session_state.generated_pdfs[jid]
                    st.download_button(
                        label=f"⬇️ Download {pdf_info['filename']}",
                        data=pdf_info["bytes"],
                        file_name=pdf_info["filename"],
                        mime="application/pdf",
                        key=f"dl_{jid}",
                    )
                    with st.expander("Preview generated Cover Letter & Resume"):
                        st.markdown(pdf_info["preview"])

    q_display = st.session_state.last_query or target_title.strip() or "Strategy Operations"
    q_enc = urllib.parse.quote(q_display)
    loc_enc = urllib.parse.quote(location_input)
    ind_label = st.session_state.last_industry or "All Industries"

    with st.expander(f"🎯 Direct Career Portals ({ind_label}) & Canadian Boards", expanded=bool(st.session_state.industry_links)):
        if st.session_state.industry_links:
            st.markdown("**Direct Employer Searches (Auto-picked for your industry)**")
            for emp in st.session_state.industry_links:
                name = emp.get("name", "Employer")
                dom = emp.get("careers_domain", "")
                g_query = urllib.parse.quote(f'site:{dom} "{q_display}" careers OR jobs')
                st.markdown(f"* [{name} — Live {q_display} Roles](https://www.google.com/search?q={g_query})")

        st.markdown("**Canadian & Startup Job Boards**")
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

    li_paste = st.text_area(
        "Or paste your LinkedIn About / Experience text here:",
        value=st.session_state.linkedin_text if not li_file else "",
        height=140,
    )
    if li_paste.strip() and not li_file:
        st.session_state.linkedin_text = li_paste.strip()

    st.divider()
    st.subheader("Deep-Dive Personal Q&A Bank (12 Questions)")
    for qid, qtext in DEEP_QUESTIONS:
        st.session_state.profile_answers[qid] = st.text_area(
            label=qtext,
            value=st.session_state.profile_answers.get(qid, ""),
            key=f"qa_{qid}",
            height=80,
        )

# =========================================================
# TAB 3: CUSTOM JOB LINK OR RAW TEXT
# =========================================================
with tab_custom:
    st.subheader("Generate an Application from Any Job Link or Raw Text")
    c_title = st.text_input("Job Title", key="custom_title", placeholder="e.g., Senior Manager, Business Transformation")
    c_company = st.text_input("Company Name", key="custom_company", placeholder="e.g., BMO")
    c_url = st.text_input("Job Posting URL (optional)", key="custom_url", placeholder="https://...")
    c_raw = st.text_area("Or Paste Raw Job Description Text", key="custom_raw", height=220)

    if st.button("Generate Application PDF", key="custom_gen_btn", type="primary"):
        job_text = c_raw.strip()
        if not job_text and c_url.strip():
            with st.spinner("Reading job posting from URL..."):
                try:
                    job_text = fetch_text_from_url(c_url.strip())
                except Exception as e:
                    st.error(f"Could not read that link automatically ({e}). Paste the raw job description text instead.")
                    st.stop()

        if not job_text:
            st.warning("Please paste either a job URL or the raw job description text.")
        elif not st.session_state.resume_text and not st.session_state.linkedin_text:
            st.warning("Please upload your Resume (sidebar) or LinkedIn Profile (Tab 2) first.")
        else:
            with st.spinner("Generating your PDF application packet..."):
                try:
                    role_name = c_title.strip() or "Target Role"
                    pdf_bytes, fname, preview = generate_tailored_application(
                        role_name, c_company.strip() or "Target Company", job_text, c_url.strip(),
                        include_notes=include_notes_pdf,
                    )
                    st.session_state.custom_job_pdf = (pdf_bytes, fname)
                    st.session_state.custom_job_preview = preview
                except Exception as e:
                    st.error(f"PDF generation error: {e}")

    if st.session_state.custom_job_pdf:
        pdf_bytes, fname = st.session_state.custom_job_pdf
        st.download_button(label=f"⬇️ Download {fname}", data=pdf_bytes, file_name=fname, mime="application/pdf")
        with st.expander("Preview generated Cover Letter & Resume", expanded=True):
            st.markdown(st.session_state.custom_job_preview)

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
