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
    """Keep characters safe for built-in PDF Helvetica font."""
    replacements = {
        "\u2018": "'", "\u2019": "'", "\u201c": '"', "\u201d": '"',
        "\u2013": "-", "\u2014": "-", "\u2022": "-", "\u2026": "...",
        "\u00a0": " ",
    }
    for k, v in replacements.items():
        text = text.replace(k, v)
    return text.encode("latin-1", "replace").decode("latin-1")


def build_application_pdf(job_title: str, company: str, content_sections: dict) -> bytes:
    """Creates a clean multi-section PDF packet (Cover Letter + Tailored Resume + Notes)."""
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.set_margins(15, 15, 15)

    for section_title, body in content_sections.items():
        if not body or not body.strip():
            continue
        pdf.add_page()
        w = pdf.epw  # Full printable width between left and right margins

        pdf.set_x(pdf.l_margin)
        pdf.set_font("Helvetica", "B", 14)
        pdf.multi_cell(w, 8, clean_pdf_text(section_title))

        pdf.set_x(pdf.l_margin)
        pdf.set_font("Helvetica", "I", 10)
        pdf.set_text_color(90, 90, 90)
        pdf.multi_cell(w, 6, clean_pdf_text(f"Tailored for: {job_title} at {company}"))
        pdf.set_text_color(0, 0, 0)
        pdf.ln(3)
        pdf.line(pdf.l_margin, pdf.get_y(), pdf.l_margin + w, pdf.get_y())
        pdf.ln(5)

        pdf.set_font("Helvetica", size=10)
        for line in body.splitlines():
            line_clean = clean_pdf_text(line.strip())
            pdf.set_x(pdf.l_margin)
            if not line_clean:
                pdf.ln(3)
                continue
            if line_clean.startswith("### ") or line_clean.startswith("## ") or line_clean.startswith("# "):
                pdf.ln(2)
                pdf.set_font("Helvetica", "B", 11)
                pdf.multi_cell(w, 6, re.sub(r"^#+\s*", "", line_clean))
                pdf.set_font("Helvetica", size=10)
            else:
                pdf.multi_cell(w, 5.2, line_clean.replace("**", ""))

    return bytes(pdf.output())

def get_candidate_context() -> str:
    qa_lines = []
    for qid, qtext in DEEP_QUESTIONS:
        ans = (st.session_state.profile_answers.get(qid) or "").strip()
        if ans:
            qa_lines.append(f"Q: {qtext}\nA: {ans}")
    qa_block = "\n\n".join(qa_lines) if qa_lines else "None provided yet."

    return f"""
=== CANDIDATE BASE RESUME ===
{st.session_state.resume_text or 'Not uploaded.'}

=== CANDIDATE BASE COVER LETTER ===
{st.session_state.cover_text or 'Not uploaded.'}

=== CANDIDATE LINKEDIN PROFILE ===
{st.session_state.linkedin_text or 'Not uploaded.'}

=== CANDIDATE DEEP-DIVE Q&A BANK ===
{qa_block}
""".strip()


def generate_tailored_application(job_title: str, company: str, job_desc: str, job_url: str = "") -> tuple[bytes, str]:
    context = get_candidate_context()
    prompt = f"""
    You are an elite Canadian career coach and resume writer.
    Using ONLY the truthful facts in the candidate context below (do NOT invent degrees, companies, titles, or fake metrics),
    create a complete, tailored application packet for this role.

    TARGET ROLE: {job_title}
    COMPANY: {company}
    JOB URL: {job_url}
    JOB DESCRIPTION:
    {job_desc[:5000]}

    CANDIDATE CONTEXT:
    {context[:14000]}

    Return ONLY valid JSON with these exact keys:
    {{
      "cover_letter": "A sharp, human, tailored cover letter (300-400 words) with clear paragraphs, referencing the role and company naturally.",
      "tailored_resume": "A clean, ATS-friendly tailored resume in plain text/markdown headings (## Summary, ## Core Skills, ## Experience, ## Education). Rewrite bullets to mirror the job's priorities using ONLY real candidate experience and Q&A achievements.",
      "application_notes": "Short checklist: 1) Key requirements to emphasize, 2) Any gaps to address honestly in interviews, 3) Suggested portfolio/materials or follow-up message to the hiring manager."
    }}
    """
    resp = client.models.generate_content(model=MODEL, contents=prompt)
    cleaned = (resp.text or "").strip().removeprefix("```json").removesuffix("```").strip()
    data = json.loads(cleaned)

    sections = {
        "Tailored Cover Letter": data.get("cover_letter", ""),
        "Tailored Resume": data.get("tailored_resume", ""),
        "Application Notes & Strategy": data.get("application_notes", ""),
    }
    pdf_bytes = build_application_pdf(job_title, company, sections)
    preview = (
        f"### Tailored Cover Letter\n{sections['Tailored Cover Letter']}\n\n"
        f"### Tailored Resume\n{sections['Tailored Resume']}\n\n"
        f"### Application Notes & Strategy\n{sections['Application Notes & Strategy']}"
    )
    return pdf_bytes, preview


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
        "Canada",
        "Toronto, ON",
        "Markham, ON",
        "Vancouver, BC",
        "Montreal, QC",
        "Calgary, AB",
        "Ottawa, ON",
        "Edmonton, AB",
        "Waterloo, ON",
        "Custom...",
    ]
    loc_choice = st.selectbox("Location in Canada", options=location_options, index=0)
    if loc_choice == "Custom...":
        location_input = st.text_input("Enter City / Province", value="Toronto, ON")
    else:
        location_input = loc_choice

    remote_mode = st.selectbox(
        "Workplace Type",
        options=["Any", "Remote only", "On-site / Hybrid only"],
        index=0,
    )

    salary_range = st.text_input(
        "Target Salary (soft preference)",
        placeholder="e.g., 120000-150000",
    )

    col_lim, col_date = st.columns(2)
    with col_lim:
        max_results = st.selectbox("Jobs to show", options=[5, 10, 15, 20, 25, 50], index=1)
    with col_date:
        date_filter = st.selectbox(
            "Posted Date",
            options=["Anytime", "Last 24 hours", "Last week", "Last month"],
            index=2,
        )

    extra_notes = st.text_area(
        "Extra Preferences",
        placeholder="Startups, fintech, specific tools, bilingual...",
        height=70,
    )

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

            with st.spinner(f"Scouting up to {max_results} jobs in {location_input} ({remote_mode}, {date_filter})..."):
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
                    posted_str = (
                        raw_date[:10]
                        if raw_date and raw_date.lower() not in ("nan", "none", "nat")
                        else "Date not listed"
                    )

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
                rank_prompt = f"""
                You are a strict Canadian recruiter. Rank up to {max_results} best matching jobs for:
                - Target Role: {clean_title}
                {industry_rule}
                - Desired Salary: {salary_range or 'Any'} (DO NOT drop jobs just because salary is "Not listed")
                - Notes: {extra_notes}

                STRICT RULES:
                - Reject completely unrelated roles (e.g., reject Customer Service/Retail/Call Center for Strategy/Operations searches).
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

    # Render Job Cards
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
                        with st.spinner(f"Building tailored PDF for {job['company']}..."):
                            try:
                                pdf_bytes, preview = generate_tailored_application(
                                    job["title"], job["company"], job["description"], job["url"]
                                )
                                safe_co = re.sub(r"[^a-zA-Z0-9_-]", "_", job["company"])[:25]
                                st.session_state.generated_pdfs[jid] = {
                                    "bytes": pdf_bytes,
                                    "filename": f"Application_{safe_co}.pdf",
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

                # Show Download Button if PDF was generated for this job
                if jid in st.session_state.generated_pdfs:
                    pdf_info = st.session_state.generated_pdfs[jid]
                    st.download_button(
                        label=f"⬇️ Download {pdf_info['filename']}",
                        data=pdf_info["bytes"],
                        file_name=pdf_info["filename"],
                        mime="application/pdf",
                        key=f"dl_{jid}",
                    )
                    with st.expander("Preview generated Cover Letter, Resume & Notes"):
                        st.markdown(pdf_info["preview"])

    # Direct Industry & Canadian Board Links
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
    st.caption(
        "Answer as many of these as you like. Every time you click **Generate Application PDF** or use the "
        "**Application Question Answerer**, these answers are combined with your resume and LinkedIn profile."
    )

    for qid, qtext in DEEP_QUESTIONS:
        st.session_state.profile_answers[qid] = st.text_area(
            label=qtext,
            value=st.session_state.profile_answers.get(qid, ""),
            key=f"qa_{qid}",
            height=80,
        )

    st.info("Your answers are saved automatically for this session and injected into every generated application.")


# =========================================================
# TAB 3: CUSTOM JOB LINK OR RAW TEXT
# =========================================================
with tab_custom:
    st.subheader("Generate an Application from Any Job Link or Raw Text")
    st.caption("Found a job on your own? Paste its link or copy-paste the posting below to generate the same tailored PDF packet.")

    c_title = st.text_input("Job Title", key="custom_title", placeholder="e.g., Senior Strategy Manager")
    c_company = st.text_input("Company Name", key="custom_company", placeholder="e.g., Wealthsimple")
    c_url = st.text_input("Job Posting URL (optional)", key="custom_url", placeholder="https://...")
    c_raw = st.text_area("Or Paste Raw Job Description Text", key="custom_raw", height=220)

    if st.button("Generate Tailored Application PDF", key="custom_gen_btn", type="primary"):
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
            with st.spinner("Generating your tailored PDF application packet..."):
                try:
                    pdf_bytes, preview = generate_tailored_application(
                        c_title.strip() or "Target Role",
                        c_company.strip() or "Target Company",
                        job_text,
                        c_url.strip(),
                    )
                    safe_co = re.sub(r"[^a-zA-Z0-9_-]", "_", c_company.strip() or "Custom")[:25]
                    st.session_state.custom_job_pdf = (pdf_bytes, f"Application_{safe_co}.pdf")
                    st.session_state.custom_job_preview = preview
                except Exception as e:
                    st.error(f"PDF generation error: {e}")

    if st.session_state.custom_job_pdf:
        pdf_bytes, fname = st.session_state.custom_job_pdf
        st.download_button(
            label=f"⬇️ Download {fname}",
            data=pdf_bytes,
            file_name=fname,
            mime="application/pdf",
        )
        with st.expander("Preview generated Cover Letter, Resume & Notes", expanded=True):
            st.markdown(st.session_state.custom_job_preview)


# =========================================================
# TAB 4: APPLICATION QUESTION ANSWERER
# =========================================================
with tab_qa:
    st.subheader("Employer Application Question Answerer")
    st.caption(
        "Paste any question from a job application. If there isn't enough truthful info in your "
        "resume, LinkedIn, and Deep-Dive Q&A to write a strong answer, it will **tell you directly** "
        "instead of making something up."
    )

    app_q = st.text_area(
        "Employer's Application Question",
        placeholder="e.g., Tell us about a time you led a cross-functional project with a tight deadline...",
        height=110,
    )
    app_role_ctx = st.text_input(
        "Target Role / Company (optional)",
        placeholder="e.g., Program Manager at RBC",
    )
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
            {context[:14000]}

            STRICT HONESTY RULE:
            Evaluate if the candidate context contains ENOUGH specific, real facts/examples to write a genuinely strong, credible answer.
            - If YES: Write the answer in first-person voice, crisp and natural (no corporate fluff). Start with "### Draft Answer".
            - If NO: Do NOT fabricate facts or write a generic/weak answer. Start with "### Not Enough Info Yet" and list the exact 2-3 specific facts, numbers, or examples the candidate should add to their Resume or Tab 2 Deep-Dive Q&A so you can write a killer answer.
            """
            with st.spinner("Checking your profile & drafting..."):
                try:
                    resp = client.models.generate_content(model=MODEL, contents=ans_prompt)
                    st.markdown(resp.text or "No response returned.")
                except Exception as e:
                    st.error(f"Error: {e}")
