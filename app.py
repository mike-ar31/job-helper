import streamlit as st
import requests
from pypdf import PdfReader
from fpdf import FPDF
from google import genai
from datetime import datetime
import json

st.set_page_config(page_title="AI Job Scout & Tailor", layout="wide")

# Connect to Gemini using your hidden secret key
if "GEMINI_API_KEY" not in st.secrets:
    st.error("Missing GEMINI_API_KEY in Streamlit Secrets!")
    st.stop()

client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
MODEL = "gemini-3.5-flash-lite"

# Helper: Read uploaded PDF/TXT
def extract_text(uploaded_file):
    if uploaded_file is None:
        return ""
    if uploaded_file.name.endswith(".pdf"):
        reader = PdfReader(uploaded_file)
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    return uploaded_file.read().decode("utf-8", errors="ignore")

# Helper: Turn text into a downloadable PDF
def make_pdf(text):
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    pdf.set_font("Helvetica", size=11)
    safe_text = text.encode("latin-1", "replace").decode("latin-1")
    pdf.multi_cell(0, 6, safe_text)
    return bytes(pdf.output())

# Session state for tracking jobs during the session
if "jobs" not in st.session_state:
    st.session_state.jobs = []
if "applied" not in st.session_state:
    st.session_state.applied = {}
if "tailored" not in st.session_state:
    st.session_state.tailored = {}

# --- SIDEBAR: User Preferences & Uploads ---
with st.sidebar:
    st.header("1. Your Job Preferences")
    target_title = st.text_input("Target Job Title", placeholder="e.g., Marketing Manager, Software Engineer")
    industry = st.text_input("Industry", placeholder="e.g., Tech, Healthcare, Finance")
    salary_range = st.text_input("Target Salary Range", placeholder="e.g., $70k - $95k")
    extra_notes = st.text_area("Extra Preferences", placeholder="Remote only, startups, specific skills...")

    st.divider()
    st.header("2. Upload Your General Docs")
    resume_file = st.file_uploader("Upload Resume (PDF or TXT)", type=["pdf", "txt"])
    cover_file = st.file_uploader("Upload Cover Letter (PDF or TXT)", type=["pdf", "txt"])

    find_btn = st.button("Find My Top 5 Jobs", type="primary", use_container_width=True)

# --- MAIN DASHBOARD ---
st.title("AI Job Scout & Auto-Tailor")
st.caption("Fill out your preferences and upload your resume on the left, then click **Find My Top 5 Jobs**.")

if find_btn:
    if not target_title:
        st.warning("Please enter a Target Job Title first.")
    else:
        with st.spinner("Scouting live remote jobs and ranking your top 5..."):
            url = f"https://remotive.com/api/remote-jobs?search={requests.utils.quote(target_title)}&limit=15"
            resp = requests.get(url, timeout=15)
            raw_jobs = resp.json().get("jobs", []) if resp.status_code == 200 else []

            st.info(f"Fetched {len(raw_jobs)} jobs. Calling {MODEL}...")
            if not raw_jobs:
                st.error("No jobs found for that title. Try a broader keyword (e.g., 'Developer', 'Designer', 'Sales').")
            else:
                # ... compact_jobs and prompt stay the same ...
                try:
                    ai_resp = client.models.generate_content(model=MODEL, contents=prompt)
                    cleaned = (ai_resp.text or "").strip().removeprefix("```json").removesuffix("```").strip()
                except Exception as e:
                    st.error(f"Gemini error: {e}")
                    st.stop()

            if not raw_jobs:
                st.error("No jobs found for that title. Try a broader keyword (e.g., 'Developer', 'Designer', 'Sales').")
            else:
                compact_jobs = [
                    {
                        "id": j["id"],
                        "title": j["title"],
                        "company": j["company_name"],
                        "posted": j["publication_date"][:10],
                        "salary": j.get("salary", "Not listed"),
                        "url": j["url"],
                        "description": j["description"][:1500]
                    }
                    for j in raw_jobs
                ]
                prompt = f"""
                Pick the TOP 5 best matching jobs for this candidate:
                - Target Title: {target_title}
                - Industry: {industry}
                - Salary Range: {salary_range}
                - Notes: {extra_notes}

                Return ONLY a valid JSON array of up to 5 objects with keys:
                "id", "title", "company", "posted", "salary", "url", "match_reason" (1 short sentence).

                Jobs list:
                {json.dumps(compact_jobs)}
                """
                ai_resp = client.models.generate_content(model=MODEL, contents=prompt)
                cleaned = ai_resp.text.strip().removeprefix("```json").removesuffix("```").strip()
                try:
                    ranked = json.loads(cleaned)
                    # Attach description back for tailoring
                    desc_map = {j["id"]: j["description"] for j in compact_jobs}
                    for r in ranked:
                        r["description"] = desc_map.get(r.get("id"), "")
                    st.session_state.jobs = ranked
                except Exception:
                    st.session_state.jobs = compact_jobs[:5]

# Display Jobs
for job in st.session_state.jobs:
    job_id = str(job.get("id", job["url"]))
    is_applied = job_id in st.session_state.applied

    with st.container(border=True):
        col1, col2 = st.columns([3, 1])
        with col1:
            badge = " — **APPLIED**" if is_applied else ""
            st.subheader(f"{job['title']} at {job['company']}{badge}")
            st.write(f"**Posted:** {job.get('posted', 'N/A')} | **Salary:** {job.get('salary', 'Not listed')}")
            if job.get("match_reason"):
                st.caption(f"Why it fits: {job['match_reason']}")

        with col2:
            st.link_button("Open Job Link", job["url"], use_container_width=True)

            if not is_applied:
                if st.button("Mark as Applied", key=f"apply_{job_id}", use_container_width=True):
                    st.session_state.applied[job_id] = {
                        "date": datetime.now().strftime("%Y-%m-%d %H:%M"),
                        "portal_url": job["url"]
                    }
                    st.rerun()
            else:
                app_info = st.session_state.applied[job_id]
                st.success(f"Applied {app_info['date']}")
                portal = st.text_input(
                    "Status Portal Link",
                    value=app_info["portal_url"],
                    key=f"portal_{job_id}"
                )
                st.link_button("Track Progress", portal, use_container_width=True)

        # Tailor Documents Area
        with st.expander("Tailor Resume, Cover Letter & Extra Questions"):
            extra_q = st.text_area(
                "Paste any extra application questions here (optional):",
                key=f"q_{job_id}"
            )
            if st.button("Generate Tailored PDFs", key=f"gen_{job_id}"):
                resume_text = extract_text(resume_file)
                cover_text = extract_text(cover_file)
                if not resume_text:
                    st.warning("Please upload your Resume in the left sidebar first.")
                else:
                    with st.spinner("Tailoring your documents..."):
                        t_prompt = f"""
                        Tailor this candidate's resume and cover letter to the job below.
                        Do NOT invent fake jobs, degrees, or metrics. Only rephrase and emphasize real experience.

                        JOB: {job['title']} at {job['company']}
                        DESCRIPTION: {job.get('description', '')}

                        CANDIDATE RESUME: {resume_text}
                        CANDIDATE COVER LETTER: {cover_text}
                        EXTRA QUESTIONS: {extra_q}

                        Return clear plain text formatted with headings:
                        === RESUME ===
                        (tailored resume)
                        === COVER LETTER ===
                        (tailored cover letter)
                        === EXTRA ANSWERS ===
                        (answers if any)
                        """
                        out = client.models.generate_content(model=MODEL, contents=t_prompt).text
                        st.session_state.tailored[job_id] = out

            if job_id in st.session_state.tailored:
                full_out = st.session_state.tailored[job_id]
                parts = full_out.split("=== COVER LETTER ===")
                res_part = parts[0].replace("=== RESUME ===", "").strip()
                rest = parts[1] if len(parts) > 1 else ""
                c_parts = rest.split("=== EXTRA ANSWERS ===")
                cov_part = c_parts[0].strip()
                ans_part = c_parts[1].strip() if len(c_parts) > 1 else ""

                d1, d2 = st.columns(2)
                with d1:
                    st.download_button(
                        "Download Tailored Resume (PDF)",
                        data=make_pdf(res_part),
                        file_name=f"Resume_{job['company']}.pdf",
                        mime="application/pdf",
                        key=f"dl_r_{job_id}"
                    )
                with d2:
                    st.download_button(
                        "Download Cover Letter (PDF)",
                        data=make_pdf(cov_part or full_out),
                        file_name=f"CoverLetter_{job['company']}.pdf",
                        mime="application/pdf",
                        key=f"dl_c_{job_id}"
                    )
                if ans_part:
                    st.text_area("Answers to Extra Questions:", value=ans_part, height=120, key=f"ans_{job_id}")
