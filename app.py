import json
import urllib.parse
import requests
import streamlit as st
from google import genai
from jobspy import scrape_jobs

st.set_page_config(page_title="AI Job Scout — Canada", page_icon="🇨🇦", layout="wide")

MODEL = "gemini-3.5-flash-lite"

# --- Gemini Client ---
api_key = st.secrets.get("GEMINI_API_KEY", "")
if not api_key:
    st.error("Missing GEMINI_API_KEY in Streamlit Secrets. Add it under Manage app → Settings → Secrets.")
    st.stop()

client = genai.Client(api_key=api_key)

# --- Session State Defaults ---
for key, default in [
    ("jobs", []),
    ("industry_links", []),
    ("last_query", ""),
    ("last_industry", ""),
    ("applied_ids", set()),
]:
    if key not in st.session_state:
        st.session_state[key] = default

# --- Sidebar Controls ---
with st.sidebar:
    st.header("1. Your Job Preferences")
    target_title = st.text_input(
        "Target Job Title",
        placeholder="e.g., Strategy & Operations, Program Manager",
    )
    industry = st.text_input(
        "Industry (optional — blank = all industries)",
        placeholder="e.g., Banking, Healthcare, Tech, Startups",
    )
    salary_range = st.text_input(
        "Target Salary Range (soft preference)",
        placeholder="e.g., 120000-150000",
    )
    extra_notes = st.text_area(
        "Extra Preferences",
        placeholder="Remote only, startups, specific skills...",
        height=80,
    )

    col_lim, col_date = st.columns(2)
    with col_lim:
        max_results = st.selectbox(
            "Jobs to show",
            options=[5, 10, 15, 20, 25, 50],
            index=1,  # defaults to 10
        )
    with col_date:
        date_filter = st.selectbox(
            "Posted Date",
            options=["Anytime", "Last 24 hours", "Last week", "Last month"],
            index=2,  # defaults to Last week
        )

    HOURS_MAP = {
        "Last 24 hours": 24,
        "Last week": 168,
        "Last month": 720,
        "Anytime": None,
    }
    hours_old = HOURS_MAP[date_filter]

    st.divider()
    st.header("2. Upload Your General Docs")
    resume_file = st.file_uploader("Upload Resume (PDF or TXT)", type=["pdf", "txt"])
    cover_file = st.file_uploader("Upload Cover Letter (PDF or TXT)", type=["pdf", "txt"])

    find_btn = st.button("Find My Jobs", type="primary", use_container_width=True)

# --- Main Header ---
st.title("AI Job Scout — Canada")
st.caption("Free, live job scouting across LinkedIn, Indeed, Glassdoor, ZipRecruiter + direct Canadian career portals.")

# --- Search & Ranking Logic ---
if find_btn:
    if not target_title.strip():
        st.warning("Please enter a Target Job Title first.")
    else:
        clean_title = target_title.strip()
        clean_industry = (industry or "").strip()
        label = clean_industry if clean_industry else "all industries"

        with st.spinner(f"Scouting up to {max_results} jobs across {label} ({date_filter})..."):
            search_q = clean_title
            employers = []

            # Only generate industry-specific query + portals if an industry was entered
            if clean_industry:
                plan_prompt = f"""
                You are a Canadian career strategist.
                Given:
                - Target Role: {clean_title}
                - Industry: {clean_industry}
                - Notes: {extra_notes}

                Return ONLY valid JSON with:
                {{
                  "search_query": "best 2-4 word search query for LinkedIn/Indeed",
                  "employers": [
                    {{"name": "Company Name", "careers_domain": "careers.company.com or company.com"}}
                  ]
                }}
                Pick 6 to 8 major Canadian employers or top remote-friendly employers hiring Canadians in {clean_industry}.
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

            is_rem = bool(extra_notes and "remote" in extra_notes.lower())
            scrape_kwargs = {
                "site_name": ["linkedin", "indeed", "glassdoor", "zip_recruiter"],
                "search_term": search_q,
                "location": "Canada",
                "results_wanted": max_results,
                "country_indeed": "Canada",
                "is_remote": is_rem,
                "linkedin_fetch_description": False,
            }
            if hours_old is not None:
                scrape_kwargs["hours_old"] = hours_old

            try:
                df = scrape_jobs(**scrape_kwargs)
            except Exception as e:
                st.warning(f"Live board hiccup ({e}). Use the direct job board links below.")
                df = None

            if df is None or df.empty:
                st.warning("No live results came back for those filters. Try 'Anytime' for Posted Date or a shorter title.")
                st.session_state.jobs = []
                st.rerun()

            compact_jobs = []
            for idx, row in df.iterrows():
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
                    "location": str(row.get("location", "Canada")),
                    "posted": posted_str,
                    "salary": sal,
                    "source": str(row.get("site", "")).replace("_", " ").title(),
                    "url": str(row.get("job_url", "")),
                    "description": str(row.get("description", ""))[:500],
                })

            # Safe default so the page always shows results even if AI ranking times out
            st.session_state.jobs = compact_jobs[:max_results]

            industry_rule = (
                f"- Industry: {clean_industry} (prefer employers in this industry)"
                if clean_industry
                else "- Industry: ANY (do NOT restrict by industry—include matching titles across all sectors)"
            )

            rank_prompt = f"""
            You are a strict Canadian recruiter. Rank up to {max_results} best matching jobs for:
            - Target Role: {clean_title}
            {industry_rule}
            - Desired Salary: {salary_range or 'Any'} (DO NOT drop jobs just because salary is "Not listed")
            - Notes: {extra_notes}

            STRICT RULES:
            - Reject completely unrelated roles (e.g., reject Customer Service, Retail, or Call Center roles for Strategy/Operations/Corporate searches).
            - Return ONLY a valid JSON array of up to {max_results} objects with keys: "id", "match_reason" (1 short sentence).

            Jobs:
            {json.dumps([{"id": j["id"], "title": j["title"], "company": j["company"], "posted": j["posted"], "source": j["source"], "salary": j["salary"], "desc": j["description"]} for j in compact_jobs])}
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

# --- Render Job Cards ---
if st.session_state.jobs:
    st.subheader(f"Showing {len(st.session_state.jobs)} Matching Jobs")
    for job in st.session_state.jobs:
        jid = job["id"]
        is_applied = jid in st.session_state.applied_ids
        with st.container(border=True):
            c1, c2 = st.columns([4, 1])
            with c1:
                title_label = f"~~{job['title']}~~ (Applied)" if is_applied else job["title"]
                st.markdown(f"### {title_label}")
                st.caption(
                    f"**{job['company']}**  •  📍 {job['location']}  •  "
                    f"📅 Posted: **{job['posted']}**  •  💰 {job['salary']}  •  🌐 {job['source']}"
                )
                if job.get("match_reason"):
                    st.write(job["match_reason"])
            with c2:
                st.link_button("View / Apply", job["url"], use_container_width=True)
                btn_label = "Undo Applied" if is_applied else "Mark Applied"
                if st.button(btn_label, key=f"apply_{jid}", use_container_width=True):
                    if is_applied:
                        st.session_state.applied_ids.remove(jid)
                    else:
                        st.session_state.applied_ids.add(jid)
                    st.rerun()

# --- Direct Canadian Career Portals & Extra Boards ---
q_display = st.session_state.last_query or target_title.strip() or "Strategy Operations"
q_enc = urllib.parse.quote(q_display)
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
        f"* [Canada Job Bank](https://www.jobbank.gc.ca/jobsearch/jobsearch?searchstring={q_enc})\n"
        f"* [Workopolis](https://www.workopolis.com/jobsearch/find-jobs?ak={q_enc}&l=Canada)\n"
        f"* [ZipRecruiter Canada](https://www.ziprecruiter.ca/jobs-search?search={q_enc}&location=Canada)\n"
        f"* [Wellfound (Startups & Remote)](https://wellfound.com/jobs?q={q_enc})"
    )
