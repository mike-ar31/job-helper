import html
import io
import json
import re
from datetime import datetime, timezone
import requests
from bs4 import BeautifulSoup
import streamlit as st
from pypdf import PdfReader
from docx import Document
from docx.oxml.ns import qn
from google import genai
from weasyprint import HTML

st.set_page_config(page_title="Application Studio", page_icon="📄", layout="wide")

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
    ("resume_text", ""),
    ("cover_text", ""),
    ("linkedin_text", ""),
    ("skills_bank", ""),
    ("profile_answers", {}),
    ("followup_questions", []),
    ("followup_answers", {}),
    ("followup_archive", []),
    ("matched_keywords", []),
    ("packet_pdf", None),
    ("packet_filename", "Application_Packet.pdf"),
    ("packet_json", None),
    ("ats_audit", None),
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
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned[:60] if cleaned else ""


def fetch_text_from_url(url: str) -> str:
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
    resp = requests.get(url, headers=headers, timeout=15)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")
    for tag in soup(["script", "style", "nav", "footer", "header"]):
        tag.decompose()
    return " ".join(soup.get_text(separator="\n").split())[:9000]


def _archive_key(entry: dict) -> tuple[str, str, str]:
    return (
        (entry.get("skill") or "").strip().lower(),
        (entry.get("question") or "").strip().lower(),
        (entry.get("answer") or "").strip().lower(),
    )


def save_followup_answers_to_archive(context_role: str = "", context_company: str = "") -> int:
    """Appends answered follow-up questions into persistent session archive; returns newly added count."""
    questions_by_id = {
        (q.get("id") or q.get("skill")): q
        for q in (st.session_state.followup_questions or [])
    }
    existing_keys = {_archive_key(e) for e in st.session_state.followup_archive}
    added = 0
    now_str = datetime.now(timezone.utc).strftime("%Y-%m-%d")

    for qid, ans in (st.session_state.followup_answers or {}).items():
        clean_ans = (ans or "").strip()
        if not clean_ans:
            continue
        q_meta = questions_by_id.get(qid) or {}
        entry = {
            "skill": (q_meta.get("skill") or str(qid)).strip(),
            "question": (q_meta.get("question") or "").strip(),
            "answer": clean_ans,
            "role": (context_role or "").strip(),
            "company": (context_company or "").strip(),
            "saved_at": now_str,
        }
        key = _archive_key(entry)
        if key not in existing_keys:
            existing_keys.add(key)
            st.session_state.followup_archive.append(entry)
            added += 1
    return added


def get_candidate_context() -> str:
    qa_lines = [
        f"Q: {qtext}\nA: {(st.session_state.profile_answers.get(qid) or '').strip()}"
        for qid, qtext in DEEP_QUESTIONS
        if (st.session_state.profile_answers.get(qid) or "").strip()
    ]
    archive_lines = [
        f"- [{e.get('skill', 'Topic')}] Q: {e.get('question', '')} | A: {e.get('answer', '')}"
        for e in (st.session_state.followup_archive or [])
        if (e.get("answer") or "").strip()
    ]
    return (
        f"=== BASE RESUME (SOURCE OF TRUTH) ===\n{st.session_state.resume_text or 'Not uploaded.'}\n\n"
        f"=== BASE COVER LETTER ===\n{st.session_state.cover_text or 'Not uploaded.'}\n\n"
        f"=== LINKEDIN PROFILE ===\n{st.session_state.linkedin_text or 'Not uploaded.'}\n\n"
        f"=== MASTER COMPUTER & TECHNICAL SKILLS BANK (USE ONLY IF RELEVANT TO THE JOB) ===\n"
        f"{st.session_state.skills_bank.strip() or 'Not provided.'}\n\n"
        f"=== DEEP-DIVE Q&A BANK ===\n{chr(10).join(qa_lines) if qa_lines else 'None provided yet.'}\n\n"
        f"=== CUMULATIVE FOLLOW-UP ANSWER ARCHIVE (DO NOT RE-ASK THESE TOPICS) ===\n"
        f"{chr(10).join(archive_lines) if archive_lines else 'None saved yet.'}"
    )


def _merge_skills_csv(existing_csv: str, incoming_csv: str) -> str:
    ordered = []
    seen = set()
    for src in (existing_csv or "", incoming_csv or ""):
        for part in re.split(r"[,\n]+", src):
            item = part.strip()
            low = item.lower()
            if item and low not in seen:
                seen.add(low)
                ordered.append(item)
    return ", ".join(ordered)


def export_profile_bank() -> str:
    payload = {
        "version": 2,
        "exported_at": datetime.now(timezone.utc).isoformat(),
        "skills_bank": st.session_state.skills_bank,
        "profile_answers": st.session_state.profile_answers,
        "followup_archive": st.session_state.followup_archive,
    }
    return json.dumps(payload, indent=2)


def import_profile_bank_additive(uploaded_file) -> tuple[bool, int]:
    """Merges imported skills, fills empty core Q&As, and appends new follow-up answers without overwriting."""
    try:
        raw = uploaded_file.getvalue().decode("utf-8", errors="ignore")
        data = json.loads(raw)
        if not isinstance(data, dict):
            return False, 0

        # 1) Merge skills bank additively
        if isinstance(data.get("skills_bank"), str):
            st.session_state.skills_bank = _merge_skills_csv(
                st.session_state.skills_bank, data["skills_bank"]
            )

        # 2) Fill empty core Q&A answers without clobbering user's current text
        incoming_qa = data.get("profile_answers")
        if isinstance(incoming_qa, dict):
            for qid, _ in DEEP_QUESTIONS:
                current = (st.session_state.profile_answers.get(qid) or "").strip()
                incoming = str(incoming_qa.get(qid) or "").strip()
                if incoming and not current:
                    st.session_state.profile_answers[qid] = incoming

        # 3) Append & deduplicate follow-up Q&A archive
        existing_keys = {_archive_key(e) for e in st.session_state.followup_archive}
        added_followup = 0
        incoming_archive = data.get("followup_archive")
        if isinstance(incoming_archive, list):
            for entry in incoming_archive:
                if not isinstance(entry, dict):
                    continue
                ans = (entry.get("answer") or "").strip()
                if not ans:
                    continue
                normalized = {
                    "skill": (entry.get("skill") or "Topic").strip(),
                    "question": (entry.get("question") or "").strip(),
                    "answer": ans,
                    "role": (entry.get("role") or "").strip(),
                    "company": (entry.get("company") or "").strip(),
                    "saved_at": (entry.get("saved_at") or "").strip(),
                }
                k = _archive_key(normalized)
                if k not in existing_keys:
                    existing_keys.add(k)
                    st.session_state.followup_archive.append(normalized)
                    added_followup += 1

        return True, added_followup
    except Exception as e:
        st.warning(f"Could not import profile bank: {e}")
        return False, 0


def _parse_json_response(raw: str) -> dict:
    cleaned = (raw or "").strip()
    cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned)
    cleaned = re.sub(r"\s*```$", "", cleaned).strip()
    return json.loads(cleaned)


def generate_followup_questions(job_desc: str) -> dict:
    prompt = f"""
    You are an executive resume strategist and ATS specialist.
    Analyze the job description against the candidate's resume, LinkedIn profile, master skills bank,
    deep-dive Q&A bank, and CUMULATIVE FOLLOW-UP ANSWER ARCHIVE.

    Identify:
    1. Core ATS keywords/themes already supported.
    2. Only 2–5 NEW high-leverage follow-up questions for gaps NOT already answered in the
       Cumulative Follow-Up Answer Archive. If most requirements are already covered, return fewer questions.

    JOB DESCRIPTION:
    {job_desc[:6500]}

    CANDIDATE CONTEXT:
    {get_candidate_context()[:18000]}

    Return ONLY valid JSON:
    {{
      "matched_keywords": ["..."],
      "questions": [
        {{"id": "f1", "skill": "Short ATS topic", "question": "Concise 1-sentence question"}}
      ]
    }}
    """
    resp = client.models.generate_content(model=MODEL, contents=prompt)
    return _parse_json_response(resp.text or "{}")


def _header_html(hdr: dict) -> str:
    name = html.escape(hdr.get("name") or "Candidate")
    loc = html.escape(hdr.get("location") or "")
    li = html.escape(hdr.get("linkedin") or "")
    email = html.escape(hdr.get("email") or "")
    phone = html.escape(hdr.get("phone") or "")
    right_lines = "<br>".join(x for x in [loc, li] if x)
    return f"""
    <div class="doc-header">
      <div class="hdr-top">
        <div class="hdr-name">{name}</div>
        <div class="hdr-right">{right_lines}</div>
      </div>
      <div class="hdr-sub">
        <span>{email}</span>
        <span>{phone}</span>
      </div>
    </div>
    """


def _trim_resume_for_one_page(data: dict) -> dict:
    """Balances content to fill 1 full letter page cleanly without overflowing."""
    trimmed = json.loads(json.dumps(data))
    exp = trimmed.get("experience") or []
    caps = [4, 3, 2]
    for i, job in enumerate(exp):
        bullets = [b.strip() for b in (job.get("bullets") or []) if str(b).strip()]
        cap = caps[i] if i < len(caps) else 2
        job["bullets"] = bullets[:cap]
    trimmed["experience"] = exp[:3]

    edu = trimmed.get("education") or []
    for i, ed in enumerate(edu):
        details = [d.strip() for d in (ed.get("details") or []) if str(d).strip()]
        ed["details"] = details[: (2 if i == 0 else 1)]
    trimmed["education"] = edu[:2]

    lead = trimmed.get("leadership") or []
    for ld in lead:
        ld["bullets"] = [b.strip() for b in (ld.get("bullets") or []) if str(b).strip()][:2]
    trimmed["leadership"] = lead[:2]

    other = trimmed.get("other_info") or {}
    keep_keys = ["Languages", "Skills", "Computer", "Certifications", "Interests"]
    trimmed["other_info"] = {k: str(other[k]).strip() for k in keep_keys if str(other.get(k, "")).strip()}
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
        f'<div class="other-row"><span class="other-k">{html.escape(k)}:</span>'
        f'<span class="other-v">{html.escape(v)}</span></div>'
        for k, v in (payload.get("other_info") or {}).items()
        if str(v).strip()
    )

    cl_paras = "".join(
        f"<p>{html.escape(p.strip()).replace(chr(10), '<br>')}</p>"
        for p in (payload.get("cover_letter_paragraphs") or [])
        if str(p).strip()
    )

    if resume_pages == 1:
        page_margin = "0.42in 0.52in"
        res_fs, res_lh, entry_mb, sec_mt, sec_mb = "9.1pt", "1.22", "6pt", "11pt", "3.5pt"
        hdr_mb, li_mb = "9pt", "1.8pt"
    else:
        page_margin = "0.48in 0.55in"
        res_fs, res_lh, entry_mb, sec_mt, sec_mb = "10.0pt", "1.34", "8.5pt", "15pt", "4.5pt"
        hdr_mb, li_mb = "11pt", "2.4pt"

    html_doc = f"""<!DOCTYPE html>
    <html>
    <head>
      <meta charset="utf-8">
      <style>
        @page {{ size: letter; margin: {page_margin}; }}
        * {{
          font-family: "Liberation Serif", "Times New Roman", Times, Georgia, serif;
          box-sizing: border-box;
        }}
        body {{ color: #111; margin: 0; }}
        .doc-header {{ margin-bottom: {hdr_mb}; }}
        .hdr-top {{
          display: flex; justify-content: space-between; align-items: flex-end;
          border-bottom: 1.5pt solid #111; padding-bottom: 2.5pt;
        }}
        .hdr-name {{ font-size: 20pt; font-weight: bold; line-height: 1.05; }}
        .hdr-right {{ text-align: right; font-size: 8.8pt; line-height: 1.18; white-space: nowrap; }}
        .hdr-sub {{
          display: flex; justify-content: space-between;
          font-size: 8.8pt; padding-top: 2.5pt;
        }}
        .resume-page {{
          font-size: {res_fs}; line-height: {res_lh};
          page-break-after: always; break-after: page;
        }}
        .section-block {{ margin-top: {sec_mt}; }}
        .section-block:first-of-type {{ margin-top: 4pt; }}
        h2 {{
          font-size: 9.8pt; font-weight: bold; text-transform: uppercase;
          text-decoration: underline; margin: 0 0 {sec_mb} 0; letter-spacing: 0.3pt;
          break-after: avoid;
        }}
        .entry {{ margin-bottom: {entry_mb}; break-inside: avoid; }}
        .row-1, .row-2 {{ display: flex; justify-content: space-between; gap: 10pt; }}
        .bold {{ font-weight: bold; }}
        .italic {{ font-style: italic; }}
        .right {{ white-space: nowrap; text-align: right; }}
        ul {{ margin: 2pt 0 0 0; padding-left: 16pt; }}
        li {{ margin-bottom: {li_mb}; orphans: 2; widows: 2; }}
        .other-row {{
          display: grid; grid-template-columns: 1.02in 1fr;
          font-size: {res_fs}; margin-bottom: 2.6pt; line-height: 1.2;
        }}
        .other-k {{ font-style: italic; }}
        .other-v {{ white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
        .cover-page {{
          font-size: {res_fs if resume_pages == 2 else "10.3pt"};
          line-height: 1.48;
        }}
        .cover-page p {{ margin: 0 0 10.5pt 0; orphans: 2; widows: 2; }}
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


def generate_tailored_packet(
    job_desc: str,
    followup_answers: dict,
    resume_pages: int = 1,
    extra_instruction: str = "",
) -> tuple[bytes, str, dict]:
    proof_lines = "\n".join(
        f"- {k}: {v.strip()}" for k, v in (followup_answers or {}).items() if v and v.strip()
    ) or "None added."

    refine_block = (
        f"\nUSER REFINEMENT INSTRUCTION:\n{extra_instruction.strip()}\n"
        if extra_instruction and extra_instruction.strip()
        else ""
    )

    prompt = f"""
    You are an executive ATS resume writer and cover letter strategist.
    Extract the exact `target_company` and `target_role` from the Job Description below,
    then tailor the candidate's existing resume and cover letter to match.

    JOB DESCRIPTION:
    {job_desc[:6500]}

    CURRENT FOLLOW-UP ANSWERS (additional truthful proof/framing):
    {proof_lines}
    {refine_block}

    SOURCE MATERIAL (ONLY TRUE FACTS ALLOWED):
    {get_candidate_context()[:18000]}

    RULES:
    1. Keep REAL employers, dates, degrees, and locations. Do NOT put the target company in experience.
    2. MASTER SKILLS BANK SELECTION: Only pull tools/technologies from the Master Computer & Technical Skills Bank into the "Computer" row (or bullets) when relevant to the job description. Omit irrelevant tools.
    3. ONE-LINE OTHER INFORMATION: Keep `Skills` (dynamic per role, 5–6 concise items max), `Computer`, `Certifications`, `Languages`, and `Interests` short enough (<= 85 characters each) so every single row fits cleanly on ONE line.
    4. HUMBLE PERSONAL COVER LETTER MOMENT: In the cover letter, include one authentic, humble sentence acknowledging a real gap from the posting (something the candidate truly lacks) and immediately explaining how they make up for it using proven strengths (e.g., "Though I lack direct experience with X, I make up for that by Y..."). Do not invent fake weaknesses or fake experience.
    5. Reframe wording, skills, and bullet emphasis so ATS keywords align naturally without fabricating metrics or credentials.
    6. Fill the 1-page resume generously (4 bullets for most recent role, 3 for second role, 2 for third role, concise balanced lines with no 1-word orphan trailing lines).
    7. Do NOT include "Tailored Resume", "Tailored Cover Letter", or candidate contact/location lines inside `cover_letter_paragraphs`.

    Return ONLY valid JSON:
    {{
      "target_company": "",
      "target_role": "",
      "header": {{"name": "", "location": "", "linkedin": "", "email": "", "phone": ""}},
      "experience": [{{"company": "", "location": "", "role": "", "dates": "", "bullets": [""]}}],
      "education": [{{"school": "", "location": "", "degree": "", "dates": "", "details": [""]}}],
      "leadership": [{{"org": "", "location": "", "role": "", "dates": "", "bullets": [""]}}],
      "other_info": {{"Languages": "", "Skills": "", "Computer": "", "Certifications": "", "Interests": ""}},
      "cover_letter_paragraphs": ["Hiring Team\\nCompany Name", "Dear Hiring Team,", "..."],
      "ats_audit": {{
        "estimated_match_score": 88,
        "included_keywords": ["..."],
        "remaining_gaps": ["..."]
      }}
    }}
    """
    resp = client.models.generate_content(model=MODEL, contents=prompt)
    data = _parse_json_response(resp.text or "{}")
    pdf_bytes = build_packet_pdf(data, resume_pages=resume_pages)

    candidate_name = (data.get("header") or {}).get("name") or "Candidate"
    clean_name = re.sub(r",\s*MBA$", "", candidate_name).strip() or "Candidate"
    company_part = sanitize_filename_part(data.get("target_company") or "")
    role_part = sanitize_filename_part(data.get("target_role") or "")
    parts = [p for p in [sanitize_filename_part(clean_name), company_part, role_part] if p]
    fname = "_".join(parts) + ".pdf" if parts else "Application_Packet.pdf"
    return pdf_bytes, fname, data


# --- Sidebar: Base Documents, LinkedIn PDF & PDF Length ---
with st.sidebar:
    st.header("Base Documents")
    doc_mode = st.radio("Upload Format", ["Combined .docx", "Separate Files"], index=0)

    if doc_mode == "Combined .docx":
        combined_doc = st.file_uploader("Resume + Cover Letter (.docx)", type=["docx"])
        if combined_doc:
            r_txt, c_txt = extract_combined_docx(combined_doc)
            if not r_txt and c_txt:
                r_txt = c_txt
            st.session_state.resume_text = r_txt
            st.session_state.cover_text = c_txt
    else:
        res_file = st.file_uploader("Resume (.docx, .pdf, .txt)", type=["docx", "pdf", "txt"])
        cov_file = st.file_uploader("Base Cover Letter (optional)", type=["docx", "pdf", "txt"])
        if res_file:
            st.session_state.resume_text = extract_file_text(res_file)
        if cov_file:
            st.session_state.cover_text = extract_file_text(cov_file)

    li_file = st.file_uploader("LinkedIn Profile (PDF, DOCX, or TXT)", type=["pdf", "docx", "txt"])
    if li_file:
        st.session_state.linkedin_text = extract_file_text(li_file)
        st.caption(f"Loaded {len(st.session_state.linkedin_text)} chars from LinkedIn.")

    with st.expander("Verify / Edit Extracted Text", expanded=False):
        st.session_state.resume_text = st.text_area("Resume Text", value=st.session_state.resume_text, height=130)
        st.session_state.cover_text = st.text_area("Cover Letter Text", value=st.session_state.cover_text, height=85)
        st.session_state.linkedin_text = st.text_area("LinkedIn Text", value=st.session_state.linkedin_text, height=85)

    resume_pages = st.radio(
        "Resume Length in PDF",
        [1, 2],
        format_func=lambda x: f"{x}-page resume + cover letter",
        index=0,
    )

# --- Main Workspace ---
st.title("Application Studio")
st.caption("Paste any job link or description, answer quick follow-up questions, and export an ATS-aligned PDF packet.")

tab_tailor, tab_profile, tab_qa = st.tabs([
    "✍️ Tailor & Export PDF",
    "🧠 Skills & Q&A Bank",
    "💬 Portal Question Drafter",
])

with tab_tailor:
    job_url = st.text_input("Job Posting URL (optional)", placeholder="https://...")
    job_desc = st.text_area("Job Description (paste here, or fetch from URL)", height=210)

    c_fetch, c_ask = st.columns([1, 2])
    with c_fetch:
        if st.button("Fetch Text from URL", use_container_width=True) and job_url.strip():
            with st.spinner("Fetching posting..."):
                try:
                    job_desc = fetch_text_from_url(job_url.strip())
                    st.session_state["_fetched_jd"] = job_desc
                    st.rerun()
                except Exception as e:
                    st.warning(f"Could not fetch URL ({e}). Paste the job text directly.")

    if st.session_state.get("_fetched_jd") and not job_desc:
        job_desc = st.session_state["_fetched_jd"]

    with c_ask:
        if st.button("1) Analyze Fit & Ask Follow-Up Questions", type="primary", use_container_width=True):
            if not job_desc.strip():
                st.warning("Paste a job description or fetch one from a URL first.")
            elif not (st.session_state.resume_text or st.session_state.linkedin_text):
                st.warning("Upload your resume or LinkedIn profile in the sidebar first.")
            else:
                with st.spinner("Checking ATS alignment and drafting new questions..."):
                    analysis = generate_followup_questions(job_desc)
                    st.session_state.matched_keywords = analysis.get("matched_keywords") or []
                    st.session_state.followup_questions = analysis.get("questions") or []
                    st.session_state.followup_answers = {}

    if st.session_state.matched_keywords:
        st.success("Strong ATS alignment already found: " + ", ".join(st.session_state.matched_keywords))

    if st.session_state.followup_questions:
        st.subheader("2) Quick Follow-Up Questions (Saved to Memory)")
        for q in st.session_state.followup_questions:
            qid = q.get("id") or q.get("skill")
            label = f"**{q.get('skill', 'Alignment')}** — {q.get('question', '')}"
            st.session_state.followup_answers[qid] = st.text_input(
                label,
                value=st.session_state.followup_answers.get(qid, ""),
                key=f"fq_{qid}",
            )
        if st.button("Save Answers to Memory Bank"):
            role_ctx = (st.session_state.packet_json or {}).get("target_role", "")
            comp_ctx = (st.session_state.packet_json or {}).get("target_company", "")
            added = save_followup_answers_to_archive(role_ctx, comp_ctx)
            st.success(f"Added {added} new answer(s) to your archive (total: {len(st.session_state.followup_archive)}).")

    if st.button("3) Generate Customized PDF Packet", type="primary"):
        if not job_desc.strip():
            st.warning("Add a job description first.")
        else:
            with st.spinner("Tailoring resume + cover letter and rendering PDF..."):
                pdf_bytes, fname, data = generate_tailored_packet(
                    job_desc,
                    st.session_state.followup_answers,
                    resume_pages=resume_pages,
                )
                save_followup_answers_to_archive(
                    data.get("target_role", ""), data.get("target_company", "")
                )
                st.session_state.packet_pdf = pdf_bytes
                st.session_state.packet_filename = fname
                st.session_state.packet_json = data
                st.session_state.ats_audit = data.get("ats_audit")

    if st.session_state.packet_pdf:
        audit = st.session_state.ats_audit or {}
        if audit:
            score = audit.get("estimated_match_score", "—")
            inc = ", ".join(audit.get("included_keywords") or []) or "—"
            gaps = ", ".join(audit.get("remaining_gaps") or []) or "None flagged"
            m1, m2 = st.columns([1, 3])
            with m1:
                st.metric("Est. ATS Match", f"{score}%" if isinstance(score, (int, float)) else score)
            with m2:
                st.caption(f"**Included keywords:** {inc}")
                st.caption(f"**Remaining honest gaps:** {gaps}")

        st.download_button(
            f"⬇️ Download {st.session_state.packet_filename}",
            st.session_state.packet_pdf,
            file_name=st.session_state.packet_filename,
            mime="application/pdf",
            type="primary",
        )

        with st.expander("4) Polish / Regenerate with Custom Feedback", expanded=False):
            extra_note = st.text_input(
                "Tweak instruction",
                placeholder="e.g., Emphasize SQL & Looker dashboards more, tighten cover letter opening",
            )
            if st.button("Regenerate Packet"):
                with st.spinner("Applying your feedback and re-rendering PDF..."):
                    pdf_bytes, fname, data = generate_tailored_packet(
                        job_desc,
                        st.session_state.followup_answers,
                        resume_pages=resume_pages,
                        extra_instruction=extra_note,
                    )
                    save_followup_answers_to_archive(
                        data.get("target_role", ""), data.get("target_company", "")
                    )
                    st.session_state.packet_pdf = pdf_bytes
                    st.session_state.packet_filename = fname
                    st.session_state.packet_json = data
                    st.session_state.ats_audit = data.get("ats_audit")
                    st.rerun()

        with st.expander("Preview Structured Output", expanded=False):
            st.json(st.session_state.packet_json)

with tab_profile:
    st.subheader("Save / Restore Your Profile & Follow-Up Memory Bank")
    st.caption(
        f"Saved follow-up answers in memory: **{len(st.session_state.followup_archive)}**. "
        "Importing a file merges skills and appends new follow-up Q&As without overwriting existing entries."
    )
    c_imp, c_exp = st.columns([2, 1])
    with c_imp:
        imported = st.file_uploader("Merge Saved Memory Bank (.txt / .json)", type=["txt", "json"])
        if imported and st.button("Merge Imported Memory"):
            ok, added = import_profile_bank_additive(imported)
            if ok:
                st.success(f"Merged! Added {added} new follow-up answer(s).")
                st.rerun()
    with c_exp:
        st.download_button(
            "⬇️ Export All Skills + Q&A + Follow-Ups (.txt)",
            export_profile_bank(),
            file_name="profile_bank.txt",
            mime="text/plain",
            use_container_width=True,
        )

    st.divider()
    st.subheader("Master Computer & Technical Skills Bank")
    st.caption(
        "List every tool, language, or platform you actually know (comma-separated). "
        "The generator will ONLY pull the ones relevant to the job you are applying for."
    )
    st.session_state.skills_bank = st.text_area(
        "All Computer & Technical Skills",
        value=st.session_state.skills_bank,
        placeholder="e.g., SQL, Python, Looker, Microsoft Project, Power BI, Tableau, Excel, PowerPoint, Access, Jira, Salesforce",
        height=95,
    )

    st.divider()
    st.subheader("Deep-Dive Q&A Bank")
    for qid, qtext in DEEP_QUESTIONS:
        st.session_state.profile_answers[qid] = st.text_area(
            qtext,
            value=st.session_state.profile_answers.get(qid, ""),
            key=f"qa_{qid}",
            height=75,
        )

    with st.expander(f"Saved Follow-Up Q&A Archive ({len(st.session_state.followup_archive)} entries)", expanded=False):
        if not st.session_state.followup_archive:
            st.caption("No follow-up answers saved yet.")
        for idx, item in enumerate(reversed(st.session_state.followup_archive)):
            role_tag = f" — {item.get('company')} {item.get('role')}".strip(" —")
            st.markdown(f"**{idx + 1}. [{item.get('skill', 'Topic')}]**{f' ({role_tag})' if role_tag else ''}")
            if item.get("question"):
                st.caption(item["question"])
            st.write(item.get("answer", ""))

with tab_qa:
    app_q = st.text_area("Employer Application Question", height=110)
    if st.button("Draft Grounded Answer", type="primary") and app_q.strip():
        prompt = (
            "Answer this application question using ONLY truthful facts from the context below. "
            "If insufficient info exists, start with '### Not Enough Info Yet' and list what is missing.\n\n"
            f"QUESTION: {app_q}\n\nCONTEXT:\n{get_candidate_context()[:18000]}"
        )
        resp = client.models.generate_content(model=MODEL, contents=prompt)
        st.markdown(resp.text or "")
