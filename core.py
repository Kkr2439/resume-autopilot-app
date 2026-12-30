"""Resume Autopilot core: profile, JD reading, Claude calls, resume render, email send."""
import argparse, base64, csv, datetime as dt, io, json, os, re, shutil, smtplib, subprocess, sys, tempfile
from email.message import EmailMessage
from pathlib import Path

from dotenv import load_dotenv

BASE = Path(__file__).parent
load_dotenv(BASE / ".env")
OUT = BASE / "output"
LOG = BASE / "sent_log.csv"
P = json.loads(base64.b64decode(os.environ["PROFILE_B64"]).decode("utf-8") if os.getenv("PROFILE_B64") else (BASE / "profile.json").read_text(encoding="utf-8"))  # cloud: PROFILE_B64 secret
SIGNATURE = f"{P['name']}\n{P['phone']}\n{P['linkedin']}"
PROFILE_NUMS = set(re.findall(r"\d+(?:\.\d+)?", json.dumps(P)))

# (label, tag, skill-priority terms) indexed by weekday, Mon=0
ANGLES = [
    ("funnel analytics", "funnel", ["funnel", "drop-off", "kpi", "sql", "excel", "power bi", "tableau"]),
    ("MIS automation", "mis", ["mis", "automation", "sql", "python", "excel", "google sheets", "tat"]),
    ("BI dashboards", "bi", ["power bi", "tableau", "dashboard", "kpi", "sql"]),
    ("stakeholder management", "stakeholder", ["stakeholder", "partner", "escalation", "cross-functional", "tat", "kpi"]),
    ("A/B testing and RCA", "abtest", ["a/b", "root cause", "funnel", "drop-off", "kpi", "sql"]),
    ("SQL and Python", "sqlpy", ["sql", "python", "excel", "power query", "forecasting"]),
    ("best-of", "best", []),
]
# Dry-mode summaries: re-worded from profile facts only (no new numbers/tools)
SUMMARIES = {
    "funnel": "Data Analyst with 4+ years in funnel analytics. Tracks conversion and drop-offs across 200M+ users at Flipkart Growth using SQL, Pandas and Excel; built sales-funnel dashboards in Power BI and Tableau at LawSikho, cutting executive reporting prep time by 40%.",
    "mis": "Data Analyst with 4+ years in MIS reporting and automation. Automated daily, weekly and monthly MIS at Flipkart Growth using SQL, Pandas and Excel, freeing 30%+ analyst bandwidth; cut manual reporting effort by 50% at Skill Lync with SQL and Tableau automation.",
    "bi": "Data Analyst with 4+ years building Power BI (DAX) and Tableau dashboards on funnel, sales and SLA KPIs. Cut executive reporting prep time by 40% at LawSikho; now tracks funnel conversion across 200M+ users at Flipkart Growth with SQL and Pandas.",
    "stakeholder": "Data Analyst with 4+ years partnering with Growth, Merchandising, CRM, Product and Tech teams and external agencies. Delivers MIS and deep dives on fixed daily, weekly and monthly TAT at Flipkart; earlier built Leadsquared reports for Co-founders and Sales leads at LawSikho.",
    "abtest": "Data Analyst with 4+ years in root cause analysis and A/B testing. At Flipkart Growth, root-caused underperforming pages and banners with Product and Tech and tracked funnel drop-offs across 200M+ users using SQL and Pandas; built forecasting models on 12+ months of data at LTIMindtree.",
    "sqlpy": "Data Analyst with 4+ years in SQL (CTEs, window functions) and Python (Pandas). Tracks funnel conversion across 200M+ users and automates reporting at Flipkart Growth; also works in Advanced Excel (Power Query, Power Pivot), Power BI and Tableau.",
    "best": P["summary_base"],
}
HAVE = ["sql", "python", "pandas", "excel", "power bi", "tableau", "dax", "google sheets", "funnel", "a/b", "root cause", "kpi", "mis",
        "forecasting", "stakeholder", "dashboard", "leadsquared", "google merchant center", "sla", "tat", "automation", "window functions",
        "power query", "reporting", "cte"]
HOOKS = [("funnel", "funnel analytics"), ("a/b", "A/B testing"), ("sql", "SQL"), ("python", "Python"), ("tableau", "Tableau"), ("power bi", "Power BI"),
         ("mis", "MIS reporting"), ("root cause", "root cause analysis"), ("stakeholder", "stakeholder management"), ("kpi", "KPI tracking")]
KNOWN_OTHER = ["looker", "snowflake", "bigquery", "redshift", "spark", "hadoop", "airflow", "dbt", "sas", "alteryx", "qlik", "databricks", "aws",
               "gcp", "azure", "machine learning", "statistics", "regression", "hypothesis testing", "causal inference", "java", "scala", "jira",
               "sap", "git", "etl", "r programming", "mixpanel", "amplitude", "clevertap", "metabase", "superset", "presto", "hive"]


def _has(term, text):
    return re.search(r"(?<![a-z0-9])" + re.escape(term) + r"(?![a-z0-9])", text.lower()) is not None


# ---------- JD input ----------
def _png(img):
    img.thumbnail((1600, 1600))
    b = io.BytesIO(); img.convert("RGB").save(b, "PNG")
    return ("image/png", b.getvalue())


def read_jd(name, data):
    """Return (text, images[(media_type, bytes)]). Text PDFs/DOCX extracted locally; scans/images go to Claude as images."""
    ext = Path(name).suffix.lower()
    if ext == ".doc":
        with tempfile.TemporaryDirectory() as d:
            src = Path(d) / "in.doc"; src.write_bytes(data)
            _soffice(["--convert-to", "docx", "--outdir", d, str(src)])
            return read_jd("in.docx", (Path(d) / "in.docx").read_bytes())
    if ext == ".docx":
        from docx import Document
        doc = Document(io.BytesIO(data))
        parts = [p.text for p in doc.paragraphs] + [c.text for t in doc.tables for r in t.rows for c in r.cells]
        return "\n".join(parts), []
    if ext == ".pdf":
        from pypdf import PdfReader
        text = "\n".join((p.extract_text() or "") for p in PdfReader(io.BytesIO(data)).pages)
        if len(text.strip()) >= 200:
            return text, []
        import pypdfium2 as pdfium
        pdf = pdfium.PdfDocument(data)
        return "", [_png(pdf[i].render(scale=1.5).to_pil()) for i in range(min(4, len(pdf)))]
    if ext in (".png", ".jpg", ".jpeg"):
        from PIL import Image
        return "", [_png(Image.open(io.BytesIO(data)))]
    raise ValueError(f"Unsupported file type: {ext}")


# ---------- Claude ----------
def claude(system, content, tool):
    import anthropic
    r = anthropic.Anthropic().messages.create(
        model=os.getenv("MODEL", "claude-sonnet-5-5"), max_tokens=4096, system=system, tools=[tool],
        tool_choice={"type": "tool", "name": tool["name"]}, messages=[{"role": "user", "content": content}])
    return next(b.input for b in r.content if b.type == "tool_use")


def provider():
    return "Gemini" if os.getenv("GEMINI_API_KEY") else "Claude" if os.getenv("ANTHROPIC_API_KEY") else "none (use manual mode or Dry run)"


def gemini_json(system, user_text, images=()):
    import requests
    parts = [{"inline_data": {"mime_type": m, "data": base64.b64encode(b).decode()}} for m, b in images] + [{"text": user_text}]
    model = os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite")
    r = requests.post(f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent",
                      headers={"x-goog-api-key": os.environ["GEMINI_API_KEY"]}, timeout=120,
                      json={"systemInstruction": {"parts": [{"text": system}]}, "contents": [{"role": "user", "parts": parts}],
                            "generationConfig": {"responseMimeType": "application/json", "temperature": 0.4}})
    if r.status_code != 200: raise RuntimeError(f"Gemini error {r.status_code}: {r.text[:300]}")
    return json.loads(r.json()["candidates"][0]["content"]["parts"][0]["text"])


def _json_spec(tool):
    keys = ", ".join(tool["input_schema"]["properties"])
    return (f"Reply with ONLY one JSON object (no markdown, no commentary) with keys: {keys}. "
            'skills = list of strings; experience = list of {"company": str, "bullets": [str]}; match_pct = integer; other keys = string or list of strings.')


def _need(out, tool):
    miss = [k for k in tool["input_schema"]["required"] if k not in out]
    if miss: raise ValueError(f"Reply is missing keys: {', '.join(miss)}")
    return out


def _no_key():
    raise RuntimeError("No GEMINI_API_KEY or ANTHROPIC_API_KEY set. Add one, or use manual mode / Dry run.")


def _tool(extra_props, extra_req):
    s = {"type": "string"}; ls = {"type": "array", "items": s}
    props = {"summary": s, "skills": ls,
             "experience": {"type": "array", "items": {"type": "object", "properties": {"company": s, "bullets": ls}, "required": ["company", "bullets"]}}}
    props.update(extra_props)
    return {"name": "submit", "description": "Submit the result.", "input_schema": {"type": "object", "properties": props,
            "required": ["summary", "skills", "experience"] + extra_req}}


JD_TOOL = _tool({"company": {"type": "string"}, "role": {"type": "string"}, "match_pct": {"type": "integer"},
                 "ats_keywords": {"type": "array", "items": {"type": "string"}}, "keywords_matched": {"type": "array", "items": {"type": "string"}},
                 "gaps": {"type": "array", "items": {"type": "string"}}, "email_subject": {"type": "string"}, "email_body": {"type": "string"},
                 "linkedin_dm": {"type": "string"}, "referral_dm": {"type": "string"}, "add_if_true": {"type": "array", "items": {"type": "string"}}},
                ["company", "role", "match_pct", "ats_keywords", "keywords_matched", "gaps", "email_subject", "email_body", "linkedin_dm", "referral_dm", "add_if_true"])
DAILY_TOOL = _tool({}, [])

RULES = f"""You are a resume strategist and ATS expert for {P['name']}, a data analyst targeting top product companies.
FACT SOURCE: the PROFILE JSON below is the ONLY source of facts. Never invent employers, tools, metrics, dates or numbers; reuse existing numbers exactly.
Mirror JD keywords only for skills present in PROFILE. JD skills missing from PROFILE go in "gaps" only, never in the resume.
Resume output: summary max 330 characters, no "I", no buzzwords. skills = items copied EXACTLY from PROFILE skills, ordered by relevance (omit none that are real; order is the point).
experience = one entry per PROFILE company (use the exact company name); bullets rewritten as strong verb + action + tool + measurable outcome, using only metrics already in PROFILE. Max 6 bullets for Flipkart, 4 for each other company; order by relevance; plain text, no arrows, no first person.
PROFILE:
{json.dumps({k: P[k] for k in ('skills', 'experience', 'education', 'summary_master')}, ensure_ascii=False)}"""


def _jd_system():
    return RULES + f"""
Also produce: company and role (from the JD; use the given ones if provided), match_pct (honest 0-100), ats_keywords (top 10 from JD), keywords_matched (those the candidate truly has), gaps (JD skills the candidate lacks).
email_subject: role + one proof point, e.g. "Data Analyst | funnel analytics across 200M+ users | <name>".
email_body (max 105 words, NO signature, it is added later): greeting "Hi <recruiter name or Hiring Team>,"; paragraph 1 = one sentence naming the role and a specific hook taken from the JD (its core problem or top requirement); paragraph 2 = two sentences proving fit with the 1-2 most relevant PROFILE metrics (exact numbers, with employer) mapped to the JD's requirements; paragraph 3 = one line: resume attached, happy to do a 15-minute call. Confident, warm, concrete. Banned: "I hope this finds you well", "I am writing to apply", "passionate", "team player", "excited to".
linkedin_dm (under 300 characters): open with something specific about the role or team, one proof metric, a soft ask for a quick chat. No "I applied" filler.
referral_dm (under 400 characters): role + company (+ job ID if in the JD), one-line fit with a metric, make it easy ("happy to send my resume and a 3-line blurb"), thank them.
Use only facts in PROFILE or the JD; never invent anything about the company. No emojis. add_if_true = exactly 3 questions asking for a metric missing from a bullet, each starting "Add if true:"."""


def _jd_user(jd_text, meta):
    return f"Recruiter name: {meta.get('recruiter') or 'unknown'}\nCompany: {meta.get('company') or 'unknown'}\nRole: {meta.get('role') or 'unknown'}\n\nJOB DESCRIPTION:\n{jd_text or '(see attached image)'}"


def claude_jd(jd_text, images, meta):
    content = [{"type": "image", "source": {"type": "base64", "media_type": m, "data": base64.b64encode(b).decode()}} for m, b in images]
    content.append({"type": "text", "text": _jd_user(jd_text, meta)})
    return claude(_jd_system(), content, JD_TOOL)


def manual_prompt(jd_text, meta):
    """Prompt to paste into free claude.ai (no API key needed)."""
    return _jd_system() + "\n\n" + _json_spec(JD_TOOL) + "\n\n" + _jd_user(jd_text, meta)


def ai_jd(jd_text, images, meta):
    if os.getenv("GEMINI_API_KEY"):
        return _need(gemini_json(_jd_system() + "\n\n" + _json_spec(JD_TOOL), _jd_user(jd_text, meta), images), JD_TOOL)
    return claude_jd(jd_text, images, meta) if os.getenv("ANTHROPIC_API_KEY") else _no_key()


def parse_pasted(txt):
    i, j = txt.find("{"), txt.rfind("}")
    if i < 0 or j < 0: raise ValueError("No JSON found in pasted reply")
    return _need(json.loads(txt[i:j + 1]), JD_TOOL)


def ai_daily(angle):
    sysmsg = RULES + f"\nNo JD. Produce a general Data Analyst resume leading with the angle: {angle[0]}. Re-word the summary, reorder skills and bullets to lead with that angle; facts identical."
    if os.getenv("GEMINI_API_KEY"):
        return _need(gemini_json(sysmsg + "\n\n" + _json_spec(DAILY_TOOL), "Generate."), DAILY_TOOL)
    return claude(sysmsg, [{"type": "text", "text": "Generate."}], DAILY_TOOL) if os.getenv("ANTHROPIC_API_KEY") else _no_key()


# ---------- resume assembly ----------
def _terms_rank(item, terms):
    low = item.lower()
    return next((i for i, t in enumerate(terms) if t in low), 99)


def order_skills(terms=(), llm_items=None):
    """Return [(group, [items])] using only profile skills; llm order first, rest ranked by terms."""
    flat = [(g, s) for g, items in P["skills"].items() for s in items]
    norm = {s.lower(): (g, s) for g, s in flat}
    picked = []
    for it in llm_items or []:
        if it.lower() in norm and norm[it.lower()] not in picked:
            picked.append(norm[it.lower()])
    rest = sorted((x for x in flat if x not in picked), key=lambda x: _terms_rank(x[1], terms))
    groups = {}
    for g, s in picked + rest:
        groups.setdefault(g, []).append(s)
    return list(groups.items())


def pick_bullets(job, tag, jd=""):
    def score(b):
        t = b["t"].lower()
        s = 2 * (tag in b["tags"]) + sum(_has(k, jd) and _has(k, t) for k in HAVE)
        return s + (any(c.isdigit() for c in t) if tag == "best" else 0)
    return [b["t"] for b in sorted(job["bullets"], key=lambda b: -score(b))[: job["max_bullets"]]]


def build_resume(summary, skills, bullets_by_company):
    exp = []
    for j in P["experience"]:
        b = bullets_by_company.get(j["company"]) or pick_bullets(j, "best")
        exp.append({**{k: j[k] for k in ("title", "company", "location", "dates")}, "unit": j.get("unit"), "bullets": b[: j["max_bullets"]]})
    return {"summary": summary, "skills": skills, "experience": exp}


def from_llm(out):
    bc = {e["company"]: e["bullets"] for e in out["experience"]}
    return build_resume(out["summary"].strip(), order_skills((), out["skills"]), bc)


def to_text(r):
    L = [P["name"], f"{P['location']} | {P['email']} | {P['phone']} | {P['linkedin']}", "", "SUMMARY", r["summary"], "", "SKILLS"]
    L += [f"{g}: {', '.join(skill_items(i, g))}" for g, i in r["skills"]] + ["", "EXPERIENCE"]
    for j in r["experience"]:
        co = j["company"] + (f" ({j['unit']})" if j.get("unit") else "")
        L += [f"{j['title']}, {co} – {j['location']}    {j['dates']}"]
        for h, bl in groups(j):
            L += ([h] if h else []) + [f"• {b}" for b in bl]
        L += [""]
    e = P["education"][0]
    L += ["EDUCATION", f"{e['degree']} – {e['school']}    {e['dates']}", f"Score: {e['score']}"]
    return "\n".join(L)


def _arrows(t):
    return t  # keep the original arrows, as in the master resume


STORE = ("storefront", "banner", "placement", "pages", "ctr", "plato", "euclid", "reduced manual", "bounce")


def groups(j):
    """Flipkart bullets are shown under the same two sub-headings as the master resume."""
    if j["company"] != "Flipkart": return [(None, j["bullets"])]
    st_ = [b for b in j["bullets"] if any(k in b.lower() for k in STORE)]
    inf = [b for b in j["bullets"] if b not in st_]
    return [(h, g) for h, g in (("Influencer & Brand Marketing", inf), ("Storefront & Merchandising", st_)) if g]


def skill_items(items, group=""):
    if group == "Data & BI": return list(items)
    return [it if i == 0 or it == "Leadsquared" or not it[1:2].islower() else it[0].lower() + it[1:] for i, it in enumerate(items)]


def check(text, label="text"):
    """Flag numbers not present in profile."""
    text = re.sub(r"\d+-(?:minute|min|line|lines|word)", "", text)  # call length / blurb size, not claims
    bad = sorted(set(re.findall(r"\d+(?:\.\d+)?", text)) - PROFILE_NUMS)
    return [f"{label}: number(s) not in profile.json: {', '.join(bad)}"] if bad else []


def words(t): return len(t.split())


def _finish(out, meta, dry):
    r = from_llm(out)
    email_body = out["email_body"].strip()
    if P["name"] not in email_body[-120:]:
        email_body += "\n\nRegards,\n" + SIGNATURE
    w = []
    dropped = [s for s in out["skills"] if s.lower() not in {x.lower() for i in P["skills"].values() for x in i}]
    if dropped: w.append(f"Dropped skills not in profile: {', '.join(dropped)}")
    if len(r["summary"]) > 360: w.append(f"Summary is {len(r['summary'])} chars (target ≤330 for 3 lines)")
    if words(email_body) >= 130: w.append(f"Email is {words(email_body)} words (limit <130)")
    if len(out["linkedin_dm"]) >= 300: w.append(f"LinkedIn DM is {len(out['linkedin_dm'])} chars (limit <300)")
    if len(out["referral_dm"]) >= 400: w.append(f"Referral DM is {len(out['referral_dm'])} chars (limit <400)")
    blob = {"resume": to_text(r).split("EDUCATION")[0].split("SUMMARY", 1)[1], "email": email_body, "DM": out["linkedin_dm"], "referral DM": out["referral_dm"]}
    for k, v in blob.items(): w += check(v, k)
    return {"company": meta.get("company") or out["company"], "role": meta.get("role") or out["role"], "match_pct": out["match_pct"],
            "keywords": out["ats_keywords"], "matched": out["keywords_matched"], "gaps": out["gaps"], "add_if_true": out["add_if_true"],
            "resume": r, "email_subject": out["email_subject"], "email_body": email_body, "linkedin_dm": out["linkedin_dm"],
            "referral_dm": out["referral_dm"], "warnings": w, "dry": dry}


def dry_jd(jd_text, meta):
    """No-API estimate: keyword match from fixed lists, templated copy."""
    low = jd_text.lower()
    matched = [k for k in HAVE if _has(k, low)]
    gaps = [k for k in KNOWN_OTHER if _has(k, low)]
    co, role = meta.get("company") or "the company", meta.get("role") or "Data Analyst"
    terms = list(matched)
    name = meta.get("recruiter") or "Hiring Team"
    m = set(matched)
    hook = " and ".join([d for k, d in HOOKS if k in m][:2]) or "analytics and reporting"
    if m & {"funnel", "a/b"} or not m & {"mis", "automation", "reporting", "power bi", "tableau", "dashboard"}:
        proof = ("Flipkart Growth", "track funnel conversion and drop-offs across 200M+ users with SQL and Pandas", "funnel analytics across 200M+ users")
    elif m & {"mis", "automation", "reporting"}:
        proof = ("Flipkart Growth", "automated daily, weekly and monthly MIS with SQL, Pandas and Excel, freeing 30%+ analyst bandwidth", "MIS automation freeing 30%+ analyst bandwidth")
    elif m & {"power bi", "tableau", "dashboard"} and not m & {"funnel", "a/b"}:
        proof = ("LawSikho", "built Power BI and Tableau funnel dashboards, cutting executive reporting prep time by 40%", "BI dashboards cutting reporting prep by 40%")
    else:
        proof = ("Flipkart Growth", "track funnel conversion and drop-offs across 200M+ users with SQL and Pandas", "funnel analytics across 200M+ users")
    out = {"company": co, "role": role, "match_pct": round(100 * len(matched) / max(1, len(matched) + len(gaps))),
           "ats_keywords": (matched + gaps)[:10], "keywords_matched": matched, "gaps": gaps,
           "summary": SUMMARIES["best"],
           "skills": [s for _, items in order_skills(terms) for s in items],
           "experience": [{"company": j["company"], "bullets": pick_bullets(j, "best", jd_text)} for j in P["experience"]],
           "email_subject": f"{role} | {proof[2]} | {P['name']}",
           "email_body": f"Hi {name},\n\n{role} at {co} caught my eye: the focus on {hook} is what I work on every day.\n\nAt {proof[0]}, I {proof[1]}. My profile and resume are attached.\n\nHappy to walk you through my work on a quick 15-minute call this week.",
           "linkedin_dm": f"Hi {meta.get('recruiter') or 'there'}, the {role} role at {co} lines up with my work: I {proof[1]} ({proof[0]}). Would love a quick chat if you're still hiring.",
           "referral_dm": f"Hi, I'm a Data Analyst at Flipkart Growth (4+ yrs). I'm applying for {role} at {co}. Recent work: I {proof[1]} ({proof[0]}). Could you refer me or pass my resume to the hiring team? Happy to send my resume and a 3-line blurb. Thanks!",
           "add_if_true": ["Add if true: CTR/retention lift (%) from the Flipkart storefront changes?", "Add if true: number of A/B tests run or supported, and best lift?",
                           "Add if true: reports automated and hours saved per week behind the 30%+ bandwidth figure?"]}
    return out


def generate_jd(jd_text, images, meta, dry=False, pasted=None):
    out = parse_pasted(pasted) if pasted else dry_jd(jd_text, meta) if dry else ai_jd(jd_text, images, meta)
    return _finish(out, meta, dry)


def generate_daily(day=None, dry=False):
    d = day if day is not None else dt.date.today().weekday()
    angle = ANGLES[d]
    if dry:
        order = order_skills(angle[2])
        r = build_resume(SUMMARIES[angle[1]], order, {j["company"]: pick_bullets(j, angle[1]) for j in P["experience"]})
    else:
        r = from_llm(ai_daily(angle))
        r["skills"] = order_skills(angle[2], [s for _, i in r["skills"] for s in i])
    return angle, r, check(to_text(r).split("EDUCATION")[0].split("SUMMARY", 1)[1], "resume")


# ---------- render ----------
def _soffice_bin():
    return shutil.which("soffice") or shutil.which("libreoffice") or r"C:\Program Files\LibreOffice\program\soffice.exe"


def _soffice(args):
    prof = (Path(tempfile.gettempdir()) / "lo_resume_profile").as_uri()
    subprocess.run([_soffice_bin(), f"-env:UserInstallation={prof}", "--headless", *args], check=True, capture_output=True, timeout=120)


def _docx(r, path, margin):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Inches, Pt
    d = Document(); s = d.sections[0]
    s.page_width, s.page_height = Inches(8.27), Inches(11.69)
    s.left_margin = s.right_margin = Inches(0.5); s.top_margin = s.bottom_margin = Inches(margin)
    width = 8.27 - 1.0
    for st in (d.styles["Normal"], d.styles["List Bullet"]):
        st.font.name = "Calibri"; st.font.size = Pt(10)
        st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
        st.paragraph_format.space_after = Pt(0); st.paragraph_format.space_before = Pt(0); st.paragraph_format.line_spacing = 1.0

    def run(p, t, bold=False, italic=False, size=None):
        x = p.add_run(t); x.bold, x.italic = bold, italic
        if size: x.font.size = Pt(size)

    def link(p, text, url):
        rid = p.part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
        h = OxmlElement("w:hyperlink"); h.set(qn("r:id"), rid)
        rr = OxmlElement("w:r"); pr = OxmlElement("w:rPr")
        c = OxmlElement("w:color"); c.set(qn("w:val"), "0563C1"); u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
        pr.append(c); pr.append(u); rr.append(pr)
        t = OxmlElement("w:t"); t.text = text; t.set(qn("xml:space"), "preserve"); rr.append(t); h.append(rr); p._p.append(h)

    def head(t):
        p = d.add_paragraph()
        pPr = p._p.get_or_add_pPr(); bd = OxmlElement("w:pBdr"); bt = OxmlElement("w:bottom")
        for k, v in (("val", "single"), ("sz", "6"), ("space", "1"), ("color", "000000")): bt.set(qn("w:" + k), v)
        bd.append(bt); pPr.append(bd)
        p.paragraph_format.space_before = Pt(6); p.paragraph_format.space_after = Pt(3)
        run(p, t, bold=True, size=10.5)

    def line(left_bold, right=""):
        p = d.add_paragraph(); p.paragraph_format.space_before = Pt(3); p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.tab_stops.add_tab_stop(Inches(width), WD_TAB_ALIGNMENT.RIGHT)
        run(p, left_bold, bold=True)
        if right: run(p, "\t" + right)

    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; run(p, P["name"].upper(), bold=True, size=14)
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run(p, f"{P['location']} | "); link(p, P["email"], "mailto:" + P["email"]); run(p, f" | {P['phone']} | ")
    link(p, P["linkedin"], "https://" + P["linkedin"])
    head("SUMMARY"); d.add_paragraph(r["summary"])
    head("SKILLS")
    for g, items in r["skills"]:
        p = d.add_paragraph(); run(p, f"{g}: ", bold=True); run(p, ", ".join(skill_items(items, g)))
    head("EXPERIENCE")
    for j in r["experience"]:
        co = j["company"] + (f" ({j['unit']})" if j.get("unit") else "")
        line(f"{j['title']}, {co} – {j['location']}", j["dates"])
        for h, bl in groups(j):
            if h:
                p = d.add_paragraph(); p.paragraph_format.space_before = Pt(1); run(p, h, bold=True, italic=True)
            for b in bl:
                p = d.add_paragraph(style="List Bullet"); p.paragraph_format.left_indent = Inches(0.25); p.paragraph_format.first_line_indent = Inches(-0.17)
                p.add_run(b)
    e = P["education"][0]
    head("EDUCATION"); line(f"{e['degree']} – {e['school']}", e["dates"]); d.add_paragraph(f"Score: {e['score']}")
    d.save(path)


def render(r, stem, dated_copy=None):
    """Write DOCX+PDF to output/. Shrinks margins until 1 page. Returns (docx, pdf, warnings)."""
    from pypdf import PdfReader
    OUT.mkdir(exist_ok=True)
    docx, pdf = OUT / f"{stem}.docx", OUT / f"{stem}.pdf"
    pages = 0
    for m in (0.5, 0.45, 0.4, 0.35):
        _docx(r, docx, m); _soffice(["--convert-to", "pdf", "--outdir", str(OUT), str(docx)])
        pages = len(PdfReader(pdf).pages)
        if pages == 1: break
    w = [] if pages == 1 else [f"Resume is {pages} pages; trim content"]
    if dated_copy:
        for ext in ("docx", "pdf"): shutil.copy(OUT / f"{stem}.{ext}", OUT / f"{dated_copy}.{ext}")
    return docx, pdf, w


def file_stem(company):
    return f"Karunakarareddy_S_{re.sub(r'[^A-Za-z0-9]+', '', company or '') or 'General'}_{dt.date.today().isoformat()}"


# ---------- email ----------
def already_sent(to, role):
    if not LOG.exists(): return False
    with open(LOG, newline="", encoding="utf-8") as f:
        return any(r["recipient"].lower() == to.lower() and r["role"].lower() == role.lower() for r in csv.DictReader(f))


def send_email(to, subject, body, pdf_path, company, role):
    user, pw = os.getenv("GMAIL_USER"), os.getenv("GMAIL_APP_PASSWORD")
    if not (user and pw): raise RuntimeError("GMAIL_USER / GMAIL_APP_PASSWORD missing in .env")
    if already_sent(to, role): raise RuntimeError(f"Already sent to {to} for role '{role}'")
    m = EmailMessage()
    m["From"], m["To"], m["Cc"], m["Subject"] = user, to, user, subject
    m.set_content(body)
    m.add_attachment(Path(pdf_path).read_bytes(), maintype="application", subtype="pdf", filename=Path(pdf_path).name)
    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as s:
        s.login(user, pw.replace(" ", "")); s.send_message(m, to_addrs=[to, user])
    new = not LOG.exists()
    with open(LOG, "a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if new: w.writerow(["date", "company", "role", "recipient"])
        w.writerow([dt.date.today().isoformat(), company, role, to])


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Generate a tailored resume from a JD file")
    ap.add_argument("--jd", required=True); ap.add_argument("--dry", action="store_true")
    ap.add_argument("--company", default=""); ap.add_argument("--role", default=""); ap.add_argument("--recruiter", default="")
    a = ap.parse_args()
    text, imgs = read_jd(a.jd, Path(a.jd).read_bytes()) if a.jd.lower().endswith((".pdf", ".docx", ".doc", ".png", ".jpg", ".jpeg")) else (Path(a.jd).read_text(encoding="utf-8"), [])
    res = generate_jd(text, imgs, vars(a), a.dry)
    _, pdf, w = render(res["resume"], file_stem(res["company"]))
    print(json.dumps({k: res[k] for k in ("company", "role", "match_pct", "keywords", "matched", "gaps", "warnings")}, indent=1))
    print("\n--- RESUME ---\n" + to_text(res["resume"]))
    print(f"\n--- EMAIL ({words(res['email_body'])} words) ---\nSubject: {res['email_subject']}\n{res['email_body']}")
    print(f"\n--- DM ({len(res['linkedin_dm'])}) ---\n{res['linkedin_dm']}\n--- REFERRAL ({len(res['referral_dm'])}) ---\n{res['referral_dm']}")
    print("\nPDF:", pdf, w or "(1 page)")
