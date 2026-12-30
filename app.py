import json
import streamlit as st
import streamlit.components.v1 as components
import core, daily

st.set_page_config(page_title="Resume Autopilot", layout="wide")
st.title("Resume Autopilot")
tab_jd, tab_daily = st.tabs(["JD Tailor", "Daily Refresh"])


def copy_button(text, label):
    components.html(f"""<button id=b style="padding:6px 14px;cursor:pointer">{label}</button><span id=m style="margin-left:8px;font:13px sans-serif"></span>
<script>const t={json.dumps(text)};b.onclick=async()=>{{try{{await navigator.clipboard.writeText(t)}}catch(e){{const a=document.createElement('textarea');a.value=t;document.body.appendChild(a);a.select();document.execCommand('copy');a.remove()}}m.textContent='Copied'}}</script>""", height=45)


def dl(label, path, mime, key):
    st.download_button(label, open(path, "rb").read(), file_name=path.name, mime=mime, key=key)


PDF, DOCX = "application/pdf", "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

with tab_jd:
    c1, c2 = st.columns(2)
    up = c1.file_uploader("Job description (PDF, DOCX, DOC, PNG, JPG)", type=["pdf", "docx", "doc", "png", "jpg", "jpeg"])
    pasted = c1.text_area("...or paste JD text", height=180)
    recruiter_email = c2.text_input("Recruiter email (optional until sending)")
    recruiter = c2.text_input("Recruiter name")
    company = c2.text_input("Company")
    role = c2.text_input("Role")
    dry = c2.checkbox("Dry run (no API call; estimates only; sending disabled)")
    c2.caption(f"AI provider: {core.provider()}")
    manual = c2.checkbox("No API key: use free claude.ai manually (copy prompt, paste reply)")
    reply = ""
    if manual and not dry:
        text0 = (pasted or "").strip()
        st.info("1) Copy the prompt below into claude.ai (attach the JD file there if it is a PDF/image and leave the paste box empty). 2) Paste Claude's JSON reply here. 3) Click Generate.")
        st.code(core.manual_prompt(text0, {"company": company, "role": role, "recruiter": recruiter}), language=None)
        reply = st.text_area("Claude's JSON reply", height=160)

    if st.button("Generate", type="primary"):
        try:
            text, imgs = core.read_jd(up.name, up.getvalue()) if up else ("", [])
            text = (pasted + "\n" + text).strip()
            if not (text or imgs or reply): st.error("Upload or paste a JD first."); st.stop()
            if manual and not dry and not reply.strip(): st.error("Paste Claude's JSON reply first."); st.stop()
            with st.spinner("Generating..."):
                res = core.generate_jd(text, imgs, {"company": company, "role": role, "recruiter": recruiter}, dry, reply.strip() or None)
                _, pdf, w = core.render(res["resume"], core.file_stem(res["company"]))
            res["warnings"] += w
            st.session_state.update(res=res, pdf=pdf, docx=pdf.with_suffix(".docx"), to=recruiter_email,
                                    subj=res["email_subject"], body=res["email_body"], dm=res["linkedin_dm"], ref=res["referral_dm"])
        except Exception as e:
            st.error(f"Generation failed: {e}")

    res = st.session_state.get("res")
    if res:
        a, b, c = st.columns([1, 2, 2])
        a.metric("JD match" + (" (dry estimate)" if res["dry"] else ""), f"{res['match_pct']}%")
        b.markdown("**ATS keywords matched**\n\n" + (", ".join(res["matched"]) or "-"))
        c.markdown("**Gaps (not in resume)**\n\n" + (", ".join(res["gaps"]) or "-"))
        for w in res["warnings"]: st.warning(w)
        with st.expander("Add if true (metrics that would strengthen the resume)"):
            for q in res["add_if_true"]: st.write("- " + q)
        st.subheader("Resume preview")
        st.text(core.to_text(res["resume"]))
        d1, d2, _ = st.columns([1, 1, 4])
        with d1: dl("Download Resume (PDF)", st.session_state["pdf"], PDF, "dlp")
        with d2: dl("Download Resume (DOCX)", st.session_state["docx"], DOCX, "dld")

        st.subheader("Email")
        st.text_input("Subject", key="subj")
        st.text_area("Body", key="body", height=260)
        st.caption(f"{core.words(st.session_state['body'])} words (limit <130)")
        st.text_input("Recruiter email", key="to")
        ok = st.checkbox("I reviewed this")
        if st.button("Send Email"):
            to = st.session_state["to"].strip()
            if res["dry"]: st.error("Dry-run results cannot be sent. Regenerate without dry run.")
            elif not to: st.error("Recruiter email is required.")
            elif not ok: st.error("Tick 'I reviewed this' first.")
            else:
                try:
                    core.send_email(to, st.session_state["subj"], st.session_state["body"], st.session_state["pdf"], res["company"], res["role"])
                    st.success(f"Sent to {to} (Cc: you). Logged in sent_log.csv.")
                except Exception as e:
                    st.error(f"Send failed: {e}")

        st.subheader("LinkedIn DM (paste manually)")
        st.text_area("DM", key="dm", height=110, label_visibility="collapsed")
        st.caption(f"{len(st.session_state['dm'])} chars (limit <300)")
        copy_button(st.session_state["dm"], "Copy LinkedIn DM")
        st.subheader("Referral-request DM")
        st.text_area("Referral", key="ref", height=130, label_visibility="collapsed")
        st.caption(f"{len(st.session_state['ref'])} chars (limit <400)")
        copy_button(st.session_state["ref"], "Copy Referral DM")

with tab_daily:
    st.write("General Data Analyst resume, lead angle rotates by weekday. Saves to `output/`.")
    ddry = st.checkbox("Dry run (no API call)", key="ddry")
    if st.button("Generate today's resume"):
        try:
            with st.spinner("Generating..."):
                st.session_state["daily"] = daily.run_daily(ddry)
        except Exception as e:
            st.error(f"Failed: {e}")
    r = st.session_state.get("daily")
    if r:
        st.success(r["change"])
        for w in r["warnings"]: st.warning(w)
        st.text(core.to_text(r["resume"]))
        dl("Download LATEST (PDF)", r["pdf"], PDF, "dp2"); dl("Download LATEST (DOCX)", r["docx"], DOCX, "dd2")
