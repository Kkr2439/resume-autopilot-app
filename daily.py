"""Daily refresh: python daily.py [--dry] [--day 0-6]  (0=Mon). Writes output/Karunakarareddy_S_Resume_LATEST.pdf + dated copy."""
import argparse, datetime as dt, json
import core

STATE = core.OUT / "last_daily.json"


def run_daily(dry=False, day=None):
    day = dt.date.today().weekday() if day is None else day
    angle, r, warns = core.generate_daily(day, dry)
    sig = {"angle": angle[0], "summary": r["summary"], "skills": [s for _, i in r["skills"] for s in i][:3],
           "lead": core._arrows(r["experience"][0]["bullets"][0])}
    prev = json.loads(STATE.read_text()) if STATE.exists() else None
    today = dt.date.today()
    if prev == sig:
        change = "No change vs last version."
    else:
        change = (f"Updated {today.isoformat()} ({today.strftime('%a')}): lead angle = {angle[0]}; summary re-worded; "
                  f"skills now lead with {', '.join(sig['skills'])}; top Flipkart bullet: \"{' '.join(sig['lead'].split()[:8])}...\"")
    docx, pdf, w = core.render(r, "Karunakarareddy_S_Resume_LATEST", f"Karunakarareddy_S_Resume_{today.isoformat()}")
    STATE.write_text(json.dumps(sig))
    return {"angle": angle[0], "resume": r, "pdf": pdf, "docx": docx, "change": change, "warnings": warns + w}


if __name__ == "__main__":
    ap = argparse.ArgumentParser(); ap.add_argument("--dry", action="store_true"); ap.add_argument("--day", type=int, choices=range(7))
    a = ap.parse_args()
    res = run_daily(a.dry, a.day)
    print(res["change"]); print("Saved:", res["pdf"])
    for x in res["warnings"]: print("WARN:", x)
