# Resume Autopilot

Local Streamlit app: JD in, tailored resume PDF + email + LinkedIn DM out. Nothing is sent without your click.

## Setup
1. Python 3.10+ and LibreOffice (PDF export; Calibri falls back to the metric-identical Carlito if not installed).
   - Windows: install LibreOffice, default path is auto-detected.
   - macOS: `brew install --cask libreoffice` (add `soffice` to PATH: `ln -s /Applications/LibreOffice.app/Contents/MacOS/soffice /usr/local/bin/soffice`)
   - Linux: `sudo apt install libreoffice-writer fonts-crosextra-carlito`
2. `pip install -r requirements.txt`
3. `cp .env.example .env` and fill in:
   - `ANTHROPIC_API_KEY`: https://console.anthropic.com > API Keys.
   - `MODEL`: any Claude model ID your key can use.
   - `GMAIL_USER`: your Gmail address.
   - `GMAIL_APP_PASSWORD`: Google Account > Security > turn on 2-Step Verification > search "App passwords" > create one named "Resume Autopilot" > paste the 16 characters.
4. `streamlit run app.py`

## Use
- **JD Tailor**: upload/paste JD, fill company and role, Generate. Review match %, gaps, resume, edit email/DMs. To send: fill recruiter email, tick "I reviewed this", Send Email (PDF attached, Cc you, logged to `sent_log.csv`, same recipient + role is blocked a second time). LinkedIn DM is copy-only.
- **Daily Refresh**: general resume, angle rotates by weekday.
- `profile.json` is the only fact source. Edit it when your facts change. Skills in the resume are filtered to those listed in it; numbers not in it are flagged as warnings.

## CLI / dry mode (no API call)
```
python core.py --jd sample_jd.txt --dry --company "Acme Retail" --role "Data Analyst"
python daily.py --dry            # today's angle
python daily.py --dry --day 4    # force a weekday (0=Mon)
python daily.py                  # real run (uses API)
```
Outputs go to `output/`: `Karunakarareddy_S_Resume_LATEST.pdf` plus a dated copy.

## Schedule daily at 8:00
Cron (Linux/macOS), `crontab -e`:
```
0 8 * * * cd /path/to/resume-autopilot && /usr/bin/python3 daily.py >> output/daily.log 2>&1
```
Windows Task Scheduler (run in cmd):
```
schtasks /create /tn "ResumeDaily" /sc daily /st 08:00 /tr "cmd /c cd /d C:\path\to\resume-autopilot && python daily.py >> output\daily.log 2>&1"
```
The machine must be on at that time; keep `.env` out of version control.
