import streamlit as st
import os
import json
import requests
import hashlib
import base64
from datetime import datetime, timedelta
import pandas as pd
import io

from oiq_engine import (
    REQUIRED_COLS,
    analyze_dataframe,
    build_excel,
    build_html,
    build_pptx,
    check_required,
    map_columns,
    top_phrase,
)

st.set_page_config(
    page_title="OffensiveIQ — Defensive Tendency Analysis",
    page_icon="🏈",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# --- Access Gate (self-service signup + entitlement check) ---------------------------------
_GH_TOKEN = os.environ.get("GITHUB_TOKEN", "")
_GH_REPO = os.environ.get("GITHUB_REPO", "")
_GH_API = f"https://api.github.com/repos/{_GH_REPO}/contents/customers.json"

_SUPABASE_URL = os.environ.get("SUPABASE_URL", "")
_SUPABASE_SERVICE_KEY = os.environ.get("SUPABASE_SERVICE_KEY", "")
_ALLOWED_PLANS = ["Offensive IQ", "Founders Plan", "Standard Plan", "Team Plan"]

_SMTP_HOST = os.environ.get("SMTP_HOST", "")
_SMTP_PORT = int(os.environ.get("SMTP_PORT", "587") or "587")
_SMTP_USER = os.environ.get("SMTP_USER", "")
_SMTP_PASSWORD = os.environ.get("SMTP_PASSWORD", "")
_SMTP_FROM = os.environ.get("SMTP_FROM", _SMTP_USER)

def _gh_headers():
    return {"Authorization": f"token {_GH_TOKEN}", "Accept": "application/vnd.github+json"}

def _load_customers():
    """Load all customer records from Supabase. Returns (customers_dict, None)."""
    if not (_SUPABASE_URL and _SUPABASE_SERVICE_KEY):
        return {}, None
    try:
        r = requests.get(
            f"{_SUPABASE_URL}/rest/v1/accounts",
            headers={
                "apikey": _SUPABASE_SERVICE_KEY,
                "Authorization": f"Bearer {_SUPABASE_SERVICE_KEY}",
            },
            timeout=10,
        )
        if r.status_code != 200:
            return {}, None
        rows = r.json()
        customers = {}
        for row in rows:
            username = row.get("username")
            if not username:
                continue
            customers[username] = {
                "salt": row.get("salt"),
                "hash": row.get("hash"),
                "email": row.get("email"),
                "reset_hash": row.get("reset_hash"),
                "reset_salt": row.get("reset_salt"),
                "reset_expires": row.get("reset_expires"),
            }
        return customers, None
    except Exception:
        return {}, None


def _save_customers(customers, sha):
    """Upsert all customer records into Supabase. sha is unused; kept for call-site compatibility."""
    if not (_SUPABASE_URL and _SUPABASE_SERVICE_KEY):
        return False
    try:
        rows = []
        for username, rec in customers.items():
            rows.append({
                "username": username,
                "salt": rec.get("salt"),
                "hash": rec.get("hash"),
                "email": rec.get("email"),
                "reset_hash": rec.get("reset_hash"),
                "reset_salt": rec.get("reset_salt"),
                "reset_expires": rec.get("reset_expires"),
            })
        r = requests.post(
            f"{_SUPABASE_URL}/rest/v1/accounts?on_conflict=username",
            headers={
                "apikey": _SUPABASE_SERVICE_KEY,
                "Authorization": f"Bearer {_SUPABASE_SERVICE_KEY}",
                "Content-Type": "application/json",
                "Prefer": "resolution=merge-duplicates",
            },
            json=rows,
            timeout=10,
        )
        return r.status_code in (200, 201, 204)
    except Exception:
        return False


def _hash_pw(password, salt_hex):
    salt = bytes.fromhex(salt_hex)
    return hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 100000).hex()

def _check_entitlement(email):
    """True only if this email has an ACTIVE row in Supabase entitlements
    with a plan_name in _ALLOWED_PLANS. Fails closed on any error."""
    if not (_SUPABASE_URL and _SUPABASE_SERVICE_KEY and email):
        return False
    try:
        plans_filter = ",".join(_ALLOWED_PLANS)
        url = (
            f"{_SUPABASE_URL}/rest/v1/entitlements"
            f"?email=eq.{email.strip().lower()}"
            f"&status=eq.active"
            f"&plan_name=in.({plans_filter})"
            f"&select=id"
        )
        r = requests.get(
            url,
            headers={"apikey": _SUPABASE_SERVICE_KEY, "Authorization": f"Bearer {_SUPABASE_SERVICE_KEY}"},
            timeout=10,
        )
        return r.status_code == 200 and len(r.json()) > 0
    except Exception:
        return False

def _check_team_access(email):
    """True if this email is an active team member under someone with an active Founders Plan."""
    if not (_SUPABASE_URL and _SUPABASE_SERVICE_KEY and email):
        return False
    try:
        url = (
            f"{_SUPABASE_URL}/rest/v1/team_members"
            f"?member_email=eq.{email.strip().lower()}"
            f"&status=eq.active"
            f"&select=owner_email"
        )
        r = requests.get(
            url,
            headers={"apikey": _SUPABASE_SERVICE_KEY, "Authorization": f"Bearer {_SUPABASE_SERVICE_KEY}"},
            timeout=10,
        )
        if r.status_code != 200:
            return False
        rows = r.json()
        if not rows:
            return False
        owner_email = rows[0].get("owner_email", "")
        if not owner_email:
            return False
        url2 = (
            f"{_SUPABASE_URL}/rest/v1/entitlements"
            f"?email=eq.{owner_email.strip().lower()}"
            f"&status=eq.active"
            f"&plan_name=in.(Founders Plan,Standard Plan)"
            f"&select=id"
        )
        r2 = requests.get(
            url2,
            headers={"apikey": _SUPABASE_SERVICE_KEY, "Authorization": f"Bearer {_SUPABASE_SERVICE_KEY}"},
            timeout=10,
        )
        return r2.status_code == 200 and len(r2.json()) > 0
    except Exception:
        return False


def _has_access(email):
    """True if this email has its own active entitlement OR is an active team member under a Founders Plan owner."""
    return _check_entitlement(email) or _check_team_access(email)

def _send_email(to_addr, subject, body):
    if not (_SMTP_HOST and _SMTP_USER and _SMTP_PASSWORD):
        return False
    try:
        import smtplib
        from email.mime.text import MIMEText
        msg = MIMEText(body)
        msg["Subject"] = subject
        msg["From"] = _SMTP_FROM
        msg["To"] = to_addr
        with smtplib.SMTP(_SMTP_HOST, _SMTP_PORT, timeout=10) as server:
            server.starttls()
            server.login(_SMTP_USER, _SMTP_PASSWORD)
            server.sendmail(_SMTP_FROM, [to_addr], msg.as_string())
        return True
    except Exception:
        return False

def _get_query_token():
    try:
        return st.query_params.get("token")
    except Exception:
        pass
    try:
        params = st.experimental_get_query_params()
        vals = params.get("token")
        return vals[0] if vals else None
    except Exception:
        return None
def _try_sso_login():
    if st.session_state.get("_sso_checked"):
        return
    st.session_state["_sso_checked"] = True
    token = _get_query_token()
    if not token:
        return
    try:
        resp = requests.post(
            "https://tscwyaphfadvvwdsrdbv.supabase.co/functions/v1/verify-launch-token",
            json={"token": token},
            timeout=10,
        )
        data = resp.json()
    except Exception:
        return
    if data.get("valid") and "offensiveiq" in (data.get("products") or []):
        st.session_state["_pw_ok"] = True
        st.session_state["_user_email"] = (data.get("email") or "").strip().lower()
        st.rerun()
def _check_password():
    _try_sso_login()
    if st.session_state.get("_pw_ok"):
        return True

    st.markdown("### 🔒 OffensiveIQ Access")
    st.error("We couldn't verify your access. Please launch OffensiveIQ from your Coach's Cut account instead of visiting this link directly.")
    st.markdown("[Go to Coach's Cut](https://www.coachscut.com)")
    return False

if not _check_password():
    st.stop()

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Barlow+Condensed:wght@700;800;900&family=Barlow:wght@400;500;600&family=Share+Tech+Mono&display=swap');
html,body,[class*="css"]{font-family:'Barlow',sans-serif;background-color:#0a1628;color:#f0ede8;}
.stApp{background-color:#0a1628;}
[data-testid="stMarkdownContainer"], [data-testid="stMarkdownContainer"] * { color: #f0ede8 !important; }
.main-title{font-family:'Barlow Condensed',sans-serif;font-weight:900;font-size:64px;line-height:.95;text-transform:uppercase;color:#f0ede8;margin-bottom:8px;}
.stButton>button{background:#1a5276!important;color:#f0ede8!important;border:none!important;font-family:'Barlow Condensed',sans-serif!important;font-weight:700!important;font-size:16px!important;letter-spacing:.1em!important;text-transform:uppercase!important;padding:12px 32px!important;border-radius:0!important;width:100%!important;}
.stButton>button:hover{background:#154360!important;}
.stDownloadButton>button{background:#0e7060!important;color:#f0ede8!important;border:none!important;font-family:'Barlow Condensed',sans-serif!important;font-weight:700!important;font-size:14px!important;letter-spacing:.08em!important;text-transform:uppercase!important;border-radius:0!important;width:100%!important;}
[data-testid="stAlertContainer"]{background:#1e2d3d!important;border:1px solid rgba(240,237,232,0.25)!important;}
[data-testid="stAlertContainer"] *{color:#f0ede8!important;}
[data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] *{color:rgba(240,237,232,.85)!important;}
.oiq-card{background:#1e2d3d;border:1px solid rgba(240,237,232,.16);padding:12px 14px;min-height:92px;}
.oiq-card .lbl{font-size:12px;letter-spacing:.08em;text-transform:uppercase;color:rgba(240,237,232,.75)!important;}
.oiq-card .val{font-size:20px;font-weight:700;color:#f0ede8!important;line-height:1.25;margin-top:6px;word-break:break-word;}
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="main-title">Offensive<span style="color:#1a5276">IQ</span></div>', unsafe_allow_html=True)
st.markdown('<div style="font-size:16px;color:rgba(240,237,232,.55);margin-bottom:24px;font-weight:300">Scout the next opponent\'s defense. Upload film of them playing other teams. The report tells you who they are, what you will see, and where to start the call sheet.</div>', unsafe_allow_html=True)

st.info("Tag DEF FRONT, COVERAGE, and BLITZ while you watch. A blank BLITZ cell counts as no pressure.")

with st.expander("What Hudl columns do I need?", expanded=False):
    st.markdown(
        """
**Must have:** play type, yard line, down, distance, and yards gained.

**Who they are:** DEF FRONT, COVERAGE, and BLITZ. FRONT, COV, and PRESSURE also work.

**Game plan details:** formation, personnel, motion, play name, direction, hash.

**Nice to have:** quarter, result, gap, pass zone, protection.

Play action and screen count as pass. RPO is kept as RPO. Punts and kicks are skipped, and the report tells you how many.
        """
    )

st.divider()
col1, col2, col3 = st.columns(3)
with col1:
    opp = st.text_input("Opponent Name", placeholder="e.g. Lincoln High School")
with col2:
    week = st.text_input("Week", placeholder="e.g. 3")
with col3:
    date = st.text_input("Game Date", placeholder="e.g. Sept 5, 2026")

st.markdown("**Presentation Colors** — used for your scouting PowerPoint")
cc1, cc2 = st.columns(2)
with cc1:
    team_primary = st.color_picker("Primary (headers/titles)", "#1A5276")
with cc2:
    team_accent = st.color_picker("Accent (highlights)", "#C9A227")

st.markdown("---")
uploaded = st.file_uploader(
    "Upload Hudl Playlist Export (.xlsx or .csv)",
    type=["xlsx", "xls", "csv"],
    help="Export your playlist from Hudl as Excel or CSV and upload here.",
)

if uploaded and st.button("⚡ RUN ANALYSIS"):
    with st.spinner("Building the game-plan report..."):
        try:
            # keep_default_na=False so a coach tag of None (no pressure) stays a tag.
            if uploaded.name.lower().endswith(".csv"):
                df = pd.read_csv(uploaded, keep_default_na=False)
            else:
                df = pd.read_excel(uploaded, keep_default_na=False)

            df_mapped, matched, missing = map_columns(df)
            with st.expander("Column mapping — what we found in your file"):
                st.write("**Matched:** " + (", ".join(matched.keys()) if matched else "none"))
                if missing:
                    st.info("Not found (those sections will say what to tag): " + ", ".join(missing))

            req_missing = check_required(matched)
            if req_missing:
                st.error("Your file is missing required column(s): " + ", ".join(req_missing))
                st.info(
                    "These are needed to analyze anything. Check that your Hudl export includes "
                    "Play Type, Yard Line, Down, and Distance — then re-export and try again."
                )
                st.stop()

            opp_name = opp or "Opponent"
            report = analyze_dataframe(df, opp_name, week, date)
            plays = report["plays"]
            if len(plays) == 0:
                st.error("No usable plays found in this file.")
                if report["load"].get("skip_counts"):
                    st.info("Skipped: " + "; ".join(f"{k}: {v}" for k, v in report["load"]["skip_counts"].items()))
                st.info(
                    "Common causes: PLAY TYPE is not a run or pass, or YARD LN is blank or in a format we could not read."
                )
            else:
                excel_bytes = build_excel(report)
                html_bytes = build_html(report).encode("utf-8")
                pptx_bytes = build_pptx(report, team_primary, team_accent)

                ov = report["overview"]
                pr = report["pressure"]
                tags = report["tags"]

                st.success(f"Analysis complete — {ov['n']} snaps used")
                if report["load"].get("skipped"):
                    st.warning(
                        f"{report['load']['skipped']} of {report['load']['raw_rows']} rows were skipped. "
                        + "; ".join(f"{k}: {v}" for k, v in report["load"]["skip_counts"].items())
                    )
                if ov["n"] < 8:
                    st.warning("Fewer than 8 snaps. Too few to call a tendency.")

                st.caption(
                    "This film is their defense playing other teams. Yards belong to those other offenses, not to us. "
                    "Offense won the down means a run or pass gained enough to stay on schedule: "
                    "A first down always counts as a won down. Otherwise: 40% of the distance on 1st down, 60% on 2nd down, and all of it on 3rd or 4th. "
                    "Inside the 10, distance is the yards to go, or the yards to the goal line if that is shorter. A touchdown always counts."
                )

                cards = [
                    ("Snaps used", str(ov["n"])),
                    ("Base front", top_phrase(plays, "front") if tags["front"] else "Tag DEF FRONT"),
                    ("Base coverage", top_phrase(plays, "cov") if tags["coverage"] else "Tag COVERAGE"),
                    ("Pressure", pr["phrase"] if report.get("pressure_ok") else "—"),
                    ("Offense won the down", "—" if ov["success"] is None else f"{ov['success']}% ({ov['won']} of {ov['won_n']})"),
                ]
                cols = st.columns(5)
                for col, (lbl, val) in zip(cols, cards):
                    col.markdown(
                        f'<div class="oiq-card"><div class="lbl">{lbl}</div><div class="val">{val}</div></div>',
                        unsafe_allow_html=True,
                    )

                st.markdown("### Findings farthest from their normal")
                for sentence in report["takeaways"]:
                    st.markdown(f"**{sentence}**")
                if report.get("pressure_note"):
                    st.info(report["pressure_note"])
                for note in report.get("game_notes") or []:
                    st.info(note)
                for note in report["notes"]:
                    st.info(note)

                st.divider()
                st.markdown("### Download Your Reports")
                st.caption("Start with sheet 1, Game Plan Summary. Print it landscape.")
                d1, d2, d3 = st.columns(3)
                fname = (opp_name + "_" if opp_name else "") + (f"Week{week}_" if week else "") + "OffensiveIQ"
                with d1:
                    st.download_button(
                        "Excel Workbook",
                        data=excel_bytes,
                        file_name=f"{fname}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                with d2:
                    st.download_button(
                        "HTML Report",
                        data=html_bytes,
                        file_name=f"{fname}_Report.html",
                        mime="text/html",
                    )
                with d3:
                    st.download_button(
                        "Scouting Presentation",
                        data=pptx_bytes,
                        file_name=f"{fname}_Scouting.pptx",
                        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    )

                st.divider()
                st.markdown("### Situations")
                sit_rows = []
                for row in report["situations"]:
                    if not row["n"]:
                        continue
                    sit_rows.append({
                        "Situation": row["name"] + (" · small sample" if row["n"] < 8 else ""),
                        "Snaps": row["n"],
                        "Front": row["front"],
                        "Coverage": row["cov"],
                        "Pressure": row["pressure"]["phrase"],
                        "Yards / play": row["ypp"],
                        "Offense won the down": (
                            "—" if row["success"] is None else f"{row['success']}% ({row['won']} of {row['won_n']})"
                        ),
                    })
                st.dataframe(pd.DataFrame(sit_rows), use_container_width=True, hide_index=True)

                if report["tells"]:
                    st.markdown("### Predictable looks")
                    for t in report["tells"][:8]:
                        st.markdown(f"- {t['phrase']}")

        except Exception:
            import traceback
            st.error("Something went wrong reading this file — it may be formatted differently than expected.")
            st.info(
                "Check that this is a Hudl playlist export. If it looks right, send the file and the "
                "details below to support so it can be fixed."
            )
            with st.expander("Technical details"):
                st.code(traceback.format_exc())
            st.info("Make sure this is a Hudl playlist export with PLAY TYPE, YARD LN, OFF FORM, DN, DIST, HASH columns.")

st.divider()
st.markdown(
    '<div style="font-family:Share Tech Mono,monospace;font-size:10px;color:rgba(240,237,232,.25);text-align:center;padding:20px 0">© 2026 OFFENSIVEIQ · BUILT FOR OFFENSIVE COORDINATORS</div>',
    unsafe_allow_html=True,
)
