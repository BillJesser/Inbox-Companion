#!/usr/bin/env python3
"""
Inbox Companion (Together AI REST ➜ Gmail SMTP, HTML-only)
- Auth with Microsoft Graph (device code)
- Fetch emails
- Classify each with Together AI (JSON response)
- Email a single HTML summary to your Outlook address (fetched from Graph /me)
"""

import os, sys

# ---- add vendored packages to path (folder name: python_lib) ----
sys.path.append(os.path.join(os.path.dirname(__file__), "python_lib"))

import re, json, html, time, smtplib, requests, msal
from email.message import EmailMessage
import urllib.request, urllib.error  # REST call to Together

# =========================
# Microsoft Graph
# =========================
CLIENT_ID = os.environ.get("CLIENT_ID")
AUTHORITY = os.environ.get("AUTHORITY")
# Add User.Read so we can call /me and get your mailbox address
SCOPES    = os.environ.get("SCOPES").split(",") if os.environ.get("SCOPES") else ["User.Read","Mail.Read"]
REQUEST_TIMEOUT_S = int(os.environ.get("REQUEST_TIMEOUT_S", "30"))

# =========================
# Together AI (REST)
# =========================
TOGETHER_API_KEY = os.environ.get("TOGETHER_API_KEY")            # ← your Together API key
TOGETHER_MODEL   = os.environ.get("TOGETHER_MODEL", "openai/gpt-oss-20b")  # or e.g. "meta-llama/Meta-Llama-3.1-8B-Instruct-Turbo"
TOGETHER_API_URL = "https://api.together.xyz/v1/chat/completions"
TEMPERATURE      = float(os.environ.get("TEMPERATURE", "0.0"))
MAX_TOKENS       = int(os.environ.get("MAX_TOKENS", "128"))
TOGETHER_UA      = os.environ.get("TOGETHER_UA", "python-urllib/3.x (+https://python.org)")

# =========================
# Gmail SMTP (hardcoded)
# =========================
SMTP_HOST   = os.environ.get("SMTP_HOST")
SMTP_PORT   = int(os.environ.get("SMTP_PORT", 587))                     # STARTTLS
SMTP_USER   = os.environ.get("SMTP_USER")         # your Gmail address
SMTP_PASS   = os.environ.get("SMTP_PASS")     # Gmail App Password (not your normal password)
FROM_EMAIL  = os.environ.get("FROM_EMAIL")         # from address (usually same as SMTP_USER)
SMTP_STARTTLS = os.environ.get("SMTP_STARTTLS", "true").lower() != "false"
SEND_ONLY_IF_TASKS = os.environ.get("SEND_ONLY_IF_TASKS", "false").lower() == "true"

def log(msg: str): print(msg, flush=True)

def strip_html(content: str) -> str:
    if not content: return ""
    s = html.unescape(content)
    s = re.sub(r"<[^>]+>", " ", s)
    return re.sub(r"\s+", " ", s).strip()

# -------------------------
# Graph helpers
# -------------------------
def get_access_token():
    log("[1/7] Starting Microsoft device flow authentication...")
    app  = msal.PublicClientApplication(CLIENT_ID, authority=AUTHORITY)
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        raise RuntimeError("Failed to start device flow (no user_code).")
    log(f"[2/7] Visit {flow['verification_uri']} and enter code: {flow['user_code']}")
    result = app.acquire_token_by_device_flow(flow)
    if "access_token" in result:
        log("[3/7] Access token acquired.")
        return result["access_token"]
    raise RuntimeError(f"Auth error: {result}")

def get_my_outlook_address(token: str) -> str:
    """Get your primary mailbox address from Graph (/me)."""
    headers = {"Authorization": f"Bearer {token}"}
    url = "https://graph.microsoft.com/v1.0/me?$select=mail,userPrincipalName"
    resp = requests.get(url, headers=headers, timeout=REQUEST_TIMEOUT_S)
    resp.raise_for_status()
    data = resp.json()
    # 'mail' is the primary SMTP address; fallback to UPN if mail is null
    return (data.get("mail") or data.get("userPrincipalName") or "").strip()

def get_emails(token, top=1000, start_date=None, end_date=None):
    log("[4/7] Fetching emails from Microsoft Graph...")
    headers = {"Authorization": f"Bearer {token}"}
    url     = "https://graph.microsoft.com/v1.0/me/messages"
    params  = {"$select": "subject,receivedDateTime,from,body", "$top": top}
    if start_date and end_date:
        params["$filter"] = f"receivedDateTime ge {start_date} and receivedDateTime le {end_date}"
    resp = requests.get(url, headers=headers, params=params, timeout=REQUEST_TIMEOUT_S)
    resp.raise_for_status()
    items = resp.json().get("value", [])
    log(f"[5/7] Received {len(items)} emails.")
    return items

# -------------------------
# Together AI (REST)
# -------------------------
def _normalize_key(k: str | None) -> str:
    if not k: return ""
    k = k.strip().strip('"').strip("'")
    if k.lower().startswith("bearer "):
        k = k[7:].strip()
    return k

def scan_for_tasks_together(email_body: str) -> dict:
    """
    Uses Together AI REST to classify an email.
    STRICT: actionable=True only if we can parse JSON with actionable:true.
    Otherwise returns actionable=False.
    """
    api_key = _normalize_key(TOGETHER_API_KEY)
    if not api_key:
        log("    ! Together error: missing TOGETHER_API_KEY")
        return {"actionable": False, "summary": ""}

    cleaned = strip_html(email_body)

    system = (
        "You are a classifier that ONLY returns compact JSON.\n"
        'Schema: {"actionable": <bool>, "summary": <string>}.\n'
        "Rules:\n"
        " - actionable=true only if the email asks for a concrete, user-doable task or deadline.\n"
        ' - If not actionable, return actionable=false and summary="".\n'
        " - Reply with JSON only (no code fences, no extra text)."
    )
    user = f"Email:\n{cleaned}"

    payload = {
        "model": TOGETHER_MODEL,
        "messages": [
            {"role": "system", "content": system},
            {"role": "user", "content": user},
        ],
        "temperature": TEMPERATURE,
        "max_tokens": MAX_TOKENS,
    }
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
        "Accept": "application/json",
        "User-Agent": TOGETHER_UA,
    }

    data_bytes = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(TOGETHER_API_URL, data=data_bytes, headers=headers, method="POST")

    # Small retry on transient errors
    tries, content = 0, ""
    while tries < 3:
        tries += 1
        try:
            with urllib.request.urlopen(req, timeout=REQUEST_TIMEOUT_S) as resp:
                body = resp.read().decode("utf-8", "replace")
                j = json.loads(body)
                content = (j.get("choices", [{}])[0].get("message", {}).get("content") or "").strip()
                break
        except urllib.error.HTTPError as e:
            body = e.read().decode("utf-8", "replace")
            code = getattr(e, "code", 0)
            log(f"    ! Together HTTP {code}: {body[:300]}")
            if code in (429, 500, 502, 503, 504) and tries < 3:
                time.sleep(1.5 ** tries)
                continue
            return {"actionable": False, "summary": ""}
        except Exception as e:
            log(f"    ! Together REST error: {e}")
            if tries < 3:
                time.sleep(1.5 ** tries)
                continue
            return {"actionable": False, "summary": ""}

    if not content:
        return {"actionable": False, "summary": ""}

    # Strip code fences if present
    if content.startswith("```"):
        content = re.sub(r"^```(?:json)?\s*|\s*```$", "", content, flags=re.IGNORECASE | re.DOTALL).strip()

    # Helper: try to parse a JSON object from a string
    def parse_json_obj(s: str):
        try:
            if s.startswith("{") and s.endswith("}"):
                return json.loads(s)
        except Exception:
            pass
        # Try to extract the first {...} block and parse that
        m = re.search(r"\{[\s\S]*\}", s)
        if m:
            try:
                return json.loads(m.group(0))
            except Exception:
                return None
        return None

    obj = parse_json_obj(content)
    if obj is None:
        # Last chance: regex-extract actionable + summary
        m_act = re.search(r'"actionable"\s*:\s*(true|false)', content, re.IGNORECASE)
        m_sum = re.search(r'"summary"\s*:\s*"([^"]*)"', content, re.DOTALL)
        if m_act:
            actionable = m_act.group(1).lower() == "true"
            summary = (m_sum.group(1).strip() if m_sum else "")
            # Only trust TRUE if we actually have a summary string
            if actionable and summary:
                return {"actionable": True, "summary": summary}
        # Could not confidently parse -> not actionable
        return {"actionable": False, "summary": ""}

    # Clean, parsed JSON path
    actionable = bool(obj.get("actionable", False))
    summary = (obj.get("summary") or "").strip()
    if actionable and not summary:
        # Require a non-empty summary
        return {"actionable": False, "summary": ""}

    return {"actionable": actionable, "summary": summary if actionable else ""}

# -------------------------
# Gmail SMTP (HTML-only)
# -------------------------
def send_summary_email_html(tasks: list, to_email: str, from_email: str):
    """Send a single HTML email with the task summaries."""
    subject = f"Inbox Companion: {len(tasks)} actionable task(s)"

    if tasks:
        rows = []
        for i, t in enumerate(tasks, start=1):
            rows.append(
                f"<tr>"
                f"<td style='padding:6px;vertical-align:top;'>{i}</td>"
                f"<td style='padding:6px;'><b>{html.escape(t['task'])}</b><br>"
                f"<small>Subject: {html.escape(t['subject'])}<br>"
                f"From: {html.escape(t['sender'])}<br>"
                f"Date: {html.escape(t['date'])}</small></td>"
                f"</tr>"
            )
        html_body = (
            "<!doctype html><html><body>"
            "<p>Actionable tasks found:</p>"
            "<table border='1' cellpadding='4' cellspacing='0' style='border-collapse:collapse;'>"
            "<tr><th>#</th><th>Summary / Context</th></tr>"
            + "".join(rows) +
            "</table></body></html>"
        )
    else:
        html_body = "<!doctype html><html><body><p>No actionable tasks found.</p></body></html>"

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"]    = from_email
    msg["To"]      = to_email
    # HTML-only per your request
    msg.set_content(html_body, subtype="html")

    log(f"Sending summary email to {to_email} via Gmail SMTP {SMTP_HOST}:{SMTP_PORT} ...")
    with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as smtp:
        smtp.ehlo()
        if SMTP_STARTTLS:
            smtp.starttls()
            smtp.ehlo()
        if SMTP_USER and SMTP_PASS:
            smtp.login(SMTP_USER, SMTP_PASS)
        smtp.send_message(msg)
    log("Summary email sent.")

# -------------------------
# API Endpoint
# -------------------------
def lambda_handler(event, context):
    try:
        # Parse input from API Gateway/Function URL event
        body = event.get('body', '{}')
        if isinstance(body, (bytes, bytearray)):
            body = body.decode("utf-8", "replace")
        body = json.loads(body or '{}')

        start_date = body.get('start_date')
        end_date = body.get('end_date')

        if not start_date or not end_date:
            return {
                'statusCode': 400,
                'body': json.dumps({'error': 'start_date and end_date are required'})
            }

        # Fetch emails and process tasks
        token = get_access_token()
        to_email = get_my_outlook_address(token)
        if not to_email:
            raise RuntimeError("Could not determine your Outlook email address from Graph (/me).")
        log(f"[6/7] Will send summary to: {to_email}")

        emails = get_emails(token, start_date=start_date, end_date=end_date)

        # Scan
        tasks = []
        total = len(emails)
        log("Scanning emails with cloud model (Together REST)...")
        for i, msg in enumerate(emails, start=1):
            subject = msg.get("subject", "(no subject)")
            sender = msg.get("from", {}).get("emailAddress", {}).get("address", "(unknown)")
            date = msg.get("receivedDateTime", "")
            body_html = (msg.get("body") or {}).get("content", "")

            log(f'  - [{i}/{total}] "{subject}" from {sender} @ {date}')
            try:
                result = scan_for_tasks_together(body_html)
            except Exception as e:
                log(f"    ! scan error, skipping: {e}")
                continue
            if result.get("actionable"):
                log("    -> actionable ✓")
                tasks.append({"subject": subject, "sender": sender, "date": date, "task": result.get("summary", "")})
            else:
                log("    -> not actionable")

        # Return tasks as JSON response
        return {
            'statusCode': 200,
            'body': json.dumps({"tasks": tasks})
        }

    except Exception as e:
        return {
            'statusCode': 500,
            'body': json.dumps({'error': str(e)})
        }

# -------------------------
# Main
# -------------------------
def main():
    log("=== Inbox Companion (Together AI REST ➜ Gmail SMTP, HTML-only) ===")
    started = time.time()

    # (Basic sanity on secrets — replace placeholders before running)
    api_key_norm = _normalize_key(TOGETHER_API_KEY or "")
    if not api_key_norm or api_key_norm.startswith("sk-REPLACE"):
        raise RuntimeError("Please set TOGETHER_API_KEY.")
    if not SMTP_USER or not SMTP_PASS or not FROM_EMAIL:
        raise RuntimeError("Please set Gmail SMTP credentials and FROM_EMAIL.")

    # Auth & fetch
    token = get_access_token()
    to_email = get_my_outlook_address(token)
    if not to_email:
        raise RuntimeError("Could not determine your Outlook email address from Graph (/me).")
    log(f"[6/7] Will send summary to: {to_email}")

    emails = get_emails(token)

    # Scan
    tasks = []
    total = len(emails)
    log("Scanning emails with cloud model (Together REST)...")
    for i, msg in enumerate(emails, start=1):
        subject = msg.get("subject", "(no subject)")
        sender  = msg.get("from", {}).get("emailAddress", {}).get("address", "(unknown)")
        date    = msg.get("receivedDateTime", "")
        body_html = (msg.get("body") or {}).get("content", "")

        log(f'  - [{i}/{total}] "{subject}" from {sender} @ {date}')
        try:
            result = scan_for_tasks_together(body_html)
        except Exception as e:
            log(f"    ! scan error, skipping: {e}")
            continue
        if result.get("actionable"):
            log("    -> actionable ✓")
            tasks.append({"subject": subject, "sender": sender, "date": date, "task": result.get("summary", "")})
        else:
            log("    -> not actionable")

    # Email the results (HTML only)
    if SEND_ONLY_IF_TASKS and not tasks:
        log("No tasks found and SEND_ONLY_IF_TASKS=True; not sending email.")
    else:
        send_summary_email_html(tasks, to_email, FROM_EMAIL)

    log(f"Done in {time.time() - started:.1f}s.")

if __name__ == "__main__":
    main()
