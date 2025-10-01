#!/usr/bin/env python3
# Two-step device login flow:
#  - POST {"action":"start_auth"} -> returns device login URL/code
#  - POST {"action":"poll_and_run","device_code":"...","start_date":"...","end_date":"..."} -> pending/ok

import os, re, json, html, time, smtplib
from email.message import EmailMessage
from urllib.parse import urlencode
from urllib.request import Request, urlopen
from urllib.error import HTTPError

# ===== Config =====
CLIENT_ID = os.environ.get("CLIENT_ID")
AUTHORITY = os.environ.get("AUTHORITY")  # e.g. https://login.microsoftonline.com/<tenant_id>
SCOPES = (os.environ.get("SCOPES") or "User.Read,Mail.Read").split(",")
REQUEST_TIMEOUT_S = 30

TOGETHER_API_KEY = os.environ.get("TOGETHER_API_KEY")
TOGETHER_MODEL   = os.environ.get("TOGETHER_MODEL", "openai/gpt-oss-20b")
TOGETHER_API_URL = "https://api.together.xyz/v1/chat/completions"
TEMPERATURE      = float(os.environ.get("TEMPERATURE", "0.0"))
MAX_TOKENS       = int(os.environ.get("MAX_TOKENS", "128"))

SMTP_HOST     = os.environ.get("SMTP_HOST")
SMTP_PORT     = int(os.environ.get("SMTP_PORT", "587"))
SMTP_USER     = os.environ.get("SMTP_USER")
SMTP_PASS     = os.environ.get("SMTP_PASS")
FROM_EMAIL    = os.environ.get("FROM_EMAIL")
SMTP_STARTTLS = os.environ.get("SMTP_STARTTLS", "true").lower() != "false"
SEND_ONLY_IF_TASKS = os.environ.get("SEND_ONLY_IF_TASKS", "false").lower() == "true"

def log(msg: str): print(msg, flush=True)

# ===== Simple HTTP helpers (stdlib) =====
def _http_post_json(url: str, body: dict, headers: dict = None) -> dict:
    data = json.dumps(body).encode("utf-8")
    req = Request(url, data=data, headers={"Content-Type": "application/json", **(headers or {})}, method="POST")
    with urlopen(req, timeout=REQUEST_TIMEOUT_S) as resp:
        return json.loads(resp.read().decode("utf-8"))

def _http_post_form(url: str, form: dict, headers: dict = None) -> dict:
    data = urlencode(form).encode("utf-8")
    req = Request(url, data=data, headers={"Content-Type": "application/x-www-form-urlencoded", **(headers or {})}, method="POST")
    with urlopen(req, timeout=REQUEST_TIMEOUT_S) as resp:
        return json.loads(resp.read().decode("utf-8"))

def _http_get_json(url: str, headers: dict = None) -> dict:
    req = Request(url, headers=headers or {}, method="GET")
    with urlopen(req, timeout=REQUEST_TIMEOUT_S) as resp:
        return json.loads(resp.read().decode("utf-8"))

def strip_html(content: str) -> str:
    if not content: return ""
    s = html.unescape(content)
    s = re.sub(r"<[^>]+>", " ", s)
    return re.sub(r"\s+", " ", s).strip()

# ===== Device flow pieces =====
def _scope_str() -> str:
    return " ".join([s.strip() for s in SCOPES if s.strip()])

def start_device_flow() -> dict:
    if not CLIENT_ID or not AUTHORITY:
        raise RuntimeError("CLIENT_ID and AUTHORITY must be set.")
    dc_url = f"{AUTHORITY}/oauth2/v2.0/devicecode"
    body = {"client_id": CLIENT_ID, "scope": _scope_str()}
    log("[1/7] Starting Microsoft device flow authentication...")
    dc = _http_post_form(dc_url, body)
    # return only what the client needs
    return {
        "verification_uri": dc.get("verification_uri"),
        "user_code": dc.get("user_code"),
        "device_code": dc.get("device_code"),
        "interval": int(dc.get("interval", 5)),
        "expires_in": int(dc.get("expires_in", 900)),
        "message": dc.get("message"),
    }

def try_exchange_device_code(device_code: str) -> dict:
    """Try once to exchange the device code for an access token.
    Returns: {"status":"ok","access_token":...} or {"status":"pending"} or {"status":"expired"} or {"status":"error","error":...}
    """
    token_url = f"{AUTHORITY}/oauth2/v2.0/token"
    try:
        tok = _http_post_form(token_url, {
            "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
            "client_id": CLIENT_ID,
            "device_code": device_code,
        })
        if "access_token" in tok:
            return {"status": "ok", "access_token": tok["access_token"]}
        # Unexpected structure
        return {"status": "error", "error": "unexpected_response", "raw": tok}
    except HTTPError as e:
        try:
            err = json.loads(e.read().decode("utf-8"))
        except Exception:
            err = {"error": f"HTTPError {e.code}"}
        code = err.get("error", "")
        if code in ("authorization_pending", "slow_down"):
            return {"status": "pending"}
        if code in ("expired_token", "bad_verification_code"):
            return {"status": "expired"}
        return {"status": "error", "error": code or "unknown_error", "raw": err}

# ===== Graph API =====
def get_my_outlook_address(token: str) -> str:
    headers = {"Authorization": f"Bearer {token}"}
    url = "https://graph.microsoft.com/v1.0/me?$select=mail,userPrincipalName"
    data = _http_get_json(url, headers=headers)
    return (data.get("mail") or data.get("userPrincipalName") or "").strip()

def get_emails(token: str, top=1000, start_date=None, end_date=None):
    log("[4/7] Fetching emails from Microsoft Graph...")
    headers = {"Authorization": f"Bearer {token}"}
    base = "https://graph.microsoft.com/v1.0/me/messages"
    select = "subject,receivedDateTime,from,body"
    params = {"$select": select, "$top": str(top)}
    if start_date and end_date:
        params["$filter"] = f"receivedDateTime ge {start_date} and receivedDateTime le {end_date}"
    url = base + "?" + urlencode(params)
    data = _http_get_json(url, headers=headers)
    items = data.get("value", [])
    log(f"[5/7] Received {len(items)} emails.")
    return items

# ===== Together REST =====
def scan_for_tasks_together(email_body: str) -> dict:
    """
    Classify an email using Together's /v1/chat/completions.
    - Builds the same payload shape as Together's cURL (model + messages).
    - Includes temperature and max_tokens.
    - Retries on 429/5xx with exponential backoff.
    - Parses choices[0].message.content and extracts strict JSON.
    """
    if not TOGETHER_API_KEY:
        log("    ! Together REST error: missing TOGETHER_API_KEY")
        return {"actionable": False, "summary": ""}

    cleaned = strip_html(email_body)

    # You can change/override via env TOGETHER_MODEL. Default mirrors the cURL example.
    model = TOGETHER_MODEL or "openai/gpt-oss-120b"

    # Keep the system prompt (classifier schema) — Together accepts system+user.
    system = (
        "You are a classifier that ONLY returns compact JSON.\n"
        'Schema: {"actionable": <bool>, "summary": <string>}.\n'
        "Rules:\n"
        " - actionable=true only if the email asks for a concrete, user-doable task or deadline.\n"
        ' - If not actionable, return actionable=false and summary="".\n'
        " - Reply with JSON only (no code fences, no extra text)."
    )
    user = f"Email:\n{cleaned}"

    headers = {
        "Authorization": f"Bearer {TOGETHER_API_KEY}",
        "Content-Type": "application/json",
    }
    payload = {
        "model": model,
        "messages": [
            {"role": "system", "content": system},
            {"role": "user", "content": user},
        ],
        "temperature": TEMPERATURE,
        "max_tokens": MAX_TOKENS,
    }

    # --- call with simple retry on rate limit / transient issues ---
    max_tries = 3
    backoff = 1.5
    attempt = 0
    content = ""

    while attempt < max_tries:
        attempt += 1
        try:
            data = _http_post_json(TOGETHER_API_URL, payload, headers=headers)
            # Together returns: {"choices":[{"message":{"content": "..."}}, ...], ...}
            content = (data.get("choices", [{}])[0].get("message", {}).get("content") or "").strip()
            break  # success
        except HTTPError as e:  # type: ignore[name-defined]
            # Try to surface Together's JSON error (if any)
            try:
                err_body = e.read().decode("utf-8")
            except Exception:
                err_body = str(e)
            log(f"    ! Together HTTPError {getattr(e, 'code', '?')}: {err_body}")
            # Retry only on 429 or 5xx
            status = getattr(e, "code", 0) or 0
            if status in (429, 500, 502, 503, 504) and attempt < max_tries:
                time.sleep(backoff ** attempt)
                continue
            return {"actionable": False, "summary": ""}
        except Exception as e:
            log(f"    ! Together REST error: {e}")
            if attempt < max_tries:
                time.sleep(backoff ** attempt)
                continue
            return {"actionable": False, "summary": ""}

    if not content:
        return {"actionable": False, "summary": ""}

    # Remove code fences if model wrapped output
    if content.startswith("```"):
        content = re.sub(r"^```(?:json)?\s*|\s*```$", "", content, flags=re.IGNORECASE | re.DOTALL).strip()

    # Try strict JSON first; fall back to tolerant regex extraction
    def parse_json_obj(s: str):
        try:
            if s.startswith("{") and s.endswith("}"):
                return json.loads(s)
        except Exception:
            pass
        m = re.search(r"\{[\s\S]*\}", s)
        if m:
            try:
                return json.loads(m.group(0))
            except Exception:
                return None
        return None

    obj = parse_json_obj(content)
    if obj is None:
        m_act = re.search(r'"actionable"\s*:\s*(true|false)', content, re.IGNORECASE)
        m_sum = re.search(r'"summary"\s*:\s*"([^"]*)"', content, re.DOTALL)
        if m_act:
            actionable = m_act.group(1).lower() == "true"
            summary = (m_sum.group(1).strip() if m_sum else "")
            if actionable and summary:
                return {"actionable": True, "summary": summary}
        return {"actionable": False, "summary": ""}

    actionable = bool(obj.get("actionable", False))
    summary = (obj.get("summary") or "").strip()
    if actionable and not summary:
        return {"actionable": False, "summary": ""}

    return {"actionable": actionable, "summary": summary if actionable else ""}


# ===== Email summary =====
def send_summary_email_html(tasks: list, to_email: str, from_email: str):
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
    msg.set_content(html_body, subtype="html")

    with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as smtp:
        smtp.ehlo()
        if SMTP_STARTTLS:
            smtp.starttls()
            smtp.ehlo()
        if SMTP_USER and SMTP_PASS:
            smtp.login(SMTP_USER, SMTP_PASS)
        smtp.send_message(msg)

# ===== Lambda handler =====
def lambda_handler(event, context):
    try:
        body = json.loads(event.get('body', '{}')) if isinstance(event.get('body'), str) else (event.get('body') or {})
        action = (body.get("action") or "").strip().lower()

        if action == "start_auth":
            # Step 1: return the URL + code to the client
            dc = start_device_flow()
            # 200 with the sign-in info
            return {
                "statusCode": 200,
                "headers": {"Content-Type": "application/json"},
                "body": json.dumps({
                    "verification_uri": dc["verification_uri"],
                    "user_code": dc["user_code"],
                    "device_code": dc["device_code"],
                    "interval": dc["interval"],
                    "expires_in": dc["expires_in"],
                    "message": dc.get("message"),
                })
            }

            # Client should poll later with action=poll_and_run & device_code

        elif action == "poll_and_run":
            device_code = body.get("device_code")
            if not device_code:
                return {"statusCode": 400, "body": json.dumps({"error": "device_code is required"})}

            # Attempt single exchange (don’t block API Gateway > 29s)
            ex = try_exchange_device_code(device_code)
            if ex["status"] == "pending":
                return {"statusCode": 202, "body": json.dumps({"status": "pending"})}
            if ex["status"] == "expired":
                return {"statusCode": 410, "body": json.dumps({"status": "expired"})}
            if ex["status"] != "ok":
                return {"statusCode": 500, "body": json.dumps({"status": "error", "detail": ex})}

            access_token = ex["access_token"]
            # Continue with your work
            to_email = get_my_outlook_address(access_token)
            if not to_email:
                return {"statusCode": 500, "body": json.dumps({"error": "Could not determine Outlook email (/me)."})}

            # Optional time window
            start_date = body.get("start_date")
            end_date   = body.get("end_date")

            emails = get_emails(access_token, start_date=start_date, end_date=end_date)

            tasks = []
            for msg in emails:
                subject = msg.get("subject", "(no subject)")
                sender  = msg.get("from", {}).get("emailAddress", {}).get("address", "(unknown)")
                date    = msg.get("receivedDateTime", "")
                content = (msg.get("body") or {}).get("content", "")
                result  = scan_for_tasks_together(content)
                if result.get("actionable"):
                    tasks.append({"subject": subject, "sender": sender, "date": date, "task": result.get("summary", "")})

            # Optional email the results
            if not (SEND_ONLY_IF_TASKS and not tasks):
                if all([SMTP_HOST, SMTP_USER, SMTP_PASS, FROM_EMAIL]):
                    try:
                        send_summary_email_html(tasks, to_email, FROM_EMAIL)
                    except Exception as e:
                        # Don’t fail the API call if email send fails
                        pass

            return {"statusCode": 200, "body": json.dumps({"status": "ok", "tasks": tasks, "to": to_email})}

        else:
            # Default/help
            return {
                "statusCode": 200,
                "headers": {"Content-Type": "application/json"},
                "body": json.dumps({
                    "usage": {
                        "start_auth": {"action": "start_auth"},
                        "poll_and_run": {"action": "poll_and_run", "device_code": "<from start_auth>", "start_date": "YYYY-MM-DDTHH:MM:SSZ", "end_date": "YYYY-MM-DDTHH:MM:SSZ"}
                    }
                })
            }

    except Exception as e:
        return {"statusCode": 500, "body": json.dumps({"error": str(e)})}
