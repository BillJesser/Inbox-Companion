#!/usr/bin/env python3
"""
Drive the Inbox Companion Lambda from your local machine.

Modes:
  - FUNCTION_URL: POST to a Lambda Function URL (no API Gateway)
  - INVOKE:      Invoke the Lambda directly via boto3

Set env vars:
  MODE=FUNCTION_URL           # or INVOKE
  FUNCTION_URL=https://<your-function-id>.lambda-url.<region>.on.aws/   # if MODE=FUNCTION_URL
  FUNCTION_NAME=your-lambda-name                                        # if MODE=INVOKE
  AWS_REGION=us-east-2                                                  # if MODE=INVOKE
  START_DATE=2025-08-01T00:00:00Z                                       # optional
  END_DATE=2025-08-15T23:59:59Z                                         # optional

Requires:
  - requests (only for MODE=FUNCTION_URL)
  - boto3     (only for MODE=INVOKE)

Usage examples:
  MODE=FUNCTION_URL FUNCTION_URL="https://abc123.lambda-url.us-east-2.on.aws/" python drive_inbox_companion.py
  MODE=INVOKE FUNCTION_NAME="InboxCompanion" AWS_REGION="us-east-2" python drive_inbox_companion.py
"""

import os, sys, json, time
from typing import Tuple, Dict, Any

FUNCTION_URL="https://lwg3764kdcj6mmorufuewqhzfe0tgpiq.lambda-url.us-east-2.on.aws/"   # if MODE=FUNCTION_URL
                                        # if MODE=INVOKE
START_DATE="2025-08-01T00:00:00Z"                                       # optional
END_DATE="2025-08-15T23:59:59Z"     

def _post_function_url(url: str, payload: dict) -> Tuple[int, dict]:
    import requests  # only needed in this mode
    r = requests.post(url, json=payload, timeout=60)
    try:
        data = r.json()
    except Exception:
        data = {"raw": r.text}
    return r.status_code, data

def _invoke_boto(function_name: str, region: str, payload: dict) -> Tuple[int, dict]:
    import boto3
    lam = boto3.client("lambda", region_name=region)
    resp = lam.invoke(
        FunctionName=function_name,
        InvocationType="RequestResponse",
        Payload=json.dumps(payload).encode("utf-8"),
    )
    status_code = resp.get("StatusCode", 200)
    body_bytes = resp["Payload"].read()
    try:
        # Your lambda_handler returns {"statusCode": ..., "body": "...json..."}
        outer = json.loads(body_bytes.decode("utf-8"))
        inner_status = outer.get("statusCode", status_code)
        inner_body = outer.get("body")
        if isinstance(inner_body, str):
            try:
                inner_body = json.loads(inner_body)
            except Exception:
                inner_body = {"raw": inner_body}
        return inner_status, (inner_body if isinstance(inner_body, dict) else {"body": inner_body})
    except Exception:
        # If your handler just returns a dict already
        try:
            return status_code, json.loads(body_bytes.decode("utf-8"))
        except Exception:
            return status_code, {"raw": body_bytes.decode("utf-8", "replace")}

def call_lambda(payload: Dict[str, Any]) -> Tuple[int, dict]:

    url = FUNCTION_URL
    if not url:
        print("ERROR: FUNCTION_URL is not set.", file=sys.stderr)
        sys.exit(1)
    if not url.endswith("/"):
        url += "/"
    return _post_function_url(url, payload)


def pretty(obj): return json.dumps(obj, indent=2, ensure_ascii=False)

def main():

    status, start = call_lambda({"action": "start_auth"})
    print("start_auth ->", status, pretty(start))
    if status != 200:
        print("Failed to start auth; aborting.", file=sys.stderr)
        sys.exit(2)

    verification = start.get("verification_uri_complete") or start.get("verification_uri")
    user_code    = start.get("user_code")
    device_code  = start.get("device_code")
    interval     = int(start.get("interval", 5))
    expires_in   = int(start.get("expires_in", 900))
    expires_at   = int(start.get("expires_at", time.time()+expires_in))

    if not device_code:
        print("No device_code returned; aborting.", file=sys.stderr)
        sys.exit(3)

    print("\n=== ACTION REQUIRED ===")
    print("Go to:", verification)
    if user_code:
        print("Enter code:", user_code)
    print(f"Expires in ~{expires_in}s (at {expires_at})")
    print("======================\n")

    # 2) Poll until authorized & processing completes
    #    Uses your poll_and_run action, which may return:
    #     - 202 {status: "pending"}
    #     - 410 {status: "expired"}
    #     - 200 {status: "ok", tasks: [...]}
    start_date = START_DATE
    end_date   = END_DATE

    while True:
        if time.time() > expires_at:
            print("Device code expired (client-side).", file=sys.stderr)
            sys.exit(4)

        payload = {
            "action": "poll_and_run",
            "device_code": device_code,
        }
        if start_date and end_date:
            payload["start_date"] = start_date
            payload["end_date"] = end_date

        status, resp = call_lambda(payload)
        print(f"poll_and_run -> {status} {pretty(resp)}")

        if status == 202 and resp.get("status") == "pending":
            time.sleep(interval)
            continue
        if status == 410 or resp.get("status") == "expired":
            print("Device code expired on server; restart flow.", file=sys.stderr)
            sys.exit(5)
        if status == 200 and resp.get("status") == "ok":
            print("\n✅ Done. Tasks:")
            print(pretty(resp.get("tasks", [])))
            break

        # Handle partial / cursor (if you enabled chunking with cursor)
        if status == 202 and "cursor" in resp:
            # Optionally: you could keep polling with the returned cursor.
            # For simplicity we just sleep interval and call again;
            # your Lambda can remember cursor internally if needed.
            time.sleep(interval)
            continue

        # Any other error
        if status >= 400:
            print("Error response; aborting.", file=sys.stderr)
            sys.exit(6)

if __name__ == "__main__":
    main()
