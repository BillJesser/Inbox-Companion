#!/usr/bin/env python3
import os, json, time
import urllib.request, urllib.error
from dotenv import load_dotenv

URL = "https://api.together.xyz/v1/chat/completions"

def normalize_key(k: str | None) -> str:
    if not k: return ""
    k = k.strip().strip('"').strip("'")
    if k.lower().startswith("bearer "):  # if copied from Postman’s “Bearer Token” field
        k = k[7:].strip()
    return k

def req(payload: dict, key: str):
    headers = {
        "Authorization": f"Bearer {key}",
        "Content-Type": "application/json",
        "Accept": "application/json",
        "User-Agent": "python-urllib/3.x (+https://python.org)"  # helps with WAFs
    }
    data = json.dumps(payload).encode("utf-8")
    return urllib.request.Request(URL, data=data, headers=headers, method="POST")

def main():
    load_dotenv()
    raw = os.getenv("TOGETHER_API_KEY")
    key = normalize_key(raw)
    if not key:
        print("No TOGETHER_API_KEY found in .env/env (or it’s empty).")
        return

    model = os.getenv("TOGETHER_MODEL", "openai/gpt-oss-20b")  # use a model your account can access
    payload = {
        "model": model,
        "messages": [{"role": "user", "content": "Give me a quirky NYC fact in one sentence."}],
        "max_tokens": 128,
        "temperature": 0.7,
    }

    for attempt in (1, 2):
        try:
            with urllib.request.urlopen(req(payload, key), timeout=60) as resp:
                body = resp.read().decode("utf-8", "replace")
                print(f"HTTP {resp.status}")
                print("---- Response headers ----")
                for k, v in resp.getheaders():
                    if k.lower() in ("cf-ray", "cf-ray-id", "cf-cache-status", "server", "date", "content-type"):
                        print(f"{k}: {v}")
                print("---- Body ----")
                print(body)
                try:
                    data = json.loads(body)
                    text = (data.get("choices",[{}])[0].get("message",{}).get("content") or "").strip()
                    if text:
                        print("\n--- content ---")
                        print(text)
                except Exception:
                    pass
                return
        except urllib.error.HTTPError as e:
            body = e.read().decode("utf-8", "replace")
            print(f"HTTPError: {e.code} {e.reason}")
            print("---- Response headers ----")
            for k, v in e.headers.items():
                if k.lower() in ("cf-ray", "cf-ray-id", "cf-cache-status", "server", "date", "content-type"):
                    print(f"{k}: {v}")
            print("---- Body ----")
            print(body)
            if e.code == 403 and attempt == 1:
                print("403 on attempt 1; sleeping and retrying once…")
                time.sleep(2)
                continue
            return
        except Exception as ex:
            print("Error:", ex)
            return

if __name__ == "__main__":
    main()
