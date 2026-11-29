#!/usr/bin/env python3
"""
smax_incident_history_requests.py — Download SMAX Incident History to CSV using `requests`.
Compatible with requests 2.33.1+.
"""

import argparse
import csv
import datetime
import getpass
import os
import re
import sys
import urllib3
import requests


DEFAULT_BASE_URL = "https://serviceportal.bankofbaroda.co.in"
DEFAULT_TENANT_ID = "246334335"


def build_session(insecure_ssl=False):
    session = requests.Session()
    session.verify = not insecure_ssl
    if insecure_ssl:
        urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
    return session


def smax_login(session, base_url, tenant_id, username, password):
    url = f"{base_url.rstrip('/')}/auth/authentication-endpoint/authenticate/login"
    resp = session.post(
        url,
        params={"TENANTID": tenant_id},
        json={"Login": username, "Password": password},
        headers={"Accept": "application/json, text/plain, */*"},
        timeout=30,
    )
    resp.raise_for_status()
    token = resp.text.strip().strip('"')
    if not token or "<html" in token.lower():
        raise RuntimeError(f"SMAX login did not return a valid token (HTTP {resp.status_code}).")

    # Store the LWSSO cookie directly on the session for all subsequent requests
    session.cookies.set("LWSSO_COOKIE_KEY", token)
    return token


def fetch_incident_history(session, base_url, tenant_id, inc_id):
    base = base_url.rstrip("/")
    candidate_urls = [
        f"{base}/rest/{tenant_id}/audit/History/Incident/{inc_id}",
        f"{base}/rest/{tenant_id}/audit/entities/Incident/{inc_id}",
    ]

    raw_data = None
    last_resp = None
    for url in candidate_urls:
        resp = session.get(url, headers={"Accept": "application/json"}, timeout=30)
        if resp.status_code == 404:
            last_resp = resp
            continue
        resp.raise_for_status()
        raw_data = resp.json()
        break

    if raw_data is None:
        if last_resp is not None:
            last_resp.raise_for_status()
        return []

    return normalize_history_records(inc_id, raw_data)


def format_timestamp(ts_val):
    if isinstance(ts_val, (int, float)) and ts_val > 0:
        seconds = ts_val / 1000.0 if ts_val > 1e11 else ts_val
        return datetime.datetime.fromtimestamp(seconds, tz=datetime.timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
    return str(ts_val or "")


def normalize_history_records(inc_id, data):
    if isinstance(data, list):
        events = data
    elif isinstance(data, dict):
        events = (
            data.get("history")
            or data.get("entities")
            or data.get("auditRecords")
            or data.get("items")
            or []
        )
    else:
        events = []

    rows = []
    for ev in events:
        if not isinstance(ev, dict):
            continue
        props = ev.get("properties") if isinstance(ev.get("properties"), dict) else ev
        timestamp = format_timestamp(
            props.get("TimeStamp") or props.get("time") or props.get("timestamp") or props.get("CreateTime")
        )
        user = str(
            props.get("UserName") or props.get("user") or props.get("UserId") or props.get("actor") or ""
        )
        action = str(
            props.get("Operation") or props.get("action") or props.get("EventType") or ""
        )

        field_changes = props.get("Changes") or props.get("changes") or props.get("fields")
        if isinstance(field_changes, list) and field_changes:
            for ch in field_changes:
                if not isinstance(ch, dict):
                    continue
                rows.append({
                    "Incident_ID": inc_id,
                    "Timestamp": timestamp,
                    "User": user,
                    "Action": action,
                    "Field": str(ch.get("FieldName") or ch.get("field") or ch.get("name") or ""),
                    "Old_Value": str(ch.get("OldValue") if ch.get("OldValue") is not None else ch.get("oldValue", "")),
                    "New_Value": str(ch.get("NewValue") if ch.get("NewValue") is not None else ch.get("newValue", "")),
                })
        else:
            rows.append({
                "Incident_ID": inc_id,
                "Timestamp": timestamp,
                "User": user,
                "Action": action,
                "Field": str(props.get("FieldName") or props.get("field") or ""),
                "Old_Value": str(props.get("OldValue") if props.get("OldValue") is not None else ""),
                "New_Value": str(props.get("NewValue") if props.get("NewValue") is not None else ""),
            })
    return rows


def parse_inc_args(inc_args, inc_file):
    nums = []
    for item in inc_args or []:
        for m in re.findall(r"\d+", str(item)):
            if m not in nums:
                nums.append(m)
    if inc_file and os.path.isfile(inc_file):
        with open(inc_file, "r", encoding="utf-8", errors="replace") as f:
            for m in re.findall(r"\d+", f.read()):
                if m not in nums:
                    nums.append(m)
    return nums


def main():
    ap = argparse.ArgumentParser(description="Download SMAX Incident History as CSV.")
    ap.add_argument("--base-url", default=DEFAULT_BASE_URL, help="SMAX base URL")
    ap.add_argument("--tenant", default=DEFAULT_TENANT_ID, help="SMAX Tenant ID")
    ap.add_argument("--user", default="", help="SMAX username (prompted if omitted)")
    ap.add_argument("--inc", nargs="*", default=[], help="Incident ID number(s)")
    ap.add_argument("--inc-file", default="", help="Text file with Incident IDs")
    ap.add_argument("--out", required=True, help="Destination folder for CSV files")
    ap.add_argument("--insecure", action="store_true", help="Skip SSL cert verification")
    ap.add_argument("--stdin-pw", action="store_true", help="Read password from stdin")
    args = ap.parse_args()

    incidents = parse_inc_args(args.inc, args.inc_file)
    if not incidents:
        print("No Incident IDs provided.")
        return 1

    user = args.user.strip() or input("SMAX Username: ").strip()
    pw = sys.stdin.readline().rstrip("\r\n") if args.stdin_pw else getpass.getpass("SMAX Password: ")
    if not user or not pw:
        print("Username and password are required.")
        return 1

    os.makedirs(args.out, exist_ok=True)
    session = build_session(insecure_ssl=args.insecure)
    print(f"Authenticating to {args.base_url} (Tenant {args.tenant})...")
    try:
        smax_login(session, args.base_url, args.tenant, user, pw)
    except requests.HTTPError as e:
        print(f"Login failed (HTTP {e.response.status_code}). Check credentials or SSO settings.")
        return 2
    except Exception as e:
        print(f"Login error: {e}")
        return 2

    fieldnames = ["Incident_ID", "Timestamp", "User", "Action", "Field", "Old_Value", "New_Value"]
    downloaded, skipped = 0, 0

    for idx, inc_id in enumerate(incidents, 1):
        try:
            rows = fetch_incident_history(session, args.base_url, args.tenant, inc_id)
            if not rows:
                print(f"[{idx}/{len(incidents)}] INC{inc_id}: no history records found")
                skipped += 1
                continue

            dest = os.path.join(args.out, f"INC{inc_id}_history.csv")
            with open(dest, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.DictWriter(f, fieldnames=fieldnames)
                writer.writeheader()
                writer.writerows(rows)

            print(f"[{idx}/{len(incidents)}] Saved {dest} ({len(rows)} rows)")
            downloaded += 1
        except Exception as e:
            print(f"[{idx}/{len(incidents)}] INC{inc_id} failed: {e}")
            skipped += 1

    print(f"Done: {downloaded} saved, {skipped} skipped/failed.")
    return 0


if __name__ == "__main__":
    sys.exit(main())