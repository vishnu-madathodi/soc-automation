#!/usr/bin/env python3
"""
smax_incident_history_stdlib.py — Download SMAX Incident History to CSV.
Uses Python 3.8+ standard library only.
"""

import argparse
import csv
import datetime
import getpass
import http.cookiejar
import json
import os
import re
import ssl
import sys
import urllib.error
import urllib.parse
import urllib.request


DEFAULT_BASE_URL = "https://serviceportal.bankofbaroda.co.in"
DEFAULT_TENANT_ID = "246334335"


def make_opener(insecure_ssl=False):
    jar = http.cookiejar.CookieJar()
    handlers = [urllib.request.HTTPCookieProcessor(jar)]
    if insecure_ssl:
        ctx = ssl.create_default_context()
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE
        handlers.append(urllib.request.HTTPSHandler(context=ctx))
    return urllib.request.build_opener(*handlers)


def smax_login(opener, base_url, tenant_id, username, password):
    url = "%s/auth/authentication-endpoint/authenticate/login?TENANTID=%s" % (
        base_url.rstrip("/"),
        urllib.parse.quote(str(tenant_id)),
    )
    payload = json.dumps({"Login": username, "Password": password}).encode("utf-8")
    req = urllib.request.Request(
        url,
        data=payload,
        headers={
            "Content-Type": "application/json",
            "Accept": "application/json, text/plain, */*",
        },
        method="POST",
    )
    with opener.open(req, timeout=30) as resp:
        token = resp.read().decode("utf-8", errors="replace").strip().strip('"')
        if resp.status != 200 or not token or "<html" in token.lower():
            raise RuntimeError("SMAX login did not return a valid token (HTTP %s)." % resp.status)
        return token


def fetch_incident_history(opener, base_url, tenant_id, token, inc_id):
    base = base_url.rstrip("/")
    t_id = urllib.parse.quote(str(tenant_id))
    i_id = urllib.parse.quote(str(inc_id))

    # SMAX Audit API endpoints for entity history
    candidate_urls = [
        "%s/rest/%s/audit/History/Incident/%s" % (base, t_id, i_id),
        "%s/rest/%s/audit/entities/Incident/%s" % (base, t_id, i_id),
    ]

    raw_data = None
    last_err = None
    for url in candidate_urls:
        req = urllib.request.Request(
            url,
            headers={
                "Cookie": "LWSSO_COOKIE_KEY=%s" % token,
                "Accept": "application/json",
            },
            method="GET",
        )
        try:
            with opener.open(req, timeout=30) as resp:
                raw_data = json.loads(resp.read().decode("utf-8", errors="replace"))
                break
        except urllib.error.HTTPError as e:
            last_err = e
            if e.code == 404:
                continue
            raise

    if raw_data is None:
        if last_err:
            raise last_err
        return []

    return normalize_history_records(inc_id, raw_data)


def format_timestamp(ts_val):
    if isinstance(ts_val, (int, float)) and ts_val > 0:
        # SMAX timestamps are typically in epoch milliseconds
        seconds = ts_val / 1000.0 if ts_val > 1e11 else ts_val
        return datetime.datetime.fromtimestamp(seconds, tz=datetime.timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
    return str(ts_val or "")


def normalize_history_records(inc_id, data):
    """Flattens SMAX Audit JSON into clean rows for CSV export."""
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

        # SMAX often nests individual field modifications inside a changes/fields list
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
    opener = make_opener(insecure_ssl=args.insecure)
    print("Authenticating to %s (Tenant %s)..." % (args.base_url, args.tenant))
    try:
        token = smax_login(opener, args.base_url, args.tenant, user, pw)
    except Exception as e:
        print("Login failed: %s" % e)
        return 2

    fieldnames = ["Incident_ID", "Timestamp", "User", "Action", "Field", "Old_Value", "New_Value"]
    downloaded, skipped = 0, 0

    for idx, inc_id in enumerate(incidents, 1):
        try:
            rows = fetch_incident_history(opener, args.base_url, args.tenant, token, inc_id)
            if not rows:
                print("[%d/%d] INC%s: no history records found" % (idx, len(incidents), inc_id))
                skipped += 1
                continue

            dest = os.path.join(args.out, "INC%s_history.csv" % inc_id)
            with open(dest, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.DictWriter(f, fieldnames=fieldnames)
                writer.writeheader()
                writer.writerows(rows)

            print("[%d/%d] Saved %s (%d rows)" % (idx, len(incidents), dest, len(rows)))
            downloaded += 1
        except Exception as e:
            print("[%d/%d] INC%s failed: %s" % (idx, len(incidents), inc_id, e))
            skipped += 1

    print("Done: %d saved, %d skipped/failed." % (downloaded, skipped))
    return 0


if __name__ == "__main__":
    sys.exit(main())