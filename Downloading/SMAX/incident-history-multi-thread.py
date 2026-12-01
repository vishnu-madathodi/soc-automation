#!/usr/bin/env python3
"""
incident-history-req.py — Fast, concurrent SMAX Incident History Excel (.xlsx) downloader.
"""

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import getpass
import os
import re
import sys
import time
import urllib3
import requests
from requests.adapters import HTTPAdapter


DEFAULT_BASE_URL = "https://serviceportal.bankofbaroda.co.in"
DEFAULT_TENANT_ID = "246334335"


def build_session(insecure_ssl=False, pool_size=10):
    session = requests.Session()
    session.verify = not insecure_ssl
    if insecure_ssl:
        urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

    # Reuse TCP/SSL connections across parallel worker threads
    adapter = HTTPAdapter(pool_connections=pool_size, pool_maxsize=pool_size)
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    return session


def smax_login(session, base_url, tenant_id, username, password):
    url = f"{base_url.rstrip('/')}/auth/authentication-endpoint/authenticate/login"
    resp = session.post(
        url,
        params={"TENANTID": tenant_id},
        json={"Login": username, "Password": password},
        headers={"Accept": "application/json, text/plain, /"},
        timeout=30,
    )
    resp.raise_for_status()
    token = resp.text.strip().strip('"')
    if not token or "<html" in token.lower():
        raise RuntimeError(f"SMAX login did not return a valid token (HTTP {resp.status_code}).")

    session.cookies.set("LWSSO_COOKIE_KEY", token)
    return token


def download_incident_history_xlsx(session, base_url, tenant_id, inc_id, dest_path):
    url = f"{base_url.rstrip('/')}/rest/{tenant_id}/audit/ems-history-service/Incident/export"
    params = {
        "format": "xlsx",
        "order": "time desc",
        "timeZoneOffset": "19800000",   # IST (+05:30) in milliseconds
        "timeZone": "Asia/Calcutta",
        "changeType": "ALL",
        "entityId": str(inc_id),
    }

    with session.get(url, params=params, stream=True, timeout=60) as resp:
        resp.raise_for_status()

        content_type = resp.headers.get("Content-Type", "").lower()
        if "text/html" in content_type:
            raise RuntimeError("Received HTML instead of an Excel file (session expired or invalid ID).")

        with open(dest_path, "wb") as f:
            for chunk in resp.iter_content(chunk_size=65536):
                if chunk:
                    f.write(chunk)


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


def worker_task(session, base_url, tenant_id, inc_id, out_dir):
    """Runs inside a background thread for a single Incident ID."""
    dest = os.path.join(out_dir, f"INC{inc_id}_history.xlsx")
    if os.path.exists(dest):
        return ("exists", inc_id, dest, None)
    try:
        download_incident_history_xlsx(session, base_url, tenant_id, inc_id, dest)
        return ("ok", inc_id, dest, None)
    except Exception as e:
        if os.path.exists(dest):
            os.remove(dest)
        return ("err", inc_id, dest, str(e))


def main():
    ap = argparse.ArgumentParser(description="Download SMAX Incident History as native .xlsx files.")
    ap.add_argument("--base-url", default=DEFAULT_BASE_URL, help="SMAX base URL")
    ap.add_argument("--tenant", default=DEFAULT_TENANT_ID, help="SMAX Tenant ID")
    ap.add_argument("--user", default="", help="SMAX username (prompted if omitted)")
    ap.add_argument("--inc", nargs="*", default=[], help="Incident ID number(s)")
    ap.add_argument("--inc-file", default="", help="Text file with Incident IDs")
    ap.add_argument("--out", required=True, help="Destination folder for .xlsx files")
    ap.add_argument("--workers", type=int, default=6, help="Number of parallel downloads (default: 6)")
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
    workers = max(1, min(args.workers, 12))  # Clamp between 1 and 12 to protect the server
    session = build_session(insecure_ssl=args.insecure, pool_size=workers + 2)

    print(f"Authenticating to {args.base_url} (Tenant {args.tenant})...")
    try:
        smax_login(session, args.base_url, args.tenant, user, pw)
    except requests.HTTPError as e:
        print(f"Login failed (HTTP {e.response.status_code}). Check credentials or SSO settings.")
        return 2
    except Exception as e:
        print(f"Login error: {e}")
        return 2

    start_time = time.perf_counter()
    downloaded, skipped = 0, 0
    total = len(incidents)
    print(f"Downloading {total} incidents using {workers} parallel workers...")

    with ThreadPoolExecutor(max_workers=workers) as executor:
        futures = {
            executor.submit(worker_task, session, args.base_url, args.tenant, inc_id, args.out): inc_id
            for inc_id in incidents
        }

        for idx, future in enumerate(as_completed(futures), 1):
            status, inc_id, dest, err_msg = future.result()
            if status == "ok":
                print(f"[{idx}/{total}] Downloaded {dest}")
                downloaded += 1
            elif status == "exists":
                print(f"[{idx}/{total}] INC{inc_id}_history.xlsx already exists (skipped)")
            else:
                print(f"[{idx}/{total}] INC{inc_id} failed: {err_msg}")
                skipped += 1

    elapsed = time.perf_counter() - start_time
    print(f"Done in {elapsed:.2f}s: {downloaded} downloaded, {skipped} skipped/failed.")
    return 0


if __name__ == "_main_":
    sys.exit(main())