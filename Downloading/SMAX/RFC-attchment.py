#!/usr/bin/env python3
"""
smax_fetch.py — Offline-companion SMAX RFC Attachment Downloader for PolicyPulse.
Uses Python 3.8+ standard library only (urllib.request, http.cookiejar, json, getpass).
Does NOT store passwords on disk.
"""

import argparse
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
    return urllib.request.build_opener(*handlers), jar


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


def fetch_change_attachments(opener, base_url, tenant_id, token, rfc_id):
    url = "%s/rest/%s/ems/Change/%s?layout=ChangeAttachments" % (
        base_url.rstrip("/"),
        urllib.parse.quote(str(tenant_id)),
        urllib.parse.quote(str(rfc_id)),
    )
    req = urllib.request.Request(
        url,
        headers={
            "Cookie": "LWSSO_COOKIE_KEY=%s" % token,
            "Accept": "application/json",
        },
        method="GET",
    )
    with opener.open(req, timeout=30) as resp:
        data = json.loads(resp.read().decode("utf-8", errors="replace"))
    ent = (data.get("entities") or [None])[0]
    if not ent:
        return []
    raw = (ent.get("properties") or {}).get("ChangeAttachments")
    if isinstance(raw, str):
        try:
            raw = json.loads(raw)
        except ValueError:
            raw = None
    if isinstance(raw, dict):
        items = raw.get("complexTypeProperties") or raw.get("attachments") or []
    elif isinstance(raw, list):
        items = raw
    else:
        items = []
    out = []
    for item in items:
        props = item.get("properties") if isinstance(item, dict) and "properties" in item else item
        if not isinstance(props, dict):
            continue
        fname = str(props.get("file_name") or "")
        ext = str(props.get("file_extension") or "").lstrip(".").lower()
        if ext in ("xlsx", "xlsm") or fname.lower().endswith((".xlsx", ".xlsm")):
            out.append({
                "id": props.get("id"),
                "file_name": fname,
                "ext": ext or os.path.splitext(fname)[1].lstrip(".").lower() or "xlsx",
            })
    return out


def download_attachment(opener, base_url, tenant_id, token, att_id, dest_path):
    url = "%s/rest/%s/frs/file-list/%s" % (
        base_url.rstrip("/"),
        urllib.parse.quote(str(tenant_id)),
        urllib.parse.quote(str(att_id)),
    )
    req = urllib.request.Request(
        url,
        headers={"Cookie": "LWSSO_COOKIE_KEY=%s" % token},
        method="GET",
    )
    with opener.open(req, timeout=60) as resp, open(dest_path, "wb") as f:
        while True:
            chunk = resp.read(65536)
            if not chunk:
                break
            f.write(chunk)


def parse_rfc_args(rfc_args, rfc_file):
    nums = []
    for item in rfc_args or []:
        for m in re.findall(r"\d{9}", str(item)):
            if m not in nums:
                nums.append(m)
    if rfc_file and os.path.isfile(rfc_file):
        with open(rfc_file, "r", encoding="utf-8", errors="replace") as f:
            for m in re.findall(r"\d{9}", f.read()):
                if m not in nums:
                    nums.append(m)
    return nums


def main():
    ap = argparse.ArgumentParser(description="Download missing RFC Excel sheets from SMAX.")
    ap.add_argument("--base-url", default=DEFAULT_BASE_URL, help="SMAX base URL")
    ap.add_argument("--tenant", default=DEFAULT_TENANT_ID, help="SMAX Tenant ID")
    ap.add_argument("--user", default="", help="SMAX username (prompted if omitted)")
    ap.add_argument("--rfc", nargs="*", default=[], help="9-digit RFC number(s)")
    ap.add_argument("--rfc-file", default="", help="Text file with missing RFC numbers")
    ap.add_argument("--out", required=True, help="Destination RFC Port Sheets folder")
    ap.add_argument("--insecure", action="store_true", help="Skip SSL cert verification for internal certs")
    ap.add_argument("--stdin-pw", action="store_true", help="Read password from stdin (for GUI integration)")
    args = ap.parse_args()

    rfcs = parse_rfc_args(args.rfc, args.rfc_file)
    if not rfcs:
        print("No 9-digit RFC numbers provided.")
        return 1

    user = args.user.strip() or input("SMAX Username: ").strip()
    pw = sys.stdin.readline().rstrip("\r\n") if args.stdin_pw else getpass.getpass("SMAX Password: ")
    if not user or not pw:
        print("Username and password are required.")
        return 1

    os.makedirs(args.out, exist_ok=True)
    opener, _jar = make_opener(insecure_ssl=args.insecure)
    print("Authenticating to %s (Tenant %s)..." % (args.base_url, args.tenant))
    try:
        token = smax_login(opener, args.base_url, args.tenant, user, pw)
    except urllib.error.HTTPError as e:
        print("Login failed (HTTP %s). Your SMAX may require SSO/Integration API user." % e.code)
        return 2
    except Exception as e:
        print("Login error: %s" % e)
        return 2

    downloaded, skipped = 0, 0
    for idx, rfc_id in enumerate(rfcs, 1):
        try:
            atts = fetch_change_attachments(opener, args.base_url, args.tenant, token, rfc_id)
            if not atts:
                print("[%d/%d] RFC%s: no .xlsx attachment found" % (idx, len(rfcs), rfc_id))
                skipped += 1
                continue
            for k, att in enumerate(atts, 1):
                fname = "RFC%s.%s" % (rfc_id, att["ext"]) if len(atts) == 1 else "RFC%s_%d.%s" % (rfc_id, k, att["ext"])
                dest = os.path.join(args.out, fname)
                if os.path.exists(dest):
                    print("[%d/%d] %s already exists (skipped)" % (idx, len(rfcs), fname))
                    continue
                download_attachment(opener, args.base_url, args.tenant, token, att["id"], dest)
                print("[%d/%d] Downloaded %s" % (idx, len(rfcs), dest))
                downloaded += 1
        except Exception as e:
            print("[%d/%d] RFC%s failed: %s" % (idx, len(rfcs), rfc_id, e))
            skipped += 1

    print("Done: %d downloaded, %d skipped/failed." % (downloaded, skipped))
    return 0


if __name__ == "__main__":
    sys.exit(main())