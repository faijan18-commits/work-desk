#!/usr/bin/env python3
"""
Shared cloud input helper for My Work Desk cloud builds.

Lets the update_*.py scripts read their source files from a single private
Google Drive folder instead of (or in addition to) Gmail attachments. This
removes the 25 MB email-attachment limit (e.g. the 44 MB V Score file) and
gives one place to drop/update every data file.

Enable by setting two GitHub Actions secrets (env vars):
  GOOGLE_SA_KEY    - the service-account JSON key (raw JSON, or base64 of it)
  DRIVE_FOLDER_ID  - the ID of the Drive folder shared with the service account

If either is missing, or anything goes wrong (libs absent, auth fails, etc.),
drive_files() returns [] and the calling script falls back to its existing
Gmail gather. So this NEVER breaks the pipeline; it only adds Drive as the
primary source once it is configured.
"""
import os, io, json, base64

_CACHE = None  # list[(name, bytes)] - downloaded once per process


def _load_sa_info():
    raw = os.environ.get("GOOGLE_SA_KEY", "").strip()
    if not raw:
        return None
    # accept raw JSON, or base64-encoded JSON (easier to paste as a secret)
    try:
        return json.loads(raw)
    except Exception:
        pass
    try:
        return json.loads(base64.b64decode(raw).decode("utf-8"))
    except Exception:
        return None


def drive_files():
    """Return [(filename, data_bytes), ...] from the configured Drive folder.
    Returns [] if not configured or on any error (caller falls back to Gmail)."""
    global _CACHE
    if _CACHE is not None:
        return _CACHE
    _CACHE = []
    folder = os.environ.get("DRIVE_FOLDER_ID", "").strip()
    info = _load_sa_info()
    if not folder or not info:
        return _CACHE
    try:
        from google.oauth2 import service_account
        from googleapiclient.discovery import build
        from googleapiclient.http import MediaIoBaseDownload
    except Exception as ex:
        print("  ! drive: google libraries not installed:", ex)
        return _CACHE
    try:
        creds = service_account.Credentials.from_service_account_info(
            info, scopes=["https://www.googleapis.com/auth/drive.readonly"])
        svc = build("drive", "v3", credentials=creds, cache_discovery=False)
        q = "'%s' in parents and trashed=false" % folder
        resp = svc.files().list(
            q=q, fields="files(id,name,mimeType)", pageSize=1000,
            supportsAllDrives=True, includeItemsFromAllDrives=True).execute()
        out = []
        for f in resp.get("files", []):
            # only real uploaded files (xlsx/xlsb/pdf/...), not Google-native docs
            if (f.get("mimeType", "") or "").startswith("application/vnd.google-apps"):
                continue
            try:
                buf = io.BytesIO()
                dl = MediaIoBaseDownload(buf, svc.files().get_media(fileId=f["id"]))
                done = False
                while not done:
                    _, done = dl.next_chunk()
                out.append((f["name"], buf.getvalue()))
            except Exception as ex:
                print("  ! drive download failed for", f.get("name"), ":", ex)
        _CACHE = out
        print("  drive: %d file(s) read from folder" % len(out))
    except Exception as ex:
        print("  ! drive list/auth failed:", ex)
        _CACHE = []
    return _CACHE
