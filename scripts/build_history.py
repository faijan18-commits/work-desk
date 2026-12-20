#!/usr/bin/env python3
"""
My Work Desk — History builder.
Ingests the FINAL "Secondary Tracker" .xlsb files (one per past MOC) and writes
an encrypted history.enc with per-EMPLOYEE and per-RS secondary/primary
performance by MOC, plus quarterly and yearly roll-ups, for the app's History view.

Env vars:
  DATA_KEY       -> password that locks/unlocks the data (same as the app)
  HISTORY_DIR    -> folder of final-tracker .xlsb files (default: <repo>/history_src)

Each file = one MOC; the MOC is read from the filename (…MOC_<mm><yy>…).
Quarter mapping (Faijan's fiscal quarters, named by ending month): Jan-Mar=MQ,
Apr-Jun=JQ, Jul-Sep=SQ, Oct-Dec=DQ (e.g. 'Dec 2026' -> DQ-26, year 2026).
"""
import os, re, glob, json, hashlib, datetime, io, email, imaplib
import pandas as pd, numpy as np
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ENC_PATH  = os.path.join(ROOT, "history.enc")
HASH_PATH = os.path.join(ROOT, "history.hash")
DEFAULT_DIR = os.path.join(ROOT, "history_src")

NUMCOLS = ["PRI TGT", "PRI ACH", "SEC TGT", "SEC ACH"]

def parse_file(path):
    df = pd.read_excel(path, sheet_name="RS BASE ", engine="pyxlsb", header=0)
    df.columns = [str(c).strip() for c in df.columns]
    for c in NUMCOLS:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0) if c in df.columns else 0
    for c in ["Area", "Emp Name", "RS Name"]:
        if c in df.columns:
            df[c] = df[c].astype(str).str.strip()
    sg = df[(df["Area"].str.upper() == "SGSA")
            & (df["Emp Name"] != "") & (df["Emp Name"].str.lower() != "nan")].copy()
    return sg

pct = lambda a, t: round(a / t * 100, 1) if t else 0.0

def metrics(d):
    return {"pri_tgt": round(float(d["PRI TGT"].sum()), 1),
            "pri_ach": round(float(d["PRI ACH"].sum()), 1),
            "sec_tgt": round(float(d["SEC TGT"].sum()), 1),
            "sec_ach": round(float(d["SEC ACH"].sum()), 1)}

def withpct(m):
    m = dict(m)
    m["pri_pct"] = pct(m["pri_ach"], m["pri_tgt"])
    m["sec_pct"] = pct(m["sec_ach"], m["sec_tgt"])
    return m

def moc_info(fn):
    m = re.search(r"MOC[ _]?(\d{2})[\u2019'_ ]?(\d{2})", fn or "")
    if not m:
        return None
    mm, yy = int(m.group(1)), int(m.group(2))
    year = 2000 + yy
    try:
        label = datetime.date(year, mm, 1).strftime("%b %Y")
    except Exception:
        return None
    # Faijan's fiscal quarters, named by the month the quarter ENDS in:
    # MQ=Jan-Mar, JQ=Apr-Jun, SQ=Jul-Sep, DQ=Oct-Dec
    qname = {1:"MQ",2:"MQ",3:"MQ",4:"JQ",5:"JQ",6:"JQ",7:"SQ",8:"SQ",9:"SQ",10:"DQ",11:"DQ",12:"DQ"}[mm]
    return {"code": f"{mm:02d}'{yy:02d}", "label": label, "year": str(year),
            "q": f"{qname}-{yy:02d}", "mm": mm, "yy": yy}

def build_entity(bycode, mocs):
    byMoc = {c: withpct(m) for c, m in bycode.items()}
    quarters, years = {}, {}
    for c, m in bycode.items():
        info = mocs[c]
        for bucket, key in [(quarters, info["q"]), (years, info["year"])]:
            b = bucket.setdefault(key, {"pri_tgt": 0.0, "pri_ach": 0.0, "sec_tgt": 0.0, "sec_ach": 0.0})
            for k in ("pri_tgt", "pri_ach", "sec_tgt", "sec_ach"):
                b[k] = round(b[k] + m[k], 1)
    return {"byMoc": byMoc,
            "quarters": {k: withpct(v) for k, v in quarters.items()},
            "years": {k: withpct(v) for k, v in years.items()}}

def encrypt(plaintext, password, iters=150000):
    salt = os.urandom(16); iv = os.urandom(12)
    key = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iters).derive(password.encode())
    ct = AESGCM(key).encrypt(iv, plaintext.encode(), None)
    b64 = lambda b: base64_std(b)
    return {"v": 1, "kdf": "PBKDF2-SHA256", "iter": iters, "salt": b64(salt), "iv": b64(iv), "ct": b64(ct)}

import base64
def base64_std(b): return base64.b64encode(b).decode()

# ---------------- fetch FINAL secondary trackers from Gmail (one per MOC) ----------------
def fetch_finals_from_gmail():
    """Scan faijan.labs inbox for 'Secondary Tracker ... FINAL_REPORT .xlsb'
    attachments, keep the newest mail's copy per MOC. Returns {filename: bytes}."""
    user = os.environ["GMAIL_USER"]; pw = os.environ["GMAIL_APP_PASSWORD"]
    M = imaplib.IMAP4_SSL("imap.gmail.com"); M.login(user, pw); M.select("INBOX")
    uids = []
    try:
        typ, data = M.uid("SEARCH", None, "X-GM-RAW",
                          '"has:attachment filename:xlsb FINAL_REPORT"')
        if typ == "OK":
            uids = data[0].split()
    except Exception as e:
        print("X-GM-RAW search failed, scanning ALL:", e)
    if not uids:
        typ, data = M.uid("SEARCH", None, "ALL"); uids = data[0].split() if typ == "OK" else []
    found = {}   # code -> (bytes, filename, mail_epoch); newest mail wins per MOC
    for uid in reversed(uids):
        typ, data = M.uid("FETCH", uid, "(RFC822)")
        if typ != "OK" or not data or not data[0]:
            continue
        msg = email.message_from_bytes(data[0][1])
        try:
            mep = email.utils.mktime_tz(email.utils.parsedate_tz(msg.get("Date", "")))
        except Exception:
            mep = 0
        for part in msg.walk():
            fn = part.get_filename()
            if fn and fn.lower().endswith(".xlsb") and "secondary" in fn.lower() and "final" in fn.lower():
                info = moc_info(fn)
                if not info:
                    continue
                code = info["code"]
                if code in found and found[code][2] >= mep:
                    continue
                payload = part.get_payload(decode=True)
                if payload:
                    found[code] = (payload, fn, mep)
    M.logout()
    return {fn: b for (b, fn, _) in found.values()}

def main():
    # Local mode (HISTORY_DIR set) is for testing; default = read FINAL trackers from Gmail.
    hdir = os.environ.get("HISTORY_DIR")
    if hdir:
        sources = [(os.path.basename(p), p) for p in sorted(glob.glob(os.path.join(hdir, "*.xlsb")))]
        if not sources:
            print(f"No .xlsb files in {hdir} — nothing to build."); return
    else:
        finals = fetch_finals_from_gmail()
        if not finals:
            print("No FINAL_REPORT secondary trackers found in faijan.labs inbox."); return
        sources = [(fn, io.BytesIO(b)) for fn, b in finals.items()]

    mocs = {}            # code -> info
    emp_moc, rs_moc = {}, {}   # name -> {code: raw metrics}
    for fname, src in sources:
        info = moc_info(fname)
        if not info:
            print("Skipping (no MOC in name):", fname); continue
        code = info["code"]; mocs[code] = info
        sg = parse_file(src)
        for e, d in sg.groupby("Emp Name"):
            emp_moc.setdefault(str(e).strip(), {})[code] = metrics(d)
        for rn, d in sg.groupby("RS Name"):
            rs_moc.setdefault(str(rn).strip(), {})[code] = metrics(d)

    if not mocs:
        print("No valid MOC files found."); return

    moclist = sorted(mocs.values(), key=lambda i: (i["yy"], i["mm"]))
    hist = {
        "generated": datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=5, minutes=30))).strftime("%d %b %Y, %I:%M %p IST"),
        "mocs": [{"code": i["code"], "label": i["label"], "year": i["year"], "q": i["q"]} for i in moclist],
        "employees": {e: build_entity(bc, mocs) for e, bc in emp_moc.items()},
        "rs": {r: build_entity(bc, mocs) for r, bc in rs_moc.items()},
    }
    txt = json.dumps(hist, ensure_ascii=False, separators=(",", ":"))
    data_hash = hashlib.sha256(txt.encode("utf-8")).hexdigest()
    old = open(HASH_PATH).read().strip() if os.path.exists(HASH_PATH) else ""
    if data_hash == old:
        print("No change in history — skipping."); return
    enc = encrypt(txt, os.environ["DATA_KEY"])
    open(ENC_PATH, "w").write(json.dumps(enc))
    open(HASH_PATH, "w").write(data_hash)
    print(f"Built history.enc — {len(mocs)} MOCs {[m['label'] for m in moclist]}, "
          f"{len(hist['employees'])} employees, {len(hist['rs'])} RS ({len(txt)/1e6:.2f} MB json)")

if __name__ == "__main__":
    main()
