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
import os, re, glob, json, hashlib, datetime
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

def main():
    hdir = os.environ.get("HISTORY_DIR", DEFAULT_DIR)
    files = sorted(glob.glob(os.path.join(hdir, "*.xlsb")))
    if not files:
        print(f"No .xlsb files in {hdir} — nothing to build."); return

    mocs = {}            # code -> info
    emp_moc, rs_moc = {}, {}   # name -> {code: raw metrics}
    for path in files:
        info = moc_info(os.path.basename(path))
        if not info:
            print("Skipping (no MOC in name):", os.path.basename(path)); continue
        code = info["code"]; mocs[code] = info
        sg = parse_file(path)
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
