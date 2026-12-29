#!/usr/bin/env python3
"""
My Work Desk — History builder (runs in GitHub Actions, cloud only).

Reads the FINAL secondary trackers (one per MOC) from faijan.labs Gmail,
and for EACH MOC computes the SAME 3 SGSA tables the live Secondary tab shows
(DC D+F+NUTS, DC PP, OFM) with employee -> RS rows. It also builds quarter
(MQ/JQ/SQ/DQ) and year roll-ups in the same table shape, encrypts everything
with DATA_KEY, and writes history.enc + history.hash to the repo root.

The app's History view renders each period with the very same renderer as the
Secondary tab, so history looks identical to the live tab.

Env vars:
  GMAIL_USER, GMAIL_APP_PASSWORD  -> Gmail IMAP login (app password)
  DATA_KEY                        -> password that locks/unlocks the data
  HISTORY_DIR (optional)          -> a local folder of .xlsb finals (testing); skips IMAP
"""
import os, re, glob, json, hashlib, datetime, io, email, imaplib, base64
from collections import defaultdict
import pandas as pd, numpy as np
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ENC_PATH  = os.path.join(ROOT, "history.enc")
HASH_PATH = os.path.join(ROOT, "history.hash")
DEFAULT_DIR = os.path.join(ROOT, "history_src")

NUMCOLS = ["PRI TGT", "PRI ACH", "SEC TGT", "SEC ACH", "Yest Ach"]
QORD = {"MQ": 1, "JQ": 2, "SQ": 3, "DQ": 4}

def moc_info(fn):
    m = re.search(r"MOC[ _]?(\d{2})[\u2019'_ ]?(\d{2,4})", fn or "")
    if not m:
        return None
    mm, yy = int(m.group(1)), int(m.group(2))
    year = yy if yy >= 100 else 2000 + yy
    try:
        label = datetime.date(year, mm, 1).strftime("%b %Y")
    except Exception:
        return None
    # Faijan's fiscal quarters, named by the month the quarter ENDS in:
    # MQ=Jan-Mar, JQ=Apr-Jun, SQ=Jul-Sep, DQ=Oct-Dec
    qname = {1:"MQ",2:"MQ",3:"MQ",4:"JQ",5:"JQ",6:"JQ",7:"SQ",8:"SQ",9:"SQ",10:"DQ",11:"DQ",12:"DQ"}[mm]
    return {"code": f"{mm:02d}'{yy:02d}", "label": label, "year": str(year),
            "q": f"{qname}-{yy:02d}", "mm": mm, "yy": yy}

def parse_file(src):
    """src = path or file-like. Returns the SGSA-filtered RS BASE rows."""
    df = pd.read_excel(src, sheet_name="RS BASE ", engine="pyxlsb", header=0)
    df.columns = [str(c).strip() for c in df.columns]
    # Early-2026 trackers (MOC 01-03) predate the DC/OFM split and have no primary
    # columns — treat all rows as DC so they still render; missing PRI stays 0.
    if "Channel" not in df.columns:
        df["Channel"] = "DC"
    if "Basepack Plg" not in df.columns:
        df["Basepack Plg"] = ""
    for c in NUMCOLS:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0) if c in df.columns else 0
    for c in ["Area", "Channel", "Basepack Plg", "Emp Name", "RS Name"]:
        if c in df.columns:
            df[c] = df[c].astype(str).str.strip()
    sg = df[(df["Area"].str.upper() == "SGSA")
            & (df["Emp Name"] != "") & (df["Emp Name"].str.lower() != "nan")].copy()
    return sg

# ---- identical table shape to update_sgsa.compute() (the live Secondary tab) ----
def compute_tables(sg):
    sg = sg.copy()
    sg["grp"] = np.where(sg["Basepack Plg"].str.upper() == "PP", "PP", "D+F+NUTS")
    # Channel naming changed mid-2026: "DC" (Jul+) was "NON OFM" in Apr-Jun, and
    # early months have no channel. Treat anything that isn't OFM as the DC side.
    isofm = sg["Channel"].astype(str).str.upper().eq("OFM")
    pct = lambda a, t: round(a / t * 100, 1) if t else 0.0
    def agg(d):
        return dict(pri_tgt=round(float(d["PRI TGT"].sum()), 1), pri_ach=round(float(d["PRI ACH"].sum()), 1),
                    sec_tgt=round(float(d["SEC TGT"].sum()), 1), sec_ach=round(float(d["SEC ACH"].sum()), 1),
                    yest=round(float(d["Yest Ach"].sum()), 1))
    def row(a):
        a["pri_pct"] = pct(a["pri_ach"], a["pri_tgt"]); a["sec_pct"] = pct(a["sec_ach"], a["sec_tgt"])
        a["yest_pct"] = pct(a["yest"], a["sec_tgt"]); return a
    tables = {}
    for key, g in [("dc_dfn", "D+F+NUTS"), ("dc_pp", "PP")]:
        sub = sg[(~isofm) & (sg["grp"] == g)]
        rows = []
        for e, d in sub.groupby("Emp Name"):
            r = row({**agg(d), "emp": e})
            rs = [row({**agg(rd), "rs": str(rn).strip()}) for rn, rd in d.groupby("RS Name")]
            rs.sort(key=lambda z: -z["sec_tgt"]); r["rs"] = rs
            rows.append(r)
        rows.sort(key=lambda r: -r["sec_tgt"])
        tables[key] = {"rows": rows, "total": row(agg(sub))}
    ofm = sg[isofm]; orows = []
    for e, d in sorted(ofm.groupby("Emp Name"), key=lambda kv: -kv[1]["SEC TGT"].sum()):
        for g, gd in d.groupby("grp"):
            a = row(agg(gd)); a.update(emp=e, group=g, is_tot=False)
            grs = [row({**agg(rd), "rs": str(rn).strip()}) for rn, rd in gd.groupby("RS Name")]
            grs.sort(key=lambda z: -z["sec_tgt"]); a["rs"] = grs
            orows.append(a)
        rs = [row({**agg(rd), "rs": str(rn).strip()}) for rn, rd in d.groupby("RS Name")]
        rs.sort(key=lambda z: -z["sec_tgt"])
        t = row(agg(d)); t.update(emp=e, group="Total", is_tot=True, rs=rs); orows.append(t)
    tables["ofm"] = {"rows": orows, "total": row(agg(ofm))}
    return tables

def encrypt(plaintext, password, iters=150000):
    salt = os.urandom(16); iv = os.urandom(12)
    key = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iters).derive(password.encode())
    ct = AESGCM(key).encrypt(iv, plaintext.encode(), None)
    b64 = lambda b: base64.b64encode(b).decode()
    return {"v": 1, "kdf": "PBKDF2-SHA256", "iter": iters, "salt": b64(salt), "iv": b64(iv), "ct": b64(ct)}

# ---------------- fetch FINAL secondary trackers from Gmail (one per MOC) ----------------
def fetch_finals_from_gmail():
    user = os.environ["GMAIL_USER"]; pw = os.environ["GMAIL_APP_PASSWORD"]
    M = imaplib.IMAP4_SSL("imap.gmail.com"); M.login(user, pw); M.select("INBOX")
    uids = []
    try:
        typ, data = M.uid("SEARCH", None, "X-GM-RAW", '"has:attachment filename:xlsb FINAL_REPORT"')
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

    bymoc = {}   # code -> (info, sg_df)
    for fname, src in sources:
        info = moc_info(fname)
        if not info:
            print("Skipping (no MOC in name):", fname); continue
        bymoc[info["code"]] = (info, parse_file(src))
    if not bymoc:
        print("No valid MOC files found."); return

    codes = sorted(bymoc, key=lambda c: (bymoc[c][0]["yy"], bymoc[c][0]["mm"]))
    periods = []

    # one period per MOC
    for c in codes:
        info, sg = bymoc[c]
        periods.append({"key": c, "label": info["label"], "kind": "moc", "q": info["q"],
                        "updated_at": "Final secondary tracker", "tables": compute_tables(sg)})

    # quarter roll-ups (zero out "yesterday" — meaningless across months)
    def concat(cs):
        parts = []
        for c in cs:
            d = bymoc[c][1].copy(); d["Yest Ach"] = 0; parts.append(d)
        return pd.concat(parts, ignore_index=True)

    qg = defaultdict(list)
    for c in codes:
        qg[bymoc[c][0]["q"]].append(c)
    for q in sorted(qg, key=lambda s: (int(s.split("-")[1]), QORD.get(s.split("-")[0], 9))):
        months = ", ".join(bymoc[c][0]["label"].split()[0] for c in qg[q])
        periods.append({"key": q, "label": q, "kind": "quarter",
                        "updated_at": f"{len(qg[q])} MOCs: {months}", "tables": compute_tables(concat(qg[q]))})

    # year roll-ups
    yg = defaultdict(list)
    for c in codes:
        yg[bymoc[c][0]["year"]].append(c)
    for y in sorted(yg):
        periods.append({"key": "Y" + y, "label": "Year " + y, "kind": "year",
                        "updated_at": f"{len(yg[y])} MOCs", "tables": compute_tables(concat(yg[y]))})

    hist = {
        "generated": datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=5, minutes=30))).strftime("%d %b %Y, %I:%M %p IST"),
        "type": "secondary",
        "periods": periods,
    }
    txt = json.dumps(hist, ensure_ascii=False, separators=(",", ":"))
    data_hash = hashlib.sha256(txt.encode("utf-8")).hexdigest()
    old = open(HASH_PATH).read().strip() if os.path.exists(HASH_PATH) else ""
    if data_hash == old:
        print("No change in history — skipping."); return
    enc = encrypt(txt, os.environ["DATA_KEY"])
    open(ENC_PATH, "w").write(json.dumps(enc))
    open(HASH_PATH, "w").write(data_hash)
    nmoc = sum(1 for p in periods if p["kind"] == "moc")
    print(f"Built history.enc — {nmoc} MOCs, {len(periods)} periods ({len(txt)/1e6:.2f} MB json)")

if __name__ == "__main__":
    main()
