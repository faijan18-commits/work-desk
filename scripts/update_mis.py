#!/usr/bin/env python3
"""
My Work Desk — MIS Execution updater (runs in GitHub Actions, cloud only).
Reads the latest "Daily MIS Execution" .xlsx from faijan.labs Gmail (forwarded
from Outlook by Power Automate), computes the SGSA FF tables (D+F+NUTS and PP),
encrypts them with DATA_KEY, and writes mis.enc + mis.hash to the repo root.

Env vars:
  GMAIL_USER, GMAIL_APP_PASSWORD  -> Gmail IMAP login (app password)
  DATA_KEY                        -> password that locks/unlocks the data
  MIS_LOCAL_FILE (optional)       -> a local .xlsx path; skips IMAP (for testing)
"""
import os, io, json, base64, hashlib, datetime, email, imaplib, re
import pandas as pd, numpy as np
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ENC_PATH  = os.path.join(ROOT, "mis.enc")
HASH_PATH = os.path.join(ROOT, "mis.hash")

SHEET = "Compiled basedata"
AREA="ASM_AREA_PC"; FF="FF"; RS="RS NAME"; RS_CODE="RS CODE"
ECO_T="ECO TGT"; ECO_A="ECO ACH"; TA_T="TA TGT"; TA_A="TA ACH"
S2_T="S2D N+1 TGT"; S2_A="S2D N+1 ACH"; MD_T="MD TA TGT"; MD_A="MD TA ACH"
ME_T="ME Seatfill TGT"; ME_A="ME Seatfill Ach."; LY="UBC LY till dt."; CY="UBC CY till dt."
NUMCOLS=[ECO_T,ECO_A,TA_T,TA_A,S2_T,S2_A,MD_T,MD_A,ME_T,ME_A,LY,CY]

# ---------------- fetch newest Daily MIS Execution .xlsx ----------------
def fetch_all_mocs_from_gmail():
    user = os.environ["GMAIL_USER"]; pw = os.environ["GMAIL_APP_PASSWORD"]
    M = imaplib.IMAP4_SSL("imap.gmail.com")
    M.login(user, pw); M.select("INBOX")
    uids = []
    try:
        typ, data = M.uid("SEARCH", None, "X-GM-RAW",
                          '"has:attachment filename:xlsx (Daily_MIS OR \\"MIS Execution\\" OR \\"Daily MIS\\" OR Execution_Tracker)"')
        if typ == "OK":
            uids = data[0].split()
    except Exception as e:
        print("X-GM-RAW search failed, falling back:", e)
    if not uids:
        since = (datetime.date.today() - datetime.timedelta(days=20)).strftime("%d-%b-%Y")
        typ, data = M.uid("SEARCH", None, f'(SINCE {since})')
        uids = data[0].split() if typ == "OK" else []
    found = {}   # MOC label -> (payload, fn, mdate); newest mail per MOC
    for uid in reversed(uids):
        typ, data = M.uid("FETCH", uid, "(RFC822)")
        if typ != "OK" or not data or not data[0]:
            continue
        msg = email.message_from_bytes(data[0][1])
        mdate = msg.get("Date", "")
        for part in msg.walk():
            fn = part.get_filename()
            if fn and fn.lower().endswith(".xlsx") and "mis" in fn.lower():
                label = moc_from_name(fn) or "Unknown"
                if label in found:
                    continue
                payload = part.get_payload(decode=True)
                if payload:
                    found[label] = (payload, fn, mdate)
    M.logout()
    if not found:
        raise RuntimeError("No Daily MIS Execution .xlsx found in faijan.labs inbox.")
    return found

# ---------------- compute SGSA FF tables ----------------
def _rsname(s):
    s = str(s).strip()
    if ":" in s: s = s.split(":", 1)[1].strip()
    return s or "—"

def compute(xlsx_bytes):
    df = pd.read_excel(io.BytesIO(xlsx_bytes), sheet_name=SHEET, engine="openpyxl", header=0)
    df.columns = [str(c).strip() for c in df.columns]
    for c in NUMCOLS:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    df[AREA] = df[AREA].astype(str).str.strip()
    df[FF]   = df[FF].astype(str).str.strip()
    sg = df[df[AREA].str.upper().str.startswith("SGSA")].copy()
    sg["grp"] = np.where(sg[AREA].str.upper().str.endswith("_PP"), "PP", "D+F+NUTS")
    bad = ["#N/A", "NA", "NAN", "", "0", "NONE"]
    sg["ff2"] = np.where(sg[FF].str.upper().isin(bad), "Unassigned", sg[FF])
    sg["rsn"] = sg[RS].map(_rsname)

    pct = lambda a, t: round(a/t*100, 1) if t else 0.0
    def agg(d):
        g = lambda c: round(float(d[c].sum()))                  # additive: TA, MD TA, UBC
        u = d.drop_duplicates(subset=[RS_CODE])                 # RS-level metrics: one row per RS
        o = lambda c: round(float(u[c].sum()))                  # ECO, S2D, ME Seatfill (repeated per row)
        return dict(eco_t=o(ECO_T), eco_a=o(ECO_A), ta_t=g(TA_T), ta_a=g(TA_A),
                    s2d_t=o(S2_T), s2d_a=o(S2_A), md_t=g(MD_T), md_a=g(MD_A),
                    me_t=o(ME_T), me_a=o(ME_A), ubc_ly=g(LY), ubc_cy=g(CY))
    def row(a):
        a["eco_p"]=pct(a["eco_a"],a["eco_t"]); a["ta_p"]=pct(a["ta_a"],a["ta_t"])
        a["s2d_p"]=pct(a["s2d_a"],a["s2d_t"]); a["md_p"]=pct(a["md_a"],a["md_t"])
        a["me_p"]=pct(a["me_a"],a["me_t"])
        a["ubc_g"]=round((a["ubc_cy"]-a["ubc_ly"])/a["ubc_ly"]*100,1) if a["ubc_ly"] else 0.0
        return a

    tables = {}
    for key, g in [("dfn","D+F+NUTS"), ("pp","PP")]:
        sub = sg[sg["grp"]==g]
        rows = []
        for e, d in sub.groupby("ff2"):
            r = row({**agg(d), "emp": e})
            rs = [row({**agg(rd), "rs": rn}) for rn, rd in d.groupby("rsn")]
            rs.sort(key=lambda z: -z["eco_t"]); r["rs"] = rs
            rows.append(r)
        rows.sort(key=lambda r: (r["emp"]=="Unassigned", -r["eco_t"]))
        tables[key] = {"rows": rows, "total": row(agg(sub))}
    tables["all_total"] = row(agg(sg))
    return tables

def moc_from_name(fn):
    m = re.search(r"MOC[ _]?(\d{2})[\u2019'_ ]?(\d{2,4})", fn or "", re.I)
    if m:
        mm, yy = int(m.group(1)), int(m.group(2)); yy = yy if yy >= 100 else 2000 + yy
        try: return datetime.date(yy, mm, 1).strftime("%b %Y")
        except Exception: pass
    return ""

def moc_ym(fn):
    m = re.search(r"MOC[ _]?(\d{2})[\u2019'_ ]?(\d{2,4})", fn or "", re.I)
    if m:
        _y = int(m.group(2)); return ((_y if _y >= 100 else 2000 + _y), int(m.group(1)))
    return (0, 0)

def encrypt(plaintext, password, iters=150000):
    salt=os.urandom(16); iv=os.urandom(12)
    key=PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iters).derive(password.encode())
    ct=AESGCM(key).encrypt(iv, plaintext.encode(), None)
    b64=lambda b: base64.b64encode(b).decode()
    return {"v":1,"kdf":"PBKDF2-SHA256","iter":iters,"salt":b64(salt),"iv":b64(iv),"ct":b64(ct)}

def main():
    local = os.environ.get("MIS_LOCAL_FILE")
    if local:
        fn = os.path.basename(local)
        files = { (moc_from_name(fn) or "Current"): (open(local,"rb").read(), fn, "") }
    else:
        files = fetch_all_mocs_from_gmail()
        # Keep only the 2 newest MOCs (running + just-closed) for the live tab.
        files = dict(sorted(files.items(), key=lambda kv: moc_ym(kv[1][1]), reverse=True)[:2])

    ist = datetime.timezone(datetime.timedelta(hours=5, minutes=30))
    bymoc = {}
    for label, (xlsx, fn, mdate) in files.items():
        bymoc[label] = {"mail_date": mdate, "source_file": fn, "moc": label,
                        "ym": list(moc_ym(fn)), "tables": compute(xlsx)}

    data_hash = hashlib.sha256(json.dumps(bymoc, sort_keys=True).encode()).hexdigest()
    old_hash = open(HASH_PATH).read().strip() if os.path.exists(HASH_PATH) else ""
    if data_hash == old_hash:
        print("No change in MIS data — skipping."); return

    order = sorted(bymoc.keys(), key=lambda L: tuple(bymoc[L]["ym"]), reverse=True)  # newest first
    # Month rollover: if the newest MOC file is the FINAL report, that MOC is closed.
    # Show it as "(final)" and put the NEXT calendar month on top as the (pending) current.
    newest_final = bool(re.search(r"final", bymoc[order[0]]["source_file"] or "", re.I))
    if newest_final:
        closed = order[0]
        ny, nm = bymoc[closed]["ym"]
        ny, nm = (ny + 1, 1) if nm == 12 else (ny, nm + 1)
        cur = datetime.date(ny, nm, 1).strftime("%b %Y")
        # Live tab shows ONLY current (pending) + the just-closed month.
        # Older months stay in History (keeps the app light).
        bymoc = {closed: bymoc[closed]}
        bymoc[cur] = {"mail_date": "", "source_file": "", "moc": cur,
                      "ym": [ny, nm], "pending": True, "tables": {}}
        moclist = [{"code": cur, "label": cur, "ym": [ny, nm], "pending": True},
                   {"code": closed, "label": closed + " (final)", "ym": bymoc[closed]["ym"]}]
    else:
        moclist = [{"code": L, "label": L + (" (final)" if i > 0 else ""), "ym": bymoc[L]["ym"]}
                   for i, L in enumerate(order)]
    payload = {"updated_at": datetime.datetime.now(ist).strftime("%d %b %Y, %I:%M %p IST"),
               "moclist": moclist, "bymoc": bymoc}
    enc = encrypt(json.dumps(payload, ensure_ascii=False), os.environ["DATA_KEY"])
    open(ENC_PATH,"w").write(json.dumps(enc))
    open(HASH_PATH,"w").write(data_hash)
    nt = bymoc[order[0]]["tables"]
    print(f"Updated MIS — {len(order)} MOC(s): {', '.join(order)}. Newest {order[0]}: "
          f"SGSA ECO {nt['all_total']['eco_p']}%, D+F+NUTS {nt['dfn']['total']['eco_p']}%, PP {nt['pp']['total']['eco_p']}%")

if __name__ == "__main__":
    main()
