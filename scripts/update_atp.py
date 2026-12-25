#!/usr/bin/env python3
"""
My Work Desk — Depot ATP (stock) updater.
Reads the DEPOTWISE ATP pivot (xlsx) emailed to faijan.labs, keeps the user's
depots, encrypts with DATA_KEY, writes atp.enc + atp.hash. App shows depot stock.

A mail counts when an attachment filename contains "ATP" or "DEPOTWISE".
Env: GMAIL_USER, GMAIL_APP_PASSWORD, DATA_KEY
"""
import os, io, json, base64, hashlib, datetime, email, imaplib
import openpyxl
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ENC_PATH  = os.environ.get("ATP_ENC_PATH",  os.path.join(ROOT, "atp.enc"))
HASH_PATH = os.environ.get("ATP_HASH_PATH", os.path.join(ROOT, "atp.hash"))
DEPOTS = set((os.environ.get("ATP_DEPOTS") or "VABH,ABDH").split(","))

def encrypt(plaintext, password, iters=150000):
    salt=os.urandom(16); iv=os.urandom(12)
    key=PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iters).derive(password.encode())
    ct=AESGCM(key).encrypt(iv, plaintext.encode(), None)
    b64=lambda b: base64.b64encode(b).decode()
    return {"v":1,"kdf":"PBKDF2-SHA256","iter":iters,"salt":b64(salt),"iv":b64(iv),"ct":b64(ct)}

def num(v): return float(v) if isinstance(v,(int,float)) else 0.0

def parse_atp(xbytes):
    wb=openpyxl.load_workbook(io.BytesIO(xbytes), read_only=True, data_only=True)
    ws=wb[wb.sheetnames[0]]
    hdr=None; pc=cat=desc=mat=''; rows=[]
    for r in ws.iter_rows(values_only=True):
        if hdr is None:
            cells=[str(x).strip() if x is not None else '' for x in r]
            if 'DEPOT' in cells: hdr=cells
            continue
        if not r or r[4] in (None,''): continue
        # forward-fill the pivot's blank-repeated outer fields
        if r[0] not in (None,''): pc=str(r[0])
        if r[1] not in (None,''): cat=str(r[1])
        if r[2] not in (None,''): desc=str(r[2])
        if r[3] not in (None,''): mat=str(r[3])
        dep=str(r[4]).strip()
        if dep not in DEPOTS: continue
        qoh=num(r[7]); atp=num(r[8]); intr=num(r[11]); mocs=num(r[6]); gte=num(r[5])
        if qoh==0 and atp==0 and intr==0 and mocs==0: continue
        rows.append({"dep":dep,"pc":pc,"cat":cat,"desc":desc,"mat":mat,
                     "qoh":round(qoh),"atp":round(atp),"intr":round(intr),
                     "mocs":round(mocs),"gte":round(gte)})
    wb.close()
    return rows

def gather(M, days=20):
    since=(datetime.date.today()-datetime.timedelta(days=days)).strftime("%d-%b-%Y")
    typ,data=M.uid("SEARCH",None,f'(SINCE {since})'); uids=data[0].split() if typ=="OK" else []
    for uid in reversed(uids):
        typ,data=M.uid("FETCH",uid,"(RFC822)")
        if typ!="OK" or not data or not data[0]: continue
        msg=email.message_from_bytes(data[0][1])
        for part in msg.walk():
            fn=(part.get_filename() or "")
            if fn.lower().endswith(".xlsx") and ("atp" in fn.lower() or "depotwise" in fn.lower()):
                payload=part.get_payload(decode=True)
                if payload: return payload, msg.get("Date","")
    return None, ""

def main():
    key=os.environ.get("DATA_KEY","")
    M=imaplib.IMAP4_SSL("imap.gmail.com"); M.login(os.environ["GMAIL_USER"], os.environ["GMAIL_APP_PASSWORD"])
    try: M.select('"[Gmail]/All Mail"')
    except Exception: M.select("INBOX")
    xb,mdate=gather(M); M.logout()
    if not xb: print("No ATP mail found."); return
    rows=parse_atp(xb)
    if not rows: print("ATP parsed but no rows for depots",DEPOTS); return
    ist=datetime.timezone(datetime.timedelta(hours=5,minutes=30))
    payload={"updated_at":datetime.datetime.now(ist).strftime("%d %b %Y, %I:%M %p IST"),
             "ts":int(datetime.datetime.now(datetime.timezone.utc).timestamp()*1000),
             "mail_date":mdate,"depots":sorted(DEPOTS),"rows":rows}
    data_hash=hashlib.sha256(json.dumps(rows,sort_keys=True).encode()).hexdigest()
    old=open(HASH_PATH).read().strip() if os.path.exists(HASH_PATH) else ""
    if data_hash==old: print(f"No change in ATP ({len(rows)} rows) — skipping."); return
    open(ENC_PATH,"w").write(json.dumps(encrypt(json.dumps(payload,ensure_ascii=False),key)))
    open(HASH_PATH,"w").write(data_hash)
    print(f"Updated ATP — {len(rows)} rows for {', '.join(sorted(DEPOTS))}")

if __name__=="__main__": main()
