#!/usr/bin/env python3
"""
My Work Desk — RS BASE map (RS -> Area / FF / ASM / Town).

Reads the "RS BASE" sheet from the Secondary Tracker xlsb (faijan.labs) and
emits an encrypted rs_base.enc the app uses to group Primary by Area and by FF.

Env: GMAIL_USER, GMAIL_APP_PASSWORD, DATA_KEY
Optional: SEC_XLSB (local file, skips Gmail — for testing)
"""
import os, json, base64, hashlib, datetime, email, imaplib
from pyxlsb import open_workbook
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ROOT=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ENC_PATH=os.environ.get("RSBASE_ENC_PATH", os.path.join(ROOT,"rs_base.enc"))
HASH_PATH=os.environ.get("RSBASE_HASH_PATH", os.path.join(ROOT,"rs_base.hash"))

def encrypt(plaintext, password, iters=150000):
    salt=os.urandom(16); iv=os.urandom(12)
    key=PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iters).derive(password.encode())
    ct=AESGCM(key).encrypt(iv, plaintext.encode(), None)
    b=lambda x: base64.b64encode(x).decode()
    return {"v":1,"kdf":"PBKDF2-SHA256","iter":iters,"salt":b(salt),"iv":b(iv),"ct":b(ct)}

def cstr(v):
    if v is None: return ""
    if isinstance(v,float) and v.is_integer(): return str(int(v))
    return str(v).strip()

def fetch_sec_xlsb():
    local=os.environ.get("SEC_XLSB")
    if local: return open(local,"rb").read()
    M=imaplib.IMAP4_SSL("imap.gmail.com"); M.login(os.environ["GMAIL_USER"], os.environ["GMAIL_APP_PASSWORD"])
    try: M.select('"[Gmail]/All Mail"')
    except Exception: M.select("INBOX")
    since=(datetime.date.today()-datetime.timedelta(days=25)).strftime("%d-%b-%Y")
    typ,data=M.uid("SEARCH",None,f'(SINCE {since})'); uids=data[0].split() if typ=="OK" else []
    for uid in reversed(uids):
        typ,data=M.uid("FETCH",uid,"(RFC822)")
        if typ!="OK" or not data or not data[0]: continue
        msg=email.message_from_bytes(data[0][1])
        for part in msg.walk():
            fn=(part.get_filename() or "")
            if fn.lower().endswith(".xlsb") and "secondary" in fn.lower():
                pl=part.get_payload(decode=True)
                if pl: M.logout(); return pl
    M.logout(); return None

def build(xbytes):
    tmp="/tmp/_sec_rsbase.xlsb"; open(tmp,"wb").write(xbytes)
    rs={}
    with open_workbook(tmp) as wb:
        target=next((s for s in wb.sheets if s.strip().lower()=="rs base"), None)
        if not target: raise RuntimeError("No 'RS BASE' sheet in secondary tracker")
        with wb.get_sheet(target) as sh:
            rows=[[c.v for c in r] for r in sh.rows()]
    if not rows: return {}
    hdr=[cstr(x) for x in rows[0]]
    ix={h:i for i,h in enumerate(hdr)}
    def g(r,name):
        i=ix.get(name)
        return cstr(r[i]) if (i is not None and i<len(r)) else ""
    for r in rows[1:]:
        rc=g(r,"RS Code")
        if not rc or rc in rs: continue
        rs[rc]={"a":g(r,"Area"),"ff":g(r,"Emp Name"),"asm":g(r,"ASM Name"),"tw":g(r,"Town")}
    return rs

def main():
    key=os.environ.get("DATA_KEY","")
    xb=fetch_sec_xlsb()
    if not xb: print("No Secondary Tracker mail found."); return
    rs=build(xb)
    if not rs: print("RS BASE parsed but empty."); return
    core=json.dumps(sorted([f"{k}|{v['a']}|{v['ff']}" for k,v in rs.items()]), separators=(",",":"))
    dh=hashlib.sha256(core.encode()).hexdigest()
    old=open(HASH_PATH).read().strip() if os.path.exists(HASH_PATH) else ""
    if dh==old:
        print(f"No change in RS BASE ({len(rs)} RS) — skipping."); return
    ist=datetime.timezone(datetime.timedelta(hours=5,minutes=30))
    payload={"updated_at":datetime.datetime.now(ist).strftime("%d %b %Y, %I:%M %p IST"),"map":rs}
    open(ENC_PATH,"w").write(json.dumps(encrypt(json.dumps(payload,ensure_ascii=False,separators=(",",":")),key)))
    open(HASH_PATH,"w").write(dh)
    nff=len(set(v["ff"] for v in rs.values())); nar=len(set(v["a"] for v in rs.values()))
    print(f"Updated RS BASE — {len(rs)} RS, {nff} FFs, {nar} areas")

if __name__=="__main__": main()
