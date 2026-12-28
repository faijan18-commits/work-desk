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

def moc_from_name(fn):
    import re
    m=re.search(r"MOC\s*(\d{1,2})'?(\d{2,4})", fn or "", re.I)
    if not m: return ""
    mo=int(m.group(1)); yy=m.group(2); yr=int(yy) if len(yy)==4 else 2000+int(yy)
    try: return datetime.date(yr,mo,1).strftime("%b %Y")
    except Exception: return ""

def fetch_sec_xlsb():
    local=os.environ.get("SEC_XLSB")
    if local: return open(local,"rb").read(), os.environ.get("SEC_NAME","local")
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
                if pl: M.logout(); return pl, fn
    M.logout(); return None, ""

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
    def gn(r,name):
        i=ix.get(name)
        try: return round(float(r[i]),2)
        except Exception: return 0.0
    # Each RS appears once per (Basepack Plg x Channel) -> a specific FF, with PRI TGT/ACH.
    for r in rows[1:]:
        rc=g(r,"RS Code")
        if not rc: continue
        e=rs.get(rc)
        if e is None:
            e=rs[rc]={"a":g(r,"Area"),"asm":g(r,"ASM Name"),"tw":g(r,"Town"),"nm":g(r,"RS Name"),"ff":[]}
        plg=g(r,"Basepack Plg"); ch=g(r,"Channel"); ff=g(r,"Emp Name")
        if not ff and not plg: continue
        # ff row: [plg, channel, ff_name, pri_tgt, pri_ach]
        e["ff"].append([plg, ch, ff, gn(r,"PRI TGT"), gn(r,"PRI ACH")])
    return rs

def main():
    key=os.environ.get("DATA_KEY","")
    xb,fn=fetch_sec_xlsb()
    if not xb: print("No Secondary Tracker mail found."); return
    rs=build(xb)
    if not rs: print("RS BASE parsed but empty."); return
    moc=moc_from_name(fn)
    core=json.dumps(sorted([f"{k}|{v['a']}|"+";".join(sorted(x[2] for x in v['ff'])) for k,v in rs.items()]), separators=(",",":"))
    dh=hashlib.sha256((core+"|"+moc).encode()).hexdigest()
    old=open(HASH_PATH).read().strip() if os.path.exists(HASH_PATH) else ""
    if dh==old:
        print(f"No change in RS BASE ({len(rs)} RS) — skipping."); return
    ist=datetime.timezone(datetime.timedelta(hours=5,minutes=30))
    payload={"updated_at":datetime.datetime.now(ist).strftime("%d %b %Y, %I:%M %p IST"),"moc":moc,"map":rs}
    open(ENC_PATH,"w").write(json.dumps(encrypt(json.dumps(payload,ensure_ascii=False,separators=(",",":")),key)))
    open(HASH_PATH,"w").write(dh)
    allff=set(x[2] for v in rs.values() for x in v["ff"] if x[2])
    nar=len(set(v["a"] for v in rs.values()))
    ffrows=sum(len(v["ff"]) for v in rs.values())
    print(f"Updated RS BASE ({moc or 'MOC?'}) — {len(rs)} RS, {len(allff)} FFs, {ffrows} FF-rows, {nar} areas")

if __name__=="__main__": main()
