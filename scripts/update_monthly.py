#!/usr/bin/env python3
"""
My Work Desk — Monthly reference data (Party Master + Beat Utility) updater.

Reads the LeverEDGE "Party Master Report" and "BEAT_MAPPING_UTILITY" xlsx files
(one per RS) emailed to faijan.labs, and writes two encrypted feeds:
  * partymaster.enc  -> per RS, outlet directory (hul, name, beat, address, channels, category)
  * beatutility.enc  -> per RS, each salesman's beats / days / PLGs / outlet count

Per-RS CARRY-FORWARD: an RS whose file isn't present this run keeps its last data,
so a routine build never wipes an RS. A file qualifies when its filename ends
.xlsx and contains the RS code plus "party master" or "beat_mapping"/"beat mapping".
Env: GMAIL_USER, GMAIL_APP_PASSWORD, DATA_KEY
"""
import os, io, re, json, base64, hashlib, datetime, email, imaplib
import openpyxl
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PM_ENC = os.environ.get("PM_ENC_PATH", os.path.join(ROOT, "partymaster.enc"))
BU_ENC = os.environ.get("BU_ENC_PATH", os.path.join(ROOT, "beatutility.enc"))

RS_NAMES = {"10C253": "Dhruva", "101458": "Om", "10C711": "Confiance", "10C676": "Monolistic"}
RS_ORDER = ["10C253", "101458", "10C676", "10C711"]
DAYORD = ["M", "Tu", "W", "Th", "F", "Sa", "Su"]

def encrypt(plaintext, password, iters=150000):
    salt=os.urandom(16); iv=os.urandom(12)
    key=PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iters).derive(password.encode())
    ct=AESGCM(key).encrypt(iv, plaintext.encode(), None)
    b=lambda x: base64.b64encode(x).decode()
    return {"v":1,"kdf":"PBKDF2-SHA256","iter":iters,"salt":b(salt),"iv":b(iv),"ct":b(ct)}

def decrypt(enc, password):
    d=lambda s: base64.b64decode(s)
    key=PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=d(enc["salt"]), iterations=int(enc["iter"])).derive(password.encode())
    return AESGCM(key).decrypt(d(enc["iv"]), d(enc["ct"]), None).decode()

def _rows(wb, name_re):
    sn=next((s for s in wb.sheetnames if re.search(name_re, s, re.I)), wb.sheetnames[0])
    ws=wb[sn]
    try: ws.reset_dimensions()
    except Exception: pass
    return list(ws.iter_rows(values_only=True))

def parse_party(xb):
    wb=openpyxl.load_workbook(io.BytesIO(xb), read_only=True, data_only=True)
    rows=_rows(wb, r"party master report")
    hi=next((i for i,r in enumerate(rows) if r and any(str(c).strip().upper()=="HUL CODE" for c in r if c is not None)), -1)
    if hi<0: wb.close(); return []
    H=[str(c).strip().upper() if c is not None else "" for c in rows[hi]]
    col=lambda n: H.index(n) if n in H else None
    ih,inm,ibt,iad,iw,ip,ic,ity=(col("HUL CODE"),col("PARTY NAME"),col("BEAT"),col("ADDRESS"),col("WINI CHANNEL"),col("PRIMARY CHANNEL"),col("CATEGORY"),col("TYPE"))
    g=lambda r,i: ("" if i is None or i>=len(r) or r[i] is None else str(r[i]).strip())
    out=[]
    for r in rows[hi+1:]:
        if not r or ih is None or ih>=len(r) or r[ih] in (None,""): continue
        out.append({"hul":g(r,ih),"nm":g(r,inm),"bt":g(r,ibt),"ad":g(r,iad)[:46],
                    "ch":g(r,iw),"pc":g(r,ip),"ca":g(r,ic),"ty":g(r,ity)})
    wb.close(); return out

def parse_beat(xb):
    wb=openpyxl.load_workbook(io.BytesIO(xb), read_only=True, data_only=True)
    rows=_rows(wb, r"outlet service info")
    hi=next((i for i,r in enumerate(rows) if r and any(str(c).strip()=="RSSP Code" for c in r if c is not None)), 0)
    H=[str(c).strip() if c is not None else "" for c in rows[hi]]
    col=lambda n: H.index(n) if n in H else None
    irc,irn,ibt,idy,ipl,ihul=(col("RSSP Code"),col("RSSP Name"),col("New Beat Name"),col("Servicing Day"),col("New PLG"),col("Outlet HUL Code"))
    g=lambda r,i: ("" if i is None or i>=len(r) or r[i] is None else str(r[i]).strip())
    men={}
    for r in rows[hi+1:]:
        rc=g(r,irc)
        if not rc: continue
        m=men.setdefault(rc, {"nm":g(r,irn),"beats":{},"days":set(),"plgs":set(),"outs":set()})
        bt,dy=g(r,ibt),g(r,idy)
        if bt and bt not in m["beats"]: m["beats"][bt]=dy
        for x in re.split(r"[,\s]+", dy):
            if x: m["days"].add(x)
        pl=g(r,ipl);  h=g(r,ihul)
        if pl: m["plgs"].add(pl)
        if h: m["outs"].add(h)
    wb.close()
    sd=lambda a: sorted(a, key=lambda x: DAYORD.index(x) if x in DAYORD else 99)
    res=[{"code":c,"nm":m["nm"],"beats":[{"b":b,"d":m["beats"][b]} for b in m["beats"]],
          "days":sd(m["days"]),"plgs":sorted(m["plgs"]),"nout":len(m["outs"])} for c,m in men.items()]
    res.sort(key=lambda s:s["nout"], reverse=True)
    return res

def rs_from_name(fn):
    for code in RS_NAMES:
        if code in fn: return code
    return None

def gather(M, days=45):
    since=(datetime.date.today()-datetime.timedelta(days=days)).strftime("%d-%b-%Y")
    crit='(SINCE %s (OR SUBJECT "MONTHLY" (OR SUBJECT "Party" (OR SUBJECT "Beat" SUBJECT "Master"))))' % since
    typ,data=M.uid("SEARCH",None,crit)
    uids=data[0].split() if (typ=="OK" and data and data[0]) else []
    if not uids:
        typ,data=M.uid("SEARCH",None,f'(SINCE {since})'); uids=data[0].split() if typ=="OK" else []
    party={}; beat={}
    for uid in reversed(uids):
        typ,data=M.uid("FETCH",uid,"(RFC822)")
        if typ!="OK" or not data or not data[0]: continue
        msg=email.message_from_bytes(data[0][1])
        for part in msg.walk():
            fn=(part.get_filename() or ""); low=fn.lower()
            if not low.endswith(".xlsx"): continue
            code=rs_from_name(fn)
            if not code: continue
            if "party master" in low and code not in party:
                pl=part.get_payload(decode=True)
                if pl: party[code]=pl
            elif ("beat_mapping" in low or "beat mapping" in low) and code not in beat:
                pl=part.get_payload(decode=True)
                if pl: beat[code]=pl
    return party, beat

def _load_prev(path, key):
    try: return json.loads(decrypt(json.load(open(path)), key))
    except Exception: return {"rs":{}}

def _build(found, prev, parse_fn, label):
    rs_map=dict(prev.get("rs",{})); fresh=[]
    for code,xb in found.items():
        try: items=parse_fn(xb)
        except Exception as ex: print(f"  ! {label} {code}: {ex}"); continue
        if not items: continue
        rs_map[code]={"name":RS_NAMES.get(code,code),("outlets" if label=="party" else "men"):items}
        fresh.append(RS_NAMES.get(code,code))
    return rs_map, fresh

def _write(path, rs_map, prev, key, inner_key):
    if not rs_map: return None, []
    order=[c for c in RS_ORDER if c in rs_map]+[c for c in rs_map if c not in RS_ORDER]
    ist=datetime.timezone(datetime.timedelta(hours=5,minutes=30))
    payload={"updated_at":"synced "+datetime.datetime.now(ist).strftime("%d %b %Y, %I:%M %p IST"),
             "ts":int(datetime.datetime.now(datetime.timezone.utc).timestamp()*1000),
             "order":order,"rs":rs_map}
    h=hashlib.sha256(json.dumps({c:rs_map[c].get(inner_key) for c in order}, sort_keys=True, default=str).encode()).hexdigest()
    if h==prev.get("_hash",""): return "nochange", order
    payload["_hash"]=h
    open(path,"w").write(json.dumps(encrypt(json.dumps(payload,ensure_ascii=False),key)))
    return "written", order

def main():
    key=os.environ.get("DATA_KEY","")
    pprev=_load_prev(PM_ENC, key); bprev=_load_prev(BU_ENC, key)
    pfound, bfound={}, {}
    # Drive (primary source) — read the shared Drive folder first
    try:
        import cloud_input
        for fn, data in cloud_input.drive_files():
            low=fn.lower()
            if not low.endswith(".xlsx"): continue
            code=rs_from_name(fn)
            if not code: continue
            if "party master" in low: pfound.setdefault(code, data)
            elif "beat_mapping" in low or "beat mapping" in low: bfound.setdefault(code, data)
    except Exception as ex:
        print("  ! drive:", ex)
    # Gmail (fallback) — fill any RS not already found in Drive
    try:
        M=imaplib.IMAP4_SSL("imap.gmail.com"); M.login(os.environ["GMAIL_USER"], os.environ["GMAIL_APP_PASSWORD"])
        try: M.select('"[Gmail]/All Mail"')
        except Exception: M.select("INBOX")
        ep, eb=gather(M); M.logout()
        for k,v in ep.items(): pfound.setdefault(k,v)
        for k,v in eb.items(): bfound.setdefault(k,v)
    except Exception as ex:
        print("  ! gmail:", ex)

    pmap, pfresh=_build(pfound, pprev, parse_party, "party")
    bmap, bfresh=_build(bfound, bprev, parse_beat, "beat")
    ps, porder=_write(PM_ENC, pmap, pprev, key, "outlets")
    bs, border=_write(BU_ENC, bmap, bprev, key, "men")
    if ps is None and bs is None:
        print("No Monthly data (no fresh mail, no prior store)."); return
    pn=sum(len(pmap[c].get("outlets",[])) for c in (porder or [])) if pmap else 0
    bn=sum(len(bmap[c].get("men",[])) for c in (border or [])) if bmap else 0
    print(f"Monthly: party {ps or '-'} ({pn} outlets, fresh {','.join(pfresh) or '-'}); "
          f"beat {bs or '-'} ({bn} salesmen, fresh {','.join(bfresh) or '-'})")

if __name__=="__main__": main()
