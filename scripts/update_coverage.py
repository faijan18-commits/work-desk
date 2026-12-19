#!/usr/bin/env python3
"""
My Work Desk — Coverage (Outlets) cloud updater.
Reads the latest coverage.json emailed to faijan.labs (from build_coverage.py on the PC),
encrypts it with DATA_KEY, writes coverage.enc + coverage.hash to the repo root.
(In-app upload of coverage.json is the manual fallback; handled in the browser.)

Env: GMAIL_USER, GMAIL_APP_PASSWORD, DATA_KEY
     COVERAGE_LOCAL_FILE (optional) -> a local coverage.json; skips IMAP (for testing).
"""
import os, json, base64, hashlib, datetime, email, imaplib
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ENC_PATH  = os.path.join(ROOT, "coverage.enc")
HASH_PATH = os.path.join(ROOT, "coverage.hash")

def fetch_json_from_gmail():
    M = imaplib.IMAP4_SSL("imap.gmail.com")
    M.login(os.environ["GMAIL_USER"], os.environ["GMAIL_APP_PASSWORD"])
    try: M.select('"[Gmail]/All Mail"')
    except Exception: M.select("INBOX")
    since = (datetime.date.today() - datetime.timedelta(days=40)).strftime("%d-%b-%Y")
    typ, data = M.uid("SEARCH", None, f'(SINCE {since})')
    uids = data[0].split() if typ == "OK" else []
    for uid in reversed(uids):          # newest first
        typ, data = M.uid("FETCH", uid, "(RFC822)")
        if typ != "OK" or not data or not data[0]: continue
        msg = email.message_from_bytes(data[0][1])
        for part in msg.walk():
            fn = (part.get_filename() or "").lower()
            if fn.endswith(".json") and "coverage" in fn:
                payload = part.get_payload(decode=True)
                if payload:
                    M.logout(); return payload.decode("utf-8", "ignore"), msg.get("Date", "")
    M.logout()
    raise RuntimeError("No coverage.json attachment found in faijan.labs.")

def encrypt(plaintext, password, iters=150000):
    salt=os.urandom(16); iv=os.urandom(12)
    key=PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iters).derive(password.encode())
    ct=AESGCM(key).encrypt(iv, plaintext.encode(), None)
    b64=lambda b: base64.b64encode(b).decode()
    return {"v":1,"kdf":"PBKDF2-SHA256","iter":iters,"salt":b64(salt),"iv":b64(iv),"ct":b64(ct)}

def main():
    local = os.environ.get("COVERAGE_LOCAL_FILE")
    if local:
        txt = open(local, encoding="utf-8").read()
    else:
        txt, _ = fetch_json_from_gmail()
    # validate it parses + has the expected shape
    obj = json.loads(txt)
    if "outlets" not in obj:
        print("coverage.json missing 'outlets' — skipping."); return
    data_hash = hashlib.sha256(txt.encode("utf-8")).hexdigest()
    old = open(HASH_PATH).read().strip() if os.path.exists(HASH_PATH) else ""
    if data_hash == old:
        print("No change in coverage data — skipping."); return
    enc = encrypt(txt, os.environ["DATA_KEY"])
    open(ENC_PATH, "w").write(json.dumps(enc)); open(HASH_PATH, "w").write(data_hash)
    c = obj.get("counts", {})
    print(f"Updated coverage.enc — {c.get('outlets','?')} outlets, {c.get('salesmen','?')} salesmen, {c.get('unmapped','?')} unmapped ({len(txt)/1e6:.1f} MB json)")

if __name__ == "__main__":
    main()
