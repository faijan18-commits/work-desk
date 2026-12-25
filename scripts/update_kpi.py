#!/usr/bin/env python3
"""
My Work Desk — KPI keynote pictures updater.
Reads KPI/keynote attachments (PDF or image) emailed to faijan.labs, renders them
to compressed JPEGs, encrypts the set with DATA_KEY, and writes kpi.enc + kpi.hash.
The app downloads kpi.enc and shows the pictures behind the user's password — the
same reliable channel as QOC/SGSA/MIS (no app-to-app sync, works on every device).

A mail counts as a KPI mail when its subject OR an attachment filename contains
"kpi" or "keynote". The newest such mail's attachments become the full picture set
(re-emailing replaces it).

Env: GMAIL_USER, GMAIL_APP_PASSWORD, DATA_KEY
"""
import os, io, re, json, base64, hashlib, datetime, email, imaplib
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ENC_PATH  = os.environ.get("KPI_ENC_PATH",  os.path.join(ROOT, "kpi.enc"))
HASH_PATH = os.environ.get("KPI_HASH_PATH", os.path.join(ROOT, "kpi.hash"))

MAX_W = 2400          # cap width so dense tables stay readable but files stay small
JPEG_Q = 82
IMG_EXT = (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif")

def encrypt(plaintext, password, iters=150000):
    salt=os.urandom(16); iv=os.urandom(12)
    key=PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iters).derive(password.encode())
    ct=AESGCM(key).encrypt(iv, plaintext.encode(), None)
    b64=lambda b: base64.b64encode(b).decode()
    return {"v":1,"kdf":"PBKDF2-SHA256","iter":iters,"salt":b64(salt),"iv":b64(iv),"ct":b64(ct)}

def is_kpi_mail(subject, filenames):
    hay = (subject or "").lower() + " " + " ".join(filenames).lower()
    return ("kpi" in hay) or ("keynote" in hay)

def to_jpeg_dataurl(pil_img):
    from PIL import Image
    im = pil_img.convert("RGB")
    if im.width > MAX_W:
        h = round(im.height * MAX_W / im.width)
        im = im.resize((MAX_W, h), Image.LANCZOS)
    buf = io.BytesIO(); im.save(buf, "JPEG", quality=JPEG_Q, optimize=True)
    return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()

def render_attachment(filename, data):
    """Return list of {name, data(dataURL)} for one attachment (PDF -> per page)."""
    from PIL import Image
    base = re.sub(r"\.[^.]+$", "", filename)
    out = []
    if filename.lower().endswith(".pdf"):
        import fitz  # pymupdf
        doc = fitz.open(stream=data, filetype="pdf")
        multi = doc.page_count > 1
        for i, page in enumerate(doc):
            pix = page.get_pixmap(matrix=fitz.Matrix(180/72, 180/72))
            im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            name = base + (f" (p{i+1})" if multi else "")
            out.append({"name": name, "data": to_jpeg_dataurl(im)})
        doc.close()
    elif filename.lower().endswith(IMG_EXT):
        out.append({"name": base, "data": to_jpeg_dataurl(Image.open(io.BytesIO(data)))})
    return out

def gather_from_gmail(M, days=120):
    since = (datetime.date.today() - datetime.timedelta(days=days)).strftime("%d-%b-%Y")
    typ, data = M.uid("SEARCH", None, f'(SINCE {since})')
    uids = data[0].split() if typ == "OK" else []
    for uid in reversed(uids):   # newest first; first KPI mail wins
        typ, data = M.uid("FETCH", uid, "(RFC822)")
        if typ != "OK" or not data or not data[0]:
            continue
        msg = email.message_from_bytes(data[0][1])
        subject = str(email.header.make_header(email.header.decode_header(msg.get("Subject", ""))))
        atts = []
        for part in msg.walk():
            fn = part.get_filename() or ""
            if fn.lower().endswith((".pdf",) + IMG_EXT):
                atts.append((fn, part))
        if not atts:
            continue
        if not is_kpi_mail(subject, [fn for fn, _ in atts]):
            continue
        images = []
        for fn, part in atts:
            payload = part.get_payload(decode=True)
            if not payload:
                continue
            try:
                images.extend(render_attachment(fn, payload))
            except Exception as e:
                print(f"  skip {fn}: {e}")
        if images:
            return images, msg.get("Date", "")
    return [], ""

def main():
    key = os.environ.get("DATA_KEY", "")
    M = imaplib.IMAP4_SSL("imap.gmail.com")
    M.login(os.environ["GMAIL_USER"], os.environ["GMAIL_APP_PASSWORD"])
    try: M.select('"[Gmail]/All Mail"')
    except Exception: M.select("INBOX")
    images, mdate = gather_from_gmail(M)
    M.logout()
    if not images:
        print("No KPI/keynote mail found."); return

    ist = datetime.timezone(datetime.timedelta(hours=5, minutes=30))
    payload = {"updated_at": datetime.datetime.now(ist).strftime("%d %b %Y, %I:%M %p IST"),
               "ts": int(datetime.datetime.now(datetime.timezone.utc).timestamp() * 1000),
               "mail_date": mdate, "images": images}
    body = json.dumps(payload, ensure_ascii=False)
    # hash the image bytes only (ignore volatile timestamps) so unchanged data doesn't churn
    data_hash = hashlib.sha256(json.dumps([im["data"] for im in images], sort_keys=True).encode()).hexdigest()
    old_hash = open(HASH_PATH).read().strip() if os.path.exists(HASH_PATH) else ""
    if data_hash == old_hash:
        print(f"No change in KPI pictures ({len(images)} img) — skipping."); return
    open(ENC_PATH, "w").write(json.dumps(encrypt(body, key)))
    open(HASH_PATH, "w").write(data_hash)
    print(f"Updated KPI pictures — {len(images)} image(s): {', '.join(im['name'] for im in images)}")

if __name__ == "__main__":
    main()
