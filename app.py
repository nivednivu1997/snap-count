#!/usr/bin/env python3
"""Snap Count: photo inventory with the laptop camera.

Run:  python3 ~/inventory-tool/app.py
Opens http://127.0.0.1:8765 in your browser. Press Ctrl+C here to stop.
Add --phone to also use it from a phone on the same Wi-Fi.

- The browser shows the webcam. Capture a photo, an AI model names the item,
  you enter the quantity, and it goes on the list. The model is Claude (through
  Claude Code) or a free open-source model running locally in Ollama.
- "Download Excel" builds a sheet with photo, name and quantity.
- Data lives in ~/inventory-tool/data (items.json + photos/).
  Excel files are also saved in ~/inventory-tool/exports.
"""
import base64
import glob
import io
import json
import os
import re
import secrets
import shutil
import socket
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid
import webbrowser
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill
from PIL import Image

HOST, PORT = "127.0.0.1", 8765
# Phone mode: listen on the Wi-Fi too. Other devices need the secret key from the printed link.
PHONE = "--phone" in sys.argv[1:] or os.environ.get("SNAPCOUNT_PHONE") == "1"
BASE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(BASE, "data")
PHOTOS = os.path.join(DATA, "photos")
THUMBS = os.path.join(DATA, "thumbs")
EXPORTS = os.path.join(BASE, "exports")
ITEMS = os.path.join(DATA, "items.json")
MODEL = os.environ.get("SNAPCOUNT_MODEL", "haiku")  # haiku = fast; set "sonnet" for harder items
# Which AI names items: "claude" (Claude Code), "ollama" (local open-source model),
# or "auto" = Claude Code if it's installed, otherwise Ollama.
ENGINE = os.environ.get("SNAPCOUNT_ENGINE", "auto").lower()
OLLAMA_MODEL = os.environ.get("SNAPCOUNT_OLLAMA_MODEL", "qwen2.5vl:3b")
OLLAMA_URL = os.environ.get("OLLAMA_HOST", "http://127.0.0.1:11434").rstrip("/")
if not OLLAMA_URL.startswith("http"):
    OLLAMA_URL = "http://" + OLLAMA_URL
for d in (PHOTOS, THUMBS, EXPORTS):
    os.makedirs(d, exist_ok=True)

lock = threading.Lock()


def phone_key():
    """A secret kept in data/, so the phone's saved link keeps working after restarts."""
    p = os.path.join(DATA, "phone_key.txt")
    try:
        with open(p) as f:
            k = f.read().strip()
        if len(k) >= 16:
            return k
    except FileNotFoundError:
        pass
    k = secrets.token_urlsafe(16)
    with open(p, "w") as f:
        f.write(k)
    os.chmod(p, 0o600)
    return k


KEY = phone_key() if PHONE else None


def lan_ip():
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("10.255.255.255", 1))  # picks the Wi-Fi address; nothing is sent
        return s.getsockname()[0]
    except OSError:
        return None
    finally:
        s.close()
ID_RE = re.compile(r"^[a-f0-9]{12}$")

PROMPT = (
    "{intro} It was taken with a laptop webcam while counting stock "
    "for an inventory list. Identify the main item held up or placed in front of the camera. "
    'Reply with only a JSON object like {{"name": "M3 x 10 mm hex socket screw", '
    '"category": "Fasteners", "count_visible": 12}}. '
    "name: short inventory-style name, max 60 characters; include brand, model, size or rating "
    "if you can read it. category: one or two words. "
    "count_visible: how many of the item you can see, as a whole number, or null. "
    'If no item is visible, use "name": "".'
)


def find_claude():
    p = shutil.which("claude")
    if p:
        return p
    hits = glob.glob(os.path.expanduser(
        "~/.vscode/extensions/anthropic.claude-code-*/resources/native-binary/claude"))
    return sorted(hits, key=lambda s: [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", s)])[-1] if hits else None


def load_items():
    try:
        with open(ITEMS) as f:
            return json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        return []


def save_items(items):
    tmp = ITEMS + ".tmp"
    with open(tmp, "w") as f:
        json.dump(items, f, indent=1)
    os.replace(tmp, ITEMS)


def pick_engine():
    if ENGINE in ("claude", "ollama"):
        return ENGINE
    return "claude" if find_claude() else "ollama"


def parse_reply(out, who):
    m = re.search(r"\{.*\}", out or "", re.S)
    if not m:
        return {"error": f"{who} couldn't name it this time. Type the name yourself."}
    try:
        r = json.loads(m.group(0))
    except json.JSONDecodeError:
        return {"error": f"{who} couldn't name it this time. Type the name yourself."}
    n = r.get("count_visible")
    return {
        "name": str(r.get("name") or "")[:120],
        "category": str(r.get("category") or "")[:60],
        "count_visible": int(n) if isinstance(n, (int, float)) and n > 0 else None,
    }


def identify_claude(item_id):
    claude = find_claude()
    if not claude:
        return {"error": "Claude Code isn't installed where this app can find it. Type the name yourself."}
    fname = item_id + ".jpg"
    try:
        out = subprocess.run(
            [claude, "-p", PROMPT.format(intro=f"Read the image {fname}."), "--allowedTools", "Read", "--model", MODEL],
            cwd=PHOTOS, capture_output=True, text=True, timeout=120,
        ).stdout
    except subprocess.TimeoutExpired:
        return {"error": "Claude took too long. Type the name yourself."}
    return parse_reply(out, "Claude")


def identify_ollama(item_id):
    # Shrink the photo first: small local models run much faster on smaller images.
    with Image.open(os.path.join(PHOTOS, item_id + ".jpg")) as im:
        im = im.convert("RGB")
        im.thumbnail((768, 768))
        buf = io.BytesIO()
        im.save(buf, "JPEG", quality=85)
    payload = {
        "model": OLLAMA_MODEL,
        "messages": [{
            "role": "user",
            "content": PROMPT.format(intro="Look at the attached image."),
            "images": [base64.b64encode(buf.getvalue()).decode()],
        }],
        "format": "json",
        "stream": False,
        "keep_alive": "30m",  # keep the model loaded between photos
        "options": {"temperature": 0},
    }
    req = urllib.request.Request(
        OLLAMA_URL + "/api/chat", data=json.dumps(payload).encode(),
        headers={"Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=300) as resp:
            out = json.load(resp).get("message", {}).get("content", "")
    except urllib.error.HTTPError as e:
        detail = e.read().decode(errors="replace")
        if e.code == 404 or "not found" in detail:
            return {"error": f"The model {OLLAMA_MODEL} isn't downloaded. Run: ollama pull {OLLAMA_MODEL}"}
        return {"error": f"Ollama had a problem ({e.code}). Type the name yourself."}
    except (urllib.error.URLError, ConnectionError, OSError) as e:
        if "timed out" in str(e):
            return {"error": "The local model took too long. Type the name yourself."}
        if ENGINE == "auto":
            return {"error": "No AI found to name items. Install Claude Code, or install Ollama "
                             "(see README). Type the name yourself."}
        return {"error": "Ollama isn't running. Start the Ollama app, then try again."}
    return parse_reply(out, "The local model")


def identify(item_id):
    return identify_claude(item_id) if pick_engine() == "claude" else identify_ollama(item_id)


def build_xlsx():
    items = load_items()
    wb = Workbook()
    ws = wb.active
    ws.title = "Inventory"
    heads = ["No.", "Photo", "Item", "Category", "Qty", "Unit", "Notes", "Counted at"]
    widths = [6, 17, 38, 18, 10, 8, 30, 18]
    ws.append(heads)
    for i, w in enumerate(widths):
        ws.column_dimensions[chr(65 + i)].width = w
    for c in ws[1]:
        c.font = Font(bold=True, color="1A1400")
        c.fill = PatternFill("solid", fgColor="F2B705")
        c.alignment = Alignment(vertical="center")
    ws.freeze_panes = "A2"
    for n, it in enumerate(items, start=1):
        r = n + 1
        ws.append([n, "", it["name"], it.get("category", ""), it["qty"], it.get("unit", "pcs"),
                   it.get("notes", ""), datetime.fromtimestamp(it["created"] / 1000)])
        ws.row_dimensions[r].height = 84
        for c in ws[r]:
            c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.cell(r, 8).number_format = "yyyy-mm-dd hh:mm"
        src = os.path.join(PHOTOS, it["id"] + ".jpg")
        thumb = os.path.join(THUMBS, it["id"] + ".png")
        if os.path.exists(src):
            if not os.path.exists(thumb):
                im = Image.open(src).convert("RGB")
                side = min(im.size)
                im = im.crop(((im.width - side) // 2, (im.height - side) // 2,
                              (im.width + side) // 2, (im.height + side) // 2)).resize((208, 208))
                im.save(thumb)
            pic = XLImage(thumb)
            pic.width = pic.height = 104
            ws.add_image(pic, f"B{r}")
    last = len(items) + 1
    ws.append(["", "", "Total", "", f"=SUM(E2:E{last})"])
    for c in ws[last + 1]:
        c.font = Font(bold=True)
    name = f"inventory-{datetime.now():%Y-%m-%d-%H%M}.xlsx"
    path = os.path.join(EXPORTS, name)
    wb.save(path)
    return path, name


class H(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def send(self, code, body=b"", ctype="application/json", extra=None):
        if isinstance(body, (dict, list)):
            body = json.dumps(body).encode()
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        if getattr(self, "set_cookie", None):
            self.send_header("Set-Cookie", self.set_cookie)
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def allowed(self):
        """Requests from this laptop are always fine. Others need the phone key."""
        if self.client_address[0] in ("127.0.0.1", "::1", "::ffff:127.0.0.1"):
            return True
        if not KEY:
            return False
        # The page adds ?key=... to every request. A cookie is the backup, for
        # when the phone opens the bare address later.
        q = urllib.parse.parse_qs(urllib.parse.urlsplit(self.path).query).get("key", [""])[0]
        if q and secrets.compare_digest(q.encode(), KEY.encode()):
            self.set_cookie = f"snapkey={KEY}; Path=/; Max-Age=31536000; HttpOnly; SameSite=Lax"
            return True
        for part in (self.headers.get("Cookie") or "").split(";"):
            k, _, v = part.strip().partition("=")
            if k == "snapkey" and secrets.compare_digest(v.encode(), KEY.encode()):
                return True
        why = "wrong key" if q else "no key in the link"
        print(f"Blocked {self.client_address[0]} ({why}): {urllib.parse.urlsplit(self.path).path}", flush=True)
        return False

    def gate(self):
        self.set_cookie = None
        ok = self.allowed()
        self.path = urllib.parse.urlsplit(self.path).path  # route without ?key=...
        if not ok:
            self.send(403, "No access. On the phone, open the link (or scan the QR code) shown in the "
                      "laptop's terminal.".encode(), "text/plain; charset=utf-8")
            return False
        return True

    def body(self, limit=15_000_000):
        n = int(self.headers.get("Content-Length") or 0)
        if n > limit:
            raise ValueError("too large")
        return self.rfile.read(n)

    def do_GET(self):
        if not self.gate():
            return
        if self.path in ("/", "/index.html"):
            with open(os.path.join(BASE, "index.html"), "rb") as f:
                return self.send(200, f.read(), "text/html; charset=utf-8")
        if self.path == "/api/items":
            return self.send(200, load_items())
        m = re.match(r"^/photos/([a-f0-9]{12})\.jpg$", self.path)
        if m:
            p = os.path.join(PHOTOS, m.group(1) + ".jpg")
            if os.path.exists(p):
                with open(p, "rb") as f:
                    return self.send(200, f.read(), "image/jpeg")
            return self.send(404, {"error": "not found"})
        if self.path == "/api/export":
            with lock:
                path, name = build_xlsx()
            with open(path, "rb") as f:
                data = f.read()
            return self.send(200, data,
                             "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             {"Content-Disposition": f'attachment; filename="{name}"', "X-Saved-As": path})
        self.send(404, {"error": "not found"})

    def do_POST(self):
        if not self.gate():
            return
        try:
            if self.path == "/api/photo":
                data = self.body()
                if not data.startswith(b"\xff\xd8"):
                    return self.send(400, {"error": "not a JPEG"})
                item_id = uuid.uuid4().hex[:12]
                with open(os.path.join(PHOTOS, item_id + ".jpg"), "wb") as f:
                    f.write(data)
                return self.send(200, {"id": item_id})
            m = re.match(r"^/api/identify/([a-f0-9]{12})$", self.path)
            if m:
                return self.send(200, identify(m.group(1)))
            if self.path == "/api/items":
                it = json.loads(self.body(100_000))
                if not ID_RE.match(str(it.get("id", ""))):
                    return self.send(400, {"error": "bad id"})
                clean = {
                    "id": it["id"],
                    "name": str(it.get("name", "")).strip()[:120],
                    "category": str(it.get("category", "")).strip()[:60],
                    "qty": float(it.get("qty", 0)),
                    "unit": str(it.get("unit", "pcs"))[:10],
                    "notes": str(it.get("notes", "")).strip()[:200],
                    "created": int(it.get("created") or time.time() * 1000),
                }
                if clean["qty"].is_integer():
                    clean["qty"] = int(clean["qty"])
                if not clean["name"] or clean["qty"] <= 0:
                    return self.send(400, {"error": "name and quantity are required"})
                with lock:
                    items = [x for x in load_items() if x["id"] != clean["id"]]
                    items.append(clean)
                    items.sort(key=lambda x: x["created"])
                    save_items(items)
                return self.send(200, clean)
            if self.path == "/api/clear":
                with lock:
                    save_items([])
                return self.send(200, {"ok": True})
        except (ValueError, json.JSONDecodeError) as e:
            return self.send(400, {"error": str(e)})
        self.send(404, {"error": "not found"})

    def do_DELETE(self):
        if not self.gate():
            return
        m = re.match(r"^/api/items/([a-f0-9]{12})$", self.path)
        if not m:
            return self.send(404, {"error": "not found"})
        with lock:
            save_items([x for x in load_items() if x["id"] != m.group(1)])
        self.send(200, {"ok": True})


if __name__ == "__main__":
    srv = ThreadingHTTPServer(("0.0.0.0" if PHONE else HOST, PORT), H)
    url = f"http://{HOST}:{PORT}"
    print(f"Snap Count running at {url}  (Ctrl+C to stop)")
    if PHONE:
        ip = lan_ip()
        if not ip:
            print("\nPhone mode: couldn't find this laptop's Wi-Fi address. Is it connected to Wi-Fi?")
        else:
            phone_url = f"http://{ip}:{PORT}/?key={KEY}"
            print(f"\nOn your phone (same Wi-Fi), open:\n  {phone_url}")
            try:
                import qrcode
                qr = qrcode.QRCode(border=1)
                qr.add_data(phone_url)
                print("Or scan this with the phone's camera:")
                qr.print_ascii(invert=True)
            except ImportError:
                print("(For a QR code here, install it: sudo apt install python3-qrcode  or  pip install qrcode)")
        print()
    print(f"Data: {DATA}\nExcel files: {EXPORTS}")
    if pick_engine() == "claude":
        print(f"Naming items with: Claude Code ({MODEL})")
    else:
        print(f"Naming items with: Ollama ({OLLAMA_MODEL}) at {OLLAMA_URL}")
    if not os.environ.get("SNAPCOUNT_NO_BROWSER"):
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")
