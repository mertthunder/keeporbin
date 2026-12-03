"""Dosya Temizleyici - yerel sunucu (sadece standart kütüphane).
Çalıştır:  python server.py
"""
import ctypes
import json
import mimetypes
import os
import subprocess
import sys
import tarfile
import threading
import webbrowser
import zipfile
from ctypes import wintypes
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

PORT = 8765
HERE = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
PICKER = {"fn": None}  # pencere uygulaması klasör seçiciyi buraya bağlar
ROOT = {"path": None}  # seçili klasör; sadece bunun içindeki dosyalara erişilir

IMAGE = {".jpg", ".jpeg", ".png", ".gif", ".webp", ".bmp", ".svg", ".ico", ".avif"}
VIDEO = {".mp4", ".webm", ".mkv", ".mov", ".avi", ".m4v", ".ogv"}
AUDIO = {".mp3", ".wav", ".ogg", ".flac", ".m4a", ".aac"}
ARCHIVE = {".zip", ".rar", ".7z", ".tar", ".gz", ".tgz", ".bz2", ".xz", ".cbz", ".cbr"}
OFFICE = {".docx", ".docm", ".xlsx", ".xlsm", ".pptx", ".odt", ".ods", ".odp"}
TEXT = {".txt", ".md", ".log", ".json", ".csv", ".xml", ".ini", ".py", ".js", ".html",
        ".css", ".yml", ".yaml", ".bat", ".ps1", ".cfg", ".sql"}


def kind_of(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in IMAGE: return "image"
    if ext in VIDEO: return "video"
    if ext in AUDIO: return "audio"
    if ext in ARCHIVE: return "archive"
    if ext in OFFICE: return "office"
    if ext == ".pdf": return "pdf"
    if ext in TEXT: return "text"
    return "other"


# ---------- Office / genel önizleme ----------
def _local(tag):
    return tag.rsplit("}", 1)[-1]


def _text(el):
    out = []
    for n in el.iter():
        t = _local(n.tag)
        if t in ("t", "span") and n.text and t == "t":
            out.append(n.text)
        elif t == "tab":
            out.append("\t")
        elif t in ("br", "line-break"):
            out.append("\n")
    return "".join(out)


def _col(ref):
    n = 0
    for ch in ref:
        if not ch.isalpha(): break
        n = n * 26 + ord(ch.upper()) - 64
    return n - 1


def preview_office(path):
    import xml.etree.ElementTree as ET
    ext = os.path.splitext(path)[1].lower()
    blocks = []
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        rd = lambda n: ET.fromstring(z.read(n))
        if ext in (".docx", ".docm"):
            body = rd("word/document.xml").find(".//{*}body")
            for ch in body:
                tg = _local(ch.tag)
                if tg == "p":
                    txt = _text(ch)
                    st = ch.find("./{*}pPr/{*}pStyle")
                    sv = (st.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val") or "") if st is not None else ""
                    if txt.strip():
                        blocks.append({"t": "h" if sv.lower().startswith(("heading", "title")) else "p", "x": txt})
                elif tg == "tbl":
                    rows = [[_text(c) for c in r.findall("./{*}tc")] for r in ch.findall("./{*}tr")]
                    blocks.append({"t": "table", "rows": rows[:200]})
        elif ext in (".xlsx", ".xlsm"):
            shared = []
            if "xl/sharedStrings.xml" in names:
                shared = [_text(si) for si in rd("xl/sharedStrings.xml").findall("{*}si")]
            sheets = [e.get("name") for e in rd("xl/workbook.xml").iter() if _local(e.tag) == "sheet"]
            files = sorted([n for n in names if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")],
                           key=lambda s: int("".join(c for c in s if c.isdigit()) or 0))
            for i, f in enumerate(files[:8]):
                rows = []
                for r in rd(f).iter("{*}row"):
                    if len(rows) >= 200: break
                    row = []
                    for c in r.findall("{*}c"):
                        idx = _col(c.get("r", "A"))
                        if idx > 40: continue
                        v = c.find("{*}v")
                        t = c.get("t")
                        if t == "s" and v is not None: val = shared[int(v.text)] if int(v.text) < len(shared) else ""
                        elif t == "inlineStr": val = _text(c)
                        else: val = v.text if v is not None else ""
                        row += [""] * (idx - len(row)) + [val or ""]
                    rows.append(row)
                blocks.append({"t": "h", "x": sheets[i] if i < len(sheets) else f"Sayfa {i+1}"})
                blocks.append({"t": "table", "rows": rows})
        elif ext == ".pptx":
            slides = sorted([n for n in names if n.startswith("ppt/slides/slide") and n.endswith(".xml")],
                            key=lambda s: int("".join(c for c in s if c.isdigit()) or 0))
            for i, f in enumerate(slides):
                blocks.append({"t": "h", "x": f"Slayt {i+1}"})
                for p in rd(f).iter("{*}p"):
                    txt = _text(p)
                    if txt.strip(): blocks.append({"t": "p", "x": txt})
        else:  # odt / ods / odp
            def ot(e):
                return "".join(e.itertext())
            root = rd("content.xml")
            if ext == ".ods":
                for tb in root.iter("{*}table"):
                    rows = []
                    for r in tb.iter("{*}table-row"):
                        if len(rows) >= 200: break
                        rows.append([ot(c) for c in r if _local(c.tag) == "table-cell"][:40])
                    blocks.append({"t": "h", "x": tb.get("{urn:oasis:names:tc:opendocument:xmlns:table:1.0}name") or "Sayfa"})
                    blocks.append({"t": "table", "rows": rows})
            else:
                for e in root.iter():
                    tg = _local(e.tag)
                    if tg in ("h", "p") and ot(e).strip():
                        blocks.append({"t": "h" if tg == "h" else "p", "x": ot(e)})
    return {"blocks": blocks[:1500]}


def preview_generic(path):
    with open(path, "rb") as f:
        data = f.read(20000)
    if b"\0" not in data[:4096]:
        for enc in ("utf-8", "utf-16", "cp1254"):
            try:
                return {"text": data.decode(enc)}
            except UnicodeDecodeError:
                continue
    lines = []
    for off in range(0, min(len(data), 2048), 16):
        ch = data[off:off + 16]
        lines.append(f"{off:08x}  {' '.join(f'{b:02x}' for b in ch):<47}  "
                     f"{''.join(chr(b) if 32 <= b < 127 else '.' for b in ch)}")
    return {"text": "[İkili dosya – hex görünümü]\n\n" + "\n".join(lines)}


# ---------- Çöp kutusuna gönderme (Windows) ----------
class SHFILEOPSTRUCTW(ctypes.Structure):
    _fields_ = [("hwnd", wintypes.HWND), ("wFunc", wintypes.UINT),
                ("pFrom", wintypes.LPCWSTR), ("pTo", wintypes.LPCWSTR),
                ("fFlags", ctypes.c_ushort), ("fAnyOperationsAborted", wintypes.BOOL),
                ("hNameMappings", ctypes.c_void_p), ("lpszProgressTitle", wintypes.LPCWSTR)]


def to_trash(path):
    path = os.path.abspath(path)
    try:
        from send2trash import send2trash  # varsa onu kullan
        send2trash(path)
        return
    except ImportError:
        pass
    if os.name == "nt":
        op = SHFILEOPSTRUCTW()
        op.wFunc = 3  # FO_DELETE
        op.pFrom = path + "\0\0"
        op.fFlags = 0x0040 | 0x0010 | 0x0004 | 0x0400  # UNDO | NOCONFIRM | SILENT | NOERRORUI
        res = ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op))
        if res != 0 or op.fAnyOperationsAborted:
            raise OSError(f"Çöp kutusuna taşınamadı (kod {res})")
    else:
        trash = os.path.expanduser("~/.local/share/Trash/files")
        os.makedirs(trash, exist_ok=True)
        os.replace(path, os.path.join(trash, os.path.basename(path)))


# ---------- Arşiv içeriği ----------
def list_archive(path):
    ext = os.path.splitext(path)[1].lower()
    items = []
    try:
        if ext in (".zip", ".cbz") and zipfile.is_zipfile(path):
            with zipfile.ZipFile(path) as z:
                items = [{"name": i.filename, "size": i.file_size} for i in z.infolist()]
        elif ext in (".tar", ".gz", ".tgz", ".bz2", ".xz") and tarfile.is_tarfile(path):
            with tarfile.open(path) as t:
                items = [{"name": m.name, "size": m.size} for m in t.getmembers()]
        else:
            raise ValueError("fallback")
    except Exception:
        # rar / 7z: Windows'taki tar.exe (bsdtar) bunları okuyabilir
        try:
            out = subprocess.run(["tar", "-tvf", path], capture_output=True, timeout=30,
                                 creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            if out.returncode != 0:
                raise RuntimeError(out.stderr.decode("utf-8", "replace")[:200])
            for line in out.stdout.decode("utf-8", "replace").splitlines():
                parts = line.split(None, 8)
                if len(parts) >= 9:
                    items.append({"name": parts[8], "size": int(parts[4]) if parts[4].isdigit() else 0})
                else:
                    items.append({"name": line.strip(), "size": 0})
        except Exception as e:
            return {"error": f"Arşiv içeriği okunamadı: {e}"}
    return {"items": items[:2000], "total": len(items)}


# ---------- Tarama ----------
def _entry(path):
    try:
        st = os.stat(path)
    except OSError:
        return None
    isdir = os.path.isdir(path)
    return {"path": path, "name": os.path.basename(path), "size": 0 if isdir else st.st_size,
            "mtime": st.st_mtime, "kind": "folder" if isdir else kind_of(path)}


def scan(root, recursive=False):
    """Klasörün doğrudan içindekiler: klasörler tek öğe olarak gelir."""
    out = [e for e in (_entry(os.path.join(root, n)) for n in os.listdir(root)) if e]
    out.sort(key=lambda x: (x["kind"] != "folder", x["name"].lower()))
    return out


def tree(path):
    items = scan(path)
    count = size = 0
    for d, _, names in os.walk(path):
        for n in names:
            try:
                size += os.path.getsize(os.path.join(d, n))
                count += 1
            except OSError:
                pass
        if count > 200000: break
    return {"items": items, "count": count, "size": size}


def pick_folder():
    if PICKER["fn"]:
        return PICKER["fn"]()
    code = ("import tkinter as t;from tkinter import filedialog as f;r=t.Tk();r.withdraw();"
            "r.attributes('-topmost',True);print(f.askdirectory(title='Temizlenecek klasörü seç'))")
    out = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True,
                         encoding="utf-8")
    return os.path.normpath(out.stdout.strip()) if out.stdout.strip() else ""


def safe(path):
    if not ROOT["path"] or not path:
        return False
    root = os.path.normcase(os.path.abspath(ROOT["path"]))
    p = os.path.normcase(os.path.abspath(path))
    return p.startswith(root + os.sep) and os.path.isfile(p)


def safe_any(path):
    if not ROOT["path"] or not path:
        return False
    root = os.path.normcase(os.path.abspath(ROOT["path"]))
    p = os.path.normcase(os.path.abspath(path))
    return p.startswith(root + os.sep) and os.path.exists(p)


class H(BaseHTTPRequestHandler):
    def log_message(self, *a): pass

    def send_json(self, obj, code=200):
        data = json.dumps(obj).encode()
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def body(self):
        n = int(self.headers.get("Content-Length", 0))
        return json.loads(self.rfile.read(n) or b"{}")

    def do_GET(self):
        u = urlparse(self.path)
        q = parse_qs(u.query)
        p = q.get("path", [""])[0]
        if u.path == "/":
            data = open(os.path.join(HERE, "index.html"), "rb").read()
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
        elif u.path == "/file" and safe(p):
            self.serve_file(p)
        elif u.path == "/api/tree" and safe_any(p) and os.path.isdir(p):
            self.send_json(tree(p))
        elif u.path == "/api/archive" and safe(p):
            self.send_json(list_archive(p))
        elif u.path == "/api/office" and safe(p):
            try:
                self.send_json(preview_office(p))
            except Exception as e:
                self.send_json({"error": f"Belge okunamadı: {e}"})
        elif u.path == "/api/text" and safe(p):
            self.send_json(preview_generic(p))
        else:
            self.send_json({"error": "bulunamadı"}, 404)

    def do_POST(self):
        u = urlparse(self.path)
        try:
            b = self.body()
            if u.path == "/api/pick":
                self.send_json({"path": pick_folder()})
            elif u.path == "/api/scan":
                r = b.get("path", "")
                if not os.path.isdir(r):
                    return self.send_json({"error": "Klasör bulunamadı"}, 400)
                ROOT["path"] = os.path.abspath(r)
                self.send_json({"root": ROOT["path"], "files": scan(ROOT["path"], b.get("recursive", False))})
            elif u.path == "/api/delete":
                if not safe_any(b.get("path")):
                    return self.send_json({"error": "Geçersiz yol"}, 400)
                import time
                for attempt in range(6):
                    try:
                        to_trash(b["path"])
                        break
                    except OSError:
                        if attempt == 5: raise
                        time.sleep(0.4)
                self.send_json({"ok": True})
            else:
                self.send_json({"error": "bulunamadı"}, 404)
        except Exception as e:
            self.send_json({"error": str(e)}, 500)

    def serve_file(self, p):
        size = os.path.getsize(p)
        ctype = mimetypes.guess_type(p)[0] or "application/octet-stream"
        start, end = 0, size - 1
        rng = self.headers.get("Range")
        code = 200
        if rng and rng.startswith("bytes="):
            s, _, e = rng[6:].partition("-")
            start = int(s) if s else 0
            end = int(e) if e else size - 1
            end = min(end, size - 1)
            code = 206
        try:
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Accept-Ranges", "bytes")
            self.send_header("Content-Length", str(end - start + 1))
            if code == 206:
                self.send_header("Content-Range", f"bytes {start}-{end}/{size}")
            self.end_headers()
            with open(p, "rb") as f:
                f.seek(start)
                left = end - start + 1
                while left > 0:
                    chunk = f.read(min(1 << 20, left))
                    if not chunk: break
                    self.wfile.write(chunk)
                    left -= len(chunk)
        except (ConnectionAbortedError, BrokenPipeError, ConnectionResetError):
            pass


if __name__ == "__main__":
    srv = ThreadingHTTPServer(("127.0.0.1", PORT), H)
    url = f"http://127.0.0.1:{PORT}"
    print("Dosya Temizleyici çalışıyor:", url, "(kapatmak için Ctrl+C)")
    threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
