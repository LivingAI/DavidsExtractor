"""
David's Label Extractor 3.0
===============
reads JPEG photos of device labels (ONT / router / modem stickers) and extracts:
    model number, FSAN, SN, MAC address
each photo's values are appended to a notes file on the Windows 11 Desktop
(Device_Labels.txt), which opens in Notepad when processing finishes.
One-time setup
--------------
    pip install rapidocr-onnxruntime pillow
(if pip cannot install that on your Python version, use:
    pip install rapidocr onnxruntime pillow )
Usage
-----
    python label_extractor.py                      -> opens a file-picker window
    python label_extractor.py a.jpg b.jpg          -> processes those files
    python label_extractor.py C:\\Photos            -> processes every JPEG in a
    ..useful to also install -> pip install pillow-heif for photos taken on IPHONES
folder
"""
from __future__ import annotations
import ctypes
import datetime
import glob
import os
import queue
import re
import sys
import threading
from ctypes import wintypes
# ------------------------------------------------------------------ settings
NOTE_FILENAME = "Device_Labels.txt"   # created on the Desktop
OPEN_NOTE_WHEN_DONE = True            # open the note in Notepad afterwards
CLEAR_NOTE_ON_NEW_BATCH = True
IMAGE_EXTS = (".jpg", ".jpeg", ".heic", ".heif", ".png", ".webp")
MAX_SIDE = 2000    # the OCR engine never uses more than this, so decode no larger
FAST_SIDE = 1600   # first pass runs at this size; anything missing is re-read at
MAX_SIDE
                   # (set to 0 to always read at full size)
# ---------------------------------------------------------------------------
# A windowed (no-console) exe has no stdout/stderr; give libraries somewhere to
#write.
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w")
# ------------------------------------------------------------ desktop folder
def get_desktop_path() -> str:
    """i'll get back to this want can be improved upon**return the real Desktop folder (works with OneDrive-redirected desktops)."""
    if sys.platform == "win32":
        try:
            class GUID(ctypes.Structure):
                _fields_ = [("Data1", wintypes.DWORD), ("Data2", wintypes.WORD),
                            ("Data3", wintypes.WORD), ("Data4", ctypes.c_ubyte * 8)]
            # FOLDERID_Desktop = {B4BFCC3A-DB2C-424C-B029-7FE99A87C641}
            folder_id = GUID(0xB4BFCC3A, 0xDB2C, 0x424C,
                             (ctypes.c_ubyte * 8)(0xB0, 0x29, 0x7F, 0xE9,
                                                  0x9A, 0x87, 0xC6, 0x41))
            shell32 = ctypes.WinDLL("shell32")
            ole32 = ctypes.WinDLL("ole32")
            shell32.SHGetKnownFolderPath.argtypes = [
                ctypes.POINTER(GUID), wintypes.DWORD, wintypes.HANDLE,
                ctypes.POINTER(ctypes.c_void_p)]
            shell32.SHGetKnownFolderPath.restype = ctypes.c_long
            ole32.CoTaskMemFree.argtypes = [ctypes.c_void_p]
            ole32.CoTaskMemFree.restype = None
            ptr = ctypes.c_void_p()
            hr = shell32.SHGetKnownFolderPath(ctypes.byref(folder_id), 0, None,
                                              ctypes.byref(ptr))
            if hr == 0 and ptr.value:
                try:
                    path = ctypes.wstring_at(ptr.value)
                finally:
                    ole32.CoTaskMemFree(ptr.value)
                if os.path.isdir(path):
                    return path
        except Exception:
            pass
    return os.path.join(os.path.expanduser("~"), "Desktop")
# ----------------------------------------------------------------------- OCR
_engine = None
_engine_kind = None
_engine_lock = threading.Lock()
def _get_engine():
    """load the damn OCR engine once (old or new RapidOCR package)."""
    global _engine, _engine_kind
    with _engine_lock:
        if _engine is None:
            try:
                from rapidocr_onnxruntime import RapidOCR
                kind = "old"
            except ImportError:
                try:
                    from rapidocr import RapidOCR
                    kind = "new"
                except ImportError:
                    raise RuntimeError(
                        "OCR engine not installed. Run:  "
                        "pip install rapidocr-onnxruntime pillow")
            if kind == "old":
                _engine = RapidOCR(
                    use_cls=False,
                    intra_op_num_threads=2,
                    inter_op_num_threads=1,
                )
            else:
                _engine = RapidOCR(
                    params={
                        "Global.use_cls": False,
                        "EngineConfig.onnxruntime.intra_op_num_threads": 2,
                        "EngineConfig.onnxruntime.inter_op_num_threads": 1,
                    }
                )
            _engine_kind = kind
        return _engine, _engine_kind

def _warm_up():
    """trying to speed up->load the OCR model in the background?? so the first photo doesn't wait for
it."""
    try:
        _get_engine()
    except Exception:
        pass  # the same error is reported properly when a photo is processed
def _ocr_items(bgr_array):
    """run OCR; return a list of (box, text) regardless of package version."""
    engine, kind = _get_engine()
    items = []
    if kind == "old":
        result, _ = engine(bgr_array)
        for entry in (result or []):
            items.append((entry[0], entry[1]))
    else:
        out = engine(bgr_array)
        boxes = getattr(out, "boxes", None)
        txts = getattr(out, "txts", None)
        if boxes is not None and txts is not None:
            items.extend(zip(boxes, txts))
    return items
def _rows_from_items(items) -> list[str]:
    """group OCR boxes into text rows in reading order (top-to-bottom, left-to-
right)."""
    boxes = []
    for box, text in items:
        text = str(text).strip()
        if not text:
            continue
        ys = [float(p[1]) for p in box]
        xs = [float(p[0]) for p in box]
        boxes.append({"text": text, "x": min(xs),
                      "yc": (min(ys) + max(ys)) / 2.0, "h": max(ys) - min(ys)})
    boxes.sort(key=lambda b: b["yc"])
    rows: list[dict] = []
    for b in boxes:
        if rows and abs(b["yc"] - rows[-1]["yc"]) <= 0.6 * max(b["h"], rows[-1]
["h"]):
            row = rows[-1]
            row["items"].append(b)
            n = len(row["items"])
            row["yc"] = (row["yc"] * (n - 1) + b["yc"]) / n
            row["h"] = max(row["h"], b["h"])
        else:
            rows.append({"items": [b], "yc": b["yc"], "h": b["h"]})
    return [" ".join(i["text"] for i in sorted(r["items"], key=lambda i: i["x"]))
            for r in rows]
def _image_lines(pil_image) -> list[str]:
    import numpy as np
    rgb = np.asarray(pil_image.convert("RGB"))
    bgr = np.ascontiguousarray(rgb[:, :, ::-1])
    return _rows_from_items(_ocr_items(bgr))
# ------------------------------------------------------------------- parsing
# Letters that OCR commonly confuses with hex digits inside a MAC address.
_HEX_FIX = {}
for _bad, _good in (("O", "0"), ("Q", "0"), ("I", "1"), ("L", "1"),
                    ("S", "5"), ("Z", "2"), ("G", "6")):
    _HEX_FIX[ord(_bad)] = _good
    _HEX_FIX[ord(_bad.lower())] = _good
SEP = r"\s*[:.#\-=]?\s*"
LABEL_WORDS = {"model", "fsan", "sn", "mac", "serial", "pon", "gpon", "no",
               "number", "name", "address", "addr", "id", "type", "pn", "part"}
def _normalize_mac(raw: str):
    """Return AA:BB:CC:DD:EE:FF, or None if it can't be a valid 12-digit MAC."""
    s = re.sub(r"[^0-9A-Za-z]", "", raw).translate(_HEX_FIX).upper()
    if re.fullmatch(r"[0-9A-F]{12}", s):
        return ":".join(s[i:i + 2] for i in range(0, 12, 2))
    return None
def _first(pattern: str, text: str, accept=None):
    """the first regex match whose captured value is not a stray label word."""
    for m in re.finditer(pattern, text, re.I):
        value = m.group(1).strip(" :.-#=_/")
        if not value or value.lower() in LABEL_WORDS:
            continue
        if accept is not None and not accept(value):
            continue
        return value
    return None
def parse_fields(lines: list[str]) -> dict:
    text = "\n".join(lines)
    model = _first(
        r"\bmodel(?:\s*(?:no\.?|number|num\.?|name))?" + SEP
        + r"([A-Za-z0-9][A-Za-z0-9\-_/]{2,})", text)
    fsan = _first(
        r"(?<![A-Za-z])f[ \-]?san(?![A-Za-z])" + SEP + r"([A-Za-z0-9]{8,16})", text)
    sn = _first(
        r"(?<![A-Za-z])(?:s/n|sn|serial(?:\s*(?:no\.?|number|num\.?))?)(?![A-Za-z])"
        + SEP + r"([A-Za-z0-9]{8,24})", text)
    mac_raw = _first(
        r"(?<![A-Za-z])mac(?:[ \t]*(?:address|addr\.?|id))?(?![A-Za-z])" + SEP
        + r"((?:[0-9A-Za-z]{2}[:\-.]?){5}[0-9A-Za-z]{2})",
        text, accept=lambda v: _normalize_mac(v) is not None)
    if mac_raw is None:  # fall back to any separated MAC-looking string
        mac_raw = _first(r"\b((?:[0-9A-Fa-f]{2}[:\-]){5}[0-9A-Fa-f]{2})\b", text,
                         accept=lambda v: _normalize_mac(v) is not None)
    mac = _normalize_mac(mac_raw) if mac_raw else None
    return {"Model": model, "FSAN": fsan, "SN": sn, "MAC": mac}
def _count(fields: dict) -> int:
    return sum(1 for v in fields.values() if v)

def extract_from_image(path: str) -> dict:
    """OCR one photo as quickly as possible without losing accuracy.
    1. fast pass at FAST_SIDE. If all four fields are found, done.
    2. ...otherwise re-read at full working size (MAX_SIDE).
    3. ..only if the upright read found fewer than 2 fields (photo is probably
       sideways), try 90° and 270° rotations.
    """
    from PIL import Image, ImageOps
    try:
        from pillow_heif import register_heif_opener
        register_heif_opener()
    except ImportError:
        if path.lower().endswith((".heic", ".heif")):
            raise RuntimeError(
                "HEIC support not installed. Run:  pip install pillow-heif")

    img = Image.open(path)
    scale = MAX_SIDE / max(img.size)
    if scale < 1:
        try:  # JPEG can be decoded at reduced size, which is much faster
            img.draft("RGB", (int(img.width * scale), int(img.height * scale)))
        except Exception:
            pass
    img = ImageOps.exif_transpose(img).convert("RGB")  # honour phone orientation
    img.thumbnail((MAX_SIDE, MAX_SIDE))
    small = img
    if FAST_SIDE and max(img.size) > FAST_SIDE:
        small = img.copy()
        small.thumbnail((FAST_SIDE, FAST_SIDE))
    best = parse_fields(_image_lines(small))
    if _count(best) == 4:
        return best
    if small is not img:
        full = parse_fields(_image_lines(img))
        if _count(full) > _count(best):
            best = full
        if _count(best) == 4:
            return best
    if _count(best) < 2:
        for angle in (90, 270):
            rot_small = small.rotate(angle, expand=True)
            fields = parse_fields(_image_lines(rot_small))
            if _count(fields) > _count(best):
                best = fields
                if _count(best) < 4 and small is not img:
                    full_rot = parse_fields(_image_lines(img.rotate(angle, expand=True)))
                    if _count(full_rot) > _count(best):
                        best = full_rot
            if _count(best) == 4:
                break
    return best


#def extract_from_image(path: str) -> dict: I reworked this function up above to accept .heic formats

#    from PIL import Image, ImageOps
#    img = Image.open(path)
#    scale = MAX_SIDE / max(img.size)
#    if scale < 1:
#        try:  # JPEG can be decoded at reduced size, which is much faster
#            img.draft("RGB", (int(img.width * scale), int(img.height * scale)))
#        except Exception:
#            pass
#    img = ImageOps.exif_transpose(img).convert("RGB")  # honour phone orientation
#    img.thumbnail((MAX_SIDE, MAX_SIDE))
#    small = img
#    if FAST_SIDE and max(img.size) > FAST_SIDE:
#        small = img.copy()
#        small.thumbnail((FAST_SIDE, FAST_SIDE))
#    best = parse_fields(_image_lines(small))
#    if _count(best) == 4:
#        return best
#    if small is not img:
#        full = parse_fields(_image_lines(img))
#        if _count(full) > _count(best):
#            best = full
#        if _count(best) == 4:
#            return best
#    if _count(best) < 2:
#        for angle in (90, 270):
#            fields = parse_fields(_image_lines(img.rotate(angle, expand=True)))
#            if _count(fields) > _count(best):
#                best = fields
#            if _count(best) == 4:
#                break
#    return best
# -------------------------------------------------------------------- output

def append_to_note(image_name: str, fields: dict) -> str:
    desktop = get_desktop_path()
    os.makedirs(desktop, exist_ok=True)
    note_path = os.path.join(desktop, NOTE_FILENAME)
    stamp = datetime.datetime.now().astimezone().strftime("%Y-%m-%d %I:%M:%S %p")
    block = (
        f"[{stamp}]  {image_name}\n"
        f"  Model : {fields['Model'] or 'NOT FOUND'}\n"
        f"  FSAN  : {fields['FSAN'] or 'NOT FOUND'}\n"
        f"  SN    : {fields['SN'] or 'NOT FOUND'}\n"
        f"  MAC   : {fields['MAC'] or 'NOT FOUND'}\n"
        f"{'-' * 44}\n"
    )
    with open(note_path, "a", encoding="utf-8") as f:
        f.write(block)
    return note_path
def collect_images(args: list[str]) -> list[str]:
    """want to expand wildcards and folders into a de-duplicated list of image paths."""
    files: list[str] = []
    for arg in args:
        for match in (glob.glob(arg) or [arg]):
            if os.path.isdir(match):
                for name in sorted(os.listdir(match)):
                    if name.lower().endswith(IMAGE_EXTS):
                        files.append(os.path.join(match, name))
            else:
                files.append(match)
    seen, unique = set(), []
    for f in files:
        key = os.path.normcase(os.path.abspath(f))
        if key not in seen:
            seen.add(key)
            unique.append(f)
    return unique
def process_images(paths: list[str], log=print):
    note_path = None
    if CLEAR_NOTE_ON_NEW_BATCH and paths:
        desktop = get_desktop_path()
        os.makedirs(desktop, exist_ok=True)
        with open(os.path.join(desktop, NOTE_FILENAME), "w", encoding="utf-8"):
            pass  # clears the file before writing the new batch

    for p in paths:
        name = os.path.basename(p)
        if not os.path.isfile(p):
            log(f"{name}: file not found, skipped")
            continue
        log(f"Reading {name} ...")
        try:
            fields = extract_from_image(p)
            note_path = append_to_note(name, fields)
            for key, value in fields.items():
                log(f"   {key:8}: {value or 'NOT FOUND'}")
            if not all(fields.values()):
                log("   (I rarely miss, but please  *if photo is blurry* - double check in Basecamp to make sure!)")
        except Exception as e:  # keep going with the remaining photos
            log(f"   ERROR: {e}")
    if note_path:
        log(f"\nSaved to {note_path}")
        if OPEN_NOTE_WHEN_DONE and sys.platform == "win32":
            try:
                os.startfile(note_path)
            except Exception as e:
                log(f"(could not open the note automatically: {e})")
    return note_path
# ----------------------------------------------------------------------- GUI
# ----------------------------------------------------------------------- GUI
def run_gui():
    import tkinter as tk
    from tkinter import filedialog, scrolledtext
    from PIL import Image, ImageTk

    if sys.platform  == "win32":
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("DavidsLabelExtractor9000.exe")
        except Exception:
            pass
        
    root = tk.Tk()
    root.title("David's Label Extractor 3.0")
    root.geometry("980x640")
    
    base_dir = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    icon_path = os.path.join(base_dir, "app.ico")
    if os.path.isfile(icon_path):
        try:
            root.iconbitmap(icon_path)
        except Exception:
            pass
        try:
            src = Image.open(icon_path).convert("RGBA")
            ico_32 = ImageTk.PhotoImage(src.resize((32, 32), Image.LANCZOS))
            ico_16 = ImageTk.PhotoImage(src.resize((16, 16), Image.LANCZOS))
            #_ico_img = ImageTk.PhotoImage(Image.open(icon_path))
            root.iconphoto(True, ico_32, ico_16)
            root._ico_img = _ico_img  # keep a reference so Python doesn't garbage-collect it
        except Exception:
            pass
        
    box = scrolledtext.ScrolledText(root, state="disabled", font=("Consolas", 10))
    box.pack(fill="both", expand=True, padx=8, pady=(8, 0))
    messages: queue.Queue = queue.Queue()
    done = object()
    def log(msg: str):
        box.configure(state="normal")
        box.insert("end", msg + "\n")
        box.see("end")
        box.configure(state="disabled")

    def clear_log():
        box.configure(state="normal")
        box.delete("1.0", "end")
        box.configure(state="disabled")



        
    def poll():
        try:
            while True:
                msg = messages.get_nowait()
                if msg is done:
                    button.configure(state="normal")
                    root.iconify()  # minimizes the GUI window to the taskbar
                else:
                    log(msg)
        except queue.Empty:
            pass
        root.after(100, poll)
    def worker(files):
        try:
            process_images(files, messages.put)
        except Exception as e:
            messages.put(f"ERROR: {e}")
        finally:
            messages.put(done)
    def pick():
        patterns = tuple(f"*{ext}" for ext in IMAGE_EXTS)
        files = filedialog.askopenfilenames(
            title="Select label photos",
            filetypes=[
                ("Supported images", patterns),
                ("JPEG images", ("*.jpg", "*.jpeg")),
                ("Apple HEIC images", ("*.heic", "*.heif")),
                ("PNG images", "*.png"),
                ("WebP images", "*.webp"),
                ("All files", "*.*"),
            ])
        if files:
            clear_log()  # clears previous results before starting the new batch
            button.configure(state="disabled")
            log(f"Processing {len(files)} image(s). I am BEATING the CPU to death right now... "
                "..please ignore the screams...")
            threading.Thread(target=worker, args=(list(files),), daemon=True).start()
    button = tk.Button(root, text="Select label images...", command=pick, height=2)
    button.pack(fill="x", padx=8, pady=8)
    log("Pick one or more JPEG, HEIC, PNG, or WebP photos of device labels.")
    threading.Thread(target=_warm_up, daemon=True).start()
    poll()
    root.mainloop()

# ---------------------------------------------------------------------- main
if __name__ == "__main__":
    cli_args = sys.argv[1:]
    if cli_args:
        images = collect_images(cli_args)
        if not images:
            print("No images found.")
            sys.exit(1)
        process_images(images)
    else:
        run_gui()

        ##I'll  be  maintaining  this so any questions or recommendations feel free to ask!
