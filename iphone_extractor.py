"""
iPhone Extractor - copy photos and videos from an iPhone to an external drive (Windows).
Copiaza pozele si filmarile de pe iPhone pe hard extern (Windows).

- reads the iPhone as a portable device (MTP), one file at a time
- resumes automatically after disconnects / errors
- keeps a journal: a second run skips what was already copied
- optionally converts HEIC -> JPEG (keeps date and EXIF)
- interface in Romanian and English
"""

import json
import os
import queue
import re
import threading
import time
import traceback
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pythoncom
import win32com.client

try:
    from PIL import Image
    import pillow_heif

    pillow_heif.register_heif_opener()
    HAVE_HEIF = True
except Exception:  # pragma: no cover
    HAVE_HEIF = False

RETRIES = 3
MAX_CONSECUTIVE_FAILS = 8
JOURNAL_NAME = "_iphone_extractor_jurnal.json"
LOG_NAME = "_iphone_extractor_log.txt"
CONFIG_PATH = Path.home() / ".iphone_extractor.json"


# ----------------------------------------------------------------------------
# Languages / Limbi
# ----------------------------------------------------------------------------
LANGUAGES = {"ro": "Română", "en": "English"}

STRINGS = {
    "ro": {
        "lang_label": "Limba / Language:",
        "phone": "Telefon:",
        "find_phone": "Cauta telefonul",
        "save_to": "Salveaza in:",
        "choose_folder": "Alege folder...",
        "convert": "Converteste pozele HEIC in JPEG",
        "keep": "Pastreaza si originalele HEIC (recomandat)",
        "start": "Start",
        "stop": "Opreste",
        "hint": "Conecteaza iPhone-ul, deblocheaza-l si apasa 'Trust'.",
        "no_heif": "pillow-heif nu e instalat: conversia HEIC->JPEG nu e disponibila.",
        "search_error": "Eroare la cautare: {e}",
        "found": "Gasit: {devs}",
        "none_found": "Nu am gasit niciun telefon. Deblocheaza-l, apasa 'Trust', apoi 'Cauta telefonul'.",
        "pick_dest_title": "Alege folderul de pe hardul extern",
        "warn_phone_title": "Telefon",
        "warn_phone": "Alege un telefon (apasa 'Cauta telefonul').",
        "warn_dest_title": "Destinatie",
        "warn_dest": "Alege folderul de pe hardul extern.",
        "stopping": "Se opreste dupa fisierul curent...",
        # phone access
        "what_phone": "Telefonul",
        "what_storage": "Stocarea interna",
        "looks_empty": "{what} pare gol. Deblocheaza ecranul iPhone-ului si apasa 'Trust' / 'Permite' pe telefon...",
        "no_storage": "Telefonul nu arata nicio stocare. Deblocheaza-l, apasa 'Trust', "
                      "scoate si reconecteaza cablul, apoi incearca din nou.",
        "see_phone": "Pe telefon vad: {names}",
        "see_storage": "In stocarea interna vad: {names}",
        "nothing": "(nimic)",
        "no_dcim": "Nu exista folderul DCIM; caut fisiere in toata memoria telefonului.",
        "storage_empty": "Stocarea interna e goala (telefonul e blocat sau nu are incredere in laptop). "
                         "Deblocheaza-l, apasa 'Trust', reconecteaza cablul si incearca din nou.",
        "device_gone": "Dispozitivul '{name}' nu mai e conectat.",
        "temp_fail": "Nu pot deschide folderul temporar de pe hard.",
        "user_stop": "Oprit de utilizator",
        "no_file_timeout": "telefonul nu a trimis fisierul (timeout)",
        "stalled": "copiere blocata (fara progres)",
        # worker
        "stopped": "Oprit. Poti relua oricand; continua de unde a ramas.",
        "error": "EROARE: {e}",
        "wait_reconnect": "Astept reconectarea telefonului (deblocheaza-l, verifica cablul)...",
        "scanning": "Scanez telefonul (poate dura cateva minute pentru zeci de mii de fisiere)...",
        "found_files": "Gasite {total} fisiere.",
        "attempt_failed": "[{rel}] incercarea {n}/{max} esuata: {e}",
        "no_reconnect": "Telefonul nu s-a mai reconectat.",
        "reconnected": "Telefon reconectat; rescanez...",
        "skipped": "[{rel}] SARIT.",
        "too_many_fails": "{n} fisiere la rand au esuat. Verifica telefonul "
                          "(deblocat, 'Trust', cablu) si porneste din nou; reia de unde a ramas.",
        "done": "Gata. Copiate: {copied}, deja existente: {skipped}, esuate: {failed}.",
        "rerun_hint": "Ruleaza din nou aplicatia ca sa le reincerce pe cele esuate.",
        "heif_missing": "pillow-heif lipseste: conversia e dezactivata.",
        "convert_failed": "[{rel}] conversie esuata ({e}); pastrez originalul.",
    },
    "en": {
        "lang_label": "Limba / Language:",
        "phone": "Phone:",
        "find_phone": "Find phone",
        "save_to": "Save to:",
        "choose_folder": "Choose folder...",
        "convert": "Convert HEIC photos to JPEG",
        "keep": "Also keep the original HEIC files (recommended)",
        "start": "Start",
        "stop": "Stop",
        "hint": "Connect your iPhone, unlock it and tap 'Trust'.",
        "no_heif": "pillow-heif is not installed: HEIC->JPEG conversion is not available.",
        "search_error": "Search error: {e}",
        "found": "Found: {devs}",
        "none_found": "No phone found. Unlock it, tap 'Trust', then click 'Find phone'.",
        "pick_dest_title": "Choose the folder on your external drive",
        "warn_phone_title": "Phone",
        "warn_phone": "Choose a phone (click 'Find phone').",
        "warn_dest_title": "Destination",
        "warn_dest": "Choose the folder on your external drive.",
        "stopping": "Stopping after the current file...",
        # phone access
        "what_phone": "The phone",
        "what_storage": "The internal storage",
        "looks_empty": "{what} looks empty. Unlock the iPhone screen and tap 'Trust' / 'Allow' on the phone...",
        "no_storage": "The phone shows no storage. Unlock it, tap 'Trust', "
                      "unplug and reconnect the cable, then try again.",
        "see_phone": "On the phone I see: {names}",
        "see_storage": "In the internal storage I see: {names}",
        "nothing": "(nothing)",
        "no_dcim": "There is no DCIM folder; looking for files in the whole phone storage.",
        "storage_empty": "The internal storage is empty (the phone is locked or does not trust this computer). "
                         "Unlock it, tap 'Trust', reconnect the cable and try again.",
        "device_gone": "Device '{name}' is no longer connected.",
        "temp_fail": "Cannot open the temporary folder on the drive.",
        "user_stop": "Stopped by user",
        "no_file_timeout": "the phone did not send the file (timeout)",
        "stalled": "copy stalled (no progress)",
        # worker
        "stopped": "Stopped. You can resume any time; it continues where it left off.",
        "error": "ERROR: {e}",
        "wait_reconnect": "Waiting for the phone to reconnect (unlock it, check the cable)...",
        "scanning": "Scanning the phone (can take a few minutes for tens of thousands of files)...",
        "found_files": "Found {total} files.",
        "attempt_failed": "[{rel}] attempt {n}/{max} failed: {e}",
        "no_reconnect": "The phone did not reconnect.",
        "reconnected": "Phone reconnected; rescanning...",
        "skipped": "[{rel}] SKIPPED.",
        "too_many_fails": "{n} files in a row failed. Check the phone "
                          "(unlocked, 'Trust', cable) and start again; it resumes where it left off.",
        "done": "Done. Copied: {copied}, already present: {skipped}, failed: {failed}.",
        "rerun_hint": "Run the app again to retry the failed ones.",
        "heif_missing": "pillow-heif is missing: conversion is disabled.",
        "convert_failed": "[{rel}] conversion failed ({e}); keeping the original.",
    },
}

LANG = "en"


def detect_lang():
    """Romanian if the Windows UI language is Romanian, otherwise English."""
    try:
        import ctypes

        lid = ctypes.windll.kernel32.GetUserDefaultUILanguage()
        if (lid & 0x3FF) == 0x18:  # LANG_ROMANIAN
            return "ro"
    except Exception:
        pass
    return "en"


def load_lang():
    try:
        lang = json.loads(CONFIG_PATH.read_text(encoding="utf-8")).get("lang")
        if lang in STRINGS:
            return lang
    except Exception:
        pass
    return detect_lang()


def save_lang(lang):
    try:
        CONFIG_PATH.write_text(json.dumps({"lang": lang}), encoding="utf-8")
    except Exception:
        pass


def t(key, **kw):
    s = STRINGS.get(LANG, STRINGS["en"]).get(key) or STRINGS["en"][key]
    return s.format(**kw) if kw else s


# ----------------------------------------------------------------------------
# Phone access (Shell COM)
# ----------------------------------------------------------------------------
def list_devices():
    """Portable devices that have an 'Internal Storage' (iPhones)."""
    shell_app = win32com.client.Dispatch("Shell.Application")
    this_pc = shell_app.Namespace(17)  # ssfDRIVES = "This PC"
    result = []
    for item in this_pc.Items():
        try:
            if not item.IsFolder:
                continue
            folder = item.GetFolder
            if folder is None:
                continue
            names = [c.Name for c in folder.Items()]
            if any("internal storage" in n.lower() or "stocare internă" in n.lower()
                   or "stocare interna" in n.lower() for n in names):
                result.append(item.Name)
        except Exception:
            continue
    return result


def find_device(name):
    shell_app = win32com.client.Dispatch("Shell.Application")
    this_pc = shell_app.Namespace(17)
    for item in this_pc.Items():
        if item.Name == name:
            return item
    return None


def _children(folder_item):
    try:
        return [(c.Name, c) for c in folder_item.GetFolder.Items()]
    except Exception:
        return []


def _wait_children(folder_item, say, what):
    for _ in range(8):
        kids = _children(folder_item)
        if kids:
            return kids
        say(t("looks_empty", what=what))
        time.sleep(3)
    return []


def find_dcim(device_item, log=None):
    """Go into Internal Storage -> DCIM. If DCIM is missing, return the storage root."""
    say = log or (lambda m: None)
    top = _wait_children(device_item, say, t("what_phone"))
    if not top:
        raise RuntimeError(t("no_storage"))
    say(t("see_phone", names=", ".join(n for n, _ in top)))
    storage = next((c for n, c in top if "internal" in n.lower() or "intern" in n.lower()), top[0][1])

    inside = _wait_children(storage, say, t("what_storage"))
    say(t("see_storage", names=(", ".join(n for n, _ in inside) or t("nothing"))))
    for n, c in inside:
        if n.upper() == "DCIM":
            return c
    for n, c in inside:
        if "DCIM" in n.upper():
            return c
    if inside:
        say(t("no_dcim"))
        return storage
    raise RuntimeError(t("storage_empty"))


def walk(folder_item, rel=""):
    """Yield (relative_path, FolderItem) for every file, recursively."""
    for c in folder_item.GetFolder.Items():
        name = c.Name
        r = f"{rel}/{name}" if rel else name
        if c.IsFolder:
            yield from walk(c, r)
        else:
            yield r, c


def item_info(it):
    try:
        size = int(it.Size)
    except Exception:
        size = 0
    try:
        mdate = it.ModifyDate
        mtime = datetime(mdate.year, mdate.month, mdate.day,
                         mdate.hour, mdate.minute, mdate.second).timestamp()
    except Exception:
        mtime = None
    return size, mtime


def scan_device(device_name, log=None):
    dev = find_device(device_name)
    if dev is None:
        raise RuntimeError(t("device_gone", name=device_name))
    dcim = find_dcim(dev, log)
    files = {}
    for rel, it in walk(dcim):
        size, mtime = item_info(it)
        files[rel] = {"item": it, "size": size, "mtime": mtime, "name": it.Name}
    return files


def shell_copy(item, stage, stop_event, no_start=150, no_progress=180):
    """Copy one file from the phone into `stage` with the Windows copy engine
    (the same one Explorer uses) and wait until it is done. Returns the copied file's path."""
    for f in stage.iterdir():
        try:
            f.unlink()
        except OSError:
            pass
    shell_app = win32com.client.Dispatch("Shell.Application")
    dest = shell_app.Namespace(str(stage))
    if dest is None:
        raise RuntimeError(t("temp_fail"))
    dest.CopyHere(item, 4 | 16 | 1024)  # no progress dialog, "yes to all", no error dialogs

    start = last_change = time.time()
    last_size = -1
    stable = 0
    while True:
        if stop_event.is_set():
            raise InterruptedError(t("user_stop"))
        time.sleep(0.05)
        now = time.time()
        files = [f for f in stage.iterdir() if f.is_file()]
        if not files:
            if now - start > no_start:
                raise RuntimeError(t("no_file_timeout"))
            continue
        f = files[0]
        try:
            size = f.stat().st_size
        except OSError:
            continue
        if size != last_size:
            last_size, last_change, stable = size, now, 0
            continue
        if size > 0:
            stable += 1
            if stable >= 6:  # size unchanged for ~0.3 s
                probe = f.with_name(f.name + ".chk")
                try:  # if Windows still has the file open, the rename fails
                    os.replace(f, probe)
                    os.replace(probe, f)
                    return f
                except OSError:
                    pass
        if now - last_change > no_progress:
            raise RuntimeError(t("stalled"))


# ----------------------------------------------------------------------------
# Copy logic
# ----------------------------------------------------------------------------
class Journal:
    def __init__(self, path):
        self.path = path
        self.data = {}
        if path.exists():
            try:
                self.data = json.loads(path.read_text(encoding="utf-8"))
            except Exception:
                self.data = {}

    def done(self, rel):
        hit = self.data.get(rel)
        if hit and Path(hit["dest"]).exists():
            return hit
        # the same file can show up with another extension (JPG vs HEIC)
        # after the iPhone's "Transfer to Mac or PC" setting is changed
        base, ext = os.path.splitext(rel)
        if ext.lower() in (".jpg", ".jpeg", ".heic", ".heif"):
            for e in (".JPG", ".jpg", ".jpeg", ".HEIC", ".heic", ".heif"):
                alt = self.data.get(base + e)
                if alt and Path(alt["dest"]).exists():
                    return alt
        return None

    def mark(self, rel, entry):
        self.data[rel] = entry
        tmp = self.path.with_suffix(".tmp")
        tmp.write_text(json.dumps(self.data, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp, self.path)


def unique_path(p: Path):
    if not p.exists():
        return p
    i = 1
    while True:
        q = p.with_name(f"{p.stem}_{i}{p.suffix}")
        if not q.exists():
            return q
        i += 1


def convert_heic(src: Path, dst: Path, quality=95):
    with Image.open(src) as img:
        exif = img.info.get("exif")
        icc = img.info.get("icc_profile")
        if img.mode not in ("RGB", "L"):
            img = img.convert("RGB")
        kwargs = {"quality": quality, "subsampling": 0}
        if exif:
            kwargs["exif"] = exif
        if icc:
            kwargs["icc_profile"] = icc
        img.save(dst, "JPEG", **kwargs)


class Worker(threading.Thread):
    def __init__(self, device, dest, convert, keep_heic, q, stop_event):
        super().__init__(daemon=True)
        self.device = device
        self.dest = Path(dest)
        self.convert = convert
        self.keep_heic = keep_heic
        self.q = q
        self.stop_event = stop_event

    def say(self, msg):
        self.q.put(("log", msg))
        try:
            with open(self.dest / LOG_NAME, "a", encoding="utf-8") as f:
                f.write(f"{datetime.now():%Y-%m-%d %H:%M:%S}  {msg}\n")
        except Exception:
            pass

    def run(self):
        pythoncom.CoInitialize()
        try:
            self.work()
        except InterruptedError:
            self.say(t("stopped"))
        except Exception as e:
            self.say(t("error", e=e))
            self.say(traceback.format_exc())
        finally:
            self.q.put(("finished", None))
            pythoncom.CoUninitialize()

    def device_alive(self):
        try:
            dev = find_device(self.device)
            return dev is not None and bool(_children(dev))
        except Exception:
            return False

    def wait_for_device(self):
        for i in range(120):
            if self.stop_event.is_set():
                raise InterruptedError
            if self.device_alive():
                return True
            if i % 5 == 0:
                self.say(t("wait_reconnect"))
            time.sleep(4)
        return False

    def work(self):
        self.dest.mkdir(parents=True, exist_ok=True)
        (self.dest / "_tmp").mkdir(exist_ok=True)
        journal = Journal(self.dest / JOURNAL_NAME)
        self.say(t("scanning"))
        files = scan_device(self.device, self.say)
        keys = sorted(files)
        total = len(keys)
        self.say(t("found_files", total=total))
        self.q.put(("total", total))

        copied = skipped = failed = consecutive = 0
        for n, rel in enumerate(keys, 1):
            if self.stop_event.is_set():
                raise InterruptedError
            self.q.put(("progress", (n, total, rel)))

            if journal.done(rel):
                skipped += 1
                continue

            ok = False
            for attempt in range(1, RETRIES + 1):
                try:
                    self.copy_one(rel, files[rel], journal)
                    ok = True
                    break
                except InterruptedError:
                    raise
                except Exception as e:
                    self.say(t("attempt_failed", rel=rel, n=attempt, max=RETRIES, e=e))
                    time.sleep(2)
                    if not self.device_alive():
                        if not self.wait_for_device():
                            raise RuntimeError(t("no_reconnect"))
                        self.say(t("reconnected"))
                        files = scan_device(self.device, self.say)
                        if rel not in files:
                            break
            if ok:
                copied += 1
                consecutive = 0
            else:
                failed += 1
                consecutive += 1
                self.say(t("skipped", rel=rel))
                if consecutive >= MAX_CONSECUTIVE_FAILS:
                    raise RuntimeError(t("too_many_fails", n=MAX_CONSECUTIVE_FAILS))

        self.say(t("done", copied=copied, skipped=skipped, failed=failed))
        if failed:
            self.say(t("rerun_hint"))

    def copy_one(self, rel, info, journal):
        stage = self.dest / "_tmp"
        stage.mkdir(parents=True, exist_ok=True)
        staged = shell_copy(info["item"], stage, self.stop_event)
        written = staged.stat().st_size

        name = staged.name
        orig_ext = Path(info["name"]).suffix
        if not Path(name).suffix and orig_ext:
            name += orig_ext

        mtime = info["mtime"]
        m = re.match(r"(\d{4})(\d{2})_", rel)
        if m:  # phone folders look like 202503_a -> 2025/2025-03
            out_dir = self.dest / m.group(1) / f"{m.group(1)}-{m.group(2)}"
        else:
            d = datetime.fromtimestamp(mtime or time.time())
            out_dir = self.dest / f"{d:%Y}" / f"{d:%Y-%m}"
        out_dir.mkdir(parents=True, exist_ok=True)

        final = unique_path(out_dir / name)
        os.replace(staged, final)
        if mtime:
            os.utime(final, (mtime, mtime))

        jpg_path = None
        if self.convert and final.suffix.lower() in (".heic", ".heif"):
            if not HAVE_HEIF:
                self.say(t("heif_missing"))
            else:
                try:
                    jpg_path = unique_path(final.with_suffix(".jpg"))
                    convert_heic(final, jpg_path)
                    if mtime:
                        os.utime(jpg_path, (mtime, mtime))
                    if not self.keep_heic:
                        final.unlink()
                except Exception as e:
                    self.say(t("convert_failed", rel=rel, e=e))
                    if jpg_path and jpg_path.exists():
                        jpg_path.unlink()
                    jpg_path = None

        journal.mark(rel, {"dest": str(jpg_path if (jpg_path and not self.keep_heic) else final),
                           "size": written})


# ----------------------------------------------------------------------------
# Interface
# ----------------------------------------------------------------------------
class App(tk.Tk):
    def __init__(self):
        global LANG
        super().__init__()
        LANG = load_lang()
        self.title("iPhone Extractor")
        self.geometry("760x580")
        self.q = queue.Queue()
        self.stop_event = threading.Event()
        self.worker = None
        self.status_is_hint = True

        pad = {"padx": 10, "pady": 5}

        top = ttk.Frame(self)
        top.pack(fill="x", padx=10, pady=(8, 0))
        self.lang_label = ttk.Label(top)
        self.lang_label.pack(side="right", padx=(0, 6))
        self.lang_var = tk.StringVar(value=LANGUAGES[LANG])
        self.lang_box = ttk.Combobox(top, textvariable=self.lang_var, state="readonly",
                                     values=list(LANGUAGES.values()), width=10)
        self.lang_box.pack(side="right")
        self.lang_box.bind("<<ComboboxSelected>>", self.on_lang)

        frm = ttk.Frame(self)
        frm.pack(fill="x", **pad)

        self.phone_label = ttk.Label(frm)
        self.phone_label.grid(row=0, column=0, sticky="w")
        self.dev_var = tk.StringVar()
        self.dev_box = ttk.Combobox(frm, textvariable=self.dev_var, state="readonly", width=40)
        self.dev_box.grid(row=0, column=1, sticky="we", padx=5)
        self.find_btn = ttk.Button(frm, command=self.refresh_devices)
        self.find_btn.grid(row=0, column=2)

        self.save_label = ttk.Label(frm)
        self.save_label.grid(row=1, column=0, sticky="w")
        self.dest_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self.dest_var).grid(row=1, column=1, sticky="we", padx=5)
        self.folder_btn = ttk.Button(frm, command=self.pick_dest)
        self.folder_btn.grid(row=1, column=2)
        frm.columnconfigure(1, weight=1)

        self.conv_var = tk.BooleanVar(value=HAVE_HEIF)
        self.keep_var = tk.BooleanVar(value=True)
        self.conv_chk = ttk.Checkbutton(self, variable=self.conv_var)
        self.conv_chk.pack(anchor="w", **pad)
        self.keep_chk = ttk.Checkbutton(self, variable=self.keep_var)
        self.keep_chk.pack(anchor="w", padx=10)

        btns = ttk.Frame(self)
        btns.pack(fill="x", **pad)
        self.start_btn = ttk.Button(btns, command=self.start)
        self.start_btn.pack(side="left")
        self.stop_btn = ttk.Button(btns, command=self.stop, state="disabled")
        self.stop_btn.pack(side="left", padx=8)

        self.bar = ttk.Progressbar(self, mode="determinate")
        self.bar.pack(fill="x", **pad)
        self.status = ttk.Label(self)
        self.status.pack(anchor="w", padx=10)

        self.log = tk.Text(self, height=18, wrap="word", state="disabled")
        self.log.pack(fill="both", expand=True, **pad)

        self.apply_texts()
        if not HAVE_HEIF:
            self.add_log(t("no_heif"))
        self.after(150, self.poll)
        self.after(300, self.refresh_devices)

    def apply_texts(self):
        self.lang_label.configure(text=t("lang_label"))
        self.phone_label.configure(text=t("phone"))
        self.find_btn.configure(text=t("find_phone"))
        self.save_label.configure(text=t("save_to"))
        self.folder_btn.configure(text=t("choose_folder"))
        self.conv_chk.configure(text=t("convert"))
        self.keep_chk.configure(text=t("keep"))
        self.start_btn.configure(text=t("start"))
        self.stop_btn.configure(text=t("stop"))
        if self.status_is_hint:
            self.status.configure(text=t("hint"))

    def on_lang(self, _event=None):
        global LANG
        chosen = self.lang_var.get()
        for code, name in LANGUAGES.items():
            if name == chosen:
                LANG = code
                save_lang(code)
        self.apply_texts()

    def add_log(self, msg):
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def refresh_devices(self):
        try:
            devs = list_devices()
        except Exception as e:
            devs = []
            self.add_log(t("search_error", e=e))
        self.dev_box["values"] = devs
        if devs:
            self.dev_var.set(devs[0])
            self.add_log(t("found", devs=", ".join(devs)))
        else:
            self.dev_var.set("")
            self.add_log(t("none_found"))

    def pick_dest(self):
        d = filedialog.askdirectory(title=t("pick_dest_title"))
        if d:
            self.dest_var.set(d)

    def start(self):
        if not self.dev_var.get():
            messagebox.showwarning(t("warn_phone_title"), t("warn_phone"))
            return
        if not self.dest_var.get():
            messagebox.showwarning(t("warn_dest_title"), t("warn_dest"))
            return
        self.stop_event.clear()
        self.start_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.worker = Worker(self.dev_var.get(), self.dest_var.get(),
                             self.conv_var.get(), self.keep_var.get(),
                             self.q, self.stop_event)
        self.worker.start()

    def stop(self):
        self.stop_event.set()
        self.add_log(t("stopping"))

    def poll(self):
        try:
            while True:
                kind, val = self.q.get_nowait()
                if kind == "log":
                    self.add_log(val)
                elif kind == "total":
                    self.bar.configure(maximum=val, value=0)
                elif kind == "progress":
                    n, total, rel = val
                    self.status_is_hint = False
                    self.bar.configure(value=n)
                    self.status.configure(text=f"{n}/{total}  {rel}")
                elif kind == "finished":
                    self.start_btn.configure(state="normal")
                    self.stop_btn.configure(state="disabled")
        except queue.Empty:
            pass
        self.after(150, self.poll)


if __name__ == "__main__":
    App().mainloop()
