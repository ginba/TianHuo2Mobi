"""
TianHuo2Mobi GUI (Tkinter)

Left: input path (file/folder buttons), output path (folder button),
      progress bar, status bar.
Right: language menu (top), Start (larger), Close.
Interface languages: Traditional Chinese, English, Tibetan; the last choice is remembered.
Originals that finish converting are moved to the 已處理 subfolder of the input folder.
"""

import json
import os
import queue
import shutil
import sys
import threading
import tkinter as tk
import tkinter.font as tkfont
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

APP_NAME = "TianHuo2Mobi"
OUTPUT_SUBFOLDER = "mobi"
DONE_SUBFOLDER = "已處理"
SUPPORTED = (".txt", ".epub")

# ---------------------------------------------------------------- language table
LANG_NAMES = {"zh": "中文", "en": "English", "bo": "བོད་ཡིག"}

TEXTS = {
    "zh": {
        "title": "TianHuo2Mobi：批量轉成直排 mobi",
        "input": "輸入（檔案或資料夾）",
        "pick_file": "選檔案…",
        "pick_folder": "選資料夾…",
        "output": "輸出資料夾（可不填）",
        "pick_output": "選資料夾…",
        "output_hint": "可不填：留空就輸出到 {where}；也可按右邊按鈕選別的資料夾。",
        "default_where": "輸入資料夾底下的「mobi」子資料夾",
        "language": "語言",
        "start": "開始",
        "close": "關閉",
        "ready": "就緒。請選擇要轉換的檔案或資料夾。",
        "need_input": "請先選擇輸入的檔案或資料夾。",
        "input_missing": "找不到輸入的檔案或資料夾：{path}",
        "bad_type": "只支援 txt 和 epub 檔案。",
        "no_files": "這個資料夾裡沒有 txt 或 epub 檔案。",
        "starting": "正在啟動瀏覽器（Chrome）……",
        "browser_error": "無法啟動 Chrome：{err}",
        "processing": "第 {i}/{n} 個：{name}　上傳轉換中，每個檔案約需幾分鐘……",
        "file_ok": "第 {i}/{n} 個完成：{name}",
        "file_fail": "第 {i}/{n} 個失敗：{name}",
        "stopping": "目前這個檔案處理完就停止……",
        "stopped": "已停止。成功 {ok} 個，失敗 {fail} 個。",
        "done": "全部完成：成功 {ok} 個，失敗 {fail} 個，共 {n} 個。",
        "failed_list": "失敗的檔案：\n{names}\n\n可以再按一次「開始」重試，已完成的會自動跳過。",
        "confirm_close_title": "還在轉換",
        "confirm_close": "還有檔案在轉換中，確定要關閉嗎？\n目前這個檔案的轉換會中斷。",
        "move_error": "已轉換，但無法移到「已處理」：{name}",
    },
    "en": {
        "title": "TianHuo2Mobi: batch convert to vertical mobi",
        "input": "Input (file or folder)",
        "pick_file": "File…",
        "pick_folder": "Folder…",
        "output": "Output folder (optional)",
        "pick_output": "Folder…",
        "output_hint": "Optional: leave it blank to save to {where}, or use the button on the right to pick another folder.",
        "default_where": "the “mobi” subfolder of the input folder",
        "language": "Language",
        "start": "Start",
        "close": "Close",
        "ready": "Ready. Choose a file or folder to convert.",
        "need_input": "Please choose an input file or folder first.",
        "input_missing": "Input not found: {path}",
        "bad_type": "Only txt and epub files are supported.",
        "no_files": "No txt or epub files in this folder.",
        "starting": "Starting the browser (Chrome)…",
        "browser_error": "Could not start Chrome: {err}",
        "processing": "{i}/{n}: {name} — uploading and converting, a few minutes per file…",
        "file_ok": "{i}/{n} done: {name}",
        "file_fail": "{i}/{n} failed: {name}",
        "stopping": "Stopping after the current file…",
        "stopped": "Stopped. {ok} succeeded, {fail} failed.",
        "done": "All done: {ok} succeeded, {fail} failed, {n} in total.",
        "failed_list": "Failed files:\n{names}\n\nPress Start again to retry; finished files are skipped.",
        "confirm_close_title": "Still converting",
        "confirm_close": "Files are still being converted. Close anyway?\nThe current file's conversion will be interrupted.",
        "move_error": "Converted, but could not move to “已處理”: {name}",
    },
    "bo": {
        "title": "TianHuo2Mobi：ཡིག་ཆ་མང་པོ་གཅིག་ཅར་དུ་གྱེན་ཡིག་ mobi ལ་བསྒྱུར།",
        "input": "ནང་འཇུག（ཡིག་ཆའམ་ཡིག་སྣོད།）",
        "pick_file": "ཡིག་ཆ་འདེམས།…",
        "pick_folder": "ཡིག་སྣོད་འདེམས།…",
        "output": "ཕྱིར་འདོན་ཡིག་སྣོད།（མ་བཀང་ཡང་ཆོག）",
        "pick_output": "ཡིག་སྣོད་འདེམས།…",
        "output_hint": "མ་བཀང་ཡང་ཆོག སྟོང་པ་བཞག་ན་ {where} ནང་ཕྱིར་འདོན་བྱེད། གཡས་ཕྱོགས་ཀྱི་མཐེབ་གནོན་ནས་ཡིག་སྣོད་གཞན་འདེམས་ཆོག",
        "default_where": "ནང་འཇུག་ཡིག་སྣོད་ཀྱི་འོག་གི「mobi」ཡིག་སྣོད",
        "language": "སྐད་ཡིག",
        "start": "འགོ་འཛུགས།",
        "close": "ཁ་རྒྱག",
        "ready": "གྲ་སྒྲིག་ཚར། བསྒྱུར་དགོས་པའི་ཡིག་ཆའམ་ཡིག་སྣོད་འདེམས་རོགས།",
        "need_input": "ཐོག་མར་ནང་འཇུག་གི་ཡིག་ཆའམ་ཡིག་སྣོད་འདེམས་རོགས།",
        "input_missing": "ནང་འཇུག་རྙེད་མ་སོང་། {path}",
        "bad_type": "txt དང་ epub ཡིག་ཆ་ཁོ་ན་སྤྱོད་ཐུབ།",
        "no_files": "ཡིག་སྣོད་འདིའི་ནང་ txt དང་ epub ཡིག་ཆ་མེད།",
        "starting": "དྲ་བཤར་ཆས（Chrome）འགོ་འཛུགས་བཞིན་པ།…",
        "browser_error": "Chrome འགོ་འཛུགས་མ་ཐུབ། {err}",
        "processing": "{i}/{n}：{name}　ཡར་འཇུག་དང་བསྒྱུར་བཞིན་པ། ཡིག་ཆ་རེ་རེར་སྐར་མ་འགའ་དགོས།…",
        "file_ok": "{i}/{n} ལེགས་གྲུབ། {name}",
        "file_fail": "{i}/{n} ཕམ་སོང་། {name}",
        "stopping": "ད་ལྟའི་ཡིག་ཆ་འདི་ཚར་རྗེས་མཚམས་འཇོག་གི…",
        "stopped": "མཚམས་བཞག ལེགས་གྲུབ་ {ok}，ཕམ་པ་ {fail}།",
        "done": "ཚང་མ་ཚར། ལེགས་གྲུབ་ {ok}，ཕམ་པ་ {fail}，བསྡོམས་ {n}།",
        "failed_list": "ཕམ་པའི་ཡིག་ཆ།\n{names}\n\nཡང་བསྐྱར་「འགོ་འཛུགས།」མནན་ན་བསྐྱར་ཚོད་ཆོག ཚར་ཟིན་པ་རྣམས་རང་འགུལ་གྱིས་མཆོང་།",
        "confirm_close_title": "བསྒྱུར་བཞིན་པ།",
        "confirm_close": "ད་དུང་ཡིག་ཆ་བསྒྱུར་བཞིན་ཡོད། ཁ་རྒྱག་རྒྱུ་གཏན་འཁེལ་ལམ།\nད་ལྟའི་ཡིག་ཆའི་བསྒྱུར་བ་བར་ཆད་འགྲོ།",
        "move_error": "བསྒྱུར་ཟིན་ཀྱང་「已處理」ནང་སྤོ་མ་ཐུབ། {name}",
    },
}

TIBETAN_FONTS = ("Kailasa", "Microsoft Himalaya", "Noto Serif Tibetan",
                 "Noto Sans Tibetan", "Jomolhari", "Qomolangma-Uchen Sarchen")


# ---------------------------------------------------------------- settings
def settings_path() -> Path:
    if sys.platform == "darwin":
        base = Path.home() / "Library" / "Application Support"
    elif os.name == "nt":
        base = Path(os.environ.get("APPDATA", Path.home()))
    else:
        base = Path(os.environ.get("XDG_CONFIG_HOME", Path.home() / ".config"))
    return base / APP_NAME / "settings.json"


def load_settings() -> dict:
    try:
        return json.loads(settings_path().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def save_settings(data: dict) -> None:
    try:
        p = settings_path()
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    except OSError:
        pass


# ---------------------------------------------------------------- file helpers
def collect_files(input_path: Path) -> tuple[Path, list[Path]]:
    """Return (input folder, files to convert)."""
    if input_path.is_file():
        return input_path.parent, [input_path]
    files = sorted(p for p in input_path.iterdir()
                   if p.is_file() and p.suffix.lower() in SUPPORTED)
    return input_path, files


def move_to_done(file_path: Path, done_dir: Path) -> Path:
    """Move the original into the 已處理 folder; add a number if the name is taken."""
    done_dir.mkdir(exist_ok=True)
    target = done_dir / file_path.name
    n = 1
    while target.exists():
        target = done_dir / f"{file_path.stem}-{n}{file_path.suffix}"
        n += 1
    shutil.move(str(file_path), str(target))
    return target


# ---------------------------------------------------------------- big button
class FlatButton(tk.Frame):
    """Button drawn by us at a fixed pixel size.
    macOS native buttons only draw a fixed-height bar, so their size can't be controlled; Start and Close are drawn this way instead."""

    def __init__(self, master, command, font, width, height, colors, fg):
        super().__init__(master, width=width, height=height, bg=colors["normal"],
                         cursor="hand2", takefocus=1)
        self.pack_propagate(False)
        self.colors = colors
        self.command = command
        self.enabled = True
        self.label = tk.Label(self, font=font, fg=fg, bg=colors["normal"],
                              anchor="center", justify="center")
        self.label.pack(fill="both", expand=True)
        for w in (self, self.label):
            w.bind("<Enter>", lambda _e: self._paint("hover"))
            w.bind("<Leave>", lambda _e: self._paint("normal"))
            w.bind("<ButtonRelease-1>", self._click)
        self.bind("<Return>", self._click)
        self.bind("<space>", self._click)

    def _paint(self, kind):
        if self.enabled:
            tk.Frame.configure(self, bg=self.colors[kind])
            self.label.configure(bg=self.colors[kind])

    def _click(self, _event=None):
        if self.enabled:
            self.command()

    def set_enabled(self, enabled: bool):
        self.enabled = enabled
        kind = "normal" if enabled else "disabled"
        tk.Frame.configure(self, bg=self.colors[kind], cursor="hand2" if enabled else "arrow")
        self.label.configure(bg=self.colors[kind], cursor="hand2" if enabled else "arrow")

    def config(self, **kw):
        if "text" in kw:
            self.label.configure(text=kw.pop("text"))
        if kw:
            tk.Frame.configure(self, **kw)
    configure = config

    def cget(self, key):
        return self.label.cget(key) if key == "text" else tk.Frame.cget(self, key)


START_COLORS = {"normal": "#2e7d32", "hover": "#1b5e20", "disabled": "#a5a5a5"}
CLOSE_COLORS = {"normal": "#e3e3e3", "hover": "#cfcfcf", "disabled": "#e3e3e3"}
BUTTON_WIDTH = 170
CLOSE_HEIGHT = 44
START_HEIGHT = CLOSE_HEIGHT * 2      # Start is twice the height of Close, same width


# ---------------------------------------------------------------- GUI
class App:
    def __init__(self, root: tk.Tk, converter_factory=None):
        self.root = root
        self.settings = load_settings()
        self.lang = self.settings.get("language", "zh")
        if self.lang not in TEXTS:
            self.lang = "zh"
        # converter_factory(input_folder, output_folder) -> object with convert_file() and close()
        self.converter_factory = converter_factory or self._default_factory
        self.events: queue.Queue = queue.Queue()
        self.worker: threading.Thread | None = None
        self.stop_flag = threading.Event()
        self.converter = None
        self.status_key = ("ready", {})

        self._setup_fonts()
        self._build()
        self.apply_language()
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self._after_id = self.root.after(100, self._poll_events)

    # ---------- fonts and styles
    def _setup_fonts(self):
        families = set(tkfont.families(self.root))
        self.tibetan_family = next((f for f in TIBETAN_FONTS if f in families), None)
        base = tkfont.nametofont("TkDefaultFont")
        self.base_size = abs(base.cget("size")) or 13
        self.font_normal = tkfont.Font(root=self.root, family=base.cget("family"), size=self.base_size)
        self.font_big = tkfont.Font(root=self.root, family=base.cget("family"),
                                    size=self.base_size + 10, weight="bold")
        self.font_close = tkfont.Font(root=self.root, family=base.cget("family"),
                                      size=self.base_size + 2)
        # Named fonts: changing the family later updates every widget that uses them
        self.style = ttk.Style(self.root)
        self.style.configure("TButton", font=self.font_normal)
        self.style.configure("TLabel", font=self.font_normal)

    def _font_for_lang(self):
        """Use a font that shows Tibetan when the interface is Tibetan."""
        if self.lang == "bo" and self.tibetan_family:
            return self.tibetan_family
        return tkfont.nametofont("TkDefaultFont").cget("family")

    # ---------- layout
    def _build(self):
        r = self.root
        r.minsize(780, 1)
        outer = ttk.Frame(r, padding=14)
        outer.grid(row=0, column=0, sticky="nsew")
        r.columnconfigure(0, weight=1)
        r.rowconfigure(0, weight=1)
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(0, weight=1)

        left = ttk.Frame(outer)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 16))
        left.columnconfigure(0, weight=1)
        right = ttk.Frame(outer)
        right.grid(row=0, column=1, sticky="n")

        # Input row
        self.lbl_input = ttk.Label(left)
        self.lbl_input.grid(row=0, column=0, columnspan=3, sticky="w")
        self.var_input = tk.StringVar()
        self.ent_input = ttk.Entry(left, textvariable=self.var_input)
        self.ent_input.grid(row=1, column=0, sticky="ew", pady=(2, 10))
        self.btn_file = ttk.Button(left, command=self.pick_file)
        self.btn_file.grid(row=1, column=1, padx=(6, 0), pady=(2, 10))
        self.btn_folder = ttk.Button(left, command=self.pick_folder)
        self.btn_folder.grid(row=1, column=2, padx=(6, 0), pady=(2, 10))
        self.var_input.trace_add("write", lambda *_: self._input_changed())

        # Output row
        self.lbl_output = ttk.Label(left)
        self.lbl_output.grid(row=2, column=0, columnspan=3, sticky="w")
        self.var_output = tk.StringVar()
        self.ent_output = ttk.Entry(left, textvariable=self.var_output)
        self.ent_output.grid(row=3, column=0, sticky="ew", pady=(2, 0))
        self.btn_output = ttk.Button(left, command=self.pick_output)
        self.btn_output.grid(row=3, column=1, columnspan=2, sticky="ew", padx=(6, 0), pady=(2, 0))
        self.lbl_hint = ttk.Label(left, foreground="gray", wraplength=520)
        self.lbl_hint.grid(row=4, column=0, columnspan=3, sticky="w", pady=(2, 12))

        # Progress bar and status bar
        self.progress = ttk.Progressbar(left, mode="determinate", maximum=1)
        self.progress.grid(row=5, column=0, columnspan=3, sticky="ew", pady=(0, 8))
        self.lbl_status = ttk.Label(left, relief="sunken", anchor="w", padding=(6, 3), wraplength=560)
        self.lbl_status.grid(row=6, column=0, columnspan=3, sticky="ew")

        # Right: language, Start, Close
        self.lbl_lang = ttk.Label(right)
        self.lbl_lang.grid(row=0, column=0, sticky="w")
        self.var_lang = tk.StringVar(value=LANG_NAMES[self.lang])
        self.cmb_lang = ttk.Combobox(right, textvariable=self.var_lang, state="readonly",
                                     values=list(LANG_NAMES.values()), width=10)
        self.cmb_lang.grid(row=1, column=0, sticky="ew", pady=(2, 18))
        self.cmb_lang.bind("<<ComboboxSelected>>", self.on_language)
        self.btn_start = FlatButton(right, self.on_start, self.font_big, BUTTON_WIDTH,
                                    START_HEIGHT, START_COLORS, fg="white")
        self.btn_start.grid(row=2, column=0)
        self.btn_close = FlatButton(right, self.on_close, self.font_close, BUTTON_WIDTH,
                                    CLOSE_HEIGHT, CLOSE_COLORS, fg="black")
        self.btn_close.grid(row=3, column=0, pady=(10, 0))
        for w in (self.ent_input, self.ent_output, self.cmb_lang):
            w.configure(font=self.font_normal)

    # ---------- language
    def t(self, key, **kw):
        return TEXTS[self.lang][key].format(**kw)

    def apply_language(self):
        T = TEXTS[self.lang]
        self.root.title(T["title"])
        self.lbl_input.config(text=T["input"])
        self.btn_file.config(text=T["pick_file"])
        self.btn_folder.config(text=T["pick_folder"])
        self.lbl_output.config(text=T["output"])
        self.btn_output.config(text=T["pick_output"])
        self._input_changed()
        self.lbl_lang.config(text=T["language"])
        self.btn_start.config(text=T["start"])
        self.btn_close.config(text=T["close"])
        key, kw = self.status_key
        self.lbl_status.config(text=self.t(key, **kw))
        family = self._font_for_lang()
        self.font_normal.configure(family=family)
        self.font_big.configure(family=family)
        self.font_close.configure(family=family)

    def on_language(self, _event=None):
        name = self.var_lang.get()
        self.lang = next(code for code, n in LANG_NAMES.items() if n == name)
        self.settings["language"] = self.lang
        save_settings(self.settings)
        self.apply_language()

    def set_status(self, key, **kw):
        self.status_key = (key, kw)
        self.lbl_status.config(text=self.t(key, **kw))

    # ---------- path selection
    def pick_file(self):
        p = filedialog.askopenfilename(filetypes=[("txt / epub", "*.txt *.epub"), ("*", "*")])
        if p:
            self.var_input.set(p)

    def pick_folder(self):
        p = filedialog.askdirectory()
        if p:
            self.var_input.set(p)

    def pick_output(self):
        start = self.var_output.get() or self.var_input.get() or str(Path.home())
        p = filedialog.askdirectory(initialdir=start if Path(start).exists() else None)
        if p:
            self.var_output.set(p)

    def default_output(self) -> Path | None:
        """Default output when the output box is left blank: the input folder's mobi subfolder."""
        raw = self.var_input.get().strip()
        if not raw:
            return None
        p = Path(raw).expanduser()
        folder = p.parent if p.suffix.lower() in SUPPORTED else p
        return folder / OUTPUT_SUBFOLDER

    def _input_changed(self):
        """Update the hint under the output box to show the default output location."""
        d = self.default_output()
        where = str(d) if d else self.t("default_where")
        self.lbl_hint.config(text=self.t("output_hint", where=where))

    # ---------- run conversion
    @staticmethod
    def _default_factory(input_folder, output_folder):
        from main import EbookConverter
        return EbookConverter(input_folder, output_folder)

    def _set_running(self, running: bool):
        state = "disabled" if running else "normal"
        self.btn_start.set_enabled(not running)
        for w in (self.btn_file, self.btn_folder, self.btn_output,
                  self.ent_input, self.ent_output):
            w.configure(state=state)

    def on_start(self):
        raw = self.var_input.get().strip()
        if not raw:
            self.set_status("need_input")
            return
        input_path = Path(raw).expanduser()
        if not input_path.exists():
            self.set_status("input_missing", path=raw)
            return
        if input_path.is_file() and input_path.suffix.lower() not in SUPPORTED:
            self.set_status("bad_type")
            return
        input_folder, files = collect_files(input_path)
        if not files:
            self.set_status("no_files")
            return
        out = self.var_output.get().strip()
        output_folder = Path(out).expanduser() if out else input_folder / OUTPUT_SUBFOLDER
        output_folder.mkdir(parents=True, exist_ok=True)

        self.stop_flag.clear()
        self.progress.configure(maximum=len(files), value=0)
        self._set_running(True)
        self.set_status("starting")
        self.worker = threading.Thread(target=self._work, daemon=True,
                                       args=(input_folder, output_folder, files))
        self.worker.start()

    def _work(self, input_folder: Path, output_folder: Path, files: list[Path]):
        """Background thread: report progress through the events queue."""
        send = self.events.put
        try:
            self.converter = self.converter_factory(input_folder, output_folder)
        except Exception as e:  # Chrome missing, network failure, etc.
            send(("status", "browser_error", {"err": str(e)[:120]}))
            send(("finished", None, {}))
            return
        n = len(files)
        ok, failed = 0, []
        done_dir = input_folder / DONE_SUBFOLDER
        try:
            for i, f in enumerate(files, 1):
                if self.stop_flag.is_set():
                    break
                send(("status", "processing", {"i": i, "n": n, "name": f.name}))
                try:
                    success = self.converter.convert_file(f, i, n)
                except Exception:
                    success = False
                if self.stop_flag.is_set() and not success:
                    break
                if success:
                    ok += 1
                    try:
                        move_to_done(f, done_dir)
                        send(("status", "file_ok", {"i": i, "n": n, "name": f.name}))
                    except OSError:
                        send(("status", "move_error", {"name": f.name}))
                else:
                    failed.append(f.name)
                    send(("status", "file_fail", {"i": i, "n": n, "name": f.name}))
                send(("progress", None, {"value": i}))
        finally:
            try:
                self.converter.close()
            except Exception:
                pass
            self.converter = None
        if self.stop_flag.is_set():
            send(("status", "stopped", {"ok": ok, "fail": len(failed)}))
        else:
            send(("status", "done", {"ok": ok, "fail": len(failed), "n": n}))
            if failed:
                send(("failed", None, {"names": "\n".join(failed)}))
        send(("finished", None, {}))

    def _poll_events(self):
        try:
            while True:
                kind, key, kw = self.events.get_nowait()
                if kind == "status":
                    self.set_status(key, **kw)
                elif kind == "progress":
                    self.progress.configure(value=kw["value"])
                elif kind == "failed":
                    messagebox.showwarning(APP_NAME, self.t("failed_list", **kw), parent=self.root)
                elif kind == "finished":
                    self._set_running(False)
        except queue.Empty:
            pass
        self._after_id = self.root.after(100, self._poll_events)

    def on_close(self):
        if self.worker and self.worker.is_alive():
            if not messagebox.askyesno(self.t("confirm_close_title"), self.t("confirm_close"),
                                       parent=self.root):
                return
            self.stop_flag.set()
            conv = self.converter
            if conv is not None:
                try:
                    conv.close()   # shut down the browser to interrupt the current file
                except Exception:
                    pass
        try:
            self.root.after_cancel(self._after_id)
        except (tk.TclError, ValueError):
            pass
        self.root.destroy()


def run_gui():
    # With pythonw on Windows there is no console; send output nowhere so print() can't fail
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    run_gui()
