"""X Hashtag Profile Finder - free, open-source GUI (no API, no bearer token).

Run:  python app.py
"""
import datetime as dt
import json
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from exporters import CsvWriter, build_word_report
from scraper import NeedLogin, login_session, run_search

APP_DIR = os.path.dirname(os.path.abspath(__file__))
SETTINGS = os.path.join(APP_DIR, "settings.json")
PROFILE_ROOT = os.path.join(APP_DIR, "browser_profile")
DEFAULT_TEMPLATE = os.path.join(APP_DIR, "template.docx")
DEFAULT_OUT = os.path.join(APP_DIR, "output")


def open_path(path):
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("X Hashtag Profile Finder")
        self.geometry("1020x720")
        self.minsize(900, 640)
        self.q = queue.Queue()
        self.stop_event = threading.Event()
        self.worker = None
        self.rows = []
        self.run_dir = None
        self._build()
        self._load_settings()
        self.after(100, self._pump)

    # ------------------------------------------------------------------ UI
    def _build(self):
        pad = dict(padx=8, pady=4)
        main = ttk.Frame(self, padding=10)
        main.pack(fill="both", expand=True)

        box = ttk.LabelFrame(main, text="Search", padding=8)
        box.pack(fill="x")
        box.columnconfigure(1, weight=1)
        box.columnconfigure(3, weight=1)

        self.v_tag = tk.StringVar()
        self.v_max = tk.IntVar(value=25)
        self.v_mode = tk.StringVar(value="Latest")
        self.v_out = tk.StringVar(value=DEFAULT_OUT)
        self.v_tpl = tk.StringVar(value=DEFAULT_TEMPLATE)
        self.v_browser = tk.StringVar(value="auto")
        self.v_proxy = tk.StringVar()
        self.v_delay = tk.DoubleVar(value=2.0)
        self.v_imgw = tk.DoubleVar(value=1.9)
        self.v_headless = tk.BooleanVar(value=False)
        self.v_strict = tk.BooleanVar(value=True)
        self.v_unique = tk.BooleanVar(value=False)
        self.v_text = tk.BooleanVar(value=False)

        ttk.Label(box, text="Hashtag").grid(row=0, column=0, sticky="w", **pad)
        ttk.Entry(box, textvariable=self.v_tag).grid(row=0, column=1, sticky="ew", **pad)
        ttk.Label(box, text="Max posts").grid(row=0, column=2, sticky="e", **pad)
        ttk.Spinbox(box, from_=1, to=2000, textvariable=self.v_max, width=8).grid(
            row=0, column=3, sticky="w", **pad)

        ttk.Label(box, text="Tab").grid(row=1, column=0, sticky="w", **pad)
        ttk.Combobox(box, textvariable=self.v_mode, values=["Latest", "Top"],
                     state="readonly", width=10).grid(row=1, column=1, sticky="w", **pad)
        ttk.Label(box, text="Scroll delay (s)").grid(row=1, column=2, sticky="e", **pad)
        ttk.Spinbox(box, from_=0.5, to=10, increment=0.5, textvariable=self.v_delay,
                    width=8).grid(row=1, column=3, sticky="w", **pad)

        ttk.Label(box, text="Output folder").grid(row=2, column=0, sticky="w", **pad)
        ttk.Entry(box, textvariable=self.v_out).grid(row=2, column=1, columnspan=2, sticky="ew", **pad)
        ttk.Button(box, text="Browse…", command=lambda: self._browse_dir(self.v_out)).grid(
            row=2, column=3, sticky="w", **pad)

        ttk.Label(box, text="Word template").grid(row=3, column=0, sticky="w", **pad)
        ttk.Entry(box, textvariable=self.v_tpl).grid(row=3, column=1, columnspan=2, sticky="ew", **pad)
        ttk.Button(box, text="Browse…", command=self._browse_tpl).grid(
            row=3, column=3, sticky="w", **pad)

        opt = ttk.LabelFrame(main, text="Options", padding=8)
        opt.pack(fill="x", pady=(8, 0))
        ttk.Checkbutton(opt, text="Only posts that really contain the hashtag",
                        variable=self.v_strict).grid(row=0, column=0, sticky="w", padx=6)
        ttk.Checkbutton(opt, text="One row per account", variable=self.v_unique).grid(
            row=0, column=1, sticky="w", padx=6)
        ttk.Checkbutton(opt, text="Add post text under screenshot in Word",
                        variable=self.v_text).grid(row=0, column=2, sticky="w", padx=6)
        ttk.Checkbutton(opt, text="Hide browser (headless)", variable=self.v_headless).grid(
            row=1, column=0, sticky="w", padx=6, pady=(4, 0))
        ttk.Label(opt, text="Browser").grid(row=1, column=1, sticky="e", pady=(4, 0))
        ttk.Combobox(opt, textvariable=self.v_browser, width=10, state="readonly",
                     values=["auto", "chrome", "edge", "chromium"]).grid(
            row=1, column=2, sticky="w", padx=6, pady=(4, 0))
        ttk.Label(opt, text="Screenshot width in Word (in)").grid(
            row=2, column=0, sticky="w", padx=6, pady=(4, 0))
        ttk.Spinbox(opt, from_=1.0, to=4.0, increment=0.1, textvariable=self.v_imgw,
                    width=6).grid(row=2, column=1, sticky="w", padx=6, pady=(4, 0))
        ttk.Label(opt, text="Proxy (optional)").grid(row=2, column=2, sticky="e", pady=(4, 0))
        ttk.Entry(opt, textvariable=self.v_proxy, width=28).grid(
            row=2, column=3, sticky="w", padx=6, pady=(4, 0))

        btns = ttk.Frame(main)
        btns.pack(fill="x", pady=8)
        self.b_login = ttk.Button(btns, text="1. Login to X (one-time)", command=self._login)
        self.b_login.pack(side="left")
        self.b_start = ttk.Button(btns, text="2. Start search", command=self._start)
        self.b_start.pack(side="left", padx=6)
        self.b_stop = ttk.Button(btns, text="Stop", command=self._stop, state="disabled")
        self.b_stop.pack(side="left")
        self.b_open = ttk.Button(btns, text="Open output folder", command=self._open_out,
                                 state="disabled")
        self.b_open.pack(side="right")

        self.bar = ttk.Progressbar(main, mode="determinate")
        self.bar.pack(fill="x")

        paned = ttk.PanedWindow(main, orient="vertical")
        paned.pack(fill="both", expand=True, pady=(8, 0))

        cols = ("no", "name", "user", "url")
        tf = ttk.Frame(paned)
        self.tree = ttk.Treeview(tf, columns=cols, show="headings", height=8)
        for c, t, w in (("no", "S.No", 50), ("name", "Display name", 200),
                        ("user", "Username", 150), ("url", "Post URL", 520)):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor="w")
        sb = ttk.Scrollbar(tf, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.bind("<Double-1>", self._open_row)
        paned.add(tf, weight=3)

        lf = ttk.Frame(paned)
        self.log = tk.Text(lf, height=8, state="disabled", wrap="word")
        ls = ttk.Scrollbar(lf, command=self.log.yview)
        self.log.configure(yscrollcommand=ls.set)
        self.log.pack(side="left", fill="both", expand=True)
        ls.pack(side="right", fill="y")
        paned.add(lf, weight=1)

        self._log("Step 1: click 'Login to X', sign in, close the browser window. "
                  "Step 2: enter a hashtag and click 'Start search'. "
                  "Double-click a result row to open the post.")

    # ------------------------------------------------------------- helpers
    def _log(self, msg):
        self.log.configure(state="normal")
        self.log.insert("end", f"[{dt.datetime.now():%H:%M:%S}] {msg}\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _browse_dir(self, var):
        d = filedialog.askdirectory(initialdir=var.get() or APP_DIR)
        if d:
            var.set(d)

    def _browse_tpl(self):
        f = filedialog.askopenfilename(filetypes=[("Word", "*.docx")])
        if f:
            self.v_tpl.set(f)

    def _open_out(self):
        if self.run_dir and os.path.isdir(self.run_dir):
            open_path(self.run_dir)

    def _open_row(self, _e):
        sel = self.tree.selection()
        if sel:
            import webbrowser
            webbrowser.open(self.tree.item(sel[0], "values")[3])

    def _load_settings(self):
        try:
            with open(SETTINGS, encoding="utf-8") as f:
                s = json.load(f)
        except Exception:
            return
        for k, var in (("out", self.v_out), ("tpl", self.v_tpl), ("browser", self.v_browser),
                       ("proxy", self.v_proxy), ("mode", self.v_mode), ("max", self.v_max),
                       ("delay", self.v_delay), ("imgw", self.v_imgw),
                       ("headless", self.v_headless), ("strict", self.v_strict),
                       ("unique", self.v_unique), ("text", self.v_text)):
            if k in s:
                try:
                    var.set(s[k])
                except Exception:
                    pass

    def _save_settings(self):
        s = dict(out=self.v_out.get(), tpl=self.v_tpl.get(), browser=self.v_browser.get(),
                 proxy=self.v_proxy.get(), mode=self.v_mode.get(), max=self.v_max.get(),
                 delay=self.v_delay.get(), imgw=self.v_imgw.get(),
                 headless=self.v_headless.get(), strict=self.v_strict.get(),
                 unique=self.v_unique.get(), text=self.v_text.get())
        try:
            with open(SETTINGS, "w", encoding="utf-8") as f:
                json.dump(s, f, indent=2)
        except Exception:
            pass

    def _busy(self, busy):
        st = "disabled" if busy else "normal"
        self.b_login.configure(state=st)
        self.b_start.configure(state=st)
        self.b_stop.configure(state="normal" if busy else "disabled")

    # ------------------------------------------------------------- actions
    def _login(self):
        self._save_settings()
        self._busy(True)
        self.b_stop.configure(state="disabled")

        def work():
            try:
                login_session(PROFILE_ROOT, self.v_browser.get(), self.v_proxy.get().strip(),
                              lambda m: self.q.put(("log", m)))
            except Exception as e:
                self.q.put(("log", f"Login error: {e}"))
            self.q.put(("idle", None))

        threading.Thread(target=work, daemon=True).start()

    def _start(self):
        tag = self.v_tag.get().strip().lstrip("#")
        if not tag or not tag.replace("_", "").isalnum():
            messagebox.showwarning("Hashtag", "Enter a hashtag, e.g.  cybersecurity")
            return
        tpl = self.v_tpl.get().strip()
        if not os.path.exists(tpl):
            messagebox.showwarning("Template", "Word template not found:\n" + tpl)
            return
        try:
            mx = int(self.v_max.get())
        except Exception:
            messagebox.showwarning("Max posts", "Max posts must be a number.")
            return
        self._save_settings()

        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        self.run_dir = os.path.join(self.v_out.get(), f"{tag}_{stamp}")
        shots = os.path.join(self.run_dir, "screenshots")
        os.makedirs(shots, exist_ok=True)

        cfg = dict(
            hashtag=tag, max_posts=mx, mode="live" if self.v_mode.get() == "Latest" else "top",
            headless=self.v_headless.get(), strict=self.v_strict.get(),
            one_per_account=self.v_unique.get(), browser=self.v_browser.get(),
            proxy=self.v_proxy.get().strip(), scroll_delay=float(self.v_delay.get()),
            profile_root=PROFILE_ROOT, shots_dir=shots)
        word_opts = dict(template_path=tpl, image_width_in=float(self.v_imgw.get()),
                         include_text=self.v_text.get(), title=f"X report #{tag}")

        self.rows.clear()
        self.tree.delete(*self.tree.get_children())
        self.bar.configure(maximum=mx, value=0)
        self.stop_event.clear()
        self._busy(True)
        self.b_open.configure(state="normal")

        def work():
            csvw = CsvWriter(os.path.join(self.run_dir, "results.csv"))
            log = lambda m: self.q.put(("log", m))
            rows = []

            def on_row(r):
                rows.append(r)
                csvw.write(r)
                self.q.put(("row", r))

            try:
                n = run_search(cfg, log, on_row, lambda c, m: self.q.put(("prog", c)),
                               self.stop_event)
                log(f"Collected {n} post(s).")
            except NeedLogin as e:
                log(str(e))
            except Exception as e:
                log(f"ERROR: {e}")
            finally:
                csvw.close()
            if rows:
                try:
                    out = os.path.join(self.run_dir, f"report_{tag}.docx")
                    build_word_report(rows, out, **word_opts)
                    log(f"Word report: {out}")
                    log(f"CSV file:    {os.path.join(self.run_dir, 'results.csv')}")
                except Exception as e:
                    log(f"Word export failed: {e}")
            else:
                log("No rows collected - nothing exported.")
            self.q.put(("idle", None))

        self.worker = threading.Thread(target=work, daemon=True)
        self.worker.start()

    def _stop(self):
        self.stop_event.set()
        self._log("Stopping… (results so far will still be exported)")

    # -------------------------------------------------- thread -> UI pump
    def _pump(self):
        try:
            while True:
                kind, val = self.q.get_nowait()
                if kind == "log":
                    self._log(val)
                elif kind == "row":
                    self.rows.append(val)
                    self.tree.insert("", "end", values=(
                        val["s_no"], val["display_name"], "@" + val["username"], val["post_url"]))
                    self.tree.see(self.tree.get_children()[-1])
                elif kind == "prog":
                    self.bar.configure(value=val)
                elif kind == "idle":
                    self._busy(False)
        except queue.Empty:
            pass
        self.after(120, self._pump)


if __name__ == "__main__":
    App().mainloop()
