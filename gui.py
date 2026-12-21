"""
Grafické rozhraní pro převod výsledků z Elevienu do výsledkové listiny.
Spouští se přes spustit.sh (ten při prvním spuštění vše potřebné nainstaluje).
"""
import json
import os
import queue
import subprocess
import sys
import threading
import traceback
from contextlib import redirect_stdout
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import openpyxl

import convert_results as cr

APP_TITLE = "Převod výsledků z Elevienu"
CONFIG_PATH = Path.home() / ".config" / "prevod-vysledku" / "nastaveni.json"

VAULT_OPTIONS = {
    "Automaticky (podle dat)": "auto",
    "Lepší z pokusů": "best",
    "Průměr pokusů": "avg",
    "První pokus": "first",
}


# ------------------------------------------------------------------------------
# Pomocné funkce
# ------------------------------------------------------------------------------

def load_config():
    try:
        return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_config(cfg):
    try:
        CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
        CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def looks_like_elevien(path):
    """True, pokud soubor vypadá jako export z Elevienu (má listy nářadí / víceboje)."""
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        names = wb.sheetnames
        wb.close()
    except Exception:
        return None
    return sum(1 for n in names if cr.classify_sheet(n)) >= 3


def open_path(path):
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # noqa
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except Exception as e:
        messagebox.showerror(APP_TITLE, f"Nepodařilo se otevřít:\n{path}\n\n{e}")


class QueueWriter:
    """Přesměrování print() z převodu do okna s průběhem."""
    def __init__(self, q):
        self.q = q

    def write(self, text):
        if text:
            self.q.put(("log", text))

    def flush(self):
        pass


# ------------------------------------------------------------------------------
# Okno aplikace
# ------------------------------------------------------------------------------

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.minsize(640, 520)
        self.cfg = load_config()
        self.q = queue.Queue()
        self.worker = None
        self.output_auto = True       # název výstupu se odvozuje automaticky, dokud ho uživatel nezmění

        style = ttk.Style(self)
        if "clam" in style.theme_names():
            style.theme_use("clam")
        style.configure("Big.TButton", font=("TkDefaultFont", 12, "bold"), padding=(18, 10))
        style.configure("Hint.TLabel", foreground="#666666")

        self.var_input = tk.StringVar()
        self.var_template = tk.StringVar()
        self.var_output = tk.StringVar()
        self.var_vault = tk.StringVar(value=self.cfg.get("vault_label", "Automaticky (podle dat)"))
        self.var_team_auto = tk.BooleanVar(value=self.cfg.get("team_auto", True))
        self.var_team_count = tk.IntVar(value=self.cfg.get("team_count", 3))
        self.var_regex = tk.StringVar(value=self.cfg.get("category_regex", r"U\d+"))
        self.var_team_kw = tk.StringVar(value=self.cfg.get("team_keyword", "druzstv"))
        self.var_show_adv = tk.BooleanVar(value=False)

        self._build()
        self.after(100, self._poll_queue)

    # --- rozložení -----------------------------------------------------------
    def _build(self):
        pad = {"padx": 12, "pady": 4}
        root = ttk.Frame(self, padding=8)
        root.pack(fill="both", expand=True)
        root.columnconfigure(1, weight=1)

        ttk.Label(root, text=APP_TITLE, font=("TkDefaultFont", 14, "bold")).grid(
            row=0, column=0, columnspan=3, sticky="w", padx=12, pady=(4, 10))

        self._file_row(root, 1, "1. Výsledky z Elevienu:", self.var_input, self._pick_input,
                       "Export výsledků ze systému Elevien (.xlsx)")
        self._file_row(root, 3, "2. Šablona listiny:", self.var_template, self._pick_template,
                       "Prázdná výsledková listina s přihlášenými (.xlsx)")
        self._file_row(root, 5, "3. Uložit výsledek jako:", self.var_output, self._pick_output,
                       "Vyplní se samo, můžete změnit")

        # pokročilé
        adv_toggle = ttk.Checkbutton(root, text="Pokročilé nastavení", variable=self.var_show_adv,
                                     command=self._toggle_adv)
        adv_toggle.grid(row=7, column=0, columnspan=3, sticky="w", padx=12, pady=(10, 0))

        self.adv = ttk.Frame(root, padding=(24, 4, 12, 4))
        self.adv.columnconfigure(1, weight=1)
        ttk.Label(self.adv, text="Přeskok:").grid(row=0, column=0, sticky="w", pady=2)
        ttk.Combobox(self.adv, textvariable=self.var_vault, values=list(VAULT_OPTIONS),
                     state="readonly", width=26).grid(row=0, column=1, sticky="w", pady=2)

        ttk.Label(self.adv, text="Bodovaní v družstvu:").grid(row=1, column=0, sticky="w", pady=2)
        tc = ttk.Frame(self.adv)
        tc.grid(row=1, column=1, sticky="w", pady=2)
        ttk.Checkbutton(tc, text="automaticky z Elevienu", variable=self.var_team_auto,
                        command=self._toggle_team).pack(side="left")
        self.spin_team = ttk.Spinbox(tc, from_=1, to=10, width=4, textvariable=self.var_team_count)
        self.spin_team.pack(side="left", padx=(10, 0))
        ttk.Label(tc, text="nejlepších známek na nářadí").pack(side="left", padx=(6, 0))

        ttk.Label(self.adv, text="Označení kategorií:").grid(row=2, column=0, sticky="w", pady=2)
        ttk.Entry(self.adv, textvariable=self.var_regex, width=28).grid(row=2, column=1, sticky="w", pady=2)
        ttk.Label(self.adv, text="List družstev obsahuje:").grid(row=3, column=0, sticky="w", pady=2)
        ttk.Entry(self.adv, textvariable=self.var_team_kw, width=28).grid(row=3, column=1, sticky="w", pady=2)
        self._toggle_team()

        # tlačítka
        btns = ttk.Frame(root)
        btns.grid(row=9, column=0, columnspan=3, sticky="ew", padx=12, pady=(12, 6))
        self.btn_run = ttk.Button(btns, text="Převést", style="Big.TButton", command=self._run)
        self.btn_run.pack(side="left")
        self.btn_open = ttk.Button(btns, text="Otevřít výsledek", state="disabled",
                                   command=lambda: open_path(self.var_output.get()))
        self.btn_open.pack(side="left", padx=(12, 0))
        self.btn_folder = ttk.Button(btns, text="Otevřít složku", state="disabled",
                                     command=lambda: open_path(str(Path(self.var_output.get()).parent)))
        self.btn_folder.pack(side="left", padx=(8, 0))

        self.progress = ttk.Progressbar(root, mode="indeterminate")
        self.progress.grid(row=10, column=0, columnspan=3, sticky="ew", padx=12, pady=(2, 6))

        # průběh
        log_frame = ttk.Frame(root)
        log_frame.grid(row=11, column=0, columnspan=3, sticky="nsew", padx=12, pady=(0, 6))
        root.rowconfigure(11, weight=1)
        self.log = tk.Text(log_frame, height=10, wrap="word", state="disabled",
                           font=("TkFixedFont", 9), relief="solid", borderwidth=1)
        sb = ttk.Scrollbar(log_frame, command=self.log.yview)
        self.log.configure(yscrollcommand=sb.set)
        self.log.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.log.tag_configure("ok", foreground="#1a7f37")
        self.log.tag_configure("err", foreground="#c62828")

        # legenda barev
        legend = ttk.Frame(root)
        legend.grid(row=12, column=0, columnspan=3, sticky="w", padx=12, pady=(0, 4))
        for color, text in (("#FFF2CC", "chybí ve výsledcích"),
                            ("#FFC7CE", "navíc / mimo družstvo"),
                            ("#FF9999", "nesouhlasí s Elevienem"),
                            ("#F4B183", "ev. č. nedohledáno")):
            tk.Label(legend, bg=color, width=2, relief="solid", borderwidth=1).pack(side="left")
            ttk.Label(legend, text=text).pack(side="left", padx=(4, 14))

        self._log("Vyberte oba soubory a klikněte na Převést.\n")

    def _file_row(self, parent, row, label, var, command, hint):
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", padx=12, pady=(6, 0))
        e = ttk.Entry(parent, textvariable=var)
        e.grid(row=row, column=1, sticky="ew", pady=(6, 0))
        ttk.Button(parent, text="Vybrat…", command=command).grid(row=row, column=2, padx=12, pady=(6, 0))
        ttk.Label(parent, text=hint, style="Hint.TLabel").grid(row=row + 1, column=1, sticky="w")

    def _toggle_adv(self):
        if self.var_show_adv.get():
            self.adv.grid(row=8, column=0, columnspan=3, sticky="ew")
        else:
            self.adv.grid_remove()

    def _toggle_team(self):
        self.spin_team.configure(state="disabled" if self.var_team_auto.get() else "normal")

    # --- výběr souborů -------------------------------------------------------
    def _ask_open(self, title):
        path = filedialog.askopenfilename(
            title=title, initialdir=self.cfg.get("last_dir", str(Path.home())),
            filetypes=[("Excel", "*.xlsx"), ("Všechny soubory", "*.*")])
        if path:
            self.cfg["last_dir"] = str(Path(path).parent)
        return path

    def _pick_input(self):
        p = self._ask_open("Vyberte výsledky z Elevienu")
        if p:
            self.var_input.set(p)
            self._update_output_name()

    def _pick_template(self):
        p = self._ask_open("Vyberte šablonu výsledkové listiny")
        if p:
            self.var_template.set(p)
            self._update_output_name()

    def _pick_output(self):
        cur = self.var_output.get()
        p = filedialog.asksaveasfilename(
            title="Uložit výsledek jako", defaultextension=".xlsx",
            initialdir=str(Path(cur).parent) if cur else self.cfg.get("last_dir", str(Path.home())),
            initialfile=Path(cur).name if cur else "vysledky_vyplneno.xlsx",
            filetypes=[("Excel", "*.xlsx")])
        if p:
            self.var_output.set(p)
            self.output_auto = False

    def _update_output_name(self):
        if not self.output_auto:
            return
        base = self.var_template.get() or self.var_input.get()
        if base:
            b = Path(base)
            self.var_output.set(str(b.with_name(f"{b.stem}_vyplneno.xlsx")))

    # --- průběh --------------------------------------------------------------
    def _log(self, text, tag=None):
        self.log.configure(state="normal")
        self.log.insert("end", text, tag)
        self.log.see("end")
        self.log.configure(state="disabled")

    def _poll_queue(self):
        try:
            while True:
                kind, payload = self.q.get_nowait()
                if kind == "log":
                    self._log(payload)
                elif kind == "done":
                    self._finish(ok=True)
                elif kind == "error":
                    self._log("\n" + payload + "\n", "err")
                    self._finish(ok=False, message=payload.strip().splitlines()[-1])
        except queue.Empty:
            pass
        self.after(100, self._poll_queue)

    def _finish(self, ok, message=""):
        self.progress.stop()
        self.btn_run.configure(state="normal")
        if ok:
            self._log("\nHotovo. Výsledek je uložen.\n", "ok")
            self.btn_open.configure(state="normal")
            self.btn_folder.configure(state="normal")
        else:
            messagebox.showerror(APP_TITLE, f"Převod se nepodařil:\n\n{message}")

    # --- spuštění převodu ----------------------------------------------------
    def _run(self):
        inp, tpl, out = (self.var_input.get().strip(), self.var_template.get().strip(),
                         self.var_output.get().strip())
        for label, p in (("výsledky z Elevienu", inp), ("šablonu", tpl)):
            if not p:
                messagebox.showwarning(APP_TITLE, f"Vyberte prosím {label}.")
                return
            if not Path(p).is_file():
                messagebox.showwarning(APP_TITLE, f"Soubor neexistuje:\n{p}")
                return
        if not out:
            messagebox.showwarning(APP_TITLE, "Zadejte, kam se má výsledek uložit.")
            return

        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

        # soubory zaměněné? -> prohodit automaticky
        if looks_like_elevien(inp) is False and looks_like_elevien(tpl):
            inp, tpl = tpl, inp
            self.var_input.set(inp)
            self.var_template.set(tpl)
            self._update_output_name()
            out = self.var_output.get().strip()
            self._log("Soubory byly zaměněné – automaticky jsem je prohodil.\n")

        if Path(out).resolve() in (Path(inp).resolve(), Path(tpl).resolve()):
            messagebox.showwarning(APP_TITLE, "Výsledek nesmí přepsat vstupní soubor. Zvolte jiný název.")
            return
        if Path(out).exists() and not messagebox.askyesno(
                APP_TITLE, f"Soubor už existuje:\n{out}\n\nPřepsat?"):
            return

        vault = VAULT_OPTIONS.get(self.var_vault.get(), "auto")
        team_count = None if self.var_team_auto.get() else int(self.var_team_count.get())
        regex = self.var_regex.get().strip() or r"U\d+"
        team_kw = self.var_team_kw.get().strip() or "druzstv"

        self.cfg.update({"vault_label": self.var_vault.get(), "team_auto": self.var_team_auto.get(),
                         "team_count": int(self.var_team_count.get()), "category_regex": regex,
                         "team_keyword": team_kw})
        save_config(self.cfg)

        self.btn_run.configure(state="disabled")
        self.btn_open.configure(state="disabled")
        self.btn_folder.configure(state="disabled")
        self.progress.start(12)

        def work():
            try:
                with redirect_stdout(QueueWriter(self.q)):
                    cr.process_excel(inp, tpl, out, vault_mode=vault, team_count=team_count,
                                     category_regex=regex, team_keyword=team_kw)
                self.q.put(("done", None))
            except SystemExit as e:
                self.q.put(("error", str(e)))
            except PermissionError:
                self.q.put(("error", f"Nelze zapsat soubor {out}.\nNení otevřený v jiném programu?"))
            except Exception:
                self.q.put(("error", traceback.format_exc()))

        self.worker = threading.Thread(target=work, daemon=True)
        self.worker.start()


if __name__ == "__main__":
    App().mainloop()
