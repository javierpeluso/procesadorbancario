"""
Procesador de Archivos TXT Bancarios
GUI con tkinter — Banco Columbia / Galicia / Hipotecario
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os, json
from datetime import datetime
from processor import BankProcessor
from excel_generator import generate_excel
import sys
import os

# ─────────────────────────────────────────────────────────────────────────────
# CONFIGURACIÓN DE BANCOS Y SUBTIPOS
# ─────────────────────────────────────────────────────────────────────────────

BANK_CONFIG = {
    "Banco Columbia": {
        "color": "#003087",
        "subtypes": {
            "Visa": {
                "format":        "txt_fixed",
                "lead_id_start": 79,
                "lead_id_end":   92,
                "code_start":    129,
                "code_end":      132,
                "record_prefix": "1",
                "encoding":      "latin-1",
                "filetypes":     [("TXT", "*.txt"), ("Todos", "*.*")],
            },
            "Master": {
                "format":        "csv",
                "delimiter":     ";",
                "lead_id_col":   4,    # columna 5 (base 0)
                "code_col":      9,    # columna 10 (base 0)
                "row_type_col":  1,    # col que indica tipo de fila
                "row_type_val":  "2",  # valor que identifica filas de datos
                "encoding":      "latin-1",
                "filetypes":     [("CSV", "*.csv"), ("Todos", "*.*")],
            },
            "CBU": {
                "format":        "xlsx",
                "lead_id_col":   1,    # columna "ID" (base 0)
                "code_col":      12,   # columna "CÓDIGO RESULTADO" (base 0)
                "dedup_col":     4,    # columna "DOCUMENTO" — deduplicar por persona
                "accepted_code": "0",  # código Cobrado
                "skip_rows":     1,
                "sheet_index":   0,
                "filetypes":     [("Excel", "*.xlsx"), ("Todos", "*.*")],
            },
        }
    },
    "Banco Galicia": {
        "color": "#E4002B",
        "subtypes": {
            "Visa": {
                "format":        "txt_fixed",
                "lead_id_start": 79,
                "lead_id_end":   92,
                "code_start":    129,
                "code_end":      132,
                "record_prefix": "1",
                "encoding":      "latin-1",
                "filetypes":     [("TXT", "*.txt"), ("Todos", "*.*")],
            },
            "CBU": {
                "format":        "txt_fixed",  # ajustar cuando llegue el archivo
                "lead_id_start": 79,
                "lead_id_end":   92,
                "code_start":    129,
                "code_end":      132,
                "record_prefix": "1",
                "encoding":      "latin-1",
                "filetypes":     [("TXT", "*.txt"), ("CSV", "*.csv"), ("Todos", "*.*")],
            },
        }
    },
    "Banco Hipotecario": {
        "color": "#00843D",
        "subtypes": {
            "Visa": {
                "format":        "txt_fixed",
                "lead_id_start": 79,
                "lead_id_end":   92,
                "code_start":    129,
                "code_end":      132,
                "record_prefix": "1",
                "encoding":      "latin-1",
                "filetypes":     [("TXT", "*.txt"), ("Todos", "*.*")],
            },
        }
    },
}

if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

HISTORY_FILE = os.path.join(BASE_DIR, "lead_id_history.json")


def load_history():
    if os.path.exists(HISTORY_FILE):
        with open(HISTORY_FILE, "r") as f:
            return json.load(f)
    return {}

def save_history(history):
    with open(HISTORY_FILE, "w") as f:
        json.dump(history, f, indent=2)


# ─────────────────────────────────────────────────────────────────────────────

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Procesador Bancario")
        self.geometry("700x580")
        self.resizable(False, False)
        self.configure(bg="#F0F2F5")
        self.history = load_history()
        self._sel_bank    = tk.StringVar()
        self._sel_subtype = tk.StringVar()
        self._file_path   = tk.StringVar(value="(ningún archivo seleccionado)")
        self._period      = tk.StringVar(value=datetime.now().strftime("%m/%Y"))
        self._build_ui()

    def _build_ui(self):
        tk.Label(self, text="Procesador de Archivos Bancarios",
                 font=("Arial", 15, "bold"), bg="#F0F2F5",
                 fg="#1A1A2E").pack(pady=(18, 2))
        tk.Label(self, text="Seleccioná banco → tipo → archivo → período → Procesar",
                 font=("Arial", 9), bg="#F0F2F5", fg="#666").pack(pady=(0, 12))

        # Botones banco
        bf = tk.Frame(self, bg="#F0F2F5")
        bf.pack()
        self._bank_btns = {}
        for bank, cfg in BANK_CONFIG.items():
            b = tk.Button(bf, text=bank, font=("Arial", 10, "bold"),
                          bg=cfg["color"], fg="white",
                          activebackground=cfg["color"], activeforeground="white",
                          relief="flat", padx=14, pady=9, cursor="hand2",
                          command=lambda bk=bank: self._on_bank(bk))
            b.pack(side="left", padx=7)
            self._bank_btns[bank] = b

        # Frame subtipo
        self._sub_frame = tk.Frame(self, bg="#F0F2F5")
        self._sub_frame.pack(pady=10)
        self._sub_label = tk.Label(self._sub_frame, text="",
                                   font=("Arial", 9, "bold"),
                                   bg="#F0F2F5", fg="#333")
        self._sub_label.pack()
        self._sub_btn_row = tk.Frame(self._sub_frame, bg="#F0F2F5")
        self._sub_btn_row.pack()

        ttk.Separator(self, orient="horizontal").pack(fill="x", padx=36, pady=8)

        # Selección de archivo
        ff = tk.Frame(self, bg="#F0F2F5")
        ff.pack()
        tk.Label(ff, text="Archivo:", font=("Arial", 10),
                 bg="#F0F2F5").grid(row=0, column=0, sticky="e", padx=6)
        tk.Label(ff, textvariable=self._file_path, font=("Arial", 9),
                 bg="#F0F2F5", fg="#555", width=48, anchor="w").grid(row=0, column=1)
        tk.Button(ff, text="Examinar…", font=("Arial", 9),
                  bg="#DDDDDD", relief="flat", padx=8, pady=4, cursor="hand2",
                  command=self._browse).grid(row=0, column=2, padx=6)

        # Período
        pf = tk.Frame(self, bg="#F0F2F5")
        pf.pack(pady=6)
        tk.Label(pf, text="Período (MM/YYYY):", font=("Arial", 10),
                 bg="#F0F2F5").grid(row=0, column=0, sticky="e", padx=6)
        tk.Entry(pf, textvariable=self._period,
                 font=("Arial", 10), width=12).grid(row=0, column=1, sticky="w")

        # Historial info
        self._hist_label = tk.Label(self, text="", font=("Arial", 8),
                                    bg="#F0F2F5", fg="#888")
        self._hist_label.pack()

        # Log
        lf = tk.Frame(self, bg="#F0F2F5")
        lf.pack(padx=36, pady=4, fill="both", expand=True)
        tk.Label(lf, text="Log de ejecución:", font=("Arial", 9, "bold"),
                 bg="#F0F2F5", anchor="w").pack(anchor="w")
        self._log = tk.Text(lf, height=9, font=("Courier", 9),
                            bg="#1C1C1C", fg="#00FF88",
                            state="disabled", relief="flat", wrap="word")
        self._log.pack(fill="both", expand=True)

        # Botón procesar
        tk.Button(self, text="▶  Procesar y Generar Excel",
                  font=("Arial", 12, "bold"),
                  bg="#2D6A4F", fg="white",
                  activebackground="#1B4332", activeforeground="white",
                  relief="flat", padx=20, pady=10, cursor="hand2",
                  command=self._process).pack(pady=12)

    # ── Eventos ───────────────────────────────────────────────────────────────

    def _on_bank(self, bank):
        self._sel_bank.set(bank)
        self._sel_subtype.set("")
        self._file_path.set("(ningún archivo seleccionado)")
        self._log_msg(f"Banco: {bank}")

        for w in self._sub_btn_row.winfo_children():
            w.destroy()

        color    = BANK_CONFIG[bank]["color"]
        subtypes = list(BANK_CONFIG[bank]["subtypes"].keys())
        self._sub_label.config(text=f"Tipo de archivo ({bank}):")

        for st in subtypes:
            cfg = BANK_CONFIG[bank]["subtypes"][st]
            fmt_tag = {"txt_fixed": "TXT", "csv": "CSV", "xlsx": "XLSX"}.get(
                cfg.get("format", "txt_fixed"), "")
            label = f"{st}  [{fmt_tag}]"
            tk.Button(self._sub_btn_row, text=label, font=("Arial", 10),
                      bg=color, fg="white", activebackground=color,
                      relief="flat", padx=11, pady=6, cursor="hand2",
                      command=lambda s=st: self._on_subtype(s)).pack(side="left", padx=5)

        self._update_hist_label(bank)

    def _on_subtype(self, st):
        self._sel_subtype.set(st)
        bank = self._sel_bank.get()
        cfg  = BANK_CONFIG[bank]["subtypes"][st]
        fmt  = cfg.get("format", "txt_fixed")
        fmt_name = {"txt_fixed": "TXT", "csv": "CSV", "xlsx": "XLSX"}.get(fmt, fmt)
        self._log_msg(f"Subtipo: {st}  ({fmt_name})")

    def _browse(self):
        bank    = self._sel_bank.get()
        subtype = self._sel_subtype.get()
        ft = [("Todos", "*.*")]
        if bank and subtype:
            ft = BANK_CONFIG[bank]["subtypes"][subtype].get("filetypes", ft)
        p = filedialog.askopenfilename(title="Seleccionar archivo", filetypes=ft)
        if p:
            self._file_path.set(p)
            self._log_msg(f"Archivo: {os.path.basename(p)}")

    def _update_hist_label(self, bank):
        total = sum(
            len(self.history.get(f"{bank}|{st}", []))
            for st in BANK_CONFIG[bank]["subtypes"]
        )
        self._hist_label.config(
            text=f"Lead IDs en historial para {bank}: {total:,}"
        )

    def _process(self):
        bank    = self._sel_bank.get()
        subtype = self._sel_subtype.get()
        fpath   = self._file_path.get()
        period  = self._period.get().strip()

        if not bank:
            messagebox.showwarning("Falta", "Seleccioná un banco."); return
        if not subtype:
            messagebox.showwarning("Falta", "Seleccioná el tipo de archivo."); return
        if not os.path.isfile(fpath):
            messagebox.showwarning("Falta", "Seleccioná un archivo válido."); return
        if not period:
            messagebox.showwarning("Falta", "Ingresá el período (MM/YYYY)."); return

        self._log_msg(f"Procesando {bank} / {subtype} — {period}…")

        try:
            cfg  = BANK_CONFIG[bank]["subtypes"][subtype]
            proc = BankProcessor(bank, subtype, cfg, self.history, period)
            result = proc.process(fpath)
            save_history(self.history)

            tot = result["totals"]
            self._log_msg(
                f"✓  Total: {tot['total']:,} | "
                f"Stock antiguo: {tot['stock']:,} | "
                f"Altas nuevas: {tot['altas']:,}"
            )
            self._log_msg(f"   Lead IDs nuevos guardados: {len(result['nuevos_lead_ids']):,}")
            self._update_hist_label(bank)

            out = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx")],
                initialfile=(
                    f"Reporte_{bank.replace(' ','_')}_"
                    f"{subtype}_{period.replace('/','_')}.xlsx"
                )
            )
            if out:
                generate_excel(result, out, bank, subtype, period)
                self._log_msg(f"✓  Excel guardado: {os.path.basename(out)}")
                messagebox.showinfo("Listo", f"Excel generado exitosamente:\n{out}")

        except Exception as e:
            import traceback
            self._log_msg(f"ERROR: {e}")
            self._log_msg(traceback.format_exc())
            messagebox.showerror("Error", str(e))

    def _log_msg(self, msg):
        self._log.config(state="normal")
        ts = datetime.now().strftime("%H:%M:%S")
        self._log.insert("end", f"[{ts}] {msg}\n")
        self._log.see("end")
        self._log.config(state="disabled")


if __name__ == "__main__":
    app = App()
    app.mainloop()
