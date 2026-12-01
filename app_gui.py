"""営業リスト クレンジングツール（Tkinter GUI）"""
import os
import queue
import sys
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import clean_list
import make_sample_data

BASE_DIR = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
FONT = "Yu Gothic UI"
BG, CARD, ACCENT, TEXT = "#f4f6fa", "#ffffff", "#1f4e78", "#1f2937"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("営業リスト クレンジングツール")
        self.geometry("820x700")
        self.minsize(720, 620)
        self.configure(bg=BG)
        self.q = queue.Queue()
        self.output_path = None
        self._style()
        self._build()
        self.after(100, self._poll)

    def _style(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure("TFrame", background=BG)
        s.configure("Card.TFrame", background=CARD)
        s.configure("TLabel", background=CARD, foreground=TEXT, font=(FONT, 10))
        s.configure("Title.TLabel", background=BG, font=(FONT, 16, "bold"))
        s.configure("Sub.TLabel", background=BG, font=(FONT, 9), foreground="#6b7280")
        s.configure("Num.TLabel", background=CARD, font=(FONT, 24, "bold"), foreground=ACCENT)
        s.configure("Cap.TLabel", background=CARD, font=(FONT, 9), foreground="#6b7280")
        s.configure("TButton", font=(FONT, 10), padding=(12, 7))
        s.configure("Accent.TButton", background=ACCENT, foreground="white", font=(FONT, 10, "bold"))
        s.map("Accent.TButton", background=[("active", "#163a59"), ("disabled", "#9db4c7")])

    def _build(self):
        head = ttk.Frame(self, padding=(20, 16, 20, 4))
        head.pack(fill="x")
        ttk.Label(head, text="営業リスト クレンジングツール", style="Title.TLabel").pack(anchor="w")
        ttk.Label(head, text="表記ゆれ・重複・欠損のある会社リストを、納品用Excelに整えます", style="Sub.TLabel").pack(anchor="w")

        card = ttk.Frame(self, style="Card.TFrame", padding=16)
        card.pack(fill="x", padx=20, pady=10)
        card.columnconfigure(1, weight=1)
        self.infile = tk.StringVar(value=str(BASE_DIR / "raw_companies.csv"))
        self.outname = tk.StringVar(value="cleaned_sales_list")

        ttk.Label(card, text="入力ファイル").grid(row=0, column=0, sticky="w", pady=6, padx=(0, 12))
        ttk.Entry(card, textvariable=self.infile, font=(FONT, 10)).grid(row=0, column=1, sticky="ew", pady=6)
        ttk.Button(card, text="CSV / Excelファイルを選択", command=self.choose).grid(row=0, column=2, padx=(8, 0))
        ttk.Button(card, text="テスト用ダミーCSVを生成", command=self.make_sample).grid(row=1, column=1, sticky="w", pady=2)
        ttk.Label(card, text="出力ファイル名").grid(row=2, column=0, sticky="w", pady=6, padx=(0, 12))
        ttk.Entry(card, textvariable=self.outname, font=(FONT, 10), width=30).grid(row=2, column=1, sticky="w", pady=6)
        ttk.Label(card, text=".xlsx は自動で付きます", style="Cap.TLabel").grid(row=2, column=1, sticky="e")

        bar = ttk.Frame(self, padding=(20, 0))
        bar.pack(fill="x")
        self.btn_run = ttk.Button(bar, text="▶ クレンジング実行", style="Accent.TButton", command=self.start)
        self.btn_run.pack(side="left")
        self.btn_open = ttk.Button(bar, text="出力ファイルを開く", command=self.open_output, state="disabled")
        self.btn_open.pack(side="left", padx=8)
        self.status = ttk.Label(bar, text="待機中", style="Sub.TLabel")
        self.status.pack(side="right")

        sumrow = ttk.Frame(self, padding=(20, 12, 20, 0))
        sumrow.pack(fill="x")
        self.vals = {}
        for i, key in enumerate(["元データ件数", "重複削除数", "有効リスト件数", "要確認件数"]):
            sumrow.columnconfigure(i, weight=1, uniform="s")
            c = ttk.Frame(sumrow, style="Card.TFrame", padding=(12, 10))
            c.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 6, 0))
            v = tk.StringVar(value="-")
            self.vals[key] = v
            ttk.Label(c, textvariable=v, style="Num.TLabel").pack(anchor="w")
            ttk.Label(c, text=key, style="Cap.TLabel").pack(anchor="w")

        box = ttk.Frame(self, padding=(20, 12, 20, 16))
        box.pack(fill="both", expand=True)
        self.logbox = tk.Text(box, font=("Consolas", 10), bg="#111827", fg="#d1d5db", relief="flat",
                              state="disabled", wrap="word", padx=10, pady=8)
        sb = ttk.Scrollbar(box, command=self.logbox.yview)
        self.logbox.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.logbox.pack(side="left", fill="both", expand=True)
        self.log("準備完了。ファイルを選んで「クレンジング実行」を押してください。")

    # ログ・結果はキュー経由でメインスレッドが更新する
    def log(self, msg):
        self.q.put(("log", f"[{datetime.now():%H:%M:%S}] {msg}"))

    def _poll(self):
        try:
            while True:
                kind, val = self.q.get_nowait()
                if kind == "log":
                    self.logbox.configure(state="normal")
                    self.logbox.insert("end", val + "\n")
                    self.logbox.see("end")
                    self.logbox.configure(state="disabled")
                elif kind == "summary":
                    for k, v in self.vals.items():
                        v.set(str(val.get(k, "-")))
                elif kind == "done":
                    self._finish(*val)
        except queue.Empty:
            pass
        self.after(100, self._poll)

    # 操作
    def choose(self):
        path = filedialog.askopenfilename(
            title="入力ファイルを選択", initialdir=str(BASE_DIR),
            filetypes=[("CSV / Excel", "*.csv *.xlsx *.xlsm *.xls"), ("すべてのファイル", "*.*")])
        if path:
            self.infile.set(path)

    def make_sample(self):
        path = BASE_DIR / "raw_companies.csv"
        try:
            make_sample_data.main(path)
        except PermissionError:
            return messagebox.showerror("保存エラー", "raw_companies.csv を閉じてから再実行してください。")
        self.infile.set(str(path))
        self.log(f"ダミーCSVを生成しました: {path}（30件）")

    def start(self):
        src = self.infile.get().strip()
        if not os.path.isfile(src):
            return messagebox.showwarning("入力エラー", "入力ファイルが見つかりません。ファイルを選択してください。")
        name = clean_list_safe_name(self.outname.get())
        out = BASE_DIR / name
        self.btn_run.configure(state="disabled")
        self.status.configure(text="処理中…")
        for v in self.vals.values():
            v.set("-")
        threading.Thread(target=self._run, args=(src, out), daemon=True).start()

    def _run(self, src, out):
        ok = False
        try:
            s = clean_list.run(src, out, self.log)
            self.q.put(("summary", s))
            self.log(f"✔ 完了: {out}")
            ok = True
        except PermissionError:
            self.log("× 保存できません。同名のExcelファイルを閉じてから再実行してください。")
        except ValueError as e:
            self.log(f"× {e}")
        except Exception as e:
            self.log(f"× エラー: {e}")
        finally:
            self.q.put(("done", (ok, out)))

    def _finish(self, ok, out):
        self.btn_run.configure(state="normal")
        self.status.configure(text="完了" if ok else "エラー")
        if ok:
            self.output_path = out
            self.btn_open.configure(state="normal")
            if messagebox.askyesno("完了", "クレンジングが完了しました。\nExcelファイルを開きますか？"):
                self.open_output()

    def open_output(self):
        if self.output_path and Path(self.output_path).exists():
            os.startfile(self.output_path)


def clean_list_safe_name(name):
    import re
    name = re.sub(r'[\\/:*?"<>|]', "_", name.strip()) or "cleaned_sales_list"
    return name if name.lower().endswith(".xlsx") else name + ".xlsx"


if __name__ == "__main__":
    App().mainloop()
