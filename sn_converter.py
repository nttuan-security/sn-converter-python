# -*- coding: utf-8 -*-
"""
SN Converter — desktop GUI app (Tkinter).
Convert Excel/CSV/TSV/TXT → CSV chuẩn cho WebNow Warranty plugin.
Cross-platform: Windows + macOS.
"""
import os
import re
import csv
import json
import base64
import io
import sys
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    from openpyxl import load_workbook
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ============ Constants ============
APP_NAME = "SN Converter"
APP_VERSION = "1.0.0"

COLOR_RED = "#e20015"
COLOR_RED_DARK = "#b8000e"
COLOR_GREEN = "#079b29"
COLOR_GREEN_DARK = "#056f1e"
COLOR_BLACK = "#111111"
COLOR_WHITE = "#ffffff"
COLOR_BG = "#ffffff"
COLOR_BG_SOFT = "#f5f5f5"
COLOR_BORDER = "#d0d0d0"
COLOR_TEXT_MUTE = "#555555"

FONT_FAMILY = "Segoe UI" if sys.platform == "win32" else "Helvetica"

SERIAL_REGEX = re.compile(r"^[A-Za-z0-9-]{6,20}$")
H_SERIAL = {"serial", "sn", "serialnumber", "soseri", "maseri", "noseri"}
H_SKU = {"sku", "model", "product", "productname", "sanpham", "masp", "code"}
H_DATE = {"date", "expiry", "warrantyexpiry", "ngayhethan", "hanbaohanh", "expirydate"}
H_MFG = {"mfg", "mfgdate", "ngaysanxuat", "thangnamsanxuat", "manufacturingdate"}
H_DESC = {"productdescription", "description"}

HISTORY_MAX = 20


def history_path():
    base = os.path.expanduser("~")
    folder = os.path.join(base, ".sn_converter")
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, "history.json")


# ============ Parsers ============
def norm_header(s):
    if s is None:
        return ""
    return re.sub(r"[^a-z0-9]", "", str(s).lower()).strip()


def looks_like_serial(v):
    if v is None:
        return False
    return bool(SERIAL_REGEX.match(str(v).strip()))


def parse_xlsx(path):
    if not HAS_OPENPYXL:
        raise RuntimeError("openpyxl không cài đặt. Chạy: pip install openpyxl")
    wb = load_workbook(path, data_only=True)
    rows_out = []
    seen = set()
    for sname in wb.sheetnames:
        ws = wb[sname]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        header = rows[0]
        sn_cols, sku_cols, date_cols, mfg_cols = [], [], [], []
        desc_for_col = {}
        cur_desc = None
        for i, h in enumerate(header):
            if h is None:
                continue
            raw = str(h).strip()
            n = norm_header(raw)
            if n in H_DESC or raw.lower().startswith("product description"):
                cur_desc = i
            elif n in H_SERIAL:
                sn_cols.append(i)
                desc_for_col[i] = cur_desc
            elif n in H_SKU:
                sku_cols.append(i)
            elif n in H_DATE:
                date_cols.append(i)
            elif n in H_MFG:
                mfg_cols.append(i)

        if sn_cols:
            for sn_col in sn_cols:
                desc_col = desc_for_col.get(sn_col)
                sku_top = ""
                if desc_col is not None and len(rows) > 1 and desc_col < len(rows[1]):
                    v = rows[1][desc_col]
                    if v:
                        sku_top = str(v).replace("\n", " ").split(",")[0].strip()
                for r in rows[1:]:
                    if not r or sn_col >= len(r):
                        continue
                    if not looks_like_serial(r[sn_col]):
                        continue
                    s = str(r[sn_col]).strip()
                    if s in seen:
                        continue
                    seen.add(s)
                    sku_row = ""
                    for sc in sku_cols:
                        if sc < len(r) and r[sc]:
                            sku_row = str(r[sc]).strip()
                            break
                    date_row = ""
                    for dc in date_cols:
                        if dc < len(r) and r[dc]:
                            date_row = str(r[dc]).strip()
                            break
                    mfg_row = ""
                    for mc in mfg_cols:
                        if mc < len(r) and r[mc]:
                            mfg_row = str(r[mc]).strip()
                            break
                    rows_out.append((s, sku_row or sku_top, date_row, mfg_row))
            continue

        # No headers detected — scan all cells
        ncols = max((len(r) for r in rows if r), default=0)
        sku_score = [0] * ncols
        for r in rows:
            if not r:
                continue
            for c, v in enumerate(r):
                if v is None:
                    continue
                s = str(v).strip()
                if 3 <= len(s) <= 40 and re.search(r"[A-Za-z]", s) and not looks_like_serial(s):
                    sku_score[c] += 1
        best_sku = max(range(ncols), key=lambda c: sku_score[c]) if ncols else -1
        for r in rows:
            if not r:
                continue
            for c, v in enumerate(r):
                if not looks_like_serial(v):
                    continue
                s = str(v).strip()
                if s in seen:
                    continue
                seen.add(s)
                sku = ""
                if best_sku >= 0 and best_sku < len(r) and r[best_sku]:
                    sku = str(r[best_sku]).strip()
                rows_out.append((s, sku, "", ""))
    return rows_out


def parse_delimited(path, delim):
    rows_out = []
    seen = set()
    with open(path, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.reader(f, delimiter=delim)
        rows = list(reader)
    if not rows:
        return rows_out
    header = rows[0]
    s_idx = k_idx = d_idx = m_idx = -1
    for i, h in enumerate(header):
        n = norm_header(h)
        if n in H_SERIAL and s_idx < 0:
            s_idx = i
        elif n in H_SKU and k_idx < 0:
            k_idx = i
        elif n in H_DATE and d_idx < 0:
            d_idx = i
        elif n in H_MFG and m_idx < 0:
            m_idx = i
    if s_idx < 0 and len(header) == 1:
        s_idx = 0
    if s_idx < 0:
        score = [0] * len(header)
        for r in rows[1:]:
            for c, v in enumerate(r):
                if c < len(score) and looks_like_serial(v):
                    score[c] += 1
        if max(score, default=0) > 0:
            s_idx = score.index(max(score))
    if s_idx < 0:
        return rows_out
    start = 0 if looks_like_serial(header[s_idx]) else 1
    for r in rows[start:]:
        if s_idx >= len(r):
            continue
        s = str(r[s_idx]).strip()
        if not looks_like_serial(s):
            continue
        if s in seen:
            continue
        seen.add(s)
        sku = str(r[k_idx]).strip() if 0 <= k_idx < len(r) else ""
        date = str(r[d_idx]).strip() if 0 <= d_idx < len(r) else ""
        mfg = str(r[m_idx]).strip() if 0 <= m_idx < len(r) else ""
        rows_out.append((s, sku, date, mfg))
    return rows_out


def parse_txt(path):
    rows_out = []
    seen = set()
    with open(path, "r", encoding="utf-8-sig") as f:
        for line in f:
            for tok in re.split(r"[\s,;]+", line.strip()):
                if not looks_like_serial(tok):
                    continue
                if tok in seen:
                    continue
                seen.add(tok)
                rows_out.append((tok, "", "", ""))
    return rows_out


def parse_file(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xls", ".xlsm"):
        return parse_xlsx(path)
    elif ext == ".csv":
        return parse_delimited(path, ",")
    elif ext == ".tsv":
        return parse_delimited(path, "\t")
    elif ext == ".txt":
        return parse_txt(path)
    else:
        try:
            return parse_delimited(path, ",")
        except Exception:
            return parse_txt(path)


def build_csv(rows, mfg_mode, manual_mfg):
    out = io.StringIO()
    w = csv.writer(out)
    w.writerow(["Serial", "SKU", "Date", "MFG"])
    for serial, sku, date, mfg_file in rows:
        if mfg_mode == "manual":
            mfg = manual_mfg or mfg_file
        else:
            mfg = mfg_file or manual_mfg
        w.writerow([serial, sku, date, mfg])
    return "﻿" + out.getvalue()


# ============ GUI ============
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_NAME} {APP_VERSION}")
        self.geometry("1100x720")
        self.minsize(900, 600)
        self.configure(bg=COLOR_BG)

        self.current_file = None
        self.current_rows = []
        self.current_csv_text = ""

        self._setup_styles()
        self._build_ui()
        self._refresh_history()

    # ----- Styles -----
    def _setup_styles(self):
        style = ttk.Style()
        if sys.platform == "darwin":
            style.theme_use("aqua")
        else:
            try:
                style.theme_use("clam")
            except tk.TclError:
                pass

        style.configure(
            "Red.TButton",
            background=COLOR_RED,
            foreground=COLOR_WHITE,
            font=(FONT_FAMILY, 11, "bold"),
            padding=(20, 10),
            relief="flat",
            borderwidth=0,
        )
        style.map(
            "Red.TButton",
            background=[("active", COLOR_RED_DARK), ("disabled", "#999999")],
        )
        style.configure(
            "Green.TButton",
            background=COLOR_GREEN,
            foreground=COLOR_WHITE,
            font=(FONT_FAMILY, 11, "bold"),
            padding=(20, 10),
            relief="flat",
            borderwidth=0,
        )
        style.map(
            "Green.TButton",
            background=[("active", COLOR_GREEN_DARK), ("disabled", "#999999")],
        )
        style.configure(
            "Outline.TButton",
            background=COLOR_WHITE,
            foreground=COLOR_BLACK,
            font=(FONT_FAMILY, 10),
            padding=(16, 8),
            relief="solid",
            borderwidth=1,
        )
        style.map(
            "Outline.TButton",
            background=[("active", COLOR_BG_SOFT)],
        )
        style.configure(
            "Tiny.TButton",
            font=(FONT_FAMILY, 9),
            padding=(6, 3),
        )

    # ----- Layout -----
    def _build_ui(self):
        # Main + sidebar grid
        self.grid_columnconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=0, minsize=320)
        self.grid_rowconfigure(0, weight=1)

        main = tk.Frame(self, bg=COLOR_BG)
        main.grid(row=0, column=0, sticky="nsew", padx=24, pady=20)

        sidebar = tk.Frame(self, bg=COLOR_BG_SOFT, width=320)
        sidebar.grid(row=0, column=1, sticky="nsew")
        sidebar.grid_propagate(False)

        # Header
        tk.Label(main, text="SN CONVERTER", font=(FONT_FAMILY, 18, "bold"),
                 fg=COLOR_BLACK, bg=COLOR_BG, anchor="w").pack(fill="x")
        tk.Label(main, text="Excel / CSV / TSV / TXT → CSV chuẩn cho WebNow Warranty",
                 font=(FONT_FAMILY, 10), fg=COLOR_TEXT_MUTE, bg=COLOR_BG, anchor="w").pack(fill="x")
        # Red underline
        tk.Frame(main, bg=COLOR_RED, height=2).pack(fill="x", pady=(10, 18))

        # === Step 1: File ===
        self._section_label(main, "BƯỚC 1 · FILE ĐẦU VÀO")
        file_frame = tk.Frame(main, bg=COLOR_BG_SOFT, highlightbackground=COLOR_BORDER,
                              highlightthickness=2, padx=20, pady=20)
        file_frame.pack(fill="x", pady=(0, 16))
        ttk.Button(file_frame, text="Chọn file...", style="Red.TButton",
                   command=self._on_choose_file).pack(side="left")
        self.file_label = tk.Label(file_frame, text="Chưa chọn file", fg=COLOR_TEXT_MUTE,
                                    bg=COLOR_BG_SOFT, font=(FONT_FAMILY, 10), anchor="w")
        self.file_label.pack(side="left", padx=(14, 0), fill="x", expand=True)

        # === Step 2: MFG ===
        self._section_label(main, "BƯỚC 2 · NGÀY SẢN XUẤT")
        self.mfg_mode = tk.StringVar(value="file")
        mode_frame = tk.Frame(main, bg=COLOR_BG)
        mode_frame.pack(fill="x", pady=(0, 6))
        tk.Radiobutton(mode_frame, text="Lấy từ file (cột MFG/Date)",
                       variable=self.mfg_mode, value="file",
                       bg=COLOR_BG, fg=COLOR_BLACK, selectcolor=COLOR_WHITE,
                       font=(FONT_FAMILY, 10), command=self._update_mfg_form).pack(side="left", padx=(0, 20))
        tk.Radiobutton(mode_frame, text="Tự nhập cho cả lô",
                       variable=self.mfg_mode, value="manual",
                       bg=COLOR_BG, fg=COLOR_BLACK, selectcolor=COLOR_WHITE,
                       font=(FONT_FAMILY, 10), command=self._update_mfg_form).pack(side="left")

        self.mfg_form = tk.Frame(main, bg=COLOR_BG)
        self.mfg_form.pack(fill="x", pady=(0, 8))
        tk.Label(self.mfg_form, text="Tháng:", bg=COLOR_BG, fg=COLOR_TEXT_MUTE,
                 font=(FONT_FAMILY, 10)).pack(side="left")
        self.month_var = tk.StringVar()
        ttk.Combobox(self.mfg_form, textvariable=self.month_var, width=5,
                     values=[f"{m:02d}" for m in range(1, 13)], state="readonly").pack(side="left", padx=(6, 14))
        tk.Label(self.mfg_form, text="Năm:", bg=COLOR_BG, fg=COLOR_TEXT_MUTE,
                 font=(FONT_FAMILY, 10)).pack(side="left")
        self.year_var = tk.StringVar(value=str(datetime.now().year))
        years = [str(y) for y in range(datetime.now().year + 1, datetime.now().year - 7, -1)]
        ttk.Combobox(self.mfg_form, textvariable=self.year_var, width=7,
                     values=years, state="readonly").pack(side="left", padx=(6, 14))
        tk.Label(self.mfg_form, text="→", bg=COLOR_BG, fg=COLOR_TEXT_MUTE).pack(side="left")
        self.mfg_preview = tk.Label(self.mfg_form, text="—", bg=COLOR_WHITE, fg=COLOR_BLACK,
                                     font=(FONT_FAMILY, 10, "bold"), padx=10, pady=4,
                                     highlightbackground=COLOR_BORDER, highlightthickness=1)
        self.mfg_preview.pack(side="left", padx=(6, 0))
        self.month_var.trace_add("write", lambda *a: self._update_preview())
        self.year_var.trace_add("write", lambda *a: self._update_preview())
        self._update_mfg_form()

        # === Action buttons ===
        action_frame = tk.Frame(main, bg=COLOR_BG)
        action_frame.pack(fill="x", pady=(8, 14))
        self.convert_btn = ttk.Button(action_frame, text="CONVERT", style="Green.TButton",
                                       command=self._on_convert, state="disabled")
        self.convert_btn.pack(side="left", padx=(0, 10))
        ttk.Button(action_frame, text="Làm mới", style="Outline.TButton",
                   command=self._on_refresh).pack(side="left")

        # === Result ===
        self.result_frame = tk.Frame(main, bg=COLOR_BG)
        self.result_frame.pack(fill="both", expand=True, pady=(8, 0))
        self.result_text = tk.Text(self.result_frame, wrap="word", height=12,
                                    bg=COLOR_BG_SOFT, fg=COLOR_BLACK, font=(FONT_FAMILY, 10),
                                    borderwidth=0, padx=14, pady=12, state="disabled")
        self.result_text.pack(fill="both", expand=True)

        self.result_actions = tk.Frame(main, bg=COLOR_BG)
        # populated when result available

        # === Sidebar (history) ===
        tk.Label(sidebar, text="LỊCH SỬ CONVERT", font=(FONT_FAMILY, 11, "bold"),
                 fg=COLOR_TEXT_MUTE, bg=COLOR_BG_SOFT).pack(anchor="w", padx=16, pady=(20, 8))

        self.history_canvas = tk.Canvas(sidebar, bg=COLOR_BG_SOFT, highlightthickness=0)
        self.history_scrollbar = ttk.Scrollbar(sidebar, orient="vertical", command=self.history_canvas.yview)
        self.history_inner = tk.Frame(self.history_canvas, bg=COLOR_BG_SOFT)
        self.history_inner.bind("<Configure>",
                                 lambda e: self.history_canvas.configure(scrollregion=self.history_canvas.bbox("all")))
        self.history_canvas.create_window((0, 0), window=self.history_inner, anchor="nw")
        self.history_canvas.configure(yscrollcommand=self.history_scrollbar.set)
        self.history_canvas.pack(side="left", fill="both", expand=True, padx=(10, 0), pady=(0, 10))
        self.history_scrollbar.pack(side="right", fill="y", pady=(0, 10))

        ttk.Button(sidebar, text="Xóa toàn bộ lịch sử", style="Outline.TButton",
                   command=self._clear_history).pack(fill="x", padx=16, pady=(0, 16))

    def _section_label(self, parent, text):
        tk.Label(parent, text=text, font=(FONT_FAMILY, 9, "bold"),
                 fg=COLOR_TEXT_MUTE, bg=COLOR_BG, anchor="w").pack(fill="x", pady=(0, 6))

    # ----- Event handlers -----
    def _update_mfg_form(self):
        state = "normal" if self.mfg_mode.get() == "manual" else "disabled"
        for child in self.mfg_form.winfo_children():
            try:
                child.configure(state=state)
            except tk.TclError:
                pass
        if state == "disabled":
            self.mfg_preview.configure(fg=COLOR_TEXT_MUTE)
        else:
            self.mfg_preview.configure(fg=COLOR_BLACK)

    def _update_preview(self):
        m = self.month_var.get()
        y = self.year_var.get()
        v = f"{m}/{y}" if m and y else "—"
        self.mfg_preview.configure(text=v)

    def _on_choose_file(self):
        path = filedialog.askopenfilename(
            title="Chọn file SN",
            filetypes=[
                ("All supported", "*.xlsx *.xls *.xlsm *.csv *.tsv *.txt"),
                ("Excel", "*.xlsx *.xls *.xlsm"),
                ("CSV", "*.csv"),
                ("TSV", "*.tsv"),
                ("Text", "*.txt"),
            ],
        )
        if not path:
            return
        self.current_file = path
        self.file_label.configure(text=os.path.basename(path), fg=COLOR_BLACK)
        self.convert_btn.configure(state="normal")

    def _on_convert(self):
        if not self.current_file:
            messagebox.showwarning(APP_NAME, "Chưa chọn file đầu vào.")
            return
        try:
            rows = parse_file(self.current_file)
        except Exception as e:
            messagebox.showerror(APP_NAME, f"Lỗi đọc file:\n{e}")
            return
        if not rows:
            self._show_result("❌ Không tìm thấy serial nào trong file.\nKiểm tra lại format.",
                              is_error=True)
            return

        mfg_mode = self.mfg_mode.get()
        manual_mfg = ""
        if mfg_mode == "manual" and self.month_var.get() and self.year_var.get():
            manual_mfg = f"{self.month_var.get()}/{self.year_var.get()}"

        csv_text = build_csv(rows, mfg_mode, manual_mfg)

        # Stats
        by_sku = {}
        for s, sku, _, _ in rows:
            k = sku or "(không có SKU)"
            by_sku[k] = by_sku.get(k, 0) + 1
        sku_lines = "\n".join(f"  • {sku}: {n}" for sku, n in sorted(by_sku.items(), key=lambda x: -x[1]))

        msg = (
            f"✓ Đã convert {len(rows)} serial từ {os.path.basename(self.current_file)}\n\n"
            f"  • Tổng SN: {len(rows)}\n"
            f"  • SKU khác nhau: {len(by_sku)}\n"
            f"  • MFG mode: {'Tự nhập (' + manual_mfg + ')' if mfg_mode == 'manual' else 'Lấy từ file'}\n\n"
            f"Phân bố theo SKU:\n{sku_lines}\n\n"
            f"Preview 5 dòng đầu:\n"
        )
        for i, (s, sku, date, mfg_file) in enumerate(rows[:5], 1):
            final_mfg = manual_mfg or mfg_file if mfg_mode == "manual" else mfg_file or manual_mfg
            msg += f"  {i}. {s} | {sku or '—'} | {date or '—'} | {final_mfg or '—'}\n"
        if len(rows) > 5:
            msg += f"  … và {len(rows) - 5} dòng nữa\n"

        self._show_result(msg, is_error=False)
        self.current_rows = rows
        self.current_csv_text = csv_text
        self._populate_result_actions(rows, csv_text, by_sku)

        # Save to history
        self._save_history(os.path.basename(self.current_file), len(rows), len(by_sku),
                           mfg_mode, manual_mfg, csv_text)

    def _show_result(self, msg, is_error=False):
        self.result_text.configure(state="normal")
        self.result_text.delete("1.0", "end")
        self.result_text.insert("1.0", msg)
        self.result_text.configure(state="disabled",
                                    fg=COLOR_RED if is_error else COLOR_BLACK)

    def _populate_result_actions(self, rows, csv_text, by_sku):
        for w in self.result_actions.winfo_children():
            w.destroy()
        self.result_actions.pack_forget()
        self.result_actions.pack(fill="x", pady=(8, 0))

        ttk.Button(self.result_actions, text="Lưu CSV...", style="Green.TButton",
                   command=lambda: self._save_csv(csv_text)).pack(side="left", padx=(0, 10))
        ttk.Button(self.result_actions, text="Copy CSV", style="Outline.TButton",
                   command=lambda: self._copy_clipboard(csv_text)).pack(side="left")

    def _save_csv(self, csv_text):
        default_name = (os.path.splitext(os.path.basename(self.current_file))[0]
                        + "-converted.csv") if self.current_file else "converted.csv"
        path = filedialog.asksaveasfilename(
            title="Lưu file CSV",
            defaultextension=".csv",
            initialfile=default_name,
            filetypes=[("CSV", "*.csv")],
        )
        if not path:
            return
        with open(path, "w", encoding="utf-8", newline="") as f:
            f.write(csv_text)
        messagebox.showinfo(APP_NAME, f"Đã lưu:\n{path}")

    def _copy_clipboard(self, text):
        self.clipboard_clear()
        self.clipboard_append(text)
        self.update()
        messagebox.showinfo(APP_NAME, "Đã copy CSV vào clipboard.")

    def _on_refresh(self):
        self.current_file = None
        self.current_rows = []
        self.current_csv_text = ""
        self.file_label.configure(text="Chưa chọn file", fg=COLOR_TEXT_MUTE)
        self.convert_btn.configure(state="disabled")
        self.mfg_mode.set("file")
        self.month_var.set("")
        self.year_var.set(str(datetime.now().year))
        self._update_mfg_form()
        self._update_preview()
        self.result_text.configure(state="normal")
        self.result_text.delete("1.0", "end")
        self.result_text.configure(state="disabled")
        for w in self.result_actions.winfo_children():
            w.destroy()
        self.result_actions.pack_forget()

    # ----- History -----
    def _read_history(self):
        try:
            with open(history_path(), "r", encoding="utf-8") as f:
                return json.load(f)
        except (FileNotFoundError, json.JSONDecodeError):
            return []

    def _write_history(self, items):
        with open(history_path(), "w", encoding="utf-8") as f:
            json.dump(items[:HISTORY_MAX], f, ensure_ascii=False)

    def _save_history(self, file_name, n_rows, n_skus, mfg_mode, manual_mfg, csv_text):
        items = self._read_history()
        items.insert(0, {
            "fileName": file_name,
            "rows": n_rows,
            "skus": n_skus,
            "mfgMode": mfg_mode,
            "manualMfg": manual_mfg,
            "timestamp": datetime.now().isoformat(),
            "csvBase64": base64.b64encode(csv_text.encode("utf-8")).decode("ascii"),
        })
        self._write_history(items)
        self._refresh_history()

    def _refresh_history(self):
        for w in self.history_inner.winfo_children():
            w.destroy()
        items = self._read_history()
        if not items:
            tk.Label(self.history_inner, text="Chưa có lịch sử", fg=COLOR_TEXT_MUTE,
                     bg=COLOR_BG_SOFT, font=(FONT_FAMILY, 10, "italic"),
                     padx=16, pady=20).pack(fill="x")
            return
        for i, h in enumerate(items):
            card = tk.Frame(self.history_inner, bg=COLOR_WHITE,
                            highlightbackground=COLOR_BORDER, highlightthickness=1)
            card.pack(fill="x", pady=4, padx=4)
            tk.Label(card, text=h.get("fileName", ""), bg=COLOR_WHITE, fg=COLOR_BLACK,
                     font=(FONT_FAMILY, 10, "bold"), anchor="w", wraplength=270,
                     justify="left").pack(fill="x", padx=10, pady=(8, 2))
            meta = (f"{self._fmt_time(h.get('timestamp', ''))} · "
                    f"{h.get('rows', 0)} SN · {h.get('skus', 0)} SKU · "
                    f"MFG {h.get('mfgMode', '')}")
            tk.Label(card, text=meta, bg=COLOR_WHITE, fg=COLOR_TEXT_MUTE,
                     font=(FONT_FAMILY, 9), anchor="w").pack(fill="x", padx=10)
            btns = tk.Frame(card, bg=COLOR_WHITE)
            btns.pack(fill="x", padx=10, pady=(4, 8))
            ttk.Button(btns, text="Tải lại", style="Tiny.TButton",
                       command=lambda idx=i: self._redownload(idx)).pack(side="left", padx=(0, 4))
            ttk.Button(btns, text="Xóa", style="Tiny.TButton",
                       command=lambda idx=i: self._delete_history(idx)).pack(side="left")

    def _fmt_time(self, iso):
        try:
            dt = datetime.fromisoformat(iso)
            return dt.strftime("%d/%m %H:%M")
        except Exception:
            return iso

    def _redownload(self, idx):
        items = self._read_history()
        if idx >= len(items):
            return
        h = items[idx]
        csv_text = base64.b64decode(h["csvBase64"]).decode("utf-8")
        default_name = h.get("fileName", "converted").rsplit(".", 1)[0] + "-converted.csv"
        path = filedialog.asksaveasfilename(
            title="Lưu file CSV",
            defaultextension=".csv",
            initialfile=default_name,
            filetypes=[("CSV", "*.csv")],
        )
        if not path:
            return
        with open(path, "w", encoding="utf-8", newline="") as f:
            f.write(csv_text)
        messagebox.showinfo(APP_NAME, f"Đã lưu:\n{path}")

    def _delete_history(self, idx):
        items = self._read_history()
        if idx < len(items):
            del items[idx]
            self._write_history(items)
            self._refresh_history()

    def _clear_history(self):
        if not messagebox.askyesno(APP_NAME, "Xóa toàn bộ lịch sử?"):
            return
        self._write_history([])
        self._refresh_history()


if __name__ == "__main__":
    app = App()
    app.mainloop()
