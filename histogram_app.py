# -*- coding: utf-8 -*-
"""
ヒストグラム作成ツール
  入力 : Excel からの貼り付け / Excel ファイル(.xlsx/.xlsm) / CSV ファイル
  出力 : Excel(.xlsx) / PowerPoint(.pptx)
  設定 : 区間幅・表示下限・表示上限・色・上下限規格線(LSL/USL)

必要ライブラリ:
  pip install matplotlib numpy openpyxl python-pptx
"""
import csv
import io
import math
import os
import re

import numpy as np
import matplotlib
matplotlib.use("TkAgg")
import matplotlib.pyplot as plt
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, colorchooser

# 日本語フォント(環境にあるものを順に使用)
plt.rcParams["font.family"] = [
    "Yu Gothic", "Meiryo", "MS Gothic", "Hiragino Sans",
    "Noto Sans CJK JP", "IPAexGothic", "DejaVu Sans",
]
plt.rcParams["axes.unicode_minus"] = False


# ======================================================================
# データ処理
# ======================================================================
def to_float(v):
    """セル値を数値に変換。変換できなければ None"""
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return None if (isinstance(v, float) and math.isnan(v)) else float(v)
    s = str(v).strip().replace(",", "").replace("，", "")
    if s == "":
        return None
    try:
        f = float(s)
        return None if math.isnan(f) else f
    except ValueError:
        return None


def parse_pasted(text):
    """貼り付けテキスト(タブ・改行・カンマ・空白区切り)から数値を抽出"""
    values = []
    for tok in re.split(r"[\t\r\n;\s]+", text):
        if tok == "":
            continue
        # 「1,234」のような桁区切りと「1,2,3」のようなカンマ区切りを区別
        if re.fullmatch(r"-?\d{1,3}(,\d{3})+(\.\d+)?", tok):
            f = to_float(tok)
            if f is not None:
                values.append(f)
            continue
        for t in tok.split(","):
            f = to_float(t)
            if f is not None:
                values.append(f)
    return values


def read_csv_table(path):
    """CSV を 2 次元リストで読み込む(UTF-8 / Shift-JIS 自動判定)"""
    for enc in ("utf-8-sig", "cp932", "utf-8"):
        try:
            with open(path, newline="", encoding=enc) as f:
                text = f.read()
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError("文字コードを判別できませんでした")
    try:
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",\t;")
    except csv.Error:
        dialect = csv.excel
    return [row for row in csv.reader(io.StringIO(text), dialect)]


def read_excel_tables(path):
    """Excel を {シート名: 2次元リスト} で読み込む"""
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True, read_only=True)
    tables = {}
    for ws in wb.worksheets:
        tables[ws.title] = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    return tables


def column_options(table):
    """列の選択肢を作る。1行目が文字列なら見出しとみなす"""
    if not table:
        return [], False
    ncol = max(len(r) for r in table)
    first = table[0] + [None] * (ncol - len(table[0]))
    has_header = any(v is not None and to_float(v) is None for v in first)
    opts = []
    for i in range(ncol):
        letter = col_letter(i)
        if has_header and first[i] not in (None, ""):
            opts.append(f"{letter}: {first[i]}")
        else:
            opts.append(f"{letter}列")
    return opts, has_header


def col_letter(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def column_values(table, col_idx, skip_header):
    rows = table[1:] if skip_header else table
    vals = []
    for r in rows:
        if col_idx < len(r):
            f = to_float(r[col_idx])
            if f is not None:
                vals.append(f)
    return vals


def nice_auto_range(values):
    """データからおおよその区間幅・下限・上限を決める"""
    v = np.asarray(values, float)
    lo, hi = float(v.min()), float(v.max())
    if hi == lo:
        hi = lo + 1.0
    nbins = max(5, min(30, int(round(math.sqrt(len(v))))))  # 平方根則
    raw = (hi - lo) / nbins
    mag = 10 ** math.floor(math.log10(raw))
    width = min((m * mag for m in (1, 2, 2.5, 5, 10) if m * mag >= raw), default=raw)
    lower = math.floor(lo / width) * width
    upper = math.ceil(hi / width) * width
    if upper <= hi:
        upper += width
    return clean(width), clean(lower), clean(upper)


def clean(x):
    return float(f"{x:.10g}")


def make_bins(lower, upper, width):
    n = int(math.ceil((upper - lower) / width - 1e-9))
    return np.array([clean(lower + i * width) for i in range(n + 1)])


def compute_stats(values, lsl=None, usl=None):
    v = np.asarray(values, float)
    st = {"n": len(v), "mean": v.mean(), "min": v.min(), "max": v.max(),
          "sd": v.std(ddof=1) if len(v) > 1 else float("nan")}
    sd = st["sd"]
    if sd and not math.isnan(sd) and sd > 0:
        cpu = (usl - st["mean"]) / (3 * sd) if usl is not None else None
        cpl = (st["mean"] - lsl) / (3 * sd) if lsl is not None else None
        if usl is not None and lsl is not None:
            st["Cp"] = (usl - lsl) / (6 * sd)
        cands = [c for c in (cpu, cpl) if c is not None]
        if cands:
            st["Cpk"] = min(cands)
    if lsl is not None:
        st["LSL未満"] = int((v < lsl).sum())
    if usl is not None:
        st["USL超"] = int((v > usl).sum())
    return st


def fmt(x):
    if isinstance(x, (int, np.integer)):
        return str(x)
    if x is None or (isinstance(x, float) and math.isnan(x)):
        return "-"
    return f"{x:.4g}"


def draw_histogram(fig, values, cfg):
    """fig 上にヒストグラムを描画。度数表 (edges, counts) と範囲外件数を返す"""
    fig.clear()
    ax = fig.add_subplot(111)
    v = np.asarray(values, float)
    edges = make_bins(cfg["lower"], cfg["upper"], cfg["width"])
    counts, _ = np.histogram(v, bins=edges)
    below = int((v < edges[0]).sum())
    above = int((v > edges[-1]).sum())

    ax.bar(edges[:-1], counts, width=np.diff(edges), align="edge",
           color=cfg["bar_color"], edgecolor=cfg["edge_color"], linewidth=0.8)

    ymax = max(counts.max() if len(counts) else 1, 1)
    for key, label in (("lsl", "LSL"), ("usl", "USL")):
        val = cfg.get(key)
        if val is not None:
            ax.axvline(val, color=cfg[key + "_color"], linestyle=cfg["line_style"],
                       linewidth=2)
            ax.text(val, 1.01, f"{label}={fmt(val)}", color=cfg[key + "_color"],
                    transform=ax.get_xaxis_transform(), ha="center", va="bottom",
                    fontsize=9, fontweight="bold")

    xmin = min([edges[0]] + [cfg[k] for k in ("lsl", "usl") if cfg.get(k) is not None])
    xmax = max([edges[-1]] + [cfg[k] for k in ("lsl", "usl") if cfg.get(k) is not None])
    pad = (xmax - xmin) * 0.03
    ax.set_xlim(xmin - pad, xmax + pad)
    ax.set_ylim(0, ymax * 1.1)
    ax.set_title(cfg["title"], pad=22)
    ax.set_xlabel(cfg["xlabel"])
    ax.set_ylabel(cfg["ylabel"])
    ax.grid(axis="y", alpha=0.3)
    ax.set_axisbelow(True)
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)

    if cfg.get("show_stats"):
        st = compute_stats(v, cfg.get("lsl"), cfg.get("usl"))
        lines = [f"n = {st['n']}", f"平均 = {fmt(st['mean'])}", f"σ = {fmt(st['sd'])}",
                 f"最小 = {fmt(st['min'])}", f"最大 = {fmt(st['max'])}"]
        for k in ("Cp", "Cpk"):
            if k in st:
                lines.append(f"{k} = {st[k]:.2f}")
        if below or above:
            lines.append(f"表示範囲外: 下{below} / 上{above}")
        ax.text(1.03, 1.0, "\n".join(lines), transform=ax.transAxes, ha="left",
                va="top", fontsize=9, linespacing=1.5,
                bbox=dict(boxstyle="round", fc="white", ec="#bbb"))
        fig.tight_layout(rect=(0, 0, 0.86, 1))
    else:
        fig.tight_layout()
    return edges, counts, below, above


# ======================================================================
# 出力
# ======================================================================
def render_png(values, cfg, dpi=200):
    fig = Figure(figsize=(8, 4.8), dpi=dpi)
    result = draw_histogram(fig, values, cfg)
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi)
    buf.seek(0)
    return buf, result


def export_excel(path, values, cfg):
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Font, PatternFill, Alignment

    png, (edges, counts, below, above) = render_png(values, cfg)
    st = compute_stats(values, cfg.get("lsl"), cfg.get("usl"))

    wb = Workbook()
    ws = wb.active
    ws.title = "ヒストグラム"
    head = Font(bold=True, color="FFFFFF")
    fill = PatternFill("solid", fgColor="44546A")

    ws["A1"] = cfg["title"] or "ヒストグラム"
    ws["A1"].font = Font(bold=True, size=14)
    ws.append([])
    ws.append(["区間下限", "区間上限", "度数"])
    for c in ws[3]:
        c.font, c.fill = head, fill
        c.alignment = Alignment(horizontal="center")
    if below:
        ws.append(["(下限未満)", edges[0], below])
    for lo, hi, c in zip(edges[:-1], edges[1:], counts):
        ws.append([float(lo), float(hi), int(c)])
    if above:
        ws.append([edges[-1], "(上限超)", above])
    ws.append(["合計", "", int(counts.sum()) + below + above])

    r = ws.max_row + 2
    ws.cell(r, 1, "統計量").font = Font(bold=True)
    items = [("n", st["n"]), ("平均", st["mean"]), ("標準偏差", st["sd"]),
             ("最小", st["min"]), ("最大", st["max"]),
             ("LSL", cfg.get("lsl")), ("USL", cfg.get("usl"))]
    for k in ("Cp", "Cpk", "LSL未満", "USL超"):
        if k in st:
            items.append((k, st[k]))
    for i, (k, val) in enumerate(items, start=1):
        ws.cell(r + i, 1, k)
        ws.cell(r + i, 2, "" if val is None else (float(val) if not isinstance(val, int) else val))

    for col, w in (("A", 12), ("B", 12), ("C", 10)):
        ws.column_dimensions[col].width = w
    img = XLImage(png)
    img.width, img.height = 800, 480
    ws.add_image(img, "E3")

    wd = wb.create_sheet("元データ")
    wd.append(["値"])
    wd["A1"].font = Font(bold=True)
    for x in values:
        wd.append([float(x)])
    wb.save(path)


def export_pptx(path, values, cfg):
    from pptx import Presentation
    from pptx.util import Inches, Pt

    png, _ = render_png(values, cfg)
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # 白紙

    tb = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12.3), Inches(0.8))
    p = tb.text_frame.paragraphs[0]
    p.text = cfg["title"] or "ヒストグラム"
    p.font.size, p.font.bold = Pt(28), True

    # 画像比率 8:4.8 を維持して中央に配置
    h = Inches(6.0)
    w = int(h * 8 / 4.8)
    left = int((prs.slide_width - w) / 2)
    slide.shapes.add_picture(png, left, Inches(1.2), width=w, height=h)
    prs.save(path)


# ======================================================================
# GUI
# ======================================================================
class ColorButton(ttk.Frame):
    def __init__(self, master, color, command=None):
        super().__init__(master)
        self.color = color
        self.command = command
        self.swatch = tk.Label(self, width=3, bg=color, relief="solid", bd=1)
        self.swatch.pack(side="left", padx=(0, 4))
        ttk.Button(self, text="選択…", width=6, command=self.pick).pack(side="left")
        self.swatch.bind("<Button-1>", lambda e: self.pick())

    def pick(self):
        c = colorchooser.askcolor(color=self.color, title="色を選択")[1]
        if c:
            self.color = c
            self.swatch.configure(bg=c)
            if self.command:
                self.command()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("ヒストグラム作成ツール")
        self.geometry("1280x800")
        self.minsize(1000, 650)
        self.values = []
        self.tables = {}          # ファイル読み込み時 {シート名: 2次元リスト}
        self._build()

    # ---------- レイアウト ----------
    def _build(self):
        pw = ttk.PanedWindow(self, orient="horizontal")
        pw.pack(fill="both", expand=True, padx=6, pady=6)

        left = ttk.Frame(pw, width=420)
        right = ttk.Frame(pw)
        pw.add(left, weight=0)
        pw.add(right, weight=1)

        self._build_input(left)
        self._build_settings(left)
        self._build_output(left)

        self.fig = Figure(figsize=(8, 4.8), dpi=100)
        self.canvas = FigureCanvasTkAgg(self.fig, master=right)
        self.canvas.get_tk_widget().pack(fill="both", expand=True)
        self.status = tk.StringVar(value="データを貼り付けるか、ファイルを読み込んでください")
        ttk.Label(right, textvariable=self.status, anchor="w").pack(fill="x")

    def _build_input(self, parent):
        f = ttk.LabelFrame(parent, text="① データ入力")
        f.pack(fill="both", expand=True, padx=4, pady=4)

        bar = ttk.Frame(f)
        bar.pack(fill="x", padx=4, pady=2)
        ttk.Button(bar, text="Excel / CSV を開く…", command=self.open_file).pack(side="left")
        ttk.Button(bar, text="クリップボードから貼付", command=self.paste_clip).pack(side="left", padx=4)
        ttk.Button(bar, text="クリア", command=self.clear_data).pack(side="left")

        sel = ttk.Frame(f)
        sel.pack(fill="x", padx=4, pady=2)
        ttk.Label(sel, text="シート").grid(row=0, column=0, sticky="w")
        self.sheet_cb = ttk.Combobox(sel, state="disabled", width=14)
        self.sheet_cb.grid(row=0, column=1, padx=2)
        self.sheet_cb.bind("<<ComboboxSelected>>", lambda e: self.on_sheet())
        ttk.Label(sel, text="列").grid(row=0, column=2, sticky="w", padx=(6, 0))
        self.col_cb = ttk.Combobox(sel, state="disabled", width=18)
        self.col_cb.grid(row=0, column=3, padx=2)
        self.col_cb.bind("<<ComboboxSelected>>", lambda e: self.on_column())
        self.file_lbl = ttk.Label(f, text="", foreground="#666")
        self.file_lbl.pack(fill="x", padx=4)

        ttk.Label(f, text="Excel のセルをコピーしてここに貼り付け (Ctrl+V)").pack(anchor="w", padx=4)
        tf = ttk.Frame(f)
        tf.pack(fill="both", expand=True, padx=4, pady=2)
        self.text = tk.Text(tf, height=8, width=40, undo=True)
        sb = ttk.Scrollbar(tf, command=self.text.yview)
        self.text.configure(yscrollcommand=sb.set)
        self.text.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.text.bind("<<Modified>>", self._on_text_modified)

    def _build_settings(self, parent):
        f = ttk.LabelFrame(parent, text="② 設定")
        f.pack(fill="x", padx=4, pady=4)
        self.vars = {}

        def entry(row, col, label, key, w=10, default=""):
            ttk.Label(f, text=label).grid(row=row, column=col, sticky="e", padx=2, pady=2)
            v = tk.StringVar(value=default)
            e = ttk.Entry(f, textvariable=v, width=w)
            e.grid(row=row, column=col + 1, sticky="w", padx=2, pady=2)
            e.bind("<Return>", lambda ev: self.redraw())
            e.bind("<FocusOut>", lambda ev: self.redraw())
            self.vars[key] = v

        entry(0, 0, "区間幅", "width")
        ttk.Button(f, text="自動設定", command=self.auto_range).grid(row=0, column=2, columnspan=2, sticky="w")
        entry(1, 0, "表示下限", "lower")
        entry(1, 2, "表示上限", "upper")
        entry(2, 0, "LSL(下限規格)", "lsl")
        entry(2, 2, "USL(上限規格)", "usl")
        entry(3, 0, "タイトル", "title", w=30, default="ヒストグラム")
        f.grid_slaves(row=3, column=1)[0].grid(columnspan=3, sticky="we")
        entry(4, 0, "X軸ラベル", "xlabel", default="値")
        entry(4, 2, "Y軸ラベル", "ylabel", default="度数")

        ttk.Label(f, text="棒の色").grid(row=5, column=0, sticky="e")
        self.bar_color = ColorButton(f, "#4472C4", self.redraw)
        self.bar_color.grid(row=5, column=1, sticky="w", pady=2)
        ttk.Label(f, text="枠線の色").grid(row=5, column=2, sticky="e")
        self.edge_color = ColorButton(f, "#FFFFFF", self.redraw)
        self.edge_color.grid(row=5, column=3, sticky="w", pady=2)
        ttk.Label(f, text="LSL線の色").grid(row=6, column=0, sticky="e")
        self.lsl_color = ColorButton(f, "#C00000", self.redraw)
        self.lsl_color.grid(row=6, column=1, sticky="w", pady=2)
        ttk.Label(f, text="USL線の色").grid(row=6, column=2, sticky="e")
        self.usl_color = ColorButton(f, "#C00000", self.redraw)
        self.usl_color.grid(row=6, column=3, sticky="w", pady=2)

        ttk.Label(f, text="規格線の種類").grid(row=7, column=0, sticky="e")
        self.line_style = tk.StringVar(value="破線")
        cb = ttk.Combobox(f, textvariable=self.line_style, values=["実線", "破線", "点線", "一点鎖線"],
                          state="readonly", width=8)
        cb.grid(row=7, column=1, sticky="w")
        cb.bind("<<ComboboxSelected>>", lambda e: self.redraw())
        self.show_stats = tk.BooleanVar(value=True)
        ttk.Checkbutton(f, text="統計量を表示", variable=self.show_stats,
                        command=self.redraw).grid(row=7, column=2, columnspan=2, sticky="w")
        ttk.Button(f, text="グラフ更新", command=self.redraw).grid(row=8, column=0, columnspan=4, sticky="we", pady=4)

    def _build_output(self, parent):
        f = ttk.LabelFrame(parent, text="③ 出力")
        f.pack(fill="x", padx=4, pady=4)
        self.out_fmt = tk.StringVar(value="excel")
        ttk.Radiobutton(f, text="Excel (.xlsx)", value="excel", variable=self.out_fmt).pack(side="left", padx=4)
        ttk.Radiobutton(f, text="PowerPoint (.pptx)", value="pptx", variable=self.out_fmt).pack(side="left", padx=4)
        ttk.Button(f, text="保存…", command=self.save).pack(side="right", padx=4, pady=4)

    # ---------- 入力 ----------
    def paste_clip(self):
        try:
            data = self.clipboard_get()
        except tk.TclError:
            messagebox.showwarning("貼り付け", "クリップボードにテキストがありません")
            return
        self._reset_file()
        self.text.delete("1.0", "end")
        self.text.insert("1.0", data)

    def clear_data(self):
        self._reset_file()
        self.text.delete("1.0", "end")

    def _reset_file(self):
        self.tables = {}
        self.sheet_cb.configure(values=[], state="disabled")
        self.sheet_cb.set("")
        self.col_cb.configure(values=[], state="disabled")
        self.col_cb.set("")
        self.file_lbl.configure(text="")

    def open_file(self):
        path = filedialog.askopenfilename(
            title="データファイルを開く",
            filetypes=[("Excel / CSV", "*.xlsx *.xlsm *.csv *.txt"),
                       ("Excel", "*.xlsx *.xlsm"), ("CSV", "*.csv *.txt"), ("すべて", "*.*")])
        if not path:
            return
        try:
            ext = os.path.splitext(path)[1].lower()
            if ext in (".xlsx", ".xlsm"):
                self.tables = read_excel_tables(path)
            elif ext == ".xls":
                raise ValueError("旧形式 .xls には未対応です。Excel で .xlsx に保存し直してください")
            else:
                self.tables = {"CSV": read_csv_table(path)}
        except Exception as e:
            messagebox.showerror("読み込みエラー", str(e))
            return
        self.file_lbl.configure(text=os.path.basename(path))
        sheets = list(self.tables)
        self.sheet_cb.configure(values=sheets, state="readonly" if len(sheets) > 1 else "disabled")
        self.sheet_cb.set(sheets[0])
        self.on_sheet()

    def on_sheet(self):
        table = self.tables.get(self.sheet_cb.get(), [])
        opts, self._has_header = column_options(table)
        self.col_cb.configure(values=opts, state="readonly")
        # 数値が最も多い列を初期選択
        best = max(range(len(opts)), key=lambda i: len(column_values(table, i, self._has_header)),
                   default=None)
        if best is None:
            self.col_cb.set("")
            return
        self.col_cb.current(best)
        self.on_column()

    def on_column(self):
        table = self.tables.get(self.sheet_cb.get(), [])
        idx = self.col_cb.current()
        vals = column_values(table, idx, self._has_header)
        self.text.delete("1.0", "end")
        self.text.insert("1.0", "\n".join(f"{v:g}" for v in vals))

    def _on_text_modified(self, _):
        if not self.text.edit_modified():
            return
        self.text.edit_modified(False)
        if hasattr(self, "_after"):
            self.after_cancel(self._after)
        self._after = self.after(400, self._load_values)

    def _load_values(self):
        new = parse_pasted(self.text.get("1.0", "end"))
        first = not self.values
        self.values = new
        if new and (first or not self.vars["width"].get().strip()):
            self.auto_range()
        else:
            self.redraw()

    # ---------- 設定 ----------
    def auto_range(self):
        if not self.values:
            return
        w, lo, hi = nice_auto_range(self.values)
        self.vars["width"].set(f"{w:g}")
        self.vars["lower"].set(f"{lo:g}")
        self.vars["upper"].set(f"{hi:g}")
        self.redraw()

    def get_cfg(self, quiet=False):
        def num(key, required=False):
            s = self.vars[key].get().strip()
            if s == "":
                if required:
                    raise ValueError(f"{key} が未入力です")
                return None
            f = to_float(s)
            if f is None:
                raise ValueError(f"数値ではありません: {s}")
            return f

        width, lower, upper = num("width", True), num("lower", True), num("upper", True)
        if width <= 0:
            raise ValueError("区間幅は 0 より大きくしてください")
        if upper <= lower:
            raise ValueError("表示上限は表示下限より大きくしてください")
        if (upper - lower) / width > 1000:
            raise ValueError("区間数が多すぎます(1000以下にしてください)")
        styles = {"実線": "-", "破線": "--", "点線": ":", "一点鎖線": "-."}
        return dict(
            width=width, lower=lower, upper=upper, lsl=num("lsl"), usl=num("usl"),
            title=self.vars["title"].get(), xlabel=self.vars["xlabel"].get(),
            ylabel=self.vars["ylabel"].get(),
            bar_color=self.bar_color.color, edge_color=self.edge_color.color,
            lsl_color=self.lsl_color.color, usl_color=self.usl_color.color,
            line_style=styles[self.line_style.get()], show_stats=self.show_stats.get(),
        )

    def redraw(self):
        if not self.values:
            self.fig.clear()
            self.canvas.draw_idle()
            self.status.set("数値データがありません")
            return
        try:
            cfg = self.get_cfg()
        except ValueError as e:
            self.status.set(f"⚠ {e}")
            return
        _, counts, below, above = draw_histogram(self.fig, self.values, cfg)
        self.canvas.draw_idle()
        msg = f"データ数 {len(self.values)} / 区間数 {len(counts)}"
        if below or above:
            msg += f" / 表示範囲外: 下限未満 {below}件, 上限超 {above}件"
        self.status.set(msg)

    # ---------- 出力 ----------
    def save(self):
        if not self.values:
            messagebox.showwarning("保存", "データがありません")
            return
        try:
            cfg = self.get_cfg()
        except ValueError as e:
            messagebox.showerror("設定エラー", str(e))
            return
        if self.out_fmt.get() == "excel":
            ext, ft, func = ".xlsx", [("Excel", "*.xlsx")], export_excel
        else:
            ext, ft, func = ".pptx", [("PowerPoint", "*.pptx")], export_pptx
        name = (cfg["title"] or "histogram").strip() + ext
        path = filedialog.asksaveasfilename(defaultextension=ext, filetypes=ft, initialfile=name)
        if not path:
            return
        try:
            func(path, self.values, cfg)
        except PermissionError:
            messagebox.showerror("保存エラー", "ファイルが開かれている可能性があります。閉じてから再度保存してください")
            return
        except Exception as e:
            messagebox.showerror("保存エラー", str(e))
            return
        if messagebox.askyesno("保存完了", f"保存しました:\n{path}\n\nファイルを開きますか？"):
            try:
                os.startfile(path)  # Windows
            except AttributeError:
                import subprocess, sys
                subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", path])


def _log_path():
    import sys, tempfile
    base = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__))
    for d in (base, tempfile.gettempdir()):
        try:
            p = os.path.join(d, "HistogramTool_error.log")
            open(p, "a").close()
            return p
        except OSError:
            continue
    return None


def main():
    import sys, traceback
    try:
        app = App()
        # 動作確認用: 起動して数秒後に自動終了し OK を書き出す
        if os.environ.get("HISTOGRAM_SELFTEST"):
            def done():
                with open(os.environ["HISTOGRAM_SELFTEST"], "w") as f:
                    f.write("OK")
                app.destroy()
            app.after(3000, done)
        app.mainloop()
    except Exception:
        msg = traceback.format_exc()
        p = _log_path()
        if p:
            with open(p, "a", encoding="utf-8") as f:
                f.write(msg + "\n")
        try:
            r = tk.Tk(); r.withdraw()
            messagebox.showerror("起動エラー", f"起動に失敗しました。\n\n{msg[-800:]}\n\nログ: {p}")
            r.destroy()
        except Exception:
            pass
        sys.exit(1)


if __name__ == "__main__":
    main()
