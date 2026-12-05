"""GUI を起動せずに読み込み・集計・出力をテストする"""
import os, sys, tempfile
import numpy as np
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import histogram_app as h

vals = list(np.random.default_rng(0).normal(10, 0.5, 300))
assert h.parse_pasted("1.2\t3\n1,234\nabc\n5,6") == [1.2, 3.0, 1234.0, 5.0, 6.0]
w, lo, hi = h.nice_auto_range(vals)
cfg = dict(width=w, lower=lo, upper=hi, lsl=9.0, usl=11.5, title="テスト",
           xlabel="値", ylabel="度数", bar_color="#4472C4", edge_color="#FFFFFF",
           lsl_color="#C00000", usl_color="#C00000", line_style="--", show_stats=True)
d = tempfile.mkdtemp()
h.export_excel(os.path.join(d, "t.xlsx"), vals, cfg)
h.export_pptx(os.path.join(d, "t.pptx"), vals, cfg)
t = h.read_excel_tables(os.path.join(d, "t.xlsx"))
assert len(h.column_values(t["元データ"], 0, True)) == 300
print("smoke test OK")
