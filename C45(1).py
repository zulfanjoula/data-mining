"""
Algoritma C4.5 (perhitungan Entropy & Gain) -> hasil dicetak di terminal
dan ditulis ke Excel dengan format seperti PERHITUNGAN_C45.xlsx.

Cara pakai:
    pip install pandas openpyxl matplotlib
    python C45.py

Input : DATA_C45.xlsx            (sheet "Dataset", kolom terakhir = target)
Output: PERHITUNGAN_C45_HASIL.xlsx (sheet Dataset, Perhitungan, Pohon Keputusan)
        pohon_keputusan.png          (gambar pohon keputusan)
"""
import math

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

INPUT_XLSX = "DATA_C45.xlsx"
OUTPUT_XLSX = "PERHITUNGAN_C45_HASIL.xlsx"
SHEET_DATA = "Dataset"


# ----------------------------------------------------------------------
# 1. Baca data
# ----------------------------------------------------------------------
def _norm(v):
    # TRUE/FALSE di Excel terbaca sebagai bool -> jadikan teks "TRUE"/"FALSE"
    if isinstance(v, bool):
        return str(v).upper()
    return str(v).strip()


df = pd.read_excel(INPUT_XLSX, sheet_name=SHEET_DATA).dropna(how="all")
df = df.astype(object).apply(lambda col: col.map(_norm))

TARGET = df.columns[-1]                       # kolom terakhir = kelas (Play)
ATTRS = list(df.columns[:-1])                 # atribut (Outlook, Temperature, ...)
CLASSES = sorted(df[TARGET].unique(), reverse=True)   # ['yes', 'no']
assert len(CLASSES) == 2, "Layout Excel mengikuti template: tepat 2 kelas (Yes/No)"


# ----------------------------------------------------------------------
# 2. Perhitungan C4.5
# ----------------------------------------------------------------------
def entropy(counts):
    n = sum(counts)
    return abs(-sum((c / n) * math.log2(c / n) for c in counts if c > 0)) if n else 0.0


def class_counts(sub):
    return [int((sub[TARGET] == c).sum()) for c in CLASSES]


def gain_table(sub, attr):
    total_entropy = entropy(class_counts(sub))
    rows, remainder = [], 0.0
    for v in sub[attr].unique():
        s = sub[sub[attr] == v]
        cc = class_counts(s)
        e = entropy(cc)
        w = len(s) / len(sub)                  # Si/S
        rows.append(dict(value=v, n=len(s), counts=cc, entropy=e, ratio=w, gain=w * e))
        remainder += w * e
    gain = total_entropy - remainder
    split_info = -sum(r["ratio"] * math.log2(r["ratio"]) for r in rows)
    return dict(attr=attr, rows=rows, gain=gain,
                gain_ratio=gain / split_info if split_info else 0.0)


def leaf(sub):
    cc = class_counts(sub)
    return dict(leaf=True, label=CLASSES[cc.index(max(cc))], n=len(sub), counts=cc)


def build(sub, attrs, path, node_id):
    cc = class_counts(sub)
    if sum(1 for c in cc if c > 0) == 1 or not attrs:
        return leaf(sub)
    tables = [gain_table(sub, a) for a in attrs]
    best = max(tables, key=lambda t: t["gain"])
    if best["gain"] <= 0:
        return leaf(sub)

    node = dict(leaf=False, id=node_id, path=path, n=len(sub), counts=cc,
                entropy=entropy(cc), tables=tables, best=best["attr"], children={})
    rest = [a for a in attrs if a != best["attr"]]
    k = 0
    for v in sub[best["attr"]].unique():
        child = build(sub[sub[best["attr"]] == v], rest,
                      path + [(best["attr"], v)], f"{node_id}.{k + 1}")
        if not child["leaf"]:
            k += 1                             # penomoran hanya untuk node (bukan daun)
        node["children"][v] = child
    return node


def internal_nodes(node):
    if node["leaf"]:
        return
    yield node
    for ch in node["children"].values():
        yield from internal_nodes(ch)


def rules(node, path=()):
    for v, ch in node["children"].items():
        p = path + ((node["best"], v),)
        if ch["leaf"]:
            yield p, ch
        else:
            yield from rules(ch, p)


tree = build(df, ATTRS, [], "1")


# ----------------------------------------------------------------------
# 3. Cetak ke terminal
# ----------------------------------------------------------------------
print(f"Jumlah data: {len(df)} | Target: {TARGET} | Kelas: {CLASSES}\n")
for nd in internal_nodes(tree):
    cond = " AND ".join(f"{a} = {v}" for a, v in nd["path"]) or "Semua data"
    print("=" * 78)
    print(f"NODE {nd['id']}  [{cond}]  S={nd['n']}  "
          f"{dict(zip(CLASSES, nd['counts']))}  Entropy={nd['entropy']:.4f}")
    print("=" * 78)
    for t in nd["tables"]:
        print(f"\n  {t['attr']}   Gain = {t['gain']:.4f}   (Gain Ratio = {t['gain_ratio']:.4f})")
        out = pd.DataFrame([{
            "Atribut": r["value"], "S": r["n"],
            CLASSES[0]: r["counts"][0], CLASSES[1]: r["counts"][1],
            "Entropy": round(r["entropy"], 4), "Si/S": round(r["ratio"], 4),
        } for r in t["rows"]])
        print(out.to_string(index=False))
    print(f"\n  >> Atribut terpilih: {nd['best']}\n")

print("=" * 78)
print("ATURAN (RULES) POHON KEPUTUSAN")
print("=" * 78)
rule_list = []
for i, (p, lf) in enumerate(rules(tree), 1):
    text = " AND ".join(f"{a} = {v}" for a, v in p)
    rule_list.append((i, text, lf["label"], lf["n"]))
    print(f"Rule {i}: IF {text} THEN {TARGET} = {lf['label']}   ({lf['n']} kasus)")


# ----------------------------------------------------------------------
# 4. Tulis Excel (pakai RUMUS supaya bisa dicek/diubah di Excel)
# ----------------------------------------------------------------------
FONT = "Arial"
f_norm = Font(name=FONT, size=10)
f_bold = Font(name=FONT, size=10, bold=True)
f_head = Font(name=FONT, size=10, bold=True, color="FFFFFF")
fill_head = PatternFill("solid", fgColor="C00000")
fill_total = PatternFill("solid", fgColor="F2F2F2")
fill_best = PatternFill("solid", fgColor="C6EFCE")
thin = Side(style="thin", color="999999")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

wb = Workbook()

# --- Sheet Dataset ---
ws_d = wb.active
ws_d.title = "Dataset"
ws_d.append(list(df.columns))
for row in df.itertuples(index=False):
    ws_d.append(list(row))
for row in ws_d.iter_rows():
    for c in row:
        c.font = f_bold if c.row == 1 else f_norm
for i in range(1, len(df.columns) + 1):
    ws_d.column_dimensions[get_column_letter(i)].width = 15

LAST = len(df) + 1


def rng(col):
    L = get_column_letter(list(df.columns).index(col) + 1)
    return f"Dataset!${L}$2:${L}${LAST}"


def lit(attr, value):
    return f'({rng(attr)}="{value}")'


def sp(conds):
    return "=SUMPRODUCT(1*" + "*".join(conds) + ")"


def ent(cnt, tot):
    return f"=IF({cnt}=0,0,-({cnt}/{tot})*LOG({cnt}/{tot},2))"


# --- Sheet Perhitungan ---
ws = wb.create_sheet("Perhitungan")
headers = ["Node", "", "Kategori", "Atribut", "Jumlah Kasus (S)",
           f"{TARGET} = {CLASSES[0]}", f"{TARGET} = {CLASSES[1]}",
           "Entropy Yes", "Entropy No", "Total Entropy", "Si/S", "Gain",
           "Total Gain", "Keterangan"]
for i, h in enumerate(headers, 1):
    c = ws.cell(row=1, column=i, value=h)
    c.font, c.fill, c.border = f_head, fill_head, border
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 30

r = 3
for nd in internal_nodes(tree):
    path_conds = [lit(a, v) for a, v in nd["path"]]
    cond_text = " AND ".join(f"{a} = {v}" for a, v in nd["path"]) or "Semua data"
    tot = r                                           # baris Total Case

    ws.cell(tot, 1, nd["id"])
    ws.cell(tot, 2, "Total Case")
    ws.cell(tot, 3, cond_text)
    ws.cell(tot, 5, sp(path_conds) if path_conds else f"=COUNTA({rng(TARGET)})")
    ws.cell(tot, 6, sp(path_conds + [lit(TARGET, CLASSES[0])]))
    ws.cell(tot, 7, sp(path_conds + [lit(TARGET, CLASSES[1])]))
    ws.cell(tot, 8, ent(f"F{tot}", f"E{tot}"))
    ws.cell(tot, 9, ent(f"G{tot}", f"E{tot}"))
    ws.cell(tot, 10, f"=H{tot}+I{tot}")
    for col in range(1, 15):
        ws.cell(tot, col).fill = fill_total
        ws.cell(tot, col).font = f_bold
    r += 1

    first = r
    for t in nd["tables"]:
        head = r
        ws.cell(head, 3, t["attr"]).font = f_bold
        r += 1
        val_rows = []
        for row in t["rows"]:
            ws.cell(r, 4, row["value"])
            ref = f"({rng(t['attr'])}=$D{r})"
            ws.cell(r, 5, sp(path_conds + [ref]))
            ws.cell(r, 6, sp(path_conds + [ref, lit(TARGET, CLASSES[0])]))
            ws.cell(r, 7, sp(path_conds + [ref, lit(TARGET, CLASSES[1])]))
            ws.cell(r, 8, ent(f"F{r}", f"E{r}"))
            ws.cell(r, 9, ent(f"G{r}", f"E{r}"))
            ws.cell(r, 10, f"=H{r}+I{r}")
            ws.cell(r, 11, f"=E{r}/$E${tot}")
            ws.cell(r, 12, f"=K{r}*J{r}")
            if t["attr"] == nd["best"]:
                ch = nd["children"][row["value"]]
                ws.cell(r, 14, f"Daun: {TARGET} = {ch['label']}" if ch["leaf"]
                        else "Lanjut ke node berikutnya")
            val_rows.append(r)
            r += 1
        ws.cell(head, 13, f"=$J${tot}-SUM(L{val_rows[0]}:L{val_rows[-1]})")
        if t["attr"] == nd["best"]:
            ws.cell(head, 13).fill = fill_best
            ws.cell(head, 14, "Gain tertinggi -> atribut node ini")
        r += 1                                        # baris kosong antar atribut
    last = r - 2

    ws.cell(r, 2, "Atribut terpilih").font = f_bold
    ws.cell(r, 4, f"=INDEX(C{first}:C{last},MATCH(MAX(M{first}:M{last}),M{first}:M{last},0))")
    ws.cell(r, 13, f"=MAX(M{first}:M{last})")
    ws.cell(r, 4).font = f_bold
    ws.cell(r, 13).fill = fill_best
    r += 3                                            # jarak antar node

# format & font
for row in ws.iter_rows(min_row=2, max_row=r):
    for c in row:
        if c.font.name != FONT:
            c.font = f_norm
        if c.column in (8, 9, 10, 11, 12, 13):
            c.number_format = "0.0000"
        if c.column in (5, 6, 7):
            c.number_format = "0"
        if c.column in (1, 5, 6, 7, 8, 9, 10, 11, 12, 13):
            c.alignment = Alignment(horizontal="center")
for col, w in zip("ABCDEFGHIJKLMN", [7, 16, 22, 14, 14, 14, 14, 12, 12, 13, 10, 10, 12, 36]):
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A2"

note = r
ws.cell(note, 2, "Catatan:").font = f_bold
ws.cell(note + 1, 2, "Semua angka dihitung dengan rumus dari sheet Dataset "
                     "(ubah data -> perhitungan ikut berubah, tetapi struktur node mengikuti hasil Python).").font = f_norm
ws.cell(note + 2, 2, "Entropy = -(p log2 p); Gain = Entropy total - SUM(Si/S x Entropy). "
                     "Kolom Keterangan diisi oleh Python.").font = f_norm

# --- Sheet Pohon Keputusan ---
ws_p = wb.create_sheet("Pohon Keputusan")
for i, h in enumerate(["Rule", "Kondisi (IF)", f"Hasil ({TARGET})", "Jumlah Kasus"], 1):
    c = ws_p.cell(1, i, h)
    c.font, c.fill, c.border = f_head, fill_head, border
    c.alignment = Alignment(horizontal="center")
for i, (no, text, label, n) in enumerate(rule_list, 2):
    for j, v in enumerate([no, text, label, n], 1):
        c = ws_p.cell(i, j, v)
        c.font, c.border = f_norm, border
ws_p.cell(len(rule_list) + 3, 1, "Aturan ini dihasilkan oleh C45.py (nilai statis).").font = f_norm
for col, w in zip("ABCD", [8, 50, 16, 14]):
    ws_p.column_dimensions[col].width = w

wb.move_sheet("Perhitungan", offset=-1)
wb.active = 0
try:
    wb.save(OUTPUT_XLSX)
    print(f"\nExcel tersimpan: {OUTPUT_XLSX}")
except PermissionError:
    # File lama masih terbuka di Excel -> simpan dengan nama lain, program tetap lanjut
    import time
    alt = OUTPUT_XLSX.replace(".xlsx", f"_{time.strftime('%H%M%S')}.xlsx")
    wb.save(alt)
    print(f"\n[!] {OUTPUT_XLSX} sedang dibuka di Excel (tutup dulu jika ingin menimpanya).")
    print(f"    Excel disimpan sebagai: {alt}")


# ----------------------------------------------------------------------
# 5. Gambar pohon keputusan (disimpan ke PNG + ditampilkan)
# ----------------------------------------------------------------------
import matplotlib.pyplot as plt

OUTPUT_PNG = "pohon_keputusan.png"


def draw_tree(root, filename=OUTPUT_PNG):
    pos, counter = {}, [0]

    def layout(node, depth, key):
        """Beri koordinat: daun berurutan di sumbu x, node di tengah anak-anaknya."""
        if node["leaf"]:
            pos[key] = (counter[0], -depth)
            counter[0] += 1
            return
        xs = []
        for v, ch in node["children"].items():
            layout(ch, depth + 1, key + (v,))
            xs.append(pos[key + (v,)][0])
        pos[key] = (sum(xs) / len(xs), -depth)

    layout(root, 0, ())

    fig, ax = plt.subplots(figsize=(max(8, counter[0] * 2.4), 6))
    ax.set_title(f"Hasil Pohon Keputusan Algoritma C4.5", fontsize=14, fontweight="bold")

    def draw(node, key):
        x, y = pos[key]
        if node["leaf"]:
            ok = node["label"] == CLASSES[0]
            ax.text(x, y, f"{TARGET} = {node['label']}\n({node['n']} kasus)",
                    ha="center", va="center", fontsize=10, fontweight="bold", zorder=3,
                    bbox=dict(boxstyle="round,pad=0.4", fc="#d5f0dc" if ok else "#f8d0d0",
                              ec="#2e8b57" if ok else "#c0392b", lw=2))
            return
        ax.text(x, y, f"{node['best']}\n(Node {node['id']})", ha="center", va="center",
                fontsize=10, fontweight="bold", zorder=3,
                bbox=dict(boxstyle="circle,pad=0.4", fc="#fde7c8", ec="#e67e22", lw=2))
        for v, ch in node["children"].items():
            cx, cy = pos[key + (v,)]
            ax.plot([x, cx], [y, cy], color="#2c3e8f", lw=1.5, zorder=1)
            ax.text((x + cx) / 2, (y + cy) / 2 + 0.06, v, ha="center", va="bottom",
                    fontsize=10, color="#2c3e8f", fontweight="bold",
                    bbox=dict(fc="white", ec="none", pad=1), zorder=2)
            draw(ch, key + (v,))

    draw(root, ())
    ax.set_xlim(-0.8, counter[0] - 0.2)
    ax.set_ylim(min(p[1] for p in pos.values()) - 0.6, 0.6)
    ax.axis("off")
    fig.tight_layout()
    fig.savefig(filename, dpi=150)
    print(f"Gambar pohon tersimpan: {filename}")
    plt.show()


draw_tree(tree)
