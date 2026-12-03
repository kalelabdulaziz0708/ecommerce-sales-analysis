"""
Analisis Penjualan E-Commerce 2023-2024 (Proyek Portofolio Data Analyst)
Jalankan:  python scripts/analysis.py
Output  :  output/tables/*.csv , output/charts/*.png , output/ringkasan_hasil.txt
"""
import pandas as pd, matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
OUT_T, OUT_C = ROOT/"output/tables", ROOT/"output/charts"
OUT_T.mkdir(parents=True, exist_ok=True); OUT_C.mkdir(parents=True, exist_ok=True)
log = []
def p(s=""): print(s); log.append(str(s))

# ---------- LANGKAH 1: Load data ----------
df = pd.read_csv(ROOT/"data/ecommerce_sales_2023_2024.csv", parse_dates=["Order Date","Ship Date"])
p(f"== LANGKAH 1: LOAD DATA ==\nBaris: {len(df):,} | Kolom: {df.shape[1]}")

# ---------- LANGKAH 2: Cek kualitas data ----------
p("\n== LANGKAH 2: CEK KUALITAS DATA ==")
p(f"Sel kosong total      : {int(df.isna().sum().sum())}")
p(f"Duplikat baris penuh  : {int(df.duplicated().sum())}")
p(f"Duplikat OrderID+Prod : {int(df.duplicated(['Order ID','Product ID']).sum())}")
p(f"Diskon di luar 0-0.45 : {int((~df['Discount'].between(0,0.45)).sum())}")
p(f"Sales < 0             : {int((df['Sales']<0).sum())}")
p(f"Quantity < 1          : {int((df['Quantity']<1).sum())}")
p(f"Ship Date < Order Date: {int((df['Ship Date']<df['Order Date']).sum())}")
for c in ["Segment","Region","Category","Shipping Mode","Payment Method","Returned"]:
    p(f"  {c}: {sorted(df[c].unique())}")

# ---------- LANGKAH 3: Kolom turunan ----------
df["Year"] = df["Order Date"].dt.year
df["Month"] = df["Order Date"].dt.to_period("M").astype(str)
df["Days to Ship"] = (df["Ship Date"]-df["Order Date"]).dt.days
df["Is Returned"] = (df["Returned"]=="Yes").astype(int)

# ---------- LANGKAH 4: KPI utama ----------
sales, profit = df.Sales.sum(), df.Profit.sum()
orders, cust = df["Order ID"].nunique(), df["Customer ID"].nunique()
p("\n== LANGKAH 4: KPI UTAMA ==")
p(f"Total Sales        : ${sales:,.2f}")
p(f"Total Profit       : ${profit:,.2f}")
p(f"Profit Margin      : {profit/sales:.2%}")
p(f"Jumlah Order       : {orders:,}")
p(f"Jumlah Pelanggan   : {cust:,}")
p(f"Unit Terjual       : {df.Quantity.sum():,}")
p(f"Avg Order Value    : ${sales/orders:,.2f}")
p(f"Rata-rata Diskon   : {df.Discount.mean():.2%}")
p(f"Return Rate (baris): {df['Is Returned'].mean():.2%}")
p(f"Sales hilang retur : ${df.loc[df['Is Returned']==1,'Sales'].sum():,.2f}")
p(f"Rata-rata kirim    : {df['Days to Ship'].mean():.2f} hari")

def agg(by):
    g = df.groupby(by).agg(Sales=("Sales","sum"), Profit=("Profit","sum"),
        Orders=("Order ID","nunique"), Qty=("Quantity","sum"), ReturnRate=("Is Returned","mean"))
    g["Margin"] = g.Profit/g.Sales; g["ShareSales"] = g.Sales/g.Sales.sum()
    return g.sort_values("Sales", ascending=False).round(4)

tables = {
 "kategori": agg("Category"), "sub_kategori": agg(["Category","Sub-Category"]),
 "region": agg("Region"), "segmen": agg("Segment"), "tahun": agg("Year").sort_index(),
 "bulanan": agg("Month").sort_index(), "diskon": agg("Discount").sort_index(),
 "shipping": agg("Shipping Mode"), "pembayaran": agg("Payment Method"),
 "state_top10": agg("State").head(10),
 "produk": agg(["Category","Product Name"]),
}
for k,t in tables.items(): t.to_csv(OUT_T/f"{k}.csv")

fmt = lambda t, cols=("Sales","Profit","Margin","ReturnRate"): t[list(cols)].to_string(
    formatters={"Sales":"${:,.0f}".format,"Profit":"${:,.0f}".format,"Margin":"{:.1%}".format,
                "ReturnRate":"{:.1%}".format,"ShareSales":"{:.1%}".format})
p("\n== LANGKAH 5: KATEGORI ==");     p(fmt(tables["kategori"], ("Sales","ShareSales","Profit","Margin","ReturnRate")))
p("\n== SUB-KATEGORI ==");             p(fmt(tables["sub_kategori"]))
p("\n== LANGKAH 6: REGION ==");        p(fmt(tables["region"], ("Sales","ShareSales","Profit","Margin")))
p("\n== SEGMEN ==");                   p(fmt(tables["segmen"], ("Sales","ShareSales","Profit","Margin")))
p("\n== LANGKAH 7: DISKON vs PROFIT =="); p(fmt(tables["diskon"], ("Sales","Profit","Margin")))
loss = df[df.Profit<0]
p(f"Baris rugi: {len(loss):,} ({len(loss)/len(df):.1%}) | total kerugian ${loss.Profit.sum():,.0f}")
p(f"Korelasi Diskon-Margin baris: {df.Discount.corr(df.Profit/df.Sales):.3f}")

p("\n== LANGKAH 8: TREN WAKTU ==")
y = tables["tahun"]; p(fmt(y))
p(f"Pertumbuhan Sales YoY : {y.Sales.iloc[1]/y.Sales.iloc[0]-1:+.2%}")
p(f"Pertumbuhan Profit YoY: {y.Profit.iloc[1]/y.Profit.iloc[0]-1:+.2%}")
m = tables["bulanan"]
p(f"Bulan terbaik: {m.Sales.idxmax()} (${m.Sales.max():,.0f}) | terburuk: {m.Sales.idxmin()} (${m.Sales.min():,.0f})")
moy = df.groupby(df["Order Date"].dt.month).Sales.sum()
p(f"Rata-rata sales Q4 vs Q1 per bulan: ${moy.loc[10:12].mean()/2:,.0f} vs ${moy.loc[1:3].mean()/2:,.0f}")

p("\n== LANGKAH 9: RETUR ==")
p(fmt(agg("Category"), ("ReturnRate",)))
p("Top 5 produk return rate (min 50 baris):")
pr = df.groupby("Product Name").agg(n=("Is Returned","size"), rr=("Is Returned","mean")).query("n>=50").sort_values("rr", ascending=False).head(5)
p(pr.to_string(formatters={"rr":"{:.1%}".format}))

p("\n== PRODUK TOP 5 PROFIT ==");  p(tables["produk"].sort_values("Profit",ascending=False).head(5)[["Sales","Profit","Margin"]].to_string())
p("\n== PRODUK BOTTOM 5 PROFIT =="); p(tables["produk"].sort_values("Profit").head(5)[["Sales","Profit","Margin"]].to_string())
p("\n== SHIPPING =="); p(df.groupby("Shipping Mode")["Days to Ship"].mean().round(2).to_string())

# ---------- LANGKAH 10: Visualisasi ----------
plt.rcParams.update({"figure.dpi":120,"axes.spines.top":False,"axes.spines.right":False,"font.size":10})
C1, C2, CN = "#2a6f97", "#e9a03b", "#c0392b"
def save(name): plt.tight_layout(); plt.savefig(OUT_C/name); plt.close()

k = tables["kategori"]; fig, ax = plt.subplots(figsize=(8,4.5)); x = range(len(k))
ax.bar([i-0.2 for i in x], k.Sales/1e6, 0.4, label="Sales", color=C1)
ax.bar([i+0.2 for i in x], k.Profit/1e6, 0.4, label="Profit", color=C2)
for i,(s,mg) in enumerate(zip(k.Sales, k.Margin)): ax.text(i, s/1e6+0.2, f"margin {mg:.1%}", ha="center")
ax.set_xticks(list(x), k.index); ax.set_ylabel("Juta USD"); ax.set_title("Sales & Profit per Kategori"); ax.legend(); save("01_kategori.png")

s = tables["sub_kategori"].reset_index().sort_values("Margin"); fig, ax = plt.subplots(figsize=(8,6))
ax.barh(s["Sub-Category"], s.Margin*100, color=[CN if v<0.2 else C1 for v in s.Margin])
ax.set_xlabel("Profit Margin (%)"); ax.set_title("Margin per Sub-Kategori (merah < 20%)"); save("02_sub_kategori_margin.png")

r = tables["region"]; fig, ax = plt.subplots(figsize=(7,4))
ax.bar(r.index, r.Sales/1e6, color=C1); ax.set_ylabel("Juta USD"); ax.set_title("Sales per Region")
for i,v in enumerate(r.Sales/1e6):
    ax.text(i, v+0.05, f"${v:.2f}M", ha="center")
save("03_region.png")

d = tables["diskon"]; fig, ax = plt.subplots(figsize=(8,4))
ax.bar([f"{i:.0%}" for i in d.index], d.Margin*100, color=[CN if v<0 else C1 for v in d.Margin])
ax.axhline(0, color="black", lw=0.8); ax.set_xlabel("Diskon"); ax.set_ylabel("Profit Margin (%)")
ax.set_title("Diskon Besar = Margin Turun (merah = rugi)"); save("04_diskon_margin.png")

fig, ax = plt.subplots(figsize=(10,4)); ax.plot(m.index, m.Sales/1e3, marker="o", color=C1, label="Sales")
ax.plot(m.index, m.Profit/1e3, marker="o", color=C2, label="Profit"); ax.set_ylabel("Ribu USD")
ax.set_title("Tren Bulanan Sales & Profit 2023-2024"); ax.legend(); plt.xticks(rotation=60, fontsize=8); save("05_tren_bulanan.png")

sg = tables["segmen"]; fig, ax = plt.subplots(figsize=(5,5))
ax.pie(sg.Sales, labels=sg.index, autopct="%1.1f%%", colors=[C1,C2,"#7fb3d5"], startangle=90); ax.set_title("Porsi Sales per Segmen"); save("06_segmen.png")

rr = agg("Category").sort_values("ReturnRate"); fig, ax = plt.subplots(figsize=(7,3.5))
ax.barh(rr.index, rr.ReturnRate*100, color=C2); ax.set_xlabel("Return Rate (%)"); ax.set_title("Tingkat Retur per Kategori"); save("07_retur.png")

(ROOT/"output/ringkasan_hasil.txt").write_text("\n".join(log), encoding="utf-8")
print("\nSELESAI -> output/")
