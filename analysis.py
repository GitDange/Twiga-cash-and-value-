import sqlite3, pandas as pd, matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
con=sqlite3.connect(":memory:")
d=pd.read_csv("data/twiga_long.csv"); d.to_sql("financials",con,index=False)
for q in open("sql/analysis.sql").read().split(";"):
    if q.strip(): print(pd.read_sql(q,con).tail(12).to_string(index=False))
w=d.pivot(index="year",columns="line",values="tzs_m")
for name,cols,title in [("profit",["Revenue","Operating profit","Profit for year"],"Revenue and profit"),
    ("cash",["Operating cash flow","Capex","Acquisition","Dividends","Cash"],"Cash movements and balance")]:
    w[cols].plot(kind="bar",figsize=(9,4.5),title=title+" (TZS millions)")
    plt.axhline(0,color="black",lw=.8); plt.tight_layout(); plt.savefig(f"charts/{name}.png",dpi=130); plt.close()
