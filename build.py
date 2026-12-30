import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
# TZS thousands: FY2023, FY2024, FY2025
D={
"Revenue":(490171829,448586092,447848479),"Cost of sales":(-330443277,-339399436,-333237722),
"Operating profit":(141433125,79280554,74750397),"Net finance income":(2041378,1952377,797199),
"Tax":(-44290757,-24559288,-23159607),"Profit for year":(99183746,56673643,52387989),
"PPE":(135386743,142081650,160388889),"Other non-current assets":(3168055,45270, 47191),
"Inventories":(91459061,85199372,96471667),"Trade receivables":(61659567,63855135,52509970),
"Other current assets":(22643,31210,35618),"Cash":(131369615,115333919,49476848),
"Total assets":(445686392,482950594,441656379),"Equity":(328556948,316979366,261232831),
"Non-current liabilities":(20705660,17617298,12040723),"Trade payables":(81389778,132787068,129097322),
"Other current liabilities":(15034, 15566, 39286),
"Operating cash flow":(96046055,124055131,83975705),"Capex":(-11966203,-28107089,-38066475),
"Acquisition":(0,-39694744,0),"Dividends":(-70150633,-70240349,-106456874)}
df=pd.DataFrame(D,index=[2023,2024,2025]).T/1000
# derive balancing groups from published totals
df.loc["Other non-current assets"]=[3168.055,45270.292,47191.173]
df.loc["Other current assets"]=[22643.351,31210.226,35617.832]
df.loc["Other current liabilities"]=[15034.006,15566.862,39285.503]
df.to_csv("data/twiga_financials.csv",index_label="line")
df.rename_axis("line").reset_index().melt("line",var_name="year",value_name="tzs_m").to_csv("data/twiga_long.csv",index=False)

wb=Workbook(); a=wb.active; a.title="Accounts"
def style(ws):
    ws.column_dimensions["A"].width=34
    for c in "BCDEFG": ws.column_dimensions[c].width=14
    for row in ws.iter_rows():
        for x in row:
            inp=isinstance(x.value,(int,float))
            x.font=Font(name="Arial",bold=x.row==1,color="0000FF" if inp else "000000")
            if x.column>1 and x.number_format=="General" and x.row>1: x.number_format='#,##0;(#,##0);-'
a.append(["TZS millions",2023,2024,2025]); R={}
for k,v in df.iterrows(): a.append([k,*[float(n) for n in v]]); R[k]=a.max_row
def calc(ws,label,f,fmt):
    ws.append([label]+[f(c) for c in "BCD"])
    for x in ws[ws.max_row][1:]: x.number_format=fmt
r=lambda k,c:f"{c}{R[k]}"
calc(a,"Check: assets - components",lambda c:f"=ROUND({r('Total assets',c)}-SUM({c}{R['PPE']}:{c}{R['Cash']}),0)",'0;-0;"OK"')
calc(a,"Check: assets - equity - liabilities",lambda c:f"=ROUND({r('Total assets',c)}-{r('Equity',c)}-SUM({c}{R['Non-current liabilities']}:{c}{R['Other current liabilities']}),0)",'0;-0;"OK"')
calc(a,"Gross margin",lambda c:f"=({r('Revenue',c)}+{r('Cost of sales',c)})/{r('Revenue',c)}",'0.0%')
calc(a,"Operating margin",lambda c:f"={r('Operating profit',c)}/{r('Revenue',c)}",'0.0%')
calc(a,"Return on equity (closing)",lambda c:f"={r('Profit for year',c)}/{r('Equity',c)}",'0.0%')
calc(a,"Receivable days",lambda c:f"={r('Trade receivables',c)}/{r('Revenue',c)}*365",'0')
calc(a,"Inventory days",lambda c:f"=-{r('Inventories',c)}/{r('Cost of sales',c)}*365",'0')
calc(a,"Dividends / operating cash flow",lambda c:f"=-{r('Dividends',c)}/{r('Operating cash flow',c)}",'0.00x')

s=wb.create_sheet("Assumptions"); s.append(["Forecast assumptions (my estimates, editable)","Value"])
for l,v,f in [("Revenue growth",.03,'0.0%'),("Operating margin",.18,'0.0%'),("Tax rate",.30,'0.0%'),("D&A % revenue",.044,'0.0%'),
 ("Capex % revenue",.06,'0.0%'),("Working capital % revenue",.113,'0.0%'),("Dividend payout",.80,'0.0%'),("WACC",.17,'0.0%'),
 ("Terminal growth",.05,'0.0%'),("Share price 31 Dec 2025 (TZS)",6150,'#,##0'),("Shares (millions)",179.9231,'0.0')]:
    s.append([l,v]); s.cell(s.max_row,2).number_format=f; s.cell(s.max_row,2).fill=PatternFill("solid",fgColor="FFFF00")
g,m,t,da,cx,wc,po,w,tg,px,sh=[f"Assumptions!$B${i}" for i in range(2,13)]
f=wb.create_sheet("Forecast"); f.append(["TZS millions","2025A","2026F","2027F","2028F","2029F","2030F"])
A=lambda k:f"Accounts!D{R[k]}"
labels=["Revenue","Operating profit","Tax","Net profit (excl. finance items)","D&A","Capex","Working capital","Fixed and other assets","Cash","Net operating assets plus cash","Equity","Other liabilities","Total equity and liabilities","Check","Free cash flow","Discount factor","Present value"]
for i,l in enumerate(labels): f.cell(i+2,1,l)
f["B2"]=f"={A('Revenue')}"
f["B8"]=f"={A('Inventories')}+{A('Trade receivables')}+{A('Other current assets')}-{A('Trade payables')}"
f["B9"]=f"={A('PPE')}+{A('Other non-current assets')}"
f["B10"]=f"={A('Cash')}"; f["B12"]=f"={A('Equity')}"
f["B13"]=f"={A('Non-current liabilities')}+{A('Other current liabilities')}"
for i,c in enumerate("BCDEFG"):
    if i:
        p="BCDEF"[i-1]
        for row,x in {2:f"={p}2*(1+{g})",3:f"={c}2*{m}",4:f"=-{c}3*{t}",5:f"={c}3+{c}4",6:f"={c}2*{da}",7:f"=-{c}2*{cx}",
          8:f"={c}2*{wc}",9:f"={p}9-{c}6-{c}7",10:f"={p}10+{c}5+{c}6+{c}7-({c}8-{p}8)-{c}5*{po}",12:f"={p}12+{c}5*(1-{po})",13:f"={p}13",
          16:f"={c}5+{c}6+{c}7-({c}8-{p}8)",17:f"=1/(1+{w})^{i}",18:f"={c}16*{c}17"}.items(): f[f"{c}{row}"]=x
    f[f"{c}11"]=f"={c}8+{c}9+{c}10"; f[f"{c}14"]=f"={c}12+{c}13"; f[f"{c}15"]=f"=ROUND({c}11-{c}14,0)"
for row in f.iter_rows(min_row=2,min_col=2):
    for x in row: x.number_format='0.000' if x.row==17 else '#,##0;(#,##0);-'
v=wb.create_sheet("Valuation"); v.append(["TZS millions unless stated","Value"])
for l,x in [("PV of free cash flows","=SUM(Forecast!C18:G18)"),("PV of terminal value",f"=Forecast!G16*(1+{tg})/({w}-{tg})*Forecast!G17"),
 ("Enterprise value","=B2+B3"),("Add cash (no bank debt modelled)","=Forecast!B10"),("Equity value","=B4+B5"),
 ("Value per share (TZS)",f"=B6/{sh}"),("Market price (TZS)",f"={px}"),("Upside / (downside)","=B7/B8-1")]: v.append([l,x])
v["B9"].number_format='0.0%'
for ws in wb: style(ws)
v["B9"].number_format='0.0%'; wb.save("twiga_model.xlsx")

open("sql/analysis.sql","w").write("""-- Year-on-year change for each line
SELECT line, year, tzs_m,
       ROUND(tzs_m - LAG(tzs_m) OVER (PARTITION BY line ORDER BY year),0) AS change_m
FROM financials ORDER BY line, year;
-- Where the cash went, 2024 to 2025
SELECT line, ROUND(SUM(tzs_m),0) AS two_year_total_m FROM financials
WHERE year IN (2024,2025) AND line IN ('Operating cash flow','Capex','Acquisition','Dividends')
GROUP BY line;
""")
open("analysis.py","w").write('''import sqlite3, pandas as pd, matplotlib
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
''')
