"""Builds the Etsy Seller Profit Tracker workbook (formulas only; recalc before shipping)."""
import os, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment

F="Arial"; NAVY="5B2C3F"; ACC="D96C3D"; LIGHT="FBEDE6"; YEL="FFF4C2"; GREY="F2F2F2"
def f(**k): return Font(name=F,**k)
thin=Side(style="thin",color="D0D7DE"); box=Border(left=thin,right=thin,top=thin,bottom=thin)
hdr=PatternFill("solid",fgColor=NAVY); inp=PatternFill("solid",fgColor=YEL); gry=PatternFill("solid",fgColor=GREY)
CUR='$#,##0.00;($#,##0.00);"-"'; PCT='0.0%;(0.0%);"-"'; N=1000; NP=100

def input_cell(c,nf=None):
    c.fill=inp; c.border=box; c.font=f(color="0000FF")
    if nf: c.number_format=nf
def calc_cell(c,nf=None):
    c.fill=gry; c.border=box; c.font=f()
    if nf: c.number_format=nf
def header(ws,cols,title,note):
    ws["A1"]=title; ws["A1"].font=f(size=14,bold=True,color=NAVY)
    ws["A2"]=note; ws["A2"].font=f(size=9,italic=True,color="777777")
    for j,(h,w) in enumerate(cols):
        c=ws.cell(4,j+1,h); c.font=f(bold=True,color="FFFFFF"); c.fill=hdr; c.border=box
        c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
        ws.column_dimensions[c.column_letter].width=w
    ws.row_dimensions[4].height=32; ws.freeze_panes="A5"

wb=Workbook()
# ---------------- Start Here ----------------
s=wb.active; s.title="Start Here"; s.sheet_view.showGridLines=False
for col,w in zip("ABCD",[3,34,16,70]): s.column_dimensions[col].width=w
s["B2"]="Etsy Seller Profit Tracker"; s["B2"].font=f(size=20,bold=True,color=NAVY)
s["B3"]="See what you really keep from every sale after fees, materials and shipping."; s["B3"].font=f(size=11,italic=True,color="555555")
s["B5"]="YOUR SETTINGS"; s["B5"].font=f(bold=True,color=ACC,size=12)
settings=[("Shop name","My Handmade Shop",None,"Shown on the Dashboard."),
 ("Tracking year",2027,"0","Only orders and expenses dated in this year count on the Dashboard."),
 ("Transaction fee rate",0.065,"0.0%","Charged on item price + shipping. 6.5% at time of writing — check Etsy's current fee page."),
 ("Payment processing rate",0.03,"0.0%","Varies by country (3% in the US at time of writing)."),
 ("Payment processing fixed fee",0.25,'$#,##0.00',"Per-order fixed fee (US$0.25 at time of writing)."),
 ("Listing fee per item sold",0.20,'$#,##0.00',"Each sale auto-renews the listing for this fee."),
 ("Offsite Ads fee rate",0.15,"0.0%","Applied only to orders you mark as Offsite Ad = Yes (12% or 15% depending on your sales volume)."),
 ("Income tax set-aside rate",0.25,"0%","Share of net profit to reserve for taxes. Ask a tax professional for your own rate."),
 ("Annual net profit goal",20000,'$#,##0',"Your target profit for the year."),
 ("Default hourly rate",20,'$#,##0.00',"Used to value your time in the Pricing Calculator.")]
for i,(k,v,nf,cm) in enumerate(settings):
    r=6+i; s.cell(r,2,k).font=f(bold=True); c=s.cell(r,3,v); input_cell(c,nf)
    n=s.cell(r,4,cm); n.font=f(size=9,color="666666")
# named refs
S={k:f"'Start Here'!$C${6+i}" for i,k in enumerate(["name","year","tx","proc","procfix","list","offsite","tax","goal","rate"])}
s["B17"]="HOW TO USE"; s["B17"].font=f(bold=True,color=ACC,size=12)
steps=["1. Check the yellow settings above. Fee rates change, so compare them with Etsy's current fee page.",
"2. Add each product on the Products tab: materials, packaging, time and price. It shows your profit per sale before you sell.",
"3. Log every order on the Orders tab and pick the SKU from the dropdown. Fees and profit calculate automatically.",
"4. Log other shop costs (ads, supplies in bulk, equipment, subscriptions) on the Expenses tab.",
"5. Open the Dashboard to see monthly sales, fees, profit, best sellers and tax to set aside.",
"Colour key: yellow cells = type here · grey cells = automatic, leave alone.",
"The first row on Products, Orders and Expenses is an example. Overwrite or delete it.",
"Works in Microsoft Excel, Google Sheets (File › Import) and Apple Numbers.",
"Not affiliated with or endorsed by Etsy, Inc. Fee and tax figures are planning estimates, not tax advice."]
for i,t in enumerate(steps):
    c=s.cell(18+i,2,t); c.font=f(size=10); s.merge_cells(start_row=18+i,start_column=2,end_row=18+i,end_column=4)

# ---------------- Products / Pricing calculator ----------------
p=wb.create_sheet("Products")
pcols=[("SKU",10),("Product name",28),("Materials ($)",12),("Packaging ($)",12),("Minutes to make",11),("Your price ($)",12),("Typical shipping charged ($)",13),
       ("Labour cost ($)",12),("Unit cost ($)",12),("Est. fees per sale ($)",13),("Profit per sale ($)",13),("Profit margin",11),("Price for 50% margin ($)",14)]
header(p,pcols,"Products & Pricing Calculator","Add each product once. Profit per sale includes Etsy fees and your materials, packaging and time. Row 5 is an example.")
for r in range(5,5+NP):
    for col in range(1,8): input_cell(p.cell(r,col), CUR if col in (3,4,6,7) else None)
    p.cell(r,8,f'=IF(E{r}="","",E{r}/60*{S["rate"]})')
    p.cell(r,9,f'=IF(B{r}="","",C{r}+D{r}+IF(H{r}="",0,H{r}))')
    p.cell(r,10,f'=IF(F{r}="","",(F{r}+G{r})*({S["tx"]}+{S["proc"]})+{S["procfix"]}+{S["list"]})')
    p.cell(r,11,f'=IF(F{r}="","",F{r}-I{r}-J{r})')
    p.cell(r,12,f'=IF(OR(F{r}="",F{r}=0),"",K{r}/F{r})')
    # price P such that P - cost - (P+ship)*(tx+proc) - fixed = 0.5P  ->  P = (cost + ship*r + fixed)/(0.5 - r)
    p.cell(r,13,f'=IF(B{r}="","",(I{r}+G{r}*({S["tx"]}+{S["proc"]})+{S["procfix"]}+{S["list"]})/(0.5-{S["tx"]}-{S["proc"]}))')
    for col,nf in zip(range(8,14),[CUR,CUR,CUR,CUR,PCT,CUR]): calc_cell(p.cell(r,col),nf)
for j,v in enumerate(["CND-01","Soy candle, 8oz",4.10,1.20,25,24.00,5.50]): p.cell(5,j+1,v)
p.cell(4,13).comment=Comment("The price at which half of every sale is profit after fees, materials and your time.","Tracker")

# ---------------- Orders ----------------
o=wb.create_sheet("Orders")
ocols=[("Order date",12),("Order #",12),("SKU",10),("Qty",6),("Item price each ($)",12),("Shipping charged ($)",12),("Discount ($)",11),("Shipping label paid ($)",12),("Offsite Ad?",9),
       ("Product",22),("Gross sale ($)",12),("Etsy fees ($)",12),("Cost of goods ($)",12),("Net profit ($)",12),("Month",7),("Year",7)]
header(o,ocols,"Orders","One row per order line. Choose the SKU from the dropdown. Grey columns calculate automatically. Row 5 is an example.")
PR=f"Products!$A$5:$A${4+NP}"
for r in range(5,5+N):
    for col in range(1,10): input_cell(o.cell(r,col), {1:"yyyy-mm-dd",5:CUR,6:CUR,7:CUR,8:CUR}.get(col))
    o.cell(r,10,f'=IF(C{r}="","",IFERROR(INDEX(Products!$B$5:$B${4+NP},MATCH(C{r},{PR},0)),"SKU not found"))')
    o.cell(r,11,f'=IF(A{r}="",0,D{r}*E{r}+F{r}-G{r})')
    o.cell(r,12,f'=IF(A{r}="",0,K{r}*{S["tx"]}+K{r}*{S["proc"]}+{S["procfix"]}+D{r}*{S["list"]}+IF(I{r}="Yes",K{r}*{S["offsite"]},0))')
    o.cell(r,13,f'=IF(A{r}="",0,D{r}*IFERROR(INDEX(Products!$C$5:$C${4+NP},MATCH(C{r},{PR},0))+INDEX(Products!$D$5:$D${4+NP},MATCH(C{r},{PR},0)),0))')
    o.cell(r,14,f'=IF(A{r}="",0,K{r}-L{r}-M{r}-H{r})')
    o.cell(r,15,f'=IF(A{r}="","",MONTH(A{r}))'); o.cell(r,16,f'=IF(A{r}="","",YEAR(A{r}))')
    for col in range(10,17): calc_cell(o.cell(r,col), CUR if col in (11,12,13,14) else None)
for j,v in enumerate([dt.date(2027,1,9),"3012345678","CND-01",2,24.00,5.50,0,4.85,"No"]): o.cell(5,j+1,v)
o.cell(4,13).comment=Comment("Materials + packaging from the Products tab. Your time is not included here, so Net profit is what you earn for your time.","Tracker")
for rng,lst in ((f"I5:I{4+N}",'"Yes,No"'),):
    dv=DataValidation(type="list",formula1=lst,allow_blank=True); o.add_data_validation(dv); dv.add(rng)
dvs=DataValidation(type="list",formula1=f"={PR}",allow_blank=True); o.add_data_validation(dvs); dvs.add(f"C5:C{4+N}")
dvd=DataValidation(type="date",operator="greaterThan",formula1="36526",allow_blank=True,showErrorMessage=True,error="Enter a date like 2027-01-15")
o.add_data_validation(dvd); dvd.add(f"A5:A{4+N}")

# ---------------- Categories ----------------
cat=wb.create_sheet("Categories"); cat.column_dimensions["A"].width=30
cat["A1"]="Expense Categories"; cat["A1"].font=f(bold=True,color="FFFFFF"); cat["A1"].fill=hdr
cats=["Etsy Ads","Bulk Supplies","Packaging (bulk)","Equipment & Tools","Photography","Software & Subscriptions","Shipping Supplies","Craft Fairs & Markets","Education","Bank & Currency Fees","Other"]
for i in range(30):
    c=cat.cell(2+i,1,cats[i] if i<len(cats) else None); input_cell(c)

# ---------------- Expenses ----------------
e=wb.create_sheet("Expenses")
header(e,[("Date",12),("Vendor",20),("Description",30),("Category",24),("Amount ($)",12),("Month",7),("Year",7)],
       "Other Shop Expenses","Costs not tied to a single order. Row 5 is an example.")
for r in range(5,5+500):
    for col in range(1,6): input_cell(e.cell(r,col), {1:"yyyy-mm-dd",5:CUR}.get(col))
    e.cell(r,6,f'=IF(A{r}="","",MONTH(A{r}))'); e.cell(r,7,f'=IF(A{r}="","",YEAR(A{r}))')
    for col in (6,7): calc_cell(e.cell(r,col))
for j,v in enumerate([dt.date(2027,1,2),"Etsy","January Etsy Ads budget","Etsy Ads",30.00]): e.cell(5,j+1,v)
dvc=DataValidation(type="list",formula1="=Categories!$A$2:$A$31",allow_blank=True); e.add_data_validation(dvc); dvc.add("D5:D504")
dve=DataValidation(type="date",operator="greaterThan",formula1="36526",allow_blank=True); e.add_data_validation(dve); dve.add("A5:A504")

# ---------------- Dashboard ----------------
d=wb.create_sheet("Dashboard",1); d.sheet_view.showGridLines=False
for col,w in zip("ABCDEFGHIJKLMNO",[3,10,13,13,13,13,13,13,11,3,24,10,13,3,3]): d.column_dimensions[col].width=w
d["B2"]=f'={S["name"]}&" — "&{S["year"]}&" Profit Dashboard"'; d["B2"].font=f(size=18,bold=True,color=NAVY)
Y=S["year"]; OR_=f"{4+N}"
def oc(col): return f"Orders!${col}$5:${col}${OR_}"
kpis=[("Gross sales",f"=SUMIFS({oc('K')},{oc('P')},{Y})",CUR),
 ("Etsy fees",f"=SUMIFS({oc('L')},{oc('P')},{Y})",CUR),
 ("Net profit","=H24",CUR),
 ("Orders",f'=COUNTIFS({oc("P")},{Y})',"#,##0"),
 ("Avg profit / order","=IF(E6=0,0,D6/E6)",CUR),
 ("Tax to set aside",f"=MAX(0,D6)*{S['tax']}",CUR),
 ("Goal progress",f"=IF({S['goal']}=0,0,D6/{S['goal']})","0%")]
for j,(lab,fm,nf) in enumerate(kpis):
    col=2+j
    l=d.cell(4,col,lab); l.font=f(size=9,bold=True,color="FFFFFF"); l.fill=PatternFill("solid",fgColor=ACC); l.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    v=d.cell(6,col,fm); v.number_format=nf; v.font=f(size=12,bold=True,color=NAVY); v.alignment=Alignment(horizontal="center"); v.fill=PatternFill("solid",fgColor=LIGHT)
    d.cell(5,col).fill=PatternFill("solid",fgColor=LIGHT)
d.row_dimensions[4].height=30; d.row_dimensions[6].height=26
d["B9"]="MONTHLY SUMMARY"; d["B9"].font=f(bold=True,color=ACC,size=12)
mh=["Month","Gross sales","Etsy fees","Cost of goods","Shipping labels","Other expenses","Net profit","Orders"]
for j,h in enumerate(mh):
    c=d.cell(11,2+j,h); c.font=f(bold=True,color="FFFFFF"); c.fill=hdr; c.border=box; c.alignment=Alignment(horizontal="center",wrap_text=True)
d.row_dimensions[11].height=30
EX="Expenses!$E$5:$E$504"; EM="Expenses!$F$5:$F$504"; EY="Expenses!$G$5:$G$504"
for i,m in enumerate(["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]):
    r=12+i; n=i+1; crit=f"{oc('O')},{n},{oc('P')},{Y}"
    d.cell(r,2,m)
    d.cell(r,3,f"=SUMIFS({oc('K')},{crit})"); d.cell(r,4,f"=SUMIFS({oc('L')},{crit})")
    d.cell(r,5,f"=SUMIFS({oc('M')},{crit})"); d.cell(r,6,f"=SUMIFS({oc('H')},{crit})")
    d.cell(r,7,f"=SUMIFS({EX},{EM},{n},{EY},{Y})"); d.cell(r,8,f"=C{r}-D{r}-E{r}-F{r}-G{r}")
    d.cell(r,9,f"=COUNTIFS({crit})")
    for col in range(2,10):
        c=d.cell(r,col); c.border=box; c.font=f(); c.number_format=CUR if 3<=col<=8 else "#,##0"
        if i%2: c.fill=PatternFill("solid",fgColor="FAF6F4")
d.cell(24,2,"Total").font=f(bold=True)
for col in range(3,10):
    L=d.cell(24,col).column_letter; c=d.cell(24,col,f"=SUM({L}12:{L}23)"); c.font=f(bold=True); c.number_format=CUR if col<9 else "#,##0"
for col in range(2,10): d.cell(24,col).border=Border(top=Side(style="medium",color=NAVY))
# Product performance
d["K9"]="PRODUCT PERFORMANCE"; d["K9"].font=f(bold=True,color=ACC,size=12)
for j,h in enumerate(["Product","Units sold","Net profit"]):
    c=d.cell(11,11+j,h); c.font=f(bold=True,color="FFFFFF"); c.fill=hdr; c.border=box; c.alignment=Alignment(horizontal="center")
for i in range(NP):
    r=12+i; pr=5+i
    d.cell(r,11,f'=IF(Products!B{pr}="","",Products!B{pr})').font=f(color="008000")
    c=d.cell(r,12,f'=IF(K{r}="","",SUMIFS({oc("D")},{oc("C")},Products!A{pr},{oc("P")},{Y}))'); c.font=f(); c.number_format="#,##0"
    c=d.cell(r,13,f'=IF(K{r}="","",SUMIFS({oc("N")},{oc("C")},Products!A{pr},{oc("P")},{Y}))'); c.font=f(); c.number_format=CUR
d["K10"]="Sort this list in your spreadsheet app to rank best sellers."; d["K10"].font=f(size=8,italic=True,color="888888")
ch=BarChart(); ch.type="col"; ch.title="Gross Sales vs Net Profit by Month"; ch.height=8; ch.width=22
ch.add_data(Reference(d,min_col=3,max_col=3,min_row=11,max_row=23),titles_from_data=True)
ch.add_data(Reference(d,min_col=8,max_col=8,min_row=11,max_row=23),titles_from_data=True)
ch.set_categories(Reference(d,min_col=2,min_row=12,max_row=23))
ch.roundedCorners=False; ch.legend.overlay=False; ch.title.overlay=False; ch.x_axis.delete=False; ch.y_axis.delete=False
ch.series[0].graphicalProperties.solidFill=ACC; ch.series[1].graphicalProperties.solidFill=NAVY
d.add_chart(ch,"B27")
d["B45"]="Estimates only — not tax advice. Not affiliated with Etsy, Inc."; d["B45"].font=f(size=8,italic=True,color="888888")

wb.save(os.path.join(os.path.dirname(os.path.abspath(__file__)),"..","Etsy-Seller-Profit-Tracker.xlsx"))
