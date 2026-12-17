from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
import datetime as dt

F="Arial"; NAVY="1F3A5F"; ACC="2E86AB"; LIGHT="EAF2F8"; YEL="FFF4C2"
def f(**k): return Font(name=F, **k)
thin=Side(style="thin", color="D0D7DE"); box=Border(left=thin,right=thin,top=thin,bottom=thin)
hdr_fill=PatternFill("solid", fgColor=NAVY); in_fill=PatternFill("solid", fgColor=YEL)
CUR='$#,##0.00;($#,##0.00);"-"'; N=500

wb=Workbook()
# ---------- Start Here ----------
s=wb.active; s.title="Start Here"
s.column_dimensions["A"].width=3; s.column_dimensions["B"].width=34; s.column_dimensions["C"].width=60
s["B2"]="Freelancer Income, Expense & Tax Tracker"; s["B2"].font=f(size=20,bold=True,color=NAVY)
s["B3"]="Track what you earn, what you spend, and how much to set aside for taxes — all in one place."; s["B3"].font=f(size=11,italic=True,color="555555")
s["B5"]="YOUR SETTINGS"; s["B5"].font=f(bold=True,color=ACC,size=12)
settings=[("Business name","My Freelance Business","Shown on the Dashboard."),
          ("Tracking year",2027,"Only entries dated in this year count toward the Dashboard."),
          ("Tax set-aside rate",0.25,"Share of profit to reserve for income + self-employment tax. 25–30% is a common rule of thumb; ask a tax professional for your own rate."),
          ("Annual income goal",60000,"Your target revenue for the year.")]
for i,(k,v,c) in enumerate(settings):
    r=6+i; s.cell(r,2,k).font=f(bold=True); cell=s.cell(r,3,v); cell.font=f(color="0000FF"); cell.fill=in_fill; cell.border=box
    cell.comment=Comment(c,"Tracker")
s["C8"].number_format="0%"; s["C9"].number_format='$#,##0'; s["C7"].number_format="0"
s["B11"]="HOW TO USE"; s["B11"].font=f(bold=True,color=ACC,size=12)
steps=["1. Fill in the yellow cells above (they're the only settings you need).",
"2. Log every payment on the Income tab — one row per invoice. Set Status to Paid once the money lands.",
"3. Log every business cost on the Expenses tab and pick a Category from the dropdown.",
"4. Open the Dashboard: monthly totals, profit, tax to set aside and goal progress update automatically.",
"5. Edit the Categories tab to rename or add expense categories.",
"Colour key: yellow cells = type here · white cells with formulas = leave alone.",
"The first row on Income and Expenses is an example — overwrite or delete it.",
"Works in Microsoft Excel, Google Sheets (File › Import) and Apple Numbers.",
"Not tax advice. Figures are estimates to help you plan; confirm with a qualified professional."]
for i,t in enumerate(steps):
    c=s.cell(12+i,2,t); c.font=f(size=10); s.merge_cells(start_row=12+i,start_column=2,end_row=12+i,end_column=3)
s.sheet_view.showGridLines=False

# ---------- Categories ----------
cat=wb.create_sheet("Categories")
cats=["Software & Subscriptions","Equipment","Office Supplies","Internet & Phone","Travel","Meals (Business)","Marketing & Ads","Professional Fees","Education & Training","Bank & Payment Fees","Insurance","Home Office","Contractors","Other"]
cat["A1"]="Expense Categories"; cat["A1"].font=f(bold=True,color="FFFFFF"); cat["A1"].fill=hdr_fill
cat.column_dimensions["A"].width=30
for i,c in enumerate(cats):
    x=cat.cell(2+i,1,c); x.font=f(color="0000FF"); x.fill=in_fill; x.border=box
for r in range(2+len(cats),2+30):
    x=cat.cell(r,1); x.fill=in_fill; x.border=box; x.font=f(color="0000FF")

# ---------- Income ----------
inc=wb.create_sheet("Income")
ih=["Date","Client","Project / Description","Invoice #","Amount ($)","Status","Date Paid","Paid Amount ($)","Month","Year"]
widths=[13,22,32,12,14,12,13,15,8,8]
def header(ws,hs,ws_w,title,note):
    ws["A1"]=title; ws["A1"].font=f(size=14,bold=True,color=NAVY)
    ws["A2"]=note; ws["A2"].font=f(size=9,italic=True,color="777777")
    for j,(h,w) in enumerate(zip(hs,ws_w)):
        c=ws.cell(4,j+1,h); c.font=f(bold=True,color="FFFFFF"); c.fill=hdr_fill; c.alignment=Alignment(horizontal="center",wrap_text=True); c.border=box
        ws.column_dimensions[c.column_letter].width=w
    ws.freeze_panes="A5"
header(inc,ih,widths,"Income Log","Yellow columns are yours to fill. Grey columns calculate automatically. Row 5 is an example.")
grey=PatternFill("solid",fgColor="F2F2F2")
for r in range(5,5+N):
    for col in range(1,8):
        c=inc.cell(r,col); c.fill=in_fill; c.border=box; c.font=f(color="0000FF")
    inc.cell(r,1).number_format="yyyy-mm-dd"; inc.cell(r,7).number_format="yyyy-mm-dd"; inc.cell(r,5).number_format=CUR
    inc.cell(r,8,f'=IF(F{r}="Paid",E{r},0)').number_format=CUR
    inc.cell(r,9,f'=IF(A{r}="","",MONTH(A{r}))'); inc.cell(r,10,f'=IF(A{r}="","",YEAR(A{r}))')
    for col in (8,9,10):
        c=inc.cell(r,col); c.fill=grey; c.border=box; c.font=f(color="000000")
ex=[dt.date(2027,1,15),"Acme Co.","Website redesign — phase 1","INV-001",1800,"Paid",dt.date(2027,1,29)]
for j,v in enumerate(ex): inc.cell(5,j+1,v)
dv=DataValidation(type="list",formula1='"Paid,Unpaid,Overdue"',allow_blank=True); inc.add_data_validation(dv); dv.add(f"F5:F{4+N}")
dvd=DataValidation(type="date",operator="greaterThan",formula1="36526",allow_blank=True,error="Enter a date like 2027-01-15",showErrorMessage=True)
inc.add_data_validation(dvd); dvd.add(f"A5:A{4+N}"); dvd.add(f"G5:G{4+N}")

# ---------- Expenses ----------
exs=wb.create_sheet("Expenses")
eh=["Date","Vendor","Description","Category","Amount ($)","Deductible?","Deductible Amount ($)","Month","Year"]
header(exs,eh,[13,22,32,26,14,12,18,8,8],"Expense Log","Yellow columns are yours to fill. Grey columns calculate automatically. Row 5 is an example.")
for r in range(5,5+N):
    for col in range(1,7):
        c=exs.cell(r,col); c.fill=in_fill; c.border=box; c.font=f(color="0000FF")
    exs.cell(r,1).number_format="yyyy-mm-dd"; exs.cell(r,5).number_format=CUR
    exs.cell(r,7,f'=IF(F{r}="Yes",E{r},0)').number_format=CUR
    exs.cell(r,8,f'=IF(A{r}="","",MONTH(A{r}))'); exs.cell(r,9,f'=IF(A{r}="","",YEAR(A{r}))')
    for col in (7,8,9):
        c=exs.cell(r,col); c.fill=grey; c.border=box; c.font=f(color="000000")
for j,v in enumerate([dt.date(2027,1,3),"Adobe","Creative Cloud monthly","Software & Subscriptions",59.99,"Yes"]): exs.cell(5,j+1,v)
dv2=DataValidation(type="list",formula1="=Categories!$A$2:$A$31",allow_blank=True); exs.add_data_validation(dv2); dv2.add(f"D5:D{4+N}")
dv3=DataValidation(type="list",formula1='"Yes,No"',allow_blank=True); exs.add_data_validation(dv3); dv3.add(f"F5:F{4+N}")
exs.add_data_validation(dvd2:=DataValidation(type="date",operator="greaterThan",formula1="36526",allow_blank=True)); dvd2.add(f"A5:A{4+N}")

# ---------- Dashboard ----------
d=wb.create_sheet("Dashboard",1); d.sheet_view.showGridLines=False
for col,w in zip("ABCDEFGHI",[3,14,16,16,16,16,16,3,30]): d.column_dimensions[col].width=w
d["B2"]="='Start Here'!C6&\" — \"&'Start Here'!C7&\" Dashboard\""; d["B2"].font=f(size=18,bold=True,color=NAVY)
Y="'Start Here'!$C$7"; R=f"{N+4}"
kpis=[("Income received",f"=SUMIFS(Income!$H$5:$H${R},Income!$J$5:$J${R},{Y})",CUR),
      ("Expenses",f"=SUMIFS(Expenses!$E$5:$E${R},Expenses!$I$5:$I${R},{Y})",CUR),
      ("Net profit","=B6-C6",CUR),
      ("Tax to set aside",f"=MAX(0,SUMIFS(Income!$H$5:$H${R},Income!$J$5:$J${R},{Y})-SUMIFS(Expenses!$G$5:$G${R},Expenses!$I$5:$I${R},{Y}))*'Start Here'!$C$8",CUR),
      ("Unpaid invoices",f'=SUMIFS(Income!$E$5:$E${R},Income!$F$5:$F${R},"<>Paid",Income!$J$5:$J${R},{Y})',CUR),
      ("Goal progress",f"=IF('Start Here'!$C$9=0,0,B6/'Start Here'!$C$9)","0%")]
for j,(lab,fm,nf) in enumerate(kpis):
    col=2+j; l=d.cell(4,col,lab); l.font=f(size=9,bold=True,color="FFFFFF"); l.fill=PatternFill("solid",fgColor=ACC); l.alignment=Alignment(horizontal="center",wrap_text=True)
    v=d.cell(6,col,fm); v.number_format=nf; v.font=f(size=13,bold=True,color=NAVY); v.alignment=Alignment(horizontal="center"); v.fill=PatternFill("solid",fgColor=LIGHT)
    d.cell(5,col).fill=PatternFill("solid",fgColor=LIGHT)
d.row_dimensions[4].height=28; d.row_dimensions[6].height=26
d["B9"]="MONTHLY SUMMARY"; d["B9"].font=f(bold=True,color=ACC,size=12)
mh=["Month","Income","Expenses","Profit","Tax set-aside","Profit margin"]
for j,h in enumerate(mh):
    c=d.cell(10,2+j,h); c.font=f(bold=True,color="FFFFFF"); c.fill=hdr_fill; c.alignment=Alignment(horizontal="center"); c.border=box
months=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
for i,m in enumerate(months):
    r=11+i; n=i+1
    d.cell(r,2,m)
    d.cell(r,3,f"=SUMIFS(Income!$H$5:$H${R},Income!$I$5:$I${R},{n},Income!$J$5:$J${R},{Y})")
    d.cell(r,4,f"=SUMIFS(Expenses!$E$5:$E${R},Expenses!$H$5:$H${R},{n},Expenses!$I$5:$I${R},{Y})")
    d.cell(r,5,f"=C{r}-D{r}")
    d.cell(r,6,f"=MAX(0,C{r}-SUMIFS(Expenses!$G$5:$G${R},Expenses!$H$5:$H${R},{n},Expenses!$I$5:$I${R},{Y}))*'Start Here'!$C$8")
    d.cell(r,7,f"=IF(C{r}=0,0,E{r}/C{r})")
    for col in range(2,8):
        c=d.cell(r,col); c.border=box; c.font=f(); c.number_format=CUR if col<7 else '0.0%;(0.0%);"-"'
        if i%2: c.fill=PatternFill("solid",fgColor="F7F9FB")
r=23; d.cell(r,2,"Total").font=f(bold=True)
for col,L in zip(range(3,7),"CDEF"):
    c=d.cell(r,col,f"=SUM({L}11:{L}22)"); c.number_format=CUR; c.font=f(bold=True)
d.cell(r,7,"=IF(C23=0,0,E23/C23)").number_format='0.0%;(0.0%);"-"'; d.cell(r,7).font=f(bold=True)
for col in range(2,8): d.cell(r,col).border=Border(top=Side(style="medium",color=NAVY))
d["I9"]="EXPENSES BY CATEGORY"; d["I9"].font=f(bold=True,color=ACC,size=12)
d.column_dimensions["J"].width=16
for j,h in enumerate(["Category","Spent"]):
    c=d.cell(10,9+j,h); c.font=f(bold=True,color="FFFFFF"); c.fill=hdr_fill; c.border=box
for i in range(30):
    r=11+i
    d.cell(r,9,f'=IF(Categories!A{2+i}="","",Categories!A{2+i})').font=f(color="008000")
    c=d.cell(r,10,f'=IF(I{r}="","",SUMIFS(Expenses!$E$5:$E${R},Expenses!$D$5:$D${R},I{r},Expenses!$I$5:$I${R},{Y}))'); c.number_format=CUR; c.font=f()
ch=BarChart(); ch.type="col"; ch.title="Income vs Expenses by Month"; ch.height=8; ch.width=22
ch.add_data(Reference(d,min_col=3,max_col=4,min_row=10,max_row=22),titles_from_data=True)
ch.set_categories(Reference(d,min_col=2,min_row=11,max_row=22))
ch.roundedCorners=False; ch.legend.overlay=False; ch.title.overlay=False; ch.x_axis.delete=False; ch.y_axis.delete=False
ch.series[0].graphicalProperties.solidFill=ACC; ch.series[1].graphicalProperties.solidFill="E07A5F"
d.add_chart(ch,"B26")
d["B44"]="Estimates only — not tax advice."; d["B44"].font=f(size=8,italic=True,color="888888")
import os
wb.save(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "Freelancer-Income-Expense-Tax-Tracker.xlsx"))
