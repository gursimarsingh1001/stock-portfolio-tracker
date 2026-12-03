from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.utils import get_column_letter

def style(ws, header, widths):
    ws.freeze_panes = "B" + str(header+1)
    for c in ws[header]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="183B56")
    for i,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(i)].width=w
    ws.sheet_view.showGridLines=False

def inputs(ws, rows, cols):
    for r in rows:
        for c in cols:
            ws.cell(r,c).font=Font(color="0070C0")

w=Workbook()
s=w.active
s.title="Holdings"
s.append(["STOCK PORTFOLIO TRACKER | Illustrative prices"])
s.append(["Fictional holdings and prices; INR; no live market data"])
s.append([])
s.append(["Stock","Sector","Quantity","Buy price","Current price","Invested","Current value","Unrealized P/L","Return %","Weight %"])
for row in [
["DEMO-A","Banking",50,100,110],["DEMO-B","IT",20,500,475],
["DEMO-C","Consumer",40,250,285],["DEMO-D","Energy",30,300,315],
["DEMO-E","Healthcare",25,400,390],["DEMO-F","Industrial",60,150,165]]:
    s.append(row)
for r in range(5,11):
    for c,f in {"F":f"C{r}*D{r}","G":f"C{r}*E{r}","H":f"G{r}-F{r}","I":f"IFERROR(H{r}/F{r},0)","J":f"IFERROR(G{r}/$G$11,0)"}.items():
        s[f"{c}{r}"]="="+f
s.append(["TOTAL",None,None,None,None,"=SUM(F5:F10)","=SUM(G5:G10)","=SUM(H5:H10)","=IFERROR(H11/F11,0)","=SUM(J5:J10)"])
for r in range(5,12):
    for c in "IJ":
        s[f"{c}{r}"].number_format="0.00%"
style(s,4,[16,18,14,16,16,18,18,18,15,15])
inputs(s,range(5,11),range(1,6))
d=w.create_sheet("Dashboard")
d.append(["PORTFOLIO PERFORMANCE SUMMARY"])
d.append([])
d.append(["Invested (INR)","Current value (INR)","Unrealized P/L (INR)","Return %"])
d.append(["=Holdings!F11","=Holdings!G11","=Holdings!H11","=Holdings!I11"])
d["D4"].number_format="0.00%"
d.append([])
d.append(["Stock","Current value (INR)","Return %"])
for r in range(5,11):
    d.append([f"=Holdings!A{r}",f"=Holdings!G{r}",f"=Holdings!I{r}"])
for r in range(7,13):
    d[f"C{r}"].number_format="0.00%"
style(d,3,[22,23,24,18])
chart=PieChart()
chart.title="Portfolio allocation"
chart.add_data(Reference(d,min_col=2,min_row=6,max_row=12),titles_from_data=True)
chart.set_categories(Reference(d,min_col=1,min_row=7,max_row=12))
d.add_chart(chart,"A15")
w.save("Stock_Portfolio_Tracker.xlsx")
