#!/usr/bin/env python3
"""Build the English Excel companion for Customer Collections & Credit Control.

v5 (01/01/2027): payment plans and installments, expected payment dates from
customer behaviour, 13-week collection forecast in three scenarios, follow-up
segments and monthly snapshots. Detail sheets come before Summary and Guide is
last. Fictional SAMPLE data only. Yellow cells are inputs, blue cells formulas.
"""
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUT = Path(__file__).with_name("customer-collections-credit-control.xlsx")
AS_OF = date(2026, 12, 26)

CUSTOMERS = [
    ("C001","Nile Trading Co","Sara Mahmoud",30,120000,"Active","Retail",0,"On","Regular"),
    ("C002","Ahram Distribution Group","Karim Adel",45,130000,"Watch","Distribution",18000,"On","Needs Follow Up"),
    ("C003","Delta Food Establishment","Mona Sami",30,60000,"Watch","Food",0,"On","High Risk"),
    ("C004","Red Sea Hospitality Co","Sara Mahmoud",60,200000,"Active","Hospitality",35000,"On","Regular"),
    ("C005","Modern Cairo Stores","Karim Adel",21,50000,"Active","Retail",0,"Off","Needs Follow Up"),
    ("C006","Wadi Supplies Co","Mona Sami",30,90000,"Active","Supplies",6000,"On","Needs Follow Up"),
    ("C007","Sahara Logistics Group","Karim Adel",45,85000,"Credit Hold","Logistics",12000,"On","High Risk"),
    ("C008","Shams Electronics Co","Sara Mahmoud",14,55000,"Active","Electronics",0,"On","New"),
]
INVOICES = [
    ("INV-1001","C001",date(2026,12,1),date(2026,12,31),date(2027,1,5),48000),
    ("INV-1002","C001",date(2026,11,10),date(2026,12,10),None,36500),
    ("INV-1003","C001",date(2026,10,5),date(2026,11,4),None,22000),
    ("INV-1004","C002",date(2026,12,15),date(2027,1,29),date(2027,2,5),72000),
    ("INV-1005","C002",date(2026,11,1),date(2026,12,16),None,54000),
    ("INV-1006","C002",date(2026,9,20),date(2026,11,4),None,31000),
    ("INV-1007","C003",date(2026,11,25),date(2026,12,25),None,28500),
    ("INV-1008","C003",date(2026,10,18),date(2026,11,17),None,19750),
    ("INV-1009","C003",date(2026,8,10),date(2026,9,9),None,14200),
    ("INV-1010","C004",date(2026,12,10),date(2027,2,8),date(2027,2,15),96000),
    ("INV-1011","C004",date(2026,11,5),date(2027,1,4),None,64000),
    ("INV-1012","C004",date(2026,9,15),date(2026,11,14),None,45000),
    ("INV-1013","C005",date(2026,12,18),date(2027,1,8),date(2027,1,10),23750),
    ("INV-1014","C005",date(2026,11,20),date(2026,12,11),None,18250),
    ("INV-1015","C006",date(2026,11,28),date(2026,12,28),None,41000),
    ("INV-1016","C006",date(2026,10,12),date(2026,11,11),None,33500),
    ("INV-1017","C007",date(2026,10,1),date(2026,11,15),None,58000),
    ("INV-1018","C007",date(2026,8,15),date(2026,9,29),None,39000),
    ("INV-1019","C008",date(2026,12,20),date(2027,1,3),date(2027,1,3),26750),
    ("INV-1020","C008",date(2026,11,30),date(2026,12,14),None,15900),
    ("INV-1021","C001",date(2026,9,1),date(2026,10,1),None,40000),
    ("INV-1022","C004",date(2026,8,20),date(2026,10,19),None,80000),
    ("INV-1023","C006",date(2026,9,10),date(2026,10,10),None,30000),
    ("INV-1024","C008",date(2026,10,20),date(2026,11,3),None,21000),
]
ALLOCATIONS = [
    ("RCP-501",date(2026,9,28),"C001","INV-1021",40000,"Bank Transfer","Paid in full"),
    ("RCP-502",date(2026,10,5),"C004","INV-1022",80000,"Bank Transfer","Paid in full before due date"),
    ("RCP-503",date(2026,10,8),"C006","INV-1023",30000,"Bank Transfer","Paid in full"),
    ("RCP-504",date(2026,11,2),"C008","INV-1024",21000,"E-Wallet","Paid in full"),
    ("RCP-505",date(2026,12,8),"C001","INV-1002",20000,"Bank Transfer","Part payment"),
    ("RCP-506",date(2026,12,12),"C001","INV-1003",10000,"Cheque","Part payment"),
    ("RCP-507",date(2026,12,15),"C002","INV-1005",30000,"Bank Transfer","Part payment - promise kept"),
    ("RCP-508",date(2026,11,20),"C002","INV-1006",15000,"Bank Transfer","Part payment"),
    ("RCP-509",date(2026,12,2),"C003","INV-1008",9750,"Cash","Part payment"),
    ("RCP-510",date(2026,12,18),"C004","INV-1011",24000,"Bank Transfer","Part payment in advance"),
    ("RCP-511",date(2026,11,30),"C004","INV-1012",20000,"Cheque","Part payment"),
    ("RCP-512",date(2026,12,11),"C005","INV-1014",8250,"E-Wallet","Part payment"),
    ("RCP-513",date(2026,12,20),"C006","INV-1015",11000,"Bank Transfer","Part payment"),
    ("RCP-514",date(2026,11,25),"C007","INV-1017",18000,"Bank Transfer","Part payment"),
    ("RCP-515",date(2026,12,22),"C008","INV-1020",5900,"E-Wallet","Part payment - promise kept"),
]
PROMISES = [
    ("P-001","C002",date(2026,12,28),24000,"Pending","Balance of INV-1005"),
    ("P-002","C003",date(2026,12,20),10000,"Broken","No payment received - escalate"),
    ("P-003","C007",date(2026,12,30),20000,"Pending","Condition for partial credit release"),
    ("P-004","C001",date(2026,12,8),20000,"Kept","RCP-505"),
    ("P-005","C006",date(2027,1,5),15000,"Pending","From INV-1016"),
    ("P-006","C008",date(2026,12,22),5900,"Kept","RCP-515"),
    ("P-007","C005",date(2026,12,27),10000,"Pending","Balance of INV-1014"),
    ("P-008","C004",date(2026,12,18),24000,"Kept","RCP-510"),
]
TASKS = [
    ("T-001","C003","Collection Call",date(2026,12,27),"High","Open","Follow broken promise P-002 and request a written payment schedule"),
    ("T-002","C007","Visit",date(2026,12,28),"High","Open","Review credit hold and limit use before any new shipment"),
    ("T-003","C002","Email",date(2026,12,27),"Medium","Open","Send statement and confirm 28 December promise"),
    ("T-004","C001","Collection Call",date(2026,12,29),"Medium","Open","Confirm INV-1001 payment on time"),
    ("T-005","C008","Collection Call",date(2026,12,26),"Low","Completed","Confirmed - RCP-515 received"),
    ("T-006","C004","Meeting",date(2027,1,3),"Low","Open","Review 60-day terms and total exposure"),
    ("T-007","C006","Email",date(2026,12,30),"Medium","Open","Remind about overdue INV-1016"),
    ("T-008","C005","Collection Call",date(2026,12,27),"High","Open","Confirm promise P-007 before end of day"),
]
DISPUTES = [
    ("D-001","INV-1006","C002",6000,"Price Difference","Karim Adel",date(2026,12,10),date(2026,12,30),"Invalid - Recovery Pending","Agreed price list","Customer deducted on part payment"),
    ("D-002","INV-1009","C003",4200,"Quantity Shortage","Mona Sami",date(2026,11,28),date(2026,12,20),"Open","Signed delivery note","Decision date passed - escalate"),
    ("D-003","INV-1012","C004",5000,"Promotional Discount","Sara Mahmoud",date(2026,12,5),date(2027,1,4),"Valid for Customer","Seasonal offer agreement","Awaiting settlement approval"),
    ("D-004","INV-1018","C007",9000,"Damage","Karim Adel",date(2026,10,15),date(2026,11,15),"Written Off","Damage report","Approved write-off in sample"),
    ("D-005","INV-1003","C001",3000,"Early Payment Discount","Sara Mahmoud",date(2026,11,20),date(2026,12,5),"Recovered","Invoice terms","Discount taken outside discount period and recovered"),
]
CONTACTS = [
    ("CT-001","C003","INV-1009",date(2026,12,24),"Call","Review delivery note and final reply",date(2026,12,27),"Mona Sami"),
    ("CT-002","C007","INV-1017",date(2026,12,23),"Visit","Requested written payment schedule",date(2026,12,30),"Karim Adel"),
    ("CT-003","C002","INV-1005",date(2026,12,21),"Email","Promise confirmed",date(2026,12,28),"Karim Adel"),
    ("CT-004","C001","INV-1001",date(2026,12,24),"Call","Upcoming due date confirmed",date(2026,12,29),"Sara Mahmoud"),
    ("CT-005","C006","INV-1016",date(2026,12,18),"Email","Overdue invoice reminder",date(2026,12,27),"Mona Sami"),
    ("CT-006","C008","INV-1020",date(2026,12,20),"Call","Part payment received and balance promised",None,"Sara Mahmoud"),
]
PLANS = [
    ("PP-001","INV-1009",date(2026,12,1),14200,4,14,"Active","Mona Sami","Payment schedule requested after dispute"),
    ("PP-002","INV-1017",date(2026,11,20),40000,4,30,"Active","Karim Adel","Condition for reviewing credit hold"),
    ("PP-003","INV-1015",date(2026,12,20),30000,3,14,"Active","Mona Sami","Invoice balance in three payments"),
]
SNAPSHOTS = [
    ("SNAP-2026-10",date(2026,10,31),283450,53200,0.674,"October month-end snapshot"),
    ("SNAP-2026-11",date(2026,11,30),467600,209450,0.2611,"November month-end snapshot"),
]

NAVY="123F48"; TEAL="17505A"; LIGHT="EDF5F3"
YELLOW=PatternFill("solid",fgColor="FFF2CC"); BLUE=PatternFill("solid",fgColor="DDEBF7")
HEAD=PatternFill("solid",fgColor=NAVY); TITLE=PatternFill("solid",fgColor=NAVY)
SUB=PatternFill("solid",fgColor=TEAL); LIGHTF=PatternFill("solid",fgColor=LIGHT)
WHITE=Font(name="Calibri",bold=True,color="FFFFFF",size=11)
TITLEF=Font(name="Calibri",bold=True,color="FFFFFF",size=16)
SUBF=Font(name="Calibri",color="FFFFFF",size=10)
BOLD=Font(name="Calibri",bold=True,size=11); NORMAL=Font(name="Calibri",size=11)
SMALL=Font(name="Calibri",size=9,color="555555")
THIN=Side(style="thin",color="B9CBD1"); BORDER=Border(left=THIN,right=THIN,top=THIN,bottom=THIN)
CENTER=Alignment(horizontal="center",vertical="center",wrap_text=True)
LEFT=Alignment(horizontal="left",vertical="center",wrap_text=True)
RIGHT=Alignment(horizontal="right",vertical="center",wrap_text=True)
MONEY='#,##0.00'; PCT='0.0%'; DATEFMT='dd/mm/yyyy'; NUM='0.0'

HOME="Home"; SETTINGS="Settings"; CUST="Customers"; INV="Invoices"; ALLOC="Allocations"
PROM="Promises"; TASK="Tasks"; STMT="Customer Statement"; LADDER="Reminder Ladder"
DISP="Disputes"; CONT="Contact Log"; CREDIT="Credit Risk"; PLANS_S="Payment Plans"
INST="Plan Installments"; F4="Forecast 4 Weeks"; F13="Forecast 13 Weeks"; SNAP="Snapshots"
EFF="Efficiency Concentration"; PERF="Collector Performance"; LOCK="Month Lock Audit"
SUMMARY="Summary"; GUIDE="Guide"
SHEETS=[HOME,SETTINGS,CUST,INV,ALLOC,PROM,TASK,STMT,LADDER,DISP,CONT,CREDIT,PLANS_S,INST,F4,F13,SNAP,EFF,PERF,LOCK,SUMMARY,GUIDE]
CUST_LAST,INV_LAST,ALLOC_LAST,PROM_LAST,TASK_LAST=43,83,93,43,43
DISP_LAST,CONT_LAST,PLAN_LAST,INST_LAST,SNAP_LAST=43,63,33,83,33
ASOF="Settings!$B$3"

def setup(ws,widths,landscape=True):
    ws.sheet_view.rightToLeft=False; ws.sheet_properties.tabColor=TEAL
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    ws.page_setup.orientation="landscape" if landscape else "portrait"
    ws.page_setup.paperSize=ws.PAPERSIZE_A4; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.page_margins.left=ws.page_margins.right=.35; ws.page_margins.top=ws.page_margins.bottom=.45
    ws.oddHeader.center.text=f"{ws.title} - SAMPLE"; ws.oddFooter.center.text="Page &P of &N"
    ws.print_title_rows="1:3"; ws.sheet_properties.pageSetUpPr.fitToPage=True

def title(ws,heading,subtitle,last):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=last)
    c=ws.cell(row=1,column=1,value=heading); c.font=TITLEF; c.fill=TITLE; c.alignment=LEFT; ws.row_dimensions[1].height=30
    ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=last)
    c=ws.cell(row=2,column=1,value=subtitle); c.font=SUBF; c.fill=SUB; c.alignment=LEFT; ws.row_dimensions[2].height=22

def headers(ws,row,values):
    for i,v in enumerate(values,1):
        c=ws.cell(row=row,column=i,value=v); c.font=WHITE; c.fill=HEAD; c.alignment=CENTER; c.border=BORDER
    ws.row_dimensions[row].height=36; ws.freeze_panes=ws.cell(row=row+1,column=1).coordinate
    ws.auto_filter.ref=f"A{row}:{get_column_letter(len(values))}{row}"

def put(ws,r,c,v,fill=None,fmt=None,font=NORMAL,align=LEFT):
    x=ws.cell(row=r,column=c,value=v); x.font=font; x.alignment=align; x.border=BORDER
    if fill: x.fill=fill
    if fmt: x.number_format=fmt
    return x

def inp(ws,r,c,v,fmt=None,align=LEFT): return put(ws,r,c,v,YELLOW,fmt,NORMAL,align)
def form(ws,r,c,v,fmt=None,align=CENTER): return put(ws,r,c,v,BLUE,fmt,NORMAL,align)
def validation(ws,values,rng):
    dv=DataValidation(type="list",formula1='"'+",".join(values)+'"',allow_blank=True)
    dv.error="Choose a value from the list"; dv.prompt="Choose from the list"; ws.add_data_validation(dv); dv.add(rng)
def q(sheet): return f"'{sheet}'"

def build():
    wb=Workbook(); ws=wb.active; ws.title=HOME
    # Home
    setup(ws,[34,22,76],False); title(ws,"Customer Collections and Credit Control - Home","SAMPLE only | Start here | Yellow cells are inputs and blue cells are formulas | Dates are dd/mm/yyyy",3)
    home_kpis=[("Accounts receivable",f"={q(SUMMARY)}!B4",MONEY,"Open customer balances at the Settings as-of date."),
      ("Overdue",f"={q(SUMMARY)}!B5",MONEY,"Review Reminder Ladder for today's action order."),
      ("Missed payment-plan installments",f"={q(SUMMARY)}!B16",MONEY,"Active plans only; a plan does not create a new balance."),
      ("13-week expected collections",f"={q(SUMMARY)}!B18",MONEY,"Expected-date scenario, excluding current and after-horizon lines."),
      ("Open disputes",f"={q(SUMMARY)}!B12",NUM,"A dispute does not change a customer balance until settlement is approved.")]
    for i,(label,formula,fmt,note) in enumerate(home_kpis,4):
        put(ws,i,1,label,LIGHTF,font=BOLD); form(ws,i,2,formula,fmt); put(ws,i,3,note,font=SMALL)
    headers(ws,10,["Sheet","Open","Purpose"]); ws.auto_filter.ref=None
    purposes={SETTINGS:"As-of date and choices used by formulas",CUST:"Credit limits, segments, exposure and risk",INV:"Invoice balances, aging and expected payment dates",ALLOC:"Receipt allocations and payment behaviour",PROM:"Promises to pay and automatic status",TASK:"Collection follow-up tasks",STMT:"Customer statement for a chosen period",LADDER:"Reminder stages and pause reasons; nothing is sent",DISP:"Disputes and deductions",CONT:"Contact history and next follow-up",CREDIT:"Pre-sale credit check and risk grades",PLANS_S:"Installment payment plans linked to invoices",INST:"Installment schedule and paid allocation",F4:"Four-week promise-aware forecast",F13:"Thirteen-week forecast in three scenarios",SNAP:"Monthly AR, overdue and CEI snapshots",EFF:"CEI, ADD, concentration and monthly trend",PERF:"Collector performance",LOCK:"Month-lock and action-log record",SUMMARY:"KPIs and zero-difference checks after all detail",GUIDE:"How to use the workbook and its limits"}
    r=11
    for sheet in SHEETS[1:]:
        put(ws,r,1,sheet,LIGHTF if r%2 else None,font=BOLD)
        c=put(ws,r,2,"Open",align=CENTER); c.hyperlink=f"#'{sheet}'!A1"; c.font=Font(name="Calibri",bold=True,color=TEAL,underline="single")
        put(ws,r,3,purposes[sheet]); r+=1

    # Settings
    ws=wb.create_sheet(SETTINGS); setup(ws,[42,22,72],False)
    title(ws,"Settings","Change the yellow cells; detail formulas and Summary update from here",3)
    settings=[("As-of date",AS_OF,DATEFMT,"Aging, overdue, promises, plans and forecasts use this date."),
      ("Hold suggestion threshold (days)",60,NUM,"Suggest credit hold above this maximum overdue age."),
      ("Sales period days for DSO",138,NUM,"Earliest sample invoice to as-of date."),
      ("Statement customer code","C001",None,"Used by Customer Statement."),
      ("Statement from",date(2026,11,1),DATEFMT,"Statement period start."),
      ("Statement to",AS_OF,DATEFMT,"Statement period end."),
      ("Credit-check customer code","C002",None,"Used by Credit Risk."),
      ("Proposed sale amount",20000,MONEY,"Pre-sale credit check only; nothing changes automatically."),
      ("CEI period from",date(2026,12,1),DATEFMT,"Collection effectiveness period start."),
      ("CEI period to",AS_OF,DATEFMT,"Collection effectiveness period end.")]
    headers(ws,3,["Setting","Value","Note"]); ws.auto_filter.ref=None
    for i,(label,value,fmt,note) in enumerate(settings,4):
        # Settings values must be B3:B12 for formula references, so shift labels up after header is avoided below.
        pass
    # Rewrite compactly: labels in A3:A12, values B3:B12, notes C3:C12.
    for i,(label,value,fmt,note) in enumerate(settings,3):
        put(ws,i,1,label,LIGHTF,font=BOLD); inp(ws,i,2,value,fmt,CENTER); put(ws,i,3,note,font=SMALL)
    ws.freeze_panes="A3"

    # Customers
    ws=wb.create_sheet(CUST); setup(ws,[12,30,17,12,15,15,15,15,12,17,15,15,15,15,11,15,15,12,12,12,12,13,13,12,11,9,34,24])
    title(ws,"Customers and Credit Limits","SAMPLE | Yellow: customer, limit, status, group, pending orders, reminders and follow-up segment | Blue: balances, exposure, behaviour and risk",28)
    headers(ws,3,["Customer Code","Customer Name","Collector","Terms Days","Credit Limit","Credit Status","Group","Pending Orders","Reminders","Follow-Up Segment","Invoiced","Collected","Accounts Receivable","Overdue","Open Invoices","Total Exposure","Available Limit","Exposure Use","Max Overdue Days","Broken Promises","Open Disputes","Behaviour Late Days","Avg Days Late","On-Time Rate","Risk Score","Risk Grade","Suggested Action","Hold Suggestion"])
    for r in range(4,CUST_LAST+1):
        data=CUSTOMERS[r-4] if r-4<len(CUSTOMERS) else (None,)*10
        for c,v in enumerate(data,1): inp(ws,r,c,v,MONEY if c in (5,8) else NUM if c==4 else None,CENTER if c not in (2,3) else LEFT)
        g=f'$A{r}=""'
        form(ws,r,11,f'=IF({g},"",SUMIF({q(INV)}!$B$4:$B${INV_LAST},$A{r},{q(INV)}!$G$4:$G${INV_LAST}))',MONEY)
        form(ws,r,12,f'=IF({g},"",SUMIF({q(ALLOC)}!$C$4:$C${ALLOC_LAST},$A{r},{q(ALLOC)}!$E$4:$E${ALLOC_LAST}))',MONEY)
        form(ws,r,13,f'=IF({g},"",K{r}-L{r})',MONEY)
        form(ws,r,14,f'=IF({g},"",SUMIFS({q(INV)}!$I$4:$I${INV_LAST},{q(INV)}!$B$4:$B${INV_LAST},$A{r},{q(INV)}!$J$4:$J${INV_LAST},">0"))',MONEY)
        form(ws,r,15,f'=IF({g},"",COUNTIFS({q(INV)}!$B$4:$B${INV_LAST},$A{r},{q(INV)}!$I$4:$I${INV_LAST},">0"))',NUM)
        form(ws,r,16,f'=IF({g},"",M{r}+H{r})',MONEY); form(ws,r,17,f'=IF({g},"",E{r}-P{r})',MONEY)
        form(ws,r,18,f'=IF({g},"",IF(E{r}>0,P{r}/E{r},0))',PCT)
        form(ws,r,19,f'=IF({g},"",SUMPRODUCT(MAX(({q(INV)}!$B$4:$B${INV_LAST}=$A{r})*{q(INV)}!$U$4:$U${INV_LAST})))',NUM)
        form(ws,r,20,f'=IF({g},"",COUNTIFS({q(PROM)}!$B$4:$B${PROM_LAST},$A{r},{q(PROM)}!$G$4:$G${PROM_LAST},"Broken"))',NUM)
        form(ws,r,21,f'=IF({g},"",COUNTIFS({q(DISP)}!$C$4:$C${DISP_LAST},$A{r},{q(DISP)}!$N$4:$N${DISP_LAST},"Yes"))',NUM)
        form(ws,r,22,f'=IF({g},"",IF(SUMIF({q(ALLOC)}!$C$4:$C${ALLOC_LAST},$A{r},{q(ALLOC)}!$M$4:$M${ALLOC_LAST})>0,SUMIF({q(ALLOC)}!$C$4:$C${ALLOC_LAST},$A{r},{q(ALLOC)}!$L$4:$L${ALLOC_LAST})/SUMIF({q(ALLOC)}!$C$4:$C${ALLOC_LAST},$A{r},{q(ALLOC)}!$M$4:$M${ALLOC_LAST}),0))',NUM)
        form(ws,r,23,f'=IF({g},"",IF(L{r}>0,SUMIF({q(ALLOC)}!$C$4:$C${ALLOC_LAST},$A{r},{q(ALLOC)}!$K$4:$K${ALLOC_LAST})/L{r},0))',NUM)
        form(ws,r,24,f'=IF({g},"",IF(L{r}>0,SUMIF({q(ALLOC)}!$C$4:$C${ALLOC_LAST},$A{r},{q(ALLOC)}!$N$4:$N${ALLOC_LAST})/L{r},0))',PCT)
        form(ws,r,25,f'=IF({g},"",MIN(100,(IF(R{r}>1,30,IF(R{r}>.9,22,IF(R{r}>.75,14,IF(R{r}>.5,7,0)))))+(IF(M{r}>0,N{r}/M{r},0)>.5)*25+(IF(M{r}>0,N{r}/M{r},0)>.25)*(IF(M{r}>0,N{r}/M{r},0)<=.5)*16+(N{r}>0)*(IF(M{r}>0,N{r}/M{r},0)<=.25)*8+(IF(S{r}>90,20,IF(S{r}>60,15,IF(S{r}>30,10,IF(S{r}>0,5,0)))))+MIN(16,T{r}*8)+(U{r}>0)*7+IF(F{r}="Credit Hold",15,IF(F{r}="Watch",7,0))))',NUM)
        form(ws,r,26,f'=IF({g},"",IF(Y{r}<20,"A",IF(Y{r}<40,"B",IF(Y{r}<60,"C",IF(Y{r}<80,"D","E")))))')
        form(ws,r,27,f'=IF({g},"",IF(J{r}="High Risk","Escalate, review credit limit and request a written payment schedule",IF(Z{r}="A","Sell within limit with normal follow-up",IF(Z{r}="B","Sell within limit and confirm payment date",IF(Z{r}="C","Review before a new sale and request a firm promise",IF(Z{r}="D","Reduce exposure and escalate follow-up","Suggest credit hold until payment or written approval"))))))',align=LEFT)
        form(ws,r,28,f'=IF({g},"",IF(AND(F{r}<>"Credit Hold",OR(R{r}>1,S{r}>Settings!$B$4)),"Suggest credit hold",""))',align=LEFT)
    validation(ws,["Active","Watch","Credit Hold"],f"F4:F{CUST_LAST}")
    validation(ws,["On","Off"],f"I4:I{CUST_LAST}")
    validation(ws,["Regular","Needs Follow Up","High Risk","New"],f"J4:J{CUST_LAST}")

    # Invoices
    ws=wb.create_sheet(INV); setup(ws,[14,12,30,14,14,16,16,16,16,13,20,22,14,16,28,16,17,16,16,16,14])
    title(ws,"Invoices and Aging","SAMPLE | Paid is allocated from Allocations | Expected date is manual or due date plus rounded behaviour late days",21)
    headers(ws,3,["Invoice","Customer Code","Customer Name","Issue Date","Due Date","Manual Expected Date","Amount","Paid","Balance","Overdue Days","Aging Bucket","Status","Behaviour Days","Expected Payment Date","Expected Date Source","Stress Date","Collector","Paid to CEI End","Balance at CEI End","Weighted Overdue","Overdue Numeric"])
    for r in range(4,INV_LAST+1):
        data=INVOICES[r-4] if r-4<len(INVOICES) else (None,)*6
        inp(ws,r,1,data[0],align=CENTER); inp(ws,r,2,data[1],align=CENTER)
        form(ws,r,3,f'=IF($A{r}="","",IFERROR(INDEX({q(CUST)}!$B$4:$B${CUST_LAST},MATCH($B{r},{q(CUST)}!$A$4:$A${CUST_LAST},0)),"Unknown customer"))',align=LEFT)
        inp(ws,r,4,data[2],DATEFMT,CENTER); inp(ws,r,5,data[3],DATEFMT,CENTER); inp(ws,r,6,data[4],DATEFMT,CENTER); inp(ws,r,7,data[5],MONEY,CENTER)
        g=f'$A{r}=""'
        form(ws,r,8,f'=IF({g},"",SUMIF({q(ALLOC)}!$D$4:$D${ALLOC_LAST},$A{r},{q(ALLOC)}!$E$4:$E${ALLOC_LAST}))',MONEY)
        form(ws,r,9,f'=IF({g},"",G{r}-H{r})',MONEY)
        form(ws,r,10,f'=IF({g},"",IF(I{r}>0,MAX(0,{ASOF}-E{r}),0))',NUM)
        form(ws,r,11,f'=IF({g},"",IF(I{r}<=0,"Paid in Full",IF(J{r}=0,"Not Due",IF(J{r}<=30,"Overdue 1-30 Days",IF(J{r}<=60,"Overdue 31-60 Days",IF(J{r}<=90,"Overdue 61-90 Days","Overdue Over 90 Days"))))))',align=LEFT)
        form(ws,r,12,f'=IF({g},"",IF(I{r}<=0,"Paid in Full",IF(J{r}>0,IF(H{r}>0,"Part Paid and Overdue","Overdue"),IF(H{r}>0,"Part Paid - Not Due","Not Due"))))',align=LEFT)
        form(ws,r,13,f'=IF({g},"",IFERROR(INDEX({q(CUST)}!$V$4:$V${CUST_LAST},MATCH($B{r},{q(CUST)}!$A$4:$A${CUST_LAST},0)),0))',NUM)
        form(ws,r,14,f'=IF({g},"",IF(F{r}<>"",F{r},E{r}+ROUND(M{r},0)))',DATEFMT)
        form(ws,r,15,f'=IF({g},"",IF(F{r}<>"","Manual expected date",IF(M{r}>0,"Customer behaviour: due + "&ROUND(M{r},0)&" days","Due date")))',align=LEFT)
        form(ws,r,16,f'=IF({g},"",IF(OR(J{r}>0,IFERROR(INDEX({q(CUST)}!$J$4:$J${CUST_LAST},MATCH($B{r},{q(CUST)}!$A$4:$A${CUST_LAST},0)),"")="High Risk",IFERROR(INDEX({q(CUST)}!$Z$4:$Z${CUST_LAST},MATCH($B{r},{q(CUST)}!$A$4:$A${CUST_LAST},0)),"")="D",IFERROR(INDEX({q(CUST)}!$Z$4:$Z${CUST_LAST},MATCH($B{r},{q(CUST)}!$A$4:$A${CUST_LAST},0)),"")="E"),N{r}+14,N{r}))',DATEFMT)
        form(ws,r,17,f'=IF({g},"",IFERROR(INDEX({q(CUST)}!$C$4:$C${CUST_LAST},MATCH($B{r},{q(CUST)}!$A$4:$A${CUST_LAST},0)),""))',align=LEFT)
        form(ws,r,18,f'=IF({g},"",SUMIFS({q(ALLOC)}!$E$4:$E${ALLOC_LAST},{q(ALLOC)}!$D$4:$D${ALLOC_LAST},$A{r},{q(ALLOC)}!$B$4:$B${ALLOC_LAST},"<="&Settings!$B$12))',MONEY)
        form(ws,r,19,f'=IF({g},"",G{r}-R{r})',MONEY)
        form(ws,r,20,f'=IF({g},"",MAX(I{r},0)*J{r})',MONEY)
        form(ws,r,21,f'=IF({g},0,J{r})',NUM)

    # Allocations
    ws=wb.create_sheet(ALLOC); setup(ws,[14,14,12,14,16,17,34,30,14,12,16,18,16,16])
    title(ws,"Allocations","SAMPLE | One row allocates one receipt amount to one invoice | Helper columns calculate payment behaviour",14)
    headers(ws,3,["Receipt","Date","Customer Code","Invoice","Allocated Amount","Method","Note","Customer Name","Invoice Due Date","Late Days","Weighted Late","Positive Weighted Late","Late Amount","On-Time Amount"])
    for r in range(4,ALLOC_LAST+1):
        data=ALLOCATIONS[r-4] if r-4<len(ALLOCATIONS) else (None,)*7
        inp(ws,r,1,data[0],align=CENTER); inp(ws,r,2,data[1],DATEFMT,CENTER); inp(ws,r,3,data[2],align=CENTER); inp(ws,r,4,data[3],align=CENTER); inp(ws,r,5,data[4],MONEY,CENTER); inp(ws,r,6,data[5]); inp(ws,r,7,data[6])
        g=f'$A{r}=""'
        form(ws,r,8,f'=IF({g},"",IFERROR(INDEX({q(CUST)}!$B$4:$B${CUST_LAST},MATCH($C{r},{q(CUST)}!$A$4:$A${CUST_LAST},0)),"Unknown customer"))',align=LEFT)
        form(ws,r,9,f'=IF({g},"",IFERROR(INDEX({q(INV)}!$E$4:$E${INV_LAST},MATCH($D{r},{q(INV)}!$A$4:$A${INV_LAST},0)),""))',DATEFMT)
        form(ws,r,10,f'=IF({g},"",B{r}-I{r})',NUM); form(ws,r,11,f'=IF({g},"",J{r}*E{r})',MONEY)
        form(ws,r,12,f'=IF({g},"",MAX(J{r},0)*E{r})',MONEY); form(ws,r,13,f'=IF({g},"",IF(J{r}>0,E{r},0))',MONEY); form(ws,r,14,f'=IF({g},"",IF(J{r}<=0,E{r},0))',MONEY)
    validation(ws,["Bank Transfer","Cheque","Cash","E-Wallet"],f"F4:F{ALLOC_LAST}")

    # Promises and tasks
    ws=wb.create_sheet(PROM); setup(ws,[12,12,30,14,16,16,16,18,38,17])
    title(ws,"Promises to Pay","SAMPLE | A pending promise past its date is kept only if customer receipts from the promise date to as-of cover it",10)
    headers(ws,3,["Promise","Customer Code","Customer Name","Promise Date","Amount","Recorded Status","Calculated Status","Receipts in Window","Note","Collector"])
    for r in range(4,PROM_LAST+1):
        data=PROMISES[r-4] if r-4<len(PROMISES) else (None,)*6
        inp(ws,r,1,data[0],align=CENTER); inp(ws,r,2,data[1],align=CENTER)
        form(ws,r,3,f'=IF($A{r}="","",IFERROR(INDEX({q(CUST)}!$B$4:$B${CUST_LAST},MATCH($B{r},{q(CUST)}!$A$4:$A${CUST_LAST},0)),""))',align=LEFT)
        inp(ws,r,4,data[2],DATEFMT,CENTER); inp(ws,r,5,data[3],MONEY,CENTER); inp(ws,r,6,data[4],align=CENTER)
        form(ws,r,8,f'=IF($A{r}="","",SUMIFS({q(ALLOC)}!$E$4:$E${ALLOC_LAST},{q(ALLOC)}!$C$4:$C${ALLOC_LAST},$B{r},{q(ALLOC)}!$B$4:$B${ALLOC_LAST},">="&$D{r},{q(ALLOC)}!$B$4:$B${ALLOC_LAST},"<="&{ASOF}))',MONEY)
        form(ws,r,7,f'=IF($A{r}="","",IF(OR(F{r}="Kept",F{r}="Broken"),F{r},IF({ASOF}>D{r},IF(H{r}>=E{r},"Kept","Broken"),"Pending")))')
        inp(ws,r,9,data[5]); form(ws,r,10,f'=IF($A{r}="","",IFERROR(INDEX({q(CUST)}!$C$4:$C${CUST_LAST},MATCH($B{r},{q(CUST)}!$A$4:$A${CUST_LAST},0)),""))',align=LEFT)
    validation(ws,["Pending","Kept","Broken"],f"F4:F{PROM_LAST}")

    ws=wb.create_sheet(TASK); setup(ws,[12,12,30,18,14,12,12,58,17])
    title(ws,"Collection Tasks","SAMPLE | Order the day by priority and due date",9)
    headers(ws,3,["Task","Customer Code","Customer Name","Type","Due Date","Priority","Status","Next Action","Collector"])
    for r in range(4,TASK_LAST+1):
        data=TASKS[r-4] if r-4<len(TASKS) else (None,)*7
        inp(ws,r,1,data[0],align=CENTER); inp(ws,r,2,data[1],align=CENTER)
        form(ws,r,3,f'=IF($A{r}="","",IFERROR(INDEX({q(CUST)}!$B$4:$B${CUST_LAST},MATCH($B{r},{q(CUST)}!$A$4:$A${CUST_LAST},0)),""))',align=LEFT)
        inp(ws,r,4,data[2]); inp(ws,r,5,data[3],DATEFMT,CENTER); inp(ws,r,6,data[4],align=CENTER); inp(ws,r,7,data[5],align=CENTER); inp(ws,r,8,data[6])
        form(ws,r,9,f'=IF($A{r}="","",IFERROR(INDEX({q(CUST)}!$C$4:$C${CUST_LAST},MATCH($B{r},{q(CUST)}!$A$4:$A${CUST_LAST},0)),""))',align=LEFT)
    validation(ws,["Collection Call","Visit","Email","Meeting"],f"D4:D{TASK_LAST}")
    validation(ws,["High","Medium","Low"],f"F4:F{TASK_LAST}"); validation(ws,["Open","Completed"],f"G4:G{TASK_LAST}")

    # Customer statement
    ws=wb.create_sheet(STMT); setup(ws,[18,22,42,18,18,20],False)
    title(ws,"Customer Statement","SAMPLE | Choose customer and period in Settings | Opening, period totals and closing are formulas; detail rows below are the sample movements",6)
    stmt_metrics=[("Customer",f'=IFERROR(INDEX({q(CUST)}!$B$4:$B${CUST_LAST},MATCH(Settings!$B$6,{q(CUST)}!$A$4:$A${CUST_LAST},0)),"Unknown customer")',None),
      ("Opening balance",f'=SUMIFS({q(INV)}!$G$4:$G${INV_LAST},{q(INV)}!$B$4:$B${INV_LAST},Settings!$B$6,{q(INV)}!$D$4:$D${INV_LAST},"<"&Settings!$B$7)-SUMIFS({q(ALLOC)}!$E$4:$E${ALLOC_LAST},{q(ALLOC)}!$C$4:$C${ALLOC_LAST},Settings!$B$6,{q(ALLOC)}!$B$4:$B${ALLOC_LAST},"<"&Settings!$B$7)',MONEY),
      ("Invoices in period",f'=SUMIFS({q(INV)}!$G$4:$G${INV_LAST},{q(INV)}!$B$4:$B${INV_LAST},Settings!$B$6,{q(INV)}!$D$4:$D${INV_LAST},">="&Settings!$B$7,{q(INV)}!$D$4:$D${INV_LAST},"<="&Settings!$B$8)',MONEY),
      ("Receipts in period",f'=SUMIFS({q(ALLOC)}!$E$4:$E${ALLOC_LAST},{q(ALLOC)}!$C$4:$C${ALLOC_LAST},Settings!$B$6,{q(ALLOC)}!$B$4:$B${ALLOC_LAST},">="&Settings!$B$7,{q(ALLOC)}!$B$4:$B${ALLOC_LAST},"<="&Settings!$B$8)',MONEY),
      ("Closing balance","=B5+B6-B7",MONEY),("Check: closing - detail running","=B8-F15",MONEY)]
    for i,(label,formula,fmt) in enumerate(stmt_metrics,4):
        put(ws,i,1,label,LIGHTF,font=BOLD); form(ws,i,2,formula,fmt,LEFT if i==4 else CENTER)
    headers(ws,11,["Date","Document","Movement","Debit - Invoices","Credit - Receipts","Running Balance"])
    moves=[(date(2026,11,10),"INV-1002","Invoice",36500,0),(date(2026,12,1),"INV-1001","Invoice",48000,0),
           (date(2026,12,8),"RCP-505","Receipt on INV-1002",0,20000),(date(2026,12,12),"RCP-506","Receipt on INV-1003",0,10000)]
    for i,m in enumerate(moves,12):
        inp(ws,i,1,m[0],DATEFMT,CENTER); inp(ws,i,2,m[1],align=CENTER); inp(ws,i,3,m[2]); inp(ws,i,4,m[3],MONEY,CENTER); inp(ws,i,5,m[4],MONEY,CENTER)
        form(ws,i,6,f'=IF(A{i}="","",{("$B$5" if i==12 else f"F{i-1}")}+D{i}-E{i})',MONEY)

    # Reminder ladder
    ws=wb.create_sheet(LADDER); setup(ws,[14,12,17,14,16,12,22,42,18,52,14,14])
    title(ws,"Reminder Ladder","SAMPLE | Calculated work queue only; nothing is sent | Pause reasons include dispute, near promise, recent contact, reminders off and a current payment plan",12)
    headers(ws,3,["Invoice","Customer Code","Collector","Due Date","Balance","Overdue Days","Stage","Suggested Action","Follow-Up Status","Pause Reason","Last Contact","Current Plan"])
    for r in range(4,INV_LAST+1):
        ir=r
        form(ws,r,1,f'=IF({q(INV)}!A{ir}="","",{q(INV)}!A{ir})'); form(ws,r,2,f'=IF($A{r}="","",{q(INV)}!B{ir})')
        form(ws,r,3,f'=IF($A{r}="","",{q(INV)}!Q{ir})',align=LEFT); form(ws,r,4,f'=IF($A{r}="","",{q(INV)}!E{ir})',DATEFMT)
        form(ws,r,5,f'=IF($A{r}="","",{q(INV)}!I{ir})',MONEY); form(ws,r,6,f'=IF($A{r}="","",{q(INV)}!J{ir})',NUM)
        days=f'({q(INV)}!E{ir}-{ASOF})'
        form(ws,r,7,f'=IF($A{r}="","",IF(OR(E{r}<=0,{days}>3),"",IF({days}>=1,"Pre-Due Reminder",IF({days}=0,"Due Today",IF(F{r}<=7,"First Reminder",IF(F{r}<=14,"Follow Up",IF(F{r}<=29,"Call and Statement",IF(F{r}<=59,"Formal Notice","Escalate and Review Credit Hold")))))))',align=LEFT)
        form(ws,r,8,f'=IF(G{r}="","",IF(G{r}="Pre-Due Reminder","Confirm payment date and method",IF(G{r}="Due Today","Confirm payment today",IF(G{r}="First Reminder","Send a friendly reminder with invoice and amount",IF(G{r}="Follow Up","Call the customer and request a firm payment date",IF(G{r}="Call and Statement","Call, send a statement and request a written promise",IF(G{r}="Formal Notice","Formal notice and review credit limit","Escalate and review credit hold before a new sale")))))))',align=LEFT)
        form(ws,r,11,f'=IF($A{r}="","",SUMPRODUCT(MAX(({q(CONT)}!$B$4:$B${CONT_LAST}=$B{r})*(({q(CONT)}!$D$4:$D${CONT_LAST}=$A{r})+({q(CONT)}!$D$4:$D${CONT_LAST}=""))*{q(CONT)}!$J$4:$J${CONT_LAST})))',DATEFMT)
        form(ws,r,12,f'=IF($A{r}="","",COUNTIFS({q(PLANS_S)}!$B$4:$B${PLAN_LAST},$A{r},{q(PLANS_S)}!$S$4:$S${PLAN_LAST},"Active - Current"))',NUM)
        reason=(f'IF(IFERROR(INDEX({q(CUST)}!$I$4:$I${CUST_LAST},MATCH($B{r},{q(CUST)}!$A$4:$A${CUST_LAST},0)),"")="Off","Reminders off for this customer. ","")&'
                f'IF(COUNTIFS({q(DISP)}!$B$4:$B${DISP_LAST},$A{r},{q(DISP)}!$N$4:$N${DISP_LAST},"Yes")>0,"Open dispute on invoice. ","")&'
                f'IF(COUNTIFS({q(PROM)}!$B$4:$B${PROM_LAST},$B{r},{q(PROM)}!$G$4:$G${PROM_LAST},"Pending",{q(PROM)}!$D$4:$D${PROM_LAST},">="&{ASOF},{q(PROM)}!$D$4:$D${PROM_LAST},"<="&{ASOF}+7)>0,"Promise due within 7 days. ","")&'
                f'IF(AND(K{r}>0,{ASOF}-K{r}<=6,F{r}<30),"Recent customer contact. ","")&'
                f'IF(L{r}>0,"Active payment plan is current. ","")')
        form(ws,r,10,f'=IF(G{r}="","",{reason})',align=LEFT)
        form(ws,r,9,f'=IF(G{r}="","No Action Yet",IF(J{r}<>"","Paused","Action Needed"))')

    # Disputes
    ws=wb.create_sheet(DISP); setup(ws,[12,14,12,30,16,24,17,14,14,26,12,14,20,10,30,38])
    title(ws,"Disputes and Deductions","SAMPLE | Follow-up record only; customer balance does not change until a settlement or credit note is approved",16)
    headers(ws,3,["Dispute","Invoice","Customer Code","Customer Name","Amount","Reason","Owner","Opened","Decision Date","Status","Age Days","Days to Decision","Deadline State","Open","Evidence","Note"])
    for r in range(4,DISP_LAST+1):
        data=DISPUTES[r-4] if r-4<len(DISPUTES) else (None,)*11
        inp(ws,r,1,data[0],align=CENTER); inp(ws,r,2,data[1],align=CENTER); inp(ws,r,3,data[2],align=CENTER)
        form(ws,r,4,f'=IF($A{r}="","",IFERROR(INDEX({q(CUST)}!$B$4:$B${CUST_LAST},MATCH($C{r},{q(CUST)}!$A$4:$A${CUST_LAST},0)),""))',align=LEFT)
        inp(ws,r,5,data[3],MONEY,CENTER); inp(ws,r,6,data[4]); inp(ws,r,7,data[5]); inp(ws,r,8,data[6],DATEFMT,CENTER); inp(ws,r,9,data[7],DATEFMT,CENTER); inp(ws,r,10,data[8])
        g=f'$A{r}=""'
        form(ws,r,11,f'=IF({g},"",MAX(0,{ASOF}-H{r}))',NUM); form(ws,r,12,f'=IF({g},"",I{r}-{ASOF})',NUM)
        form(ws,r,14,f'=IF({g},"",IF(OR(J{r}="Open",J{r}="Invalid - Recovery Pending"),"Yes","No"))')
        form(ws,r,13,f'=IF({g},"",IF(N{r}="No","Closed",IF(L{r}<0,"Decision Overdue",IF(L{r}<=7,"Decision Due Soon","On Time"))))')
        inp(ws,r,15,data[9]); inp(ws,r,16,data[10])
    validation(ws,["Price Difference","Quantity Shortage","Damage","Promotional Discount","Early Payment Discount","Freight","Missing Document","Other Documented Reason"],f"F4:F{DISP_LAST}")
    validation(ws,["Open","Valid for Customer","Invalid - Recovery Pending","Recovered","Written Off","Closed"],f"J4:J{DISP_LAST}")

    # Contacts
    ws=wb.create_sheet(CONT); setup(ws,[12,12,30,14,14,14,48,16,17,14])
    title(ws,"Contact Log","SAMPLE | Record each call, message or visit, its outcome and next follow-up",10)
    headers(ws,3,["Contact","Customer Code","Customer Name","Invoice","Date","Channel","Outcome","Next Follow-Up","Owner","Contact Date Numeric"])
    # Reorder seed to match headers: id,customer,invoice,date,channel,outcome,next,owner
    for r in range(4,CONT_LAST+1):
        data=CONTACTS[r-4] if r-4<len(CONTACTS) else (None,)*8
        inp(ws,r,1,data[0],align=CENTER); inp(ws,r,2,data[1],align=CENTER)
        form(ws,r,3,f'=IF($A{r}="","",IFERROR(INDEX({q(CUST)}!$B$4:$B${CUST_LAST},MATCH($B{r},{q(CUST)}!$A$4:$A${CUST_LAST},0)),""))',align=LEFT)
        inp(ws,r,4,data[2],align=CENTER); inp(ws,r,5,data[3],DATEFMT,CENTER); inp(ws,r,6,data[4],align=CENTER); inp(ws,r,7,data[5]); inp(ws,r,8,data[6],DATEFMT,CENTER); inp(ws,r,9,data[7])
        form(ws,r,10,f'=IF($A{r}="",0,E{r})',DATEFMT)
    validation(ws,["Call","Email","Visit","Meeting","Message"],f"F4:F{CONT_LAST}")

    # Credit risk
    ws=wb.create_sheet(CREDIT); setup(ws,[38,24,76],False)
    title(ws,"Credit Check and Risk","SAMPLE | Choose customer and proposed sale in Settings | Suggestion only; status and limit never change automatically",3)
    cm=f'MATCH(Settings!$B$9,{q(CUST)}!$A$4:$A${CUST_LAST},0)'
    def custcol(col): return f'IFERROR(INDEX({q(CUST)}!${col}$4:${col}${CUST_LAST},{cm}),0)'
    metrics=[("Customer",f'=IFERROR(INDEX({q(CUST)}!$B$4:$B${CUST_LAST},{cm}),"Unknown customer")',None),
      ("Follow-up segment",f'=IFERROR(INDEX({q(CUST)}!$J$4:$J${CUST_LAST},{cm}),"")',None),
      ("Accounts receivable",f'={custcol("M")}',MONEY),("Pending orders",f'={custcol("H")}',MONEY),
      ("Current exposure",f'={custcol("P")}',MONEY),("Proposed sale","=Settings!$B$10",MONEY),
      ("Exposure after sale","=B8+B9",MONEY),("Credit limit",f'={custcol("E")}',MONEY),
      ("Available after sale","=B11-B10",MONEY),("Limit use after sale",'=IF(B11>0,B10/B11,0)',PCT),
      ("Risk grade and score",f'=IFERROR(INDEX({q(CUST)}!$Z$4:$Z${CUST_LAST},{cm})&" ("&INDEX({q(CUST)}!$Y$4:$Y${CUST_LAST},{cm})&" of 100)","")',None),
      ("Decision",f'=IF(OR(IFERROR(INDEX({q(CUST)}!$F$4:$F${CUST_LAST},{cm}),"")="Credit Hold",B10>B11),"Suggest Credit Hold",IF(OR(B13>.9,{custcol("S")}>Settings!$B$4,{custcol("T")}>0,{custcol("U")}>0,B5="High Risk",B5="New"),"Review First","Sell Within Limit"))',None),
      ("Reasons",f'=IF(B15="Sell Within Limit","Exposure after sale is within the limit and no current warning applies.",IF(B10>B11,"Exposure after sale exceeds the credit limit. ","")&IF(B5="High Risk","High Risk follow-up segment. ","")&IF(B5="New","New customer segment. ","")&IF({custcol("T")}>0,"Broken promises exist. ","")&IF({custcol("U")}>0,"Open disputes exist. ",""))',None)]
    # Metrics occupy B4:B16; formulas above use that layout.
    for i,(label,formula,fmt) in enumerate(metrics,4):
        put(ws,i,1,label,LIGHTF,font=BOLD); form(ws,i,2,formula,fmt,LEFT if fmt is None else CENTER)
        put(ws,i,3,"Suggestion only." if label in ("Decision","Reasons") else "",font=SMALL)
    headers(ws,18,["Customer Code","Customer Name","Segment","Exposure","Available","Limit Use","Overdue","Max Overdue","Risk Grade","Suggested Action"])
    ws.auto_filter.ref=None
    for i in range(8):
        r=19+i; cr=4+i
        form(ws,r,1,f'={q(CUST)}!A{cr}'); form(ws,r,2,f'={q(CUST)}!B{cr}',align=LEFT); form(ws,r,3,f'={q(CUST)}!J{cr}')
        form(ws,r,4,f'={q(CUST)}!P{cr}',MONEY); form(ws,r,5,f'={q(CUST)}!Q{cr}',MONEY); form(ws,r,6,f'={q(CUST)}!R{cr}',PCT)
        form(ws,r,7,f'={q(CUST)}!N{cr}',MONEY); form(ws,r,8,f'={q(CUST)}!S{cr}',NUM); form(ws,r,9,f'={q(CUST)}!Z{cr}'); form(ws,r,10,f'={q(CUST)}!AA{cr}',align=LEFT)

    # Payment plans
    ws=wb.create_sheet(PLANS_S); setup(ws,[12,14,12,30,14,16,12,12,14,17,38,16,16,13,16,16,16,16,24])
    title(ws,"Payment Plans","SAMPLE | Paid is invoice allocations from plan start to as-of, capped at plan amount | A plan does not create a new balance",19)
    headers(ws,3,["Plan","Invoice","Customer Code","Customer Name","Start Date","Plan Amount","Installments","Interval Days","Recorded Status","Owner","Note","Paid","Remaining","Due Installments","Due to Date","Missed","Next Date","Next Amount","Calculated Status"])
    for r in range(4,PLAN_LAST+1):
        data=PLANS[r-4] if r-4<len(PLANS) else (None,)*9
        inp(ws,r,1,data[0],align=CENTER); inp(ws,r,2,data[1],align=CENTER)
        form(ws,r,3,f'=IF($A{r}="","",IFERROR(INDEX({q(INV)}!$B$4:$B${INV_LAST},MATCH($B{r},{q(INV)}!$A$4:$A${INV_LAST},0)),""))')
        form(ws,r,4,f'=IF($A{r}="","",IFERROR(INDEX({q(CUST)}!$B$4:$B${CUST_LAST},MATCH($C{r},{q(CUST)}!$A$4:$A${CUST_LAST},0)),""))',align=LEFT)
        inp(ws,r,5,data[2],DATEFMT,CENTER); inp(ws,r,6,data[3],MONEY,CENTER); inp(ws,r,7,data[4],NUM,CENTER); inp(ws,r,8,data[5],NUM,CENTER); inp(ws,r,9,data[6],align=CENTER); inp(ws,r,10,data[7]); inp(ws,r,11,data[8])
        g=f'$A{r}=""'
        form(ws,r,12,f'=IF({g},"",MIN(F{r},SUMIFS({q(ALLOC)}!$E$4:$E${ALLOC_LAST},{q(ALLOC)}!$D$4:$D${ALLOC_LAST},$B{r},{q(ALLOC)}!$B$4:$B${ALLOC_LAST},">="&$E{r},{q(ALLOC)}!$B$4:$B${ALLOC_LAST},"<="&{ASOF})))',MONEY)
        form(ws,r,13,f'=IF({g},"",MAX(0,F{r}-L{r}))',MONEY)
        form(ws,r,14,f'=IF({g},"",IF(E{r}>{ASOF},0,MIN(G{r},INT(({ASOF}-E{r})/H{r})+1)))',NUM)
        form(ws,r,15,f'=IF({g},"",IF(N{r}>=G{r},F{r},ROUND(F{r}/G{r},2)*N{r}))',MONEY)
        form(ws,r,16,f'=IF({g},"",IF(I{r}="Active",MAX(0,O{r}-L{r}),0))',MONEY)
        form(ws,r,17,f'=IF({g},"",IF(OR(L{r}>=F{r},N{r}>=G{r}),"",E{r}+N{r}*H{r}))',DATEFMT)
        form(ws,r,18,f'=IF({g},"",IF(Q{r}="","",IF(N{r}+1<G{r},ROUND(F{r}/G{r},2),F{r}-ROUND(F{r}/G{r},2)*(G{r}-1))))',MONEY)
        form(ws,r,19,f'=IF({g},"",IF(I{r}="Cancelled","Cancelled",IF(OR(L{r}>=F{r},I{r}="Completed"),"Completed",IF(P{r}>0,"Active - Installment Missed","Active - Current"))))',align=LEFT)
    validation(ws,["Active","Completed","Cancelled"],f"I4:I{PLAN_LAST}")
    validation(ws,["7","14","30"],f"H4:H{PLAN_LAST}")

    # Installments
    ws=wb.create_sheet(INST); setup(ws,[12,12,14,12,14,16,14,16,16,16,16,18])
    title(ws,"Plan Installments","SAMPLE | Equal installments with rounding remainder in the last installment | Paid allocation follows plan paid amount",12)
    headers(ws,3,["Plan","Installment No","Invoice","Customer Code","Installment Date","Installment Amount","Cumulative","Paid from Installment","Remaining","State","Plan Paid","Plan Amount"])
    seed_inst=[("PP-001",1),("PP-001",2),("PP-001",3),("PP-001",4),("PP-002",1),("PP-002",2),("PP-002",3),("PP-002",4),("PP-003",1),("PP-003",2),("PP-003",3)]
    for r in range(4,INST_LAST+1):
        data=seed_inst[r-4] if r-4<len(seed_inst) else (None,None)
        inp(ws,r,1,data[0],align=CENTER); inp(ws,r,2,data[1],NUM,CENTER); g=f'$A{r}=""'
        pm=f'MATCH($A{r},{q(PLANS_S)}!$A$4:$A${PLAN_LAST},0)'
        def pcol(col): return f'IFERROR(INDEX({q(PLANS_S)}!${col}$4:${col}${PLAN_LAST},{pm}),"")'
        form(ws,r,3,f'=IF({g},"",{pcol("B")})'); form(ws,r,4,f'=IF({g},"",{pcol("C")})')
        form(ws,r,5,f'=IF({g},"",{pcol("E")}+($B{r}-1)*{pcol("H")})',DATEFMT)
        form(ws,r,12,f'=IF({g},"",{pcol("F")})',MONEY); form(ws,r,11,f'=IF({g},"",{pcol("L")})',MONEY)
        form(ws,r,6,f'=IF({g},"",IF($B{r}<{pcol("G")},ROUND(L{r}/{pcol("G")},2),L{r}-ROUND(L{r}/{pcol("G")},2)*({pcol("G")}-1)))',MONEY)
        form(ws,r,7,f'=IF({g},"",SUMIFS($F$4:$F${INST_LAST},$A$4:$A${INST_LAST},$A{r},$B$4:$B${INST_LAST},"<="&$B{r}))',MONEY)
        form(ws,r,8,f'=IF({g},"",MAX(0,MIN(F{r},K{r}-(G{r}-F{r}))))',MONEY)
        form(ws,r,9,f'=IF({g},"",F{r}-H{r})',MONEY)
        form(ws,r,10,f'=IF({g},"",IF(I{r}<=0,"Paid",IF(E{r}<={ASOF},"Missed","Upcoming")))')

    # Forecast 4 weeks
    ws=wb.create_sheet(F4); setup(ws,[14,14,14,20,22,20,58],False)
    title(ws,"Forecast 4 Weeks","SAMPLE | Pending promises first, then due balances not covered by a promise, without double counting",7)
    headers(ws,3,["Week","From","To","Pending Promises","Due Not Covered by Promise","Expected Collections","Note"])
    due_unpromised=[63000,80500,0,0]
    for w in range(4):
        r=4+w; put(ws,r,1,w+1,LIGHTF,font=BOLD,align=CENTER)
        form(ws,r,2,f'={ASOF}+{w*7}',DATEFMT); form(ws,r,3,f'={ASOF}+{w*7+6}',DATEFMT)
        form(ws,r,4,f'=SUMIFS({q(PROM)}!$E$4:$E${PROM_LAST},{q(PROM)}!$G$4:$G${PROM_LAST},"Pending",{q(PROM)}!$D$4:$D${PROM_LAST},">="&B{r},{q(PROM)}!$D$4:$D${PROM_LAST},"<="&C{r})',MONEY)
        inp(ws,r,5,due_unpromised[w],MONEY,CENTER); form(ws,r,6,f'=D{r}+E{r}',MONEY)
        put(ws,r,7,"Due-not-covered is the promise-coverage result from the web logic; update it when promises or due balances change materially.",font=SMALL)
    put(ws,8,1,"Total",LIGHTF,font=BOLD,align=CENTER)
    for c in (4,5,6): form(ws,8,c,f'=SUM({get_column_letter(c)}4:{get_column_letter(c)}7)',MONEY)
    put(ws,9,1,"Overdue without enough promise",LIGHTF,font=BOLD); ws.merge_cells("A9:E9")
    form(ws,9,6,f'=SUM({q(CUST)}!N4:N{CUST_LAST})-MIN(SUM({q(CUST)}!N4:N{CUST_LAST}),SUMIF({q(PROM)}!$G$4:$G${PROM_LAST},"Pending",{q(PROM)}!$E$4:$E${PROM_LAST}))',MONEY)

    # Forecast 13 weeks
    ws=wb.create_sheet(F13); setup(ws,[34,14,14,24,28,28],False)
    title(ws,"Forecast 13 Weeks","SAMPLE | Open invoice balances only; promises are not added again | Stress adds 14 days to overdue, High Risk segment or grade D/E invoices",6)
    headers(ws,3,["Period","From","To","Contractual Due Date","Expected Date and Behaviour","Stress Scenario"])
    rows=[("Current at or before as-of",None,0)]+[(f"Week {w+1}",w*7+1,(w+1)*7) for w in range(13)]+[("After week 13",92,None)]
    for i,(label,start,end) in enumerate(rows,4):
        put(ws,i,1,label,LIGHTF if i in (4,18) else None,font=BOLD if i in (4,18) else NORMAL)
        if start is None: put(ws,i,2,"-",align=CENTER)
        else: form(ws,i,2,f'={ASOF}+{start}',DATEFMT)
        if end is None: put(ws,i,3,"-",align=CENTER)
        else: form(ws,i,3,f'={ASOF}+{end}',DATEFMT)
        for c,col in [(4,"E"),(5,"N"),(6,"P")]:
            rng=f'{q(INV)}!${col}$4:${col}${INV_LAST}'; bal=f'{q(INV)}!$I$4:$I${INV_LAST}'
            if i==4: formula=f'=SUMIFS({bal},{bal},">0",{rng},"<="&{ASOF})'
            elif i==18: formula=f'=SUMIFS({bal},{bal},">0",{rng},">"&{ASOF}+91)'
            else: formula=f'=SUMIFS({bal},{bal},">0",{rng},">="&B{i},{rng},"<="&C{i})'
            form(ws,i,c,formula,MONEY)
    put(ws,19,1,"Total - equals accounts receivable",LIGHTF,font=BOLD)
    for c in (4,5,6): form(ws,19,c,f'=SUM({get_column_letter(c)}4:{get_column_letter(c)}18)',MONEY)

    # Snapshots
    ws=wb.create_sheet(SNAP); setup(ws,[16,14,18,18,18,18,14,20,44],False)
    title(ws,"Monthly Snapshots","SAMPLE | Historical AR, overdue and CEI for comparison; snapshots do not change balances",9)
    headers(ws,3,["Snapshot","Date","Accounts Receivable","AR Change","Overdue","Overdue Change","CEI","CEI Change (points)","Note"])
    for r in range(4,SNAP_LAST+1):
        data=SNAPSHOTS[r-4] if r-4<len(SNAPSHOTS) else (None,)*6
        inp(ws,r,1,data[0],align=CENTER); inp(ws,r,2,data[1],DATEFMT,CENTER); inp(ws,r,3,data[2],MONEY,CENTER)
        form(ws,r,4,f'=IF(OR($A{r}="",ROW()=4),"",C{r}-C{r-1})',MONEY)
        inp(ws,r,5,data[3],MONEY,CENTER); form(ws,r,6,f'=IF(OR($A{r}="",ROW()=4),"",E{r}-E{r-1})',MONEY)
        inp(ws,r,7,data[4],PCT,CENTER); form(ws,r,8,f'=IF(OR($A{r}="",ROW()=4),"",(G{r}-G{r-1})*100)',NUM); inp(ws,r,9,data[5])

    # Efficiency, concentration, trend
    ws=wb.create_sheet(EFF); setup(ws,[42,22,22,22,58],False)
    title(ws,"Efficiency, Concentration and Monthly Trend","SAMPLE | CEI period is chosen in Settings | ADD is balance-weighted overdue days",5)
    opening=f'SUMIF({q(INV)}!$D$4:$D${INV_LAST},"<"&Settings!$B$11,{q(INV)}!$G$4:$G${INV_LAST})-SUMIF({q(ALLOC)}!$B$4:$B${ALLOC_LAST},"<"&Settings!$B$11,{q(ALLOC)}!$E$4:$E${ALLOC_LAST})'
    sales=f'SUMIFS({q(INV)}!$G$4:$G${INV_LAST},{q(INV)}!$D$4:$D${INV_LAST},">="&Settings!$B$11,{q(INV)}!$D$4:$D${INV_LAST},"<="&Settings!$B$12)'
    collections=f'SUMIFS({q(ALLOC)}!$E$4:$E${ALLOC_LAST},{q(ALLOC)}!$B$4:$B${ALLOC_LAST},">="&Settings!$B$11,{q(ALLOC)}!$B$4:$B${ALLOC_LAST},"<="&Settings!$B$12)'
    ending=f'SUMIF({q(INV)}!$D$4:$D${INV_LAST},"<="&Settings!$B$12,{q(INV)}!$G$4:$G${INV_LAST})-SUMIF({q(ALLOC)}!$B$4:$B${ALLOC_LAST},"<="&Settings!$B$12,{q(ALLOC)}!$E$4:$E${ALLOC_LAST})'
    ending_current=f'SUMIFS({q(INV)}!$S$4:$S${INV_LAST},{q(INV)}!$D$4:$D${INV_LAST},"<="&Settings!$B$12,{q(INV)}!$E$4:$E${INV_LAST},">"&Settings!$B$12)'
    eff=[("CEI opening AR",f'={opening}',MONEY),("CEI invoices issued",f'={sales}',MONEY),
      ("CEI collections",f'={collections}',MONEY),("CEI ending AR",f'={ending}',MONEY),
      ("CEI ending current AR",f'={ending_current}',MONEY),
      ("Collection Effectiveness Index CEI",'=IF(B4+B5-B8>0,(B4+B5-B7)/(B4+B5-B8),0)',PCT),
      ("Average Days Delinquent ADD",f'=IF(SUM({q(CUST)}!N4:N{CUST_LAST})>0,SUM({q(INV)}!$T$4:$T${INV_LAST})/SUM({q(CUST)}!N4:N{CUST_LAST}),0)',NUM),
      ("CEI check - must be zero",'=B4+B5-B6-B7',MONEY)]
    for i,(label,formula,fmt) in enumerate(eff,4):
        put(ws,i,1,label,LIGHTF,font=BOLD); form(ws,i,2,formula,fmt)
    headers(ws,13,["Top Customer Rank","Accounts Receivable","Customer","Share of AR","Overdue"])
    ws.auto_filter.ref=None
    for rank in range(1,6):
        r=13+rank; put(ws,r,1,rank,LIGHTF,font=BOLD,align=CENTER)
        form(ws,r,2,f'=LARGE({q(CUST)}!$M$4:$M${CUST_LAST},A{r})',MONEY)
        form(ws,r,3,f'=IFERROR(INDEX({q(CUST)}!$B$4:$B${CUST_LAST},MATCH(B{r},{q(CUST)}!$M$4:$M${CUST_LAST},0)),"")',align=LEFT)
        form(ws,r,4,f'=IF({q(SUMMARY)}!B4>0,B{r}/{q(SUMMARY)}!B4,0)',PCT)
        form(ws,r,5,f'=IFERROR(INDEX({q(CUST)}!$N$4:$N${CUST_LAST},MATCH(B{r},{q(CUST)}!$M$4:$M${CUST_LAST},0)),0)',MONEY)
    put(ws,19,1,"Top 5 share",LIGHTF,font=BOLD); form(ws,19,2,'=SUM(B14:B18)',MONEY); form(ws,19,4,'=SUM(D14:D18)',PCT)
    headers(ws,21,["Group","Accounts Receivable","Customers","Share of AR","Overdue"])
    ws.auto_filter.ref=None
    groups=["Retail","Distribution","Food","Hospitality","Supplies","Logistics","Electronics"]
    for i,gname in enumerate(groups,22):
        put(ws,i,1,gname,LIGHTF,font=BOLD)
        form(ws,i,2,f'=SUMIF({q(CUST)}!$G$4:$G${CUST_LAST},A{i},{q(CUST)}!$M$4:$M${CUST_LAST})',MONEY)
        form(ws,i,3,f'=COUNTIF({q(CUST)}!$G$4:$G${CUST_LAST},A{i})',NUM)
        form(ws,i,4,f'=IF({q(SUMMARY)}!B4>0,B{i}/{q(SUMMARY)}!B4,0)',PCT)
        form(ws,i,5,f'=SUMIF({q(CUST)}!$G$4:$G${CUST_LAST},A{i},{q(CUST)}!$N$4:$N${CUST_LAST})',MONEY)
    headers(ws,30,["Month","Invoices Issued","Collections","Collected / Issued","Cumulative AR"])
    ws.auto_filter.ref=None
    for i,m in enumerate([date(2026,8,1),date(2026,9,1),date(2026,10,1),date(2026,11,1),date(2026,12,1)],31):
        inp(ws,i,1,m,DATEFMT,CENTER)
        nxt=f'EDATE(A{i},1)'
        form(ws,i,2,f'=SUMIFS({q(INV)}!$G$4:$G${INV_LAST},{q(INV)}!$D$4:$D${INV_LAST},">="&A{i},{q(INV)}!$D$4:$D${INV_LAST},"<"&{nxt})',MONEY)
        form(ws,i,3,f'=SUMIFS({q(ALLOC)}!$E$4:$E${ALLOC_LAST},{q(ALLOC)}!$B$4:$B${ALLOC_LAST},">="&A{i},{q(ALLOC)}!$B$4:$B${ALLOC_LAST},"<"&{nxt})',MONEY)
        form(ws,i,4,f'=IF(B{i}>0,C{i}/B{i},0)',PCT)
        form(ws,i,5,f'={("0" if i==31 else f"E{i-1}")}+B{i}-C{i}',MONEY)

    # Collector performance
    ws=wb.create_sheet(PERF); setup(ws,[20,12,16,16,12,16,16,12,16,14,14,14])
    title(ws,"Collector Performance","SAMPLE | Totals are formulas from Customers, Promises, Tasks, Disputes and Contact Log",12)
    headers(ws,3,["Collector","Customers","Invoiced","Collected","Collection Rate","Accounts Receivable","Overdue","DSO Days","Promises Kept / Broken","Open Tasks","Open Disputes","Contacts"])
    for r,collector in enumerate(["Sara Mahmoud","Karim Adel","Mona Sami"],4):
        put(ws,r,1,collector,LIGHTF,font=BOLD)
        form(ws,r,2,f'=COUNTIF({q(CUST)}!$C$4:$C${CUST_LAST},A{r})',NUM)
        form(ws,r,3,f'=SUMIF({q(CUST)}!$C$4:$C${CUST_LAST},A{r},{q(CUST)}!$K$4:$K${CUST_LAST})',MONEY)
        form(ws,r,4,f'=SUMIF({q(CUST)}!$C$4:$C${CUST_LAST},A{r},{q(CUST)}!$L$4:$L${CUST_LAST})',MONEY)
        form(ws,r,5,f'=IF(C{r}>0,D{r}/C{r},0)',PCT)
        form(ws,r,6,f'=SUMIF({q(CUST)}!$C$4:$C${CUST_LAST},A{r},{q(CUST)}!$M$4:$M${CUST_LAST})',MONEY)
        form(ws,r,7,f'=SUMIF({q(CUST)}!$C$4:$C${CUST_LAST},A{r},{q(CUST)}!$N$4:$N${CUST_LAST})',MONEY)
        form(ws,r,8,f'=IF(C{r}>0,F{r}/C{r}*Settings!$B$5,0)',NUM)
        form(ws,r,9,f'=COUNTIFS({q(PROM)}!$J$4:$J${PROM_LAST},A{r},{q(PROM)}!$G$4:$G${PROM_LAST},"Kept")&" / "&COUNTIFS({q(PROM)}!$J$4:$J${PROM_LAST},A{r},{q(PROM)}!$G$4:$G${PROM_LAST},"Broken")')
        form(ws,r,10,f'=COUNTIFS({q(TASK)}!$I$4:$I${TASK_LAST},A{r},{q(TASK)}!$G$4:$G${TASK_LAST},"Open")',NUM)
        form(ws,r,11,f'=COUNTIFS({q(DISP)}!$G$4:$G${DISP_LAST},A{r},{q(DISP)}!$N$4:$N${DISP_LAST},"Yes")',NUM)
        form(ws,r,12,f'=COUNTIF({q(CONT)}!$I$4:$I${CONT_LAST},A{r})',NUM)

    # Month lock audit
    ws=wb.create_sheet(LOCK); setup(ws,[18,20,28,76],False)
    title(ws,"Month Lock and Audit Log","SAMPLE | This sheet records locks and reasons; the enforcing month lock is in the web app",4)
    headers(ws,3,["Month","Date","Action","Detail"])
    locks=[(date(2026,10,1),date(2026,11,3),"Month locked","October reviewed and locked in sample"),
           (date(2026,11,1),date(2026,12,4),"Month locked","November reviewed and locked in sample")]
    for r,row in enumerate(locks,4):
        inp(ws,r,1,row[0],DATEFMT,CENTER); inp(ws,r,2,row[1],DATEFMT,CENTER); inp(ws,r,3,row[2]); inp(ws,r,4,row[3])

    # Summary after all detail
    ws=wb.create_sheet(SUMMARY); setup(ws,[52,24,72],False)
    title(ws,"Summary","SAMPLE | KPIs and zero-difference checks after all detail sheets | Change Settings as-of date to recalculate",3)
    summary_rows=[
      ("Accounts receivable",f'=SUM({q(CUST)}!M4:M{CUST_LAST})',MONEY),
      ("Overdue",f'=SUM({q(CUST)}!N4:N{CUST_LAST})',MONEY),
      ("Invoiced",f'=SUM({q(INV)}!G4:G{INV_LAST})',MONEY),
      ("Collected and allocated",f'=SUM({q(ALLOC)}!E4:E{ALLOC_LAST})',MONEY),
      ("Collection rate",'=IF(B6>0,B7/B6,0)',PCT),
      ("DSO days",'=IF(B6>0,B4/B6*Settings!$B$5,0)',NUM),
      ("Open invoices",f'=COUNTIF({q(INV)}!I4:I{INV_LAST},">0")',NUM),
      ("Overdue invoices",f'=COUNTIFS({q(INV)}!I4:I{INV_LAST},">0",{q(INV)}!J4:J{INV_LAST},">0")',NUM),
      ("Open disputes",f'=COUNTIF({q(DISP)}!N4:N{DISP_LAST},"Yes")',NUM),
      ("Open dispute amount",f'=SUMIF({q(DISP)}!N4:N{DISP_LAST},"Yes",{q(DISP)}!E4:E{DISP_LAST})',MONEY),
      ("Pending promises",f'=SUMIF({q(PROM)}!G4:G{PROM_LAST},"Pending",{q(PROM)}!E4:E{PROM_LAST})',MONEY),
      ("Active payment plans",f'=COUNTIF({q(PLANS_S)}!I4:I{PLAN_LAST},"Active")',NUM),
      ("Missed payment-plan installments",f'=SUM({q(PLANS_S)}!P4:P{PLAN_LAST})',MONEY),
      ("13-week contractual collections",f'=SUM({q(F13)}!D5:D17)',MONEY),
      ("13-week expected collections",f'=SUM({q(F13)}!E5:E17)',MONEY),
      ("13-week stress collections",f'=SUM({q(F13)}!F5:F17)',MONEY),
      ("Latest snapshot AR",f'=IFERROR(LOOKUP(2,1/({q(SNAP)}!A4:A{SNAP_LAST}<>""),{q(SNAP)}!C4:C{SNAP_LAST}),0)',MONEY),
      ("CEI for Settings period",f'={q(EFF)}!B9',PCT),
      ("ADD days",f'={q(EFF)}!B10',NUM),
    ]
    # Rows B4:B22. Correct internal references after layout is fixed below.
    for i,(label,formula,fmt) in enumerate(summary_rows,4):
        put(ws,i,1,label,LIGHTF,font=BOLD); form(ws,i,2,formula,fmt); put(ws,i,3,"Formula from detail sheets.",font=SMALL)
    # Fix rate/DSO references: invoiced B6, collected B7, AR B4.
    ws["B8"]='=IF(B6>0,B7/B6,0)'; ws["B8"].fill=BLUE; ws["B8"].number_format=PCT; ws["B8"].border=BORDER; ws["B8"].alignment=CENTER
    ws["B9"]='=IF(B6>0,B4/B6*Settings!$B$5,0)'; ws["B9"].fill=BLUE; ws["B9"].number_format=NUM; ws["B9"].border=BORDER; ws["B9"].alignment=CENTER
    put(ws,24,1,"Zero-difference checks - every result must be zero",LIGHTF,font=BOLD)
    checks=[
      ("Invoiced - collected - invoice balances",f'=B6-B7-SUM({q(INV)}!I4:I{INV_LAST})'),
      ("Aging buckets - accounts receivable",f'=SUMIFS({q(INV)}!I4:I{INV_LAST},{q(INV)}!I4:I{INV_LAST},">0")-B4'),
      ("Customer AR - invoice balances",f'=SUM({q(CUST)}!M4:M{CUST_LAST})-SUM({q(INV)}!I4:I{INV_LAST})'),
      ("Exposure - AR - pending orders",f'=SUM({q(CUST)}!P4:P{CUST_LAST})-B4-SUM({q(CUST)}!H4:H{CUST_LAST})'),
      ("Forecast 13 contractual - AR",f'={q(F13)}!D19-B4'),
      ("Forecast 13 expected - AR",f'={q(F13)}!E19-B4'),
      ("Forecast 13 stress - AR",f'={q(F13)}!F19-B4'),
      ("Active plan paid + remaining - plan amount",f'=SUMIF({q(PLANS_S)}!I4:I{PLAN_LAST},"Active",{q(PLANS_S)}!L4:L{PLAN_LAST})+SUMIF({q(PLANS_S)}!I4:I{PLAN_LAST},"Active",{q(PLANS_S)}!M4:M{PLAN_LAST})-SUMIF({q(PLANS_S)}!I4:I{PLAN_LAST},"Active",{q(PLANS_S)}!F4:F{PLAN_LAST})'),
      ("Installment amounts - plan amounts",f'=SUM({q(INST)}!F4:F{INST_LAST})-SUM({q(PLANS_S)}!F4:F{PLAN_LAST})'),
      ("Collector AR - accounts receivable",f'=SUM({q(PERF)}!F4:F6)-B4'),
      ("Monthly cumulative AR - accounts receivable",f'={q(EFF)}!E35-B4'),
      ("CEI period check",f'={q(EFF)}!B11'),
    ]
    for i,(label,formula) in enumerate(checks,25):
        put(ws,i,1,label); form(ws,i,2,formula,MONEY); put(ws,i,3,"Must be zero.",font=SMALL)

    # Guide last
    ws=wb.create_sheet(GUIDE); setup(ws,[34,96],False)
    title(ws,"Guide","SAMPLE fictional data only | Detail sheets come before Summary and this Guide is last",2)
    guide=[
      ("Start","Open Home, then set the as-of date and choices in Settings. Yellow cells are inputs and blue cells are formulas."),
      ("Customers","Enter code, name, collector, terms, credit limit, status, group, pending orders, reminders and follow-up segment. Exposure is AR plus pending orders."),
      ("Invoices","Enter issue and due dates as real Excel dates. Manual expected date is optional; when blank, expected date is due date plus rounded behaviour late days."),
      ("Allocations","One row allocates one receipt amount to one invoice. Part payments are normal and one receipt can be split across invoices."),
      ("Payment plans","A plan covers part or all of one invoice. Paid is allocations on that invoice from plan start to as-of, capped at plan amount. It does not create a new balance."),
      ("Installments","Installments are equal, with rounding remainder in the last installment. Paid allocation follows total plan paid."),
      ("Forecast 13 weeks","Open invoice balances only, in contractual, expected-date and stress scenarios. Current and after-horizon lines make every scenario reconcile to AR. Promises are not added again."),
      ("Segments","Regular, Needs Follow Up, High Risk or New. Segment guides action and stress scenario; it never changes a limit or status automatically."),
      ("Snapshots","Record AR, overdue and CEI at a date to compare movement. A snapshot is history only and does not change balances."),
      ("Reminder ladder","A calculated queue only. Nothing is sent. Pause reasons are shown, including a current active payment plan."),
      ("Disputes","Follow-up only. Do not change customer balance until a settlement or credit note is approved in the accounting system."),
      ("Credit check","Suggestion only. It never changes customer status, segment or credit limit automatically."),
      ("Dates and numbers","Dates are real Excel dates formatted dd/mm/yyyy. Amounts are numbers, not text."),
      ("Checks","Summary zero-difference checks must all be zero. Investigate any non-zero result before using the workbook."),
      ("Limits","Tracking tool only, not a complete accounting system and not a substitute for reviewing real data with a qualified accountant."),
    ]
    headers(ws,3,["Topic","Explanation"]); ws.auto_filter.ref=None
    for i,(topic,text) in enumerate(guide,4):
        put(ws,i,1,topic,LIGHTF,font=BOLD); put(ws,i,2,text)

    # Back-to-Home link on every sheet except Home.
    for sheet in wb.worksheets:
        if sheet.title==HOME: continue
        col=sheet.max_column+2
        c=sheet.cell(row=1,column=col,value="Back to Home")
        c.hyperlink="#'Home'!A1"; c.font=Font(name="Calibri",bold=True,color=TEAL,underline="single"); c.alignment=CENTER
        sheet.column_dimensions[get_column_letter(col)].width=16
    wb.active=wb[HOME]
    wb.save(OUT)
    print(f"Saved {OUT} with {len(wb.sheetnames)} sheets: {', '.join(wb.sheetnames)}")

if __name__=="__main__":
    build()
