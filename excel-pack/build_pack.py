#!/usr/bin/env python3
"""Build replacement resource pack: End-to-End Data Analysis Projects with Microsoft Excel.
Seeded/repeatable. Reuse files copied from reuse-src/ (server packs). Others synthetic.
"""
import random, shutil, re, zipfile, html
from pathlib import Path
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

BASE = Path(__file__).parent
OUT = BASE / "pack" / "End-to-End-Data-Analysis-Projects-with-Microsoft-Excel"
REUSE = BASE / "reuse-src" / "reuse"
rng = random.Random(20261222)
HDR_FILL = PatternFill("solid", fgColor="14532D"); HDR_FONT = Font(bold=True, color="FFFFFF")

NG_FIRST = "Adaeze Chinedu Ngozi Emeka Fatima Ibrahim Blessing Tunde Aisha Olufemi Halima Yusuf Grace Peter Mary John Amina Segun Funke Abdul Chiamaka Babatunde Zainab Oluwaseun Kelechi Rukayat Temiloluwa Victor Esther Samuel Ruth David Sarah Michael Comfort Ayodele Mariam Ifeanyi Boluwatife Suleiman Precious".split()
NG_LAST = "Okafor Adeyemi Bello Eze Okonkwo Musa Balogun Adebayo Ibrahim Yusuf Ogundele Nwosu Abdullahi Ojo Lawal Chukwu Ajayi Mohammed Osei Mensah Garba Sani Obi Falana Usman Akande Eze Onyema Bakare Danjuma Adeleke Okoro Bello Afolabi Ogundipe Salami".split()
STATES = ["Lagos","Kano","Kaduna","Rivers","Oyo","Abuja FCT","Anambra","Enugu","Delta","Plateau","Borno","Kwara","Osun","Ondo","Edo","Imo","Akwa Ibom","Cross River","Bauchi","Niger"]
CITIES = ["Lagos","Abuja","Port Harcourt","Ibadan","Kano","Enugu","Benin City","Kaduna","Jos","Abeokuta","Ilorin","Uyo","Calabar","Owerri","Akure","Maiduguri"]
def name(): return f"{rng.choice(NG_FIRST)} {rng.choice(NG_LAST)}"
def daterange(a,b):
    return a + timedelta(days=rng.randint(0,(b-a).days))
def money(lo,hi,step=50): return rng.randrange(lo,hi,step)

def write_xlsx(path, sheets):
    """sheets: list of (title, headers, rows)"""
    wb = Workbook(); wb.remove(wb.active)
    counts={}
    for title, headers, rows in sheets:
        ws = wb.create_sheet(title[:31])
        ws.append(headers)
        for c in ws[1]: c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=Alignment(horizontal="center",wrap_text=True)
        for r in rows: ws.append(list(r))
        ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
        for i,h in enumerate(headers,1):
            vals=[str(r[i-1]) for r in rows[:200] if i-1<len(r) and r[i-1] is not None]
            ws.column_dimensions[get_column_letter(i)].width=min(38,max(12,len(str(h))+2,max((len(v) for v in vals),default=10)+2))
        counts[title]=len(rows)
    path.parent.mkdir(parents=True,exist_ok=True); wb.save(path); return counts

def write_docx(path, title, lines):
    def p(text,bold=False,size=22):
        b="<w:b/>" if bold else ""
        return f'<w:p><w:r><w:rPr>{b}<w:sz w:val="{size}"/></w:rPr><w:t xml:space="preserve">{html.escape(text)}</w:t></w:r></w:p>'
    body=p(title,True,32)+p("Skillzversity — End-to-End Data Analysis Projects with Microsoft Excel",False,20)+p("")
    for ln in lines:
        body+=p(ln, ln.endswith(":") and len(ln)<60, 22)
    doc=f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>'
    ct='<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    rels='<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
    path.parent.mkdir(parents=True,exist_ok=True)
    with zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml",ct); z.writestr("_rels/.rels",rels); z.writestr("word/document.xml",doc)

inventory=[]
def project(num, folder, title, sheets, brief_lines, xlsx_name=None):
    d=OUT/f"{num:02d}-{folder}"; d.mkdir(parents=True,exist_ok=True)
    xn=xlsx_name or f"{folder}-Dataset.xlsx"
    counts=write_xlsx(d/xn, sheets)
    write_docx(d/f"{folder}-Project-Brief.docx", f"Project {num}: {title}", brief_lines)
    inventory.append((num,title,xn,counts,"generated")); print(num,title,counts)

def brief(desc,tasks,deliver="A cleaned/analysed workbook with your workings, summary tables and at least one chart where the brief asks for one."):
    return ["Project description:",desc,"","Your tasks:"]+[f"{i}. {t}" for i,t in enumerate(tasks,1)]+["","Deliverable:",deliver,"","Note:","This dataset was rebuilt/refreshed for Skillzversity. Values may differ from the video walkthrough; the method is identical."]

D2024=(date(2024,1,1),date(2024,12,31)); D2023=(date(2023,1,1),date(2024,12,31))

# 1 Bosh messy
rows=[]
agents=[name() for _ in range(12)]; prods=["Solar Inverter 3.5kVA","Laptop HP ProBook","Office Chair","Generator 5kVA","Smart TV 43in","Air Conditioner 1.5HP","Printer LaserJet","Water Dispenser"]
for i in range(420):
    dt=daterange(*D2024); fmt=rng.choice([dt.isoformat(),dt.strftime("%d/%m/%Y"),dt.strftime("%d-%b-%Y"),dt.strftime("%m/%d/%Y")])
    amt=rng.choice([money(45000,950000), f"NGN {money(45000,950000):,}", f"{money(45000,950000):,}.00", None])
    rows.append([f"BOS-{1000+i}" if rng.random()>.05 else f"bos {1000+i}", rng.choice(agents).upper() if rng.random()<.2 else rng.choice(agents),
                 name(), rng.choice(CITIES), rng.choice(prods), fmt, amt, rng.choice(["Completed","completed","COMPLETE","Pending","Cancelled"," Refunded ",None]), rng.choice([1,1,2,3,None])])
rows+=rows[:18]  # duplicates
rng.shuffle(rows)
project(1,"Bosh-Sales-Agency-Data-Cleanup","The Bosh Sales Agency – Data Cleanup",
 [("Raw Sales Data",["Sale ID","Sales Agent","Client Name","City","Product","Sale Date","Amount (NGN)","Status","Quantity"],rows)],
 brief("Bosh Sales Agency sells electronics and home appliances across Nigeria. Its 2024 sales export is messy: mixed date and amount formats, inconsistent status labels, blanks and duplicate rows.",
 ["Remove duplicate rows and standardise Sale ID casing.","Convert every Sale Date to one Excel date format (yyyy-mm-dd).","Clean Amount to plain numbers; investigate blanks before deciding how to treat them.","Standardise Status to Completed / Pending / Cancelled / Refunded.","Build a summary: completed sales value and count by agent and by city.","Chart completed sales by month."]))

# 2 contacts messy
rows=[]
for i in range(350):
    n=name(); first,last=n.split()
    email=rng.choice([f"{first.lower()}.{last.lower()}@gmail.com",f"{first.upper()}{last.lower()}@yahoo.com",f"{first.lower()}_{last.lower()}@outlook.com",None,f"{first.lower()}.{last.lower()}gmail.com"])
    phone=rng.choice([f"080{rng.randint(10000000,99999999)}",f"+234 80{rng.randint(10000000,99999999)}",f"234-70{rng.randint(10000000,99999999)}",None,f"080{rng.randint(100000,999999)}"])
    rows.append([n.upper() if rng.random()<.15 else n, email, phone, rng.choice(CITIES), rng.choice(["Lagos State","lagos","LA","Kano State","Rivers","FCT","Oyo State",None]),
                 rng.choice(["Customer","customer","Lead","LEAD","Supplier",None]), daterange(date(2022,1,1),date(2024,12,31)).strftime(rng.choice(["%Y-%m-%d","%d/%m/%Y"]))])
rows+=rows[:12]; rng.shuffle(rows)
project(2,"Customer-Contact-Details-Cleaning","Customer Contact Details – Data Cleaning",
 [("Raw Contacts",["Full Name","Email","Phone","City","State","Contact Type","Date Added"],rows)],
 brief("A Nigerian SME's contact list has inconsistent names, emails, phone formats and state labels, plus duplicates and missing values.",
 ["Split Full Name into First Name and Last Name with proper casing.","Flag invalid/missing emails; standardise valid ones to lower case.","Standardise phones to +234 format; flag numbers that are too short.","Standardise State and Contact Type values.","Remove exact duplicates and report how many records remain usable.","Summarise usable contacts by state and contact type."]))

# 3 friend requests
users=[name() for _ in range(160)]; rows=[]
for i in range(600):
    a,b=rng.sample(users,2); sent=daterange(*D2024)
    status=rng.choices(["Accepted","Pending","Declined","Blocked"],[55,25,15,5])[0]
    resp=sent+timedelta(days=rng.randint(0,21)) if status!="Pending" else None
    rows.append([f"FR-{5000+i}",a,b,sent,status,resp,rng.choice(["Search","Suggested","Group","Mutual Friends","Imported Contacts"]),rng.randint(0,80)])
project(3,"Friend-Request-Data-Cleaning","Friend Request Data Cleaning Task",
 [("Friend Requests",["Request ID","Sender","Receiver","Date Sent","Status","Date Responded","Source","Mutual Friends"],rows)],
 brief("A social app exported one year of friend requests. Clean the export and analyse acceptance behaviour.",
 ["Check for duplicate sender-receiver pairs and self-requests; remove or flag them.","Add Response Days = Date Responded - Date Sent; handle Pending correctly.","Calculate acceptance rate overall and by Source.","Find the 10 users who sent the most requests and their acceptance rates.","Chart requests and acceptance rate by month."]))

# 4 reconciliation two versions
base=[]
for i in range(300):
    base.append([f"INV-{2000+i}",name(),rng.choice(CITIES),daterange(*D2024),money(20000,800000),rng.choice(["Paid","Unpaid","Part Paid"])])
v2=[r[:] for r in base]
for r in rng.sample(v2,25): r[4]=int(r[4]*rng.choice([0.9,1.1,1.25]))
for r in rng.sample(v2,15): r[5]=rng.choice(["Paid","Unpaid","Part Paid"])
v2=v2[:-8]+[[f"INV-{9000+i}",name(),rng.choice(CITIES),daterange(*D2024),money(20000,800000),"Paid"] for i in range(6)]
rng.shuffle(v2)
project(4,"Dataset-Reconciliation","Dataset Reconciliation Request",
 [("System A (Sales)",["Invoice ID","Customer","City","Invoice Date","Amount (NGN)","Payment Status"],base),
  ("System B (Accounts)",["Invoice ID","Customer","City","Invoice Date","Amount (NGN)","Payment Status"],v2)],
 brief("Sales (System A) and Accounts (System B) exported the same invoice ledger and the totals disagree. Reconcile them.",
 ["Match records on Invoice ID (XLOOKUP/VLOOKUP or INDEX-MATCH).","List invoices only in A, only in B, and in both with different amounts or statuses.","Quantify the value of each difference category.","Produce a one-page reconciliation summary explaining the total difference."]))

# 5 late submission
students=[(f"STU-{100+i}",name(),rng.choice(["SS1","SS2","SS3","JSS3"])) for i in range(120)]
subjects=["Mathematics","English","Biology","Chemistry","Physics","Economics","Literature"]; rows=[]
for sid,sn,cls in students:
    for subj in rng.sample(subjects,4):
        due=date(2024,rng.randint(1,11),rng.randint(1,28)); late=rng.choices([0,1,2,3,5,8,14], [45,20,12,8,7,5,3])[0]
        submitted=due+timedelta(days=late) if rng.random()>.04 else None
        rows.append([sid,sn,cls,subj,due,submitted,rng.randint(35,98) if submitted else None])
project(5,"Late-Submission-Analysis","Late Submission Analysis",
 [("Submissions",["Student ID","Student Name","Class","Subject","Due Date","Submitted Date","Score (%)"],rows)],
 brief("School XYZ wants to understand late assignment submission across classes and subjects in 2024.",
 ["Add Days Late and an On Time / Late / Not Submitted flag.","Calculate late rate by class and by subject.","Test whether late submissions score lower (average score by flag).","Identify the 10 students with the most late submissions.","Chart late rate by month and recommend two interventions."]))

# 6 Nigerian states population (approx)
pop=[("Lagos","South West",15946000),("Kano","North West",14885000),("Kaduna","North West",9426000),("Katsina","North West",9300000),("Oyo","South West",8400000),("Rivers","South South",7600000),("Bauchi","North East",7200000),("Jigawa","North West",7000000),("Benue","North Central",6400000),("Anambra","South East",6200000),("Borno","North East",6200000),("Delta","South South",6100000),("Imo","South East",5700000),("Niger","North Central",5700000),("Akwa Ibom","South South",5500000),("Ogun","South West",5500000),("Sokoto","North West",5400000),("Ondo","South West",5200000),("Osun","South West",4900000),("Enugu","South East",4700000),("Edo","South South",4600000),("Plateau","North Central",4500000),("Adamawa","North East",4400000),("Abia","South East",3900000),("Zamfara","North West",3800000),("Kogi","North Central",3800000),("Gombe","North East",3600000),("Yobe","North East",3400000),("Ekiti","South West",3400000),("Taraba","North East",3200000),("Ebonyi","South East",3100000),("Kwara","North Central",3100000),("Cross River","South South",3100000),("Nasarawa","North Central",2600000),("Abuja FCT","North Central",2400000),("Bayelsa","South South",2400000),("Kebbi","North West",5000000)]
pop=[p for p in pop if p[2]]; rows=[[s,r,p,round(p*0.512),round(p*0.488)] for s,r,p in pop]
# add messy extraction sheet: text block style
messy=[[f"{s} State – {r} – population approx. {p:,}"] for s,r,p in pop]
project(6,"Population-Nigerian-States","Population Data Extraction and Analysis – Nigerian States",
 [("Raw Extract (Text)",["Extracted Text"],messy),("State Population",["State","Geo-Political Zone","Population (approx.)","Male (approx.)","Female (approx.)"],rows)],
 brief("Extract Nigerian state population figures from the raw text sheet into a clean table and analyse them. Figures are approximate recent population projections (rounded, based on National Population Commission / UN-style projection magnitudes) — treat them as estimates for analysis practice, not official census counts.",
 ["Use Text to Columns / formulas to extract State, Zone and Population from the raw text.","Clean the extracted values into proper numbers.","Rank states by population; calculate each state's share of the national total.","Total population by geo-political zone with a chart.","Identify the top 5 and bottom 5 states."]))

# 7 Rocry reuse
def reuse(num,folder,title,src_xlsx,src_docx,xn,bn,note):
    d=OUT/f"{num:02d}-{folder}"; d.mkdir(parents=True,exist_ok=True)
    shutil.copy(src_xlsx,d/xn); shutil.copy(src_docx,d/bn)
    inventory.append((num,title,xn,note,"reused (server pack)")); print(num,title,note)
reuse(7,"Rocry-Shopping-Company-Sales","Sales Data Analysis for Rocry Shopping Company",
 REUSE/"Business Intelligence with Power BI Lesson Materials"/"Rocry Shopping Company.xlsx",
 REUSE/"Business Intelligence with Power BI Lesson Materials"/"Rocry Shopping Company.docx",
 "Rocry-Shopping-Company-Dataset.xlsx","Rocry-Shopping-Company-Project-Brief.docx",
 {"Data (comma-packed, per brief)":11251})

# 8 bank rec
rows_bank=[]; rows_cash=[]; bal=2500000
for i in range(220):
    dt=daterange(*D2024); kind=rng.choice(["Customer Receipt","Supplier Payment","Bank Charge","Salary","Transfer In","Transfer Out","POS Settlement"])
    amt=money(15000,900000)*(1 if kind in ("Customer Receipt","Transfer In","POS Settlement") else -1)
    ref=f"TXN{rng.randint(100000,999999)}"; desc=f"{kind} - {rng.choice(['Lagos branch','Online','Head office','Abuja branch'])}"
    rows_bank.append([dt,ref,desc,amt])
    if rng.random()>.08:  # in cash book, sometimes diff date/amount
        rows_cash.append([dt+timedelta(days=rng.choice([0,0,1,2])),ref,desc,amt if rng.random()>.05 else int(amt*0.98)])
for i in range(10): rows_cash.append([daterange(*D2024),f"CHQ{7000+i}","Cheque issued - supplier",-money(50000,400000)])
rows_bank.sort(); rows_cash.sort()
project(8,"Bank-Reconciliation","Bank Reconciliation Exercise",
 [("Bank Statement",["Date","Reference","Description","Amount (NGN)"],rows_bank),
  ("Cash Book",["Date","Reference","Description","Amount (NGN)"],rows_cash)],
 brief("Reconcile a Nigerian company's 2024 bank statement against its cash book. Opening balance (both) is NGN 2,500,000.",
 ["Match items on Reference; flag matched, bank-only and cash-book-only items.","Identify amount differences on matched references.","List outstanding cheques and uncredited receipts.","Prepare a bank reconciliation statement from cash-book balance to bank balance."]))

# 9 Madox employees adjustment
depts=["Operations","Finance","Sales","HR","IT","Logistics"]; rows=[]
for i in range(180):
    base_sal=money(120000,950000,5000)
    rows.append([f"MDX-{100+i}",name(),rng.choice(depts),rng.choice(["Officer","Senior Officer","Manager","Executive","Analyst"]),
                 rng.choice(CITIES),daterange(date(2018,1,1),date(2024,6,30)),base_sal,
                 rng.choice(["Active","Active","Active","On Leave","Exited"]),rng.choice([None,"Salary review pending","Wrong department","Duplicate record","Promotion approved"])])
project(9,"Madox-Employee-Data-Adjustment","Employee Data Adjustment – Madox Cooperation",
 [("Employee Records",["Employee ID","Full Name","Department","Job Title","Location","Start Date","Monthly Salary (NGN)","Status","HR Note"],rows)],
 brief("Madox Cooperation HR exported employee records that need adjustment before payroll: flagged notes, possible duplicates and a company-wide salary review.",
 ["Apply a 12% salary increase to Active staff earning below NGN 300,000 and 8% to other Active staff (new column, keep original).","Flag duplicate names/IDs and records with HR notes for follow-up.","Calculate total monthly payroll before and after adjustment, by department.","Summarise headcount by department, location and status."]))

# 10 mini super store
cats={"Groceries":["Rice 10kg","Garri 5kg","Palm Oil 5L","Beans 5kg","Spaghetti Carton"],"Beverages":["Malt Drink Pack","Bottled Water 75cl x12","Orange Juice 1L","Energy Drink"],"Household":["Detergent 2kg","Bleach 1L","Tissue Roll x10","Dish Soap"],"Personal Care":["Body Lotion","Toothpaste","Bar Soap x4","Shampoo"],"Frozen Foods":["Frozen Chicken 1kg","Frozen Fish 1kg","Ice Cream 1L"]}
rows=[]
for i in range(900):
    cat=rng.choice(list(cats)); prod=rng.choice(cats[cat]); qty=rng.randint(1,12); price=money(800,45000,100)
    rows.append([f"ORD-{30000+i}",daterange(*D2024),rng.choice(CITIES),cat,prod,qty,price,qty*price,rng.choice(["Cash","Transfer","POS Card"]),rng.choice(["Walk-in","Walk-in","Online","Wholesale"])])
project(10,"Mini-Super-Store","Mini Super Store Data Analysis",
 [("Store Orders",["Order ID","Order Date","City","Category","Product","Quantity","Unit Price (NGN)","Total (NGN)","Payment Method","Channel"],rows)],
 brief("Mini Super Store is a Nigerian retail chain. Analyse one year of orders to guide stocking and promotions.",
 ["Verify Total = Quantity x Unit Price for every row.","Sales and units by category, city, channel and payment method.","Top 10 products by revenue and by units.","Monthly sales trend chart; identify peak months.","Average order value by channel."]))

# 11 student performance
rows=[]
for i in range(240):
    cls=rng.choice(["JSS1","JSS2","JSS3","SS1","SS2","SS3"]); ability=rng.gauss(62,14)
    scores=[max(5,min(99,round(rng.gauss(ability,10)))) for _ in range(6)]
    rows.append([f"XYZ-{1000+i}",name(),cls,rng.choice(["Male","Female"])]+scores)
project(11,"School-XYZ-Student-Performance","Student Performance Analysis Report – School XYZ",
 [("Student Scores",["Student ID","Student Name","Class","Gender","Mathematics","English","Biology","Chemistry","Physics","Economics"],rows)],
 brief("School XYZ needs a term performance report from raw subject scores.",
 ["Add Total, Average and Grade (A >=70, B 60-69, C 50-59, D 45-49, E 40-44, F <40).","Rank students within each class.","Average score by subject, class and gender.","Pass rate (average >=50) by class; list students needing support (average <45).","Chart subject averages."]))

# 12 sales transactions
rows=[]
for i in range(1500):
    qty=rng.randint(1,20); price=money(2000,250000,500); disc=rng.choice([0,0,0,5,10,15])
    rows.append([f"TRX-{80000+i}",daterange(*D2023),name(),rng.choice(CITIES),rng.choice(["Electronics","Fashion","Home Appliances","Phones & Tablets","Beauty","Sports"]),
                 rng.choice(["Online","In-Store","Phone Order"]),qty,price,disc,round(qty*price*(1-disc/100))])
project(12,"Sales-Transaction-Analysis","Sales Transaction Data Analysis",
 [("Transactions",["Transaction ID","Date","Customer","City","Category","Channel","Quantity","Unit Price (NGN)","Discount (%)","Revenue (NGN)"],rows)],
 brief("Two years of retail transactions (2023-2024). Analyse revenue performance and discount impact.",
 ["Revenue by year, quarter, month, category, city and channel.","Year-on-year growth by category.","Average transaction value and items per transaction.","Does discounting lift quantity? Compare average quantity by discount level.","Top 10 customers by revenue; dashboard-ready summary table."]))

# 13 supplier template
rows=[]
suppliers=[f"{c} Supplies Ltd" for c in ["Adeola","NorthBridge","PrimeLogix","Sahel","Atlantic","Kano Industrial","Delta Agro","Summit"]]
for i in range(160):
    qty=rng.randint(5,500); price=money(500,60000,100)
    rows.append([f"SUP-TXN-{4000+i}",rng.choice(suppliers),daterange(*D2024),rng.choice(["Raw Materials","Packaging","Equipment","Office Supplies","Fuel & Logistics"]),
                 qty,price,qty*price,rng.choice(["Paid","Paid","Pending","Overdue"]),rng.choice(["Net 30","Net 14","Immediate"])])
project(13,"Supplier-Transaction-Template","Supplier Transaction Record Template Design",
 [("Sample Supplier Data",["Transaction ID","Supplier","Date","Category","Quantity","Unit Cost (NGN)","Total Cost (NGN)","Payment Status","Terms"],rows),
  ("Template (Blank)",["Transaction ID","Supplier","Date","Category","Quantity","Unit Cost (NGN)","Total Cost (NGN)","Payment Status","Terms"],[])],
 brief("Design a reusable supplier transaction record template, using the sample data to prove it works.",
 ["Build the blank template sheet with data validation (Category, Payment Status, Terms dropdowns).","Add formulas for Total Cost and conditional formatting for Overdue rows.","Add a summary dashboard: spend by supplier, category and status (use the sample data).","Protect formula cells; leave input cells unlocked.","Document how to use the template in a short instruction box."]))

# 14 sales executive reporting
reps=[name() for _ in range(14)]; regions=["South West","South East","South South","North Central","North West","North East"]; rows=[]
for i in range(1100):
    rows.append([daterange(*D2023),rng.choice(reps),rng.choice(regions),rng.choice(["Enterprise","SME","Retail","Government"]),
                 rng.choice(["Software Licence","Hardware","Consulting","Support Contract","Training"]),money(150000,4500000,1000),money(120000,3800000,1000)])
project(14,"Sales-Executive-Reporting","Sales Data Executive Reporting",
 [("Sales Records",["Date","Sales Executive","Region","Customer Segment","Product Line","Revenue (NGN)","Target (NGN)"],rows)],
 brief("Prepare an executive sales report for management from two years of deal records.",
 ["Total revenue vs target and % of target achieved, by year and quarter.","Revenue by region, segment, product line and executive (ranked).","Monthly trend with 2023 vs 2024 comparison chart.","Top 5 and bottom 5 executives by % of target.","One-page executive summary with three key findings."]))

# 15 Kracks (schema uncertain - flagged)
rows=[]
for i in range(260):
    start=daterange(date(2022,1,1),date(2024,9,30)); dur=rng.randint(30,540); budget=money(5000000,180000000,100000)
    rows.append([f"KRK-{200+i}",rng.choice(["Road Rehabilitation","Office Fit-Out","Water Infrastructure","ICT Deployment","Bridge Inspection","Facility Maintenance","Power Upgrade","Drainage Works"]),
                 rng.choice(["Lagos State Govt","Federal Ministry","Private Developer","University","Hospital Group","Telecom Operator","Oil & Gas Firm"]),rng.choice(CITIES),
                 start,start+timedelta(days=dur),budget,round(budget*rng.uniform(0.55,1.18)),rng.choice(["Completed","Completed","Ongoing","Delayed","On Hold"]),
                 rng.choice(["Civil","Electrical","ICT","Mechanical","Consulting"]),rng.randint(4,85)])
project(15,"Kracks-Consultant-Infrastructure","Kracks Consultant & Infrastructure",
 [("Projects",["Project ID","Project Type","Client Type","Location","Start Date","Planned End Date","Budget (NGN)","Actual Cost (NGN)","Status","Discipline","Team Size"],rows)],
 brief("Kracks Consultant & Infrastructure delivers engineering and consulting projects across Nigeria. Analyse project cost and delivery performance. NOTE: this dataset was rebuilt from the lesson title; its exact columns may differ from the video — the analysis method is the same.",
 ["Add Cost Variance (Budget - Actual) and % variance; flag over-budget projects.","On-time vs delayed/completed analysis by discipline and client type.","Total budget and actual cost by year, location and project type.","Average team size and cost per project by discipline.","Chart budget vs actual cost by project type."]))

# 16 quick job applicant cleaning messy
rows=[]
for i in range(400):
    n=name(); exp=rng.choice([str(rng.randint(0,15)),f"{rng.randint(0,15)} years",f"{rng.randint(1,10)} yrs",None,"N/A"])
    rows.append([n.lower() if rng.random()<.3 else n, rng.choice(["Data Analyst","data analyst","DATA ANALYST","Accountant","Sales Executive","Customer Support","HR Officer"]),
                 exp, rng.choice(["B.Sc","BSc","HND","M.Sc","OND","SSCE",None]), rng.choice(CITIES), rng.choice(["lagos","Lagos State","Abuja","FCT","Rivers State",None]),
                 rng.choice([money(150000,800000,10000),f"NGN {money(150000,800000,10000):,}",None]), rng.choice(["Yes","yes","NO","No",None]),
                 daterange(date(2024,1,1),date(2024,12,31)).strftime(rng.choice(["%Y-%m-%d","%d/%m/%Y","%d-%b-%y"]))])
rows+=rows[:15]; rng.shuffle(rows)
project(16,"Quick-Job-Applicant-Cleaning","Quick Job Applicant Data Cleaning",
 [("Raw Applicants",["Applicant Name","Role Applied For","Years of Experience","Qualification","City","State","Expected Salary (NGN)","Available Immediately","Application Date"],rows)],
 brief("A recruitment drive produced a messy applicant export. Clean it fast so shortlisting can begin.",
 ["Standardise names, roles, qualifications, states and Yes/No values.","Extract numeric years of experience; handle N/A and blanks.","Clean Expected Salary to numbers.","Remove duplicates; flag records missing critical fields.","Summarise clean applicants by role and qualification."]))

# 17 McSmith candidate selection
rows=[]
for i in range(220):
    rows.append([f"CAND-{700+i}",name(),rng.choice(["Data Analyst","Accountant","Sales Executive","HR Officer","Operations Manager"]),
                 rng.randint(0,15),rng.choice(["B.Sc","HND","M.Sc","OND"]),rng.randint(35,98),rng.randint(35,98),rng.randint(35,98),
                 rng.choice(CITIES),money(150000,900000,10000),rng.choice(["Yes","No"])])
project(17,"McSmith-Candidate-Selection","McSmith Recruiting Services – Candidate Selection Analysis",
 [("Candidates",["Candidate ID","Candidate Name","Role","Years Experience","Qualification","Aptitude Score","Technical Score","Interview Score","City","Expected Salary (NGN)","Available Immediately"],rows)],
 brief("McSmith Recruiting must shortlist candidates per role using test and interview scores.",
 ["Build a weighted total score: Aptitude 30%, Technical 40%, Interview 30%.","Rank candidates within each role; shortlist the top 5 per role.","Apply filters: minimum 2 years experience for Manager roles; flag salary outliers.","Compare average scores by qualification and role.","Present a shortlist summary table ready to send to the client."]))

# 18 UK assessment (uncertain)
uk_cities=["London","Manchester","Birmingham","Leeds","Glasgow","Bristol","Liverpool","Sheffield","Edinburgh","Cardiff"]
rows=[]
for i in range(800):
    qty=rng.randint(1,15); price=round(rng.uniform(4,450),2)
    rows.append([f"UK-{60000+i}",daterange(*D2024),rng.choice(uk_cities),rng.choice(["North","South","Midlands","Scotland","Wales"]),
                 rng.choice(["Electronics","Clothing","Home & Garden","Health & Beauty","Sports & Outdoors","Toys & Games"]),
                 rng.choice(["Online","In-Store"]),qty,price,round(qty*price,2),rng.choice(["New","Returning"])])
project(18,"UK-Excel-Assessment","UK Excel Assessment for Data Analyst Role",
 [("UK Sales Data",["Order ID","Order Date","City","Region","Category","Channel","Quantity","Unit Price (GBP)","Revenue (GBP)","Customer Type"],rows)],
 brief("Timed assessment practice for a UK data analyst role, using UK retail sales data. NOTE: rebuilt from the lesson title; exact assessment questions in the video may differ — practise the core skills below under time pressure.",
 ["Total revenue, orders and average order value (overall and by region).","Monthly revenue trend and best/worst months.","Top 5 cities and categories by revenue (use PivotTables).","Online vs In-Store share; New vs Returning customer revenue.","Use XLOOKUP/INDEX-MATCH and SUMIFS/COUNTIFS for at least three answers; format as a one-page report."]))

# 19 Kace mast code extraction
rows=[]
for i in range(500):
    code=f"{rng.choice(['LAG','ABJ','PHC','KAN','IBD','ENU'])}{rng.randint(100,999)}"
    style=rng.randint(1,4)
    raw=[f"Mast {code} - {rng.choice(CITIES)} site, status OK",
         f"SiteRef:{code}/NG/{rng.randint(10,99)} maintenance due",
         f"[{code}] generator fuel low - {rng.choice(CITIES)}",
         f"Ticket for mast code {code} raised by NOC"][style-1]
    rows.append([f"TKT-{9000+i}",daterange(*D2024),raw,rng.choice(["Fault","Maintenance","Fuel","Security","Upgrade"]),rng.choice(["Open","Closed","In Progress"]),rng.choice(["High","Medium","Low"])])
project(19,"Kace-Communications-Mast-Code","Kace Communications – Mast Code Extraction",
 [("Support Tickets",["Ticket ID","Date Raised","Ticket Description","Ticket Type","Status","Priority"],rows)],
 brief("Kace Communications' NOC tickets bury the mast code inside free-text descriptions. Extract it so tickets can be analysed by site.",
 ["Extract the mast code (3 letters + 3 digits) into its own column using formulas (e.g. MID/FIND or TEXTBEFORE/TEXTAFTER).","Extract the site prefix (first 3 letters) and map it to a city with a lookup table you create.","Count tickets by mast, city, type, status and priority.","List masts with the most High-priority open tickets.","Chart tickets by month and type."]))

# 20 Credit Card India: brief reused, data generated to brief/SQL schema
india_cities=["Mumbai","Delhi","Bengaluru","Hyderabad","Chennai","Kolkata","Pune","Ahmedabad","Jaipur","Lucknow","Surat","Indore","Nagpur","Kochi","Coimbatore"]
rows=[]
for i in range(2500):
    rows.append([daterange(date(2023,10,1),date(2024,9,30)),f"{rng.choice(india_cities)}, India",rng.choice(["Silver","Gold","Platinum","Signature"]),
                 rng.choice(["Bills","Entertainment","Food","Fuel","Grocery","Travel"]),rng.choice(["M","F"]),rng.randrange(500,250000,10)])
d=OUT/"20-Credit-Card-Spending-Habits-India"; d.mkdir(parents=True,exist_ok=True)
counts=write_xlsx(d/"Credit-Card-Spending-Habits-India-Dataset.xlsx",
 [("Credit Card Transactions",["OrderDate","City","CardType","ExpType","Gender","Amount (INR)"],rows)])
shutil.copy(REUSE/"SQL Internship Resources"/"Credit Card Spending Habits in India.docx", d/"Credit-Card-Spending-Habits-India-Project-Brief.docx")
inventory.append((20,"Credit Card Spending Habits in India","Credit-Card-Spending-Habits-India-Dataset.xlsx",counts,"brief reused; data generated to brief schema")); print(20,counts)

# 21 RushTech: SQL -> xlsx, brief reused
sql=(REUSE/"SQL Internship Resources"/"RushTech.sql").read_text(errors="ignore")
pat=re.compile(r"VALUES\s*\((\d+),'([^']*)','([^']*)',(\d+),'([^']*)','([^']*)',(-?\d+)\)")
rrows=[[int(a),b,c,int(dy),e,f,int(g)] for a,b,c,dy,e,f,g in pat.findall(sql)]
d=OUT/"21-RushTech-Financials"; d.mkdir(parents=True,exist_ok=True)
counts=write_xlsx(d/"RushTech-Financials-Dataset.xlsx",
 [("RushTech",["Sn","Account","BusinessUnit","Year","Scenario","Month","Amount"],rrows)])
shutil.copy(REUSE/"SQL Internship Resources"/"RushTech Financials.docx", d/"RushTech-Financials-Project-Brief.docx")
inventory.append((21,"RushTech Financials","RushTech-Financials-Dataset.xlsx",counts,"reused (SQL converted to Excel)")); print(21,counts)

# 22 LayKon (uncertain)
rows=[]
for i in range(320):
    rows.append([f"LAY-{300+i}",rng.choice(["Brand Identity","Website Design","Market Research","Packaging Design","Social Media Campaign","Product Photography","UI/UX Design"]),
                 rng.choice(["SME","Corporate","NGO","Startup","Government"]),rng.choice(CITIES),daterange(*D2023),
                 rng.randint(7,120),money(250000,8500000,10000),rng.randint(1,9),rng.choice(["Completed","Completed","Ongoing","Cancelled"]),
                 rng.choice([3,4,4,5,5,None])])
# survey sheet
srows=[[f"RESP-{i}",rng.choice(["18-24","25-34","35-44","45-54","55+"]),rng.choice(["Male","Female"]),rng.choice(CITIES),
        rng.choice(["Instagram","Facebook","TikTok","X (Twitter)","LinkedIn","WhatsApp"]),rng.randint(1,10),rng.choice(["Yes","No","Maybe"])] for i in range(1,601)]
project(22,"LayKon-Designs-Research-Institute","LayKon Designs & Research Institute",
 [("Client Projects",["Project ID","Service","Client Type","City","Start Date","Duration (Days)","Project Value (NGN)","Team Size","Status","Client Rating (1-5)"],rows),
  ("Consumer Survey",["Respondent ID","Age Group","Gender","City","Preferred Platform","Brand Awareness Score (1-10)","Would Recommend"],srows)],
 brief("LayKon Designs & Research Institute runs design projects and consumer research. Analyse both datasets. NOTE: rebuilt from the lesson title; exact columns may differ from the video — the method is the same.",
 ["Project revenue and count by service, client type, city and year.","Average duration, team size and client rating by service; completion rate.","Survey: platform preference by age group; average brand awareness by city.","Would Recommend rate by age group and platform.","Chart project value by month and platform preference by age group."]))

# 23 Flourish Fish Farms
rows=[]
for i in range(720):
    kg=round(rng.uniform(20,900),1); price=rng.choice([2800,3000,3200,3500,3800])
    rows.append([daterange(*D2023),rng.choice(["Catfish","Tilapia","Croaker","Mackerel (Titus)","Fingerlings"]),
                 rng.choice(["Wholesale","Retail","Restaurant","Hotel","Exporter"]),rng.choice(CITIES),kg,price,round(kg*price),
                 rng.choice(["Cash","Transfer","POS Card"])])
rows.sort()
project(23,"Flourish-Fish-Farms-Dashboard","Flourish Fish Farms – Sales Automation & Dashboard",
 [("Fish Sales",["Sale Date","Fish Type","Customer Type","City","Quantity (kg)","Price per kg (NGN)","Revenue (NGN)","Payment Method"],rows)],
 brief("Flourish Fish Farms wants an automated sales dashboard from two years of fish sales records.",
 ["Verify Revenue = Quantity x Price; add Month and Year helper columns (formulas, so new rows update automatically).","Build PivotTables: revenue by fish type, customer type, city, month/year.","Create a dashboard sheet with KPI cards (total revenue, kg sold, avg price/kg, transactions), charts and slicers.","Make the source an Excel Table so the dashboard refreshes with new data."]))

# 24 Tunia reuse
reuse(24,"Tunia-Technologies-Dashboard","Tunia Technologies – Sales & Performance Dashboard",
 REUSE/"Ms Excel Course Materials(Skillzvrsity) Resources"/"Tunia Technologies .xlsx",
 REUSE/"Ms Excel Course Materials(Skillzvrsity) Resources"/"Tunia Technologies .docx",
 "Tunia-Technologies-Dataset.xlsx","Tunia-Technologies-Project-Brief.docx",
 {"Sales Record":9994})

# 25 GreenBrew financials
rows=[]
for y in (2022,2023,2024):
    for m in range(1,13):
        rev=money(8000000,22000000,10000)*(1+(y-2022)*0.12)
        rows.append([date(y,m,1),round(rev),round(rev*rng.uniform(.38,.48)),round(rev*rng.uniform(.12,.18)),
                     round(rev*rng.uniform(.06,.10)),round(rev*rng.uniform(.04,.08)),round(rev*rng.uniform(.02,.05))])
project(25,"GreenBrew-Financial-Analysis","GreenBrew Ltd Financial Analysis",
 [("Monthly Financials",["Month","Revenue (NGN)","Cost of Goods Sold (NGN)","Staff Costs (NGN)","Marketing (NGN)","Rent & Utilities (NGN)","Other Expenses (NGN)"],rows)],
 brief("GreenBrew Ltd is a Nigerian beverage company. Analyse three years of monthly financials (2022-2024).",
 ["Add Gross Profit, Total Expenses, Net Profit and Net Margin % columns.","Annual P&L summary: revenue, gross profit, expenses, net profit and margins by year.","Monthly revenue and net profit trend chart; identify seasonality.","Expense ratios (% of revenue) by year — which costs are growing fastest?","Write a short financial commentary with two recommendations."]))

# README
readme=["End-to-End Data Analysis Projects with Microsoft Excel — Project Resources",
"Skillzversity","",
"Note: These datasets have been rebuilt/refreshed. Values may differ from the video walkthroughs; the method is identical.",
"Lessons 26-28 (portfolio, CV, LinkedIn) need no dataset.","",
"Contents (one folder per project: dataset .xlsx + one-page brief .docx):"]
for num,title,xn,counts,src in inventory:
    readme.append(f"{num:02d}. {title} — {xn} — sheets/rows: {counts} — {src}")
(OUT/"README.txt").write_text("\n".join(readme)+"\n")
(BASE/"inventory.txt").write_text("\n".join(readme)+"\n")
print("DONE", len(inventory))
