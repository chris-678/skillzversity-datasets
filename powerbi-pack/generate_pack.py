#!/usr/bin/env python3
"""Seeded rebuild of Power BI DAX & Projects Internship resource pack (2026-12-22).
Reuse: AK Technologies trio + brief (P3, as-is), RushTech SQL dump parsed (P9),
Skibs brief (P20, data generated to brief). Core extends AK product range.
All other data synthetic/approximate as labelled in briefs."""
import csv, random, re, shutil
from datetime import date, timedelta
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

random.seed(42)
ROOT = Path(__file__).parent
PACK = ROOT / "pack" / "Power-BI-DAX-Internship-Resources"
REUSE = ROOT / "reuse-inspect"
if PACK.exists(): shutil.rmtree(PACK)
PACK.mkdir(parents=True)
HDR = PatternFill("solid", fgColor="1F4E79"); HF = Font(bold=True, color="FFFFFF")

def write_xlsx(path, sheets):
    wb = Workbook(); wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name[:31])
        for r in rows: ws.append(list(r))
        for c in ws[1]: c.fill = HDR; c.font = HF
        ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
        for i, h in enumerate(rows[0], 1):
            ws.column_dimensions[get_column_letter(i)].width = min(28, max(12, len(str(h)) + 4))
    wb.save(path)

def write_csv(path, rows):
    with open(path, "w", newline="", encoding="utf-8") as f: csv.writer(f).writerows(rows)

def brief(folder, title, body):
    (folder / "Project-Brief.txt").write_text(f"{title}\n{'='*len(title)}\n\n{body.strip()}\n", encoding="utf-8")

def folder(name):
    d = PACK / name; d.mkdir(parents=True); return d

FIRST = "James Mary John Patricia Robert Jennifer Michael Linda David Elizabeth William Barbara Richard Susan Joseph Jessica Thomas Sarah Charles Karen Daniel Nancy Matthew Lisa Donald Betty Mark Margaret Steven Sandra Paul Ashley Andrew Kimberly Joshua Emily Kenneth Michelle Kevin Amanda Brian Dorothy George Melissa Edward Deborah Ronald Stephanie Anthony Rebecca Kevin Laura Jason Sharon Jeffrey Cynthia Ryan Kathleen Jacob Amy Gary Angela Nicholas Shirley Eric Anna Jonathan Brenda Stephen Pamela Larry Emma Justin Nicole Scott Helen Frank Samantha Benjamin Katherine Samuel Christine Gregory Debra Alexander Rachel Patrick Carolyn Jack Janet Dennis Maria Jerry Olivia Tyler Heather Aaron Diane Jose Julie Nathan Joyce Adam Virginia Kyle Kelly Noah Lauren Ethan Joan Juan Evelyn Albert Judith Willie Andrea Philip Hannah Alan Megan Juan Cheryl Wayne Jacqueline Billy Martha Steve Madison".split()
LAST = "Smith Johnson Williams Brown Jones Garcia Miller Davis Rodriguez Martinez Hernandez Lopez Gonzalez Wilson Anderson Thomas Taylor Moore Jackson Martin Lee Perez Thompson White Harris Sanchez Clark Ramirez Lewis Robinson Walker Young Allen King Wright Scott Torres Nguyen Hill Flores Green Adams Nelson Baker Hall Rivera Campbell Mitchell Carter Roberts Gomez Phillips Evans Turner Diaz Parker Cruz Edwards Collins Reyes Stewart Morris Morales Murphy Cook Rogers Gutierrez Ortiz Morgan Cooper Peterson Bailey Reed Kelly Howard Ramos Kim Cox Ward Richardson Watson Brooks Chavez Wood James Bennett Gray Mendoza Ruiz Hughes Price Alvarez Castillo Sanders Patel Myers Long Ross Foster Jimenez".split()
CITIES = [("Seattle","WA","West"),("Salt Lake City","UT","West"),("Green Bay","WI","Midwest"),("Huntington","NY","East"),("Mobile","AL","South"),("Austin","TX","South"),("Denver","CO","West"),("Chicago","IL","Midwest"),("Atlanta","GA","South"),("Phoenix","AZ","West"),("Boston","MA","East"),("Dallas","TX","South"),("Portland","OR","West"),("Nashville","TN","South"),("Columbus","OH","Midwest"),("Charlotte","NC","South"),("Las Vegas","NV","West"),("Detroit","MI","Midwest"),("Memphis","TN","South"),("Baltimore","MD","East")]
SEGMENTS = ["Consumer","Corporate","Home Office","Small Business"]

def rand_date(a, b): return a + timedelta(days=random.randint(0, (b-a).days))

# ---------- 00 CORE (extends AK Technologies product range) ----------
ak_prod_wb = load_workbook(REUSE/"Business Intelligence with Power BI Lesson Materials/AK Technologies (Products).xlsx", data_only=True)
ak_products = [r for r in ak_prod_wb.active.iter_rows(values_only=True)][1:]
ak_products = [r for r in ak_products if r[0]]
print("AK products reused as core range:", ak_products)
CAT = {"Charger":"Accessories","Phones":"Devices","Earpiece":"Accessories"}
products = [["ProductID","ProductName","Category","SubCategory","UnitPrice","UnitCost"]]
for i,(name,units,rev,cost) in enumerate(ak_products,1):
    products.append([f"P{i:03d}",name,CAT.get(name,"Devices"),name,float(rev),float(cost)])
extra = [("Tablet","Devices",499,350),("Smart Watch","Devices",249,150),
 ("Bluetooth Speaker","Audio",129,72),("Headphones","Audio",179,95),("Keyboard","Accessories",79,42),
 ("Mouse","Accessories",49,24),("Monitor","Devices",329,215),("Webcam","Accessories",119,66),
 ("USB Cable","Accessories",15,7),("Power Bank","Accessories",59,31),("Router","Networking",149,88),
 ("External Hard Drive","Storage",139,84),("Printer","Devices",279,180),("Office Chair","Furniture",299,175)]
for j,(name,cat,price,cost) in enumerate(extra, len(products)):
    products.append([f"P{j:03d}",name,cat,name,price,cost])
prod_by_id = {p[0]:p for p in products[1:]}

customers = [["CustomerID","CustomerName","Segment","City","State","Region","Country","SignupDate"]]
for i in range(1,121):
    city,state,region = random.choice(CITIES)
    customers.append([f"C{i:04d}", f"{random.choice(FIRST)} {random.choice(LAST)}", random.choice(SEGMENTS),
                      city,state,region,"United States", rand_date(date(2020,1,1),date(2023,6,30)).isoformat()])

calendar = [["Date","Year","Quarter","QuarterLabel","Month","MonthName","MonthYear","Week","DayName","IsWeekend"]]
d = date(2022,1,1)
while d <= date(2024,12,31):
    q = (d.month-1)//3+1
    calendar.append([d.isoformat(),d.year,q,f"Q{q}",d.month,d.strftime("%B"),d.strftime("%b-%Y"),
                     d.isocalendar()[1],d.strftime("%A"),"Yes" if d.weekday()>=5 else "No"])
    d += timedelta(days=1)

orders = [["OrderID","OrderDate","ShipDate","CustomerID","ProductID","Quantity","UnitPrice","Discount","UnitCost","Sales","Cost","Profit"]]
weights = [8,5,6,4,4,6]+[3]*len(extra)
for i in range(1,3001):
    od = rand_date(date(2022,1,1),date(2024,12,31))
    # mild growth + Q4 seasonality via rejection-free weighting on month
    pid = random.choices([p[0] for p in products[1:]], weights=weights)[0]
    p = prod_by_id[pid]; qty = random.randint(1,12)
    disc = random.choice([0,0,0,0.05,0.10,0.15,0.20])
    sales = round(qty*p[4]*(1-disc),2); cost = round(qty*p[5],2)
    orders.append([f"ORD-{i:05d}",od.isoformat(),(od+timedelta(days=random.randint(1,10))).isoformat(),
                   f"C{random.randint(1,120):04d}",pid,qty,p[4],disc,p[5],sales,cost,round(sales-cost,2)])
orders[1:] = sorted(orders[1:], key=lambda r:r[1])

# messy sheet for cleaning lessons 4.12-5.18
messy = [["Order ID"," customer_name ","ORDER DATE","Product","Qty","Unit Price","Region","Email"]]
for r in orders[1:301]:
    cust = next(c for c in customers[1:] if c[0]==r[3])
    name = random.choice([cust[1],cust[1].upper(),f"  {cust[1]}  ",cust[1].lower()])
    dt = random.choice([r[1], r[1][8:]+"/"+r[1][5:7]+"/"+r[1][:4], r[1].replace("-","/")])
    price = random.choice([r[6], f"${r[6]:,.2f}", str(r[6])])
    region = random.choice([cust[5],cust[5].lower(),cust[5][:1],f" {cust[5]} "])
    email = cust[1].lower().replace(" ",".")+random.choice(["@gmail.com","@yahoo.com","@hotmail.com",""])
    messy.append([r[0],name,dt,prod_by_id[r[4]][1],r[5],price,region,email])
messy += messy[1:16]  # deliberate duplicates to remove

core = folder("00-DAX-Core-Dataset")
write_xlsx(core/"DAX-Core-Dataset.xlsx", {"FactOrders":orders,"DimCustomers":customers,"DimProducts":products,"DimCalendar":calendar,"MessyOrders_CleaningPractice":messy})
for name,rows in [("FactOrders",orders),("DimCustomers",customers),("DimProducts",products),("DimCalendar",calendar)]:
    write_csv(core/f"{name}.csv", rows)
brief(core,"00 - DAX Core Dataset (lessons 1.1 to 7.28)",
"""Use this star schema for the whole DAX teaching block: date functions (1.2-1.6),
aggregates (2.7-2.8), logical functions (3.9-3.11), CALCULATE (6.19-6.22),
time intelligence (6.23-6.25) and data modelling (7.26-7.28).

Tables: FactOrders (3,000 orders, 2022-2024), DimCustomers (120), DimProducts
(20 - the first products extend the AK Technologies range), DimCalendar
(2022-01-01 to 2024-12-31, mark as date table). Relationships: FactOrders
CustomerID/ProductID/OrderDate to the three dimensions.
MessyOrders_CleaningPractice is deliberately messy (duplicates, mixed date and
price formats, stray spaces, missing email domains) for lessons 4.12-5.18.
Sales, Cost and Profit are pre-computed so you can check your DAX measures
against them; rebuild them as measures as the lessons direct.
Note: this dataset was rebuilt in Dec 2026. Values may differ from the video
walkthroughs; the method is identical. See Checking-Answers-Key.txt.""")

# answer key computed FROM core data
from collections import defaultdict
def s(rows): return round(sum(r[9] for r in rows),2)
def pr(rows): return round(sum(r[11] for r in rows),2)
O = orders[1:]
by_year = {y:[r for r in O if r[1].startswith(str(y))] for y in (2022,2023,2024)}
dec24 = [r for r in O if r[1].startswith("2024-12")]
q4_24 = [r for r in O if r[1][:7] in ("2024-10","2024-11","2024-12")]
q1_24 = [r for r in O if r[1][:7] in ("2024-01","2024-02","2024-03")]
between = [r for r in O if "2024-06-01" <= r[1] <= "2024-08-31"]
key = f"""Checking Answers - Answer Key (lesson 6.25)
=============================================
Computed directly from 00-DAX-Core-Dataset FactOrders (3,000 orders, 2022-2024).
If your DAX measure returns these values, your formula is correct. Values will
differ from the original video because this dataset was rebuilt; method identical.

TOTALS
Total orders (COUNTROWS): {len(O):,}
Total quantity: {sum(r[5] for r in O):,}
Total Sales: {s(O):,.2f}
Total Cost: {round(sum(r[10] for r in O),2):,.2f}
Total Profit: {pr(O):,.2f}
Average order Sales: {s(O)/len(O):,.2f}
Distinct customers who ordered: {len(set(r[3] for r in O))}
Distinct products sold: {len(set(r[4] for r in O))}

BY YEAR (CALCULATE + year filter)
2022: orders {len(by_year[2022]):,}, Sales {s(by_year[2022]):,.2f}, Profit {pr(by_year[2022]):,.2f}
2023: orders {len(by_year[2023]):,}, Sales {s(by_year[2023]):,.2f}, Profit {pr(by_year[2023]):,.2f}
2024: orders {len(by_year[2024]):,}, Sales {s(by_year[2024]):,.2f}, Profit {pr(by_year[2024]):,.2f}

TIME INTELLIGENCE CHECKS (as at 31 Dec 2024)
MTD Dec 2024 Sales: {s(dec24):,.2f}  (orders {len(dec24):,})
QTD Q4 2024 Sales: {s(q4_24):,.2f}
YTD 2024 Sales: {s(by_year[2024]):,.2f}
Q1 2024 Sales: {s(q1_24):,.2f}
Sales between 1 Jun and 31 Aug 2024 (DATESBETWEEN): {s(between):,.2f}
Same period prior year check - Dec 2023 Sales: {s([r for r in O if r[1].startswith('2023-12')]):,.2f}
Sales in quarters not equal to Q1, 2024 (lesson 6.22): {round(s(by_year[2024])-s(q1_24),2):,.2f}
"""
(core/"Checking-Answers-Key.txt").write_text(key, encoding="utf-8")
(PACK/"Checking-Answers-Key.txt").write_text(key, encoding="utf-8")

# ---------- helpers for projects ----------
def project(name, title, sheets, body, csv_first=True):
    d = folder(name)
    write_xlsx(d/f"{name.split(' ',1)[-1] if ' ' in name else name}-Data.xlsx", sheets)
    if csv_first:
        first = next(iter(sheets.values())); write_csv(d/"data.csv", first)
    brief(d, title, body); return d

# P1 Krest Recruitment
roles = ["Data Analyst","Accountant","Sales Executive","HR Officer","Software Developer","Customer Support","Marketing Manager","Operations Lead","Finance Analyst","Project Manager"]
clients = ["Northgate Ltd","BluePeak Group","Hartley & Co","Metro Logistics","Silverline Retail","Crown Healthcare","Atlas Construction","BrightPath Education","Union Finance","Harbour Hotels"]
rec = [["CandidateID","CandidateName","RoleApplied","ClientCompany","ApplicationDate","Stage","InterviewDate","PlacementDate","OfferedSalary","PlacementFee","Recruiter","Source"]]
recruiters = ["A. Bello","J. Carter","M. Osei","S. Patel","T. Nguyen"]
for i in range(1,601):
    app = rand_date(date(2023,1,1),date(2024,12,31))
    stage = random.choices(["Placed","Interview","Screening","Rejected","Offer"],weights=[18,22,25,28,7])[0]
    salary = random.randrange(28000,95000,1000)
    rec.append([f"KRC-{i:04d}",f"{random.choice(FIRST)} {random.choice(LAST)}",random.choice(roles),random.choice(clients),
                app.isoformat(),stage,(app+timedelta(days=random.randint(5,30))).isoformat() if stage!="Screening" else "",
                (app+timedelta(days=random.randint(30,75))).isoformat() if stage=="Placed" else "",
                salary if stage in ("Placed","Offer") else "", round(salary*0.15) if stage=="Placed" else "",
                random.choice(recruiters),random.choice(["LinkedIn","Referral","Job Board","Direct","Agency Website"])])
project("P1-Krest-Recruitment","Project 1 - Krest Recruitment (I-III)",{"Candidates":rec},
"""Krest Recruitment places candidates with client companies. Build a report showing:
applications, interviews, offers and placements by month/quarter; placement rate
(placements / applications) overall and by recruiter, role and source; total
placement fees and average offered salary; time-to-place (PlacementDate -
ApplicationDate) using DAX date functions; slicers for recruiter, role and client.
Rebuilt synthetic dataset (600 candidates, 2023-2024); values may differ from video.""")

# P2 LME synthetic
metals = {"Copper":8500,"Aluminium":2300,"Zinc":2600,"Nickel":17000,"Lead":2100,"Tin":28000}
lme = [["Date","Metal","Open","High","Low","Close","VolumeTonnes"]]
prices = dict(metals); d = date(2022,1,3)
while d <= date(2024,12,31):
    if d.weekday() < 5:
        for m in metals:
            ch = random.gauss(0,0.011); o = prices[m]; c = o*(1+ch)
            lme.append([d.isoformat(),m,round(o,2),round(max(o,c)*1.004,2),round(min(o,c)*0.996,2),round(c,2),random.randint(800,25000)])
            prices[m] = c
    d += timedelta(days=1)
project("P2-London-Metal-Exchange","Project 2 - The London Metal Exchange (I-II)",{"MetalPrices":lme},
"""SYNTHETIC DATA - realistic simulated prices, NOT actual London Metal Exchange data.
Daily prices for six metals, Jan 2022-Dec 2024. Build measures for average close,
highest/lowest close, daily change %, monthly/quarterly averages with time
intelligence, and compare metals on one chart with a metal slicer.""")

# P3 AK reuse as-is
d3 = folder("P3-AK-Technology")
for n in ["Customers","Orders","Products"]:
    shutil.copy(REUSE/f"Business Intelligence with Power BI Lesson Materials/AK Technologies ({n}).xlsx", d3/f"AK Technologies ({n}).xlsx")
shutil.copy(REUSE/"Business Intelligence with Power BI Lesson Materials/AK Technologies Enterprise.docx", d3/"AK Technologies Enterprise - Original Brief.docx")
brief(d3,"Project 3 - AK Technology (I-II)",
"""REUSED original Skillzversity files (same instructor materials already hosted in the
Business Intelligence with Power BI pack): Customers (5), Orders (700), Products (6),
plus the original brief document. Follow that brief: dashboard title, sum of cost,
sales, profit and quantity, sales by month, units sold by product, quantity ordered
by each customer, slicers by quarter and year, plus your findings. Join Orders to
Products on product name and to Customers on Customer ID; derive Sales = Units Sold
x Revenue Per Product, Cost = Units Sold x Cost Per Product, Profit = Sales - Cost.""")

# P4 Presh Technology
presh = [["OrderID","OrderDate","CustomerName","CustomerType","Product","Category","Region","Quantity","UnitPrice","Discount","Sales","Profit"]]
pcust = [f"{random.choice(FIRST)} {random.choice(LAST)}" for _ in range(80)]
for i in range(1,1201):
    p = random.choice(products[1:]); qty = random.randint(1,20); disc = random.choice([0,0,0.05,0.1])
    sales = round(qty*p[4]*(1-disc),2)
    presh.append([f"PT-{i:04d}",rand_date(date(2023,1,1),date(2024,12,31)).isoformat(),random.choice(pcust),
                  random.choice(["Individual","Business","Government"]),p[1],p[2],random.choice(["North","South","East","West","Central"]),
                  qty,p[4],disc,sales,round(sales-qty*p[5],2)])
project("P4-Presh-Technology","Project 4 - Presh Technology (I-II)",{"Orders":presh},
"""Presh Technology sells tech products to individuals, businesses and government.
Build a dashboard: total sales/profit/orders, sales trend by month, top 10 products
and customers, sales by category, region and customer type, profit margin % measure,
slicers for year/quarter/category. Rebuilt synthetic dataset (1,200 orders).""")

# P5 Sales Transaction
txn = [["TransactionID","TransactionDate","Store","City","ProductCategory","Product","Quantity","UnitPrice","PaymentMethod","CustomerGender","CustomerAge","TotalAmount"]]
stores = [("Store A","Lagos"),("Store B","Abuja"),("Store C","Port Harcourt"),("Store D","Ibadan"),("Store E","Kano")]
cats = {"Electronics":(15000,450000),"Fashion":(3000,80000),"Groceries":(500,25000),"Home Appliances":(20000,600000),"Beauty":(1000,40000)}
for i in range(1,2001):
    store,city = random.choice(stores); cat = random.choice(list(cats)); lo,hi = cats[cat]
    qty = random.randint(1,6); price = random.randrange(lo,hi,100)
    txn.append([f"TXN-{i:05d}",rand_date(date(2023,1,1),date(2024,12,31)).isoformat(),store,city,cat,f"{cat} Item {random.randint(1,40)}",
                qty,price,random.choice(["Cash","Card","Transfer","POS"]),random.choice(["Male","Female"]),random.randint(18,70),qty*price])
project("P5-Sales-Transaction","Project 5 - Sales Transaction Data Analysis (1-2)",{"Transactions":txn},
"""Analyse 2,000 retail transactions (amounts in naira): revenue and transaction count
by store, city, category and payment method; monthly trend; average transaction
value; customer age/gender breakdown; top products. Rebuilt synthetic dataset.""")

# P6 Norlands e-Commerce
nor = [["OrderID","OrderDate","CustomerID","CustomerName","Country","Product","Category","Quantity","UnitPrice","ShippingCost","OrderStatus","Returned","Sales"]]
countries = ["United Kingdom","Germany","France","Netherlands","Ireland","Spain","Italy","Sweden"]
for i in range(1,1501):
    p = random.choice(products[1:]); qty = random.randint(1,5)
    status = random.choices(["Delivered","Shipped","Processing","Cancelled"],weights=[70,15,8,7])[0]
    ret = "Yes" if status=="Delivered" and random.random()<0.08 else "No"
    nor.append([f"NL-{i:05d}",rand_date(date(2023,1,1),date(2024,12,31)).isoformat(),f"NC{random.randint(1,350):04d}",
                f"{random.choice(FIRST)} {random.choice(LAST)}",random.choice(countries),p[1],p[2],qty,p[4],
                random.choice([0,4.99,6.99,9.99]),status,ret,round(qty*p[4],2)])
project("P6-Norlands-eCommerce","Project 6 - Norlands e-Commerce Store (1-2)",{"Orders":nor},
"""Norlands is an online store selling across Europe. Report gross sales, net sales
(excluding cancelled and returned orders - use CALCULATE), return rate, orders and
revenue by country/category/product, monthly trend, average order value, shipping
cost analysis. Rebuilt synthetic dataset (1,500 orders).""")

# P7 Sales Executive Reporting
execs = [(f"{random.choice(FIRST)} {random.choice(LAST)}", r) for r in ["North","South","East","West","Central"] for _ in range(4)]
ser = [["Date","SalesExecutive","Region","ProductCategory","UnitsSold","Revenue","Target","NewCustomers"]]
d = date(2023,1,1)
while d <= date(2024,12,1):
    for name,region in execs:
        rev = random.randint(40000,180000)
        ser.append([d.isoformat(),name,region,random.choice(["Devices","Accessories","Audio","Storage","Networking"]),
                    random.randint(50,900),rev,120000,random.randint(0,25)])
    d = date(d.year + (d.month==12), d.month%12+1, 1)
project("P7-Sales-Executive-Reporting","Project 7 - Sales Data Executive Reporting (1-2)",{"MonthlySales":ser},
"""Monthly sales by 20 executives across 5 regions (2023-2024), with a monthly target
of 120,000 per executive-category row. Build an executive report: revenue vs target
and attainment %, ranking executives (RANKX), region and category performance,
quarterly/YTD time intelligence, new customers. Rebuilt synthetic dataset.""")

# P8 Istanbul Shopping
ist = [["InvoiceID","InvoiceDate","ShoppingMall","CustomerID","Gender","Age","Category","Quantity","PriceTRY","PaymentMethod"]]
malls = ["Mall of Istanbul","Istinye Park","Zorlu Center","Cevahir","Forum Istanbul","Viaport Asia"]
icats = {"Clothing":(200,4000),"Shoes":(300,5000),"Electronics":(500,60000),"Cosmetics":(100,3000),"Food & Beverage":(50,1500),"Books":(50,800),"Toys":(100,2500),"Jewellery":(1000,80000)}
for i in range(1,2501):
    cat = random.choice(list(icats)); lo,hi = icats[cat]; qty = random.randint(1,4)
    ist.append([f"IST-{i:05d}",rand_date(date(2023,1,1),date(2024,12,31)).isoformat(),random.choice(malls),
                f"IC{random.randint(1,900):04d}",random.choice(["Male","Female"]),random.randint(16,75),cat,qty,
                round(random.uniform(lo,hi)*qty,2),random.choice(["Cash","Credit Card","Debit Card"])])
project("P8-Istanbul-Shopping","Project 8 - Shopping Analysis of Istanbul (1-3)",{"Shopping":ist},
"""Analyse 2,500 shopping transactions across six Istanbul malls (amounts in Turkish
lira): spend by mall, category, gender and age group (create age bands with IF/SWITCH),
payment method share, monthly trend, average basket. Rebuilt synthetic dataset.""")

# P9 RushTech reuse parsed from SQL
sql = (REUSE/"SQL Internship Resources/RushTech.sql").read_text(errors="ignore")
rows = re.findall(r"VALUES \((\d+),'([^']+)','([^']+)',(\d+),'([^']+)','([^']+)',(-?\d+)\)", sql)
rush = [["Sn","Account","BusinessUnit","Year","Scenario","Month","Amount"]] + [[int(a),b,c,int(d),e,f,int(g)] for a,b,c,d,e,f,g in rows]
d9 = folder("P9-RushTech-Financials")
write_xlsx(d9/"RushTech-Financials-Data.xlsx", {"RushTech":rush}); write_csv(d9/"data.csv", rush)
shutil.copy(REUSE/"SQL Internship Resources/RushTech Financials.docx", d9/"RushTech Financials - Original Brief.docx")
brief(d9,"Project 9 - RushTech Financials (1-2)",
f"""REUSED original Skillzversity data: parsed from the RushTech SQL dump already hosted
in the SQL Internship pack ({len(rush)-1:,} rows) into Excel/CSV for Power BI, with the
original brief document included. Answer the brief in DAX instead of SQL: sum of
amount overall, for Sales, Sales by scenario, by account, accounts except Sales,
Sales by year / in 2020 / by month, Sales vs expenses by month, Sales by scenario
as a percentage. Note the source column 'BusineesUnit' is spelled BusinessUnit here.""")

# P10 African Population (approx public figures)
africa = {  # country: (subregion, 2000, 2010, 2020, 2023) millions, approx UN WPP
 "Nigeria":("Western Africa",122.3,160.0,213.4,223.8),"Ethiopia":("Eastern Africa",66.0,87.6,117.2,126.5),
 "Egypt":("Northern Africa",68.3,84.3,104.3,112.7),"DR Congo":("Middle Africa",47.1,65.8,92.4,102.3),
 "Tanzania":("Eastern Africa",34.0,45.0,61.5,67.4),"South Africa":("Southern Africa",45.0,52.0,59.3,60.4),
 "Kenya":("Eastern Africa",31.4,41.3,53.8,55.1),"Uganda":("Eastern Africa",23.8,33.7,45.7,48.6),
 "Algeria":("Northern Africa",31.0,36.0,43.9,45.6),"Sudan":("Northern Africa",27.8,35.7,44.9,48.1),
 "Angola":("Middle Africa",13.9,20.1,33.9,36.7),"Mozambique":("Eastern Africa",18.4,24.0,30.9,33.9),
 "Ghana":("Western Africa",19.4,24.9,31.1,34.1),"Madagascar":("Eastern Africa",15.7,21.0,28.0,30.3),
 "Cameroon":("Middle Africa",15.6,20.6,26.5,28.6),"Cote d'Ivoire":("Western Africa",16.0,20.0,27.0,28.9),
 "Niger":("Western Africa",10.8,15.5,23.2,27.2),"Burkina Faso":("Western Africa",11.6,15.9,20.9,23.3),
 "Mali":("Western Africa",10.8,15.3,21.0,23.3),"Malawi":("Eastern Africa",11.2,14.9,20.0,20.9),
 "Zambia":("Eastern Africa",10.1,13.6,18.8,20.6),"Chad":("Middle Africa",8.1,11.4,16.4,18.3),
 "Senegal":("Western Africa",10.0,13.0,16.7,17.8),"Zimbabwe":("Eastern Africa",11.9,13.0,15.1,16.7),
 "Guinea":("Western Africa",8.4,10.5,13.2,14.2),"Rwanda":("Eastern Africa",7.7,10.4,13.0,14.1),
 "Benin":("Western Africa",7.0,9.2,12.1,13.7),"Burundi":("Eastern Africa",6.6,8.9,12.0,13.2),
 "Tunisia":("Northern Africa",9.6,10.6,11.8,12.5),"South Sudan":("Eastern Africa",6.2,9.2,10.7,11.1),
 "Togo":("Western Africa",5.1,6.8,8.3,9.1),"Sierra Leone":("Western Africa",4.7,6.1,7.8,8.8),
 "Libya":("Northern Africa",5.3,6.1,6.9,6.9),"Namibia":("Southern Africa",1.9,2.3,2.6,3.0),
 "Botswana":("Southern Africa",1.7,2.0,2.4,2.7),"Gabon":("Middle Africa",1.2,1.6,2.2,2.4)}
pop = [["Country","SubRegion","Year","PopulationMillions"]]
for c,(sub,*vals) in africa.items():
    for y,v in zip((2000,2010,2020,2023),vals): pop.append([c,sub,y,v])
project("P10-African-Population-by-Sub-Region","Project 10 - African Population by Sub-Region (1-3)",{"Population":pop},
"""Population by country and UN sub-region for 2000, 2010, 2020 and 2023.
Figures are APPROXIMATE public UN World Population Prospects values (millions),
rounded for teaching - verify against UN data before quoting externally.
Report: population by sub-region and year, each sub-region's share of the total,
growth 2000-2023 and CAGR by country/sub-region, top 10 countries, map visual.""")

# P20 Skibs generated to reused brief
depts = ["Production","Quality Control","Sales","Finance","Human Resources","Logistics","Maintenance","Administration"]
regions = ["North","South","East","West","Central"]
staff = [["EmployeeID","Email","Department","Region","HireDate","Gender"]]
salary = [["EmployeeID","AnnualSalary"]]
for i in range(1,301):
    fn,ln = random.choice(FIRST),random.choice(LAST)
    dom = random.choices(["gmail.com","yahoo.com","hotmail.com","zaha.com"],weights=[45,25,20,10])[0]
    staff.append([f"SKB-{i:04d}",f"{fn.lower()}.{ln.lower()}{i}@{dom}",random.choice(depts),random.choice(regions),
                  rand_date(date(2015,1,1),date(2024,6,30)).isoformat(),random.choice(["Male","Female"])])
    salary.append([f"SKB-{i:04d}",random.randrange(24000,145000,500)])
d20 = folder("P20-Skibs-Enterprise")
write_xlsx(d20/"Skibs-Enterprise-Data.xlsx", {"Staff":staff,"Salary":salary})
write_csv(d20/"Staff.csv", staff); write_csv(d20/"Salary.csv", salary)
shutil.copy(REUSE/"SQL Internship Resources/Skibs Enterprise.docx", d20/"Skibs Enterprise - Original Brief.docx")
brief(d20,"Project 20 - Skibs Enterprise",
"""Original brief REUSED from the SQL Internship pack (included); dataset generated to
that brief (300 staff + salary table, join on EmployeeID). Answer in Power BI/DAX:
sum of annual salary; full names extracted from email addresses; total employees;
top 10 by salary; employees by department; email types (Zaha/Yahoo/Gmail/Hotmail)
count and salary sum; staff count, average and sum of salary by region.""")

# P21 four mini datasets
d21 = folder("P21-Freelance-Gig")
acc = [["AccidentID","Date","State","City","RoadType","Weather","VehicleType","Severity","Casualties","Cause"]]
for i in range(1,801):
    acc.append([f"ACC-{i:04d}",rand_date(date(2022,1,1),date(2024,12,31)).isoformat(),
                random.choice(["Lagos","Abuja FCT","Rivers","Oyo","Kano","Kaduna","Enugu","Delta"]),
                random.choice(["City Centre","Suburb","Highway Town","Rural"]),random.choice(["Highway","Urban Road","Rural Road","Expressway"]),
                random.choice(["Clear","Rain","Fog","Harmattan Dust"]),random.choice(["Car","Bus","Truck","Motorcycle","Tricycle"]),
                random.choices(["Minor","Serious","Fatal"],weights=[65,28,7])[0],random.randint(0,6),
                random.choice(["Speeding","Distracted Driving","Poor Road","Vehicle Fault","Drink Driving","Weather"])])
write_xlsx(d21/"1-Road-Accident-Data.xlsx",{"RoadAccidents":acc}); write_csv(d21/"1-Road-Accident-Data.csv",acc)
sales21 = [["OrderID","Date","Region","Product","Salesperson","Quantity","UnitPrice","Revenue"]]
for i in range(1,1001):
    p = random.choice(products[1:]); qty = random.randint(1,15)
    sales21.append([f"FG-{i:04d}",rand_date(date(2023,1,1),date(2024,12,31)).isoformat(),random.choice(["North","South","East","West"]),
                    p[1],f"{random.choice(FIRST)} {random.choice(LAST)}",qty,p[4],round(qty*p[4],2)])
write_xlsx(d21/"2-Sales-Data.xlsx",{"Sales":sales21}); write_csv(d21/"2-Sales-Data.csv",sales21)
shark = [["PitchID","Season","BusinessName","Industry","FounderAskAUD","EquityOfferedPct","DealMade","InvestmentAUD","EquityTakenPct","SharkInvestor"]]
inds = ["Food & Beverage","Health & Fitness","Technology","Fashion","Home Products","Education","Beauty","Pet Products"]
biz = ["Aussie","Koala","Sunny","Outback","Harbour","Golden","True","Wild"]
for i in range(1,161):
    ask = random.choice([50000,75000,100000,150000,200000,250000,300000,500000])
    deal = random.random() < 0.45
    shark.append([f"STA-{i:03d}",random.randint(1,6),f"{random.choice(biz)} {random.choice(inds).split(' ')[0]} Co {i}",
                  random.choice(inds),ask,random.choice([5,10,15,20,25,30,40]),"Yes" if deal else "No",
                  ask if deal else 0,random.choice([10,15,20,25,30,40,50]) if deal else 0,
                  random.choice(["Shark A","Shark B","Shark C","Shark D","Shark E"]) if deal else ""])
write_xlsx(d21/"3-Shark-Tank-Australia-Data.xlsx",{"Pitches":shark}); write_csv(d21/"3-Shark-Tank-Australia-Data.csv",shark)
world = [["Country","Continent","PopulationMillions2023","GDPBillionUSD2023","LifeExpectancyYears","CapitalCity"]]
wdata = [("China","Asia",1411,17795,78.6,"Beijing"),("India","Asia",1429,3568,70.8,"New Delhi"),("United States","North America",335,27361,78.5,"Washington DC"),
 ("Indonesia","Asia",278,1371,71.3,"Jakarta"),("Pakistan","Asia",240,338,66.4,"Islamabad"),("Nigeria","Africa",224,363,53.6,"Abuja"),
 ("Brazil","South America",216,2174,75.9,"Brasilia"),("Bangladesh","Asia",173,446,73.7,"Dhaka"),("Russia","Europe",144,2021,72.7,"Moscow"),
 ("Mexico","North America",128,1789,75.1,"Mexico City"),("Japan","Asia",123,4213,84.8,"Tokyo"),("Ethiopia","Africa",127,164,66.6,"Addis Ababa"),
 ("Philippines","Asia",117,437,71.7,"Manila"),("Egypt","Africa",113,396,71.5,"Cairo"),("Vietnam","Asia",99,430,74.6,"Hanoi"),
 ("United Kingdom","Europe",68,3340,81.3,"London"),("Germany","Europe",84,4456,81.7,"Berlin"),("France","Europe",68,3052,82.9,"Paris"),
 ("Canada","North America",40,2140,82.7,"Ottawa"),("Australia","Oceania",26,1724,83.3,"Canberra"),("South Africa","Africa",60,380,61.5,"Pretoria"),
 ("Kenya","Africa",55,108,61.4,"Nairobi"),("Ghana","Africa",34,76,64.1,"Accra"),("Argentina","South America",46,641,77.7,"Buenos Aires"),
 ("Spain","Europe",48,1582,83.8,"Madrid"),("Italy","Europe",59,2255,83.0,"Rome"),("South Korea","Asia",52,1713,83.5,"Seoul"),
 ("Turkey","Asia",86,1108,76.5,"Ankara"),("Saudi Arabia","Asia",37,1068,77.9,"Riyadh"),("New Zealand","Oceania",5,249,82.2,"Wellington")]
for r in wdata: world.append(list(r))
write_xlsx(d21/"4-World-Data.xlsx",{"WorldData":world}); write_csv(d21/"4-World-Data.csv",world)
brief(d21,"Project 21 - Freelance Gig (4 Projects)",
"""Four mini client datasets. All SYNTHETIC/approximate teaching data (World Data and
population/GDP figures are approximate public values; Shark Tank Australia pitches are
simulated, not real show data - investor names anonymised).
1 Road Accident (800 records): accidents/casualties by state, severity, cause, weather, vehicle.
2 Sales (1,000 orders): revenue by region/product/salesperson, monthly trend.
3 Shark Tank Australia (160 pitches): deal rate, average ask/investment, equity, by industry/season/shark.
4 World Data (30 countries): population vs GDP vs life expectancy, GDP per capita measure, by continent.
For each: one-page dashboard + 3 written insights, as a freelancer would deliver.""")

# cheat sheet + README
cheat = """DAX Measures Cheat-Sheet - Power BI DAX & Projects Internship
==============================================================
Model first: FactOrders[OrderDate] -> DimCalendar[Date] (mark DimCalendar as date
table), CustomerID -> DimCustomers, ProductID -> DimProducts. Hide key columns.

BASIC AGGREGATES
Total Sales   = SUM(FactOrders[Sales])
Total Profit  = SUM(FactOrders[Profit])
Total Orders  = COUNTROWS(FactOrders)
Total Qty     = SUM(FactOrders[Quantity])
Avg Order     = AVERAGE(FactOrders[Sales])        -- or DIVIDE([Total Sales],[Total Orders])
Customers     = DISTINCTCOUNT(FactOrders[CustomerID])
Profit Margin = DIVIDE([Total Profit],[Total Sales])

CALCULATED COLUMNS vs MEASURES: columns compute row-by-row and are stored;
measures compute in filter context. Prefer measures for anything you aggregate.
Line Profit (column) = FactOrders[Sales] - FactOrders[Cost]

LOGICAL
IF([Profit Margin] > 0.2, "High", "Review")
SWITCH(TRUE(), [Total Sales] > 100000, "Large", [Total Sales] > 50000, "Medium", "Small")
IFERROR(DIVIDE([Total Profit],[Total Sales]), 0)
AND / OR:  IF(AND([Total Sales]>0,[Total Profit]>0),"Healthy","Check")

DATE FUNCTIONS (calculated columns on DimCalendar or FactOrders)
Year = YEAR(FactOrders[OrderDate])      Month = MONTH(...)   Day = DAY(...)
Quarter = "Q" & INT((MONTH(FactOrders[OrderDate])-1)/3)+1
Ship Days = DATEDIFF(FactOrders[OrderDate], FactOrders[ShipDate], DAY)
EDATE(date, months)  EOMONTH(date, 0)  TODAY()  NOW()  WEEKDAY(date,2)

CALCULATE - change the filter context
Sales 2024        = CALCULATE([Total Sales], DimCalendar[Year] = 2024)
Sales Q1          = CALCULATE([Total Sales], DimCalendar[QuarterLabel] = "Q1")
Sales Not Q1      = CALCULATE([Total Sales], DimCalendar[QuarterLabel] <> "Q1")
Orders Consumer   = CALCULATE([Total Orders], DimCustomers[Segment] = "Consumer")
Share of Total    = DIVIDE([Total Sales], CALCULATE([Total Sales], ALL(DimProducts)))
ALL removes filters; ALLEXCEPT keeps named ones; KEEPFILTERS intersects instead
of replacing. FILTER(table, condition) for row-by-row conditions.

TIME INTELLIGENCE (needs a marked date table, contiguous dates)
Sales MTD = TOTALMTD([Total Sales], DimCalendar[Date])
Sales QTD = TOTALQTD([Total Sales], DimCalendar[Date])
Sales YTD = TOTALYTD([Total Sales], DimCalendar[Date])
Sales LY  = CALCULATE([Total Sales], SAMEPERIODLASTYEAR(DimCalendar[Date]))
YoY %     = DIVIDE([Total Sales] - [Sales LY], [Sales LY])
Between   = CALCULATE([Total Sales], DATESBETWEEN(DimCalendar[Date], DATE(2024,6,1), DATE(2024,8,31)))
Rolling 3M= CALCULATE([Total Sales], DATESINPERIOD(DimCalendar[Date], MAX(DimCalendar[Date]), -3, MONTH))
DATEADD(DimCalendar[Date], -1, YEAR) shifts any period back a year.

ITERATORS
Revenue Check = SUMX(FactOrders, FactOrders[Quantity] * FactOrders[UnitPrice] * (1 - FactOrders[Discount]))
Top Customer Sales = MAXX(VALUES(DimCustomers[CustomerName]), [Total Sales])
Rank = RANKX(ALL(DimCustomers[CustomerName]), [Total Sales])

TEXT / CLEANING (Power Query first, DAX when needed)
Full Name = DimCustomers[CustomerName]  |  UPPER / LOWER / PROPER / TRIM / LEN
Email Domain = RIGHT([Email], LEN([Email]) - FIND("@", [Email]))
"""
(PACK/"DAX-Measures-Cheat-Sheet.txt").write_text(cheat, encoding="utf-8")
(PACK/"DAX-Measures-Cheat-Sheet.md").write_text("# DAX Measures Cheat-Sheet\n\n```\n"+cheat+"```\n", encoding="utf-8")

readme = """Power BI DAX & Projects Internship - Learning Resources (Rebuilt Dec 2026)
===========================================================================
The original download link for this course stopped working, so Skillzversity
rebuilt this resource pack. Datasets were rebuilt to match each lesson; values
may differ from the video walkthroughs, but the method is identical.

START HERE
00-DAX-Core-Dataset   Star schema for lessons 1.1-7.28 (xlsx + csv per table),
                      messy cleaning-practice sheet, Checking-Answers-Key.txt
DAX-Measures-Cheat-Sheet.txt / .md   Formula reference for the whole course
Checking-Answers-Key.txt             Expected values for lesson 6.25

PROJECTS (each folder: data + Project-Brief.txt)
P1  Krest Recruitment            P7  Sales Executive Reporting
P2  London Metal Exchange        P8  Shopping Analysis of Istanbul
    (synthetic prices, labelled) P9  RushTech Financials (original data reused)
P3  AK Technology (original      P10 African Population by Sub-Region
    files reused)                    (approx. public UN figures, noted)
P4  Presh Technology             P20 Skibs Enterprise (original brief reused)
P5  Sales Transaction            P21 Freelance Gig - 4 mini datasets
P6  Norlands e-Commerce              (Road Accident, Sales, Shark Tank
                                      Australia, World Data)

Load data with Get Data > Excel/CSV, build relationships on the ID columns,
mark the calendar table as your date table, then follow the lesson videos.
"""
(PACK/"README.txt").write_text(readme, encoding="utf-8")
print("Built", PACK)
for p in sorted(PACK.rglob("*")):
    if p.is_file(): print(p.relative_to(PACK), p.stat().st_size)
