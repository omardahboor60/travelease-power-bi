"""Generates TravelEase_Simulated_Data.xlsx. ALL DATA IS SIMULATED (fixed seed = same file every run).
Product names and prices follow the TravelEase Wix site. Everything else is an assumption."""
import datetime as dt, os, random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

R = random.Random(2026)
HERE = os.path.dirname(os.path.abspath(__file__))
pick = lambda d: R.choices(list(d), list(d.values()))[0]

# id, name, category, destination, price, supplier cost share, daily allotment, popularity
P = [
 ("P01","Amman Grand Place Hotel","Luxury Hotels","Amman",150,.82,4,13),
 ("P02","Petra Desert Camp Experience","Adventure Tours","Petra",120,.76,4,16),
 ("P03","Aqaba Red Sea Resort & Spa","Luxury Hotels","Aqaba",200,.84,4,13),
 ("P04","Dead Sea Marriott Resort & Spa","Luxury Hotels","Dead Sea",180,.86,4,14),
 ("P05","Jerash Heritage Tour Package","City Breaks","Jerash",35,.68,4,10),
 ("P06","Dana Biosphere Reserve Ecolodge","Adventure Tours","Dana",50,.75,3,6),
 ("P07","Madaba & Mount Nebo Excursion","City Breaks","Madaba",20,.65,3,7),
 ("P08","Ajloun Forest Cabin Stay","Adventure Tours","Ajloun",95,.78,3,8),
 ("P09","Wadi Mujib Adventure Pass","Adventure Tours","Wadi Mujib",35,.70,4,9),
 ("P10","Amman Downtown Food & Culture Tour","City Breaks","Amman",20,.60,3,8),
]
STARS = {"P01":"4 stars","P03":"5 stars","P04":"5 stars"}
products = [[a,b,c,d,p,round(p*s,2),cap,STARS.get(a,"Not rated")] for a,b,c,d,p,s,cap,_ in P]
price = {x[0]:x[4] for x in P}; pop = {x[0]:x[7] for x in P}; cat = {x[0]:x[2] for x in P}

CITY = {("Amman","Jordan"):38,("Irbid","Jordan"):13,("Zarqa","Jordan"):11,("Aqaba","Jordan"):5,("Salt","Jordan"):5,
        ("Riyadh","Saudi Arabia"):9,("Jeddah","Saudi Arabia"):5,("Dubai","UAE"):7,("Kuwait City","Kuwait"):4,("Doha","Qatar"):3}
customers = []
for i in range(1,901):
    city,country = pick(CITY)
    customers.append([f"C{i:04d}", pick({"Female":49,"Male":51}), pick({"21-30":36,"31-40":34,"41-50":30}),
                      city, country, pick({"Family":42,"Couple":27,"Individual":20,"Business":11})])

SEASON = {1:.62,2:.70,3:1.10,4:1.45,5:1.20,6:.85,7:.95,8:1.05,9:1.10,10:1.50,11:1.05,12:.80}
days = [dt.date(2024,1,1)+dt.timedelta(n) for n in range(731)]
w = [SEASON[d.month]*(1.18 if d.year==2025 else 1)*(1.25 if d.weekday() in (3,4,5) else 1) for d in days]
dates = sorted(R.choices(days,w,k=3000))
bookings, details = [], []
for i,d in enumerate(dates,1):
    lead = min(90,max(1,int(R.expovariate(1/24))))
    policy = pick({"Free cancellation":60,"Non-refundable":40})
    p_cancel = .07 + .0032*lead + (.05 if policy=="Free cancellation" else -.03)
    r = R.random()
    status = "Cancelled" if r<p_cancel else "Refunded" if r<p_cancel+.035 else "Completed"
    pids = []
    for _ in range(pick({1:68,2:26,3:6})):
        summer = d.month in (6,7,8)
        c = {k:v*(1.6 if k=="P03" and summer else .6 if k in("P02","P09") and summer else 1) for k,v in pop.items() if k not in pids}
        pids.append(pick(c))
    disc = pick({0:62,.05:14,.10:16,.15:8})
    for p in pids:
        q = pick({1:42,2:36,3:15,4:7}) if cat[p]=="Luxury Hotels" else pick({1:22,2:40,3:16,4:15,5:7})
        details.append([None,f"B{i:05d}",p,q,price[p],disc])
    score = None
    if status=="Completed" and R.random()<.62:
        score = pick({5:46,4:33,3:13,2:5,1:3}) if cat[pids[0]]!="City Breaks" else pick({5:34,4:35,3:19,2:8,1:4})
    bookings.append([f"B{i:05d}",d,d+dt.timedelta(lead),R.choice(customers)[0],status,
                     pick({"Visa":64,"Cash":36}),pick({"Website":46,"Instagram":27,"Google Ads":17,"Referral":10}),policy,score])
for n,x in enumerate(details,1): x[0]=f"D{n:05d}"

# ---- deliberate data-quality problems, to be fixed in Power Query ----
def sample(rows,k,ok=lambda r:True): return R.sample([r for r in rows if ok(r)],k)
for r in sample(customers,18): r[3]=None
for r in sample(customers,25,lambda r:r[3]=="Amman"): r[3]=R.choice(["amman","AMMAN"," Amman "])
products[1][2]="adventure tours"; products[6][2]="City  Breaks"
for r in sample(bookings,60,lambda r:r[4]=="Cancelled"): r[4]=R.choice(["Canceled","cancelled","CANCELLED"])
for r in sample(bookings,70,lambda r:r[4]=="Completed"): r[4]=R.choice(["completed","COMPLETED"," Completed"])
for r in sample(bookings,35): r[5]=None
for r in sample(bookings,12): r[2]=r[1]-dt.timedelta(R.randint(1,20))
for r in sample(details,20): r[4]=None
for r in sample(details,15,lambda r:r[5]>0): r[5]=round(r[5]*100)
count={}
for r in details: count[r[1]]=count.get(r[1],0)+1
used=set()
for r in R.sample(details,len(details)):
    if len(used)==10: break
    if count[r[1]]>1 and r[1] not in used: r[3]=R.choice([0,-1,-2]); used.add(r[1])
def add_dupes(rows,k):
    for r in R.sample(rows,k): rows.insert(R.randint(0,len(rows)),list(r))
add_dupes(bookings,25); add_dupes(details,30); add_dupes(customers,8)

wb=Workbook(); ws=wb.active; ws.title="README"
def sheet(name,head,rows,widths=None):
    s=wb.create_sheet(name); s.append(head)
    for r in rows: s.append(r)
    for c in s[1]: c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="142B45")
    s.freeze_panes="A2"
    for i in range(1,len(head)+1): s.column_dimensions[get_column_letter(i)].width=(widths or [20]*99)[i-1]
    return s
H={"Products":["ProductID","ProductName","Category","Destination","UnitPrice","UnitCost","DailyAllotment","StarRating"],
   "Customers":["CustomerID","Gender","AgeGroup","City","Country","Segment"],
   "Bookings":["BookingID","BookingDate","TravelDate","CustomerID","Status","PaymentMethod","SalesChannel","CancellationPolicy","ReviewScore"],
   "BookingDetails":["DetailID","BookingID","ProductID","Quantity","UnitPrice","Discount"]}
sheet("Products",H["Products"],products,[12,38,20,16,12,12,16,14]); sheet("Customers",H["Customers"],customers)
b=sheet("Bookings",H["Bookings"],bookings); sheet("BookingDetails",H["BookingDetails"],details)
for row in b.iter_rows(min_row=2,min_col=2,max_col=3):
    for c in row: c.number_format="yyyy-mm-dd"
DD=[("Products","ProductID","Primary key"),("Products","ProductName","Name as on the Wix site (site typo 'Read Sea' corrected)"),
("Products","Category","Luxury Hotels / Adventure Tours / City Breaks (assignment of products is an assumption)"),
("Products","Destination","Where the stay or tour takes place"),("Products","UnitPrice","JOD per unit, from the Wix site"),
("Products","UnitCost","JOD per unit paid to the supplier (assumption). Sales minus cost = TravelEase commission"),("Products","DailyAllotment","Units per day available to TravelEase (assumption)"),
("Products","StarRating","Hotel stars (assumption); Not rated = tours, camps, cabins and lodges"),
("Customers","CustomerID","Primary key; fictional customer, no personal data"),("Customers","Gender","Female / Male"),("Customers","AgeGroup","Age band"),
("Customers","City","City of residence"),("Customers","Country","Country of residence"),("Customers","Segment","Family / Couple / Individual / Business"),
("Bookings","BookingID","Primary key; one row per booking (order)"),("Bookings","BookingDate","Date the booking was made"),("Bookings","TravelDate","Start date of the stay or tour"),
("Bookings","CustomerID","Links to Customers"),("Bookings","Status","Completed / Cancelled / Refunded"),("Bookings","PaymentMethod","Visa / Cash"),
("Bookings","SalesChannel","Website / Instagram / Google Ads / Referral"),("Bookings","CancellationPolicy","Free cancellation / Non-refundable"),
("Bookings","ReviewScore","1-5; blank = no review (a valid blank)"),
("BookingDetails","DetailID","Primary key; one row per product in a booking"),("BookingDetails","BookingID","Links to Bookings"),("BookingDetails","ProductID","Links to Products"),
("BookingDetails","Quantity","Units: nights for hotels, persons for tours, camps, cabins and lodges"),("BookingDetails","UnitPrice","JOD per unit at booking"),("BookingDetails","Discount","Fraction: 0.10 = 10%")]
sheet("DataDictionary",["Table","Column","Meaning"],DD,[18,22,85])
for t in ["TravelEase - SIMULATED DATA","This is not real business data. It was generated by a Python script written with an AI tool (Claude) for course A0444404, because no real transactions exist.",
"Period: bookings made 2024-01-01 to 2025-12-31. Currency: JOD.","From the Wix site: product names and prices. Everything else is an assumption.",
"Patterns were built in on purpose: spring and autumn peaks, growth in 2025, more cancellations when the lead time is long or cancellation is free, more Aqaba demand in summer, lower review scores for City Breaks. Findings demonstrate the BI method; they are not facts about the Jordanian market.",
"The four data tables contain deliberate errors (duplicates, blanks, inconsistent text, invalid values) to be cleaned in Power Query.","Reproduce with: generate_data.py (seed 2026)."]: ws.append([t])
ws["A1"].font=Font(bold=True,size=14); ws.column_dimensions["A"].width=110
for r in ws["A"]: r.alignment=Alignment(wrap_text=True,vertical="top")
wb.save(os.path.join(HERE,"TravelEase_Simulated_Data.xlsx"))
