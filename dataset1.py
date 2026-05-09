"""
Riverton Synthetic Data Generator — OG (Pre-Implementation)
────────────────────────────────────────────────────────────
Conditions source : Riverton_Conditions.xlsx
  Sheet 1         : Permits_Conditions
  Sheet 2         : Citations_Conditions
Output            : Riverton_Synthetic_OG.xlsx  (Permits + Citations sheets)
Console           : Full distribution validation printed after generation
Year              : 2024
Records           : 1,625 permits | 848 citations
"""

import random, datetime
from pathlib import Path
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Styling ────────────────────────────────────────────────────────────────
H1_FILL  = PatternFill("solid", start_color="1F3864")
H2_FILL  = PatternFill("solid", start_color="2E75B6")
ALT_FILL = PatternFill("solid", start_color="D6E4F7")
H1_FONT  = Font(name="Arial", bold=True, color="FFFFFF", size=11)
H2_FONT  = Font(name="Arial", bold=True, color="FFFFFF", size=10)
BODY     = Font(name="Arial", size=10)
L_ALIGN  = Alignment(horizontal="left",  vertical="center", wrap_text=True)
C_ALIGN  = Alignment(horizontal="center",vertical="center", wrap_text=True)
THIN     = Border(left=Side(style="thin"),  right=Side(style="thin"),
                  top=Side(style="thin"),   bottom=Side(style="thin"))

def hdr(ws, row, col, val, span=1, fill=H1_FILL, font=H1_FONT):
    c = ws.cell(row=row, column=col, value=val)
    c.fill=fill; c.font=font; c.alignment=C_ALIGN; c.border=THIN
    if span>1: ws.merge_cells(start_row=row,start_column=col,end_row=row,end_column=col+span-1)

def wc(ws, row, col, val, fill=None):
    c = ws.cell(row=row, column=col, value=val)
    c.font=BODY; c.alignment=L_ALIGN; c.border=THIN
    if fill: c.fill=fill

# ══════════════════════════════════════════════════════════════════════════
# CONDITION DATA — OG column (idx=0)
# Source: Riverton_Conditions.xlsx  →  Permits_Conditions / Citations_Conditions
# Midpoints: range in Excel = mid ± 0.5%  |  Every group sums to exactly 100%
# device_sync_lag_hrs = time between field action and system sync
# ══════════════════════════════════════════════════════════════════════════

# (og_mid, post_mid, fixed_fee_$)
PERMIT_TYPE = {
    "Residential" : (41.5, 40.0,  75),
    "Visitor"     : (18.5, 18.0,  50),
    "Contractor"  : (14.5, 14.5, 150),
    "Temporary"   : (13.5, 15.5, 100),
    "University"  : (12.0, 12.0,  75),
}  # OG sum = 100.0 ✓

PERMIT_NBHD = {
    "Downtown"            : (19.0, 19.5),
    "Westside"            : (18.0, 17.0),
    "University District" : (17.0, 18.5),
    "Eastside"            : (15.5, 13.5),
    "Northgate"           : (15.5, 15.5),
    "Historic Quarter"    : (15.0, 16.0),
}  # OG sum = 100.0 ✓

PERMIT_ZONE = {
    "Z1":(13.0,12.0), "Z2":(14.5,14.5), "Z3":(13.0,11.0), "Z4":(11.0,13.0),
    "Z5":(12.0,13.0), "Z6":(13.0,11.5), "Z7":(11.5,13.0), "Z8":(12.0,12.0),
}  # OG sum = 100.0 ✓

OG_SOURCE   = {"Spreadsheet": 57.5, "Paper": 42.5}  # OG sum = 100.0 ✓

PERMIT_STATUS = {
    "Approved": (69.5, 91.5),
    "Pending" : (12.5,  4.0),
    "Expired" : (11.0,  1.5),
    "Denied"  : ( 7.0,  3.0),
}  # OG sum = 100.0 ✓

OG_ERROR_RATE = 11.0   # % → range 10.5%–11.5%

# (og_mid, post_mid, fixed_fine_$)
VIOLATION_TYPE = {
    "Expired Permit"   : (28.0, 28.5,  50),
    "No Permit"        : (26.0, 24.5,  75),
    "Wrong Zone"       : (22.0, 23.0,  60),
    "Overtime Parking" : (13.5, 12.5,  40),
    "Blocked Zone"     : (10.5, 11.5, 100),
}  # OG sum = 100.0 ✓

CIT_NBHD = {
    "Downtown"            : (21.0, 21.0),
    "Westside"            : (18.0, 14.5),
    "Northgate"           : (16.5, 14.0),
    "University District" : (16.5, 19.0),
    "Historic Quarter"    : (15.0, 15.5),
    "Eastside"            : (13.0, 16.0),
}  # OG sum = 100.0 ✓

CIT_ZONE = {
    "Z1":(12.0,12.5), "Z2":(16.0,12.0), "Z3":(12.0,14.0), "Z4":(13.0,11.5),
    "Z5":(10.0,11.0), "Z6":(11.5,12.0), "Z7":(11.5,14.5), "Z8":(14.0,12.5),
}  # OG sum = 100.0 ✓

PAYMENT_STATUS = {
    "Paid"    : (65.0, 75.5),
    "Unpaid"  : (18.0, 12.0),
    "Disputed": (10.0,  7.5),
    "Waived"  : ( 7.0,  5.0),
}  # OG sum = 100.0 ✓

OG_WRONGFUL_RATE   = 9.5   # % → range 9%–10%
OG_REFUND_APPR_RT  = 90.0  # % of refund claims → range 89.5%–90.5%

# ── Helpers ────────────────────────────────────────────────────────────────
def wch(d, idx):
    keys=[k for k in d]; wts=[float(v[idx]) for v in d.values()]
    tot=sum(wts); return random.choices(keys,weights=[w/tot for w in wts],k=1)[0]

def sch(d):
    keys=list(d); wts=list(d.values()); tot=sum(wts)
    return random.choices(keys,weights=[w/tot for w in wts],k=1)[0]

def bar(pct, width=30):
    filled=int(round(pct/100*width)); return "█"*filled + "░"*(width-filled)

# ══════════════════════════════════════════════════════════════════════════
# GENERATE PERMITS
# ══════════════════════════════════════════════════════════════════════════

def generate_permits(n=1625, seed=42):
    random.seed(seed); np.random.seed(seed)
    ids=sorted(random.sample(range(1,n*3),n)); rows=[]
    for bid in ids:
        ptype  = wch(PERMIT_TYPE,0)
        nbhd   = wch(PERMIT_NBHD,0)
        zone   = wch(PERMIT_ZONE,0)
        src    = sch(OG_SOURCE)
        status = wch(PERMIT_STATUS,0)
        sub    = datetime.date(2024,1,1)+datetime.timedelta(days=random.randint(0,364))
        lag    = random.choices([0,1,2,3,4],weights=[38,31,20,7,4])[0]
        appr   = sub+datetime.timedelta(days=lag)
        expiry = (sub+datetime.timedelta(days=90)).isoformat() if status in("Approved","Pending") else None
        has_err= random.random()<(OG_ERROR_RATE/100)
        fee    = PERMIT_TYPE[ptype][2]
        lag_h  = (round(float(np.random.lognormal(1.5,0.6)),2) if random.random()<0.60
                  else round(random.uniform(40,95),2))
        lag_h  = max(0.46,min(95.0,lag_h))
        rows.append({
            "permit_id"          :f"PRM-{bid:05d}",
            "applicant_id"       :f"APP-{random.randint(1,2500):04d}",
            "permit_type"        :ptype,
            "neighborhood"       :nbhd,
            "zone"               :zone,
            "submission_source"  :src,
            "submission_date"    :sub.isoformat(),
            "approval_date"      :appr.isoformat() if status!="Denied" else None,
            "status"             :status,
            "expiry_date"        :expiry,
            "has_data_error"     :has_err,
            "permit_fee"         :fee,
            "device_sync_lag_hrs":lag_h,
        })
    return pd.DataFrame(rows)

# ══════════════════════════════════════════════════════════════════════════
# GENERATE CITATIONS
# ══════════════════════════════════════════════════════════════════════════

def generate_citations(n=848, permit_ids=None, seed=99):
    random.seed(seed); np.random.seed(seed)
    permit_ids=permit_ids or []
    ids=sorted(random.sample(range(1,n*3),n)); rows=[]
    for bid in ids:
        viol    = wch(VIOLATION_TYPE,0)
        fine    = VIOLATION_TYPE[viol][2]
        nbhd    = wch(CIT_NBHD,0)
        zone    = wch(CIT_ZONE,0)
        pay     = wch(PAYMENT_STATUS,0)
        wrong   = random.random()<(OG_WRONGFUL_RATE/100)
        cdt     = datetime.date(2024,1,1)+datetime.timedelta(days=random.randint(0,364))
        linked  = random.choice(permit_ids) if viol=="Expired Permit" and permit_ids else None
        lag_h   = round(random.uniform(0.5,8.0),2)
        if wrong:
            rc=True; rs="Approved" if random.random()<(OG_REFUND_APPR_RT/100) else "Denied"
            ra=fine if rs=="Approved" else 0
        else:
            rc,rs,ra=False,None,0
        rows.append({
            "citation_id"         :f"CIT-{bid:05d}",
            "officer_id"          :f"OFF-{random.randint(1,20):03d}",
            "neighborhood"        :nbhd,
            "zone"                :zone,
            "violation_type"      :viol,
            "fine_amount"         :fine,
            "citation_date"       :cdt.isoformat(),
            "payment_status"      :pay,
            "is_wrongful_citation":wrong,
            "device_sync_lag_hrs" :lag_h,
            "linked_permit_id"    :linked,
            "refund_claim"        :rc,
            "refund_status"       :rs,
            "refund_amount"       :ra,
        })
    return pd.DataFrame(rows)

# ══════════════════════════════════════════════════════════════════════════
# WRITE EXCEL
# ══════════════════════════════════════════════════════════════════════════

def write_excel(p_df, c_df, out_path):
    wb=Workbook(); wb.remove(wb.active)
    for sname,df in [("Permits",p_df),("Citations",c_df)]:
        ws=wb.create_sheet(sname)
        hdr(ws,1,1,f"Riverton {sname} – OG Pre-Implementation (Synthetic 2024)",span=len(df.columns))
        for ci,col in enumerate(df.columns,1): hdr(ws,2,ci,col,fill=H2_FILL,font=H2_FONT)
        for ri,row_data in enumerate(df.itertuples(index=False),3):
            alt=ALT_FILL if ri%2==0 else None
            for ci,v in enumerate(row_data,1): wc(ws,ri,ci,v,fill=alt)
        for ci,col in enumerate(df.columns,1):
            mlen=max(len(str(col)), df[col].astype(str).str.len().max() if len(df) else 0)
            ws.column_dimensions[get_column_letter(ci)].width=min(mlen+3,32)
        ws.freeze_panes="A3"
    wb.save(out_path)

# ══════════════════════════════════════════════════════════════════════════
# CONSOLE REPORT
# ══════════════════════════════════════════════════════════════════════════

def print_report(p_df, c_df, out_path):
    SEP="═"*72
    sep="─"*72
    print(f"\n{SEP}")
    print("  RIVERTON OG (PRE-IMPLEMENTATION) — SYNTHETIC DATA REPORT")
    print(f"  Conditions source : Riverton_Conditions.xlsx")
    print(f"  Output            : {out_path.name}")
    print(SEP)

    print(f"\n  PERMITS   ({len(p_df):,} records | Year 2024)")
    print(sep)

    def dist(df, col, targets, unit="%"):
        vc=df[col].value_counts(normalize=True)*100
        print(f"\n  {col}:")
        for name,mid in targets.items():
            lo=max(0,mid-0.5); hi=mid+0.5
            actual=vc.get(name,0.0)
            flag="✔" if lo<=actual<=hi else "✗"
            print(f"    {flag} {name:<26} {actual:5.2f}%  {bar(actual,25)}  target {lo:.1f}%–{hi:.1f}%")

    dist(p_df,"permit_type",    {k:v[0] for k,v in PERMIT_TYPE.items()})
    dist(p_df,"neighborhood",   {k:v[0] for k,v in PERMIT_NBHD.items()})
    dist(p_df,"zone",           {k:v[0] for k,v in PERMIT_ZONE.items()})
    dist(p_df,"submission_source",{"Spreadsheet":57.5,"Paper":42.5})
    dist(p_df,"status",         {k:v[0] for k,v in PERMIT_STATUS.items()})

    err_pct=p_df["has_data_error"].mean()*100
    flag="✔" if 10.5<=err_pct<=11.5 else "✗"
    print(f"\n  has_data_error:")
    print(f"    {flag} True   {err_pct:5.2f}%  {bar(err_pct,25)}  target 10.5%–11.5%")
    print(f"    {'✔' if True else ''} False  {100-err_pct:5.2f}%  {bar(100-err_pct,25)}  target 88.5%–89.5%")

    lag=p_df["device_sync_lag_hrs"]
    print(f"\n  device_sync_lag_hrs  (time between field action and system sync):")
    print(f"    mean={lag.mean():.2f} hrs  |  median={lag.median():.2f} hrs  |  "
          f"min={lag.min():.2f}  max={lag.max():.2f}  |  target mean ~25–31 hrs")

    fee_ok = all(p_df[p_df["permit_type"]==pt]["permit_fee"].eq(PERMIT_TYPE[pt][2]).all()
                 for pt in PERMIT_TYPE)
    print(f"\n  permit_fee fixed check: {'✔ All fees match permit_type mapping' if fee_ok else '✗ MISMATCH'}")

    # ── Citations ──
    print(f"\n  CITATIONS  ({len(c_df):,} records | Year 2024)")
    print(sep)

    dist(c_df,"violation_type",  {k:v[0] for k,v in VIOLATION_TYPE.items()})
    dist(c_df,"neighborhood",    {k:v[0] for k,v in CIT_NBHD.items()})
    dist(c_df,"zone",            {k:v[0] for k,v in CIT_ZONE.items()})
    dist(c_df,"payment_status",  {k:v[0] for k,v in PAYMENT_STATUS.items()})

    wr=c_df["is_wrongful_citation"].mean()*100
    flag="✔" if 9.0<=wr<=10.0 else "✗"
    print(f"\n  is_wrongful_citation:")
    print(f"    {flag} True   {wr:5.2f}%  {bar(wr,25)}  target 9%–10%")
    print(f"      False  {100-wr:5.2f}%  {bar(100-wr,25)}  target 90%–91%")

    rc=c_df[c_df["refund_claim"]==True]
    if len(rc):
        appr=rc["refund_status"].eq("Approved").mean()*100
        flag="✔" if 89.5<=appr<=90.5 else "✗"
        print(f"\n  refund_status  (of {len(rc)} claims):")
        print(f"    {flag} Approved  {appr:.2f}%   target 89.5%–90.5%")
        print(f"      Denied    {100-appr:.2f}%   target 9.5%–10.5%")

    fine_ok=all(c_df[c_df["violation_type"]==vt]["fine_amount"].eq(VIOLATION_TYPE[vt][2]).all()
                for vt in VIOLATION_TYPE)
    print(f"\n  fine_amount fixed check: {'✔ All fines match violation_type mapping' if fine_ok else '✗ MISMATCH'}")

    refund_ok=(c_df.apply(
        lambda r: r["refund_amount"]==(r["fine_amount"] if r["refund_status"]=="Approved" else 0)
                  if r["refund_claim"] else r["refund_amount"]==0, axis=1)).all()
    print(f"  refund_amount logic check: {'✔ All refund amounts correct' if refund_ok else '✗ MISMATCH'}")

    lag2=c_df["device_sync_lag_hrs"]
    print(f"\n  device_sync_lag_hrs  (time between field action and system sync):")
    print(f"    mean={lag2.mean():.2f} hrs  |  median={lag2.median():.2f} hrs  |  "
          f"min={lag2.min():.2f}  max={lag2.max():.2f}  |  target mean ~4.2 hrs")

    print(f"\n{SEP}")
    print(f"  ✅  OG dataset written → {out_path}")
    print(f"      Sheets: Permits ({len(p_df):,} rows)  |  Citations ({len(c_df):,} rows)")
    print(SEP+"\n")

# ══════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════

if __name__=="__main__":
    out=Path(".")
    out.mkdir(parents=True,exist_ok=True)
    out_path=out/"Riverton_Synthetic_OG.xlsx"

    print("\nGenerating OG permits …")
    p_df=generate_permits(1625,seed=42)
    print("Generating OG citations …")
    c_df=generate_citations(848,permit_ids=p_df["permit_id"].tolist(),seed=99)
    print("Writing Excel …")
    write_excel(p_df,c_df,out_path)
    print_report(p_df,c_df,out_path)