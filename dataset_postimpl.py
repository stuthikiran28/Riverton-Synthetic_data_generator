"""
Riverton Synthetic Data Generator — Post-Implementation
────────────────────────────────────────────────────────────
Conditions source : Riverton_Conditions.xlsx
  Sheet 1         : Permits_Conditions
  Sheet 2         : Citations_Conditions
Output            : Riverton_Synthetic_Post.xlsx  (Permits + Citations sheets)
Console           : Full distribution validation printed after generation
Year              : 2025
Records           : 1,800 permits | 1,000 citations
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
H2_FILL  = PatternFill("solid", start_color="375623")   # green — Post
ALT_FILL = PatternFill("solid", start_color="E2EFDA")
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
# CONDITION DATA — Post column (idx=1)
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
}  # Post sum = 100.0 ✓

PERMIT_NBHD = {
    "Downtown"            : (19.0, 19.5),
    "Westside"            : (18.0, 17.0),
    "University District" : (17.0, 18.5),
    "Eastside"            : (15.5, 13.5),
    "Northgate"           : (15.5, 15.5),
    "Historic Quarter"    : (15.0, 16.0),
}  # Post sum = 100.0 ✓

PERMIT_ZONE = {
    "Z1":(13.0,12.0), "Z2":(14.5,14.5), "Z3":(13.0,11.0), "Z4":(11.0,13.0),
    "Z5":(12.0,13.0), "Z6":(13.0,11.5), "Z7":(11.5,13.0), "Z8":(12.0,12.0),
}  # Post sum = 100.0 ✓

POST_SOURCE = "Portal"   # 100% — no range needed

PERMIT_STATUS = {
    "Approved": (69.5, 91.5),
    "Pending" : (12.5,  4.0),
    "Expired" : (11.0,  1.5),
    "Denied"  : ( 7.0,  3.0),
}  # Post sum = 100.0 ✓

POST_ERROR_RATE = 0.5   # % → range 0%–1%

# (og_mid, post_mid, fixed_fine_$)
VIOLATION_TYPE = {
    "Expired Permit"   : (28.0, 28.5,  50),
    "No Permit"        : (26.0, 24.5,  75),
    "Wrong Zone"       : (22.0, 23.0,  60),
    "Overtime Parking" : (13.5, 12.5,  40),
    "Blocked Zone"     : (10.5, 11.5, 100),
}  # Post sum = 100.0 ✓

CIT_NBHD = {
    "Downtown"            : (21.0, 21.0),
    "Westside"            : (18.0, 14.5),
    "Northgate"           : (16.5, 14.0),
    "University District" : (16.5, 19.0),
    "Historic Quarter"    : (15.0, 15.5),
    "Eastside"            : (13.0, 16.0),
}  # Post sum = 100.0 ✓

CIT_ZONE = {
    "Z1":(12.0,12.5), "Z2":(16.0,12.0), "Z3":(12.0,14.0), "Z4":(13.0,11.5),
    "Z5":(10.0,11.0), "Z6":(11.5,12.0), "Z7":(11.5,14.5), "Z8":(14.0,12.5),
}  # Post sum = 100.0 ✓

PAYMENT_STATUS = {
    "Paid"    : (65.0, 75.5),
    "Unpaid"  : (18.0, 12.0),
    "Disputed": (10.0,  7.5),
    "Waived"  : ( 7.0,  5.0),
}  # Post sum = 100.0 ✓

POST_WRONGFUL_RATE  = 1.0   # % → range 0.5%–1.5%
POST_REFUND_APPR_RT = 57.0  # % of refund claims → range 56.5%–57.5%

# ── Helpers ────────────────────────────────────────────────────────────────
def wch(d, idx):
    keys=list(d); wts=[float(v[idx]) for v in d.values()]
    tot=sum(wts); return random.choices(keys,weights=[w/tot for w in wts],k=1)[0]

def bar(pct, width=30):
    filled=int(round(pct/100*width)); return "█"*filled+"░"*(width-filled)

# ══════════════════════════════════════════════════════════════════════════
# GENERATE PERMITS
# ══════════════════════════════════════════════════════════════════════════

def generate_permits(n=1800, seed=7):
    random.seed(seed); np.random.seed(seed)
    ids=sorted(random.sample(range(1,n*3),n)); rows=[]
    for bid in ids:
        ptype  = wch(PERMIT_TYPE,1)
        nbhd   = wch(PERMIT_NBHD,1)
        zone   = wch(PERMIT_ZONE,1)
        status = wch(PERMIT_STATUS,1)
        sub    = datetime.date(2025,1,1)+datetime.timedelta(days=random.randint(0,364))
        appr   = sub   # instant portal
        expiry = (sub+datetime.timedelta(days=365)).isoformat() if status=="Approved" else None
        has_err= random.random()<(POST_ERROR_RATE/100)
        fee    = PERMIT_TYPE[ptype][2]
        lag_h  = round(random.uniform(0.000278,0.00222),6)
        rows.append({
            "permit_id"          :f"PRM-POST-{bid:05d}",
            "applicant_id"       :f"APP-{random.randint(1,2500):04d}",
            "permit_type"        :ptype,
            "neighborhood"       :nbhd,
            "zone"               :zone,
            "submission_source"  :POST_SOURCE,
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

def generate_citations(n=1000, permit_ids=None, seed=13):
    random.seed(seed); np.random.seed(seed)
    permit_ids=permit_ids or []
    ids=sorted(random.sample(range(1,n*3),n)); rows=[]
    for bid in ids:
        viol    = wch(VIOLATION_TYPE,1)
        fine    = VIOLATION_TYPE[viol][2]
        nbhd    = wch(CIT_NBHD,1)
        zone    = wch(CIT_ZONE,1)
        pay     = wch(PAYMENT_STATUS,1)
        wrong   = random.random()<(POST_WRONGFUL_RATE/100)
        cdt     = datetime.date(2025,1,1)+datetime.timedelta(days=random.randint(0,364))
        linked  = random.choice(permit_ids) if viol=="Expired Permit" and permit_ids else None
        lag_h   = round(random.uniform(0.000278,0.00222),6)
        if wrong:
            rc=True; rs="Approved" if random.random()<(POST_REFUND_APPR_RT/100) else "Denied"
            ra=fine if rs=="Approved" else 0
        else:
            rc,rs,ra=False,None,0
        rows.append({
            "citation_id"         :f"CIT-POST-{bid:05d}",
            "officer_id"          :f"OFF-{random.randint(1,30):03d}",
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
        hdr(ws,1,1,f"Riverton {sname} – Post-Implementation (Synthetic 2025)",span=len(df.columns))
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
    SEP="═"*72; sep="─"*72
    print(f"\n{SEP}")
    print("  RIVERTON POST-IMPLEMENTATION — SYNTHETIC DATA REPORT")
    print(f"  Conditions source : Riverton_Conditions.xlsx")
    print(f"  Output            : {out_path.name}")
    print(SEP)

    def dist(df, col, targets):
        vc=df[col].value_counts(normalize=True)*100
        print(f"\n  {col}:")
        for name,mid in targets.items():
            lo=max(0,mid-0.5); hi=mid+0.5
            actual=vc.get(name,0.0)
            flag="✔" if lo<=actual<=hi else "✗"
            print(f"    {flag} {name:<26} {actual:5.2f}%  {bar(actual,25)}  target {lo:.1f}%–{hi:.1f}%")

    print(f"\n  PERMITS   ({len(p_df):,} records | Year 2025)")
    print(sep)
    dist(p_df,"permit_type",   {k:v[1] for k,v in PERMIT_TYPE.items()})
    dist(p_df,"neighborhood",  {k:v[1] for k,v in PERMIT_NBHD.items()})
    dist(p_df,"zone",          {k:v[1] for k,v in PERMIT_ZONE.items()})
    dist(p_df,"status",        {k:v[1] for k,v in PERMIT_STATUS.items()})

    src_pct=p_df["submission_source"].eq("Portal").mean()*100
    print(f"\n  submission_source:")
    print(f"    ✔ Portal   {src_pct:5.2f}%  {bar(src_pct,25)}  target 100%")

    err_pct=p_df["has_data_error"].mean()*100
    flag="✔" if 0.0<=err_pct<=1.0 else "✗"
    print(f"\n  has_data_error:")
    print(f"    {flag} True   {err_pct:5.2f}%  {bar(err_pct,25)}  target 0%–1%")
    print(f"      False  {100-err_pct:5.2f}%  {bar(100-err_pct,25)}  target 99%–100%")

    lag=p_df["device_sync_lag_hrs"]
    print(f"\n  device_sync_lag_hrs  (time between field action and system sync):")
    print(f"    mean={lag.mean():.6f} hrs  |  min={lag.min():.6f}  max={lag.max():.6f}  |  target ~0.001 hrs")

    fee_ok=all(p_df[p_df["permit_type"]==pt]["permit_fee"].eq(PERMIT_TYPE[pt][2]).all()
               for pt in PERMIT_TYPE)
    print(f"\n  permit_fee fixed check: {'✔ All fees match permit_type mapping' if fee_ok else '✗ MISMATCH'}")

    print(f"\n  CITATIONS  ({len(c_df):,} records | Year 2025)")
    print(sep)
    dist(c_df,"violation_type", {k:v[1] for k,v in VIOLATION_TYPE.items()})
    dist(c_df,"neighborhood",   {k:v[1] for k,v in CIT_NBHD.items()})
    dist(c_df,"zone",           {k:v[1] for k,v in CIT_ZONE.items()})
    dist(c_df,"payment_status", {k:v[1] for k,v in PAYMENT_STATUS.items()})

    wr=c_df["is_wrongful_citation"].mean()*100
    flag="✔" if 0.5<=wr<=1.5 else "✗"
    print(f"\n  is_wrongful_citation:")
    print(f"    {flag} True   {wr:5.2f}%  {bar(wr,25)}  target 0.5%–1.5%")
    print(f"      False  {100-wr:5.2f}%  {bar(100-wr,25)}  target 98.5%–99.5%")

    rc=c_df[c_df["refund_claim"]==True]
    if len(rc):
        appr=rc["refund_status"].eq("Approved").mean()*100
        flag="✔" if 56.5<=appr<=57.5 else "✗"
        print(f"\n  refund_status  (of {len(rc)} claims):")
        print(f"    {flag} Approved  {appr:.2f}%   target 56.5%–57.5%")
        print(f"      Denied    {100-appr:.2f}%   target 42.5%–43.5%")

    fine_ok=all(c_df[c_df["violation_type"]==vt]["fine_amount"].eq(VIOLATION_TYPE[vt][2]).all()
                for vt in VIOLATION_TYPE)
    print(f"\n  fine_amount fixed check: {'✔ All fines match violation_type mapping' if fine_ok else '✗ MISMATCH'}")

    refund_ok=(c_df.apply(
        lambda r: r["refund_amount"]==(r["fine_amount"] if r["refund_status"]=="Approved" else 0)
                  if r["refund_claim"] else r["refund_amount"]==0, axis=1)).all()
    print(f"  refund_amount logic check: {'✔ All refund amounts correct' if refund_ok else '✗ MISMATCH'}")

    lag2=c_df["device_sync_lag_hrs"]
    print(f"\n  device_sync_lag_hrs  (time between field action and system sync):")
    print(f"    mean={lag2.mean():.6f} hrs  |  min={lag2.min():.6f}  max={lag2.max():.6f}  |  target ~0.001 hrs")

    print(f"\n{SEP}")
    print(f"  ✅  Post dataset written → {out_path}")
    print(f"      Sheets: Permits ({len(p_df):,} rows)  |  Citations ({len(c_df):,} rows)")
    print(SEP+"\n")

# ══════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════

if __name__=="__main__":
    out=Path(".")
    out.mkdir(parents=True,exist_ok=True)
    out_path=out/"Riverton_Synthetic_Post.xlsx"

    print("\nGenerating Post-Implementation permits …")
    p_df=generate_permits(1800,seed=7)
    print("Generating Post-Implementation citations …")
    c_df=generate_citations(1000,permit_ids=p_df["permit_id"].tolist(),seed=13)
    print("Writing Excel …")
    write_excel(p_df,c_df,out_path)
    print_report(p_df,c_df,out_path)