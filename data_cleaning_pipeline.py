"""
=============================================================
  Data Cleaning & Reporting Automation
  ─────────────────────────────────────────────────────────
  Steps:
    1. Load & audit the dirty dataset
    2. Detect all data quality issues
    3. Clean: missing values, duplicates, formats, outliers
    4. Validate cleaned data
    5. Generate automated Excel report with charts
    6. Generate HTML visual report
    7. Print full audit trail

  Run:  python data_cleaning_pipeline.py
=============================================================
"""

# ── 0. Imports ─────────────────────────────────────────
import warnings; warnings.filterwarnings("ignore")
import os, re, sys, json
from datetime import datetime

import numpy  as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.gridspec as gridspec
from   matplotlib.patches import FancyBboxPatch
import matplotlib.ticker  as mticker

import openpyxl
from   openpyxl.styles  import (PatternFill, Font, Alignment,
                                  Border, Side, GradientFill)
from   openpyxl.chart   import BarChart, LineChart, PieChart, Reference
from   openpyxl.chart.series import DataPoint
from   openpyxl.utils   import get_column_letter
import xlsxwriter

# ── Palette ────────────────────────────────────────────
C = dict(blue="#2563EB", teal="#0D9488", amber="#D97706",
         red="#DC2626",  green="#16A34A", purple="#7C3AED",
         slate="#475569", light="#F1F5F9", dark="#0F172A")

plt.rcParams.update({
    "figure.facecolor":"white","axes.facecolor":"#F8FAFC",
    "axes.spines.top":False,"axes.spines.right":False,
    "axes.grid":True,"grid.color":"#E2E8F0","grid.linewidth":0.7,
    "font.family":"DejaVu Sans",
})

CHARTS_DIR  = os.path.join(os.path.dirname(__file__), "charts")
OUTPUTS_DIR = os.path.join(os.path.dirname(__file__), "outputs")
DATA_PATH   = os.path.join(os.path.dirname(__file__), "data", "dirty_data.csv")
os.makedirs(CHARTS_DIR,  exist_ok=True)
os.makedirs(OUTPUTS_DIR, exist_ok=True)

LOG = []   # audit trail

def log(msg, level="INFO"):
    ts = datetime.now().strftime("%H:%M:%S")
    entry = f"[{ts}] [{level}] {msg}"
    LOG.append(entry)
    print(entry)

# ══════════════════════════════════════════════════════
# STEP 1 — Load & initial audit
# ══════════════════════════════════════════════════════
log("="*55)
log("DATA CLEANING & REPORTING AUTOMATION PIPELINE")
log("="*55)

if not os.path.exists(DATA_PATH):
    log("data/dirty_data.csv not found. Run generate_dirty_data.py first.", "ERROR")
    sys.exit(1)

raw = pd.read_csv(DATA_PATH, dtype=str)   # load everything as string first
log(f"Loaded raw data: {len(raw)} rows × {raw.shape[1]} columns")

AUDIT = {}  # stores before/after stats per issue type

# ══════════════════════════════════════════════════════
# STEP 2 — Detect issues (BEFORE cleaning)
# ══════════════════════════════════════════════════════
log("-"*50)
log("STEP 2 — Data Quality Audit (BEFORE cleaning)")
log("-"*50)

def count_missing(df):
    return df.isnull().sum().sum() + (df == "").sum().sum() + \
           (df == "nan").sum().sum() + (df == "NaN").sum().sum() + \
           (df == "N/A").sum().sum() + (df == "TBD").sum().sum()

before_rows    = len(raw)
before_missing = count_missing(raw)
before_dupes   = raw.duplicated().sum()

log(f"  Total rows            : {before_rows}")
log(f"  Missing / blank cells : {before_missing}")
log(f"  Exact duplicates      : {before_dupes}")

AUDIT["before"] = {
    "rows": before_rows,
    "missing": int(before_missing),
    "duplicates": int(before_dupes),
}

# Per-column missing
print("\n  Missing values per column:")
for col in raw.columns:
    n_miss = (raw[col].isnull() | raw[col].isin(["","nan","NaN","N/A","TBD","unknown"])).sum()
    pct    = n_miss / len(raw) * 100
    if n_miss > 0:
        print(f"    {col:<20} {n_miss:>4} missing  ({pct:.1f}%)")

# ══════════════════════════════════════════════════════
# STEP 3 — CLEAN
# ══════════════════════════════════════════════════════
log("-"*50)
log("STEP 3 — Cleaning Pipeline")
log("-"*50)

df = raw.copy()

# ── 3a. Standardise nulls ──────────────────────────────
NULL_VALS = ["", "nan", "NaN", "N/A", "n/a", "NA", "TBD",
             "tbd", "unknown", "Unknown", "UNKNOWN", "None",
             "none", "null", "NULL", "#N/A", "?", "-"]
df.replace(NULL_VALS, np.nan, inplace=True)
log(f"  Standardised null sentinels → NaN")

# ── 3b. Strip whitespace from all string columns ───────
str_cols = df.select_dtypes("object").columns
for col in str_cols:
    df[col] = df[col].str.strip()
log(f"  Stripped whitespace from {len(str_cols)} string columns")

# ── 3c. Drop exact duplicates ──────────────────────────
n_before = len(df)
df.drop_duplicates(inplace=True)
df.reset_index(drop=True, inplace=True)
n_exact_dupes = n_before - len(df)
log(f"  Removed {n_exact_dupes} exact duplicate rows  ({n_before}→{len(df)})")
AUDIT["exact_dupes_removed"] = n_exact_dupes

# ── 3d. Near-duplicates by customer_id + email ─────────
n_before = len(df)
df["_email_lower"] = df["email"].str.lower().str.strip()
df.drop_duplicates(subset=["customer_id","_email_lower"], keep="first", inplace=True)
df.drop(columns=["_email_lower"], inplace=True)
df.reset_index(drop=True, inplace=True)
n_near_dupes = n_before - len(df)
log(f"  Removed {n_near_dupes} near-duplicate rows (same customer_id + email)")
AUDIT["near_dupes_removed"] = n_near_dupes

# ── 3e. Clean names ────────────────────────────────────
for col in ["first_name","last_name"]:
    df[col] = df[col].str.title().str.strip()
log("  Normalised first_name / last_name → Title Case")

# ── 3f. Clean & validate age ──────────────────────────
df["age"] = pd.to_numeric(df["age"], errors="coerce")
invalid_age = ((df["age"] < 0) | (df["age"] > 110)).sum()
df.loc[(df["age"] < 0) | (df["age"] > 110), "age"] = np.nan
df["age"] = df["age"].round(0).astype("Int64")
median_age = int(df["age"].median())
df["age"].fillna(median_age, inplace=True)
log(f"  Age: {invalid_age} invalid values nulled → filled with median ({median_age})")
AUDIT["invalid_age"] = int(invalid_age)

# ── 3g. Validate & clean email ────────────────────────
EMAIL_RE = re.compile(r"^[\w\.\+\-]+@[\w\-]+\.[a-zA-Z]{2,}$")
def clean_email(v):
    if pd.isna(v): return np.nan
    v = str(v).strip().lower()
    return v if EMAIL_RE.match(v) else np.nan

before_null_email = df["email"].isna().sum()
df["email"] = df["email"].apply(clean_email)
after_null_email  = df["email"].isna().sum()
bad_emails = int(after_null_email - before_null_email)
log(f"  Email: {bad_emails} invalid addresses nulled")
AUDIT["invalid_emails"] = bad_emails

# ── 3h. Standardise phone ─────────────────────────────
def clean_phone(v):
    if pd.isna(v): return np.nan
    digits = re.sub(r"\D","", str(v))
    if digits.startswith("1") and len(digits)==11:
        digits = digits[1:]
    if len(digits) != 10 or digits in ["0000000000","1234567890"]:
        return np.nan
    return f"({digits[:3]}) {digits[3:6]}-{digits[6:]}"

df["phone"] = df["phone"].apply(clean_phone)
log("  Phone numbers standardised → (XXX) XXX-XXXX format")

# ── 3i. Standardise order_date ────────────────────────
DATE_FMTS = ["%Y-%m-%d","%d/%m/%Y","%m-%d-%Y","%d-%b-%Y","%Y/%m/%d","%m/%d/%Y"]
def parse_date(v):
    if pd.isna(v): return pd.NaT
    v = str(v).strip()
    for fmt in DATE_FMTS:
        try:
            dt = datetime.strptime(v, fmt)
            if 2018 <= dt.year <= 2025:
                return dt
        except: pass
    return pd.NaT

df["order_date"] = df["order_date"].apply(parse_date)
bad_dates = df["order_date"].isna().sum()
log(f"  Dates: {bad_dates} unparseable dates → NaT; standardised to YYYY-MM-DD")
AUDIT["invalid_dates"] = int(bad_dates)

# ── 3j. Clean order_amount ────────────────────────────
df["order_amount"] = pd.to_numeric(df["order_amount"], errors="coerce")
neg_amounts = (df["order_amount"] < 0).sum()
zero_amounts= (df["order_amount"] == 0).sum()
outlier_hi  = (df["order_amount"] > 10000).sum()
df.loc[df["order_amount"] < 0, "order_amount"] = np.nan
df.loc[df["order_amount"] > 10000, "order_amount"] = np.nan
median_amount = df["order_amount"].median()
df["order_amount"].fillna(median_amount, inplace=True)
df["order_amount"] = df["order_amount"].round(2)
log(f"  order_amount: {int(neg_amounts)} negative, {int(outlier_hi)} outliers → "
    f"nulled & filled with median (${median_amount:.2f})")
AUDIT["invalid_amounts"] = int(neg_amounts + outlier_hi)

# ── 3k. Clean quantity ────────────────────────────────
df["quantity"] = pd.to_numeric(df["quantity"], errors="coerce")
bad_qty = ((df["quantity"] <= 0) | (df["quantity"] > 200)).sum()
df.loc[(df["quantity"] <= 0) | (df["quantity"] > 200), "quantity"] = np.nan
df["quantity"].fillna(df["quantity"].median(), inplace=True)
df["quantity"] = df["quantity"].round(0).astype("Int64")
log(f"  Quantity: {int(bad_qty)} invalid values cleaned")

# ── 3l. Clean rating ──────────────────────────────────
df["rating"] = pd.to_numeric(df["rating"], errors="coerce")
bad_rating = ((df["rating"] < 1) | (df["rating"] > 5)).sum()
df.loc[(df["rating"] < 1) | (df["rating"] > 5), "rating"] = np.nan
df["rating"].fillna(df["rating"].median(), inplace=True)
df["rating"] = df["rating"].round(1)
log(f"  Rating: {int(bad_rating)} out-of-range values cleaned")

# ── 3m. Clean discount_rate ───────────────────────────
df["discount_rate"] = df["discount_rate"].astype(str).str.replace("%","",regex=False)
df["discount_rate"] = pd.to_numeric(df["discount_rate"], errors="coerce")
df.loc[df["discount_rate"] > 1, "discount_rate"] = \
    df.loc[df["discount_rate"] > 1, "discount_rate"] / 100
df.loc[df["discount_rate"] < 0, "discount_rate"] = np.nan
df["discount_rate"].fillna(df["discount_rate"].median(), inplace=True)
df["discount_rate"] = df["discount_rate"].round(4)
log("  Discount rate: normalised to 0–1 decimal range")

# ── 3n. Standardise region ────────────────────────────
REGION_MAP = {
    "north":"North","n":"North","Midwest":"North",
    "south":"South","s":"South",
    "east":"East","e":"East",
    "west":"West","w":"West",
    "central":"Central","c":"Central",
}
def clean_region(v):
    if pd.isna(v): return np.nan
    v = str(v).strip().lower()
    return REGION_MAP.get(v, v.title())

df["region"] = df["region"].apply(clean_region)
invalid_regions = (~df["region"].isin(
    ["North","South","East","West","Central"])).sum()
df.loc[~df["region"].isin(["North","South","East","West","Central"]),
       "region"] = np.nan
df["region"].fillna(df["region"].mode()[0], inplace=True)
log(f"  Region: {int(invalid_regions)} invalid/inconsistent values standardised")
AUDIT["invalid_regions"] = int(invalid_regions)

# ── 3o. Standardise category ──────────────────────────
CAT_MAP = {}
for raw_cat in ["Electronics","electronics","ELECTRONICS","Elec.","electronic"]:
    CAT_MAP[raw_cat.lower()] = "Electronics"
for raw_cat in ["Apparel","apparel","APPAREL","Clothes","clothing"]:
    CAT_MAP[raw_cat.lower()] = "Apparel"
for raw_cat in ["Home","home","HOME","Home & Garden","household"]:
    CAT_MAP[raw_cat.lower()] = "Home"
for raw_cat in ["Sports","sports","SPORTS","Sport","athletic"]:
    CAT_MAP[raw_cat.lower()] = "Sports"
for raw_cat in ["Beauty","beauty","BEAUTY","Cosmetics","cosmetic"]:
    CAT_MAP[raw_cat.lower()] = "Beauty"

df["category"] = df["category"].str.lower().map(CAT_MAP)
df["category"].fillna(df["category"].mode()[0], inplace=True)
log("  Category: standardised to 5 canonical values")

# ── 3p. Standardise status ────────────────────────────
STATUS_MAP = {
    "active":"Active","yes":"Active","1":"Active","true":"Active",
    "inactive":"Inactive","no":"Inactive","0":"Inactive","false":"Inactive",
    "pending":"Pending","wait":"Pending",
    "churned":"Churned","lost":"Churned","gone":"Churned",
}
df["status"] = df["status"].str.lower().map(STATUS_MAP)
df["status"].fillna(df["status"].mode()[0], inplace=True)
log("  Status: standardised to Active/Inactive/Pending/Churned")

# ── 3q. Derive extra columns ──────────────────────────
df["net_amount"]  = (df["order_amount"] * (1 - df["discount_rate"])).round(2)
df["order_year"]  = df["order_date"].dt.year.astype("Int64")
df["order_month"] = df["order_date"].dt.month.astype("Int64")
df["order_quarter"]= df["order_date"].dt.to_period("Q").astype(str)
log("  Derived: net_amount, order_year, order_month, order_quarter")

# ── 3r. Final dtype assignment ────────────────────────
df["order_date"] = df["order_date"].dt.strftime("%Y-%m-%d")
log("  Formatted order_date → YYYY-MM-DD string")

# ══════════════════════════════════════════════════════
# STEP 4 — Validate AFTER cleaning
# ══════════════════════════════════════════════════════
log("-"*50)
log("STEP 4 — Post-Cleaning Validation")
log("-"*50)

after_rows    = len(df)
after_missing = df.isnull().sum().sum()
after_dupes   = df.duplicated(subset=["customer_id","email"]).sum()

AUDIT["after"] = {
    "rows": after_rows,
    "missing": int(after_missing),
    "duplicates": int(after_dupes),
}

log(f"  Rows after cleaning     : {after_rows}  (removed {before_rows - after_rows})")
log(f"  Missing cells remaining : {after_missing}")
log(f"  Duplicates remaining    : {after_dupes}")
log(f"  Data completeness       : {(1 - after_missing/(after_rows*len(df.columns)))*100:.1f}%")

print("\n  Final column stats:")
print(df.describe(include="all").T[["count","mean","min","max","top","freq"]]
        .fillna("").to_string())

# ══════════════════════════════════════════════════════
# STEP 5 — Generate Summary Charts (saved to charts/)
# ══════════════════════════════════════════════════════
log("-"*50)
log("STEP 5 — Generating Charts")
log("-"*50)

PALETTE = [C["blue"], C["teal"], C["amber"], C["red"],
           C["green"], C["purple"], C["slate"]]

# ── Chart A: Before vs After data quality ─────────────
fig, axes = plt.subplots(1, 3, figsize=(14, 4.5))
fig.suptitle("Data Quality: Before vs After Cleaning",
             fontsize=13, fontweight="bold")

metrics = [
    ("Total Rows",   before_rows, after_rows),
    ("Missing Cells",before_missing, after_missing),
    ("Duplicates",   before_dupes, 0),
]
for ax, (label, bef, aft) in zip(axes, metrics):
    bars = ax.bar(["Before","After"], [bef, aft],
                  color=[C["red"], C["green"]], edgecolor="white",
                  width=0.5)
    for b, v in zip(bars, [bef, aft]):
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+max(bef,aft)*0.02,
                str(v), ha="center", fontsize=12, fontweight="bold")
    pct = ((bef-aft)/max(bef,1))*100
    ax.set_title(f"{label}\n↓ {pct:.0f}% improvement", fontsize=11, fontweight="bold")
    ax.set_ylabel("Count")

plt.tight_layout()
plt.savefig(f"{CHARTS_DIR}/A_before_after.png", dpi=140, bbox_inches="tight")
plt.close()
log("  Saved: charts/A_before_after.png")

# ── Chart B: Missing values per column ────────────────
raw2 = pd.read_csv(DATA_PATH, dtype=str).replace(
    ["","nan","NaN","N/A","TBD","unknown"], np.nan)
miss_raw   = raw2.isnull().mean()*100
miss_clean = df.isnull().mean()*100
miss_df = pd.DataFrame({"Before":miss_raw, "After":miss_clean}).fillna(0)

fig, ax = plt.subplots(figsize=(12, 5))
x = np.arange(len(miss_df))
w = 0.38
ax.bar(x-w/2, miss_df["Before"], w, color=C["red"],  edgecolor="white", label="Before")
ax.bar(x+w/2, miss_df["After"],  w, color=C["green"],edgecolor="white", label="After")
ax.set_xticks(x)
ax.set_xticklabels(miss_df.index, rotation=30, ha="right", fontsize=9)
ax.set_ylabel("Missing (%)")
ax.set_title("Missing Values Per Column: Before vs After", fontsize=12, fontweight="bold")
ax.legend(fontsize=10)
plt.tight_layout()
plt.savefig(f"{CHARTS_DIR}/B_missing_columns.png", dpi=140, bbox_inches="tight")
plt.close()
log("  Saved: charts/B_missing_columns.png")

# ── Chart C: Revenue by category ──────────────────────
cat_rev = df.groupby("category")["order_amount"].sum().sort_values(ascending=False)
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13, 5))
fig.suptitle("Revenue by Category (Cleaned Data)", fontsize=12, fontweight="bold")

bars = ax1.bar(cat_rev.index, cat_rev.values/1000,
               color=PALETTE[:len(cat_rev)], edgecolor="white", width=0.6)
for b, v in zip(bars, cat_rev.values):
    ax1.text(b.get_x()+b.get_width()/2, b.get_height()+2,
             f"${v/1000:.0f}K", ha="center", fontsize=10, fontweight="bold")
ax1.set_ylabel("Revenue ($K)")
ax1.set_title("Total Revenue", fontsize=11)

ax2.pie(cat_rev.values, labels=cat_rev.index,
        colors=PALETTE[:len(cat_rev)],
        autopct="%1.1f%%", startangle=140,
        wedgeprops=dict(edgecolor="white", linewidth=2))
ax2.set_title("Revenue Share", fontsize=11)
ax2.set_facecolor("white")

plt.tight_layout()
plt.savefig(f"{CHARTS_DIR}/C_revenue_category.png", dpi=140, bbox_inches="tight")
plt.close()
log("  Saved: charts/C_revenue_category.png")

# ── Chart D: Monthly revenue trend ────────────────────
df_dated = df.dropna(subset=["order_date"]).copy()
df_dated["order_date"] = pd.to_datetime(df_dated["order_date"], errors="coerce")
monthly = df_dated.groupby(df_dated["order_date"].dt.to_period("M"))["order_amount"].sum()
monthly.index = monthly.index.astype(str)

fig, ax = plt.subplots(figsize=(14, 5))
ax.fill_between(range(len(monthly)), monthly.values/1000, alpha=0.15, color=C["blue"])
ax.plot(range(len(monthly)), monthly.values/1000, "o-",
        color=C["blue"], lw=2.2, ms=5, markerfacecolor="white", markeredgewidth=2)
step = max(1, len(monthly)//12)
ax.set_xticks(range(0, len(monthly), step))
ax.set_xticklabels(monthly.index[::step], rotation=30, ha="right", fontsize=9)
ax.set_ylabel("Revenue ($K)")
ax.set_title("Monthly Revenue Trend (Cleaned Data)", fontsize=12, fontweight="bold")
ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x,_: f"${x:.0f}K"))
plt.tight_layout()
plt.savefig(f"{CHARTS_DIR}/D_monthly_trend.png", dpi=140, bbox_inches="tight")
plt.close()
log("  Saved: charts/D_monthly_trend.png")

# ── Chart E: Customer status & region distribution ─────
fig, axes = plt.subplots(1, 2, figsize=(13, 5))
fig.suptitle("Customer Segmentation (Cleaned Data)", fontsize=12, fontweight="bold")

status_cnt = df["status"].value_counts()
axes[0].pie(status_cnt.values, labels=status_cnt.index,
            colors=[C["green"], C["amber"], C["blue"], C["red"]],
            autopct="%1.1f%%", startangle=140,
            wedgeprops=dict(edgecolor="white", linewidth=2))
axes[0].set_title("Customer Status", fontsize=11)
axes[0].set_facecolor("white")

region_cnt = df["region"].value_counts()
bars2 = axes[1].bar(region_cnt.index, region_cnt.values,
                    color=PALETTE[:len(region_cnt)], edgecolor="white", width=0.6)
for b, v in zip(bars2, region_cnt.values):
    axes[1].text(b.get_x()+b.get_width()/2, b.get_height()+1,
                 str(v), ha="center", fontsize=10, fontweight="bold")
axes[1].set_ylabel("Customers")
axes[1].set_title("Customers by Region", fontsize=11)

plt.tight_layout()
plt.savefig(f"{CHARTS_DIR}/E_segmentation.png", dpi=140, bbox_inches="tight")
plt.close()
log("  Saved: charts/E_segmentation.png")

# ── Chart F: Issue type breakdown (bar) ────────────────
issues = {
    "Exact Dupes":       AUDIT.get("exact_dupes_removed", 0),
    "Near Dupes":        AUDIT.get("near_dupes_removed",  0),
    "Invalid Age":       AUDIT.get("invalid_age",         0),
    "Invalid Email":     AUDIT.get("invalid_emails",      0),
    "Invalid Date":      AUDIT.get("invalid_dates",       0),
    "Invalid Amount":    AUDIT.get("invalid_amounts",     0),
    "Invalid Region":    AUDIT.get("invalid_regions",     0),
}
fig, ax = plt.subplots(figsize=(11, 5))
bars3 = ax.barh(list(issues.keys()), list(issues.values()),
                color=[C["red"],C["amber"],C["purple"],C["teal"],
                       C["coral"] if "coral" in C else "#EA580C",
                       C["blue"],C["green"]],
                edgecolor="white", height=0.6)
for b, v in zip(bars3, issues.values()):
    ax.text(b.get_width()+0.3, b.get_y()+b.get_height()/2,
            str(v), va="center", fontsize=11, fontweight="bold")
ax.set_xlabel("Number of Records Fixed")
ax.set_title("Data Issues Found & Fixed by Type", fontsize=12, fontweight="bold")
plt.tight_layout()
plt.savefig(f"{CHARTS_DIR}/F_issues_breakdown.png", dpi=140, bbox_inches="tight")
plt.close()
log("  Saved: charts/F_issues_breakdown.png")

# ── Chart G: Rating distribution before/after ──────────
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12, 4.5))
fig.suptitle("Rating Distribution: Before vs After Cleaning",
             fontsize=12, fontweight="bold")

raw_rating = pd.to_numeric(raw["rating"], errors="coerce").dropna()
ax1.hist(raw_rating, bins=20, color=C["red"], edgecolor="white", alpha=0.85)
ax1.set_title("Before (raw — includes outliers)", fontsize=10)
ax1.set_xlabel("Rating Value"); ax1.set_ylabel("Count")

ax2.hist(df["rating"].dropna(), bins=10, color=C["green"], edgecolor="white", alpha=0.85)
ax2.set_title("After (valid range 1–5 only)", fontsize=10)
ax2.set_xlabel("Rating Value"); ax2.set_ylabel("Count")

plt.tight_layout()
plt.savefig(f"{CHARTS_DIR}/G_rating_distribution.png", dpi=140, bbox_inches="tight")
plt.close()
log("  Saved: charts/G_rating_distribution.png")

# ── Chart H: Top 10 customers by net spend ─────────────
df["full_name"] = df["first_name"] + " " + df["last_name"]
top10 = df.groupby("full_name")["net_amount"].sum().nlargest(10).sort_values()

fig, ax = plt.subplots(figsize=(11, 5))
bars4 = ax.barh(top10.index, top10.values,
                color=C["blue"], edgecolor="white", height=0.65)
for b, v in zip(bars4, top10.values):
    ax.text(b.get_width()+100, b.get_y()+b.get_height()/2,
            f"${v:,.0f}", va="center", fontsize=9.5, fontweight="bold")
ax.set_xlabel("Net Amount ($)")
ax.set_title("Top 10 Customers by Net Spend (Cleaned)", fontsize=12, fontweight="bold")
plt.tight_layout()
plt.savefig(f"{CHARTS_DIR}/H_top_customers.png", dpi=140, bbox_inches="tight")
plt.close()
log("  Saved: charts/H_top_customers.png")

# ══════════════════════════════════════════════════════
# STEP 6 — Save cleaned CSV + Excel report
# ══════════════════════════════════════════════════════
log("-"*50)
log("STEP 6 — Saving Outputs")
log("-"*50)

# Cleaned CSV
cleaned_path = f"{OUTPUTS_DIR}/cleaned_data.csv"
df.to_csv(cleaned_path, index=False)
log(f"  Saved: outputs/cleaned_data.csv  ({len(df)} rows)")

# ── Excel report (multi-sheet) ─────────────────────────
excel_path = f"{OUTPUTS_DIR}/data_cleaning_report.xlsx"

wb = openpyxl.Workbook()
wb.remove(wb.active)   # remove default sheet

HDR_FILL  = PatternFill("solid", fgColor="1E293B")
HDR_FONT  = Font(bold=True, color="FFFFFF", size=11)
GOOD_FILL = PatternFill("solid", fgColor="DCFCE7")
WARN_FILL = PatternFill("solid", fgColor="FEF3C7")
BAD_FILL  = PatternFill("solid", fgColor="FEE2E2")
GOOD_FONT = Font(color="166534", bold=True)
BAD_FONT  = Font(color="991B1B", bold=True)
WARN_FONT = Font(color="92400E", bold=True)
BORDER    = Border(
    left=Side(style="thin", color="E2E8F0"),
    right=Side(style="thin", color="E2E8F0"),
    bottom=Side(style="thin", color="E2E8F0"),
)
CENTRE    = Alignment(horizontal="center", vertical="center")
WRAP      = Alignment(wrap_text=True, vertical="top")

def auto_width(ws, min_w=8, max_w=40):
    for col in ws.columns:
        best = min_w
        for cell in col:
            try:
                best = max(best, len(str(cell.value or "")))
            except: pass
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(best + 2, max_w)

def write_hdr(ws, headers, row=1):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=j, value=h)
        c.fill = HDR_FILL; c.font = HDR_FONT
        c.alignment = CENTRE; c.border = BORDER

# ── Sheet 1: Executive Summary ─────────────────────────
ws1 = wb.create_sheet("📋 Summary")
ws1.sheet_view.showGridLines = False

ws1["A1"] = "DATA CLEANING & QUALITY REPORT"
ws1["A1"].font = Font(bold=True, size=16, color="1E293B")
ws1["A1"].alignment = Alignment(horizontal="left")
ws1.merge_cells("A1:F1")

ws1["A2"] = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
ws1["A2"].font = Font(italic=True, color="64748B", size=10)
ws1.merge_cells("A2:F2")

ws1.append([])

# KPI table
kpi_headers = ["Metric","Before Cleaning","After Cleaning","Improvement","Status"]
write_hdr(ws1, kpi_headers, row=4)
kpis = [
    ("Total Rows",       before_rows,    after_rows,    f"-{before_rows-after_rows} removed"),
    ("Missing Cells",    before_missing, after_missing, f"-{before_missing-after_missing}"),
    ("Exact Duplicates", before_dupes,   0,             f"-{before_dupes}"),
    ("Invalid Ages",     AUDIT.get("invalid_age",0),          0, "Fixed"),
    ("Invalid Emails",   AUDIT.get("invalid_emails",0),        0, "Fixed/Nulled"),
    ("Invalid Dates",    AUDIT.get("invalid_dates",0),         0, "Fixed/Nulled"),
    ("Invalid Amounts",  AUDIT.get("invalid_amounts",0),       0, "Fixed/Nulled"),
]
for i, (label, bef, aft, note) in enumerate(kpis, 5):
    is_good = aft < bef
    ws1.cell(i, 1, label)
    ws1.cell(i, 2, bef)
    ws1.cell(i, 3, aft)
    ws1.cell(i, 4, note)
    status_cell = ws1.cell(i, 5, "✅ Fixed" if is_good else "ℹ️ Reviewed")
    for j in range(1, 6):
        c = ws1.cell(i, j)
        c.fill = GOOD_FILL if is_good else WARN_FILL
        c.font = GOOD_FONT if is_good else WARN_FONT
        c.border = BORDER
        c.alignment = CENTRE

auto_width(ws1)
ws1.column_dimensions["A"].width = 25

# ── Sheet 2: Cleaned Data ──────────────────────────────
ws2 = wb.create_sheet("📊 Cleaned Data")
write_hdr(ws2, list(df.columns))
df_excel = df.copy()
# Convert pandas NA-compatible types to plain Python types for openpyxl
for col in df_excel.columns:
    df_excel[col] = df_excel[col].astype(object).where(df_excel[col].notna(), None)
for row in df_excel.itertuples(index=False):
    ws2.append(list(row))

# Alternate row shading
for i in range(2, len(df)+2):
    fill = PatternFill("solid", fgColor="F8FAFC" if i%2==0 else "FFFFFF")
    for j in range(1, len(df.columns)+1):
        ws2.cell(i, j).fill  = fill
        ws2.cell(i, j).border = BORDER
        ws2.cell(i, j).alignment = CENTRE

auto_width(ws2)
ws2.freeze_panes = "A2"

# ── Sheet 3: Category Analysis ─────────────────────────
ws3 = wb.create_sheet("📈 Category Analysis")
cat_analysis = df.groupby("category").agg(
    Records     = ("order_amount","count"),
    Total_Revenue=("order_amount","sum"),
    Avg_Order   = ("order_amount","mean"),
    Avg_Rating  = ("rating","mean"),
    Total_Net   = ("net_amount","sum"),
).round(2).reset_index()

write_hdr(ws3, list(cat_analysis.columns))
for row in cat_analysis.itertuples(index=False):
    ws3.append(list(row))
for i in range(2, len(cat_analysis)+2):
    for j in range(1, len(cat_analysis.columns)+1):
        ws3.cell(i,j).fill   = PatternFill("solid", fgColor="F8FAFC" if i%2==0 else "FFFFFF")
        ws3.cell(i,j).border = BORDER
        ws3.cell(i,j).alignment = CENTRE
auto_width(ws3)

# ── Sheet 4: Regional Analysis ─────────────────────────
ws4 = wb.create_sheet("🗺️ Regional Analysis")
reg_analysis = df.groupby("region").agg(
    Records      = ("order_amount","count"),
    Total_Revenue = ("order_amount","sum"),
    Avg_Order    = ("order_amount","mean"),
    Avg_Rating   = ("rating","mean"),
).round(2).reset_index()

write_hdr(ws4, list(reg_analysis.columns))
for row in reg_analysis.itertuples(index=False):
    ws4.append(list(row))
for i in range(2, len(reg_analysis)+2):
    for j in range(1, len(reg_analysis.columns)+1):
        ws4.cell(i,j).fill   = PatternFill("solid", fgColor="F8FAFC" if i%2==0 else "FFFFFF")
        ws4.cell(i,j).border = BORDER
        ws4.cell(i,j).alignment = CENTRE
auto_width(ws4)

# ── Sheet 5: Issue Log ─────────────────────────────────
ws5 = wb.create_sheet("🔍 Issue Log")
write_hdr(ws5, ["Timestamp","Level","Message"])
for entry in LOG:
    parts = entry.split("] ")
    ts    = parts[0].lstrip("[")
    lvl   = parts[1].lstrip("[") if len(parts) > 1 else ""
    msg   = "] ".join(parts[2:]) if len(parts) > 2 else ""
    row_cells = [ws5.cell(ws5.max_row+1, j, v)
                 for j, v in enumerate([ts, lvl, msg], 1)]
    fill = (GOOD_FILL if "INFO" in lvl else
            WARN_FILL if "WARN" in lvl else BAD_FILL)
    for c in row_cells:
        c.fill = fill; c.border = BORDER
        c.alignment = WRAP

ws5.column_dimensions["A"].width = 12
ws5.column_dimensions["B"].width = 8
ws5.column_dimensions["C"].width = 70

wb.save(excel_path)
log(f"  Saved: outputs/data_cleaning_report.xlsx  (5 sheets)")

# ══════════════════════════════════════════════════════
# STEP 7 — Generate HTML Report
# ══════════════════════════════════════════════════════
log("-"*50)
log("STEP 7 — Generating HTML Report")
log("-"*50)

import base64

def img_b64(path):
    with open(path,"rb") as f:
        return base64.b64encode(f.read()).decode()

cat_rows = ""
for _, row in cat_analysis.iterrows():
    share = row["Total_Revenue"] / cat_analysis["Total_Revenue"].sum() * 100
    cat_rows += f"""<tr>
        <td><strong>{row['category']}</strong></td>
        <td>{int(row['Records'])}</td>
        <td>${row['Total_Revenue']:,.0f}</td>
        <td>${row['Avg_Order']:,.0f}</td>
        <td>{row['Avg_Rating']:.2f} / 5.0</td>
        <td>${row['Total_Net']:,.0f}</td>
        <td>{share:.1f}%</td>
    </tr>"""

reg_rows = ""
for _, row in reg_analysis.iterrows():
    reg_rows += f"""<tr>
        <td><strong>{row['region']}</strong></td>
        <td>{int(row['Records'])}</td>
        <td>${row['Total_Revenue']:,.0f}</td>
        <td>${row['Avg_Order']:,.0f}</td>
        <td>{row['Avg_Rating']:.2f} / 5.0</td>
    </tr>"""

log_html = "".join(
    f'<div class="log-entry log-{e.split("[")[2].split("]")[0].lower()}">{e}</div>'
    for e in LOG
)

html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>Data Cleaning Report</title>
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;
      background:#F0F2F5;color:#1e293b}}
.header{{background:linear-gradient(135deg,#1E293B,#334155);color:white;
         padding:2rem 3rem;border-bottom:4px solid #2563EB}}
.header h1{{font-size:22px;font-weight:700;margin-bottom:4px}}
.header p{{font-size:13px;color:#94a3b8}}
.container{{max-width:1300px;margin:0 auto;padding:2rem}}
.kpi-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));
           gap:14px;margin-bottom:2rem}}
.kpi{{background:white;border-radius:12px;border:1px solid #e2e8f0;
      padding:1.1rem 1.3rem;border-left:4px solid var(--c,#2563EB)}}
.kpi-label{{font-size:11px;color:#64748b;font-weight:600;
            text-transform:uppercase;letter-spacing:.06em;margin-bottom:6px}}
.kpi-value{{font-size:26px;font-weight:700}}
.kpi-sub{{font-size:12px;color:#64748b;margin-top:4px}}
.section{{margin-bottom:2.5rem}}
.section h2{{font-size:16px;font-weight:700;margin-bottom:1rem;
             padding-bottom:8px;border-bottom:2px solid #e2e8f0}}
.chart-grid{{display:grid;grid-template-columns:1fr 1fr;gap:16px;margin-bottom:1.5rem}}
.chart-card{{background:white;border-radius:12px;border:1px solid #e2e8f0;
             padding:1.2rem;overflow:hidden}}
.chart-card.full{{grid-column:1/-1}}
.chart-card h3{{font-size:13px;font-weight:600;color:#374151;margin-bottom:12px}}
.chart-card img{{width:100%;border-radius:6px}}
table{{width:100%;border-collapse:collapse;font-size:13px}}
th{{background:#1e293b;color:white;padding:10px 12px;text-align:left;
    font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.05em}}
td{{padding:9px 12px;border-bottom:1px solid #f1f5f9}}
tr:nth-child(even) td{{background:#f8fafc}}
tr:hover td{{background:#EBF3FC}}
.log-entry{{font-family:'Courier New',monospace;font-size:11px;
            padding:4px 10px;border-radius:4px;margin-bottom:3px}}
.log-info{{background:#f0f9ff;color:#0369a1}}
.log-error{{background:#fee2e2;color:#991b1b}}
.log-warn{{background:#fef3c7;color:#92400e}}
.badge{{display:inline-block;padding:3px 9px;border-radius:10px;
        font-size:11px;font-weight:700}}
.badge-green{{background:#dcfce7;color:#166534}}
.badge-amber{{background:#fef3c7;color:#92400e}}
.badge-red{{background:#fee2e2;color:#991b1b}}
footer{{text-align:center;padding:2rem;font-size:12px;color:#94a3b8;
        border-top:1px solid #e2e8f0;margin-top:2rem}}
</style>
</head>
<body>
<header class="header">
  <h1>🧹 Data Cleaning & Reporting Automation Report</h1>
  <p>Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} &nbsp;·&nbsp;
     Input: dirty_data.csv ({before_rows} rows) &nbsp;·&nbsp;
     Output: cleaned_data.csv ({after_rows} rows)</p>
</header>

<div class="container">

  <!-- KPIs -->
  <div class="kpi-grid" style="margin-top:1.5rem">
    <div class="kpi" style="--c:#DC2626"><div class="kpi-label">Rows Before</div>
      <div class="kpi-value">{before_rows}</div><div class="kpi-sub">Raw input rows</div></div>
    <div class="kpi" style="--c:#16A34A"><div class="kpi-label">Rows After</div>
      <div class="kpi-value">{after_rows}</div>
      <div class="kpi-sub">-{before_rows-after_rows} removed</div></div>
    <div class="kpi" style="--c:#D97706"><div class="kpi-label">Issues Fixed</div>
      <div class="kpi-value">{before_missing}</div><div class="kpi-sub">Missing cells resolved</div></div>
    <div class="kpi" style="--c:#2563EB"><div class="kpi-label">Duplicates</div>
      <div class="kpi-value">{before_dupes}</div><div class="kpi-sub">Exact dupes removed</div></div>
    <div class="kpi" style="--c:#7C3AED"><div class="kpi-label">Completeness</div>
      <div class="kpi-value">{(1-after_missing/(after_rows*len(df.columns)))*100:.1f}%</div>
      <div class="kpi-sub">After cleaning</div></div>
    <div class="kpi" style="--c:#0D9488"><div class="kpi-label">Total Net Revenue</div>
      <div class="kpi-value">${df["net_amount"].sum()/1000:.0f}K</div>
      <div class="kpi-sub">Cleaned dataset</div></div>
  </div>

  <!-- Charts -->
  <div class="section">
    <h2>📊 Visual Quality Summary</h2>
    <div class="chart-grid">
      <div class="chart-card full">
        <h3>Before vs After: Key Metrics</h3>
        <img src="data:image/png;base64,{img_b64(f'{CHARTS_DIR}/A_before_after.png')}" alt="before after"/>
      </div>
      <div class="chart-card full">
        <h3>Missing Values Per Column</h3>
        <img src="data:image/png;base64,{img_b64(f'{CHARTS_DIR}/B_missing_columns.png')}" alt="missing"/>
      </div>
      <div class="chart-card">
        <h3>Issues Found & Fixed by Type</h3>
        <img src="data:image/png;base64,{img_b64(f'{CHARTS_DIR}/F_issues_breakdown.png')}" alt="issues"/>
      </div>
      <div class="chart-card">
        <h3>Rating Distribution Before vs After</h3>
        <img src="data:image/png;base64,{img_b64(f'{CHARTS_DIR}/G_rating_distribution.png')}" alt="rating"/>
      </div>
    </div>
  </div>

  <div class="section">
    <h2>💰 Business Insights (Cleaned Data)</h2>
    <div class="chart-grid">
      <div class="chart-card full">
        <h3>Monthly Revenue Trend</h3>
        <img src="data:image/png;base64,{img_b64(f'{CHARTS_DIR}/D_monthly_trend.png')}" alt="trend"/>
      </div>
      <div class="chart-card">
        <h3>Revenue by Category</h3>
        <img src="data:image/png;base64,{img_b64(f'{CHARTS_DIR}/C_revenue_category.png')}" alt="category"/>
      </div>
      <div class="chart-card">
        <h3>Customer Segmentation</h3>
        <img src="data:image/png;base64,{img_b64(f'{CHARTS_DIR}/E_segmentation.png')}" alt="segmentation"/>
      </div>
      <div class="chart-card full">
        <h3>Top 10 Customers by Net Spend</h3>
        <img src="data:image/png;base64,{img_b64(f'{CHARTS_DIR}/H_top_customers.png')}" alt="top customers"/>
      </div>
    </div>
  </div>

  <!-- Category Table -->
  <div class="section">
    <h2>📦 Category Analysis</h2>
    <table>
      <thead><tr>
        <th>Category</th><th>Records</th><th>Total Revenue</th>
        <th>Avg Order</th><th>Avg Rating</th><th>Net Revenue</th><th>Share</th>
      </tr></thead>
      <tbody>{cat_rows}</tbody>
    </table>
  </div>

  <!-- Regional Table -->
  <div class="section">
    <h2>🗺️ Regional Analysis</h2>
    <table>
      <thead><tr>
        <th>Region</th><th>Records</th><th>Total Revenue</th>
        <th>Avg Order</th><th>Avg Rating</th>
      </tr></thead>
      <tbody>{reg_rows}</tbody>
    </table>
  </div>

  <!-- Audit Log -->
  <div class="section">
    <h2>🔍 Audit Trail</h2>
    <div style="background:white;border-radius:12px;border:1px solid #e2e8f0;
                padding:1.2rem;max-height:400px;overflow-y:auto;">
      {log_html}
    </div>
  </div>

</div>
<footer>Auto-generated by data_cleaning_pipeline.py &nbsp;·&nbsp;
Python · pandas · matplotlib · openpyxl</footer>
</body>
</html>"""

html_path = f"{OUTPUTS_DIR}/cleaning_report.html"
with open(html_path, "w", encoding="utf-8") as f:
    f.write(html)
log(f"  Saved: outputs/cleaning_report.html  (self-contained, no server needed)")

# ══════════════════════════════════════════════════════
# FINAL SUMMARY
# ══════════════════════════════════════════════════════
print("\n" + "="*60)
print("  PIPELINE COMPLETE — SUMMARY")
print("="*60)
print(f"  Input rows         : {before_rows}")
print(f"  Output rows        : {after_rows}")
print(f"  Rows removed       : {before_rows - after_rows}")
print(f"  Missing fixed      : {before_missing - after_missing}")
print(f"  Duplicates removed : {AUDIT.get('exact_dupes_removed',0) + AUDIT.get('near_dupes_removed',0)}")
print(f"  Data completeness  : {(1-after_missing/(after_rows*len(df.columns)))*100:.1f}%")
print(f"\n  Outputs:")
print(f"    outputs/cleaned_data.csv")
print(f"    outputs/data_cleaning_report.xlsx  (5 sheets)")
print(f"    outputs/cleaning_report.html       (open in browser)")
print(f"    charts/  (8 PNG charts)")
print()
