"""
generate_dirty_data.py
Creates a realistic messy sales/customer dataset with:
- Missing values (random + systematic)
- Duplicates (exact + near-duplicates)
- Inconsistent formats (dates, phone, email, categories)
- Outliers / impossible values
- Mixed data types in columns
- Whitespace / casing issues
- Invalid values (negative prices, future birth dates, etc.)
"""
import pandas as pd
import numpy as np
import random, string, os
from datetime import datetime, timedelta

np.random.seed(42)
random.seed(42)

N = 500   # base rows

# ── Helper functions ────────────────────────────────────
def rand_date(start="2020-01-01", end="2024-12-31"):
    s = datetime.strptime(start, "%Y-%m-%d")
    e = datetime.strptime(end,   "%Y-%m-%d")
    return s + timedelta(days=random.randint(0, (e-s).days))

def messy_date(dt):
    """Return date in one of several formats randomly"""
    fmts = ["%Y-%m-%d", "%d/%m/%Y", "%m-%d-%Y", "%d-%b-%Y", "%Y/%m/%d"]
    return dt.strftime(random.choice(fmts))

def messy_phone():
    n = ''.join([str(random.randint(0,9)) for _ in range(10)])
    fmts = [f"{n[:3]}-{n[3:6]}-{n[6:]}", f"({n[:3]}) {n[3:6]}-{n[6:]}",
            f"+1{n}", f"{n}", f"{n[:3]}.{n[3:6]}.{n[6:]}"]
    return random.choice(fmts)

REGIONS   = ["North","South","East","West","Central"]
REGIONS_M = ["North","NORTH","north","N","South","SOUTH","south","S",
             "East","EAST","east","E","West","WEST","west","W",
             "Central","CENTRAL","central","C","Midwest","NaN"]
CATEGORIES= ["Electronics","Apparel","Home","Sports","Beauty"]
CATS_M    = ["Electronics","electronics","ELECTRONICS","Elec.","electronic",
             "Apparel","apparel","APPAREL","Clothes","clothing",
             "Home","home","HOME","Home & Garden","household",
             "Sports","sports","SPORTS","Sport","athletic",
             "Beauty","beauty","BEAUTY","Cosmetics","cosmetic"]
STATUSES  = ["Active","Inactive","Pending","Churned"]
STATUS_M  = ["Active","active","ACTIVE","Yes","1","TRUE",
             "Inactive","inactive","INACTIVE","No","0","FALSE",
             "Pending","pending","PENDING","Wait","N/A",
             "Churned","churned","CHURNED","Lost","gone"]

first_names = ["James","Mary","John","Patricia","Robert","Jennifer","Michael","Linda",
               "William","Barbara","David","Susan","Richard","Jessica","Joseph","Sarah"]
last_names  = ["Smith","Johnson","Williams","Brown","Jones","Garcia","Miller","Davis",
               "Wilson","Anderson","Taylor","Thomas","Moore","Jackson","White","Harris"]

rows = []
for i in range(N):
    fn   = random.choice(first_names)
    ln   = random.choice(last_names)
    # Introduce casing noise
    fn_m = random.choice([fn, fn.lower(), fn.upper(), fn.title(), f"  {fn}  "])
    ln_m = random.choice([ln, ln.lower(), ln.upper(), f" {ln}"])
    
    age  = random.randint(18, 75)
    # Sometimes age is missing, negative, or > 120
    age_m = random.choices(
        [age, -age, random.randint(120,200), "", np.nan, "N/A", "unknown"],
        weights=[80, 3, 2, 5, 6, 2, 2])[0]

    email_base = f"{fn.lower()}.{ln.lower()}@"
    domain = random.choice(["gmail.com","yahoo.com","outlook.com","hotmail.com","company.org"])
    email  = email_base + domain
    # Corrupt some emails
    email_m = random.choices(
        [email, email.replace("@",""), f"{fn.lower()}@", "noemail", "", np.nan, email.upper()],
        weights=[75, 4, 3, 3, 7, 5, 3])[0]

    phone_m = random.choices([messy_phone(), "", np.nan, "N/A", "0000000000", "1234567890"],
                              weights=[78, 8, 6, 4, 2, 2])[0]

    order_date = rand_date("2020-01-01","2024-06-30")
    date_m = random.choices(
        [messy_date(order_date), "", np.nan, "TBD", "01/01/0001", "32/13/2023"],
        weights=[82, 6, 5, 3, 2, 2])[0]

    amount = round(random.uniform(10, 2000), 2)
    # Outliers: negative, zero, huge
    amount_m = random.choices(
        [amount, -amount, 0, random.uniform(50000,200000), "", np.nan],
        weights=[80, 4, 3, 3, 5, 5])[0]

    qty   = random.randint(1, 50)
    qty_m = random.choices([qty, -qty, 0, 999, "", np.nan],
                            weights=[82, 3, 3, 2, 5, 5])[0]

    region_m   = random.choice(REGIONS_M)
    category_m = random.choice(CATS_M)
    status_m   = random.choice(STATUS_M)

    # Rating: 1-5, sometimes float, sometimes out of range, sometimes text
    rating = round(random.uniform(1,5), 1)
    rating_m = random.choices(
        [rating, random.uniform(6,10), -1, "N/A", "", np.nan, "Good", str(rating)],
        weights=[75, 4, 3, 4, 5, 6, 1, 2])[0]

    discount = round(random.uniform(0, 0.5), 2)
    discount_m = random.choices(
        [discount, random.uniform(1,5), -0.1, "10%", "", np.nan],
        weights=[78, 4, 3, 5, 5, 5])[0]

    rows.append({
        "customer_id":    f"CUST-{i+1001:04d}",
        "first_name":     fn_m,
        "last_name":      ln_m,
        "age":            age_m,
        "email":          email_m,
        "phone":          phone_m,
        "region":         region_m,
        "category":       category_m,
        "order_date":     date_m,
        "order_amount":   amount_m,
        "quantity":       qty_m,
        "rating":         rating_m,
        "discount_rate":  discount_m,
        "status":         status_m,
    })

df = pd.DataFrame(rows)

# ── Inject exact duplicates (20 rows duplicated) ────────
dupes = df.sample(20, random_state=7)
df = pd.concat([df, dupes], ignore_index=True)

# ── Inject near-duplicates (same person, slightly different) ──
near = df.sample(15, random_state=13).copy()
near["email"] = near["email"].apply(lambda x: str(x).upper() if isinstance(x,str) else x)
near["phone"] = near["phone"].apply(lambda x: messy_phone() if isinstance(x,str) and len(str(x))>5 else x)
df = pd.concat([df, near], ignore_index=True)

# ── Shuffle ─────────────────────────────────────────────
df = df.sample(frac=1, random_state=99).reset_index(drop=True)

os.makedirs("data", exist_ok=True)
df.to_csv("data/dirty_data.csv", index=False)
print(f"Saved {len(df)} rows (with {len(df)-N} injected duplicates/near-dupes)")
print(f"\nSample issues visible:")
print(df[["first_name","age","email","order_amount","region","rating"]].head(10).to_string())
