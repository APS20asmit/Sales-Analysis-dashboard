"""Generate the SYNTHETIC supermarket dataset: a flawed raw file and a cleaned file.

Everything here is fictional. Raw data deliberately contains realistic quality problems
(duplicates, blanks, inconsistent text, text-typed numbers, wrong calculations) so the
cleaning steps have something real to fix.
"""
import json
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
BUILD = ROOT / "build"  # intermediate files written by the scripts
RNG = np.random.default_rng(2024)
N_ROWS = 1040

# (product name, category, sub-category, base price in INR, gross margin range, qty range)
CATALOG = [
    ("Banana (1 kg)", "Fruits & Vegetables", "Fresh Fruits", 55, (0.16, 0.24), (1, 6)),
    ("Apple Shimla (1 kg)", "Fruits & Vegetables", "Fresh Fruits", 170, (0.18, 0.28), (1, 4)),
    ("Orange Nagpur (1 kg)", "Fruits & Vegetables", "Fresh Fruits", 90, (0.17, 0.26), (1, 5)),
    ("Tomato (1 kg)", "Fruits & Vegetables", "Fresh Vegetables", 40, (0.03, 0.08), (1, 6)),
    ("Onion (1 kg)", "Fruits & Vegetables", "Fresh Vegetables", 38, (0.02, 0.06), (1, 8)),
    ("Spinach (250 g)", "Fruits & Vegetables", "Leafy Greens", 22, (0.20, 0.30), (1, 6)),
    ("Full Cream Milk (1 L)", "Dairy & Eggs", "Milk & Curd", 68, (0.08, 0.14), (1, 10)),
    ("Curd (400 g)", "Dairy & Eggs", "Milk & Curd", 45, (0.12, 0.20), (1, 6)),
    ("Paneer (200 g)", "Dairy & Eggs", "Cheese & Paneer", 95, (0.15, 0.24), (1, 5)),
    ("Cheese Slices (200 g)", "Dairy & Eggs", "Cheese & Paneer", 140, (0.18, 0.28), (1, 4)),
    ("Salted Butter (500 g)", "Dairy & Eggs", "Butter & Ghee", 275, (0.10, 0.16), (1, 3)),
    ("Eggs (12 pcs)", "Dairy & Eggs", "Eggs", 84, (0.05, 0.10), (1, 5)),
    ("Basmati Rice (5 kg)", "Staples & Grains", "Rice & Flour", 620, (0.06, 0.11), (1, 3)),
    ("Whole Wheat Atta (10 kg)", "Staples & Grains", "Rice & Flour", 480, (0.04, 0.08), (1, 2)),
    ("Toor Dal (1 kg)", "Staples & Grains", "Pulses", 165, (0.07, 0.12), (1, 4)),
    ("Sugar (1 kg)", "Staples & Grains", "Sugar & Salt", 48, (0.02, 0.05), (1, 6)),
    ("Iodised Salt (1 kg)", "Staples & Grains", "Sugar & Salt", 24, (0.03, 0.06), (1, 6)),
    ("Sunflower Oil (1 L)", "Staples & Grains", "Cooking Oil", 135, (0.04, 0.08), (1, 5)),
    ("Cola (2 L)", "Beverages", "Soft Drinks", 95, (0.26, 0.34), (1, 6)),
    ("Energy Drink (250 ml)", "Beverages", "Soft Drinks", 125, (0.30, 0.38), (1, 4)),
    ("Orange Juice (1 L)", "Beverages", "Juices", 120, (0.24, 0.32), (1, 5)),
    ("Packaged Water (12 x 1 L)", "Beverages", "Water", 168, (0.20, 0.28), (1, 3)),
    ("Green Tea (25 bags)", "Beverages", "Tea & Coffee", 160, (0.28, 0.38), (1, 4)),
    ("Instant Coffee (100 g)", "Beverages", "Tea & Coffee", 310, (0.30, 0.40), (1, 3)),
    ("Potato Chips (150 g)", "Snacks & Confectionery", "Chips & Namkeen", 50, (0.30, 0.40), (1, 8)),
    ("Namkeen Mixture (400 g)", "Snacks & Confectionery", "Chips & Namkeen", 110, (0.30, 0.40), (1, 5)),
    ("Cream Biscuits (300 g)", "Snacks & Confectionery", "Biscuits", 55, (0.28, 0.36), (1, 8)),
    ("Dark Chocolate (100 g)", "Snacks & Confectionery", "Chocolates", 180, (0.34, 0.44), (1, 5)),
    ("Instant Noodles (5 pack)", "Snacks & Confectionery", "Instant Food", 70, (0.20, 0.28), (1, 8)),
    ("Roasted Almonds (200 g)", "Snacks & Confectionery", "Dry Fruits", 220, (0.26, 0.34), (1, 4)),
    ("Sandwich Bread (400 g)", "Bakery & Breakfast", "Bread & Bakery", 45, (0.10, 0.18), (1, 6)),
    ("Multigrain Bread (400 g)", "Bakery & Breakfast", "Bread & Bakery", 60, (0.18, 0.26), (1, 5)),
    ("Corn Flakes (475 g)", "Bakery & Breakfast", "Cereals", 205, (0.24, 0.32), (1, 4)),
    ("Rolled Oats (1 kg)", "Bakery & Breakfast", "Cereals", 190, (0.22, 0.30), (1, 4)),
    ("Peanut Butter (340 g)", "Bakery & Breakfast", "Spreads", 235, (0.28, 0.36), (1, 3)),
    ("Strawberry Jam (500 g)", "Bakery & Breakfast", "Spreads", 165, (0.26, 0.34), (1, 3)),
    ("Detergent Powder (2 kg)", "Household Care", "Laundry", 260, (0.18, 0.26), (1, 4)),
    ("Dishwash Liquid (750 ml)", "Household Care", "Kitchen Cleaning", 155, (0.22, 0.30), (1, 4)),
    ("Kitchen Tissue Roll", "Household Care", "Kitchen Cleaning", 130, (0.24, 0.32), (1, 4)),
    ("Floor Cleaner (1 L)", "Household Care", "Home Cleaning", 190, (0.24, 0.32), (1, 3)),
    ("Toilet Cleaner (500 ml)", "Household Care", "Home Cleaning", 105, (0.22, 0.30), (1, 4)),
    ("Garbage Bags (30 pcs)", "Household Care", "Disposables", 140, (0.26, 0.34), (1, 3)),
    ("Shampoo (340 ml)", "Personal Care", "Hair Care", 310, (0.30, 0.40), (1, 3)),
    ("Deodorant (150 ml)", "Personal Care", "Fragrance", 180, (0.32, 0.42), (1, 3)),
    ("Toothpaste (200 g)", "Personal Care", "Oral Care", 118, (0.26, 0.34), (1, 5)),
    ("Body Wash (250 ml)", "Personal Care", "Skin Care", 245, (0.30, 0.40), (1, 3)),
    ("Face Wash (100 ml)", "Personal Care", "Skin Care", 190, (0.32, 0.42), (1, 3)),
    ("Hand Wash (500 ml)", "Personal Care", "Hand & Body", 120, (0.24, 0.32), (1, 4)),
]
CAT_WEIGHT = {"Fruits & Vegetables": 0.17, "Dairy & Eggs": 0.15, "Staples & Grains": 0.13,
              "Beverages": 0.12, "Snacks & Confectionery": 0.14, "Bakery & Breakfast": 0.08,
              "Household Care": 0.11, "Personal Care": 0.10}
REGIONS = {
    "North": ["Uttar Pradesh", "Delhi", "Punjab", "Haryana"],
    "South": ["Karnataka", "Tamil Nadu", "Telangana", "Kerala"],
    "East": ["West Bengal", "Odisha", "Bihar"],
    "West": ["Maharashtra", "Gujarat", "Rajasthan"],
    "Central": ["Madhya Pradesh", "Chhattisgarh"],
}
REGION_WEIGHT = {"West": 0.27, "South": 0.26, "North": 0.25, "East": 0.12, "Central": 0.10}
PAYMENTS = {"UPI": 0.38, "Cash": 0.20, "Debit Card": 0.17, "Credit Card": 0.15, "Net Banking": 0.10}
MONTH_FACTOR = [0.92, 0.88, 0.95, 0.97, 1.00, 0.93, 0.95, 1.00, 1.03, 1.18, 1.25, 1.12]
FIRST = {"Male": ["Aarav", "Vivaan", "Aditya", "Arjun", "Rohan", "Kabir", "Harsh", "Nikhil", "Rahul",
                  "Karan", "Siddharth", "Manish", "Ankit", "Varun", "Imran", "Gaurav"],
         "Female": ["Ananya", "Diya", "Isha", "Meera", "Priya", "Sneha", "Tanvi", "Zoya", "Kavya",
                    "Neha", "Pooja", "Riya", "Shruti", "Aditi", "Fatima", "Nandini"]}
LAST = ["Sharma", "Verma", "Gupta", "Singh", "Patel", "Nair", "Reddy", "Iyer", "Das", "Khan",
        "Mehta", "Joshi", "Mishra", "Yadav", "Banerjee", "Kulkarni", "Chauhan", "Pillai"]


def pick(options: dict, size: int) -> np.ndarray:
    keys = list(options)
    weights = np.array(list(options.values()), dtype=float)
    return RNG.choice(keys, size=size, p=weights / weights.sum())


def build_customers(n: int = 320) -> pd.DataFrame:
    regions = pick(REGION_WEIGHT, n)
    rows = []
    for i in range(n):
        gender = "Female" if RNG.random() < 0.52 else "Male"
        rows.append({"Customer ID": f"C{1001 + i}", "Gender": gender,
                     "Customer Name": f"{RNG.choice(FIRST[gender])} {chr(65 + (i * 7) % 26)}. {RNG.choice(LAST)}",
                     "Region": regions[i], "State": RNG.choice(REGIONS[regions[i]]),
                     "weight": RNG.lognormal(0, 0.9)})
    customers = pd.DataFrame(rows)
    return customers


def build_clean() -> pd.DataFrame:
    customers = build_customers()
    days = pd.date_range("2023-01-01", "2024-12-31")
    day_w = np.array([MONTH_FACTOR[d.month - 1] * (1.25 if d.dayofweek >= 5 else 1.0)
                      * (1.14 if d.year == 2024 else 1.0) for d in days])
    dates = np.sort(RNG.choice(days, size=N_ROWS, p=day_w / day_w.sum()))
    names = [c[0] for c in CATALOG]
    prod_w = np.array([CAT_WEIGHT[c[1]] * RNG.uniform(0.5, 1.5) for c in CATALOG])
    products = RNG.choice(len(CATALOG), size=N_ROWS, p=prod_w / prod_w.sum())
    cust_idx = RNG.choice(len(customers), size=N_ROWS, p=customers["weight"] / customers["weight"].sum())
    pay = pick(PAYMENTS, N_ROWS)
    rows = []
    for i in range(N_ROWS):
        name, cat, sub, price, (m_lo, m_hi), (q_lo, q_hi) = CATALOG[products[i]]
        date = pd.Timestamp(dates[i])
        unit = round(price * (1.04 if date.year == 2024 else 1.0) * RNG.uniform(0.97, 1.03))
        qty = int(RNG.integers(q_lo, q_hi + 1))
        margin = RNG.uniform(m_lo, m_hi)
        sales = round(qty * unit, 2)
        cost = round(sales * (1 - margin), 2)
        c = customers.iloc[cust_idx[i]]
        rows.append({
            "Order ID": f"ORD-{100001 + i}", "Order Date": date, "Customer ID": c["Customer ID"],
            "Customer Name": c["Customer Name"], "Gender": c["Gender"],
            "Product ID": f"P{101 + products[i]}", "Product Name": name, "Category": cat,
            "Sub-Category": sub, "Quantity": qty, "Unit Price": float(unit), "Sales": sales,
            "Cost": cost, "Profit": round(sales - cost, 2), "Region": c["Region"],
            "State": c["State"], "Payment Mode": pay[i]})
    return pd.DataFrame(rows)


def make_raw(clean: pd.DataFrame) -> tuple:
    """Inject realistic defects. Returns (raw frame, log of what was injected)."""
    raw = clean.copy().astype(object)
    log = {}
    n = len(raw)
    order = list(RNG.permutation(n))

    def take(k: int) -> list:
        return [order.pop() for _ in range(k)]

    def blank(col: str, k: int, key: str) -> None:
        idx = take(k)
        raw.loc[idx, col] = None
        log[key] = k

    blank("Customer Name", 12, "blank_customer_name")
    blank("Gender", 15, "blank_gender")
    blank("State", 10, "blank_state")
    blank("Payment Mode", 14, "blank_payment_mode")
    blank("Unit Price", 6, "blank_unit_price")
    blank("Sales", 8, "blank_sales")
    blank("Cost", 4, "blank_cost")
    blank("Profit", 7, "blank_profit")

    idx = take(40)
    for j, i in enumerate(idx):
        value = raw.at[i, "Region"]
        raw.at[i, "Region"] = [value.lower(), value.upper(), f" {value} ", f"{value} "][j % 4]
    idx = take(22)
    raw.loc[idx, "Category"] = [raw.at[i, "Category"].lower() if j % 2 else " " + raw.at[i, "Category"]
                                for j, i in enumerate(idx)]
    idx = take(45)
    swaps = {"UPI": ["upi", "UPI "], "Cash": ["CASH", "cash"], "Debit Card": ["debit card", "Debit card"],
             "Credit Card": ["Credit card", "CC"], "Net Banking": ["net banking", "Netbanking"]}
    for i in idx:
        if raw.at[i, "Payment Mode"] is not None:
            raw.at[i, "Payment Mode"] = RNG.choice(swaps[raw.at[i, "Payment Mode"]])
    idx = take(30)
    raw.loc[idx, "Gender"] = [{"Male": RNG.choice(["M", "male"]), "Female": RNG.choice(["F", "FEMALE"])}
                              .get(raw.at[i, "Gender"], raw.at[i, "Gender"]) for i in idx]
    log["inconsistent_text_rows"] = 40 + 22 + 45 + 30

    idx = take(20)
    raw.loc[idx, "Quantity"] = [str(raw.at[i, "Quantity"]) for i in idx]
    idx = take(25)
    raw.loc[idx, "Order Date"] = [raw.at[i, "Order Date"].strftime("%Y-%m-%d") if j % 2
                                  else raw.at[i, "Order Date"].strftime("%d-%b-%Y")
                                  for j, i in enumerate(idx)]
    log["text_quantity"], log["text_date"] = 20, 25

    idx = take(12)  # Sales typo: digit dropped or doubled
    for j, i in enumerate(idx):
        raw.at[i, "Sales"] = round(raw.at[i, "Sales"] * (10 if j % 2 else 0.1), 2)
    idx = take(18)  # Profit does not equal Sales - Cost
    for i in idx:
        raw.at[i, "Profit"] = round(raw.at[i, "Profit"] * RNG.choice([1.5, 0.6, -1.0]), 2)
    log["wrong_sales"], log["wrong_profit"] = 12, 18

    idx = take(4)  # impossible quantities
    for j, i in enumerate(idx):
        raw.at[i, "Quantity"] = [0, -2, -1, 0][j]
    log["invalid_quantity"] = 4
    invalid_ids = raw.loc[idx, "Order ID"].tolist()

    dup_idx = [int(i) for i in RNG.choice([i for i in range(n) if i not in idx], 28, replace=False)]
    dups = raw.loc[dup_idx]
    raw = pd.concat([raw, dups]).sort_index(kind="stable").reset_index(drop=True)
    log["exact_duplicates"] = 28
    log["invalid_order_ids"] = invalid_ids
    return raw, log


if __name__ == "__main__":
    DATA.mkdir(exist_ok=True)
    BUILD.mkdir(exist_ok=True)
    clean = build_clean()
    raw, log = make_raw(clean)
    clean.to_pickle(BUILD / "truth.pkl")
    raw.to_pickle(BUILD / "raw_native.pkl")  # keeps text-vs-number types for the workbook
    as_text = raw.copy()
    as_text["Order Date"] = as_text["Order Date"].map(
        lambda v: v.strftime("%Y-%m-%d") if isinstance(v, pd.Timestamp) else v)
    as_text.to_csv(DATA / "supermarket_sales_raw.csv", index=False)
    (BUILD / "inject_log.json").write_text(json.dumps(log, indent=1, default=str))
    print(len(clean), "clean rows;", len(raw), "raw rows")
    print(log)
