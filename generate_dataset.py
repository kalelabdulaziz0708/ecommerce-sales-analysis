"""
Generate a realistic synthetic e-commerce sales dataset for a data-analyst portfolio.

Output:
    data/ecommerce_sales_2023_2024.csv
    data/ecommerce_sales_2023_2024.xlsx

The dataset mimics a multi-year retail "Superstore-style" sales record with
orders, customers, products, discounts, profit, returns, and shipping info.
"""
import numpy as np
import pandas as pd
from pathlib import Path

# ---------------------------------------------------------------------------
# Reproducible randomness
# ---------------------------------------------------------------------------
rng = np.random.default_rng(42)

ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
DATA_DIR.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Product catalog: (category, sub-category, product, base_price, cost_ratio)
# cost_ratio < 1 means the product is profitable at full price.
# ---------------------------------------------------------------------------
CATALOG = [
    # Technology (higher margins)
    ("Technology", "Phones", "Apple iPhone 14 128GB", 999, 0.62),
    ("Technology", "Phones", "Samsung Galaxy S23", 849, 0.60),
    ("Technology", "Phones", "Google Pixel 8", 699, 0.61),
    ("Technology", "Phones", "Motorola Edge 40", 549, 0.58),
    ("Technology", "Accessories", "Apple AirPods Pro", 249, 0.55),
    ("Technology", "Accessories", "Logitech MX Master 3S Mouse", 99, 0.50),
    ("Technology", "Accessories", "Samsung 27\" 4K Monitor", 449, 0.58),
    ("Technology", "Accessories", "HP USB-C Hub", 79, 0.52),
    ("Technology", "Accessories", "Anker Power Bank 20K", 59, 0.50),
    ("Technology", "Copiers", "Canon imageCLASS MF644", 899, 0.60),
    ("Technology", "Copiers", "HP LaserJet Pro M404", 379, 0.58),
    ("Technology", "Copiers", "Brother HL-L2350DW", 199, 0.56),
    ("Technology", "Machines", "Dell XPS 15 Laptop", 1899, 0.63),
    ("Technology", "Machines", "Apple MacBook Air M2", 1199, 0.60),
    ("Technology", "Machines", "Lenovo ThinkPad X1 Carbon", 1549, 0.62),
    ("Technology", "Machines", "HP Spectre x360", 1349, 0.61),
    ("Technology", "Machines", "Acer Aspire 5", 649, 0.57),
    # Furniture (lower margins, bulky shipping can flip profit negative)
    ("Furniture", "Bookcases", "Bretford 5-Shelf Bookcase", 249, 0.74),
    ("Furniture", "Bookcases", "Sauder Classic Bookcase", 179, 0.72),
    ("Furniture", "Bookcases", "Bush Birmingham Bookcase", 299, 0.73),
    ("Furniture", "Chairs", "HON 7800 Series Task Chair", 329, 0.70),
    ("Furniture", "Chairs", "Global Enterprise Ergonomic Chair", 449, 0.68),
    ("Furniture", "Chairs", "Boss Mid-Back Leather Chair", 259, 0.71),
    ("Furniture", "Tables", "Bush Advantage Conference Table", 699, 0.72),
    ("Furniture", "Tables", "Sauder L-Shaped Desk", 419, 0.70),
    ("Furniture", "Tables", "Hon Whiteboard Table", 349, 0.69),
    ("Furniture", "Furnishings", "Ottoman Storage Bench", 129, 0.66),
    ("Furniture", "Furnishings", "Floor Lamp LED", 89, 0.62),
    ("Furniture", "Furnishings", "Acrylic Desk Organizer", 49, 0.60),
    # Office Supplies (medium-to-high margins, frequent small orders)
    ("Office Supplies", "Binders", "Avery 3-Inch Durable Binder", 8.99, 0.42),
    ("Office Supplies", "Binders", "Wilson Jones 1.5\" Binder", 5.99, 0.40),
    ("Office Supplies", "Paper", "Hammermill Copy Paper 500ct", 12.99, 0.45),
    ("Office Supplies", "Paper", "HP BrightWhite Paper", 11.99, 0.44),
    ("Office Supplies", "Paper", "Xerox Multipurpose Paper", 13.49, 0.46),
    ("Office Supplies", "Storage", "Sterilite 3-Drawer Cart", 24.99, 0.50),
    ("Office Supplies", "Storage", "Fellowes Bankers Box 12ct", 34.99, 0.52),
    ("Office Supplies", "Storage", "IRIS Letter/Legal File Box", 21.99, 0.48),
    ("Office Supplies", "Art", "Sharpie Permanent Markers 12ct", 9.99, 0.40),
    ("Office Supplies", "Art", "Expo Dry Erase Markers 4ct", 7.99, 0.38),
    ("Office Supplies", "Art", "Crayola Colored Pencils 24ct", 6.49, 0.36),
    ("Office Supplies", "Appliances", "Brother Label Maker", 59.99, 0.52),
    ("Office Supplies", "Appliances", "Hamilton Beach Microwave", 89.99, 0.55),
    ("Office Supplies", "Envelopes", "Security-Tint #10 Envelopes 500ct", 14.99, 0.45),
    ("Office Supplies", "Envelopes", "Airmail Envelopes 100ct", 8.99, 0.42),
    ("Office Supplies", "Labels", "Avery Address Labels 750ct", 12.99, 0.43),
    ("Office Supplies", "Labels", "Color-Coded Filing Labels", 9.99, 0.40),
    ("Office Supplies", "Fasteners", "Swingline Standard Staples 5000ct", 4.99, 0.35),
    ("Office Supplies", "Fasteners", "Acco Paper Clips 500ct", 3.99, 0.34),
    ("Office Supplies", "Supplies", "BIC Cristal Pens 36ct", 7.99, 0.36),
    ("Office Supplies", "Supplies", "Staples Push Pins 200ct", 5.49, 0.34),
]

CATEGORY_WEIGHTS = {
    "Office Supplies": 0.46,
    "Technology": 0.30,
    "Furniture": 0.24,
}
SEGMENT_WEIGHTS = {"Consumer": 0.50, "Corporate": 0.31, "Home Office": 0.19}
SHIP_MODES = ["Standard Class", "Second Class", "First Class", "Same Day"]
SHIP_WEIGHTS = [0.44, 0.30, 0.19, 0.07]
SHIP_DAYS = {"Standard Class": (5, 7), "Second Class": (3, 5),
             "First Class": (1, 2), "Same Day": (0, 1)}
PAYMENTS = ["Credit Card", "Debit Card", "PayPal", "Bank Transfer", "COD"]
PAYMENT_WEIGHTS = [0.42, 0.20, 0.22, 0.10, 0.06]
DISCOUNTS = [0.0, 0.0, 0.0, 0.10, 0.10, 0.20, 0.20, 0.30, 0.45]

REGIONS = {
    "East":    {"states": {"New York": ["New York City", "Buffalo", "Rochester"],
                           "Pennsylvania": ["Philadelphia", "Pittsburgh"],
                           "New Jersey": ["Newark", "Jersey City"],
                           "Massachusetts": ["Boston", "Worcester"],
                           "Connecticut": ["Hartford", "Bridgeport"]}, "weight": 0.30},
    "West":    {"states": {"California": ["Los Angeles", "San Francisco", "San Diego", "San Jose"],
                           "Washington": ["Seattle", "Spokane"],
                           "Oregon": ["Portland", "Eugene"],
                           "Nevada": ["Las Vegas", "Reno"],
                           "Arizona": ["Phoenix", "Tucson"]}, "weight": 0.28},
    "Central": {"states": {"Illinois": ["Chicago", "Springfield"],
                           "Texas": ["Houston", "Dallas", "Austin", "San Antonio"],
                           "Ohio": ["Columbus", "Cleveland"],
                           "Michigan": ["Detroit", "Grand Rapids"],
                           "Missouri": ["Kansas City", "St. Louis"]}, "weight": 0.24},
    "South":   {"states": {"Florida": ["Miami", "Orlando", "Tampa"],
                           "Georgia": ["Atlanta", "Savannah"],
                           "North Carolina": ["Charlotte", "Raleigh"],
                           "Tennessee": ["Nashville", "Memphis"],
                           "Kentucky": ["Louisville", "Lexington"]}, "weight": 0.18},
}

FIRST_NAMES = [
    "Liam", "Emma", "Noah", "Olivia", "Ethan", "Ava", "Lucas", "Sophia", "Mason",
    "Mia", "James", "Isabella", "Benjamin", "Amelia", "Henry", "Harper", "Aiden",
    "Evelyn", "Daniel", "Abigail", "Jackson", "Ella", "Sebastian", "Grace", "Owen",
    "Chloe", "Alexander", "Victoria", "Elijah", "Scarlett", "Gabriel", "Lily",
    "Michael", "Nora", "William", "Hannah", "Carter", "Zoe", "Nathan", "Leah",
]
LAST_NAMES = [
    "Smith", "Johnson", "Williams", "Brown", "Jones", "Garcia", "Miller", "Davis",
    "Rodriguez", "Martinez", "Hernandez", "Lopez", "Gonzalez", "Wilson", "Anderson",
    "Thomas", "Taylor", "Moore", "Jackson", "Martin", "Lee", "Perez", "Thompson",
    "White", "Harris", "Sanchez", "Clark", "Ramirez", "Lewis", "Robinson", "Walker",
    "Young", "Allen", "King", "Wright", "Scott", "Torres", "Nguyen", "Hill", "Flores",
]

# ---------------------------------------------------------------------------
# Helper arrays
# ---------------------------------------------------------------------------
cats = [c[0] for c in CATALOG]
subs = [c[1] for c in CATALOG]
names = [c[2] for c in CATALOG]
prices = np.array([c[3] for c in CATALOG], dtype=float)
costs = np.array([c[4] for c in CATALOG], dtype=float)

cat_list = list(CATEGORY_WEIGHTS.keys())
cat_probs = np.array(list(CATEGORY_WEIGHTS.values()))
cat_probs /= cat_probs.sum()

region_names = list(REGIONS.keys())
region_probs = np.array([r["weight"] for r in REGIONS.values()])
region_probs /= region_probs.sum()

seg_names = list(SEGMENT_WEIGHTS.keys())
seg_probs = np.array(list(SEGMENT_WEIGHTS.values()))
seg_probs /= seg_probs.sum()

ship_names = list(SHIP_MODES)
ship_probs = np.array(SHIP_WEIGHTS)
ship_probs /= ship_probs.sum()

pay_names = list(PAYMENTS)
pay_probs = np.array(PAYMENT_WEIGHTS)
pay_probs /= pay_probs.sum()

# Build flat product pool for weighted sampling by category popularity
cat_of = {c: c[0] for c in CATALOG}
idx_by_cat = {c: [i for i in range(len(CATALOG)) if CATALOG[i][0] == c]
              for c in cat_list}


def pick_product():
    cat = rng.choice(cat_list, p=cat_probs)
    idx = int(rng.choice(idx_by_cat[cat]))
    return idx


# ---------------------------------------------------------------------------
# Date sampling with seasonality (holiday spikes + weekend lift)
# ---------------------------------------------------------------------------
def build_dates(n):
    start = pd.Timestamp("2023-01-01")
    end = pd.Timestamp("2024-12-31")
    days = (end - start).days
    day_idx = np.arange(days + 1)
    weights = np.ones(days + 1, dtype=float)
    for i in day_idx:
        d = start + pd.Timedelta(days=int(i))
        # weekday lift (Mon-Fri more orders than weekend)
        if d.weekday() < 5:
            weights[i] *= 1.5
        else:
            weights[i] *= 0.7
        # holiday spikes: Black Friday, Cyber Monday, year-end, back-to-school
        md = (d.month, d.day)
        if d.month == 11 and d.day >= 20:  # Black Friday week
            weights[i] *= 2.6
        if d.month == 12 and 1 <= d.day <= 24:  # Christmas
            weights[i] *= 2.2
        if d.month == 8 and 15 <= d.day <= 31:  # back-to-school
            weights[i] *= 1.6
        if d.month == 1 and d.day <= 10:  # new-year clearance
            weights[i] *= 1.4
        if d.month == 7:  # summer slow
            weights[i] *= 0.85
    weights /= weights.sum()
    chosen = rng.choice(day_idx, size=n, p=weights)
    return [start + pd.Timedelta(days=int(i)) for i in chosen]


# ---------------------------------------------------------------------------
# Customers
# ---------------------------------------------------------------------------
def make_customer(customer_ids):
    first = str(rng.choice(FIRST_NAMES))
    last = str(rng.choice(LAST_NAMES))
    cid = f"CG-{rng.integers(10000, 99999)}"
    while cid in customer_ids:
        cid = f"CG-{rng.integers(10000, 99999)}"
    customer_ids.add(cid)
    return cid, f"{first} {last}"


# ---------------------------------------------------------------------------
# Main generation
# ---------------------------------------------------------------------------
N_ORDERS = 4500  # orders -> will expand into multiple line items
customer_ids = set()
orders = []
line_counter = 0

for o in range(N_ORDERS):
    order_date = build_dates(1)[0]
    segment = str(rng.choice(seg_names, p=seg_probs))
    region = str(rng.choice(region_names, p=region_probs))
    states = list(REGIONS[region]["states"].items())
    state, cities = states[rng.integers(0, len(states))]
    state = str(state)
    city = str(rng.choice(cities))
    cid, cname = make_customer(customer_ids)
    ship_mode = str(rng.choice(ship_names, p=ship_probs))
    ship_days = rng.integers(*SHIP_DAYS[ship_mode])
    ship_date = order_date + pd.Timedelta(days=int(ship_days))
    payment = str(rng.choice(pay_names, p=pay_probs))

    n_lines = int(rng.integers(1, 5))  # 1..4 items per order
    for _ in range(n_lines):
        line_counter += 1
        order_id = f"ORD-2023-{o + 1:05d}" if order_date.year == 2023 else f"ORD-2024-{o + 1:05d}"
        pidx = pick_product()
        base_price = float(prices[pidx])
        cost_ratio = float(costs[pidx])
        # small price jitter
        price = base_price * float(rng.normal(1.0, 0.03))
        quantity = int(rng.integers(1, 10))
        discount = float(rng.choice(DISCOUNTS))
        unit_revenue = price * (1 - discount)
        unit_cost = price * cost_ratio
        sales = round(unit_revenue * quantity, 2)
        profit = round((unit_revenue - unit_cost) * quantity, 2)
        # occasionally make low-margin furniture unprofitable due to shipping
        returned = "No"
        if rng.random() < 0.055:
            returned = "Yes"

        orders.append({
            "Order ID": order_id,
            "Order Date": order_date,
            "Ship Date": ship_date,
            "Customer ID": cid,
            "Customer Name": cname,
            "Segment": segment,
            "Country": "United States",
            "City": city,
            "State": state,
            "Region": region,
            "Product ID": f"PRD-{pidx + 1:03d}",
            "Category": CATALOG[pidx][0],
            "Sub-Category": CATALOG[pidx][1],
            "Product Name": CATALOG[pidx][2],
            "Sales": sales,
            "Quantity": quantity,
            "Discount": discount,
            "Profit": profit,
            "Shipping Mode": ship_mode,
            "Payment Method": payment,
            "Returned": returned,
        })

df = pd.DataFrame(orders)

# Sort chronologically for a cleaner file
df = df.sort_values(["Order Date", "Order ID"]).reset_index(drop=True)

# ---------------------------------------------------------------------------
# Save
# ---------------------------------------------------------------------------
csv_path = DATA_DIR / "ecommerce_sales_2023_2024.csv"
xlsx_path = DATA_DIR / "ecommerce_sales_2023_2024.xlsx"
df.to_csv(csv_path, index=False)
df.to_excel(xlsx_path, index=False, sheet_name="Sales Data")

print(f"Rows: {len(df)}")
print(f"Columns: {len(df.columns)}")
print(f"Date range: {df['Order Date'].min()} -> {df['Order Date'].max()}")
print(f"Total Sales: ${df['Sales'].sum():,.2f}")
print(f"Total Profit: ${df['Profit'].sum():,.2f}")
print(f"Overall margin: {df['Profit'].sum() / df['Sales'].sum() * 100:.2f}%")
print(f"Saved:\n  {csv_path}\n  {xlsx_path}")
