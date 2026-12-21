#!/usr/bin/env python3
"""
KoboMart data generator  (ticket DQ-4)
======================================

Builds the whole KoboMart world from a fixed seed, so the project can be
rebuilt from scratch with ONE command:

    python data_generation/generate_data.py

What it produces
----------------
System A (PostgreSQL, schema "public")
    customers, products, orders, order_items, payments, refunds
Warehouse (PostgreSQL, schema "warehouse")
    fct_orders, load_log, v_revenue_daily   (what the Revenue dashboard reads)
System B (files)
    data_raw/gateway/gateway_settlement_YYYYMMDD.csv   (one per day, UTC)
System C (file)
    data_raw/crm_export.xlsx
Answer key
    data_generation/defect_registry.json   <-- DO NOT OPEN until DQ-15

Useful flags
------------
    --skip-db      only write files (no PostgreSQL needed)
    --dump-csv     also write System A + warehouse tables as CSV (data_raw/system_a_csv/)
    --scale 0.1    smaller world, for quick tests (row counts scale down)
    --db-url ...   or set DATABASE_URL
                   default: postgresql+psycopg2://postgres:postgres@localhost:5432/kobomart

Start PostgreSQL with Docker:
    docker run --name kobomart-pg -e POSTGRES_PASSWORD=postgres \
        -e POSTGRES_DB=kobomart -p 5432:5432 -d postgres:16

Requirements:  pip install pandas numpy openpyxl sqlalchemy psycopg2-binary

A note on spoilers: the defect RATES live in this file and the exact counts and
IDs live in defect_registry.json. Treat this script as a black box and you keep
the discovery exercise (and the DQ-15 self-score) honest.
"""
from __future__ import annotations

import argparse
import io
import json
import os
import random
import sys
import time
from datetime import date, datetime, timedelta
from pathlib import Path

import numpy as np
import pandas as pd

SEED = 42
START = date(2026, 4, 1)
END = date(2026, 9, 30)
VAT_RATE = 0.075  # groceries (basic food) are VAT-exempt, everything else is 7.5%

# Spec row counts (scaled by --scale)
N_CUSTOMERS = 20_000
N_PRODUCTS = 500
N_ORDERS = 100_000
N_REFUNDS = 3_000

# ----------------------------------------------------------------------------
# Reference data (Nigerian context)
# ----------------------------------------------------------------------------
FIRST_NAMES = [
    "Adebayo", "Adewale", "Babatunde", "Folake", "Funmilayo", "Olumide", "Oluwaseun", "Temitope",
    "Tunde", "Yetunde", "Bukola", "Kehinde", "Taiwo", "Ayodele", "Damilola", "Ifeoluwa", "Segun",
    "Toyin", "Wale", "Femi", "Sade", "Bisi", "Kemi", "Lekan", "Dayo", "Chinedu", "Chioma", "Emeka",
    "Ngozi", "Obinna", "Ifeanyi", "Nkechi", "Uchenna", "Chidi", "Amaka", "Ikenna", "Onyeka",
    "Chiamaka", "Nneka", "Kelechi", "Ebuka", "Adaobi", "Somto", "Tochukwu", "Ugochukwu", "Abdullahi",
    "Aisha", "Fatima", "Ibrahim", "Musa", "Hauwa", "Usman", "Zainab", "Bello", "Hadiza", "Yusuf",
    "Maryam", "Sani", "Halima", "Aliyu", "Khadija", "Garba", "Amina", "Emmanuel", "Blessing", "Grace",
    "Joseph", "Peter", "Ese", "Efe", "Tamuno", "Ebiere", "Idara", "Mfon", "Ekaette", "Godwin",
    "Precious", "Victor", "Janet", "Samuel", "Mercy", "Daniel", "Esther", "Michael", "Faith", "David",
]
LAST_NAMES = [
    "Adeyemi", "Adebayo", "Okafor", "Okonkwo", "Nwosu", "Eze", "Obi", "Ibrahim", "Abubakar", "Bello",
    "Balogun", "Ogunleye", "Ojo", "Afolabi", "Adeleke", "Oladipo", "Akinwumi", "Olawale", "Okeke",
    "Chukwu", "Uche", "Danjuma", "Lawal", "Suleiman", "Yakubu", "Mohammed", "Garuba", "Etim",
    "Effiong", "Udoh", "Okoro", "Ogbonna", "Nwachukwu", "Onuoha", "Eke", "Agu", "Ogundipe",
    "Adesina", "Olaniyan", "Salami", "Fagbemi", "Ajayi", "Idowu", "Williams", "Johnson", "Peters",
    "Alabi", "Bankole", "Coker", "Dosunmu", "Egwu", "Folarin", "Gbadamosi", "Hassan", "Igwe",
    "Jimoh", "Kalu", "Ladipo", "Madu", "Nwankwo", "Odukoya", "Onyekachi", "Raji", "Sanni",
    "Tijani", "Umeh", "Wada", "Yahaya", "Zubairu", "Anyanwu", "Akpan", "Bassey", "Ekong", "Ikpe",
]
EMAIL_DOMAINS = ["gmail.com", "yahoo.com", "outlook.com", "hotmail.com", "icloud.com"]
EMAIL_DOMAIN_P = [0.62, 0.18, 0.08, 0.08, 0.04]
PHONE_PREFIXES = [
    "803", "806", "810", "813", "814", "816", "703", "706", "802", "805", "807", "808", "809",
    "811", "812", "815", "701", "708", "902", "901", "903", "905", "907", "909", "704", "902",
]
STATES = [
    "Abia", "Adamawa", "Akwa Ibom", "Anambra", "Bauchi", "Bayelsa", "Benue", "Borno", "Cross River",
    "Delta", "Ebonyi", "Edo", "Ekiti", "Enugu", "FCT", "Gombe", "Imo", "Jigawa", "Kaduna", "Kano",
    "Katsina", "Kebbi", "Kogi", "Kwara", "Lagos", "Nasarawa", "Niger", "Ogun", "Ondo", "Osun", "Oyo",
    "Plateau", "Rivers", "Sokoto", "Taraba", "Yobe", "Zamfara",
]
SEGMENTS = ["Regular", "New", "Premium", "VIP", "Dormant"]
SEGMENT_P = [0.45, 0.20, 0.20, 0.05, 0.10]
SEGMENT_ACTIVITY = {"Regular": 1.0, "New": 0.6, "Premium": 2.0, "VIP": 3.0, "Dormant": 0.2}

# (base product, min price, max price) in naira
ELECTRONICS = [
    ("Samsung Galaxy A15 Phone", 120000, 230000), ("Tecno Spark 20 Phone", 95000, 150000),
    ("Infinix Hot 40 Phone", 100000, 160000), ("Itel A60 Phone", 55000, 85000),
    ("HP 15 Laptop", 380000, 650000), ("Dell Inspiron 15 Laptop", 450000, 850000),
    ("Lenovo IdeaPad 3 Laptop", 350000, 600000), ("Oraimo Power Bank", 12000, 35000),
    ("JBL Bluetooth Speaker", 30000, 120000), ("LG Smart TV", 180000, 750000),
    ("Hisense Smart TV", 150000, 650000), ("Binatone Blender", 18000, 45000),
    ("Scanfrost Gas Cooker", 85000, 220000), ("Samsung Refrigerator", 300000, 850000),
    ("Oraimo Earbuds", 9000, 28000), ("Anker USB Charger", 8000, 25000),
    ("Mouka Standing Fan", 25000, 60000), ("Hisense Air Conditioner", 320000, 700000),
    ("Apple iPhone", 650000, 850000), ("Xiaomi Redmi Phone", 110000, 190000),
    ("TP-Link WiFi Router", 15000, 60000), ("Sandisk Flash Drive", 3000, 12000),
]
ELEC_VARIANTS = ["Black", "White", "Silver", "Blue", "Gold", "Grey", "Green", "Red", "128GB", "256GB"]
FASHION = [
    ("Ankara Fabric 6 Yards", 6000, 25000), ("Men's Senator Wear", 25000, 90000),
    ("Women's Ankara Gown", 15000, 70000), ("Aso Oke Set", 40000, 150000),
    ("Men's Sneakers", 18000, 65000), ("Women's Sandals", 8000, 30000),
    ("Leather Handbag", 15000, 80000), ("Men's Polo Shirt", 6000, 18000),
    ("Jeans Trousers", 9000, 28000), ("Agbada Set", 60000, 200000), ("Gele Headtie", 5000, 25000),
    ("Men's Wristwatch", 12000, 60000), ("Women's Wig", 20000, 120000),
    ("School Backpack", 8000, 25000), ("Kaftan", 12000, 45000),
    ("Lace Fabric 5 Yards", 20000, 90000), ("Men's Loafers", 20000, 75000),
    ("Beaded Jewellery Set", 4000, 20000),
]
FASH_VARIANTS = ["S", "M", "L", "XL", "Black", "Navy", "Wine", "Cream", "Brown", "Gold"]
GROCERIES = [
    ("Semovita 10kg", 9000, 16000), ("Local Rice 25kg", 38000, 60000), ("Honey Beans 5kg", 9000, 15000),
    ("Vegetable Oil 5L", 12000, 20000), ("Garri 10kg", 7000, 14000), ("Indomie Noodles Carton", 7000, 12000),
    ("Peak Milk Carton", 15000, 30000), ("Tomato Paste Carton", 14000, 24000), ("Bournvita 900g", 6000, 12000),
    ("Spaghetti Carton", 9000, 16000), ("Sugar 10kg", 12000, 20000), ("Maggi Cubes Box", 3000, 6000),
    ("Palm Oil 5L", 12000, 22000), ("Egg Crate", 4500, 8500),
]
GRO_VARIANTS = ["Standard", "Family Pack", "Value Pack", "Twin Pack", "Bulk", "Mini", "Premium",
                "Classic", "Economy", "Jumbo"]

# Hour-of-day weights for orders (WAT). Evening peak; a small late-night tail.
HOUR_W = np.array([1.5, 0.8, 0.3, 0.2, 0.3, 0.6, 1.0, 1.8, 2.8, 3.5, 4.0, 4.2, 4.5, 4.3, 4.0, 4.0,
                   4.2, 4.5, 5.0, 5.5, 5.5, 5.0, 3.5, 1.5])
HOUR_P = HOUR_W / HOUR_W.sum()
REFUND_REASONS = ["Item not received", "Damaged item", "Wrong item delivered", "Customer changed mind",
                  "Duplicate payment"]
REVENUE_STATUSES = ("paid", "refunded")  # what the dashboard counts as revenue


# ----------------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------------
def log(msg: str) -> None:
    print(f"[{time.strftime('%H:%M:%S')}] {msg}", flush=True)


def py(o):
    """JSON-safe conversion for numpy / pandas / date types."""
    if isinstance(o, (np.integer,)):
        return int(o)
    if isinstance(o, (np.floating,)):
        return float(o)
    if isinstance(o, (np.ndarray,)):
        return [py(x) for x in o.tolist()]
    if isinstance(o, (pd.Timestamp, datetime, date)):
        return o.isoformat()
    if isinstance(o, (set, tuple)):
        return [py(x) for x in o]
    raise TypeError(f"not serialisable: {type(o)}")


def ids_list(a) -> list:
    return sorted(int(x) for x in a)


def take(rng, pool: np.ndarray, k: int, used: set) -> np.ndarray:
    """Pick k ids from pool that are not already used. Keeps defect sets disjoint."""
    pool = np.asarray(pool, dtype=np.int64)
    if used:
        pool = pool[~np.isin(pool, np.fromiter(used, dtype=np.int64, count=len(used)))]
    k = min(int(k), len(pool))
    chosen = rng.choice(pool, size=k, replace=False)
    used.update(int(x) for x in chosen)
    return np.sort(chosen)


def unique_refs(rng, n: int, prefix: str, taken: set | None = None) -> list[str]:
    taken = taken if taken is not None else set()
    out: list[str] = []
    while len(out) < n:
        vals = rng.integers(10**11, 10**12, size=n - len(out))
        for v in vals:
            ref = f"{prefix}{int(v)}"
            if ref not in taken:
                taken.add(ref)
                out.append(ref)
    return out


def gateway_fee(amount: np.ndarray) -> np.ndarray:
    """1.5% + N100 (waived under N2,500), capped at N2,000 - a Paystack-style fee."""
    amount = np.asarray(amount, dtype=float)
    fee = 0.015 * amount + np.where(amount >= 2500, 100.0, 0.0)
    return np.round(np.minimum(fee, 2000.0), 2)


def fmt_phone(canon: str, fmt: int) -> str:
    d = canon[1:]  # 10 digits, e.g. 8031234567
    if fmt == 0:
        return canon                                  # 08031234567
    if fmt == 1:
        return f"+234 {d[:3]} {d[3:6]} {d[6:]}"       # +234 803 123 4567
    if fmt == 2:
        return f"234-{d[:3]}-{d[3:6]}-{d[6:]}"        # 234-803-123-4567
    return f"+234{d}"                                 # +2348031234567


def typo(rng, s: str) -> str:
    if len(s) < 4:
        return s
    i = int(rng.integers(1, len(s) - 1))
    kind = int(rng.integers(3))
    if kind == 0:
        return s[:i] + s[i + 1:]
    if kind == 1:
        return s[:i] + s[i] + s[i] + s[i + 1:]
    return s[:i - 1] + s[i] + s[i - 1] + s[i + 1:]


def state_variant(rng, s: str) -> str:
    if s == "Lagos":
        return ["LAGOS", "Lagos State", "lag", "lagos"][int(rng.integers(4))]
    if s == "FCT":
        return ["Abuja", "FCT Abuja", "F.C.T", "fct"][int(rng.integers(4))]
    return [s.upper(), f"{s} State", s.lower(), s[:3].lower()][int(rng.integers(4))]


def state_probs() -> np.ndarray:
    top = {"Lagos": 0.30, "FCT": 0.10, "Rivers": 0.07, "Oyo": 0.06, "Kano": 0.06, "Ogun": 0.05,
           "Kaduna": 0.04, "Anambra": 0.04, "Delta": 0.035, "Edo": 0.03, "Enugu": 0.03, "Abia": 0.02,
           "Imo": 0.02, "Kwara": 0.02, "Plateau": 0.015}
    rest = [s for s in STATES if s not in top]
    left = 1 - sum(top.values())
    p = np.array([top.get(s, left / len(rest)) for s in STATES])
    return p / p.sum()


STATE_P = state_probs()


class PersonFactory:
    """Creates clean 'real people' with unique emails and phone numbers."""

    def __init__(self, rng):
        self.rng = rng
        self.emails: set[str] = set()
        self.phones: set[str] = set()

    def make(self) -> dict:
        rng = self.rng
        fn = FIRST_NAMES[int(rng.integers(len(FIRST_NAMES)))]
        ln = LAST_NAMES[int(rng.integers(len(LAST_NAMES)))]
        a, b = fn.lower(), ln.lower()
        local = [f"{a}.{b}", f"{a}{b}", f"{a[0]}{b}", f"{b}.{a}"][int(rng.integers(4))]
        if rng.random() < 0.55:
            local += str(int(rng.integers(1, 100)))
        domain = EMAIL_DOMAINS[int(rng.choice(len(EMAIL_DOMAINS), p=EMAIL_DOMAIN_P))]
        email = f"{local}@{domain}"
        while email in self.emails:
            local += str(int(rng.integers(0, 10)))
            email = f"{local}@{domain}"
        self.emails.add(email)
        canon = ""
        while not canon or canon in self.phones:
            prefix = PHONE_PREFIXES[int(rng.integers(len(PHONE_PREFIXES)))]
            canon = "0" + prefix + f"{int(rng.integers(0, 10**7)):07d}"
        self.phones.add(canon)
        signup = date(2022, 1, 1) + timedelta(days=int(rng.integers(0, 1550)))  # ends 2026-03-30
        return {
            "full_name": f"{fn} {ln}",
            "email": email,
            "phone_canon": canon,
            "state": STATES[int(rng.choice(len(STATES), p=STATE_P))],
            "signup_date": signup,
            "segment": SEGMENTS[int(rng.choice(len(SEGMENTS), p=SEGMENT_P))],
        }


# ----------------------------------------------------------------------------
# Customers (System A) and CRM (System C)
# ----------------------------------------------------------------------------
def build_customers(rng, n_customers: int, factory: PersonFactory, reg: dict):
    n_dup_rows = int(round(0.04 * n_customers))                    # D1
    base_n = n_customers - n_dup_rows
    base = [factory.make() for _ in range(base_n)]
    for i, r in enumerate(base):
        r["person_id"] = i
        r["dup_kind"] = ""
        r["phone_fmt"] = int(rng.choice(4, p=[0.55, 0.20, 0.15, 0.10]))
    n_persons = int(round(n_dup_rows * 0.9375))
    n_two = n_dup_rows - n_persons
    persons = rng.choice(base_n, size=n_persons, replace=False)
    copies = list(persons) + list(persons[:n_two])                  # some people duplicated twice
    rows = list(base)
    for pid in copies:
        o = base[int(pid)]
        kind = ["same_email", "diff_email", "typo_name"][int(rng.choice(3, p=[0.70, 0.20, 0.10]))]
        name, email = o["full_name"], o["email"]
        nv = int(rng.integers(4))
        if kind == "typo_name":
            parts = name.split(" ")
            j = int(rng.integers(len(parts)))
            parts[j] = typo(rng, parts[j])
            name = " ".join(parts)
        name = [name.upper(), name.lower(), name.replace(" ", "  "), name + " "][nv]
        if kind == "same_email":
            email = [email.upper(), email.title(), f" {email} ", email.upper() + " "][int(rng.integers(4))]
        else:
            local, dom = email.split("@")
            new_local = local.replace(".", "") + str(int(rng.integers(1, 99)))
            new_dom = EMAIL_DOMAINS[int(rng.integers(len(EMAIL_DOMAINS)))]
            email = f"{new_local}@{new_dom}"
            factory.emails.add(email)
        fmt = int(rng.choice([f for f in range(4) if f != o["phone_fmt"]]))
        signup = min(o["signup_date"] + timedelta(days=int(rng.integers(1, 91))), date(2026, 3, 31))
        rows.append({
            "full_name": name, "email": email, "phone_canon": o["phone_canon"], "state": o["state"],
            "signup_date": signup, "segment": o["segment"], "person_id": int(pid),
            "dup_kind": kind, "phone_fmt": fmt,
        })
    df = pd.DataFrame(rows)
    # customer_id assigned in signup order (duplicates are NOT tucked at the end)
    df["_r"] = rng.permutation(len(df))
    df = df.sort_values(["signup_date", "_r"], kind="stable").drop(columns="_r").reset_index(drop=True)
    df["customer_id"] = np.arange(1, len(df) + 1)
    df["phone"] = [fmt_phone(c, f) for c, f in zip(df["phone_canon"], df["phone_fmt"])]

    # D5 - inconsistent state spellings, emails without "@"
    n = len(df)
    sv_idx = rng.choice(n, size=int(round(0.10 * n)), replace=False)
    for i in sv_idx:
        df.at[i, "state"] = state_variant(rng, df.at[i, "state"])
    bad_idx = rng.choice(n, size=int(round(0.02 * n)), replace=False)
    for i in bad_idx:
        df.at[i, "email"] = str(df.at[i, "email"]).replace("@", "")

    # registry: D1 groups
    groups = []
    for pid, g in df.groupby("person_id"):
        if len(g) > 1:
            dups = g[g["dup_kind"] != ""]
            groups.append({"customer_ids": ids_list(g["customer_id"]),
                           "duplicate_ids": ids_list(dups["customer_id"]),
                           "duplicate_kinds": dups["dup_kind"].tolist()})
    reg["D1"] = {
        "name": "Duplicate customers (System A and CRM)",
        "duplicate_rows": int(sum(len(g["duplicate_ids"]) for g in groups)),
        "people_affected": len(groups),
        "pct_of_customer_rows": round(100 * sum(len(g["duplicate_ids"]) for g in groups) / n, 2),
        "kinds": df[df["dup_kind"] != ""]["dup_kind"].value_counts().to_dict(),
        "groups": groups,
    }
    reg["D5_customers"] = {
        "invalid_email_no_at": {"count": int(len(bad_idx)), "customer_ids": ids_list(df.loc[bad_idx, "customer_id"])},
        "state_variant_rows": {"count": int(len(sv_idx))},
        "phone_format_mix": df["phone_fmt"].value_counts().sort_index().to_dict(),
    }
    return df


def build_crm(rng, cust: pd.DataFrame, factory: PersonFactory, reg: dict) -> pd.DataFrame:
    crm = cust[["customer_id", "full_name", "email", "phone", "state", "signup_date", "segment"]].copy()
    # a few customers never made it into the CRM, a few CRM-only contacts exist (for the DQ-8 lookups)
    n_drop = int(round(0.01 * len(crm)))
    drop_ids = rng.choice(crm["customer_id"].to_numpy(), size=n_drop, replace=False)
    crm = crm[~crm["customer_id"].isin(drop_ids)].copy()
    n_extra = int(round(0.005 * len(cust)))
    extras = []
    for i in range(n_extra):
        p = factory.make()
        extras.append({"customer_id": 100_001 + i, "full_name": p["full_name"], "email": p["email"],
                       "phone": fmt_phone(p["phone_canon"], int(rng.integers(4))),
                       "state": p["state"], "signup_date": p["signup_date"], "segment": p["segment"]})
    crm = pd.concat([crm, pd.DataFrame(extras)], ignore_index=True)
    # D4 - missing values in the CRM
    n = len(crm)
    ph_idx = rng.choice(n, size=int(round(0.06 * n)), replace=False)
    st_idx = rng.choice(n, size=int(round(0.03 * n)), replace=False)
    crm.loc[ph_idx, "phone"] = None
    crm.loc[st_idx, "state"] = None
    reg["D4_crm"] = {
        "missing_phone": {"count": int(len(ph_idx)), "pct": round(100 * len(ph_idx) / n, 2)},
        "missing_state": {"count": int(len(st_idx)), "pct": round(100 * len(st_idx) / n, 2)},
        "crm_rows": int(n),
    }
    reg["X1_crm_vs_system_a"] = {
        "note": "Extra (not in the D1-D12 list): CRM and System A do not hold exactly the same customers.",
        "in_system_a_not_in_crm": ids_list(drop_ids),
        "in_crm_not_in_system_a": [100_001 + i for i in range(n_extra)],
    }
    return crm


# ----------------------------------------------------------------------------
# Products
# ----------------------------------------------------------------------------
def build_products(rng, n_products: int) -> pd.DataFrame:
    cats = [("Electronics", ELECTRONICS, ELEC_VARIANTS, 0.40),
            ("Fashion", FASHION, FASH_VARIANTS, 0.35),
            ("Groceries", GROCERIES, GRO_VARIANTS, 0.25)]
    counts = [int(round(n_products * c[3])) for c in cats]
    counts[-1] = n_products - sum(counts[:-1])
    rows = []
    for (cat, bases, variants, _), n in zip(cats, counts):
        combos = []
        for gen in range(1, 6):
            for b in bases:
                for v in variants:
                    combos.append((b, v if gen == 1 else f"{v} Gen{gen}"))
        sel = rng.choice(len(combos), size=n, replace=False)
        for i in sel:
            (name, lo, hi), v = combos[int(i)]
            price = float(rng.uniform(lo, hi))
            price = max(float(lo), round(price / 50.0) * 50.0)
            rows.append({"product_name": f"{name} ({v})", "category": cat, "unit_price": price})
    df = pd.DataFrame(rows).sample(frac=1.0, random_state=SEED).reset_index(drop=True)
    df["product_id"] = np.arange(1, len(df) + 1)
    df["sku"] = [f"KM-{c[:3].upper()}-{i:05d}" for c, i in zip(df["category"], df["product_id"])]
    return df[["product_id", "sku", "product_name", "category", "unit_price"]]


# ----------------------------------------------------------------------------
# Orders, items, payments, refunds, gateway, warehouse
# ----------------------------------------------------------------------------
def build_world(rng, scale: float, customers: pd.DataFrame, products: pd.DataFrame, reg: dict) -> dict:
    N = int(round(N_ORDERS * scale))
    days = pd.date_range(START, END, freq="D")
    dow = np.array([0.92, 0.92, 0.95, 1.00, 1.10, 1.25, 0.98])           # Mon..Sun (Saturday is busy)
    w = np.array([dow[d.dayofweek] for d in days]) * np.linspace(0.90, 1.10, len(days))
    w = w * np.array([1.12 if d.day >= 25 else 1.0 for d in days])         # month-end salary bump
    counts = rng.multinomial(N, w / w.sum())
    dates = np.repeat(days.values, counts)
    hours = rng.choice(24, size=N, p=HOUR_P)
    secs = rng.integers(0, 3600, size=N)
    ts = np.sort(dates + hours.astype("timedelta64[h]") + secs.astype("timedelta64[s]"))
    order_ts_true = pd.Series(pd.to_datetime(ts))                          # West Africa Time (UTC+1)
    order_id = np.arange(1, N + 1)
    order_date_true = order_ts_true.dt.normalize()

    # customers placing orders (heavy-tailed activity, VIPs buy more)
    act = rng.gamma(0.6, 1.0, size=len(customers)) * customers["segment"].map(SEGMENT_ACTIVITY).to_numpy()
    cust_id = rng.choice(customers["customer_id"].to_numpy(), size=N, p=act / act.sum())

    # items
    n_items = rng.choice([1, 2, 3, 4, 5, 6], size=N, p=[0.28, 0.30, 0.20, 0.11, 0.07, 0.04])
    item_order_idx = np.repeat(np.arange(N), n_items)
    M = len(item_order_idx)
    cat_names = ["Electronics", "Fashion", "Groceries"]
    cat_pick = rng.choice(3, size=M, p=[0.015, 0.245, 0.74])
    prod_idx = np.zeros(M, dtype=np.int64)
    for ci, cn in enumerate(cat_names):
        pool = np.where(products["category"].to_numpy() == cn)[0]
        wts = 1.0 / (np.arange(1, len(pool) + 1) ** 0.8)
        wts = wts[rng.permutation(len(pool))]
        sel = np.where(cat_pick == ci)[0]
        prod_idx[sel] = rng.choice(pool, size=len(sel), p=wts / wts.sum())
    qty = np.where(cat_pick == 2,
                   rng.choice([1, 2, 3, 4, 5, 6], size=M, p=[0.45, 0.25, 0.12, 0.08, 0.06, 0.04]),
                   rng.choice([1, 2, 3], size=M, p=[0.80, 0.15, 0.05]))
    unit_price = products["unit_price"].to_numpy()[prod_idx]
    line_total = np.round(qty * unit_price, 2)
    is_vatable = (cat_pick != 2)
    items = pd.DataFrame({"order_id": order_id[item_order_idx], "product_id": products["product_id"].to_numpy()[prod_idx],
                          "quantity": qty.astype(int), "unit_price": unit_price, "line_total": line_total,
                          "_vat": np.round(np.where(is_vatable, line_total * VAT_RATE, 0.0), 2)})
    agg = items.groupby("order_id").agg(subtotal=("line_total", "sum"), vat_amount=("_vat", "sum"))
    orders = pd.DataFrame({"order_id": order_id, "customer_id": cust_id, "order_ts": order_ts_true})
    orders = orders.merge(agg, left_on="order_id", right_index=True, how="left")
    orders["subtotal"] = orders["subtotal"].round(2)
    orders["vat_amount"] = orders["vat_amount"].round(2)
    orders["order_total"] = (orders["subtotal"] + orders["vat_amount"]).round(2)

    used: set[int] = set()
    # statuses: cancelled 4%, pending 1%, refunded (from the refunds table), rest paid
    status = rng.choice(["paid", "cancelled", "pending"], size=N, p=[0.95, 0.04, 0.01]).astype(object)
    orders["status"] = status
    eligible_ref = orders[(orders["status"] == "paid") & (order_date_true <= pd.Timestamp("2026-09-15"))]["order_id"].to_numpy()
    n_ref = min(int(round(N_REFUNDS * scale)), len(eligible_ref))
    refund_ids = take(rng, eligible_ref, n_ref, set())
    orders.loc[orders["order_id"].isin(refund_ids), "status"] = "refunded"
    orders["order_ref"] = [f"KM-{i:07d}" for i in orders["order_id"]]

    paid_ids = orders.loc[orders["status"] == "paid", "order_id"].to_numpy()
    refunded_ids = orders.loc[orders["status"] == "refunded", "order_id"].to_numpy()
    all_ids = orders["order_id"].to_numpy()
    special_dates = (order_date_true.between(pd.Timestamp("2026-06-12"), pd.Timestamp("2026-06-14"))
                     | (order_date_true == pd.Timestamp("2026-08-09"))).to_numpy()
    paid_normal_days = orders.loc[(orders["status"] == "paid") & (~special_dates), "order_id"].to_numpy()

    # ---- defect pools (disjoint) -------------------------------------------------
    test_ids = take(rng, paid_normal_days, 5, used)                              # D11 test orders
    d9a_ids = take(rng, paid_ids, int(round(0.020 * N)), used)                   # D9a paid, no settlement
    d9c_ids = take(rng, paid_ids, int(round(0.012 * N)), used)                   # D9c amount differs
    d9d_paid_ids = take(rng, paid_ids, int(round(0.0025 * N)), used)             # D9d A=paid, B=refunded
    d9d_ref_ids = take(rng, refunded_ids, int(round(0.0025 * N)), used)          # D9d A=refunded, B=completed
    d2_ids = take(rng, all_ids, int(round(0.015 * N)), used)                     # D2 orphan orders
    d5_future_ids = take(rng, all_ids, int(round(0.002 * N)), used)              # D5 future dates
    d4_null_ids = take(rng, all_ids, int(round(0.005 * N)), used)                # D4 null totals

    # test orders: one fake item worth 9,999,999 naira
    items = items[~items["order_id"].isin(test_ids)].copy()
    test_items = pd.DataFrame({"order_id": test_ids,
                               "product_id": rng.choice(products["product_id"].to_numpy(), size=len(test_ids)),
                               "quantity": 1, "unit_price": 9_999_999.0, "line_total": 9_999_999.0, "_vat": 0.0})
    items = pd.concat([items, test_items], ignore_index=True).sort_values("order_id", kind="stable").reset_index(drop=True)
    m = orders["order_id"].isin(test_ids)
    orders.loc[m, ["subtotal", "vat_amount", "order_total"]] = [9_999_999.0, 0.0, 9_999_999.0]
    items["order_item_id"] = np.arange(1, len(items) + 1)

    true_total = orders.set_index("order_id")["order_total"]   # before NULLs are injected (for payments/gateway)

    # ---- payments (System A) ------------------------------------------------------
    pay_status = orders["status"].map({"paid": "success", "refunded": "refunded", "cancelled": "failed", "pending": "pending"})
    has_cash = pay_status.isin(["success", "refunded"]).to_numpy()
    gw_refs = np.array([None] * N, dtype=object)
    refs = unique_refs(rng, int(has_cash.sum()), "GW")
    gw_refs[has_cash] = refs
    paid_at = orders["order_ts"] + pd.to_timedelta(rng.integers(60, 181, size=N), unit="s")
    payments = pd.DataFrame({
        "payment_id": np.arange(1, N + 1), "order_id": orders["order_id"], "gateway_ref": gw_refs,
        "payment_method": rng.choice(["card", "bank_transfer", "ussd", "wallet"], size=N, p=[0.45, 0.33, 0.14, 0.08]),
        "amount": orders["order_total"].to_numpy(), "status": pay_status,
        "paid_at": paid_at.where(has_cash, pd.NaT),
    })

    # ---- gateway rows (System B) --------------------------------------------------
    in_gw = has_cash & (~orders["order_id"].isin(np.concatenate([d9a_ids, test_ids])).to_numpy())
    g = orders.loc[in_gw, ["order_id", "order_ref", "status"]].copy()
    g["gateway_ref"] = gw_refs[in_gw]
    g["amount"] = orders.loc[in_gw, "order_total"].to_numpy()
    g["gw_status"] = np.where(g["status"] == "refunded", "refunded", "completed")
    g.loc[g["order_id"].isin(d9d_paid_ids), "gw_status"] = "refunded"
    g.loc[g["order_id"].isin(d9d_ref_ids), "gw_status"] = "completed"
    g["fee"] = gateway_fee(g["amount"].to_numpy())
    g["d9c_kind"] = ""
    d9c_mask = g["order_id"].isin(d9c_ids).to_numpy()
    kinds = rng.choice(["partial_settlement", "net_of_fee"], size=int(d9c_mask.sum()), p=[0.6, 0.4])
    g.loc[d9c_mask, "d9c_kind"] = kinds
    orig_amt = g["amount"].to_numpy().copy()
    is_part = (g["d9c_kind"] == "partial_settlement").to_numpy()
    is_net = (g["d9c_kind"] == "net_of_fee").to_numpy()
    new_amt = orig_amt.copy()
    new_amt[is_part] = np.round(orig_amt[is_part] * rng.uniform(0.5, 0.95, size=int(is_part.sum())), 2)
    new_amt[is_net] = np.round(orig_amt[is_net] - g["fee"].to_numpy()[is_net], 2)
    g["amount"] = new_amt
    g.loc[is_part, "fee"] = gateway_fee(new_amt[is_part])

    # timing: UTC settlement time = paid time (WAT) - 1h + delay
    n_g = len(g)
    late_k = int(round(0.03 * n_g))                                             # D10
    late_idx = rng.choice(n_g, size=late_k, replace=False)
    delay = np.where(rng.random(n_g) < 0.62, rng.integers(5 * 60, 180 * 60, size=n_g), rng.integers(6 * 3600, 36 * 3600, size=n_g))
    delay[late_idx] = rng.integers(3 * 86400, 7 * 86400, size=late_k)
    pa = pd.Series(paid_at.to_numpy()[in_gw])
    g["settled_at"] = (pa - pd.Timedelta(hours=1) + pd.to_timedelta(delay, unit="s")).to_numpy()
    g["is_late"] = False
    g.iloc[late_idx, g.columns.get_loc("is_late")] = True
    g["is_ghost"] = False

    # D9b ghost payments: money with no matching order
    n_ghost = int(round(0.01 * n_g))
    ghost_refs = unique_refs(rng, n_ghost, "GW", set(gw_refs[has_cash].tolist()))
    ghost_amt = np.round(rng.choice(true_total[paid_ids].to_numpy(), size=n_ghost), 2)
    t0 = pd.Timestamp(START).value // 10**9
    t1 = pd.Timestamp(END).value // 10**9 + 86399
    ghost_ts = pd.to_datetime(rng.integers(t0, t1, size=n_ghost), unit="s")
    ghost_orders = rng.choice(np.arange(N + 1, N + 60_000), size=n_ghost, replace=False)
    ghosts = pd.DataFrame({"order_id": ghost_orders, "order_ref": [f"KM-{i:07d}" for i in ghost_orders], "status": "ghost",
                           "gateway_ref": ghost_refs, "amount": ghost_amt, "gw_status": "completed",
                           "fee": gateway_fee(ghost_amt), "d9c_kind": "", "settled_at": ghost_ts,
                           "is_late": False, "is_ghost": True})
    gw = pd.concat([g, ghosts], ignore_index=True)
    gw["settled_at"] = pd.to_datetime(gw["settled_at"])
    gw = gw.sort_values("settled_at", kind="stable").reset_index(drop=True)

    # ---- refunds (System A) -------------------------------------------------------
    rf = orders[orders["order_id"].isin(refund_ids)][["order_id", "order_total"]].copy()
    rf["refund_amount"] = np.where(rng.random(len(rf)) < 0.85, rf["order_total"], np.round(rf["order_total"] * rng.uniform(0.5, 0.9, size=len(rf)), 2))
    rf["refund_reason"] = rng.choice(REFUND_REASONS, size=len(rf))
    pay_ts = payments.set_index("order_id")["paid_at"]
    rf["refunded_at"] = (pay_ts.loc[rf["order_id"]].to_numpy() + pd.to_timedelta(rng.integers(86400, 14 * 86400, size=len(rf)), unit="s").to_numpy())
    rf["status"] = "completed"
    refunds = rf.sort_values("refunded_at").reset_index(drop=True)
    refunds.insert(0, "refund_id", np.arange(1, len(refunds) + 1))
    refunds = refunds[["refund_id", "order_id", "refund_amount", "refund_reason", "refunded_at", "status"]]

    # ---- inject defects into System A order data ------------------------------------
    orders_a = orders.copy()
    orders_a["order_total_true"] = orders_a["order_total"]
    # D2 orphan customer ids
    orphan_cust = rng.integers(500_000, 999_999, size=len(d2_ids))
    orders_a.loc[orders_a["order_id"].isin(d2_ids), "customer_id"] = orphan_cust
    # D5 future dates
    fut = orders_a["order_id"].isin(d5_future_ids)
    fut_days = pd.to_timedelta(rng.integers(0, 180, size=int(fut.sum())), unit="D")
    tod = orders_a.loc[fut, "order_ts"] - orders_a.loc[fut, "order_ts"].dt.normalize()
    orders_a.loc[fut, "order_ts"] = (pd.Timestamp("2027-01-01") + fut_days + tod.to_numpy())
    # D4 null totals
    orders_a.loc[orders_a["order_id"].isin(d4_null_ids), "order_total"] = np.nan
    orders_a["order_date"] = orders_a["order_ts"].dt.date
    # D3 orphan items and D5 negative quantities (never on test items)
    itm_pool = items.loc[~items["order_id"].isin(test_ids), "order_item_id"].to_numpy()
    iused: set[int] = set()
    d3_ids = take(rng, itm_pool, int(round(0.008 * len(items))), iused)
    d5q_ids = take(rng, itm_pool, int(round(0.003 * len(items))), iused)
    items.loc[items["order_item_id"].isin(d3_ids), "product_id"] = rng.integers(90_000, 99_999, size=len(d3_ids))
    items.loc[items["order_item_id"].isin(d5q_ids), "quantity"] = -items.loc[items["order_item_id"].isin(d5q_ids), "quantity"]
    items = items[["order_item_id", "order_id", "product_id", "quantity", "unit_price", "line_total"]]

    orders_final = orders_a[["order_id", "order_ref", "customer_id", "order_ts", "order_date", "subtotal",
                             "vat_amount", "order_total", "status"]].copy()

    # ---- gateway files: D6 text amounts, D7 UTC, D12 renamed column ---------------
    d6_idx = rng.choice(len(gw), size=int(round(0.10 * len(gw))), replace=False)
    gw["amount_is_text"] = False
    gw.loc[d6_idx, "amount_is_text"] = True

    # ---- warehouse ---------------------------------------------------------------
    wh = orders_final.copy()
    wh["_true_date"] = order_date_true.dt.date.to_numpy()
    wh["batch_date"] = wh["_true_date"]
    catch_up = wh["_true_date"].between(date(2026, 6, 12), date(2026, 6, 14))
    wh.loc[catch_up, "batch_date"] = date(2026, 6, 14)
    wh["batch_id"] = ["run_" + str(d) for d in wh["batch_date"]]
    wh["load_attempt"] = 1
    # nightly job runs ~00:30 WAT the day after the batch date
    uniq = sorted(set(wh["batch_date"]))
    start_times = {d: datetime.combine(d + timedelta(days=1), datetime.min.time()) + timedelta(minutes=30, seconds=int(rng.integers(0, 120))) for d in uniq}
    # D11 (volume drop): on 2026-08-09 only ~30% of the day's orders reach the warehouse
    aug9 = wh["_true_date"] == date(2026, 8, 9)
    aug9_rows = wh[aug9].sort_values("order_ts")
    keep_n = int(round(0.30 * len(aug9_rows)))
    dropped_ids = aug9_rows.iloc[keep_n:]["order_id"].to_numpy()
    wh = wh[~wh["order_id"].isin(dropped_ids)].copy()
    wh["loaded_at"] = [start_times[d] for d in wh["batch_date"]]
    # D8 (duplicate load): the 14 June task loaded the catch-up window, timed out, was retried, load not idempotent
    dup_rows = wh[catch_up.reindex(wh.index, fill_value=False)].copy()
    first_try_at = start_times[date(2026, 6, 14)]
    wh.loc[dup_rows.index, "loaded_at"] = first_try_at
    dup_rows["load_attempt"] = 2
    dup_rows["loaded_at"] = first_try_at + timedelta(minutes=22)
    wh = pd.concat([wh, dup_rows], ignore_index=True)
    wh = wh.sort_values(["loaded_at", "order_id", "load_attempt"], kind="stable").reset_index(drop=True)
    fct = wh[["order_id", "order_ref", "customer_id", "order_ts", "order_date", "subtotal", "vat_amount",
              "order_total", "status", "batch_id", "batch_date", "load_attempt", "loaded_at"]].copy()

    # load log
    log_rows = []
    per_batch = fct.groupby(["batch_id", "batch_date", "load_attempt"]).size()
    lid = 1
    for d in uniq:
        bid = "run_" + str(d)
        st = start_times[d]
        if d in (date(2026, 6, 12), date(2026, 6, 13)):
            log_rows.append((lid, bid, d, 1, st, st, "skipped", 0, "scheduler unavailable - run skipped"))
            lid += 1
            continue
        if d == date(2026, 6, 14):
            n1 = int(per_batch.loc[(bid, d, 1)])
            log_rows.append((lid, bid, d, 1, st, st + timedelta(seconds=600), "failed", n1, "task exceeded execution_timeout (600s)"))
            lid += 1
            log_rows.append((lid, bid, d, 2, st + timedelta(minutes=22), st + timedelta(minutes=22, seconds=int(n1 * 0.25)), "success", int(per_batch.loc[(bid, d, 2)]), "retry 1 of 2"))
            lid += 1
            continue
        n1 = int(per_batch.loc[(bid, d, 1)])
        dur = int(40 + n1 * 0.4 + rng.integers(0, 30))
        log_rows.append((lid, bid, d, 1, st, st + timedelta(seconds=dur), "success", n1, "ok"))
        lid += 1
    load_log = pd.DataFrame(log_rows, columns=["log_id", "batch_id", "batch_date", "load_attempt", "started_at",
                                               "finished_at", "status", "rows_loaded", "message"])

    # ---- bridge reference (ground truth for DQ-12) --------------------------------
    rev = orders_final["status"].isin(REVENUE_STATUSES)
    wh_copies = fct.groupby("order_id").size().reindex(orders_final["order_id"]).fillna(0).astype(int).to_numpy()
    stored = orders_final["order_total"].fillna(0.0).to_numpy()
    a_single = np.where(rev.to_numpy() & (wh_copies > 0), stored, 0.0)
    gm = gw[~gw["is_ghost"]].set_index("order_id")
    b_o = pd.Series(0.0, index=orders_final["order_id"])
    comp = gm[gm["gw_status"] == "completed"]
    b_o.loc[comp.index] = (comp["amount"] - comp["fee"]).to_numpy()
    var_o = a_single - b_o.to_numpy()
    oid = orders_final["order_id"].to_numpy()
    st_arr = orders_final["status"].to_numpy()
    cat = np.full(len(oid), "gateway_fees", dtype=object)
    cat[st_arr == "refunded"] = "refunds"
    cat[np.isin(oid, d9c_ids)] = "amount_mismatch"
    cat[np.isin(oid, d9d_ref_ids)] = "gateway_fees"
    cat[np.isin(oid, d9d_paid_ids)] = "status_conflict"
    cat[np.isin(oid, d9a_ids)] = "orders_without_settlement"
    cat[np.isin(oid, d4_null_ids)] = "null_order_totals"
    cat[np.isin(oid, dropped_ids)] = "aug9_orders_missing_from_warehouse"
    cat[np.isin(oid, test_ids)] = "test_orders"
    cat[np.isin(st_arr, ["cancelled", "pending"])] = "no_revenue"
    bridge = pd.Series(var_o).groupby(cat).sum().round(2).to_dict()
    dup_extra = float((np.where(rev.to_numpy(), stored, 0.0) * np.maximum(wh_copies - 1, 0)).sum())
    bridge["duplicate_warehouse_load"] = round(dup_extra, 2)
    ghost_net = gw[gw["is_ghost"] & (gw["gw_status"] == "completed")]
    bridge["ghost_payments"] = round(-float((ghost_net["amount"] - ghost_net["fee"]).sum()), 2)
    dashboard_total = float((np.where(rev.to_numpy(), stored, 0.0) * wh_copies).sum())
    bank_net = float(b_o.sum() + (ghost_net["amount"] - ghost_net["fee"]).sum())

    # ---- registry -----------------------------------------------------------------
    n_gw = len(gw)
    reg["D2"] = {"name": "Orphan orders (customer_id not in customers)", "count": int(len(d2_ids)),
                 "pct_of_orders": round(100 * len(d2_ids) / N, 2), "order_ids": ids_list(d2_ids),
                 "naira_value": round(float(true_total.loc[d2_ids].sum()), 2)}
    d3_orders = items[items["order_item_id"].isin(d3_ids)]
    reg["D3"] = {"name": "Orphan order items (product_id not in products)", "count": int(len(d3_ids)),
                 "pct_of_items": round(100 * len(d3_ids) / len(items), 2), "order_item_ids": ids_list(d3_ids),
                 "naira_value": round(float(d3_orders["line_total"].sum()), 2)}
    reg["D4_orders"] = {"name": "Missing order totals", "count": int(len(d4_null_ids)),
                        "pct_of_orders": round(100 * len(d4_null_ids) / N, 2), "order_ids": ids_list(d4_null_ids),
                        "true_naira_value": round(float(true_total.loc[d4_null_ids].sum()), 2)}
    reg["D5_orders"] = {
        "negative_quantity_items": {"count": int(len(d5q_ids)), "order_item_ids": ids_list(d5q_ids)},
        "future_dated_orders": {"count": int(len(d5_future_ids)), "order_ids": ids_list(d5_future_ids)},
    }
    reg["D6"] = {"name": "Gateway amounts as text with commas and naira symbol", "rows": int(len(d6_idx)),
                 "pct_of_gateway_rows": round(100 * len(d6_idx) / n_gw, 2),
                 "format_example": "\u20a612,500.00"}
    reg["D7"] = {"name": "Timezone mismatch", "detail": "orders.order_ts is West Africa Time (UTC+1); gateway settled_at is UTC; files are cut by UTC date.",
                 "orders_placed_00h00_to_00h59_wat": int((orders_final["order_ts"].dt.hour == 0).sum())}
    late = gw[gw["is_late"]]
    reg["D10"] = {"name": "Late-arriving settlements (3 to 7 days after order)", "count": int(len(late)),
                  "pct_of_settlements": round(100 * len(late) / n_gw, 2), "order_refs": sorted(late["order_ref"].tolist())}
    reg["D12"] = {"name": "Schema drift", "detail": "column amount renamed amount_ngn in files dated 2026-07-01 and later (UTC date of settled_at)"}
    a_rows = orders_final.set_index("order_id")
    reg["D9a"] = {"name": "Paid in System A, no gateway settlement", "count": int(len(d9a_ids)),
                  "pct_of_orders": round(100 * len(d9a_ids) / N, 2), "order_ids": ids_list(d9a_ids),
                  "naira_value": round(float(true_total.loc[d9a_ids].sum()), 2)}
    ghost_all = gw[gw["is_ghost"]]
    reg["D9b"] = {"name": "Ghost payments (gateway row, no order)", "count": int(len(ghost_all)),
                  "pct_of_settlements": round(100 * len(ghost_all) / n_gw, 2),
                  "order_refs": sorted(ghost_all["order_ref"].tolist()),
                  "gross_naira": round(float(ghost_all["amount"].sum()), 2),
                  "net_naira_after_fees": round(float((ghost_all["amount"] - ghost_all["fee"]).sum()), 2)}
    d9c_rows = gw[gw["d9c_kind"] != ""].copy()
    d9c_rows["true_total"] = true_total.loc[d9c_rows["order_id"]].to_numpy()
    reg["D9c"] = {"name": "Amount mismatch", "count": int(len(d9c_rows)),
                  "pct_of_orders": round(100 * len(d9c_rows) / N, 2),
                  "kinds": d9c_rows["d9c_kind"].value_counts().to_dict(),
                  "order_ids": ids_list(d9c_rows["order_id"]),
                  "absolute_amount_difference_naira": round(float((d9c_rows["true_total"] - d9c_rows["amount"]).abs().sum()), 2),
                  "net_amount_difference_naira": round(float((d9c_rows["true_total"] - d9c_rows["amount"]).sum()), 2)}
    reg["D9d"] = {"name": "Conflicting status", "count": int(len(d9d_paid_ids) + len(d9d_ref_ids)),
                  "pct_of_orders": round(100 * (len(d9d_paid_ids) + len(d9d_ref_ids)) / N, 2),
                  "system_a_paid_gateway_refunded": ids_list(d9d_paid_ids),
                  "system_a_refunded_gateway_completed": ids_list(d9d_ref_ids),
                  "naira_value": round(float(true_total.loc[np.concatenate([d9d_paid_ids, d9d_ref_ids])].sum()), 2)}
    dup_ids = dup_rows["order_id"].to_numpy()
    reg["D8"] = {"name": "Duplicate load into the warehouse fact table", "batch_id": "run_2026-06-14",
                 "duplicated_orders": int(len(dup_ids)), "order_ids": ids_list(dup_ids),
                 "duplicated_naira_value_all_statuses": round(float(dup_rows["order_total"].fillna(0).sum()), 2),
                 "duplicated_naira_value_counted_as_revenue": round(dup_extra, 2),
                 "detail": "runs for 12 and 13 June were skipped; the 14 June run loaded all three days, timed out, and the retry loaded them again."}
    reg["D11"] = {"name": "Anomalies",
                  "volume_drop": {"date": "2026-08-09", "orders_in_system_a": int(len(aug9_rows)),
                                  "orders_loaded_to_warehouse": int(keep_n),
                                  "pct_missing": round(100 * (1 - keep_n / max(len(aug9_rows), 1)), 1),
                                  "missing_order_ids": ids_list(dropped_ids),
                                  "note": "the drop is in the WAREHOUSE; System A and the gateway still hold the full day"},
                  "test_orders": {"count": int(len(test_ids)), "order_ids": ids_list(test_ids), "amount_each": 9_999_999,
                                  "note": "they also have no gateway settlement"}}
    reg["headline"] = {
        "dashboard_revenue_naira": round(dashboard_total, 2),
        "dashboard_revenue_definition": "SUM(order_total) in warehouse.fct_orders where status IN ('paid','refunded') (view warehouse.v_revenue_daily)",
        "bank_settled_naira": round(bank_net, 2),
        "bank_settled_definition": "SUM(amount - fee) over gateway rows with status 'completed', true numeric amounts, all files",
        "gap_naira": round(dashboard_total - bank_net, 2),
    }
    reg["bridge_reference"] = {
        "note": "Each order is attributed to ONE primary cause (priority order), so your split may differ slightly. The steps sum exactly to the gap.",
        "steps_naira": {k: round(float(v), 2) for k, v in sorted(bridge.items())},
        "sum_of_steps": round(float(sum(bridge.values())), 2),
    }

    return {
        "orders": orders_final, "order_items": items, "payments": payments, "refunds": refunds,
        "gateway": gw, "fct_orders": fct, "load_log": load_log,
    }


# ----------------------------------------------------------------------------
# Writers
# ----------------------------------------------------------------------------
def write_gateway_files(gw: pd.DataFrame, out_dir: Path) -> int:
    out_dir.mkdir(parents=True, exist_ok=True)
    for f in out_dir.glob("gateway_settlement_*.csv"):
        f.unlink()
    df = gw.copy()
    df["file_date"] = df["settled_at"].dt.date
    amt_num = df["amount"].map(lambda x: f"{x:.2f}")
    amt_txt = df["amount"].map(lambda x: f"\u20a6{x:,.2f}")
    df["amount_out"] = np.where(df["amount_is_text"], amt_txt, amt_num)
    df["fee_out"] = df["fee"].map(lambda x: f"{x:.2f}")
    df["settled_out"] = df["settled_at"].dt.strftime("%Y-%m-%d %H:%M:%S")
    n_files = 0
    for d, g in df.groupby("file_date"):
        col = "amount_ngn" if d >= date(2026, 7, 1) else "amount"
        out = pd.DataFrame({"gateway_ref": g["gateway_ref"], "order_ref": g["order_ref"], col: g["amount_out"],
                            "fee": g["fee_out"], "currency": "NGN", "status": g["gw_status"],
                            "settled_at": g["settled_out"]})
        out.to_csv(out_dir / f"gateway_settlement_{d.strftime('%Y%m%d')}.csv", index=False, encoding="utf-8")
        n_files += 1
    return n_files


DDL = """
DROP SCHEMA IF EXISTS warehouse CASCADE;
DROP TABLE IF EXISTS public.refunds, public.payments, public.order_items, public.orders,
                     public.products, public.customers CASCADE;
CREATE SCHEMA warehouse;

CREATE TABLE public.customers (
    customer_id   integer PRIMARY KEY,
    full_name     text,
    email         text,
    phone         text,
    state         text,
    signup_date   date
);
CREATE TABLE public.products (
    product_id    integer PRIMARY KEY,
    sku           text,
    product_name  text,
    category      text,
    unit_price    numeric(14,2)
);
CREATE TABLE public.orders (
    order_id      integer PRIMARY KEY,
    order_ref     text,
    customer_id   integer,
    order_ts      timestamp,
    order_date    date,
    subtotal      numeric(14,2),
    vat_amount    numeric(14,2),
    order_total   numeric(14,2),
    status        text
);
CREATE TABLE public.order_items (
    order_item_id integer PRIMARY KEY,
    order_id      integer,
    product_id    integer,
    quantity      integer,
    unit_price    numeric(14,2),
    line_total    numeric(14,2)
);
CREATE TABLE public.payments (
    payment_id     integer PRIMARY KEY,
    order_id       integer,
    gateway_ref    text,
    payment_method text,
    amount         numeric(14,2),
    status         text,
    paid_at        timestamp
);
CREATE TABLE public.refunds (
    refund_id     integer PRIMARY KEY,
    order_id      integer,
    refund_amount numeric(14,2),
    refund_reason text,
    refunded_at   timestamp,
    status        text
);
CREATE TABLE warehouse.fct_orders (
    order_id      integer,
    order_ref     text,
    customer_id   integer,
    order_ts      timestamp,
    order_date    date,
    subtotal      numeric(14,2),
    vat_amount    numeric(14,2),
    order_total   numeric(14,2),
    status        text,
    batch_id      text,
    batch_date    date,
    load_attempt  integer,
    loaded_at     timestamp
);
CREATE TABLE warehouse.load_log (
    log_id        integer,
    batch_id      text,
    batch_date    date,
    load_attempt  integer,
    started_at    timestamp,
    finished_at   timestamp,
    status        text,
    rows_loaded   integer,
    message       text
);
"""

POST_LOAD = """
CREATE INDEX ix_orders_customer      ON public.orders(customer_id);
CREATE INDEX ix_orders_ref           ON public.orders(order_ref);
CREATE INDEX ix_items_order          ON public.order_items(order_id);
CREATE INDEX ix_payments_order       ON public.payments(order_id);
CREATE INDEX ix_refunds_order        ON public.refunds(order_id);
CREATE INDEX ix_fct_orders_order     ON warehouse.fct_orders(order_id);
CREATE VIEW warehouse.v_revenue_daily AS
    SELECT order_date, COUNT(*) AS orders, SUM(order_total) AS revenue
    FROM warehouse.fct_orders
    WHERE status IN ('paid', 'refunded')
    GROUP BY order_date;
COMMENT ON TABLE  public.orders IS 'System A. order_ts is West Africa Time (UTC+1). No foreign keys are enforced by the source application.';
COMMENT ON VIEW   warehouse.v_revenue_daily IS 'What the Revenue dashboard reads.';
"""


def load_postgres(db_url: str, tables: dict) -> None:
    from sqlalchemy import create_engine  # imported lazily so --skip-db needs no DB libraries

    engine = create_engine(db_url)
    raw = engine.raw_connection()
    try:
        cur = raw.cursor()
        cur.execute(DDL)
        raw.commit()
        for name, df in tables.items():
            buf = io.StringIO()
            df.to_csv(buf, index=False, header=False, na_rep="")
            buf.seek(0)
            cols = ", ".join(df.columns)
            cur.copy_expert(f"COPY {name} ({cols}) FROM STDIN WITH (FORMAT csv, NULL '')", buf)
            log(f"  loaded {name}: {len(df):,} rows")
        cur.execute(POST_LOAD)
        raw.commit()
    finally:
        raw.close()


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------
def main() -> int:
    ap = argparse.ArgumentParser(description="KoboMart data generator (DQ-4)")
    ap.add_argument("--out-dir", default=None, help="project root (default: parent of this script's folder)")
    ap.add_argument("--db-url", default=os.environ.get("DATABASE_URL", "postgresql+psycopg2://postgres:postgres@localhost:5432/kobomart"))
    ap.add_argument("--skip-db", action="store_true", help="do not load PostgreSQL")
    ap.add_argument("--dump-csv", action="store_true", help="also write System A and warehouse tables as CSV")
    ap.add_argument("--scale", type=float, default=1.0, help="row-count multiplier (1.0 = spec)")
    ap.add_argument("--seed", type=int, default=SEED)
    args = ap.parse_args()

    random.seed(args.seed)
    rng = np.random.default_rng(args.seed)
    root = Path(args.out_dir) if args.out_dir else Path(__file__).resolve().parent.parent
    raw_dir = root / "data_raw"
    reg_path = root / "data_generation" / "defect_registry.json"
    raw_dir.mkdir(parents=True, exist_ok=True)
    reg_path.parent.mkdir(parents=True, exist_ok=True)
    reg: dict = {}

    log("building customers and CRM")
    factory = PersonFactory(rng)
    customers_full = build_customers(rng, int(round(N_CUSTOMERS * args.scale)), factory, reg)
    crm = build_crm(rng, customers_full, factory, reg)
    log("building products")
    products = build_products(rng, max(60, int(round(N_PRODUCTS * args.scale))))
    log("building orders, items, payments, refunds, gateway rows, warehouse")
    w = build_world(rng, args.scale, customers_full, products, reg)

    customers = customers_full[["customer_id", "full_name", "email", "phone", "state", "signup_date"]]
    tables = {
        "public.customers": customers, "public.products": products, "public.orders": w["orders"],
        "public.order_items": w["order_items"], "public.payments": w["payments"], "public.refunds": w["refunds"],
        "warehouse.fct_orders": w["fct_orders"], "warehouse.load_log": w["load_log"],
    }

    log("writing System B gateway files")
    n_files = write_gateway_files(w["gateway"], raw_dir / "gateway")
    log(f"  {n_files} daily files, {len(w['gateway']):,} rows")
    log("writing System C CRM export")
    crm.to_excel(raw_dir / "crm_export.xlsx", index=False, sheet_name="crm", engine="openpyxl")

    if args.dump_csv:
        d = raw_dir / "system_a_csv"
        d.mkdir(exist_ok=True)
        for name, df in tables.items():
            df.to_csv(d / f"{name.replace('.', '__')}.csv", index=False)
        log(f"  CSV dumps in {d}")

    reg["meta"] = {"seed": args.seed, "scale": args.scale, "period": [str(START), str(END)],
                   "generated_at": datetime.now().isoformat(timespec="seconds"),
                   "row_counts": {k: int(len(v)) for k, v in tables.items()} | {"crm_export": int(len(crm)),
                                                                                  "gateway_rows": int(len(w["gateway"])),
                                                                                  "gateway_files": n_files}}
    with open(reg_path, "w", encoding="utf-8") as f:
        json.dump(reg, f, indent=1, default=py, ensure_ascii=False)
    log(f"answer key written to {reg_path.relative_to(root)}  (do not open until DQ-15)")

    if not args.skip_db:
        log("loading PostgreSQL")
        load_postgres(args.db_url, tables)

    print("\nRow counts (spec target in brackets, at --scale 1.0)")
    spec = {"public.customers": 20000, "public.products": 500, "public.orders": 100000,
            "public.order_items": 250000, "public.payments": 100000, "public.refunds": 3000}
    for k, df in tables.items():
        tgt = f"  [{spec[k]:,}]" if k in spec else ""
        print(f"  {k:<24}{len(df):>10,}{tgt}")
    print(f"  {'crm_export.xlsx':<24}{len(crm):>10,}")
    print(f"  {'gateway rows':<24}{len(w['gateway']):>10,}   in {n_files} files")
    return 0


if __name__ == "__main__":
    sys.exit(main())
