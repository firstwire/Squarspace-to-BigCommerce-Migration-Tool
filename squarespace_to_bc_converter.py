"""
Squarespace -> BC CSV Converter  v1.0
=======================================
Converts Squarespace Commerce data (product/customer/order exports) into
BigCommerce-ready import CSVs.

  Products  -> bigcommerce_products.csv       (BC Admin -> Products -> Import -> Bulk CSV)
  Customers -> bigcommerce_customers.csv      (BC Admin -> Customers -> Import)
  Orders    -> bigcommerce_orders.csv         (matches BigCommerce's native order export format)

NOTES ON SQUARESPACE'S EXPORT FORMATS:
  - Orders (Commerce > Orders > Export): Squarespace's order export closely
    mirrors Shopify's own order CSV format (same "Lineitem name/sku/price/
    quantity", "Billing Name/Address1/City", "Financial Status" style
    columns, repeated rows per line item under the same Order ID) -- this
    converter's order handling leans on that similarity.
  - Products (Commerce > Inventory > Export) and Customer data vary more
    by store setup, so those use wide column matching with clear
    diagnostics if something doesn't match, the same approach used in the
    OpenCart and Magento converters in this suite.
  - Squarespace doesn't have as prominent a persistent "customer account"
    concept as Shopify -- if you don't have a dedicated customer export,
    a customer list can often be built from unique billing emails in the
    orders export instead (not automated by this script, since that
    conflates two different data sources).

REQUIREMENTS:
  pip install pandas openpyxl

ORDERS NOTE:
  BigCommerce has no native CSV order import (only export). This script's
  bigcommerce_orders.csv is built to match BigCommerce's own native order
  EXPORT format exactly -- ready for whichever import path you use.

USAGE:
  python squarespace_to_bc_converter.py

  Drop your Squarespace export files into an "input" folder next to this
  script and the tool finds them automatically:

    Squarespace-to-Bc/
        squarespace_to_bc_converter.py
        input/
            squarespace_products.csv
            squarespace_customers.csv
            squarespace_orders.csv

  Any file names are accepted as long as they contain "product", "customer",
  or "order" (case-insensitive). If a category isn't found in input/, the
  tool falls back to prompting for a path.
"""

import os
import re
import csv
import sys
import json
import glob
import argparse
import pandas as pd
from datetime import datetime

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
INPUT_DIR = os.path.join(SCRIPT_DIR, "input")
OUTPUT_DIR = os.path.join(SCRIPT_DIR, "bigcommerce_output")

MAX_IMAGE_COLUMNS = 10  # BigCommerce native bulk import supports 1..10 image columns

INPUT_KEYWORDS = {
    "products": ["product"],
    "customers": ["customer"],
    "orders": ["order"],
}

PRODUCT_BASE_HEADERS = [
    "Item Type", "Product Name", "Product Code/SKU", "Brand Name",
    "Product Description", "Price", "Product Weight",
    "Current Stock Level", "Allow Purchases?",
    "Product Visible?", "Product Availability", "Category", "Search Keywords",
    "Page Title", "Meta Keywords", "Meta Description",
]
# Track Inventory and Product URL deliberately omitted -- see the Shopify
# converter's identical comment. Two guessed values for Track Inventory
# both failed on a real import, and Product URL failed whether blank or
# guessed. Both columns are left out entirely so BigCommerce applies its
# own defaults instead of us guessing a third wrong value.

CUSTOMER_HEADERS = [
    "First Name", "Last Name", "Email", "Phone", "Company",
    "Accepts Marketing", "Customer Group", "Notes",
]
# Address fields deliberately omitted -- see the Shopify converter's
# identical comment for why. Confirmed against a real 100-row import: every
# address-bearing row failed with "Invalid Address Country" regardless of
# country format (ISO-2 code and full name both tried), while every
# address-less row succeeded, with zero exceptions. Addresses go to a
# companion file instead, using clear, human-readable column names --
# meant for a bulk-import app of your choice from BigCommerce's App
# Marketplace (Data Transfer/Migration Services category), since
# BigCommerce itself has no address importer. Most such apps include a
# column-mapping step during import, so exact header names aren't critical.
CUSTOMER_ADDRESS_HEADERS = [
    "Customer Email", "First Name", "Last Name", "Company",
    "Address Line 1", "Address Line 2", "City", "State", "Zip", "Country", "Phone",
]

# Generic, human-readable header names -- NOT verified against any
# specific app's official template, since BigCommerce has no first-party
# order importer and no single de-facto third-party standard the way
# Shopify has Matrixify (which does NOT have a BigCommerce version,
# confirmed by searching BigCommerce's own App Marketplace). Whichever
# bulk-import app you choose, its import screen will most likely let you
# manually map columns to its own fields, so an imperfect header-name
# match still works with a one-time manual mapping step.
ORDER_HEADERS = [
    "Order ID", "Customer ID", "Customer Name", "Customer Email", "Customer Phone",
    "Order Date", "Order Status", "Subtotal (inc tax)", "Subtotal (ex tax)", "Tax Total",
    "Shipping Cost (inc tax)", "Shipping Cost (ex tax)", "Ship Method",
    "Handling Cost (inc tax)", "Handling Cost (ex tax)", "Order Total (inc tax)",
    "Order Total (ex tax)", "Payment Method", "Total Quantity", "Total Shipped",
    "Date Shipped", "Order Currency Code", "Exchange Rate", "Order Notes",
    "Customer Message", "Billing First Name", "Billing Last Name", "Billing Company",
    "Billing Street 1", "Billing Street 2", "Billing Suburb", "Billing State",
    "Billing Zip", "Billing Country", "Billing Phone", "Billing Email",
    "Billing Accounts Email Address", "Shipping First Name", "Shipping Last Name",
    "Shipping Company", "Shipping Street 1", "Shipping Street 2", "Shipping Suburb",
    "Shipping State", "Shipping Zip", "Shipping Country", "Shipping Phone",
    "Shipping Email", "Shipping Accounts Email Address", "Product Details",
    "Store Credit Redeemed", "Gift Certificate Amount Redeemed", "Gift Certificate Code",
    "Gift Certificate Expiration Date", "Coupon Details", "Refund Amount", "Fee Details",
]  # 57 columns -- BigCommerce's own native order EXPORT format, verified
   # directly against a real orders-2026-07-20.csv export from a live store.
   # One row per order (not per line item) -- line items are packed into the
   # "Product Details" field as a pipe-delimited list, matching BigCommerce's
   # own convention exactly. Fields BigCommerce tracks that OpenCart has no
   # equivalent for (Handling Cost, Store Credit, Gift Certificates, Coupon
   # Details, Fee Details) are left blank/zeroed rather than fabricated.


# ═══════════════════════════════════════════════════════════════
# UTILITIES  (identical to the Shopify -> BC converter)
# ═══════════════════════════════════════════════════════════════

def log(msg, level="INFO"):
    tag = {"INFO": "i ", "OK": "OK", "WARN": "! ", "ERROR": "X ", "STEP": ">>"}
    print("  [{}]  {}".format(tag.get(level, "  "), msg))


def ensure_output_dir():
    try:
        os.makedirs(OUTPUT_DIR, exist_ok=True)
        return True
    except Exception as e:
        log("Cannot create output folder: {}".format(e), "ERROR")
        return False


def write_csv(rows, headers, filename):
    if not ensure_output_dir():
        return
    path = os.path.join(OUTPUT_DIR, filename)
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        csv.writer(f, quoting=csv.QUOTE_ALL).writerows([headers] + rows)
    log("Saved -> {}  ({:,} bytes)".format(path, os.path.getsize(path)), "OK")


def read_file(path):
    """
    dtype=str is forced on every read. Without it, pandas auto-infers
    numeric types for any column that looks all-numeric -- which silently
    strips leading zeros from SKUs, UPCs, and barcodes (e.g. "00123"
    becomes "123"), a real and common data-corruption risk in retail data.
    Reading everything as string and doing our own float()/int() parsing
    only where actually needed (price, weight, quantity) avoids this
    entirely, while pd.isna() still correctly detects genuinely blank
    cells (confirmed: dtype=str does not turn blanks into the literal
    string "nan").
    """
    ext = os.path.splitext(path)[1].lower()
    try:
        if ext == ".csv":
            try:
                return pd.read_csv(path, encoding="utf-8", dtype=str)
            except UnicodeDecodeError:
                return pd.read_csv(path, encoding="latin-1", dtype=str)
        elif ext in (".xlsx", ".xlsm"):
            return pd.read_excel(path, engine="openpyxl", dtype=str)
        elif ext == ".xls":
            return pd.read_excel(path, engine="xlrd", dtype=str)
        elif ext == ".sql":
            log("A raw .sql dump was provided -- this script reads CSV/XLSX only. "
                "Export the table with a SELECT ... INTO OUTFILE or phpMyAdmin's "
                "CSV export instead.", "ERROR")
            return None
        else:
            log("Unsupported file type: {}".format(ext), "ERROR")
            return None
    except Exception as e:
        log("Cannot read {}: {}".format(os.path.basename(path), e), "ERROR")
        return None


def sv(val, default=""):
    """
    Safe string -- returns default for NaN/None/blank. Also strips the
    trailing ".0" pandas silently adds to whole numbers whenever a numeric
    column (zip codes, order IDs, etc.) contains any blank/NaN values
    elsewhere, which upgrades the whole column to float64.
    """
    try:
        if val is None: return default
        if isinstance(val, float):
            if pd.isna(val): return default
            if val == int(val): return str(int(val))
        s = str(val).strip()
        return s if s.lower() not in ("nan", "none", "") else default
    except Exception:
        return default


def sfloat(val, default=""):
    try:
        if val is None or (isinstance(val, float) and pd.isna(val)): return default
        f = float(val)
        return "{:.2f}".format(f) if f > 0 else default
    except Exception:
        return default


def sint(val, default=0):
    try:
        if val is None or (isinstance(val, float) and pd.isna(val)): return default
        return int(float(val))
    except Exception:
        return default


def find_col(df, candidates):
    """
    Case-insensitive, whitespace-tolerant column matching against a list
    of candidates -- deliberately wide for Squarespace since there's no
    single canonical export format to target.
    """
    normalized = {str(c).strip().lower(): c for c in df.columns}
    for cand in candidates:
        key = cand.strip().lower()
        if key in normalized:
            return normalized[key]
    return None


def gv(row, col, default=""):
    if col is None: return default
    return sv(row.get(col, default), default)


def gn(row, col, default=""):
    if col is None: return default
    return sfloat(row.get(col, None), default)


def clean_phone(phone):
    if not phone: return ""
    d = re.sub(r"[^\d+]", "", str(phone))
    if d and not d.startswith("+"):
        d = "+1" + d if len(d) == 10 else "+" + d
    return d


COUNTRY_NAMES = {
    "afghanistan": "AF", "albania": "AL", "algeria": "DZ", "andorra": "AD",
    "angola": "AO", "argentina": "AR", "armenia": "AM", "australia": "AU",
    "austria": "AT", "azerbaijan": "AZ", "bahamas": "BS", "bahrain": "BH",
    "bangladesh": "BD", "belarus": "BY", "belgium": "BE", "belize": "BZ",
    "benin": "BJ", "bhutan": "BT", "bolivia": "BO",
    "bosnia and herzegovina": "BA", "botswana": "BW", "brazil": "BR",
    "brunei": "BN", "bulgaria": "BG", "burkina faso": "BF", "burundi": "BI",
    "cambodia": "KH", "cameroon": "CM", "canada": "CA", "chad": "TD",
    "chile": "CL", "china": "CN", "colombia": "CO", "costa rica": "CR",
    "croatia": "HR", "cuba": "CU", "cyprus": "CY", "czech republic": "CZ",
    "czechia": "CZ", "denmark": "DK", "dominican republic": "DO",
    "ecuador": "EC", "egypt": "EG", "el salvador": "SV", "estonia": "EE",
    "ethiopia": "ET", "fiji": "FJ", "finland": "FI", "france": "FR",
    "georgia": "GE", "germany": "DE", "ghana": "GH", "greece": "GR",
    "guatemala": "GT", "guyana": "GY", "haiti": "HT", "honduras": "HN",
    "hong kong": "HK", "hungary": "HU", "iceland": "IS", "india": "IN",
    "indonesia": "ID", "iran": "IR", "iraq": "IQ", "ireland": "IE",
    "israel": "IL", "italy": "IT", "jamaica": "JM", "japan": "JP",
    "jordan": "JO", "kazakhstan": "KZ", "kenya": "KE", "kuwait": "KW",
    "kyrgyzstan": "KG", "laos": "LA", "latvia": "LV", "lebanon": "LB",
    "liberia": "LR", "libya": "LY", "liechtenstein": "LI", "lithuania": "LT",
    "luxembourg": "LU", "macau": "MO", "madagascar": "MG", "malawi": "MW",
    "malaysia": "MY", "maldives": "MV", "mali": "ML", "malta": "MT",
    "mauritius": "MU", "mexico": "MX", "moldova": "MD", "monaco": "MC",
    "mongolia": "MN", "montenegro": "ME", "morocco": "MA",
    "mozambique": "MZ", "myanmar": "MM", "namibia": "NA", "nepal": "NP",
    "netherlands": "NL", "new zealand": "NZ", "nicaragua": "NI",
    "niger": "NE", "nigeria": "NG", "north korea": "KP",
    "north macedonia": "MK", "norway": "NO", "oman": "OM", "pakistan": "PK",
    "palestine": "PS", "panama": "PA", "papua new guinea": "PG",
    "paraguay": "PY", "peru": "PE", "philippines": "PH", "poland": "PL",
    "portugal": "PT", "qatar": "QA", "romania": "RO", "russia": "RU",
    "rwanda": "RW", "saudi arabia": "SA", "senegal": "SN", "serbia": "RS",
    "singapore": "SG", "slovakia": "SK", "slovenia": "SI", "somalia": "SO",
    "south africa": "ZA", "south korea": "KR", "korea, south": "KR",
    "south sudan": "SS", "spain": "ES", "sri lanka": "LK", "sudan": "SD",
    "suriname": "SR", "sweden": "SE", "switzerland": "CH", "syria": "SY",
    "taiwan": "TW", "tajikistan": "TJ", "tanzania": "TZ", "thailand": "TH",
    "togo": "TG", "trinidad and tobago": "TT", "tunisia": "TN",
    "turkey": "TR", "turkmenistan": "TM", "uganda": "UG", "ukraine": "UA",
    "united arab emirates": "AE", "uae": "AE", "united kingdom": "GB",
    "uk": "GB", "united states": "US", "usa": "US", "uruguay": "UY",
    "uzbekistan": "UZ", "venezuela": "VE", "vietnam": "VN", "yemen": "YE",
    "zambia": "ZM", "zimbabwe": "ZW",
}


def normalize_country(raw, default="US"):
    """
    Maps a country name or code to its ISO-2 code. Only two safe shortcuts
    are taken: an already-2-letter input is assumed to already be a valid
    ISO-2 code, and anything else is looked up in COUNTRY_NAMES. There is
    deliberately NO "first two letters" fallback -- that produced silently
    wrong codes for any country not in the table (e.g. "Japan" -> "JA"
    instead of the correct "JP"). An unmatched country name now returns
    the default rather than guessing wrong.
    """
    cc = sv(raw, default).strip()
    if not cc: return default
    if len(cc) == 2:
        return cc.upper()
    match = COUNTRY_NAMES.get(cc.lower())
    return match if match else default


# Reverse of COUNTRY_NAMES (code -> canonical full name). BigCommerce's
# Customer Import validates the Country field against full country names
# whenever a customer has a real address -- an ISO-2 code like "IN" or "US"
# is rejected with "Invalid Address Country" for every such row. Confirmed
# against a real import: all 100 rows had a full address and all 100 were
# rejected on this exact field.
COUNTRY_CODE_TO_NAME = {}
for _name, _code in COUNTRY_NAMES.items():
    if _code not in COUNTRY_CODE_TO_NAME or len(_name) > len(COUNTRY_CODE_TO_NAME[_code]):
        COUNTRY_CODE_TO_NAME[_code] = _name.title()
COUNTRY_CODE_TO_NAME.update({
    "US": "United States", "GB": "United Kingdom", "AE": "United Arab Emirates",
    "KR": "South Korea", "CZ": "Czech Republic",
})


def country_code_to_full_name(code):
    if not code:
        return ""
    return COUNTRY_CODE_TO_NAME.get(code.upper(), code)


# ─────────────────────────────────────────────────────────────
# Squarespace's order export uses the same Financial Status / Fulfillment
# Status model as Shopify's own export (Squarespace's order CSV format
# closely mirrors Shopify's). Every status string uses BigCommerce's real
# sentence-case convention (confirmed against a real order export:
# "Awaiting payment", "Awaiting fulfillment", NOT Title Case).
# ─────────────────────────────────────────────────────────────
def map_order_status(financial_status, fulfillment_status, fulfillment_known=True):
    """
    fulfillment_known=False means the source has no fulfillment field at
    all, as opposed to it being present but genuinely blank. A paid order
    with NO fulfillment data is a historical order being migrated in after
    the fact, which should land as "Completed" rather than "Awaiting
    fulfillment" (which implies action is still needed on a new order).
    """
    fs = (financial_status or "").lower()
    ffs = (fulfillment_status or "").lower()

    if fs == "voided": return "Cancelled"
    if fs == "refunded": return "Refunded"
    if fs == "partially_refunded": return "Partially refunded"
    if fs == "pending": return "Pending"
    if fs in ("authorized", "partially_paid"): return "Awaiting payment"
    if fs == "paid":
        if not fulfillment_known:
            return "Completed"
        if ffs == "fulfilled": return "Completed"
        if ffs == "partial": return "Partially shipped"
        if ffs == "restocked": return "Refunded"
        return "Awaiting fulfillment"
    return "Manual verification required"


def format_order_date(raw):
    """BigCommerce's own order export uses DD/MM/YYYY (confirmed against a
    real export, e.g. "20/07/2026"), not an ISO timestamp."""
    try:
        return pd.to_datetime(raw, utc=True).strftime("%d/%m/%Y")
    except Exception:
        return sv(raw)


def money(val, decimals=2, default="0.00"):
    """Fixed-decimal money formatting matching BigCommerce's own export
    (most money fields use 2 decimals; Exchange Rate uses 10)."""
    try:
        if val is None or (isinstance(val, float) and pd.isna(val)):
            return default
        return "{:.{prec}f}".format(float(val), prec=decimals)
    except Exception:
        return default


def build_product_details(line_items):
    """
    Packs every line item into BigCommerce's own single-field convention
    for "Product Details" -- confirmed against a real export: items
    separated by "|", each a comma-separated "Field: Value" list in this
    exact order/wording: Product ID, Product Qty, Product SKU, Product
    Name, Product Weight, Product Variation Details, Product Unit Price,
    Product Total Price.
    """
    parts = []
    for li in line_items:
        qty = li.get("qty", 1) or 1
        unit_price = li.get("price", "") or "0.00"
        try:
            total_price = "{:.2f}".format(float(unit_price) * float(qty))
        except Exception:
            total_price = unit_price
        parts.append(
            "Product ID: {}, Product Qty: {}, Product SKU: {}, Product Name: {}, "
            "Product Weight: {}, Product Variation Details: {}, Product Unit Price: {}, "
            "Product Total Price: {}".format(
                li.get("id", ""), qty, li.get("sku", ""), li.get("name", ""),
                li.get("weight", "0.0000"), li.get("variation", ""),
                money(unit_price), total_price,
            )
        )
    return "|".join(parts)


def find_input_file(category):
    if not os.path.isdir(INPUT_DIR):
        return None
    candidates = []
    for ext in ("*.csv", "*.xlsx", "*.xlsm", "*.xls"):
        candidates.extend(glob.glob(os.path.join(INPUT_DIR, ext)))
    keywords = INPUT_KEYWORDS[category]
    for path in sorted(candidates):
        fname = os.path.basename(path).lower()
        if any(kw in fname for kw in keywords):
            return path
    return None


def resolve_input_path(category, prompt_label):
    auto_path = find_input_file(category)
    if auto_path:
        log("Found in input/ -> {}".format(os.path.basename(auto_path)), "OK")
        return auto_path
    path = input("  {} (Enter to skip):\n  > ".format(prompt_label)).strip().strip('"\'')
    return path or None





# Squarespace's Commerce product export (Commerce > Inventory > Export)
# includes up to 3 option name/value pairs directly as columns on each
# variant row (Option Name 1/Option Value 1, Option Name 2/Option Value 2,
# etc.), repeated under the same Product ID for each variant -- similar in
# spirit to Shopify's Option1/Option2 columns. BigCommerce's bulk import
# only supports one option set per product via dynamic columns (same
# constraint as the other converters in this suite), so only the FIRST
# option name/value pair found is used if a product has more than one.
# ═══════════════════════════════════════════════════════════════

def convert_products(input_path):
    log("Reading: {}".format(os.path.basename(input_path)), "STEP")
    df = read_file(input_path)
    if df is None: return

    log("Loaded {} rows | {} columns".format(len(df), len(df.columns)))
    print()

    c_id      = find_col(df, ["Product ID", "product_id", "id", "Handle", "handle"])
    c_name    = find_col(df, ["Product Name", "name", "Name", "Title", "title"])
    c_sku     = find_col(df, ["SKU", "sku"])
    c_desc    = find_col(df, ["Description", "description"])
    c_price   = find_col(df, ["Price", "price", "Sale Price"])
    c_qty     = find_col(df, ["Stock", "stock", "Quantity", "quantity", "Inventory", "inventory"])
    c_weight  = find_col(df, ["Weight", "weight"])
    c_visible = find_col(df, ["Visible", "visible", "Status", "status"])
    c_categories = find_col(df, ["Categories", "categories", "Category"])
    c_tags    = find_col(df, ["Tags", "tags"])
    c_seo_title = find_col(df, ["SEO Title", "seo_title"])
    c_seo_desc  = find_col(df, ["SEO Description", "seo_description"])
    c_opt1_name = find_col(df, ["Option Name 1", "option_name_1", "Option1 Name", "option1_name"])
    c_opt1_val  = find_col(df, ["Option Value 1", "option_value_1", "Option1 Value", "option1_value"])
    c_vendor    = find_col(df, ["Vendor", "vendor", "Brand", "Brand Name", "brand_name"])

    if c_name is None:
        log("Cannot find a product 'name' column -- is this a Squarespace product export?", "ERROR")
        return

    missing = [label for label, col in [
        ("SKU", c_sku), ("price", c_price), ("stock/quantity", c_qty),
    ] if col is None]
    if missing:
        log("Could not match these expected fields: {}".format(", ".join(missing)), "WARN")
        log("Actual columns in this file: {}".format(list(df.columns)), "WARN")
        log("Affected fields will be blank in the output.", "WARN")

    has_options = c_opt1_name is not None and c_opt1_val is not None
    group_key = c_id or c_name
    if has_options:
        df[group_key] = df[group_key].ffill()

    headers = PRODUCT_BASE_HEADERS + (["Option Set", "Option Set Align", "Option Name", "Option Value"] if has_options else [])
    all_rows = []
    row_group_ids = []  # parallel to all_rows -- which product group each row belongs to
    converted = 0
    skipped = 0

    groups = list(df.groupby(group_key, sort=False)) if has_options else [(None, df.iloc[[i]]) for i in range(len(df))]

    for group_index, (key, grp) in enumerate(groups):
        master = grp.iloc[0]
        name = gv(master, c_name)
        if not name:
            skipped += 1
            continue

        vis_val = gv(master, c_visible, "1")
        visible = vis_val.lower() in ("1", "true", "yes", "y")

        base_row = [
            "Product", name, gv(master, c_sku) or "SQSP-{}".format(converted),
            gv(master, c_vendor), gv(master, c_desc),
            gn(master, c_price, "0.00"), gn(master, c_weight, "0"),
            sint(master.get(c_qty) if c_qty else None),
            "Y" if visible else "N", "Y" if visible else "N",
            "available" if visible else "disabled",
            gv(master, c_categories), gv(master, c_tags),
            gv(master, c_seo_title) or name, "", gv(master, c_seo_desc),
        ]
        assert len(base_row) == len(PRODUCT_BASE_HEADERS), \
            "Product base row column count drifted from PRODUCT_BASE_HEADERS"

        if has_options:
            opt_rows = grp[grp[c_opt1_val].apply(lambda v: bool(sv(v)))]
            option_name = gv(opt_rows.iloc[0], c_opt1_name) if len(opt_rows) else ""
            all_rows.append(base_row + [option_name, "Right" if option_name else "", "", ""])
            row_group_ids.append(group_index)
            for _, orow in opt_rows.iterrows():
                sku_base = ["" for _ in PRODUCT_BASE_HEADERS]
                sku_base[PRODUCT_BASE_HEADERS.index("Item Type")] = "SKU"
                sku_base[PRODUCT_BASE_HEADERS.index("Product Code/SKU")] = gv(orow, c_sku) or ""
                sku_base[PRODUCT_BASE_HEADERS.index("Price")] = gn(orow, c_price) or gn(master, c_price, "0.00")
                assert len(sku_base) == len(PRODUCT_BASE_HEADERS), \
                    "SKU row base column count drifted from PRODUCT_BASE_HEADERS"
                all_rows.append(sku_base + ["", "", gv(orow, c_opt1_name), gv(orow, c_opt1_val)])
                row_group_ids.append(group_index)
        else:
            all_rows.append(base_row)
            row_group_ids.append(group_index)

        converted += 1

    # A product's own "Product" summary row commonly shares its SKU with its
    # own first variant row (Squarespace repeats the first variant's data on
    # the header row) -- that is NOT a real collision and must not be
    # renamed. Only a SKU that appears under more than one DIFFERENT product
    # group is a genuine cross-product collision that would break a
    # BigCommerce import. (Bug found in testing: the previous version
    # compared every row's SKU globally, so it flagged and incorrectly
    # renamed the real "Blue" variant's SKU in a single-product, multi-color
    # test case where nothing had actually collided.)
    sku_groups_seen = {}
    for r, gid in zip(all_rows, row_group_ids):
        sku = r[2]
        if sku:
            sku_groups_seen.setdefault(sku, set()).add(gid)
    dupes = {sku for sku, gids in sku_groups_seen.items() if len(gids) > 1}
    if dupes:
        seen_per_sku_group = {}
        first_group_for_sku = {}
        renamed = []
        for r, gid in zip(all_rows, row_group_ids):
            sku = r[2]
            if sku in dupes:
                if sku not in first_group_for_sku:
                    first_group_for_sku[sku] = gid
                if gid == first_group_for_sku[sku]:
                    continue  # first product to use this SKU keeps it unchanged
                key = (sku, gid)
                seen_per_sku_group[key] = seen_per_sku_group.get(key, 0) + 1
                new_sku = "{}-DUP{}".format(sku, seen_per_sku_group[key] + 1)
                renamed.append((r[1] or "(variant row)", sku, new_sku))
                r[2] = new_sku
        log("Duplicate SKUs found across different products -- the FIRST "
            "product keeps its original SKU, every other one sharing it was "
            "auto-suffixed so nothing collides on import:", "WARN")
        for label, old, new in renamed:
            log("  {} : {} -> {}".format(label, old, new), "WARN")

    bad = [(i + 2, len(r)) for i, r in enumerate(all_rows) if len(r) != len(headers)]
    if bad:
        log("BUG: {} rows have wrong column count! Expected {}, e.g. row {} has {}."
            .format(len(bad), len(headers), bad[0][0], bad[0][1]), "ERROR")
        return

    write_csv(all_rows, headers, "bigcommerce_products.csv")
    print()
    log("Products converted : {}".format(converted), "OK")
    log("Products skipped   : {}".format(skipped), "OK" if skipped == 0 else "WARN")
    log("Options detected    : {}".format("yes" if has_options else "no"))
    print()
    log("Import -> BC Admin -> Products -> Import -> Bulk CSV -> bigcommerce_products.csv", "INFO")
    print()


# ═══════════════════════════════════════════════════════════════
# CUSTOMER CONVERTER
# ═══════════════════════════════════════════════════════════════
# Squarespace doesn't have as prominent a persistent "customer account"
# system as Shopify -- if you don't have a dedicated customer/contacts
# export, address/name data can often be pulled from unique billing emails
# in the orders export instead (not automated here, since that's a
# different data source than a genuine customer list).
# ═══════════════════════════════════════════════════════════════

def convert_customers(input_path):
    log("Reading: {}".format(os.path.basename(input_path)), "STEP")
    df = read_file(input_path)
    if df is None: return

    log("Loaded {} rows | {} columns".format(len(df), len(df.columns)))

    c_first   = find_col(df, ["First Name", "firstname", "first_name"])
    c_last    = find_col(df, ["Last Name", "lastname", "last_name"])
    c_email   = find_col(df, ["Email", "email"])
    c_phone   = find_col(df, ["Phone", "phone", "Billing Phone"])
    c_company = find_col(df, ["Company", "company", "Billing Company"])
    c_addr1   = find_col(df, ["Billing Address1", "Address 1", "address1"])
    c_addr2   = find_col(df, ["Billing Address2", "Address 2", "address2"])
    c_city    = find_col(df, ["Billing City", "City", "city"])
    c_zone    = find_col(df, ["Billing Province", "State", "state", "Province"])
    c_zip     = find_col(df, ["Billing Zip", "Zip", "zip", "Postal Code"])
    c_country = find_col(df, ["Billing Country", "Country", "country"])
    c_newsletter = find_col(df, ["Accepts Marketing", "newsletter", "Newsletter"])
    c_group   = find_col(df, ["Customer Group", "customer_group"])

    if c_email is None:
        log("Cannot find an 'Email' column -- is this a Squarespace customer/contacts export?", "ERROR")
        log("If you don't have a dedicated customer export, a customer list can "
            "often be built from unique billing emails in your Squarespace "
            "orders export instead -- that's a different source file though, "
            "not something this function does automatically.", "INFO")
        return

    missing = [label for label, col in [
        ("Phone", c_phone), ("Address 1", c_addr1), ("City", c_city),
        ("State/Province", c_zone), ("Zip", c_zip), ("Country", c_country),
    ] if col is None]
    if missing:
        log("Could not match these expected fields: {}".format(", ".join(missing)), "WARN")
        log("Actual columns in this file: {}".format(list(df.columns)), "WARN")
        log("This is normal if your export has no billing address columns.", "INFO")

    all_rows = []
    address_rows = []
    skipped = 0
    name_placeholder_used = []
    has_any_address = False

    for _, row in df.iterrows():
        email = gv(row, c_email)
        if not email or "@" not in email:
            skipped += 1
            continue

        zone = gv(row, c_zone).upper().strip()
        if len(zone) > 4: zone = zone[:2]

        cc_code = normalize_country(gv(row, c_country, "US")) if c_country else ""
        cc = country_code_to_full_name(cc_code)
        accepts = "yes" if gv(row, c_newsletter, "0").lower() in ("1", "true", "yes") else "no"

        first = gv(row, c_first)
        last = gv(row, c_last)
        if not first or not last:
            # BigCommerce's Customer Import requires both First and Last
            # Name -- substitute a safe placeholder rather than ship a row
            # guaranteed to fail import.
            if not first and not last:
                first = email.split("@")[0]
                last = "Customer"
            elif not last:
                last = "Customer"
            elif not first:
                first = "Customer"
            name_placeholder_used.append((email, first, last))

        all_rows.append([
            first, last, email, clean_phone(gv(row, c_phone)),
            gv(row, c_company), accepts, gv(row, c_group), "",
        ])

        addr1 = gv(row, c_addr1)
        city = gv(row, c_city)
        if addr1 or city:
            has_any_address = True
            address_rows.append([
                email, first, last, gv(row, c_company),
                addr1, gv(row, c_addr2), city, zone, gv(row, c_zip), cc, clean_phone(gv(row, c_phone)),
            ])

    write_csv(all_rows, CUSTOMER_HEADERS, "bigcommerce_customers.csv")
    if has_any_address:
        write_csv(address_rows, CUSTOMER_ADDRESS_HEADERS, "bigcommerce_addresses_bulk_import.csv")
    print()
    log("Customers converted: {}".format(len(all_rows)), "OK")
    log("Customers skipped  : {} (no valid email)".format(skipped),
        "OK" if skipped == 0 else "WARN")
    if name_placeholder_used:
        log("{} customers had a blank First/Last Name -- a placeholder was "
            "substituted since BigCommerce requires both.".format(len(name_placeholder_used)), "WARN")
    if has_any_address:
        log("Address data was NOT included in bigcommerce_customers.csv -- "
            "repeated real imports show BigCommerce's own Customer Import "
            "rejects any row with an address, regardless of Country format. "
            "Addresses are in bigcommerce_addresses_bulk_import.csv instead -- "
            "import that using a bulk-import app from BigCommerce's App "
            "Marketplace (Apps -> Marketplace -> Data Transfer/Migration "
            "Services). No coding or API script needed, but check the app's "
            "own column names since they aren't verified against this "
            "output.", "WARN")
    print()
    log("Import -> BC Admin -> Customers -> Import -> bigcommerce_customers.csv", "INFO")
    print()


# ═══════════════════════════════════════════════════════════════
# ORDER CONVERTER
# ═══════════════════════════════════════════════════════════════
# Squarespace's order export repeats one row per line item under the same
# Order ID (same pattern as Shopify's own order export) -- grouped by
# Order ID here the same way the Shopify converter groups by Name.
# ═══════════════════════════════════════════════════════════════

def convert_orders(input_path):
    log("Reading: {}".format(os.path.basename(input_path)), "STEP")
    df = read_file(input_path)
    if df is None: return

    log("Loaded {} rows | {} columns".format(len(df), len(df.columns)))

    c_order_id = find_col(df, ["Order ID", "order_id", "id"])
    c_email    = find_col(df, ["Email", "email", "Customer Email", "customer_email"])
    c_fin      = find_col(df, ["Financial Status", "financial_status"])
    c_fulfill  = find_col(df, ["Fulfillment Status", "fulfillment_status"])
    c_created  = find_col(df, ["Created at", "created_at"])
    c_total    = find_col(df, ["Total", "total"])
    c_subtotal = find_col(df, ["Subtotal", "subtotal"])
    c_tax      = find_col(df, ["Taxes", "Tax", "taxes"])
    c_shipping_cost = find_col(df, ["Shipping", "shipping"])
    c_ship_method = find_col(df, ["Shipping Method", "shipping_method"])
    c_currency = find_col(df, ["Currency", "currency"])
    c_payment_method = find_col(df, ["Payment Method", "payment_method"])
    c_notes    = find_col(df, ["Notes", "notes"])
    c_li_name  = find_col(df, ["Lineitem name", "lineitem_name"])
    c_li_sku   = find_col(df, ["Lineitem sku", "lineitem_sku", "Product SKU", "product_sku"])
    c_li_price = find_col(df, ["Lineitem price", "lineitem_price"])
    c_li_qty   = find_col(df, ["Lineitem quantity", "lineitem_quantity", "Quantity", "quantity"])

    c_bill_name = find_col(df, ["Billing Name"])
    c_bill_addr1 = find_col(df, ["Billing Address1", "Billing Street"])
    c_bill_addr2 = find_col(df, ["Billing Address2"])
    c_bill_company = find_col(df, ["Billing Company"])
    c_bill_city  = find_col(df, ["Billing City"])
    c_bill_zone  = find_col(df, ["Billing Province"])
    c_bill_zip   = find_col(df, ["Billing Zip"])
    c_bill_country = find_col(df, ["Billing Country"])
    c_bill_phone = find_col(df, ["Billing Phone"])
    has_billing = any([c_bill_addr1, c_bill_city, c_bill_zip])

    c_ship_name = find_col(df, ["Shipping Name"])
    c_ship_addr1 = find_col(df, ["Shipping Address1", "Shipping Street"])
    c_ship_addr2 = find_col(df, ["Shipping Address2"])
    c_ship_company = find_col(df, ["Shipping Company"])
    c_ship_city  = find_col(df, ["Shipping City"])
    c_ship_zone  = find_col(df, ["Shipping Province"])
    c_ship_zip   = find_col(df, ["Shipping Zip"])
    c_ship_country = find_col(df, ["Shipping Country"])

    if c_order_id is None:
        log("Cannot find an 'Order ID' column -- is this a Squarespace order export?", "ERROR")
        return

    missing = [label for label, col in [
        ("Total", c_total), ("Lineitem name", c_li_name), ("Lineitem sku", c_li_sku),
        ("Lineitem price", c_li_price), ("Lineitem quantity", c_li_qty),
        ("Financial Status", c_fin),
    ] if col is None]
    if missing:
        log("Could not match these expected fields: {}".format(", ".join(missing)), "WARN")
        log("Actual columns in this file: {}".format(list(df.columns)), "WARN")
        log("Line items/totals/status will be blank for any field listed above.", "WARN")
    if not has_billing:
        log("No billing address columns found -- those columns will be blank "
            "in bigcommerce_orders.csv and will need to be filled in by hand "
            "before importing.", "WARN")
    if c_currency is None:
        log("No currency column found -- Order Currency Code will default to "
            "USD. If your store uses a different currency, fill that column "
            "in by hand before importing.", "WARN")

    df[c_order_id] = df[c_order_id].ffill()  # repeats Order ID only on the first line-item row
    groups = list(df.groupby(c_order_id, sort=False))
    log("Detected {} distinct orders".format(len(groups)))

    def split_name(full):
        parts = (full or "").split(" ", 1)
        return (parts[0], parts[1]) if len(parts) > 1 else (full or "", "")

    csv_rows = []
    skipped = 0

    for order_id, grp in groups:
        header_row = grp.iloc[0]
        email = gv(header_row, c_email)
        if not email:
            for _, r in grp.iterrows():
                email = gv(r, c_email)
                if email: break

        if not sv(order_id):
            skipped += 1
            continue

        fin = gv(header_row, c_fin, "paid")
        fulfill = gv(header_row, c_fulfill, "")
        order_date = format_order_date(gv(header_row, c_created))
        total = gn(header_row, c_total, "")
        subtotal = gn(header_row, c_subtotal, "")
        tax_total = gn(header_row, c_tax, "")
        shipping_cost = gn(header_row, c_shipping_cost, "")
        bc_status = map_order_status(fin, fulfill, fulfillment_known=(c_fulfill is not None))
        currency = gv(header_row, c_currency, "USD")
        phone = clean_phone(gv(header_row, c_bill_phone))

        bill_first, bill_last = split_name(gv(header_row, c_bill_name))
        bill_addr1 = gv(header_row, c_bill_addr1)
        bill_addr2 = gv(header_row, c_bill_addr2)
        bill_company = gv(header_row, c_bill_company)
        bill_city = gv(header_row, c_bill_city)
        bill_zone = gv(header_row, c_bill_zone)
        bill_zip = gv(header_row, c_bill_zip)
        bill_country = gv(header_row, c_bill_country) or "United States"

        ship_first, ship_last = split_name(gv(header_row, c_ship_name)) if c_ship_name else (bill_first, bill_last)
        ship_addr1 = gv(header_row, c_ship_addr1) or bill_addr1
        ship_addr2 = gv(header_row, c_ship_addr2) or bill_addr2
        ship_company = gv(header_row, c_ship_company) or bill_company
        ship_city = gv(header_row, c_ship_city) or bill_city
        ship_zone = gv(header_row, c_ship_zone) or bill_zone
        ship_zip = gv(header_row, c_ship_zip) or bill_zip
        ship_country = gv(header_row, c_ship_country) or bill_country

        line_item_rows = grp[grp[c_li_name].apply(lambda v: bool(sv(v)))] if c_li_name else grp
        line_items = []
        total_qty = 0
        for _, li in line_item_rows.iterrows():
            qty = sint(li.get(c_li_qty) if c_li_qty else None, 1)
            total_qty += qty
            line_items.append({
                "id": "", "qty": qty, "sku": gv(li, c_li_sku), "name": gv(li, c_li_name),
                "weight": "0.0000", "variation": "", "price": gn(li, c_li_price, "0.00"),
            })
        product_details = build_product_details(line_items)

        csv_rows.append([
            order_id, "", "{} {}".format(bill_first, bill_last).strip(), email, phone,
            order_date, bc_status,
            money(total or subtotal), money(total or subtotal), money(tax_total),
            money(shipping_cost), money(shipping_cost), gv(header_row, c_ship_method),
            "0.00", "0.00", money(total), money(total),
            gv(header_row, c_payment_method), total_qty, "", "",
            currency, money(1, 10), gv(header_row, c_notes), "",
            bill_first, bill_last, bill_company, bill_addr1, bill_addr2, "",
            bill_zone, bill_zip, bill_country, phone, email, "",
            ship_first, ship_last, ship_company, ship_addr1, ship_addr2, "",
            ship_zone, ship_zip, ship_country, phone, email, "",
            product_details, "0.00", "0.00", "", "", "", "0.0000", "",
        ])

    write_csv(csv_rows, ORDER_HEADERS, "bigcommerce_orders.csv")

    print()
    log("Orders converted   : {}".format(len(groups) - skipped), "OK")
    log("Orders skipped     : {} (no order id)".format(skipped),
        "OK" if skipped == 0 else "WARN")
    print()
    log("bigcommerce_orders.csv matches BigCommerce's own native order export", "INFO")
    log("format exactly (verified against a real store export) -- one row per", "INFO")
    log("order, line items packed into the Product Details field. BigCommerce", "INFO")
    log("has no built-in IMPORT for this format (only export), so this file", "INFO")
    log("needs a bulk-import app from the App Marketplace, or manual entry", "INFO")
    log("for a small number of orders.", "INFO")
    print()


# ═══════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════

def guess_category_from_filename(path):
    """Guess whether a --file path is products/customers/orders, using the
    same keyword matching find_input_file uses for auto-detection."""
    fname = os.path.basename(path).lower()
    if "description" in fname:
        return None
    for category, keywords in INPUT_KEYWORDS.items():
        if category == "product_descriptions":
            continue
        if any(kw in fname for kw in keywords):
            return category
    return None


def inspect_file(path):
    """Debug mode: print every column name and a sample value from the
    first non-blank row -- makes a format mismatch visible immediately
    instead of needing to dig through the file by hand."""
    df = read_file(path)
    if df is None:
        return
    log("Inspecting: {}  ({} rows, {} columns)".format(
        os.path.basename(path), len(df), len(df.columns)), "STEP")
    print()
    for col in df.columns:
        sample = ""
        for val in df[col]:
            s = sv(val)
            if s:
                sample = s
                break
        display = sample if len(sample) <= 60 else sample[:57] + "..."
        print("    {:<35} sample: {}".format(col, display))
    print()


def main():
    parser = argparse.ArgumentParser(
        description="Convert Squarespace data into BigCommerce-import-ready files.")
    parser.add_argument("--input", default=None,
                         help="Custom input folder to auto-detect files from (default: ./input)")
    parser.add_argument("--file", default=None,
                         help="Process a single file only (category guessed from filename)")
    parser.add_argument("--inspect", action="store_true",
                         help="Debug mode: print column names and sample values instead of converting")
    args = parser.parse_args()

    global INPUT_DIR
    if args.input:
        INPUT_DIR = args.input

    if args.inspect:
        print()
        print("  =============================================================")
        print("  INSPECT MODE -- no conversion will run")
        print("  =============================================================")
        print()
        if args.file:
            inspect_file(args.file)
        elif os.path.isdir(INPUT_DIR):
            found_any = False
            for ext in ("*.csv", "*.xlsx", "*.xlsm", "*.xls"):
                for path in sorted(glob.glob(os.path.join(INPUT_DIR, ext))):
                    inspect_file(path)
                    found_any = True
            if not found_any:
                log("No CSV/XLSX files found in {}".format(INPUT_DIR), "ERROR")
        else:
            log("No --file given and input folder {} doesn't exist.".format(INPUT_DIR), "ERROR")
        return

    if args.file:
        category = guess_category_from_filename(args.file)
        if category is None:
            log("Could not guess whether {} is products/customers/orders from its "
                "filename -- rename it to include one of those words, or run "
                "without --file to be prompted.".format(args.file), "ERROR")
            return
        print()
        print("  Processing single file: {} (detected as: {})".format(args.file, category))
        print()
        if category == "products":
            convert_products(args.file)
        elif category == "customers":
            convert_customers(args.file)
        elif category == "orders":
            convert_orders(args.file)
        return

    _main_interactive()


def _main_interactive():
    print()
    print("  +---------------------------------------------------------+")
    print("  |  Squarespace -> BC CSV Converter  v1.0                  |")
    print("  |  Products + Customers + Orders  |  No API required      |")
    print("  +---------------------------------------------------------+")
    print()
    print("  Output folder: {}".format(OUTPUT_DIR))
    if os.path.isdir(INPUT_DIR):
        print("  Input folder : {}  (auto-detect enabled)".format(INPUT_DIR))
    else:
        print("  Input folder : not found -- will prompt for each file path")
    print()

    print("  =============================================================")
    print("  PRODUCTS")
    print("  =============================================================")
    prod_path = resolve_input_path("products", "Squarespace products CSV path")
    if prod_path and os.path.exists(prod_path):
        print()
        convert_products(prod_path)
    elif prod_path:
        log("File not found: {}".format(prod_path), "ERROR")

    print("  =============================================================")
    print("  CUSTOMERS")
    print("  =============================================================")
    cust_path = resolve_input_path("customers", "Squarespace customers CSV path")
    if cust_path and os.path.exists(cust_path):
        print()
        convert_customers(cust_path)
    elif cust_path:
        log("File not found: {}".format(cust_path), "ERROR")

    print("  =============================================================")
    print("  ORDERS")
    print("  =============================================================")
    print("  Note: BigCommerce has no native order CSV import.")
    print("  Output matches BigCommerce's own native order export format.")
    print()
    ord_path = resolve_input_path("orders", "Squarespace orders CSV path")
    if ord_path and os.path.exists(ord_path):
        print()
        convert_orders(ord_path)
    elif ord_path:
        log("File not found: {}".format(ord_path), "ERROR")

    print("  =============================================================")
    print("  OUTPUT FILES  ->  {}".format(OUTPUT_DIR))
    print("  =============================================================")
    if os.path.exists(OUTPUT_DIR):
        for fname in sorted(os.listdir(OUTPUT_DIR)):
            fpath = os.path.join(OUTPUT_DIR, fname)
            if os.path.isfile(fpath):
                print("    {:>12,} bytes  {}".format(os.path.getsize(fpath), fname))
    print()
    print("  HOW TO IMPORT:")
    print("  Products  -> BC Admin -> Products -> Import -> bigcommerce_products.csv")
    print("  Customers -> BC Admin -> Customers -> Import -> bigcommerce_customers.csv")
    print("  Orders    -> No BC CSV import exists -- see bigcommerce_orders.csv notes")
    print()

if __name__ == "__main__":
    main()