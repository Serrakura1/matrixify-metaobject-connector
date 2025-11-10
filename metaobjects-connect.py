import pandas as pd
import os
import re

# === PATHS ===
PRODUCTS_FILE = "./read-from/products.xlsx"
METAOBJECTS_FILE = "./read-from/metaobjects_ready.xlsx"
OUTPUT_FILE = "./result/metaobjects-connects.xlsx"

# === SKU COLUMN IN products.xlsx ===
COL_SKU = "Variant SKU"

# === TARGET COLUMN TO WRITE METAOBJECT REFERENCES ===
COL_META = "Metafield: custom.product_specification [metaobject_reference]"


def to_slug(s: str):
    """
    Convert SKU → slug
    (must match slug generation used in the metaobject builder script)
    """
    s = str(s).strip().lower()
    s = s.replace(" ", "-")
    s = re.sub(r"[^a-z0-9\-]", "-", s)
    s = re.sub(r"-{2,}", "-", s).strip("-")
    return s


# === CHECK FILE EXISTENCE ===
if not os.path.exists(PRODUCTS_FILE):
    raise SystemExit(f"❌ Products file not found: {PRODUCTS_FILE}")

if not os.path.exists(METAOBJECTS_FILE):
    raise SystemExit(f"❌ Metaobjects file not found: {METAOBJECTS_FILE}")

print("📥 Loading files...")

# === LOAD METAOBJECTS ===
meta_df = pd.read_excel(METAOBJECTS_FILE, engine="openpyxl")

# We only need rows where Field == "product_name"
meta_product_lines = meta_df[meta_df["Field"] == "product_name"]

# Extract mapping: SKU_SLUG → HANDLE
sku_to_handle = {}

for _, row in meta_product_lines.iterrows():
    handle = str(row["Handle"]).strip()  # "product-specification-<slug>"
    slug = handle.replace("product-specification-", "")
    sku_to_handle[slug] = handle

print(f"🔗 Metaobjects detected: {len(sku_to_handle)}")


# === LOAD PRODUCTS FILE ===
products_df = pd.read_excel(PRODUCTS_FILE, engine="openpyxl")

# Create metafield column if missing
if COL_META not in products_df.columns:
    products_df[COL_META] = ""

# === MATCH PRODUCTS → METAOBJECTS ===
filled = 0

for idx, row in products_df.iterrows():
    sku = row.get(COL_SKU)

    if pd.isna(sku) or str(sku).strip() == "":
        # Parent rows — skip
        continue

    slug = to_slug(sku)

    if slug in sku_to_handle:
        handle = sku_to_handle[slug]
        entry = f"product_specification.{handle}"
        products_df.at[idx, COL_META] = entry
        filled += 1


# === SAVE RESULT ===
products_df.to_excel(OUTPUT_FILE, index=False)

print("\n✅ Done!")
print(f"📄 Output file: {OUTPUT_FILE}")
print(f"🔗 Metaobject references assigned: {filled}")
print(f"⚡ Rows skipped (no SKU or no metaobject): {len(products_df) - filled}")
