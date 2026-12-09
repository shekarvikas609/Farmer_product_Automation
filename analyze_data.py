
import pandas as pd
from pathlib import Path

# Find project folder
BASE_DIR = Path(__file__).resolve().parent

# Excel file locations
PRODUCT_FILE = BASE_DIR / "input" / "Product Details XL.xls"
FARMER_FILE = BASE_DIR / "input" / "Farmer Extract XL.xls"

# Read Excel files
products = pd.read_excel(
    PRODUCT_FILE,
    sheet_name="Products",
    engine="openpyxl"
)

farmer = pd.read_excel(
    FARMER_FILE,
    sheet_name="Product Orders",
    engine="openpyxl"
)

# --------------------------------
# 1. DISPLAY ALL COLUMN NAMES
# --------------------------------

print("\n========== PRODUCT COLUMNS ==========")

for column in products.columns:
    print(repr(column))

print("\n========== FARMER COLUMNS ==========")

for column in farmer.columns:
    print(repr(column))


# --------------------------------
# 2. DISPLAY IMPORTANT PRODUCT DATA
# --------------------------------

print("\n========== PRODUCT SAMPLE ==========")

product_columns = [
    "parent_product_name",
    "child_product_name",
    "price",
    "mrp_price",
    "stock"
]

print(products[product_columns].head(10).to_string(index=False))


# --------------------------------
# 3. DISPLAY FARMER DATA
# --------------------------------

print("\n========== FARMER DATA ==========")

farmer_columns = [
    "Product name",
    "Delivered Qnty",
    "Sale Price",
    "MRP"
]

print(farmer[farmer_columns].to_string(index=False))


# --------------------------------
# 4. CHECK MISSING PRODUCT NAMES
# --------------------------------

print("\n========== MISSING PRODUCT NAMES ==========")

print(
    "Catalogue missing parent names:",
    products["parent_product_name"].isna().sum()
)

print(
    "Catalogue missing child names:",
    products["child_product_name"].isna().sum()
)

print(
    "Farmer missing product names:",
    farmer["Product name"].isna().sum()
)


# --------------------------------
# 5. CHECK DUPLICATE NAMES
# --------------------------------

print("\n========== DUPLICATE PRODUCT NAMES ==========")

print(
    "Duplicate catalogue child names:",
    products["child_product_name"].duplicated().sum()
)

print(
    "Duplicate farmer names:",
    farmer["Product name"].duplicated().sum()
)


# --------------------------------
# 6. CHECK IMPORTANT NUMERIC VALUES
# --------------------------------

print("\n========== NUMERIC DATA TYPES ==========")

print(products[["price", "mrp_price", "stock"]].dtypes)

print(farmer[["Delivered Qnty", "Sale Price", "MRP"]].dtypes)


print("\n========== ANALYSIS COMPLETED ==========")
