
import os
import re
import zipfile
import warnings
from datetime import datetime

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill
from rapidfuzz import fuzz


# ============================================================
# 1. PROJECT PATHS
# ============================================================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

INPUT_DIR = os.path.join(BASE_DIR, "input")
OUTPUT_DIR = os.path.join(BASE_DIR, "output")
REPORT_DIR = os.path.join(BASE_DIR, "reports")

CATALOGUE_FILE = os.path.join(
    INPUT_DIR, "Product Details XL.xls"
)

FARMER_FILE = os.path.join(
    INPUT_DIR, "Farmer Extract XL.xls"
)

OUTPUT_FILE = os.path.join(
    OUTPUT_DIR, "Updated_Product_Catalogue.xlsx"
)

REPORT_FILE = os.path.join(
    REPORT_DIR, "Product_Update_Report.xlsx"
)

MIN_CANDIDATE_SCORE = 65


# ============================================================
# 2. CONFIRMED PRODUCT MATCHES
# ============================================================

CONFIRMED_MATCHES = {
    "palak": {
        "product_id": "5",
        "expected_name": "palak",
    },
    "yellow capsicum": {
        "product_id": "0x4r",
        "expected_name": "yellow capsicum",
    },
    "raw banana": {
        "product_id": "15",
        "expected_name": "raw banana",
    },
    "papaya": {
        "product_id": "111",
        "expected_name": "papaya",
    },
}


# Products that must never be updated automatically.
MANUAL_REVIEW_NAMES = {
    "mint leaves",
    "rose apple",
}


# Products for which no suitable catalogue match was found.
# Keep these unmatched until a genuine catalogue product is identified.
FORCE_UNMATCHED_NAMES = {
    "cauliflower",
    "lettuce green",
    "beetroot ooty",
}


# ============================================================
# 3. GENERAL FUNCTIONS
# ============================================================

def normalise(value):

    if value is None:
        return ""

    text = str(value).strip().lower()
    text = text.replace("&", " and ")
    text = re.sub(r"[^a-z0-9]+", " ", text)

    return re.sub(r"\s+", " ", text).strip()


def clean_product_name(value):

    text = normalise(value)

    text = re.sub(
        r"\b\d+(?:\.\d+)?\s*"
        r"(kg|kgs|gm|g|gram|grams|pc|pcs|piece|pieces)\b",
        " ",
        text
    )

    return re.sub(r"\s+", " ", text).strip()


def to_number(value):

    if value is None or str(value).strip() == "":
        return None

    try:
        number = float(value)

        if number != number:
            return None

        return number

    except (ValueError, TypeError):
        return None


def open_excel_file(file_path, data_only=False):

    if not os.path.exists(file_path):
        raise FileNotFoundError(
            f"File not found: {file_path}"
        )

    if not zipfile.is_zipfile(file_path):
        raise ValueError(
            f"{file_path} is not an XLSX-format workbook. "
            "Open it in Excel and save it as XLSX."
        )

    with open(file_path, "rb") as excel_file:
        return load_workbook(
            excel_file,
            data_only=data_only
        )


def save_workbook_safely(workbook, file_path):

    """
    Save to the requested path.

    If the file is open in Excel and cannot be overwritten,
    save a timestamped copy instead.
    """

    try:
        workbook.save(file_path)
        return file_path

    except PermissionError:

        folder = os.path.dirname(file_path)
        filename = os.path.basename(file_path)

        name, extension = os.path.splitext(filename)

        timestamp = datetime.now().strftime(
            "%Y%m%d_%H%M%S"
        )

        alternate_file = os.path.join(
            folder,
            f"{name}_{timestamp}{extension}"
        )

        workbook.save(alternate_file)

        print(
            "Warning: Original output file was locked. "
            "Saved a new copy instead:"
        )

        print(alternate_file)

        return alternate_file


# ============================================================
# 4. FIND WORKSHEET HEADERS
# ============================================================

def find_header_row(ws, required_headers, max_rows=30):

    required = {
        normalise(header)
        for header in required_headers
    }

    for row_number in range(
        1,
        min(ws.max_row, max_rows) + 1
    ):

        row_headers = {
            normalise(
                ws.cell(
                    row=row_number,
                    column=col
                ).value
            )
            for col in range(1, ws.max_column + 1)
        }

        if required.issubset(row_headers):
            return row_number

    return None


def get_column_map(ws, header_row):

    columns = {}

    for col in range(1, ws.max_column + 1):

        heading = ws.cell(
            row=header_row,
            column=col
        ).value

        if heading is not None:
            columns[normalise(heading)] = col

    return columns


def find_data_sheet(workbook, required_headers, file_label):

    for ws in workbook.worksheets:

        header_row = find_header_row(
            ws,
            required_headers
        )

        if header_row is not None:

            return (
                ws,
                header_row,
                get_column_map(ws, header_row)
            )

    raise ValueError(
        f"Could not find required columns in {file_label}. "
        f"Expected: {required_headers}"
    )


# ============================================================
# 5. PACK SIZE AND UNIT FUNCTIONS
# ============================================================

def size_in_grams(value, unit=None):

    if value is None:
        return None

    text = str(value).strip().lower()

    match = re.search(
        r"(\d+(?:\.\d+)?)\s*"
        r"(kg|kgs|kilogram|kilograms|gm|g|gram|grams)\b",
        text
    )

    if match:

        amount = float(match.group(1))
        found_unit = match.group(2)

        if found_unit in (
            "kg", "kgs", "kilogram", "kilograms"
        ):
            return amount * 1000

        return amount

    amount = to_number(value)

    if amount is None:
        return None

    unit_text = normalise(unit)

    if unit_text in (
        "kg", "kgs", "kilogram", "kilograms"
    ):
        return amount * 1000

    if unit_text in (
        "gm", "g", "gram", "grams"
    ):
        return amount

    return None


def unit_group(unit):

    value = normalise(unit)

    if value in (
        "kg", "kgs", "kilogram", "kilograms",
        "gm", "g", "gram", "grams"
    ):
        return "weight"

    if value in (
        "piece", "pieces", "pc", "pcs"
    ):
        return "piece"

    if value in (
        "bundle", "bunch", "bundles", "bunches"
    ):
        return "bundle"

    if value in (
        "litre", "liter", "litres", "liters", "l", "ml"
    ):
        return "volume"

    return value


def sizes_match(farmer_size, catalogue_size):

    if farmer_size is None or catalogue_size is None:
        return None

    return abs(farmer_size - catalogue_size) <= 1


def units_compatible(farmer_unit, catalogue_unit):

    farmer_group = unit_group(farmer_unit)
    catalogue_group = unit_group(catalogue_unit)

    return (
        farmer_group == catalogue_group
        and farmer_group != ""
    )


# ============================================================
# 6. READ FARMER PRODUCT VALUES
# ============================================================

def get_farmer_product_values(
    farmer_ws,
    farmer_row,
    farmer_columns
):

    def read(column_name):

        col = farmer_columns.get(normalise(column_name))

        if col is None:
            return None

        return farmer_ws.cell(
            row=farmer_row,
            column=col
        ).value

    product_name = read("Product name")
    delivered = to_number(read("Delivered Qnty"))
    pack_size = to_number(read("Pack Size"))
    pack_count = to_number(read("Count of Pack"))

    if (
        pack_count is None
        and delivered is not None
        and pack_size is not None
        and pack_size > 0
    ):
        pack_count = delivered / pack_size

    return {
        "name": product_name,
        "delivered": delivered,
        "unit": read("Unit"),
        "pack_size": pack_size,
        "pack_count": pack_count,
        "sale_price": to_number(read("Sale Price")),
        "mrp": to_number(read("MRP")),
    }


# ============================================================
# 7. FIND CATALOGUE PRODUCT BY ID
# ============================================================

def find_product_by_id(
    catalogue_ws,
    catalogue_columns,
    header_row,
    product_id
):

    id_col = catalogue_columns.get("product id")

    if id_col is None:
        return None

    target = normalise(product_id)

    for row_number in range(
        header_row + 1,
        catalogue_ws.max_row + 1
    ):

        current_id = catalogue_ws.cell(
            row=row_number,
            column=id_col
        ).value

        if normalise(current_id) == target:
            return row_number

    return None


# ============================================================
# 8. FIND POSSIBLE CATALOGUE MATCHES
# ============================================================

def find_candidates(
    farmer_values,
    catalogue_ws,
    catalogue_columns,
    catalogue_header_row
):

    candidates = []

    parent_col = catalogue_columns["parent product name"]
    child_col = catalogue_columns["child product name"]

    id_col = catalogue_columns.get("product id")
    quantity_col = catalogue_columns.get("quantity")
    unit_col = catalogue_columns.get("unit")

    farmer_text = clean_product_name(
        farmer_values["name"]
    )

    farmer_size = size_in_grams(
        farmer_values["pack_size"],
        farmer_values["unit"]
    )

    farmer_unit = farmer_values["unit"]

    for row_number in range(
        catalogue_header_row + 1,
        catalogue_ws.max_row + 1
    ):

        parent_name = catalogue_ws.cell(
            row=row_number,
            column=parent_col
        ).value

        child_name = catalogue_ws.cell(
            row=row_number,
            column=child_col
        ).value

        if not parent_name and not child_name:
            continue

        names = [
            clean_product_name(parent_name),
            clean_product_name(child_name)
        ]

        scores = [
            fuzz.token_set_ratio(farmer_text, name)
            for name in names
            if name
        ]

        score = max(scores) if scores else 0

        if score < MIN_CANDIDATE_SCORE:
            continue

        catalogue_quantity = None
        catalogue_unit = None
        catalogue_size = None

        if quantity_col and unit_col:

            catalogue_quantity = catalogue_ws.cell(
                row=row_number,
                column=quantity_col
            ).value

            catalogue_unit = catalogue_ws.cell(
                row=row_number,
                column=unit_col
            ).value

            catalogue_size = size_in_grams(
                catalogue_quantity,
                catalogue_unit
            )

        size_result = sizes_match(
            farmer_size,
            catalogue_size
        )

        unit_result = units_compatible(
            farmer_unit,
            catalogue_unit
        )

        product_id = None

        if id_col:
            product_id = catalogue_ws.cell(
                row=row_number,
                column=id_col
            ).value

        candidates.append({
            "row": row_number,
            "product_id": product_id,
            "parent_name": parent_name,
            "child_name": child_name,
            "score": score,
            "farmer_size": farmer_size,
            "catalogue_size": catalogue_size,
            "size_match": size_result,
            "unit_compatible": unit_result,
        })

    candidates.sort(
        key=lambda item: item["score"],
        reverse=True
    )

    return candidates


# ============================================================
# 9. CALCULATE STOCK ADDITION
# ============================================================

def calculate_stock_addition(
    farmer_values,
    catalogue_ws,
    catalogue_columns,
    catalogue_row
):

    delivered = farmer_values["delivered"]
    farmer_unit = farmer_values["unit"]

    if delivered is None or delivered < 0:
        raise ValueError(
            "Delivered Quantity is missing or invalid."
        )

    quantity_col = catalogue_columns["quantity"]
    unit_col = catalogue_columns["unit"]
    id_col = catalogue_columns["product id"]

    catalogue_quantity = to_number(
        catalogue_ws.cell(
            row=catalogue_row,
            column=quantity_col
        ).value
    )

    catalogue_unit = catalogue_ws.cell(
        row=catalogue_row,
        column=unit_col
    ).value

    product_id = normalise(
        catalogue_ws.cell(
            row=catalogue_row,
            column=id_col
        ).value
    )

    # --------------------------------------------------------
    # SPECIAL VERIFIED PAPAYA CONVERSION
    # Farmer: 5 kg delivered, 1 kg pack size.
    # Catalogue: approximately 950-1050 gm per Piece.
    # One farmer pack is treated as one catalogue piece.
    # --------------------------------------------------------

    if product_id == "111":

        child_col = catalogue_columns["child product name"]

        child_name = normalise(
            catalogue_ws.cell(
                row=catalogue_row,
                column=child_col
            ).value
        )

        farmer_pack_size = farmer_values["pack_size"]

        papaya_conditions = (
            clean_product_name(farmer_values["name"]) == "papaya"
            and unit_group(farmer_unit) == "weight"
            and farmer_pack_size is not None
            and abs(farmer_pack_size - 1) < 0.000001
            and normalise(farmer_unit) in (
                "kg", "kgs", "kilogram", "kilograms"
            )
            and unit_group(catalogue_unit) == "piece"
            and "950 1050 gm" in child_name
        )

        if not papaya_conditions:
            raise ValueError(
                "Papaya conversion conditions were not satisfied. "
                "Manual verification required."
            )

        added_stock = delivered / farmer_pack_size

        if abs(added_stock - round(added_stock)) > 0.000001:
            raise ValueError(
                "Papaya delivery does not make a whole number "
                "of catalogue pieces."
            )

        return int(round(added_stock))

    # --------------------------------------------------------
    # NORMAL STOCK CONVERSION
    # --------------------------------------------------------

    if catalogue_quantity is None or catalogue_quantity <= 0:
        raise ValueError(
            "Catalogue pack quantity is missing or invalid."
        )

    farmer_group = unit_group(farmer_unit)
    catalogue_group = unit_group(catalogue_unit)

    if farmer_group != catalogue_group:
        raise ValueError(
            f"Incompatible units: {farmer_unit} and {catalogue_unit}"
        )

    if farmer_group == "weight":

        delivered_grams = size_in_grams(
            delivered,
            farmer_unit
        )

        catalogue_grams = size_in_grams(
            catalogue_quantity,
            catalogue_unit
        )

        if not delivered_grams or not catalogue_grams:
            raise ValueError("Invalid weight conversion.")

        added_stock = delivered_grams / catalogue_grams

    elif farmer_group in ("piece", "bundle"):

        added_stock = delivered

    else:
        raise ValueError(
            f"Automatic conversion is not supported for "
            f"unit: {farmer_unit}"
        )

    if abs(added_stock - round(added_stock)) > 0.000001:
        raise ValueError(
            f"Delivered quantity does not make a whole number "
            f"of catalogue units: {added_stock}"
        )

    # Cross-check Count of Pack.
    farmer_pack_count = farmer_values["pack_count"]

    if farmer_pack_count is not None:

        if abs(added_stock - farmer_pack_count) > 0.01:
            print(
                "Warning: Calculated stock differs from "
                "Farmer Count of Pack."
            )

    return int(round(added_stock))


# ============================================================
# 10. UPDATE CATALOGUE PRODUCT
# ============================================================

def update_catalogue_row(
    catalogue_ws,
    catalogue_columns,
    catalogue_row,
    farmer_values
):

    if farmer_values["sale_price"] is None:
        raise ValueError("Sale Price is missing.")

    if farmer_values["mrp"] is None:
        raise ValueError("MRP is missing.")

    price_col = catalogue_columns["price"]
    mrp_col = catalogue_columns["mrp price"]
    stock_col = catalogue_columns["stock"]

    stock_cell = catalogue_ws.cell(
        row=catalogue_row,
        column=stock_col
    )

    old_stock = to_number(stock_cell.value)

    if old_stock is None or old_stock < 0:
        raise ValueError(
            "Existing catalogue stock is blank or invalid."
        )

    # Calculate stock before changing any catalogue cells.
    added_stock = calculate_stock_addition(
        farmer_values,
        catalogue_ws,
        catalogue_columns,
        catalogue_row
    )

    new_stock = old_stock + added_stock

    catalogue_ws.cell(
        row=catalogue_row,
        column=price_col
    ).value = farmer_values["sale_price"]

    catalogue_ws.cell(
        row=catalogue_row,
        column=mrp_col
    ).value = farmer_values["mrp"]

    stock_cell.value = new_stock

    return old_stock, added_stock, new_stock


# ============================================================
# 11. CREATE FORMATTED REPORT SHEETS
# ============================================================

def create_report_sheet(
    workbook,
    sheet_name,
    headers,
    rows
):

    ws = workbook.create_sheet(sheet_name)

    for col, heading in enumerate(headers, start=1):

        cell = ws.cell(
            row=1,
            column=col,
            value=heading
        )

        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="1F4E78"
        )

    for row_number, row_data in enumerate(rows, start=2):

        for col, value in enumerate(row_data, start=1):

            ws.cell(
                row=row_number,
                column=col,
                value=value
            )

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for column_cells in ws.columns:

        max_length = 0
        column_letter = column_cells[0].column_letter

        for cell in column_cells:

            if cell.value is not None:
                max_length = max(
                    max_length,
                    len(str(cell.value))
                )

        ws.column_dimensions[column_letter].width = min(
            max_length + 3,
            45
        )

    return ws


# ============================================================
# 12. MAIN AUTOMATION
# ============================================================

def main():

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    os.makedirs(REPORT_DIR, exist_ok=True)

    warnings.filterwarnings(
        "ignore",
        message="Unknown extension is not supported"
    )

    print("Reading input Excel files...")

    catalogue_wb = open_excel_file(
        CATALOGUE_FILE,
        data_only=False
    )

    farmer_wb = open_excel_file(
        FARMER_FILE,
        data_only=True
    )

    catalogue_required = [
        "product_id",
        "parent_product_name",
        "child_product_name",
        "price",
        "mrp_price",
        "stock",
        "quantity",
        "unit",
    ]

    farmer_required = [
        "Product name",
        "Delivered Qnty",
        "Pack Size",
        "Count of Pack",
        "Unit",
        "Sale Price",
        "MRP",
    ]

    (
        catalogue_ws,
        catalogue_header_row,
        catalogue_columns
    ) = find_data_sheet(
        catalogue_wb,
        catalogue_required,
        "Product Details"
    )

    (
        farmer_ws,
        farmer_header_row,
        farmer_columns
    ) = find_data_sheet(
        farmer_wb,
        farmer_required,
        "Farmer Extract"
    )

    print("Catalogue sheet:", catalogue_ws.title)
    print("Farmer sheet:", farmer_ws.title)
    print("Matching and updating products...")

    updated_rows = []
    manual_rows = []
    unmatched_rows = []
    candidate_rows = []

    processed_names = set()
    updated_catalogue_rows = set()

    # --------------------------------------------------------
    # PROCESS EACH FARMER PRODUCT
    # --------------------------------------------------------

    for farmer_row in range(
        farmer_header_row + 1,
        farmer_ws.max_row + 1
    ):

        farmer_values = get_farmer_product_values(
            farmer_ws,
            farmer_row,
            farmer_columns
        )

        farmer_name = farmer_values["name"]

        if not farmer_name or not str(farmer_name).strip():
            continue

        normalised_name = clean_product_name(farmer_name)

        if normalised_name in processed_names:

            manual_rows.append([
                farmer_name,
                farmer_row,
                "",
                "",
                "",
                "",
                farmer_values["pack_size"],
                "",
                "",
                "",
                "Duplicate farmer product; manual review required",
            ])

            continue

        processed_names.add(normalised_name)

        matched_row = None
        match_method = ""

        original_name = clean_product_name(farmer_name)

        # ----------------------------------------------------
        # STEP A: FIND CANDIDATES
        # ----------------------------------------------------

        candidates = find_candidates(
            farmer_values,
            catalogue_ws,
            catalogue_columns,
            catalogue_header_row
        )

        for candidate in candidates[:5]:

            candidate_rows.append([
                farmer_name,
                candidate["product_id"],
                candidate["parent_name"],
                candidate["child_name"],
                candidate["score"],
                candidate["farmer_size"],
                candidate["catalogue_size"],
                candidate["size_match"],
                candidate["unit_compatible"],
            ])

        # ----------------------------------------------------
        # STEP B: FORCE MANUAL REVIEW
        # ----------------------------------------------------

        if normalised_name in MANUAL_REVIEW_NAMES:

            best = candidates[0] if candidates else {}

            manual_rows.append([
                farmer_name,
                farmer_row,
                best.get("product_id", ""),
                best.get("parent_name", ""),
                best.get("child_name", ""),
                best.get("score", ""),
                best.get("farmer_size", ""),
                best.get("catalogue_size", ""),
                best.get("size_match", ""),
                best.get("unit_compatible", ""),
                "Manual verification required before updating stock",
            ])

            print("Manual review:", farmer_name)
            continue

        # ----------------------------------------------------
        # STEP C: FORCE UNMATCHED PRODUCTS
        # ----------------------------------------------------

        if normalised_name in FORCE_UNMATCHED_NAMES:

            unmatched_rows.append([
                farmer_name,
                farmer_row,
                farmer_values["delivered"],
                farmer_values["unit"],
                "No verified catalogue match; automatic update blocked",
            ])

            print("No catalogue match:", farmer_name)
            continue

        # ----------------------------------------------------
        # STEP D: PREVIOUSLY CONFIRMED MATCHES
        # ----------------------------------------------------

        if original_name in CONFIRMED_MATCHES:

            confirmed_details = CONFIRMED_MATCHES[
                original_name
            ]

            possible_row = find_product_by_id(
                catalogue_ws,
                catalogue_columns,
                catalogue_header_row,
                confirmed_details["product_id"]
            )

            if possible_row is not None:

                parent_name = catalogue_ws.cell(
                    row=possible_row,
                    column=catalogue_columns[
                        "parent product name"
                    ]
                ).value

                child_name = catalogue_ws.cell(
                    row=possible_row,
                    column=catalogue_columns[
                        "child product name"
                    ]
                ).value

                name_score = max(
                    fuzz.token_set_ratio(
                        clean_product_name(farmer_name),
                        clean_product_name(parent_name)
                    ),
                    fuzz.token_set_ratio(
                        clean_product_name(farmer_name),
                        clean_product_name(child_name)
                    )
                )

                farmer_unit = farmer_values["unit"]

                catalogue_unit = catalogue_ws.cell(
                    row=possible_row,
                    column=catalogue_columns["unit"]
                ).value

                is_papaya_match = (
                    original_name == "papaya"
                    and normalise(
                        confirmed_details["product_id"]
                    ) == "111"
                    and unit_group(farmer_unit) == "weight"
                    and normalise(farmer_unit) in (
                        "kg", "kgs", "kilogram", "kilograms"
                    )
                    and farmer_values["pack_size"] is not None
                    and abs(farmer_values["pack_size"] - 1) < 0.000001
                    and unit_group(catalogue_unit) == "piece"
                )

                if (
                    name_score >= 75
                    and (
                        units_compatible(
                            farmer_unit,
                            catalogue_unit
                        )
                        or is_papaya_match
                    )
                ):

                    matched_row = possible_row

                    match_method = (
                        "Previously confirmed product ID"
                    )

                else:

                    print(
                        "Confirmed match needs verification:",
                        farmer_name
                    )

            else:

                print(
                    "Confirmed product ID not found:",
                    farmer_name
                )

        # ----------------------------------------------------
        # STEP E: STRICT AUTOMATIC MATCHING
        # ----------------------------------------------------

        if matched_row is None:

            exact_candidates = []

            for candidate in candidates:

                parent_match = (
                    clean_product_name(candidate["parent_name"])
                    == normalised_name
                )

                child_match = (
                    clean_product_name(candidate["child_name"])
                    == normalised_name
                )

                if (
                    (parent_match or child_match)
                    and candidate["size_match"] is True
                    and candidate["unit_compatible"] is True
                ):

                    exact_candidates.append(candidate)

            if len(exact_candidates) == 1:

                matched_row = exact_candidates[0]["row"]

                match_method = (
                    "Unique exact name, compatible unit "
                    "and matching pack size"
                )

        # ----------------------------------------------------
        # STEP F: MANUAL REVIEW OR UNMATCHED
        # ----------------------------------------------------

        if matched_row is None:

            review_candidates = [
                candidate
                for candidate in candidates
                if (
                    candidate["score"] >= MIN_CANDIDATE_SCORE
                    and candidate["unit_compatible"] is True
                )
            ]

            if review_candidates:

                best = review_candidates[0]

                manual_rows.append([
                    farmer_name,
                    farmer_row,
                    best["product_id"],
                    best["parent_name"],
                    best["child_name"],
                    best["score"],
                    best["farmer_size"],
                    best["catalogue_size"],
                    best["size_match"],
                    best["unit_compatible"],
                    "Possible product match; manual verification required",
                ])

                print("Manual review:", farmer_name)

            else:

                unmatched_rows.append([
                    farmer_name,
                    farmer_row,
                    farmer_values["delivered"],
                    farmer_values["unit"],
                    "No suitable name and unit compatible candidate found",
                ])

                print("No catalogue match:", farmer_name)

            continue

        # ----------------------------------------------------
        # STEP G: PREVENT DUPLICATE CATALOGUE UPDATES
        # ----------------------------------------------------

        if matched_row in updated_catalogue_rows:

            manual_rows.append([
                farmer_name,
                farmer_row,
                "",
                "",
                "",
                "",
                farmer_values["pack_size"],
                "",
                "",
                "",
                "Catalogue row already updated by another farmer product",
            ])

            continue

        # ----------------------------------------------------
        # STEP H: UPDATE CATALOGUE
        # ----------------------------------------------------

        try:

            old_stock, added_stock, new_stock = (
                update_catalogue_row(
                    catalogue_ws,
                    catalogue_columns,
                    matched_row,
                    farmer_values
                )
            )

            updated_catalogue_rows.add(matched_row)

            product_id = catalogue_ws.cell(
                row=matched_row,
                column=catalogue_columns["product id"]
            ).value

            parent_name = catalogue_ws.cell(
                row=matched_row,
                column=catalogue_columns[
                    "parent product name"
                ]
            ).value

            child_name = catalogue_ws.cell(
                row=matched_row,
                column=catalogue_columns[
                    "child product name"
                ]
            ).value

            updated_rows.append([
                farmer_name,
                product_id,
                parent_name,
                child_name,
                farmer_values["sale_price"],
                farmer_values["mrp"],
                old_stock,
                added_stock,
                new_stock,
                match_method,
            ])

            print(
                f"Updated: {farmer_name} | "
                f"Old Stock: {old_stock} | "
                f"Added: {added_stock} | "
                f"New Stock: {new_stock}"
            )

        except Exception as error:

            manual_rows.append([
                farmer_name,
                farmer_row,
                "",
                "",
                "",
                "",
                farmer_values["pack_size"],
                "",
                "",
                "",
                f"Update error: {error}",
            ])

            print(
                f"Update needs review: {farmer_name} | {error}"
            )

    # ========================================================
    # 13. SAVE UPDATED CATALOGUE
    # ========================================================

    print("Saving updated catalogue...")

    saved_output_file = save_workbook_safely(
        catalogue_wb,
        OUTPUT_FILE
    )

    # ========================================================
    # 14. CREATE REPORT WORKBOOK
    # ========================================================

    print("Creating update report...")

    report_wb = Workbook()

    summary_ws = report_wb.active
    summary_ws.title = "Summary"

    summary_data = [
        ["Product Automation Report", ""],
        [
            "Generated on",
            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        ],
        ["Products updated", len(updated_rows)],
        ["Products needing manual review", len(manual_rows)],
        ["Unmatched products", len(unmatched_rows)],
        ["Candidate suggestions", len(candidate_rows)],
        [
            "Stock calculation",
            "Old stock + Delivered Quantity converted to catalogue units"
        ],
        [
            "Papaya conversion",
            "1 kg farmer pack = 1 approximately 1 kg catalogue piece"
        ],
        [
            "Pack count usage",
            "Used only as a cross-check, not the primary stock calculation"
        ],
        ["Updated catalogue", saved_output_file],
        ["Original files", "Input files were not modified"],
    ]

    for row in summary_data:
        summary_ws.append(row)

    summary_ws["A1"].font = Font(
        bold=True,
        size=14
    )

    summary_ws.column_dimensions["A"].width = 38
    summary_ws.column_dimensions["B"].width = 85

    create_report_sheet(
        report_wb,
        "Updated Products",
        [
            "Farmer Product",
            "Product ID",
            "Catalogue Parent Name",
            "Catalogue Child Name",
            "New Sale Price",
            "New MRP",
            "Old Stock",
            "Added Stock",
            "New Stock",
            "Match Method",
        ],
        updated_rows
    )

    create_report_sheet(
        report_wb,
        "Manual Review",
        [
            "Farmer Product",
            "Farmer Excel Row",
            "Suggested Product ID",
            "Suggested Parent Name",
            "Suggested Child Name",
            "Name Similarity Score",
            "Farmer Pack Size (g)",
            "Catalogue Pack Size (g)",
            "Pack Size Match",
            "Unit Compatible",
            "Reason",
        ],
        manual_rows
    )

    create_report_sheet(
        report_wb,
        "Unmatched Products",
        [
            "Farmer Product",
            "Farmer Excel Row",
            "Delivered Quantity",
            "Unit",
            "Reason",
        ],
        unmatched_rows
    )

    create_report_sheet(
        report_wb,
        "Candidate Suggestions",
        [
            "Farmer Product",
            "Candidate Product ID",
            "Catalogue Parent Name",
            "Catalogue Child Name",
            "Name Similarity Score",
            "Farmer Pack Size (g)",
            "Catalogue Pack Size (g)",
            "Pack Size Match",
            "Unit Compatible",
        ],
        candidate_rows
    )

    saved_report_file = save_workbook_safely(
        report_wb,
        REPORT_FILE
    )

    # ========================================================
    # 15. FINAL RESULT
    # ========================================================

    print("\n" + "=" * 48)
    print("AUTOMATION COMPLETED")
    print("=" * 48)

    print("Products updated:", len(updated_rows))
    print("Products needing review:", len(manual_rows))
    print("Unmatched products:", len(unmatched_rows))

    print("\nUpdated catalogue:")
    print(saved_output_file)

    print("\nUpdate report:")
    print(saved_report_file)

    print("=" * 48)


# ============================================================
# 16. RUN PROGRAM
# ============================================================

if __name__ == "__main__":

    try:
        main()

    except Exception as error:

        print("\nAUTOMATION FAILED")
        print("Error:", error)

        print(
            "\nPlease check the input files, "
            "worksheet names and column headings."
        )

        raise
