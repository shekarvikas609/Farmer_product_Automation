# Farmer Product Catalogue Automation

## 1. Project Overview

This project automates the updating of a product catalogue using delivery information from a Farmer Extract Excel file.

The automation matches farmer product names with catalogue products, updates Sale Price and MRP, and increases existing stock based on the delivered quantity.

It also generates a report identifying products that require manual review or could not be matched.

## 2. Objectives

- Match products even when their names or descriptions differ.
- Update Sale Price and MRP using farmer data.
- Add delivered quantities to existing catalogue stock.
- Identify unmatched and ambiguous products.
- Avoid incorrect automatic updates.
- Preserve the original input Excel files.
- Generate reusable output files and reports.

## 3. Technologies Used

- Python
- Pandas
- OpenPyXL
- xlrd
- RapidFuzz
- Visual Studio Code

## 4. Project Folder Structure

```text
Farmer_Product_Automation/
│
├── input/
│   ├── Product Details XL.xls
│   └── Farmer Extract XL.xls
│
├── output/
│   └── Updated_Product_Catalogue_*.xlsx
│
├── reports/
│   ├── Product_Match_Validation_Report.xlsx
│   └── Product_Update_Report_*.xlsx
│
├── .venv/
│
├── main.py
├── analyze_data.py
├── match_products.py
└── README.md
```

The `*` represents a timestamp added to the filename when a previous output file is locked or in use.

## 5. How the Automation Works

1. Reads the Product Details and Farmer Extract Excel files.
2. Checks and normalises product names for matching.
3. Uses confirmed product mappings and matching logic to identify catalogue products.
4. Reviews possible matches and avoids unsafe automatic updates.
5. Calculates the stock quantity to add using the catalogue's selling unit.
6. Updates Sale Price, MRP and stock for confirmed matches.
7. Creates an updated catalogue and a separate update report.

## 6. Stock Calculation

Delivered quantities are converted into the catalogue's stock unit before being added to existing stock.

Examples from this project:

| Product | Existing Stock | Added Stock | Final Stock |
|---|---:|---:|---:|
| Palak | 990 | 45 | 1035 |
| Yellow Capsicum | 0 | 8 | 8 |
| Raw Banana | 1 | 4 | 5 |
| Papaya | 3 | 5 | 8 |

For Yellow Capsicum, 2 kg delivered is converted into eight 250 gm catalogue units.

For Papaya, five 1 kg farmer packs are treated as five catalogue pieces, based on the catalogue's 950–1050 gm product description. This is a reviewed product-specific assumption.

## 7. Exception Handling

The automation does not force uncertain matches.

**Products updated automatically:**
- Palak
- Yellow Capsicum
- Raw Banana
- Papaya

**Products requiring manual review:**
- Mint Leaves
- Rose Apple

**Unmatched products:**
- Cauliflower
- Lettuce Green
- Beetroot Ooty

These products are separated to prevent incorrect catalogue updates.

## 8. How to Run the Project

### Step 1: Open the project

Open the project folder in Visual Studio Code.

### Step 2: Activate the virtual environment

On Windows PowerShell:

```powershell
.venv\Scripts\Activate.ps1
```

### Step 3: Install dependencies if required

```bash
pip install pandas openpyxl xlrd rapidfuzz
```

### Step 4: Check the input files

Place the two original Excel files in the `input` folder using their expected filenames.

### Step 5: Run the automation

```bash
python main.py
```

### Step 6: Check the results

- Find the updated catalogue in the `output` folder.
- Find the update report in the `reports` folder.

Close previously generated Excel files before rerunning the program where possible. If an output file is locked, the program saves a timestamped copy instead.

## 9. Latest Execution Results

The latest successful run processed nine farmer products.

| Result | Count |
|---|---:|
| Products updated | 4 |
| Products requiring manual review | 2 |
| Unmatched products | 3 |
| Total processed | 9 |

The updated catalogue and update report were successfully generated.

## 10. Data Safety

- Original input Excel files are not overwritten.
- Updated catalogue data is saved separately.
- Only the intended Sale Price, MRP and stock fields are updated for confirmed matches.
- Uncertain matches are not automatically updated.
- Output files are generated separately from the source files.

Note: The supplied input files have `.xls` filenames but contain XLSX-format workbooks. Saving through OpenPyXL may not preserve every unsupported Excel extension or advanced workbook feature. The generated output should therefore be checked before operational use.

## 11. Conclusion

The Farmer Product Catalogue Automation project reduces manual product matching and catalogue updating work. It uses controlled matching, stock conversion, exception handling and automated reporting to make the process more efficient while reducing the risk of incorrect product updates.

The solution can be reused by replacing the input files with new files that follow the expected structure and filenames.