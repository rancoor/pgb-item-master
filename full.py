import pandas as pd
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import PatternFill
from openpyxl.formatting.rule import CellIsRule
import json
import os

# -------------------------
# Load schema generated previously
# -------------------------
with open("linked_guided_form_schema.json") as f:
    schema = json.load(f)

fields_metadata = schema['fields']['products']
linked_products = schema['linked_conditional_autofill']['products']

# Top-level fixed fields
top_fields = list(linked_products.keys())

# -------------------------
# Create workbook
# -------------------------
wb = Workbook()
ws_data = wb.active
ws_data.title = "DropdownData"  # sheet to hold lists
ws_entry = wb.create_sheet("ProductEntry")

max_rows = 50  # template rows

# -------------------------
# Step 1: Create named ranges for fixed and dependent dropdowns
# -------------------------
col_idx = 1
named_ranges = {}

for base_field in top_fields:
    for base_val, dependents in linked_products[base_field].items():
        for dep_field, allowed_vals in dependents.items():
            name = f"{base_field}_{base_val}_{dep_field}".replace(" ", "_")
            named_ranges[name] = allowed_vals
            # write allowed values into ws_data
            for row_num, val in enumerate(allowed_vals, start=1):
                ws_data.cell(row=row_num, column=col_idx, value=val)
            col_idx += 1

# For top-level fixed fields, also create unique lists
for field in top_fields:
    unique_vals = list(linked_products[field].keys())
    name = f"{field}_list"
    named_ranges[name] = unique_vals
    for row_num, val in enumerate(unique_vals, start=1):
        ws_data.cell(row=row_num, column=col_idx, value=val)
    col_idx += 1

# -------------------------
# Step 2: Set headers in entry sheet
# -------------------------
all_fields = top_fields + [f for f in fields_metadata.keys() if f not in top_fields]
for idx, field in enumerate(all_fields, start=1):
    ws_entry.cell(row=1, column=idx, value=field)

# -------------------------
# Step 3: Apply data validation
# -------------------------
# Fixed top-level fields
for idx, field in enumerate(top_fields, start=1):
    dv = DataValidation(
        type="list",
        formula1=f"=DropdownData!${get_column_letter(col_idx-1)}$1:${get_column_letter(col_idx-1)}${len(linked_products[field])+1}",
        allow_blank=True
    )
    ws_entry.add_data_validation(dv)
    dv.add(f"{get_column_letter(idx)}2:{get_column_letter(idx)}{max_rows+1}")

# Dependent dropdowns (cascading) using named ranges
dv_idx = len(top_fields) + 1
for dep_field in [f for f in all_fields if f not in top_fields]:
    for base_field in top_fields:
        for base_val in linked_products[base_field]:
            name = f"{base_field}_{base_val}_{dep_field}".replace(" ", "_")
            if name in named_ranges:
                dv = DataValidation(
                    type="list",
                    formula1=f"=DropdownData!${get_column_letter(dv_idx)}$1:${get_column_letter(dv_idx)}${len(named_ranges[name])}",
                    allow_blank=True
                )
                ws_entry.add_data_validation(dv)
                dv.add(f"{get_column_letter(dv_idx)}2:{get_column_letter(dv_idx)}{max_rows+1}")
                dv_idx += 1

# -------------------------
# Step 4: Prefill variable fields
# -------------------------
for idx, field in enumerate(all_fields, start=1):
    if field in fields_metadata and fields_metadata[field]['field_type'] == 'variable':
        default_val = fields_metadata[field].get('default', fields_metadata[field].get('typical_min', ''))
        for r in range(2, max_rows+2):
            ws_entry.cell(row=r, column=idx, value=default_val)

# -------------------------
# Step 5: Conditional formatting for mandatory fields
# -------------------------
fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
for idx, field in enumerate(all_fields, start=1):
    is_mandatory = fields_metadata.get(field, {}).get('mandatory', False) or field in top_fields
    if is_mandatory:
        ws_entry.conditional_formatting.add(
            f"{get_column_letter(idx)}2:{get_column_letter(idx)}{max_rows+1}",
            CellIsRule(operator='equal', formula=['""'], stopIfTrue=True, fill=fill)
        )

# -------------------------
# Step 6: Save workbook
# -------------------------
os.makedirs("output", exist_ok=True)
output_path = "output/guided_product_entry_cascading.xlsx"
wb.save(output_path)
print(f"Excel template created: {output_path}")
