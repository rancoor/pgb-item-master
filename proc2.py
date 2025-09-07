import json
import os
from itertools import product
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import PatternFill
from openpyxl.formatting.rule import CellIsRule

# -------------------------
# Load schema
# -------------------------
with open("output/linked_guided_form_schema.json") as f:
    schema = json.load(f)

fields_metadata = schema['fields']['products']
linked_products = schema['linked_conditional_autofill']['products']

top_fields = list(linked_products.keys())
all_fields = list(fields_metadata.keys())
max_rows = 100

# -------------------------
# Workbook setup
# -------------------------
wb = Workbook()
ws_data = wb.active
ws_data.title = "DropdownData"
ws_entry = wb.create_sheet("ProductEntry")

named_ranges = {}  # name -> (col_idx, number of values)
col_idx = 1

# -------------------------
# Step 1: Write dropdowns in data sheet
# -------------------------
# Top-level fixed fields
for field in top_fields:
    vals = list(linked_products[field].keys())
    for r, val in enumerate(vals, start=1):
        ws_data.cell(row=r, column=col_idx, value=val)
    name = field.replace(" ", "_")
    wb.create_named_range(name, ws_data, f"{get_column_letter(col_idx)}1:{get_column_letter(col_idx)}{len(vals)}")
    named_ranges[name] = (col_idx, len(vals))
    col_idx += 1

# Dependent fields (multi-level)
for dep_field in all_fields:
    if dep_field not in top_fields and fields_metadata[dep_field]['field_type'] != 'variable':
        # Find all combinations of upstream values leading to this dependent
        combos = []
        for base_field in top_fields:
            for base_val, dependents in linked_products[base_field].items():
                if dep_field in dependents:
                    combos.append([(base_field, base_val)])
        # Flatten combinations (support multiple base fields)
        for combo in combos:
            allowed_vals = linked_products[combo[0][0]][combo[0][1]][dep_field]
            # Named range name: base1_val1_base2_val2_depField
            name_parts = [f"{b}_{v}" for b, v in combo] + [dep_field]
            range_name = "_".join([p.replace(" ", "_") for p in name_parts])
            for r, val in enumerate(allowed_vals, start=1):
                ws_data.cell(row=r, column=col_idx, value=val)
            wb.create_named_range(range_name, ws_data, f"{get_column_letter(col_idx)}1:{get_column_letter(col_idx)}{len(allowed_vals)}")
            named_ranges[range_name] = (col_idx, len(allowed_vals))
            col_idx += 1

# -------------------------
# Step 2: Write headers in entry sheet
# -------------------------
col_map = {}
col_index = 1
for field in top_fields + [f for f in all_fields if f not in top_fields]:
    ws_entry.cell(row=1, column=col_index, value=field)
    col_map[field] = col_index
    col_index += 1
# Add variable fields at the end
for field in all_fields:
    if fields_metadata[field]['field_type'] == 'variable':
        ws_entry.cell(row=1, column=col_index, value=field)
        col_map[field] = col_index
        col_index += 1

# -------------------------
# Step 3: Apply cascading data validation
# -------------------------
for field, col in col_map.items():
    if field in top_fields:
        # Top-level dropdown
        dv = DataValidation(type="list",
                            formula1=f"={field.replace(' ', '_')}",
                            allow_blank=True)
        ws_entry.add_data_validation(dv)
        dv.add(f"{get_column_letter(col)}2:{get_column_letter(col)}{max_rows+1}")
    elif fields_metadata[field]['field_type'] != 'variable':
        # Dependent dropdowns
        # Build INDIRECT formula for multiple upstream fields
        # Example formula for one upstream: =INDIRECT(SUBSTITUTE(A2," ","") & "_RAM")
        # For multi-upstream: =INDIRECT(SUBSTITUTE(A2," ","") & "_" & SUBSTITUTE(B2," ","") & "_RAM")
        upstream_fields = [b for b in top_fields if any(field in d for d in linked_products[b].values())]
        if upstream_fields:
            formula_parts = [f'SUBSTITUTE({get_column_letter(col_map[b])}2," ","")' for b in upstream_fields]
            formula = '=INDIRECT("' + '_'.join(['" & ' + part + ' & "' for part in formula_parts]) + f"_{field.replace(' ','_')}\""
            dv = DataValidation(type="list", formula1=formula, allow_blank=True)
            ws_entry.add_data_validation(dv)
            dv.add(f"{get_column_letter(col)}2:{get_column_letter(col)}{max_rows+1}")
    elif fields_metadata[field]['field_type'] == 'variable':
        default_val = fields_metadata[field].get('default', fields_metadata[field].get('typical_min', ''))
        for r in range(2, max_rows+2):
            ws_entry.cell(row=r, column=col, value=default_val)

# -------------------------
# Step 4: Conditional formatting for mandatory fields
# -------------------------
fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
for field, col in col_map.items():
    is_mandatory = fields_metadata.get(field, {}).get('mandatory', False) or field in top_fields
    if is_mandatory:
        ws_entry.conditional_formatting.add(
            f"{get_column_letter(col)}2:{get_column_letter(col)}{max_rows+1}",
            CellIsRule(operator='equal', formula=['""'], stopIfTrue=True, fill=fill)
        )

# -------------------------
# Step 5: Save workbook
# -------------------------
os.makedirs("output", exist_ok=True)
wb.save("output/guided_product_entry_multilevel.xlsx")
print("Excel template created: output/guided_product_entry_multilevel.xlsx")
