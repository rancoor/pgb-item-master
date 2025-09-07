import os
import pandas as pd
from rule_engine import GuidedFormEngine
import re

def is_valid_sequence(entity_type, value, existing_numbers):
    pattern = r"^A\d{6}$" if entity_type=="products" else r"^Z\d{7}$"
    if not re.match(pattern, value):
        return False, f"Invalid sequence. Must match {pattern}"
    if value in existing_numbers:
        return False, "Duplicate number detected"
    return True, None

def load_existing_numbers(save_file, entity_type):
    if os.path.exists(save_file):
        try:
            df = pd.read_excel(save_file, sheet_name=entity_type)
            key_field = "PRODUCTNUMBER" if entity_type=="products" else "ITEMNUMBER"
            return set(df[key_field].astype(str).tolist())
        except:
            return set()
    return set()

def save_to_excel(data, entity_type, filename):
    df = pd.DataFrame(data)
    if os.path.exists(filename):
        with pd.ExcelWriter(filename, mode='a', engine='openpyxl', if_sheet_exists='overlay') as writer:
            try:
                df_existing = pd.read_excel(filename, sheet_name=entity_type)
                df = pd.concat([df_existing, df], ignore_index=True)
            except ValueError:
                pass
            df.to_excel(writer, sheet_name=entity_type, index=False)
    else:
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name=entity_type, index=False)
    print(f"Saved {len(data)} entries to {filename} under sheet '{entity_type}'")

# ---------------- Guided Entry for Single Row ----------------

def run_cli_single(schema_file, entity_type, existing_numbers):
    engine = GuidedFormEngine(schema_file)
    data = {}

    print(f"\n=== Guided Data Entry for {entity_type} ===")
    print("Press Enter to skip optional fields or accept default/autofill.\n")

    for field in engine.schema['fields'][entity_type]:
        while True:
            rules = engine.fields[field]
            default = rules.get('default', '')
            prompt = f"{field} (default: {default}): "
            value = input(prompt).strip()

            if value == '' and default != '':
                value = default

            valid, msg = engine.validate_field(field, value)
            if valid:
                data[field] = value
                if field in ["PRODUCTNUMBER", "ITEMNUMBER"]:
                    existing_numbers.add(value)
                break
            else:
                print(f"Invalid input: {msg}. Please try again.")

        # Apply autofill rules
        suggestions = engine.autofill(data)
        for s_field, s_val in suggestions.items():
            if s_field not in data or data[s_field] in [None, '']:
                print(f"Autofill suggestion: {s_field} = {s_val}")
                data[s_field] = s_val

    return data

# ---------------- Batch Import from Excel ----------------

def batch_import(schema_file, entity_type, batch_file, save_file="entered_data.xlsx"):
    engine = GuidedFormEngine(schema_file)
    existing_numbers = load_existing_numbers(save_file, entity_type)

    df_batch = pd.read_excel(batch_file, engine='openpyxl')
    processed_rows = []

    key_field = "PRODUCTNUMBER" if entity_type=="products" else "ITEMNUMBER"

    for idx, row in df_batch.iterrows():
        row_data = {}
        for field in engine.schema['fields'][entity_type]:
            value = row.get(field, None)
            if pd.isna(value):
                value = engine.fields[field].get('default', '')
            row_data[field] = value

        # Apply conditional autofill
        suggestions = engine.autofill(row_data)
        for s_field, s_val in suggestions.items():
            if s_field not in row_data or row_data[s_field] in [None, '']:
                row_data[s_field] = s_val

        # Validate all fields
        errors = engine.validate_data(row_data)
        if errors:
            print(f"Row {idx+1} has validation errors: {errors}. Skipping this row.")
            continue

        processed_rows.append(row_data)

    if processed_rows:
        save_to_excel(processed_rows, entity_type, save_file)
        print(f"Batch import complete. {len(processed_rows)} rows saved.")
    else:
        print("No rows were saved. Check for errors in your batch file.")

# ---------------- Main CLI ----------------

if __name__ == "__main__":
    schema_file = "output/guided_form_schema_fixed.json"

    while True:
        entity_type = input("Enter entity type (products/released_products): ").strip().lower()
        if entity_type in ['products', 'released_products']:
            break
        else:
            print("Invalid entity type. Please type 'products' or 'released_products'.")

    while True:
        mode = input("Select mode: (1) Single entry, (2) Batch import from Excel: ").strip()
        if mode in ['1', '2']:
            break
        else:
            print("Invalid selection. Type 1 or 2.")

    if mode == '1':
        existing_numbers = load_existing_numbers("entered_data.xlsx", entity_type)
        while True:
            row_data = run_cli_single(schema_file, entity_type, existing_numbers)
            save_to_excel([row_data], entity_type, "entered_data.xlsx")
            cont = input("Add another entry? (y/n): ").strip().lower()
            if cont != 'y':
                break
    else:
        batch_file = input("Enter the path to your Excel batch file: ").strip()
        batch_import(schema_file, entity_type, batch_file)

    print("All entries processed. Exiting.")
