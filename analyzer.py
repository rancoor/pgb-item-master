import pandas as pd
import json
import numpy as np
import os

def detect_field_type(col):
    if pd.api.types.is_numeric_dtype(col):
        unique_ratio = col.nunique(dropna=True) / max(len(col.dropna()), 1)
        return 'variable' if unique_ratio > 0.1 else 'fixed'
    else:
        return 'fixed' if col.nunique(dropna=True) <= 50 else 'variable'

def analyze_field(col, attribute_type):
    rules = {}
    if pd.api.types.is_numeric_dtype(col):
        rules['type'] = 'numeric'
        rules['min'] = float(col.min(skipna=True))
        rules['max'] = float(col.max(skipna=True))
        if attribute_type == 'variable':
            rules['typical_min'] = float(col.quantile(0.1))
            rules['typical_max'] = float(col.quantile(0.9))
        else:
            rules['default'] = float(col.dropna().mode().iloc[0]) if not col.isnull().all() else None
    else:
        rules['type'] = 'string'
        col_non_null = col.dropna().astype(str)
        if attribute_type == 'fixed':
            rules['allowed_values'] = col_non_null.unique().tolist()
            rules['default'] = col_non_null.mode().iloc[0] if not col_non_null.empty else None
    rules['mandatory'] = not col.isnull().any()
    rules['field_type'] = attribute_type
    return rules

def build_linked_rules(df, fixed_fields):
    linked_rules = {}
    for base_field in fixed_fields:
        linked_rules[base_field] = {}
        for val in df[base_field].dropna().unique():
            filtered = df[df[base_field] == val]
            dependent_fields = {}
            for f in fixed_fields:
                if f != base_field:
                    vals = filtered[f].dropna().unique().tolist()
                    if vals:
                        # convert all values to str or float for JSON compatibility
                        vals_safe = [float(v) if isinstance(v, (int, np.integer, np.float64)) else str(v) for v in vals]
                        dependent_fields[f] = vals_safe
            linked_rules[base_field][str(val)] = dependent_fields
    return linked_rules

def analyze_file(file_path):
    df = pd.read_excel(file_path, engine='openpyxl')
    field_types = {col: detect_field_type(df[col]) for col in df.columns}
    analysis = {col: analyze_field(df[col], field_types[col]) for col in df.columns}
    fixed_fields = [col for col, t in field_types.items() if t == 'fixed']
    linked_rules = build_linked_rules(df, fixed_fields)
    return analysis, linked_rules

def safe_convert(obj):
    if isinstance(obj, np.integer): return int(obj)
    if isinstance(obj, np.floating): return float(obj)
    if isinstance(obj, np.ndarray): return obj.tolist()
    return obj

def main():
    products_file = "products.xlsx"
    released_file = "released_products.xlsx"

    products_analysis, products_linked = analyze_file(products_file)
    released_analysis, released_linked = analyze_file(released_file)

    schema = {
        "fields": {
            "products": products_analysis,
            "released_products": released_analysis
        },
        "linked_conditional_autofill": {
            "products": products_linked,
            "released_products": released_linked
        }
    }

    os.makedirs("output", exist_ok=True)
    output_path = "output/linked_guided_form_schema.json"

    with open(output_path, "w") as f:
        json.dump(schema, f, indent=4, default=safe_convert)

    print(f"Schema successfully generated: {output_path}")

if __name__ == "__main__":
    main()
