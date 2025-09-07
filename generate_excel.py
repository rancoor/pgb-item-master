import pandas as pd
import json
import os

def analyze_file_fast(file_path):
    df = pd.read_excel(file_path, engine='openpyxl')

    # Determine fixed/variable fields
    field_types = {}
    for col in df.columns:
        if pd.api.types.is_numeric_dtype(df[col]):
            unique_ratio = df[col].nunique(dropna=True) / max(len(df[col].dropna()),1)
            field_types[col] = 'variable' if unique_ratio > 0.1 else 'fixed'
        else:
            field_types[col] = 'fixed' if df[col].nunique(dropna=True) <= 50 else 'variable'

    # Build analysis
    analysis = {}
    for col in df.columns:
        attr_type = field_types[col]
        series = df[col].dropna()
        if pd.api.types.is_numeric_dtype(series):
            rules = {
                'type':'numeric',
                'min': float(series.min()),
                'max': float(series.max()),
                'mandatory': series.isnull().sum() == 0,
                'field_type': attr_type
            }
            if attr_type == 'variable':
                rules['typical_min'] = float(series.quantile(0.1))
                rules['typical_max'] = float(series.quantile(0.9))
            else:
                rules['default'] = float(series.mode().iloc[0]) if not series.empty else None
        else:
            rules = {
                'type':'string',
                'max_length': series.map(len).max() if not series.empty else 0,
                'mandatory': series.isnull().sum() == 0,
                'field_type': attr_type
            }
            if attr_type == 'fixed' and not series.empty:
                rules['allowed_values'] = series.unique().tolist()
                rules['default'] = series.mode().iloc[0]
        analysis[col] = rules

    # Build linked rules efficiently
    linked_rules = {}
    fixed_fields = [col for col, t in field_types.items() if t=='fixed']
    for base_field in fixed_fields:
        linked_rules[base_field] = {}
        grouped = df.groupby(base_field)
        for base_val, group in grouped:
            dependents = {}
            for f in fixed_fields:
                if f == base_field:
                    continue
                vals = group[f].dropna().unique().tolist()
                if vals:
                    # convert numeric types to float, strings stay as str
                    dependents[f] = [float(v) if isinstance(v,(int,float)) else str(v) for v in vals]
            linked_rules[base_field][str(base_val)] = dependents

    return analysis, linked_rules

def main():
    products_file = 'products.xlsx'
    released_file = 'released_products.xlsx'

    prod_analysis, prod_linked = analyze_file_fast(products_file)
    rel_analysis, rel_linked = analyze_file_fast(released_file)

    schema = {
        'fields': {
            'products': prod_analysis,
            'released_products': rel_analysis
        },
        'linked_conditional_autofill': {
            'products': prod_linked,
            'released_products': rel_linked
        }
    }

    os.makedirs("output", exist_ok=True)
    out_file = "output/linked_guided_form_schema.json"
    with open(out_file,'w') as f:
        json.dump(schema, f, indent=4)

    print("Schema successfully generated:", out_file)

if __name__=="__main__":
    main()
