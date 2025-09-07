import json
import re

class GuidedFormEngine:
    def __init__(self, schema_file):
        with open(schema_file) as f:
            self.schema = json.load(f)

        self.fields = {**self.schema['fields']['products'], **self.schema['fields']['released_products']}
        self.conditional_rules = self.schema.get('conditional_autofill_rules', [])

    def validate_field(self, field_name, value):
        if field_name not in self.fields:
            return False, f"Unknown field {field_name}"

        rules = self.fields[field_name]

        if rules.get('mandatory', False) and (value is None or value == ''):
            return False, "Field is mandatory"

        if 'default' in rules and (value is None or value == ''):
            value = rules['default']

        if 'max_length' in rules and isinstance(value, str):
            if len(value) > rules['max_length']:
                return False, f"Length exceeds max {rules['max_length']}"

        return True, None

    def autofill(self, current_data):
        suggestions = {}

        for field, rules in self.fields.items():
            if field not in current_data or current_data[field] in [None, '']:
                if 'default' in rules:
                    suggestions[field] = rules['default']

        for cond in self.conditional_rules:
            match = re.match(r"If (.+)=(.+) then (.+)=(.+)", cond)
            if match:
                cond_field, cond_val, target_field, target_val = match.groups()
                if cond_field in current_data and str(current_data[cond_field]) == cond_val:
                    if target_field not in current_data or current_data[target_field] in [None, '']:
                        suggestions[target_field] = target_val

        return suggestions

    def validate_data(self, data):
        errors = {}
        for field, value in data.items():
            valid, msg = self.validate_field(field, value)
            if not valid:
                errors[field] = msg
        return errors
