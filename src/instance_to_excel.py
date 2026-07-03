import json
import openpyxl

_TYPE_NAMES = {
    "str": "string",
    "int": "integer",
    "float": "number",
    "bool": "boolean",
    "NoneType": "null",
}

def is_primitive(value):
    # None (JSON null) is treated as primitive so it doesn't break array type detection
    return isinstance(value, (str, int, float, bool)) or value is None

def _json_type(value):
    return _TYPE_NAMES.get(type(value).__name__, type(value).__name__)

def extract_instance_fields(data, path=""):
    """
    Flatten JSON for Excel:
    - Keep primitive arrays (including multi-dimensional) intact
    - Recurse into dicts
    - Recurse into arrays only if they contain objects
    """
    fields = []

    if isinstance(data, dict):
        for key, value in data.items():
            prop_path = f"{path}.{key}" if path else key
            if value is None:
                # Skip null values — excel_to_instance ignores empty cells anyway
                continue
            elif is_primitive(value):
                fields.append({
                    "Path": prop_path,
                    "Type": _json_type(value),
                    "Value": value,
                })
            elif isinstance(value, list):
                # Check if list contains only primitives/nested arrays (no objects)
                if all(is_primitive(i) or isinstance(i, list) for i in value):
                    # Primitive or nested array → keep as-is
                    fields.append({
                        "Path": prop_path,
                        "Type": "array",
                        "Value": value,
                    })
                else:
                    # Contains objects → recurse into each object
                    for i, item in enumerate(value):
                        item_path = f"{prop_path}[{i}]"
                        fields.extend(extract_instance_fields(item, item_path))
            else:
                # Recurse into dict
                fields.extend(extract_instance_fields(value, prop_path))

    elif isinstance(data, list):
        # Handle top-level list
        if all(is_primitive(i) or isinstance(i, list) for i in data):
            fields.append({
                "Path": path,
                "Type": "array",
                "Value": data,
            })
        else:
            for i, item in enumerate(data):
                item_path = f"{path}[{i}]"
                fields.extend(extract_instance_fields(item, item_path))

    return fields

def instance_to_excel(instance_file, excel_file):
    with open(instance_file, "r", encoding="utf-8") as f:
        data = json.load(f)

    fields = extract_instance_fields(data)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Instance Mapping"
    headers = ["Path", "Type", "Value"]
    ws.append(headers)

    for field in fields:
        row = []
        for h in headers:
            val = field.get(h, "")
            if isinstance(val, (dict, list)):  
                val = json.dumps(val)   # stringify complex defaults
            row.append(val)
        ws.append(row)

    wb.save(excel_file)
    print(f"Excel saved to {excel_file}")

# Example usage
# instance_to_excel("../files/input/0.6.1/sample_instance/DigitalFacilityRecord_instance.json", "../files/output/0.6.1/sample_instance/DigitalFacilityRecord_instance_mapping.xlsx")
