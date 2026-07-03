import json
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

# ── Row fill colours ──────────────────────────────────────────────────────────
_FILL_HEADER     = PatternFill("solid", fgColor="1F4E79")   # dark blue
_FILL_REQUIRED   = PatternFill("solid", fgColor="FFF2CC")   # amber  – must fill
_FILL_OPTIONAL   = PatternFill("solid", fgColor="EBF3FF")   # sky    – can fill
_FILL_STRUCTURAL = PatternFill("solid", fgColor="F2F2F2")   # grey   – do not edit

_FONT_HEADER = Font(color="FFFFFF", bold=True)
_FONT_BOLD   = Font(bold=True)

# Column widths (characters)
_COL_WIDTHS = {
    "Path":        52,
    "Type":        10,
    "Required":    10,
    "Description": 60,
    "Ref":         30,
    "Writable":    10,
    "Value":       40,
    "Comment":     40,
}

def resolve_ref(ref, root_schema):
    """Resolve local $ref within the schema."""
    if not ref.startswith("#/"):
        raise ValueError(f"Only local refs are supported: {ref}")
    parts = ref.lstrip("#/").split("/")
    node = root_schema
    for p in parts:
        node = node[p]
    return node

def is_writable(schema):
    if schema.get("readOnly"):
        return False
    schema_type = schema.get("type")
    if schema_type in ["string", "number", "boolean", "integer"]:
        return True
    if schema_type == "array":
        item_type = schema.get("items", {}).get("type")
        return item_type in ["string", "number", "boolean", "integer"]
    return False

def extract_fields(schema, root_schema=None, path="", visited_refs=None, array_level=0):
    if root_schema is None:
        root_schema = schema
    if visited_refs is None:
        visited_refs = set()

    fields = []

    # Handle $ref first
    if "$ref" in schema:
        ref_path = schema["$ref"]
        if ref_path in visited_refs:
            # Circular ref — emit a stub to avoid infinite recursion
            fields.append({
                "Path":        path,
                "Type":        "ref",
                "Required":    "Yes" if schema.get("minItems", 0) > 0 else "No",
                "Description": f"Reference to {ref_path}",
                "Ref":         ref_path,
                "Writable":    "No",
                "Value":       schema.get("default", ""),
                "Enum":        [],
            })
            return fields
        # Pass a new set (current ancestry + this ref) so sibling paths are unaffected
        child_visited = visited_refs | {ref_path}
        ref_schema = resolve_ref(ref_path, root_schema)
        fields.extend(extract_fields(ref_schema, root_schema, path, child_visited, array_level))
        return fields

    schema_type = schema.get("type")

    if schema_type == "object" and "properties" in schema:
        required = schema.get("required", [])
        for prop, subschema in schema["properties"].items():
            prop_path = f"{path}.{prop}" if path else prop
            desc = subschema.get("description", "")
            enum_values = subschema.get("enum", [])
            if enum_values:
                enum_str = "Must be one of: " + ", ".join(str(v) for v in enum_values)
                desc = f"{desc}\n{enum_str}" if desc else enum_str
            field = {
                "Path":        prop_path,
                "Type":        subschema.get("type", "object") if "$ref" not in subschema else "ref",
                "Required":    "Yes" if prop in required else "No",
                "Description": desc,
                "Ref":         subschema.get("$ref", ""),
                "Writable":    "Yes" if is_writable(subschema) else "No",
                "Value":       subschema.get("default", ""),
                "Enum":        enum_values,
            }
            fields.append(field)
            # Each sibling property gets its own copy so visited refs don't bleed across
            fields.extend(extract_fields(subschema, root_schema, prop_path, set(visited_refs), array_level))

    elif schema_type == "array" and "items" in schema:
        item_schema = schema["items"]
        # Recurse into items using [0] notation for this level
        item_path = f"{path}[0]" if path else "[0]"
        fields.extend(extract_fields(item_schema, root_schema, item_path, set(visited_refs), array_level + 1))

    return fields

def schema_to_excel(schema_file, excel_file):
    with open(schema_file, "r", encoding="utf-8") as f:
        schema = json.load(f)

    fields = extract_fields(schema)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Schema Mapping"

    HEADERS = ["Path", "Type", "Required", "Description", "Ref", "Writable", "Value", "Comment"]
    VALUE_IDX = HEADERS.index("Value")  # 0-based

    # ── Header row ────────────────────────────────────────────────────────────
    ws.append(HEADERS)
    for cell in ws[1]:
        cell.fill      = _FILL_HEADER
        cell.font      = _FONT_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.row_dimensions[1].height = 20

    # ── Data rows ─────────────────────────────────────────────────────────────
    enum_validations = {}   # formula_str -> DataValidation object

    for row_idx, field in enumerate(fields, start=2):
        writable  = field.get("Writable") == "Yes"
        required  = field.get("Required") == "Yes"
        enum_vals = field.get("Enum", [])

        raw_val = field.get("Value", "") or ""
        if isinstance(raw_val, (list, dict)):
            raw_val = json.dumps(raw_val)

        row_data = [
            field.get("Path", ""),
            field.get("Type", ""),
            field.get("Required", ""),
            field.get("Description", ""),
            field.get("Ref", ""),
            field.get("Writable", ""),
            raw_val,
            "",   # Comment — always blank
        ]

        ws.append(row_data)

        # Pick row fill
        if not writable:
            fill = _FILL_STRUCTURAL
        elif required:
            fill = _FILL_REQUIRED
        else:
            fill = _FILL_OPTIONAL

        for col_idx, cell in enumerate(ws[row_idx]):
            cell.fill = fill
            cell.alignment = Alignment(vertical="top", wrap_text=(col_idx == 3))  # wrap Description

        # Keep Value cell white so it stands out as editable
        if writable:
            ws[row_idx][VALUE_IDX].fill = PatternFill("solid", fgColor="FFFFFF")

        # ── Dropdown validation for enum fields ───────────────────────────────
        if writable and enum_vals:
            formula = '"' + ",".join(str(v) for v in enum_vals) + '"'
            if formula not in enum_validations:
                dv = DataValidation(
                    type="list",
                    formula1=formula,
                    allow_blank=True,
                    showDropDown=False,
                    showErrorMessage=True,
                    errorTitle="Invalid value",
                    error="Please select one of the allowed values from the dropdown.",
                )
                ws.add_data_validation(dv)
                enum_validations[formula] = dv
            value_cell_ref = f"{get_column_letter(VALUE_IDX + 1)}{row_idx}"
            enum_validations[formula].add(value_cell_ref)

    # ── Column widths ─────────────────────────────────────────────────────────
    for col_idx, header in enumerate(HEADERS, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = _COL_WIDTHS.get(header, 15)

    # ── Freeze header row ─────────────────────────────────────────────────────
    ws.freeze_panes = "B2"   # freeze header row and Path column

    wb.save(excel_file)
    print(f"Excel saved to {excel_file}")
