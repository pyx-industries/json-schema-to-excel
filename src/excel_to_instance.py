import json
import openpyxl
import re

def parse_path(path):
    """
    Convert a flattened path string into a list of keys/indices.
    Example: "a.b[0].c" -> ["a", "b", 0, "c"]
    """
    parts = re.split(r'\.(?![^\[]*\])', path)  # split on dots not inside []
    result = []
    for part in parts:
        # extract indices
        indices = re.findall(r'\[([0-9]+)\]', part)
        key = re.sub(r'\[[0-9]+\]', '', part)
        if key:
            result.append(key)
        for idx in indices:
            result.append(int(idx))
    return result

def normalize_path(path_parts):
    """Replace all list indices with 0 for required-status lookups."""
    return tuple(0 if isinstance(p, int) else p for p in path_parts)

def set_value(target, path_parts, value):
    """
    Recursively set value in dict/list based on path parts.
    """
    current = target
    for i, p in enumerate(path_parts):
        is_last = i == len(path_parts) - 1
        if is_last:
            current[p] = value
        else:
            nxt = path_parts[i + 1]
            if isinstance(p, int):
                # Ensure list large enough
                while len(current) <= p:
                    current.append({} if not isinstance(nxt, int) else [])
                # Replace a non-container that was previously set as a leaf
                if not isinstance(current[p], (dict, list)):
                    current[p] = [] if isinstance(nxt, int) else {}
                current = current[p]
            else:
                # Replace a non-container that was previously set as a leaf
                if p not in current or not isinstance(current[p], (dict, list)):
                    current[p] = [] if isinstance(nxt, int) else {}
                current = current[p]

def _is_object_container(node):
    """Return True if node is a dict or a list containing dicts/lists (i.e. not a primitive array)."""
    if isinstance(node, dict):
        return True
    if isinstance(node, list):
        return any(isinstance(item, (dict, list)) for item in node)
    return False

def has_required_data(node, path_parts, required_map):
    """
    Return True if the node contains at least one required leaf field with actual data.
    Containers are not counted as data themselves — only primitive leaves are.
    """
    if not isinstance(node, (dict, list)):
        # Primitive leaf: it exists with data; required if its path is in required_map
        return required_map.get(normalize_path(path_parts), False)

    if isinstance(node, list):
        if not _is_object_container(node):
            # Primitive list (e.g. ["Facility"]): treat as a leaf
            return required_map.get(normalize_path(path_parts), False)
        for i, item in enumerate(node):
            if has_required_data(item, path_parts + [i], required_map):
                return True
        return False

    # dict
    for k, v in node.items():
        if has_required_data(v, path_parts + [k], required_map):
            return True
    return False

def prune_instance(node, path_parts, required_map):
    """
    Remove container nodes (objects / arrays-of-objects) that are neither required
    nor contain any required leaf field with actual data.
    Primitive values and primitive arrays are always kept.
    """
    if isinstance(node, dict):
        result = {}
        for k, v in node.items():
            child_path = path_parts + [k]
            if _is_object_container(v):
                child_norm = normalize_path(child_path)
                if required_map.get(child_norm, False) or has_required_data(v, child_path, required_map):
                    result[k] = prune_instance(v, child_path, required_map)
            else:
                result[k] = v
        return result

    if isinstance(node, list):
        result = []
        for i, item in enumerate(node):
            child_path = path_parts + [i]
            if _is_object_container(item):
                child_norm = normalize_path(child_path)
                if required_map.get(child_norm, False) or has_required_data(item, child_path, required_map):
                    result.append(prune_instance(item, child_path, required_map))
            else:
                result.append(item)
        return result

    return node

def excel_to_instance(excel_file, json_file):
    wb = openpyxl.load_workbook(excel_file)
    ws = wb.active

    # Read header row and map header names to column indexes
    headers = [str(cell.value).strip().lower() if cell.value else "" for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    header_map = {name: idx for idx, name in enumerate(headers)}

    required_headers = ["path", "type", "value"]
    for h in required_headers:
        if h not in header_map:
            raise ValueError(f"Missing required header: '{h}' in Excel file")

    has_required_col = "required" in header_map
    instance = {}
    required_map = {}

    for row in ws.iter_rows(min_row=2, values_only=True):
        path = row[header_map["path"]]
        type_ = row[header_map["type"]]
        value = row[header_map["value"]]

        if not path:
            continue

        path_parts = parse_path(path)

        # Collect required status for every path before any early-continue
        if has_required_col:
            req_val = row[header_map["required"]]
            is_req = isinstance(req_val, str) and req_val.strip().lower() == "yes"
            required_map[normalize_path(path_parts)] = is_req

        # Container-type rows are structural, not leaf values
        if type_ in ("ref", "object"):
            continue

        if value is None:
            continue

        # Restore JSON types
        if type_ in ("array", "dict"):
            try:
                value = json.loads(value)
            except Exception:
                continue  # unparseable array/dict value is structural metadata, not a leaf
            if type_ == "array" and not isinstance(value, list):
                value = [value]
        elif type_ in ("int", "integer"):
            try:
                value = int(value)
            except Exception:
                pass
        elif type_ in ("float", "number"):
            try:
                value = float(value)
            except Exception:
                pass
        elif type_ in ("bool", "boolean"):
            if isinstance(value, str):
                value = value.lower() in ("true", "1")
        elif type_ == "string":
            if isinstance(value, str) and len(value) >= 2 and value[0] == '"' and value[-1] == '"':
                try:
                    parsed = json.loads(value)
                    if isinstance(parsed, str):
                        value = parsed
                except Exception:
                    value = value[1:-1]
            elif not isinstance(value, str):
                value = str(value)

        set_value(instance, path_parts, value)

    if required_map:
        instance = prune_instance(instance, [], required_map)

    with open(json_file, "w", encoding="utf-8") as f:
        json.dump(instance, f, indent=2)

    print(f"JSON instance saved to {json_file}")


# Example usage
# excel_to_instance("../files/output/tests/FacilityRecord_instance_mapping_v2.xlsx", "../files/output/tests/FacilityRecord_instance_mapping_v2.json")
