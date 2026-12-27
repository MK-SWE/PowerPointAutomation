from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.chart.data import CategoryChartData
from utils import clean_numeric
from decimal import Decimal, InvalidOperation
from xml.etree import ElementTree as ET
import io
import re
import zipfile

PLACEHOLDER_PATTERN = re.compile(r"\{\{\s*(.*?)\s*\}\s*\}", re.DOTALL)
REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
SS_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
OFFICE_REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _placeholder_key(raw_key):
    return re.sub(r"\s+", "", raw_key.strip())


def replace_placeholders_in_string(text, data):
    """
    Replace placeholders in plain XML/text content.
    Allows whitespace or line breaks before the closing braces, which can happen
    inside embedded Office XML such as chart workbooks.
    """
    if not text or "{{" not in text:
        return text, False

    modified = False

    def _replacement(match):
        nonlocal modified
        key = match.group(1).strip()
        compact_key = _placeholder_key(key)
        if key in data:
            modified = True
            return str(data[key])
        if compact_key in data:
            modified = True
            return str(data[compact_key])
        return match.group(0)

    return PLACEHOLDER_PATTERN.sub(_replacement, text), modified

# ----------------------------
# 1. CORE REPLACEMENT HELPERS
# ----------------------------

def update_chart_data(chart, data):
    """
    Replace chart data if series names contain placeholders.
    Supports multiple placeholders in a single series name.
    """
    print(f"DEBUG: Processing Chart. Type: {chart.chart_type}")

    chart_data = CategoryChartData()

    # 1. Capture categories (if any)
    try:
        plot = chart.plots[0]
        categories = [c for c in plot.categories]
        print(f"DEBUG: Found {len(categories)} categories: {categories}")
        chart_data.categories = categories
    except Exception as e:
        print(f"DEBUG: Failed to read categories: {e}")
        return # Not a category chart or can't read it

    modified = False

    # 2. Process series
    for series_idx, series in enumerate(chart.series):
        name = series.name if series.name else f"Series {series_idx}"
        print(f"DEBUG: Checking series {series_idx}: '{name}'")

        placeholders = PLACEHOLDER_PATTERN.findall(name)
        if placeholders:
            print(f"DEBUG: Found placeholders in series {series_idx}: {placeholders}")
            new_name = name
            numeric_value = None

            for key in placeholders:
                clean_key = _placeholder_key(key)
                if clean_key in data:
                    val_str = str(data[clean_key])
                    print(f"DEBUG: Replacing '{{{{{key}}}}}' with '{val_str}'")
                    # Replace in name
                    new_name, _ = replace_placeholders_in_string(new_name, data)

                    # Try to see if this is our numeric data point
                    try:
                        potential_val = clean_numeric(val_str)
                        numeric_value = potential_val
                        print(f"DEBUG: Found potential numeric value: {numeric_value}")
                    except:
                        pass
                else:
                    print(f"DEBUG: Key '{clean_key}' not found in data")

            if numeric_value is not None:
                # Apply numeric value to all categories in this series
                values = [numeric_value] * len(categories)
                print(f"DEBUG: Updating series {series_idx} with new name '{new_name}' and values {values}")
                chart_data.add_series(new_name, values)
                modified = True
                continue
        else:
            print(f"DEBUG: No placeholders in series {series_idx}")

        # Keep existing series if no placeholders were successfully processed
        chart_data.add_series(name, series.values)

    if modified:
        print("DEBUG: Applying data replacement to chart")
        chart.replace_data(chart_data)
    else:
        print("DEBUG: No changes made to this chart")

def replace_in_text_frame(text_frame, data):
    """
    Replaces placeholders in a text frame while preserving formatting (runs) if possible.
    Handles broken placeholders (split across runs) by falling back to paragraph-level replacement.
    """
    if not text_frame:
        return

    for paragraph in text_frame.paragraphs:
        # 1. Try run-level replacement first (preserves formatting best)
        for run in paragraph.runs:
            run.text, _ = replace_placeholders_in_string(run.text, data)

        # 2. Check if there are still placeholders left (potentially split across runs)
        p_text = paragraph.text
        p_text, modified = replace_placeholders_in_string(p_text, data)
        if modified:
            # Fallback to paragraph-level replacement
            paragraph.text = p_text


def _replace_placeholders_in_xlsx(xlsx_bytes, data):
    """
    Replace placeholders inside an embedded Excel workbook package.
    Chart edit-data tables store labels/values in these internal XML files.
    """
    changed = False
    output = io.BytesIO()

    with zipfile.ZipFile(io.BytesIO(xlsx_bytes), "r") as source:
        with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as target:
            for item in source.infolist():
                content = source.read(item.filename)

                if item.filename.endswith(".xml"):
                    try:
                        text = content.decode("utf-8")
                    except UnicodeDecodeError:
                        text = None

                    if text is not None:
                        text, modified = replace_placeholders_in_string(text, data)
                        if modified:
                            content = text.encode("utf-8")
                            changed = True

                target.writestr(item, content)

    return output.getvalue(), changed


def _xml_escape(value):
    text = str(value)
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _numeric_text(value):
    try:
        number = Decimal(str(value).replace(",", ""))
    except (InvalidOperation, ValueError):
        return None

    if number == number.to_integral_value():
        return str(number.quantize(Decimal("1")))
    return format(number.normalize(), "f")


def _column_number(column_letters):
    number = 0
    for char in column_letters:
        number = number * 26 + ord(char.upper()) - ord("A") + 1
    return number


def _column_letters(number):
    letters = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        letters = chr(ord("A") + remainder) + letters
    return letters


def _split_cell_ref(cell_ref):
    match = re.match(r"\$?([A-Za-z]+)\$?([0-9]+)$", cell_ref)
    if not match:
        return None
    return _column_number(match.group(1)), int(match.group(2))


def _parse_chart_formula(formula):
    if "!" not in formula:
        return None

    sheet_name, cell_range = formula.rsplit("!", 1)
    sheet_name = sheet_name.strip("'")
    parts = cell_range.split(":")
    start = _split_cell_ref(parts[0])
    end = _split_cell_ref(parts[-1])
    if not start or not end:
        return None
    return sheet_name, start, end


def _cells_in_range(start, end):
    start_col, start_row = start
    end_col, end_row = end

    for row in range(min(start_row, end_row), max(start_row, end_row) + 1):
        for col in range(min(start_col, end_col), max(start_col, end_col) + 1):
            yield f"{_column_letters(col)}{row}"


def _read_embedded_workbook_cells(xlsx_bytes):
    cells_by_sheet = {}

    with zipfile.ZipFile(io.BytesIO(xlsx_bytes), "r") as workbook:
        shared_strings = []
        if "xl/sharedStrings.xml" in workbook.namelist():
            root = ET.fromstring(workbook.read("xl/sharedStrings.xml"))
            for item in root.findall(f"{SS_NS}si"):
                text_parts = [node.text or "" for node in item.iter(f"{SS_NS}t")]
                shared_strings.append("".join(text_parts))

        sheet_targets = {}
        if "xl/workbook.xml" in workbook.namelist():
            workbook_root = ET.fromstring(workbook.read("xl/workbook.xml"))
            rel_targets = {}
            if "xl/_rels/workbook.xml.rels" in workbook.namelist():
                rel_root = ET.fromstring(workbook.read("xl/_rels/workbook.xml.rels"))
                for rel in rel_root.findall(f"{REL_NS}Relationship"):
                    rel_targets[rel.attrib["Id"]] = rel.attrib["Target"]

            for sheet in workbook_root.findall(f".//{SS_NS}sheet"):
                rel_id = sheet.attrib.get(f"{OFFICE_REL_NS}id")
                target = rel_targets.get(rel_id)
                if target:
                    if not target.startswith("xl/"):
                        target = f"xl/{target.lstrip('/')}"
                    sheet_targets[sheet.attrib["name"]] = target

        if not sheet_targets:
            sheet_targets["Sheet1"] = "xl/worksheets/sheet1.xml"

        for sheet_name, sheet_path in sheet_targets.items():
            if sheet_path not in workbook.namelist():
                continue

            cells = {}
            sheet_root = ET.fromstring(workbook.read(sheet_path))
            for cell in sheet_root.findall(f".//{SS_NS}c"):
                ref = cell.attrib.get("r")
                if not ref:
                    continue

                cell_type = cell.attrib.get("t")
                value_node = cell.find(f"{SS_NS}v")
                if cell_type == "s" and value_node is not None:
                    try:
                        cells[ref] = shared_strings[int(value_node.text)]
                    except (IndexError, TypeError, ValueError):
                        pass
                elif cell_type == "inlineStr":
                    text_parts = [node.text or "" for node in cell.iter(f"{SS_NS}t")]
                    cells[ref] = "".join(text_parts)
                elif value_node is not None:
                    cells[ref] = value_node.text or ""

            cells_by_sheet[sheet_name] = cells

    return cells_by_sheet


def _cache_xml(cache_type, values, format_code=None):
    cache_tag = "strCache" if cache_type == "str" else "numCache"
    parts = [f"<c:{cache_tag}>"]
    if cache_type == "num" and format_code:
        parts.append(f"<c:formatCode>{_xml_escape(format_code)}</c:formatCode>")
    parts.append(f'<c:ptCount val="{len(values)}"/>')
    for idx, value in enumerate(values):
        parts.append(f'<c:pt idx="{idx}"><c:v>{_xml_escape(value)}</c:v></c:pt>')
    parts.append(f"</c:{cache_tag}>")
    return "".join(parts)


def _refresh_chart_cache(chart_xml, workbook_cells):
    def _replace_ref(match):
        ref_type = match.group(1)
        formula = match.group(2)
        existing_cache = match.group(3)
        parsed_formula = _parse_chart_formula(formula)
        if not parsed_formula:
            return match.group(0)

        sheet_name, start, end = parsed_formula
        sheet_cells = workbook_cells.get(sheet_name)
        if sheet_cells is None:
            return match.group(0)

        values = [sheet_cells.get(cell_ref, "") for cell_ref in _cells_in_range(start, end)]
        if ref_type == "num":
            numeric_values = []
            for value in values:
                numeric_value = _numeric_text(value)
                if numeric_value is None:
                    return match.group(0)
                numeric_values.append(numeric_value)
            values = numeric_values

        format_match = re.search(r"<c:formatCode>(.*?)</c:formatCode>", existing_cache, re.DOTALL)
        format_code = format_match.group(1) if format_match else None
        return (
            f"<c:{ref_type}Ref><c:f>{formula}</c:f>"
            f"{_cache_xml(ref_type, values, format_code)}"
            f"</c:{ref_type}Ref>"
        )

    refreshed_xml = re.sub(
        r"<c:(str|num)Ref>\s*<c:f>(.*?)</c:f>\s*(<c:(?:str|num)Cache>.*?</c:(?:str|num)Cache>)\s*</c:\1Ref>",
        _replace_ref,
        chart_xml,
        flags=re.DOTALL,
    )
    return refreshed_xml, refreshed_xml != chart_xml


def _embedded_workbook_for_chart(chart_path, package_parts):
    rels_path = f"ppt/charts/_rels/{chart_path.split('/')[-1]}.rels"
    rels_bytes = package_parts.get(rels_path)
    if not rels_bytes:
        return None

    root = ET.fromstring(rels_bytes)
    for rel in root.findall(f"{REL_NS}Relationship"):
        if not rel.attrib.get("Type", "").endswith("/package"):
            continue

        target = rel.attrib.get("Target", "")
        if target.startswith("../"):
            return "ppt/" + target[3:]
        if target.startswith("/"):
            return target.lstrip("/")
        return "ppt/charts/" + target

    return None


def replace_placeholders_in_pptx_package(pptx_path, data):
    """
    Replace placeholders in XML package parts that python-pptx does not expose,
    especially chart XML caches and embedded Excel workbooks.
    """
    changed = False
    workbook_cells_by_path = {}

    with zipfile.ZipFile(pptx_path, "r") as source:
        infos = source.infolist()
        parts = {item.filename: source.read(item.filename) for item in infos}

    for filename, content in list(parts.items()):
        if filename.startswith("ppt/embeddings/") and filename.endswith(".xlsx"):
            content, modified = _replace_placeholders_in_xlsx(content, data)
            parts[filename] = content
            workbook_cells_by_path[filename] = _read_embedded_workbook_cells(content)
            changed = changed or modified

    for filename, content in list(parts.items()):
        if filename.startswith("ppt/charts/chart") and filename.endswith(".xml"):
            workbook_path = _embedded_workbook_for_chart(filename, parts)
            workbook_cells = workbook_cells_by_path.get(workbook_path)
            if workbook_cells:
                text = content.decode("utf-8")
                text, modified = _refresh_chart_cache(text, workbook_cells)
                if modified:
                    content = text.encode("utf-8")
                    parts[filename] = content
                    changed = True

        if filename.endswith((".xml", ".rels")):
            try:
                text = content.decode("utf-8")
            except UnicodeDecodeError:
                continue

            text, modified = replace_placeholders_in_string(text, data)
            if modified:
                parts[filename] = text.encode("utf-8")
                changed = True

    if changed:
        output = io.BytesIO()
        with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as target:
            for item in infos:
                target.writestr(item, parts[item.filename])

        with open(pptx_path, "wb") as f:
            f.write(output.getvalue())

def process_shape(shape, data):
    """
    Recursively process a shape to replace text in text frames, tables, groups, and charts.
    """
    print(f"TRACE: Processing shape '{shape.name}' (Type: {shape.shape_type})")
    
    # 1. Simple shapes with text frames
    if shape.has_text_frame:
        # Check if it has any placeholders before processing
        text = shape.text_frame.text
        if "{{" in text:
            print(f"TRACE: Shape '{shape.name}' has placeholders. Replacing...")
            replace_in_text_frame(shape.text_frame, data)
            print(f"TRACE: Shape '{shape.name}' text after: {shape.text_frame.text[:50]}...")

    # 2. Tables
    if shape.has_table:
        print(f"TRACE: Processing Table '{shape.name}'")
        for row in shape.table.rows:
            for cell in row.cells:
                if "{{" in cell.text_frame.text:
                    replace_in_text_frame(cell.text_frame, data)

    # 3. Group Shapes (Recursive)
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        for s in shape.shapes:
            process_shape(s, data)

    # 4. Charts
    if shape.has_chart:
        chart = shape.chart
        
        # A. Replace chart data points (new)
        update_chart_data(chart, data)

        # B. Replace chart text (titles/axes)
        if chart.has_title:
            replace_in_text_frame(chart.chart_title.text_frame, data)
        
        # Axis titles (safely)
        try:
            if chart.category_axis.has_title:
                replace_in_text_frame(chart.category_axis.axis_title.text_frame, data)
        except (ValueError, AttributeError):
            pass

        try:
            if chart.value_axis.has_title:
                replace_in_text_frame(chart.value_axis.axis_title.text_frame, data)
        except (ValueError, AttributeError):
            pass

def process_shapes_container(container, data):
    """
    Process all shapes in a container (slide, master, layout, notes).
    """
    for shape in container.shapes:
        process_shape(shape, data)

# ----------------------------
# 2. TEMPLATE VALIDATION
# ----------------------------

def extract_placeholders(prs):
    """
    Extract all placeholders from a PPT template using regex.
    """
    import re
    placeholders = set()
    pattern = re.compile(r"\{\{(.*?)\}\}")

    def _collect_from_text_frame(text_frame):
        if not text_frame: return
        matches = pattern.findall(text_frame.text)
        for m in matches:
            placeholders.add(m)

    def _scan_shape(shape):
        if shape.has_text_frame:
            _collect_from_text_frame(shape.text_frame)
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    _collect_from_text_frame(cell.text_frame)
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            for s in shape.shapes:
                _scan_shape(s)
        if shape.has_chart:
            chart = shape.chart
            if chart.has_title:
                _collect_from_text_frame(chart.chart_title.text_frame)
            try:
                if chart.category_axis.has_title:
                    _collect_from_text_frame(chart.category_axis.axis_title.text_frame)
            except (ValueError, AttributeError):
                pass
            try:
                if chart.value_axis.has_title:
                    _collect_from_text_frame(chart.value_axis.axis_title.text_frame)
            except (ValueError, AttributeError):
                pass

    def _scan_container(container):
        for shape in container.shapes:
            _scan_shape(shape)

    # Scan everything
    for master in prs.slide_masters:
        _scan_container(master)
        for layout in master.slide_layouts:
            _scan_container(layout)

    for slide in prs.slides:
        _scan_container(slide)
        if slide.has_notes_slide:
            _scan_container(slide.notes_slide)

    return placeholders


# ----------------------------
# 3. BROKEN PLACEHOLDER DETECTOR
# ----------------------------

def detect_broken_placeholders(prs):
    """
    Detect placeholders split across runs.
    """
    import re
    broken = []
    pattern = re.compile(r"\{\{.*?\}\}")

    def _check_text_frame(text_frame, location_label):
        if not text_frame: return
        for para in text_frame.paragraphs:
            p_text = para.text
            found_placeholders = pattern.findall(p_text)
            for ph in found_placeholders:
                found_in_run = False
                for run in para.runs:
                    if ph in run.text:
                        found_in_run = True
                        break
                if not found_in_run:
                    broken.append(f"{location_label}: broken placeholder '{ph}'")

    def _scan_shape(shape, location_prefix):
        loc = f"{location_prefix} > {shape.name}"
        if shape.has_text_frame:
            _check_text_frame(shape.text_frame, loc)
        if shape.has_table:
            for r_idx, row in enumerate(shape.table.rows):
                for c_idx, cell in enumerate(row.cells):
                    _check_text_frame(cell.text_frame, f"{loc} > Table Row {r_idx} Col {c_idx}")
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            for s in shape.shapes:
                _scan_shape(s, loc)
        if shape.has_chart:
            chart = shape.chart
            if chart.has_title:
                _check_text_frame(chart.chart_title.text_frame, f"{loc} > Chart Title")
            try:
                if chart.category_axis.has_title:
                    _check_text_frame(chart.category_axis.axis_title.text_frame, f"{loc} > Category Axis Title")
            except (ValueError, AttributeError):
                pass
            try:
                if chart.value_axis.has_title:
                    _check_text_frame(chart.value_axis.axis_title.text_frame, f"{loc} > Value Axis Title")
            except (ValueError, AttributeError):
                pass

    def _scan_container(container, location_label):
        for shape in container.shapes:
            _scan_shape(shape, location_label)

    for m_idx, master in enumerate(prs.slide_masters):
        _scan_container(master, f"Master {m_idx}")
        for l_idx, layout in enumerate(master.slide_layouts):
            _scan_container(layout, f"Master {m_idx} Layout {l_idx}")

    for s_idx, slide in enumerate(prs.slides):
        _scan_container(slide, f"Slide {s_idx}")
        if slide.has_notes_slide:
            _scan_container(slide.notes_slide, f"Slide {s_idx} Notes")

    return broken


# ----------------------------
# 4. TEMPLATE LINTER
# ----------------------------

def lint_template(template_path):
    """
    Full safety check before rendering.
    """
    prs = Presentation(template_path)
    placeholders = extract_placeholders(prs)
    broken = detect_broken_placeholders(prs)

    return {
        "placeholders": placeholders,
        "broken_placeholders": broken
    }


# ----------------------------
# 5. MAIN SAFE RENDER ENGINE
# ----------------------------

def render_ppt(template_path, data, output_path):
    """
    Safe PPT rendering pipeline.
    """
    prs = Presentation(template_path)

    # 1. validate template integrity
    lint = lint_template(template_path)
    if lint["broken_placeholders"]:
        print(f"WARNING: Broken placeholders found: {lint['broken_placeholders']}")
        print("Falling back to paragraph-level replacement for these cases.")

    # 2. replace safely
    # Process Masters and Layouts
    for master in prs.slide_masters:
        process_shapes_container(master, data)
        for layout in master.slide_layouts:
            process_shapes_container(layout, data)

    # Process Slides and Notes
    for slide in prs.slides:
        process_shapes_container(slide, data)
        if slide.has_notes_slide:
            process_shapes_container(slide.notes_slide, data)

    prs.save(output_path)
    replace_placeholders_in_pptx_package(output_path, data)
