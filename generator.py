from io import BytesIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile
import re

from lxml import etree as E
from openpyxl import load_workbook


BASE = Path(__file__).resolve().parent
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
N = {"w": W}
Q = lambda name: "{" + W + "}" + name

# The header labels and order here are the bulk workbook's public schema.
FIELDS = {
    "Record ID": "2258332",
    "Record Version": "00",
    "Form/Template Version": "3",
    "Asset number": "SRC-PN-D0022",
    "Equipment Description": "Ventilator - Trilogy EV300",
    "Service Manual ER Number": "1144577",
    "Document Description": "Trilogy EV300 Service Manual",
    "Manufacturer Recommended Maintenance Description 1 – 4 Year PM":
        "Trilogy EV300 Service Manual – 1144577 Section 6.2",
    "Manufacturer Recommended Maintenance Description 2 – 8 Year PM":
        "Trilogy EV300 Service Manual – 1144577 Section 6.3",
    "Device Model": "Trilogy EV300",
    "Device Serial no.": "H3037117735B6",
    "PM Registration Form ID": "2258332",
    "Date of Service": "",
    "Reference Service Manual Details:": "",
    "Activity Performed:": "",
    "Component Replaced 1 Part Number": "",
    "Component Replaced 2 Part Number": "",
    "Software version:": "",
    "Hardware version:": "",
    "Internal battery serial Number": "",
    "Detachable battery serial Number": "",
    "Operational hours – Blower Hours": "",
    "Operational hours – Patient Hours": "",
    "Reason for component replacement": "",
    "Attachment Remark:": "",
}
OPTIONAL_FIELDS = set(list(FIELDS)[12:])
REQUIRED_FIELDS = set(FIELDS) - OPTIONAL_FIELDS

CHOICE_LABELS = {
    "damaged_components": "Inspected ventilator for damaged and/or missing components?",
    "air_inlet_filter": "Inspected/install air inlet foam filter?",
    "particulate_filter": "Inspected/install particulate filter?",
    "power_on": "Perform setup and power-on sequence",
    "circuit_calibration": "Perform circuit calibration test",
    "circuit_leak": "Perform active circuit leak test",
    "fio2_calibration": "Perform FiO2 sensor calibration test",
    "disconnect_alarm": "Perform visual and audible alarm test",
    "detachable_battery": "Transitions to detachable battery and displays message",
    "internal_battery": "Transitions to internal battery and displays message",
    "reset_defaults": "Reset to default settings?",
    "date_time": "Correct date/time?",
    "checkout": "Checkout procedure",
}
OPTIONS = {
    "damaged_components": ["YES", "NO"],
    "air_inlet_filter": ["YES", "NO"],
    "particulate_filter": ["YES", "NO"],
    "power_on": ["PASS", "FAIL"],
    "circuit_calibration": ["PASS", "FAIL"],
    "circuit_leak": ["PASS", "FAIL"],
    "fio2_calibration": ["N/A", "PASS", "FAIL"],
    "disconnect_alarm": ["PASS", "FAIL"],
    "detachable_battery": ["N/A", "PASS", "FAIL"],
    "internal_battery": ["PASS", "FAIL"],
    "reset_defaults": ["YES", "NO"],
    "date_time": ["YES", "NO"],
    "checkout": ["PASS", "FAIL"],
}

def text_nodes(paragraph):
    return paragraph.xpath(".//w:t", namespaces=N)


def put(nodes, value):
    if not nodes:
        raise ValueError("Template mapping no longer matches")
    nodes[0].text = value
    nodes[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    for node in nodes[1:]:
        node.text = ""


def serialize(root):
    return E.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def normalize_value(value):
    if value is None:
        return ""
    # Excel date cells arrive as datetime/date objects. Match the form's date
    # convention while leaving text dates exactly as entered.
    if hasattr(value, "strftime"):
        return value.strftime("%d/%b/%y")
    return str(value).strip()


def _write_cell(cell, value):
    nodes = cell.xpath(".//w:t", namespaces=N)
    if nodes:
        put(nodes, value)
        return
    if not value:
        return
    paragraphs = cell.xpath("./w:p", namespaces=N)
    paragraph = paragraphs[0] if paragraphs else E.SubElement(cell, Q("p"))
    run = E.SubElement(paragraph, Q("r"))
    text = E.SubElement(run, Q("t"))
    text.text = value
    text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def _normalized_text(value):
    return re.sub(r"[^a-z0-9]", "", value.casefold())


def _table_with_header(tables, *labels):
    for table in tables:
        rows = table.xpath("./w:tr", namespaces=N)
        if not rows:
            continue
        header = " ".join(
            "".join(cell.xpath(".//w:t/text()", namespaces=N))
            for cell in rows[0].xpath("./w:tc", namespaces=N)
        )
        normalized = _normalized_text(header)
        if all(_normalized_text(label) in normalized for label in labels):
            return table
    raise ValueError("Updated Word template is missing a required table header: " + ", ".join(labels))


def _table_with_labels(tables, *labels):
    for table in tables:
        contents = _normalized_text(" ".join(table.xpath(".//w:t/text()", namespaces=N)))
        if all(_normalized_text(label) in contents for label in labels):
            return table
    raise ValueError("Updated Word template is missing a required section: " + ", ".join(labels))


def _row_with_label(table, label):
    target = _normalized_text(label)
    for row in table.xpath("./w:tr", namespaces=N):
        for cell in row.xpath("./w:tc", namespaces=N):
            text = "".join(cell.xpath(".//w:t/text()", namespaces=N))
            if target == _normalized_text(text):
                return row
    raise ValueError("Updated Word template is missing the field: " + label)


def _row_with_prefix(table, label):
    target = _normalized_text(label)
    for row in table.xpath("./w:tr", namespaces=N):
        for cell in row.xpath("./w:tc", namespaces=N):
            text = "".join(cell.xpath(".//w:t/text()", namespaces=N))
            if _normalized_text(text).startswith(target):
                return row
    raise ValueError("Updated Word template is missing the field: " + label)


def _row_with_first_cell(table, label):
    target = _normalized_text(label)
    for row in table.xpath("./w:tr", namespaces=N):
        cells = row.xpath("./w:tc", namespaces=N)
        if cells and _normalized_text("".join(cells[0].xpath(".//w:t/text()", namespaces=N))) == target:
            return row
    raise ValueError("Updated Word template is missing the row: " + label)


def _installed_component_rows(table):
    # Both groups have a Part number column. Check the group order before
    # writing to the third cell so the removed components stay untouched.
    groups = _row_with_first_cell(table, "Removed components")
    rows = table.findall(Q("tr"))
    start = rows.index(groups) + 1
    section = rows[start:start + 3]
    if len(section) != 3 or any(len(row.findall(Q("tc"))) != 4 for row in section):
        raise ValueError("Annexure C needs a component header and two component rows")
    group_names = [_normalized_text("".join(c.itertext(Q("t")))) for c in groups.findall(Q("tc"))]
    part_header = section[0].findall(Q("tc"))[2]
    if (group_names != ["removedcomponents", "installedcomponents"]
            or _normalized_text("".join(part_header.itertext(Q("t")))) != "partnumber"):
        raise ValueError("Cannot locate the Installed components part numbers in Annexure C")
    return section[1:]


def _paragraph_after_heading(root, heading, label):
    paragraphs = root.xpath("//w:p", namespaces=N)
    heading_text = _normalized_text(heading)
    label_text = _normalized_text(label)
    for index, paragraph in enumerate(paragraphs):
        paragraph_text = "".join(paragraph.xpath(".//w:t/text()", namespaces=N))
        if heading_text not in _normalized_text(paragraph_text):
            continue
        for candidate in paragraphs[index + 1:]:
            candidate_text = "".join(candidate.xpath(".//w:t/text()", namespaces=N))
            if _normalized_text(candidate_text).startswith(label_text):
                return candidate
        break
    raise ValueError("Updated Word template is missing " + label + " under " + heading)


def _paragraph_with_label(root, label):
    target = _normalized_text(label)
    matches = []
    for paragraph in root.xpath("//w:p", namespaces=N):
        text = "".join(paragraph.xpath(".//w:t/text()", namespaces=N))
        if _normalized_text(text).startswith(target):
            matches.append(paragraph)
    if len(matches) != 1:
        raise ValueError("Updated Word template must contain one " + label + " field")
    return matches[0]


def _cell(row, index, field):
    cells = row.xpath("./w:tc", namespaces=N)
    if index >= len(cells):
        raise ValueError("Updated Word template is missing the cell for " + field)
    return cells[index]


def _replace_text_span(nodes, start, end, value):
    chunks = [node.text or "" for node in nodes]
    if start == end:
        if not value:
            return
        position = 0
        candidate = None
        for node, chunk in zip(nodes, chunks):
            node_end = position + len(chunk)
            if position < start <= node_end:
                candidate = (node, start - position)
            elif position == start and candidate is None:
                candidate = (node, 0)
            position = node_end
        if candidate is None:
            raise ValueError("Template text mapping no longer matches")
        node, offset = candidate
        chunk = node.text or ""
        node.text = chunk[:offset] + value + chunk[offset:]
        node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        return

    position = 0
    inserted = False
    for node, chunk in zip(nodes, chunks):
        node_start = position
        node_end = position + len(chunk)
        position = node_end
        if node_end <= start or node_start >= end:
            continue
        left = chunk[:max(0, start - node_start)]
        right = chunk[max(0, end - node_start):] if end < node_end else ""
        if not inserted:
            node.text = left + value + right
            inserted = True
        elif node_start < end < node_end:
            node.text = chunk[end - node_start:]
        else:
            node.text = ""
        node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    if not inserted:
        raise ValueError("Template text mapping no longer matches")


def _replace_between(paragraph, before, after, value):
    nodes = paragraph.xpath(".//w:t", namespaces=N)
    full_text = "".join(node.text or "" for node in nodes)
    start_marker = full_text.find(before)
    if start_marker < 0:
        raise ValueError("Template footer mapping is missing: " + before)
    start = start_marker + len(before)
    end = full_text.find(after, start)
    if end < 0:
        raise ValueError("Template footer mapping is missing: " + after)
    _replace_text_span(nodes, start, end, value)


def _replace_after(paragraph, marker, value):
    nodes = paragraph.xpath(".//w:t", namespaces=N)
    full_text = "".join(node.text or "" for node in nodes)
    start_marker = full_text.find(marker)
    if start_marker < 0:
        raise ValueError("Template footer mapping is missing: " + marker)
    _replace_text_span(nodes, start_marker + len(marker), len(full_text), value)


def _replace_cell_after(cell, marker, value):
    nodes = cell.xpath(".//w:t", namespaces=N)
    full_text = "".join(node.text or "" for node in nodes)
    start_marker = full_text.find(marker)
    if start_marker < 0:
        raise ValueError("Updated Word template is missing the field label: " + marker)
    _replace_text_span(nodes, start_marker + len(marker), len(full_text), value)


def _ensure_rpr_property(run_properties, name):
    prop = run_properties.find(Q(name))
    if prop is not None:
        return prop
    prop = E.Element(Q(name))
    order = [
        "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
        "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
        "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs",
        "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs",
        "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange",
    ]
    rank = order.index(name)
    for index, child in enumerate(run_properties):
        child_name = child.tag.rsplit("}", 1)[-1]
        if child_name in order and order.index(child_name) > rank:
            run_properties.insert(index, prop)
            return prop
    run_properties.append(prop)
    return prop


def _text_run_properties(element):
    for run in element.xpath(".//w:r[w:t and not(w:rPr)]", namespaces=N):
        run.insert(0, E.Element(Q("rPr")))
    return element.xpath(".//w:r[w:t]/w:rPr", namespaces=N)


def _set_font_size(run_properties, point_size):
    half_points = str(point_size * 2)
    for key in ("sz", "szCs"):
        _ensure_rpr_property(run_properties, key).set(Q("val"), half_points)


def _write_component_value(cell, value):
    _write_cell(cell, value)
    for props in _text_run_properties(cell):
        _set_font_size(props, 9)


def _set_text_font(element, family="Times New Roman", point_size=9, *, body_font=False):
    properties = _text_run_properties(element)
    if body_font:
        # Empty date cells use the paragraph mark when a user types in Word.
        properties.extend(element.xpath("./w:p/w:pPr/w:rPr", namespaces=N))
    for run_properties in properties:
        fonts = _ensure_rpr_property(run_properties, "rFonts")
        for attribute in ("ascii", "hAnsi", "eastAsia", "cs"):
            fonts.set(Q(attribute), family)
        for attribute in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
            fonts.attrib.pop(Q(attribute), None)
        if body_font:
            fonts.set(Q("asciiTheme"), "minorHAnsi")
            fonts.set(Q("hAnsiTheme"), "minorHAnsi")
        _set_font_size(run_properties, point_size)


def _set_date_font(cell):
    # The template's Latin body font is Calibri. Keep the Word theme binding.
    _set_text_font(cell, "Calibri", 11, body_font=True)


def _write_attachment_remark(root, value):
    paragraph = _paragraph_after_heading(
        root, "Annexure E: Test Report Generated from SD&T Tool", "Remark:"
    )
    # Accept a filename or an existing reference copied from a report.
    name = re.sub(r"^Refer\s+Attachment\b\s*", "", value, flags=re.IGNORECASE)
    if len(name) >= 2 and (name[0], name[-1]) in (('"', '"'), ("“", "”")):
        name = name[1:-1].strip()

    _replace_after(paragraph, "Remark:", "")
    label_runs = paragraph.xpath(".//w:r[w:t[string-length() > 0]]", namespaces=N)
    reference = E.SubElement(paragraph, Q("r"))
    put([E.SubElement(reference, Q("t"))], f' Refer Attachment “{name}”')
    _set_text_font(paragraph)
    for run in [*label_runs, reference]:
        props = run.find(Q("rPr"))
        for key in ("b", "bCs"):
            _ensure_rpr_property(props, key).set(Q("val"), "0" if run is reference else "1")


def _format_table_section(table, heading, last_row_label):
    rows = table.xpath("./w:tr", namespaces=N)
    first = rows.index(_row_with_label(table, heading))
    last = rows.index(_row_with_label(table, last_row_label))
    if last < first:
        raise ValueError("Updated Word template has an unexpected Ventilator Information section")
    for row in rows[first:last + 1]:
        _set_text_font(row)


def _read_excel_rows(file_bytes):
    try:
        workbook = load_workbook(BytesIO(file_bytes), read_only=True, data_only=True)
    except Exception as exc:
        raise ValueError(f"Could not read the Excel workbook: {exc}") from exc

    sheet = workbook.active
    rows = sheet.iter_rows(values_only=True)
    header_row = next(rows, None)
    if not header_row:
        raise ValueError("The Excel workbook is empty")
    headers = [str(value) if value is not None else "" for value in header_row]
    while headers and headers[-1] == "":
        headers.pop()
    if len(headers) != len(set(headers)):
        raise ValueError("Excel column names must be unique")

    expected = list(FIELDS)
    missing = [name for name in expected if name not in headers]
    unexpected = [name for name in headers if name not in expected]
    if missing or unexpected:
        details = []
        if missing:
            details.append("Missing columns: " + ", ".join(missing))
        if unexpected:
            details.append("Unexpected columns: " + ", ".join(unexpected))
        raise ValueError("Excel headers must match the sample template exactly. " + "; ".join(details))

    indexes = [headers.index(name) for name in expected]
    result = []
    for row_number, row in enumerate(rows, start=2):
        values = list(row[: len(headers)])
        if not any(value is not None and str(value).strip() for value in values):
            continue
        result.append({name: normalize_value(values[index]) if index < len(values) else "" for name, index in zip(expected, indexes)})
    workbook.close()
    if not result:
        raise ValueError("No device rows found below the header row")
    return result


def generate(data):
    values = {field: normalize_value(data.get(field, default)) for field, default in FIELDS.items()}
    missing = [field for field in REQUIRED_FIELDS if not values[field]]
    if missing:
        raise ValueError("Required: " + ", ".join(missing))
    if any(any(ord(char) < 32 for char in value) for value in values.values()):
        raise ValueError("Use single-line values only")
    if not values["Form/Template Version"].isdigit():
        raise ValueError("Form/Template Version must be numeric")

    with ZipFile(BASE / "template.docx") as source:
        output = BytesIO()
        with ZipFile(output, "w", ZIP_DEFLATED) as destination:
            for item in source.infolist():
                raw = source.read(item.filename)
                if item.filename == "word/document.xml":
                    root = E.fromstring(raw)
                    tables = root.xpath("//w:tbl", namespaces=N)
                    asset_table = _table_with_header(tables, "Asset number", "Equipment Description")
                    manual_table = _table_with_header(tables, "Manufacturers Document Number", "Document Description")
                    recommendation_table = _table_with_header(
                        tables, "Item #", "Manufacturer Recommended Maintenance Description"
                    )
                    annex_a_table = _table_with_header(tables, "Device Unique ID No.", "PM Registration Form ID")
                    component_history_table = _table_with_header(tables, "Sr No", "Part Number", "Remark")
                    checkout_table = _table_with_labels(
                        tables, "Perform setup and power-on sequence", "Perform circuit calibration test"
                    )
                    component_form_table = _table_with_labels(
                        tables, "Reason for component replacement", "Component information", "Removed components"
                    )
                    performance_table = _table_with_labels(
                        tables, "Did the performance verification pass?", "Software version number"
                    )
                    version_table = _table_with_header(tables, "Document ID", "Description of Change(s)")

                    mapped_cells = [
                        (asset_table, asset_table.xpath("./w:tr", namespaces=N)[1], 0, "Asset number"),
                        (asset_table, asset_table.xpath("./w:tr", namespaces=N)[1], 1, "Equipment Description"),
                        (manual_table, manual_table.xpath("./w:tr", namespaces=N)[1], 0, "Service Manual ER Number"),
                        (manual_table, manual_table.xpath("./w:tr", namespaces=N)[1], 1, "Document Description"),
                        (recommendation_table, _row_with_first_cell(recommendation_table, "1."), 1,
                         "Manufacturer Recommended Maintenance Description 1 – 4 Year PM"),
                        (recommendation_table, _row_with_first_cell(recommendation_table, "2."), 1,
                         "Manufacturer Recommended Maintenance Description 2 – 8 Year PM"),
                        (annex_a_table, annex_a_table.xpath("./w:tr", namespaces=N)[1], 0, "Asset number"),
                        (annex_a_table, annex_a_table.xpath("./w:tr", namespaces=N)[1], 3, "Device Model"),
                        (annex_a_table, annex_a_table.xpath("./w:tr", namespaces=N)[1], 4, "Device Serial no."),
                        (annex_a_table, annex_a_table.xpath("./w:tr", namespaces=N)[1], 5, "PM Registration Form ID"),
                        (annex_a_table, annex_a_table.xpath("./w:tr", namespaces=N)[1], 6, "Date of Service"),
                        (version_table, version_table.xpath("./w:tr", namespaces=N)[1], 0, "Record ID"),
                        (version_table, version_table.xpath("./w:tr", namespaces=N)[1], 1, "Record Version"),
                    ]

                    for number, installed_row in enumerate(_installed_component_rows(component_form_table), start=1):
                        history_row = _row_with_first_cell(component_history_table, str(number))
                        part_field = f"Component Replaced {number} Part Number"
                        mapped_cells.extend([
                            (component_history_table, history_row, 3, part_field),
                            (component_history_table, history_row, 4, "Date of Service"),
                        ])
                        _write_cell(_cell(history_row, 5, "Component history remark"), "N/A")
                        _write_component_value(_cell(installed_row, 2, part_field), values[part_field])

                    for field, label, cell_index in [
                        ("Device Model", "Model number", 1),
                        ("Device Serial no.", "Serial number", 1),
                        ("Internal battery serial Number", "Internal battery serial number", 3),
                        ("Detachable battery serial Number", "Detachable battery serial number", 3),
                        ("Software version:", "Software version number", 1),
                        ("Operational hours – Blower Hours", "Operational hours - total blower hours", 3),
                        ("Hardware version:", "Hardware version number", 1),
                        ("Operational hours – Patient Hours", "Operational hours - total patient hours", 3),
                    ]:
                        mapped_cells.append((checkout_table, _row_with_label(checkout_table, label), cell_index, field))
                        mapped_cells.append((performance_table, _row_with_label(performance_table, label), cell_index, field))

                    for table, row, cell_index, field in mapped_cells:
                        target_cell = _cell(row, cell_index, field)
                        _write_cell(target_cell, values[field])
                        if field == "Date of Service":
                            _set_date_font(target_cell)

                    for field in ("Reference Service Manual Details:", "Activity Performed:"):
                        paragraph = _paragraph_with_label(root, field)
                        value = values[field]
                        _replace_after(paragraph, field, (" " + value) if value else "")

                    for table in (checkout_table, component_form_table):
                        date_row = _row_with_label(table, "Date")
                        date_cell = _cell(date_row, 1, "Date of Service")
                        _write_cell(date_cell, values["Date of Service"])
                        _set_date_font(date_cell)

                    performance_date_row = _row_with_label(performance_table, "Date")
                    performance_date_cell = _cell(performance_date_row, 0, "Date of Service")
                    service_date = values["Date of Service"]
                    _replace_cell_after(
                        performance_date_cell, "Date:", (" " + service_date) if service_date else ""
                    )
                    _set_date_font(performance_date_cell)

                    _write_attachment_remark(root, values["Attachment Remark:"])
                    _format_table_section(checkout_table, "Ventilator information", "Hardware version number")
                    _format_table_section(performance_table, "Ventilator Information", "Hardware version number")

                    serial_row = _row_with_prefix(component_form_table, "Serial number")
                    _replace_cell_after(
                        _cell(serial_row, 0, "Device Serial no."), "Serial number:", values["Device Serial no."]
                    )

                    reason_label_row = _row_with_label(component_form_table, "Reason for component replacement")
                    component_rows = component_form_table.xpath("./w:tr", namespaces=N)
                    reason_index = component_rows.index(reason_label_row)
                    if reason_index + 1 >= len(component_rows):
                        raise ValueError("Updated Word template is missing the component reason field")
                    reason_field = "Reason for component replacement"
                    _write_component_value(
                        _cell(component_rows[reason_index + 1], 0, reason_field), values[reason_field]
                    )

                    for field, label in CHOICE_LABELS.items():
                        selected = str(data.get(field, "")).strip().upper()
                        if selected and selected not in OPTIONS[field]:
                            raise ValueError("Invalid result for " + field)
                        if not selected:
                            continue
                        row = _row_with_label(checkout_table, label)
                        matching_cells = [
                            cell for cell in row.xpath("./w:tc", namespaces=N)[1:]
                            if "".join(cell.xpath(".//w:t/text()", namespaces=N)).strip().upper() == selected
                        ]
                        if not matching_cells:
                            raise ValueError("Updated Word template is missing the " + selected + " option for " + field)
                        for node in text_nodes(matching_cells[0]):
                            run = node.getparent()
                            run_properties = run.find(Q("rPr"))
                            if run_properties is None:
                                run_properties = E.Element(Q("rPr"))
                                run.insert(0, run_properties)
                            underline = run_properties.find(Q("u"))
                            if underline is None:
                                underline = E.SubElement(run_properties, Q("u"))
                            underline.set(Q("val"), "single")

                    for highlight in root.xpath("//w:highlight[@w:val='yellow']", namespaces=N):
                        highlight.getparent().remove(highlight)
                    raw = serialize(root)

                elif item.filename.startswith("word/footer") and item.filename.endswith(".xml"):
                    root = E.fromstring(raw)
                    paragraphs = root.xpath("//w:p", namespaces=N)
                    if len(paragraphs) >= 2:
                        record_footer = "".join(paragraphs[0].xpath(".//w:t/text()", namespaces=N))
                        id_start = record_footer.find("Record ID:")
                        version_start = record_footer.find("Record Version:", id_start + 1)
                        if id_start >= 0 and version_start > id_start:
                            current_id = record_footer[id_start + len("Record ID:"):version_start]
                            if FIELDS["Record ID"] in current_id:
                                _replace_between(
                                    paragraphs[0], "Record ID:", "Record Version:",
                                    " " + values["Record ID"] + " ",
                                )
                                _replace_after(
                                    paragraphs[0], "Record Version:", " " + values["Record Version"]
                                )
                                _replace_after(
                                    paragraphs[1], "Version:", " " + values["Form/Template Version"]
                                )
                                for highlight in root.xpath("//w:highlight[@w:val='yellow']", namespaces=N):
                                    highlight.getparent().remove(highlight)
                                raw = serialize(root)

                elif item.filename == "docProps/custom.xml":
                    root = E.fromstring(raw)
                    for prop in root:
                        if prop.get("name") in ("Version", "Template version", "Master temlate version"):
                            prop[0].text = values["Form/Template Version"]
                    raw = serialize(root)

                destination.writestr(item, raw)
    return output.getvalue()


def filename(data):
    def safe(value):
        value = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", str(value))
        return re.sub(r"\s+", " ", value).strip(" .")

    name = (
        f"ER{safe(data['Record ID'])}_V{safe(data['Record Version'])}_"
        f"{safe(data['Asset number'])}_PM Report_{safe(data['Device Model'])}"
    )
    if len(name) > 240:
        raise ValueError("Generated filename is too long; shorten the record, asset, or model value")
    return name + ".docx"


def batch(file_bytes):
    rows = _read_excel_rows(file_bytes)
    output = BytesIO()
    seen = set()
    with ZipFile(output, "w", ZIP_DEFLATED) as archive:
        for index, row in enumerate(rows, start=2):
            try:
                name = filename(row)
                if name.casefold() in seen:
                    raise ValueError("Duplicate output filename")
                seen.add(name.casefold())
                archive.writestr(name, generate(row))
            except Exception as exc:
                raise ValueError(f"Excel row {index}: {exc}") from exc
    return output.getvalue(), len(seen)
