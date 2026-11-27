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

PARAGRAPH_FIELDS = {
    24: "Asset number",
    25: "Equipment Description",
    44: "Service Manual ER Number",
    45: "Document Description",
    55: "Manufacturer Recommended Maintenance Description 1 – 4 Year PM",
    59: "Manufacturer Recommended Maintenance Description 2 – 8 Year PM",
    122: "Asset number",
    125: "Device Model",
    126: "Device Serial no.",
    128: "PM Registration Form ID",
    206: "Device Model",
    211: "Device Serial no.",
    325: "Device Serial no.",
    489: "Record ID",
    490: "Record Version",
}

# Values that have clear matching blanks in the source form are written into
# those cells. The two descriptive service fields without a corresponding
# labeled area in the source form remain available as input columns.
CELL_FIELDS = [
    (7, 1, 6, "Date of Service"),
    (8, 1, 3, "Component Replaced 1 Part Number"),
    (8, 2, 3, "Component Replaced 2 Part Number"),
    (8, 1, 5, "Attachment Remark:"),
    (9, 15, 3, "Internal battery serial Number"),
    (9, 16, 3, "Detachable battery serial Number"),
    (9, 17, 1, "Software version:"),
    (9, 17, 3, "Operational hours – Blower Hours"),
    (9, 18, 1, "Hardware version:"),
    (9, 18, 3, "Operational hours – Patient Hours"),
    (10, 10, 0, "Reason for component replacement"),
    (11, 3, 3, "Internal battery serial Number"),
    (11, 4, 3, "Detachable battery serial Number"),
    (11, 5, 1, "Software version:"),
    (11, 5, 3, "Operational hours – Blower Hours"),
    (11, 6, 1, "Hardware version:"),
    (11, 6, 3, "Operational hours – Patient Hours"),
]

CHOICES = {
    "damaged_components": (187, 188),
    "air_inlet_filter": (190, 191),
    "particulate_filter": (193, 194),
    "power_on": (198, 199),
    "circuit_calibration": (230, 231),
    "circuit_leak": (235, 236),
    "fio2_calibration": (240, 241, 242),
    "disconnect_alarm": (246, 247),
    "detachable_battery": (251, 252, 253),
    "internal_battery": (257, 258),
    "reset_defaults": (262, 263),
    "date_time": (265, 266),
    "checkout": (270, 271),
}
OPTIONS = {
    key: (
        ["YES", "NO"]
        if key in ("damaged_components", "air_inlet_filter", "particulate_filter", "reset_defaults", "date_time")
        else (["N/A", "PASS", "FAIL"] if len(indices) == 3 else ["PASS", "FAIL"])
    )
    for key, indices in CHOICES.items()
}

def text_nodes(paragraph):
    return paragraph.xpath("./w:r[w:rPr/w:highlight[@w:val='yellow']]/w:t", namespaces=N)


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
    if not value:
        return
    paragraphs = cell.xpath("./w:p", namespaces=N)
    if not paragraphs:
        paragraph = E.SubElement(cell, Q("p"))
    else:
        paragraph = paragraphs[0]
    for child in list(paragraph):
        if child.tag != Q("pPr"):
            paragraph.remove(child)
    run = E.SubElement(paragraph, Q("r"))
    text = E.SubElement(run, Q("t"))
    text.text = value
    text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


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
                    paragraphs = root.xpath("//w:p", namespaces=N)
                    for index, field in PARAGRAPH_FIELDS.items():
                        nodes = text_nodes(paragraphs[index])
                        old = "".join(node.text or "" for node in nodes).strip()
                        expected = "abc" if index in (206, 211) else (": abc" if index == 325 else FIELDS[field])
                        if old != expected:
                            raise ValueError(f"Template mapping mismatch at paragraph {index}: {old}")
                        prefix = ": " if index == 325 else ""
                        suffix = " " if index == 44 else ""
                        put(nodes, prefix + values[field] + suffix)

                    tables = root.xpath("//w:tbl", namespaces=N)
                    for table_index, row_index, cell_index, field in CELL_FIELDS:
                        try:
                            cell = tables[table_index].xpath("./w:tr", namespaces=N)[row_index].xpath("./w:tc", namespaces=N)[cell_index]
                        except IndexError as exc:
                            raise ValueError(f"Template cell mapping no longer matches: {field}") from exc
                        _write_cell(cell, values[field])

                    for field, paragraph_indexes in CHOICES.items():
                        selected = str(data.get(field, "")).strip().upper()
                        if selected and selected not in OPTIONS[field]:
                            raise ValueError("Invalid result for " + field)
                        for index, option in zip(paragraph_indexes, OPTIONS[field]):
                            if selected == option:
                                for node in text_nodes(paragraphs[index]):
                                    run_properties = node.getparent().find(Q("rPr"))
                                    underline = E.SubElement(run_properties, Q("u"))
                                    underline.set(Q("val"), "single")

                    for highlight in root.xpath("//w:highlight[@w:val='yellow']", namespaces=N):
                        highlight.getparent().remove(highlight)
                    raw = serialize(root)

                elif item.filename in ("word/footer1.xml", "word/footer2.xml", "word/footer4.xml"):
                    root = E.fromstring(raw)
                    paragraphs = root.xpath("//w:p", namespaces=N)
                    nodes = text_nodes(paragraphs[0])
                    id_nodes = [node for node in nodes if node.text in ("2258", "332")]
                    if "".join(node.text or "" for node in id_nodes) != FIELDS["Record ID"]:
                        raise ValueError("Footer Record ID mapping no longer matches")
                    put(id_nodes, values["Record ID"])
                    for node in nodes:
                        if (node.text or "").strip() == FIELDS["Record Version"]:
                            put([node], (" " if (node.text or "").startswith(" ") else "") + values["Record Version"])
                    for node in paragraphs[1].xpath("./w:r/w:t", namespaces=N):
                        if (node.text or "").strip() == FIELDS["Form/Template Version"]:
                            put([node], (" " if (node.text or "").startswith(" ") else "") + values["Form/Template Version"])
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
