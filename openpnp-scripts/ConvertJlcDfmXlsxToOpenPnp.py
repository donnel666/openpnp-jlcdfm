# OpenPnP Jython script.
# Copy this file, OpenPnpPackages.ini, OpenPnpNozzles.ini, and jlcdfm.ini into
# the OpenPnP scripts directory. Run it from the OpenPnP Scripts menu.
#
# This script converts JLC DFM BOM and PickPlace/CPL .xlsx files directly inside
# OpenPnP. It does not use CSV, Apache POI, Java DOM, or the Python 3 CLI.

import os
import re
import codecs
import zipfile
from xml.etree import ElementTree as ET

try:
    import ConfigParser as configparser
except ImportError:
    import configparser

try:
    TEXT_TYPE = unicode
except NameError:
    TEXT_TYPE = str

try:
    from jarray import array as java_array
    from java.io import File
    from java.lang import Boolean
    from java.lang import String
    from java.awt import BorderLayout
    from java.awt import CardLayout
    from java.awt import Dimension
    from java.awt import GridBagConstraints
    from java.awt import GridBagLayout
    from java.awt import Insets
    from javax.swing import DefaultCellEditor
    from javax.swing import JFileChooser
    from javax.swing import JButton
    from javax.swing import JCheckBox
    from javax.swing import JComboBox
    from javax.swing import JDialog
    from javax.swing import JLabel
    from javax.swing import JOptionPane
    from javax.swing import JPanel
    from javax.swing import JProgressBar
    from javax.swing import JRadioButton
    from javax.swing import JScrollPane
    from javax.swing import SwingWorker
    from javax.swing import JTable
    from javax.swing import JTextArea
    from javax.swing import JTextField
    from javax.swing import ButtonGroup
    from javax.swing.border import EmptyBorder
    from javax.swing.filechooser import FileNameExtensionFilter
    from javax.swing.table import DefaultTableModel
    from org.openpnp.model import Board
    from org.openpnp.model import BoardLocation
    from org.openpnp.model import Footprint
    from org.openpnp.model import Job
    from org.openpnp.model import Length
    from org.openpnp.model import LengthUnit
    from org.openpnp.model import Location
    from org.openpnp.model import Package
    from org.openpnp.model import Part
    from org.openpnp.model import Placement
    from org.openpnp.model.Abstract2DLocatable import Side
    OPENPNP_RUNTIME = True
except ImportError:
    OPENPNP_RUNTIME = False


SCRIPT_TITLE = "JLC DFM XLSX to OpenPnP"
PACKAGES_CONFIG_FILE_NAME = "OpenPnpPackages.ini"
NOZZLES_CONFIG_FILE_NAME = "OpenPnpNozzles.ini"
JLCDFM_CONFIG_FILE_NAME = "jlcdfm.ini"
LAST_CHOOSER_DIR_FILE_NAME = "JlcDfmOpenPnpLastDirectory.txt"
DEFAULT_BOARD_NAME = "DEMO"
SPREADSHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
OFFICE_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
HEADER_DESIGNATOR_CN = u"Designator\uff08\u4f4d\u53f7\uff09"
HEADER_COMMENT_CN = u"Comment\uff08\u578b\u53f7\uff09"
HEADER_FOOTPRINT_CN = u"Footprint\uff08\u5c01\u88c5\uff09"
HEADER_JLC_CODE_CN = u"\u5609\u7acb\u521b\u5143\u4ef6\u7f16\u53f7"
USE_COLUMN = 0
DESIGNATOR_COLUMN = 1
PACKAGE_COLUMN = 9
NOZZLE_TIP_COLUMN = 10


if OPENPNP_RUNTIME:
    class PlacementFilterTableModel(DefaultTableModel):
        def __init__(self, columns, rows):
            DefaultTableModel.__init__(self, columns, rows)
            self.syncing_nozzle_tips = False

        def getColumnClass(self, column):
            if column == USE_COLUMN:
                return Boolean
            return DefaultTableModel.getColumnClass(self, column)

        def isCellEditable(self, row, column):
            return column == USE_COLUMN or column == NOZZLE_TIP_COLUMN

        def setValueAt(self, value, row, column):
            DefaultTableModel.setValueAt(self, value, row, column)
            if column == NOZZLE_TIP_COLUMN and not self.syncing_nozzle_tips:
                self.syncing_nozzle_tips = True
                try:
                    sync_nozzle_tip_for_package(self, row)
                finally:
                    self.syncing_nozzle_tips = False


    class ConversionWorker(SwingWorker):
        def __init__(self, wizard):
            self.wizard = wizard

        def doInBackground(self):
            return self.wizard._run_conversion()

        def done(self):
            try:
                self.wizard._finish_conversion(self.get())
            except Exception as e:
                self.wizard._fail_conversion(e)


DEFAULT_PACKAGE_TEMPLATES = {
    "R0201": {
        "footprint": "0201",
        "package_id": "R0201",
        "kind": "resistor_chip",
        "description": "R0201",
        "body_width": 0.6,
        "body_height": 0.3,
        "default_height": 0.25,
        "pads": [
            {"name": "1", "x": -0.225, "y": 0.0, "width": 0.15, "height": 0.3, "rotation": 0.0, "roundness": 0.0, "mark": False},
            {"name": "2", "x": 0.225, "y": 0.0, "width": 0.15, "height": 0.3, "rotation": 0.0, "roundness": 0.0, "mark": False},
        ],
    },
    "R0402": {
        "footprint": "0402",
        "package_id": "R0402",
        "kind": "resistor_chip",
        "description": "R0402",
        "body_width": 1.0,
        "body_height": 0.5,
        "default_height": 0.5,
        "pads": [
            {"name": "1", "x": -0.375, "y": 0.0, "width": 0.25, "height": 0.5, "rotation": 0.0, "roundness": 0.0, "mark": False},
            {"name": "2", "x": 0.375, "y": 0.0, "width": 0.25, "height": 0.5, "rotation": 0.0, "roundness": 0.0, "mark": False},
        ],
    },
    "R0603": {
        "footprint": "0603",
        "package_id": "R0603",
        "kind": "resistor_chip",
        "description": "R0603",
        "body_width": 1.6,
        "body_height": 0.8,
        "default_height": 0.75,
        "pads": [
            {"name": "1", "x": -0.675, "y": 0.0, "width": 0.25, "height": 0.8, "rotation": 0.0, "roundness": 0.0, "mark": False},
            {"name": "2", "x": 0.675, "y": 0.0, "width": 0.25, "height": 0.8, "rotation": 0.0, "roundness": 0.0, "mark": False},
        ],
    },
    "R0805": {
        "footprint": "0805",
        "package_id": "R0805",
        "kind": "resistor_chip",
        "description": "R0805",
        "body_width": 2.0,
        "body_height": 1.25,
        "default_height": 1.0,
        "pads": [
            {"name": "1", "x": -0.825, "y": 0.0, "width": 0.35, "height": 1.25, "rotation": 0.0, "roundness": 0.0, "mark": False},
            {"name": "2", "x": 0.825, "y": 0.0, "width": 0.35, "height": 1.25, "rotation": 0.0, "roundness": 0.0, "mark": False},
        ],
    },
    "R1206": {
        "footprint": "1206",
        "package_id": "R1206",
        "kind": "resistor_chip",
        "description": "R1206",
        "body_width": 3.2,
        "body_height": 1.6,
        "default_height": 1.0,
        "pads": [
            {"name": "1", "x": -1.35, "y": 0.0, "width": 0.5, "height": 1.6, "rotation": 0.0, "roundness": 0.0, "mark": False},
            {"name": "2", "x": 1.35, "y": 0.0, "width": 0.5, "height": 1.6, "rotation": 0.0, "roundness": 0.0, "mark": False},
        ],
    },
    "C0201": {
        "footprint": "0201",
        "package_id": "C0201",
        "kind": "capacitor_chip",
        "description": "C0201",
        "body_width": 0.6,
        "body_height": 0.3,
        "default_height": 0.3,
        "pads": [
            {"name": "1", "x": -0.225, "y": 0.0, "width": 0.15, "height": 0.3, "rotation": 0.0, "roundness": 0.0, "mark": False},
            {"name": "2", "x": 0.225, "y": 0.0, "width": 0.15, "height": 0.3, "rotation": 0.0, "roundness": 0.0, "mark": False},
        ],
    },
    "C0402": {
        "footprint": "0402",
        "package_id": "C0402",
        "kind": "capacitor_chip",
        "description": "C0402",
        "body_width": 1.0,
        "body_height": 0.5,
        "default_height": 0.55,
        "pads": [
            {"name": "1", "x": -0.375, "y": 0.0, "width": 0.25, "height": 0.5, "rotation": 0.0, "roundness": 0.0, "mark": False},
            {"name": "2", "x": 0.375, "y": 0.0, "width": 0.25, "height": 0.5, "rotation": 0.0, "roundness": 0.0, "mark": False},
        ],
    },
    "C0603": {
        "footprint": "0603",
        "package_id": "C0603",
        "kind": "capacitor_chip",
        "description": "C0603",
        "body_width": 1.6,
        "body_height": 0.8,
        "default_height": 0.8,
        "pads": [
            {"name": "1", "x": -0.675, "y": 0.0, "width": 0.25, "height": 0.8, "rotation": 0.0, "roundness": 0.0, "mark": False},
            {"name": "2", "x": 0.675, "y": 0.0, "width": 0.25, "height": 0.8, "rotation": 0.0, "roundness": 0.0, "mark": False},
        ],
    },
    "C0805": {
        "footprint": "0805",
        "package_id": "C0805",
        "kind": "capacitor_chip",
        "description": "C0805",
        "body_width": 2.0,
        "body_height": 1.25,
        "default_height": 1.25,
        "pads": [
            {"name": "1", "x": -0.825, "y": 0.0, "width": 0.35, "height": 1.25, "rotation": 0.0, "roundness": 0.0, "mark": False},
            {"name": "2", "x": 0.825, "y": 0.0, "width": 0.35, "height": 1.25, "rotation": 0.0, "roundness": 0.0, "mark": False},
        ],
    },
    "C1206": {
        "footprint": "1206",
        "package_id": "C1206",
        "kind": "capacitor_chip",
        "description": "C1206",
        "body_width": 3.2,
        "body_height": 1.6,
        "default_height": 1.6,
        "pads": [
            {"name": "1", "x": -1.35, "y": 0.0, "width": 0.5, "height": 1.6, "rotation": 0.0, "roundness": 0.0, "mark": False},
            {"name": "2", "x": 1.35, "y": 0.0, "width": 0.5, "height": 1.6, "rotation": 0.0, "roundness": 0.0, "mark": False},
        ],
    },
}


DEFAULT_RULES = {
    "R0402": {"footprint": "0402", "enabled": True, "designator_prefixes": ["R"], "package_id": "R0402"},
    "C0402": {"footprint": "0402", "enabled": True, "designator_prefixes": ["C"], "package_id": "C0402"},
    "R0603": {"footprint": "0603", "enabled": True, "designator_prefixes": ["R"], "package_id": "R0603"},
    "C0603": {"footprint": "0603", "enabled": True, "designator_prefixes": ["C"], "package_id": "C0603"},
    "R0805": {"footprint": "0805", "enabled": True, "designator_prefixes": ["R"], "package_id": "R0805"},
    "C0805": {"footprint": "0805", "enabled": True, "designator_prefixes": ["C"], "package_id": "C0805"},
    "R1206": {"footprint": "1206", "enabled": True, "designator_prefixes": ["R"], "package_id": "R1206"},
    "C1206": {"footprint": "1206", "enabled": True, "designator_prefixes": ["C"], "package_id": "C1206"},
}


DEFAULT_NOZZLE_CONFIG = {
    "default_nozzle_tip_id": "503",
    "nozzle_tip_ids": ["503", "504", "505"],
    "package_nozzle_tip_ids": {
        "R0201": ["503"],
        "C0201": ["503"],
        "R0402": ["503"],
        "C0402": ["503"],
        "R0603": ["503"],
        "C0603": ["503"],
        "R0805": ["504"],
        "C0805": ["504"],
        "R1206": ["504"],
        "C1206": ["504"],
    },
}


def read_xlsx_records(path):
    rows = read_xlsx_rows(path)
    if not rows:
        return []
    headers = []
    for cell in rows[0]:
        headers.append(_clean_cell(cell))
    records = []
    for row in rows[1:]:
        record = {}
        has_value = False
        for index, header in enumerate(headers):
            if header == "":
                continue
            value = ""
            if index < len(row):
                value = _clean_cell(row[index])
            record[header] = value
            if value != "":
                has_value = True
        if has_value:
            records.append(record)
    return records


def read_xlsx_rows(path):
    workbook = zipfile.ZipFile(path)
    try:
        shared_strings = _read_shared_strings(workbook)
        sheet_name = _first_sheet_name(workbook)
        root = ET.fromstring(workbook.read(sheet_name))
    finally:
        workbook.close()

    rows = []
    for row in root.iter(_xlsx_tag("row")):
        values = []
        for cell in row.findall(_xlsx_tag("c")):
            reference = cell.attrib.get("r", "")
            if reference:
                column_index = _column_index(reference)
            else:
                column_index = len(values) + 1
            while len(values) < column_index - 1:
                values.append("")
            value = _cell_value(cell, shared_strings)
            if len(values) == column_index - 1:
                values.append(value)
            else:
                values[column_index - 1] = value
        rows.append(values)
    return rows


def _read_shared_strings(workbook):
    try:
        root = ET.fromstring(workbook.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    strings = []
    for item in root.iter(_xlsx_tag("si")):
        strings.append(_rich_text(item))
    return strings


def _first_sheet_name(workbook):
    try:
        workbook_root = ET.fromstring(workbook.read("xl/workbook.xml"))
        rel_id = None
        for sheet in workbook_root.iter(_xlsx_tag("sheet")):
            rel_id = sheet.attrib.get("{%s}id" % OFFICE_REL_NS)
            if rel_id:
                break
        if rel_id:
            rels_root = ET.fromstring(workbook.read("xl/_rels/workbook.xml.rels"))
            for rel in rels_root.iter(_package_rel_tag("Relationship")):
                if rel.attrib.get("Id") == rel_id:
                    return _normalize_workbook_target(rel.attrib.get("Target", ""))
    except Exception:
        pass
    names = [name for name in workbook.namelist() if name.startswith("xl/worksheets/sheet")]
    names.sort()
    if not names:
        raise ValueError("xlsx file does not contain a worksheet")
    return names[0]


def _normalize_workbook_target(target):
    if target.startswith("/"):
        return target[1:]
    if target.startswith("xl/"):
        return target
    return "xl/" + target


def _cell_value(cell, shared_strings):
    cell_type = cell.attrib.get("t", "")
    if cell_type == "inlineStr":
        return _rich_text(cell)
    value = cell.find(_xlsx_tag("v"))
    if value is None or value.text is None:
        return ""
    raw_value = value.text
    if cell_type == "s":
        try:
            return shared_strings[int(float(raw_value))]
        except Exception:
            return ""
    return raw_value


def _rich_text(element):
    parts = []
    for child in element.iter():
        if _local_name(child.tag) == "t" and child.text is not None:
            parts.append(child.text)
    return "".join(parts)


def _xlsx_tag(name):
    return "{%s}%s" % (SPREADSHEET_NS, name)


def _package_rel_tag(name):
    return "{%s}%s" % (PACKAGE_REL_NS, name)


def _local_name(tag):
    if "}" in tag:
        return tag.rsplit("}", 1)[1]
    return tag


def _column_index(reference):
    letters = "".join([ch for ch in reference if ch.isalpha()]).upper()
    index = 0
    for ch in letters:
        index = index * 26 + (ord(ch) - ord("A") + 1)
    if index == 0:
        return 1
    return index


def convert_records(bom_records, pickplace_records, package_templates, rules, side_filter="Both", selected_designators=None, include_disabled=False):
    pickplace_by_designator = {}
    selected_lookup = None
    if selected_designators is not None:
        selected_lookup = {}
        for designator in selected_designators:
            selected_lookup[TEXT_TYPE(designator)] = True
    for row in pickplace_records:
        designator = _get(row, "Designator", HEADER_DESIGNATOR_CN).strip()
        if designator:
            pickplace_by_designator[designator] = {
                "designator": designator,
                "x": _parse_mm(_get(row, "Mid X", "X")),
                "y": _parse_mm(_get(row, "Mid Y", "Y")),
                "layer": _get(row, "Layer", "Side").strip().upper(),
                "rotation": _parse_float(_get(row, "Rotation", "Rot", "Angle") or "0"),
            }

    placements = []
    skipped = []
    parts = {}
    package_ids = {}
    templates_by_id = _package_templates_by_id(package_templates)

    for row in bom_records:
        comment = _get(row, HEADER_COMMENT_CN, "Comment", "Value")
        footprint = _get(row, HEADER_FOOTPRINT_CN, "Footprint", "Package").strip().upper()
        jlc_code = _get(row, HEADER_JLC_CODE_CN, "JLCPCB Part #", "LCSC Part #", "JLCCode").strip()
        designators = _split_designators(_get(row, HEADER_DESIGNATOR_CN, "Designator", "References"))
        for designator in designators:
            rule = _matching_rule(rules, footprint, designator)
            pickplace = pickplace_by_designator.get(designator)
            default_reason = _skip_reason(designator, footprint, comment, rule)
            default_selected = default_reason is None
            if include_disabled:
                package_id = _candidate_package_id(footprint, rule, package_templates, designator)
                template = templates_by_id.get(package_id)
                reason = None
                if template is None:
                    reason = "unsupported footprint %r" % footprint
                elif pickplace is None:
                    reason = "missing PickPlace row"
                if reason is not None:
                    skipped.append("%s: %s" % (designator, reason))
                    continue
            else:
                reason = default_reason
                if reason is None and pickplace is None:
                    reason = "missing PickPlace row"
                if reason is not None:
                    skipped.append("%s: %s" % (designator, reason))
                    continue
                package_id = rule["package_id"]
                template = templates_by_id.get(package_id)
            placement_side = _side(pickplace["layer"])
            if not _side_matches(placement_side, side_filter):
                skipped.append("%s: filtered by side %s" % (designator, placement_side))
                continue
            if selected_lookup is not None and designator not in selected_lookup:
                skipped.append("%s: not selected in filter list" % designator)
                continue
            if template is None:
                skipped.append("%s: jlcdfm config references missing package %s" % (designator, package_id))
                continue
            part_id = _part_id(designator, comment, footprint)
            placement = {
                "designator": designator,
                "part_id": part_id,
                "package_id": package_id,
                "footprint": footprint,
                "value": comment,
                "jlc_code": jlc_code,
                "x": pickplace["x"],
                "y": pickplace["y"],
                "side": placement_side,
                "rotation": pickplace["rotation"],
                "default_selected": default_selected,
            }
            placements.append(placement)
            package_ids[package_id] = True
            if part_id not in parts:
                parts[part_id] = {
                    "id": part_id,
                    "name": comment,
                    "package_id": package_id,
                    "height": template["default_height"],
                }

    return {
        "placements": placements,
        "skipped": skipped,
        "parts": parts,
        "package_ids": sorted(package_ids.keys()),
    }


def _side_matches(side, side_filter):
    normalized = TEXT_TYPE(side_filter or "Both").strip().lower()
    if normalized in ("both", "all", "top and bottom"):
        return True
    if normalized in ("top", "top only"):
        return side == "Top"
    if normalized in ("bottom", "bottom only"):
        return side == "Bottom"
    return True


def _get(row, *names):
    for name in names:
        if name in row:
            return row[name]
    return ""


def _split_designators(value):
    result = []
    for item in value.split(","):
        item = item.strip()
        if item:
            result.append(item)
    return result


def _parse_mm(value):
    normalized = value.strip().lower().replace(",", ".")
    match = re.match(r"^\s*([-+]?(?:\d+(?:\.\d*)?|\.\d+))(?:\s*(mm|mil|inch|in))?\s*$", normalized)
    if not match:
        raise ValueError("invalid coordinate: %r" % value)
    number = float(match.group(1))
    unit = match.group(2) or "mm"
    if unit == "mm":
        return number
    if unit == "mil":
        return number * 0.0254
    if unit in ("inch", "in"):
        return number * 25.4
    raise ValueError("unsupported coordinate unit: %s" % unit)


def _parse_float(value):
    text = _clean_cell(value)
    if text == "":
        return 0.0
    return float(text.replace(",", "."))


def _skip_reason(designator, footprint, comment, rule):
    if rule is None or not rule.get("enabled", True):
        return "unsupported footprint %r" % footprint
    if _designator_prefix(designator) not in rule.get("designator_prefixes", []):
        return "designator prefix not enabled for footprint %r" % footprint
    if _looks_polar_or_non_chip(comment):
        return "comment looks polar or non-chip"
    return None


def _looks_polar_or_non_chip(comment):
    upper = comment.upper()
    blocked = ("LED", "TANT", "TANTAL", "ELECTRO", "ALUMIN", "INDUCT", u"\u78c1", u"\u7535\u611f", u"\u94bd", u"\u7535\u89e3")
    for token in blocked:
        if token in upper:
            return True
    return False


def _part_id(designator, comment, footprint):
    kind = _designator_prefix(designator) or "X"
    return _safe_id("%s%s-%s" % (kind, footprint, _normalized_value_for_id(comment)))


def _normalized_value_for_id(value):
    normalized = value.strip().upper()
    normalized = normalized.replace(u"\u03a9", "R")
    normalized = normalized.replace("OHMS", "R")
    normalized = normalized.replace("OHM", "R")
    normalized = normalized.replace(u"\u039c", "U")
    normalized = normalized.replace(u"\u03bc", "U")
    normalized = normalized.replace(u"\u00b5", "U")
    normalized = re.sub(r"\s+", "", normalized)
    return normalized or "UNKNOWN"


def _safe_id(value):
    normalized = re.sub(r"[^A-Za-z0-9_.-]+", "_", value.strip())
    normalized = re.sub(r"_+", "_", normalized).strip("_")
    return normalized or "UNKNOWN"


def _side(layer):
    upper = layer.upper()
    if upper.startswith("B") or upper.startswith("Y"):
        return "Bottom"
    return "Top"


def _designator_prefix(designator):
    match = re.match(r"([A-Za-z]+)(?=\d)", designator.strip())
    if not match:
        return ""
    return match.group(1).upper()


def _clean_cell(value):
    if value is None:
        return ""
    return TEXT_TYPE(value).strip()


def _package_templates_by_id(package_templates):
    templates = {}
    for key in package_templates:
        template = package_templates[key]
        templates[template["package_id"]] = template
    return templates


def _matching_rule(rules, footprint, designator):
    normalized_footprint = TEXT_TYPE(footprint or "").strip().upper()
    prefix = _designator_prefix(designator)
    for rule_key in sorted(rules.keys()):
        rule = rules[rule_key]
        if TEXT_TYPE(rule.get("footprint", "")).strip().upper() != normalized_footprint:
            continue
        prefixes = rule.get("designator_prefixes", [])
        if prefixes and prefix not in prefixes:
            continue
        if not prefixes and prefix:
            continue
        return rule
    return None


def _candidate_package_id(footprint, rule, package_templates, designator=None):
    if rule is not None and rule.get("package_id"):
        return rule["package_id"]
    candidates = _package_templates_for_footprint(package_templates, footprint)
    if len(candidates) == 1:
        return candidates[0]["package_id"]
    prefix = _designator_prefix(designator or "")
    if prefix:
        for template in candidates:
            package_id = TEXT_TYPE(template.get("package_id", "")).strip().upper()
            if package_id.startswith(prefix):
                return template["package_id"]
    return ""


def _package_templates_for_footprint(package_templates, footprint):
    normalized_footprint = TEXT_TYPE(footprint or "").strip().upper()
    candidates = []
    for key in sorted(package_templates.keys()):
        template = package_templates[key]
        if TEXT_TYPE(template.get("footprint", "")).strip().upper() == normalized_footprint:
            candidates.append(template)
    return candidates


def load_conversion_config(packages_path, jlcdfm_path=None):
    packages = _clone_packages(DEFAULT_PACKAGE_TEMPLATES)
    if packages_path is not None and os.path.isfile(packages_path):
        parser = configparser.RawConfigParser()
        parser.read(packages_path)
        for section in parser.sections():
            if section.startswith("package:"):
                package_id = section.split(":", 1)[1].strip()
                package = _read_package_section(parser, section, package_id)
                packages[package["package_id"]] = package

    if jlcdfm_path is None or not os.path.isfile(jlcdfm_path):
        return packages, _clone_rules(DEFAULT_RULES)

    parser = configparser.RawConfigParser()
    parser.read(jlcdfm_path)
    rules = {}
    for section in parser.sections():
        if section.startswith("enable:"):
            rule_id = section.split(":", 1)[1].strip().upper()
            rules[rule_id] = _read_enable_section(parser, section, rule_id, packages)
    return packages, rules


def load_nozzle_config(nozzles_path=None):
    if nozzles_path is None or not os.path.isfile(nozzles_path):
        return _clone_nozzle_config(DEFAULT_NOZZLE_CONFIG)

    nozzle_config = _empty_nozzle_config()
    parser = configparser.RawConfigParser()
    parser.read(nozzles_path)
    if parser.has_section("defaults"):
        default_id = _ini_get(parser, "defaults", "default_nozzle_tip_id", nozzle_config["default_nozzle_tip_id"]).strip()
        if default_id:
            nozzle_config["default_nozzle_tip_id"] = default_id

    for section in parser.sections():
        if section.startswith("nozzle:"):
            nozzle_tip_id = section.split(":", 1)[1].strip()
            if nozzle_tip_id:
                _read_nozzle_section(parser, section, nozzle_tip_id, nozzle_config)
    return nozzle_config


def nozzle_tip_ids_for_package(package_id, nozzle_config):
    if nozzle_config is None:
        nozzle_config = DEFAULT_NOZZLE_CONFIG
    package_ids = nozzle_config.get("package_nozzle_tip_ids", {})
    nozzle_tip_ids = package_ids.get(_package_id_key(package_id), [])
    if nozzle_tip_ids:
        return list(nozzle_tip_ids)
    default_id = TEXT_TYPE(nozzle_config.get("default_nozzle_tip_id", "")).strip()
    if default_id:
        return [default_id]
    return []


def package_nozzle_tip_ids(package_id, nozzle_config, selected_nozzle_tip_ids=None):
    if selected_nozzle_tip_ids is not None:
        selected = selected_nozzle_tip_ids.get(_package_id_key(package_id), [])
        if selected:
            return list(selected)
    return nozzle_tip_ids_for_package(package_id, nozzle_config)


def sync_nozzle_tip_for_package(model, changed_row):
    package_id = _package_id_key(model.getValueAt(changed_row, PACKAGE_COLUMN))
    nozzle_tip_id = TEXT_TYPE(model.getValueAt(changed_row, NOZZLE_TIP_COLUMN) or "").strip()
    if not package_id:
        return
    for row in range(model.getRowCount()):
        if row == changed_row:
            continue
        if _package_id_key(model.getValueAt(row, PACKAGE_COLUMN)) != package_id:
            continue
        current = TEXT_TYPE(model.getValueAt(row, NOZZLE_TIP_COLUMN) or "").strip()
        if current != nozzle_tip_id:
            model.setValueAt(nozzle_tip_id, row, NOZZLE_TIP_COLUMN)


def nozzle_tip_choices(nozzle_config):
    if nozzle_config is None:
        nozzle_config = DEFAULT_NOZZLE_CONFIG
    choices = []
    _append_unique(choices, nozzle_config.get("default_nozzle_tip_id", ""))
    for nozzle_tip_id in nozzle_config.get("nozzle_tip_ids", []):
        _append_unique(choices, nozzle_tip_id)
    for package_id in nozzle_config.get("package_nozzle_tip_ids", {}):
        for nozzle_tip_id in nozzle_config["package_nozzle_tip_ids"][package_id]:
            _append_unique(choices, nozzle_tip_id)
    return choices


def _clone_nozzle_config(nozzle_config):
    result = {
        "default_nozzle_tip_id": nozzle_config.get("default_nozzle_tip_id", "503"),
        "nozzle_tip_ids": list(nozzle_config.get("nozzle_tip_ids", [])),
        "package_nozzle_tip_ids": {},
    }
    for package_id in nozzle_config.get("package_nozzle_tip_ids", {}):
        result["package_nozzle_tip_ids"][_package_id_key(package_id)] = list(nozzle_config["package_nozzle_tip_ids"][package_id])
    return result


def _empty_nozzle_config():
    return {
        "default_nozzle_tip_id": "503",
        "nozzle_tip_ids": [],
        "package_nozzle_tip_ids": {},
    }


def _read_nozzle_section(parser, section, nozzle_tip_id, nozzle_config):
    for package_id in _split_ini_list(_ini_get(parser, section, "package_ids", "")):
        key = _package_id_key(package_id)
        if not key:
            continue
        if key not in nozzle_config["package_nozzle_tip_ids"]:
            nozzle_config["package_nozzle_tip_ids"][key] = []
        _append_unique(nozzle_config["nozzle_tip_ids"], nozzle_tip_id)
        _append_unique(nozzle_config["package_nozzle_tip_ids"][key], nozzle_tip_id)


def _split_ini_list(value):
    result = []
    for item in re.split(r"[,|;]+", TEXT_TYPE(value or "")):
        item = item.strip()
        if item:
            result.append(item)
    return result


def _package_id_key(package_id):
    return TEXT_TYPE(package_id or "").strip().upper()


def _append_unique(values, value):
    value = TEXT_TYPE(value).strip()
    if value and value not in values:
        values.append(value)


def _clone_packages(packages):
    result = {}
    for package_key in packages:
        template = packages[package_key]
        clone = {}
        for field_name in template:
            if field_name == "pads":
                clone[field_name] = [dict(pad) for pad in template[field_name]]
            else:
                clone[field_name] = template[field_name]
        result[template["package_id"]] = clone
    return result


def _clone_rules(rules):
    result = {}
    for key in rules:
        rule = dict(rules[key])
        rule["designator_prefixes"] = list(rule["designator_prefixes"])
        result[key] = rule
    return result


def _read_package_section(parser, section, package_id):
    footprint = _ini_get(parser, section, "footprint", package_id).strip().upper()
    package = {
        "footprint": footprint,
        "package_id": package_id,
        "kind": _ini_get(parser, section, "kind", "custom").strip() or "custom",
        "description": _ini_get(parser, section, "description", package_id).strip() or package_id,
        "body_width": float(_ini_get(parser, section, "body_width", "0")),
        "body_height": float(_ini_get(parser, section, "body_height", "0")),
        "default_height": float(_ini_get(parser, section, "default_height", "0")),
        "pads": _parse_ini_pads(_ini_get(parser, section, "pads", "")),
    }
    if not package["pads"]:
        raise ValueError("%s must define pads" % section)
    return package


def _read_enable_section(parser, section, rule_id, package_templates):
    footprint = _ini_get(parser, section, "footprint", rule_id).strip().upper()
    package_id = _ini_get(parser, section, "package_id", "").strip()
    if not package_id:
        templates_by_id = _package_templates_by_id(package_templates)
        if rule_id in templates_by_id:
            package_id = rule_id
        else:
            package_id = _candidate_package_id(footprint, None, package_templates)
    return _read_rule_values(parser, section, footprint, package_id)


def _read_rule_values(parser, section, footprint, package_id):
    prefixes = []
    for item in _ini_get(parser, section, "designator_prefixes", "").replace("|", ",").split(","):
        item = item.strip().upper()
        if item:
            prefixes.append(item)
    return {
        "footprint": footprint,
        "enabled": _ini_bool(_ini_get(parser, section, "enabled", "true")),
        "designator_prefixes": prefixes,
        "package_id": package_id,
    }


def _parse_ini_pads(value):
    pads = []
    normalized = value.replace("\n", " ")
    for item in normalized.split(";"):
        item = item.strip()
        if not item:
            continue
        columns = [column.strip() for column in item.split(",")]
        if len(columns) < 7:
            raise ValueError("pad entry must contain name,x,y,width,height,rotation,roundness: %s" % item)
        mark = False
        if len(columns) >= 8:
            mark = _ini_bool(columns[7])
        pads.append({
            "name": columns[0],
            "x": float(columns[1]),
            "y": float(columns[2]),
            "width": float(columns[3]),
            "height": float(columns[4]),
            "rotation": float(columns[5]),
            "roundness": float(columns[6]),
            "mark": mark,
        })
    return pads


def _ini_get(parser, section, option, default):
    if parser.has_option(section, option):
        return parser.get(section, option)
    return default


def _ini_bool(value):
    return TEXT_TYPE(value).strip().lower() in ("1", "true", "yes", "y", "on")


def infer_board_size_from_gerber_dir(gerber_dir):
    candidates = _candidate_gerber_files(gerber_dir)
    if not candidates:
        raise ValueError("no Gerber files found in %s" % gerber_dir)
    best_bounds = None
    for path in candidates:
        bounds = _bounds_from_gerber_file(path)
        if bounds is None:
            continue
        if best_bounds is None or _bounds_area(bounds) > _bounds_area(best_bounds):
            best_bounds = bounds
    if best_bounds is None:
        raise ValueError("could not infer board size from Gerber files in %s" % gerber_dir)
    min_x, min_y, max_x, max_y = best_bounds
    return max_x - min_x, max_y - min_y


def _candidate_gerber_files(gerber_dir):
    files = []
    for root, dirs, names in os.walk(gerber_dir):
        for name in names:
            files.append(os.path.join(root, name))
    for suffixes in ((".gm",), (".gko", ".gml"), (".gbr",), (".gtl", ".gbl", ".gtp", ".gpt")):
        matches = []
        for path in files:
            if os.path.splitext(path)[1].lower() in suffixes:
                matches.append(path)
        if matches:
            return matches
    return files


def _bounds_from_gerber_file(path):
    text = _read_text_file(path)
    x_decimals, y_decimals = _format_decimals(text)
    unit_scale = 25.4 if "%MOIN" in text.upper() else 1.0
    xs = []
    ys = []
    current_x = None
    current_y = None
    for command in text.replace("\n", "").split("*"):
        match_x = re.search(r"X([-+]?\d+)", command)
        match_y = re.search(r"Y([-+]?\d+)", command)
        if match_x:
            current_x = int(match_x.group(1)) / float(10 ** x_decimals) * unit_scale
        if match_y:
            current_y = int(match_y.group(1)) / float(10 ** y_decimals) * unit_scale
        if current_x is not None and current_y is not None and (match_x or match_y):
            xs.append(current_x)
            ys.append(current_y)
    if not xs or not ys:
        return None
    return min(xs), min(ys), max(xs), max(ys)


def _read_text_file(path):
    handle = open(path, "rb")
    try:
        data = handle.read()
    finally:
        handle.close()
    try:
        return data.decode("utf-8", "ignore")
    except AttributeError:
        return data


def _format_decimals(text):
    match = re.search(r"%FSLA?X(\d)(\d)Y(\d)(\d)\*%", text, re.IGNORECASE)
    if not match:
        return 4, 4
    return int(match.group(2)), int(match.group(4))


def _bounds_area(bounds):
    min_x, min_y, max_x, max_y = bounds
    return max(0.0, max_x - min_x) * max(0.0, max_y - min_y)


class ConversionWizardDialog(object):
    PAGE_INPUTS = 0
    PAGE_JOB = 1
    PAGE_BOARD = 2
    PAGE_FILTER = 3

    def __init__(self, config_path, package_templates, rules, nozzle_config):
        self.config_path = config_path
        self.package_templates = package_templates
        self.rules = rules
        self.nozzle_config = nozzle_config
        self.completed = False
        self.options = None
        self.page_index = 0
        self.bom_records = None
        self.pickplace_records = None
        self.preview_data = None
        self.last_chooser_dir_path = load_last_chooser_dir_path()
        self.working = False

        self.dialog = JDialog(gui, SCRIPT_TITLE, True)
        self.dialog.setDefaultCloseOperation(JDialog.DISPOSE_ON_CLOSE)
        self.dialog.setMinimumSize(Dimension(900, 580))
        self.dialog.setLocationRelativeTo(gui)

        self.cards = JPanel()
        self.card_layout = CardLayout()
        self.cards.setLayout(self.card_layout)

        self.gerber_field = JTextField(56)
        self.bom_field = JTextField(56)
        self.pickplace_field = JTextField(56)
        self.output_field = JTextField(56)
        self.board_name_field = JTextField(32)
        self.existing_job_field = JTextField(56)
        self.width_field = JTextField(12)
        self.height_field = JTextField(12)

        self.create_new_radio = JRadioButton("Create new job", True)
        self.append_current_radio = JRadioButton("Append to current job")
        self.append_existing_radio = JRadioButton("Select existing job file")
        self.side_top_radio = JRadioButton("Top only")
        self.side_bottom_radio = JRadioButton("Bottom only")
        self.side_both_radio = JRadioButton("Top and Bottom", True)

        self.filter_model = PlacementFilterTableModel(["Use", "Designator", "Value", "Footprint", "Side", "X", "Y", "Rotation", "Part", "Package", "Nozzle Tip"], 0)
        self.filter_table = JTable(self.filter_model)
        self._configure_filter_table()
        self.status_area = JTextArea()
        self.status_area.setEditable(False)
        self.skipped_area = self.status_area
        self.progress_bar = JProgressBar()

        self.back_button = JButton("Back")
        self.next_button = JButton("Next")
        self.start_button = JButton("Start")
        self.cancel_button = JButton("Cancel")

        self._build_dialog()
        self._update_navigation()

    def _configure_filter_table(self):
        combo = JComboBox()
        for nozzle_tip_id in nozzle_tip_choices(self.nozzle_config):
            combo.addItem(nozzle_tip_id)
        try:
            nozzle_column = self.filter_table.getColumnModel().getColumn(NOZZLE_TIP_COLUMN)
            nozzle_column.setCellEditor(DefaultCellEditor(combo))
            nozzle_column.setPreferredWidth(80)
        except Exception:
            pass

    def show_dialog(self):
        self.dialog.setVisible(True)
        if self.completed:
            return self.options
        return None

    def _build_dialog(self):
        content = JPanel(BorderLayout(8, 8))
        content.setBorder(EmptyBorder(10, 10, 10, 10))

        self.cards.add(self._build_inputs_page(), "inputs")
        self.cards.add(self._build_job_page(), "job")
        self.cards.add(self._build_board_page(), "board")
        self.cards.add(self._build_filter_page(), "filter")

        buttons = JPanel()
        buttons.add(self.back_button)
        buttons.add(self.next_button)
        buttons.add(self.start_button)
        buttons.add(self.cancel_button)

        self.back_button.addActionListener(lambda event: self._back())
        self.next_button.addActionListener(lambda event: self._next())
        self.start_button.addActionListener(lambda event: self._start())
        self.cancel_button.addActionListener(lambda event: self.dialog.dispose())

        content.add(self.cards, BorderLayout.CENTER)
        content.add(buttons, BorderLayout.SOUTH)
        self.dialog.getContentPane().add(content)
        self.dialog.pack()

    def _build_inputs_page(self):
        panel = self._new_form_panel("Input files")
        self._add_file_row(panel, 0, "Gerber directory", self.gerber_field, lambda event: self._choose_directory(self.gerber_field, "Select unzipped Gerber directory"), "Optional. Used to infer board size.")
        self._add_file_row(panel, 1, "BOM .xlsx", self.bom_field, lambda event: self._choose_xlsx(self.bom_field, "Select JLC BOM .xlsx"), "Required Excel workbook.")
        self._add_file_row(panel, 2, "PickPlace .xlsx", self.pickplace_field, lambda event: self._choose_xlsx(self.pickplace_field, "Select JLC PickPlace/CPL .xlsx"), "Required Excel workbook.")
        return panel

    def _build_job_page(self):
        panel = self._new_form_panel("Job target")
        group = ButtonGroup()
        group.add(self.create_new_radio)
        group.add(self.append_current_radio)
        group.add(self.append_existing_radio)

        current_job = self._current_job_name()
        self.append_current_radio.setText("Append to current job: %s" % current_job)
        if current_job == "(no saved job open)":
            self.append_current_radio.setEnabled(False)

        self._add_component_row(panel, 0, "Mode", self.create_new_radio)
        self._add_component_row(panel, 1, "", self.append_current_radio)
        self._add_component_row(panel, 2, "", self.append_existing_radio)
        self._add_file_row(panel, 3, "", self.existing_job_field, lambda event: self._choose_job(self.existing_job_field, "Select existing OpenPnP job"), "Select existing job file")
        self._add_file_row(panel, 4, "Output directory", self.output_field, lambda event: self._choose_directory(self.output_field, "Select output directory"), "Board XML and report are written here.")
        self._add_component_row(panel, 10, "Board name", self.board_name_field)
        return panel

    def _build_board_page(self):
        panel = self._new_form_panel("Board and side")
        self._add_component_row(panel, 0, "Board width mm", self.width_field)
        self._add_component_row(panel, 1, "Board height mm", self.height_field)
        group = ButtonGroup()
        group.add(self.side_top_radio)
        group.add(self.side_bottom_radio)
        group.add(self.side_both_radio)
        self._add_component_row(panel, 2, "Import side", self.side_top_radio)
        self._add_component_row(panel, 3, "", self.side_bottom_radio)
        self._add_component_row(panel, 4, "", self.side_both_radio)
        return panel

    def _build_filter_page(self):
        panel = JPanel(BorderLayout(8, 8))
        panel.setBorder(EmptyBorder(8, 8, 8, 8))
        panel.add(JLabel("Select placements to convert"), BorderLayout.NORTH)
        panel.add(JScrollPane(self.filter_table), BorderLayout.CENTER)
        bottom = JPanel(BorderLayout(4, 4))
        bottom.add(JLabel("Status and skipped rows"), BorderLayout.NORTH)
        bottom.add(JScrollPane(self.status_area), BorderLayout.CENTER)
        bottom.add(self.progress_bar, BorderLayout.SOUTH)
        bottom.setPreferredSize(Dimension(850, 170))
        panel.add(bottom, BorderLayout.SOUTH)
        return panel

    def _new_form_panel(self, title):
        panel = JPanel(GridBagLayout())
        panel.setBorder(EmptyBorder(12, 12, 12, 12))
        header = JLabel(title)
        constraints = GridBagConstraints()
        constraints.gridx = 0
        constraints.gridy = 0
        constraints.gridwidth = 3
        constraints.anchor = GridBagConstraints.WEST
        constraints.insets = Insets(0, 0, 12, 0)
        panel.add(header, constraints)
        return panel

    def _add_file_row(self, panel, row, label, field, action, hint):
        base_row = row * 2
        self._add_component_row(panel, base_row, label, field)
        button = JButton("Browse")
        button.addActionListener(action)
        constraints = GridBagConstraints()
        constraints.gridx = 2
        constraints.gridy = base_row + 1
        constraints.insets = Insets(4, 8, 4, 0)
        constraints.anchor = GridBagConstraints.WEST
        panel.add(button, constraints)
        if hint:
            hint_label = JLabel(hint)
            hint_constraints = GridBagConstraints()
            hint_constraints.gridx = 1
            hint_constraints.gridy = base_row + 2
            hint_constraints.gridwidth = 2
            hint_constraints.anchor = GridBagConstraints.WEST
            hint_constraints.insets = Insets(0, 0, 6, 0)
            panel.add(hint_label, hint_constraints)

    def _add_component_row(self, panel, row, label, component):
        label_component = JLabel(label)
        constraints = GridBagConstraints()
        constraints.gridx = 0
        constraints.gridy = row + 1
        constraints.anchor = GridBagConstraints.WEST
        constraints.insets = Insets(4, 0, 4, 8)
        panel.add(label_component, constraints)

        constraints = GridBagConstraints()
        constraints.gridx = 1
        constraints.gridy = row + 1
        constraints.weightx = 1.0
        constraints.fill = GridBagConstraints.HORIZONTAL
        constraints.insets = Insets(4, 0, 4, 0)
        panel.add(component, constraints)

    def _choose_xlsx(self, target_field, title):
        chooser = JFileChooser()
        chooser.setDialogTitle(title)
        chooser.setFileSelectionMode(JFileChooser.FILES_ONLY)
        _set_file_filter(chooser, "Excel Workbook (*.xlsx)", ["xlsx"])
        self._set_initial_chooser_directory(chooser, target_field)
        if chooser.showOpenDialog(self.dialog) == JFileChooser.APPROVE_OPTION:
            path = _file_path(chooser.getSelectedFile())
            if not _has_suffix(path, ".xlsx"):
                self._error("Please select an .xlsx file.")
                return
            target_field.setText(path)
            self._remember_chooser_selection(path)

    def _choose_job(self, target_field, title):
        chooser = JFileChooser()
        chooser.setDialogTitle(title)
        chooser.setFileSelectionMode(JFileChooser.FILES_ONLY)
        _set_file_filter(chooser, "OpenPnP Job (*.job.xml)", ["xml"])
        self._set_initial_chooser_directory(chooser, target_field)
        if chooser.showOpenDialog(self.dialog) == JFileChooser.APPROVE_OPTION:
            path = _file_path(chooser.getSelectedFile())
            if not _has_suffix(path, ".job.xml"):
                self._error("Please select an OpenPnP .job.xml file.")
                return
            target_field.setText(path)
            self.append_existing_radio.setSelected(True)
            self._remember_chooser_selection(path)

    def _choose_directory(self, target_field, title):
        chooser = JFileChooser()
        chooser.setDialogTitle(title)
        chooser.setFileSelectionMode(JFileChooser.DIRECTORIES_ONLY)
        self._set_initial_chooser_directory(chooser, target_field)
        if chooser.showOpenDialog(self.dialog) == JFileChooser.APPROVE_OPTION:
            path = _file_path(chooser.getSelectedFile())
            target_field.setText(path)
            self._remember_chooser_selection(path)

    def _set_initial_chooser_directory(self, chooser, target_field):
        path = self._initial_chooser_directory(target_field)
        if not path:
            return
        try:
            chooser.setCurrentDirectory(File(path))
        except Exception:
            pass

    def _initial_chooser_directory(self, target_field):
        candidates = [
            _chooser_directory_for_path(_field_text(target_field)),
            self.last_chooser_dir_path,
            _chooser_directory_for_path(_field_text(self.gerber_field)),
            _chooser_directory_for_path(_field_text(self.bom_field)),
            _chooser_directory_for_path(_field_text(self.pickplace_field)),
            _chooser_directory_for_path(_field_text(self.output_field)),
            _chooser_directory_for_path(_field_text(self.existing_job_field)),
            _chooser_directory_for_path(self._current_job_file_path() or ""),
        ]
        for path in candidates:
            directory = _chooser_directory_for_path(path)
            if directory:
                return directory
        return ""

    def _remember_chooser_selection(self, path):
        directory = _chooser_directory_for_path(path)
        if directory:
            self.last_chooser_dir_path = directory
            save_last_chooser_dir_path(directory)

    def _next(self):
        if not self._validate_page():
            return
        self.page_index += 1
        self._show_current_page()

    def _back(self):
        if self.page_index > 0:
            self.page_index -= 1
            self._show_current_page()

    def _show_current_page(self):
        names = ["inputs", "job", "board", "filter"]
        self.card_layout.show(self.cards, names[self.page_index])
        self._update_navigation()

    def _update_navigation(self):
        if self.working:
            self.back_button.setEnabled(False)
            self.next_button.setEnabled(False)
            self.start_button.setEnabled(False)
            self.cancel_button.setEnabled(False)
            return
        if self.completed:
            self.back_button.setEnabled(False)
            self.next_button.setEnabled(False)
            self.start_button.setEnabled(False)
            self.cancel_button.setEnabled(True)
            self.cancel_button.setText("Close")
            return
        self.back_button.setEnabled(self.page_index > 0)
        self.next_button.setEnabled(self.page_index < self.PAGE_FILTER)
        self.start_button.setEnabled(self.page_index == self.PAGE_FILTER)

    def _validate_page(self):
        if self.page_index == self.PAGE_INPUTS:
            return self._validate_inputs()
        if self.page_index == self.PAGE_JOB:
            return self._validate_job()
        if self.page_index == self.PAGE_BOARD:
            return self._validate_board_and_prepare_filter()
        return True

    def _validate_inputs(self):
        bom_path = _field_text(self.bom_field)
        pickplace_path = _field_text(self.pickplace_field)
        gerber_path = _field_text(self.gerber_field)
        if not _is_file_with_suffix(bom_path, ".xlsx"):
            self._error("BOM must be an existing .xlsx file.")
            return False
        if not _is_file_with_suffix(pickplace_path, ".xlsx"):
            self._error("PickPlace/CPL must be an existing .xlsx file.")
            return False
        if gerber_path and not os.path.isdir(gerber_path):
            self._error("Gerber input must be an unzipped directory.")
            return False
        try:
            self.bom_records = read_xlsx_records(bom_path)
            self.pickplace_records = read_xlsx_records(pickplace_path)
        except Exception as e:
            self._error("Unable to read input workbook:\n%s" % e)
            return False
        if not self.board_name_field.getText().strip():
            self.board_name_field.setText(DEFAULT_BOARD_NAME)
        if gerber_path:
            try:
                width, height = infer_board_size_from_gerber_dir(gerber_path)
                self.width_field.setText(_number_text(width))
                self.height_field.setText(_number_text(height))
            except Exception as e:
                self._warning("Gerber size inference failed. Enter board size manually on the next page.\n%s" % e)
        return True

    def _validate_job(self):
        output_path = _field_text(self.output_field)
        board_name = _safe_file_base(_field_text(self.board_name_field))
        if not board_name:
            self._error("Board name is required.")
            return False
        self.board_name_field.setText(board_name)
        if not output_path:
            default_dir = self._default_output_dir()
            if default_dir:
                self.output_field.setText(default_dir)
                output_path = default_dir
        if not output_path:
            self._error("Output directory is required.")
            return False
        if os.path.exists(output_path) and not os.path.isdir(output_path):
            self._error("Output path must be a directory.")
            return False
        if self.append_current_radio.isSelected():
            if self._current_job_file_path() is None:
                self._error("No saved current job is open.")
                return False
        if self.append_existing_radio.isSelected():
            job_path = _field_text(self.existing_job_field)
            if not _is_file_with_suffix(job_path, ".job.xml"):
                self._error("Existing job must be an existing .job.xml file.")
                return False
        return True

    def _validate_board_and_prepare_filter(self):
        try:
            width = float(_field_text(self.width_field).replace(",", "."))
            height = float(_field_text(self.height_field).replace(",", "."))
        except Exception:
            self._error("Board width and height must be numbers in millimeters.")
            return False
        if width <= 0.0 or height <= 0.0:
            self._error("Board width and height must be greater than zero.")
            return False
        self._populate_filter_table()
        return True

    def _populate_filter_table(self):
        side_filter = self._side_filter()
        self.preview_data = convert_records(self.bom_records, self.pickplace_records, self.package_templates, self.rules, side_filter=side_filter, include_disabled=True)
        self.filter_model.setRowCount(0)
        for item in self.preview_data["placements"]:
            nozzle_tip_ids = nozzle_tip_ids_for_package(item["package_id"], self.nozzle_config)
            nozzle_tip_id = ""
            if nozzle_tip_ids:
                nozzle_tip_id = nozzle_tip_ids[0]
            self.filter_model.addRow([
                bool(item.get("default_selected", True)),
                item["designator"],
                item["value"],
                item["footprint"],
                item["side"],
                item["x"],
                item["y"],
                item["rotation"],
                item["part_id"],
                item["package_id"],
                nozzle_tip_id,
            ])
        skipped = self.preview_data["skipped"]
        self.skipped_area.setText("\n".join(skipped[:200]))
        self.progress_bar.setValue(0)
        if not self.preview_data["placements"]:
            self._warning("No package-library placements matched the current side and footprint filters.")

    def _start(self):
        selected = self._selected_designators()
        if not selected:
            self._error("Select at least one placement.")
            return
        output_dir = File(_field_text(self.output_field))
        if not output_dir.exists():
            output_dir.mkdirs()
        self.options = {
            "bom_path": _field_text(self.bom_field),
            "pickplace_path": _field_text(self.pickplace_field),
            "gerber_dir": _field_text(self.gerber_field),
            "output_dir": output_dir,
            "board_name": _safe_file_base(_field_text(self.board_name_field)),
            "board_width": float(_field_text(self.width_field).replace(",", ".")),
            "board_height": float(_field_text(self.height_field).replace(",", ".")),
            "side_filter": self._side_filter(),
            "selected_designators": selected,
            "selected_nozzle_tip_ids_by_package": self._selected_nozzle_tip_ids_by_package(),
            "job_mode": self._job_mode(),
            "append_job_path": self._append_job_path(),
        }
        self.status_area.setText("")
        self._append_work_status("Preparing conversion...")
        self._set_working(True)
        ConversionWorker(self).execute()

    def _set_working(self, working):
        self.working = working
        if working:
            self.progress_bar.setIndeterminate(True)
            self.start_button.setText("Working...")
            self.cancel_button.setText("Cancel")
        else:
            self.progress_bar.setIndeterminate(False)
            self.start_button.setText("Start")
            self.cancel_button.setText("Close" if self.completed else "Cancel")
        self._update_navigation()

    def _append_work_status(self, message):
        text = TEXT_TYPE(self.status_area.getText() or "")
        if text:
            text += "\n"
        text += message
        self.status_area.setText(text)
        try:
            self.status_area.setCaretPosition(len(text))
        except Exception:
            pass

    def _run_conversion(self):
        self._append_work_status("Converting selected placements...")
        data = convert_records(
            self.bom_records,
            self.pickplace_records,
            self.package_templates,
            self.rules,
            side_filter=self.options["side_filter"],
            selected_designators=self.options["selected_designators"],
            include_disabled=True,
        )
        if not data["placements"]:
            raise ValueError("No selected placements were found.")
        self._append_work_status("Updating OpenPnP packages, nozzle tips, parts, board, and job...")
        stats = apply_to_openpnp(data, self.package_templates, self.options, self.nozzle_config)
        self._append_work_status("Writing conversion report...")
        write_report(self.options["output_dir"], data, stats, self.config_path, self.options)
        return {"data": data, "stats": stats}

    def _finish_conversion(self, result):
        self.completed = True
        self.progress_bar.setValue(100)
        self._set_working(False)
        self.status_area.setText(self._conversion_result_text(result["data"], result["stats"]))

    def _fail_conversion(self, error):
        self.completed = False
        self._set_working(False)
        self._append_work_status("Conversion failed: %s" % error)
        self._error("Conversion failed:\n%s" % error)

    def _conversion_result_text(self, data, stats):
        lines = [
            "Conversion completed.",
            "",
            "Selected placements: %s" % len(data["placements"]),
            "Skipped BOM designators: %s" % len(data["skipped"]),
            "Added packages: %s" % stats["added_packages"],
            "Existing packages: %s" % stats["existing_packages"],
            "Package nozzle-tip links updated: %s" % stats.get("updated_package_nozzles", 0),
            "Added parts: %s" % stats["added_parts"],
            "Updated existing parts: %s" % stats["updated_parts"],
            "Existing parts: %s" % stats["existing_parts"],
            "",
            "Job mode: %s" % stats.get("job_mode", self.options.get("job_mode", "new")),
            "Import side: %s" % self.options.get("side_filter", "Both"),
            "Board locations added: %s" % stats.get("added_board_locations", 0),
            "",
            "Board: %s" % stats["board_file"],
            "Job: %s" % stats["job_file"],
            "Report: %s" % File(self.options["output_dir"], "conversion-report.txt").getAbsolutePath(),
        ]
        if data["skipped"]:
            lines.append("")
            lines.append("Skipped BOM designators:")
            for item in data["skipped"][:200]:
                lines.append("- %s" % item)
        if stats.get("missing_nozzle_tips"):
            lines.append("")
            lines.append("Missing nozzle tips:")
            for item in stats["missing_nozzle_tips"][:200]:
                lines.append("- %s" % item)
        return "\n".join(lines)

    def _selected_designators(self):
        selected = []
        for row in range(self.filter_model.getRowCount()):
            value = self.filter_model.getValueAt(row, USE_COLUMN)
            if value:
                selected.append(TEXT_TYPE(self.filter_model.getValueAt(row, DESIGNATOR_COLUMN)))
        return selected

    def _selected_nozzle_tip_ids_by_package(self):
        selected = {}
        for row in range(self.filter_model.getRowCount()):
            if not self.filter_model.getValueAt(row, USE_COLUMN):
                continue
            package_id = _package_id_key(self.filter_model.getValueAt(row, PACKAGE_COLUMN))
            nozzle_tip_id = TEXT_TYPE(self.filter_model.getValueAt(row, NOZZLE_TIP_COLUMN) or "").strip()
            if not package_id or not nozzle_tip_id:
                continue
            if package_id not in selected:
                selected[package_id] = []
            _append_unique(selected[package_id], nozzle_tip_id)
        return selected

    def _side_filter(self):
        if self.side_top_radio.isSelected():
            return "Top"
        if self.side_bottom_radio.isSelected():
            return "Bottom"
        return "Both"

    def _job_mode(self):
        if self.append_current_radio.isSelected():
            return "append_current"
        if self.append_existing_radio.isSelected():
            return "append_existing"
        return "new"

    def _append_job_path(self):
        if self.append_current_radio.isSelected():
            return self._current_job_file_path()
        if self.append_existing_radio.isSelected():
            return _field_text(self.existing_job_field)
        return None

    def _default_output_dir(self):
        if self.append_current_radio.isSelected():
            current = self._current_job_file_path()
            if current:
                return os.path.dirname(current)
        existing = _field_text(self.existing_job_field)
        if existing:
            return os.path.dirname(existing)
        bom_path = _field_text(self.bom_field)
        if bom_path:
            return os.path.dirname(bom_path)
        return None

    def _current_job_name(self):
        path = self._current_job_file_path()
        if path is None:
            return "(no saved job open)"
        return os.path.basename(path)

    def _current_job_file_path(self):
        try:
            job = gui.getJobTab().getJob()
            if job is not None and job.getFile() is not None:
                return _file_path(job.getFile())
        except Exception:
            pass
        return None

    def _error(self, message):
        JOptionPane.showMessageDialog(self.dialog, message, SCRIPT_TITLE, JOptionPane.ERROR_MESSAGE)

    def _warning(self, message):
        JOptionPane.showMessageDialog(self.dialog, message, SCRIPT_TITLE, JOptionPane.WARNING_MESSAGE)


def run_conversion():
    config_paths = find_config_files()
    package_templates, rules = load_conversion_config(config_paths.get("packages"), config_paths.get("jlcdfm"))
    nozzle_config = load_nozzle_config(config_paths.get("nozzles"))
    dialog = ConversionWizardDialog(config_paths, package_templates, rules, nozzle_config)
    dialog.show_dialog()


def apply_to_openpnp(data, package_templates, options, nozzle_config=None):
    stats = {
        "added_packages": 0,
        "existing_packages": 0,
        "added_parts": 0,
        "existing_parts": 0,
        "updated_parts": 0,
        "updated_package_nozzles": 0,
        "missing_nozzle_tips": [],
        "added_board_locations": 0,
    }
    if nozzle_config is None:
        nozzle_config = DEFAULT_NOZZLE_CONFIG
    templates_by_id = _package_templates_by_id(package_templates)
    selected_nozzle_tip_ids = options.get("selected_nozzle_tip_ids_by_package", {})

    for package_id in data["package_ids"]:
        nozzle_tip_ids = package_nozzle_tip_ids(package_id, nozzle_config, selected_nozzle_tip_ids)
        existing_package = config.getPackage(package_id)
        if existing_package is None:
            package_obj = create_openpnp_package(templates_by_id[package_id])
            nozzle_result = set_package_nozzle_tip_ids(package_obj, nozzle_tip_ids)
            config.addPackage(package_obj)
            stats["added_packages"] += 1
        else:
            package_obj = existing_package
            nozzle_result = set_package_nozzle_tip_ids(package_obj, nozzle_tip_ids)
            stats["existing_packages"] += 1
        if nozzle_result["changed"]:
            stats["updated_package_nozzles"] += 1
        for nozzle_tip_id in nozzle_result["missing_nozzle_tip_ids"]:
            _append_unique(stats["missing_nozzle_tips"], "%s:%s" % (package_id, nozzle_tip_id))

    for part_id in sorted(data["parts"].keys()):
        part_info = data["parts"][part_id]
        package_obj = config.getPackage(part_info["package_id"])
        existing_part = config.getPart(part_id)
        if existing_part is None:
            part_obj = Part(part_id)
            part_obj.setName(part_info["name"])
            part_obj.setPackage(package_obj)
            part_obj.setHeight(Length(float(part_info["height"]), LengthUnit.Millimeters))
            config.addPart(part_obj)
            stats["added_parts"] += 1
        else:
            changed = False
            if existing_part.getName() is None or TEXT_TYPE(existing_part.getName()).strip() == "":
                existing_part.setName(part_info["name"])
                changed = True
            if existing_part.getPackage() is None and package_obj is not None:
                existing_part.setPackage(package_obj)
                changed = True
            try:
                if existing_part.isPartHeightUnknown():
                    existing_part.setHeight(Length(float(part_info["height"]), LengthUnit.Millimeters))
                    changed = True
            except Exception:
                pass
            if changed:
                stats["updated_parts"] += 1
            else:
                stats["existing_parts"] += 1

    config.save()
    board_file = File(options["output_dir"], options["board_name"] + ".board.xml")
    board = create_openpnp_board(board_file, data, options)
    config.saveBoard(board)
    try:
        config.addBoard(board)
    except Exception:
        pass

    job_mode = options.get("job_mode", "new")
    if job_mode == "append_current":
        job = get_current_openpnp_job()
        if job is None or job.getFile() is None:
            raise ValueError("append_current requires a saved current OpenPnP job")
        job_file = job.getFile()
        stats["added_board_locations"] = add_board_locations(job, job_file, board_file, board, options.get("side_filter", "Both"))
    elif job_mode == "append_existing":
        job_file = File(options["append_job_path"])
        job = config.loadJob(job_file)
        stats["added_board_locations"] = add_board_locations(job, job_file, board_file, board, options.get("side_filter", "Both"))
    else:
        job_file = File(options["output_dir"], options["board_name"] + ".job.xml")
        job = create_openpnp_job(job_file, board_file, board, options.get("side_filter", "Both"))
        stats["added_board_locations"] = len(_board_location_sides(options.get("side_filter", "Both")))

    config.saveJob(job, job_file)
    loaded_job = config.loadJob(job_file)
    gui.getJobTab().setJob(loaded_job)
    try:
        gui.getFeedersTab().updateView()
    except Exception:
        pass
    stats["board_file"] = board_file.getAbsolutePath()
    stats["job_file"] = job_file.getAbsolutePath()
    stats["job_mode"] = job_mode
    return stats


def set_package_nozzle_tip_ids(package_obj, nozzle_tip_ids):
    result = {"changed": False, "missing_nozzle_tip_ids": []}
    current_ids = _package_current_nozzle_tip_ids(package_obj)
    for nozzle_tip_token in _unique_text_values(nozzle_tip_ids):
        nozzle_tip = _openpnp_nozzle_tip(nozzle_tip_token)
        if nozzle_tip is None:
            _append_unique(result["missing_nozzle_tip_ids"], nozzle_tip_token)
            continue
        nozzle_tip_id = _nozzle_tip_id(nozzle_tip) or nozzle_tip_token
        if nozzle_tip_id in current_ids:
            continue
        try:
            package_obj.addCompatibleNozzleTip(nozzle_tip)
            current_ids[nozzle_tip_id] = True
            result["changed"] = True
        except Exception:
            _append_unique(result["missing_nozzle_tip_ids"], nozzle_tip_token)
    return result


def _package_current_nozzle_tip_ids(package_obj):
    ids = {}
    try:
        for nozzle_tip in package_obj.getCompatibleNozzleTips():
            nozzle_tip_id = _nozzle_tip_id(nozzle_tip)
            if nozzle_tip_id:
                ids[nozzle_tip_id] = True
    except Exception:
        pass
    return ids


def _openpnp_nozzle_tip(nozzle_tip_token):
    nozzle_tip_token = _clean_cell(nozzle_tip_token)
    if not nozzle_tip_token:
        return None
    try:
        machine = config.getMachine()
    except Exception:
        return None

    for getter_name in ("getNozzleTip", "getNozzleTipByName"):
        try:
            getter = getattr(machine, getter_name)
            nozzle_tip = getter(nozzle_tip_token)
            if nozzle_tip is not None:
                return nozzle_tip
        except Exception:
            pass

    try:
        nozzle_tips = machine.getNozzleTips()
    except Exception:
        nozzle_tips = []
    try:
        iterator = iter(nozzle_tips)
    except Exception:
        iterator = []
    for nozzle_tip in iterator:
        if _nozzle_tip_id(nozzle_tip) == nozzle_tip_token:
            return nozzle_tip
        if _nozzle_tip_name(nozzle_tip) == nozzle_tip_token:
            return nozzle_tip
    return None


def _nozzle_tip_id(nozzle_tip):
    try:
        return _clean_cell(nozzle_tip.getId())
    except Exception:
        return _clean_cell(nozzle_tip)


def _nozzle_tip_name(nozzle_tip):
    try:
        return _clean_cell(nozzle_tip.getName())
    except Exception:
        return ""


def _unique_text_values(values):
    result = []
    for value in values or []:
        _append_unique(result, value)
    return result


def create_openpnp_package(template):
    package_obj = Package(template["package_id"])
    package_obj.setDescription(template["description"])
    footprint = package_obj.getFootprint()
    footprint.setUnits(LengthUnit.Millimeters)
    footprint.setBodyWidth(float(template["body_width"]))
    footprint.setBodyHeight(float(template["body_height"]))
    footprint.removeAllPads()
    for pad in template["pads"]:
        pad_obj = Footprint.Pad()
        pad_obj.setName(pad["name"])
        pad_obj.setX(float(pad["x"]))
        pad_obj.setY(float(pad["y"]))
        pad_obj.setWidth(float(pad["width"]))
        pad_obj.setHeight(float(pad["height"]))
        pad_obj.setRotation(float(pad["rotation"]))
        pad_obj.setRoundness(float(pad["roundness"]))
        if pad.get("mark", False):
            pad_obj.setMark(True)
        footprint.addPad(pad_obj)
    return package_obj


def create_openpnp_board(board_file, data, options):
    board = Board(board_file)
    board.setName(board_file.getName())
    board.setDimensions(Location(LengthUnit.Millimeters, float(options["board_width"]), float(options["board_height"]), 0.0, 0.0))
    for item in data["placements"]:
        placement = Placement(item["designator"])
        placement.setType(Placement.Type.Placement)
        placement.setEnabled(True)
        placement.setPart(config.getPart(item["part_id"]))
        placement.setLocation(Location(LengthUnit.Millimeters, float(item["x"]), float(item["y"]), 0.0, float(item["rotation"])))
        placement.setSide(Side.Bottom if item["side"] == "Bottom" else Side.Top)
        comments = placement_comments(item)
        if comments:
            placement.setComments(comments)
        board.addPlacement(placement)
    return board


def create_openpnp_job(job_file, board_file, board, side_filter):
    job = Job()
    add_board_locations(job, job_file, board_file, board, side_filter)
    job.setFile(job_file)
    return job


def add_board_locations(job, job_file, board_file, board, side_filter):
    count = 0
    for side_name in _board_location_sides(side_filter):
        board_location = create_board_location(job_file, board_file, board, side_name)
        job.addBoardOrPanelLocation(board_location)
        count += 1
    return count


def create_board_location(job_file, board_file, board, side_name):
    board_location = BoardLocation(board)
    board_location.setFileName(_board_location_file_name(job_file, board_file))
    board_location.setGlobalSide(Side.Bottom if side_name == "Bottom" else Side.Top)
    board_location.setLocation(Location(LengthUnit.Millimeters, 0.0, 0.0, 0.0, 0.0))
    board_location.setCheckFiducials(False)
    board_location.setLocallyEnabled(True)
    return board_location


def _board_location_sides(side_filter):
    normalized = TEXT_TYPE(side_filter or "Both").strip().lower()
    if normalized in ("top", "top only"):
        return ["Top"]
    if normalized in ("bottom", "bottom only"):
        return ["Bottom"]
    return ["Top", "Bottom"]


def _board_location_file_name(job_file, board_file):
    try:
        job_parent = job_file.getParentFile().getCanonicalFile()
        board_parent = board_file.getParentFile().getCanonicalFile()
        if job_parent.equals(board_parent):
            return board_file.getName()
    except Exception:
        pass
    return board_file.getAbsolutePath()


def get_current_openpnp_job():
    try:
        return gui.getJobTab().getJob()
    except Exception:
        return None


def placement_comments(item):
    values = [item["value"], item["package_id"]]
    if item["jlc_code"]:
        values.append(item["jlc_code"])
    return " / ".join([value for value in values if value])


def write_report(output_dir, data, stats, config_paths, options):
    report_file = File(output_dir, "conversion-report.txt")
    lines = [
        "JLC DFM XLSX to OpenPnP conversion report",
        "BOM: %s" % options["bom_path"],
        "PickPlace: %s" % options["pickplace_path"],
        "Package config: %s" % (config_paths.get("packages") or "built-in defaults"),
        "Nozzle config: %s" % (config_paths.get("nozzles") or "built-in defaults"),
        "JLC DFM config: %s" % (config_paths.get("jlcdfm") or "built-in defaults"),
        "Job mode: %s" % options.get("job_mode", "new"),
        "Import side: %s" % options.get("side_filter", "Both"),
        "Board: %s x %s mm" % (options["board_width"], options["board_height"]),
        "Board file: %s" % stats["board_file"],
        "Job file: %s" % stats["job_file"],
        "Selected placements: %s" % len(data["placements"]),
        "Skipped BOM designators: %s" % len(data["skipped"]),
        "Generated or reused parts: %s" % len(data["parts"]),
        "Generated or reused packages: %s" % len(data["package_ids"]),
        "Package nozzle-tip links updated: %s" % stats.get("updated_package_nozzles", 0),
        "",
        "Selected placements:",
    ]
    for item in data["placements"]:
        lines.append("- %s: %s, value=%s, jlc=%s, %s, nozzle=%s, %s, x=%s, y=%s, rotation=%s" % (
            item["designator"],
            item["part_id"],
            item["value"],
            item["jlc_code"] or "-",
            item["package_id"],
            _selected_nozzle_tip_text(item["package_id"], options),
            item["side"],
            item["x"],
            item["y"],
            item["rotation"],
        ))
    lines.append("")
    lines.append("Skipped BOM designators:")
    for item in data["skipped"]:
        lines.append("- %s" % item)
    if stats.get("missing_nozzle_tips"):
        lines.append("")
        lines.append("Missing nozzle tips:")
        for item in stats["missing_nozzle_tips"]:
            lines.append("- %s" % item)
    handle = codecs.open(report_file.getAbsolutePath(), "w", "utf-8")
    try:
        handle.write("\n".join(lines) + "\n")
    finally:
        handle.close()


def show_summary(data, stats, options, config_paths):
    lines = [
        (
        "Conversion completed.\n\n"
        "Selected placements: %s\n"
        "Skipped BOM designators: %s\n"
        "Added packages: %s\n"
        "Existing packages: %s\n"
        "Package nozzle-tip links updated: %s\n"
        "Added parts: %s\n"
        "Updated existing parts: %s\n"
        "Existing parts: %s\n\n"
        "Job mode: %s\n"
        "Import side: %s\n"
        "Board locations added: %s\n\n"
        "Board: %s\n"
        "Job: %s\n"
        "Package config: %s\n"
        "Nozzle config: %s\n"
        "JLC DFM config: %s"
        ) % (
        len(data["placements"]),
        len(data["skipped"]),
        stats["added_packages"],
        stats["existing_packages"],
        stats.get("updated_package_nozzles", 0),
        stats["added_parts"],
        stats["updated_parts"],
        stats["existing_parts"],
        stats.get("job_mode", options.get("job_mode", "new")),
        options.get("side_filter", "Both"),
        stats.get("added_board_locations", 0),
        stats["board_file"],
        stats["job_file"],
        config_paths.get("packages") or "built-in defaults",
        config_paths.get("nozzles") or "built-in defaults",
        config_paths.get("jlcdfm") or "built-in defaults",
        )
    ]
    if data["skipped"]:
        lines.append("\nSkipped BOM designators:")
        for item in data["skipped"]:
            lines.append("- %s" % item)
    if stats.get("missing_nozzle_tips"):
        lines.append("\nMissing nozzle tips:")
        for item in stats["missing_nozzle_tips"]:
            lines.append("- %s" % item)
    area = JTextArea("\n".join(lines))
    area.setEditable(False)
    area.setRows(24)
    area.setColumns(100)
    JOptionPane.showMessageDialog(gui, JScrollPane(area), SCRIPT_TITLE, JOptionPane.INFORMATION_MESSAGE)


def _selected_nozzle_tip_text(package_id, options):
    selected = options.get("selected_nozzle_tip_ids_by_package", {})
    values = selected.get(_package_id_key(package_id), [])
    if values:
        return ",".join(values)
    return "-"


def find_config_files():
    return {
        "packages": find_config_file(PACKAGES_CONFIG_FILE_NAME),
        "nozzles": find_config_file(NOZZLES_CONFIG_FILE_NAME),
        "jlcdfm": find_config_file(JLCDFM_CONFIG_FILE_NAME),
    }


def find_config_file(name):
    candidates = []
    try:
        candidates.append(_file_path(scripting.getScriptsDirectory()))
    except Exception:
        pass
    try:
        candidates.append(os.getcwd())
    except Exception:
        pass
    seen = {}
    for root in candidates:
        if root in seen or not root:
            continue
        seen[root] = True
        found = _find_file_by_name(root, name, 4)
        if found is not None:
            return found
    return None


def _find_file_by_name(root, name, max_depth):
    root = TEXT_TYPE(root)
    if not os.path.isdir(root):
        return None
    root_depth = root.rstrip(os.sep).count(os.sep)
    for current, dirs, files in os.walk(root):
        depth = current.rstrip(os.sep).count(os.sep) - root_depth
        if depth > max_depth:
            dirs[:] = []
            continue
        if name in files:
            return os.path.join(current, name)
    return None


def _base_name_without_ext(name):
    return os.path.splitext(TEXT_TYPE(name))[0]


def _field_text(field):
    return TEXT_TYPE(field.getText()).strip()


def _has_suffix(path, suffix):
    return TEXT_TYPE(path or "").strip().lower().endswith(suffix.lower())


def _is_file_with_suffix(path, suffix):
    path = TEXT_TYPE(path or "").strip()
    return path != "" and os.path.isfile(path) and _has_suffix(path, suffix)


def _number_text(value):
    text = ("%.6f" % float(value)).rstrip("0").rstrip(".")
    if "." not in text:
        text += ".0"
    return text


def _safe_file_base(value):
    text = re.sub(r"[^A-Za-z0-9_.-]+", "_", TEXT_TYPE(value).strip())
    text = re.sub(r"_+", "_", text).strip("._")
    return text or "jlcdfm-board"


def _file_path(file_obj):
    return TEXT_TYPE(file_obj.getAbsolutePath())


def _chooser_directory_for_path(path):
    path = TEXT_TYPE(path or "").strip()
    if not path:
        return ""
    if os.path.isdir(path):
        return path
    parent = os.path.dirname(path)
    if parent and os.path.isdir(parent):
        return parent
    return ""


def load_last_chooser_dir_path():
    state_file = _last_chooser_dir_file_path()
    if not state_file or not os.path.isfile(state_file):
        return ""
    try:
        handle = codecs.open(state_file, "r", "utf-8")
        try:
            return _chooser_directory_for_path(handle.readline().strip())
        finally:
            handle.close()
    except Exception:
        return ""


def save_last_chooser_dir_path(directory):
    directory = _chooser_directory_for_path(directory)
    if not directory:
        return
    state_file = _last_chooser_dir_file_path()
    if not state_file:
        return
    try:
        parent = os.path.dirname(state_file)
        if parent and not os.path.isdir(parent):
            os.makedirs(parent)
        handle = codecs.open(state_file, "w", "utf-8")
        try:
            handle.write(directory + "\n")
        finally:
            handle.close()
    except Exception:
        pass


def _last_chooser_dir_file_path():
    root = ""
    try:
        root = _file_path(scripting.getScriptsDirectory())
    except Exception:
        pass
    if not root:
        try:
            root = os.getcwd()
        except Exception:
            root = ""
    if not root:
        return ""
    return os.path.join(root, LAST_CHOOSER_DIR_FILE_NAME)


def _set_file_filter(chooser, description, extensions):
    try:
        chooser.setFileFilter(_file_name_extension_filter(description, extensions))
    except Exception:
        pass


def _file_name_extension_filter(description, extensions):
    return FileNameExtensionFilter(description, java_array(list(extensions), String))


if OPENPNP_RUNTIME:
    try:
        run_conversion()
    except Exception as e:
        JOptionPane.showMessageDialog(gui, "Conversion failed:\n%s" % e, SCRIPT_TITLE, JOptionPane.ERROR_MESSAGE)
        raise
