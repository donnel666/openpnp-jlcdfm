import importlib.util
import tempfile
import unittest
import zipfile
from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parents[1]
SCRIPT_PATH = PROJECT_ROOT / "openpnp-scripts" / "ConvertJlcDfmXlsxToOpenPnp.py"
PACKAGES_CONFIG_PATH = PROJECT_ROOT / "openpnp-scripts" / "OpenPnpPackages.ini"
NOZZLES_CONFIG_PATH = PROJECT_ROOT / "openpnp-scripts" / "OpenPnpNozzles.ini"
JLCDFM_CONFIG_PATH = PROJECT_ROOT / "openpnp-scripts" / "jlcdfm.ini"
README_PATH = PROJECT_ROOT / "README.md"
LICENSE_PATH = PROJECT_ROOT / "LICENSE.txt"

EXPECTED_OPENPNP_BUILTIN_PACKAGE_IDS = [
    "FIDUCIAL-1X2",
    "R0805",
    "R0603",
    "R0402",
    "R0201",
    "TQFP32",
]

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PACKAGE_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def load_converter_module():
    spec = importlib.util.spec_from_file_location("openpnp_jlcdfm_converter", SCRIPT_PATH)
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


def write_mixed_xlsx(path: Path) -> None:
    sheet_xml = (
        f'<worksheet xmlns="{NS_MAIN}"><sheetData>'
        '<row r="1">'
        '<c r="A1" t="s"><v>0</v></c>'
        '<c r="B1" t="inlineStr"><is><t>Value</t></is></c>'
        '<c r="C1" t="s"><v>1</v></c>'
        "</row>"
        '<row r="2">'
        '<c r="A2" t="s"><v>2</v></c>'
        '<c r="C2"><v>123.45</v></c>'
        "</row>"
        '<row r="3">'
        '<c r="B3" t="inlineStr"><is><t>10K</t></is></c>'
        "</row>"
        "</sheetData></worksheet>"
    )
    workbook_xml = (
        f'<workbook xmlns="{NS_MAIN}" xmlns:r="{NS_REL}">'
        '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>'
        "</workbook>"
    )
    workbook_rels = (
        f'<Relationships xmlns="{NS_PACKAGE_REL}">'
        f'<Relationship Id="rId1" Type="{NS_REL}/worksheet" Target="worksheets/sheet1.xml"/>'
        "</Relationships>"
    )
    shared_xml = (
        f'<sst xmlns="{NS_MAIN}" count="3" uniqueCount="3">'
        "<si><t>Designator</t></si>"
        "<si><t>Number</t></si>"
        "<si><t>R1</t></si>"
        "</sst>"
    )
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
        zf.writestr("xl/sharedStrings.xml", shared_xml)


class OpenPnpJlcDfmPluginTest(unittest.TestCase):
    def test_repository_contains_only_plugin_files_and_docs(self) -> None:
        self.assertTrue(SCRIPT_PATH.is_file())
        self.assertTrue(PACKAGES_CONFIG_PATH.is_file())
        self.assertTrue(NOZZLES_CONFIG_PATH.is_file())
        self.assertTrue(JLCDFM_CONFIG_PATH.is_file())
        self.assertTrue(README_PATH.is_file())
        self.assertFalse((PROJECT_ROOT / "readme.md").exists())
        self.assertTrue(LICENSE_PATH.is_file())
        self.assertFalse((PROJECT_ROOT / "src").exists())
        self.assertFalse((PROJECT_ROOT / "pyproject.toml").exists())
        self.assertFalse((PROJECT_ROOT / "uv.lock").exists())

        readme = README_PATH.read_text(encoding="utf-8")
        license_text = LICENSE_PATH.read_text(encoding="utf-8")
        self.assertIn("OpenPnP 嘉立创 DFM 转换插件", readme)
        self.assertIn("GNU General Public License v3.0", readme)
        self.assertIn("GNU GENERAL PUBLIC LICENSE", license_text)
        self.assertIn("Version 3, 29 June 2007", license_text)

    def test_converter_script_uses_openpnp_runtime_not_cli(self) -> None:
        script = SCRIPT_PATH.read_text(encoding="utf-8")

        required_fragments = [
            "OPENPNP_RUNTIME",
            "JFileChooser",
            "JOptionPane",
            "JDialog",
            "CardLayout",
            "ConversionWizardDialog",
            "JTable",
            "DefaultTableModel",
            "PlacementFilterTableModel",
            "zipfile.ZipFile",
            "read_xlsx_records",
            "convert_records",
            "OpenPnpPackages.ini",
            "OpenPnpNozzles.ini",
            "jlcdfm.ini",
            "config.addPackage",
            "config.addPart",
            "config.saveBoard",
            "config.saveJob",
            "config.loadJob",
            "gui.getJobTab().setJob",
            "Footprint.Pad",
            "LengthUnit.Millimeters",
            "from jarray import array as java_array",
            "from java.lang import Boolean",
            "from java.lang import String",
            "FileNameExtensionFilter(description, java_array(list(extensions), String))",
            '_set_file_filter(chooser, "Excel Workbook (*.xlsx)", ["xlsx"])',
            '_set_file_filter(chooser, "OpenPnP Job (*.job.xml)", ["xml"])',
            "JFileChooser.DIRECTORIES_ONLY",
            "Create new job",
            "Append to current job",
            "Select existing job file",
            "Top only",
            "Bottom only",
            "Top and Bottom",
            "Back",
            "Next",
            "Start",
        ]
        for fragment in required_fragments:
            with self.subTest(fragment=fragment):
                self.assertIn(fragment, script)

        forbidden_fragments = [
            "argparse",
            "dataclasses",
            "pathlib",
            "typing",
            "__future__",
            "tomllib",
            "org.apache.poi",
            "DocumentBuilderFactory",
            "TransformerFactory",
            "DOMSource",
            "StreamResult",
            "org.w3c.dom",
            "JlcDfmOpenPnpConfig.ini",
        ]
        for fragment in forbidden_fragments:
            with self.subTest(fragment=fragment):
                self.assertNotIn(fragment, script)

    def test_converter_source_is_safe_for_openpnp_jython_loader(self) -> None:
        script = SCRIPT_PATH.read_text(encoding="utf-8")
        first_two_lines = "\n".join(script.splitlines()[:2]).lower()

        self.assertNotIn("coding:", first_two_lines)
        self.assertNotIn("coding=", first_two_lines)
        non_ascii = [(index + 1, character) for index, character in enumerate(script) if ord(character) >= 128]
        self.assertEqual(
            non_ascii,
            [],
            "OpenPnP passes script source to Jython as Unicode; keep this script ASCII-only and use \\u escapes.",
        )

    def test_converter_reads_xlsx_without_csv_conversion(self) -> None:
        module = load_converter_module()
        with tempfile.TemporaryDirectory() as tmp:
            workbook = Path(tmp) / "mixed.xlsx"
            write_mixed_xlsx(workbook)

            records = module.read_xlsx_records(str(workbook))

        self.assertEqual(
            records,
            [
                {"Designator": "R1", "Value": "", "Number": "123.45"},
                {"Designator": "", "Value": "10K", "Number": ""},
            ],
        )

    def test_converter_keeps_value_specific_rc_parts(self) -> None:
        module = load_converter_module()
        bom_records = [
            {"Comment（型号）": "10K", "Designator（位号）": "R1,R2", "Footprint（封装）": "0603", "嘉立创元件编号": "C25804"},
            {"Comment（型号）": "100nF", "Designator（位号）": "C1", "Footprint（封装）": "0603", "嘉立创元件编号": "C14663"},
            {"Comment（型号）": "LED_0603-R", "Designator（位号）": "LED1", "Footprint（封装）": "0603", "嘉立创元件编号": "C157741"},
            {"Comment（型号）": "MAX4172", "Designator（位号）": "U1", "Footprint（封装）": "SOIC-8", "嘉立创元件编号": "C113251"},
        ]
        pickplace_records = [
            {"Designator": "R1", "Mid X": "1.0mm", "Mid Y": "2.0mm", "Layer": "T", "Rotation": "90"},
            {"Designator": "R2", "Mid X": "3.0mm", "Mid Y": "4.0mm", "Layer": "B", "Rotation": "270"},
            {"Designator": "C1", "Mid X": "5.0mm", "Mid Y": "6.0mm", "Layer": "T", "Rotation": "180"},
            {"Designator": "LED1", "Mid X": "7.0mm", "Mid Y": "8.0mm", "Layer": "T", "Rotation": "0"},
            {"Designator": "U1", "Mid X": "9.0mm", "Mid Y": "10.0mm", "Layer": "T", "Rotation": "0"},
        ]

        data = module.convert_records(bom_records, pickplace_records, module.DEFAULT_PACKAGE_TEMPLATES, module.DEFAULT_RULES)

        self.assertEqual([placement["designator"] for placement in data["placements"]], ["R1", "R2", "C1"])
        self.assertEqual(data["placements"][0]["part_id"], "R0603-10K")
        self.assertEqual(data["placements"][1]["part_id"], "R0603-10K")
        self.assertEqual(data["placements"][1]["side"], "Bottom")
        self.assertEqual(data["placements"][2]["part_id"], "C0603-100NF")
        self.assertEqual(sorted(data["parts"].keys()), ["C0603-100NF", "R0603-10K"])
        self.assertEqual(data["parts"]["R0603-10K"]["name"], "10K")
        self.assertEqual(data["parts"]["R0603-10K"]["package_id"], "R0603")
        self.assertEqual(data["parts"]["C0603-100NF"]["package_id"], "C0603")
        self.assertEqual(data["package_ids"], ["C0603", "R0603"])
        self.assertEqual(len(data["skipped"]), 2)

    def test_converter_filters_side_and_selected_designators(self) -> None:
        module = load_converter_module()
        bom_records = [
            {"Comment（型号）": "10K", "Designator（位号）": "R1,R2", "Footprint（封装）": "0603", "嘉立创元件编号": "C25804"},
            {"Comment（型号）": "100nF", "Designator（位号）": "C1", "Footprint（封装）": "0603", "嘉立创元件编号": "C14663"},
        ]
        pickplace_records = [
            {"Designator": "R1", "Mid X": "1.0mm", "Mid Y": "2.0mm", "Layer": "T", "Rotation": "90"},
            {"Designator": "R2", "Mid X": "3.0mm", "Mid Y": "4.0mm", "Layer": "B", "Rotation": "270"},
            {"Designator": "C1", "Mid X": "5.0mm", "Mid Y": "6.0mm", "Layer": "T", "Rotation": "180"},
        ]

        top_only = module.convert_records(
            bom_records,
            pickplace_records,
            module.DEFAULT_PACKAGE_TEMPLATES,
            module.DEFAULT_RULES,
            side_filter="Top",
        )
        selected = module.convert_records(
            bom_records,
            pickplace_records,
            module.DEFAULT_PACKAGE_TEMPLATES,
            module.DEFAULT_RULES,
            side_filter="Both",
            selected_designators=["R2"],
        )

        self.assertEqual([placement["designator"] for placement in top_only["placements"]], ["R1", "C1"])
        self.assertIn("R2: filtered by side Bottom", top_only["skipped"])
        self.assertEqual([placement["designator"] for placement in selected["placements"]], ["R2"])
        self.assertIn("R1: not selected in filter list", selected["skipped"])
        self.assertIn("C1: not selected in filter list", selected["skipped"])

    def test_filter_ui_uses_checkbox_dropdown_and_progress(self) -> None:
        script = SCRIPT_PATH.read_text(encoding="utf-8")
        start_block = script.split("    def _start(self):", 1)[1].split("    def _selected_designators", 1)[0]

        self.assertIn("class PlacementFilterTableModel(DefaultTableModel):", script)
        self.assertIn("def getColumnClass(self, column):", script)
        self.assertIn("return Boolean", script)
        self.assertIn("return column == USE_COLUMN or column == NOZZLE_TIP_COLUMN", script)
        self.assertIn("NOZZLE_TIP_COLUMN = 10", script)
        self.assertIn("from javax.swing import JComboBox", script)
        self.assertIn("from javax.swing import DefaultCellEditor", script)
        self.assertIn('"Nozzle Tip"', script)
        self.assertIn("nozzle_column.setCellEditor(DefaultCellEditor(combo))", script)
        self.assertIn("self._selected_nozzle_tip_ids_by_package()", script)
        self.assertIn('"selected_nozzle_tip_ids_by_package"', script)
        self.assertIn("SwingWorker", script)
        self.assertIn("ConversionWorker", script)
        self.assertIn("self.status_area = JTextArea()", script)
        self.assertIn("self._append_work_status(", script)
        self.assertIn("self._set_working(True)", script)
        self.assertIn("ConversionWorker(self).execute()", start_block)
        self.assertNotIn("self.dialog.dispose()", start_block)

    def test_file_choosers_and_default_board_name(self) -> None:
        module = load_converter_module()
        script = SCRIPT_PATH.read_text(encoding="utf-8")
        with tempfile.TemporaryDirectory() as tmp:
            directory = Path(tmp)
            workbook = directory / "bom.xlsx"
            workbook.write_text("placeholder", encoding="utf-8")

            self.assertEqual(module._chooser_directory_for_path(str(directory)), str(directory))
            self.assertEqual(module._chooser_directory_for_path(str(workbook)), str(directory))
            self.assertEqual(module._chooser_directory_for_path(str(directory / "missing.xlsx")), str(directory))
            self.assertEqual(module._chooser_directory_for_path(""), "")

        self.assertIn('DEFAULT_BOARD_NAME = "DEMO"', script)
        self.assertIn("self.board_name_field.setText(DEFAULT_BOARD_NAME)", script)
        self.assertIn('LAST_CHOOSER_DIR_FILE_NAME = "JlcDfmOpenPnpLastDirectory.txt"', script)
        self.assertIn("chooser.setCurrentDirectory(File(path))", script)
        self.assertIn("save_last_chooser_dir_path(directory)", script)
        self.assertNotIn('FileNameExtensionFilter("Excel Workbook (*.xlsx)", "xlsx")', script)
        self.assertNotIn('FileNameExtensionFilter("OpenPnP Job (*.job.xml)", "xml")', script)
        self.assertIn("def _set_file_filter(chooser, description, extensions):", script)
        self.assertIn("def _file_name_extension_filter(description, extensions):", script)

    def test_ini_configs_are_documented_and_split_by_semantics(self) -> None:
        packages_text = PACKAGES_CONFIG_PATH.read_text(encoding="utf-8")
        nozzles_text = NOZZLES_CONFIG_PATH.read_text(encoding="utf-8")
        jlcdfm_text = JLCDFM_CONFIG_PATH.read_text(encoding="utf-8")

        self.assertIn("# OpenPnP 全局封装库", packages_text)
        for package_id in EXPECTED_OPENPNP_BUILTIN_PACKAGE_IDS:
            with self.subTest(package_id=package_id):
                self.assertIn(f"[package:{package_id}]", packages_text)
        self.assertIn("[package:R0603]", packages_text)
        self.assertIn("[package:C0603]", packages_text)
        self.assertIn("[package:TQFP32]", packages_text)
        self.assertIn("[package:FIDUCIAL-1X2]", packages_text)
        self.assertIn("[package:R0201]", packages_text)
        self.assertNotIn("[package:CHIP-0603]", packages_text)
        self.assertIn("R0603 和 C0603 是两个独立 OpenPnP Package", packages_text)
        self.assertIn("# 所有尺寸单位都是毫米", packages_text)
        self.assertIn("# body_width / body_height", packages_text)
        self.assertIn("# default_height", packages_text)
        self.assertIn("# pads", packages_text)
        self.assertIn("[package:SOIC-8]", packages_text)
        self.assertNotIn("\nenabled =", packages_text)
        self.assertNotIn("\ndesignator_prefixes =", packages_text)
        self.assertNotIn("[enable:", packages_text)

        self.assertIn("# OpenPnP 全局吸嘴兼容配置", nozzles_text)
        self.assertIn("可以是 OpenPnP 机器配置里的 NozzleTip ID", nozzles_text)
        self.assertIn("找不到再按名称查找", nozzles_text)
        self.assertIn("[defaults]", nozzles_text)
        self.assertIn("default_nozzle_tip_id = 503", nozzles_text)
        self.assertIn("[nozzle:503]", nozzles_text)
        self.assertIn("[nozzle:504]", nozzles_text)
        self.assertIn("[nozzle:505]", nozzles_text)
        self.assertIn("package_ids = R0201,C0201,R0402,C0402,R0603,C0603", nozzles_text)
        self.assertIn("package_ids = R0805,C0805,R1206,C1206", nozzles_text)
        self.assertNotIn("[enable:", nozzles_text)
        self.assertNotIn("pads =", nozzles_text)

        self.assertIn("# 嘉立创 DFM 默认启用策略", jlcdfm_text)
        self.assertNotIn("[enable:0603]", jlcdfm_text)
        self.assertIn("enabled = true", jlcdfm_text)
        self.assertIn("designator_prefixes = R", jlcdfm_text)
        self.assertIn("designator_prefixes = C", jlcdfm_text)
        self.assertIn("[enable:R0603]", jlcdfm_text)
        self.assertIn("[enable:C0603]", jlcdfm_text)
        self.assertIn("footprint = 0603", jlcdfm_text)
        self.assertIn("package_id = R0603", jlcdfm_text)
        self.assertIn("package_id = C0603", jlcdfm_text)
        self.assertNotIn("package_id = CHIP-0603", jlcdfm_text)
        self.assertIn("R/C 不共用 Package", jlcdfm_text)
        self.assertIn("[enable:SOIC-8]", jlcdfm_text)
        self.assertIn("enabled = false", jlcdfm_text)
        self.assertNotIn("body_width", jlcdfm_text)
        self.assertNotIn("pads =", jlcdfm_text)

    def test_ini_config_can_be_loaded(self) -> None:
        module = load_converter_module()

        packages, rules = module.load_conversion_config(str(PACKAGES_CONFIG_PATH), str(JLCDFM_CONFIG_PATH))
        nozzles = module.load_nozzle_config(str(NOZZLES_CONFIG_PATH))

        self.assertEqual(packages["R0603"]["package_id"], "R0603")
        self.assertEqual(packages["C0603"]["package_id"], "C0603")
        self.assertNotEqual(packages["R0603"]["default_height"], packages["C0603"]["default_height"])
        self.assertEqual(packages["SOIC-8"]["pads"][0]["name"], "1")
        self.assertTrue(packages["SOIC-8"]["pads"][0]["mark"])
        self.assertEqual(rules["R0603"]["designator_prefixes"], ["R"])
        self.assertEqual(rules["C0603"]["designator_prefixes"], ["C"])
        self.assertEqual(module._matching_rule(rules, "0603", "R1")["package_id"], "R0603")
        self.assertEqual(module._matching_rule(rules, "0603", "C1")["package_id"], "C0603")
        self.assertIsNone(module._matching_rule(rules, "0603", "LED1"))
        self.assertFalse(rules["SOIC-8"]["enabled"])
        self.assertEqual(module.nozzle_tip_ids_for_package("R0603", nozzles), ["503"])
        self.assertEqual(module.nozzle_tip_ids_for_package("C0603", nozzles), ["503"])
        self.assertEqual(module.nozzle_tip_ids_for_package("C1206", nozzles), ["504"])
        self.assertEqual(module.nozzle_tip_ids_for_package("UNKNOWN-PACKAGE", nozzles), ["503"])

    def test_custom_ini_configs_can_be_loaded(self) -> None:
        module = load_converter_module()
        with tempfile.TemporaryDirectory() as tmp:
            packages_config = Path(tmp) / "OpenPnpPackages.ini"
            nozzles_config = Path(tmp) / "OpenPnpNozzles.ini"
            jlcdfm_config = Path(tmp) / "jlcdfm.ini"
            packages_config.write_text(
                """
[package:TEST-0603]
footprint = 0603
kind = two_terminal_chip
description = test package
body_width = 1.6
body_height = 0.8
default_height = 0.75
pads = 1,-0.675,0.0,0.25,0.8,0.0,0.0 ; 2,0.675,0.0,0.25,0.8,0.0,0.0

[package:SOT-23]
footprint = SOT-23
kind = transistor_mosfet
description = disabled package
body_width = 2.9
body_height = 1.6
default_height = 1.1
pads = 1,-0.95,-0.55,0.6,0.8,0.0,0.0,true ; 2,0.95,-0.55,0.6,0.8,0.0,0.0 ; 3,0.0,0.55,0.6,0.8,0.0,0.0
""",
                encoding="utf-8",
            )
            nozzles_config.write_text(
                """
[defaults]
default_nozzle_tip_id = 503

[nozzle:503]
package_ids = TEST-0603

[nozzle:505]
package_ids = SOT-23, TEST-0603
""",
                encoding="utf-8",
            )
            jlcdfm_config.write_text(
                """
[enable:TEST-0603]
footprint = 0603
enabled = true
designator_prefixes = R,C
package_id = TEST-0603

[enable:SOT-23]
footprint = SOT-23
enabled = false
designator_prefixes = Q
package_id = SOT-23
""",
                encoding="utf-8",
            )

            packages, rules = module.load_conversion_config(str(packages_config), str(jlcdfm_config))
            nozzles = module.load_nozzle_config(str(nozzles_config))

        self.assertEqual(packages["TEST-0603"]["package_id"], "TEST-0603")
        self.assertEqual(rules["TEST-0603"]["package_id"], "TEST-0603")
        self.assertEqual(rules["TEST-0603"]["designator_prefixes"], ["R", "C"])
        self.assertTrue(rules["TEST-0603"]["enabled"])
        self.assertEqual(rules["SOT-23"]["package_id"], "SOT-23")
        self.assertEqual(rules["SOT-23"]["designator_prefixes"], ["Q"])
        self.assertFalse(rules["SOT-23"]["enabled"])
        self.assertEqual(nozzles["default_nozzle_tip_id"], "503")
        self.assertEqual(module.nozzle_tip_ids_for_package("TEST-0603", nozzles), ["503", "505"])
        self.assertEqual(module.nozzle_tip_ids_for_package("SOT-23", nozzles), ["505"])
        self.assertEqual(module.nozzle_tip_ids_for_package("UNMAPPED", nozzles), ["503"])

    def test_nozzle_tip_sync_choices_and_compatibility_updates(self) -> None:
        module = load_converter_module()

        class FakeModel:
            def __init__(self) -> None:
                self.rows = [
                    [True, "R1", "", "", "", "", "", "", "", "R0603", "503"],
                    [True, "R2", "", "", "", "", "", "", "", "R0603", "504"],
                    [True, "C1", "", "", "", "", "", "", "", "C0603", "503"],
                    [True, "C2", "", "", "", "", "", "", "", "C0805", "503"],
                ]

            def getRowCount(self) -> int:
                return len(self.rows)

            def getValueAt(self, row: int, column: int):
                return self.rows[row][column]

            def setValueAt(self, value, row: int, column: int) -> None:
                self.rows[row][column] = value

        model = FakeModel()
        module.sync_nozzle_tip_for_package(model, 1)
        self.assertEqual([row[module.NOZZLE_TIP_COLUMN] for row in model.rows], ["504", "504", "503", "503"])

        with tempfile.TemporaryDirectory() as tmp:
            nozzles_config = Path(tmp) / "OpenPnpNozzles.ini"
            nozzles_config.write_text(
                """
[defaults]
default_nozzle_tip_id = 503

[nozzle:505]
package_ids = SOIC-8

[nozzle:504]
package_ids = R0805,R1206
""",
                encoding="utf-8",
            )
            nozzles = module.load_nozzle_config(str(nozzles_config))

        self.assertEqual(module.nozzle_tip_choices(nozzles), ["503", "505", "504"])
        self.assertEqual(module.package_nozzle_tip_ids("R0805", nozzles, {"R0805": ["503"]}), ["503"])
        self.assertEqual(module.package_nozzle_tip_ids("SOIC-8", nozzles, {"SOIC-8": ["504", "505"]}), ["504", "505"])
        self.assertEqual(module.package_nozzle_tip_ids("UNKNOWN", nozzles, {"R0805": ["503"]}), ["503"])

    def test_adds_missing_nozzle_tips_without_duplicates(self) -> None:
        module = load_converter_module()

        class FakeNozzleTip:
            def __init__(self, nozzle_id: str) -> None:
                self.nozzle_id = nozzle_id

            def getId(self) -> str:
                return self.nozzle_id

        class FakeMachine:
            def __init__(self) -> None:
                self.nozzle_tips = {
                    "503": FakeNozzleTip("503"),
                    "504": FakeNozzleTip("504"),
                }

            def getNozzleTip(self, nozzle_id: str):
                return self.nozzle_tips.get(nozzle_id)

        class FakeConfig:
            def __init__(self) -> None:
                self.machine = FakeMachine()

            def getMachine(self) -> FakeMachine:
                return self.machine

        class FakePackage:
            def __init__(self) -> None:
                self.nozzle_tips = [FakeNozzleTip("503")]

            def getCompatibleNozzleTips(self):
                return list(self.nozzle_tips)

            def addCompatibleNozzleTip(self, nozzle_tip: FakeNozzleTip) -> None:
                self.nozzle_tips.append(nozzle_tip)

        module.config = FakeConfig()
        package = FakePackage()
        result = module.set_package_nozzle_tip_ids(package, ["503", "504", "504", "505"])

        self.assertTrue(result["changed"])
        self.assertEqual(result["missing_nozzle_tip_ids"], ["505"])
        self.assertEqual([nozzle_tip.getId() for nozzle_tip in package.nozzle_tips], ["503", "504"])

    def test_resolves_nozzle_tip_tokens_by_openpnp_name_when_id_differs(self) -> None:
        module = load_converter_module()

        class FakeNozzleTip:
            def __init__(self, nozzle_id: str, name: str) -> None:
                self.nozzle_id = nozzle_id
                self.name = name

            def getId(self) -> str:
                return self.nozzle_id

            def getName(self) -> str:
                return self.name

        class FakeMachine:
            def __init__(self) -> None:
                self.by_id = {
                    "NT503": FakeNozzleTip("NT503", "503"),
                    "NT504": FakeNozzleTip("NT504", "504"),
                }

            def getNozzleTip(self, nozzle_id: str):
                return self.by_id.get(nozzle_id)

            def getNozzleTipByName(self, name: str):
                for nozzle_tip in self.by_id.values():
                    if nozzle_tip.getName() == name:
                        return nozzle_tip
                return None

        class FakeConfig:
            def __init__(self) -> None:
                self.machine = FakeMachine()

            def getMachine(self) -> FakeMachine:
                return self.machine

        class FakePackage:
            def __init__(self) -> None:
                self.nozzle_tips = [FakeNozzleTip("NT503", "503")]

            def getCompatibleNozzleTips(self):
                return list(self.nozzle_tips)

            def addCompatibleNozzleTip(self, nozzle_tip: FakeNozzleTip) -> None:
                self.nozzle_tips.append(nozzle_tip)

        module.config = FakeConfig()
        package = FakePackage()
        result = module.set_package_nozzle_tip_ids(package, ["503", "504", "505"])

        self.assertTrue(result["changed"])
        self.assertEqual(result["missing_nozzle_tip_ids"], ["505"])
        self.assertEqual([nozzle_tip.getId() for nozzle_tip in package.nozzle_tips], ["NT503", "NT504"])

    def test_preview_lists_supported_but_default_disabled_parts(self) -> None:
        module = load_converter_module()
        packages, rules = module.load_conversion_config(str(PACKAGES_CONFIG_PATH), str(JLCDFM_CONFIG_PATH))
        bom_records = [
            {"Comment（型号）": "10K", "Designator（位号）": "R1", "Footprint（封装）": "0603", "嘉立创元件编号": "C25804"},
            {"Comment（型号）": "MAX4172", "Designator（位号）": "U1", "Footprint（封装）": "SOIC-8", "嘉立创元件编号": "C113251"},
        ]
        pickplace_records = [
            {"Designator": "R1", "Mid X": "1.0mm", "Mid Y": "2.0mm", "Layer": "T", "Rotation": "90"},
            {"Designator": "U1", "Mid X": "9.0mm", "Mid Y": "10.0mm", "Layer": "T", "Rotation": "0"},
        ]

        preview = module.convert_records(bom_records, pickplace_records, packages, rules, include_disabled=True)
        selected = module.convert_records(
            bom_records,
            pickplace_records,
            packages,
            rules,
            include_disabled=True,
            selected_designators=["U1"],
        )

        self.assertEqual([placement["designator"] for placement in preview["placements"]], ["R1", "U1"])
        self.assertEqual([placement["default_selected"] for placement in preview["placements"]], [True, False])
        self.assertEqual([placement["designator"] for placement in selected["placements"]], ["U1"])
        self.assertEqual(selected["placements"][0]["package_id"], "SOIC-8")


if __name__ == "__main__":
    unittest.main()
