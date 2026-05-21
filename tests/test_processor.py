import tempfile
import unittest
from pathlib import Path
import zipfile
from xml.etree import ElementTree

from openpyxl import Workbook, load_workbook

from bom_allocation_web.processor import process_allocation_file


def save_source(path: Path):
    wb = Workbook()
    ws = wb.active
    ws.append(["机种", "分组", "APN", "比例"])
    ws.append(["J180", "197S0588,197S0590,197S0591", "197S0588", 0.58])
    ws.append(["J180", "197S0588,197S0590,197S0591", "197S0590", 0.40])
    ws.append(["J180", "197S0588,197S0590,197S0591", "197S0591", 0.02])
    ws.append(["J180", "128S00016,128S00119", "128S00016", 0.20])
    ws.append(["J180", "128S00016,128S00119", "128S00119", 0.80])
    wb.save(path)


def save_allocation(path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "B"
    ws.append([
        "Componment",
        "Material",
        "P CODE",
        "J",
        "FCST",
        "Group",
        "Matched %(forbid to modify)",
        "Alt. Com",
        "APN",
        "QTY",
        "EX. %",
        "Sug %",
        "New%",
        "Status",
    ])
    ws.append(["BG624000097", "310SCMC0000", "PJQ", "J180", 0, "I1", None, "BG624000097", "197S0588", 2, 58, 0, None, "Over range"])
    ws.append(["BG624000097", "310SCMC0000", "PJQ", "J180", 0, "I1", None, "BG624000098", "197S0590", 2, 40, 0, None, "Over range"])
    ws.append(["BG624000097", "310SCMC0000", "PJQ", "J180", 0, "I1", None, "BG624000100", "197S0591", 2, 2, 0, None, "Over range"])
    ws.append(["MISSING", "310SCMA0000", "PJQ", "J180", 0, "A5", None, "MISSING", "378S00181", 1, 100, 0, None, "One vendor"])
    wb.save(path)


def save_allocation_with_cached_apn_formulas(path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet2"
    ws.append([
        "Componment",
        "Material",
        "J",
        "FCST",
        "Group",
        "Matched %(forbid to modify)",
        "Alt. Com",
        "APN",
        "QTY",
        "EX. %",
        "Sug %",
        "New%",
        "Status",
    ])
    ws.append(["CH6104MI603", "31P7LMC0010", "J180", 0, "E5", None, "CH6104MI603", "=VLOOKUP(G2,[1]Sheet1!$I:$J,2,0)", 20, 20, 0, None, "Over range"])
    ws.append(["CH6104MI603", "31P7LMC0010", "J180", 0, "E5", None, "CH6104MI604", "=VLOOKUP(G3,[1]Sheet1!$I:$J,2,0)", 20, 80, 0, None, "Over range"])
    wb.save(path)
    inject_cached_values(path, {"H2": "128S00016", "H3": "128S00119"})


def inject_cached_values(path: Path, cell_values: dict[str, str]):
    namespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    sheet_name = "xl/worksheets/sheet1.xml"
    tmp_path = path.with_suffix(".tmp.xlsx")
    ElementTree.register_namespace("", namespace)
    with zipfile.ZipFile(path, "r") as source_zip, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as target_zip:
        for item in source_zip.infolist():
            data = source_zip.read(item.filename)
            if item.filename == sheet_name:
                root = ElementTree.fromstring(data)
                for cell in root.iter(f"{{{namespace}}}c"):
                    ref = cell.attrib.get("r")
                    if ref not in cell_values:
                        continue
                    cell.attrib["t"] = "str"
                    value = cell.find(f"{{{namespace}}}v")
                    if value is None:
                        value = ElementTree.SubElement(cell, f"{{{namespace}}}v")
                    value.text = cell_values[ref]
                data = ElementTree.tostring(root, encoding="utf-8", xml_declaration=True)
            target_zip.writestr(item, data)
    tmp_path.replace(path)


class ProcessorTest(unittest.TestCase):
    def test_processes_safe_groups_and_marks_unmatched_rows(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            source = tmp_path / "source.xlsx"
            allocation = tmp_path / "allocation.xlsx"
            output = tmp_path / "output.xlsx"
            save_source(source)
            save_allocation(allocation)

            result = process_allocation_file(source, allocation, output)

            self.assertEqual(result.filled_rows, 3)
            self.assertEqual(result.hash_rows, 1)
            self.assertEqual(result.filled_groups, 1)
            self.assertEqual(result.bad_filled_groups, 0)

            wb = load_workbook(output, data_only=True)
            ws = wb.active
            self.assertEqual([ws.cell(row, 13).value for row in range(2, 6)], [58, 40, 2, "#"])
            self.assertEqual(ws.cell(2, 1).value, "BG624000097")
            self.assertEqual(ws.cell(5, 14).value, "One vendor")
            wb.close()

    def test_uses_cached_values_when_allocation_apn_cells_are_formulas(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            source = tmp_path / "source.xlsx"
            allocation = tmp_path / "allocation.xlsx"
            output = tmp_path / "output.xlsx"
            save_source(source)
            save_allocation_with_cached_apn_formulas(allocation)

            result = process_allocation_file(source, allocation, output)

            self.assertEqual(result.filled_rows, 2)
            self.assertEqual(result.hash_rows, 0)
            self.assertEqual(result.filled_groups, 1)

            data_wb = load_workbook(output, data_only=True)
            data_ws = data_wb.active
            self.assertEqual([data_ws.cell(row, 12).value for row in range(2, 4)], [20, 80])
            data_wb.close()

            formula_wb = load_workbook(output, data_only=False)
            formula_ws = formula_wb.active
            self.assertEqual(formula_ws.cell(2, 8).value, "=VLOOKUP(G2,[1]Sheet1!$I:$J,2,0)")
            formula_wb.close()


if __name__ == "__main__":
    unittest.main()
