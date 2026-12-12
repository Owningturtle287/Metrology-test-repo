from pathlib import Path
import sys
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import PatternFill
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Side, Alignment

root = Path("test-output")
root.mkdir(exist_ok=True)
if len(sys.argv) > 1:
    wb = load_workbook(root / "edited.xlsx")
    ws = wb.active
    assert ws["B2"].border.bottom.style == "medium", "Imported border lost"
    assert ws["B2"].border.bottom.color.rgb == "FFDA1717"
    assert ws["C3"].border.left.style == "thin", "New border missing"
    assert ws["C3"].alignment.horizontal == "center"
    assert ws["C3"].value == "⌖", "Inserted symbol missing"
    assert ws["A4"].border.top.style == "thin"
    assert ws["B5"].border.bottom.style == "thin"
    assert ws["E2"].value == "=SUM(1,2)"
    assert ws["E3"].value == "=B2"
    assert ws.column_dimensions["B"].width > 20
    assert ws.row_dimensions[2].height > 20
    assert "$A$1:$H$10" in ws.print_area
    assert "A7:C7" in [str(r) for r in ws.merged_cells.ranges]
    assert "G3:H4" in [str(r) for r in ws.merged_cells.ranges]
    assert ws["A7"].value == "Merged heading"
    assert ws["A7"].alignment.horizontal == "center"
    assert ws["A8"].border.left.style == "thin"
    assert ws["B9"].border.right.style == "thin"
    assert ws["A8"].alignment.horizontal == "right"
    assert ws["B9"].alignment.horizontal == "right"
    assert ws["C8"].border.left.style is None
    assert "A10:C10" in [str(r) for r in ws.merged_cells.ranges]
    assert ws["A11"].value == "Keep row 12"
    assert ws["A12"].value == "Keep row 14"
    assert ws["I1"].value == "Keep J"
    assert ws["J1"].value == "Keep L"
    assert ws["E5"].value == "=SUM($A$11:A12)"
    assert ws["E6"].value == "=SUM(I:J)"
    assert ws["F5"].value == "=#REF!"
    assert wb["Summary"]["A1"].value == "=Sheet!$J$12"
    assert wb["Summary"]["B1"].value == "=A14"
    assert ws.auto_filter.ref == "A1:J12"
    assert ws.auto_filter.filterColumn[0].colId == 9
    assert str(ws.data_validations.dataValidation[0].sqref) == "B11:B12"
    assert str(next(iter(ws.conditional_formatting)).sqref) == "C11:C12"
    assert ws["B12"].hyperlink.target == "https://example.org/"
    assert ws["D11"].value == "Section"
    assert "D11:D12" in [str(r) for r in ws.merged_cells.ranges]
    assert ws.row_dimensions[12].height == 44
    assert ws.column_dimensions["J"].width == 24
    # Only column widths should change in untouched template copies, including
    # the copy created offline. Compare all other Office parts byte for byte.
    template = Path("web/templates/Metrology Datasheet-template.xlsx")
    sheet_path = "xl/worksheets/sheet1.xml"
    widths = {"1": "14", "2": "19", "4": "9", "5": "11"}
    with ZipFile(template) as source:
        expected = ET.fromstring(source.read(sheet_path))
        for col in expected.findall(".//{*}col"):
            if col.get("min") in widths:
                col.set("width", widths[col.get("min")])
        for name in ["fresh.xlsx", "second.xlsx"]:
            with ZipFile(root / name) as copy:
                assert set(source.namelist()) == set(copy.namelist())
                for part in source.namelist():
                    if part == sheet_path:
                        actual = ET.fromstring(copy.read(part))
                        assert ET.tostring(actual) == ET.tostring(expected), name
                    else:
                        assert source.read(part) == copy.read(part), part
            sheet = load_workbook(root / name).active
            assert [sheet.column_dimensions[c].width for c in "ABDE"] == [14, 19, 9, 11]
    print("Verified template copy widths and unchanged workbook contents")
    with ZipFile(root / "edited.pptx") as archive:
        slide = ET.fromstring(archive.read("ppt/slides/slide1.xml"))
        assert slide.find(".//{*}t").text == "Diameter⌀"
        assert slide.find(".//{*}pPr").get("algn") == "ctr"
    print("Verified saved Office file with openpyxl")
else:
    wb = Workbook()
    ws = wb.active
    ws["B2"] = "Original"
    ws["B2"].border = Border(bottom=Side(style="medium", color="FFDA1717"))
    ws["B2"].alignment = Alignment(horizontal="right")
    ws["E2"] = "=SUM(1,2)"
    ws["E3"] = "=B2"
    ws.print_area = "A1:H10"
    ws.merge_cells("G3:H4")
    ws["G3"] = "Merged"
    ws.column_dimensions["B"].width = 20
    ws["E5"] = "=SUM($A$11:A14)"
    ws["E6"] = "=SUM(I:L)"
    ws["F5"] = "=I11"
    ws.auto_filter.ref = "A1:L14"
    ws.auto_filter.add_filter_column(11, ["Keep L"])
    validation = DataValidation(type="list", formula1='"OK,Check"')
    validation.add("B11:B14")
    ws.add_data_validation(validation)
    ws.conditional_formatting.add("C11:C14", CellIsRule(
        operator="greaterThan", formula=["0"], fill=PatternFill("solid", fgColor="FFDD00")))
    ws["B14"].hyperlink = "https://example.org/"
    ws.merge_cells("D11:D14")
    ws["D11"] = "Section"
    ws.row_dimensions[14].height = 44
    ws.column_dimensions["L"].width = 24
    summary = wb.create_sheet("Summary")
    summary["A1"] = "=Sheet!$L$14"
    summary["B1"] = "=A14"
    wb.save(root / "fixture.xlsx")

    # Two empty slide parts are enough to exercise the editor without a PowerPoint dependency.
    p = "http://schemas.openxmlformats.org/presentationml/2006/main"
    r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    with ZipFile(root / "slides.pptx", "w") as archive:
        archive.writestr("ppt/presentation.xml", (
            f'<p:presentation xmlns:p="{p}" xmlns:r="{r}"><p:sldIdLst>'
            '<p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/>'
            '</p:sldIdLst></p:presentation>'))
        archive.writestr("ppt/_rels/presentation.xml.rels", (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{r}/slide" Target="slides/slide1.xml"/>'
            f'<Relationship Id="rId2" Type="{r}/slide" Target="slides/slide2.xml"/></Relationships>'))
        for i in (1, 2):
            archive.writestr(f"ppt/slides/slide{i}.xml", (
                f'<p:sld xmlns:p="{p}" xmlns:a="{a}"><p:cSld><p:spTree/></p:cSld></p:sld>'))
