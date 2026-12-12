from pathlib import Path
import sys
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
    wb.save(root / "fixture.xlsx")
