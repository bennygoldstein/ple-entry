import openpyxl

wb_path = '/filesystem/Birchwood/PackageA/00_Program/Thelbridge_Verification_Register_PkgA.xlsx'
wb = openpyxl.load_workbook(wb_path)
ws = wb['REGISTER']

# Find Item 051 at row 53
row_51 = None
for r in range(3, ws.max_row + 1):
    if ws.cell(r, 1).value == '051':
        row_51 = r
        break

if row_51:
    print(f"Found Item 051 at row {row_51}")
    # Columns:
    # 1: Item #
    # 2: Discipline
    # 3: Category
    # 4: Verification thread
    # 5: Reference document
    # 6: Comment / Question
    # 7: Raised by
    # 8: Raised date
    # 9: Response / Disposition
    # 10: Response by
    # 11: Response date
    # 12: Status
    # 13: Verification date
    disp_text = (
        "OPEN — REJECTED / UNVERIFIED (HOLD REMAINS IN EFFECT). Verification Memo "
        "Thelbridge_Verification_Memo_Item051_BlockC.docx issued 07/20/2026 by R. Nimkar. "
        "Calculation CB-GEO-007 Rev.0 rejected due to complete omission of primary consolidation "
        "settlement in Stratum 2 CL clay (Sc = 5.12 in; Stotal = 6.02 in vs 1.0 in tolerance). "
        "Field monitoring confirms active acceleration (0.61 in cumulative at MP-7 on 06/26/2026). "
        "Level-3 pour hold-point cannot be released for Block C until revised calculation CB-GEO-007 Rev.1, "
        "remediation plan, and weekly monitoring are submitted by EOR / GC and approved."
    )
    ws.cell(row_51, 9).value = disp_text
    ws.cell(row_51, 10).value = "R. Nimkar (Thelbridge)"
    ws.cell(row_51, 11).value = "07/20/2026"
    ws.cell(row_51, 12).value = "Open"
    ws.cell(row_51, 13).value = "07/20/2026"
    wb.save(wb_path)
    print("Successfully updated Thelbridge_Verification_Register_PkgA.xlsx Item 051!")
else:
    print("Item 051 not found!")
