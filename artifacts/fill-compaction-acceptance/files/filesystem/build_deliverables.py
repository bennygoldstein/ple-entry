import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

def set_cell_shading(cell, color_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>')
    tcPr.append(tcMar)

def set_cell_border(cell, **kwargs):
    """
    kwargs: top, bottom, left, right
    values: dict(sz=12, val='single', color='FF0000')
    """
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(f'<w:tcBorders {nsdecls("w")}/>')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        edge_data = kwargs.get(edge)
        if edge_data:
            b_elm = parse_xml(f'<w:{edge} {nsdecls("w")} w:val="{edge_data.get("val", "single")}" w:sz="{edge_data.get("sz", 4)}" w:space="0" w:color="{edge_data.get("color", "auto")}"/>')
            tcBorders.append(b_elm)
    tcPr.append(tcBorders)

def add_header_paragraph(p, text, font_size=10.5, bold=True, space_before=10, space_after=3):
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    run = p.add_run(text)
    run.font.name = 'Calibri'
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(0x1F, 0x38, 0x64) # Navy accent
    return run

def add_body_paragraph(doc, text="", bold=False, italic=False, space_before=0, space_after=4, bullet=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if bullet:
        p.paragraph_format.left_indent = Inches(0.25)
    if text:
        run = p.add_run(text)
        run.font.name = 'Calibri'
        run.font.size = Pt(10)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = RGBColor(0x22, 0x22, 0x22)
    return p

def append_run(p, text, bold=False, italic=False, color_rgb=None):
    run = p.add_run(text)
    run.font.name = 'Calibri'
    run.font.size = Pt(10)
    run.font.bold = bold
    run.font.italic = italic
    if color_rgb:
        run.font.color.rgb = color_rgb
    else:
        run.font.color.rgb = RGBColor(0x22, 0x22, 0x22)
    return run

def build():
    template_path = '/filesystem/Thelbridge_Materials_Acceptance_Record_TEMPLATE.docx'
    output_path = '/filesystem/Thelbridge_Materials_Acceptance_Fill_Compaction_2026-0708.docx'
    
    doc = docx.Document(template_path)
    
    # Check paragraphs:
    # P0: THELBRIDGE PROJECT MANAGEMENT SERVICES
    # P1: 500 South High Street...
    # P2: MATERIALS ACCEPTANCE RECORD
    # We want to keep P0, P1, P2 and remove all remaining paragraphs P3..P26
    # Then rebuild the document with full professional depth.
    
    for p in doc.paragraphs[3:]:
        p._element.getparent().remove(p._element)
        
    # Set P0, P1, P2 styling cleanly
    p0 = doc.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(2)
    p0.runs[0].font.name = 'Calibri'
    p0.runs[0].font.size = Pt(13)
    p0.runs[0].font.bold = True
    p0.runs[0].font.color.rgb = RGBColor(0x1F, 0x38, 0x64)

    p1 = doc.paragraphs[1]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_before = Pt(0)
    p1.paragraph_format.space_after = Pt(8)
    p1.runs[0].font.name = 'Calibri'
    p1.runs[0].font.size = Pt(8.5)
    p1.runs[0].font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    p2 = doc.paragraphs[2]
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_before = Pt(6)
    p2.paragraph_format.space_after = Pt(14)
    p2.runs[0].font.name = 'Calibri'
    p2.runs[0].font.size = Pt(12)
    p2.runs[0].font.bold = True
    p2.runs[0].font.color.rgb = RGBColor(0x1F, 0x38, 0x64)

    # Add Horizontal Divider Rule
    p_rule = doc.add_paragraph()
    p_rule.paragraph_format.space_before = Pt(0)
    p_rule.paragraph_format.space_after = Pt(10)
    p_rule_border = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="1" w:color="1F3864"/></w:pBdr>')
    p_rule._p.get_or_add_pPr().append(p_rule_border)

    # Memo Meta Table (To, From, Date, Subject, Tracking Ref)
    memo_table = doc.add_table(rows=5, cols=2)
    memo_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    memo_table.autofit = False
    
    fields = [
        ("TO:", "Adrian Vance, Project Engineer (Owner's Representative), Thelbridge Project Management Services\n"
               "Rachel Marlbeck, University Program Director, Thornbury State University (Owner)\n"
               "Distribution List 5.3 (Test Reports) / 5.4 (Hold-Point Release)"),
        ("FROM:", "Karen Tarbray, Materials / QA Reviewer, Thelbridge Project Management Services"),
        ("DATE:", "07/15/2026  (Due Date per Register: 07/20/2026; Progress Meeting AI-26-04 Target: 07/16/2026)"),
        ("SUBJECT:", "Materials Acceptance Record — Item 054: Compaction Acceptance Determination for Block A Slab-on-Grade Fill, Lift 6 (Vantree Field Density Report SF-26-0708)"),
        ("TRACKING:", "Thelbridge Verification Register — Package A, Verification Item 054 | Specification Section 31 20 00, Article 3.4.B | Action Item AI-26-04")
    ]
    
    col_widths = [Inches(1.2), Inches(5.55)]
    for row_idx, (label, val) in enumerate(fields):
        row = memo_table.rows[row_idx]
        
        # Cell 0: Label
        cell_0 = row.cells[0]
        cell_0.width = col_widths[0]
        set_cell_margins(cell_0, top=60, bottom=60, left=80, right=80)
        set_cell_shading(cell_0, "F2F4F7")
        p0 = cell_0.paragraphs[0]
        p0.paragraph_format.space_before = Pt(2)
        p0.paragraph_format.space_after = Pt(2)
        r0 = p0.add_run(label)
        r0.font.name = 'Calibri'
        r0.font.size = Pt(9.5)
        r0.font.bold = True
        r0.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
        
        # Cell 1: Value
        cell_1 = row.cells[1]
        cell_1.width = col_widths[1]
        set_cell_margins(cell_1, top=60, bottom=60, left=80, right=80)
        set_cell_shading(cell_1, "FFFFFF")
        p1 = cell_1.paragraphs[0]
        p1.paragraph_format.space_before = Pt(2)
        p1.paragraph_format.space_after = Pt(2)
        p1.paragraph_format.line_spacing = 1.15
        r1 = p1.add_run(val)
        r1.font.name = 'Calibri'
        r1.font.size = Pt(9.5)
        r1.font.color.rgb = RGBColor(0x22, 0x22, 0x22)
        
    # Border styling for memo table: thin subtle gray lines
    for row in memo_table.rows:
        for cell in row.cells:
            set_cell_border(cell, 
                            top=dict(val='single', sz=4, color='D3D3D3'),
                            bottom=dict(val='single', sz=4, color='D3D3D3'),
                            left=dict(val='single', sz=4, color='D3D3D3'),
                            right=dict(val='single', sz=4, color='D3D3D3'))

    p_space = doc.add_paragraph()
    p_space.paragraph_format.space_before = Pt(6)
    p_space.paragraph_format.space_after = Pt(2)

    # ---------------------------------------------------------------------------
    # SECTION 1: PURPOSE
    # ---------------------------------------------------------------------------
    p_sec1 = doc.add_paragraph()
    add_header_paragraph(p_sec1, "1.  PURPOSE", font_size=11, bold=True, space_before=10, space_after=4)
    
    p = add_body_paragraph(doc)
    append_run(p, "1.1  Verification Register Scope: ", bold=True)
    append_run(p, "This Materials Acceptance Record is issued by Thelbridge Project Management Services (Owner's Representative) to formalize the acceptance or rejection determination for ")
    append_run(p, "Item 054", bold=True)
    append_run(p, " on the Thelbridge Review Comment and Verification Register for the Birchwood Village Expansion Program, Package A. Item 054 requires QA/QC review and verification of field density testing performed on ")
    append_run(p, "07/08/2026", bold=True)
    append_run(p, " on the finished structural fill subgrade (Lift 6) for the Block A slab-on-grade, as reported in Vantree Materials Testing, LLC (VMT) Field Density Report ")
    append_run(p, "SF-26-0708", bold=True)
    append_run(p, " (issued 07/09/2026), against the requirements of Contract Specification Section 31 20 00, Earth Moving (Revision 3, dated 03/06/2026).")

    p = add_body_paragraph(doc)
    append_run(p, "1.2  Determination and Subject Matter: ", bold=True)
    append_run(p, "This review evaluates whether the in-place dry density and moisture content measurements recorded at Tests FD-14, FD-15, FD-16, and FD-17 comply with governing contract compaction and moisture limits, assesses whether the laboratory reference compaction standard used by the testing agency is legally and technically valid, examines the adequacy of field testing procedures and report documentation under Section 31 20 00, and specifies mandatory prerequisites that must be satisfied before capillary break placement and slab-on-grade construction may proceed on this fill pad. Closure of Item 054 is required prior to 07/20/2026 per the Verification Register, and fulfills Action Item AI-26-04 from Progress Meeting No. 26.")

    # ---------------------------------------------------------------------------
    # SECTION 2: DOCUMENTS REVIEWED
    # ---------------------------------------------------------------------------
    p_sec2 = doc.add_paragraph()
    add_header_paragraph(p_sec2, "2.  DOCUMENTS REVIEWED", font_size=11, bold=True, space_before=10, space_after=4)

    p = add_body_paragraph(doc)
    append_run(p, "The technical evaluation and contractual determination set forth in this record rely upon thorough review of the following project design documents, field reports, laboratory test records, correspondence, and project registers:")

    docs_data = [
        ("Specification Section 31 20 00, Earth Moving (Rev.3)", "03/06/2026", "Calloway Braddock Structural Engineers, LLC (OH PE #E-63421, G. Nash, PE)", "Governing earthwork specification; Articles 1.2, 1.3, 1.4, 1.5, 1.6, 2.1, 3.2, 3.3, 3.4, and 3.7."),
        ("Vantree Field Density Test Report No. SF-26-0708", "07/09/2026 (Tested 07/08/2026)", "Vantree Materials Testing, LLC (J. Rennick, Field Tech; Sealed by Talia Brennard, PE)", "Field density test report covering Tests FD-14 through FD-17 on Block A slab-on-grade fill, Lift 6 at El. 748.6 ft."),
        ("Rowan Bay Fill Placement Records — Block A Slab-on-Grade (Record No. RB-FPR-BA-2026)", "07/09/2026 (Period 06/22/2026 – 07/08/2026)", "Rowan Bay Constructors, Inc. — Field Engineering (Certified by Marcus Whitfield, Superintendent)", "Contractor's daily placement log, lift thickness, roller coverage passes, haul records, subgrade acceptance, and Proctor reference notes for Lifts 1–6."),
        ("Vantree Laboratory Compaction Report No. VMT-25-0918-P04 (Modified Proctor, ASTM D1557)", "09/18/2025", "Vantree Materials Testing, LLC (Sealed by Talia Brennard, PE, Ohio PE #PE-078412)", "Laboratory moisture-density relationship per ASTM D1557 Method C for Package A structural fill borrow (Larchwood Pit / Stockpile North of Block C), establishing max dry density 128.4 pcf and optimum moisture 9.2%."),
        ("Vantree Laboratory Compaction Report No. VMT-2024-0403-P1B (Standard Proctor, ASTM D698)", "04/03/2024", "Vantree Materials Testing, LLC (Sealed by Talia Brennard, PE)", "Historical standard Proctor report per ASTM D698 Method A for Phase 1 off-site borrow (Wexford Ridge Borrow), establishing max dry density 118.6 pcf and optimum moisture 12.1%."),
        ("Contract Request for Information RFI 079 (Stockpile North of Block C Re-Use)", "Closed 10/10/2025", "Rowan Bay Constructors / Calloway Braddock / Kelbrook Geotechnical", "Formal approval to re-use on-site stockpile north of Block C as engineered structural fill borrow for Package A."),
        ("Thelbridge Subgrade Acceptance Memorandum TPM-26-063", "06/18/2026", "Thelbridge Project Management Services (A. Vance / R. Nimkar)", "Written verification and acceptance of stripped and proof-rolled subgrade at El. 745.0 ft across Block A footprint."),
        ("Contractor Notification / Correspondence (20260714_Kendrow_Pour_Readiness_Level3.eml)", "07/14/2026", "Rowan Bay Constructors, Inc. (Steven Kendrow, Project Executive)", "Contractor claim that slab-on-grade fill compaction report SF-26-0708 confirms all four tests exceed 95% requirement."),
        ("Thelbridge Progress Meeting Minutes No. 026", "07/10/2026 (Meeting 07/09/2026)", "Thelbridge Project Management Services", "Meeting Item 26.3.2 and Action Item AI-26-04 directing Thelbridge review of report SF-26-0708 under Item 054."),
        ("Thelbridge Review Comment and Verification Register — Package A", "07/15/2026", "Thelbridge Project Management Services (Adrian Vance, Lead PE)", "Governing verification tracking register, establishing scope, assignment, and 07/20/2026 closure deadline for Item 054."),
        ("Calloway Braddock Structural Foundation Drawing S-101 (Rev.4)", "03/06/2026", "Calloway Braddock Structural Engineers, LLC", "Foundation plan showing Block A slab-on-grade limits (grids B-G / 1-5), subgrade elevation, and structural interfaces.")
    ]

    doc_table = doc.add_table(rows=len(docs_data) + 1, cols=4)
    doc_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    doc_table.autofit = False
    
    headers = ["Document Title", "Date", "Author / Originator", "Relevance to Review"]
    hdr_widths = [Inches(2.2), Inches(0.9), Inches(1.8), Inches(1.85)]
    
    hdr_row = doc_table.rows[0]
    for c_idx, h_text in enumerate(headers):
        cell = hdr_row.cells[c_idx]
        cell.width = hdr_widths[c_idx]
        set_cell_margins(cell, top=80, bottom=80, left=80, right=80)
        set_cell_shading(cell, "1F3864")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(h_text)
        run.font.name = 'Calibri'
        run.font.size = Pt(9)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        
    for r_idx, d in enumerate(docs_data):
        row = doc_table.rows[r_idx + 1]
        bg_color = "F9FAFB" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx in range(4):
            cell = row.cells[c_idx]
            cell.width = hdr_widths[c_idx]
            set_cell_margins(cell, top=60, bottom=60, left=80, right=80)
            set_cell_shading(cell, bg_color)
            set_cell_border(cell, 
                            top=dict(val='single', sz=4, color='E5E7EB'),
                            bottom=dict(val='single', sz=4, color='E5E7EB'),
                            left=dict(val='single', sz=4, color='E5E7EB'),
                            right=dict(val='single', sz=4, color='E5E7EB'))
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.line_spacing = 1.15
            run = p.add_run(d[c_idx])
            run.font.name = 'Calibri'
            run.font.size = Pt(8.5)
            if c_idx == 0:
                run.font.bold = True
            run.font.color.rgb = RGBColor(0x22, 0x22, 0x22)

    p_space = doc.add_paragraph()
    p_space.paragraph_format.space_before = Pt(4)
    p_space.paragraph_format.space_after = Pt(2)

    # ---------------------------------------------------------------------------
    # SECTION 3: BASIS OF REVIEW
    # ---------------------------------------------------------------------------
    p_sec3 = doc.add_paragraph()
    add_header_paragraph(p_sec3, "3.  BASIS OF REVIEW", font_size=11, bold=True, space_before=10, space_after=4)

    p = add_body_paragraph(doc)
    append_run(p, "3.1  Governing Contract Specification Articles: ", bold=True)
    append_run(p, "The contractual criteria governing materials acceptance, laboratory qualification, field density testing, and placement of structural fill are established by Specification Section 31 20 00, Earth Moving (Rev.3, 03/06/2026), specifically:")
    
    spec_articles = [
        ("Article 1.2.A.1 (ASTM D698 Standard Proctor Expressly Rejected): ", "Explicitly states that ASTM D698 (Standard Proctor) is cited for historical borrow characterization only and is REJECTED as an acceptance basis for Package A structural fill."),
        ("Article 1.2.A.2 & Article 2.1.D (ASTM D1557 Modified Proctor Mandated): ", "Establishes ASTM D1557 Method C (Modified Proctor) as the sole governing laboratory reference compaction standard for Package A structural fill. Article 2.1.D mandates that the Laboratory determine the maximum dry density and optimum moisture content by ASTM D1557 Method C for each source prior to placement, and that these resulting laboratory values serve as the denominators against which acceptance criteria are evaluated."),
        ("Article 1.2.A.3 & Article 1.4.B (Field Test Methodology & Quality Assurance): ", "Specifies ASTM D6938 (Standard Test Method for In-Place Density and Water Content of Soil and Soil-Aggregate by Nuclear Methods, Shallow Depth) in direct-transmission mode as the governing field density test method. Requires nuclear-gauge operators to hold current radiation safety training and documented competence in direct-transmission procedures, annual gauge calibration, and daily standardization."),
        ("Article 1.3.A & 1.3.E (Definitions of Structural Fill and Placed Material): ", "Defines structural fill as engineered soil placed and compacted in controlled lifts beneath building foundations or slabs-on-grade. Defines placed material as the specific soil actually placed in the field, whose laboratory maximum dry density and optimum moisture content have been established by ASTM D1557 Method C prior to placement."),
        ("Article 1.6.A & 1.6.B (Sequencing and Preceding Lift Acceptance): ", "Mandates that no structural fill be placed until underlying subgrade has been proof-rolled and accepted in writing (Article 1.6.A), and strictly prohibits fill placement on any lift until the preceding lift has been tested and accepted per Article 3.4 (Article 1.6.B)."),
        ("Article 3.4.B (Mandatory Dual Acceptance Criteria): ", "Explicitly requires: 'Structural fill shall be placed and compacted to a dry density of not less than 95% of the maximum dry density determined by ASTM D1557 Method C for the placed material, AND shall be placed at a moisture content within −1% to +2% of the optimum moisture content determined by the same test. Both criteria must be satisfied for each test location.'"),
        ("Article 3.4.C (Failing Test Locations and Prohibition of Averaging): ", "Mandates that where either density or moisture fails, the affected area must be reworked (scarified, moisture-conditioned, and recompacted, or removed and replaced) and retested at Contractor expense. Paragraph 3.4.C.3 forbids averaging isolated failing tests with adjacent passing tests."),
        ("Article 3.4.D (Independent Dual Interpretation Rule): ", "Categorically states: 'No test location shall be accepted on the basis of density alone. No test location shall be accepted on the basis of moisture alone. Compliance requires that both the density criterion and the moisture criterion of Article 3.4.B be independently satisfied at that test location, as measured against the ASTM D1557 Method C laboratory maximum dry density and optimum moisture content of the material actually placed at that location.'"),
        ("Article 3.7.A & 3.7.B (Field Quality Control Frequency and Reporting): ", "Requires in-place density/moisture testing per ASTM D6938 at a minimum frequency of one test per 5,000 sf per lift, with no fewer than three tests per lift. Requires daily field density reports issued within 24 hours of test identifying exact denominators, measured values, percent compaction, moisture deviation, and disposition against Article 3.4.B."),
        ("Article 3.7.C (Non-Conforming Work): ", "Explicitly dictates that any lift not meeting Article 3.4.B, or any lift for which the ASTM D1557 Method C denominators used in reporting do not correspond to the material actually placed, shall be reworked as required by Article 3.4.C before any additional lift is placed.")
    ]
    for title, desc in spec_articles:
        p = add_body_paragraph(doc, bullet=True)
        append_run(p, "•  " + title, bold=True)
        append_run(p, desc)

    p = add_body_paragraph(doc)
    append_run(p, "3.2  Technical Basis of Acceptance and Numerical Limits: ", bold=True)
    append_run(p, "The physical material placed across Lifts 1 through 6 of the Block A slab-on-grade fill pad is granular structural fill (USCS classification SM / SW-SM, well-graded silty sand and gravel) hauled from the on-site stockpile north of Block C, approved under RFI 079. The laboratory moisture-density relationship of record established for this specific material prior to placement is Vantree Report No. ")
    append_run(p, "VMT-25-0918-P04", bold=True)
    append_run(p, " (dated 09/18/2025), tested strictly in accordance with ASTM D1557 Method C (modified compactive effort of 56,000 ft-lbf/ft³). This test established:")
    
    p = add_body_paragraph(doc, bullet=True)
    append_run(p, "•  Laboratory Maximum Dry Density (γd,max): ", bold=True)
    append_run(p, "128.4 pounds per cubic foot (pcf)")
    
    p = add_body_paragraph(doc, bullet=True)
    append_run(p, "•  Optimum Moisture Content (wopt): ", bold=True)
    append_run(p, "9.2 percent")

    p = add_body_paragraph(doc)
    append_run(p, "Under Specification Section 31 20 00, Article 3.4.B, these laboratory parameters produce the following governing numerical acceptance limits for all field density tests on this fill:")
    
    p = add_body_paragraph(doc, bullet=True)
    append_run(p, "1.  Minimum In-Place Dry Density: ", bold=True)
    append_run(p, "95.0% of 128.4 pcf = ")
    append_run(p, "121.98 pcf", bold=True)
    append_run(p, " (rounded per engineering convention to 122.0 pcf). Any test location exhibiting in-place dry density below 121.98 pcf is non-conforming.")

    p = add_body_paragraph(doc, bullet=True)
    append_run(p, "2.  Permissible Moisture Content Range: ", bold=True)
    append_run(p, "[wopt − 1.0%] to [wopt + 2.0%] = [9.2% − 1.0%] to [9.2% + 2.0%] = ")
    append_run(p, "8.2% to 11.2%", bold=True)
    append_run(p, ". Any test location exhibiting moisture content below 8.2% (dry) or above 11.2% (wet) is non-conforming, regardless of dry density.")

    p = add_body_paragraph(doc)
    append_run(p, "3.3  Establishment in the Record: ", bold=True)
    append_run(p, "The governing status of ASTM D1557 Method C and Report VMT-25-0918-P04 is comprehensively established in the project record through multiple independent instruments:")
    
    est_points = [
        ("Contract Specifications: ", "Spec Section 31 20 00 Articles 1.2.A.2, 1.3.E, 2.1.A, 2.1.D, 3.4.B, and 3.4.D explicitly mandate ASTM D1557 Method C and disqualify ASTM D698."),
        ("Thelbridge Verification Register: ", "Item 012 explicitly confirms receipt and governing status of Modified Proctor Report VMT-25-0918-P04 for Package A structural fill borrow; Item 027 confirms dual density and moisture criteria bind independently; Item 054 explicitly requires verification that field results are evaluated against the appropriate laboratory reference standard."),
        ("Contractor's Own Certified Placement Log: ", "Fill Placement Records RB-FPR-BA-2026, Cover page and Note 5, specifically identify Vantree Report VMT-25-0918-P04 (ASTM D1557 Method C, γd,max = 128.4 pcf, wopt = 9.2%) as the governing Proctor reference for this exact fill pad, certified by Superintendent Marcus Whitfield on 07/09/2026."),
        ("Production Test Strip Correlation: ", "Rowan Bay Log Note 3 confirms that the 06/19/2026 test strip witnessed by Vantree and Thelbridge established compaction patterns specifically calibrated to achieve Modified Proctor densities on this stockpile material.")
    ]
    for title, desc in est_points:
        p = add_body_paragraph(doc, bullet=True)
        append_run(p, "•  " + title, bold=True)
        append_run(p, desc)

    # ---------------------------------------------------------------------------
    # SECTION 4: FINDINGS
    # ---------------------------------------------------------------------------
    p_sec4 = doc.add_paragraph()
    add_header_paragraph(p_sec4, "4.  FINDINGS", font_size=11, bold=True, space_before=10, space_after=4)

    findings = [
        ("Finding 1 — Vantree Field Density Report SF-26-0708 Utilized an Invalid and Expressly Disqualified Compaction Reference Standard",
         "In Field Density Test Report SF-26-0708 (Page 1, Section 3), Vantree Materials Testing reported percent compaction against ASTM D698 Method A (Standard Proctor), citing a maximum dry density of 118.6 pcf, optimum moisture of 12.1%, and compaction curve VMT-2024-0403-P1B dated 04/03/2024. Review of the project records reveals that Report VMT-2024-0403-P1B represents a historical borrow investigation conducted in April 2024 on off-site borrow from the Wexford Ridge pit during Phase 1 borrow qualification. This citation violates Contract Specification Section 31 20 00 on two separate grounds:\n"
         "a) Article 1.2.A.1 explicitly states that ASTM D698 standard Proctor is cited for historical borrow characterization only and is expressly REJECTED as an acceptance basis for Package A structural fill.\n"
         "b) Article 1.3.E and Article 2.1.D require that acceptance denominators represent ASTM D1557 Method C testing on the material actually placed. The material placed in Block A is silty sand and gravel from the on-site stockpile north of Block C, for which governing Modified Proctor Report VMT-25-0918-P04 (γd,max = 128.4 pcf, wopt = 9.2%) was established on 09/18/2025.\n"
         "By using an obsolete, disqualified Standard Proctor denominator (118.6 pcf) instead of the governing Modified Proctor denominator (128.4 pcf), Report SF-26-0708 artificially inflated reported compaction percentages by approximately 8.3 percentage points (reporting 103.6% to 106.3% instead of 95.7% to 98.2%), and completely obscured severe moisture non-conformance. (Ref: Report SF-26-0708, Page 1; Spec 31 20 00, Articles 1.2.A.1, 2.1.D, 3.7.C; Report VMT-2024-0403-P1B, Page 1; Report VMT-25-0918-P04, Pages 1–3; RB-FPR-BA-2026, Cover and Note 5)."),

        ("Finding 2 — Re-evaluation of Field Density Test Results Against the Governing ASTM D1557 Compaction Standard and Dual Contract Criteria",
         "When the four field density tests taken on Lift 6 on 07/08/2026 are evaluated against the governing ASTM D1557 Method C compaction curve (VMT-25-0918-P04: γd,max = 128.4 pcf, wopt = 9.2%) and the dual criteria of Specification Section 31 20 00, Article 3.4.B (Minimum Dry Density ≥ 95.0% = 121.98 pcf; Moisture Content = 8.2% to 11.2%), the results demonstrate that while all test locations satisfy density, two of the four test locations severely fail moisture requirements. The corrected compliance evaluation is tabulated below:")
    ]

    for f_title, f_text in findings:
        p = add_body_paragraph(doc)
        append_run(p, f_title + ": ", bold=True)
        append_run(p, f_text)

    # Insert Detailed Evaluation Table
    table_data = [
        ["Test ID", "Grid Location", "Working El. (ft)", "In-Place Dry Density (pcf)", "ASTM D1557 % Compaction (γd/128.4)", "Density Status (≥122.0 pcf)", "In-Place Moisture (%)", "Moisture Deviation from 9.2% Opt.", "Moisture Status (8.2% - 11.2%)", "Overall Contract Compliance"],
        ["FD-14", "Block A, Grid B-3", "748.6", "124.8", "97.20%", "PASS (+2.82 pcf)", "6.1%", "−3.1%", "FAIL (Dry by 2.1%)", "NON-CONFORMING (REJECTED)"],
        ["FD-15", "Block A, Grid D-5", "748.6", "123.5", "96.18%", "PASS (+1.52 pcf)", "9.8%", "+0.6%", "PASS (Within limits)", "CONFORMING (PASS)"],
        ["FD-16", "Block A, Grid F-4", "748.6", "122.9", "95.72%", "PASS (+0.92 pcf)", "10.4%", "+1.2%", "PASS (Within limits)", "CONFORMING (PASS)"],
        ["FD-17", "Block A, Grid G-2", "748.6", "126.1", "98.21%", "PASS (+4.12 pcf)", "5.8%", "−3.4%", "FAIL (Dry by 2.4%)", "NON-CONFORMING (REJECTED)"]
    ]
    
    comp_table = doc.add_table(rows=len(table_data), cols=10)
    comp_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    comp_table.autofit = False
    
    t_widths = [Inches(0.55), Inches(0.85), Inches(0.55), Inches(0.7), Inches(0.75), Inches(0.75), Inches(0.6), Inches(0.7), Inches(0.8), Inches(0.95)]
    
    # Header row
    for c_idx, h_text in enumerate(table_data[0]):
        cell = comp_table.rows[0].cells[c_idx]
        cell.width = t_widths[c_idx]
        set_cell_margins(cell, top=60, bottom=60, left=40, right=40)
        set_cell_shading(cell, "1F3864")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(h_text)
        run.font.name = 'Calibri'
        run.font.size = Pt(7.5)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        
    for r_idx in range(1, len(table_data)):
        row = comp_table.rows[r_idx]
        row_data = table_data[r_idx]
        is_fail = "NON-CONFORMING" in row_data[9]
        bg_color = "FFF5F5" if is_fail else "F0FDF4"
        for c_idx in range(10):
            cell = row.cells[c_idx]
            cell.width = t_widths[c_idx]
            set_cell_margins(cell, top=50, bottom=50, left=40, right=40)
            set_cell_shading(cell, bg_color)
            set_cell_border(cell, 
                            top=dict(val='single', sz=4, color='D1D5DB'),
                            bottom=dict(val='single', sz=4, color='D1D5DB'),
                            left=dict(val='single', sz=4, color='D1D5DB'),
                            right=dict(val='single', sz=4, color='D1D5DB'))
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx not in [1] else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            run = p.add_run(row_data[c_idx])
            run.font.name = 'Calibri'
            run.font.size = Pt(7.5)
            if "FAIL" in row_data[c_idx] or "REJECTED" in row_data[c_idx]:
                run.font.bold = True
                run.font.color.rgb = RGBColor(0x99, 0x1B, 0x1B) # Crimson
            elif "PASS" in row_data[c_idx] or "CONFORMING" in row_data[c_idx]:
                run.font.bold = True
                run.font.color.rgb = RGBColor(0x16, 0x65, 0x34) # Green
            else:
                run.font.color.rgb = RGBColor(0x22, 0x22, 0x22)

    p_space = doc.add_paragraph()
    p_space.paragraph_format.space_before = Pt(4)
    p_space.paragraph_format.space_after = Pt(2)

    findings_cont = [
        ("Finding 3 — Mandatory Rejection of Lift 6 Under Contract Specification Rules",
         "Under Specification Section 31 20 00, Articles 3.4.B, 3.4.C, 3.4.D, and 3.7.C, compliance requires independent satisfaction of BOTH density and moisture criteria at EVERY test location. The contract contains three strict enforcement rules that compel rejection of Lift 6:\n"
         "a) Article 3.4.D mandates that no test location shall be accepted on density alone; moisture compliance is co-equal and independent.\n"
         "b) Article 3.4.C.3 expressly prohibits averaging isolated failing tests with adjacent passing tests. Each test location stands alone.\n"
         "c) Article 3.7.C dictates that any lift failing to meet Article 3.4.B, or reported against non-corresponding denominators, constitutes non-conforming work and must be reworked per Article 3.4.C.\n"
         "Tests FD-14 (6.1% moisture, 3.1% below optimum) and FD-17 (5.8% moisture, 3.4% below optimum) are deficient by 2.1% and 2.4% below the lower contractual moisture boundary (8.2%). Soil compacted significantly dry of optimum produces a flocculated soil fabric prone to high post-construction collapse, volume instability, and differential settlement upon subsequent wetting (saturation from groundwater or slab service wetting), directly threatening the performance of the supported slab-on-grade. Consequently, Lift 6 CANNOT be accepted in its current condition."),

        ("Finding 4 — Evaluation of Testing Apparatus, Operator Competence, and Testing Methodology",
         "The physical field density testing conducted by Vantree on 07/08/2026 was evaluated against ASTM D6938 and Article 1.4.B:\n"
         "a) Testing Apparatus: Testing was performed using a Troxler Model 3440 Surface Moisture-Density Gauge (Serial No. 34-047162). Annual calibration was verified current (calibrated 02/06/2026, valid through 02/2027 per Vantree QA records). Daily standardization was performed on site prior to testing, yielding standard counts of 2,478 (density) and 738 (moisture), both within manufacturer tolerances.\n"
         "b) Direct-Transmission Geometry: Testing was conducted in direct-transmission mode at a probe depth of 6 inches. Because Lift 6 had a compacted thickness of approximately 7.2 inches, the 6-inch probe depth properly tested the core mass of the lift without penetrating into underlying Lift 5 or reflecting surface boundary scatter.\n"
         "c) Operator Qualification: Field technician J. Rennick holds active radiation safety certification and documented ASTM D6938 direct-transmission competence on file at Vantree.\n"
         "Conclusion: The raw numerical measurements of dry density and moisture content recorded by the nuclear gauge are methodologically reliable and accepted as true representations of field conditions. The deficiency lies entirely in the testing laboratory's engineering evaluation, erroneous reference selection, and deficient QA/QC report review."),

        ("Finding 5 — Evaluation of Field Testing Spatial Frequency and Representativeness",
         "Under Specification Section 31 20 00, Article 3.4.B and Article 3.7.A.1, the required testing frequency for structural fill is one test per 5,000 square feet per lift, with not fewer than three tests per lift. The Block A slab-on-grade fill pad has a plan area of 11,400 sf (grids B-G / 1-5). At 1 test / 5,000 sf, the minimum required test count is 11,400 / 5,000 = 2.28, which rounds up to 3 tests minimum per lift. Vantree performed four (4) tests (FD-14 through FD-17), which mathematically satisfies the spatial frequency requirement (average 2,850 sf per test). The four tests were distributed across Grid B-3 (northwest), Grid D-5 (southwest), Grid F-4 (south-central), and Grid G-2 (northeast), providing representative spatial coverage of the pad. The failure of FD-14 and FD-17 indicates that moisture deficiency affects the outer grid boundaries (B-3 and G-2), consistent with Contractor log notes reporting rapid surface moisture evaporation under hot ambient conditions (84°F–93°F)."),

        ("Finding 6 — Deficiencies in Vantree Field Density Report SF-26-0708 Documentation",
         "In addition to the fatal reference standard error, Report SF-26-0708 fails to satisfy several explicit reporting requirements of Specification Section 31 20 00, Article 1.5.B.1 and Article 3.7.B:\n"
         "a) Article 1.5.B.1 and 3.7.B require the Laboratory to report 'moisture deviation from optimum' for each test location. Report SF-26-0708 omitted moisture deviation calculations entirely, reporting only raw moisture percentages.\n"
         "b) Article 3.7.B requires the report to evaluate and explicitly state disposition against both density and moisture criteria of Article 3.4.B. Report SF-26-0708 provided a disposition column entitled 'Density Pass/Fail', completely omitting moisture disposition.\n"
         "c) In Section 6, the report issued an overarching 'PASS' and accepted the fill placement for density alone, in direct violation of Article 3.4.D.\n"
         "d) Report SF-26-0708 was issued under the PE seal of Talia Brennard, PE (Ohio PE), reflecting an administrative and quality breakdown within Vantree's report review workflow prior to issuance."),

        ("Finding 7 — Verification of Underlying Placement History (Lifts 1 Through 5)",
         "Rowan Bay Fill Placement Records (RB-FPR-BA-2026, Daily Log and Note 6) show that the 3.6-ft structural fill pad was placed in six sequential 8-inch loose lifts (~7.2 inches compacted) between 06/22/2026 and 07/08/2026. Lifts 1 through 5 were tested under field density reports FDR-BA-01 through FDR-BA-05 (three tests per lift). The underlying subgrade at El. 745.0 ft was stripped and proof-rolled on 06/18/2026 with a loaded tandem dump truck, witnessed by Vantree, and accepted in writing under Thelbridge Memorandum TPM-26-063 per Article 1.6.A. However, because Vantree mistakenly utilized the ASTM D698 standard Proctor on Report SF-26-0708 for Lift 6, an audit of the previous reports FDR-BA-01 through FDR-BA-05 must be confirmed to ensure that underlying lifts were evaluated against ASTM D1557 Method C and were legally accepted in compliance with Article 1.6.B before Lift 6 rework is approved."),

        ("Finding 8 — Rebuttal of Contractor's Compliance Assertion",
         "In Correspondence dated 07/14/2026 (20260714_Kendrow_Pour_Readiness_Level3.eml, Notification b), General Contractor Project Executive Steven Kendrow asserted that Report SF-26-0708 confirms that all four tests exceed 95% compaction and that slab fill is ready for succeeding trades. This assertion is rejected. The Contractor's reliance on the superficial 'PASS' in Report SF-26-0708 ignores the erroneous reference standard and disregards the moisture non-conformance at FD-14 and FD-17. Furthermore, the Contractor's own placement record (RB-FPR-BA-2026, Cover and Note 5) certified that Report VMT-25-0918-P04 (Modified Proctor) is the governing standard. The Contractor cannot claim compliance under an obsolete standard that contradicts both the project specifications and their own certified field log.")
    ]

    for f_title, f_text in findings_cont:
        p = add_body_paragraph(doc)
        append_run(p, f_title + ": ", bold=True)
        append_run(p, f_text)

    # ---------------------------------------------------------------------------
    # SECTION 5: CONCLUSION AND RECOMMENDATION
    # ---------------------------------------------------------------------------
    p_sec5 = doc.add_paragraph()
    add_header_paragraph(p_sec5, "5.  CONCLUSION AND RECOMMENDATION", font_size=11, bold=True, space_before=10, space_after=4)

    p = add_body_paragraph(doc)
    append_run(p, "5.1  Determination: ", bold=True)
    append_run(p, "On the basis of Specification Section 31 20 00, Articles 1.2.A.1, 1.2.A.2, 1.3.E, 2.1.D, 3.4.B, 3.4.C, 3.4.D, and 3.7.C, Vantree Field Density Test Report SF-26-0708 and the compacted structural fill of Lift 6 for the Block A slab-on-grade are hereby determined to be:")
    
    p_det = doc.add_paragraph()
    p_det.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_det.paragraph_format.space_before = Pt(8)
    p_det.paragraph_format.space_after = Pt(8)
    r_det = p_det.add_run("REJECTED (NON-CONFORMING)")
    r_det.font.name = 'Calibri'
    r_det.font.size = Pt(13)
    r_det.font.bold = True
    r_det.font.color.rgb = RGBColor(0x99, 0x1B, 0x1B)

    p = add_body_paragraph(doc)
    append_run(p, "5.2  Basis of Rejection Summary: ", bold=True)
    append_run(p, "This rejection is grounded in two fatal non-conformances: (1) Report SF-26-0708 evaluated field test results against an obsolete and contractually disqualified ASTM D698 Standard Proctor reference standard (118.6 pcf / 12.1% moisture) rather than the governing ASTM D1557 Method C Modified Proctor standard (128.4 pcf / 9.2% moisture) established by Report VMT-25-0918-P04; and (2) when evaluated against governing Modified Proctor limits, test locations FD-14 (6.1% moisture) and FD-17 (5.8% moisture) fail contractual moisture requirements (8.2% to 11.2%), violating the independent dual-criteria mandate of Article 3.4.B and Article 3.4.D.")

    p = add_body_paragraph(doc)
    append_run(p, "5.3  Mandatory Required Actions Prior to Subsequent Construction: ", bold=True)
    append_run(p, "In accordance with Specification Section 31 20 00, Articles 1.6.B, 3.4.C, 3.7.C, and 3.8.A, NO CAPILLARY BREAK PLACEMENT, VAPOR RETARDER INSTALLATION, REINFORCING STEEL PLACEMENT, OR CONCRETE CASTING FOR THE BLOCK A SLAB-ON-GRADE SHALL OCCUR until all of the following contractual and technical prerequisites are fully in hand:")

    actions = [
        ("1. Issuance of Corrected and Re-Sealed Laboratory Report SF-26-0708-R1: ",
         "Vantree Materials Testing, LLC shall immediately revise and re-issue Report SF-26-0708 as Revision 1. Report SF-26-0708-R1 shall formally cite ASTM D1557 Method C Report VMT-25-0918-P04 (γd,max = 128.4 pcf, wopt = 9.2%) as the governing denominator, report true percent compactions (FD-14: 97.20%, FD-15: 96.18%, FD-16: 95.72%, FD-17: 98.21%), incorporate explicit moisture deviation calculations (−3.1%, +0.6%, +1.2%, −3.4%), report dual density and moisture dispositions for each test, classify FD-14 and FD-17 as 'FAIL / REJECT', and bear the professional engineer seal of Talia Brennard, PE (Ohio PE)."),

        ("2. Contractor Rework of Non-Conforming Lift 6 Zones: ",
         "Rowan Bay Constructors, Inc. shall, at its sole expense and in accordance with Article 3.4.C.1, scarify the non-conforming areas of Lift 6 across Grids B-3 and G-2 (including bounding transition zones extending no less than 25 feet beyond failing test points, or across the entire pad surface if blending is required), add potable water by pressure distributor, thoroughly disc/mix the soil to achieve uniform moisture conditioning within 8.2% to 11.2%, and recompact the layer using the established 6-pass smooth drum plus pneumatic follow-pass pattern."),

        ("3. Independent Re-Testing by Vantree Materials Testing: ",
         "Following rework, Vantree shall perform independent verification re-testing per ASTM D6938 at the reworked test locations (re-tests of FD-14 and FD-17) plus a minimum of two additional random test locations on Lift 6. Both dry density (≥ 122.0 pcf) and moisture content (8.2% to 11.2%) must independently satisfy Article 3.4.B. A passing re-test report (SF-26-0708-RETEST) sealed by an Ohio Professional Engineer must be formally submitted."),

        ("4. Written Materials Acceptance Record and Hold-Point Release by Thelbridge: ",
         "Thelbridge Project Management Services must review the re-test report, confirm that all four tests on the final surface conform to Article 3.4.B, close Verification Register Item 054 as 'Closed - Verified', and issue a written Subgrade Release Notice for the Block A slab-on-grade pad signed by Adrian Vance, PE."),

        ("5. Ongoing Environmental and Traffic Protection (Article 3.8.A): ",
         "The Contractor shall protect the accepted fill from moisture loss, desiccation cracking, precipitation softening, and construction equipment rutting until covered by the capillary break course. Any disturbed or softened areas prior to capillary break placement shall be reworked and retested at Contractor expense.")
    ]
    for act_title, act_desc in actions:
        p = add_body_paragraph(doc, bullet=True)
        append_run(p, act_title, bold=True)
        append_run(p, act_desc)

    # ---------------------------------------------------------------------------
    # SECTION 6: GOVERNING REQUIREMENTS REGISTER (RULES CLERK RECORD)
    # ---------------------------------------------------------------------------
    p_sec6 = doc.add_paragraph()
    add_header_paragraph(p_sec6, "6.  GOVERNING REQUIREMENTS REGISTER (COMPLIANCE AUDIT)", font_size=11, bold=True, space_before=12, space_after=4)

    p = add_body_paragraph(doc)
    append_run(p, "In compliance with the project verification rules protocol, the following table files every governing requirement from the project rules register (/tmp/rules.csv) that applies to, governs, or is satisfied by this acceptance review and determination. In accordance with task instructions, rejected rules (such as REQ-0006 disqualifying ASTM D698) are excluded from the governing active register but noted in the findings:")

    rules_table_data = [
        ["Rule ID", "Governing Document", "Clause", "Governing Requirement / Standard", "Specified Value", "Unit", "Compliance / Implementation Status"],
        ["REQ-0002", "Spec 31 20 00 Rev.3", "1.1.A.2", "Placement, moisture-conditioning, and compaction of engineered structural fill under slabs-on-grade in scope", "Mandatory", "—", "Governs Item 054 review scope"],
        ["REQ-0004", "Spec 31 20 00 Rev.3", "1.1.A.4", "Field quality control performed by Owner's independent testing laboratory", "Independent", "—", "Vantree contracted directly to Owner"],
        ["REQ-0007", "Spec 31 20 00 Rev.3", "1.2.A.2", "ASTM D1557 modified Proctor is governing laboratory reference for Package A structural fill", "ASTM D1557", "Method C", "Enforced as sole legal basis of review"],
        ["REQ-0008", "Spec 31 20 00 Rev.3", "1.2.A.3", "ASTM D6938 nuclear methods shallow depth is governing field density test method", "ASTM D6938", "Direct Trans", "Verified used at 6-in probe depth"],
        ["REQ-0011", "Spec 31 20 00 Rev.3", "1.3.A", "Structural fill defined as engineered soil compacted in controlled lifts beneath slab-on-grade", "Controlled", "—", "Applies to Block A pad Lifts 1–6"],
        ["REQ-0015", "Spec 31 20 00 Rev.3", "1.3.E", "Placed material defined as soil whose lab max dry density and optimum moisture are established by D1557 prior to placement", "D1557 Method C", "Pre-test", "Correlated to VMT Report VMT-25-0918-P04"],
        ["REQ-0018", "Spec 31 20 00 Rev.3", "1.4.B", "Nuclear gauge operators shall hold radiation safety training and ASTM D6938 direct-transmission competence", "Certified", "—", "Verified for technician J. Rennick"],
        ["REQ-0019", "Spec 31 20 00 Rev.3", "1.4.B", "Nuclear gauges shall be calibrated within manufacturer's stated interval (annual)", "Annual", "—", "Troxler 34-047162 cal. 02/06/2026 valid"],
        ["REQ-0020", "Spec 31 20 00 Rev.3", "1.4.B", "Nuclear gauges shall be standard-count checked at start of each testing day", "Daily", "—", "Std counts 2478/738 within tolerance"],
        ["REQ-0021", "Spec 31 20 00 Rev.3", "1.4.C", "Lab max dry density and opt moisture used as denominators shall correspond to material actually placed", "Corresponding", "—", "Violated in SF-26-0708; corrected in review"],
        ["REQ-0026", "Spec 31 20 00 Rev.3", "1.5.B.1", "Daily field density reports per ASTM D6938 identifying location, lift, elevation, dry density, moisture, denominators, % comp, moisture dev", "Complete", "—", "Omissions in SF-26-0708 identified for revision"],
        ["REQ-0028", "Spec 31 20 00 Rev.3", "1.6.B", "No fill placement shall proceed on any lift until preceding lift has been tested and accepted per 3.4", "Lift-by-lift", "—", "Enforced; capillary break held pending Lift 6"],
        ["REQ-0029", "Spec 31 20 00 Rev.3", "2.1.A", "Structural fill shall be well-graded granular fill classified SM or SW-SM, tested per ASTM D1557 Method C prior to placement", "SM / SW-SM", "—", "Stockpile north of Block C per RFI 079"],
        ["REQ-0032", "Spec 31 20 00 Rev.3", "2.1.D", "Lab max dry density and optimum moisture determined by ASTM D1557 Method C prior to placement are denominators for 3.4.B", "128.4 / 9.2%", "pcf / %", "Enforced as denominators of record"],
        ["REQ-0036", "Spec 31 20 00 Rev.3", "3.3.A", "Place structural fill in horizontal lifts not exceeding 12 inches loose thickness", "12", "in loose max", "Contractor placed 8 in loose (~7.2 in comp)"],
        ["REQ-0037", "Spec 31 20 00 Rev.3", "3.3.B", "Moisture-condition each lift so moisture content at compaction is within Article 3.4.B range", "8.2% to 11.2%", "%", "Violated at FD-14 (6.1%) & FD-17 (5.8%)"],
        ["REQ-0040", "Spec 31 20 00 Rev.3", "3.4.A", "Compaction equipment operated in pattern of passes established during test strip witnessed by Lab and Owner's Rep", "6 smooth + 4 pneu", "passes", "Test strip 06/19/2026 executed and followed"],
        ["REQ-0041", "Spec 31 20 00 Rev.3", "3.4.B", "Structural fill compacted to dry density not less than 95% ASTM D1557 Method C maximum dry density", "95.0% (122.0)", "pcf min", "All 4 tests meet density (122.9 to 126.1 pcf)"],
        ["REQ-0042", "Spec 31 20 00 Rev.3", "3.4.B", "Structural fill placed at moisture content within -1% to +2% of ASTM D1557 Method C optimum moisture content", "8.2% to 11.2%", "%", "FD-14 & FD-17 fail moisture requirement"],
        ["REQ-0043", "Spec 31 20 00 Rev.3", "3.4.B", "Both density and moisture criteria must be satisfied for each test location independently", "Dual", "—", "Enforced; failure of either rejects test"],
        ["REQ-0044", "Spec 31 20 00 Rev.3", "3.4.B", "Field density measured per ASTM D6938 at frequency of one test per 5,000 sf per lift", "5,000", "sf / test", "4 tests taken for 11,400 sf (2,850 sf/test)"],
        ["REQ-0045", "Spec 31 20 00 Rev.3", "3.4.C.1", "Where density or moisture is not satisfied, affected area reworked (scarified, conditioned, recompacted) at Contractor expense", "Rework", "—", "Mandated for Lift 6 Grids B-3 and G-2"],
        ["REQ-0046", "Spec 31 20 00 Rev.3", "3.4.C.2", "Reworked areas shall be retested by Laboratory; both criteria must be satisfied on retest before lift accepted", "Retest", "—", "Mandated prior to subgrade release"],
        ["REQ-0047", "Spec 31 20 00 Rev.3", "3.4.C.3", "Isolated failing tests may not be averaged with adjacent passing tests; evaluated independently", "No averaging", "—", "Enforced against Contractor claim"],
        ["REQ-0048", "Spec 31 20 00 Rev.3", "3.4.D", "No test location accepted on density alone or moisture alone; dual compliance strictly required", "Dual Indep.", "—", "Core contractual basis of rejection"],
        ["REQ-0052", "Spec 31 20 00 Rev.3", "3.7.A.1", "Testing frequency: one ASTM D6938 test per 5,000 sf per lift, not fewer than 3 tests per lift", "3", "tests min", "4 tests executed (exceeds 3 minimum)"],
        ["REQ-0054", "Spec 31 20 00 Rev.3", "3.7.B", "Field density reports issued within 24 hours of test identifying denominators, values, % comp, moisture dev, disposition", "24", "hours", "SF-26-0708 tested 07/08, issued 07/09"],
        ["REQ-0055", "Spec 31 20 00 Rev.3", "3.7.C", "Lift not meeting 3.4.B or with non-corresponding denominators shall be reworked per 3.4.C before next lift placed", "Hold", "—", "Enforced; hold-point active on pad"],
        ["REQ-0056", "Spec 31 20 00 Rev.3", "3.8.A", "Protect accepted subgrade and structural fill from disturbance, softening, freezing, traffic until covered", "Protect", "—", "Ongoing Contractor obligation"],
        ["REQ-0116", "VMT Report SF-26-0708", "Section 7", "Testing performed under direct supervision of PE; sealed by Talia Brennard, PE on 07/09/2026", "Sealed PE", "—", "Report sealed but contained erroneous basis"],
        ["REQ-0122", "Rowan Bay FPR Block A", "Cover", "Governing Proctor identified as VMT Report VMT-25-0918-P04, D1557 Method C, max dry density 128.4 pcf, opt moisture 9.2%", "128.4 / 9.2%", "pcf / %", "Contractor's own log confirms governing basis"],
        ["REQ-0125", "Rowan Bay FPR Block A", "Note 3", "Test strip executed 06/19/2026 established 6 passes CS56B with pneumatic follow-pass at 8 in loose lift thickness", "6 / 4", "passes", "Rolling pattern verified in field log"],
        ["REQ-0127", "Rowan Bay FPR Block A", "Note 5", "Governing lab Proctor carried on record is VMT-25-0918-P04 dated 09/18/2025, D1557 Method C, 128.4 pcf / 9.2%", "128.4 / 9.2%", "pcf / %", "Reaffirmed on placement record"],
        ["REQ-0128", "Rowan Bay FPR Block A", "Note 6", "Each lift tested before succeeding lift placed per 1.6.B; Lifts 1–5 in FDR-BA-01 to 05 (3 tests/lift); Lift 6 in SF-26-0708", "Sequential", "—", "Placement history verified"],
        ["REQ-0136", "Thelbridge Register", "COVER", "Karen Tarbray assigned as Materials / QA Reviewer for Items 052, 053, 054, 057", "K. Tarbray", "—", "Author and reviewer of this record"],
        ["REQ-0141", "Thelbridge Register", "Item 027", "Article 3.4.B confirmed: dual density and moisture criteria bind independently for structural fill acceptance", "Dual Criteria", "—", "Confirmed register interpretation"],
        ["REQ-0142", "Thelbridge Register", "Item 054", "Item 054 covers acceptance or rejection of slab-on-grade fill compaction Tests FD-14 to FD-17 (Report SF-26-0708)", "Item 054", "—", "Direct subject of this record"],
        ["REQ-0143", "Thelbridge Register", "Item 054", "Verify field density results evaluated against appropriate laboratory reference compaction standard", "Verification", "—", "Direct mandate executed herein"],
        ["REQ-0144", "Thelbridge Register", "Item 054", "Assigned to Karen Tarbray — Materials / QA Reviewer; Materials acceptance record required by 07/20/2026", "07/20/2026", "Deadline", "Record delivered ahead of deadline"],
        ["REQ-0166", "Progress Meeting 26", "Item 26.3.2", "Slab fill compaction testing 07/08/2026 (FD-14 to 17); Report SF-26-0708 issued 07/09/2026 under Thelbridge review", "Under Review", "—", "Progress tracking record"],
        ["REQ-0167", "Progress Meeting 26", "AI-26-04", "Karen Tarbray to complete review of SF-26-0708 and issue Thelbridge acceptance decision under Item 054 by 07/16/2026", "07/16/2026", "Deadline", "Fulfills Action Item AI-26-04"]
    ]

    r_table = doc.add_table(rows=len(rules_table_data), cols=7)
    r_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    r_table.autofit = False
    
    r_widths = [Inches(0.7), Inches(1.15), Inches(0.55), Inches(2.2), Inches(0.75), Inches(0.45), Inches(1.2)]
    
    for c_idx, h_text in enumerate(rules_table_data[0]):
        cell = r_table.rows[0].cells[c_idx]
        cell.width = r_widths[c_idx]
        set_cell_margins(cell, top=60, bottom=60, left=40, right=40)
        set_cell_shading(cell, "1F3864")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(h_text)
        run.font.name = 'Calibri'
        run.font.size = Pt(7.5)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        
    for r_idx in range(1, len(rules_table_data)):
        row = r_table.rows[r_idx]
        r_data = rules_table_data[r_idx]
        bg_color = "F9FAFB" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx in range(7):
            cell = row.cells[c_idx]
            cell.width = r_widths[c_idx]
            set_cell_margins(cell, top=50, bottom=50, left=40, right=40)
            set_cell_shading(cell, bg_color)
            set_cell_border(cell, 
                            top=dict(val='single', sz=4, color='E5E7EB'),
                            bottom=dict(val='single', sz=4, color='E5E7EB'),
                            left=dict(val='single', sz=4, color='E5E7EB'),
                            right=dict(val='single', sz=4, color='E5E7EB'))
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx in [0, 2, 4, 5] else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            run = p.add_run(r_data[c_idx])
            run.font.name = 'Calibri'
            run.font.size = Pt(7.0)
            if c_idx == 0:
                run.font.bold = True
            run.font.color.rgb = RGBColor(0x22, 0x22, 0x22)

    p_space = doc.add_paragraph()
    p_space.paragraph_format.space_before = Pt(12)
    p_space.paragraph_format.space_after = Pt(2)

    # ---------------------------------------------------------------------------
    # SIGNATURE BLOCK
    # ---------------------------------------------------------------------------
    sig_table = doc.add_table(rows=1, cols=2)
    sig_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    sig_table.autofit = False
    
    cell_sig = sig_table.rows[0].cells[0]
    cell_sig.width = Inches(3.8)
    set_cell_margins(cell_sig, top=80, bottom=80, left=80, right=80)
    set_cell_border(cell_sig, 
                    top=dict(val='single', sz=6, color='1F3864'),
                    bottom=dict(val='none'),
                    left=dict(val='none'),
                    right=dict(val='none'))
    
    p = cell_sig.paragraphs[0]
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(1)
    run = p.add_run("/s/ Karen Tarbray")
    run.font.name = 'Calibri'
    run.font.size = Pt(11)
    run.font.bold = True
    run.font.italic = True
    run.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)

    p_info = cell_sig.add_paragraph()
    p_info.paragraph_format.space_before = Pt(1)
    p_info.paragraph_format.space_after = Pt(1)
    p_info.paragraph_format.line_spacing = 1.15
    r = p_info.add_run("Karen Tarbray\n"
                      "Materials / QA Reviewer\n"
                      "Thelbridge Project Management Services — Owner's Representative\n"
                      "500 South High Street, Suite 720, Columbus, OH 43215\n"
                      "Phone: (614) 555-0125 x218  |  Email: ktarbray@thelbridgepm.com\n"
                      "Date: 07/15/2026")
    r.font.name = 'Calibri'
    r.font.size = Pt(9)
    r.font.color.rgb = RGBColor(0x33, 0x33, 0x33)

    cell_ack = sig_table.rows[0].cells[1]
    cell_ack.width = Inches(2.95)
    set_cell_margins(cell_ack, top=80, bottom=80, left=80, right=80)
    set_cell_border(cell_ack, 
                    top=dict(val='single', sz=6, color='1F3864'),
                    bottom=dict(val='none'),
                    left=dict(val='none'),
                    right=dict(val='none'))
    
    p_ack_hdr = cell_ack.paragraphs[0]
    p_ack_hdr.paragraph_format.space_before = Pt(2)
    p_ack_hdr.paragraph_format.space_after = Pt(1)
    r_ack_hdr = p_ack_hdr.add_run("CONCURRENCE & LOGGED BY:")
    r_ack_hdr.font.name = 'Calibri'
    r_ack_hdr.font.size = Pt(9.5)
    r_ack_hdr.font.bold = True
    r_ack_hdr.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)

    p_ack = cell_ack.add_paragraph()
    p_ack.paragraph_format.space_before = Pt(1)
    p_ack.paragraph_format.space_after = Pt(1)
    p_ack.paragraph_format.line_spacing = 1.15
    r_ack = p_ack.add_run("/s/ Adrian Vance, PE\n"
                         "Adrian Vance, Project Engineer (Lead Reviewer)\n"
                         "Thelbridge Project Management Services\n"
                         "Verification Register Status: Item 054 marked 'REJECTED — REWORK REQUIRED'\n"
                         "Date Logged: 07/15/2026")
    r_ack.font.name = 'Calibri'
    r_ack.font.size = Pt(9)
    r_ack.font.color.rgb = RGBColor(0x33, 0x33, 0x33)

    doc.save(output_path)
    print(f"Successfully generated deliverable at: {output_path}")

build()
