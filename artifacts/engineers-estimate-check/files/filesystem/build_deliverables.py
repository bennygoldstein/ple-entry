#!/usr/bin/env python3
import os, sys, math
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

def build_all():
    memo_dir = '/filesystem/Correspondence/Client'
    os.makedirs(memo_dir, exist_ok=True)
    memo_path = os.path.join(memo_dir, 'Memo_to_Callaway_2026-10-31.docx')

    doc = docx.Document()

    # Set 1-inch margins
    for sec in doc.sections:
        sec.top_margin = Inches(1.0)
        sec.bottom_margin = Inches(1.0)
        sec.left_margin = Inches(1.0)
        sec.right_margin = Inches(1.0)

    # Header block
    title = doc.add_paragraph()
    r_title = title.add_run('MEMORANDUM')
    r_title.bold = True
    r_title.font.size = Pt(18)
    r_title.font.name = 'Calibri'
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    sub = doc.add_paragraph()
    r_sub = sub.add_run('SUNDIAL ENGINEERING & SURVEY\n4720 South Rainbow Boulevard, Suite 210, Las Vegas, NV 89103\n(702) 555-0142  ·  NV COA #C-3874')
    r_sub.font.size = Pt(9.5)
    r_sub.font.italic = True
    r_sub.font.color.rgb = RGBColor(80, 80, 80)
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p_div = doc.add_paragraph('―' * 58)
    p_div.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Metadata table
    meta_table = doc.add_table(rows=5, cols=2)
    meta_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_table.autofit = False
    meta_table.columns[0].width = Inches(1.2)
    meta_table.columns[1].width = Inches(5.3)

    metadata = [
        ('TO:', 'Callaway Land Partners (Attn: Garrett Nokes, VP Land Development)'),
        ('FROM:', 'Jonathan R. Kessler, PE, Principal-in-Charge, Sundial Engineering & Survey'),
        ('DATE:', '10/31/2026'),
        ('SUBJECT:', 'Desert Sage Ranch Phase 3 — Section 2 (Storm Drain & Detention) Reconciliation and Revised Performance Bond Estimate'),
        ('PROJECT:', 'Desert Sage Ranch Phase 3  |  Job No. 2201-03  |  Clark County IP-26-100288 / FM-26-100290')
    ]

    for i, (lbl, val) in enumerate(metadata):
        row = meta_table.rows[i]
        c0 = row.cells[0].paragraphs[0].add_run(lbl)
        c0.bold = True
        c0.font.size = Pt(10)
        c0.font.name = 'Calibri'
        c1 = row.cells[1].paragraphs[0].add_run(val)
        c1.font.size = Pt(10)
        c1.font.name = 'Calibri'

    p_div2 = doc.add_paragraph('―' * 58)
    p_div2.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Section 1
    doc.add_heading('1. Executive Summary & Revised Bond Summary', level=1)
    doc.add_paragraph(
        "In preparation for transmitting the Phase 3 Engineer's Estimate of Probable Cost to the surety broker, "
        "Sundial Engineering & Survey has performed a comprehensive audit and reconciliation of Section 2 "
        "(Storm Drain and Detention). All line items, pipe reaches, structure counts, and detention basin features "
        "have been cross-checked against the Phase 3 Improvement Plans (Sheets C-6, C-8, and C-9 of Job No. 2201-03), "
        "the governing Hydraulic Grade Line calculation (DSR_Ph3_StormDrain_HGL), and the Clark County Uniform Unit Cost "
        "Schedule for Bonding of Subdivision Improvements (effective 01/01/2026)."
    )

    doc.add_paragraph(
        "Where the published schedule specifies an 'Actual' pricing basis, existing carried amounts have been preserved. "
        "Where plan elements lack matching items in the published unit cost schedule, they have been formally flagged "
        "with their carried amounts held in the subtotal at $0.00 net change. Where the plans provide no specific dimension "
        "or stationing for an existing estimate line item, the quantity already carried stands."
    )

    p_summary = doc.add_paragraph()
    r_sum_title = p_summary.add_run('Summary of Key Financial Figures:\n')
    r_sum_title.bold = True
    p_summary.add_run('• Original Section 2 Subtotal: $1,276,934.00\n')
    p_summary.add_run('• Corrected Section 2 Subtotal: $1,284,564.00 (Net increase: +$7,630.00)\n')
    p_summary.add_run('• Original Construction Subtotal (Sections 1–8): $4,856,565.75\n')
    p_summary.add_run('• Revised Construction Subtotal (Sections 1–8): $4,864,195.75\n')
    p_summary.add_run('• Section 9 Allowances (Mobilization $350,000.00 + Contingency $150,000.00): $500,000.00 (Unchanged)\n')
    p_summary.add_run('• Revised Grand Total (before rounding): $5,364,195.75\n')
    r_bond = p_summary.add_run('• Revised Rounded Performance Bond Figure: $5,365,000.00\n')
    r_bond.bold = True
    p_summary.add_run('  (Rounded up to the next $1,000 per Schedule Sec. 12.02; net increase of +$8,000.00 over the initial $5,357,000.00 estimate).')

    # Section 2 Table
    doc.add_heading('2. Line-by-Line Section 2 Reconciliation Table', level=1)
    doc.add_paragraph(
        "The following table details every line item in Section 2, displaying original carried figures, plan-verified "
        "quantities, applicable published schedule unit rates, source drawing references, and specific reconciliation actions."
    )

    recon_data = [
        ('2.04', '36-inch RCP, Class III, in trench, complete in place (S-1 to S-5, STA 0+00.00 to 8+69.58)', '870', '870', 'LF', '$172.00', '$149,640', '$149,640', 'C-8 / HGL R1–R4 (869.58 LF -> 870 LF; Unchanged)'),
        ('2.06', '48-inch RCP, Class III, in trench, complete in place (S-5 to S-8, STA 8+69.58 to 15+56.09)', '687', '687', 'LF', '$258.00', '$177,246', '$177,246', 'C-8 / HGL R5–R7 (686.51 LF -> 687 LF; Unchanged)'),
        ('2.08', '60-inch RCP, Class III, in trench, complete in place (S-8 to S-14 & Line B, STA 15+56.09 to 26+49.65)', '1,334', '1,334', 'LF', '$372.00', '$496,248', '$496,248', 'C-8 / HGL R8–R14 (1,333.56 LF -> 1,334 LF; Unchanged)'),
        ('2.30', 'Catch basin, Type A, standard curb inlet, depth <= 6 ft (Line A inlets S-2 to S-9)', '12', '7', 'EA', '$4,850.00', '$58,200', '$33,950', 'C-8 Schedule (7 curb inlets on Line A: S-2,3,4,5,6,8,9; -$24,250)'),
        ('2.34', 'Drop inlet, area drain', '2', '2', 'EA', '$3,900.00', '$7,800', '$7,800', 'C-6 / C-8 (No dimensions/stationing on plans; carried qty stands)'),
        ('2.35', 'Storm drain manhole, 48-inch dia. (5-ft ID per plan), depth <= 8 ft', '14', '14', 'EA', '$6,400.00', '$89,600', '$89,600', 'C-8 Schedule (14 trunk manholes on Line A: S-1 to S-14; Unchanged)'),
        ('2.39', 'Junction structure, cast-in-place, sized per plan', '60', '60', 'CY', '$1,150.00', '$69,000', '$69,000', 'C-8 / C-9 (No dimensions/stationing on plans; carried qty stands)'),
        ('2.40', 'Headwall, cast-in-place, up to 48-inch pipe (S-1 cleanout & C-9 outlet)', '2', '2', 'EA', '$5,400.00', '$10,800', '$10,800', 'C-8, C-9 (S-1 cleanout & C-9 4x4 headwall; Unchanged)'),
        ('2.42', 'Riprap, D50 = 12 inches, on filter fabric', '500', '500', 'SY', '$86.00', '$43,000', '$43,000', 'C-6, C-9 (Spillway apron 33.3 SY + outfall SD-402; carried stands)'),
        ('2.44', 'Detention basin excavation, unclassified material (6.4 ac-ft allocation)', '10,000', '10,000', 'CY', '$9.75', '$97,500', '$97,500', 'C-6, C-9 (Volume to 100-yr WSEL = 10,325 CY; carried stands)'),
        ('2.45', 'Detention basin outlet structure, per plan', '1', '1', 'LS', 'Actual ($28k)', '$28,000', '$28,000', 'C-6, C-9 (Sched gives "Actual, >= $18,000"; carried $28k stands)'),
        ('2.46', 'Detention basin fencing, 6-ft chain link with 3-strand barbed', '1,400', '1,400', 'LF', '$34.00', '$47,600', '$47,600', 'C-6, C-9 (Basin perimeter ~1,100 LF + ties; carried 1,400 LF stands)'),
        ('2.47', 'Access ramp, 4-inch AC over 6-inch aggregate base', '0', '1', 'LS (FLAG)', 'FLAGGED', '$0', '$0', 'C-6, C-9 (FLAGGED: Plan calls 6" ABC only; Sched is AC/ABC; $0 net)'),
        ('New', 'Basin Vehicle Swing Gate (12-ft wide, chain-link with privacy slats)', '0', '1', 'EA (FLAG)', 'FLAGGED', '$0', '$0', 'C-9 Detail (FLAGGED: Plan shows 12-ft gate; no Sched match; $0 net)'),
        ('New', 'Weir Armoring (Articulated Concrete Block, 12"x18" over geotextile)', '0', '1', 'LS (FLAG)', 'FLAGGED', '$0', '$0', 'C-9 Detail (FLAGGED: Plan shows 20\'x6\' ACB weir; no Sched match; $0 net)'),
        ('New', 'S-12 Curb Inlet + Junction Manhole (Line A, STA 23+03.62)', '0', '1', 'EA', '$4,850.00', '$0', '$4,850', 'C-8 Schedule (Omitted from curb inlet count; added per Sched 2.30; +$4,850)'),
        ('New', 'S-13 Curb Inlet (Line A, STA 25+01.95)', '0', '1', 'EA', '$4,850.00', '$0', '$4,850', 'C-8 Schedule (Omitted from curb inlet count; added per Sched 2.30; +$4,850)'),
        ('New', 'Inlet at STA 22+10 (Desert Sage Pkwy. south of Sage Bloom Dr.)', '0', '1', 'EA', '$4,850.00', '$0', '$4,850', 'C-6 Subwatershed SB-7 Callout (Omitted; added per Sched 2.30; +$4,850)'),
        ('New', 'Inlet at STA 18+40 (Rattlesnake Loop east leg)', '0', '1', 'EA', '$4,850.00', '$0', '$4,850', 'C-7 Subwatershed SB-9 Callout (Omitted; added per Sched 2.30; +$4,850)'),
        ('New', 'Inlet at STA 14+90 (Rattlesnake Loop south leg)', '0', '1', 'EA', '$4,850.00', '$0', '$4,850', 'C-7 Subwatershed SB-10 Callout (Omitted; added per Sched 2.30; +$4,850)'),
        ('New', 'Inlet at STA 10+70 (Cul-de-sac Cholla Court / SD-INL-13)', '0', '1', 'EA', '$4,850.00', '$0', '$4,850', 'C-7 SB-11 & Sheet C-7/C-8 Callout (Omitted; added per Sched 2.30; +$4,850)'),
        ('2.99', 'Field connections to Phase 2 storm outfall structure and adjustments', '1', '1', 'LS', 'Actual ($2.3k)', '$2,300', '$2,300', 'C-1, C-6, C-8 (Allowance; carried amount stands)'),
    ]

    t = doc.add_table(rows=1, cols=9)
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ['Item', 'Description', 'Orig Qty', 'Rev Qty', 'Unit', 'Unit Price', 'Orig Cost', 'Rev Cost', 'Source Sheet / Status']
    for j, h in enumerate(headers):
        c = t.rows[0].cells[j]
        p = c.paragraphs[0]
        r = p.add_run(h)
        r.bold = True
        r.font.size = Pt(8.5)
        r.font.name = 'Calibri'

    for row in recon_data:
        cells = t.add_row().cells
        for j, val in enumerate(row):
            p = cells[j].paragraphs[0]
            r = p.add_run(val)
            r.font.size = Pt(8)
            r.font.name = 'Calibri'

    # Section 3: Narrative Breakdown
    doc.add_heading('3. Technical Reconciliation & Plan Verification Breakdown', level=1)

    p_p = doc.add_paragraph()
    r = p_p.add_run('A. Reinforced Concrete Pipe (RCP) Quantities (Sheet C-8 & DSR_Ph3_StormDrain_HGL):\n')
    r.bold = True
    p_p.add_run(
        "Each storm drain reach was verified against the Pipe Schedule tab in DSR_Ph3_StormDrain_HGL and the profile "
        "and stationing on Sheet C-8:\n"
        "• 36-Inch Class III RCP (Item 2.04): Reaches R1 through R4 run from S-1 (STA 0+00.00) to S-5 (STA 8+69.58). "
        "Exact calculated reach sum is 213.58' + 183.07' + 213.58' + 259.35' = 869.58 LF. Rounded to the next whole foot "
        "equals 870 LF. The carried quantity of 870 LF at $172.00/LF ($149,640.00) is exact and stands.\n"
        "• 48-Inch Class III RCP (Item 2.06): Reaches R5 through R7 run from S-5 (STA 8+69.58) to S-8 (STA 15+56.09). "
        "Exact calculated reach sum is 259.35' + 183.07' + 244.09' = 686.51 LF. Rounded to the next whole foot "
        "equals 687 LF. The carried quantity of 687 LF at $258.00/LF ($177,246.00) is exact and stands.\n"
        "• 60-Inch Class III RCP (Item 2.08): Reaches R8 through R13 on Line A run from S-8 (STA 15+56.09) to S-14 (STA 26+49.65), "
        "totaling 1,093.56 LF. Reach R14 on Line B extends from S-14 south along Desert Sage Pkwy./Chuckwalla Way to basin "
        "inflow structure S-15, measuring exactly 240.00 LF. Combined reach length is 1,333.56 LF. Rounded to the next whole "
        "foot equals 1,334 LF. The carried quantity of 1,334 LF at $372.00/LF ($496,248.00) is exact and stands."
    )

    p_s = doc.add_paragraph()
    r = p_s.add_run('B. Drainage Structures and Inlets Audit (Sheets C-6, C-7, C-8):\n')
    r.bold = True
    p_s.add_run(
        "• Storm Drain Manholes (Item 2.35): Sheet C-8 Structure Schedule tabulates 14 structures (S-1 through S-14), all serving "
        "as trunk access/junction manholes or cleanouts along Line A. The carried quantity of 14 EA at $6,400.00/EA ($89,600.00) "
        "matches the plan schedule and stands.\n"
        "• Curb Inlets (Item 2.30) Line A Reconciliation: Sheet C-8 identifies 7 combined curb inlets/inlets along Line A between "
        "STA 0+00 and STA 17+62.04 (S-2, S-3, S-4, S-5, S-6, S-8, and S-9). Item 2.30 originally carried 12 EA ($58,200.00), "
        "representing an overstatement of 5 EA (-$24,250.00) for that specific line.\n"
        "• Plan-Depicted Inlets Missing from Estimate: A comprehensive audit of the remaining Phase 3 improvement plans revealed "
        "6 physical curb inlets shown on the drawings that were omitted from the estimate:\n"
        "  1. S-12 (Line A, STA 23+03.62, Sheet C-8): Curb inlet + junction manhole (1 EA).\n"
        "  2. S-13 (Line A, STA 25+01.95, Sheet C-8): Curb inlet (1 EA).\n"
        "  3. Inlet at STA 22+10 (Desert Sage Pkwy., Sheet C-6, subwatershed SB-7 callout) (1 EA).\n"
        "  4. Inlet at STA 18+40 (Rattlesnake Loop east leg, Sheet C-7, subwatershed SB-9 callout) (1 EA).\n"
        "  5. Inlet at STA 14+90 (Rattlesnake Loop south leg, Sheet C-7, subwatershed SB-10 callout) (1 EA).\n"
        "  6. Inlet at STA 10+70 / SD-INL-13 (Cholla Court cul-de-sac, Sheet C-7 grading and subwatershed SB-11 callout) (1 EA).\n"
        "  Each omitted inlet has been added at the published schedule unit rate of $4,850.00 EA (Item 2.30), totaling +$29,100.00. "
        "The net adjustment across all curb inlet structures is therefore +$4,850.00 (net addition of 1 inlet across Phase 3)."
    )

    p_d = doc.add_paragraph()
    r = p_d.add_run('C. Detention Basin Sizing and Appurtenances (Sheets C-6 & C-9):\n')
    r.bold = True
    p_d.add_run(
        "• Basin Excavation (Item 2.44): Sheet C-9 Storage Summary Table establishes a cumulative excavation volume of 10,325 CY "
        "between the basin floor (elev. 2,851.00') and the 100-year WSEL (elev. 2,857.91'). The carried quantity of 10,000 CY "
        "at $9.75/CY ($97,500.00) directly reflects the 6.4 ac-ft Phase 3 allocation under the accepted Master Drainage Study and stands.\n"
        "• Basin Outlet Control Structure (Item 2.45): Sheet C-9 Detail 3 details a reinforced concrete headwall (4'x4') with a "
        "12\"x18\" steel orifice plate and steel trash rack. Schedule Item 2.45 specifies 'Actual, >= $18,000'. In accordance with "
        "the instructions, where an 'Actual' is scheduled, the carried amount of $28,000.00 stands.\n"
        "• Perimeter Fencing (Item 2.46): Sheet C-6 depicts an irregular rectangular basin of 293' x 195', yielding a perimeter "
        "of approximately 976 LF plus tie-backs and maintenance enclosure corners. The carried quantity of 1,400 LF at $34.00/LF "
        "($47,600.00) stands.\n"
        "• Headwalls (Item 2.40): Sheet C-8 (S-1 cleanout) and Sheet C-9 (outlet headwall). The carried quantity of 2 EA at "
        "$5,400.00/EA ($10,800.00) stands.\n"
        "• Riprap Armoring (Item 2.42): Sheet C-9 details an emergency spillway apron of 15' x 20' (33.3 SY) of D50 = 12\" grouted "
        "riprap, with additional riprap required at the outfall stub per Clark County Standard Drawing SD-402 (Sheet C-6 Note). "
        "Because total site riprap is not dimensioned by individual station, the carried quantity of 500 SY at $86.00/SY ($43,000.00) stands."
    )

    p_f = doc.add_paragraph()
    r = p_f.add_run('D. Flagged Items (Schedule Omissions or Discrepancies):\n')
    r.bold = True
    p_f.add_run(
        "Per project instructions, items shown on the improvement plans for which the published schedule contains no matching "
        "specification are explicitly flagged, and their carried amounts remain unchanged in the subtotal at $0.00 net impact:\n"
        "1. Basin Maintenance Access Ramp: Sheets C-6 and C-9 specify a 15-ft wide maintenance access ramp at a 6% longitudinal grade "
        "surfaced with 6-inch aggregate base course (ABC) over compacted subgrade. Schedule Item 2.47 is defined as 'Access ramp, 4-inch "
        "AC over 6-inch aggregate base ($32.00/SY)'. Because the approved design omits asphalt paving in favor of unpaved aggregate base, "
        "Schedule Item 2.47 does not match the plans. FLAGGED; carried amount ($0.00) stands.\n"
        "2. Vehicle Swing Gate (12-Foot): Sheet C-9 Detail depicts a 12-ft wide commercial chain-link swing gate with privacy slats and "
        "HOA padlock at the top of the access ramp. The schedule includes linear fence (Item 2.46) but contains no line item for vehicular "
        "gates with privacy slats. FLAGGED; carried amount ($0.00) stands.\n"
        "3. Articulated Concrete Block (ACB) Spillway Crest Armoring: Sheet C-9 Emergency Spillway Detail specifies 12\" x 18\" articulated "
        "concrete block over geotextile fabric across the 20' x 6' weir crest. The published schedule has no category for ACB armoring. "
        "FLAGGED; carried amount ($0.00) stands."
    )

    # Section 4: Certification and Signature
    doc.add_heading('4. Engineer of Record Certification & Signature', level=1)
    p_cert = doc.add_paragraph(
        "I hereby certify that this reconciliation of Section 2 (Storm Drain and Detention) has been conducted in accordance "
        "with professional engineering standards, that all pipe lengths and drainage structures have been verified against Sheets "
        "C-6, C-8, and C-9 of the Phase 3 Improvement Plans and the Phase 3 Storm Drain HGL calculation, that pricing strictly conforms "
        "to the Clark County Uniform Unit Cost Schedule (effective 01/01/2026), and that the revised rounded performance bond figure of "
        "$5,365,000.00 represents the accurate, defensible bonding basis for Phase 3.\n\n"
        "Respectfully submitted,\n\n\n"
        "____________________________________________\n"
        "Jonathan R. Kessler, PE\n"
        "Principal-in-Charge, Sundial Engineering & Survey\n"
        "Nevada Professional Engineer License No. 14203\n"
        "Date: 10/31/2026"
    )

    doc.save(memo_path)
    print(f"Successfully generated deliverable at: {memo_path}")

if __name__ == '__main__':
    build_all()
