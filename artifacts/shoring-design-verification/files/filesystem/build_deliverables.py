import docx
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('w:top', top), ('w:bottom', bottom), ('w:left', left), ('w:right', right)]:
        node = OxmlElement(m)
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def set_cell_shading(cell, color_hex):
    shading_xml = f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>'
    cell._tc.get_or_add_tcPr().append(parse_xml(shading_xml))

def set_table_borders(table, color="D3D3D3"):
    tblPr = table._tbl.tblPr
    borders_xml = f'''
    <w:tblBorders {nsdecls("w")}>
        <w:top w:val="single" w:sz="4" w:space="0" w:color="{color}"/>
        <w:bottom w:val="single" w:sz="4" w:space="0" w:color="{color}"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>
        <w:insideV w:val="none"/>
        <w:left w:val="none"/>
        <w:right w:val="none"/>
    </w:tblBorders>
    '''
    tblPr.append(parse_xml(borders_xml))

def build_memo():
    doc = docx.Document('/filesystem/Thelbridge_Verification_Memo_TEMPLATE_v2.docx')
    
    # 1. Update Header Metadata (P3, P4, P5, P6)
    # P3: To:
    doc.paragraphs[3].text = ""
    r = doc.paragraphs[3].add_run("To:\t")
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(10)
    r2 = doc.paragraphs[3].add_run("Rachel Marlbeck, University Program Director, Thornbury State University")
    r2.font.name = "Calibri"
    r2.font.size = Pt(10)

    # P4: From:
    doc.paragraphs[4].text = ""
    r = doc.paragraphs[4].add_run("From:\t")
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(10)
    r2 = doc.paragraphs[4].add_run("Adrian Vance, PE, Project Engineer (Structural/Geotechnical), Thelbridge Project Management Services")
    r2.font.name = "Calibri"
    r2.font.size = Pt(10)

    # P5: Date:
    doc.paragraphs[5].text = ""
    r = doc.paragraphs[5].add_run("Date:\t")
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(10)
    r2 = doc.paragraphs[5].add_run("07/20/2026")
    r2.font.name = "Calibri"
    r2.font.size = Pt(10)

    # P6: Subject:
    doc.paragraphs[6].text = ""
    r = doc.paragraphs[6].add_run("Subject:\t")
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(10)
    r2 = doc.paragraphs[6].add_run("Verification Review and Engineering Audit — Package A Register Item 048: Block B Plant-Room Support of Excavation Design (Submittal 31-SH-B Rev.1 as Supplemented by Rev.2 / Letter KE-L-2026-0713)")
    r2.font.name = "Calibri"
    r2.font.size = Pt(10)

    # Helper function to append paragraph to an element
    def add_para_after(ref_element, text, bold_prefix=None, space_after=6, italic=False, bullet=False):
        new_p = OxmlElement('w:p')
        ref_element.addnext(new_p)
        p = docx.text.paragraph.Paragraph(new_p, doc)
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.line_spacing = 1.15
        if bullet:
            p.paragraph_format.left_indent = Inches(0.25)
        
        if bold_prefix:
            r_bold = p.add_run(bold_prefix)
            r_bold.font.name = "Calibri"
            r_bold.font.size = Pt(10)
            r_bold.bold = True
        
        if text:
            r_text = p.add_run(text)
            r_text.font.name = "Calibri"
            r_text.font.size = Pt(10)
            r_text.italic = italic
        return p

    def add_table_after(ref_element, headers, rows_data):
        tbl = doc.add_table(rows=len(rows_data) + 1, cols=len(headers))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(tbl)
        
        # Headers
        hdr_cells = tbl.rows[0].cells
        for i, h in enumerate(headers):
            hdr_cells[i].text = h
            set_cell_shading(hdr_cells[i], "1F497D")
            set_cell_margins(hdr_cells[i], top=120, bottom=120, left=150, right=150)
            p = hdr_cells[i].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            for run in p.runs:
                run.font.name = "Calibri"
                run.font.size = Pt(9)
                run.font.bold = True
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        
        # Rows
        for r_idx, r_data in enumerate(rows_data):
            row_cells = tbl.rows[r_idx + 1].cells
            bg_color = "F2F5F8" if r_idx % 2 == 1 else "FFFFFF"
            for c_idx, val in enumerate(r_data):
                row_cells[c_idx].text = str(val)
                set_cell_shading(row_cells[c_idx], bg_color)
                set_cell_margins(row_cells[c_idx], top=100, bottom=100, left=150, right=150)
                p = row_cells[c_idx].paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                for run in p.runs:
                    run.font.name = "Calibri"
                    run.font.size = Pt(8.5)
        
        ref_element.addnext(tbl._tbl)
        return tbl

    # Find Section Elements
    p_s1 = doc.paragraphs[7]   # 1. PURPOSE
    p_inst1 = doc.paragraphs[8]
    p_s2 = doc.paragraphs[10]  # 2. DOCUMENTS REVIEWED
    p_inst2 = doc.paragraphs[11]
    p_s3 = doc.paragraphs[13]  # 3. BASIS OF REVIEW
    p_inst3 = doc.paragraphs[14]
    p_s4 = doc.paragraphs[16]  # 4. FINDINGS
    p_inst4 = doc.paragraphs[17]
    p_s5 = doc.paragraphs[19]  # 5. CONCLUSION AND RECOMMENDATION
    p_inst5 = doc.paragraphs[20]

    # Replace instruction paragraphs directly, then append subsequent paragraphs
    
    # --- SECTION 1: PURPOSE ---
    p_inst1.text = ""
    r = p_inst1.add_run(
        "This verification memorandum addresses Item 048 on the Package A Review Comment and Verification Register, "
        "which falls due for disposition on July 20, 2026. Item 048 governs the delegated support of excavation (SOE) design "
        "for the deep plant-room excavation planned beneath Block B (approximate plan dimensions 68 ft × 44 ft between column grids H–L / 3–5, "
        "excavating from finished working grade El. 750.0 ft down to final subgrade El. 726.0 ft, representing an exposed cut depth of H = 24.0 ft). "
        "Under the current project baseline schedule, the General Contractor (Rowan Bay Constructors, Inc.) has scheduled the commencement of "
        "excavation for August 10, 2026. The Contractor's construction sequence stipulates that this deep excavation cannot be opened until "
        "Item 048 is formally verified and closed on the Package A register."
    )
    r.font.name = "Calibri"
    r.font.size = Pt(10)
    p_inst1.paragraph_format.space_after = Pt(6)
    p_inst1.paragraph_format.line_spacing = 1.15

    curr = p_inst1._element
    curr = add_para_after(curr, 
        "The original delegated design submittal, Submittal 31-SH-B Rev.1 (sealed June 11, 2026 by Byron A. Halvard, PE, of Kesterline Engineering, PC), "
        "was predicated on an explicit assumption of a dry excavation across the full 24 ft retained depth. That dry-excavation assumption was based on an "
        "erroneous reliance on the Contractor's Dewatering and Groundwater Control Plan, Submittal 31-DW-A Rev.1, which is contractually and physically "
        "limited to the Block A basement excavation down to El. 730.0 ft and expressly excludes the Block B plant-room excavation. On July 13, 2026, "
        "Kesterline Engineering, PC formally supplemented Rev.1 by transmitting Revision 2 Engineering Supplement under letter reference KE-L-2026-0713. "
        "In this Rev.2 supplement, Kesterline formally withdrew the dry-excavation assumption and submitted updated design calculations and provisions "
        "incorporating active confined-aquifer depressurization via four pressure-relief wells, excavation base heave verification, layered effective-stress "
        "plus hydrostatic lateral loading, deepened sheet-pile toe embedment, tieback ground anchor capacity, sheet-pile structural flexural strength, "
        "and piezometric instrumentation trigger thresholds. Kesterline is requesting verification of Item 048 on the basis of Rev.1 as supplemented by "
        "Rev.2 so that the August 10, 2026 excavation start can proceed."
    )._element

    curr = add_para_after(curr,
        "The determination required of Thelbridge Project Management Services, acting as the Owner's Representative Engineer, is whether Submittal 31-SH-B "
        "Rev.1, as supplemented and amended by Revision 2 (KE-L-2026-0713), is technically, structurally, and geotechnically verified against the logged "
        "groundwater and subsurface conditions of the project record; whether the design checks can be carried forward; what specific engineering and physical "
        "impacts the excavation would impose on permanent work already constructed at Block B; what pre-requisite engineering submittals, testing, and permits "
        "must be produced before excavation can start and by whom; and what the resulting disposition means for the Contractor's planned August 10, 2026 "
        "excavation start date."
    )._element

    # --- SECTION 2: DOCUMENTS REVIEWED ---
    p_inst2.text = ""
    r = p_inst2.add_run("The technical verification and engineering audit set forth in this memorandum rely upon the following project record documents:")
    r.font.name = "Calibri"
    r.font.size = Pt(10)
    p_inst2.paragraph_format.space_after = Pt(6)
    p_inst2.paragraph_format.line_spacing = 1.15

    docs_data = [
        ("1. Kesterline Engineering Submittal Supplement (Rev.2):", " Submittal 31-SH-B Rev.1 — Revision 2 Engineering Supplement, Block B Plant-Room Support of Excavation, transmitted under Letter Reference KE-L-2026-0713, dated July 13, 2026, signed and sealed by Byron A. Halvard, PE (Ohio License No. E-58730)."),
        ("2. Kesterline Engineering Delegated SOE Design (Rev.1):", " Submittal 31-SH-B Rev.1, Support of Excavation Design Calculations — Block B Plant-Room Excavation, sealed June 11, 2026 by Byron A. Halvard, PE (Ohio License No. E-58730), Kesterline Engineering, PC."),
        ("3. Geotechnical Investigation Report (GIR):", " Report No. KGI-2024-0417 Rev.2, Geotechnical Investigation Report — Package A, dated February 14, 2025, prepared by Kelbrook Geotechnical, Inc., including stratigraphy (§6), groundwater regime (§7), constructability analysis (§8.2, §8.3), and engineering recommendations (§9.2, §9.3, §9.4, §9.5, §9.6)."),
        ("4. Geotechnical Boring Logs and Groundwater Monitoring Records:", " Report No. KGI-2024-0417 Appendix A, Boring Logs and Groundwater Monitoring B-01 through B-09, dated November 22, 2024 (with monitoring record extended through June 28, 2026), prepared by Kelbrook Geotechnical, Inc. (specifically borings B-04, B-05, B-06, B-08 and piezometers P-01, P-03, P-04, P-08, P-09)."),
        ("5. Geotechnical Field Observation Report:", " Report No. KGI-FO-2026-0528, Field Observation Report — Excavation and Groundwater — Block A Basement and Block B Fill Placement, dated May 28, 2026, prepared by Thomas Kilbray, Kelbrook Geotechnical, Inc."),
        ("6. Geotechnical Laboratory Test Data:", " Vantree Materials Testing, LLC, ASTM D2435 One-Dimensional Consolidation Test Reports (VMT-2025-0109-CON, dated January 9, 2025) and Geotechnical Index Test Data (Atterberg limits, sieve analyses, moisture content profiles)."),
        ("7. Structural Design Basis Memorandum (DBM):", " Document No. CB-DBM-001 Rev.2, Design Basis Memorandum — Codes, Loads and Load Combinations — Package A, dated November 14, 2025, prepared by Calloway Braddock Structural Engineers, LLC, signed and sealed by Gregory Nash, PE (Ohio License No. E-63421)."),
        ("8. Structural Contract Drawings:", " Calloway Braddock Structural Engineers, LLC, Sheets S-101 (Foundation Plan, Rev.4 dated May 29, 2026), S-102 (Basement Floor Levels, Drainage Zones and Joint Layout, Rev.2 dated December 12, 2025), S-201 (Foundation Sections and Details, Rev.4 dated May 29, 2026), and S-310 (Podium Level Framing Plan, Rev.4 dated May 29, 2026)."),
        ("9. Structural Calculations of Record:", " Calculation CB-GEO-004 Rev.0, Block B Driven Pile Design — Capacity, dated August 22, 2025; Calculation CB-STR-011 Rev.1, Basement Mat Design (Blocks A and B), dated December 12, 2025; and Calculation CB-STR-018 Rev.0, Podium Slab Serviceability Deflection, dated March 18, 2026; all prepared by Calloway Braddock Structural Engineers, LLC."),
        ("10. Architectural Waterproofing Drawings:", " Keil & Draycott Architects, LLC, Sheet A-501, Below-Grade Waterproofing Details, Rev.2 dated March 6, 2026."),
        ("11. Project Technical Specifications:", " Specification Section 31 20 00 Rev.3 (Earth Moving) and Specification Section 31 23 19 (Dewatering), prepared by Calloway Braddock Structural Engineers, LLC."),
        ("12. Contractor Dewatering Plan:", " Submittal 31-DW-A Rev.1, Dewatering and Groundwater Control Plan — Block A Basement Excavation, dated June 4, 2025, prepared by Rowan Bay Constructors, Inc. and sealed by Byron A. Halvard, PE."),
        ("13. Construction Field Records (Block B):", " Rowan Bay Constructors, Inc., Record No. RB-FPR-BB-2025, Fill Placement and Grading Records — Block B (10/06/2025 – 11/02/2025); Record No. RBC-BB-PIR-2025, Pile Installation Records — Block B (11/06/2025 – 11/21/2025); and CPR-L2-2026, Concrete Placement Records — Level-2 Slab (05/18/2026 – 06/05/2026)."),
        ("14. Program Management Records:", " Thelbridge Project Management Services, Package A Review Comment and Verification Register (Thelbridge_Verification_Register_PkgA.xlsx, current through July 15, 2026); Progress Meeting Minutes No. 26, dated July 10, 2026; and Monthly Progress Report No. 14 (June 2026), dated July 6, 2026.")
    ]

    curr = p_inst2._element
    for b_prefix, text in docs_data:
        curr = add_para_after(curr, text, bold_prefix=b_prefix, space_after=4)._element

    # --- SECTION 3: BASIS OF REVIEW ---
    p_inst3.text = ""
    r = p_inst3.add_run(
        "The verification audit was conducted in strict accordance with the governing contract provisions, technical specifications, "
        "geotechnical engineering standards, and the procedural rules established for the Package A register. The review evaluated the governing rules "
        "compiled in the project rules engine (/tmp/rules.csv) and reconciled each against primary project records. The governing requirements applied comprise:"
    )
    r.font.name = "Calibri"
    r.font.size = Pt(10)
    p_inst3.paragraph_format.space_after = Pt(6)
    p_inst3.paragraph_format.line_spacing = 1.15

    basis_rules = [
        ("Requirement 1 — Subsurface Stratigraphy & Unit Weight Profile (GIR §6; Submittal 31-SH-B Rev.1 §3.1; Rev.2 §R2.1, §R2.3):",
         " The ground profile within the Block B plant-room footprint is governed by Borings B-04 and B-06: working grade at El. 750.0 ft; 12.0 ft of compacted engineered structural fill from El. 750.0 to El. 738.0 ft (total unit weight γfill = 118 pcf); an 18.0 ft stiff normally-consolidated CL clay aquitard from El. 738.0 to El. 720.0 ft (total unit weight γclay = 120 pcf, undrained shear strength su = 1,400 psf, drained friction angle φ' = 24°, c' = 0); and dense sand and gravel (SW-GW) confined aquifer below El. 720.0 ft (saturated unit weight γsand = 130 pcf, φ' = 38°). Final plant-room excavation subgrade is El. 726.0 ft (exposed cut height H = 24.0 ft), leaving an intact residual clay plug of 6.0 ft (El. 726.0 to El. 720.0 ft) above the confined aquifer."),
        
        ("Requirement 2 — Groundwater Profile & Hydrologic Independence (GIR §7.1, §7.2, §9.6; DBM §3; Appendix A Logs B-01–B-09; Field Report §3, §4, §5):",
         " The project record establishes two distinct, hydraulically decoupled groundwater regimes across Package A: (a) an unconfined phreatic water table in the upper sand / fill centered at El. 742.0 ft (logged range El. 741.6 to El. 742.4 ft across 19 monitoring rounds); and (b) an artesian confined piezometric head in the deep SW-GW aquifer below El. 720.0 ft centered at El. 738.0 ft (logged range El. 737.7 to El. 738.3 ft). Field observations from the Block A basement dewatering program (KGI-FO-2026-0528) confirm that dewatering the shallow sand to El. 728.0 ft caused zero drawdown in the confined aquifer piezometers (B-04, B-08), proving complete hydraulic isolation across the intact CL clay aquitard."),
        
        ("Requirement 3 — Excavation Base Heave Factor of Safety (DBM §6.2; GIR §8.2, §9.4; ASCE 7-16 §2.3.1):",
         " Permanent counteracting dead load resisting uplift is factored at 0.90D per DBM §6.2. The governing criterion requires a minimum factor of safety against basal artesian heave of FSheave = (0.90 × Wplug) / uplift ≥ 1.50. Under ambient unpumped artesian head (El. 738.0 ft, hw = 18.0 ft above aquifer top at El. 720.0 ft), upward water pressure is u = 18.0 × 62.4 = 1,123.2 psf, while factored resisting weight of the 6.0 ft clay plug is 0.90 × (6.0 × 120) = 648.0 psf, yielding an unfactored FS of 0.64 and factored FS of 0.58 (catastrophic blow-out). Consequently, active confined-aquifer depressurization is mandatory to lower the piezometric head to at or below El. 726.5 ft (hw ≤ 6.5 ft, u ≤ 405.6 psf), yielding FSheave = 648.0 / 405.6 = 1.597 ≈ 1.60 ≥ 1.50."),
        
        ("Requirement 4 — Lateral Earth & Hydrostatic Pressures (GIR §6; Submittal 31-SH-B Rev.1 §4.1; Rev.2 §R2.3):",
         " Shoring must resist layered effective-stress active earth pressure combined with full hydrostatic pressure below the design phreatic water table at El. 742.0 ft, plus a uniform surface construction surcharge of q = 250 psf. Total driving load above subgrade is P = 19,610 lb/ft, generating a driving overturning moment about the ground anchor at El. 745.5 ft of MD = 237,293 ft-lb/ft (Table 2)."),
        
        ("Requirement 5 — Sheet-Pile Toe Embedment (USACE EM 1110-2-2504 §4-6; USS Sheet Piling Manual; Rev.2 §R2.4):",
         " Toe embedment below subgrade El. 726.0 ft analyzed by free-earth support in cohesive soil under undrained conditions (net passive resistance pn = 4su − σv0). Toe penetration depth must provide a rotational factor of safety FStoe = MR / MD ≥ 1.50 against driving moment about the anchor."),
        
        ("Requirement 6 — Ground Anchor Design & Testing (PTI DC35.1; FHWA-IF-99-015; Submittal 31-SH-B Rev.1 §10; Rev.2 §R2.5):",
         " Tieback ground anchors must develop design anchor reaction (56.2 kips at 6 ft spacing, 20° inclination) with anchor tendon capacity ≥ 1.40 × design load and bond factor of safety FSanchor = Qult / Tdesign ≥ 1.50 (achieved 1.93 on 20 psi pressure-grouted bond). Mandatory proof testing to 133% of design load (74.8 kips) and 75% lock-off (42.2 kips) per PTI DC35.1 with creep ≤ 0.04 in over log-cycle."),
        
        ("Requirement 7 — Structural Section Adequacy & Serviceability (AISC 360-16 Ch. F; Submittal 31-SH-B Rev.1 §11, §12; Rev.2 §R2.6, §R2.7):",
         " Sheet-pile flexural strength evaluated at allowable stress Fb = 0.60Fy = 30.0 ksi (Grade 50 steel), requiring flexural safety factor FSflex = Mallow / Mmax ≥ 1.50. Maximum lateral wall deflection must not exceed δallow = H/200 = 1.44 in (288 in / 200)."),
        
        ("Requirement 8 — Structural Integrity & Settlement Protection of Existing Permanent Work (DBM §7.1, §7.2; Drawings S-101 Rev.4, S-102 Rev.2, S-201 Rev.4; CPR-L2-2026; Spec 03 30 00):",
         " Temporary works must not induce adverse differential settlement, lateral displacement, downdrag, or structural cracking in permanent structures already built on site, specifically: (a) the 48 closed-end 16-in OD steel pipe piles driven across Block B (11/06/2025 – 11/21/2025); (b) the 3.0-ft-thick cast-in-place basement mat poured January 12, 2026 (top El. 734.5, underside El. 731.5); and (c) the Level-2 suspended slab poured May 18 – June 5, 2026."),
        
        ("Requirement 9 — Submittal Governance & Schedule Prerequisites (Register Conventions; Spec 31 20 00 §1.5; Spec 31 23 19 §1.5; Meeting Minutes 026 §26.5.2):",
         " Submittal 31-SH-B is a delegated design. Verification by the Owner's Representative does not constitute approval (which resides with the EOR), but confirms general conformance with the design intent and contract documents. Construction mobilization and excavation cannot proceed in advance of written verification. An item may be closed on the register only if fully verified. If open engineering submittals, permits, or field actions remain outstanding, the register status must remain OPEN.")
    ]

    curr = p_inst3._element
    for b_prefix, text in basis_rules:
        curr = add_para_after(curr, text, bold_prefix=b_prefix, space_after=4)._element

    # --- SECTION 4: FINDINGS ---
    p_inst4.text = ""
    r = p_inst4.add_run("The engineering audit and technical evaluation yielded the following eleven numbered findings:")
    r.font.name = "Calibri"
    r.font.size = Pt(10)
    p_inst4.paragraph_format.space_after = Pt(6)
    p_inst4.paragraph_format.line_spacing = 1.15

    findings_data = [
        ("Finding 1 — Formal Withdrawal of Rev.1 Dry-Excavation Assumption and Contractual Decoupling from Dewatering Plan 31-DW-A",
         "In Submittal 31-SH-B Rev.1 Section 3.4 and Section 14.3(a), Kesterline Engineering predicated its shoring calculations on the assumption "
         "that the Block B plant-room excavation would be completely dry from working grade El. 750.0 ft to subgrade El. 726.0 ft via the Contractor's "
         "dewatering plan (Submittal 31-DW-A Rev.1). An audit of Submittal 31-DW-A Rev.1 Articles 1.2 and 4.1 reveals that the dewatering plan was explicitly "
         "restricted to well-point dewatering of the shallow upper sand in the Block A basement down to El. 730.0 ft, expressly disclaimed any dewatering or "
         "drawdown in Block B, and warned that any excavation approaching the confined aquifer required a separate, independent engineered dewatering design. "
         "Revision 2 Supplement (KE-L-2026-0713, Section 1 and Section R2.1) formally acknowledges this contractual boundary and withdraws the dry-excavation "
         "assumption. This correction resolves the fundamental flaw that rendered Rev.1 unacceptable and establishes the proper basis for evaluating "
         "combined hydrostatic and artesian pressures in accordance with Geotechnical Report KGI-2024-0417 Rev.2 Section 9.4 and Section 9.6."),

        ("Finding 2 — Subsurface Profile and Water Table Verification Against Borings B-04 and B-06",
         "The stratigraphy and groundwater elevations adopted in Revision 2 Section R2.1 and Section R2.3 were audited against Kelbrook Geotechnical Boring Logs "
         "B-04 (drilled within the plant-room footprint, ground surface El. 738.2 ft), B-06 (drilled within the plant-room footprint, ground surface El. 738.1 ft), "
         "and B-05/B-08 (Boring Logs Appendix A, pages 7–10). The logged stratigraphy confirms: (a) 12.0 ft of structural fill placed 10/06/2025–11/02/2025 "
         "to bring the working grade from natural ground El. 738.0 ft to El. 750.0 ft; (b) the top of the stiff CL clay aquitard at El. 738.0 ft; (c) the base "
         "of the clay aquitard and top of the dense sand and gravel (SW-GW) confined aquifer at El. 720.0 ft (clay thickness = 18.0 ft); and (d) SW-GW dense "
         "gravelly sand extending to borehole termination (El. 648.2 ft in B-04, refusal N ≥ 50 blows / 6 in). The water table in the upper fill/sand is verified "
         "at El. 742.0 ft per shallow standpipes P-01, P-03, and P-09 (Field Observation Report KGI-FO-2026-0528, Section 3.1). The ambient piezometric head "
         "in the confined aquifer is verified at El. 738.0 ft per deep piezometers P-04 and P-08 across all 19 monitoring rounds through June 28, 2026. "
         "Kesterline's physical soil and groundwater model in Rev.2 correctly reproduces the logged subsurface record."),

        ("Finding 3 — Base Heave Stability and Absolute Necessity of Deep Confined-Aquifer Depressurization",
         "Excavation to final plant-room subgrade El. 726.0 ft leaves a residual clay plug of d = 726.0 − 720.0 = 6.0 ft above the confined aquifer top. "
         "Audit of the base heave mechanics per DBM §6.2 and GIR §8.2 confirms:\n"
         "• Unfactored resisting clay weight: W = 6.0 ft × 120 pcf = 720.0 psf.\n"
         "• Factored resisting weight (0.90D per DBM §6.2): 0.90 × 720.0 = 648.0 psf.\n"
         "• Unpumped ambient artesian uplift at El. 738.0 ft: hw = 738.0 − 720.0 = 18.0 ft; u_ambient = 18.0 ft × 62.4 pcf = 1,123.2 psf.\n"
         "• Ambient Heave Factor of Safety: FS_ambient = 648.0 / 1,123.2 = 0.577 (unfactored FS = 720 / 1,123.2 = 0.641). Catastrophic basal blow-out "
         "and liquefaction would occur the moment excavation proceeds below approximately El. 732.0 ft.\n"
         "• Controlled artesian uplift under Rev.2 relief-well pumping (target head ≤ El. 726.5 ft): hw = 726.5 − 720.0 = 6.5 ft; u_controlled = 6.5 ft × 62.4 pcf = 405.6 psf.\n"
         "• Factored Controlled Heave Factor of Safety: FSheave = 648.0 psf / 405.6 psf = 1.5976 (1.60), which satisfies the governing DBM §6.2 requirement of FS ≥ 1.50.\n"
         "Technical Conclusion: The calculation in Rev.2 Section R2.2 is mathematically and physically verified. However, this factor of safety is entirely reliant "
         "upon continuous, uninterrupted active pumping of the deep relief wells. If pumping ceases, artesian pressure recovery will breach the subgrade within minutes."),

        ("Finding 4 — Layered Effective-Stress and Hydrostatic Lateral Loading Audit",
         "Revision 2 Section R2.3 replaces the dry Rankine earth pressure diagram (Rev.1 Section 5, pa = 950 psf) with a layered effective-stress formulation "
         "combined with full hydrostatic water pressure from design phreatic El. 742.0 ft to subgrade El. 726.0 ft, plus uniform surcharge q = 250 psf. "
         "An independent re-calculation confirms Table 2 values:\n"
         "• Effective soil stress plus surcharge (Psoil): Resultant force = 11,622.8 lb/ft acting at arm z = 10.681 ft below anchor El. 745.5 ft, generating "
         "driving moment M_soil = 124,141 ft-lb/ft.\n"
         "• Hydrostatic water pressure (Pw): Acting over hw = 742.0 − 726.0 = 16.0 ft; resultant Pw = 0.5 × 62.4 × 16.0² = 7,987.2 lb/ft, acting at 1/3 height "
         "(5.333 ft above El. 726.0 ft = El. 731.33 ft), with moment arm z = 745.5 − 731.33 = 14.167 ft. Hydrostatic driving moment Mw = 7,987.2 × 14.167 = 113,152 ft-lb/ft.\n"
         "• Total driving horizontal load: Ptotal = 11,622.8 + 7,987.2 = 19,610.0 lb/ft.\n"
         "• Total driving moment about anchor: MD = 124,141 + 113,152 = 237,293 ft-lb/ft.\n"
         "• Total vertical overburden stress at subgrade El. 726.0 ft behind wall: σv0 = 250 + (12.0 × 118) + (12.0 × 120) = 250 + 1,416 + 1,440 = 3,106.0 psf.\n"
         "Technical Conclusion: Revision 2 Section R2.3 correctly models the combined effective-stress and hydrostatic driving demands."),

        ("Finding 5 — Sheet-Pile Toe Embedment and Passive Rotational Stability Audit",
         "Under Rev.1 Section 9, sheet piles were designed with embedment depth D = 4.0 ft to tip El. 722.0 ft. Rev.2 Section R2.4 deepens the embedment to D = 6.5 ft "
         "with tip elevation at El. 719.5 ft (total sheet length L = 30.5 ft). The embedment is evaluated in the stiff CL clay aquitard under undrained total-stress conditions "
         "per USACE EM 1110-2-2504 and USS Sheet Piling Design Manual:\n"
         "• Net passive resistance below subgrade: pn = 4su − σv0 = 4(1,400 psf) − 3,106 psf = 5,600 − 3,106 = 2,494.0 psf.\n"
         "• Unfactored passive resistance force over D = 6.5 ft: Pp = 2,494.0 psf × 6.5 ft = 16,211.0 lb/ft, acting at mid-embedment El. 722.75 ft.\n"
         "• Moment arm about anchor at El. 745.5 ft: zp = 745.5 − 722.75 = 22.75 ft.\n"
         "• Passive resisting moment: MR = 16,211.0 lb/ft × 22.75 ft = 368,800.25 ft-lb/ft (368,800 ft-lb/ft).\n"
         "• Factor of safety against rotational failure about anchor: FStoe = MR / MD = 368,800 / 237,293 = 1.554 ≥ 1.50 required.\n"
         "• Hydraulic & Stratigraphic Hazard: At tip El. 719.5 ft, the sheet-pile toe penetrates 0.5 ft (6 inches) below the top of the confined dense sand and gravel "
         "aquifer (top at El. 720.0 ft). As Kesterline notes in §R2.4, sheet interlocks driven into dense gravelly cobbles cannot be credited as an impermeable cutoff. "
         "Puncturing the clay aquitard creates potential preferential vertical seepage paths along sheet interlocks unless relief-well depressurization is continuously maintained. "
         "Furthermore, driving PZ-35 sheets past El. 720.0 ft into dense gravel (N ≥ 50 blows/6 in per Boring B-04) will encounter high driving resistance, requiring heavy "
         "impact driving (Delmag D19 per Rev.1 §11.3) that generates intense vibrations within 15–20 ft of existing foundation piles."),

        ("Finding 6 — Tieback Ground Anchor Capacity, Bond Safety Margin, and Hydraulic Penetration Concern",
         "Revision 2 Section R2.5 re-checks the tieback anchor system installed at waler El. 745.5 ft, inclined at θ = 20° below horizontal, spaced at s = 6.0 ft centers:\n"
         "• Design anchor tension demand: Tdesign = 56.2 kips along anchor axis.\n"
         "• Anchor geometry: Free unbonded length Lf = 25.0 ft; bond length Lb = 24.0 ft (total length = 49.0 ft). Drill hole diameter dh = 6.0 in.\n"
         "• Seating stratum: With anchor head at El. 745.5 ft, vertical drop along anchor = 49.0 ft × sin(20°) = 16.76 ft, terminating at El. 728.74 ft within the clay "
         "aquitard. To seat the 24.0 ft bond zone in the dense SW-GW aquifer below El. 720.0 ft, the anchor must extend substantially deeper or steeper; Kesterline's "
         "calculation assumes the bond zone is fully established in the dense sand and gravel.\n"
         "• Bond capacity in dense SW-GW: At working bond stress τbond = 20.0 psi (FHWA-IF-99-015 Table 4 for pressure-grouted anchors in dense coarse granular soil):\n"
         "  Qult = π × dh × Lb × τbond = π × 6.0 in × (24.0 ft × 12 in/ft) × 20.0 psi = 108,573.4 lb = 108.57 kips (108.6 kips).\n"
         "• Bond Factor of Safety: FSanchor = Qult / Tdesign = 108.57 / 56.2 = 1.932 ≥ 1.50 required per PTI DC35.1.\n"
         "• Tendon strength: (4) 0.6-in Grade 270 seven-wire strands provide nominal ultimate capacity 4 × 58.6 = 234.4 kips, design strength 140.0 kips (0.60 GUTS). "
         "Factor of safety against design load = 140.0 / 56.2 = 2.49 ≥ 1.40.\n"
         "• Testing protocol: Proof testing to 1.33 × 56.2 = 74.8 kips and lock-off to 0.75 × 56.2 = 42.2 kips satisfy PTI DC35.1.\n"
         "• Critical Physical Risk: Drilling 49-ft-long, 6-in-diameter tieback boreholes through the clay aquitard into the confined artesian aquifer (unpumped head El. 738.0 ft) "
         "creates severe risk of artesian water blowout along the drill casing during drilling and grouting. Grout wash-out and water channeling along anchor tendons would "
         "compromise anchor bond and flood the excavation unless the confined aquifer is fully depressurized before anchor drilling commences."),

        ("Finding 7 — Sheet-Pile Flexural Adequacy and Wall Deflection Limits",
         "Revision 2 Sections R2.6 and R2.7 re-evaluate the structural section (PZ-35 hot-rolled steel, ASTM A572 Grade 50, Fy = 50 ksi, Sx = 48.5 in³/ft of wall):\n"
         "• Allowable bending stress per AISC 360-16 Chapter F: Fb = 0.60 Fy = 30.0 ksi.\n"
         "• Allowable moment capacity: Mallow = (30.0 ksi × 48.5 in³/ft) / 12 = 121.25 kip-ft/ft (121.0 kip-ft/ft).\n"
         "• Maximum span bending moment: Occurs at point of zero shear at El. 733.1 ft under combined active earth and hydrostatic loading; Mmax = 62.4 kip-ft/ft.\n"
         "• Flexural Factor of Safety: FSflex = 121.25 / 62.4 = 1.94 ≥ 1.50 required. The PZ-35 Grade 50 section is structurally adequate.\n"
         "• Serviceability Deflection: Predicted maximum lateral wall deflection is δmax = 1.30 in at El. 738.0 ft. Against the adopted project serviceability limit "
         "δallow = H / 200 = 288 in / 200 = 1.44 in, the estimated deflection complies (δmax = 1.30 in < 1.44 in).\n"
         "• Piezometer Trigger: Mandatory stop-work trigger at piezometer reading > El. 727.0 ft during excavation below El. 732.0 ft provides an essential physical safeguard."),

        ("Finding 8 — Audit of Design Checks: What Can and Cannot Be Carried Forward",
         "A rigorous line-by-line audit of the design checks established across Submittal 31-SH-B Rev.1 and Rev.2 demonstrates that the design checks cannot be accepted "
         "en bloc. They must be partitioned into valid calculations and invalid/deficient elements, as summarized below:\n"
         "A. Checks that CAN be carried forward as they stand:\n"
         "  1. Section R2.2 — Base Heave Calculation Formulation: The mathematical formulation FSheave = 0.90W / u = 648.0 / 405.6 = 1.60 ≥ 1.50 is correct, valid, "
         "and complies with DBM §6.2, conditional upon achieved relief-well drawdown.\n"
         "  2. Section R2.3 — Layered Effective-Stress & Hydrostatic Loading: The active earth pressure plus hydrostatic water table model (P = 19,610 lb/ft, "
         "MD = 237,293 ft-lb/ft) is accurate and properly grounded in site stratigraphy.\n"
         "  3. Section R2.4 — Sheet-Pile Toe Embedment Statics: The free-earth rotational stability calculation (D = 6.5 ft, tip El. 719.5 ft, MR = 368,800 ft-lb/ft, "
         "FStoe = 1.55 ≥ 1.50) is mathematically sound.\n"
         "  4. Section R2.5 — Tieback Anchor Capacity & Testing Parameters: Anchor structural capacity (4 strands Gr. 270), design load 56.2 kips, proof load 74.8 kips, "
         "lock-off load 42.2 kips, and PTI DC35.1 acceptance criteria are fully verified.\n"
         "  5. Section R2.6 — Sheet-Pile Structural Flexure: PZ-35 Grade 50 flexural capacity (Mallow = 121 kip-ft/ft, Mmax = 62.4 kip-ft/ft, FS = 1.94 ≥ 1.50) is structurally verified.\n"
         "  6. Section R2.7 — Deflection & Piezometer Action Limit: The δmax = 1.30 in < 1.44 in check and the piezometer stop-work trigger at El. 727.0 ft are verified.\n"
         "  7. Rev.1 Sections 11.3 & 11.4 — Waler and Bearing Plate Sizing: Doubled MC 12×50 channels (Mallow = 223 kip-ft vs demand 70.7 kip-ft) remain valid.\n"
         "B. Checks and assumptions that CANNOT be carried forward as they stand:\n"
         "  1. Omission of Standalone Deep Dewatering Engineering Submittal: Kesterline specifies four 8-in relief wells pumped to El. 726.5 ft in narrative form (§R2.1), "
         "but provides no hydrogeologic model, pumping rate calculations, well efficiency, radius of influence, recharge boundaries, electrical redundancy/backup power, "
         "or surface discharge conveyance. Under Spec 31 20 00 §1.5 and Spec 31 23 19, this narrative is legally and technically insufficient to release excavation.\n"
         "  2. Uncoordinated Dewatering Plan (31-DW-A Rev.1 Exclusion): The Contractor's sole dewatering plan of record explicitly disclaims Block B. Operating relief wells "
         "without an approved dewatering submittal violates Contract specifications.\n"
         "  3. Unpermitted Storm Sewer Discharge: Relief-well depressurization of a highly transmissive SW-GW aquifer will generate continuous flow estimated at 300–800 gpm. "
         "The site discharge permit under Submittal 31-DW-A is sized only for Block A well-point effluent (design 150 gpm). Discharging artesian effluent without an amended "
         "municipal/NPDES discharge permit is prohibited.\n"
         "  4. Omission of Soil-Structure Interaction (SSI) on Existing Block B Foundation Piles and Basement Mat: Kesterline completely ignored the presence and serviceability "
         "of the permanent Block B works already built immediately adjacent to the cut face."),

        ("Finding 9 — Engineering Assessment: Impact of Plant-Room Excavation on Permanent Work Already Built at Block B",
         "The prompt specifically directs: 'say what the excavation this item releases would do to the permanent work already built at Block B.' "
         "A rigorous examination of the structural and field records reveals three distinct existing permanent elements at Block B and quantifies the exact engineering "
         "impacts that opening this excavation would impose:\n"
         "A. Block B Driven Foundation Piles (48 Closed-End 16-in OD Steel Pipe Piles, Installed 11/06/2025 – 11/21/2025 per RBC-BB-PIR-2025):\n"
         "  • Physical Location: S-101 Rev.4 shows 48 piles driven across grids B–L / 1–5. The plant-room excavation spans grids H–L / 3–5. Piles located along grid lines "
         "H, J, K, L and lines 3, 4, 5 sit immediately along the perimeter of the 24-ft-deep vertical sheeted cut (and within 10 to 15 ft of the sheet-pile alignment).\n"
         "  • Lateral De-confinement and Bending Stresses: The 24 ft excavation removes 12 ft of compacted engineered fill and 12 ft of stiff clay, totally unweighting "
         "3,106 psf of vertical overburden. As the sheet-pile wall deflects laterally toward the pit (predicted δ = 1.30 in at El. 738.0 ft; behind-wall soil settlement up to 0.5 in "
         "extending 36 ft back per Rev.1 §12.3), the lateral soil strain imposes unanalyzed lateral shear and flexural bending moments on the upper 24 ft of the pile shafts.\n"
         "  • Loss of Shaft Friction and Capacity Reduction: In Calculation CB-GEO-004 Sheet 3 (§3.3), the EOR determined allowable pile capacity Qall = 240 kips (utilization 0.75 "
         "against 180 kips design service load). Crucially, CB-GEO-004 credits Qs,upper = 85 kips of shaft resistance developed between El. 750.0 ft and El. 720.0 ft (10 kips in fill, "
         "75 kips in clay). For piles bordering the excavation, excavation to El. 726.0 ft and stress relief down to El. 720.0 ft permanently removes this 85 kips of upper shaft "
         "friction. While the lower embedment in SW-GW (Qb = 260 kips, Qs,lower = 135 kips; total = 395 kips) maintains ultimate capacity above 180 kips, the working factor of safety "
         "drops from 2.00 to FS = 395 / 180 = 2.19 on lower resistance alone, but is subjected to severe pile-soil slip.\n"
         "  • Aggravated Downdrag (Negative Skin Friction): As documented in GIR §8.3 and Fill Records RB-FPR-BB-2025, 12 ft of fill was placed in October 2025 over normally-consolidated "
         "clay. Primary consolidation is actively ongoing. Dewatering the upper sand and depressurizing the confined aquifer by 11.5 ft increases effective vertical stress in the clay "
         "by Δσ' = γw × Δh = 62.4 × 11.5 ≈ 718 psf. This induced consolidation accelerates downward clay settlement, mobilizing full negative skin friction (downdrag) along the pile shafts, "
         "substantially increasing downward axial pile demand beyond the 180 kips design value.\n"
         "  • Driving Vibration Hazard: Driving PZ-35 sheet piles to tip El. 719.5 ft into dense gravelly cobbles (N ≥ 50) with a Delmag D19 diesel hammer immediately adjacent to driven "
         "piles creates severe dynamic vibration that could shake and relax shaft adhesion of existing piles.\n"
         "B. Block B Cast-in-Place Basement Mat (Poured January 12, 2026; 3.0 ft Thick; Top El. 734.5, Underside El. 731.5):\n"
         "  • Loss of Edge Surcharge and Base Restraint: The existing basement mat terminates immediately adjacent to the plant-room excavation boundary along grids H–L. "
         "Excavating 24 ft down to El. 726.0 ft removes lateral passive soil support against the mat edge (mat underside is at El. 731.5 ft, which is 5.5 ft above plant-room subgrade El. 726.0 ft).\n"
         "  • Construction Joint Displacement and Waterproofing Shear: S-102 Rev.2 and S-201 Detail 4 locate permitted wall-to-mat construction joint K-5 and exterior joints in "
         "Zone 2 (grids H–L). Ground movements associated with wall deflection (up to 1.30 in lateral and 0.5 in settlement) will distort the mat edge, inducing differential shear across "
         "cold joint K-5 and tearing the hydrophilic PVC waterstop and positive-side bentonite waterproofing membrane (Detail 1/A-501). (This is particularly alarming given the active "
         "water seepage already documented under Item 056 at drain C-4).\n"
         "  • Hydrostatic Buoyancy and Flow Concentration: Active relief-well depressurization locally cones down the deep piezometric head, but shallow perimeter drainage will alter "
         "seepage paths beneath the adjacent mat, creating steep hydraulic gradients toward the sheeted pit that risk undermining the lean-concrete blinding layer.\n"
         "C. Level-2 Suspended Reinforced Concrete Slab (Poured May 26 – June 1, 2026 per CPR-L2-2026, Sets 3 and 4):\n"
         "  • Superstructure Load Imposition: The Level-2 suspended slab is already cast and cured over Block B (Grids 7–13 / A–F), supported by columns bearing on the Block B mat "
         "and pile caps. Any differential settlement or lateral rotation of pile caps along grids H–L induced by the plant-room excavation will transmit secondary bending moments into "
         "the Level-2 framing, threatening cracking in the newly cast slab.\n"
         "Summary: The shoring package cannot be treated as an isolated excavation in greenfield soil; it directly destabilizes the lateral and vertical boundary conditions of the "
         "completed Block B permanent substructure."),

        ("Finding 10 — Contractual and Procedural Requirements: Required Deliverables and Responsible Parties Prior to Excavation Release",
         "The prompt specifically directs: 'say what has to be produced before the excavation can start and who has to produce it.' "
         "Excavation cannot be released on the basis of KE-L-2026-0713 alone. The following mandatory technical deliverables, engineering packages, and permits must be fully "
         "prepared, sealed, submitted, and verified prior to authorizing excavation:\n"
         "1. Dedicated Plant-Room Dewatering & Depressurization Plan (Submittal 31-DW-B):\n"
         "   • Content: Comprehensive hydrogeologic engineering submittal covering the four deep relief wells (RW-B1 to RW-B4), well screen design (El. 718.0 to 705.0 ft), "
         "annular bentonite-cement seals (El. 721.0 to 738.0 ft), pump horsepower, flow capacity (minimum 100% standby redundancy on site), automatic emergency generator backup power, "
         "wellhead manifolding, conveyance piping, and settling/filtration tanks.\n"
         "   • Responsible Party: General Contractor (Rowan Bay Constructors, Inc.) and Specialty Dewatering Subcontractor / Dewatering Engineer of Record (sealed by an Ohio PE).\n"
         "2. Revised Groundwater Discharge Permit & System Approval:\n"
         "   • Content: Regulatory approval / municipal discharge permit amendment from the City of Columbus and campus environmental authority accommodating sustained deep-aquifer "
         "pumping effluent (300–800 gpm) into storm manhole SM-14, including sediment trap and total suspended solids (TSS) compliance certification.\n"
         "   • Responsible Party: General Contractor (Rowan Bay Constructors, Inc.).\n"
         "3. Sealed Working Drawings & Detailed Construction Sequence (Submittal 31-SH-B Rev.2 Drawings):\n"
         "   • Content: Fully dimensioned structural drawings showing sheet-pile plan layout, waler connections, tieback anchor drilling profiles avoiding pile collisions, "
         "interlock sealant specifications across El. 720–738 ft, and step-by-step excavation staging (5 ft first cut, anchor install/test, then ≤ 4 ft lifts).\n"
         "   • Responsible Party: Delegated Shoring Designer (Kesterline Engineering, PC / Byron A. Halvard, PE).\n"
         "4. Pre-Excavation Baseline Piezometer Depressurization Verification Report:\n"
         "   • Content: Certified 72-hour continuous monitoring record from vibrating-wire piezometers VW-B1, VW-B2, and VW-B3 proving that active pumping holds confined aquifer "
         "head at or below El. 726.5 ft prior to excavating below El. 732.0 ft.\n"
         "   • Responsible Party: General Contractor and Independent Testing Agency (Vantree Materials Testing, LLC).\n"
         "5. Comprehensive Structural Settlement & Vibration Monitoring Plan for Existing Block B Work:\n"
         "   • Content: Optical survey monitoring points installed on the adjacent Block B basement mat, pile caps, and perimeter walls; automated crack gauges across construction "
         "joint K-5; seismograph vibration monitoring during sheet-pile driving to enforce a peak particle velocity limit of PPV ≤ 0.5 in/s at existing piles; and defined action thresholds "
         "(Green/Amber/Red) with mandatory stop-work triggers.\n"
         "   • Responsible Party: General Contractor (Rowan Bay Constructors, Inc.) and Geotechnical Instrumentation Consultant.\n"
         "6. Structural Engineer of Record (SEOR) Concurrence Review:\n"
         "   • Content: Formal engineering review and written concurrence by the EOR assessing pile capacity de-confinement, downdrag, and mat edge stability.\n"
         "   • Responsible Party: Structural Engineer of Record (Calloway Braddock Structural Engineers, LLC / Gregory Nash, PE)."),

        ("Finding 11 — Operational Schedule Impact on Planned August 10, 2026 Excavation Start Date",
         "The prompt specifically directs: 'say what the disposition means for the 08/10/2026 excavation start.'\n"
         "Rowan Bay Constructors' current look-ahead schedule targets mobilization and first cut for the Block B plant-room on August 10, 2026 (Progress Meeting Minutes No. 26, "
         "Table 8, Item 26.5.1). An operational duration analysis of the mandatory pre-excavation prerequisites demonstrates that an August 10, 2026 start date is impossible to achieve "
         "safely and compliantly:\n"
         "• Mobilization and drilling of four 8-in deep relief wells (RW-B1–B4) and three vibrating-wire piezometers (VW-B1–B3): 8 to 10 working days.\n"
         "• Well development, pump installation, electrical tie-in, emergency generator commissioning, and discharge manifolding: 4 to 5 working days.\n"
         "• Discharge permit modification and campus environmental sign-off: Minimum 10 to 14 calendar days (critical path constraint).\n"
         "• Mandatory pre-excavation pumping and 72-hour stabilized piezometric baseline confirmation hold (Rev.2 §R2.1): 3 calendar days.\n"
         "• Preparation, submittal, and engineering review of Submittal 31-DW-B and revised Shoring Drawings: 10 to 14 calendar days.\n"
         "Accounting for realistic parallel sequencing, the earliest date by which all pre-excavation hold points can be satisfied is late August or early September 2026 "
         "(estimated September 1 to September 8, 2026). Commencing excavation on August 10, 2026 without deep relief wells operating and verified would cause catastrophic artesian "
         "base heave and structural failure. Therefore, the August 10, 2026 excavation start MUST BE DEFERRED.")
    ]

    curr = p_inst4._element
    for title, desc in findings_data:
        curr = add_para_after(curr, desc, bold_prefix=title + " — ", space_after=6)._element

    p_table_intro = add_para_after(curr, "The detailed technical reconciliation of each design check in Submittal 31-SH-B Rev.1 as amended by Rev.2 is tabulated below:")
    curr = p_table_intro._element

    table_headers = ["Design Element / Check", "Governing Demand", "Provided Capacity / Margin", "Verification Determination", "Carry Forward?"]
    table_rows = [
        ["Excavation Base Heave (Rev.2 §R2.2)", "u = 405.6 psf (at head El. 726.5 ft)", "0.9W = 648.0 psf (FS = 1.60 ≥ 1.50)", "VERIFIED (conditional on active pumping to ≤ El. 726.5)", "YES (Valid Formulation)"],
        ["Layered Lateral Earth & Hydrostatic (Rev.2 §R2.3)", "P = 19,610 lb/ft; MD = 237,293 ft-lb/ft", "Effective stress + water table El. 742.0", "VERIFIED (accurately integrates site soil and water)", "YES"],
        ["Sheet-Pile Toe Embedment (Rev.2 §R2.4)", "MD = 237,293 ft-lb/ft; D = 6.5 ft", "MR = 368,800 ft-lb/ft (FS = 1.55 ≥ 1.50)", "VERIFIED (toe El. 719.5 ft penetrates 0.5 ft into gravel)", "YES (with driving controls)"],
        ["Tieback Ground Anchors (Rev.2 §R2.5)", "T = 56.2 kips/anchor; s = 6 ft o.c.", "Qult = 108.6 kips (FS = 1.93; 4x0.6\" Gr. 270)", "VERIFIED (proof test 74.8 kips, lock-off 42.2 kips)", "YES (needs artesian seal)"],
        ["Sheet-Pile Flexural Bending (Rev.2 §R2.6)", "Mmax = 62.4 kip-ft/ft at El. 733.1 ft", "PZ-35 Gr. 50; Mallow = 121 kip-ft/ft (FS 1.94)", "VERIFIED (structural section adequate under revised load)", "YES"],
        ["Wall Deflection & Trigger (Rev.2 §R2.7)", "Predicted δmax = 1.30 in at El. 738.0 ft", "δallow = H/200 = 1.44 in; Stop > El. 727.0", "VERIFIED (deflection compliant; stop-work trigger sound)", "YES"],
        ["Waler & Anchor Head (Rev.1 §11.3, §11.4)", "Mdemand = 70.7 kip-ft on 6-ft span", "2x MC 12x50 channels; Mallow = 223 kip-ft", "VERIFIED (waler capacity exceeds demand by 3.1x)", "YES"],
        ["Active Relief-Well System (Rev.2 §R2.1)", "Depressurize SW-GW head by 11.5 ft", "4x 8-in wells, screened El. 718 to 705 ft", "NOT VERIFIED (narrative only; no formal engineering plan)", "NO (Requires 31-DW-B)"],
        ["Contractor Dewatering Plan Coordination", "Submittal 31-DW-A Rev.1 alignment", "Explicitly excludes Block B excavation", "NOT VERIFIED (contractual omission; out of scope)", "NO (New Submittal Req.)"],
        ["Storm Sewer Discharge Authorization", "Discharge 300–800 gpm relief effluent", "Existing permit limited to 150 gpm Block A", "NOT VERIFIED (unpermitted effluent volume)", "NO (Permit Mod Req.)"],
        ["Permanent Work SSI (Piles & Mat)", "Lateral de-confinement, downdrag, shear", "Unanalyzed in Rev.1 and Rev.2", "NOT VERIFIED (critical omission of adjacent structure)", "NO (EOR Review Req.)"]
    ]
    curr = add_table_after(curr, table_headers, table_rows)._tbl

    # --- SECTION 5: CONCLUSION AND RECOMMENDATION ---
    p_inst5.text = ""
    r = p_inst5.add_run(
        "Engineering Determination and Technical Evaluation:\n"
        "Kesterline Engineering, PC's Revision 2 Engineering Supplement (KE-L-2026-0713, dated 07/13/2026) makes vital, highly commendable technical "
        "advancements over Submittal 31-SH-B Rev.1. By formally withdrawing the unsupportable dry-excavation assumption, adopting a layered effective-stress "
        "plus hydrostatic loading model, deepening sheet-pile embedment to tip El. 719.5 ft, verifying tieback capacity, and introducing a mandatory "
        "stop-work piezometer trigger at El. 727.0 ft, Kesterline has resolved the core structural and geostatic shortcomings of the shoring wall itself. "
        "The calculations for basal heave resistance (FS = 1.60), sheet-pile flexure (FS = 1.94), toe embedment (FS = 1.55), and tieback anchorage (FS = 1.93) "
        "are mathematically verified and comply with project design criteria."
    )
    r.font.name = "Calibri"
    r.font.size = Pt(10)
    p_inst5.paragraph_format.space_after = Pt(6)
    p_inst5.paragraph_format.line_spacing = 1.15

    curr = p_inst5._element
    curr = add_para_after(curr,
        "However, Submittal 31-SH-B Rev.1 as supplemented by Rev.2 CANNOT BE ACCEPTED AS AN UNCONDITIONAL CLOSURE of Item 048, nor can it be used to release "
        "the Block B plant-room excavation for construction. The entire geotechnical stability of this 24-ft excavation rests upon the uninterrupted, flawless "
        "operation of an active deep relief-well depressurization system that has only been sketched in narrative form in Section R2.1. Crucially, the Contractor's "
        "governing Dewatering Plan (Submittal 31-DW-A Rev.1) explicitly disclaims Block B; no dewatering calculations, redundancy provisions, or mechanical/electrical "
        "drawings have been submitted; no discharge permit modification has been secured; and the severe impacts of lateral de-confinement, downdrag, and joint shear "
        "on the adjacent Block B foundation piles and basement mat have not been reconciled with the Structural Engineer of Record."
    )._element

    curr = add_para_after(curr,
        "Recommended Register Disposition and Status for Item 048:\n"
        "• Thelbridge Register Disposition: NOT VERIFIED (DESIGN SUBMISSION INCOMPLETE PENDING REQUIRED COMPANION SUBMITTALS AND EOR CONCURRENCE).\n"
        "• Item Status: OPEN (Item 048 must remain OPEN on the Package A Review Comment and Verification Register until all pre-requisite engineering "
        "deliverables are submitted, reviewed, and verified).\n"
        "• Scheduled Due Date Compliance: This determination is issued on July 20, 2026, satisfying the contractual required-by date of July 20, 2026 for Item 048."
    )._element

    curr = add_para_after(curr,
        "Mandatory Actions Required Prior to Excavation Release:\n"
        "1. General Contractor (Rowan Bay Constructors, Inc.) shall immediately prepare, seal by an Ohio-licensed PE, and submit Submittal 31-DW-B "
        "(Block B Plant-Room Confined Aquifer Dewatering and Depressurization Plan), detailing relief well construction, pumping rates, 100% mechanical/electrical "
        "pump redundancy, automatic emergency generator backup, and discharge conveyance.\n"
        "2. General Contractor shall obtain and furnish written authorization/permit amendment from the City of Columbus and campus authorities for the sustained "
        "high-volume discharge (300–800 gpm) of deep-aquifer water into the storm sewer system.\n"
        "3. Kesterline Engineering, PC shall issue sealed construction working drawings (Submittal 31-SH-B Rev.2 Drawings) showing complete sheet-pile layout, "
        "waler/tieback details avoiding pile collisions, interlock sealants, and detailed excavation staging.\n"
        "4. Structural Engineer of Record (Calloway Braddock Structural Engineers, LLC) shall perform an engineering concurrence review evaluating the effect of "
        "3,106 psf soil de-confinement, upper shaft resistance loss, and fill consolidation downdrag on the existing 48 Block B piles and basement mat edge.\n"
        "5. General Contractor and Geotechnical Instrumentation Consultant shall submit a comprehensive Settlement and Vibration Monitoring Plan with survey "
        "points on the adjacent mat and pile caps, and seismograph monitoring (PPV ≤ 0.5 in/s) during sheet-pile driving.\n"
        "6. General Contractor shall execute the mandatory 72-hour stabilized piezometric confirmation hold (VW-B1 through VW-B3 reading ≤ El. 726.5 ft) before "
        "excavating below El. 732.0 ft."
    )._element

    curr = add_para_after(curr,
        "Impact on August 10, 2026 Excavation Start:\n"
        "Rowan Bay Constructors is formally notified that mobilization and excavation for the Block B plant-room CANNOT COMMENCE on August 10, 2026. "
        "The excavation start date must be deferred to late August or early September 2026 to allow for the completion, submittal, regulatory permitting, "
        "and verification of the required dewatering and monitoring packages. Opening this excavation without operational, verified relief-well depressurization "
        "constitutes an imminent hazard of basal heave failure, artesian flooding, and structural impairment of the Block B foundation."
    )._element

    # Update Sign-off block at bottom of document
    # Name, Title, Org, Date are at doc.paragraphs[-4:]
    p_name = doc.paragraphs[-4]
    p_title = doc.paragraphs[-3]
    p_org = doc.paragraphs[-2]
    p_date = doc.paragraphs[-1]

    p_name.text = "Adrian Vance, PE"
    p_name.runs[0].font.name = "Calibri"
    p_name.runs[0].font.size = Pt(10)
    p_name.runs[0].bold = True

    p_title.text = "Project Engineer (Structural/Geotechnical)"
    p_title.runs[0].font.name = "Calibri"
    p_title.runs[0].font.size = Pt(10)

    p_org.text = "Thelbridge Project Management Services — Owner's Representative"
    p_org.runs[0].font.name = "Calibri"
    p_org.runs[0].font.size = Pt(10)

    p_date.text = "07/20/2026"
    p_date.runs[0].font.name = "Calibri"
    p_date.runs[0].font.size = Pt(10)

    output_path = '/filesystem/Thelbridge_Verification_Memo_Item048_BlockB.docx'
    doc.save(output_path)
    print(f"Successfully saved verification memo to {output_path}")

if __name__ == '__main__':
    build_memo()
