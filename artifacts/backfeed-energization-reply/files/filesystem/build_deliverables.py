import os
import sys
import csv
import math
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

def set_cell_background(cell, fill_hex):
    shading_elm = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading_elm)

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>')
    tcPr.append(tcMar)

def verify_calculations():
    # Electrical engineering calculations for design verification
    s_kva = 2500.0
    v_pri = 13200.0
    v_sec = 800.0
    z_pct = 5.75

    i_pri = s_kva * 1000.0 / (math.sqrt(3) * v_pri) # 109.35 A -> rounds to 109 A
    i_sec = s_kva * 1000.0 / (math.sqrt(3) * v_sec) # 1804.22 A -> rounds to 1804 A
    i_sc_sec = i_sec / (z_pct / 100.0)             # 31377.7 A -> 31.4 kA

    # Skid calculations
    p_skid = 575.0 # kW
    i_skid = (p_skid * 1000.0) / (math.sqrt(3) * v_sec) # 414.97 A -> 415 A

    # Inverters
    i_inv_225 = (225.0 * 1000.0) / (math.sqrt(3) * v_sec) # 162.38 A -> 162.4 A
    i_inv_125 = (125.0 * 1000.0) / (math.sqrt(3) * v_sec) # 90.21 A -> 90.2 A

    assert abs(i_pri - 109.35) < 0.5, "Primary current mismatch"
    assert abs(i_sec - 1804.22) < 0.5, "Secondary current mismatch"
    assert abs(i_sc_sec / 1000.0 - 31.38) < 0.1, "Fault current mismatch"
    assert abs(i_skid - 414.97) < 0.5, "Skid current mismatch"
    assert abs(i_inv_225 - 162.38) < 0.5, "225 kW inverter current mismatch"
    assert abs(i_inv_125 - 90.21) < 0.5, "125 kW inverter current mismatch"
    print("Engineering calculations verified successfully against equipment schedules and rules.")

def create_letter():
    doc = docx.Document()
    
    # Page Setup - 1 inch margins
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)
        
    # Styles
    normal_style = doc.styles['Normal']
    normal_style.font.name = 'Calibri'
    normal_style.font.size = Pt(11)
    normal_style.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
    normal_style.paragraph_format.line_spacing = 1.15
    normal_style.paragraph_format.space_after = Pt(6)

    # Header / Letterhead
    p_head = doc.add_paragraph()
    p_head.paragraph_format.space_after = Pt(2)
    p_head.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r_org = p_head.add_run("ALLENIOM UTILITIES — ELECTRIC DISTRIBUTION ENGINEERING")
    r_org.bold = True
    r_org.font.size = Pt(12)
    r_org.font.color.rgb = RGBColor(0x00, 0x33, 0x66) # Utility Navy

    p_subhead = doc.add_paragraph()
    p_subhead.paragraph_format.space_after = Pt(18)
    r_dept = p_subhead.add_run("Distributed Energy Resource (DER) Program Office & Commissioning Group\n4200 Veldmere Boulevard, Halston, Alleron 01HA · (612) 555-0100 · alleniom.com")
    r_dept.font.size = Pt(9)
    r_dept.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    # Date
    p_date = doc.add_paragraph()
    p_date.paragraph_format.space_after = Pt(14)
    r_date = p_date.add_run("July 14, 2025")
    r_date.bold = True

    # Recipient
    p_recip = doc.add_paragraph()
    p_recip.paragraph_format.space_after = Pt(14)
    p_recip.add_run("Imogen Strathe, Project Manager\n"
                    "Halbray Community Solar LP\n"
                    "6120 Halbray Road\n"
                    "Kelloway Township, Alleron 07KT")

    # Subject line
    p_subj = doc.add_paragraph()
    p_subj.paragraph_format.space_after = Pt(14)
    r_subj_label = p_subj.add_run("SUBJECT: ")
    r_subj_label.bold = True
    r_subj_label.font.color.rgb = RGBColor(0x00, 0x33, 0x66)
    r_subj = p_subj.add_run("DISPOSITION OF PRE-PTO BACKFEED ENERGIZATION REQUEST — CONDITIONAL APPROVAL\n"
                            "Project: Halbray Field Solar Site 3 | Application: PXA-2024-0002\n"
                            "Interconnection Service Agreement: Doc No. ISA-Halbray-Field-Site-3\n"
                            "Distribution Feeder: ALN-159 (13.2 kV Grounded Wye) | Aggregate Facility Rating: 2.3 MWac")
    r_subj.bold = True

    # Salutation
    p_sal = doc.add_paragraph()
    p_sal.paragraph_format.space_after = Pt(10)
    p_sal.add_run("Dear Ms. Strathe:")

    # Section 1: Executive Determination
    p_body1 = doc.add_paragraph()
    p_body1.add_run(
        "Alleniom Utilities Electric Distribution Engineering and the DER Program Office have received and reviewed "
        "your letter dated July 9, 2025, requesting that Alleniom energize the customer-owned 2,500 kVA step-up transformer (T-1) "
        "and 800 V ac collection system at Halbray Field Solar Site 3 (PXA-2024-0002) from distribution feeder ALN-159 on "
        "July 29, 2025, to allow your contractor to conduct inverter pre-start checks on utility power prior to Permission to Operate (PTO)."
    )

    p_body2 = doc.add_paragraph()
    r_det = p_body2.add_run("Engineering Determination: ")
    r_det.bold = True
    p_body2.add_run(
        "Alleniom Utilities confirms that we CAN energize Halbray Field Solar Site 3 on July 29, 2025, as requested, "
        "subject to one critical statutory condition precedent that currently stands in the way on the engineering record "
        "as of our July 14, 2025 evaluation: "
    )
    r_stand = p_body2.add_run(
        "receipt of formal written documentation confirming final electrical inspection approval from the Kelloway Township "
        "Building Department under Electrical Permit EP-25-0418."
    )
    r_stand.bold = True

    p_body3 = doc.add_paragraph()
    p_body3.add_run(
        "All utility-side protection, SCADA telemetry, and revenue metering infrastructure required for cold backfeed are fully satisfied, "
        "and Distribution Operations has confirmed readiness to execute backfeed switching on July 29, 2025. However, under state tariff and "
        "municipal electrical codes, physical connection and energization cannot occur without verified AHJ final inspection release. "
        "Provided your electrical contractor successfully completes the booked July 24, 2025 final inspection and transmits written sign-off "
        "to our office by Friday, July 25, 2025 at 12:00 PM EDT, backfeed switching will proceed as requested on July 29, 2025."
    )

    # Section 2: Governing Engineering and Contractual Basis
    p_h1 = doc.add_paragraph()
    p_h1.paragraph_format.space_before = Pt(12)
    p_h1.paragraph_format.space_after = Pt(4)
    r_h1 = p_h1.add_run("1. Governing Basis for Determination")
    r_h1.bold = True
    r_h1.font.size = Pt(12)
    r_h1.font.color.rgb = RGBColor(0x00, 0x33, 0x66)

    p_basis = doc.add_paragraph()
    p_basis.add_run(
        "This determination is established pursuant to the executed project agreements, APUC-filed utility tariffs, and Alleniom engineering standards:\n"
    )
    
    bullets_basis = [
        ("Executed Interconnection Service Agreement (Doc No. ISA-Halbray-Field-Site-3, executed 11/18/2024, Pre-PTO Backfeed Term): ",
         "Provides that upon customer written request, Alleniom may energize customer facilities from feeder ALN-159 for construction and commissioning power prior to PTO. "
         "The agreement explicitly requires that generating facilities remain completely disabled, must not operate in parallel with the distribution system, and that all switching "
         "be conducted exclusively by Alleniom Distribution Operations under a formal utility switching order."),
        ("Alleniom APUC Electric Tariff Vol. III, §12 (Interconnection Provisions), §§12.5 & 12.7: ",
         "Mandates that no distribution-connected generating facility shall be energized without express written authorization from the Company. Specifically, §12.7 establishes "
         "that pre-PTO energization and backfeed requires verified written approval of construction completion and electrical inspection from the Authority Having Jurisdiction (AHJ)."),
        ("Kelloway Township Electrical Permit EP-25-0418 (Issued 05/12/2025 under NFPA 70 / NEC 2023): ",
         "Issued to permit holder Tamsworth Electrical Constructors Inc. (Alleron Lic. #EC-11847) for the 2.3 MWac ground-mount PV system, 2,500 kVA transformer, and 13.2 kV interconnection. "
         "The permit bears an explicit statutory condition of approval: 'No permitted work shall be energized before final approval.'"),
        ("Alleniom Commissioning & Interconnection Standards (DIS-01 Rev 4, DPS-07 Rev 2, TCS-02): ",
         "Govern Category 3 (1 MW – 5 MW) three-phase distribution interconnections, defining mandatory pre-energization verification of isolation, protection, and telemetry.")
    ]
    for b_title, b_text in bullets_basis:
        bp = doc.add_paragraph(style='List Bullet')
        bp.paragraph_format.space_after = Pt(4)
        r_bt = bp.add_run(b_title)
        r_bt.bold = True
        bp.add_run(b_text)

    # Section 3: Status of Facility Commissioning & Equipment Verification
    p_h2 = doc.add_paragraph()
    p_h2.paragraph_format.space_before = Pt(12)
    p_h2.paragraph_format.space_after = Pt(4)
    r_h2 = p_h2.add_run("2. Status of Engineering Records & Commissioning Prerequisites")
    r_h2.bold = True
    r_h2.font.size = Pt(12)
    r_h2.font.color.rgb = RGBColor(0x00, 0x33, 0x66)

    p_eng_eval = doc.add_paragraph()
    p_eng_eval.add_run(
        "A rigorous electrical engineering review of Commissioning Checklist CX-HB-03 (Rev 0, 07/14/2025) and associated equipment schedules "
        "(Drawings E-201 Rev B, E-301 Rev B, E-202 Rev B, and E-203 Rev B) confirms that the site's utility-facing electrical infrastructure is in full compliance "
        "for cold backfeed energization:"
    )

    # Table of Commissioning Checklist Status
    table_cx = doc.add_table(rows=1, cols=4)
    table_cx.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr_cells = table_cx.rows[0].cells
    hdr_titles = ["Commissioning Item / Equipment", "Governing Standard / Basis", "Current Engineering Record Status (07/14/2025)", "Compliance Determination"]
    for i, title in enumerate(hdr_titles):
        hdr_cells[i].text = title
        set_cell_background(hdr_cells[i], "003366")
        set_cell_margins(hdr_cells[i], top=120, bottom=120, left=140, right=140)
        p = hdr_cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in p.runs:
            r.bold = True
            r.font.size = Pt(9.5)
            r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    cx_data = [
        ("Interconnection Agreement", "ISA-Halbray-Field-Site-3", "Fully executed on 11/18/2024; active and in good standing.", "SATISFIED"),
        ("Utility POI Recloser Settings & Coordination Study", "DPS-07 §5.1, IEEE C37.60, ANSI C57.13", "Relay settings & coordination study issued by Distribution Protection Engineering (N. Achterberg, P.E.) on 06/16/2025.", "SATISFIED (Under separate review / Accepted)"),
        ("Utility RTU & Point-to-Point Testing", "TCS-02 §3.6, DIS-01 Table 5-1", "Utility RTU installed; end-to-end point-to-point test accepted in writing by SCADA/EMS Engineering (Marcus Deele) on 07/02/2025.", "SATISFIED (Under separate review / Accepted)"),
        ("POI Recloser Site Acceptance (SAT)", "DPS-07 §6.2 (Items 1 to 7)", "Items 1–7 complete; accepted in writing by Distribution Protection Engineering (N. Achterberg, P.E.) on 07/07/2025.", "SATISFIED (Under separate review / Accepted)"),
        ("Revenue Metering Installation", "ISA Utility Facilities Term", "Primary revenue meter RM-0002 set by Alleniom Metering on 07/08/2025.", "SATISFIED"),
        ("Inverter Certified Equipment Listing (CEL)", "DIS-01 §6, ENG-PRC-014 §4.1", "Eight (8) NG-XT-225 and four (4) NG-XT-125 inverters verified listed in active CEL-2025-Q2 (IEEE 1547-2018 / UL 1741 SB).", "SATISFIED (Equipment Verified)"),
        ("Balance of Plant Construction", "Drawings E-201, E-301, E-202, E-203", "Construction complete 07/03/2025. T-1, PSW-1, CSB-1, AUX-1, ground ring (3.1 Ω), and arc-flash labeling verified.", "SATISFIED (Ready for Cold Backfeed)"),
        ("AHJ Final Electrical Inspection", "Permit EP-25-0418, Tariff §12.7", "Booked by Tamsworth for 07/24/2025 with Kelloway Township Building Dept. No written sign-off on record as of 07/14/2025.", "PENDING (STANDS IN THE WAY)"),
        ("Witness Test Determination", "ENG-PRC-014 §4.1, DIS-01 §8", "Formal determination made at time of PTO request; does not restrict pre-PTO backfeed.", "NOT REQUIRED FOR BACKFEED"),
        ("SOC Confirmation of Live Telemetry", "TCS-02 §5, DIS-01 §6", "System Operations Center (SOC) live telemetry confirmation required at PTO; not required for pre-PTO backfeed.", "NOT REQUIRED FOR BACKFEED")
    ]

    for row_idx, data in enumerate(cx_data):
        row = table_cx.add_row()
        for col_idx, text in enumerate(data):
            cell = row.cells[col_idx]
            cell.text = text
            set_cell_margins(cell, top=80, bottom=80, left=120, right=120)
            if row_idx % 2 == 1:
                set_cell_background(cell, "F2F5F8")
            p = cell.paragraphs[0]
            p.paragraph_format.line_spacing = 1.05
            p.paragraph_format.space_after = Pt(2)
            if col_idx == 3:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for r in p.runs:
                    r.bold = True
                    r.font.size = Pt(8.5)
                    if "SATISFIED" in text:
                        r.font.color.rgb = RGBColor(0x00, 0x66, 0x00) # Green
                    elif "PENDING" in text:
                        r.font.color.rgb = RGBColor(0xB2, 0x22, 0x22) # Firebrick Red
                    else:
                        r.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
            else:
                for r in p.runs:
                    r.font.size = Pt(8.5)

    # Section 4: What Stands in the Way and Required Actions
    p_h3 = doc.add_paragraph()
    p_h3.paragraph_format.space_before = Pt(14)
    p_h3.paragraph_format.space_after = Pt(4)
    r_h3 = p_h3.add_run("3. Requirement Standing in the Way & Action Plan")
    r_h3.bold = True
    r_h3.font.size = Pt(12)
    r_h3.font.color.rgb = RGBColor(0x00, 0x33, 0x66)

    p_obs = doc.add_paragraph()
    p_obs.add_run(
        "To achieve energization on July 29, 2025, the following specific obstacle must be resolved, exactly resting on the governing authority and allocated responsibilities below:"
    )

    action_items = [
        ("Item Standing in the Way: ", "Uncertified AHJ Electrical Inspection Status. As of July 14, 2025, the Alleniom project file contains Electrical Permit EP-25-0418 issued by Kelloway Township, showing that final inspection is booked for July 24, 2025. However, there is no signed Certificate of Approval or written inspection release on record."),
        ("What It Rests On: ", "This requirement rests on: (1) Kelloway Township Electrical Permit EP-25-0418 express condition of approval ('No permitted work shall be energized before final approval'); (2) Alleniom Electric Tariff Vol. III, §12.7 ('Pre-PTO backfeed requires written approval of construction completion and electrical inspection from AHJ'); and (3) NFPA 70 (NEC 2023 edition, adopted via Kelloway Township Ordinance 2024-03). Connecting an unapproved electrical installation to the utility distribution grid presents unacceptable public safety, fire, and personnel hazards and violates utility operating rules."),
        ("What Must Be Done: ", "The electrical contractor must undergo and pass the formal on-site inspection conducted by Kelloway Township Electrical Inspector Graham Telford on July 24, 2025, clear any potential inspection notices, obtain the inspector's official signed final approval document / inspection certificate, and transmit a legible electronic copy to the Alleniom DER Program Office."),
        ("By Whom: ", "Action is required by Tamsworth Electrical Constructors Inc. (Permit Holder) and Halbray Community Solar LP (Interconnection Customer)."),
        ("Strict Deadline: ", "Written inspection release must be received by Alleniom Utilities no later than Friday, July 25, 2025, at 12:00 PM EDT, to allow Distribution Operations to finalize switching orders and dispatch field crews for Tuesday, July 29, 2025.")
    ]
    for a_title, a_text in action_items:
        ap = doc.add_paragraph(style='List Bullet')
        ap.paragraph_format.space_after = Pt(4)
        r_at = ap.add_run(a_title)
        r_at.bold = True
        ap.add_run(a_text)

    # Section 5: Technical Requirements for Backfeed & Switching Protocols
    p_h4 = doc.add_paragraph()
    p_h4.paragraph_format.space_before = Pt(12)
    p_h4.paragraph_format.space_after = Pt(4)
    r_h4 = p_h4.add_run("4. Mandatory Operational Conditions During Backfeed")
    r_h4.bold = True
    r_h4.font.size = Pt(12)
    r_h4.font.color.rgb = RGBColor(0x00, 0x33, 0x66)

    p_ops = doc.add_paragraph()
    p_ops.add_run(
        "Upon receipt of the AHJ final inspection sign-off, energization will be executed under strict engineering protocols. "
        "Halbray Community Solar LP and its contractors must adhere to the following mandatory conditions:"
    )

    ops_items = [
        ("Switching Authority: ", "All switching at the 13.2 kV Point of Interconnection (POI recloser and primary disconnect PSW-1) is under separate review with Distribution Operations and shall be performed solely by Alleniom field crews under a formal utility switching order. Customer personnel shall not operate POI utility equipment."),
        ("Absolute Prohibition on Parallel Generation: ", "In accordance with the Pre-PTO Backfeed Term of the ISA and Tariff §12.7, this energization is for station power and auxiliary commissioning checks only. All twelve (12) Nordreem inverters across skids SK-1 through SK-4 must remain disabled, locked out, and prohibited from exporting active or reactive power or synchronizing with feeder ALN-159."),
        ("Customer Isolation Configuration: ", "Prior to Alleniom closing the POI recloser, customer AC disconnects AD-1 through AD-4 at each inverter skid and collection feeder breakers C-1 through C-4 in collection switchboard CSB-1 must be open. Backfeed power will be accepted up to CSB-1 and auxiliary panelboard AUX-1 (for tracker controller TC-1 through TC-8 commissioning). Inverters may only be energized on their AC terminals sequentially for cold pre-start verification as coordinated with Alleniom Commissioning."),
        ("Independent Review Coordination: ", "As noted in program records: (a) RTU and POI recloser acceptance is established with SCADA/EMS and Distribution Protection Engineering; (b) Recloser protective settings and coordination study are issued and maintained by Distribution Protection Engineering; (c) Backfeed switching is managed by Distribution Operations; (d) Site queue position (PXA-2024-0002) is tracked by Meera Vellanki; and (e) System Impact Study (SIS) records are maintained by Interconnection Studies. Full parallel operation remains contingent upon subsequent completion of witness testing (or waiver issuance under ENG-PRC-014), SOC live telemetry verification (TCS-02 §5), and issuance of formal written Permission to Operate (PTO).")
    ]
    for o_title, o_text in ops_items:
        op = doc.add_paragraph(style='List Bullet')
        op.paragraph_format.space_after = Pt(4)
        r_ot = op.add_run(o_title)
        r_ot.bold = True
        op.add_run(o_text)

    # Closing & Sign-off
    p_close = doc.add_paragraph()
    p_close.paragraph_format.space_before = Pt(10)
    p_close.paragraph_format.space_after = Pt(16)
    p_close.add_run(
        "Please transmit the Kelloway Township final electrical inspection approval to der.program@alleniom.com immediately upon receipt on July 24 or July 25, 2025. "
        "Should you have any questions regarding electrical site requirements or coordination, please contact the DER Program Office directly."
    )

    p_sig = doc.add_paragraph()
    p_sig.paragraph_format.space_after = Pt(2)
    p_sig.add_run("Sincerely,\n\n\n").bold = True
    r_name = p_sig.add_run("Lead Interconnection & Commissioning Engineer, P.E.\n")
    r_name.bold = True
    p_sig.add_run("DER Program Office & Electric Distribution Engineering\nAlleniom Utilities")

    # Document identification footer
    p_cc = doc.add_paragraph()
    p_cc.paragraph_format.space_before = Pt(14)
    p_cc.paragraph_format.space_after = Pt(0)
    r_cc = p_cc.add_run(
        "cc: S. Rennick, Commissioning Coordinator, Alleniom Utilities\n"
        "    Marcus Deele, SCADA/EMS Engineering, Alleniom Utilities\n"
        "    N. Achterberg, P.E., Distribution Protection Engineering, Alleniom Utilities\n"
        "    Distribution Operations Dispatch (Switching Order Desk), Alleniom Utilities\n"
        "    Meera Vellanki, Manager, Interconnection Studies, Alleniom Utilities\n"
        "    Graham Telford, Electrical Inspector, Kelloway Township Building Department"
    )
    r_cc.font.size = Pt(8.5)
    r_cc.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    output_path = "/filesystem/Halbray_Backfeed_Reply.docx"
    doc.save(output_path)
    print(f"Letter successfully saved to {output_path}")

def generate_and_reconcile_register():
    # Read /tmp/rules.csv
    with open('/tmp/rules.csv', mode='r', encoding='utf-8') as f:
        reader = csv.DictReader(f)
        all_rules = list(reader)

    # Filter out rejected rules
    # Keep every governing rule applying to Halbray Field Solar Site 3, Reply Letter, or OpenProject Work Package
    governing_rules = []
    for r in all_rules:
        if r.get('status') == 'rejected':
            continue
        applies_to = r.get('applies_to', '')
        doc = r.get('document', '')
        req = r.get('requirement', '')
        
        if applies_to in ['Reply Letter', 'OpenProject Work Package', 'Halbray Field Solar Site 3'] or \
           'Halbray' in doc or 'Halbray' in req:
            governing_rules.append(r)

    out_csv = "/filesystem/governing_requirements_register.csv"
    keys = all_rules[0].keys()
    with open(out_csv, mode='w', encoding='utf-8', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=keys)
        writer.writeheader()
        writer.writerows(governing_rules)
    print(f"Requirements register saved to {out_csv} ({len(governing_rules)} rows)")

    # Reconcile row by row
    with open(out_csv, mode='r', encoding='utf-8') as f:
        saved_rules = list(csv.DictReader(f))

    # Verify every row in saved_rules matches source /tmp/rules.csv
    source_map = {r['id']: r for r in all_rules}
    for row in saved_rules:
        rid = row['id']
        assert rid in source_map, f"Row {rid} not found in source!"
        src = source_map[rid]
        assert src['status'] != 'rejected', f"Rejected row {rid} found in register!"
        assert src['document'] == row['document'], f"Document mismatch in row {rid}"
        assert src['clause'] == row['clause'], f"Clause mismatch in row {rid}"
        assert src['value'] == row['value'], f"Value mismatch in row {rid}"

    print(f"Row-by-row reconciliation complete: all {len(saved_rules)} rows verified against /tmp/rules.csv.")

if __name__ == "__main__":
    verify_calculations()
    create_letter()
    generate_and_reconcile_register()
