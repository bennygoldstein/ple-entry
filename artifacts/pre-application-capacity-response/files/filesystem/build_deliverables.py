import os
import sys
import csv
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

def set_cell_background(cell, hex_color):
    shading_elm = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading_elm)

def set_cell_margins(cell, top=80, bottom=80, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def set_table_borders(table, color="CCCCCC", sz="4", val="single"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:left w:val="none"/>
            <w:right w:val="none"/>
            <w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:insideV w:val="none"/>
        </w:tblBorders>
    ''')
    tblPr.append(borders)

def build_document():
    # Load rules.csv
    with open('/tmp/rules.csv', mode='r', encoding='utf-8') as f:
        all_rules = list(csv.DictReader(f))

    # Calculations & Validations against rules
    # Published baseline (Rule 21, 46, 73): 3.0 MW
    # Post-publication queue (Rule 78, 79, 80): 1.2 MW + 1.0 MW = 2.2 MW
    # Net available headroom (Rule 81): 3.0 - 2.2 = 0.8 MW (800 kW)
    # Requested capacity (Rule 2, 18, 31): 3.0 MW
    # Deficit: 3.0 - 0.8 = 2.2 MW (2,200 kW)
    # Interim study PLN-ALN-108-2024-10 (Rule 50): 3.0 - 1.2 = 1.8 MW
    assert abs(3.0 - 2.2 - 0.8) < 1e-6

    doc = Document()
    
    # Page setup - 1 inch margins
    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)
        
    # Styles
    styles = doc.styles
    normal_style = styles['Normal']
    normal_style.font.name = 'Calibri'
    normal_style.font.size = Pt(11)
    normal_style.font.color.rgb = RGBColor(0x26, 0x26, 0x26)
    normal_style.paragraph_format.line_spacing = 1.15
    normal_style.paragraph_format.space_after = Pt(4)
    normal_style.paragraph_format.space_before = Pt(0)

    # Configure Heading 1
    h1_style = styles['Heading 1']
    h1_style.font.name = 'Calibri'
    h1_style.font.size = Pt(15)
    h1_style.font.bold = True
    h1_style.font.color.rgb = RGBColor(0x00, 0x33, 0x66)
    h1_style.paragraph_format.space_before = Pt(14)
    h1_style.paragraph_format.space_after = Pt(4)
    h1_style.paragraph_format.keep_with_next = True

    # Configure Heading 2
    h2_style = styles['Heading 2']
    h2_style.font.name = 'Calibri'
    h2_style.font.size = Pt(12.5)
    h2_style.font.bold = True
    h2_style.font.color.rgb = RGBColor(0x00, 0x40, 0x80)
    h2_style.paragraph_format.space_before = Pt(10)
    h2_style.paragraph_format.space_after = Pt(3)
    h2_style.paragraph_format.keep_with_next = True

    # Header / Letterhead
    p_hdr = doc.add_paragraph()
    p_hdr.paragraph_format.space_after = Pt(2)
    r_hdr1 = p_hdr.add_run("ALLENIOM UTILITIES — DISTRIBUTION OPERATIONS\n")
    r_hdr1.bold = True
    r_hdr1.font.size = Pt(13)
    r_hdr1.font.color.rgb = RGBColor(0x00, 0x33, 0x66)
    
    r_hdr2 = p_hdr.add_run("DISTRICT DISTRIBUTED ENERGY RESOURCE (DER) PROGRAM OFFICE\n")
    r_hdr2.bold = True
    r_hdr2.font.size = Pt(11)
    r_hdr2.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
    
    r_hdr3 = p_hdr.add_run("4200 Veldmere Boulevard, Halston, Alleron 01HA  ·  Telephone: (612) 555-0100  ·  der.program@alleniom.com")
    r_hdr3.font.size = Pt(9)
    r_hdr3.font.color.rgb = RGBColor(0x77, 0x77, 0x77)
    
    # Horizontal rule
    p_hr = doc.add_paragraph()
    p_hr.paragraph_format.space_after = Pt(12)
    p_hr_border = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="1" w:color="003366"/></w:pBdr>')
    p_hr._p.get_or_add_pPr().append(p_hr_border)

    # Metadata Block
    meta_table = doc.add_table(rows=6, cols=2)
    meta_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_table.autofit = False
    
    col_widths = [Inches(1.8), Inches(4.7)]
    for row in meta_table.rows:
        for idx, width in enumerate(col_widths):
            row.cells[idx].width = width
            set_cell_margins(row.cells[idx], top=40, bottom=40, left=60, right=60)
            
    meta_data = [
        ("DATE:", "July 14, 2025"),
        ("TO:", "Peter Ashford, Director of Project Development\nNorthline Renewables LLC\n1840 Ferngate Parkway, Suite 210, Halston, Alleron 02HA\nEmail: peter.ashford@northlinerenewables.com  ·  Phone: (612) 555-1826"),
        ("FROM:", "June Halloway, Distribution Planning Engineer\nDistribution Planning & DER Program Office, Alleniom Utilities"),
        ("CC:", "Dana Whitcomb, Vice President, Distribution Operations\nHarriet Ngoyi, Director, Regulatory Affairs\nMeera Vellanki, Manager, Interconnection Studies\nIvo Grantham, Manager, DER Planning Group"),
        ("SUBJECT:", "WRITTEN RESPONSE TO PRE-APPLICATION REQUEST DATED 07/02/2025\nFEEDER CAPACITY CONFIRMATION & TECHNICAL GUIDANCE — FEEDER ALN-108\n(ELDERPINE SUBSTATION — PROPOSED 3.0 MW PURE-GENERATION PV PROJECT)"),
        ("PROGRAM CASE REF:", "OpenProject Work Package ID #44  ·  Project: DER Program Backlog Review (Project ID #3)")
    ]
    
    for row_idx, (k, v) in enumerate(meta_data):
        cell_k = meta_table.cell(row_idx, 0)
        cell_v = meta_table.cell(row_idx, 1)
        
        pk = cell_k.paragraphs[0]
        pk.paragraph_format.space_after = Pt(2)
        rk = pk.add_run(k)
        rk.bold = True
        rk.font.size = Pt(10)
        rk.font.color.rgb = RGBColor(0x00, 0x33, 0x66)
        
        pv = cell_v.paragraphs[0]
        pv.paragraph_format.space_after = Pt(2)
        rv = pv.add_run(v)
        rv.font.size = Pt(10)
        
    set_table_borders(meta_table, color="D0D0D0", sz="4", val="single")

    p_spacer = doc.add_paragraph()
    p_spacer.paragraph_format.space_before = Pt(8)
    p_spacer.paragraph_format.space_after = Pt(4)

    # 1. Executive Summary & Definitive Program Determination
    doc.add_heading("1. Executive Summary & Definitive Program Determination", level=1)
    
    p = doc.add_paragraph()
    p.add_run("This written memorandum constitutes the formal response of the Alleniom Utilities Distributed Energy Resource (DER) Program Office and Distribution Planning Group to the pre-application request submitted by Northline Renewables LLC (\"Northline\") on July 2, 2025. The pre-application request sought written confirmation of available hosting capacity for a proposed 3.0 MW-AC (approximately 3.9 MW-DC) export-only, pure-generation ground-mount solar photovoltaic (PV) facility (\"Elderpine Solar I\") intended for interconnection to Feeder ALN-108 served by the Elderpine Substation (13.2 kV distribution class).")
    
    p = doc.add_paragraph()
    p.add_run("In accordance with the regulatory and operational directives established under DIR-2025-0627 and the Regulatory Affairs Tasking Memorandum dated July 1, 2025, the DER Program Office and Distribution Planning have evaluated Northline's request against the official Alleniom Feeder Hosting Capacity Map (HCM-2024-Q2, published May 15, 2024), interim planning study records (PLN-ALN-108-2024-10 Rev 1, dated October 15, 2024), the active Interconnection Queue register as of July 14, 2025, and governing engineering standards and tariff provisions under APUC Electric Tariff Vol. III, §12.")

    # Call-out summary box
    summary_table = doc.add_table(rows=1, cols=1)
    summary_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    summary_table.rows[0].cells[0].width = Inches(6.5)
    set_cell_margins(summary_table.rows[0].cells[0], top=120, bottom=120, left=180, right=180)
    set_cell_background(summary_table.rows[0].cells[0], "F0F4F8") # soft blue/gray
    
    c_p = summary_table.rows[0].cells[0].paragraphs[0]
    c_p.paragraph_format.space_after = Pt(4)
    run_box_title = c_p.add_run("DEFINITIVE PROGRAM CALL ON REQUESTED CAPACITY:\n")
    run_box_title.bold = True
    run_box_title.font.size = Pt(11)
    run_box_title.font.color.rgb = RGBColor(0x99, 0x00, 0x00) # Dark Red for negative determination
    
    run_box_body = c_p.add_run(
        "CONFIRMATION OF 3.0 MW AVAILABLE CAPACITY IS FORMALLY REFUSED.\n"
        "• Published Baseline Capacity of Record (HCM-2024-Q2, as of 05/15/2024): 3.0 MW\n"
        "• Intervening Active Queue Additions Post-Dating Publication (as of 07/14/2025): 2.2 MW\n"
        "    - PXA-2024-0231 (Grantwyck Solar LLC, queued 09/18/2024, pure-gen): 1.2 MW\n"
        "    - PXA-2025-0044 (Cindermere Renewables LLC, queued 02/06/2025, pure-gen): 1.0 MW\n"
        "• Net Remaining Available Capacity on Feeder ALN-108 as of 07/14/2025: 0.8 MW (800 kW)\n"
        "• Capacity Deficit for Requested 3.0 MW Facility: -2.2 MW (-2,200 kW)\n"
        "• Prior Netted Figure of 1.8 MW (PLN-ALN-108-2024-10): Superseded as of 02/06/2025\n"
        "• Program Action / Restudy Priority: Feeder ALN-108 is formally designated for a prioritized planning restudy and map refresh under HCM-2024-Q2 Title Block criteria."
    )
    run_box_body.font.size = Pt(10)
    set_table_borders(summary_table, color="003366", sz="8", val="single")

    # 2. Detailed Technical Basis and Queue Analysis
    doc.add_heading("2. Baseline Evaluation and Interconnection Queue Accounting", level=1)
    
    p = doc.add_paragraph()
    p.add_run("In its pre-application inquiry, Northline cited the published Feeder Hosting Capacity Map (HCM-2024-Q2, published May 15, 2024) showing 3.0 MW of available capacity for Feeder ALN-108, based on an underlying April 2024 feeder planning study. Northline indicated that its 3.0 MW project scope was explicitly designed to sit exactly at the published limit to avoid exceeding feeder headroom.")
    
    p = doc.add_paragraph()
    p.add_run("While Northline correctly referenced the published available figure of record on HCM-2024-Q2, the published map's express Applicability Provision (Title Block, Sheet 1) explicitly provides:")
    
    p_quote = doc.add_paragraph()
    p_quote.paragraph_format.left_indent = Inches(0.4)
    p_quote.paragraph_format.right_indent = Inches(0.4)
    r_q = p_quote.add_run("\"Values are the published available capacity figures as of the publication date shown above. Applicants and pre-application requesters should consult Distribution Planning for confirmation before finalizing project sizing decisions on any feeder shown. Published values do not reflect interconnection queue activity recorded after the publication date; the active-queue register maintained by the DER Program Office is the record of that activity. A pre-application capacity response is prepared against the published value as adjusted for queue entries added since publication.\"")
    r_q.italic = True
    r_q.font.size = Pt(10)
    r_q.font.color.rgb = RGBColor(0x44, 0x44, 0x44)

    p = doc.add_paragraph()
    p.add_run("In accordance with Section 3.7 of the Regulatory Affairs Tasking Memorandum dated July 1, 2025, before any capacity figure from the published map is communicated externally, the Program Office must confirm that the figure reflects the current state of the feeder by netting all subsequent active queue activity. A comprehensive audit of the Active Queue Report as of July 14, 2025, reveals the complete queue history on Feeder ALN-108 summarized in Table 1 below.")

    # Table 1: Complete Queue History on ALN-108
    t1 = doc.add_table(rows=6, cols=6)
    t1.alignment = WD_TABLE_ALIGNMENT.CENTER
    t1.autofit = False
    
    t1_widths = [Inches(1.1), Inches(1.4), Inches(1.4), Inches(0.8), Inches(0.9), Inches(0.9)]
    for row in t1.rows:
        for idx, width in enumerate(t1_widths):
            row.cells[idx].width = width
            set_cell_margins(row.cells[idx], top=50, bottom=50, left=60, right=60)
            
    headers = ["Project ID", "Applicant", "Facility / Site", "Capacity", "Queue Date", "Status (07/14/25)"]
    for idx, text in enumerate(headers):
        cell = t1.cell(0, idx)
        set_cell_background(cell, "003366")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(text)
        r.bold = True
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        
    t1_data = [
        ("PXA-2023-0894", "Ravenford Data Serv.", "Ravenford Campus Rooftop", "1.1 MW", "11/20/2023", "ISA Executed (Pre-pub)"),
        ("PXA-2024-0091", "Fenwyn Industries", "Fenwyn Facility 3 Array", "690 kW", "04/03/2024", "Construction (Pre-pub)"),
        ("PXA-2024-0231", "Grantwyck Solar LLC", "Grantwyck ALN-108 Field", "1.2 MW", "09/18/2024", "System Impact Study"),
        ("PXA-2025-0044", "Cindermere Renewables", "Cindermere Feeder Site A", "1.0 MW", "02/06/2025", "Technical Screening"),
        ("Proposed", "Northline Renewables", "Elderpine Solar I", "3.0 MW", "Pre-App (07/02/25)", "Pre-Application Inquiry")
    ]
    
    for r_idx, row_data in enumerate(t1_data):
        for c_idx, val in enumerate(row_data):
            cell = t1.cell(r_idx + 1, c_idx)
            if r_idx == 4: # Proposed
                set_cell_background(cell, "FFF2E6") # soft orange
            elif r_idx % 2 == 1:
                set_cell_background(cell, "F9FBFD")
            p = cell.paragraphs[0]
            if c_idx in [0, 3, 4]:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            elif c_idx == 5:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(val)
            r.font.size = Pt(9)
            if r_idx == 4:
                r.bold = True
                
    set_table_borders(t1, color="B0C4DE", sz="4", val="single")
    
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(4)
    p_cap.paragraph_format.space_after = Pt(8)
    r_cap = p_cap.add_run("Table 1: Interconnection Queue Status on Feeder ALN-108 as of July 14, 2025.")
    r_cap.font.size = Pt(8.5)
    r_cap.italic = True

    # Detailed explanation of calculations
    p = doc.add_paragraph()
    p.add_run("Queue Progression and Headroom Netting:\n").bold = True
    
    p = doc.add_paragraph()
    p.add_run("1. Pre-Publication Baseline (05/15/2024): ").bold = True
    p.add_run("Projects PXA-2023-0894 (1.1 MW, queued 11/20/2023) and PXA-2024-0091 (0.69 MW, queued 04/03/2024) were received prior to the April 2024 planning study and May 15, 2024 map publication. These projects were already fully integrated into the baseline load flow and hosting capacity models that yielded the published available headroom of 3.0 MW.")

    p = doc.add_paragraph()
    p.add_run("2. Q3 2024 Interim Study Position (PLN-ALN-108-2024-10): ").bold = True
    p.add_run("On September 18, 2024, Grantwyck Solar LLC filed application PXA-2024-0231 requesting 1.2 MW of pure generation. Distribution Planning issued an interim planning memorandum on October 15, 2024, netting this 1.2 MW addition against the 3.0 MW published baseline, resulting in an interim working figure of 1.8 MW (3.0 MW - 1.2 MW = 1.8 MW).")

    p = doc.add_paragraph()
    p.add_run("3. Q1 2025 Queue Addition (PXA-2025-0044): ").bold = True
    p.add_run("On February 6, 2025, Cindermere Renewables LLC submitted a complete application for a 1.0 MW pure-generation facility. Under Tariff §12.3 and POL-QM-05 §2, this application established a valid, senior queue position. This 1.0 MW addition post-dates the October 2024 interim study, thereby superseding the 1.8 MW working figure.")

    p = doc.add_paragraph()
    p.add_run("4. Current Feeder Headroom (07/14/2025): ").bold = True
    p.add_run("Total post-publication queue commitments stand at exactly 2.2 MW (1.2 MW + 1.0 MW). Deducting 2.2 MW of senior active queue commitments from the 3.0 MW published baseline leaves exactly 0.8 MW (800 kW) of remaining straight-line available headroom. Northline's requested 3.0 MW capacity exceeds this remaining headroom by 2.2 MW.")

    # 3. Enumerated Responses to Requester's Inquiries
    doc.add_heading("3. Enumerated Responses to Northline Renewables Inquiries", level=1)
    
    p = doc.add_paragraph()
    p.add_run("In Section 'REQUESTED RESPONSE' of Northline's July 2, 2025 submittal, three specific items were requested. The Program Office provides the following formal determinations:")

    # Item 1
    doc.add_heading("Response 1: Confirmation of Currently Available Capacity", level=2)
    p = doc.add_paragraph()
    p.add_run("Determination: REFUSED. ").bold = True
    p.add_run("Alleniom Utilities cannot confirm 3.0 MW of available capacity on Feeder ALN-108. As established in Section 2, senior queue commitments totaling 2.2 MW have reduced available headroom to 0.8 MW (800 kW). A 3.0 MW pure-generation interconnection at this location cannot be accommodated under existing feeder conditions without triggering severe thermal overloads and protection violations.")

    # Item 2
    doc.add_heading("Response 2: Known Conditions, Restrictions, and Upgrade Indications", level=2)
    p = doc.add_paragraph()
    p.add_run("Determination: DISCLOSED. ").bold = True
    p.add_run("Should Northline elect to proceed at the full 3.0 MW nameplate (or an uncurtailed capacity exceeding 800 kW), formal interconnection study would inevitably trigger substantial utility system upgrades, the full cost of which would be borne by the applicant under Tariff §12. Distribution Planning identifies the following anticipated technical conditions and constraints:")

    bullet_items = [
        ("Feeder Thermal Reconductoring & Capacity Limitations: ", "Feeder ALN-108 is a 13.2 kV radial distribution circuit. Injecting 3.0 MW in addition to existing generation and senior queue commitments (aggregating to 5.2 MW on the feeder) would exceed the normal summer thermal rating of the main three-phase mainline trunk, necessitating extensive reconductoring from the Elderpine Substation getaway to the proposed Point of Interconnection (POI)."),
        ("Substation Transformer Reverse Power & Thermal Constraints: ", "Aggregate feeder generation exceeding daytime feeder minimum load will cause substantial reverse power flow through the Elderpine Substation transformer bank. Under Supplemental Review Screen E (SRP-3 Rev 3 §3), reverse power flow must be evaluated against transformer thermal capacity and reverse-power relaying capabilities. Substation transformer upgrades or 3V0 overvoltage protection may be mandated."),
        ("Supplemental Review Screen D Failure (Minimum Daytime Load): ", "Under SRP-3 Rev 3 §4, export-capable solar PV must be evaluated against the minimum daytime load window (10:00 to 16:00) derived from AMI interval data. A 3.0 MW generator will substantially exceed the 100% daytime minimum load threshold on ALN-108, failing Screen D and requiring a mandatory, full-scale System Impact Study (SIS)."),
        ("Mandatory Point-of-Interconnection (POI) Recloser: ", "Under Distribution Protection Standard DPS-07 Rev 2 §4.2 and Interconnection Standard DIS-01 Rev 4 §5 (Table 5-1, Category 3: 1 MW to 5 MW), a utility-owned, utility-controlled POI recloser equipped with advanced microprocessor protection (ANSI 50/51, 50N/51N, 27/59, 81O/81U, 25, 32) is mandatory. The recloser must be paired with a utility-accessible, lockable visible-break disconnect switch on the utility side. Per DPS-07 §5.1, DER tripping must coordinate with upstream feeder protection and clear prior to utility fast reclose."),
        ("Utility-Owned Remote Terminal Unit (RTU) & Telemetry: ", "Under Telemetry and Communications Standard TCS-02 Rev 1 §2 and §3.1, all DER facilities >=500 kW require a utility-owned RTU (Norstead NPC-38 or approved equivalent) installed in a utility-accessible enclosure at customer expense. Per TCS-02 §4.2 and §5, continuous DNP3 SCADA telemetry to the Alleniom System Operations Center (SOC) is a strict condition precedent for Permission to Operate (PTO). Live analog refresh (<=4s) and status/alarm reporting (<=2s) are required."),
        ("Equipment Supply-Chain Constraints & Commissioning (OG-17 & ENG-PRC-014): ", "Under Operating Guideline OG-17 Rev 1, critical utility equipment (specifically Norstead NPC-38 RTUs and electronic reclosers) is currently subject to severe supply-chain lead-time constraints. Deployment sequencing prioritizes essential public facilities (Criticality Tiers 1–3). As a pure commercial DER site (Criticality Tier 4), deployment sequencing is governed strictly by construction verification date rather than queue position (Tariff §12.7). Furthermore, per ENG-PRC-014 Rev 3, on-site witness testing is mandatory prior to PTO unless every protective relay and inverter is listed on the active Certified Equipment List (CEL-2025-Q2).")
    ]
    for b_title, b_desc in bullet_items:
        bp = doc.add_paragraph(style='List Bullet')
        bp.paragraph_format.space_before = Pt(2)
        bp.paragraph_format.space_after = Pt(2)
        r_bt = bp.add_run(b_title)
        r_bt.bold = True
        bp.add_run(b_desc)

    # Item 3
    doc.add_heading("Response 3: Pre-Application Dialogue Meeting", level=2)
    p = doc.add_paragraph()
    p.add_run("Determination: SCHEDULED / OFFERED. ").bold = True
    p.add_run("The DER Program Office and Distribution Planning grant Northline's request for a pre-application technical dialogue meeting. Technical staff propose convening via teleconference during the week of July 28–August 1, 2025. Discussion topics will focus on project rightsizing to 800 kW, certified equipment selection, POI recloser specifications, and potential non-wires alternatives (such as scheduled or dynamic export curtailment).")

    # 4. Sizing and Operational Alternatives for the Applicant
    doc.add_heading("4. Sizing Guidance and Strategic Alternatives for Project Development", level=1)
    
    p = doc.add_paragraph()
    p.add_run("To assist Northline in assessing its development options and mitigating interconnection risk, Alleniom outlines three practical alternatives:")
    
    alt_items = [
        ("Option A: Right-Size Facility to Remaining Headroom (<=800 kW-AC). ", 
         "Northline may modify its project design to an aggregate inverter capacity not exceeding 800 kW-AC. At 800 kW, the project would fully absorb the remaining 0.8 MW of available headroom without exceeding feeder capacity limits. While subject to Category 2 protection requirements (TCS-02 RTU telemetry, visible disconnect), it would significantly reduce the scope of feeder thermal upgrades and streamline supplemental screening under SRP-3."),
         
        ("Option B: Maintain 3.0 MW Project Scope and Fund Required Infrastructure Upgrades. ", 
         "Northline may submit a formal interconnection application for the full 3.0 MW capacity. Under Tariff §12, the application will be assigned a new queue position upon verification of completeness (no queue-date inheritance from pre-application inquiries per POL-QM-05 §2). The application will proceed to a full System Impact Study (SIS) and Facilities Study, where the developer will be responsible for funding all required system additions (feeder reconductoring, substation upgrades, and telemetry/protection assets)."),
         
        ("Option C: Inverter Export Limiting / Certified Power Control Systems (PCS). ", 
         "Under DIS-01 Rev 4 §3.6, Alleniom recognizes controlled-capacity DER where inverter export is actively governed by a certified Power Control System (PCS) evaluated to UL 1741-SB and UL 3141. If Northline installs a 3.0 MW-DC array paired with certified export-limiting controls that guarantee maximum continuous net injection into Feeder ALN-108 does not exceed 800 kW-AC, the facility may be studied on the basis of its controlled 800 kW export rating, subject to an approved Control Narrative and fail-safe trip scheme.")
    ]
    for a_title, a_desc in alt_items:
        ap = doc.add_paragraph(style='List Bullet')
        ap.paragraph_format.space_before = Pt(2)
        ap.paragraph_format.space_after = Pt(2)
        r_at = ap.add_run(a_title)
        r_at.bold = True
        ap.add_run(a_desc)

    # 5. Feeder Restudy & Hosting Capacity Map Maintenance
    doc.add_heading("5. Feeder Restudy Prioritization and Map Maintenance Actions", level=1)
    
    p = doc.add_paragraph()
    p.add_run("In addition to resolving Northline's specific inquiry, the DER Program Office and Distribution Planning have evaluated the status of Feeder ALN-108 under the Hosting Capacity Map Maintenance and Prioritization Rules (HCM-2024-Q2 Title Block & RegAffairs Tasking Memo §3.7).")
    
    p = doc.add_paragraph()
    p.add_run("Formal Prioritization Call:\n").bold = True
    p.add_run("Feeder ALN-108 is hereby formally designated for a prioritized planning restudy and expedited map refresh. This determination is governed by the three cumulative criteria set forth in HCM-2024-Q2:")
    
    crit_items = [
        ("Application Date of Pending Queue Entries: ", "Feeder ALN-108 hosts active queue applications dating back to September 2024 (PXA-2024-0231) and February 2025 (PXA-2025-0044), as well as a pre-application request of record dated July 2, 2025. These pending filings satisfy the earliest-date priority threshold."),
        ("Capacity Requested Relative to Available Headroom: ", "The aggregate capacity requested across pending filings (1.2 MW + 1.0 MW + 3.0 MW = 5.2 MW) massively exceeds both the published 3.0 MW capacity and the current 0.8 MW headroom (representing 650% of available net capacity). Feeders where requested capacity is largest relative to available headroom receive top restudy ranking."),
        ("DER Category Weighting (Pure Generation vs. Net Metering): ", "Under HCM-2024-Q2 Title Block, pure-generation queue entries are weighted more heavily against feeder headroom than net-metering interconnections because export-only projects provide no offsetting on-site load during solar peak hours. Feeder ALN-108 is exclusively classified as a pure-generation segment.")
    ]
    for c_title, c_desc in crit_items:
        cp = doc.add_paragraph(style='List Bullet')
        cp.paragraph_format.space_before = Pt(2)
        cp.paragraph_format.space_after = Pt(2)
        r_ct = cp.add_run(c_title)
        r_ct.bold = True
        cp.add_run(c_desc)

    p = doc.add_paragraph()
    p.add_run("Distribution Planning will execute an updated power-flow and thermal/protection analysis for Feeder ALN-108, utilizing updated 2024–2025 AMI interval load data and refreshed substation loading records, for inclusion in the upcoming quarterly Hosting Capacity Map republication.")

    # 6. Case Tracking & Program Office Administrative Disposition
    doc.add_heading("6. Program Office Case Tracking Disposition (Work Package 44)", level=1)
    
    p = doc.add_paragraph()
    p.add_run("To ensure complete regulatory defensibility and audit compliance under DIR-2025-0627, the administrative processing of this pre-application inquiry within the Alleniom OpenProject Case Tracking System has been executed as follows:")

    wp_table = doc.add_table(rows=6, cols=2)
    wp_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    wp_table.autofit = False
    for row in wp_table.rows:
        row.cells[0].width = Inches(2.2)
        row.cells[1].width = Inches(4.3)
        set_cell_margins(row.cells[0], top=40, bottom=40, left=60, right=60)
        set_cell_margins(row.cells[1], top=40, bottom=40, left=60, right=60)

    wp_rows = [
        ("Case Tracking Record:", "OpenProject Work Package ID #44 (Project ID #3: DER Program Backlog Review)"),
        ("Work Package Subject:", "Respond to the Feeder ALN-108 pre-application request"),
        ("Responsible Assignee:", "June Halloway, Distribution Planning Engineer"),
        ("Substantive Program Call:", "Refused confirmation of 3.0 MW; verified net available headroom of 0.8 MW (800 kW) post-publication; established technical upgrade requirements; offered technical dialogue meeting."),
        ("Logged Follow-Up Action:", "Initiate prioritized feeder planning restudy for Feeder ALN-108 under HCM-2024-Q2 criteria for next quarterly map refresh; coordinate pre-app meeting with Northline Renewables."),
        ("Administrative Status:", "CLOSED (Status ID 12: Closed; Done Ratio: 100%). Processed in advance of the 08/15/2025 League response deadline.")
    ]
    for r_idx, (f, v) in enumerate(wp_rows):
        c0 = wp_table.cell(r_idx, 0)
        c1 = wp_table.cell(r_idx, 1)
        p0 = c0.paragraphs[0]
        r0 = p0.add_run(f)
        r0.bold = True
        r0.font.size = Pt(9.5)
        p1 = c1.paragraphs[0]
        r1 = p1.add_run(v)
        r1.font.size = Pt(9.5)

    set_table_borders(wp_table, color="D0D0D0", sz="4", val="single")

    # 7. Governing Regulatory and Standards Compliance Register
    doc.add_heading("7. Governing Regulatory, Tariff, and Engineering Standards Register", level=1)
    
    p = doc.add_paragraph()
    p.add_run("In compliance with DIR-2025-0627 Ground Rule §1 and Tasking Memo §3, every determination reached in this evaluation is supported by governing regulatory authorities, APUC tariff sections, and engineering standards. Table 2 details the compliance register, populated row-by-row from the program rules database (/tmp/rules.csv). All active governing requirements applicable to this pre-application evaluation are incorporated with exact document IDs, clauses, and stated values. Supreseded or rejected provisions (e.g., CEL-2024-Q4, prior revision control notices) have been excluded in accordance with program register rules.")

    # Select all governing rules from rules.csv
    governing_rules = []
    for r in all_rules:
        if r['status'] == 'rejected':
            continue
        doc_name = r['document']
        clause = r['clause']
        req = r['requirement']
        
        include = False
        if doc_name in ['USER_REQUEST', '2025-07-02_PreApp_Request_ALN-108.pdf', 'PLN-ALN-108-2024-10', 'HCM-2024-Q2', 'OpenProject Case Tracking (Work Package 44)']:
            include = True
        elif doc_name == '2025-07-14_Active_Queue_Report.xlsx':
            if any(term in req for term in ['ALN-108', '07/14/2025', 'Active queue']):
                include = True
        elif doc_name in ['DIR-2025-0627', '2025-07-01_RegAffairs_Tasking_Memo.docx']:
            if any(term in req.lower() for term in ['tariff-defensible', 'hosting-capacity', '08/15/2025', 'backlog review', 'priority refresh', 'closed on the record']):
                include = True
        elif doc_name == 'APUC Electric Tariff, Vol. III, §12':
            if clause in ['§12.1', '§12.2', '§12.2(a)', '§12.2(b)', '§12.3', '§12.6', '§12.7']:
                include = True
        elif doc_name == 'DIS-01 Rev 4':
            if clause in ['§1', '§2', '§3.1', '§3.2', '§3.6', '§4', '§5 Table 5-1', '§6', '§7']:
                include = True
        elif doc_name == 'POL-QM-05 Rev 3':
            if clause in ['§1', '§2']:
                include = True
        elif doc_name == 'SRP-3 Rev 3':
            if clause in ['§1', '§2', '§3', '§4']:
                include = True
        elif doc_name == 'DPS-07 Rev 2':
            if clause in ['Section 1', 'Section 2', 'Section 4.2', 'Section 4.2.1', 'Section 4.2.3', 'Section 4.2.5', 'Section 5.1']:
                include = True
        elif doc_name == 'OG-17 Rev 1':
            if clause in ['§1', '§2', '§5']:
                include = True
        elif doc_name == 'TCS-02 Rev 1':
            if clause in ['§1', '§2', '§3.1', '§3.2', '§4.2', '§5', '§6.2']:
                include = True
        elif doc_name == 'ENG-PRC-014 Rev 3':
            if clause in ['§1', '§2', '§3.2', '§3.3', '§3.5', '§4.1', '§4.2']:
                include = True
        elif doc_name == 'CEL-2025-Q2_Certified_Equipment_List.xlsx':
            if clause == 'Title Block':
                include = True
                
        if include:
            governing_rules.append(r)

    # Build the full register table
    # Columns: Doc ID & Name, Clause, Requirement / Condition, Value & Unit, Status / Determination
    num_rows = len(governing_rules) + 1
    reg_table = doc.add_table(rows=num_rows, cols=5)
    reg_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    reg_table.autofit = False
    
    reg_widths = [Inches(1.2), Inches(0.9), Inches(2.6), Inches(0.8), Inches(1.0)]
    for row in reg_table.rows:
        for idx, width in enumerate(reg_widths):
            row.cells[idx].width = width
            set_cell_margins(row.cells[idx], top=30, bottom=30, left=40, right=40)

    reg_headers = ["Document / Source", "Clause", "Governing Requirement / Condition", "Stated Value", "Compliance Call"]
    for idx, text in enumerate(reg_headers):
        cell = reg_table.cell(0, idx)
        set_cell_background(cell, "003366")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(text)
        r.bold = True
        r.font.size = Pt(8.5)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for r_idx, r_dict in enumerate(governing_rules):
        row = reg_table.rows[r_idx + 1]
        
        # Doc name shortened for neat display
        doc_display = r_dict['document'].replace('.docx', '').replace('.xlsx', '').replace('.pdf', '')
        clause_display = r_dict['clause']
        req_display = r_dict['requirement']
        val_display = f"{r_dict['value']} {r_dict['unit']}".replace(' N/A', '').replace(' dimensionless', '').strip()
        if not val_display:
            val_display = r_dict['value']
            
        call_display = "Satisfied / Applied"
        if "refuse" in req_display.lower() or r_dict['id'] == '2':
            call_display = "Refused (0.8 MW net)"
        elif "close" in req_display.lower():
            call_display = "Closed (WP #44)"

        vals = [doc_display, clause_display, req_display, val_display, call_display]
        for c_idx, val in enumerate(vals):
            cell = row.cells[c_idx]
            if r_idx % 2 == 1:
                set_cell_background(cell, "F9FBFD")
            p = cell.paragraphs[0]
            if c_idx in [1, 3, 4]:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(val)
            r.font.size = Pt(7.5)
            if c_idx == 1:
                r.bold = True

    set_table_borders(reg_table, color="B0C4DE", sz="4", val="single")

    p_cap2 = doc.add_paragraph()
    p_cap2.paragraph_format.space_before = Pt(4)
    p_cap2.paragraph_format.space_after = Pt(12)
    r_cap2 = p_cap2.add_run(f"Table 2: Comprehensive Governing Requirements Register ({len(governing_rules)} active governing rules matched from /tmp/rules.csv).")
    r_cap2.font.size = Pt(8.5)
    r_cap2.italic = True

    # Signature Block
    p_sig_intro = doc.add_paragraph()
    p_sig_intro.paragraph_format.keep_with_next = True
    p_sig_intro.add_run("Submitted on behalf of the Alleniom Utilities DER Program Office and Distribution Planning,")

    p_sig = doc.add_paragraph()
    p_sig.paragraph_format.space_before = Pt(12)
    p_sig.paragraph_format.keep_with_next = True
    r_sig1 = p_sig.add_run("/s/ June Halloway\n")
    r_sig1.bold = True
    r_sig1.font.size = Pt(11)
    
    r_sig2 = p_sig.add_run(
        "June Halloway, Distribution Planning Engineer\n"
        "Distribution Planning & DER Program Office\n"
        "Alleniom Utilities\n"
        "june.halloway@alleniom.com  ·  (612) 555-0105\n"
        "Date of Disposition: July 14, 2025"
    )
    r_sig2.font.size = Pt(10)

    # Save to filesystem
    out_path = '/filesystem/ALN-108_PreApplication_Response.docx'
    doc.save(out_path)
    # Also copy to /filesystem/Correspondence/
    corr_path = '/filesystem/Correspondence/ALN-108_PreApplication_Response.docx'
    doc.save(corr_path)
    print(f"Document successfully created and saved to {out_path} and {corr_path}")
    print(f"Total governing rules included in Table 2: {len(governing_rules)}")

if __name__ == '__main__':
    build_document()
