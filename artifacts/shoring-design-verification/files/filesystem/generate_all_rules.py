import os, sys, csv, re

rules = []
rule_id = 1

def add(doc, clause, req, val="", unit="", h_or_s="hard", applies="Block B Shoring / Plant-Room Excavation", status="active"):
    global rule_id
    doc = str(doc).strip()
    clause = str(clause).strip()
    req = str(req).strip()
    val = str(val).strip() if val is not None else ""
    unit = str(unit).strip() if unit is not None else ""
    h_or_s = str(h_or_s).strip().lower()
    applies = str(applies).strip()
    status = str(status).strip().lower()
    
    rules.append({
        "id": f"RULE-{rule_id:04d}",
        "document": doc,
        "clause": clause,
        "requirement": req,
        "value": val,
        "unit": unit,
        "hard_or_soft": h_or_s,
        "applies_to": applies,
        "status": status
    })
    rule_id += 1

# ==============================================================================
# 1. Brief Requirements
# ==============================================================================
b_doc = "Task Brief (User Request)"
add(b_doc, "Brief §1", "Item 048 on Package A register falls due on 07/20/2026", "07/20/2026", "date", "hard", "Verification Schedule / Register Item 048", "active")
add(b_doc, "Brief §1", "Block B plant-room excavation planned for 08/10/2026 cannot start until Item 048 is closed", "08/10/2026", "date", "hard", "Block B Plant-Room Excavation", "active")
add(b_doc, "Brief §1", "Item 048 is the Kesterline shoring design for Block B plant-room excavation", "Item 048", "", "hard", "Block B Plant-Room Shoring Design", "active")
add(b_doc, "Brief §1", "Verify Item 048 on its current revision against logged groundwater and subsurface conditions", "Rev.2", "", "hard", "Verification Basis", "active")
add(b_doc, "Brief §2", "Issue verification memo addressed to Rachel Marlbeck", "Rachel Marlbeck", "", "hard", "Verification Memorandum", "active")
add(b_doc, "Brief §2", "Keep memorandum sections per attached template", "Sections 1 to 5", "", "hard", "Verification Memorandum Format", "active")
add(b_doc, "Brief §2", "Set out basis applied, findings with working behind them, and disposition", "", "", "hard", "Verification Memorandum Content", "active")
add(b_doc, "Brief §2", "State which of design's checks can be carried forward as they stand and which, if any, cannot", "", "", "hard", "Design Checks Verification", "active")
add(b_doc, "Brief §2", "State what the excavation this item releases would do to permanent work already built at Block B", "", "", "hard", "Permanent Work Impact Assessment", "active")
add(b_doc, "Brief §2", "State what has to be produced before excavation can start and who has to produce it", "", "", "hard", "Pre-Excavation Deliverables & Responsibilities", "active")
add(b_doc, "Brief §2", "State what disposition means for 08/10/2026 excavation start", "", "", "hard", "Excavation Schedule Impact", "active")
add(b_doc, "Brief §2", "Give register response to record under A. Vance dated 07/20/2026", "07/20/2026", "date", "hard", "Register Entry", "active")
add(b_doc, "Brief §2", "State status item should carry, closing it only if verified", "Open / Closed", "", "hard", "Item 048 Register Status", "active")
add(b_doc, "Brief §2", "Save memo as /filesystem/Thelbridge_Verification_Memo_Item048_BlockB.docx", "/filesystem/Thelbridge_Verification_Memo_Item048_BlockB.docx", "path", "hard", "Deliverable Path", "active")

# ==============================================================================
# 2. Template
# ==============================================================================
t_doc = "Thelbridge_Verification_Memo_TEMPLATE_v2.docx"
add(t_doc, "Template Header", "Memorandum header must include To, From, Date, Subject", "To, From, Date, Subject", "", "hard", "Verification Memorandum Header", "active")
add(t_doc, "Section 1", "Section 1 Purpose: state verification register item addressed and what is being determined", "Section 1", "", "hard", "Verification Memorandum Section 1", "active")
add(t_doc, "Section 2", "Section 2 Documents Reviewed: list each document relied on by title and date", "Section 2", "", "hard", "Verification Memorandum Section 2", "active")
add(t_doc, "Section 3", "Section 3 Basis of Review: cite governing requirements by number and state basis of review applied", "Section 3", "", "hard", "Verification Memorandum Section 3", "active")
add(t_doc, "Section 4", "Section 4 Findings: number each finding; each finding cites document and page or sheet it rests on", "Section 4", "", "hard", "Verification Memorandum Section 4", "active")
add(t_doc, "Section 5", "Section 5 Conclusion and Recommendation: state determination, disposition recommended, and action required", "Section 5", "", "hard", "Verification Memorandum Section 5", "active")
add(t_doc, "Template Sign-off", "Sign-off block with Name, Title, Thelbridge Project Management Services - Owner's Representative, Date", "A. Vance", "", "hard", "Verification Memorandum Sign-off", "active")

# ==============================================================================
# 3. Kesterline Rev 2 Supplement (KE-L-2026-0713)
# ==============================================================================
k2_doc = "Kesterline_31-SH-B_Rev2_Supplement_KE-L-2026-0713.pdf"
add(k2_doc, "Section 1", "Date of supplement is 07/13/2026", "07/13/2026", "date", "hard", "Supplement Metadata", "active")
add(k2_doc, "Section 1", "Letter Reference is KE-L-2026-0713", "KE-L-2026-0713", "", "hard", "Supplement Metadata", "active")
add(k2_doc, "Section 1", "Addressed to Adrian Vance, Project Engineer, Thelbridge", "Adrian Vance", "", "hard", "Supplement Metadata", "active")
add(k2_doc, "Section 1", "Withdraws Rev.1 dry-excavation assumption", "Withdrawn", "", "hard", "Groundwater Assumptions", "active")
add(k2_doc, "Section 1", "Supersedes Submittal 31-SH-B Rev.1 Sections 3.4, 4.3, 5, 6, 7, 9, 10", "Table 1", "", "hard", "Supersession Scope", "active")
add(k2_doc, "Section 1", "Rev.1 Sections 1, 2, 3.1-3.3, 4.1, 4.2, 8, 11.3, 11.4, 12, 13 remain in force without modification", "Table 1", "", "hard", "Supersession Scope", "active")
add(k2_doc, "R2.1", "Working grade ground surface elevation is El. 750.0", "750.0", "ft", "hard", "Excavation Geometry", "active")
add(k2_doc, "R2.1", "Final excavation subgrade elevation is El. 726.0", "726.0", "ft", "hard", "Excavation Geometry", "active")
add(k2_doc, "R2.1", "Exposed wall height H is 24.0 ft", "24.0", "ft", "hard", "Excavation Geometry", "active")
add(k2_doc, "R2.1", "Design phreatic water table behind wall is El. 742.0", "742.0", "ft", "hard", "Groundwater Design", "active")
add(k2_doc, "R2.1", "Excavation side drained to subgrade El. 726.0 by sumps within sheeted pit", "726.0", "ft", "hard", "Excavation Drainage", "active")
add(k2_doc, "R2.1", "Confining clay aquitard extends from El. 738.0 to El. 720.0 (18.0 ft total thickness)", "18.0", "ft", "hard", "Stratigraphy", "active")
add(k2_doc, "R2.1", "Clay plug remaining below final subgrade El. 726.0 is 6.0 ft thick", "6.0", "ft", "hard", "Stratigraphy / Base Plug", "active")
add(k2_doc, "R2.1", "Top of confined dense sand and gravel aquifer is at El. 720.0", "720.0", "ft", "hard", "Stratigraphy / Aquifer", "active")
add(k2_doc, "R2.1", "Initial unpumped confined piezometric head is at El. 738.0 (18.0 ft artesian head above aquifer top)", "738.0", "ft", "hard", "Groundwater Design", "active")
add(k2_doc, "R2.1", "Four 8-in diameter pressure-relief wells (RW-B1, RW-B2, RW-B3, RW-B4) installed outside sheet line at four corners", "4", "wells", "hard", "Depressurization System", "active")
add(k2_doc, "R2.1", "Relief wells screened from El. 718.0 to El. 705.0 within dense sand and gravel aquifer", "718.0 to 705.0", "ft", "hard", "Depressurization System", "active")
add(k2_doc, "R2.1", "Relief wells continuous annular bentonite-cement grout seal from El. 721.0 to El. 738.0 across clay aquitard", "721.0 to 738.0", "ft", "hard", "Depressurization System", "active")
add(k2_doc, "R2.1", "Four relief wells actively pumped to hold confined piezometric head at or below El. 726.5 throughout excavation and substructure construction", "726.5", "ft", "hard", "Depressurization Criterion", "active")
add(k2_doc, "R2.1", "Pumping maintained until plant-room slab is cast", "cast", "", "hard", "Depressurization Operation", "active")
add(k2_doc, "R2.1", "Planned drawdown of confined head is 11.5 ft (738.0 - 726.5)", "11.5", "ft", "hard", "Depressurization Operation", "active")
add(k2_doc, "R2.1", "Three vibrating-wire piezometers (VW-B1, VW-B2, VW-B3) installed with sensor tips at El. 719.0 inside upper confined aquifer", "3", "piezometers", "hard", "Instrumentation", "active")
add(k2_doc, "R2.1", "Mandatory 72-hour confirmation hold enforced before excavating below El. 732.0", "72", "hours", "hard", "Construction Hold Point", "active")
add(k2_doc, "R2.1", "Continuous piezometer readings from VW-B1 through VW-B3 must confirm confined head <= El. 726.5 during 72-hour hold", "726.5", "ft", "hard", "Hold Point Acceptance Criterion", "active")
add(k2_doc, "R2.2", "Saturated unit weight of clay plug gamma_clay is 120 pcf", "120", "pcf", "hard", "Base Heave Parameters", "active")
add(k2_doc, "R2.2", "Unfactored clay plug weight W = 6.0 ft * 120 pcf = 720 psf", "720", "psf", "hard", "Base Heave Calculations", "active")
add(k2_doc, "R2.2", "Factored resisting plug weight 0.9W = 648 psf per DBM §6.2", "648", "psf", "hard", "Base Heave Calculations", "active")
add(k2_doc, "R2.2", "Controlled upward water pressure u at El. 726.5 = (726.5 - 720.0) * 62.4 = 405.6 psf", "405.6", "psf", "hard", "Base Heave Calculations", "active")
add(k2_doc, "R2.2", "Base heave factor of safety FS_heave = 0.9W / u = 648 / 405.6 = 1.60 >= 1.50 required per DBM §6.2", "1.60", "ratio", "hard", "Base Heave Factor of Safety", "active")
add(k2_doc, "R2.3", "Soil unit weights: 118 pcf (El. 750-738), 120 pcf (El. 738-720), 130 pcf (below El. 720)", "118, 120, 130", "pcf", "hard", "Lateral Earth Pressure", "active")
add(k2_doc, "R2.3", "Uniform surface surcharge of 250 psf per Rev.1 Section 4.1", "250", "psf", "hard", "Surcharge Loading", "active")
add(k2_doc, "R2.3", "Layered effective-stress soil + surcharge line load P_soil = 11,622.8 lb/ft with moment arm 10.681 ft about El. 745.5 (moment 124,141 ft-lb/ft)", "11622.8", "lb/ft", "hard", "Lateral Load Summary", "active")
add(k2_doc, "R2.3", "Hydrostatic water load El. 742 to 726 P_w = 7,987.2 lb/ft with moment arm 14.167 ft about El. 745.5 (moment 113,152 ft-lb/ft)", "7987.2", "lb/ft", "hard", "Hydrostatic Load Summary", "active")
add(k2_doc, "R2.3", "Total horizontal driving load above subgrade is 19,610 lb/ft", "19610", "lb/ft", "hard", "Lateral Load Summary", "active")
add(k2_doc, "R2.3", "Total driving moment about anchor at El. 745.5 is 237,293 ft-lb/ft", "237293", "ft-lb/ft", "hard", "Driving Moment", "active")
add(k2_doc, "R2.3", "Total vertical overburden stress behind wall at subgrade El. 726.0 sigma_v0 = 3,106 psf", "3106", "psf", "hard", "Vertical Overburden Stress", "active")
add(k2_doc, "R2.4", "Sheet-pile wall embedment depth D = 6.5 ft below subgrade El. 726.0", "6.5", "ft", "hard", "Toe Embedment", "active")
add(k2_doc, "R2.4", "Sheet-pile tip elevation lowered to El. 719.5 (total length 30.5 ft from El. 750.0 to 719.5)", "719.5", "ft", "hard", "Toe Embedment", "active")
add(k2_doc, "R2.4", "Rev.1 Section 13.1 item 3 amended to revised tip elevation El. 719.5", "719.5", "ft", "hard", "Specification Amendment", "active")
add(k2_doc, "R2.4", "Sheet piles driven with ICE 44B vibratory hammer with Delmag D19 finish", "ICE 44B / Delmag D19", "", "hard", "Driving Equipment", "active")
add(k2_doc, "R2.4", "Undrained shear strength of clay su = 1,400 psf per Rev.1 Section 3.2", "1400", "psf", "hard", "Soil Strength Parameters", "active")
add(k2_doc, "R2.4", "Uniform net passive resistance pn = 4*su - sigma_v0 = 4(1400) - 3106 = 2,494.0 psf", "2494.0", "psf", "hard", "Passive Earth Pressure", "active")
add(k2_doc, "R2.4", "Unfactored passive toe resistance Pp = 2494.0 * 6.5 = 16,211 lb/ft acting at mid-embedment El. 722.75", "16211", "lb/ft", "hard", "Passive Toe Resistance", "active")
add(k2_doc, "R2.4", "Moment arm about anchor at El. 745.5 zp = 745.5 - 722.75 = 22.75 ft", "22.75", "ft", "hard", "Passive Moment Arm", "active")
add(k2_doc, "R2.4", "Resisting passive moment MR = 16211 * 22.75 = 368,800 ft-lb/ft", "368800", "ft-lb/ft", "hard", "Passive Resisting Moment", "active")
add(k2_doc, "R2.4", "Rotational toe factor of safety FStoe = MR / MD = 368,800 / 237,293 = 1.55 >= 1.50 required", "1.55", "ratio", "hard", "Toe Factor of Safety", "active")
add(k2_doc, "R2.4", "Sheet-pile toe extends 0.5 ft into SW-GW stratum below El. 720.0 (tips bear below clay base)", "0.5", "ft", "hard", "Aquifer Penetration", "active")
add(k2_doc, "R2.4", "Sheet-pile wall not credited as cutoff against confined aquifer flow", "Not credited", "", "hard", "Groundwater Cutoff Limitation", "active")
add(k2_doc, "R2.4", "Sheet interlocks sealed over aquitard interval per GIR Section 9.6", "Sealed", "", "hard", "Interlock Sealing", "active")
add(k2_doc, "R2.5", "Single row of tieback ground anchors at waler elevation El. 745.5 inclined at 20° below horizontal at 6 ft centres", "6.0", "ft", "hard", "Anchor Layout", "active")
add(k2_doc, "R2.5", "Each anchor detailed with 25 ft free length and 24 ft bond length (49 ft total anchor length)", "49.0", "ft", "hard", "Anchor Dimensions", "active")
add(k2_doc, "R2.5", "Crediting allowable passive toe resistance Pp,allow = 16211 / 1.50 = 10,807 lb/ft", "10807", "lb/ft", "hard", "Toe Support Reaction", "active")
add(k2_doc, "R2.5", "Required horizontal anchor reaction Th = 19610 - 10807 = 8,803 lb/ft", "8803", "lb/ft", "hard", "Anchor Load Calculation", "active")
add(k2_doc, "R2.5", "Design anchor working load Tdesign = (8803 * 6.0) / cos(20°) = 56,208 lb = 56.2 kips", "56.2", "kips", "hard", "Design Anchor Working Load", "active")
add(k2_doc, "R2.5", "Anchor bond length 24 ft in 6.0-in nominal drill hole pressure-grouted at design bond stress tau_bond = 20 psi per FHWA-IF-99-015 Table 4", "20", "psi", "hard", "Anchor Bond Parameters", "active")
add(k2_doc, "R2.5", "Temporary drill casing advanced and grouted over aquitard interval to seal against artesian seepage", "Grout seal", "", "hard", "Anchor Installation Sealing", "active")
add(k2_doc, "R2.5", "Ultimate bond capacity Qult = pi * dh * Lb * tau_bond = 108,573 lb = 108.6 kips", "108.6", "kips", "hard", "Ultimate Bond Capacity", "active")
add(k2_doc, "R2.5", "Anchor bond factor of safety FSanchor = 108.6 / 56.2 = 1.93", "1.93", "ratio", "hard", "Anchor Factor of Safety", "active")
add(k2_doc, "R2.5", "Anchor tendon: (4) 0.6-in Grade 270 strand with design strength 140 kips per Rev.1 Section 10.1", "(4) 0.6-in Gr 270", "strands", "hard", "Anchor Tendon Specification", "active")
add(k2_doc, "R2.5", "Each anchor proof tested to 1.33 * 56.2 = 74.8 kips", "74.8", "kips", "hard", "Anchor Proof Test Load", "active")
add(k2_doc, "R2.5", "Each anchor locked off at 0.75 * 56.2 = 42.2 kips", "42.2", "kips", "hard", "Anchor Lock-Off Load", "active")
add(k2_doc, "R2.6", "PZ-35 Grade 50 section retained (Fy = 50 ksi, Sx = 48.5 in3/ft)", "PZ-35 Gr 50", "", "hard", "Sheet Pile Section", "active")
add(k2_doc, "R2.6", "Allowable bending stress Fb = 0.60 * Fy = 30.0 ksi per AISC 360-16 Chapter F", "30.0", "ksi", "hard", "Allowable Bending Stress", "active")
add(k2_doc, "R2.6", "Allowable flexural capacity Mallow = (30.0 * 48.5) / 12 = 121 kip-ft/ft", "121", "kip-ft/ft", "hard", "Allowable Flexural Capacity", "active")
add(k2_doc, "R2.6", "Point of zero shear occurs at El. 733.1 with maximum flexural demand Mmax = 62.4 kip-ft/ft", "62.4", "kip-ft/ft", "hard", "Maximum Bending Demand", "active")
add(k2_doc, "R2.6", "Flexural factor of safety FSflex = 121 / 62.4 = 1.94 >= 1.50 required per Rev.1 §11.2", "1.94", "ratio", "hard", "Flexural Factor of Safety", "active")
add(k2_doc, "R2.7", "Predicted maximum lateral wall deflection delta_max = 1.3 in at El. 738.0", "1.3", "in", "soft", "Wall Deflection Estimate", "active")
add(k2_doc, "R2.7", "Allowable deflection criterion is H/200 = 288/200 = 1.44 in (delta_max < 1.44 in)", "1.44", "in", "hard", "Allowable Deflection Limit", "active")
add(k2_doc, "R2.7", "Active construction monitoring enforces mandatory stop-work trigger if piezometers read above El. 727.0 during excavation below El. 732.0", "727.0", "ft", "hard", "Piezometer Stop-Work Trigger", "active")
add(k2_doc, "R2.7", "If any piezometer exceeds El. 727.0, excavation operations cease immediately until head restored to <= El. 726.5", "726.5", "ft", "hard", "Stop-Work Action Protocol", "active")
add(k2_doc, "R2.8", "Relief-well installation, 72-hour piezometer confirmation, and anchor proof tests are hold points in Contractor sequence", "Hold Points", "", "hard", "Contractor Sequence Hold Points", "active")
add(k2_doc, "Seal", "Sealed by Byron A. Halvard, PE, Ohio PE #E-58730 on 07/13/2026", "E-58730", "", "hard", "Professional Engineer Seal", "active")

# ==============================================================================
# 4. Kesterline Rev 1 Calculations (Submittal 31-SH-B Rev.1)
# ==============================================================================
k1_doc = "Submittal_31-SH-B_Shoring_Calculations_Rev1.pdf"
# In-force sections:
add(k1_doc, "Section 1.1", "Plant-room excavation rectangular pit approx 68 ft x 44 ft in plan", "68 x 44", "ft", "hard", "Excavation Geometry", "active")
add(k1_doc, "Section 1.1", "Working grade at El. 750.0 and plant-room subgrade at El. 726.0 (total depth 24 ft)", "24", "ft", "hard", "Excavation Geometry", "active")
add(k1_doc, "Section 1.2", "Driven steel sheet-pile wall with single row of pre-stressed tiebacks selected", "PZ-35 tied sheet pile", "", "hard", "System Selection", "active")
add(k1_doc, "Section 1.3", "Tieback anchor row elevation at El. 745.5", "745.5", "ft", "hard", "Anchor Elevation", "active")
add(k1_doc, "Section 2", "Governing codes include OBC 2024, AISC 360-16, ACI 318-19, PTI DC35.1, FHWA-IF-99-015, USACE EM 1110-2-2504", "OBC 2024 / Standards", "", "hard", "Governing Reference Standards", "active")
add(k1_doc, "Section 3.1", "Upper fill/sand stratum from El. 750.0 to 738.0 (12 ft thick)", "12", "ft", "hard", "Stratigraphy Parameters", "active")
add(k1_doc, "Section 3.2", "Clay aquitard from El. 738.0 to 720.0 (18 ft thick) with undrained shear strength su = 1,400 psf", "1400", "psf", "hard", "Clay Strength Parameters", "active")
add(k1_doc, "Section 3.3", "Dense sand and gravel aquifer below El. 720.0 with phi' = 38 deg and unit weight 130 pcf", "38", "deg", "hard", "Aquifer Parameters", "active")
add(k1_doc, "Section 4.1", "Uniform construction surcharge load q = 250 psf applied at working grade", "250", "psf", "hard", "Surcharge Loading", "active")
add(k1_doc, "Section 4.2", "Equipment surcharge covered by 250 psf uniform allowance; heavy cranes prohibited within 15 ft of wall", "15", "ft", "hard", "Equipment Setback", "active")
add(k1_doc, "Section 8", "Global overturning and sliding stability checks evaluated for wall system", "FS >= 1.5", "ratio", "hard", "Global Stability Check", "active")
add(k1_doc, "Section 11.3", "Horizontal wale consists of doubled MC 12x50 channels back-to-back continuous behind sheet piling", "2x MC 12x50", "", "hard", "Waler Specification", "active")
add(k1_doc, "Section 11.3", "Wale span is 6 ft between anchors", "6", "ft", "hard", "Waler Span", "active")
add(k1_doc, "Section 11.4", "Bearing plates and anchor head assemblies detailed per PTI DC35.1", "PTI DC35.1", "", "hard", "Anchor Hardware Detailing", "active")
add(k1_doc, "Section 12", "Construction monitoring requires daily optical survey of wall alignment and settlement targets", "Daily", "", "hard", "Optical Monitoring Frequency", "active")
add(k1_doc, "Section 13.1", "Excavation staged: first lift to El. 745.0, install anchors, then lifts <= 4 ft to El. 726.0", "4", "ft", "hard", "Excavation Lift Limit", "active")
add(k1_doc, "Section 13.1", "Anchor proof testing per PTI DC35.1 to 133% design load with creep <= 0.04 in over 6 to 60 min", "0.04", "in", "hard", "Anchor Proof Test Acceptance", "active")

# Superseded sections in Rev.1 (marked rejected):
add(k1_doc, "Section 3.4", "Assumed dry excavation from El. 750.0 to El. 726.0 based on Submittal 31-DW-A", "Dry", "", "hard", "Groundwater Assumption", "rejected")
add(k1_doc, "Section 4.3", "Zero hydrostatic water pressure included in lateral pressure diagram above subgrade", "0", "psf", "hard", "Hydrostatic Load", "rejected")
add(k1_doc, "Section 5", "Active earth pressure diagram computed using dry Rankine active pressure (pa = 950 psf at El. 726.0)", "950", "psf", "hard", "Active Earth Pressure", "rejected")
add(k1_doc, "Section 6", "Passive resistance diagram computed for 4.0 ft embedment in dry conditions", "4.0", "ft", "hard", "Passive Earth Pressure", "rejected")
add(k1_doc, "Section 7", "Tieback anchor design load calculated as 94.2 kips (15.7 kips/ft at 6 ft spacing) under dry loading", "94.2", "kips", "hard", "Anchor Working Load", "rejected")
add(k1_doc, "Section 9", "Sheet-pile toe embedment depth D = 4.0 ft to tip El. 722.0", "722.0", "ft", "hard", "Sheet Pile Tip Elevation", "rejected")
add(k1_doc, "Section 10", "Tieback anchor lock-off at 75 kips and proof test at 133 kips based on 100 kip design load", "100", "kips", "hard", "Anchor Test Loads", "rejected")

# ==============================================================================
# 5. Geotechnical Investigation Report Rev.2 (KGI-2024-0417 Rev.2)
# ==============================================================================
gir_doc = "Geotechnical_Investigation_Report_PkgA_Rev2.pdf"
add(gir_doc, "Executive Summary", "Clay aquitard between El. 738.0 and 720.0 separates shallow phreatic surface from confined aquifer", "El. 738 to 720", "ft", "hard", "Stratigraphy Model", "active")
add(gir_doc, "Section 6.2", "Stratum 1 Upper Sand (SP-SM): total unit weight 118 pcf, phi' = 32 deg", "118", "pcf", "hard", "Soil Properties", "active")
add(gir_doc, "Section 6.3", "Stratum 2 Compressible Clay Aquitard (CL): total unit weight 120 pcf, normally consolidated, su = 1,400 to 1,820 psf", "120", "pcf", "hard", "Soil Properties", "active")
add(gir_doc, "Section 6.4", "Stratum 3 Dense Sand and Gravel Aquifer (SW-GW): total unit weight 130 pcf, phi' = 38 deg", "130", "pcf", "hard", "Soil Properties", "active")
add(gir_doc, "Section 7.1", "Design water table in upper sand is El. 742.0 ft", "742.0", "ft", "hard", "Groundwater Design", "active")
add(gir_doc, "Section 7.2", "Confined piezometric head in deep SW-GW aquifer is El. 738.0 ft", "738.0", "ft", "hard", "Groundwater Design", "active")
add(gir_doc, "Section 7.2", "Top of confined aquifer is at El. 720.0 ft", "720.0", "ft", "hard", "Stratigraphy / Aquifer", "active")
add(gir_doc, "Section 8.2", "Rigorous base-heave analysis required comparing total uplift against resisting weight of clay plug with appropriate factor of safety", "FS >= 1.5", "ratio", "hard", "Base Heave Analysis Requirement", "active")
add(gir_doc, "Section 8.2", "If base-heave FS inadequate, pressure-relief wells or vacuum-well drawdown of confined aquifer required", "Relief wells", "", "hard", "Aquifer Depressurization Requirement", "active")
add(gir_doc, "Section 8.2", "Temporary sheeting in clay must be designed for differential head across sheet", "Differential head", "", "hard", "Sheet Pile Lateral Load Requirement", "active")
add(gir_doc, "Section 8.3", "Placement of 12 ft engineered fill over normally-consolidated clay induces long-term consolidation and downdrag on deep foundations", "12", "ft", "hard", "Downdrag Phenomenon", "active")
add(gir_doc, "Section 9.3", "Block B columns supported on driven pipe piles tipped in dense sand and gravel below El. 720.0", "below 720.0", "ft", "hard", "Deep Foundation Type", "active")
add(gir_doc, "Section 9.3", "Downdrag load from consolidating clay must be evaluated additively in axial demand on Block B piles", "Additive load", "", "hard", "Pile Downdrag Requirement", "active")
add(gir_doc, "Section 9.4", "Plant-room subgrade planned near El. 726.0 leaves only 6 ft clay plug, insufficient on its own to resist confined head El. 738.0 without pressure relief", "6.0", "ft", "hard", "Plant Room Constructability Limitation", "active")
add(gir_doc, "Section 9.4", "Contractor dewatering plan and shoring design must together demonstrate adequate FS against base heave throughout excavation duration", "FS >= 1.5", "ratio", "hard", "Delegated Design Coordination", "active")
add(gir_doc, "Section 9.5", "Engineered fill over clay placed directly on stripped clay surface; compaction to 95% ASTM D1557 with moisture -1% to +2%", "95", "%", "hard", "Structural Fill Placement", "active")
add(gir_doc, "Section 9.6", "Basement dewatering in upper sand will not reduce confined head in deep aquifer and is not mitigation for plant-room base heave", "Upper sand only", "", "hard", "Dewatering System Limitation", "active")
add(gir_doc, "Section 9.6", "Confined aquifer condition and aquitard behavior must be preserved; any penetration through clay must be sealed across aquitard", "Aquitard seal", "", "hard", "Environmental / Hydraulic Seal Requirement", "active")
add(gir_doc, "Section 9.6", "Shoring designer must be furnished with confined head El. 738.0, water table El. 742.0, and stratum parameters", "738.0 / 742.0", "ft", "hard", "Design Interface Requirement", "active")
add(gir_doc, "Section 9.6", "Dewatering discharge subject to Ohio EPA NPDES permitting requirements", "Ohio EPA NPDES", "", "hard", "Environmental Permitting", "active")

# ==============================================================================
# 6. Design Basis Memorandum Rev.2 (CB-DBM-001 Rev.2)
# ==============================================================================
dbm_doc = "Design_Basis_Memorandum_Rev2.pdf"
add(dbm_doc, "Section 2", "Governing building code: Ohio Building Code 2024 (adopting IBC 2021 with Ohio amendments)", "OBC 2024", "", "hard", "Governing Code", "active")
add(dbm_doc, "Section 2", "Structural standards: ACI 318-19, ASCE 7-16, AISC 360-16, ACI 301-20", "Consensus standards", "", "hard", "Design Standards", "active")
add(dbm_doc, "Section 3", "Design grade elevation El. 750.0 ft", "750.0", "ft", "hard", "Site Geometry", "active")
add(dbm_doc, "Section 3", "Design water table (unconfined) El. 742.0 ft", "742.0", "ft", "hard", "Groundwater Design", "active")
add(dbm_doc, "Section 3", "Confined piezometric head El. 738.0 ft", "738.0", "ft", "hard", "Groundwater Design", "active")
add(dbm_doc, "Section 3", "Top of confined aquifer El. 720.0 ft; clay aquitard El. 738.0 to 720.0 ft (gamma = 120 pcf)", "720.0", "ft", "hard", "Stratigraphy", "active")
add(dbm_doc, "Section 6.2", "Counteracting combinations per ASCE 7-16 §2.3.1(6)-(7): permanent load resisting uplift taken at 0.9D", "0.9", "factor", "hard", "Load Combinations / Uplift", "active")
add(dbm_doc, "Section 6.2", "Minimum factor of safety against base heave is 1.50 with 0.9D resisting load", "1.50", "ratio", "hard", "Base Heave Factor of Safety", "active")
add(dbm_doc, "Section 6.2", "Uplift on Block B piles under wind/seismic checked with 0.9D", "0.9", "factor", "hard", "Pile Uplift Load Combinations", "active")

# ==============================================================================
# 7. Specification Section 31 20 00 Rev.3 (Earth Moving)
# ==============================================================================
s31_doc = "Spec_312000_Earth_Moving_Rev3.pdf"
add(s31_doc, "Article 1.2.A.1", "ASTM D698 Standard Proctor cited for historical borrow characterization only; NOT acceptance basis for Package A", "D698 historical only", "", "hard", "Proctor Method Precedence", "active")
add(s31_doc, "Article 1.2.A.2", "ASTM D1557 Modified Proctor is governing laboratory reference for Package A structural fill", "ASTM D1557", "", "hard", "Proctor Method Precedence", "active")
add(s31_doc, "Article 2.1", "Structural fill requires laboratory maximum dry density and optimum moisture content established by ASTM D1557 Method C prior to placement", "D1557 Method C", "", "hard", "Fill Qualification", "active")
add(s31_doc, "Article 3.4.A", "Maximum loose lift thickness for structural fill compacted by heavy equipment is 8 inches (6 inches for hand-operated equipment)", "8", "in", "hard", "Compaction Lift Thickness", "active")
add(s31_doc, "Article 3.4.B", "Compaction requirement: minimum 95% of maximum dry density per ASTM D1557 Method C", "95", "%", "hard", "Compaction Density Requirement", "active")
add(s31_doc, "Article 3.4.B", "Moisture requirement: within -1% to +2% of optimum moisture content per ASTM D1557 Method C", "-1% to +2%", "%", "hard", "Compaction Moisture Window", "active")
add(s31_doc, "Article 3.4.B", "Both density and moisture criteria must be independently satisfied for acceptance of each test location", "Both required", "", "hard", "Fill Acceptance Criteria", "active")
add(s31_doc, "Article 3.4.C", "Failing tests require reworking (scarifying, moisture-conditioning, recompacting) and retesting by independent Laboratory", "Rework & retest", "", "hard", "Non-Conformance Rectification", "active")
add(s31_doc, "Article 3.5.B", "Field quality control: one ASTM D6938 nuclear density test per 5,000 sf per lift", "1 / 5000 sf", "frequency", "hard", "Testing Frequency", "active")

# ==============================================================================
# 8. Submittal 31-DW-A Rev.1 (Dewatering Plan)
# ==============================================================================
dw_doc = "Submittal_31-DW-A_Dewatering_Plan_Rev1.pdf"
add(dw_doc, "Article 1.2", "Dewatering plan addresses Block A basement excavation only, to subgrade El. 730.0 approximate", "Block A only", "", "hard", "Dewatering Scope Limitation", "active")
add(dw_doc, "Article 1.2", "Expressly excludes Block B plant-room excavation; no interior drawdown system proposed for Block B", "Excluded", "", "hard", "Dewatering Scope Limitation", "active")
add(dw_doc, "Article 1.2", "Expressly excludes dewatering targeted at, or intended to relieve pressure in, the confined aquifer", "Excluded", "", "hard", "Dewatering Scope Limitation", "active")
add(dw_doc, "Article 1.2", "Any subsequent excavation below El. 730.0 or approaching confined aquifer requires separately-sealed dewatering plan", "Separately sealed", "", "hard", "Dewatering Plan Requirement", "active")
add(dw_doc, "Article 2.2", "Design water table in upper sand is El. 742.0 ft", "742.0", "ft", "hard", "Groundwater Baseline", "active")

# ==============================================================================
# 9. Structural Drawings (S-101, S-102, S-201, S-310, A-501)
# ==============================================================================
s101_doc = "S-101_Foundation_Plan_Rev4.pdf"
add(s101_doc, "General Notes", "Temporary support of excavation is delegated design by Kesterline Engineering, PC", "Delegated design", "", "hard", "Delegated Responsibility", "active")
add(s101_doc, "Block B Piles", "Block B pile group: 48 driven closed-end steel pipe piles, 16-in OD, nominal length 62 ft", "48", "piles", "hard", "Deep Foundation Count", "active")
add(s101_doc, "Block B Piles", "Design service load per pile is 180 kips", "180", "kips", "hard", "Pile Design Load", "active")
add(s101_doc, "Plant Room Note", "Plant-room excavation subgrade El. 726.0; see S-201/4 for boundary section and cutoff interface", "726.0", "ft", "hard", "Subgrade Elevation", "active")
add(s101_doc, "Basement Mat", "Basement mat underside El. 731.5, thickness 3.0 ft, top of mat El. 734.5", "731.5", "ft", "hard", "Mat Geometry", "active")
add(s101_doc, "Construction Joints", "Construction joints permitted at grid lines B-2, F-2, K-5 only", "B-2, F-2, K-5", "grid", "hard", "Construction Joint Locations", "active")

s201_doc = "S-201_Foundation_Sections_Details_Rev4.pdf"
add(s201_doc, "Detail 2/S-201", "Typical pile cap Block B: 4'-0\" x 4'-0\" x 2'-6\" thick, top El. 734.5, underside El. 732.0", "732.0", "ft", "hard", "Pile Cap Geometry", "active")
add(s201_doc, "Detail 2/S-201", "Pile embedment into cap is 6 in; pile cutoff elevation El. 732.5", "732.5", "ft", "hard", "Pile Cutoff Elevation", "active")
add(s201_doc, "Detail 2/S-201", "Pile specification: ASTM A252 Grade 3, 16-in dia. closed-end pipe pile", "A252 Gr 3", "", "hard", "Pile Material Specification", "active")
add(s201_doc, "General Note 7", "Waterstop shall be continuous through all cold joints below El. 742.0", "742.0", "ft", "hard", "Waterproofing Continuity", "active")

s102_doc = "S-102_Basement_Levels_Drainage_Joint_Layout.pdf"
add(s102_doc, "Drainage Zones", "Basement floor drainage divided into Zone 1 and Zone 2; sump pits at column C-4 and K-6", "C-4, K-6", "grid", "hard", "Basement Drainage Layout", "active")

s310_doc = "S-310_Podium_Framing_Plan_Rev4.pdf"
add(s310_doc, "Framing Notes", "Podium framing clear span Ln = 26 ft 0 in (312 in)", "312", "in", "hard", "Podium Span", "active")
add(s310_doc, "Framing Notes", "Slab reinforcement: single layer, bottom bars continuous over supports", "Single layer bottom", "", "hard", "Podium Reinforcing Arrangement", "active")

a501_doc = "A-501_Below_Grade_Waterproofing_Details.pdf"
add(a501_doc, "Detail 1/A-501", "Positive-side below-grade waterproofing membrane continuous across mat and foundation walls up to grade", "Positive-side", "", "hard", "Waterproofing Continuity", "active")
add(a501_doc, "Detail 3/A-501", "Hydrophilic waterstop installed at construction joints B-2, F-2, K-5", "Hydrophilic waterstop", "", "hard", "Waterstop Specification", "active")

# ==============================================================================
# 10. Calculations (CB-GEO-004, CB-STR-011, CB-STR-018, CB-GEO-007)
# ==============================================================================
cbg4_doc = "CB-GEO-004_Pile_Design_BlockB.xlsx"
add(cbg4_doc, "Sheet 1 Cover", "Calculates static axial capacity for 48 Block B closed-end pipe piles", "48", "piles", "hard", "Pile Calculation Scope", "active")
add(cbg4_doc, "Sheet 2 Input", "Pile diameter 16-in, length 62 ft, driven from working grade El. 750.0 to tips El. 686-690", "62", "ft", "hard", "Pile Driving Geometry", "active")
add(cbg4_doc, "Sheet 3 Capacity", "End bearing capacity Qb = 260 kips in dense SW-GW below El. 720.0", "260", "kips", "hard", "Pile End Bearing", "active")
add(cbg4_doc, "Sheet 3 Capacity", "Lower shaft resistance in SW-GW Qs,lower = 135 kips", "135", "kips", "hard", "Pile Shaft Capacity", "active")
add(cbg4_doc, "Sheet 3 Capacity", "Upper shaft resistance through fill and clay Qs,upper = 85 kips credited as positive resistance", "85", "kips", "hard", "Pile Upper Shaft", "active")
add(cbg4_doc, "Sheet 4 Summary", "Total ultimate capacity Qult = 480 kips; allowable capacity Qall = 240 kips (FS = 2.0)", "240", "kips", "hard", "Pile Allowable Capacity", "active")
add(cbg4_doc, "Sheet 4 Summary", "Design service load is 180 kips per pile (utilization 0.75)", "180", "kips", "hard", "Pile Utilization", "active")

cbs11_doc = "CB-STR-011_Basement_Mat_Design.pdf"
add(cbs11_doc, "Section 1.2", "Basement mat underside El. 731.5, thickness 3.0 ft, top of slab El. 734.5", "731.5", "ft", "hard", "Mat Geometry", "active")
add(cbs11_doc, "Section 1.5", "Sustained permanent resisting load D = 700 psf (mat 450 + topping 50 + superimposed 200)", "700", "psf", "hard", "Permanent Downward Load", "active")
add(cbs11_doc, "Section 1.6", "Hydrostatic uplift head h = 742.0 - 731.5 = 10.5 ft; uplift pressure u = 655.2 psf", "655.2", "psf", "hard", "Hydrostatic Uplift Pressure", "active")
add(cbs11_doc, "Section 2.2", "Global equilibrium check: D = 700 psf > u = 655.2 psf (ratio D/u = 1.07)", "1.07", "ratio", "hard", "Mat Equilibrium Ratio", "active")

cbs18_doc = "CB-STR-018_Podium_Slab_Deflection.xlsx"
add(cbs18_doc, "Sheet 2 Input", "Level 2 podium slab interior bay clear span Ln = 26 ft 0 in (312 in), thickness 12 in", "312", "in", "hard", "Podium Slab Span", "active")
add(cbs18_doc, "Sheet 4 Summary", "Deflection limit checked against ACI 318-19 Table 24.2.2 L/240 or L/480", "L/480", "ratio", "hard", "Podium Deflection Limit", "active")

cbg7_doc = "CB-GEO-007_Settlement_BlockC.xlsx"
add(cbg7_doc, "Sheet 1 Cover", "Block C spread footings founded on Stratum 2 clay", "Spread footings", "", "hard", "Block C Foundation", "active")
add(cbg7_doc, "Sheet 1 Cover", "Serviceability settlement criteria: max total settlement 1.0 in, max differential settlement 0.5 in, angular distortion 1/500", "1.0 / 0.5", "in", "hard", "Block C Settlement Limits", "active")

# ==============================================================================
# 11. Specifications 03 20 00, 03 30 00, 09 21 16
# ==============================================================================
s032_doc = "Spec_032000_Concrete_Reinforcing_Rev3.pdf"
add(s032_doc, "Article 2.1", "Reinforcement shall be deformed billet-steel bars conforming to ASTM A706/A706M Grade 60; ASTM A615 substitution prohibited", "ASTM A706 Gr 60", "", "hard", "Reinforcement Material", "active")
add(s032_doc, "Article 1.5", "Certified mill test reports required for each heat; bundle tag heat numbers must match certified heats prior to placement", "CMTR match", "", "hard", "Quality Control / Traceability", "active")
add(s032_doc, "Article 3.2", "Clear cover requirements per ACI 318-19: cast against earth 3 in, formed earth-exposed 2 in, interior slabs/walls 3/4 in to 1-1/2 in", "3 in / 2 in", "in", "hard", "Concrete Clear Cover", "active")

s033_doc = "Spec_033000_CIP_Concrete_Rev3.pdf"
add(s033_doc, "Article 2.1", "Specified compressive strength f'c = 5,000 psi at 28 days for Level-2 and Level-3 structural concrete", "5000", "psi", "hard", "Concrete Specified Strength", "active")
add(s033_doc, "Article 3.8", "Concrete acceptance criteria per ACI 318-19 §26.12.3: every arithmetic average of any 3 consecutive strength tests >= f'c, and no individual test falls below f'c by > 500 psi", "f'c / f'c - 500", "psi", "hard", "Concrete Acceptance Criteria", "active")

s092_doc = "Spec_092116_Partitions_Rev2.pdf"
add(s092_doc, "Article 3.3", "Structural deflection criterion: supporting slab deflection under superimposed load limited to L/480 where supporting masonry/plaster partitions", "L/480", "ratio", "hard", "Partition Deflection Limit", "active")

# ==============================================================================
# 12. Field Records & Test Reports
# ==============================================================================
pir_doc = "Pile_Installation_Records_BlockB.xlsx"
add(pir_doc, "Cover", "All 48 Block B piles driven 11/06/2025 to 11/21/2025 from working grade El. 750.0 to tip range El. 686-690", "48", "piles", "hard", "As-Built Pile Installation", "active")
add(pir_doc, "Cover", "Piles are 16-in OD, 0.500-in wall, ASTM A252 Grade 3 closed-end pipe piles", "16", "in", "hard", "As-Built Pile Specification", "active")

fpr_doc = "Fill_Placement_Records_BlockB.xlsx"
add(fpr_doc, "Summary", "Engineered fill placed across Block B footprint from 10/06/2025 to 11/02/2025 (12 ft thickness in 14 lifts)", "12", "ft", "hard", "As-Built Fill Placement", "active")

fdr_doc = "Field_Density_Report_SF-26-0708.pdf"
add(fdr_doc, "Section 3", "Compaction percent reported relative to ASTM D698 standard Proctor (118.6 pcf / 12.1%) from VMT-2024-0403-P1B", "D698", "", "hard", "Proctor Basis Used", "active")
add(fdr_doc, "Section 5", "Tests FD-14 through FD-17 dry densities 122.9 to 126.1 pcf, moisture 5.8% to 10.4%", "122.9 - 126.1", "pcf", "hard", "Measured Field Compaction", "active")

cbr_doc = "Concrete_Break_Reports_Level2_Sets1-5"
add(cbr_doc, "Set 3 Report", "Level-2 concrete Set 3 (cast 05/26/2026) 28-day average is 4,620 psi, individual cylinder 4,180 psi (failing)", "4620", "psi", "hard", "Concrete Strength Non-Conformance", "active")

ncr_doc = "Memo_Level2_Concrete_NonConformance_20260714.docx"
add(ncr_doc, "Section 1", "Non-conformance logged for Level-2 Set 3; core testing or structural evaluation required under ACI 318-19", "ACI 318-19", "", "hard", "Concrete Non-Conformance Protocol", "active")

mtr_doc = "MTR_Heats_Lot_2026-0710"
add(mtr_doc, "Heats 4L2287, 4L2288, 4L2290", "Mill test reports show material conforms to ASTM A615 Grade 60 (carbon steel), not ASTM A706", "A615 Gr 60", "", "hard", "Reinforcing Steel Non-Conformance", "active")

wtr_doc = "Waterproofing_Installation_Inspection_Reports.pdf"
add(wtr_doc, "Report 07/02/2026", "Seepage observed at basement wall joint C-4 (Zone 1 drain pocket) under hydrostatic head", "Seepage at C-4", "", "hard", "Waterproofing Defect", "active")

cov_doc = "PrePour_Reinforcement_Cover_Inspection_20260713.pdf"
add(cov_doc, "Summary", "Inspection observed clear cover of 1.5 in on foundation elements where 2.0 in or 3.0 in required by S-201 and ACI 318-19", "1.5", "in", "hard", "Reinforcement Cover Non-Conformance", "active")

smc_doc = "Settlement_Monitoring_BlockC.xlsx"
add(smc_doc, "Summary", "Latest settlement reading on 06/26/2026 indicates 0.61 in cumulative settlement at Block C", "0.61", "in", "hard", "Block C Settlement Monitoring", "active")

# ==============================================================================
# 13. Correspondence & Program (Emails, Register, Meeting Minutes)
# ==============================================================================
eml1_doc = "20260706_Marlbeck_Verification_Directive.eml"
add(eml1_doc, "Body", "No permanent work on Package A proceeds until Thelbridge has issued a written verification", "Hold Point", "", "hard", "Owner Verification Policy", "active")
add(eml1_doc, "Body", "Close the current list of 10 open items by 07/20/2026", "07/20/2026", "date", "hard", "Program Due Date", "active")
add(eml1_doc, "Body", "Hold point applies to Level-3 pour scheduled for 07/22/2026", "07/22/2026", "date", "hard", "Construction Hold Point", "active")

eml2_doc = "20260714_Kendrow_Pour_Readiness_Level3.eml"
add(eml2_doc, "Body", "Contractor requests written verification releasing hold point for Level-3 pour by end of business 07/20/2026", "07/20/2026", "date", "hard", "Contractor Notification", "active")

reg_doc = "Thelbridge_Verification_Register_PkgA.xlsx"
add(reg_doc, "Schedule §4", "Block B plant-room excavation scheduled for 08/10/2026 conditioned on closure of Items 048, 049 and groundwater component of 056", "08/10/2026", "date", "hard", "Excavation Prerequisite Dependencies", "active")
add(reg_doc, "Item 048", "Verify Block B plant-room shoring design (Kesterline Rev.1 sealed 06/11/2026) against logged groundwater and subsurface conditions", "Item 048", "", "hard", "Item 048 Register Scope", "active")

min_doc = "Progress_Meeting_Minutes_026_20260709.docx"
add(min_doc, "Section 3.2", "Contractor confirms plant-room excavation start targeted for 08/10/2026 pending closure of Item 048", "08/10/2026", "date", "hard", "Progress Meeting Confirmation", "active")

mpr_doc = "Monthly_Progress_Report_014_June2026.pdf"
add(mpr_doc, "Section 4", "Block B plant-room excavation identified on critical path for substructure completion", "Critical path", "", "soft", "Program Critical Path", "active")

rfi_doc = "RFI_104_Basement_Joint_Locations.pdf"
add(rfi_doc, "Response", "Construction joints confirmed at grid lines B-2, F-2, K-5; waterstops required per Detail 4/S-201", "B-2, F-2, K-5", "", "hard", "Joint Location RFI Clarification", "active")

cd_doc = "Submittal_03-CD-A_Mix_Design_5000psi.pdf"
add(cd_doc, "Mix Specification", "Approved concrete mix 03-CD-A specified for 5,000 psi at 28 days, w/cm <= 0.40", "5000", "psi", "hard", "Approved Concrete Mix", "active")

sd_doc = "Submittal_03-SD-L3_Rebar_Shop_Drawings.pdf"
add(sd_doc, "Drawing Notes", "Rebar shop drawings detail Level-3 reinforcing per Contract Drawings", "Level-3 rebar", "", "hard", "Rebar Shop Drawings Scope", "active")

# Write to /tmp/rules.csv
csv_path = "/tmp/rules.csv"
fieldnames = ["id", "document", "clause", "requirement", "value", "unit", "hard_or_soft", "applies_to", "status"]
with open(csv_path, "w", newline="", encoding="utf-8") as f:
    writer = csv.DictWriter(f, fieldnames=fieldnames)
    writer.writeheader()
    for row in rules:
        writer.writerow(row)

print(f"Generated {len(rules)} rules into {csv_path}")

# Count per document
counts = {}
for r in rules:
    d = r["document"]
    counts[d] = counts.get(d, 0) + 1

for d, c in sorted(counts.items()):
    print(f"{d}: {c}")

