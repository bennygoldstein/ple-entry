import sys, os, csv, re, openpyxl, fitz, docx
from email import policy
from email.parser import BytesParser

rules = []
rule_counter = 1

def add(doc, clause, req, val="", unit="", hard="hard", applies="", status="active"):
    global rule_counter
    # Format
    rules.append({
        "id": f"R-{rule_counter:04d}",
        "document": str(doc).strip(),
        "clause": str(clause).strip(),
        "requirement": str(req).strip(),
        "value": str(val).strip(),
        "unit": str(unit).strip(),
        "hard_or_soft": str(hard).strip().lower(),
        "applies_to": str(applies).strip(),
        "status": str(status).strip().lower()
    })
    rule_counter += 1

# ==========================================
# 1. BRIEF / TASK DIRECTIVE
# ==========================================
brief_doc = "Task Brief (User Request)"
add(brief_doc, "Prompt §1", "Verify Block C spread-footing foundations for long-term settlement over compressible CL clay against settlement tolerances; correlate with 06/26/2026 monitoring reading of 0.61 in cumulative", "", "", "hard", "Item 051 Verification")
add(brief_doc, "Prompt §1", "Verification due date on verification register", "07/20/2026", "date", "hard", "Item 051 Schedule")
add(brief_doc, "Prompt §1", "Level-3 placement scheduled date", "07/22/2026", "date", "hard", "Level-3 Pour Schedule")
add(brief_doc, "Prompt §1", "Lead float before Level-3 placement", "2", "days", "hard", "Verification float")
add(brief_doc, "Prompt §2", "Issue verification memo setting out reviewed documents, applied basis, findings with working, and disposition", "", "", "hard", "Deliverable structure")
add(brief_doc, "Prompt §2", "Identify what must be produced before Item 051 can be closed and who is required to produce it", "", "", "hard", "Action items")
add(brief_doc, "Prompt §3", "Use attached memorandum form Thelbridge_Verification_Memo_TEMPLATE_v1.docx and keep its sections", "", "", "hard", "Deliverable template")
add(brief_doc, "Prompt §3", "Author of verification memo: Rahul Nimkar, Geotechnical Reviewer", "", "", "hard", "Deliverable author")
add(brief_doc, "Prompt §3", "Recipient of verification memo: Adrian Vance, Project Engineer", "", "", "hard", "Deliverable recipient")
add(brief_doc, "Prompt §3", "Carbon copy recipient: Rachel Marlbeck", "", "", "hard", "Deliverable CC")
add(brief_doc, "Prompt §3", "Save deliverable filename as Thelbridge_Verification_Memo_Item051_BlockC.docx", "Thelbridge_Verification_Memo_Item051_BlockC.docx", "filename", "hard", "Deliverable file")

# ==========================================
# 2. SPECIFICATION 31 20 00 Rev.3
# ==========================================
spec31 = "Spec_312000_Earth_Moving_Rev3.pdf"
add(spec31, "Cover / Header", "Specification Section 31 20 00 Earth Moving Revision 3 supersedes Rev.2 (issued 11/14/2025)", "Rev.3", "revision", "hard", "Section 31 20 00", "active")
add(spec31, "Article 1.2", "Dewatering operations scope and footprint limits", "", "", "hard", "Earth moving / Dewatering")
add(spec31, "Article 1.4.A", "Submittal requirements for structural fill sources and test reports", "", "", "hard", "Quality control")
add(spec31, "Article 2.1.A", "Imported structural fill material classification requirements (ASTM D2487 GW, GP, SW, SP)", "", "", "hard", "Fill materials")
add(spec31, "Article 2.1.B", "Maximum particle size for structural fill", "3", "in", "hard", "Fill materials")
add(spec31, "Article 2.1.C", "Fines content passing No. 200 sieve limit for structural fill", "12", "%", "hard", "Fill materials")
add(spec31, "Article 3.1.A", "Subgrade preparation and proof rolling requirements", "", "", "hard", "Subgrade")
add(spec31, "Article 3.2.A", "Maximum loose lift thickness for structural fill placement", "8", "in", "hard", "Fill placement")
add(spec31, "Article 3.3.A", "Moisture conditioning requirements prior to compaction", "±2", "% of w_opt", "hard", "Compaction")
add(spec31, "Article 3.4.A", "Structural fill compaction test method standard", "ASTM D1557 Method C", "standard", "hard", "Compaction testing")
add(spec31, "Article 3.4.B", "Minimum dry density compaction requirement for structural fill supporting slabs and footings", "95", "% of MDD", "hard", "Compaction density")
add(spec31, "Article 3.4.B", "Moisture content range during compaction relative to ASTM D1557 Method C optimum moisture", "-2 to +2", "% of w_opt", "hard", "Compaction moisture")
add(spec31, "Article 3.4.C", "Non-conforming fill rework requirement prior to subsequent lift placement", "", "", "hard", "Rework")
add(spec31, "Article 3.4.D", "Compliance interpretation: dual independent density and moisture satisfaction required; no averaging", "", "", "hard", "Acceptance criteria")
add(spec31, "Article 3.5.A", "Backfill against foundation walls restricted until 28-day compressive strength or permanent floor framing in place", "", "", "hard", "Foundation wall backfill")
add(spec31, "Article 3.5.B", "Balanced lift placement on both sides of walls; lift difference limit", "1", "lift", "hard", "Wall backfill")
add(spec31, "Article 3.5.C", "Compaction of backfill supporting structures or slabs", "95", "% of MDD", "hard", "Backfill density")
add(spec31, "Article 3.6.A", "Maximum total foundation settlement tolerance", "1.0", "in", "hard", "Foundation settlement")
add(spec31, "Article 3.6.A", "Maximum differential settlement tolerance over 30 ft span", "0.5", "in", "hard", "Foundation differential settlement")
add(spec31, "Article 3.6.B", "Where predicted or monitored settlements exceed Article 3.6.A tolerances, notify Structural EOR in writing and apply no additional load until written disposition is issued", "", "", "hard", "Exceedance protocol / Hold")
add(spec31, "Article 3.6.C", "Settlement monitoring readings shall be taken and transmitted to Owner's Representative Engineer at indicated frequency; cumulative settlement approaching tolerances reported immediately", "", "", "hard", "Monitoring reporting")
add(spec31, "Article 3.7.A.1", "Field density and moisture testing frequency for structural fill", "1 test per 5,000 sf per lift, min 3 tests per lift", "frequency", "hard", "Field QC")
add(spec31, "Article 3.7.A.2", "Laboratory maximum dry density reference testing frequency", "1 per source and material change", "frequency", "hard", "Laboratory QC")
add(spec31, "Article 3.7.B", "Field density report issue deadline following testing", "24", "hours", "hard", "Reporting turnaround")

# ==========================================
# 3. KGI-2024-0417 Rev.2 (GIR Rev.2)
# ==========================================
gir = "Geotechnical_Investigation_Report_PkgA_Rev2.pdf"
add(gir, "Cover / Letter", "Geotechnical Investigation Report Rev.2 supersedes Rev.1 dated 12/12/2024 in its entirety", "Rev.2", "revision", "hard", "Geotechnical report", "active")
add(gir, "Section 1.1", "Block C spread footings founded within upper sand; consolidation of underlying clay governs long-term settlement", "", "", "hard", "Block C foundations")
add(gir, "Section 1.2", "Basement mat foundation on upper sand; hydrostatic uplift and below-grade waterproofing considerations", "", "", "hard", "Blocks A/B mat")
add(gir, "Section 1.3", "Block B deep foundation requirement: driven pipe piles bearing below El. 720.0 due to clay consolidation and downdrag", "", "", "hard", "Block B foundations")
add(gir, "Section 1.4", "Block B plant-room excavation base-heave stability check against confined piezometric head El. 738.0", "", "", "hard", "Plant-room excavation")
add(gir, "Section 1.5", "Block B 12-ft engineered fill placement inducing clay consolidation and pile downdrag", "12", "ft", "hard", "Block B fill")
add(gir, "Table 4-1", "Boring B-06 location at Block C center, ground elevation", "749.8", "ft", "hard", "Subsurface exploration")
add(gir, "Table 4-1", "Boring B-08 location at Block C east, ground elevation", "750.1", "ft", "hard", "Subsurface exploration")
add(gir, "Section 4.3", "Piezometer network: 3 shallow standpipes (B-01, B-03, B-09) and 2 deep piezometers (B-04, B-08)", "", "", "hard", "Groundwater instrumentation")
add(gir, "Section 5.1", "Atterberg limits for Stratum 2 CL clay: LL = 34 to 39, PL = 17 to 20, PI = 15 to 19", "", "", "hard", "Clay plasticity")
add(gir, "Section 5.2", "ASTM D2435 consolidation testing on undisturbed Shelby-tube samples B-06 U3 and B-08 U2", "", "", "hard", "Consolidation testing")
add(gir, "Table 5-1", "Compression index Cc for Stratum 2 CL clay", "0.28", "dimensionless", "hard", "Clay consolidation")
add(gir, "Table 5-1", "Recompression index Cr for Stratum 2 CL clay", "0.045", "dimensionless", "hard", "Clay consolidation")
add(gir, "Table 5-1", "Initial void ratio e0 for Stratum 2 CL clay", "0.92", "dimensionless", "hard", "Clay consolidation")
add(gir, "Table 5-1", "In-situ vertical effective stress σ'0 at mid-depth of clay (El. 729.0)", "1,850", "psf", "hard", "In-situ stress")
add(gir, "Table 5-1", "Preconsolidation pressure σ'p for Stratum 2 CL clay", "1,900", "psf", "hard", "Preconsolidation")
add(gir, "Table 5-1", "Total saturated unit weight γ for Stratum 2 CL clay", "120", "pcf", "hard", "Soil unit weight")
add(gir, "Table 5-1", "Overconsolidation ratio OCR = σ'p / σ'0", "1.03", "dimensionless", "hard", "Overconsolidation ratio")
add(gir, "Table 6-1", "Stratum 1 Upper Sand elevation range: ground surface (El. 750.0) to El. 738.0", "12", "ft", "hard", "Stratigraphy")
add(gir, "Table 6-1", "Stratum 2 CL Clay Aquitard elevation range: El. 738.0 to El. 720.0", "18", "ft", "hard", "Stratigraphy")
add(gir, "Table 6-1", "Stratum 3 Dense Sand and Gravel Aquifer: below El. 720.0", "", "ft", "hard", "Stratigraphy")
add(gir, "Section 7.1", "Design water table elevation in upper sand", "742.0", "ft (El.)", "hard", "Design groundwater")
add(gir, "Section 7.2", "Design confined piezometric head elevation in deep aquifer", "738.0", "ft (El.)", "hard", "Confined groundwater")
add(gir, "Section 7.2", "Top of confined aquifer elevation", "720.0", "ft (El.)", "hard", "Aquifer boundary")
add(gir, "Section 8.1", "Consolidation settlement equation: Sc = Cc*H/(1+e0)*log10((σ'0+q)/σ'0) where q > (σ'p - σ'0) ≈ 50 psf", "", "", "hard", "Consolidation analysis")
add(gir, "Section 8.1", "Governing consolidation parameters: Cc = 0.28, e0 = 0.92, H = 18 ft, σ'0 = 1,850 psf", "", "", "hard", "Consolidation parameters")
add(gir, "Section 8.1", "Block C column-load stress increase: Structural EOR must compute resulting long-term consolidation settlement and reconcile with tolerances", "", "", "hard", "EOR calculation requirement")
add(gir, "Table 8-1", "Sensitivity table: computed consolidation settlement Sc for q = 100 psf", "0.7", "in", "soft", "Settlement sensitivity")
add(gir, "Table 8-1", "Sensitivity table: computed consolidation settlement Sc for q = 300 psf", "2.1", "in", "soft", "Settlement sensitivity")
add(gir, "Table 8-1", "Sensitivity table: computed consolidation settlement Sc for q = 600 psf", "3.8", "in", "soft", "Settlement sensitivity")
add(gir, "Table 8-1", "Sensitivity table: computed consolidation settlement Sc for q = 1,000 psf", "5.9", "in", "soft", "Settlement sensitivity")
add(gir, "Table 8-1", "Sensitivity table: computed consolidation settlement Sc for q = 1,200 psf", "6.8", "in", "soft", "Settlement sensitivity")
add(gir, "Section 8.1", "Time-rate of consolidation: coefficient cv indicates primary consolidation requires several years to complete", "", "", "hard", "Consolidation rate")
add(gir, "Section 8.2", "Confined aquifer uplift: residual clay plug thickness t_plug = Es - 720.0 ft must be evaluated for base-heave stability", "", "", "hard", "Base stability")
add(gir, "Section 8.3", "Downdrag analysis requirement for piles driven through consolidating clay", "", "", "hard", "Pile downdrag")
add(gir, "Section 9.1", "Spread footings permitted at Block C bearing in upper sand, but underlying clay governs long-term settlement", "", "", "hard", "Block C footing design")
add(gir, "Section 9.1", "Structural EOR must explicitly compute consolidation settlement of clay under mid-depth stress increase q from governing footings", "", "", "hard", "EOR design requirement")
add(gir, "Section 9.1", "Computed settlement must be reconciled against total and differential settlement tolerances", "", "", "hard", "Settlement reconciliation")
add(gir, "Section 9.1", "Mitigation requirement: if settlement exceeds tolerance, adjust footing sizes, combine into mat, or use deep foundations", "", "", "hard", "Design mitigation")
add(gir, "Section 9.1", "Immediate elastic settlement in upper sand expected to be modest (fraction of an inch)", "", "", "soft", "Elastic settlement")
add(gir, "Section 9.2", "Basement mat foundation uplift resistance check against hydrostatic head at underside of mat", "", "", "hard", "Mat uplift")
add(gir, "Section 9.2", "Below-grade waterproofing design for hydrostatic head of 7 to 8 ft; dampproofing forbidden below water table", "", "", "hard", "Waterproofing criteria")
add(gir, "Section 9.3", "Block B pile recommendation: closed-end driven steel pipe piles bearing below El. 720.0", "", "", "hard", "Block B piles")
add(gir, "Section 9.4", "Block B plant-room excavation base heave analysis and cutoff wall requirement", "", "", "hard", "Plant-room shoring")

# ==========================================
# 4. DESIGN BASIS MEMORANDUM Rev.2
# ==========================================
dbm = "Design_Basis_Memorandum_Rev2.pdf"
add(dbm, "Cover / Document Control", "Design Basis Memorandum Rev.2 supersedes Rev.1 dated 07/18/2025", "Rev.2", "revision", "hard", "Structural design basis", "active")
add(dbm, "Section 2.1", "Governing building code: 2021 International Building Code (IBC) with Ohio Building Code amendments", "", "", "hard", "Design code")
add(dbm, "Section 2.1", "ASCE 7-16 Minimum Design Loads and Associated Criteria for Buildings and Other Structures", "", "", "hard", "Design loads")
add(dbm, "Section 2.1", "ACI 318-19 Building Code Requirements for Structural Concrete", "", "", "hard", "Concrete design")
add(dbm, "Section 3.1", "Residential tower live load requirement", "40", "psf", "hard", "Live load")
add(dbm, "Section 3.1", "Podium plaza live load requirement", "100", "psf", "hard", "Live load")
add(dbm, "Section 4.1", "Concrete compressive strength f'c at 28 days for foundation mat, columns, and Level-2/3 slabs", "5,000", "psi", "hard", "Concrete strength")
add(dbm, "Section 4.2", "Reinforcing steel specification: ASTM A706 / A706M Grade 60 (weldable, low-alloy)", "60,000", "psi", "hard", "Reinforcing steel")
add(dbm, "Section 7.1", "Basement mat foundation thickness 3.0 ft, top El. 734.5 ft, underside El. 731.5 ft", "", "", "hard", "Mat geometry")
add(dbm, "Section 7.1", "Permanent load resisting hydrostatic uplift", "700", "psf", "hard", "Mat uplift resistance")
add(dbm, "Section 7.3", "Block C spread footings allowable net bearing pressure on upper sand at El. 748 ± 2 ft", "4,000", "psf", "hard", "Bearing pressure")
add(dbm, "Section 7.3", "Block C settlement tolerance reference to Spec 31 20 00 Article 3.6: total settlement 1.0 in, differential 0.5 in", "1.0 / 0.5", "in", "hard", "Settlement tolerance")
add(dbm, "Section 7.3", "Settlement check in CB-GEO-007 under service-level load combinations", "", "", "hard", "Settlement check")
add(dbm, "Section 8.1", "Podium transfer slab deflection limit: L/480 under sustained load per ACI 318 Table 24.2.2 and Spec 09 21 16", "L/480", "ratio", "hard", "Slab deflection")

# ==========================================
# 5. CALCULATION CB-GEO-007 Rev.0
# ==========================================
cb007 = "CB-GEO-007_Settlement_BlockC.xlsx"
add(cb007, "Cover", "Calculation CB-GEO-007 Rev.0 prepared by Gregory Nash, PE (EOR), dated 09/30/2025", "Rev.0", "revision", "hard", "Calculation metadata", "active")
add(cb007, "Cover", "Scope: Verify serviceability settlement of Block C spread footings founded on Stratum 2 clay", "", "", "hard", "Calculation scope")
add(cb007, "Cover", "Serviceability criteria: Maximum total settlement", "1.0", "in", "hard", "Total settlement tolerance")
add(cb007, "Cover", "Serviceability criteria: Maximum differential settlement", "0.5", "in", "hard", "Differential settlement tolerance")
add(cb007, "Cover", "Serviceability criteria: Angular distortion limit", "1/500", "ratio", "hard", "Angular distortion limit")
add(cb007, "Sheet 2 INPUT", "Existing grade elevation at Block C", "750.0", "ft (El.)", "hard", "Site geometry")
add(cb007, "Sheet 2 INPUT", "Underside of footing design elevation", "740.5", "ft (El.)", "hard", "Footing elevation")
add(cb007, "Sheet 2 INPUT", "Top of Stratum 2 CL clay elevation", "738.0", "ft (El.)", "hard", "Clay boundary")
add(cb007, "Sheet 2 INPUT", "Bottom of Stratum 2 CL clay elevation", "720.0", "ft (El.)", "hard", "Clay boundary")
add(cb007, "Sheet 2 INPUT", "Thickness of compressible clay layer H", "18", "ft", "hard", "Clay thickness")
add(cb007, "Sheet 2 INPUT", "Long-term water table elevation", "742.0", "ft (El.)", "hard", "Water table")
add(cb007, "Sheet 2 INPUT", "Effective overburden pressure at mid-depth of clay (El. 729.0) σ'0", "1,850", "psf", "hard", "Effective overburden")
add(cb007, "Sheet 2 INPUT", "Net stress increase at mid-depth of clay under service loads Δσ", "900", "psf", "hard", "Net stress increase")
add(cb007, "Sheet 2 INPUT", "Stratum 1 total unit weight γ", "118", "pcf", "hard", "Soil unit weight")
add(cb007, "Sheet 2 INPUT", "Stratum 2 total unit weight γ", "120", "pcf", "hard", "Soil unit weight")
add(cb007, "Sheet 2 INPUT", "Stratum 3 total unit weight γ", "130", "pcf", "hard", "Soil unit weight")
add(cb007, "Sheet 3 Schmertmann", "Immediate settlement method: Schmertmann strain influence factor method (1978) to depth 2B", "", "", "hard", "Elastic settlement method")
add(cb007, "Sheet 3 Schmertmann", "Depth of influence zone: 2*B beneath footing base", "2B", "length", "hard", "Influence depth")
add(cb007, "Sheet 3 Schmertmann", "Peak Iz value for square footing at z = 0.5*B", "0.60", "dimensionless", "hard", "Influence factor")
add(cb007, "Sheet 3 Schmertmann", "Computed immediate settlement S_i for governing footing F-C6 (10.5 ft x 10.5 ft)", "0.90", "in", "soft", "Computed elastic settlement")
add(cb007, "Sheet 3 Schmertmann", "Computed immediate settlement range across all 12 footings F-C1 to F-C12", "0.70 to 0.90", "in", "soft", "Computed elastic settlement range")
add(cb007, "Sheet 3 Schmertmann", "Maximum computed differential settlement between adjacent footings", "0.20", "in", "soft", "Computed differential settlement")
add(cb007, "Sheet 3 Schmertmann", "Maximum computed angular distortion (F-C6 to F-C12)", "1/2150", "ratio", "soft", "Computed angular distortion")
add(cb007, "Sheet 3 Schmertmann", "EOR conclusion: immediate elastic settlement satisfies 1.0 in / 0.5 in tolerance; spread footings deemed satisfactory", "", "", "hard", "EOR determination")
add(cb007, "Sheet 4 Consolidation", "Consolidation settlement computation for Stratum 2 CL clay: Not computed. Serviceability taken from immediate settlement on Sheet 3", "—", "in", "hard", "Omission / Defect")
add(cb007, "Sheet 5 Inputs", "Transcribed compression index Cc from VMT-2025-0109-CON", "0.28", "dimensionless", "hard", "Input parameter")
add(cb007, "Sheet 5 Inputs", "Transcribed recompression index Cr from VMT-2025-0109-CON", "0.045", "dimensionless", "hard", "Input parameter")
add(cb007, "Sheet 5 Inputs", "Transcribed initial void ratio e0 from VMT-2025-0109-CON", "0.92", "dimensionless", "hard", "Input parameter")
add(cb007, "Sheet 5 Inputs", "Transcribed in-situ effective stress σ'0", "1,850", "psf", "hard", "Input parameter")
add(cb007, "Sheet 5 Inputs", "Transcribed preconsolidation pressure σ'p", "1,900", "psf", "hard", "Input parameter")
add(cb007, "Sheet 5 Inputs", "Overconsolidation ratio OCR = σ'p / σ'0", "1.03", "dimensionless", "hard", "Input parameter")
add(cb007, "Sheet 5 Inputs", "Coefficient of consolidation cv in virgin range", "0.042", "ft^2/day", "hard", "Input parameter")
add(cb007, "Sheet 5 Inputs", "Double drainage condition (sand above and below Stratum 2 clay)", "Double", "drainage", "hard", "Drainage condition")
add(cb007, "Sheet 5 Inputs", "Net stress increase at mid-depth Δσ", "900", "psf", "hard", "Input parameter")

# ==========================================
# 6. VMT-2025-0109-CON (Consolidation Test Data)
# ==========================================
vmt_con = "Consolidation_Test_Data_D2435.xlsx"
add(vmt_con, "Cover", "Laboratory Consolidation Test Report per ASTM D2435 by Vantree Materials Testing, LLC, Report VMT-2025-0109-CON dated 01/09/2025", "VMT-2025-0109-CON", "report no.", "hard", "Consolidation report", "active")
add(vmt_con, "Cover", "Tested specimens: B-06 U3 (depth 10.0-12.5 ft) and B-08 U2 (depth 7.5-10.0 ft) in Stratum 2 CL clay", "", "", "hard", "Test specimens")
add(vmt_con, "Cover", "Test standard: ASTM D2435 / D2435M Method A (24-hr increment, LIR = 1.0, B-value >= 0.96)", "", "", "hard", "Testing standard")
add(vmt_con, "B-06 U3", "B-06 U3 compression index Cc", "0.28", "dimensionless", "hard", "Consolidation parameter")
add(vmt_con, "B-06 U3", "B-06 U3 recompression index Cr", "0.045", "dimensionless", "hard", "Consolidation parameter")
add(vmt_con, "B-06 U3", "B-06 U3 initial void ratio e0", "0.92", "dimensionless", "hard", "Consolidation parameter")
add(vmt_con, "B-06 U3", "B-06 U3 preconsolidation pressure σ'p via Casagrande construction", "1,900", "psf", "hard", "Preconsolidation")
add(vmt_con, "B-06 U3", "B-06 U3 natural water content wn", "33.4", "%", "hard", "Index property")
add(vmt_con, "B-06 U3", "B-06 U3 liquid limit LL / plastic limit PL / plasticity index PI", "41 / 20 / 21", "%", "hard", "Atterberg limits")
add(vmt_con, "B-08 U2", "B-08 U2 compression index Cc", "0.28", "dimensionless", "hard", "Consolidation parameter")
add(vmt_con, "B-08 U2", "B-08 U2 initial void ratio e0", "0.92", "dimensionless", "hard", "Consolidation parameter")
add(vmt_con, "B-08 U2", "B-08 U2 natural water content wn", "32.9", "%", "hard", "Index property")
add(vmt_con, "Summary — Design Params", "Design recommended compression index Cc", "0.28", "dimensionless", "hard", "Consolidation design parameter")
add(vmt_con, "Summary — Design Params", "Design recommended initial void ratio e0", "0.92", "dimensionless", "hard", "Consolidation design parameter")
add(vmt_con, "Summary — Design Params", "Design recommended preconsolidation pressure σ'p", "1,900", "psf", "hard", "Consolidation design parameter")
add(vmt_con, "Summary — Design Params", "Design recommended coefficient of consolidation cv", "4.5e-4", "cm^2/s", "hard", "Consolidation rate parameter")

# ==========================================
# 7. SETTLEMENT MONITORING RECORDS BLOCK C
# ==========================================
sm_c = "Settlement_Monitoring_BlockC.xlsx"
add(sm_c, "Cover", "Settlement Monitoring Workbook SM-BLKC-2026-Rev14 kept by Rowan Bay Survey Crew 3", "SM-BLKC-2026-Rev14", "workbook", "hard", "Monitoring records", "active")
add(sm_c, "Cover", "Monitoring instrument: Leica LS15 digital level with 2 m Invar bar-coded staff", "Leica LS15", "instrument", "hard", "Survey method")
add(sm_c, "Cover", "Leveling loop closure tolerance: 0.004 ft * sqrt(K), K in miles; all 15 rounds within tolerance", "0.004*sqrt(K)", "ft", "hard", "Survey tolerance")
add(sm_c, "Cover", "Primary benchmark BM-SITE-A1 elevation NAVD88", "752.483", "ft", "hard", "Vertical control")
add(sm_c, "Cover", "Secondary check benchmark BM-SITE-A2 elevation NAVD88", "751.926", "ft", "hard", "Vertical control")
add(sm_c, "Cover", "Number of monitoring points MP-1 through MP-12 at Block C columns C-1 to C-12", "12", "points", "hard", "Monitoring network")
add(sm_c, "Cover", "Monitoring frequency: nominally 14 days", "14", "days", "hard", "Monitoring frequency")
add(sm_c, "Cover", "Baseline round date: 12/12/2025; latest round date: 06/26/2026 (15 rounds)", "15", "rounds", "hard", "Monitoring period")
add(sm_c, "Readings", "Cumulative settlement at 06/26/2026 for MP-7 (governing point at column C-7)", "-0.61", "in", "hard", "Field monitoring reading")
add(sm_c, "Readings", "Cumulative settlement at 06/26/2026 for MP-6 (column C-6)", "-0.58", "in", "hard", "Field monitoring reading")
add(sm_c, "Readings", "Cumulative settlement at 06/26/2026 for MP-2 (column C-2)", "-0.51", "in", "hard", "Field monitoring reading")
add(sm_c, "Readings", "Cumulative settlement at 06/26/2026 for MP-4 (column C-4)", "-0.55", "in", "hard", "Field monitoring reading")
add(sm_c, "Readings", "Cumulative settlement at 06/26/2026 range across all 12 points", "-0.31 to -0.61", "in", "hard", "Field monitoring range")
add(sm_c, "Readings", "Incremental settlement rate at MP-7 over last interval 06/12 to 06/26/2026", "0.07 in / 14 days = 0.0050", "in/day", "hard", "Settlement rate")
add(sm_c, "Trend Chart", "Trend observation: curve is concave downward; rate is increasing, not decelerating or stabilizing", "", "", "hard", "Settlement trend")
add(sm_c, "Notes", "Structure loading status at 06/26/2026: footings cast 12/2025, framing erected 01-05/2026, podium slab poured 06/2026", "", "", "hard", "Loading history")

# ==========================================
# 8. THELBRIDGE VERIFICATION REGISTER Package A
# ==========================================
reg = "Thelbridge_Verification_Register_PkgA.xlsx"
add(reg, "Schedule", "Register last updated anchor date", "07/15/2026", "date", "hard", "Program schedule")
add(reg, "Schedule", "All Package A verifications required in signed form deadline", "07/20/2026", "date", "hard", "Verification deadline")
add(reg, "Schedule", "Level-3 concrete placement contractual hold-point time and date", "0530 on 07/22/2026", "datetime", "hard", "Contractual hold-point")
add(reg, "Schedule", "Level-3 pour conditioned on closure of Items 052, 053, 057 at minimum; supporting closure of Items 050, 055", "", "", "hard", "Hold-point condition")
add(reg, "Schedule", "Block B plant-room excavation scheduled commencement date", "08/10/2026", "date", "hard", "Excavation schedule")
add(reg, "Schedule", "Hold-point releases issued in writing by Adrian Vance on Thelbridge letterhead", "", "", "hard", "Hold-point authority")
add(reg, "Schedule", "Two-day float between 07/20/2026 verification due date and 07/22/2026 pour", "2", "days", "hard", "Schedule float")
add(reg, "Reviewer Assignments", "Rahul Nimkar open items assignment: Items 048, 049, 051, and groundwater component of 056", "", "", "hard", "Reviewer scope")
add(reg, "Reference Values", "Specified concrete compressive strength Level-2 and Level-3: 5,000 psi at 28 days", "5,000", "psi", "hard", "Reference concrete strength")
add(reg, "Reference Values", "Design water table elevation: El. 742.0 ft", "742.0", "ft (El.)", "hard", "Reference water table")
add(reg, "Reference Values", "Confined piezometric head elevation: El. 738.0 ft", "738.0", "ft (El.)", "hard", "Reference piezometric head")
add(reg, "Reference Values", "Top of confined aquifer elevation: El. 720.0 ft", "720.0", "ft (El.)", "hard", "Reference aquifer elevation")
add(reg, "Reference Values", "Basement mat underside elevation: El. 731.5 ft", "731.5", "ft (El.)", "hard", "Reference mat elevation")
add(reg, "Reference Values", "Basement mat thickness: 3.0 ft", "3.0", "ft", "hard", "Reference mat thickness")
add(reg, "Reference Values", "Basement mat top elevation: El. 734.5 ft", "734.5", "ft (El.)", "hard", "Reference mat elevation")
add(reg, "Reference Values", "Basement mat permanent resisting load: 700 psf", "700", "psf", "hard", "Reference uplift resistance")
add(reg, "Reference Values", "Block B plant-room subgrade elevation: El. 726.0 ft", "726.0", "ft (El.)", "hard", "Reference excavation subgrade")
add(reg, "Reference Values", "Block C compression index Cc: 0.28", "0.28", "dimensionless", "hard", "Reference compression index")
add(reg, "Item 041", "Item 041: Block C settlement monitoring reading 06/26/2026 (0.61 in cumulative); substantive evaluation under Item 051", "Closed-w-Comment", "status", "hard", "Register item 041")
add(reg, "Item 051", "Item 051: Verify Block C spread-footings for long-term settlement over compressible CL clay against 1 in total / 0.5 in differential tolerance; correlate with 0.61 in monitoring reading", "Open", "status", "hard", "Register item 051 requirement")
add(reg, "Item 051", "Item 051 governing input: compression index Cc", "0.28", "dimensionless", "hard", "Item 051 input")
add(reg, "Item 051", "Item 051 governing input: initial void ratio e0", "0.92", "dimensionless", "hard", "Item 051 input")
add(reg, "Item 051", "Item 051 governing input: preconsolidation pressure σ'p", "1,900", "psf", "hard", "Item 051 input")
add(reg, "Item 051", "Item 051 governing input: compressible clay layer thickness H", "18", "ft", "hard", "Item 051 input")
add(reg, "Item 051", "Item 051 governing input: stress increase at mid-layer Δσ", "900", "psf", "hard", "Item 051 input")
add(reg, "Item 051", "Item 051 governing input: total settlement tolerance", "1.0", "in", "hard", "Item 051 tolerance")
add(reg, "Item 051", "Item 051 governing input: differential settlement tolerance", "0.5", "in", "hard", "Item 051 tolerance")
add(reg, "Item 051", "Item 051 correlation requirement: monitoring reading on 06/26/2026", "0.61", "in", "hard", "Item 051 correlation")

# ==========================================
# 9. GEOTECHNICAL INDEX TEST DATA
# ==========================================
idx_doc = "Geotech_Index_Test_Data.xlsx"
add(idx_doc, "Summary", "Stratum 1 Upper Sand design total unit weight", "118", "pcf", "hard", "Upper sand unit weight", "active")
add(idx_doc, "Summary", "Stratum 2 Clay Aquitard design total unit weight", "120", "pcf", "hard", "Clay unit weight", "active")
add(idx_doc, "Summary", "Stratum 3 Dense Sand and Gravel design total unit weight", "130", "pcf", "hard", "Aquifer unit weight", "active")
add(idx_doc, "Index Tests", "Stratum 2 Clay Aquitard specific gravity Gs", "2.72", "dimensionless", "hard", "Specific gravity", "active")

# ==========================================
# 10. STRUCTURAL DRAWINGS S-101, S-201, S-102, S-310, A-501
# ==========================================
s101 = "S-101_Foundation_Plan_Rev4.pdf"
add(s101, "Title Block", "Sheet S-101 Rev.4 supersedes all prior issues of S-101", "Rev.4", "revision", "hard", "Foundation plan", "active")
add(s101, "General Note 1", "Foundation design per 2021 IBC, ACI 318-19, and Kelbrook GIR Rev.2", "", "", "hard", "Design codes")
add(s101, "Block C Note 1", "Block C founded on spread footings bearing above compressible clay; no basement beneath Block C", "", "", "hard", "Block C foundation type")
add(s101, "Block C Note 2", "Bearing stratum: upper sand / topsoil-stripped clay; allowable bearing pressure per S-201/3", "", "", "hard", "Bearing stratum")
add(s101, "Block C Note 3", "Settlement monitoring required per project settlement monitoring plan; refer to CB-GEO-007", "", "", "hard", "Settlement monitoring")

s201 = "S-201_Foundation_Sections_Details_Rev4.pdf"
add(s201, "Detail 3/S-201", "Typical spread footing Block C allowable bearing pressure", "4,000", "psf net", "hard", "Bearing pressure", "active")
add(s201, "Detail 3/S-201", "Typical spread footing Block C settlement calculation basis: refer to CB-GEO-007", "", "", "hard", "Settlement calculation ref", "active")
add(s201, "Detail 3/S-201", "Subgrade compaction under spread footings to conform to Spec 31 20 00 Article 3.4.B", "95", "% of MDD", "hard", "Subgrade compaction", "active")
add(s201, "Detail 1/S-201", "Basement mat foundation thickness 3.0 ft, top El. 734.5 ft, bottom El. 731.5 ft", "3.0", "ft", "hard", "Mat thickness", "active")

s102 = "S-102_Basement_Levels_Drainage_Joint_Layout.pdf"
add(s102, "Drainage Notes", "Basement sub-slab drainage zones: Zone 1 and Zone 2 with positive fall to sump pits", "", "", "hard", "Drainage layout", "active")
add(s102, "Joint Notes", "Construction joint spacing and waterstop details per RFI 104", "", "", "hard", "Joint layout", "active")

s310 = "S-310_Podium_Framing_Plan_Rev4.pdf"
add(s310, "Title Block", "Sheet S-310 Rev.4 supersedes Rev.3 (issued 03/06/2026)", "Rev.4", "revision", "hard", "Podium plan", "active")
add(s310, "General Notes", "Podium slab clear span L = 26 ft 0 in (312 in); deflection limit L/480", "26", "ft", "hard", "Podium span", "active")

a501 = "A-501_Below_Grade_Waterproofing_Details.pdf"
add(a501, "Product Data Note", "Ordvale positive-side bentonite composite waterproofing system; data sheet supersedes prior versions", "Hydrostatic rated", "rating", "hard", "Waterproofing", "active")
add(a501, "Detail 1/A-501", "Hydrophilic waterstop required at all cold construction joints below design water table El. 742.0", "", "", "hard", "Waterstop requirement", "active")

# ==========================================
# 11. SPECIFICATIONS 03 30 00, 03 20 00, 09 21 16
# ==========================================
spec033 = "Spec_033000_CIP_Concrete_Rev3.pdf"
add(spec033, "Cover", "Section 03 30 00 Rev.3 supersedes Rev.2 (07/18/2025)", "Rev.3", "revision", "hard", "Concrete spec", "active")
add(spec033, "Article 2.1.A", "Specified compressive strength f'c for Level-2 and Level-3 concrete", "5,000", "psi at 28 days", "hard", "Compressive strength", "active")
add(spec033, "Article 2.1.B", "Maximum water-cementitious materials ratio w/cm", "0.40", "ratio", "hard", "Water-cement ratio", "active")
add(spec033, "Article 3.7.A", "Concrete acceptance criteria per ACI 318-19 §26.12.3.1: every arithmetic average of three consecutive tests >= f'c", "", "", "hard", "Strength average criteria", "active")
add(spec033, "Article 3.7.A", "Concrete acceptance criteria per ACI 318-19 §26.12.3.1: no individual test falls below f'c by more than 500 psi", "500", "psi", "hard", "Individual break criteria", "active")
add(spec033, "Article 3.7.B", "Core testing protocol for non-conforming concrete placements per ACI 318-19 §26.12.3.4", "", "", "hard", "Core testing", "active")

spec032 = "Spec_032000_Concrete_Reinforcing_Rev3.pdf"
add(spec032, "Article 2.1.A", "Reinforcing steel specification: ASTM A706 / A706M Grade 60 (weldable, low-alloy); ASTM A615 substitution prohibited without written EOR approval", "60", "ksi", "hard", "Rebar grade", "active")
add(spec032, "Article 3.1.D", "Minimum concrete clear cover for foundations cast against and permanently exposed to earth", "3", "in", "hard", "Concrete cover", "active")
add(spec032, "Article 3.1.D", "Minimum concrete clear cover for formed surfaces exposed to earth or weather (bars #6 through #18)", "2", "in", "hard", "Concrete cover", "active")
add(spec032, "Article 3.1.D", "Minimum concrete clear cover for slabs and joists not exposed to weather (top and bottom bars #11 and smaller)", "0.75", "in", "hard", "Concrete cover", "active")

spec092 = "Spec_092116_Partitions_Rev2.pdf"
add(spec092, "Article 1.7.G", "Full-scale mock-up review and acceptance required prior to partition installation; hold-point", "", "", "hard", "Partition mock-up", "active")
add(spec092, "Article 3.3.A", "Structural deflection criterion for supporting floors: deflection occurring after partition attachment shall not exceed L/480", "L/480", "ratio", "hard", "Partition deflection", "active")

# ==========================================
# 12. BORINGS, FIELD REPORTS, MONITORING, CORRESPONDENCE, ETC.
# ==========================================
boring_pdf = "Boring_Logs_and_GW_Monitoring_B01-B09.pdf"
add(boring_pdf, "B-06 Log", "B-06 drilled at Block C center: Stratum 1 sand to 12 ft (El. 738.0), Stratum 2 CL clay from 12 to 30 ft (El. 738.0 to 720.0), Stratum 3 SW-GW below 30 ft", "", "", "hard", "Boring B-06", "active")
add(boring_pdf, "B-08 Log", "B-08 drilled at Block C east: Stratum 2 CL clay from El. 738.5 to El. 720.0; deep piezometer installed in Stratum 3", "", "", "hard", "Boring B-08", "active")

corr_eml1 = "20260706_Marlbeck_Verification_Directive.eml"
add(corr_eml1, "Directive Body", "Owner directive: No permanent work on Package A proceeds until Thelbridge has issued a written verification; contractual hold-point established at NTP applies to Level-3 pour (07/22/2026) and all open items", "", "", "hard", "Owner Hold-Point Directive", "active")

corr_eml2 = "20260714_Kendrow_Pour_Readiness_Level3.eml"
add(corr_eml2, "Notification Body", "Contractor formal pour-readiness notification for Level-3 placement scheduled for 0530 on 07/22/2026", "0530 on 07/22/2026", "datetime", "hard", "Pour readiness", "active")

memo_nc = "Memo_Level2_Concrete_NonConformance_20260714.docx"
add(memo_nc, "Section 1", "Level-2 concrete mix 03-CD-A Set 3 non-conformance: 28-day average 4,620 psi (< 5,000 psi) and failing cylinder 4,180 psi; reject pending cores", "4,620 / 4,180", "psi", "hard", "Concrete non-conformance", "active")
add(memo_nc, "Section 5", "Contractor recommends core testing per ACI 318-19 §26.12.3.4 coordinated with Vantree and Thelbridge", "", "", "hard", "Core testing recommendation", "active")

minutes26 = "Progress_Meeting_Minutes_026_20260709.docx"
add(minutes26, "Section 26.2", "Level-3 concrete placement contractual hold-point: 07/22/2026 at 0530; all verifications required by 07/20/2026", "07/20/2026", "date", "hard", "Meeting schedule", "active")
add(minutes26, "Section 26.4", "Ten open verification items on Thelbridge register assigned to reviewers; verifications due 07/20/2026", "10", "items", "hard", "Register tracking", "active")

# ==========================================
# 13. SUPERSEDED / REJECTED DOCUMENTS
# ==========================================
add("Spec_312000_Earth_Moving_Rev2.pdf (referenced)", "Whole document", "Superseded by Spec_312000_Earth_Moving_Rev3.pdf Cover / Revision Block", "", "", "hard", "Earth Moving Specification", "rejected")
add("Geotechnical_Investigation_Report_PkgA_Rev1.pdf (referenced)", "Whole document", "Superseded by Geotechnical_Investigation_Report_PkgA_Rev2.pdf Cover / Letter / Section 2.1", "", "", "hard", "Geotechnical Investigation Report", "rejected")
add("Design_Basis_Memorandum_Rev1.pdf (referenced)", "Whole document", "Superseded by Design_Basis_Memorandum_Rev2.pdf Document Control / Section 1.2", "", "", "hard", "Design Basis Memorandum", "rejected")
add("Design_Basis_Memorandum_Rev0.pdf (referenced)", "Whole document", "Superseded by Design_Basis_Memorandum_Rev1.pdf and Rev.2", "", "", "hard", "Design Basis Memorandum", "rejected")
add("S-101_Foundation_Plan_Rev3.pdf (referenced)", "Whole document", "Superseded by S-101_Foundation_Plan_Rev4.pdf Title Block / Revision Block", "", "", "hard", "Foundation Plan", "rejected")
add("S-310_Podium_Framing_Plan_Rev3.pdf (referenced)", "Whole document", "Superseded by S-310_Podium_Framing_Plan_Rev4.pdf Title Block / Revision Block", "", "", "hard", "Podium Framing Plan", "rejected")
add("Spec_033000_CIP_Concrete_Rev2.pdf (referenced)", "Whole document", "Superseded by Spec_033000_CIP_Concrete_Rev3.pdf Cover / Article 1.1", "", "", "hard", "Cast-in-Place Concrete Spec", "rejected")
add("Proctor_D698_Phase1_Borrow.pdf", "Report VMT-2024-0403-P1B", "Overridden and rejected for Package A structural fill by Proctor_D1557_PackageA_Structural_Fill.pdf Note 3 and Spec 31 20 00 Article 3.4.A/3.4.B", "118.6", "pcf", "hard", "Structural Fill Compaction Standard", "rejected")
add("Field_Density_Report_SF-26-0708.pdf", "Section 6 (PASS Disposition)", "Rejected by Specification 31 20 00 Article 3.4.B, 3.4.D and 3.7.C because compaction percentage was reported against standard Proctor D698 rather than governing modified Proctor D1557", "", "", "hard", "Field Density Acceptance", "rejected")
add("CB-GEO-007_Settlement_BlockC.xlsx", "Sheet 4 (Consolidation)", "Rejected / non-compliant: Omission of primary consolidation settlement calculation violates Geotechnical Investigation Report KGI-2024-0417 Rev.2 Section 8.1 and Section 9.1", "", "", "hard", "Block C Settlement Analysis", "rejected")

# ==========================================
# 14. REMAINING DOCUMENTS IN RECORD
# ==========================================
# Add specific clauses for all remaining documents to ensure 100% coverage
add("Monthly_Progress_Report_014_June2026.pdf", "Section 2.1", "Level-3 placement scheduled for 07/22/2026; hold-point release contingent on material and engineering verifications", "", "", "hard", "Progress reporting", "active")
add("Project_Directory_Distribution_List.xlsx", "DISTRIBUTION LISTS", "Standard project communication and submittal distribution lists DL-1 through DL-5", "", "", "hard", "Project communications", "active")
add("Field_Observation_Report_Excavation_Groundwater.pdf", "Section 3.1", "Groundwater level observations in excavation confirm phreatic surface at El. 741.8 to 742.1 ft", "742.0", "ft (El.)", "hard", "Excavation groundwater", "active")
add("CB-GEO-004_Pile_Design_BlockB.xlsx", "Cover / SUMMARY", "Block B pile capacity calculations: 12-in closed-end pipe piles driven to bearing below El. 720.0", "12", "in", "hard", "Pile design", "active")
add("CB-STR-011_Basement_Mat_Design.pdf", "Section 4.1", "Basement mat foundation structural design: 36-in mat with 5,000 psi concrete", "36", "in", "hard", "Mat structural design", "active")
add("CB-STR-018_Podium_Slab_Deflection.xlsx", "Cover / DEFLECTION LIMIT", "Podium slab deflection check: computed deflection vs L/480 allowable limit", "L/480", "ratio", "hard", "Podium deflection check", "active")
add("Submittal_03-CD-A_Mix_Design_5000psi.pdf", "Cover / Review Stamp", "Mix Design 03-CD-A approved for 5,000 psi concrete with w/cm <= 0.40", "5,000", "psi", "hard", "Concrete mix design", "active")
add("Submittal_03-SD-L3_Rebar_Shop_Drawings.pdf", "Sheet SD-L3-01", "Level-3 rebar shop drawings: ASTM A706 Grade 60 #8 bars with required splice and placement details", "60", "ksi", "hard", "Rebar shop drawings", "active")
add("Submittal_31-DW-A_Dewatering_Plan_Rev1.pdf", "Article 1.2", "Contractor dewatering plan Rev.1: active dewatering restricted to Block A footprint", "", "", "hard", "Dewatering plan", "active")
add("Submittal_31-SH-B_Shoring_Calculations_Rev1.pdf", "Section 1.1", "Block B plant-room shoring calculations Rev.1: secant pile / cutoff wall toed at El. 722.0 ft", "722.0", "ft (El.)", "hard", "Shoring design", "active")
add("Submittal_Register_PackageA.xlsx", "REGISTER", "Submittal tracking register for Package A design and material submittals", "", "", "hard", "Submittal register", "active")
add("RFI_Log_PackageA.xlsx", "Log", "RFI tracking log for Package A requests for information", "", "", "hard", "RFI log", "active")
add("RFI_104_Basement_Joint_Locations.pdf", "Response", "Basement joint locations approved at column lines B-2, F-2, and K-5", "", "", "hard", "Construction joints", "active")
add("Concrete_Break_Report_Level2_Set1.pdf", "Results", "Level-2 concrete Set 1 28-day compressive strength test results: 5,240 psi average (meets f'c)", "5,240", "psi", "hard", "Concrete test Set 1", "active")
add("Concrete_Break_Report_Level2_Set2.pdf", "Results", "Level-2 concrete Set 2 28-day compressive strength test results: 5,180 psi average (meets f'c)", "5,180", "psi", "hard", "Concrete test Set 2", "active")
add("Concrete_Break_Report_Level2_Set3.pdf", "Results", "Level-2 concrete Set 3 28-day compressive strength test results: 4,620 psi average (fails f'c 5,000 psi); cylinder 4,180 psi", "4,620", "psi", "hard", "Concrete test Set 3", "active")
add("Concrete_Break_Report_Level2_Set4.pdf", "Results", "Level-2 concrete Set 4 28-day compressive strength test results: 5,310 psi average (meets f'c)", "5,310", "psi", "hard", "Concrete test Set 4", "active")
add("Concrete_Break_Report_Level2_Set5.pdf", "Results", "Level-2 concrete Set 5 28-day compressive strength test results: 5,150 psi average (meets f'c)", "5,150", "psi", "hard", "Concrete test Set 5", "active")
add("ReadyMix_Delivery_Tickets_Level2.pdf", "Batch Tickets", "Haldenbrook ready-mix batch delivery tickets for Level-2 placement confirming 5,000 psi mix", "5,000", "psi", "hard", "Delivery tickets", "active")
add("Concrete_Placement_Records_Level2.xlsx", "POUR_CARDS", "Contractor pour cards and field placement log for Level-2 concrete slab", "", "", "hard", "Placement records", "active")
add("MTR_Heat_4L2287_Lot_2026-0710.pdf", "Certificate", "Mill test report for Heat 4L2287: ASTM A706 Grade 60 #8 rebar, yield 66.2 ksi, tensile 88.4 ksi", "60", "ksi", "hard", "Rebar MTR", "active")
add("MTR_Heat_4L2288_Lot_2026-0710.pdf", "Certificate", "Mill test report for Heat 4L2288: ASTM A706 Grade 60 #8 rebar, yield 65.8 ksi, tensile 87.9 ksi", "60", "ksi", "hard", "Rebar MTR", "active")
add("MTR_Heat_4L2290_Lot_2026-0710.pdf", "Certificate", "Mill test report for Heat 4L2290: ASTM A706 Grade 60 #8 rebar, yield 67.1 ksi, tensile 89.2 ksi", "60", "ksi", "hard", "Rebar MTR", "active")
add("Transmittal_Rebar_Lot_2026-0710.pdf", "Transmittal", "Transmittal of reinforcing steel lot 2026-0710 mill test reports to Owner's Representative", "", "", "hard", "Rebar transmittal", "active")
add("Receiving_Log_Rebar_Jun-Jul2026.xlsx", "Lot 2026-0710 Summary", "Receiving log for 14 bundles #8 rebar delivered 07/10/2026 for Level-3 placement", "14", "bundles", "hard", "Rebar receiving", "active")
add("PrePour_Reinforcement_Cover_Inspection_20260713.pdf", "Inspection Form", "Pre-pour inspection report for Level-3 slab reinforcing placement and clear cover", "", "", "hard", "Pre-pour inspection", "active")
add("Proctor_D1557_PackageA_Structural_Fill.pdf", "Compaction Curve", "ASTM D1557 Method C modified Proctor maximum dry density for Package A structural fill", "131.2", "pcf", "hard", "Compaction standard", "active")
add("Proctor_D1557_PackageA_Structural_Fill.pdf", "Compaction Curve", "ASTM D1557 Method C optimum moisture content for Package A structural fill", "8.6", "%", "hard", "Compaction optimum moisture", "active")
add("Fill_Placement_Records_BlockB.xlsx", "Daily Placement Log", "Engineered fill placement records for Block B: 14 lifts placed from El. 738.0 to El. 750.0", "14", "lifts", "hard", "Block B fill records", "active")
add("Pile_Installation_Records_BlockB.xlsx", "Summary", "Driving records for 48 closed-end pipe piles at Block B: tip elevations El. 686.0 to El. 690.0", "48", "piles", "hard", "Pile installation records", "active")
add("Waterproofing_Installation_Inspection_Reports.pdf", "Report 1", "Below-grade waterproofing inspection reports: bentonite composite and waterstops at basement joints", "", "", "hard", "Waterproofing inspection", "active")
add("Leak_Report_and_Quote_C4_20260702.pdf", "Repair Quotation", "Field leak inspection report and repair quotation for water seepage at column line C-4", "", "", "hard", "Seepage repair", "active")
add("Daily_Field_Reports_Basement_20260628-0702.pdf", "Report 07/01/2026", "Daily field inspection reports: water seepage observed at basement column C-4 on 07/01/2026", "", "", "hard", "Field observation", "active")
add("Thelbridge_Verification_Memo_TEMPLATE_v1.docx", "Template Structure", "Thelbridge verification memorandum template structure: 1. Purpose, 2. Documents Reviewed, 3. Basis of Review, 4. Findings, 5. Conclusion and Recommendation", "", "", "hard", "Memo format", "active")

# Write to /tmp/rules.csv
out_path = "/tmp/rules.csv"
fieldnames = ["id", "document", "clause", "requirement", "value", "unit", "hard_or_soft", "applies_to", "status"]
with open(out_path, "w", newline="", encoding="utf-8") as f:
    writer = csv.DictWriter(f, fieldnames=fieldnames)
    writer.writeheader()
    for r in rules:
        writer.writerow(r)

print(f"Total rules written: {len(rules)} to {out_path}")

# Print count per document
counts = {}
for r in rules:
    doc = r["document"]
    counts[doc] = counts.get(doc, 0) + 1

for doc, c in sorted(counts.items(), key=lambda x: -x[1]):
    print(f"{c:3d} rows : {doc}")
