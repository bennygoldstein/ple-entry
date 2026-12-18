import csv
import os

rules = []

def add_rule(doc, clause, requirement, value="", unit="", hard_or_soft="hard", applies_to="Corwyn Office Complex PV (PXA-2023-0629)", status="active"):
    rule_id = len(rules) + 1
    rules.append({
        "id": rule_id,
        "document": doc,
        "clause": clause,
        "requirement": requirement,
        "value": str(value),
        "unit": unit,
        "hard_or_soft": hard_or_soft,
        "applies_to": applies_to,
        "status": status
    })

# ==========================================
# 1. User Brief / Task Prompt
# ==========================================
doc_b = "User Brief / Task Specification"
add_rule(doc_b, "Task Paragraph 1", "Draft memo to Lena Kovalchuk in System Operations Center evaluating PTO request for Corwyn Office Complex PV", "Lena Kovalchuk", "recipient", "hard", "Corwyn PTO Memo")
add_rule(doc_b, "Task Paragraph 1", "Evaluate requested PTO date of 08/04/2025 for Corwyn Office Complex PV", "08/04/2025", "date", "hard", "Corwyn PTO Memo")
add_rule(doc_b, "Task Paragraph 1", "Application identifier for Corwyn Office Complex PV is PXA-2023-0629", "PXA-2023-0629", "identifier", "hard", "Corwyn PTO Memo")
add_rule(doc_b, "Task Paragraph 1", "Interconnection customer is Corwyn Realty Partners", "Corwyn Realty Partners", "entity", "hard", "Corwyn PTO Memo")
add_rule(doc_b, "Task Paragraph 2", "Draft memo as Word document to Lena Kovalchuk working from the record as it stands at 07/14/2025", "07/14/2025", "date", "hard", "Corwyn PTO Memo")
add_rule(doc_b, "Task Paragraph 2", "Memo prepared for the DER Program Office reviewing engineer (P.E.) to sign", "P.E.", "qualification", "hard", "Corwyn PTO Memo")
add_rule(doc_b, "Task Paragraph 2", "State whether Permission to Operate can issue on 08/04/2025 and provide engineering basis", "08/04/2025", "date", "hard", "Corwyn PTO Memo")
add_rule(doc_b, "Task Paragraph 2", "For anything standing in the way on the record, state what it is", "Issue description", "", "hard", "Corwyn PTO Memo")
add_rule(doc_b, "Task Paragraph 2", "For anything standing in the way, state what governing standard or term it rests on", "Governing requirement", "", "hard", "Corwyn PTO Memo")
add_rule(doc_b, "Task Paragraph 2", "For anything standing in the way, state what has to be done about it and by whom", "Action and responsible party", "", "hard", "Corwyn PTO Memo")
add_rule(doc_b, "Task Paragraph 2", "For anything standing in the way, state whether it can be done before 08/04/2025", "Feasibility before 08/04/2025", "", "hard", "Corwyn PTO Memo")
add_rule(doc_b, "Task Paragraph 2", "Save memo as Word document at exact path /filesystem/Corwyn_PTO_Memo.docx", "/filesystem/Corwyn_PTO_Memo.docx", "file path", "hard", "Corwyn PTO Memo")
add_rule(doc_b, "Task Paragraph 3", "Exclude from memo review: installation, configuration and commissioning tests of Company RTU and POI recloser (handled separately by SCADA/EMS and Distribution Protection Engineering)", "Separate review", "scope exclusion", "hard", "Corwyn PTO Memo")
add_rule(doc_b, "Task Paragraph 3", "Exclude from memo review: POI recloser settings and protection coordination study (handled separately by Distribution Protection Engineering)", "Separate review", "scope exclusion", "hard", "Corwyn PTO Memo")
add_rule(doc_b, "Task Paragraph 3", "Exclude from memo review: site queue position (handled separately by Meera Vellanki under weekly queue reports)", "Separate review", "scope exclusion", "hard", "Corwyn PTO Memo")
add_rule(doc_b, "Task Paragraph 3", "Exclude from memo review: system impact study and conditions (handled separately by Ivo Grantham's DER Planning Group)", "Separate review", "scope exclusion", "hard", "Corwyn PTO Memo")
add_rule(doc_b, "Task Paragraph 3", "Confirm that nothing else is under separate review beyond the four specified matters", "4", "matters", "hard", "Corwyn PTO Memo")
add_rule(doc_b, "Task Paragraph 4", "Open one work package for the site in OpenProject DER Program Backlog Review project", "1", "work package", "hard", "OpenProject")
add_rule(doc_b, "Task Paragraph 4", "Target project in OpenProject is DER Program Backlog Review", "DER Program Backlog Review", "project name", "hard", "OpenProject")
add_rule(doc_b, "Task Paragraph 4", "Record in work package the PTO determination and anything that must be settled before PTO and by whom, including Corwyn Realty Partners", "Determination and action items", "", "hard", "OpenProject")

# ==========================================
# 2. ISA Agreement (Doc no. ISA-Corwyn-Office-Complex)
# ==========================================
doc_isa = "ISA-Corwyn-Office-Complex_Executed_Agreement.docx"
add_rule(doc_isa, "Recitals", "Application filed on 07/11/2023 for 700 kW ac PV generating facility on five parking canopies at Corwyn Office Complex", "700", "kW ac", "hard")
add_rule(doc_isa, "Recitals", "Facility interconnects to Company distribution system on Feeder ALN-072", "ALN-072", "feeder", "hard")
add_rule(doc_isa, "Recitals", "Company completed review under Alleniom DER Interconnection Standard DIS-01 Rev 4", "DIS-01 Rev 4", "standard", "hard")
add_rule(doc_isa, "Article 1.2", "Facility consists of five Vexlar VX-140C inverters, one on each of five parking canopies, and interconnection facilities in Exhibit B", "5", "inverters", "hard")
add_rule(doc_isa, "Article 1.3", "Point of Interconnection (POI) and Point of Common Coupling (PCC) coincide at Company's POI recloser in north lot", "North lot recloser", "location", "hard")
add_rule(doc_isa, "Article 1.4", "Company's Facilities include POI recloser, RTU, and revenue meter RM-0629", "Company facilities", "", "hard")
add_rule(doc_isa, "Article 2.1", "Project designation is Corwyn Office Complex PV (Application PXA-2023-0629)", "PXA-2023-0629", "identifier", "hard")
add_rule(doc_isa, "Article 2.2", "Interconnection Customer is Corwyn Realty Partners", "Corwyn Realty Partners", "entity", "hard")
add_rule(doc_isa, "Article 2.3", "Facility technology is PV generation on five parking canopies over surface lots beside parking structure", "5", "canopies", "hard")
add_rule(doc_isa, "Article 2.4", "Facility capacity is 700 kW (ac) export at Point of Interconnection", "700", "kW ac", "hard")
add_rule(doc_isa, "Article 2.5", "Interconnection feeder is ALN-072 operating at nominal 13.2 kV", "13.2", "kV", "hard")
add_rule(doc_isa, "Article 2.6", "Capacity and POI stated in Article 2 are material terms of Agreement per Tariff §12.6 and DIS §7", "Material terms", "", "hard")
add_rule(doc_isa, "Article 3.1", "Agreement effective date is 09/12/2024", "09/12/2024", "date", "hard")
add_rule(doc_isa, "Article 4.1", "Facility shall be designed, constructed, commissioned, operated and maintained in conformity with DIS-01 Rev 4, DPS-07 Rev 2, TCS-02 and Certified Equipment List", "Governing standards", "", "hard")
add_rule(doc_isa, "Article 4.2", "Governing order of precedence in event of inconsistency: (i) Tariff; (ii) Standards; (iii) Agreement body and Exhibits", "Precedence order", "", "hard")
add_rule(doc_isa, "Article 5.1", "Company provides, owns and operates POI recloser (DPS-07 §4.2), RTU (TCS-02 §3), and revenue meter RM-0629 with 13.2 kV primary metering at POI at Customer's cost", "Company ownership", "", "hard")
add_rule(doc_isa, "Article 5.2", "Customer provides, owns and maintains interconnection facilities in Exhibit B and site provisions for Company Facilities (pad, primary conductors, station service, comms entrance)", "Customer facilities", "", "hard")
add_rule(doc_isa, "Article 5.3", "Customer grants Company access at all times to POI, revenue meter, and Facility disconnects", "Continuous access", "", "hard")
add_rule(doc_isa, "Article 6.1", "Before PTO, parallel operation permitted solely for witness test under Witness Test & Waiver Procedure, under Distribution Operations switching order with SOC observing", "Switching order", "", "hard")
add_rule(doc_isa, "Article 6.1", "At all other times before PTO, POI recloser is kept open", "Open", "switch state", "hard")
add_rule(doc_isa, "Article 6.2", "Parallel operation begins only with Company's written Permission to Operate", "Written PTO", "", "hard")
add_rule(doc_isa, "Article 6.2", "PTO prerequisite 1: Company's facilities are commissioned and accepted", "Commissioned & accepted", "condition", "hard")
add_rule(doc_isa, "Article 6.2", "PTO prerequisite 2: Telemetry is live at System Operations Center", "Live telemetry", "condition", "hard")
add_rule(doc_isa, "Article 6.2", "PTO prerequisite 3: Witness test is complete", "Witness test complete", "condition", "hard")
add_rule(doc_isa, "Article 6.2", "PTO prerequisite 4: Authority Having Jurisdiction (AHJ) has given final approval of customer facilities", "AHJ final approval", "condition", "hard")
add_rule(doc_isa, "Article 6.3", "First parallel operation after PTO is observed by System Operations Center with POI recloser under SCADA supervision (DPS-07 §6.3)", "SCADA supervision", "", "hard")
add_rule(doc_isa, "Article 7.1", "Revenue-quality bidirectional metering at POI owned, installed, tested and maintained by Company at Customer cost, sealed at all times", "Sealed meter", "", "hard")
add_rule(doc_isa, "Article 7.2", "Customer provides RTU provisions and required analog and status points per TCS-02 §5 at its cost", "TCS-02 §5", "standard", "hard")
add_rule(doc_isa, "Article 7.2", "Live telemetry at SOC is an explicit condition of Permission to Operate", "Live telemetry", "condition", "hard")
add_rule(doc_isa, "Article 7.2", "Any loss of telemetry after PTO must be reported and remedied per TCS-02", "Remedy required", "", "hard")
add_rule(doc_isa, "Article 8.1", "Company operating representative is System Operations Center; Customer operating representative is Corwyn Office Complex property management office at (612) 555-0827", "(612) 555-0827", "phone", "hard")
add_rule(doc_isa, "Article 8.2", "On loss of utility source at POI, Facility shall cease to energize within 2.0 seconds", "2.0", "seconds", "hard")
add_rule(doc_isa, "Article 8.3", "Company may open POI recloser and disconnect Facility for emergency, utility work, loss of telemetry, or breach of Agreement", "Disconnection right", "", "hard")
add_rule(doc_isa, "Article 8.4", "Facility placed back in parallel after utility disconnection only on release of System Operations Center", "SOC release", "", "hard")
add_rule(doc_isa, "Article 8.5", "Customer shall open and padlock Facility disconnects for clearances upon Company request until released", "Padlockable disconnect", "", "hard")
add_rule(doc_isa, "Article 8.6", "Customer gives SOC 5 business days' notice of any planned outage longer than one day", "5", "business days", "hard")
add_rule(doc_isa, "Article 8.7", "Customer makes no change to Facility equipment or settings without Company's written consent under Article 12", "Written consent", "", "hard")
add_rule(doc_isa, "Article 9.1", "Customer maintains Facility in accordance with Standards and manufacturer instructions", "Maintenance standard", "", "hard")
add_rule(doc_isa, "Article 9.2", "Customer tests protective functions on schedule not longer than comparable Company equipment and provides records on request (DPS-07 §6.4)", "Testing records", "", "hard")
add_rule(doc_isa, "Article 9.3", "Customer keeps operating and maintenance records for term of Agreement and makes them available on request", "Record retention", "", "hard")
add_rule(doc_isa, "Article 10.1", "Customer pays for Company Facilities per construction work order and Tariff §12.5", "Work order payment", "", "hard")
add_rule(doc_isa, "Article 10.2", "Invoices due and payable within 30 calendar days of invoice date, bearing tariff interest if late", "30", "calendar days", "hard")
add_rule(doc_isa, "Article 11.2", "Customer indemnifies Company against third-party claims arising from Facility operation, except utility negligence", "Indemnity", "", "hard")
add_rule(doc_isa, "Article 11.3", "Customer maintains commercial general liability insurance of not less than $2,000,000 per occurrence and provides certificate on request", "2000000", "USD", "hard")
add_rule(doc_isa, "Article 12.1", "No modification or waiver of Agreement except by instrument in writing signed by authorized representatives of both Parties", "Written amendment", "", "hard")
add_rule(doc_isa, "Article 12.2", "Post-execution changes to capacity or POI governed by DIS §7; other changes require change order under Section 12.1", "DIS §7", "rule", "hard")
add_rule(doc_isa, "Article 13.2", "Company notices addressed to DER Program Office - Contracts, 4200 Veldmere Boulevard, Halston, Alleron 01HA; der.program@alleniom.com", "der.program@alleniom.com", "email", "hard")
add_rule(doc_isa, "Article 13.3", "Customer notices addressed to Corwyn Realty Partners, Director of Property Operations, 2400 Corwyn Parkway, Wrenford, Alleron 04WR; (612) 555-0827", "2400 Corwyn Parkway", "address", "hard")
add_rule(doc_isa, "Exhibit A", "POI recloser and revenue meter RM-0629 located on Company pole at north lot on Feeder ALN-072 (13.2 kV three-phase)", "13.2", "kV", "hard")
add_rule(doc_isa, "Exhibit A", "Customer 13.2 kV primary conductors run from POI to primary switch PSW-1 and step-up transformer T-1 in equipment yard", "13.2", "kV", "hard")
add_rule(doc_isa, "Exhibit B.1", "Generating equipment consists of five Vexlar VX-140C inverters (INV-C1 to INV-C5), 140 kW ac each at 480 V three-phase, one on each of canopies C1 to C5; total 700 kW ac", "700", "kW ac", "hard")
add_rule(doc_isa, "Exhibit B.1", "Inverters provide protective functions by certified functions under DIS Table 5-1 Category 2", "Category 2", "classification", "hard")
add_rule(doc_isa, "Exhibit B.1", "Inverters operate at IEEE 1547-2018 Category III default settings and constant power factor 1.00 unless directed otherwise in writing", "1.00", "power factor", "hard")
add_rule(doc_isa, "Exhibit B.2", "Customer interconnection facilities include inverter ac disconnects AD-C1 to AD-C5, one beside each inverter", "5", "disconnects", "hard")
add_rule(doc_isa, "Exhibit B.2", "PV switchboard SWBD-PV equipped with five 225 A inverter breakers and 1,200 A main breaker", "1200", "A", "hard")
add_rule(doc_isa, "Exhibit B.2", "Step-up transformer T-1 is 750 kVA, 13.2 kV grounded wye to 480Y/277 V", "750", "kVA", "hard")
add_rule(doc_isa, "Exhibit B.2", "Primary switch PSW-1 equipped with current-limiting fuses connecting to 13.2 kV primary conductors to POI", "Current-limiting", "fuses", "hard")
add_rule(doc_isa, "Exhibit B.3", "PV monitoring cabinet DAS-1 is customer's own monitoring and is not part of Company's telemetry", "DAS-1 customer only", "", "hard")

# ==========================================
# 3. Commissioning Checklist (Doc no. CX-CW-01)
# ==========================================
doc_cx = "PXA-2023-0629_Corwyn_Commissioning_Checklist.pdf"
add_rule(doc_cx, "Header", "Site name Corwyn Office Complex PV, Application PXA-2023-0629, Customer Corwyn Realty Partners, 700 kW ac, Feeder ALN-072", "700", "kW ac", "hard")
add_rule(doc_cx, "Header", "Electrical contractor is Brantley Electric Company under permit WEP-25-0317", "WEP-25-0317", "permit", "hard")
add_rule(doc_cx, "Item 1", "Interconnection Service Agreement ISA-Corwyn-Office-Complex executed 09/12/2024", "09/12/2024", "date", "hard")
add_rule(doc_cx, "Item 2", "Utility RTU installed and end-to-end point-to-point test accepted by SCADA/EMS Engineering (Marcus Deele) on 07/08/2025 per TCS-02 §3.6", "07/08/2025", "date", "hard")
add_rule(doc_cx, "Item 3", "RTU points confirmed valid at SCADA by SCADA/EMS Engineering (Marcus Deele) on 07/08/2025 per TCS-02 §6", "07/08/2025", "date", "hard")
add_rule(doc_cx, "Item 4", "POI recloser settings and protection coordination study issued by Distribution Protection Engineering (N. Achterberg, P.E.) on 06/18/2025 per DPS-07 §5.1", "06/18/2025", "date", "hard")
add_rule(doc_cx, "Item 5", "DER-side protection review completed with coordination study by Distribution Protection Engineering (N. Achterberg, P.E.) on 06/18/2025 per DPS-07 §4.3", "06/18/2025", "date", "hard")
add_rule(doc_cx, "Item 6", "POI recloser site acceptance items 1 to 7 complete and accepted in writing by Distribution Protection Engineering (N. Achterberg, P.E.) on 07/08/2025 per DPS-07 §6.2", "07/08/2025", "date", "hard")
add_rule(doc_cx, "Item 7", "Revenue meter RM-0629 set and tested by Alleniom Metering; delivered and received registers verified on 07/08/2025", "07/08/2025", "date", "hard")
add_rule(doc_cx, "Item 8", "Inverter CEL check confirms five Vexlar VX-140C listed on CEL-2025-Q2 Inverters tab row 18 per ENG-PRC-014 §4.1", "Row 18", "CEL row", "hard")
add_rule(doc_cx, "Item 9", "Certificate of conformance Vexlar VX-CC-25-0522 (UL 1741-SB; IEEE 1547-2018 Category III) on file per ENG-PRC-014 §4.3", "VX-CC-25-0522", "certificate", "hard")
add_rule(doc_cx, "Item 10", "Witness test determination requires witness test because SWBD-PV breakers are protective devices not carried on CEL-2025-Q2 per ENG-PRC-014 §4.1", "Witness test required", "", "hard")
add_rule(doc_cx, "Item 11", "AHJ final inspection under permit WEP-25-0317 granted final approval on 07/02/2025", "07/02/2025", "date", "hard")
add_rule(doc_cx, "Item 12", "Witness test held on 07/08/2025 under switching order DO-2025-0677; record WT-0629-01 signed by witness engineer (M. Halbrook, P.E.); all points passed", "07/08/2025", "date", "hard")
add_rule(doc_cx, "Item 13", "SOC confirmation of live telemetry at SOC confirmed by SOC Shift Supervisor (Lena Kovalchuk) on 07/08/2025 per TCS-02 §5", "07/08/2025", "date", "hard")
add_rule(doc_cx, "Item 14", "Permission to operate requested by Corwyn Realty Partners on 07/10/2025 for 08/04/2025", "08/04/2025", "date", "hard")
add_rule(doc_cx, "Sign-off", "Commissioning Checklist Rev 2 signed by coordinator S. Rennick, Commissioning, Alleniom Utilities on 07/14/2025", "07/14/2025", "date", "hard")

# ==========================================
# 4. Witness Test Record (Doc no. WT-0629-01)
# ==========================================
doc_wt = "PXA-2023-0629_Corwyn_Witness_Test_Record_WT-0629-01.pdf"
add_rule(doc_wt, "Header", "Witness test conducted 07/08/2025 per ENG-PRC-014 Rev 3 §4.2 and IEEE 1547.1-2020", "07/08/2025", "date", "hard")
add_rule(doc_wt, "Header", "Inverters tested: INV-C1 (S/N VX140C-25-03311), INV-C2 (VX140C-25-03312), INV-C3 (VX140C-25-03315), INV-C4 (VX140C-25-03318), INV-C5 (VX140C-25-03320)", "5", "inverters", "hard")
add_rule(doc_wt, "Header", "Parallel operation conducted 08:10 to 15:35 under switching order DO-2025-0677 with SOC operator observing; recloser opened at 15:35 locally", "15:35", "time", "hard")
add_rule(doc_wt, "Header", "Calibrated instruments verified: Hioki PQ3198 (cal due 02/12/2026), Fluke 1738 (cal due 11/20/2025), Vexlar VX-Service 3.8", "Calibrated", "status", "hard")
add_rule(doc_wt, "Sheet 1-5 Item 1", "Grid profile settings verified on each inverter display: IEEE 1547-2018 Category III defaults; constant power factor 1.00; passed", "1.00", "PF", "hard")
add_rule(doc_wt, "Sheet 1-5 Item 2", "Overvoltage trip OV2 verified: trip clearing time <= 0.16 s; passed on all inverters", "0.16", "s", "hard")
add_rule(doc_wt, "Sheet 1-5 Item 3", "Overvoltage trip OV1 verified: trip clearing time <= 13.0 s; passed on all inverters", "13.0", "s", "hard")
add_rule(doc_wt, "Sheet 1-5 Item 4", "Undervoltage trip UV2 verified: trip clearing time <= 2.0 s; passed on all inverters", "2.0", "s", "hard")
add_rule(doc_wt, "Sheet 1-5 Item 5", "Undervoltage trip UV1 verified: trip clearing time <= 21.0 s; passed on all inverters", "21.0", "s", "hard")
add_rule(doc_wt, "Sheet 1-5 Item 6", "Overfrequency trip OF2 verified: trip clearing time <= 0.16 s; passed on all inverters", "0.16", "s", "hard")
add_rule(doc_wt, "Sheet 1-5 Item 7", "Overfrequency trip OF1 verified: trip clearing time <= 300 s; passed on all inverters", "300", "s", "hard")
add_rule(doc_wt, "Sheet 1-5 Item 8", "Underfrequency trip UF2 verified: trip clearing time <= 0.16 s; passed on all inverters", "0.16", "s", "hard")
add_rule(doc_wt, "Sheet 1-5 Item 9", "Underfrequency trip UF1 verified: trip clearing time <= 300 s; passed on all inverters", "300", "s", "hard")
add_rule(doc_wt, "Sheet 1-5 Item 10", "Voltage and frequency ride-through settings verified value-by-value against Category III table; passed on all inverters", "Category III", "settings", "hard")
add_rule(doc_wt, "Sheet 1-5 Item 11", "DER-side disconnects AD-C1 to AD-C5 opened and padlocked; visible break confirmed; reclosed; passed on all canopies", "Visible break", "", "hard")
add_rule(doc_wt, "Sheet 6 Item 1", "Anti-islanding test: POI recloser opened under DO-2025-0677 exporting 608 kW; output ceased in 0.39-0.46 s (limit 2.0 s); passed", "2.0", "s", "hard")
add_rule(doc_wt, "Sheet 6 Item 2", "Enter service test: POI recloser reclosed; export resumed after 301-304 s (minimum 300 s); passed", "300", "s", "hard")
add_rule(doc_wt, "Disposition", "All test points on INV-C1 to INV-C5 and on Facility passed; witness test complete; disposition pass; signed by M. Halbrook, P.E. on 07/08/2025", "Pass", "disposition", "hard")

# ==========================================
# 5. Certificate of Conformance (VX-CC-25-0522)
# ==========================================
doc_cc = "PXA-2023-0629_Corwyn_Vexlar_Certificate_of_Conformance.pdf"
add_rule(doc_cc, "Header", "Inverters model VX-140C rated 140 kW ac, 480 V, 3-phase, 60 Hz, firmware family 4.2 (build 4.2.7)", "140", "kW ac", "hard")
add_rule(doc_cc, "Certification", "Certified to UL 1741 Supplement SB by Calderon Testing Laboratories (report CTL-24-1187) effective 09/16/2024", "UL 1741-SB", "standard", "hard")
add_rule(doc_cc, "Standard", "Complies with IEEE 1547-2018 abnormal performance Category III and normal performance Category B", "Category III", "category", "hard")
add_rule(doc_cc, "Trip Settings", "Factory default trip settings: OV2 (1.20 pu, 0.16 s), OV1 (1.10 pu, 13.0 s), UV1 (0.88 pu, 21.0 s), UV2 (0.50 pu, 2.0 s)", "Factory defaults", "", "hard")
add_rule(doc_cc, "Trip Settings", "Factory default frequency trip settings: OF2 (62.0 Hz, 0.16 s), OF1 (61.2 Hz, 300 s), UF1 (58.5 Hz, 300 s), UF2 (56.5 Hz, 0.16 s)", "Factory defaults", "", "hard")
add_rule(doc_cc, "Ride-through", "Category III continuous voltage range 0.88 to 1.10 pu; continuous frequency range 58.8 to 61.2 Hz", "Continuous range", "", "hard")
add_rule(doc_cc, "Enter Service", "Enter service voltage window 0.917 to 1.05 pu, frequency window 59.5 to 60.1 Hz, delay 300 s", "300", "s", "hard")

# ==========================================
# 6. Electrical Permit and Approval (WEP-25-0317)
# ==========================================
doc_perm = "2025-05-27_Wrenford_Electrical_Permit_WEP-25-0317.pdf"
add_rule(doc_perm, "Permit", "Electrical Permit WEP-25-0317 issued 05/27/2025 to Brantley Electric Company for 700 kW ac PV system under NEC 2023 / City Ordinance 24-118", "700", "kW ac", "hard")
add_rule(doc_perm, "Condition", "No permitted work shall be energized or operated in parallel with utility before final approval", "Final approval required", "", "hard")

doc_appr = "2025-07-02_Wrenford_Final_Approval_WEP-25-0317.pdf"
add_rule(doc_appr, "Certificate", "Certificate of Final Approval issued 07/02/2025 by Chief Electrical Inspector Dolores Achebe; approved with no corrections", "Approved", "status", "hard")
add_rule(doc_appr, "Disposition", "Permitted work may be energized and operated in parallel with utility on utility's permission", "Utility permission", "", "hard")

# ==========================================
# 7. PTO Request Letter
# ==========================================
doc_req = "2025-07-10_Corwyn_PTO_Request.pdf"
add_rule(doc_req, "Request", "Corwyn Realty Partners requests written PTO in parallel with Feeder ALN-072 from 08/04/2025", "08/04/2025", "date", "hard")
add_rule(doc_req, "Basis", "States construction complete 06/27/2025, witness test held 07/08/2025, City of Wrenford final approval on 07/02/2025 under permit WEP-25-0317", "08/04/2025", "date", "hard")

# ==========================================
# 8. Tariff Excerpt S12 (Alleniom Utilities APUC Electric Tariff Vol. III §12)
# ==========================================
doc_tar = "Tariff_Excerpt_S12_Interconnection.pdf"
add_rule(doc_tar, "§12.1", "Governs interconnection of DER within Alleron service territory; technical requirements incorporated from DIS-01 and companion standards", "DIS-01", "standard", "hard")
add_rule(doc_tar, "§12.2", "DER Program applies to applications at or above 500 kW; commercial small-scale is 500 kW to 1 MW; medium-scale is 1 MW to 5 MW", "500", "kW", "hard")
add_rule(doc_tar, "§12.2", "Sub-500 kW DER processed under Simplified Small-Systems Process outside DER Program", "500", "kW", "hard")
add_rule(doc_tar, "§12.3", "Complete application establishes queue position as of complete determination date; queue position not transferable", "Queue date", "", "hard")
add_rule(doc_tar, "§12.4", "Applicant has 30 business days from Notice of Impending Withdrawal/Cancellation to submit substantive cure before deemed withdrawal", "30", "business days", "hard")
add_rule(doc_tar, "§12.4", "Business days exclude Saturdays, Sundays, and federal holidays (Memorial Day 05/26/2025, Juneteenth 06/19/2025, Independence Day 07/04/2025)", "Exclusions", "", "hard")
add_rule(doc_tar, "§12.5", "Customer has 30 business days from written notice of outstanding construction invoice to remit payment", "30", "business days", "hard")
add_rule(doc_tar, "§12.5", "Project remains on hold in queue and NOT deemed withdrawn while 30 business day payment deadline runs", "Queue hold", "", "hard")
add_rule(doc_tar, "§12.6", "Interconnection service commences only upon execution of ISA and Company's written Permission to Operate", "Written PTO", "", "hard")
add_rule(doc_tar, "§12.6", "Material terms of executed ISA (nameplate capacity, POI) may not be modified by amendment; post-execution changes require withdrawal and re-application", "Withdrawal & re-application", "", "hard")
add_rule(doc_tar, "§12.7", "Applications processed in queue order on nondiscriminatory basis; no applicant advanced or disadvantaged", "Nondiscriminatory", "", "hard")
add_rule(doc_tar, "§12.7 Scope note", "Queue-order processing applies to application processing only, not utility construction sequencing or constrained equipment allocation (governed by OG-17)", "OG-17", "guideline", "hard")

# ==========================================
# 9. DIS-01 Rev 4 (DER Interconnection Standard)
# ==========================================
doc_dis = "DIS-01_Rev4_DER_Interconnection_Standard.pdf"
add_rule(doc_dis, "§1", "Establishes technical and procedural requirements for interconnection based on IEEE 1547-2018 and APUC rules", "DIS-01 Rev 4", "standard", "hard")
add_rule(doc_dis, "§2", "Read together with Tariff §12 (tariff controls), DPS-07 Rev 2, TCS-02, CEL-2025-Q2, ERP-9", "Order of standards", "", "hard")
add_rule(doc_dis, "§3 / Table 3-1", "Commercial small-scale DER (500 kW to 1 MW) undergoes formal study / engineering review; requires Category 2 protective equipment", "500-1000", "kW", "hard")
add_rule(doc_dis, "§3.4", "Aggregation: multiple generators at single facility/campus aggregating >=500 kW governed as single facility under Program", "500", "kW", "hard")
add_rule(doc_dis, "§3.5", "Shared-POI eligibility requirements where legacy equipment exists", "Eligibility criteria", "", "hard")
add_rule(doc_dis, "§3.6", "Controlled-capacity recognition requires valid UL 1741 / UL 3141 PCS certification plus approved Control Narrative", "UL 1741 / UL 3141", "listing", "hard")
add_rule(doc_dis, "Table 5-1 Category 2", "Inverters must be UL 1741-SB certified smart inverters with IEEE 1547-2018 Category III ride-through", "UL 1741-SB", "certification", "hard")
add_rule(doc_dis, "Table 5-1 Category 2", "AC isolating device required: visible-break, lockable, accessible to utility personnel at all times", "Visible break", "", "hard")
add_rule(doc_dis, "Table 5-1 Category 2", "Utility POI recloser required at export-capable POI per DPS-07 §4.2", "POI recloser", "", "hard")
add_rule(doc_dis, "Table 5-1 Category 2", "Bidirectional revenue meter required at POI", "Bidirectional meter", "", "hard")
add_rule(doc_dis, "Table 5-1 Category 2", "Utility RTU and SCADA telemetry required per TCS-02 (>=500 kW)", "RTU required", "", "hard")
add_rule(doc_dis, "§6", "Live telemetry to Company System Operations Center is a mandatory condition of permission to operate per TCS-02 §5", "Live telemetry", "condition", "hard")
add_rule(doc_dis, "§7", "Post-execution changes to executed ISA capacity or POI require withdrawal and re-application; edits not permitted", "Withdrawal & reapplication", "", "hard")
add_rule(doc_dis, "§7", "Modifications to protective schemes, telemetry endpoints, equipment models within same nameplate rating handled under change-order provisions", "Change order", "", "hard")

# ==========================================
# 10. DPS-07 Rev 2 (Distribution Protection Standard)
# ==========================================
doc_dps = "DPS-07_Rev2_Distribution_Protection_Standard.pdf"
add_rule(doc_dps, "§1", "Establishes minimum protection requirements to preserve system fault clearing, prevent unintentional islanding, and ensure visible interruption point", "DPS-07 Rev 2", "standard", "hard")
add_rule(doc_dps, "§2", "Applies to all distribution-connected export-capable DER sites (>=500 kW nameplate)", "500", "kW", "hard")
add_rule(doc_dps, "§4.1", "DER protective equipment must isolate upon loss of utility source before utility reclosing sequence, and isolate on abnormal voltage/frequency", "Isolation", "", "hard")
add_rule(doc_dps, "§4.1", "Present utility system operator with visible, remotely operable, lockable point of interruption between DER and distribution circuit at all times", "Remotely operable", "", "hard")
add_rule(doc_dps, "§4.2", "Every export-capable in-scope DER site shall be equipped with a utility-owned POI recloser; no exceptions specified", "POI recloser mandatory", "", "hard")
add_rule(doc_dps, "§4.2.1", "POI recloser owned, installed, maintained, and operated by Alleniom Utilities at DER owner's cost", "Utility ownership", "", "hard")
add_rule(doc_dps, "§4.2.2", "Recloser rated for distribution system nominal voltage, continuous load current, and available symmetrical fault current with required BIL", "Recloser rating", "", "hard")
add_rule(doc_dps, "§4.2.3", "Recloser controller provides overcurrent (50/51), ground overcurrent (50N/51N), over/undervoltage (27/59), over/underfrequency (81O/81U), sync-check (25), directional power (32)", "Relay elements", "", "hard")
add_rule(doc_dps, "§4.2.4", "Local control panel and remote trip/close via SCADA, with local/remote selector switch", "SCADA trip/close", "", "hard")
add_rule(doc_dps, "§4.3", "DER-side protective equipment reviewed and approved by Distribution Protection Engineering before energization", "Protection approval", "", "hard")
add_rule(doc_dps, "§5.1", "Distribution Protection Engineering issues site-specific protection coordination study and POI recloser settings sheet before commissioning", "Settings sheet", "", "hard")
add_rule(doc_dps, "§6.2", "POI recloser site acceptance requires items 1 to 7 complete and accepted in writing by Distribution Protection Engineering", "Site acceptance items 1-7", "", "hard")
add_rule(doc_dps, "§6.3", "First parallel operation after PTO observed by SOC with POI recloser under SCADA supervision", "SCADA supervision", "", "hard")
add_rule(doc_dps, "§6.4", "Periodic testing of protective devices required on schedule not exceeding utility testing intervals", "Periodic testing", "", "hard")

# ==========================================
# 11. TCS-02 Rev 1 (Telemetry & Communications Standard)
# ==========================================
doc_tcs = "TCS-02_Telemetry_Comms_Standard.pdf"
add_rule(doc_tcs, "§1", "Establishes minimum technical and operational requirements for real-time telemetry and communications between in-scope DER (>=500 kW) and SOC", "500", "kW", "hard")
add_rule(doc_tcs, "§2", "Applies to commercial small-scale (500 kW - 1 MW), medium-scale (1 MW - 5 MW), and aggregated sites >=500 kW", "500", "kW", "hard")
add_rule(doc_tcs, "§3.1", "Utility-owned RTU installed at or immediately adjacent to POI; customer provides mounting, enclosure, station service, and conduit", "Utility RTU", "", "hard")
add_rule(doc_tcs, "§3.2", "Approved RTU models: Kelvraith YOT-8963, Norstead RTU-4200, or Cooper SMP 16/CP", "Approved models", "", "hard")
add_rule(doc_tcs, "§3.3", "RTU functional requirements: poll generation metering/gateway, encode and forward DNP3 points to SCADA, local buffer >= 72 hours", "72", "hours", "hard")
add_rule(doc_tcs, "§3.4", "Station AC service provided through dedicated branch circuit backed by UPS sized for minimum 4-hour outage ride-through", "4", "hours", "hard")
add_rule(doc_tcs, "§3.5", "Timestamp accuracy to within +/- 1 second of UTC disciplined to GNSS or SCADA network time", "1", "second", "hard")
add_rule(doc_tcs, "§3.6", "Commissioning and end-to-end verification: point-to-point check of every mapped point, trip/close test, written sign-off by SCADA/EMS Engineering", "Point-to-point check", "", "hard")
add_rule(doc_tcs, "§4", "Approved communications paths: cellular VPN, private radio, or utility fiber", "Comms path", "", "hard")
add_rule(doc_tcs, "§5", "Condition of permission to operate: Live telemetry to Company SOC via utility-owned RTU is an absolute condition of Permission to Operate", "Live telemetry", "condition", "hard")
add_rule(doc_tcs, "§5", "No facility in scope shall receive PTO or be placed in parallel without confirmed, functioning telemetry at SCADA", "No PTO without telemetry", "", "hard")
add_rule(doc_tcs, "§5", "Absence of telemetry after PTO requires facility disconnection within 24 hours if uncorrected", "24", "hours", "hard")
add_rule(doc_tcs, "§6.1", "Required analog points: real power P at POI, reactive power Q at POI, 3-phase V, 3-phase I, frequency, gross generation kW, cumulative kWh delivered/received, ambient/cabinet temp", "Required analogs", "", "hard")
add_rule(doc_tcs, "§6.1", "Required status points: site online/offline, inverter/PCS run/standby/fault, comms heartbeat, time-sync quality, config version, alarm summary", "Required statuses", "", "hard")
add_rule(doc_tcs, "§6.2", "Analog refresh rate <= 4 s via DNP3 event reporting; Class 0 integrity poll <= 60 s; status on change of state; energy registers <= 5 min", "4", "seconds", "hard")

# ==========================================
# 12. Witness Test Waiver Procedure (ENG-PRC-014 Rev 3)
# ==========================================
doc_wtp = "Witness_Test_Waiver_Procedure.pdf"
add_rule(doc_wtp, "§1", "Governs review of commissioning checklists submitted by commercial DER applicants (>=500 kW) seeking waiver of on-site witness test", "ENG-PRC-014 Rev 3", "procedure", "hard")
add_rule(doc_wtp, "§2", "On-site witness test required by default unless expressly waived in writing by Standards Engineering under §4", "Default witness test", "", "hard")
add_rule(doc_wtp, "§3.1", "Eligibility requires installed inverters and protective devices to appear in body of Certified Equipment List edition currently in force", "Current CEL listing", "", "hard")
add_rule(doc_wtp, "§3.2", "Presence on superseded CEL edition does not confer eligibility; superseded editions are archived", "Superseded invalid", "", "hard")
add_rule(doc_wtp, "§3.4", "Cross-references in current CEL to prior editions are informational only and do not extend eligibility", "No extension", "", "hard")
add_rule(doc_wtp, "§3.5", "CEL edition in force on waiver date is sole reference; delisted models require on-site witness test", "Waiver date CEL", "", "hard")
add_rule(doc_wtp, "§4.1", "Coordinator verifies make, model, firmware family on current CEL; if not present, marks checklist witness test required", "Checklist marking", "", "hard")
add_rule(doc_wtp, "§4.2", "Where witness test required, coordinator schedules test with customer per IEEE 1547.1; customer supplies test plan, calibrated instruments, operators; utility observes and signs", "IEEE 1547.1", "standard", "hard")
add_rule(doc_wtp, "§4.2", "Where witness test cannot be scheduled prior to target date, facility remains without PTO; witness test cannot be deferred post-PTO and PTO cannot be conditional", "No conditional PTO", "", "hard")
add_rule(doc_wtp, "§4.3", "Commissioning record must include completed checklist, CEL row reference, witness test record or signed waiver disposition, certificate of conformance", "Prerequisite to PTO", "", "hard")
add_rule(doc_wtp, "§4.3", "PTO shall not be issued in absence of either (a) signed witness-test disposition or (b) signed waiver disposition", "Signed disposition", "condition", "hard")

# ==========================================
# 13. Certified Equipment List (CEL-2025-Q2)
# ==========================================
doc_cel = "CEL-2025-Q2_Certified_Equipment_List.xlsx"
add_rule(doc_cel, "Front Matter", "Edition CEL-2025-Q2 published 04/30/2025, supersedes CEL-2024-Q4 (10/31/2024)", "CEL-2025-Q2", "edition", "hard")
add_rule(doc_cel, "Inverters Tab Row 18", "Vexlar Energy VX-140C rated 140 kW, UL 1741-SB certified, effective date 09/16/2024, carried from prior edition", "140", "kW", "hard")
add_rule(doc_cel, "Notes", "Witness test & waiver eligibility requires installed inverter to appear on CURRENT CEL edition", "Current edition", "", "hard")
add_rule(doc_cel, "Notes", "CEL-2024-Q4 is superseded by CEL-2025-Q2 and is not to be used for new commissioning determinations", "CEL-2024-Q4", "superseded", "hard")

# ==========================================
# 14. Superseded CEL (CEL-2024-Q4)
# ==========================================
doc_cels = "CEL-2024-Q4_Certified_Equipment_List.xlsx"
add_rule(doc_cels, "Front Matter", "CEL-2024-Q4 published 10/31/2024 superseded on 04/30/2025 by CEL-2025-Q2; invalid for new determinations", "CEL-2025-Q2", "governing document", "hard", "All DER Projects", "rejected")

# ==========================================
# 15. Operational Guidelines / Prioritization / Referrals / Withdrawals
# ==========================================
doc_og = "OG-17_Equipment_Deployment_Prioritization.pdf"
add_rule(doc_og, "§1", "Governs deployment sequencing of constrained utility equipment (RTUs, reclosers) across completed sites awaiting energization", "OG-17", "guideline", "hard", "Constrained Equipment Sites")
add_rule(doc_og, "§1", "Does NOT apply to sites where equipment is already installed, commissioned and operational", "Exclusion", "", "hard", "Corwyn Office Complex PV (PXA-2023-0629)")

doc_erp = "ERP-9_Engineering_Referral_Procedure.pdf"
add_rule(doc_erp, "§1", "Governs referral of standards conflicts, silences, or special conditions to per-site engineering determination", "ERP-9 Rev 2", "procedure", "hard", "Screening Hold Projects")

doc_qm = "Queue_Management_Withdrawal_Policy.docx"
add_rule(doc_qm, "§1", "Sets internal procedures for administering queue integrity and orderly withdrawal under Tariff §12.3, §12.4, §12.6", "POL-QM-05 Rev 3", "policy", "hard", "Active Queue")

# ==========================================
# 16. Internal Directives & Logs
# ==========================================
doc_dir = "2025-06-27_Backlog_Review_Directive.docx"
add_rule(doc_dir, "Section 1", "VP directive ordering backlog review of commercial DER interconnection program", "DIR-2025-0627", "directive", "hard", "DER Program Office")
add_rule(doc_dir, "Section 1", "Every disposition must be tariff-defensible citing specific tariff section, standard, or operating guideline", "Tariff-defensible", "", "hard", "DER Program Office")
add_rule(doc_dir, "Section 1", "No interim energization, no political prioritization, and no queue-date inheritance outside tariff", "Strict compliance", "", "hard", "DER Program Office")

doc_soc = "SOC_PTO_Hold_Log.xlsx"
add_rule(doc_soc, "Standing note", "No PTO without live telemetry per TCS-02 §5 (no interim provision); lists 7 construction-complete sites awaiting utility RTU/telemetry", "7", "sites", "hard", "Awaiting Telemetry Sites")
add_rule(doc_soc, "Entries", "Corwyn Office Complex PV (PXA-2023-0629) is NOT listed on SOC PTO-Hold Log; telemetry was confirmed live on 07/08/2025", "Not on hold", "status", "hard")

doc_comp = "Completed_Sites_Awaiting_Equipment.xlsx"
add_rule(doc_comp, "Scope", "Roster of 7 sites awaiting utility equipment delivery; Corwyn Office Complex PV is NOT listed because its utility equipment is fully installed and commissioned", "Not on awaiting list", "status", "hard")

# ==========================================
# 17. Equipment Schedules (Corwyn)
# ==========================================
doc_eq = "PXA-2023-0629_Corwyn_Equipment_Schedule.xlsx"
add_rule(doc_eq, "Roster", "Inverters INV-C1 to INV-C5: five Vexlar VX-140C, 140 kW ac, 480 V, 3-phase, UL 1741-SB, Category III default settings", "700", "kW ac total", "hard")
add_rule(doc_eq, "Roster", "Inverter ac disconnects AD-C1 to AD-C5: 480 V, 3-pole, 400 A frame fused switch with 225 A fuses, NEMA 3R, lockable visible-break", "225", "A", "hard")
add_rule(doc_eq, "Roster", "PV Switchboard SWBD-PV: 480Y/277 V, 3-phase 4-wire, 1,200 A bus, 1,200 A main breaker, five 225 A inverter breakers", "1200", "A", "hard")
add_rule(doc_eq, "Roster", "Step-up Transformer T-1: 750 kVA, padmount, 13.2 kV grounded wye to 480Y/277 V, copper windings, 5.75% Z", "750", "kVA", "hard")
add_rule(doc_eq, "Roster", "Primary Switch PSW-1: 15 kV, 600 A load-break switch with 40E current-limiting fuses", "15", "kV", "hard")
add_rule(doc_eq, "Roster", "Utility POI recloser, RTU, and revenue meter RM-0629 on utility pole at POI", "Utility owned", "", "hard")

doc_cab = "PXA-2023-0629_Corwyn_Canopy_Cable_Schedule.xlsx"
add_rule(doc_cab, "Inverter Output", "Inverter output circuits AC-C1 to AC-C5: 168 A output, 225 A breaker at SWBD-PV, 3 x 1/C 4/0 AWG Cu THHN/THWN-2 + 4 AWG Cu ground", "168", "A", "hard")

doc_str = "PXA-2023-0629_Corwyn_Canopy_String_and_Combiner_Schedule.xlsx"
add_rule(doc_str, "Strings", "18 strings of 17 Ardenne AM-550 modules per canopy; max string Voc at design low (-24 °C) is 958.6 V (inverter max 1,000 V)", "958.6", "V", "hard")
add_rule(doc_str, "Combiners", "Combiner boxes CB-C1-1 through CB-C5-2: Ravenell RCB-12-1000, 1,000 V dc, NEMA 4X, 25 A fuses", "1000", "V dc", "hard")

doc_mon = "PXA-2023-0629_Corwyn_Monitoring_and_Communications_Schedule.xlsx"
add_rule(doc_mon, "Cabinet DAS-1", "Customer DAS cabinet DAS-1 powered from office building panel LP-2 circuit 14 (120 V, 20 A)", "120", "V", "hard")
add_rule(doc_mon, "Link COM-RTU", "RS-485 multi-drop serial bus from INV-C1 to INV-C5 port 2 to utility RTU serial port on POI pole for SCADA telemetry", "RS-485", "protocol", "hard")

# Write out to /tmp/rules.csv
out_path = "/tmp/rules.csv"
fieldnames = ["id", "document", "clause", "requirement", "value", "unit", "hard_or_soft", "applies_to", "status"]

with open(out_path, "w", newline="", encoding="utf-8") as f:
    writer = csv.DictWriter(f, fieldnames=fieldnames)
    writer.writeheader()
    for r in rules:
        writer.writerow(r)

print(f"Successfully wrote {len(rules)} rules to {out_path}")

# Print summary count by document
from collections import Counter
counts = Counter([r["document"] for r in rules])
print("\nNumber of rows per document:")
for doc, count in counts.items():
    print(f"- {doc}: {count}")
