import csv
import openpyxl
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
import os
import math
from datetime import date

# 1. Read rules.csv
with open('/tmp/rules.csv', mode='r', encoding='utf-8') as f:
    all_rules = list(csv.DictReader(f))

# Exclude rejected rules
valid_rules = [r for r in all_rules if r['status'] != 'rejected']

# Filter governing rules for Item 051
gov_rules = []
for r in valid_rules:
    text = (r['document'] + ' ' + r['clause'] + ' ' + r['requirement'] + ' ' + r['applies_to']).lower()
    # Key criteria: Block C, Item 051, Item 041, Stratum 2 clay, CB-GEO-007, settlement tolerances, monitoring
    if any(k in text for k in [
        '051', '041', 'block c', 'stratum 2', 'cb-geo-007', 'vmt-2025-0109',
        'settlement tolerance', 'consolidation settlement', 'boring b-06', 'boring b-08'
    ]):
        # Keep if relevant to Block C geotechnical / structural foundation settlement
        if 'block b' in text and not ('block c' in text or 'stratum 2' in text):
            continue
        gov_rules.append(r)

print(f"Total governing rules identified for Item 051: {len(gov_rules)}")

# 2. Design calculations checking against all governing rules:
# Soil and layer geometry:
H_ft = 18.0
H_in = H_ft * 12.0
Cc = 0.28
Cr = 0.045
e0 = 0.92
sigma_0 = 1850.0 # psf
sigma_p = 1900.0 # psf
delta_sigma = 900.0 # psf
sigma_f = sigma_0 + delta_sigma # 2750.0 psf

# Settlement:
Sc_recomp_in = (Cr * H_in / (1.0 + e0)) * math.log10(sigma_p / sigma_0)
Sc_virgin_in = (Cc * H_in / (1.0 + e0)) * math.log10(sigma_f / sigma_p)
Sc_total_in = Sc_recomp_in + Sc_virgin_in

Si_max = 0.90 # in (F-C6)
Si_min = 0.70 # in (F-C12)
Si_FC7 = 0.82 # in (F-C7)

Stotal_max = Si_max + Sc_total_in # 6.017 in
Stotal_min = Si_min + Sc_total_in # 5.817 in
Stotal_FC7 = Si_FC7 + Sc_total_in # 5.937 in

# Time rate:
cv_cm2_s = 4.5e-4
cv_ft2_day = cv_cm2_s * 0.00107639104 * 86400.0 # 0.04186 ft2/day
H_dr = 9.0 # ft
days_15 = (date(2026, 6, 26) - date(2025, 12, 12)).days # 196 days
Tv = cv_ft2_day * days_15 / (H_dr ** 2) # 0.1013
U_15 = math.sqrt(4.0 * Tv / math.pi) # 0.3591 (35.91%)

print(f"Primary Consolidation Settlement Sc = {Sc_total_in:.4f} in")
print(f"Total Settlement Stotal (max) = {Stotal_max:.4f} in")
print(f"Tv at day 196 = {Tv:.4f}, U = {U_15*100:.2f}%")

# Let's verify our deliverable incorporates these comprehensive governing rules!
