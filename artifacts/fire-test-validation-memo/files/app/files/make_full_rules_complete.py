import os, sys, csv, re
from collections import defaultdict

# Clean complete parser
rules = []
rule_id = 1

def add(doc, clause, req, val="", unit="", hard_soft="hard", applies_to="CFDME-2025-041", status="active"):
    global rule_id
    v_str = str(val).strip() if val is not None else ""
    u_str = str(unit).strip() if unit is not None else ""
    rules.append({
        'id': rule_id,
        'document': str(doc).strip(),
        'clause': str(clause).strip(),
        'requirement': str(req).strip(),
        'value': v_str,
        'unit': u_str,
        'hard_or_soft': str(hard_soft).strip(),
        'applies_to': str(applies_to).strip(),
        'status': str(status).strip()
    })
    rule_id += 1

print("add defined successfully.")
