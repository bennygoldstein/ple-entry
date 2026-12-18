import os, sys, csv, re
from collections import defaultdict

rules = []
rule_id = 1

def add(doc, clause, req, val="", unit="", hard_soft="hard", applies_to="CFDME-2025-041", status="active"):
    global rule_id
    rules.append({
        'id': rule_id,
        'document': str(doc).strip(),
        'clause': str(clause).strip(),
        'requirement': str(req).strip(),
        'value': str(val).strip() if val is not None else "",
        'unit': str(unit).strip() if unit is not None else "",
        'hard_or_soft': str(hard_soft).strip(),
        'applies_to': str(applies_to).strip(),
        'status': str(status).strip()
    })
    rule_id += 1

print("Building complete rules script...")
