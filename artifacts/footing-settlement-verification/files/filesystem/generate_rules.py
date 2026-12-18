import sys, os, csv, re, openpyxl, fitz, docx
from email import policy
from email.parser import BytesParser

rules = []
rule_counter = 1

def add_rule(document, clause, requirement, value, unit, hard_or_soft, applies_to, status="active"):
    global rule_counter
    # Ensure exact string formatting and no None
    r_id = f"R-{rule_counter:04d}"
    rules.append({
        "id": r_id,
        "document": str(document).strip() if document is not None else "",
        "clause": str(clause).strip() if clause is not None else "",
        "requirement": str(requirement).strip() if requirement is not None else "",
        "value": str(value).strip() if value is not None else "",
        "unit": str(unit).strip() if unit is not None else "",
        "hard_or_soft": str(hard_or_soft).strip().lower() if hard_or_soft is not None else "hard",
        "applies_to": str(applies_to).strip() if applies_to is not None else "",
        "status": str(status).strip().lower() if status is not None else "active"
    })
    rule_counter += 1

print("Helper initialized.")
