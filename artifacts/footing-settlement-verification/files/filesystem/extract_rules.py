import os, sys, re, csv, openpyxl, fitz, docx
from email import policy
from email.parser import BytesParser

rules = []
rule_id = 1

def add_rule(document, clause, requirement, value="", unit="", hard_or_soft="hard", applies_to="", status="active"):
    global rule_id
    rules.append({
        "id": f"R-{rule_id:04d}",
        "document": str(document).strip(),
        "clause": str(clause).strip(),
        "requirement": str(requirement).strip(),
        "value": str(value).strip(),
        "unit": str(unit).strip(),
        "hard_or_soft": str(hard_or_soft).strip().lower(),
        "applies_to": str(applies_to).strip(),
        "status": str(status).strip().lower()
    })
    rule_id += 1

print("Ready to define rules extraction")
