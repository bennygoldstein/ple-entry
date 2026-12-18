import sys, os, csv, re, openpyxl, fitz, docx
from email import policy
from email.parser import BytesParser

rules = []
rule_counter = 1

def add(doc, clause, req, val="", unit="", hard="hard", applies="", status="active"):
    global rule_counter
    # Format clause, doc, etc.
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

print("Ready to populate rules database.")
