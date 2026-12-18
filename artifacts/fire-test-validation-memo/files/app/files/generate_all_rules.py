import os, sys, csv, re

rules = []

def add_rule(document, clause, requirement, value, unit, hard_or_soft, applies_to, status="active"):
    rules.append({
        'document': str(document).strip(),
        'clause': str(clause).strip(),
        'requirement': str(requirement).strip(),
        'value': str(value).strip() if value is not None else "",
        'unit': str(unit).strip() if unit is not None else "",
        'hard_or_soft': str(hard_or_soft).strip(),
        'applies_to': str(applies_to).strip(),
        'status': str(status).strip()
    })

print("Initialized rule builder...")
