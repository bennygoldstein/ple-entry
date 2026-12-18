import os, sys, csv, re

# Let's write the complete, thorough rules generator
rules = []
rule_id = 1

def add(doc, clause, req, val="", unit="", h_or_s="hard", applies="Block B Shoring / Plant-Room Excavation", status="active"):
    global rule_id
    # Clean fields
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

print("Ready to populate rules")
