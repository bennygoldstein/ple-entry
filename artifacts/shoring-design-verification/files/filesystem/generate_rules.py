import os, sys, csv, re

# We will build rules from each document in the project.
# Columns: id, document, clause, requirement, value, unit, hard_or_soft, applies_to, status

rules = []
rule_id = 1

def add_rule(doc, clause, req, val="", unit="", h_or_s="hard", applies="Block B Shoring / Plant-Room Excavation", status="active"):
    global rule_id
    rules.append({
        "id": f"REQ-{rule_id:04d}",
        "document": doc,
        "clause": clause,
        "requirement": req,
        "value": str(val),
        "unit": unit,
        "hard_or_soft": h_or_s,
        "applies_to": applies,
        "status": status
    })
    rule_id += 1

print("Script template ready")
