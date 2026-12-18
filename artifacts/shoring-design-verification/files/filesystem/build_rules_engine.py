import os, sys, csv, re

# Let's inspect each document and build the complete list of rules.
# Each entry will be a dict:
# id, document, clause, requirement, value, unit, hard_or_soft, applies_to, status

rules = []
counter = 1

def r(doc, clause, req, val="", unit="", h_or_s="hard", applies="Block B Shoring / Plant-Room Excavation", status="active"):
    global counter
    rules.append({
        "id": f"REQ-{counter:04d}",
        "document": doc,
        "clause": clause,
        "requirement": req,
        "value": str(val) if val is not None else "",
        "unit": unit if unit is not None else "",
        "hard_or_soft": h_or_s,
        "applies_to": applies,
        "status": status
    })
    counter += 1

print("Rules engine helper ready")
