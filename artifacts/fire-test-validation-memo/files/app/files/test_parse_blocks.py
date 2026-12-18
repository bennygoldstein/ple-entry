import re

# Let's test a block parser for standard documents
def parse_sections(text, doc_name):
    lines = text.split('\n')
    current_clause = "General"
    blocks = defaultdict(list)
    for line in lines:
        m = re.match(r'^([0-9]+(\.[0-9]+)*)\s+(.*)', line.strip())
        if m:
            current_clause = m.group(1)
        blocks[current_clause].append(line)
    return blocks

print("Block parser test ready.")
