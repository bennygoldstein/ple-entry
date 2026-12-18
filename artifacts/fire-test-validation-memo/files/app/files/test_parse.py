import re

# Let's inspect all documents in dumped_texts to see their headers and exact document identifiers
import os

for f in sorted(os.listdir('dumped_texts')):
    if f.endswith('.txt'):
        path = os.path.join('dumped_texts', f)
        first_lines = [l.strip() for l in open(path, errors='ignore').readlines()[:10] if l.strip()]
        header = " | ".join(first_lines[:3])
        print(f"{f[:45]:<45} : {header[:80]}")
