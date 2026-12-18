import os, sys, csv, re
from collections import defaultdict

# Let's write a function to extract all rules from text files
def extract_from_file(filename):
    path = os.path.join('dumped_texts', filename)
    if not os.path.exists(path):
        return []
    text = open(path, errors='ignore').read()
    return text

print("File extractor ready.")
