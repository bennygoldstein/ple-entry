import os, sys, csv, re
from collections import defaultdict

# Script that reads each file from dumped_texts, extracts all clauses and requirements,
# and outputs /tmp/rules.csv and output/rules.csv

print("Initializing full rules generator...")
