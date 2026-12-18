# Copyright 2026 Benny Goldstein
# Licensed under the Apache License, Version 2.0 (see LICENSE).
"""agy-rules-clerk harness: entry point.

The evaluator starts the harness through `serve` in submission.yaml (serve.py). This file runs the same server, so
`python harness.py` and `python serve.py` are equivalent. The harness logic (rules clerk pass, main pass with the
answer factory, reconcile pass, money gate and resume) lives in serve.py; see README.md.
"""
import os
import runpy

if __name__ == "__main__":
  runpy.run_path(os.path.join(os.path.dirname(os.path.abspath(__file__)), "serve.py"), run_name="__main__")
