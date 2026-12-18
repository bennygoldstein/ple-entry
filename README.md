# agy-rules-clerk: a rules clerk and an answer factory around Antigravity on Gemini 3.8 Flash

Entry for *Google - Agent Harness on Physical-Engineering's Last Exam* (Kaggle). Model: `google-cloud/gemini-3.8-flash`.
Built on Google's `agy-gemini` sample (Antigravity CLI `agy`, task container exposed through MCP); our changes are in
`serve.py`.

## How it works

Each task runs as up to three passes of `agy`, all in the same task container:

1. **Rules clerk** (fresh conversation). Reads every project document page by page (notes, appendices, title blocks,
   RFIs, addenda, the brief) and writes `/tmp/rules.csv`: one row per clause that limits, requires, forbids or defines an
   input, with document id, clause, value, unit, and whether it is superseded. It designs nothing.
2. **Main pass** (fresh conversation). The brief plus a note pointing at `/tmp/rules.csv`. The prompt asks for an
   *answer factory*: one script, `build_deliverables.py`, holds every input and calculation and writes every
   deliverable; a first version (v0) is handed in early at the exact absolute path the brief names and then improved;
   an output budget keeps tool output short (no whole-file dumps); a close-out step opens each deliverable and checks
   every hard limit.
3. **Reconcile** (same conversation as the main pass, only while the task has cost less than `AGY_PASS_DOLLARS`).
   Compares any requirements register the task asks for, row by row, with `/tmp/rules.csv`, adds missing governing
   rows, removes rows not found in the source, re-checks the design against each added rule and rebuilds the
   deliverables.

`serve.py` keeps Google's resume logic (stalls, dropped connections, rate limits; up to 8 runs) and counts the
token cost of every run for the money gate.

| File | Purpose |
|---|---|
| `submission.yaml` | Model, build script, server command, pass settings (`AGY_EFFORT=low`, `AGY_PASSES=clerk`, `AGY_PASS_DOLLARS=4.8`) |
| `install.sh` | Downloads the pinned `agy` binary (SHA-512 checked) and creates the Python venv |
| `serve.py` | Per-task `agy` home and MCP config, the three passes, money gate, resume |
| `harness.py` | Same entry point as `serve.py` |
| `task_mcp.py` | Stdio MCP server: `shell`, `read_file`, `write_file`, `edit_file` in the task container |
| `taskbridge.py` | Serve protocol and relay (Google's shared sample code) |
| `artifacts/` | Dev-set artifacts exported by `eval/run.py` |

## Dev-set run

All 29 dev tasks were run with `eval/run.py` on rented CPU machines, model calls through Vertex AI on the
author's own Google Cloud project. **Judge:** rubric tasks were graded with **Gemini 3.8 Flash** as the judge
(`JUDGE_MODEL` routed to Flash), not Claude Opus 5.5, because the project had no access to the official judge;
organizers re-score `artifacts/` with the official judge. Tasks hit by infrastructure faults (an expired access
token, a per-machine spending cap) were re-run as single tasks with the same harness and `kit artifacts --from`.

Local dev score: about 0.17 mean over the 29 tasks (28 with usable artifacts).

## License

Apache-2.0 (see `LICENSE`). `taskbridge.py`, `task_mcp.py` and most of `serve.py` come from Google's PLE samples
(Apache-2.0).
