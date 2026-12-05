# Verification record

Environment: Windows; Python 3.13.14; openpyxl 3.1.5 (isolated virtual environment, dependency pinned in `requirements.txt`). Commands below were run from this directory. Output is copied verbatim from the terminal; no expected-output placeholders are used.

## Dependency install

```
$ python -m venv .venv
$ .venv/Scripts/python.exe -m pip install -r requirements.txt
Successfully installed et-xmlfile-2.0.0 openpyxl-3.1.5
```

## Generate workbook

```
$ .venv/Scripts/python.exe generate_inventory.py
wrote: mini_program_inventory.xlsx
sheets: ['Pages', 'Features', 'Accounts & Entities', 'Data', 'UX Issues', 'Compliance']
```

## Acceptance checks

```
$ .venv/Scripts/python.exe verify.py
[PASS] AC1 worksheet count: count=6 -> ['Pages', 'Features', 'Accounts & Entities', 'Data', 'UX Issues', 'Compliance']
[PASS] AC1 worksheet name set: set_equal=True
[PASS] AC1 Chinese sheet names in A1: A1=['页面清单', '功能清单', '账号与主体', '数据', '体验问题', '合规']
[PASS] AC1 proposal aliases in B1: B1=['Pages', 'Features', 'Accounts_Entities', 'Data', 'UX_Issues', 'Compliance']
[PASS] AC1+ all headers verbatim and ordered: mismatches=[]
[PASS] AC2 pre-populated feature count: count=10
[PASS] AC2 ten required feature names: missing=[]
[PASS] AC2 present/usability/known_issue filled: rows_with_empty_cell=[]
[PASS] AC2 recommendation enum: invalid=[]
[PASS] AC2+ account values restricted: offending_cells=[]
[PASS] AC3 severity table located: row=8
[PASS] AC3 all four tiers present: tiers=['P0', 'P1', 'P2', 'P3']
[PASS] AC3 criteria and example non-empty: incomplete=[]
[PASS] AC3 examples fictional only: non_fictional=[]
[PASS] AC4 six steps verbatim: missing=[]
[PASS] AC4 record-only on every step: steps_missing_mode=[]
[PASS] AC4 redact on screenshot step: redact_in_step_3=True
[PASS] AC4 redaction fields: fields_present=True
[PASS] AC4 no config-changing verbs: matches=[]
[PASS] AC4 production-config constraint verbatim: found=True
[PASS] AC4 test-account stop rule: stop-and-request rule present
[PASS] SCOPE one-revision boundary declared: found=True
[PASS] SCOPE proposal sheet aliases documented: missing=[]
[PASS] SCOPE English field aliases documented: missing=[]
[PASS] SEC no sensitive literal in any deliverable: hits=[]

RESULT: 25/25 checks passed
```

Exit code: 0.

## Acceptance criterion to evidence

| # | Criterion (verbatim) | Evidence |
|---|---|---|
| 1 | The template contains 6 worksheets: Pages, Features, Accounts & Entities, Data, UX Issues, and Compliance | AC1 lines above; workbook sheet list |
| 2 | The feature checklist is pre-populated with no fewer than 10 common feature items | AC2 lines above; `Features` rows 3–12 |
| 3 | Each level from P0 to P3 has defined criteria and one fictional example | AC3 lines above; `UX Issues` row 8 onward and `WALKTHROUGH.md` section 2 |
| 4 | The walkthrough steps specify screenshot redaction requirements and the constraint of "record only, do not modify production configurations" | AC4 lines above; `WALKTHROUGH.md` sections 1 and 3 |
