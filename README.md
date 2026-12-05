# Mini-Program Inventory Template

An Excel walkthrough/inventory template for auditing an existing WeChat mini-program, with a written walkthrough procedure, a P0–P3 severity standard, and fictional example rows. All content is fictional; no client name, real member, or real company information appears in any file.

## Files

| File | Purpose |
|---|---|
| `mini_program_inventory.xlsx` | Six-worksheet inventory template (generated artifact) |
| `generate_inventory.py` | Reproducible generator for the workbook |
| `verify.py` | Mechanical checks for the four acceptance criteria |
| `WALKTHROUGH.md` | Six walkthrough steps, redaction rule, record-only rule, P0–P3 standard |
| `VERIFICATION.md` | Real commands and raw output from an actual verification run |
| `requirements.txt` | Generation/verification dependency pin |

## Run and verify

```bash
python -m venv .venv
.venv/Scripts/python.exe -m pip install -r requirements.txt
.venv/Scripts/python.exe generate_inventory.py
.venv/Scripts/python.exe verify.py
```

Verified on: Windows, Python 3.13.14, openpyxl 3.1.5. The workbook itself is a static artifact and can be opened with any Excel-compatible reader without running Python.

## Worksheets and fields

Sheet names use the acceptance-criteria wording; row 1 of each sheet carries the Chinese name from the order verbatim. The proposal shorthand names (`Pages`, `Features`, `Accounts_Entities`, `Data`, `UX_Issues`, `Compliance`) are stored in row 1 column B, so both naming conventions are physically present in the workbook. The acceptance wording is the sheet name; the shorthand is the alias.

| Sheet | Chinese name | Columns (Chinese, verbatim) | English field aliases |
|---|---|---|---|
| Pages | 页面清单 | 页面名称 / 页面路径 / 入口 / 功能描述 / 截图编号 / 是否仍在使用 | page_name / page_path / entry / function_desc / screenshot_id / in_use |
| Features | 功能清单 | 功能名称 / 是否具备 / 可用性 / 已知问题 / 建议 | feature_name / present / usability / known_issue / recommendation |
| Accounts & Entities | 账号与主体 | 小程序主体类型 / 管理员岗位 / 原开发方是否仍在维护 / 源代码是否在客户名下 / 服务器是否在客户名下 | subject_type / admin_role / original_vendor_active / source_under_client / server_under_client |
| Data | 数据 | 用户量区间 / 月活区间 / 后端数据存放位置 / 可否导出 / 导出格式 | user_volume_band / mau_band / backend_storage_location / exportable / export_format |
| UX Issues | 体验问题 | 页面编号 / 问题描述 / 严重程度 / 复现步骤 / 截图编号 / 建议 | page_id / description / severity / repro_steps / screenshot_id / recommendation |
| Compliance | 合规 | 是否有隐私协议 / 收集了哪些用户信息 / 是否接入境外 SDK | privacy_policy_present / collected_user_info / overseas_sdk |

The workbook keeps exactly six worksheets. The P0–P3 standard is embedded inside `UX Issues` below the example rows, and reproduced in full in `WALKTHROUGH.md`.

## Enumeration mapping

| Chinese (stored) | English equivalent |
|---|---|
| 是 | yes |
| 否 | no |
| 未知 | unknown |
| 保留 | keep |
| 重做 | rebuild |
| 下线 | retire |

`Accounts & Entities` stores only 是 / 否 / 未知 — no free-text identity fields. Unknown values are recorded as 未知, never guessed.

## Acceptance mapping

| Acceptance criterion | Implementation | Check |
|---|---|---|
| 1. Six worksheets: Pages, Features, Accounts & Entities, Data, UX Issues, Compliance | `mini_program_inventory.xlsx` | `verify.py` AC1 (count, exact name set, Chinese names in A1) |
| 2. Feature checklist pre-populated with no fewer than 10 common items | `Features` sheet, 10 rows | `verify.py` AC2 (count, verbatim names, three status cells, recommendation enum) |
| 3. P0–P3 criteria and one fictional example each | `UX Issues` embedded standard + `WALKTHROUGH.md` | `verify.py` AC3 (four tiers, non-empty criteria/example, fictional-only examples) |
| 4. Screenshot redaction and record-only constraint in walkthrough steps | `WALKTHROUGH.md` | `verify.py` AC4 (six steps, `mode=record_only`, `redact=true`, no config-changing verbs) |

## Revision boundary

1 revision is included, covering the workbook, the severity standard, the walkthrough steps, and the fictional example rows. New items beyond that scope are out of scope.

## Data and privacy

Every example row is fictional. No real personal information, real company information, or client name is used. Screenshots are not part of the deliverable; the procedure requires masking names, phone numbers, avatars, and order IDs before any screenshot is retained.
