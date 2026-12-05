#!/usr/bin/env python3
"""Mechanical verification of the four acceptance criteria.

Real assertions against the generated workbook and the walkthrough document.
Prints a pass/fail table; exit code 0 only when every check passes.
"""
import re
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")

HERE = Path(__file__).resolve().parent
XLSX = HERE / "mini_program_inventory.xlsx"
GUIDE = HERE / "WALKTHROUGH.md"

EXPECTED_SHEETS = ["Pages", "Features", "Accounts & Entities", "Data", "UX Issues", "Compliance"]
EXPECTED_CN = {"Pages": "页面清单", "Features": "功能清单", "Accounts & Entities": "账号与主体",
               "Data": "数据", "UX Issues": "体验问题", "Compliance": "合规"}
# Proposal shorthand must be physically present in B1 of each worksheet.
EXPECTED_ALIASES = {"Pages": "Pages", "Features": "Features",
                    "Accounts & Entities": "Accounts_Entities", "Data": "Data",
                    "UX Issues": "UX_Issues", "Compliance": "Compliance"}
EXPECTED_HEADERS = {
    "Pages": ["页面名称", "页面路径", "入口", "功能描述", "截图编号", "是否仍在使用"],
    "Features": ["功能名称", "是否具备", "可用性", "已知问题", "建议"],
    "Accounts & Entities": ["小程序主体类型", "管理员岗位", "原开发方是否仍在维护",
                            "源代码是否在客户名下", "服务器是否在客户名下"],
    "Data": ["用户量区间", "月活区间", "后端数据存放位置", "可否导出", "导出格式"],
    "UX Issues": ["页面编号", "问题描述", "严重程度", "复现步骤", "截图编号", "建议"],
    "Compliance": ["是否有隐私协议", "收集了哪些用户信息", "是否接入境外 SDK"],
}
FEATURE_NAMES = ["会员认证", "会议室预订", "工位预订", "活动报名", "报修",
                 "访客邀请", "账单查看", "资讯", "商城", "消息通知"]
STEPS = ["use_client_test_account", "walk_pages", "screenshot_and_number",
         "fill_sheets", "output_issue_list", "per_feature_recommendation"]
FORBIDDEN_VERBS = re.compile(r"\b(deploy|publish|change_config|reset)\b", re.I)

results = []


def check(ac, name, ok, detail):
    results.append((ac, name, bool(ok), detail))
    print(f"[{'PASS' if ok else 'FAIL'}] {ac} {name}: {detail}")


def rows_of(ws, start=3):
    out = []
    for row in ws.iter_rows(min_row=start, values_only=True):
        if row[0] is None:
            continue
        out.append(row)
    return out


def main():
    wb = load_workbook(XLSX, data_only=True)
    text = GUIDE.read_text(encoding="utf-8")

    # AC 1 - six worksheets, acceptance names verbatim, Chinese order names verbatim
    names = wb.sheetnames
    check("AC1", "worksheet count", len(names) == 6, f"count={len(names)} -> {names}")
    check("AC1", "worksheet name set", set(names) == set(EXPECTED_SHEETS),
          f"set_equal={set(names) == set(EXPECTED_SHEETS)}")
    a1 = {n: wb[n]["A1"].value for n in names}
    b1 = {n: wb[n]["B1"].value for n in names}
    check("AC1", "Chinese sheet names in A1", all(a1[n] == EXPECTED_CN[n] for n in EXPECTED_SHEETS),
          f"A1={list(a1.values())}")
    check("AC1", "proposal aliases in B1", all(b1[n] == EXPECTED_ALIASES[n] for n in EXPECTED_SHEETS),
          f"B1={list(b1.values())}")

    # All six header rows must match the order's Chinese field names in exact order.
    wrong = [(n, [c.value for c in wb[n][2]], hdr)
             for n, hdr in EXPECTED_HEADERS.items()
             if [c.value for c in wb[n][2]] != hdr]
    check("AC1+", "all headers verbatim and ordered", not wrong, f"mismatches={wrong}")

    # AC 2 - >=10 pre-populated common feature items with three status cells each
    fs = wb["Features"]
    frows = rows_of(fs)
    names_seen = [r[0] for r in frows]
    check("AC2", "pre-populated feature count", len(frows) >= 10, f"count={len(frows)}")
    check("AC2", "ten required feature names", all(n in names_seen for n in FEATURE_NAMES),
          f"missing={[n for n in FEATURE_NAMES if n not in names_seen]}")
    empty = [r[0] for r in frows if any(v in (None, "") for v in r[1:4])]
    check("AC2", "present/usability/known_issue filled", not empty, f"rows_with_empty_cell={empty}")
    bad_rec = [(r[0], r[4]) for r in frows if r[4] not in ("保留", "重做", "下线")]
    check("AC2", "recommendation enum", not bad_rec, f"invalid={bad_rec}")

    # Accounts sheet: only yes/no/unknown (Chinese order wording), no free-text identity fields
    acct = [r for r in rows_of(wb["Accounts & Entities"])]
    allowed = {"是", "否", "未知"}
    off = [(i + 3, v) for i, r in enumerate(acct) for v in r if v not in allowed]
    check("AC2+", "account values restricted", not off, f"offending_cells={off}")

    # AC 3 - P0..P3 criteria + one fictional example each
    ux = wb["UX Issues"]
    title_row = next((i for i, row in enumerate(ux.iter_rows(values_only=True), start=1)
                      if row[0] and "P0–P3 severity standard" in str(row[0])), None)
    sev = {}
    if title_row:
        for row in ux.iter_rows(min_row=title_row + 2, values_only=True):
            if row[0] in ("P0", "P1", "P2", "P3"):
                sev[row[0]] = (row[1], row[2])
    check("AC3", "severity table located", title_row is not None, f"row={title_row}")
    check("AC3", "all four tiers present", set(sev) == {"P0", "P1", "P2", "P3"}, f"tiers={sorted(sev)}")
    missing = [t for t, v in sev.items() if not v[0] or not v[1]]
    check("AC3", "criteria and example non-empty", not missing, f"incomplete={missing}")
    identity = re.compile(r"(有限公司|股份|先生|女士|1[3-9]\d{9}|\d{17}[\dXx]|@|【S?\d)")
    unreal = [t for t, v in sev.items()
              if "虚构" not in str(v[1]) or identity.search(str(v[1]))]
    check("AC3", "examples fictional only", not unreal, f"non_fictional={unreal}")

    # AC 4 - redaction and record-only walkthrough steps, checked per step section
    check("AC4", "six steps verbatim", all(s in text for s in STEPS),
          f"missing={[s for s in STEPS if s not in text]}")
    sections = {}
    for i, step in enumerate(STEPS):
        pos = text.find(f"### {i + 1}. {step}")
        if pos == -1:
            sections[step] = ""
            continue
        end = text.find(f"### {i + 2}.", pos + 1) if i + 1 < len(STEPS) else len(text)
        sections[step] = text[pos:end]
    no_mode = [s for s, body in sections.items() if "mode=record_only" not in body]
    check("AC4", "record-only on every step", not no_mode, f"steps_missing_mode={no_mode}")
    has_redact = "redact=true" in sections.get("screenshot_and_number", "")
    check("AC4", "redact on screenshot step", has_redact, f"redact_in_step_3={has_redact}")
    check("AC4", "redaction fields", all(w in text for w in ["姓名", "手机号", "头像", "订单号"]),
          f"fields_present={all(w in text for w in ['姓名', '手机号', '头像', '订单号'])}")
    check("AC4", "no config-changing verbs", not FORBIDDEN_VERBS.search(text),
          f"matches={FORBIDDEN_VERBS.findall(text)}")
    check("AC4", "production-config constraint verbatim",
          "不登录生产后台修改任何配置" in text and "只记录不改动" in text,
          f"found={'不登录生产后台修改任何配置' in text and '只记录不改动' in text}")
    check("AC4", "test-account stop rule", "停止" in text and "测试账号" in text,
          "stop-and-request rule present")

    # Scope promises from the proposal must be physically present in the deliverables.
    readme = (HERE / "README.md").read_text(encoding="utf-8")
    check("SCOPE", "one-revision boundary declared", "1 revision" in readme,
          f"found={'1 revision' in readme}")
    alias_missing = [a for a in EXPECTED_ALIASES.values() if a not in readme]
    check("SCOPE", "proposal sheet aliases documented", not alias_missing, f"missing={alias_missing}")
    fields = ["page_name", "page_path", "entry", "function_desc", "screenshot_id", "in_use",
              "feature_name", "present", "usability", "known_issue", "recommendation",
              "subject_type", "admin_role", "original_vendor_active", "source_under_client",
              "server_under_client", "user_volume_band", "mau_band", "backend_storage_location",
              "exportable", "export_format", "page_id", "description", "severity", "repro_steps",
              "privacy_policy_present", "collected_user_info", "overseas_sdk"]
    field_missing = [f for f in fields if f not in readme]
    check("SCOPE", "English field aliases documented", not field_missing, f"missing={field_missing}")

    # Confidentiality: generic sensitive-literal scan across every deliverable,
    # including all workbook cells (not only text files). No client name hard-coded.
    sensitive = re.compile(r"(1[3-9]\d{9}|\d{17}[\dXx]|【S?-?\d{3,}|\b\d{4}\b)")
    deliverables = ["mini_program_inventory.xlsx", "generate_inventory.py", "verify.py",
                    "WALKTHROUGH.md", "README.md", "VERIFICATION.md", "requirements.txt"]
    hits = []
    for name in deliverables:
        p = HERE / name
        if p.suffix in (".py", ".md", ".txt"):
            body = p.read_text(encoding="utf-8", errors="ignore")
            hits += [(p.name, m.group(0)) for m in sensitive.finditer(body)]
        elif p.suffix == ".xlsx":
            xw = load_workbook(p, data_only=True, read_only=True)
            for sheet in xw.worksheets:
                for row in sheet.iter_rows(values_only=True):
                    for value in row:
                        if isinstance(value, str):
                            hits += [(p.name + "!" + sheet.title, m.group(0))
                                     for m in sensitive.finditer(value)]
            xw.close()
    check("SEC", "no sensitive literal in any deliverable", not hits, f"hits={hits[:10]}")

    passed = sum(1 for r in results if r[2])
    print(f"\nRESULT: {passed}/{len(results)} checks passed")
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    raise SystemExit(main())
