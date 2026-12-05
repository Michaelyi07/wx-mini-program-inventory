#!/usr/bin/env python3
"""Build the fictional-only mini-program inventory workbook.

Six worksheets exactly. Sheet names follow the acceptance criteria wording;
row 1 of each sheet carries the Chinese name used in the order verbatim.
No client name, no real member or company information is written anywhere.
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

OUT = Path(__file__).with_name("mini_program_inventory.xlsx")

# (acceptance-criteria sheet name, Chinese name from the order, verbatim)
SHEETS = [
    ("Pages", "页面清单"),
    ("Features", "功能清单"),
    ("Accounts & Entities", "账号与主体"),
    ("Data", "数据"),
    ("UX Issues", "体验问题"),
    ("Compliance", "合规"),
]

# Proposal shorthand stored in B1 so both the acceptance wording (sheet name)
# and the proposal wording (B1 alias) are physically present in the workbook.
ALIASES = {
    "Pages": "Pages",
    "Features": "Features",
    "Accounts & Entities": "Accounts_Entities",
    "Data": "Data",
    "UX Issues": "UX_Issues",
    "Compliance": "Compliance",
}

HEADER_FILL = PatternFill("solid", fgColor="DCE6F1")
TITLE_FILL = PatternFill("solid", fgColor="F2F2F2")

PAGES = [
    ["页面名称", "页面路径", "入口", "功能描述", "截图编号", "是否仍在使用"],
    ["虚构首页", "pages/index/index", "小程序启动页", "展示虚构会员权益入口", "S-001", "是"],
    ["会议室预订", "pages/booking/room", "首页功能宫格", "虚构会议室选择流程", "S-002", "是"],
    ["报修提交", "pages/service/repair", "我的-服务", "虚构报修单填写", "S-003", "未知"],
    ["商城", "pages/mall/index", "底部导航", "虚构积分兑换展示", "S-004", "否"],
]

FEATURES = [
    ["功能名称", "是否具备", "可用性", "已知问题", "建议"],
    ["会员认证", "是", "可用", "虚构示例：认证页偶发超时", "保留"],
    ["会议室预订", "是", "部分可用", "虚构示例：首页入口偶发白屏", "重做"],
    ["工位预订", "未知", "未知", "虚构示例：测试账号未发现入口", "重做"],
    ["活动报名", "是", "可用", "虚构示例：报名成功后无提示", "保留"],
    ["报修", "是", "部分可用", "虚构示例：图片上传失败", "重做"],
    ["访客邀请", "否", "不可用", "虚构示例：走查中未发现该功能", "下线"],
    ["账单查看", "是", "可用", "虚构示例：金额口径待确认", "保留"],
    ["资讯", "是", "可用", "虚构示例：列表刷新较慢", "保留"],
    ["商城", "是", "部分可用", "虚构示例：兑换按钮无反馈", "重做"],
    ["消息通知", "是", "可用", "虚构示例：推送到达延迟", "保留"],
]

ACCOUNTS = [
    ["小程序主体类型", "管理员岗位", "原开发方是否仍在维护", "源代码是否在客户名下", "服务器是否在客户名下"],
    ["未知", "未知", "是", "否", "未知"],
    ["未知", "未知", "否", "未知", "否"],
]

DATA = [
    ["用户量区间", "月活区间", "后端数据存放位置", "可否导出", "导出格式"],
    ["1-100", "1-50", "客户自有云（待核实）", "未知", "未知"],
    ["101-500", "51-200", "未知", "是", "未知"],
]

UX_ISSUES = [
    ["页面编号", "问题描述", "严重程度", "复现步骤", "截图编号", "建议"],
    ["S-001", "虚构示例：首页加载超过 5 秒", "P1", "1. 使用测试账号进入小程序 2. 观察首页加载", "S-001", "重做"],
    ["S-002", "虚构示例：预订提交后应用无响应", "P0", "1. 进入预订页 2. 点击提交 3. 观察无返回", "S-002", "重做"],
    ["S-003", "虚构示例：图标与文字基线轻微错位", "P3", "1. 进入虚构个人中心 2. 观察图标对齐", "S-003", "保留"],
    ["S-004", "虚构示例：账单金额小数位显示不一致", "P2", "1. 查看虚构账单 2. 切换页面后重进可恢复", "S-004", "保留"],
]

SEVERITY_TITLE = "P0–P3 severity standard / 问题分级标准（虚构示例）"
SEVERITY = [
    ["严重程度", "判定标准", "虚构示例"],
    ["P0", "阻断核心流程，或造成数据泄露", "虚构示例：测试账号提交预订后应用崩溃且无法返回首页"],
    ["P1", "主要功能不可用，且无可行替代路径", "虚构示例：虚构会议室预订页的提交按钮无响应"],
    ["P2", "次要缺陷，存在可绕过方式", "虚构示例：虚构账单页金额小数位显示不一致，切页重进可恢复"],
    ["P3", "视觉或文案瑕疵，不影响功能", "虚构示例：虚构首页图标与文字基线轻微错位"],
]

COMPLIANCE = [
    ["是否有隐私协议", "收集了哪些用户信息", "是否接入境外 SDK"],
    ["否", "未知", "未知"],
    ["是", "虚构示例：手机号、昵称（非真实信息）", "否"],
]


def fill_sheet(ws, chinese_name, rows):
    ws["A1"] = chinese_name
    english_name = next(eng for eng, cn in SHEETS if cn == chinese_name)
    ws["B1"] = ALIASES[english_name]
    ws["A1"].font = Font(bold=True)
    ws["B1"].font = Font(bold=True)
    ws["A1"].fill = TITLE_FILL
    ws["B1"].fill = TITLE_FILL
    for r, row in enumerate(rows, start=2):
        for c, value in enumerate(row, start=1):
            cell = ws.cell(row=r, column=c, value=value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if r == 2:
                cell.font = Font(bold=True)
                cell.fill = HEADER_FILL
    ws.freeze_panes = "A3"
    for c in range(1, len(rows[0]) + 1):
        width = max(len(str(row[c - 1])) for row in rows) + 4
        ws.column_dimensions[get_column_letter(c)].width = min(max(width, 14), 46)


def main():
    wb = Workbook()
    default = wb.active
    wb.remove(default)
    data = dict(zip([s[1] for s in SHEETS], [PAGES, FEATURES, ACCOUNTS, DATA, UX_ISSUES, COMPLIANCE]))
    for english, chinese in SHEETS:
        ws = wb.create_sheet(english)
        fill_sheet(ws, chinese, data[chinese])

    # P0-P3 standard lives inside UX Issues so the workbook keeps exactly 6 sheets.
    ux = wb["UX Issues"]
    start = ux.max_row + 2
    ux.cell(row=start, column=1, value=SEVERITY_TITLE).font = Font(bold=True)
    ux.cell(row=start, column=1).fill = TITLE_FILL
    for r, row in enumerate(SEVERITY, start=start + 1):
        for c, value in enumerate(row, start=1):
            cell = ux.cell(row=r, column=c, value=value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if r == start + 1:
                cell.font = Font(bold=True)
                cell.fill = HEADER_FILL

    wb.save(OUT)
    print("wrote:", OUT.name)
    print("sheets:", wb.sheetnames)


if __name__ == "__main__":
    main()
