# -*- coding: utf-8 -*-
"""生成四川站滑翔伞特技比赛计分表（职业组 / 运动组 / 新锐组）。

用法: python build_scoring.py 输出文件.xlsx [--example]
  --example  在录入表里写入示例数据（用于核对计算）
"""
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as L

OUT = sys.argv[1]
EXAMPLE = "--example" in sys.argv

N_PILOTS = 40          # 每组最多选手数
FIRST = 6              # 录入表首个数据行
LAST = 1005            # 录入表最后数据行（共 1000 行）
RD_FIRST = 6           # 轮次表首行
RK_FIRST = 7           # 排名表首行
RK_LAST = RK_FIRST + N_PILOTS - 1

FONT = "Arial"
f_norm = Font(name=FONT, size=10)
f_bold = Font(name=FONT, size=10, bold=True)
f_title = Font(name=FONT, size=14, bold=True, color="1F3A5F")
f_head = Font(name=FONT, size=10, bold=True, color="FFFFFF")
f_input = Font(name=FONT, size=10, color="0000FF")
f_note = Font(name=FONT, size=9, color="555555")
f_warn = Font(name=FONT, size=9, color="C00000")
fill_head = PatternFill("solid", fgColor="1F3A5F")
fill_head2 = PatternFill("solid", fgColor="5B6F86")
fill_input = PatternFill("solid", fgColor="FFF9D6")
fill_calc = PatternFill("solid", fgColor="EEF1F5")
fill_key = PatternFill("solid", fgColor="DCEBD7")
thin = Side(style="thin", color="B9C2CF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left = Alignment(horizontal="left", vertical="center", wrap_text=True)


def q(name):
    return "'" + name + "'"


def head(ws, row, col, text, width=None, fill=fill_head, comment=None):
    c = ws.cell(row=row, column=col, value=text)
    c.font, c.fill, c.alignment, c.border = f_head, fill, center, border
    if width:
        ws.column_dimensions[L(col)].width = width
    if comment:
        c.comment = Comment(comment, "计分表")
    return c


def style_range(ws, r1, r2, c1, c2, kind, fmt=None):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = border
            if kind == "input":
                cell.font, cell.fill = f_input, fill_input
            elif kind == "calc":
                cell.font, cell.fill = f_norm, fill_calc
            elif kind == "key":
                cell.font, cell.fill = f_bold, fill_key
            elif kind == "warn":
                cell.font, cell.fill = f_warn, fill_calc
            cell.alignment = center if kind != "warn" else left
            if fmt:
                cell.number_format = fmt


def title_block(ws, title, lines):
    ws["A1"] = title
    ws["A1"].font = f_title
    for i, t in enumerate(lines):
        c = ws.cell(row=2 + i, column=1, value=t)
        c.font = f_note
    ws.sheet_view.zoomScale = 100


def add_list(ws, rng, formula, prompt=None, allow_blank=True):
    dv = DataValidation(type="list", formula1=formula, allow_blank=allow_blank)
    dv.error = "请从下拉列表中选择"
    dv.errorTitle = "输入无效"
    if prompt:
        dv.prompt = prompt
        dv.showInputMessage = True
    ws.add_data_validation(dv)
    dv.add(rng)


def add_score_dv(ws, rng):
    dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="10", allow_blank=True)
    dv.error = "分数必须在 0–10 之间"
    dv.errorTitle = "分数无效"
    ws.add_data_validation(dv)
    dv.add(rng)


# ---------------------------------------------------------------- 动作数据
BONUS = ["组带交叉\nTwisted", "交叉解出\nTwisted Exit", "全程交叉\nFull Twisted",
         "魔鬼交叉\nDevil Twist", "魔鬼交叉失速\nDevil Twist Stall", "硬核进入\nHardcore Entry",
         "Cab Slide", "接交叉SAT\nTo Twisted SAT", "反向\nReverse", "翻身\nFlip", "双翻身\nDouble Flip"]
BK = ["T", "TE", "FT", "DT", "DTS", "HC", "CS", "TTS", "R", "F", "DF"]
STALLINF = {"5.1.32", "5.1.33", "5.1.34", "5.1.35", "5.1.36", "5.1.37"}
TUMBLE = {"5.1.17", "5.1.18", "5.1.23", "5.1.28", "5.1.29", "5.1.30", "5.1.31", "5.1.38"} | STALLINF
REPEATABLE = {"5.1.1", "5.1.4", "5.1.7"}
PRO = [  # 编号, 名称, 系数, 加分(%)
    ("5.1.1", "Tail Slide 倒飞", 1.15, dict(T=6, TE=4.5)),
    ("5.1.2", "SAT", 1.25, dict(T=2.5)),
    ("5.1.3", "Asymmetric Spiral 不对称螺旋", 1.35, dict(T=2.5)),
    ("5.1.4", "Wingovers 摆荡", 1.35, dict(T=3.5)),
    ("5.1.5", "Looping 翻转", 1.50, dict(T=3.5)),
    ("5.1.6", "Asymmetric SAT 不对称 SAT", 1.55, dict(T=2.5)),
    ("5.1.7", "Stall 失速", 1.60, dict(T=2.5, TE=4.5, DT=7, F=4.5, DF=5.5)),
    ("5.1.8", "Misty Flip", 1.65, dict(T=2.5, TE=3.5, FT=6)),
    ("5.1.9", "X-Chopper", 1.70, dict(T=3.5, TE=4.5)),
    ("5.1.10", "X-Chopper to SAT", 1.85, dict(T=4, FT=9, DT=8.5)),
    ("5.1.11", "Misty to SAT", 1.70, dict(T=3, FT=6, DT=6, TTS=3)),
    ("5.1.12", "Helicopter 直升机", 1.70, dict(T=3, TE=3, FT=9)),
    ("5.1.13", "Mac Twist", 1.70, dict(T=3.5)),
    ("5.1.14", "Misty to Helicopter", 1.75, dict(T=3, R=3, F=3)),
    ("5.1.15", "Misty to Misty", 1.75, dict(T=3.5, TE=4)),
    ("5.1.16", "Twister", 1.80, dict()),
    ("5.1.17", "Tumbling 翻滚", 1.80, dict(T=3.5, TE=4.5, DT=2, HC=5, CS=2, F=5)),
    ("5.1.18", "Anti-Rhythmic SAT 反节奏 SAT", 1.80, dict(T=3, HC=4)),
    ("5.1.19", "SAT to Helicopter", 1.85, dict(T=4, R=4)),
    ("5.1.20", "Helicopter to SAT", 1.85, dict(T=4.5, R=4)),
    ("5.1.21", "Mac Twist to SAT", 1.85, dict(T=4, FT=8, DT=6.5)),
    ("5.1.22", "Mac Twist to Helicopter", 1.85, dict(T=4, DT=7, R=3.5)),
    ("5.1.23", "Infinity Tumbling 无限翻滚", 1.85, dict(T=3.5, TE=4.5, DT=2, HC=5, CS=2, F=5)),
    ("5.1.24", "Cowboy", 1.90, dict(T=4, DT=8, R=4.5)),
    ("5.1.25", "SuperCowboy", 1.90, dict(T=4, DT=8, R=4.5)),
    ("5.1.26", "Corkscrew", 1.90, dict(T=4.5, DT=7, R=4.5)),
    ("5.1.27", "Joker", 1.90, dict(T=4.5, DT=7, R=4.5)),
    ("5.1.28", "Mac Twist to Tumbling", 1.95, dict(T=2.5, TE=4.5, DT=2, CS=2)),
    ("5.1.29", "Rhythmic SAT 节奏 SAT", 1.95, dict(T=4, TE=4.5, DT=2)),
    ("5.1.30", "Esfera", 1.95, dict(T=6)),
    ("5.1.31", "X-Chopper to Tumbling", 1.95, dict(T=3.5, TE=3, FT=7.5, DT=2, HC=7.5, CS=2)),
    ("5.1.32", "Super Stall to Infinity Tumbling", 2.00, dict(T=2.5, TE=3, FT=6.5, DT=2, DTS=7.5, CS=2, F=6.5)),
    ("5.1.33", "Flat Stall to Infinity Tumbling", 2.05, dict(T=2.5, TE=3, FT=6.5, DT=2, DTS=7.5, CS=2, F=6.5)),
    ("5.1.34", "MacFly", 2.10, dict(T=3.5, TE=3, FT=8, DT=2, HC=8, CS=2)),
    ("5.1.35", "MistyFly", 2.10, dict(T=2.5, TE=3, FT=8, DT=2, HC=8, CS=2)),
    ("5.1.36", "HeliFly", 2.10, dict(T=3, TE=3, FT=8, DT=2, HC=8, CS=2)),
    ("5.1.37", "SatFly", 2.10, dict(T=3.5, TE=3, FT=8, DT=2, HC=8, CS=2)),
    ("5.1.38", "Misty to Tumbling", 2.15, dict(T=6, TE=4.5, DT=2, CS=2)),
]
PRO_NOTES = {
    "5.1.7": "Twisted 与 Devil Twist 互斥；可重复不扣分",
    "5.1.11": "Twisted / Full Twisted / To Twisted SAT / Devil Twist 互斥",
    "5.1.17": "Twisted / Hardcore / Cab Slide 互斥",
    "5.1.23": "Twisted / Hardcore / Cab Slide 互斥",
    "5.1.31": "Twisted / Full Twisted / Devil Twist Stall 互斥；不能与失速接无限类同轮",
    "5.1.32": "Twisted / Full Twisted / Devil Twist Stall 互斥；Full Twisted / Devil Twist Stall / Cab Slide 互斥",
    "5.1.33": "同 5.1.32；必须是第一个动作",
    "5.1.34": "Twisted / Full Twisted / Cab Slide / Hardcore 互斥",
    "5.1.35": "Twisted / Full Twisted / Cab Slide / Hardcore 互斥",
    "5.1.36": "Twisted / Full Twisted / Cab Slide / Hardcore 互斥",
    "5.1.37": "Twisted / Full Twisted / Cab Slide / Hardcore 互斥",
    "5.1.38": "不能与失速接无限类同轮",
    "5.1.1": "可重复不扣分", "5.1.4": "可重复不扣分",
}
SPORT = [  # 编号, 名称, FAI 原系数, 运动组系数, 类型
    ("5.1.2", "SAT", 1.25, 1.40, "清单"),
    ("5.1.3", "Asymmetric Spiral 不对称螺旋", 1.35, 1.45, "清单"),
    ("5.1.4", "Wingovers 摆荡", 1.35, 1.45, "清单"),
    ("5.1.5", "Looping 翻转", 1.50, 1.60, "清单"),
    ("5.1.6", "Asymmetric SAT 不对称 SAT", 1.55, 1.65, "清单"),
    ("5.1.7", "Stall 失速", 1.60, 1.60, "清单"),
    ("5.1.8", "Misty Flip", 1.65, 1.80, "清单"),
    ("5.1.9", "X-Chopper", 1.70, 1.80, "清单"),
    ("5.1.11", "Misty to SAT", 1.70, 1.80, "清单"),
    ("5.1.12", "Helicopter 直升机", 1.70, 1.85, "清单"),
    ("5.1.13", "Mac Twist", 1.70, 1.80, "清单"),
    ("5.1.14", "Misty to Helicopter", 1.75, 1.90, "清单"),
    ("5.1.15", "Misty to Misty", 1.75, 1.85, "清单"),
    ("5.1.16", "Twister", 1.80, 1.90, "清单"),
    ("5.1.17", "Tumbling 翻滚", 1.80, 1.65, "清单"),
    ("5.1.18", "Anti-Rhythmic SAT 反节奏 SAT", 1.80, 1.65, "清单"),
    ("5.1.19", "SAT to Helicopter", 1.85, 1.90, "清单"),
    ("5.1.20", "Helicopter to SAT", 1.85, 1.85, "清单"),
    ("5.1.22", "Mac Twist to Helicopter", 1.85, 1.90, "清单"),
    ("5.1.23", "Infinity Tumbling 无限翻滚", 1.85, 1.70, "清单"),
    ("5.1.29", "Rhythmic SAT 节奏 SAT", 1.95, 1.80, "清单"),
    ("5.1.24", "Cowboy（自选）", 1.90, 2.00, "自选"),
    ("5.1.26", "Corkscrew（自选）", 1.90, 2.00, "自选"),
    ("5.1.27", "Joker（自选）", 1.90, 2.00, "自选"),
]
SPORT_TUMBLE = {"5.1.17", "5.1.18", "5.1.23", "5.1.29"}
SPORT_REPEAT = {"5.1.4", "5.1.7"}
OFFLIST = "清单外动作（不计分）"
NOVICE = [  # 编号, 名称, 最低要求, 分左右, 类型
    ("5.1.1", "Tail Slide 倒飞", "伞翼张开稳定向后飞 ≥ 3 秒", "否", "清单"),
    ("5.1.2", "SAT", "≥ 2 圈", "是", "清单"),
    ("5.1.3", "Asymmetric Spiral 不对称螺旋", "同一方向连续摆动转弯", "是", "清单"),
    ("5.1.4", "Wingovers 摆荡", "每边 2 次，135°", "否", "清单"),
    ("5.1.5", "Looping 翻转", "≥ 135°", "是", "清单"),
    ("5.1.7", "Stall 失速", "后仰 ≥ 45°", "否", "清单"),
    ("5.1.6", "Asymmetric SAT 不对称 SAT（自选）", "≥ 2 圈；每轮只计 1 次", "否", "自选"),
]

wb = Workbook()

# ---------------------------------------------------------------- 参数
P = wb.active
P.title = "参数"
SP = q("参数")
title_block(P, "参数（组委会可调整，所有计分表引用这里的数值）", [
    "蓝字黄底为可修改的数值。依据：四川站参赛规则（2026-12-05）。"])
rows = [
    ("技术分权重", 0.4, "0%", "规则 2.2：技术 40%"),
    ("编排分权重", 0.4, "0%", "规则 2.2：编排 40%"),
    ("着陆分权重", 0.2, "0%", "规则 2.2：着陆 20%。本次为陆地降落，着陆不计分（L 一律为 0），计分表不录入着陆分"),
    ("每次重复 / 清单外动作扣编排分", 0.13, "0%", "规则 2.4 / 第七章：每次扣编排分的 13%，具体比例以总简报为准"),
]
for i, (k, v, fmt, note) in enumerate(rows):
    r = 4 + i
    P.cell(row=r, column=1, value=k).font = f_bold
    c = P.cell(row=r, column=2, value=v)
    c.font, c.fill, c.border, c.number_format, c.alignment = f_input, fill_input, border, fmt, center
    P.cell(row=r, column=3, value=note).font = f_note
W_T, W_C, W_L, REP = f"{SP}!$B$4", f"{SP}!$B$5", f"{SP}!$B$6", f"{SP}!$B$7"

P["A10"] = "奖金（元）"
P["A10"].font = f_bold
for j, h in enumerate(["名次", "职业组", "运动组", "新锐组"]):
    head(P, 11, 1 + j, h)
prizes = {1: (5000, 4000, 1000), 2: (3000, 2800, 600), 3: (2000, 1600, 400),
          4: (None, 1300, None), 5: (None, 1200, None), 6: (None, 1100, None)}
for i in range(1, 7):
    r = 11 + i
    P.cell(row=r, column=1, value=i).border = border
    P.cell(row=r, column=1).alignment = center
    for j, v in enumerate(prizes[i]):
        c = P.cell(row=r, column=2 + j, value=v)
        c.font, c.fill, c.border, c.number_format, c.alignment = f_input, fill_input, border, "#,##0", center
P.cell(row=18, column=1, value="合计").font = f_bold
for j in range(3):
    col = L(2 + j)
    c = P.cell(row=18, column=2 + j, value=f"=SUM({col}12:{col}17)")
    c.font, c.border, c.number_format, c.alignment = f_bold, border, "#,##0", center
P.cell(row=19, column=1, value="规则 8.3；名次并列时，所占名次的奖金相加后平分（规则 2.2）。").font = f_note
P.column_dimensions["A"].width = 30
for col in "BCD":
    P.column_dimensions[col].width = 14
P.column_dimensions["C"].width = 14
P.column_dimensions["E"].width = 14
PRIZE_RANK = f"{SP}!$A$12:$A$17"
PRIZE_COL = {"职业组": f"{SP}!$B$12:$B$17", "运动组": f"{SP}!$C$12:$C$17", "新锐组": f"{SP}!$D$12:$D$17"}
# 说明列放宽
P.column_dimensions["C"].width = 14

PENALTIES = ["危险飞行（本轮0分）", "该开备份伞未开（本轮0分）", "打开备份伞（只计技术分）"]
PEN_LIST = '"' + ",".join(PENALTIES) + '"'


# ---------------------------------------------------------------- 动作表
def build_pro_table():
    ws = wb.create_sheet("动作表_职业")
    hdr = ["动作", "系数", "可重复不扣分", "失速接无限类", "翻滚/无限/节奏类"] + [b.replace("\n", " ") for b in BONUS] + ["备注（互斥等，计分表不自动检查）"]
    for j, h in enumerate(hdr):
        head(ws, 1, 1 + j, h, width=(34 if j == 0 else 60 if j == len(hdr) - 1 else 11))
    for i, (no, name, coef, b) in enumerate(PRO):
        r = 2 + i
        ws.cell(row=r, column=1, value=f"{no} {name}")
        ws.cell(row=r, column=2, value=coef).number_format = "0.00"
        ws.cell(row=r, column=3, value="是" if no in REPEATABLE else None)
        ws.cell(row=r, column=4, value="是" if no in STALLINF else None)
        ws.cell(row=r, column=5, value="是" if no in TUMBLE else None)
        for k, key in enumerate(BK):
            if key in b:
                ws.cell(row=r, column=6 + k, value=b[key] / 100).number_format = "0.0%"
        ws.cell(row=r, column=17, value=PRO_NOTES.get(no))
        for c in range(1, 18):
            cell = ws.cell(row=r, column=c)
            cell.border, cell.font = border, (f_input if c > 1 else f_norm)
            cell.alignment = left if c in (1, 17) else center
    n = len(PRO)
    ws.cell(row=n + 3, column=1, value="来源：FAI《体育规则 第 7B 部分》2025 版第 5.1 节（单人动作）。蓝字可改：系数、分类和加分百分比都由这里查表。").font = f_note
    ws.cell(row=n + 4, column=1, value="「翻滚/无限/节奏类」按规则 2.4 每轮最多 2 个、不能作为最后两个动作；包含翻滚、反节奏 SAT、无限翻滚、各种 to Tumbling、节奏 SAT、Esfera 和失速接无限类。如分类有异议，改这一列即可。").font = f_note
    ws.freeze_panes = "B2"
    return ws, n


def build_sport_table():
    ws = wb.create_sheet("动作表_运动")
    hdr = ["动作", "运动组系数", "FAI 原系数", "类型", "可重复不扣分", "翻滚类（每轮≤2）"]
    for j, h in enumerate(hdr):
        head(ws, 1, 1 + j, h, width=(36 if j == 0 else 13))
    rows = SPORT + [("", OFFLIST, None, None, "清单外")]
    for i, (no, name, fai, coef, typ) in enumerate(rows):
        r = 2 + i
        ws.cell(row=r, column=1, value=(f"{no} {name}" if no else name))
        ws.cell(row=r, column=2, value=coef)
        ws.cell(row=r, column=3, value=fai)
        ws.cell(row=r, column=4, value=typ)
        ws.cell(row=r, column=5, value="是" if no in SPORT_REPEAT else None)
        ws.cell(row=r, column=6, value="是" if no in SPORT_TUMBLE else None)
        for c in range(1, 7):
            cell = ws.cell(row=r, column=c)
            cell.border, cell.font = border, (f_input if c in (2, 4, 5, 6) else f_norm)
            cell.alignment = left if c == 1 else center
            if c in (2, 3):
                cell.number_format = "0.00"
    n = len(rows)
    ws.cell(row=n + 3, column=1, value="来源：四川站规则第五章运动组系数表。类型：清单 = 21 个允许动作；自选 = 每轮第 1 个自选动作计分，之后的自选按清单外处理；清单外 = 不计分并扣编排分 13%（含倒飞）。").font = f_note
    ws.freeze_panes = "B2"
    return ws, n


def build_novice_table():
    ws = wb.create_sheet("动作表_新锐")
    hdr = ["动作", "最低要求", "分左右", "类型"]
    for j, h in enumerate(hdr):
        head(ws, 1, 1 + j, h, width=(38 if j in (0, 1) else 12))
    rows = NOVICE + [("", OFFLIST, "", "否", "清单外")]
    for i, (no, name, req, lr, typ) in enumerate(rows):
        r = 2 + i
        ws.cell(row=r, column=1, value=(f"{no} {name}" if no else name))
        ws.cell(row=r, column=2, value=req or None)
        ws.cell(row=r, column=3, value=lr)
        ws.cell(row=r, column=4, value=typ)
        for c in range(1, 5):
            cell = ws.cell(row=r, column=c)
            cell.border, cell.font = border, (f_input if c in (3, 4) else f_norm)
            cell.alignment = left if c in (1, 2) else center
    n = len(rows)
    ws.cell(row=n + 3, column=1, value="来源：四川站规则第六章。分左右 = 否 的动作每轮只计第一次；自选不对称 SAT 每轮只计 1 次。").font = f_note
    return ws, n


TP, NP = build_pro_table()
TS, NS = build_sport_table()
TN, NN = build_novice_table()


def tab(ws, col, n):
    return f"{q(ws.title)}!${col}$2:${col}${n + 1}"


# ---------------------------------------------------------------- 通用：排名表
def build_rank(group, rd_name, score_col):
    ws = wb.create_sheet(f"{group}_排名")
    RD = q(rd_name)
    title_block(ws, f"{group} · 选手名单与总排名", [
        "① 先在 B 列填写本组选手姓名（姓名不能重复），录入表的「选手」下拉框会读取这里。",
        "② C 列取消资格填「是」；D 列填该选手整场比赛累计的警告扣分（正数，如 0.5）。其余列自动计算。",
        "排名：总分高者在前；总分相同比单轮最高分，再比第二高的单轮分；全部相同则名次并列，奖金相加后平分（规则 2.2）。右侧为按名次排好的成绩公告。"])
    hdr = [("序号", 6), ("选手姓名", 16), ("取消资格", 9), ("警告扣分", 9), ("第1轮", 9), ("第2轮", 9),
           ("第3轮", 9), ("总分", 10), ("单轮最高", 9), ("单轮第二", 9), ("单轮第三", 9), ("参与排名", 8),
           ("名次", 7), ("并列人数", 8), ("奖金（元）", 11), ("排序键", 8)]
    for j, (h, w) in enumerate(hdr):
        head(ws, RK_FIRST - 1, 1 + j, h, width=w, fill=(fill_head if j < 4 else fill_head2))
    rng = lambda c: f"${c}${RK_FIRST}:${c}${RK_LAST}"
    for i in range(N_PILOTS):
        r = RK_FIRST + i
        ws.cell(row=r, column=1, value=i + 1)
        for k, rnd in enumerate((1, 2, 3)):
            ws.cell(row=r, column=5 + k,
                    value=f'=IF($B{r}="","",SUMIFS({RD}!${score_col}${RD_FIRST}:${score_col}${RD_FIRST + 3 * N_PILOTS - 1},'
                          f'{RD}!$A${RD_FIRST}:$A${RD_FIRST + 3 * N_PILOTS - 1},$B{r},{RD}!$B${RD_FIRST}:$B${RD_FIRST + 3 * N_PILOTS - 1},{rnd}))')
        ws.cell(row=r, column=8, value=f'=IF($B{r}="","",ROUND(SUM(E{r}:G{r})-N(D{r}),3))')
        ws.cell(row=r, column=9, value=f'=IF($B{r}="","",ROUND(MAX(E{r}:G{r}),3))')
        ws.cell(row=r, column=10, value=f'=IF($B{r}="","",ROUND(LARGE(E{r}:G{r},2),3))')
        ws.cell(row=r, column=11, value=f'=IF($B{r}="","",ROUND(MIN(E{r}:G{r}),3))')
        ws.cell(row=r, column=12, value=f'=IF(AND($B{r}<>"",$C{r}<>"是"),1,0)')
        ws.cell(row=r, column=13,
                value=f'=IF(L{r}=0,IF($B{r}="","","取消资格"),1+COUNTIFS({rng("L")},1,{rng("H")},">"&H{r})'
                      f'+COUNTIFS({rng("L")},1,{rng("H")},H{r},{rng("I")},">"&I{r})'
                      f'+COUNTIFS({rng("L")},1,{rng("H")},H{r},{rng("I")},I{r},{rng("J")},">"&J{r}))')
        ws.cell(row=r, column=14, value=f'=IF(ISNUMBER(M{r}),COUNTIFS({rng("M")},M{r}),"")')
        ws.cell(row=r, column=15,
                value=f'=IF(ISNUMBER(M{r}),SUMPRODUCT(({PRIZE_RANK}>=M{r})*({PRIZE_RANK}<=M{r}+N{r}-1)*{PRIZE_COL[group]})/N{r},"")')
        ws.cell(row=r, column=16, value=f'=IF(ISNUMBER(M{r}),M{r}*1000+A{r},"")')
    style_range(ws, RK_FIRST, RK_LAST, 1, 1, "calc")
    style_range(ws, RK_FIRST, RK_LAST, 2, 4, "input")
    style_range(ws, RK_FIRST, RK_LAST, 4, 4, "input", "0.0")
    style_range(ws, RK_FIRST, RK_LAST, 5, 11, "calc", "0.000")
    style_range(ws, RK_FIRST, RK_LAST, 8, 8, "key", "0.000")
    style_range(ws, RK_FIRST, RK_LAST, 12, 16, "calc")
    style_range(ws, RK_FIRST, RK_LAST, 13, 13, "key")
    style_range(ws, RK_FIRST, RK_LAST, 15, 15, "calc", "#,##0")
    add_list(ws, f"C{RK_FIRST}:C{RK_LAST}", '"是"')
    dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"D{RK_FIRST}:D{RK_LAST}")

    # 成绩公告（按名次排序）
    c0 = 18
    pub = [("名次", 7), ("选手", 16), ("第1轮", 9), ("第2轮", 9), ("第3轮", 9), ("警告扣分", 9), ("总分", 10), ("奖金（元）", 11), ("排序辅助", 8)]
    ws.cell(row=RK_FIRST - 2, column=c0, value="成绩公告（自动按名次排序）").font = f_bold
    for j, (h, w) in enumerate(pub):
        head(ws, RK_FIRST - 1, c0 + j, h, width=w, fill=fill_head2)
    hc = L(c0 + 8)
    for i in range(N_PILOTS):
        r = RK_FIRST + i
        ws.cell(row=r, column=c0 + 8, value=f'=IFERROR(SMALL({rng("P")},{i + 1}),"")')
        src = {0: "M", 1: "B", 2: "E", 3: "F", 4: "G", 5: "D", 6: "H", 7: "O"}
        for j, colsrc in src.items():
            ws.cell(row=r, column=c0 + j,
                    value=f'=IF(${hc}{r}="","",INDEX({rng(colsrc)},MATCH(${hc}{r},{rng("P")},0)))')
    style_range(ws, RK_FIRST, RK_LAST, c0, c0 + 8, "calc")
    style_range(ws, RK_FIRST, RK_LAST, c0 + 2, c0 + 6, "calc", "0.000")
    style_range(ws, RK_FIRST, RK_LAST, c0 + 6, c0 + 6, "key", "0.000")
    style_range(ws, RK_FIRST, RK_LAST, c0 + 5, c0 + 5, "calc", "0.0")
    style_range(ws, RK_FIRST, RK_LAST, c0 + 7, c0 + 7, "calc", "#,##0")
    ws.column_dimensions["Q"].width = 3
    ws.freeze_panes = f"C{RK_FIRST}"
    return ws


def rd_name_cells(ws, rank_title, r, i):
    """轮次表第 r 行：第 i 位选手（0 起）。"""
    RK = q(rank_title)
    rr = RK_FIRST + i
    ws.cell(row=r, column=1, value=f'=IF({RK}!$B${rr}="","",{RK}!$B${rr})')


def pen_formula(pcol, r):
    return (f'OR(${pcol}{r}="{PENALTIES[0]}",${pcol}{r}="{PENALTIES[1]}")',
            f'${pcol}{r}="{PENALTIES[2]}"')


# ================================================================ 职业组
def build_pro():
    IN = wb.create_sheet("职业组_录入", 1)
    RD = wb.create_sheet("职业组_轮次", 2)
    rank_title = "职业组_排名"
    sIN, sRD = q(IN.title), q(RD.title)
    T_NAME, T_COEF = tab(TP, "A", NP), tab(TP, "B", NP)
    T_REP, T_SI, T_TU = tab(TP, "C", NP), tab(TP, "D", NP), tab(TP, "E", NP)
    T_BON = f"{q(TP.title)}!$F$2:$P${NP + 1}"

    title_block(IN, "职业组 · 动作录入（每行一个动作，按飞行顺序录入）", [
        "黄底蓝字为录入列：选手、轮次、动作（下拉）、方向；加分变体打「√」；裁判 1–5 技术分（只有平均分时填在裁判 1）；没达到最低完成标准的，判定选「未达标」。",
        "灰底列自动计算，不要改。「提示」列会标出超限不计分、未达标、重复、不适用的加分项、顺序警告等。同一选手同一轮的动作要按飞行顺序录入（超限按顺序判定）。",
        "计分规则：T = 本轮全部计分动作技术分的平均（未达标按 0 计）；TC = 系数最高 3 个的平均（≥1.95 的最多 2 个，不足 3 个缺的按 0）；加分 = Σ 加分% × 技术分 ÷ 10。"])
    cols = ["选手", "轮次", "动作", "方向"] + BONUS + ["裁判1", "裁判2", "裁判3", "裁判4", "裁判5", "判定"]
    widths = [14, 6, 32, 6] + [8] * 11 + [7] * 5 + [9]
    for j, (h, w) in enumerate(zip(cols, widths)):
        head(IN, 5, 1 + j, h, width=w)
    helpers = ["提示", "技术分平均", "系数", "计入T", "计入TC系数", "实得加分", "交叉类", "反向", "翻身",
               "失速接无限", "翻滚类", "系数≥1.95", "超限", "未达标", "计分", "表内加分%", "可重复",
               "同轮已给变体加分", "重复键", "重复", "不适用加分项数"]
    H = {h: 22 + k for k, h in enumerate(helpers)}  # V=22
    C = {h: L(c) for h, c in H.items()}
    hw = {"提示": 34, "技术分平均": 8, "系数": 7, "计入T": 7, "计入TC系数": 8, "实得加分": 8, "重复键": 22}
    for h, c in H.items():
        head(IN, 5, c, h, width=hw.get(h, 7), fill=fill_head2)
    IN.row_dimensions[5].height = 42

    def pr(c, r):  # 同选手同轮、截至当前行（含）
        return f"$A${FIRST}:$A{r},$A{r},$B${FIRST}:$B{r},$B{r},${c}${FIRST}:${c}{r}"

    for r in range(FIRST, LAST + 1):
        f = {}
        match = f"MATCH($C{r},{T_NAME},0)"
        f["系数"] = f'=IF($C{r}="","",IFERROR(INDEX({T_COEF},{match}),""))'
        f["技术分平均"] = f'=IF(COUNT($P{r}:$T{r})=0,"",AVERAGE($P{r}:$T{r}))'
        f["交叉类"] = f'=IF(COUNTIF($E{r}:$L{r},"√")>0,1,0)'
        f["反向"] = f'=IF($M{r}="√",1,0)'
        f["翻身"] = f'=IF(OR($N{r}="√",$O{r}="√"),1,0)'
        f["失速接无限"] = f'=IF({C["系数"]}{r}="",0,IF(INDEX({T_SI},{match})="是",1,0))'
        f["翻滚类"] = f'=IF({C["系数"]}{r}="",0,IF(INDEX({T_TU},{match})="是",1,0))'
        f["系数≥1.95"] = f'=IF({C["系数"]}{r}="",0,IF({C["系数"]}{r}>=1.95,1,0))'
        lim = [("系数≥1.95", 2), ("失速接无限", 1), ("翻滚类", 2), ("交叉类", 5), ("反向", 3), ("翻身", 2)]
        cond = ",".join(f'AND({C[k]}{r}=1,COUNTIFS({pr(C[k], r)},1)>{n})' for k, n in lim)
        f["超限"] = f'=IF({C["系数"]}{r}="",0,IF(OR({cond}),1,0))'
        f["未达标"] = f'=IF($U{r}="未达标",1,0)'
        f["计分"] = f'=IF(OR($A{r}="",$B{r}="",{C["系数"]}{r}=""),0,IF({C["超限"]}{r}=1,0,1))'
        f["计入T"] = f'=IF({C["计分"]}{r}=1,IF(OR({C["未达标"]}{r}=1,{C["技术分平均"]}{r}=""),0,{C["技术分平均"]}{r}),0)'
        f["计入TC系数"] = f'=IF(AND({C["计分"]}{r}=1,{C["未达标"]}{r}=0),{C["系数"]}{r},0)'
        f["表内加分%"] = f'=IF({C["计分"]}{r}=1,SUMPRODUCT(($E{r}:$O{r}="√")*INDEX({T_BON},{match},0)),0)'
        f["可重复"] = f'=IF({C["系数"]}{r}="",0,IF(INDEX({T_REP},{match})="是",1,0))'
        f["同轮已给变体加分"] = (f'=IF(AND({C["可重复"]}{r}=1,COUNTIFS($A${FIRST - 1}:$A{r - 1},$A{r},$B${FIRST - 1}:$B{r - 1},$B{r},'
                             f'$C${FIRST - 1}:$C{r - 1},$C{r},{C["表内加分%"]}${FIRST - 1}:{C["表内加分%"]}{r - 1},">0")>0),1,0)')
        f["实得加分"] = f'=IF({C["同轮已给变体加分"]}{r}=1,0,{C["表内加分%"]}{r}*{C["计入T"]}{r}/10)'
        f["重复键"] = f'=IF(OR($A{r}="",$C{r}=""),"",$A{r}&"|"&IF($B{r}=3,"G2","G1")&"|"&$C{r}&"|"&$D{r}&"|"&IF($M{r}="√","R",""))'
        f["重复"] = (f'=IF(OR({C["重复键"]}{r}="",{C["可重复"]}{r}=1),0,'
                   f'IF(COUNTIF({C["重复键"]}${FIRST - 1}:{C["重复键"]}{r - 1},{C["重复键"]}{r})>0,1,0))')
        f["不适用加分项数"] = f'=IF({C["系数"]}{r}="",0,SUMPRODUCT(($E{r}:$O{r}="√")*(INDEX({T_BON},{match},0)=0)))'
        first_move = f'COUNTIFS($A${FIRST - 1}:$A{r - 1},$A{r},$B${FIRST - 1}:$B{r - 1},$B{r})>0'
        later = f'COUNTIFS($A{r + 1}:$A${LAST + 1},$A{r},$B{r + 1}:$B${LAST + 1},$B{r})<2'
        f["提示"] = (f'=IF($C{r}="","",TRIM('
                   f'IF(OR($A{r}="",$B{r}=""),"缺选手或轮次；","")'
                   f'&IF({C["系数"]}{r}="","动作名不在动作表中；","")'
                   f'&IF({C["超限"]}{r}=1,"超出每轮上限-不计分；","")'
                   f'&IF({C["未达标"]}{r}=1,"未达标-技术分按0计、系数不计入TC；","")'
                   f'&IF(AND({C["技术分平均"]}{r}="",{C["未达标"]}{r}=0),"缺技术分；","")'
                   f'&IF({C["不适用加分项数"]}{r}>0,"有该动作没有的加分项（不计）；","")'
                   f'&IF({C["同轮已给变体加分"]}{r}=1,"本轮已给过该动作的变体加分（不再给）；","")'
                   f'&IF({C["重复"]}{r}=1,"重复动作-扣编排分；","")'
                   f'&IF(AND(LEFT($C{r},6)="5.1.33",{first_move}),"Flat Stall to Infinity 必须是第一个动作（警告）；","")'
                   f'&IF(AND(OR({C["翻滚类"]}{r}=1,{C["翻身"]}{r}=1),{later}),"该动作不能作为最后两个动作（警告）；","")'
                   f'))')
        for h, formula in f.items():
            IN.cell(row=r, column=H[h], value=formula)
    style_range(IN, FIRST, LAST, 1, 21, "input")
    style_range(IN, FIRST, LAST, 16, 20, "input", "0.0")
    style_range(IN, FIRST, LAST, 22, 21 + len(helpers), "calc")
    style_range(IN, FIRST, LAST, H["提示"], H["提示"], "warn")
    style_range(IN, FIRST, LAST, H["技术分平均"], H["技术分平均"], "calc", "0.00")
    style_range(IN, FIRST, LAST, H["系数"], H["系数"], "calc", "0.00")
    style_range(IN, FIRST, LAST, H["计入T"], H["计入T"], "calc", "0.00")
    style_range(IN, FIRST, LAST, H["计入TC系数"], H["计入TC系数"], "calc", "0.00")
    style_range(IN, FIRST, LAST, H["实得加分"], H["实得加分"], "calc", "0.00%")
    style_range(IN, FIRST, LAST, H["表内加分%"], H["表内加分%"], "calc", "0.0%")
    add_list(IN, f"A{FIRST}:A{LAST}", f"{q(rank_title)}!$B${RK_FIRST}:$B${RK_LAST}", "从排名表的选手名单中选择")
    add_list(IN, f"B{FIRST}:B{LAST}", '"1,2,3"')
    add_list(IN, f"C{FIRST}:C{LAST}", T_NAME)
    add_list(IN, f"D{FIRST}:D{LAST}", '"左,右"')
    add_list(IN, f"E{FIRST}:O{LAST}", '"√"')
    add_score_dv(IN, f"P{FIRST}:T{LAST}")
    add_list(IN, f"U{FIRST}:U{LAST}", '"未达标"')
    IN.freeze_panes = f"E{FIRST}"

    # ---- 轮次表
    title_block(RD, "职业组 · 每轮成绩（编排分在这里录入）", [
        "黄底蓝字为录入列：裁判 1–5 编排分 C（只有平均分时填在裁判 1）；整轮处罚（危险飞行、备份伞）从下拉选择。其余自动计算。",
        "一轮得分 = (T × TC × 0.4 + C实得 × 0.4) × (1 + B)；本次着陆不计分（L = 0）。C实得 = C × (1 − 13% × 重复次数)。打开备份伞：只计技术部分 T × TC × 0.4。",
        "选手姓名来自「职业组_排名」B 列，每位选手占 3 行（第 1–3 轮）。"])
    hdr = [("选手", 14), ("轮次", 6), ("动作数", 7), ("计分动作数", 8), ("T 技术分", 9), ("TC 难度系数", 9), ("B 加分", 8),
           ("编排 裁判1", 8), ("编排 裁判2", 8), ("编排 裁判3", 8), ("编排 裁判4", 8), ("编排 裁判5", 8), ("C 编排平均", 8),
           ("重复次数", 7), ("C实得", 8), ("整轮处罚", 18), ("技术部分", 9), ("编排部分", 9), ("本轮得分", 10), ("提示", 30)]
    for j, (h, w) in enumerate(hdr):
        head(RD, 5, 1 + j, h, width=w, fill=(fill_head if 8 <= j + 1 <= 12 or j + 1 == 16 else fill_head2))
    RD.row_dimensions[5].height = 30
    crit = lambda r: f"{sIN}!$A${FIRST}:$A${LAST},$A{r},{sIN}!$B${FIRST}:$B${LAST},$B{r}"
    col_in = lambda h: f"{sIN}!${C[h]}${FIRST}:${C[h]}${LAST}"
    for i in range(N_PILOTS):
        for k in range(3):
            r = RD_FIRST + 3 * i + k
            rd_name_cells(RD, rank_title, r, i)
            RD.cell(row=r, column=2, value=k + 1)
            blank = f'$A{r}=""'
            RD.cell(row=r, column=3, value=f'=IF({blank},"",COUNTIFS({crit(r)},{sIN}!$C${FIRST}:$C${LAST},"<>"))')
            RD.cell(row=r, column=4, value=f'=IF({blank},"",COUNTIFS({crit(r)},{col_in("计分")},1))')
            RD.cell(row=r, column=5, value=f'=IF({blank},"",IF(D{r}=0,0,SUMIFS({col_in("计入T")},{crit(r)})/D{r}))')
            RD.cell(row=r, column=6, value=(f'=IF({blank},"",SUMPRODUCT(LARGE(({sIN}!$A${FIRST}:$A${LAST}=$A{r})*'
                                            f'({sIN}!$B${FIRST}:$B${LAST}=$B{r})*{col_in("计入TC系数")},{{1,2,3}}))/3)'))
            RD.cell(row=r, column=7, value=f'=IF({blank},"",SUMIFS({col_in("实得加分")},{crit(r)}))')
            RD.cell(row=r, column=13, value=f'=IF({blank},"",IF(COUNT(H{r}:L{r})=0,0,AVERAGE(H{r}:L{r})))')
            RD.cell(row=r, column=14, value=f'=IF({blank},"",SUMIFS({col_in("重复")},{crit(r)}))')
            RD.cell(row=r, column=15, value=f'=IF({blank},"",M{r}*MAX(0,1-{REP}*N{r}))')
            RD.cell(row=r, column=17, value=f'=IF({blank},"",E{r}*F{r}*{W_T})')
            RD.cell(row=r, column=18, value=f'=IF({blank},"",O{r}*{W_C})')
            zero, reserve = pen_formula("P", r)
            RD.cell(row=r, column=19, value=f'=IF({blank},"",IF({zero},0,IF({reserve},Q{r},(Q{r}+R{r})*(1+G{r}))))')
            RD.cell(row=r, column=20, value=(f'=IF(OR({blank},C{r}=0),"",TRIM(IF(COUNT(H{r}:L{r})=0,"缺编排分；","")'
                                             f'&IF(D{r}<3,"计分动作不足3个（TC缺的按0）；","")'
                                             f'&IF(COUNTIFS({crit(r)},{sIN}!${C["提示"]}${FIRST}:${C["提示"]}${LAST},"?*")>0,"录入表有提示，请查看；","")))'))
    end = RD_FIRST + 3 * N_PILOTS - 1
    style_range(RD, RD_FIRST, end, 1, 20, "calc")
    style_range(RD, RD_FIRST, end, 5, 6, "calc", "0.000")
    style_range(RD, RD_FIRST, end, 7, 7, "calc", "0.00%")
    style_range(RD, RD_FIRST, end, 8, 12, "input", "0.0")
    style_range(RD, RD_FIRST, end, 13, 13, "calc", "0.00")
    style_range(RD, RD_FIRST, end, 15, 15, "calc", "0.00")
    style_range(RD, RD_FIRST, end, 16, 16, "input")
    style_range(RD, RD_FIRST, end, 17, 18, "calc", "0.000")
    style_range(RD, RD_FIRST, end, 19, 19, "key", "0.000")
    style_range(RD, RD_FIRST, end, 20, 20, "warn")
    add_score_dv(RD, f"H{RD_FIRST}:L{end}")
    add_list(RD, f"P{RD_FIRST}:P{end}", PEN_LIST)
    RD.freeze_panes = f"C{RD_FIRST}"
    build_rank("职业组", RD.title, "S")
    return IN, RD


# ================================================================ 运动组
def build_sport():
    IN = wb.create_sheet("运动组_录入")
    RD = wb.create_sheet("运动组_轮次")
    rank_title = "运动组_排名"
    sIN = q(IN.title)
    T_NAME, T_COEF, T_TYPE = tab(TS, "A", NS), tab(TS, "B", NS), tab(TS, "D", NS)
    T_REP, T_TU = tab(TS, "E", NS), tab(TS, "F", NS)
    title_block(IN, "运动组 · 动作录入（每行一个动作，按飞行顺序录入）", [
        "黄底蓝字为录入列：选手、轮次、动作（下拉，含 3 个自选和「清单外动作」）、方向；裁判 1–5 技术分（只有平均分时填在裁判 1）；判定可选「未达标」或「违规变体」（都按 0 分计、系数不计入 TC）。",
        "灰底列自动计算，不要改。同一选手同一轮按飞行顺序录入：每轮第 1 个自选动作计分，之后的自选按清单外处理；翻滚类每轮超过 2 个的不计分。",
        "计分规则：T = 本轮全部计分动作技术分的平均；TC = 系数最高 3 个的平均（不足 3 个缺的按 0）；没有加分。清单外动作不计分，每个扣编排分 13%。"])
    cols = ["选手", "轮次", "动作", "方向", "裁判1", "裁判2", "裁判3", "裁判4", "裁判5", "判定"]
    widths = [14, 6, 34, 6, 7, 7, 7, 7, 7, 10]
    for j, (h, w) in enumerate(zip(cols, widths)):
        head(IN, 5, 1 + j, h, width=w)
    helpers = ["提示", "技术分平均", "系数", "计入T", "计入TC系数", "类型", "自选序号", "翻滚类", "超限",
               "清单外", "计分", "0分判定", "可重复", "重复键", "重复"]
    H = {h: 11 + k for k, h in enumerate(helpers)}
    C = {h: L(c) for h, c in H.items()}
    hw = {"提示": 34, "重复键": 22}
    for h, c in H.items():
        head(IN, 5, c, h, width=hw.get(h, 8), fill=fill_head2)
    IN.row_dimensions[5].height = 30

    def pr(c, r):
        return f"$A${FIRST}:$A{r},$A{r},$B${FIRST}:$B{r},$B{r},${c}${FIRST}:${c}{r}"

    for r in range(FIRST, LAST + 1):
        match = f"MATCH($C{r},{T_NAME},0)"
        f = {}
        f["类型"] = f'=IF($C{r}="","",IFERROR(INDEX({T_TYPE},{match}),"无效"))'
        f["系数"] = f'=IF(OR({C["类型"]}{r}="",{C["类型"]}{r}="无效",{C["类型"]}{r}="清单外"),"",INDEX({T_COEF},{match}))'
        f["技术分平均"] = f'=IF(COUNT($E{r}:$I{r})=0,"",AVERAGE($E{r}:$I{r}))'
        f["自选序号"] = f'=IF({C["类型"]}{r}="自选",COUNTIFS({pr(C["类型"], r)},"自选"),0)'
        f["翻滚类"] = f'=IF({C["系数"]}{r}="",0,IF(INDEX({T_TU},{match})="是",1,0))'
        f["清单外"] = f'=IF($C{r}="",0,IF(OR({C["类型"]}{r}="清单外",AND({C["类型"]}{r}="自选",{C["自选序号"]}{r}>1)),1,0))'
        f["超限"] = f'=IF(AND({C["翻滚类"]}{r}=1,COUNTIFS({pr(C["翻滚类"], r)},1)>2),1,0)'
        f["计分"] = f'=IF(OR($A{r}="",$B{r}="",{C["系数"]}{r}="",{C["清单外"]}{r}=1,{C["超限"]}{r}=1),0,1)'
        f["0分判定"] = f'=IF(OR($J{r}="未达标",$J{r}="违规变体"),1,0)'
        f["计入T"] = f'=IF({C["计分"]}{r}=1,IF(OR({C["0分判定"]}{r}=1,{C["技术分平均"]}{r}=""),0,{C["技术分平均"]}{r}),0)'
        f["计入TC系数"] = f'=IF(AND({C["计分"]}{r}=1,{C["0分判定"]}{r}=0),{C["系数"]}{r},0)'
        f["可重复"] = f'=IF({C["系数"]}{r}="",0,IF(INDEX({T_REP},{match})="是",1,0))'
        f["重复键"] = f'=IF(OR($A{r}="",{C["系数"]}{r}="",{C["清单外"]}{r}=1),"",$A{r}&"|"&IF($B{r}=3,"G2","G1")&"|"&$C{r}&"|"&$D{r})'
        f["重复"] = (f'=IF(OR({C["重复键"]}{r}="",{C["可重复"]}{r}=1),0,'
                   f'IF(COUNTIF({C["重复键"]}${FIRST - 1}:{C["重复键"]}{r - 1},{C["重复键"]}{r})>0,1,0))')
        later = f'COUNTIFS($A{r + 1}:$A${LAST + 1},$A{r},$B{r + 1}:$B${LAST + 1},$B{r})<2'
        f["提示"] = (f'=IF($C{r}="","",TRIM('
                   f'IF(OR($A{r}="",$B{r}=""),"缺选手或轮次；","")'
                   f'&IF({C["类型"]}{r}="无效","动作名不在动作表中；","")'
                   f'&IF({C["类型"]}{r}="清单外","清单外动作-不计分，扣编排分；","")'
                   f'&IF(AND({C["类型"]}{r}="自选",{C["自选序号"]}{r}>1),"本轮第2个自选-按清单外处理；","")'
                   f'&IF({C["超限"]}{r}=1,"翻滚类超过2个-不计分；","")'
                   f'&IF($J{r}="未达标","未达标-按0分计、系数不计入TC；","")'
                   f'&IF($J{r}="违规变体","违规变体-按0分计，另加警告；","")'
                   f'&IF(AND({C["技术分平均"]}{r}="",{C["0分判定"]}{r}=0,{C["计分"]}{r}=1),"缺技术分；","")'
                   f'&IF({C["重复"]}{r}=1,"重复动作-扣编排分；","")'
                   f'&IF(AND({C["翻滚类"]}{r}=1,{later}),"翻滚类不能作为最后两个动作（警告）；","")'
                   f'))')
        for h, formula in f.items():
            IN.cell(row=r, column=H[h], value=formula)
    style_range(IN, FIRST, LAST, 1, 10, "input")
    style_range(IN, FIRST, LAST, 5, 9, "input", "0.0")
    style_range(IN, FIRST, LAST, 11, 10 + len(helpers), "calc")
    style_range(IN, FIRST, LAST, H["提示"], H["提示"], "warn")
    for h in ("技术分平均", "系数", "计入T", "计入TC系数"):
        style_range(IN, FIRST, LAST, H[h], H[h], "calc", "0.00")
    add_list(IN, f"A{FIRST}:A{LAST}", f"{q(rank_title)}!$B${RK_FIRST}:$B${RK_LAST}", "从排名表的选手名单中选择")
    add_list(IN, f"B{FIRST}:B{LAST}", '"1,2,3"')
    add_list(IN, f"C{FIRST}:C{LAST}", T_NAME)
    add_list(IN, f"D{FIRST}:D{LAST}", '"左,右"')
    add_score_dv(IN, f"E{FIRST}:I{LAST}")
    add_list(IN, f"J{FIRST}:J{LAST}", '"未达标,违规变体"')
    IN.freeze_panes = f"E{FIRST}"

    title_block(RD, "运动组 · 每轮成绩（编排分在这里录入）", [
        "黄底蓝字为录入列：裁判 1–5 编排分 C（只有平均分时填在裁判 1）；整轮处罚从下拉选择。其余自动计算。",
        "一轮得分 = T × TC × 0.4 + C实得 × 0.4；本次着陆不计分（L = 0）。C实得 = C × (1 − 13% × (重复次数 + 清单外动作数))。打开备份伞：只计技术部分。",
        "选手姓名来自「运动组_排名」B 列，每位选手占 3 行（第 1–3 轮）。"])
    hdr = [("选手", 14), ("轮次", 6), ("动作数", 7), ("计分动作数", 8), ("T 技术分", 9), ("TC 难度系数", 9),
           ("编排 裁判1", 8), ("编排 裁判2", 8), ("编排 裁判3", 8), ("编排 裁判4", 8), ("编排 裁判5", 8), ("C 编排平均", 8),
           ("重复次数", 7), ("清单外动作数", 8), ("C实得", 8), ("整轮处罚", 18), ("技术部分", 9), ("编排部分", 9), ("本轮得分", 10), ("提示", 30)]
    for j, (h, w) in enumerate(hdr):
        head(RD, 5, 1 + j, h, width=w, fill=(fill_head if 7 <= j + 1 <= 11 or j + 1 == 16 else fill_head2))
    RD.row_dimensions[5].height = 30
    crit = lambda r: f"{sIN}!$A${FIRST}:$A${LAST},$A{r},{sIN}!$B${FIRST}:$B${LAST},$B{r}"
    col_in = lambda h: f"{sIN}!${C[h]}${FIRST}:${C[h]}${LAST}"
    for i in range(N_PILOTS):
        for k in range(3):
            r = RD_FIRST + 3 * i + k
            rd_name_cells(RD, rank_title, r, i)
            RD.cell(row=r, column=2, value=k + 1)
            blank = f'$A{r}=""'
            RD.cell(row=r, column=3, value=f'=IF({blank},"",COUNTIFS({crit(r)},{sIN}!$C${FIRST}:$C${LAST},"<>"))')
            RD.cell(row=r, column=4, value=f'=IF({blank},"",COUNTIFS({crit(r)},{col_in("计分")},1))')
            RD.cell(row=r, column=5, value=f'=IF({blank},"",IF(D{r}=0,0,SUMIFS({col_in("计入T")},{crit(r)})/D{r}))')
            RD.cell(row=r, column=6, value=(f'=IF({blank},"",SUMPRODUCT(LARGE(({sIN}!$A${FIRST}:$A${LAST}=$A{r})*'
                                            f'({sIN}!$B${FIRST}:$B${LAST}=$B{r})*{col_in("计入TC系数")},{{1,2,3}}))/3)'))
            RD.cell(row=r, column=12, value=f'=IF({blank},"",IF(COUNT(G{r}:K{r})=0,0,AVERAGE(G{r}:K{r})))')
            RD.cell(row=r, column=13, value=f'=IF({blank},"",SUMIFS({col_in("重复")},{crit(r)}))')
            RD.cell(row=r, column=14, value=f'=IF({blank},"",SUMIFS({col_in("清单外")},{crit(r)}))')
            RD.cell(row=r, column=15, value=f'=IF({blank},"",L{r}*MAX(0,1-{REP}*(M{r}+N{r})))')
            RD.cell(row=r, column=17, value=f'=IF({blank},"",E{r}*F{r}*{W_T})')
            RD.cell(row=r, column=18, value=f'=IF({blank},"",O{r}*{W_C})')
            zero, reserve = pen_formula("P", r)
            RD.cell(row=r, column=19, value=f'=IF({blank},"",IF({zero},0,IF({reserve},Q{r},Q{r}+R{r})))')
            RD.cell(row=r, column=20, value=(f'=IF(OR({blank},C{r}=0),"",TRIM(IF(COUNT(G{r}:K{r})=0,"缺编排分；","")'
                                             f'&IF(D{r}<3,"计分动作不足3个（TC缺的按0）；","")'
                                             f'&IF(COUNTIFS({crit(r)},{sIN}!${C["提示"]}${FIRST}:${C["提示"]}${LAST},"?*")>0,"录入表有提示，请查看；","")))'))
    end = RD_FIRST + 3 * N_PILOTS - 1
    style_range(RD, RD_FIRST, end, 1, 20, "calc")
    style_range(RD, RD_FIRST, end, 5, 6, "calc", "0.000")
    style_range(RD, RD_FIRST, end, 7, 11, "input", "0.0")
    style_range(RD, RD_FIRST, end, 12, 12, "calc", "0.00")
    style_range(RD, RD_FIRST, end, 15, 15, "calc", "0.00")
    style_range(RD, RD_FIRST, end, 16, 16, "input")
    style_range(RD, RD_FIRST, end, 17, 18, "calc", "0.000")
    style_range(RD, RD_FIRST, end, 19, 19, "key", "0.000")
    style_range(RD, RD_FIRST, end, 20, 20, "warn")
    add_score_dv(RD, f"G{RD_FIRST}:K{end}")
    add_list(RD, f"P{RD_FIRST}:P{end}", PEN_LIST)
    RD.freeze_panes = f"C{RD_FIRST}"
    build_rank("运动组", RD.title, "S")
    return IN, RD


# ================================================================ 新锐组
def build_novice():
    IN = wb.create_sheet("新锐组_录入")
    RD = wb.create_sheet("新锐组_轮次")
    rank_title = "新锐组_排名"
    sIN = q(IN.title)
    T_NAME, T_LR, T_TYPE = tab(TN, "A", NN), tab(TN, "C", NN), tab(TN, "D", NN)
    title_block(IN, "新锐组 · 动作录入（每行一个动作，按飞行顺序录入）", [
        "黄底蓝字为录入列：选手、轮次、动作（下拉）、方向（分左右的动作必填）；裁判 1–5 技术分（只有平均分时填在裁判 1）；没达到最低要求选「未达标」，故意做变体选「违规变体」（都按 0 分）。",
        "灰底列自动计算，不要改。同一动作同一方向每轮只计第一次；不分左右的动作和自选不对称 SAT 每轮只计第一次；清单外动作不计分（另加警告，需手动处理）。",
        "计分规则：一轮得分 = 技术分最高的 2 个不同动作的平均；同一动作左右都做的取高的一边；不足 2 个缺的按 0。没有编排分和着陆分。"])
    cols = ["选手", "轮次", "动作", "方向", "裁判1", "裁判2", "裁判3", "裁判4", "裁判5", "判定"]
    widths = [14, 6, 36, 6, 7, 7, 7, 7, 7, 10]
    for j, (h, w) in enumerate(zip(cols, widths)):
        head(IN, 5, 1 + j, h, width=w)
    helpers = ["提示", "技术分平均", "计分值", "类型", "分左右", "计分键", "本轮首次"]
    H = {h: 11 + k for k, h in enumerate(helpers)}
    C = {h: L(c) for h, c in H.items()}
    hw = {"提示": 36, "计分键": 24}
    for h, c in H.items():
        head(IN, 5, c, h, width=hw.get(h, 8), fill=fill_head2)
    IN.row_dimensions[5].height = 30
    for r in range(FIRST, LAST + 1):
        match = f"MATCH($C{r},{T_NAME},0)"
        f = {}
        f["类型"] = f'=IF($C{r}="","",IFERROR(INDEX({T_TYPE},{match}),"无效"))'
        f["分左右"] = f'=IF(OR({C["类型"]}{r}="",{C["类型"]}{r}="无效"),0,IF(INDEX({T_LR},{match})="是",1,0))'
        f["技术分平均"] = f'=IF(COUNT($E{r}:$I{r})=0,"",AVERAGE($E{r}:$I{r}))'
        f["计分键"] = (f'=IF(OR($A{r}="",$B{r}="",{C["类型"]}{r}="",{C["类型"]}{r}="无效",{C["类型"]}{r}="清单外"),"",'
                    f'$A{r}&"|"&$B{r}&"|"&$C{r}&"|"&IF({C["分左右"]}{r}=1,$D{r},""))')
        f["本轮首次"] = f'=IF({C["计分键"]}{r}="",0,IF(COUNTIF({C["计分键"]}${FIRST - 1}:{C["计分键"]}{r - 1},{C["计分键"]}{r})=0,1,0))'
        f["计分值"] = f'=IF({C["本轮首次"]}{r}=1,IF(OR($J{r}<>"",{C["技术分平均"]}{r}=""),0,{C["技术分平均"]}{r}),0)'
        f["提示"] = (f'=IF($C{r}="","",TRIM('
                   f'IF(OR($A{r}="",$B{r}=""),"缺选手或轮次；","")'
                   f'&IF({C["类型"]}{r}="无效","动作名不在动作表中；","")'
                   f'&IF({C["类型"]}{r}="清单外","清单外动作-不计分，另加警告；","")'
                   f'&IF(AND({C["分左右"]}{r}=1,$D{r}=""),"缺方向；","")'
                   f'&IF(AND({C["计分键"]}{r}<>"",{C["本轮首次"]}{r}=0),"本轮已做过（同一方向/自选只计1次）-不计分；","")'
                   f'&IF($J{r}="未达标","未达标-按0分计；","")'
                   f'&IF($J{r}="违规变体","违规变体-按0分计，另加警告；","")'
                   f'&IF(AND({C["技术分平均"]}{r}="",$J{r}="",{C["本轮首次"]}{r}=1),"缺技术分；","")'
                   f'))')
        for h, formula in f.items():
            IN.cell(row=r, column=H[h], value=formula)
    style_range(IN, FIRST, LAST, 1, 10, "input")
    style_range(IN, FIRST, LAST, 5, 9, "input", "0.0")
    style_range(IN, FIRST, LAST, 11, 10 + len(helpers), "calc")
    style_range(IN, FIRST, LAST, H["提示"], H["提示"], "warn")
    for h in ("技术分平均", "计分值"):
        style_range(IN, FIRST, LAST, H[h], H[h], "calc", "0.00")
    add_list(IN, f"A{FIRST}:A{LAST}", f"{q(rank_title)}!$B${RK_FIRST}:$B${RK_LAST}", "从排名表的选手名单中选择")
    add_list(IN, f"B{FIRST}:B{LAST}", '"1,2,3"')
    add_list(IN, f"C{FIRST}:C{LAST}", T_NAME)
    add_list(IN, f"D{FIRST}:D{LAST}", '"左,右"')
    add_score_dv(IN, f"E{FIRST}:I{LAST}")
    add_list(IN, f"J{FIRST}:J{LAST}", '"未达标,违规变体"')
    IN.freeze_panes = f"E{FIRST}"

    title_block(RD, "新锐组 · 每轮成绩（全部自动计算，只需选择整轮处罚）", [
        "D–J 列是每个动作本轮的最好技术分（左右都做取高的一边）；一轮得分 = 最高两个的平均。本次着陆不计分。",
        "整轮处罚：危险飞行或该开备份伞未开，本轮 0 分；打开备份伞只计已完成动作的技术分（新锐组本来只看技术分，得分不变）。",
        "选手姓名来自「新锐组_排名」B 列，每位选手占 3 行（第 1–3 轮）。"])
    mv = [f"{no} {name}" for no, name, *_ in NOVICE]
    hdr = [("选手", 14), ("轮次", 6), ("动作数", 7)] + [(m, 11) for m in mv] + \
          [("最高", 8), ("第二高", 8), ("计分动作数", 8), ("清单外动作数", 8), ("整轮处罚", 18), ("本轮得分", 10), ("提示", 30)]
    for j, (h, w) in enumerate(hdr):
        head(RD, 5, 1 + j, h, width=w, fill=(fill_head if j + 1 == 15 else fill_head2))
    RD.row_dimensions[5].height = 58
    crit = lambda r: f"{sIN}!$A${FIRST}:$A${LAST},$A{r},{sIN}!$B${FIRST}:$B${LAST},$B{r}"
    col_in = lambda h: f"{sIN}!${C[h]}${FIRST}:${C[h]}${LAST}"
    for i in range(N_PILOTS):
        for k in range(3):
            r = RD_FIRST + 3 * i + k
            rd_name_cells(RD, rank_title, r, i)
            RD.cell(row=r, column=2, value=k + 1)
            blank = f'$A{r}=""'
            RD.cell(row=r, column=3, value=f'=IF({blank},"",COUNTIFS({crit(r)},{sIN}!$C${FIRST}:$C${LAST},"<>"))')
            for m in range(7):
                hc = f"{L(4 + m)}$5"
                RD.cell(row=r, column=4 + m,
                        value=(f'=IF({blank},"",SUMPRODUCT(MAX(({sIN}!$A${FIRST}:$A${LAST}=$A{r})*({sIN}!$B${FIRST}:$B${LAST}=$B{r})*'
                               f'({sIN}!$C${FIRST}:$C${LAST}={hc})*{col_in("计分值")})))'))
            RD.cell(row=r, column=11, value=f'=IF({blank},"",LARGE(D{r}:J{r},1))')
            RD.cell(row=r, column=12, value=f'=IF({blank},"",LARGE(D{r}:J{r},2))')
            RD.cell(row=r, column=13, value=f'=IF({blank},"",COUNTIF(D{r}:J{r},">0"))')
            RD.cell(row=r, column=14, value=f'=IF({blank},"",COUNTIFS({crit(r)},{col_in("类型")},"清单外"))')
            zero, _ = pen_formula("O", r)
            RD.cell(row=r, column=16, value=f'=IF({blank},"",IF({zero},0,(K{r}+L{r})/2))')
            RD.cell(row=r, column=17, value=(f'=IF(OR({blank},C{r}=0),"",TRIM(IF(M{r}<2,"不同计分动作不足2个（缺的按0）；","")'
                                             f'&IF(N{r}>0,"有清单外动作：另加警告；","")'
                                             f'&IF(COUNTIFS({crit(r)},{sIN}!${C["提示"]}${FIRST}:${C["提示"]}${LAST},"?*")>0,"录入表有提示，请查看；","")))'))
    end = RD_FIRST + 3 * N_PILOTS - 1
    style_range(RD, RD_FIRST, end, 1, 17, "calc")
    style_range(RD, RD_FIRST, end, 4, 12, "calc", "0.00")
    style_range(RD, RD_FIRST, end, 15, 15, "input")
    style_range(RD, RD_FIRST, end, 16, 16, "key", "0.000")
    style_range(RD, RD_FIRST, end, 17, 17, "warn")
    add_list(RD, f"O{RD_FIRST}:O{end}", PEN_LIST)
    RD.freeze_panes = f"C{RD_FIRST}"
    build_rank("新锐组", RD.title, "P")
    return IN, RD


PRO_IN, PRO_RD = build_pro()
SPO_IN, SPO_RD = build_sport()
NOV_IN, NOV_RD = build_novice()

# ---------------------------------------------------------------- 使用说明
G = wb.create_sheet("使用说明", 0)
G.column_dimensions["A"].width = 4
G.column_dimensions["B"].width = 120
lines = [
    ("title", "滑翔伞特技比赛 · 计分表（四川站，按 2026-12-05 规则）"),
    ("h", "颜色说明"),
    ("input", "黄底蓝字 = 需要录入的格子（下拉选择或填数字）"),
    ("calc", "灰底黑字 = 公式自动计算，不要修改；红字为提示信息"),
    ("key", "绿底粗体 = 关键结果（本轮得分、总分、名次）"),
    ("h", "使用步骤（三个组别相同）"),
    ("t", "1. 在「××组_排名」的 B 列填写选手名单。名单会自动带到「××组_轮次」，并作为录入表「选手」列的下拉选项。"),
    ("t", "2. 每飞完一轮，在「××组_录入」逐行录入动作：选手、轮次、动作（下拉）、方向、裁判技术分。同一选手同一轮的动作按飞行顺序录入（不需要连续，但先后顺序要对）。"),
    ("t", "   裁判 1–5 列：每位裁判的技术分分别填写，表格自动求平均（空格不计）；如果只拿到平均分，填在「裁判1」即可。"),
    ("t", "   职业组：加分变体（组带交叉、反向、翻身等）在对应列打「√」，加分百分比按「动作表_职业」自动查表。"),
    ("t", "   没达到最低完成标准的动作：判定选「未达标」（技术分按 0 计入平均，系数不计入 TC）。运动组、新锐组故意做变体选「违规变体」。"),
    ("t", "3. 在「××组_轮次」录入编排分（职业组、运动组；新锐组没有编排分），有危险飞行、备份伞等情况在「整轮处罚」选择。"),
    ("t", "4. 「××组_排名」自动算出各轮得分、总分、名次和奖金；右侧「成绩公告」已按名次排好，可直接打印或截图公布。警告扣分在排名表 D 列填写整场累计数。"),
    ("t", "5. 每张录入表的「提示」列会标出：超限不计分、未达标、重复动作（扣编排分）、不适用的加分项、清单外动作、顺序警告等。提示里写「警告」的需要裁判手动处理（在排名表填扣分）。"),
    ("h", "已按规则自动计算的内容"),
    ("t", "职业组：T = 全部计分动作技术分平均（未达标按 0）；TC = 系数最高 3 个的平均（≥1.95 最多 2 个）；B = Σ 加分% × 技术分 ÷ 10；一轮得分 = (T×TC×0.4 + C×0.4)×(1+B)。"),
    ("t", "        每轮上限超出的按顺序不计分：≥1.95 系数 2 个、组带交叉 5 个、反向 3 个、翻身 2 个、失速接无限类 1 个、翻滚/无限/节奏类 2 个。可重复动作（倒飞、摆荡、失速）的变体加分每轮只给一次。"),
    ("t", "运动组：T = 全部计分动作技术分平均；TC = 系数最高 3 个的平均（不足 3 个缺的按 0）；一轮得分 = T×TC×0.4 + C×0.4。每轮第 1 个自选计分，之后的自选和清单外动作不计分、每个扣编排分 13%；翻滚类每轮最多 2 个。"),
    ("t", "新锐组：一轮得分 = 技术分最高 2 个不同动作的平均；同一动作左右取高；同一方向（或不分左右的动作、自选）每轮只计第一次。"),
    ("t", "重复动作（职业组、运动组）：第 1、2 轮为一组，第 3 轮单独一组；同一动作同一方向再做一次（含同一轮内）扣编排分 13%。组带交叉/翻身版算同一动作，反向版算另一个动作；倒飞、摆荡、失速可重复不扣分。"),
    ("t", "着陆：本次为陆地降落，所有组别着陆不计分（L = 0），表格不录入着陆分。"),
    ("t", "排名：总分 = 三轮得分之和 − 警告扣分；同分比单轮最高分，再比第二高；仍相同名次并列，奖金按所占名次相加后平分。"),
    ("h", "需要裁判手动处理的（表格只提示，不自动扣分）"),
    ("t", "• 所有警告扣分（顺序违规、清单外动作的警告、违规变体的警告、纪律警告等）：在排名表 D 列填累计扣分。取消资格在排名表 C 列填「是」。"),
    ("t", "• 职业组同一动作互斥的加分项（如 Twisted 与 Hardcore）：「动作表_职业」备注列有说明，表格不检查，请不要同时勾选互斥项。"),
    ("t", "• 职业组翻身动作需起飞前报告、X-Chopper/Misty to Tumbling 不能与失速接无限类同轮等规定：表格不检查。"),
    ("h", "表格自行确定的处理方式（规则没写明，如需改动请告知）"),
    ("t", "• 超出每轮上限的动作：该动作整个不计分（不进技术分平均、不计系数、不给加分），仍计入上限计数。"),
    ("t", "• 职业组计分动作不足 3 个时，TC 缺的按 0 计（与运动组规定一致；FAI 未写明）。"),
    ("t", "• 打开备份伞：职业组、运动组只计技术部分 T×TC×0.4（不乘加分），编排为 0。"),
    ("t", "• 重复扣分按 C × (1 − 13% × 次数) 计算，最低为 0。"),
    ("h", "容量"),
    ("t", f"每组最多 {N_PILOTS} 名选手；每张录入表 {LAST - FIRST + 1} 行。"),
]
r = 2
for kind, text in lines:
    c = G.cell(row=r, column=2, value=text)
    if kind == "title":
        c.font = f_title
    elif kind == "h":
        c.font = Font(name=FONT, size=11, bold=True, color="1F3A5F")
        r += 0
    elif kind in ("input", "calc", "key"):
        c.font = {"input": f_input, "calc": f_norm, "key": f_bold}[kind]
        c.fill = {"input": fill_input, "calc": fill_calc, "key": fill_key}[kind]
        c.border = border
    else:
        c.font = f_norm
    c.alignment = Alignment(wrap_text=True, vertical="center")
    r += 1 if kind != "h" else 1
    if kind == "h":
        G.row_dimensions[r - 1].height = 22

# ---------------------------------------------------------------- 示例数据
if EXAMPLE:
    def put_rank(group, names):
        ws = wb[f"{group}_排名"]
        for i, n in enumerate(names):
            ws.cell(row=RK_FIRST + i, column=2, value=n)

    def put_rows(ws, rows, ncols):
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                if v not in (None, ""):
                    ws.cell(row=FIRST + i, column=1 + j, value=v)

    pro = lambda no: next(f"{a} {b}" for a, b, *_ in PRO if a == no)
    spo = lambda no: next(f"{a} {b}" for a, b, *_ in SPORT if a == no)
    nov = lambda no: next(f"{a} {b}" for a, b, *_ in NOVICE if a == no)

    def bon(*keys):
        return ["√" if k in keys else None for k in BK]

    put_rank("职业组", ["示例A", "示例B"])
    pr_rows = [
        # 选手 轮次 动作 方向 + 11加分 + 5裁判 + 判定
        ["示例A", 1, pro("5.1.27"), "左"] + bon("T") + [8.0, 7.5, 8.5, None, None, None],
        ["示例A", 1, pro("5.1.38"), "右"] + bon() + [7.0, None, None, None, None, None],
        ["示例A", 1, pro("5.1.12"), "右"] + bon("T", "TE") + [8.0, 8.0, 8.0, None, None, None],
        ["示例A", 1, pro("5.1.33"), "左"] + bon() + [6.0, None, None, None, None, None],
        ["示例A", 1, pro("5.1.2"), "左"] + bon() + [9.0, None, None, None, None, None],
        ["示例B", 1, pro("5.1.22"), "左"] + bon("R") + [7.0, None, None, None, None, None],
        ["示例B", 1, pro("5.1.19"), "右"] + bon() + [6.0, None, None, None, None, "未达标"],
        ["示例B", 1, pro("5.1.4"), ""] + bon("T") + [8.0, None, None, None, None, None],
        ["示例A", 2, pro("5.1.27"), "左"] + bon() + [8.0, None, None, None, None, None],
        ["示例A", 2, pro("5.1.26"), "右"] + bon() + [7.0, None, None, None, None, None],
    ]
    put_rows(PRO_IN, pr_rows, 21)
    # 编排分：示例A 第1轮 7.0/7.5/6.5，第2轮 7；示例B 第1轮 6
    PRO_RD["H6"], PRO_RD["I6"], PRO_RD["J6"] = 7.0, 7.5, 6.5
    PRO_RD["H7"] = 7.0
    PRO_RD["H9"] = 6.0

    put_rank("运动组", ["示例C", "示例D"])
    sp_rows = [
        ["示例C", 1, spo("5.1.27"), "左", 7.0],
        ["示例C", 1, spo("5.1.14"), "右", 8.0],
        ["示例C", 1, spo("5.1.24"), "左", 6.0],
        ["示例C", 1, spo("5.1.12"), "左", 7.5],
        ["示例C", 1, OFFLIST, "", 5.0],
        ["示例C", 1, spo("5.1.12"), "左", 7.0],
        ["示例D", 1, spo("5.1.17"), "左", 7.0],
        ["示例D", 1, spo("5.1.18"), "右", 6.0],
        ["示例D", 1, spo("5.1.23"), "左", 8.0],
        ["示例D", 1, spo("5.1.8"), "右", 6.5, None, None, None, None, "未达标"],
    ]
    put_rows(SPO_IN, sp_rows, 10)
    SPO_RD["G6"] = 7.0
    SPO_RD["G9"] = 6.0

    put_rank("新锐组", ["示例E", "示例F"])
    nv_rows = [
        ["示例E", 1, nov("5.1.2"), "左", 8.0],
        ["示例E", 1, nov("5.1.4"), "", 7.5],
        ["示例E", 1, nov("5.1.1"), "", 9.0, None, None, None, None, "未达标"],
        ["示例F", 1, nov("5.1.2"), "左", 9.0],
        ["示例F", 1, nov("5.1.2"), "右", 9.0],
        ["示例F", 1, nov("5.1.5"), "左", 7.0],
        ["示例F", 1, nov("5.1.2"), "左", 9.5],
    ]
    put_rows(NOV_IN, nv_rows, 10)

# 低层辅助列折叠（点列标上方的「+」可展开）
def fold(ws, first_col, last_col):
    ws.column_dimensions.group(L(first_col), L(last_col), hidden=True, outline_level=1)
fold(PRO_IN, 28, 42)   # 交叉类 … 不适用加分项数
fold(SPO_IN, 16, 25)   # 类型 … 重复
fold(NOV_IN, 14, 17)   # 类型 … 本轮首次

order = ["使用说明", "参数",
         "职业组_录入", "职业组_轮次", "职业组_排名",
         "运动组_录入", "运动组_轮次", "运动组_排名",
         "新锐组_录入", "新锐组_轮次", "新锐组_排名",
         "动作表_职业", "动作表_运动", "动作表_新锐"]
wb._sheets = [wb[n] for n in order]
wb.active = 0
for tabname, color in [("职业组", "1565C0"), ("运动组", "2E7D32"), ("新锐组", "D35400")]:
    for suf in ("_录入", "_轮次", "_排名"):
        wb[tabname + suf].sheet_properties.tabColor = color

wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("saved", OUT)
