#!/usr/bin/env python3
"""Build services-projects-erp.xlsx — ProjectLedger SAMPLE workbook.

Standalone (openpyxl only). Usage:
    python3 build_workbook.py            # writes services-projects-erp.xlsx beside it
    python3 build_workbook.py out.xlsx   # optional output path

All data is fictional SAMPLE. Seed dates are relative to the build date so
AR aging stays alive. Yellow = input, blue = formula. No macros, no
external links. Arabic RTL, A4 landscape print setup.
"""
import sys
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

TODAY = date.today()


def off(days):
    return TODAY + timedelta(days=days)


# code,name,client,type,status,contract,rate,retainer,applied,direct,
# billableHours,nonBillableHours,costRate,startOff,endOff  (mirrors index.html seed)
RAW_PROJECTS = [
    ("P01", "إعادة هيكلة التقارير المالية", "شركة الأفق للتجارة (SAMPLE)", "استشارات", "جارٍ", 180000, 850, 40000, 25000, 6000, 140, 22, 430, -120, 45),
    ("P02", "نظام متابعة مبيعات Excel", "متاجر النور (SAMPLE)", "تنفيذ", "جارٍ", 95000, 650, 20000, 20000, 3000, 130, 18, 470, -100, 20),
    ("P03", "دعم محاسبي شهري", "مطاعم البستان (SAMPLE)", "دعم شهري", "جارٍ", 144000, 600, 24000, 12000, 0, 160, 15, 320, -150, 60),
    ("P04", "تدريب فريق على Excel", "أكاديمية المهارة (SAMPLE)", "تدريب", "مكتمل", 48000, 750, 0, 0, 2000, 64, 8, 380, -90, -20),
    ("P05", "دراسة جدوى فرع جديد", "شركة الأفق للتجارة (SAMPLE)", "استشارات", "جارٍ", 120000, 900, 30000, 10000, 8000, 95, 18, 380, -70, 35),
    ("P06", "لوحة مؤشرات تشغيل", "لوجستيات السريع (SAMPLE)", "تنفيذ", "متوقف", 78000, 700, 15000, 15000, 4500, 70, 25, 520, -110, -5),
    ("P07", "مراجعة دورة التحصيل", "متاجر النور (SAMPLE)", "استشارات", "مكتمل", 65000, 800, 0, 0, 1500, 80, 11, 430, -130, -30),
    ("P08", "إعداد موازنات الأقسام", "مجموعة الريان (SAMPLE)", "تنفيذ", "جارٍ", 110000, 680, 25000, 5000, 3500, 90, 16, 300, -85, 40),
    ("P09", "دعم إقفال ربع سنوي", "مجموعة الريان (SAMPLE)", "دعم شهري", "جارٍ", 96000, 720, 16000, 16000, 1000, 110, 13, 390, -95, 50),
    ("P10", "تصميم نماذج فواتير وتقارير", "استوديو لون (SAMPLE)", "تصميم", "مقترح", 35000, 550, 0, 0, 0, 0, 10, 300, -10, 55),
    ("P11", "تحليل ربحية منتجات", "مصانع الدلتا (SAMPLE)", "استشارات", "جارٍ", 135000, 880, 35000, 20000, 9000, 105, 20, 470, -115, 30),
    ("P12", "أتمتة تقارير مخزون", "لوجستيات السريع (SAMPLE)", "تنفيذ", "مكتمل", 88000, 660, 10000, 10000, 2800, 125, 15, 350, -140, -15),
]
TASKS = ["تحليل ومراجعة بيانات", "بناء نموذج Excel", "اجتماع متابعة مع العميل",
         "مراجعة وتسوية أرصدة", "إعداد تقرير وتوصيات", "تدريب وتسليم"]
ROLES = ["قائد مشروع", "محاسب", "محلل", "مصمم نماذج"]
# number,projectIdx,issueOff,dueOff,amount,collected
RAW_INVOICES = [
    ("INV-1001", 0, -75, -45, 55000, 55000), ("INV-1002", 0, -42, -12, 40000, 15000),
    ("INV-1003", 1, -125, -95, 35000, 20000), ("INV-1004", 1, -75, -45, 25000, 0),
    ("INV-1005", 2, -90, -60, 24000, 24000), ("INV-1006", 2, -60, -30, 24000, 24000),
    ("INV-1007", 2, -25, 5, 24000, 10000),
    ("INV-1008", 3, -35, -5, 48000, 48000),
    ("INV-1009", 4, -18, 12, 55000, 30000),
    ("INV-1010", 5, -65, -35, 45000, 45000),
    ("INV-1011", 6, -45, -15, 65000, 65000),
    ("INV-1012", 7, -105, -75, 40000, 0),
    ("INV-1013", 8, -62, -32, 32000, 32000), ("INV-1014", 8, -38, -8, 32000, 20000),
    ("INV-1015", 10, -80, -50, 40000, 40000), ("INV-1016", 10, -140, -110, 30000, 5000),
    ("INV-1017", 11, -70, -40, 44000, 44000), ("INV-1018", 11, -40, -10, 44000, 44000),
]


def seed_time_entries():
    entries, seq = [], 1
    for i, r in enumerate(RAW_PROJECTS):
        bh, nb = r[10], r[11]
        if bh > 0:
            a, b = round(bh * 0.45), round(bh * 0.35)
            for j, h in enumerate([a, b, bh - a - b]):
                entries.append((f"TE-{seq:03d}", r[0], off(-70 + j * 28 + i % 9),
                                TASKS[(i + j) % len(TASKS)], ROLES[(i + j) % len(ROLES)],
                                h, "نعم", r[6], r[12]))
                seq += 1
        if nb > 0:
            entries.append((f"TE-{seq:03d}", r[0], off(-40 + i % 7),
                            "تنسيق داخلي ومراجعة جودة", ROLES[i % len(ROLES)],
                            nb, "لا", r[6], r[12]))
            seq += 1
    return entries


# ---------- styling ----------
PLUM = "2B1230"
GOLD = "C9A45C"
INPUT_FILL = PatternFill("solid", fgColor="FFF3B0")     # yellow = input
FORMULA_FILL = PatternFill("solid", fgColor="DCE9F7")   # blue = formula
HEAD_FILL = PatternFill("solid", fgColor=PLUM)
HEAD_FONT = Font(name="Calibri", bold=True, color="F7ECD4", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color=PLUM, size=16)
SUB_FONT = Font(name="Calibri", bold=True, color="55245F", size=12)
BODY_FONT = Font(name="Calibri", size=11)
THIN = Side(style="thin", color="E7DCC8")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = '#,##0.00'
PCT = '0.00%'
DATEF = 'yyyy-mm-dd'
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)

P_ROWS = 30    # project capacity (12 seed + spare)
T_ROWS = 90    # time-entry capacity
I_ROWS = 60    # invoice capacity
P_FIRST, T_FIRST, I_FIRST = 3, 3, 3
P_LAST, T_LAST, I_LAST = P_FIRST + P_ROWS - 1, T_FIRST + T_ROWS - 1, I_FIRST + I_ROWS - 1
SH_P, SH_T, SH_I, SH_A, SH_D, SH_C = "مشاريع-عقود", "ساعات-مهام", "فواتير-تحصيل", "أعمار AR", "لوحة", "فحوصات"


def setup_sheet(ws, title, widths):
    ws.sheet_view.rightToLeft = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:2"
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(len(widths), 2))
    c = ws.cell(row=1, column=1, value=title)
    c.font = TITLE_FONT
    c.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[1].height = 26


def header_row(ws, headers, row=2):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.fill, c.font, c.alignment, c.border = HEAD_FILL, HEAD_FONT, CENTER, BORDER
    ws.row_dimensions[row].height = 34
    ws.freeze_panes = ws.cell(row=row + 1, column=1).coordinate
    ws.auto_filter.ref = f"A{row}:{get_column_letter(len(headers))}{row}"


def put(ws, row, col, value, fill=None, fmt=None, align=RIGHT):
    c = ws.cell(row=row, column=col, value=value)
    c.font, c.alignment, c.border = BODY_FONT, align, BORDER
    if fill:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    return c


def build(out_path):
    wb = Workbook()

    # ===== شرح =====
    ws = wb.active
    ws.title = "شرح"
    setup_sheet(ws, "ProjectLedger — دفتر المشاريع والخدمات (SAMPLE)", [34, 110])
    lines = [
        ("الغرض", "متابعة مشاريع الخدمات: عقود، ساعات قابلة للفوترة، فواتير وتحصيل، WIP غير مفوتر، دفعات مقدمة، هامش مشروع، وأعمار ذمم مدينة — بفحوصات صفرية 0.00."),
        ("البيانات", "صفوف البداية SAMPLE خيالية للتوضيح — امسح الصفراء وأدخل بياناتك الفعلية. تواريخ البذرة نسبية ليوم بناء الملف. الإصدار 2 — 2026-12-27."),
        ("الاستخدام الفعلي", "تطبيق الويب يفتح فارغًا لبياناتك مع SAMPLE اختياري، واستيراد Excel/CSV بمعاينة وأخطاء مرقمة، ونسخة JSON، وتقارير طباعة. في هذا المصنف: امسح الإدخال الأصفر فقط وابدأ."),
        ("الألوان", "الأصفر = إدخال يدوي. الأزرق = معادلة حية — لا تكتب فوق الأزرق."),
        ("AR", "الذمم المدينة = المفوتر − المحصّل."),
        ("القيمة المكتسبة", "ساعات قابلة للفوترة × سعر الفوترة، بحد أقصى قيمة العقد لكل مشروع: Earned = MIN(العقد، قيمة الساعات)."),
        ("WIP / زيادة فوترة", "WIP = MAX(المكتسبة − المفوتر، 0). المفوتر زيادة Overbilled = MAX(المفوتر − المكتسبة، 0)."),
        ("الدفعة المقدمة", "المحتجز = المستلم − المطبق على الفواتير."),
        ("الهامش", "تكلفة المشروع = كل الساعات × تكلفة الساعة + تكاليف مباشرة. الهامش = المفوتر − التكلفة، والهامش % = الهامش ÷ المفوتر."),
        ("الاستغلال", "Utilization = الساعات القابلة للفوترة ÷ إجمالي الساعات."),
        ("أعمار AR", "من أيام التأخير عن الاستحقاق حتى تاريخ «كما في» في شيت أعمار AR، على الأرصدة المتبقية فقط: غير مستحق / 1-30 / 31-60 / 61-90 / أكثر من 90."),
        ("فترة جديدة", "امسح الصفوف الصفراء فقط في شيتات المشاريع والساعات والفواتير وابدأ الإدخال؛ المعادلات الزرقاء جاهزة في الصفوف الاحتياطية. حدّث تاريخ «كما في»."),
        ("النطاق الصادق", "نموذج محفظة أعمال وتعليم صمّمه محاسب؛ لا ضرائب أو إقرارات في الحسابات، ولا ادعاء إقفال شهري كامل. العرض على الويب بُني بمساعدة الذكاء الاصطناعي."),
        ("المصمم", "أحمد عزت أحمد — تقارير مالية / P&L / تسوية إيرادات / أنظمة Excel — القاهرة وعن بُعد (Cairo & Remote)."),
    ]
    r = 3
    for k, v in lines:
        put(ws, r, 1, k, fill=PatternFill("solid", fgColor="F6ECD7"))
        put(ws, r, 2, v)
        ws.row_dimensions[r].height = 30
        r += 1
    ws.sheet_properties.tabColor = GOLD

    # ===== مشاريع-عقود =====
    # A code B name C client D type E status F contract G rate H retainer
    # I retainerApplied J direct K start L end | M billed N collected O AR
    # P billableValue Q earned R WIP S overbilled T cost U margin V margin%
    # W retainerHeld X remaining Y billableHours Z totalHours
    ws = wb.create_sheet(SH_P)
    setup_sheet(ws, "المشاريع والعقود — أصفر إدخال / أزرق معادلة (SAMPLE)",
                [9, 30, 28, 13, 11, 14, 12, 14, 14, 13, 12, 12,
                 14, 14, 14, 15, 14, 14, 14, 14, 14, 10, 14, 14, 12, 12])
    header_row(ws, ["الكود", "المشروع", "العميل", "النوع", "الحالة", "قيمة العقد",
                    "سعر ساعة الفوترة", "مقدم مستلم", "مقدم مطبق", "تكاليف مباشرة",
                    "البداية", "النهاية", "مفوتر", "محصّل", "AR", "قيمة ساعات قابلة",
                    "قيمة مكتسبة", "WIP غير مفوتر", "مفوتر زيادة", "تكلفة المشروع",
                    "الهامش", "هامش %", "مقدم محتجز", "متبقي للفوترة",
                    "ساعات قابلة", "إجمالي ساعات"])
    for i in range(P_ROWS):
        row = P_FIRST + i
        seed = RAW_PROJECTS[i] if i < len(RAW_PROJECTS) else None
        vals = ([seed[0], seed[1], seed[2], seed[3], seed[4], seed[5], seed[6],
                 seed[7], seed[8], seed[9], off(seed[13]), off(seed[14])]
                if seed else [None] * 12)
        for col, v in enumerate(vals, 1):
            fmt = MONEY if col in (6, 7, 8, 9, 10) else (DATEF if col in (11, 12) else None)
            put(ws, row, col, v, fill=INPUT_FILL, fmt=fmt)
        f = {
            13: f'=IF($A{row}="","",SUMIFS(\'{SH_I}\'!$F${I_FIRST}:$F${I_LAST},\'{SH_I}\'!$B${I_FIRST}:$B${I_LAST},$A{row}))',
            14: f'=IF($A{row}="","",SUMIFS(\'{SH_I}\'!$G${I_FIRST}:$G${I_LAST},\'{SH_I}\'!$B${I_FIRST}:$B${I_LAST},$A{row}))',
            15: f'=IF($A{row}="","",M{row}-N{row})',
            16: f'=IF($A{row}="","",SUMIFS(\'{SH_T}\'!$J${T_FIRST}:$J${T_LAST},\'{SH_T}\'!$B${T_FIRST}:$B${T_LAST},$A{row}))',
            17: f'=IF($A{row}="","",MIN(F{row},P{row}))',
            18: f'=IF($A{row}="","",MAX(Q{row}-M{row},0))',
            19: f'=IF($A{row}="","",MAX(M{row}-Q{row},0))',
            20: f'=IF($A{row}="","",SUMIFS(\'{SH_T}\'!$K${T_FIRST}:$K${T_LAST},\'{SH_T}\'!$B${T_FIRST}:$B${T_LAST},$A{row})+J{row})',
            21: f'=IF($A{row}="","",M{row}-T{row})',
            22: f'=IF($A{row}="","",IF(M{row}=0,0,U{row}/M{row}))',
            23: f'=IF($A{row}="","",H{row}-I{row})',
            24: f'=IF($A{row}="","",F{row}-M{row})',
            25: f'=IF($A{row}="","",SUMIFS(\'{SH_T}\'!$F${T_FIRST}:$F${T_LAST},\'{SH_T}\'!$B${T_FIRST}:$B${T_LAST},$A{row},\'{SH_T}\'!$G${T_FIRST}:$G${T_LAST},"نعم"))',
            26: f'=IF($A{row}="","",SUMIFS(\'{SH_T}\'!$F${T_FIRST}:$F${T_LAST},\'{SH_T}\'!$B${T_FIRST}:$B${T_LAST},$A{row}))',
        }
        for col, formula in f.items():
            put(ws, row, col, formula, fill=FORMULA_FILL,
                fmt=PCT if col == 22 else MONEY)
    dv_type = DataValidation(type="list", formula1='"استشارات,تنفيذ,دعم شهري,تدريب,تصميم"',
                             allow_blank=True)
    dv_status = DataValidation(type="list", formula1='"جارٍ,مكتمل,متوقف,مقترح"',
                               allow_blank=True)
    ws.add_data_validation(dv_type)
    ws.add_data_validation(dv_status)
    dv_type.add(f"D{P_FIRST}:D{P_LAST}")
    dv_status.add(f"E{P_FIRST}:E{P_LAST}")
    ws.sheet_properties.tabColor = PLUM

    # ===== ساعات-مهام =====
    # A code B projectCode C date D task E person F hours G billable H rate
    # I costRate | J billableValue K cost
    ws = wb.create_sheet(SH_T)
    setup_sheet(ws, "الساعات والمهام — أصفر إدخال / أزرق معادلة (SAMPLE)",
                [10, 11, 12, 30, 15, 10, 12, 13, 13, 15, 14])
    header_row(ws, ["الكود", "كود المشروع", "التاريخ", "المهمة", "المنفذ (دور)",
                    "الساعات", "قابلة للفوترة؟", "سعر الفوترة/ساعة", "تكلفة الساعة",
                    "قيمة الفوترة", "التكلفة"])
    entries = seed_time_entries()
    for i in range(T_ROWS):
        row = T_FIRST + i
        seed = entries[i] if i < len(entries) else None
        vals = list(seed) if seed else [None] * 9
        for col, v in enumerate(vals, 1):
            fmt = DATEF if col == 3 else (MONEY if col in (6, 8, 9) else None)
            put(ws, row, col, v, fill=INPUT_FILL, fmt=fmt)
        put(ws, row, 10, f'=IF($A{row}="","",IF(G{row}="نعم",F{row}*H{row},0))',
            fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 11, f'=IF($A{row}="","",F{row}*I{row})',
            fill=FORMULA_FILL, fmt=MONEY)
    dv_bill = DataValidation(type="list", formula1='"نعم,لا"', allow_blank=True)
    ws.add_data_validation(dv_bill)
    dv_bill.add(f"G{T_FIRST}:G{T_LAST}")
    ws.sheet_properties.tabColor = PLUM

    # ===== فواتير-تحصيل =====
    # A number B projectCode C client(formula) D issue E due F amount
    # G collected | H balance I daysOverdue J bucket K status
    ws = wb.create_sheet(SH_I)
    setup_sheet(ws, "الفواتير والتحصيل — أصفر إدخال / أزرق معادلة (SAMPLE)",
                [13, 11, 28, 12, 12, 14, 14, 14, 13, 13, 12])
    header_row(ws, ["رقم الفاتورة", "كود المشروع", "العميل", "الإصدار", "الاستحقاق",
                    "المبلغ", "المحصّل", "المتبقي", "أيام التأخير", "فئة العمر", "الحالة"])
    for i in range(I_ROWS):
        row = I_FIRST + i
        seed = RAW_INVOICES[i] if i < len(RAW_INVOICES) else None
        if seed:
            proj = RAW_PROJECTS[seed[1]]
            vals = [seed[0], proj[0], None, off(seed[2]), off(seed[3]), seed[4], seed[5]]
        else:
            vals = [None] * 7
        for col, v in enumerate(vals, 1):
            if col == 3:
                continue
            fmt = DATEF if col in (4, 5) else (MONEY if col in (6, 7) else None)
            put(ws, row, col, v, fill=INPUT_FILL, fmt=fmt)
        put(ws, row, 3,
            f'=IF($A{row}="","",IFERROR(INDEX(\'{SH_P}\'!$C${P_FIRST}:$C${P_LAST},'
            f'MATCH($B{row},\'{SH_P}\'!$A${P_FIRST}:$A${P_LAST},0)),""))',
            fill=FORMULA_FILL)
        put(ws, row, 8, f'=IF($A{row}="","",F{row}-G{row})', fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 9, f'=IF($A{row}="","",\'{SH_A}\'!$B$3-E{row})',
            fill=FORMULA_FILL, fmt='0')
        put(ws, row, 10,
            f'=IF($A{row}="","",IF(H{row}<=0,"",IF(I{row}<=0,"غير مستحق",'
            f'IF(I{row}<=30,"1-30",IF(I{row}<=60,"31-60",'
            f'IF(I{row}<=90,"61-90","أكثر من 90"))))))',
            fill=FORMULA_FILL, align=CENTER)
        put(ws, row, 11,
            f'=IF($A{row}="","",IF(H{row}<=0,"مسددة",IF(I{row}>0,"متأخرة",'
            f'IF(G{row}>0,"جزئية","مفتوحة"))))',
            fill=FORMULA_FILL, align=CENTER)
    ws.sheet_properties.tabColor = PLUM

    # ===== أعمار AR =====
    ws = wb.create_sheet(SH_A)
    setup_sheet(ws, "أعمار الذمم المدينة AR Aging (SAMPLE)", [26, 18, 16, 44])
    put(ws, 3, 1, "تاريخ «كما في»", fill=PatternFill("solid", fgColor="F6ECD7"))
    put(ws, 3, 2, TODAY, fill=INPUT_FILL, fmt=DATEF, align=CENTER)
    put(ws, 3, 4, "غيّر هذا التاريخ وستنتقل الفواتير بين فئات الأعمار تلقائيًا.")
    header_row(ws, ["فئة العمر", "المبلغ المتبقي", "عدد الفواتير", "ملاحظة"], row=5)
    buckets = ["غير مستحق", "1-30", "31-60", "61-90", "أكثر من 90"]
    notes = ["لم يحن الاستحقاق بعد", "تأخير حتى شهر", "تأخير حتى شهرين",
             "تأخير حتى ثلاثة أشهر", "الأقدم — أولوية تحصيل"]
    for i, b in enumerate(buckets):
        row = 6 + i
        put(ws, row, 1, b, fill=PatternFill("solid", fgColor="F6ECD7"), align=CENTER)
        put(ws, row, 2,
            f'=SUMIFS(\'{SH_I}\'!$H${I_FIRST}:$H${I_LAST},\'{SH_I}\'!$J${I_FIRST}:$J${I_LAST},$A{row})',
            fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 3,
            f'=COUNTIFS(\'{SH_I}\'!$J${I_FIRST}:$J${I_LAST},$A{row})',
            fill=FORMULA_FILL, fmt='0', align=CENTER)
        put(ws, row, 4, notes[i])
    put(ws, 11, 1, "إجمالي AR", fill=PatternFill("solid", fgColor="F6ECD7"), align=CENTER)
    put(ws, 11, 2, "=SUM(B6:B10)", fill=FORMULA_FILL, fmt=MONEY)
    put(ws, 11, 3, "=SUM(C6:C10)", fill=FORMULA_FILL, fmt='0', align=CENTER)
    ws.sheet_properties.tabColor = GOLD

    # ===== لوحة =====
    ws = wb.create_sheet(SH_D)
    setup_sheet(ws, "لوحة المؤشرات — معادلات حية (SAMPLE)", [34, 20, 52])
    header_row(ws, ["المؤشر", "القيمة", "التعريف"])
    P = f"'{SH_P}'"
    kpis = [
        ("عدد المشاريع", f'=COUNTA({P}!$A${P_FIRST}:$A${P_LAST})', '0', "مشاريع مدخلة"),
        ("قيمة العقود", f'=SUM({P}!$F${P_FIRST}:$F${P_LAST})', MONEY, "مجموع قيم العقود"),
        ("المفوتر", f'=SUM({P}!$M${P_FIRST}:$M${P_LAST})', MONEY, "مجموع الفواتير"),
        ("المحصّل", f'=SUM({P}!$N${P_FIRST}:$N${P_LAST})', MONEY, "مجموع التحصيل"),
        ("الذمم المدينة AR", f'=SUM({P}!$O${P_FIRST}:$O${P_LAST})', MONEY, "مفوتر − محصّل"),
        ("القيمة المكتسبة", f'=SUM({P}!$Q${P_FIRST}:$Q${P_LAST})', MONEY, "ساعات قابلة × سعر، بحد العقد"),
        ("WIP غير مفوتر", f'=SUM({P}!$R${P_FIRST}:$R${P_LAST})', MONEY, "مكتسبة لم تُفوتر بعد"),
        ("مفوتر زيادة", f'=SUM({P}!$S${P_FIRST}:$S${P_LAST})', MONEY, "فوترة قبل الإنجاز"),
        ("مقدم محتجز", f'=SUM({P}!$W${P_FIRST}:$W${P_LAST})', MONEY, "مستلم − مطبق"),
        ("متبقي للفوترة من العقود", f'=SUM({P}!$X${P_FIRST}:$X${P_LAST})', MONEY, "عقود − مفوتر"),
        ("ساعات قابلة للفوترة", f'=SUM({P}!$Y${P_FIRST}:$Y${P_LAST})', MONEY, "ساعات"),
        ("إجمالي الساعات", f'=SUM({P}!$Z${P_FIRST}:$Z${P_LAST})', MONEY, "ساعات"),
        ("نسبة الاستغلال", "=IF(B14=0,0,B13/B14)", PCT, "قابلة ÷ إجمالي"),
        ("تكلفة المشاريع", f'=SUM({P}!$T${P_FIRST}:$T${P_LAST})', MONEY, "ساعات × تكلفة + مباشرة"),
        ("هامش المشاريع", f'=SUM({P}!$U${P_FIRST}:$U${P_LAST})', MONEY, "مفوتر − تكلفة"),
        ("هامش %", "=IF(B5=0,0,B17/B5)", PCT, "هامش ÷ مفوتر"),
        ("فواتير متأخرة (عدد)",
         f'=COUNTIFS(\'{SH_I}\'!$K${I_FIRST}:$K${I_LAST},"متأخرة")', '0', "حالة متأخرة"),
        ("مبلغ متأخر",
         f'=SUMIFS(\'{SH_I}\'!$H${I_FIRST}:$H${I_LAST},\'{SH_I}\'!$K${I_FIRST}:$K${I_LAST},"متأخرة")',
         MONEY, "أرصدة متأخرة متبقية"),
    ]
    # rows start at 3; B-references above assume: 3 count,4 contract,5 billed,
    # 6 collected,7 AR,8 earned,9 WIP,10 over,11 held,12 remaining,13 billH,
    # 14 totalH,15 utilization,16 cost,17 margin,18 margin%,19 overdueN,20 overdueAmt
    for i, (label, formula, fmt, note) in enumerate(kpis):
        row = 3 + i
        put(ws, row, 1, label, fill=PatternFill("solid", fgColor="F6ECD7"))
        put(ws, row, 2, formula, fill=FORMULA_FILL, fmt=fmt)
        put(ws, row, 3, note)
    ws.sheet_properties.tabColor = GOLD

    # ===== فحوصات =====
    ws = wb.create_sheet(SH_C)
    setup_sheet(ws, "فحوصات المطابقة الصفرية — يجب أن تكون كلها 0.00", [58, 20, 30])
    header_row(ws, ["الفحص", "الفرق", "الحالة"])
    D, A = f"'{SH_D}'", f"'{SH_A}'"
    checks = [
        ("1. AR + المحصّل − المفوتر", f"={D}!B7+{D}!B6-{D}!B5"),
        ("2. مجموع فئات أعمار AR − إجمالي AR", f"={A}!B11-{D}!B7"),
        ("3. WIP − المفوتر زيادة − (المكتسبة − المفوتر)", f"={D}!B9-{D}!B10-({D}!B8-{D}!B5)"),
        ("4. المقدم المحتجز + المطبق − المستلم",
         f"={D}!B11+SUM({P}!$I${P_FIRST}:$I${P_LAST})-SUM({P}!$H${P_FIRST}:$H${P_LAST})"),
        ("5. هامش المشاريع − (المفوتر − التكلفة)", f"={D}!B17-({D}!B5-{D}!B16)"),
        ("6. ساعات قابلة + غير قابلة − إجمالي الساعات",
         f"={D}!B13+SUMIFS('{SH_T}'!$F${T_FIRST}:$F${T_LAST},'{SH_T}'!$G${T_FIRST}:$G${T_LAST},\"لا\")-{D}!B14"),
    ]
    for i, (label, formula) in enumerate(checks):
        row = 3 + i
        put(ws, row, 1, label, fill=PatternFill("solid", fgColor="F6ECD7"))
        put(ws, row, 2, formula, fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 3, f'=IF(ROUND(B{row},2)=0,"✓ صفر","✗ فرق!")',
            fill=FORMULA_FILL, align=CENTER)
    ws.sheet_properties.tabColor = "2E7D5B"

    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "ProjectLedger — Services & Projects ERP (SAMPLE)"
    wb.properties.description = "Fictional SAMPLE data only."
    wb.active = wb[SH_D]
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else \
        Path(__file__).resolve().parent / "services-projects-erp.xlsx"
    print("Wrote", build(out))
