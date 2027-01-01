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
    ("P01", "إعادة هيكلة التقارير المالية", "شركة الأفق للتجارة (SAMPLE)", "استشارات", "قيد التنفيذ", 180000, 850, 40000, 25000, 6000, 140, 22, 430, -120, 45),
    ("P02", "نظام متابعة مبيعات Excel", "متاجر النور (SAMPLE)", "تنفيذ", "قيد التنفيذ", 95000, 650, 20000, 20000, 3000, 130, 18, 470, -100, 20),
    ("P03", "دعم محاسبي شهري", "مطاعم البستان (SAMPLE)", "دعم شهري", "قيد التنفيذ", 144000, 600, 24000, 12000, 0, 160, 15, 320, -150, 60),
    ("P04", "تدريب فريق على Excel", "أكاديمية المهارة (SAMPLE)", "تدريب", "مكتمل", 48000, 750, 0, 0, 2000, 64, 8, 380, -90, -20),
    ("P05", "دراسة جدوى فرع جديد", "شركة الأفق للتجارة (SAMPLE)", "استشارات", "قيد التنفيذ", 120000, 900, 30000, 10000, 8000, 95, 18, 380, -70, 35),
    ("P06", "لوحة مؤشرات تشغيل", "لوجستيات السريع (SAMPLE)", "تنفيذ", "متوقف", 78000, 700, 15000, 15000, 4500, 70, 25, 520, -110, -5),
    ("P07", "مراجعة دورة التحصيل", "متاجر النور (SAMPLE)", "استشارات", "مكتمل", 65000, 800, 0, 0, 1500, 80, 11, 430, -130, -30),
    ("P08", "إعداد موازنات الأقسام", "مجموعة الريان (SAMPLE)", "تنفيذ", "قيد التنفيذ", 110000, 680, 25000, 5000, 3500, 90, 16, 300, -85, 40),
    ("P09", "دعم إقفال ربع سنوي", "مجموعة الريان (SAMPLE)", "دعم شهري", "قيد التنفيذ", 96000, 720, 16000, 16000, 1000, 110, 13, 390, -95, 50),
    ("P10", "تصميم نماذج فواتير وتقارير", "استوديو لون (SAMPLE)", "تصميم", "مقترح", 35000, 550, 0, 0, 0, 0, 10, 300, -10, 55),
    ("P11", "تحليل ربحية منتجات", "مصانع الدلتا (SAMPLE)", "استشارات", "قيد التنفيذ", 135000, 880, 35000, 20000, 9000, 105, 20, 470, -115, 30),
    ("P12", "أتمتة تقارير مخزون", "لوجستيات السريع (SAMPLE)", "تنفيذ", "مكتمل", 88000, 660, 10000, 10000, 2800, 125, 15, 350, -140, -15),
]
TASKS = ["تحليل ومراجعة بيانات", "بناء نموذج Excel", "اجتماع متابعة مع العميل",
         "مراجعة وتسوية أرصدة", "إعداد تقرير وتوصيات", "تدريب وتسليم"]
ROLES = ["قائد مشروع", "محاسب", "محلل", "مصمم نماذج"]
# number,projectIdx,issueOff,dueOff,amount,collected
BUDGETS = [(105000,190),(68000,165),(82000,200),(30000,80),(76000,135),
           (60000,110),(38000,105),(70000,125),(62000,145),(22000,60),
           (84000,150),(56000,165)]
# projectIdx,title,dueOff,amount,status (mirrors index.html v3 seed)
RAW_MILESTONES = [
    (0,"تسليم تحليل الوضع الحالي",-60,55000,"مفوترة"),(0,"مسودة هيكل التقارير",-20,45000,"منجزة"),
    (0,"اعتماد وتسليم نهائي",40,80000,"مخططة"),
    (1,"بناء النموذج الأساسي",-80,35000,"مفوترة"),(1,"لوحات المتابعة",-10,30000,"منجزة"),
    (1,"تدريب وتسليم",18,30000,"مخططة"),
    (2,"دعم ربع أول",-70,72000,"مفوترة"),(2,"دعم ربع ثان",25,72000,"مخططة"),
    (4,"دراسة السوق",-15,55000,"مفوترة"),(4,"النموذج المالي",8,40000,"مخططة"),
    (4,"العرض النهائي",35,25000,"مخططة"),
    (5,"تصميم اللوحة",-50,45000,"مفوترة"),(5,"ربط البيانات",-5,33000,"مخططة"),
    (7,"موازنات الأقسام الأولى",-90,40000,"مفوترة"),(7,"مراجعة الانحرافات",12,35000,"منجزة"),
    (7,"اعتماد الموازنة",38,35000,"مخططة"),
    (10,"تحليل المنتجات",-70,70000,"مفوترة"),(10,"توصيات التسعير",-3,35000,"منجزة"),
    (10,"متابعة التنفيذ",28,30000,"مخططة"),
    (9,"نماذج الفواتير",20,20000,"مخططة"),(9,"نماذج التقارير",50,15000,"مخططة"),
]
# number,projectIdx,title,requester,approver,reqOff,decOff,amount,budgetDelta,status
RAW_CHANGE_ORDERS = [
    ("CO-01",0,"إضافة تقرير شهري للمجلس","قائد مشروع","مدير العميل",-50,-45,25000,12000,"معتمد"),
    ("CO-02",1,"لوحة متابعة إضافية للفروع","محاسب","مدير العميل",-30,-25,12000,6000,"معتمد"),
    ("CO-03",4,"تخفيض نطاق دراسة السوق","قائد مشروع","مدير العميل",-20,-18,-8000,-3000,"معتمد"),
    ("CO-04",7,"مراجعة إضافية لموازنات الأقسام","محاسب",None,-6,None,18000,9000,"مقترح"),
    ("CO-05",10,"تحليل إضافي لمنتجات موسمية","محلل","مدير العميل",-40,-35,15000,7000,"مرفوض"),
    ("CO-06",2,"دعم إضافي في إقفال الشهر","محاسب",None,-4,None,9000,4000,"مقترح"),
]
# projectIdx,title,startOff,endOff,included,rollover,overageRate
RAW_RETAINERS = [
    (2,"دعم محاسبي شهري — فترة حالية (SAMPLE)",-25,5,40,4,650),
    (8,"دعم إقفال ربع سنوي — فترة حالية (SAMPLE)",-20,10,30,0,750),
    (0,"استشارات تقارير — ساعات مدفوعة مقدما (SAMPLE)",-15,15,20,2,900),
]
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
            a, b = int(bh * 0.45 + 0.5), int(bh * 0.35 + 0.5)  # JS Math.round parity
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
DATEF = 'dd/mm/yyyy'
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)

P_ROWS = 30    # project capacity (12 seed + spare)
CO_ROWS = 40   # change-order capacity
RT_ROWS = 30   # retainer capacity
M_ROWS = 60    # milestone capacity
T_ROWS = 90    # time-entry capacity
I_ROWS = 60    # invoice capacity
P_FIRST, T_FIRST, I_FIRST, M_FIRST = 3, 3, 3, 3
CO_FIRST, RT_FIRST = 3, 3
P_LAST = P_FIRST + P_ROWS - 1
T_LAST = T_FIRST + T_ROWS - 1
I_LAST = I_FIRST + I_ROWS - 1
M_LAST = M_FIRST + M_ROWS - 1
CO_LAST = CO_FIRST + CO_ROWS - 1
RT_LAST = RT_FIRST + RT_ROWS - 1
SH_HOME, SH_GUIDE = "الرئيسية", "شرح"
SH_P, SH_T, SH_I, SH_A, SH_D, SH_C = "مشاريع-عقود", "ساعات-مهام", "فواتير-تحصيل", "أعمار المستحقات", "لوحة", "فحوصات"
SH_M, SH_B, SH_CL = "مراحل-فوترة", "موازنة-مقابل-فعلي", "ربحية-عملاء"
SH_CO, SH_RT = "أوامر-تغيير", "ساعات-مدفوعة-مقدما"
SH_WIP, SH_UT, SH_CLO = "أعمار-العمل-غير-المفوتر", "استغلال-المنفذين", "إغلاق-المشاريع"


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
    home = ws.cell(row=1, column=max(len(widths), 2) + 2, value="⬅ الرئيسية")
    home.hyperlink = f"#'{SH_HOME}'!A1"
    home.font = Font(name="Calibri", bold=True, color="55245F", size=12)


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

    # ===== شرح (ينقل أخيرا في نهاية البناء) =====
    ws = wb.active
    ws.title = SH_GUIDE
    setup_sheet(ws, "ProjectLedger — دفتر المشاريع والخدمات (SAMPLE)", [34, 110])
    lines = [
        ("الغرض", "متابعة مشاريع الخدمات: عقود، ساعات قابلة للفوترة، فواتير وتحصيل، عمل منفذ لم تصدر به فاتورة، دفعات مقدمة، هامش مشروع، والمبالغ المستحقة على العملاء حسب مدة التأخير. فحوصات المطابقة يجب أن تكون نتيجتها 0.00 دائما."),
        ("البيانات", "الصفوف الموجودة بيانات SAMPLE خيالية للتوضيح فقط. امسح الخلايا الصفراء وأدخل بياناتك الفعلية. تواريخ البيانات التجريبية محسوبة من يوم إنشاء الملف، وتظهر بصيغة يوم/شهر/سنة. الإصدار 4 — 01/01/2027."),
        ("مراحل الفوترة والتكلفة المخططة", "لكل مرحلة فوترة مبلغ وموعد وحالة، والمرحلة المنجزة التي لم تصدر بها فاتورة هي الجاهزة للفوترة. ولكل مشروع تكلفة مخططة وساعات مخططة تقارن بالفعلي، مع نسبة إنجاز تقديرية وتكلفة نهائية متوقعة وهامش متوقع. هذا مؤشر إداري للمتابعة فقط."),
        ("متابعة التحصيل وربحية العملاء", "لكل فاتورة مسؤول عن المتابعة وموعد خطوة تالية وتاريخ وعد بالسداد، وتظهر وعود السداد التي فاتت. وورقة ربحية العملاء تعرض هامش كل عميل ونسبته. هذا الملف لا يرسل أي تذكيرات."),
        ("الاستخدام الفعلي", "تطبيق الويب يفتح فارغا لتدخل بياناتك، وبيانات SAMPLE اختيارية، وفيه استيراد Excel وCSV بمعاينة وأخطاء مرقمة برقم الصف، ونسخة احتياطية JSON، وتقارير للطباعة. في هذا الملف امسح الخلايا الصفراء فقط ثم ابدأ الإدخال."),
        ("الألوان", "الخلية الصفراء للإدخال اليدوي. الخلية الزرقاء فيها معادلة، فلا تكتب فوقها حتى لا تمسح المعادلة."),
        ("المستحق على العملاء", "الذمم المدينة = المفوتر − المحصل."),
        ("قيمة العمل المنفذ", "الساعات القابلة للفوترة × سعر فوترة الساعة، وبحد أقصى قيمة العقد المعدلة (الأصلية + أوامر التغيير المعتمدة) لكل مشروع."),
        ("العمل غير المفوتر والفواتير الزائدة", "العمل الذي لم تصدر به فاتورة = قيمة العمل المنفذ − مبلغ الفواتير الصادرة، ولا يقل عن صفر. والفواتير الزائدة = مبلغ الفواتير الصادرة − قيمة العمل المنفذ، ولا تقل عن صفر."),
        ("الدفعة المقدمة", "متبقي الدفعة المقدمة = الدفعة المستلمة − المبلغ المخصوم منها على الفواتير."),
        ("الهامش", "تكلفة المشروع = كل الساعات × تكلفة الساعة + التكاليف المباشرة. هامش الربح = مبلغ الفواتير الصادرة − تكلفة المشروع، ونسبة الهامش = هامش الربح ÷ مبلغ الفواتير الصادرة."),
        ("نسبة الساعات القابلة للفوترة", "نسبة الساعات القابلة للفوترة = الساعات القابلة للفوترة ÷ إجمالي الساعات."),
        ("أعمار المستحقات", "من أيام التأخير عن الاستحقاق حتى تاريخ «كما في» في شيت أعمار المستحقات على العملاء، على الأرصدة المتبقية فقط: غير مستحق / 1-30 / 31-60 / 61-90 / أكثر من 90."),
        ("فترة جديدة", "امسح الخلايا الصفراء فقط في أوراق المشاريع والساعات والفواتير ثم ابدأ الإدخال. المعادلات الزرقاء جاهزة أيضا في الصفوف الاحتياطية. ولا تنس تحديث تاريخ الحساب."),
        ("أوامر التغيير", "الأمر المعتمد فقط يغير قيمة العقد المعدلة في ورقة المشاريع، والمقترح والمرفوض والملغي لا يغيرون أي رقم. المعتمد يجب أن يختلف عن الطالب، وعمود التنبيه في ورقة أوامر التغيير يظهر أي اعتماد ذاتي. الإصدار 4 — 01/01/2027."),
        ("الساعات المدفوعة مقدما", "المستخدم هو الساعات القابلة للفوترة على المشروع داخل الفترة. المتبقي = المشمولة + المرحلة − المستخدمة ولا يقل عن صفر، والزيادة تقيم بسعر ساعة الزيادة. معدل الاستهلاك = نسبة المستخدمة مقسومة على نسبة الفترة المنقضية حتى تاريخ الحساب، وفوق 1 يعني نفادا قبل نهاية الفترة."),
        ("أعمار العمل غير المفوتر والإغلاق", "الفواتير تغطي أقدم ساعات قابلة للفوترة أولا، والجزء غير المفوتر من كل قيد في عمود ورقة الساعات يوزع على فئات القدم ومجموعها يساوي إجمالي العمل غير المفوتر. ورقة إغلاق المشاريع تعرض موانع الإكمال: عمل غير مفوتر، مراحل جاهزة، متبقي دفعة مقدمة، أوامر تغيير مقترحة. المستحق على العميل تنبيه متابعة فقط."),
        ("النطاق الصادق", "هذا نموذج عملي وتعليمي صممه محاسب. لا يحسب الضرائب ولا يعد الإقرارات، وليس إقفالا شهريا كاملا. تطبيق الويب بني بمساعدة الذكاء الاصطناعي."),
        ("المصمم", "أحمد عزت أحمد — تقارير مالية / P&L / تسوية إيرادات / أنظمة Excel — القاهرة وعن بعد (Cairo & Remote)."),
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
    setup_sheet(ws, "المشاريع والعقود — الخلايا الصفراء للإدخال والزرقاء للمعادلات (SAMPLE)",
                [9, 30, 28, 13, 11, 14, 12, 14, 14, 13, 12, 12,
                 14, 14, 14, 15, 14, 14, 14, 14, 14, 10, 14, 14, 12, 12,
                 14, 12, 14, 11, 11, 14, 14, 15, 15, 15, 15])
    header_row(ws, ["الكود", "المشروع", "العميل", "النوع", "الحالة", "قيمة العقد",
                    "سعر ساعة الفوترة", "دفعة مقدمة مستلمة", "المخصوم من الدفعة المقدمة", "تكاليف مباشرة",
                    "البداية", "النهاية", "مفوتر", "محصل", "المستحق على العملاء", "قيمة ساعات قابلة للفوترة",
                    "قيمة العمل المنفذ", "عمل لم تصدر به فاتورة", "فواتير زائدة على العمل المنفذ", "تكلفة المشروع",
                    "الهامش", "هامش %", "متبقي الدفعة المقدمة", "المتبقي من العقد",
                    "ساعات قابلة للفوترة", "إجمالي الساعات", "التكلفة المخططة في الموازنة", "الساعات المخططة في الموازنة",
                    "متبقي التكلفة المخططة", "نسبة الصرف من المخطط %", "نسبة الإنجاز التقديرية %", "التكلفة النهائية المتوقعة",
                    "الهامش المتوقع", "حالة التكلفة المخططة", "أوامر تغيير معتمدة",
                    "قيمة العقد المعدلة", "أوامر تغيير مقترحة"])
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
            17: f'=IF($A{row}="","",MIN(AJ{row},P{row}))',
            18: f'=IF($A{row}="","",MAX(Q{row}-M{row},0))',
            19: f'=IF($A{row}="","",MAX(M{row}-Q{row},0))',
            20: f'=IF($A{row}="","",SUMIFS(\'{SH_T}\'!$K${T_FIRST}:$K${T_LAST},\'{SH_T}\'!$B${T_FIRST}:$B${T_LAST},$A{row})+J{row})',
            21: f'=IF($A{row}="","",M{row}-T{row})',
            22: f'=IF($A{row}="","",IF(M{row}=0,0,U{row}/M{row}))',
            23: f'=IF($A{row}="","",H{row}-I{row})',
            24: f'=IF($A{row}="","",AJ{row}-M{row})',
            25: f'=IF($A{row}="","",SUMIFS(\'{SH_T}\'!$F${T_FIRST}:$F${T_LAST},\'{SH_T}\'!$B${T_FIRST}:$B${T_LAST},$A{row},\'{SH_T}\'!$G${T_FIRST}:$G${T_LAST},"نعم"))',
            26: f'=IF($A{row}="","",SUMIFS(\'{SH_T}\'!$F${T_FIRST}:$F${T_LAST},\'{SH_T}\'!$B${T_FIRST}:$B${T_LAST},$A{row}))',
        }
        for col, formula in f.items():
            put(ws, row, col, formula, fill=FORMULA_FILL,
                fmt=PCT if col == 22 else MONEY)
        budget = BUDGETS[i] if i < len(BUDGETS) else (None, None)
        put(ws, row, 27, budget[0], fill=INPUT_FILL, fmt=MONEY)
        put(ws, row, 28, budget[1], fill=INPUT_FILL, fmt=MONEY)
        bf = {
            29: f'=IF($A{row}="","",AA{row}-T{row})',
            30: f'=IF($A{row}="","",IF(AA{row}=0,0,T{row}/AA{row}))',
            31: f'=IF($A{row}="","",IF(AJ{row}<=0,0,MIN(1,Q{row}/AJ{row})))',
            32: f'=IF($A{row}="","",IF(AA{row}=0,T{row},T{row}+(1-AE{row})*AA{row}))',
            33: f'=IF($A{row}="","",AJ{row}-AF{row})',
            34: f'=IF($A{row}="","",IF(AA{row}=0,"بلا موازنة",IF(T{row}>AA{row},"تجاوز",'
                f'IF(AF{row}>AA{row},"في خطر",IF(AD{row}>=0.9,"قريب من السقف","ضمن الموازنة")))))',
        }
        for col, formula in bf.items():
            put(ws, row, col, formula, fill=FORMULA_FILL,
                fmt=PCT if col in (30, 31) else (None if col == 34 else MONEY),
                align=CENTER if col == 34 else RIGHT)
        cof = {
            35: f'=IF($A{row}="","",SUMIFS(\'{SH_CO}\'!$H${CO_FIRST}:$H${CO_LAST},\'{SH_CO}\'!$A${CO_FIRST}:$A${CO_LAST},$A{row},\'{SH_CO}\'!$J${CO_FIRST}:$J${CO_LAST},"معتمد"))',
            36: f'=IF($A{row}="","",F{row}+AI{row})',
            37: f'=IF($A{row}="","",SUMIFS(\'{SH_CO}\'!$H${CO_FIRST}:$H${CO_LAST},\'{SH_CO}\'!$A${CO_FIRST}:$A${CO_LAST},$A{row},\'{SH_CO}\'!$J${CO_FIRST}:$J${CO_LAST},"مقترح"))',
        }
        for col, formula in cof.items():
            put(ws, row, col, formula, fill=FORMULA_FILL, fmt=MONEY)
    dv_type = DataValidation(type="list", formula1='"استشارات,تنفيذ,دعم شهري,تدريب,تصميم"',
                             allow_blank=True)
    dv_status = DataValidation(type="list", formula1='"قيد التنفيذ,مكتمل,متوقف,مقترح"',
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
    setup_sheet(ws, "الساعات والمهام — الخلايا الصفراء للإدخال والزرقاء للمعادلات (SAMPLE)",
                [10, 11, 12, 30, 15, 10, 12, 13, 13, 15, 14, 16])
    header_row(ws, ["الكود", "كود المشروع", "التاريخ", "المهمة", "من نفذ العمل (الدور)",
                    "الساعات", "هل الساعات قابلة للفوترة؟", "سعر فوترة الساعة (ج)", "تكلفة الساعة",
                    "قيمة الفوترة", "التكلفة", "الجزء غير المفوتر"])
    entries = seed_time_entries()
    for i in range(T_ROWS):
        row = T_FIRST + i
        seed = entries[i] if i < len(entries) else None
        vals = list(seed) if seed else [None] * 9
        for col, v in enumerate(vals, 1):
            fmt = DATEF if col == 3 else (MONEY if col in (6, 8, 9) else None)
            put(ws, row, col, v, fill=INPUT_FILL, fmt=fmt)
        put(ws, row, 10, f'=IF($A{row}="",0,IF(G{row}="نعم",F{row}*H{row},0))',
            fill=FORMULA_FILL, fmt='#,##0.00;-#,##0.00;""')
        put(ws, row, 11, f'=IF($A{row}="",0,F{row}*I{row})',
            fill=FORMULA_FILL, fmt='#,##0.00;-#,##0.00;""')
        # FIFO unbilled portion: cumulative billable value for this project up
        # to this row (rows are chronological per project), capped at the
        # revised contract, less billed, minus the same for the previous rows.
        cum = (f'SUMPRODUCT(($B${T_FIRST}:$B${T_LAST}=$B{row})*'
               f'(ROW($B${T_FIRST}:$B${T_LAST})<=ROW())*$J${T_FIRST}:$J${T_LAST})')
        rev = (f'IFERROR(INDEX(\'{SH_P}\'!$AJ${P_FIRST}:$AJ${P_LAST},'
               f'MATCH($B{row},\'{SH_P}\'!$A${P_FIRST}:$A${P_LAST},0)),0)')
        bil = (f'IFERROR(INDEX(\'{SH_P}\'!$M${P_FIRST}:$M${P_LAST},'
               f'MATCH($B{row},\'{SH_P}\'!$A${P_FIRST}:$A${P_LAST},0)),0)')
        put(ws, row, 12,
            f'=IF($A{row}="",0,MAX(MIN({cum},{rev})-{bil},0)'
            f'-MAX(MIN({cum}-J{row},{rev})-{bil},0))',
            fill=FORMULA_FILL, fmt='#,##0.00;-#,##0.00;""')
    dv_bill = DataValidation(type="list", formula1='"نعم,لا"', allow_blank=True)
    ws.add_data_validation(dv_bill)
    dv_bill.add(f"G{T_FIRST}:G{T_LAST}")
    ws.sheet_properties.tabColor = PLUM

    # ===== فواتير-تحصيل =====
    # A number B projectCode C client(formula) D issue E due F amount
    # G collected | H balance I daysOverdue J bucket K status
    ws = wb.create_sheet(SH_I)
    setup_sheet(ws, "الفواتير والتحصيل — الخلايا الصفراء للإدخال والزرقاء للمعادلات (SAMPLE)",
                [13, 11, 28, 12, 12, 14, 14, 14, 13, 13, 12, 16, 14, 14, 30, 14])
    header_row(ws, ["رقم الفاتورة", "كود المشروع", "العميل", "الإصدار", "الاستحقاق",
                    "المبلغ", "المبلغ المحصل", "المتبقي", "أيام التأخير", "فئة العمر", "الحالة",
                    "مسؤول المتابعة", "الخطوة التالية", "وعد السداد", "ملاحظة متابعة",
                    "حالة المتابعة"])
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
        owners = ["محاسب التحصيل", "قائد مشروع", "محاسب"]
        is_open = bool(seed and seed[4] - seed[5] > 0)
        put(ws, row, 12, owners[i % 3] if is_open else None, fill=INPUT_FILL)
        put(ws, row, 13, off(-2 if i % 3 == 0 else (0 if i % 3 == 1 else 6)) if is_open else None,
            fill=INPUT_FILL, fmt=DATEF)
        put(ws, row, 14, off(-6 if i % 2 == 0 else 9) if (is_open and seed[3] < 0) else None,
            fill=INPUT_FILL, fmt=DATEF)
        put(ws, row, 15, "متابعة SAMPLE: تأكيد موعد السداد" if is_open else None,
            fill=INPUT_FILL)
        put(ws, row, 16,
            f'=IF($A{row}="","",IF(H{row}<=0,"مسددة",IF(AND(N{row}<>"",N{row}<\'{SH_A}\'!$B$3),'
            f'"وعد مكسور",IF(AND(M{row}<>"",M{row}<=\'{SH_A}\'!$B$3),"خطوة مستحقة","مجدولة"))))',
            fill=FORMULA_FILL, align=CENTER)
    ws.sheet_properties.tabColor = PLUM

    # ===== أعمار المستحقات على العملاء =====
    ws = wb.create_sheet(SH_A)
    setup_sheet(ws, "أعمار المستحق على العملاء Aging (SAMPLE)", [26, 18, 16, 44])
    put(ws, 3, 1, "تاريخ «كما في»", fill=PatternFill("solid", fgColor="F6ECD7"))
    put(ws, 3, 2, TODAY, fill=INPUT_FILL, fmt=DATEF, align=CENTER)
    put(ws, 3, 4, "غير هذا التاريخ وستنتقل الفواتير بين فئات الأعمار تلقائيًا.")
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
        ("مبلغ الفواتير الصادرة", f'=SUM({P}!$M${P_FIRST}:$M${P_LAST})', MONEY, "مجموع الفواتير"),
        ("المبلغ المحصل", f'=SUM({P}!$N${P_FIRST}:$N${P_LAST})', MONEY, "مجموع التحصيل"),
        ("المستحق على العملاء", f'=SUM({P}!$O${P_FIRST}:$O${P_LAST})', MONEY, "مبلغ الفواتير − المبلغ المحصل"),
        ("قيمة العمل المنفذ", f'=SUM({P}!$Q${P_FIRST}:$Q${P_LAST})', MONEY, "الساعات القابلة للفوترة × سعر الساعة، بحد أقصى قيمة العقد"),
        ("عمل منفذ لم تصدر به فاتورة", f'=SUM({P}!$R${P_FIRST}:$R${P_LAST})', MONEY, "قيمة العمل المنفذ الذي لم تصدر به فاتورة بعد"),
        ("فواتير زائدة على العمل المنفذ", f'=SUM({P}!$S${P_FIRST}:$S${P_LAST})', MONEY, "فواتير صادرة قبل تنفيذ العمل المقابل لها"),
        ("متبقي الدفعة المقدمة", f'=SUM({P}!$W${P_FIRST}:$W${P_LAST})', MONEY, "الدفعة المستلمة − المخصوم منها"),
        ("المتبقي من العقود ولم تصدر به فاتورة", f'=SUM({P}!$X${P_FIRST}:$X${P_LAST})', MONEY, "قيمة العقود − مبلغ الفواتير"),
        ("ساعات قابلة للفوترة", f'=SUM({P}!$Y${P_FIRST}:$Y${P_LAST})', MONEY, "ساعات"),
        ("إجمالي الساعات", f'=SUM({P}!$Z${P_FIRST}:$Z${P_LAST})', MONEY, "ساعات"),
        ("نسبة الساعات القابلة للفوترة", "=IF(B14=0,0,B13/B14)", PCT, "الساعات القابلة للفوترة ÷ إجمالي الساعات"),
        ("تكلفة المشاريع", f'=SUM({P}!$T${P_FIRST}:$T${P_LAST})', MONEY, "الساعات × تكلفة الساعة + التكاليف المباشرة"),
        ("هامش المشاريع", f'=SUM({P}!$U${P_FIRST}:$U${P_LAST})', MONEY, "مبلغ الفواتير − التكلفة"),
        ("هامش %", "=IF(B5=0,0,B17/B5)", PCT, "هامش الربح ÷ مبلغ الفواتير"),
        ("فواتير متأخرة (عدد)",
         f'=COUNTIFS(\'{SH_I}\'!$K${I_FIRST}:$K${I_LAST},"متأخرة")', '0', "حالة متأخرة"),
        ("مبلغ متأخر",
         f'=SUMIFS(\'{SH_I}\'!$H${I_FIRST}:$H${I_LAST},\'{SH_I}\'!$K${I_FIRST}:$K${I_LAST},"متأخرة")',
         MONEY, "المبالغ المتبقية من الفواتير المتأخرة"),
        ("الجاهز للفوترة من المراحل المنجزة",
         f'=SUMIFS(\'{SH_M}\'!$F${M_FIRST}:$F${M_LAST},\'{SH_M}\'!$G${M_FIRST}:$G${M_LAST},"منجزة")',
         MONEY, "مراحل منجزة لم تصدر بها فاتورة بعد"),
        ("مراحل متأخرة (مبلغ)",
         f'=SUMIFS(\'{SH_M}\'!$F${M_FIRST}:$F${M_LAST},\'{SH_M}\'!$H${M_FIRST}:$H${M_LAST},"متأخرة")',
         MONEY, "مراحل مخططة فات موعدها"),
        ("إجمالي التكلفة المخططة", f'=SUM({P}!$AA${P_FIRST}:$AA${P_LAST})', MONEY, "مجموع التكلفة المخططة للمشاريع"),
        ("متبقي التكلفة المخططة", f'=SUM({P}!$AC${P_FIRST}:$AC${P_LAST})', MONEY, "التكلفة المخططة − التكلفة الفعلية"),
        ("الهامش المتوقع عند إتمام المشروع", f'=SUM({P}!$AG${P_FIRST}:$AG${P_LAST})', MONEY, "قيمة العقود − التكلفة النهائية المتوقعة"),
        ("وعود سداد فاتت (عدد)",
         f'=COUNTIFS(\'{SH_I}\'!$P${I_FIRST}:$P${I_LAST},"وعد مكسور")', '0', "وعد بالسداد فات موعده وما زال هناك مبلغ متبق"),
        ("أوامر تغيير معتمدة", f'=SUM({P}!$AI${P_FIRST}:$AI${P_LAST})', MONEY, "المعتمدة فقط تغير قيمة العقد"),
        ("قيمة العقود المعدلة", f'=SUM({P}!$AJ${P_FIRST}:$AJ${P_LAST})', MONEY, "الأصلية + أوامر التغيير المعتمدة"),
        ("أوامر تغيير مقترحة بلا قرار", f'=SUM({P}!$AK${P_FIRST}:$AK${P_LAST})', MONEY, "لا تغير أي رقم حتى تعتمد"),
        ("ساعات مدفوعة مقدما متبقية", f'=SUM(\'{SH_RT}\'!$K${RT_FIRST}:$K${RT_LAST})', MONEY, "ساعات"),
        ("ساعات زيادة عن المشمول", f'=SUM(\'{SH_RT}\'!$L${RT_FIRST}:$L${RT_LAST})', MONEY, "ساعات"),
        ("قيمة الزيادة", f'=SUM(\'{SH_RT}\'!$M${RT_FIRST}:$M${RT_LAST})', MONEY, "الزيادة × سعر ساعة الزيادة"),
        ("عمل غير مفوتر أكثر من 90 يوما", f'=\'{SH_WIP}\'!C9', MONEY, "أقدم فئة قدم للعمل غير المفوتر"),
        ("مشاريع فيها موانع إغلاق", f'=COUNTIF(\'{SH_CLO}\'!$I${P_FIRST}:$I${P_LAST},"غير جاهز")', '0', "موانع تمنع الإكمال"),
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
    setup_sheet(ws, "فحوصات المطابقة — يجب أن تكون نتيجة كل فحص 0.00", [58, 20, 30])
    header_row(ws, ["الفحص", "الفرق", "الحالة"])
    D, A = f"'{SH_D}'", f"'{SH_A}'"
    checks = [
        ("1. المستحق على العملاء + المحصل − مبلغ الفواتير", f"={D}!B7+{D}!B6-{D}!B5"),
        ("2. مجموع فئات أعمار المستحقات على العملاء − إجمالي AR", f"={A}!B11-{D}!B7"),
        ("3. العمل غير المفوتر − الفواتير الزائدة − (قيمة العمل المنفذ − الفواتير الصادرة)", f"={D}!B9-{D}!B10-({D}!B8-{D}!B5)"),
        ("4. متبقي الدفعة المقدمة + المخصوم منها − الدفعة المستلمة",
         f"={D}!B11+SUM({P}!$I${P_FIRST}:$I${P_LAST})-SUM({P}!$H${P_FIRST}:$H${P_LAST})"),
        ("5. هامش المشاريع − (مبلغ الفواتير − التكلفة)", f"={D}!B17-({D}!B5-{D}!B16)"),
        ("6. الساعات القابلة للفوترة + غير القابلة − إجمالي الساعات",
         f"={D}!B13+SUMIFS('{SH_T}'!$F${T_FIRST}:$F${T_LAST},'{SH_T}'!$G${T_FIRST}:$G${T_LAST},\"لا\")-{D}!B14"),
        ("7. مراحل مخططة + جاهزة + مفوترة − إجمالي المراحل",
         f"=SUMIFS('{SH_M}'!$F${M_FIRST}:$F${M_LAST},'{SH_M}'!$G${M_FIRST}:$G${M_LAST},\"مخططة\")"
         f"+SUMIFS('{SH_M}'!$F${M_FIRST}:$F${M_LAST},'{SH_M}'!$G${M_FIRST}:$G${M_LAST},\"منجزة\")"
         f"+SUMIFS('{SH_M}'!$F${M_FIRST}:$F${M_LAST},'{SH_M}'!$G${M_FIRST}:$G${M_LAST},\"مفوترة\")"
         f"-(SUM('{SH_M}'!$F${M_FIRST}:$F${M_LAST})"
         f"-SUMIFS('{SH_M}'!$F${M_FIRST}:$F${M_LAST},'{SH_M}'!$G${M_FIRST}:$G${M_LAST},\"ملغاة\"))"),
        ("8. متبقي التكلفة المخططة − (التكلفة المخططة − التكلفة الفعلية للمشاريع ذات التكلفة المخططة)",
         f"={D}!B24-({D}!B23-SUMIFS({P}!$T${P_FIRST}:$T${P_LAST},{P}!$AA${P_FIRST}:$AA${P_LAST},\">0\"))"),
        ("9. هامش العملاء − هامش المشاريع",
         f"=SUM('{SH_CL}'!$G$3:$G$22)-{D}!B17"),
        ("10. قيمة العقود المعدلة − (الأصلية + أوامر التغيير المعتمدة)",
         f"={D}!B28-({D}!B4+{D}!B27)"),
        ("11. أوامر معتمدة + مقترحة + مرفوضة + ملغاة − إجمالي أوامر التغيير",
         f"=SUMIFS('{SH_CO}'!$H${CO_FIRST}:$H${CO_LAST},'{SH_CO}'!$J${CO_FIRST}:$J${CO_LAST},\"معتمد\")"
         f"+SUMIFS('{SH_CO}'!$H${CO_FIRST}:$H${CO_LAST},'{SH_CO}'!$J${CO_FIRST}:$J${CO_LAST},\"مقترح\")"
         f"+SUMIFS('{SH_CO}'!$H${CO_FIRST}:$H${CO_LAST},'{SH_CO}'!$J${CO_FIRST}:$J${CO_LAST},\"مرفوض\")"
         f"+SUMIFS('{SH_CO}'!$H${CO_FIRST}:$H${CO_LAST},'{SH_CO}'!$J${CO_FIRST}:$J${CO_LAST},\"ملغي\")"
         f"-SUM('{SH_CO}'!$H${CO_FIRST}:$H${CO_LAST})"),
        ("12. مجموع فئات قدم العمل غير المفوتر − إجمالي العمل غير المفوتر",
         f"='{SH_WIP}'!C10-{D}!B9"),
        ("13. متبقي الساعات المدفوعة مقدما − الزيادة − (المشمولة + المرحلة − المستخدمة)",
         f"=SUM('{SH_RT}'!$K${RT_FIRST}:$K${RT_LAST})-SUM('{SH_RT}'!$L${RT_FIRST}:$L${RT_LAST})"
         f"-(SUM('{SH_RT}'!$E${RT_FIRST}:$E${RT_LAST})+SUM('{SH_RT}'!$F${RT_FIRST}:$F${RT_LAST})"
         f"-SUM('{SH_RT}'!$J${RT_FIRST}:$J${RT_LAST}))"),
        ("14. مجموع ساعات المنفذين − إجمالي الساعات",
         f"=SUM('{SH_UT}'!$D$3:$D$14)-{D}!B14"),
    ]
    for i, (label, formula) in enumerate(checks):
        row = 3 + i
        put(ws, row, 1, label, fill=PatternFill("solid", fgColor="F6ECD7"))
        put(ws, row, 2, formula, fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 3, f'=IF(ROUND(B{row},2)=0,"✓ صفر","✗ فرق!")',
            fill=FORMULA_FILL, align=CENTER)
    ws.sheet_properties.tabColor = "2E7D5B"

    # ===== مراحل-فوترة =====
    ws = wb.create_sheet(SH_M)
    setup_sheet(ws, "مراحل الفوترة — الخلايا الصفراء للإدخال والزرقاء للمعادلات (SAMPLE)",
                [11, 30, 28, 30, 12, 14, 12, 16])
    header_row(ws, ["كود المشروع", "المشروع", "العميل", "المرحلة", "الموعد",
                    "المبلغ", "الحالة", "الحالة الفعلية"])
    for i in range(M_ROWS):
        row = M_FIRST + i
        seed = RAW_MILESTONES[i] if i < len(RAW_MILESTONES) else None
        proj = RAW_PROJECTS[seed[0]] if seed else None
        put(ws, row, 1, proj[0] if seed else None, fill=INPUT_FILL)
        put(ws, row, 2,
            f'=IF($A{row}="","",IFERROR(INDEX(\'{SH_P}\'!$B${P_FIRST}:$B${P_LAST},'
            f'MATCH($A{row},\'{SH_P}\'!$A${P_FIRST}:$A${P_LAST},0)),""))', fill=FORMULA_FILL)
        put(ws, row, 3,
            f'=IF($A{row}="","",IFERROR(INDEX(\'{SH_P}\'!$C${P_FIRST}:$C${P_LAST},'
            f'MATCH($A{row},\'{SH_P}\'!$A${P_FIRST}:$A${P_LAST},0)),""))', fill=FORMULA_FILL)
        put(ws, row, 4, seed[1] if seed else None, fill=INPUT_FILL)
        put(ws, row, 5, off(seed[2]) if seed else None, fill=INPUT_FILL, fmt=DATEF)
        put(ws, row, 6, seed[3] if seed else None, fill=INPUT_FILL, fmt=MONEY)
        put(ws, row, 7, seed[4] if seed else None, fill=INPUT_FILL, align=CENTER)
        put(ws, row, 8,
            f'=IF($A{row}="","",IF(G{row}="ملغاة","ملغاة",IF(G{row}="مفوترة","مفوترة",'
            f'IF(G{row}="منجزة","جاهزة للفوترة",IF(E{row}<\'{SH_A}\'!$B$3,"متأخرة",'
            f'IF(E{row}-\'{SH_A}\'!$B$3<=14,"قريبة","مخططة"))))))',
            fill=FORMULA_FILL, align=CENTER)
    dv_ms = DataValidation(type="list", formula1='"مخططة,منجزة,مفوترة,ملغاة"',
                           allow_blank=True)
    ws.add_data_validation(dv_ms)
    dv_ms.add(f"G{M_FIRST}:G{M_LAST}")
    ws.sheet_properties.tabColor = PLUM

    # ===== موازنة-مقابل-فعلي =====
    ws = wb.create_sheet(SH_B)
    setup_sheet(ws, "التكلفة المخططة مقابل الفعلية وتوقع الإتمام — معادلات حية (SAMPLE)",
                [9, 30, 28, 14, 14, 14, 14, 11, 11, 14, 14, 15])
    header_row(ws, ["الكود", "المشروع", "العميل", "العقد", "التكلفة المخططة في الموازنة",
                    "التكلفة الفعلية", "متبقي التكلفة المخططة", "نسبة الصرف من المخطط %", "نسبة الإنجاز التقديرية %",
                    "التكلفة النهائية المتوقعة", "الهامش المتوقع", "حالة التكلفة المخططة"])
    for i in range(P_ROWS):
        row, prow = P_FIRST + i, P_FIRST + i
        refs = [f"='{SH_P}'!A{prow}", f"='{SH_P}'!B{prow}", f"='{SH_P}'!C{prow}",
                f"='{SH_P}'!AJ{prow}", f"='{SH_P}'!AA{prow}", f"='{SH_P}'!T{prow}",
                f"='{SH_P}'!AC{prow}", f"='{SH_P}'!AD{prow}", f"='{SH_P}'!AE{prow}",
                f"='{SH_P}'!AF{prow}", f"='{SH_P}'!AG{prow}", f"='{SH_P}'!AH{prow}"]
        for col, formula in enumerate(refs, 1):
            put(ws, row, col, f'=IF(\'{SH_P}\'!$A{prow}="","",{formula[1:]})',
                fill=FORMULA_FILL,
                fmt=PCT if col in (8, 9) else (None if col <= 3 or col == 12 else MONEY),
                align=CENTER if col == 12 else RIGHT)
    ws.sheet_properties.tabColor = GOLD

    # ===== ربحية-عملاء =====
    ws = wb.create_sheet(SH_CL)
    setup_sheet(ws, "ربحية العملاء: اسم العميل في الخلية الصفراء، وباقي الأعمدة معادلات (SAMPLE)",
                [32, 11, 14, 14, 14, 14, 14, 10, 14])
    header_row(ws, ["العميل", "عدد المشاريع", "قيمة العقود المعدلة", "مبلغ الفواتير", "المبلغ المحصل", "المستحق على العملاء",
                    "هامش الربح", "نسبة الهامش %", "الجاهز للفوترة"])
    clients = []
    for r in RAW_PROJECTS:
        if r[2] not in clients:
            clients.append(r[2])
    for i in range(20):
        row = 3 + i
        put(ws, row, 1, clients[i] if i < len(clients) else None, fill=INPUT_FILL)
        put(ws, row, 2, f'=IF($A{row}="","",COUNTIF(\'{SH_P}\'!$C${P_FIRST}:$C${P_LAST},$A{row}))',
            fill=FORMULA_FILL, fmt='0', align=CENTER)
        for col, pcol in [(3, "AJ"), (4, "M"), (5, "N"), (6, "O"), (7, "U")]:
            put(ws, row, col,
                f'=IF($A{row}="","",SUMIFS(\'{SH_P}\'!${pcol}${P_FIRST}:${pcol}${P_LAST},'
                f'\'{SH_P}\'!$C${P_FIRST}:$C${P_LAST},$A{row}))',
                fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 8, f'=IF($A{row}="","",IF(D{row}=0,0,G{row}/D{row}))',
            fill=FORMULA_FILL, fmt=PCT)
        put(ws, row, 9,
            f'=IF($A{row}="","",SUMIFS(\'{SH_M}\'!$F${M_FIRST}:$F${M_LAST},'
            f'\'{SH_M}\'!$C${M_FIRST}:$C${M_LAST},$A{row},'
            f'\'{SH_M}\'!$G${M_FIRST}:$G${M_LAST},"منجزة"))',
            fill=FORMULA_FILL, fmt=MONEY)
    ws.sheet_properties.tabColor = GOLD


    # ===== أوامر-تغيير =====
    # A projectCode B number C title D requester E approver F requested
    # G decision H amount I budgetDelta J status K self-approval flag
    ws = wb.create_sheet(SH_CO)
    setup_sheet(ws, "أوامر التغيير — المعتمد فقط يغير قيمة العقد المعدلة (SAMPLE)",
                [11, 13, 32, 15, 15, 12, 12, 15, 16, 12, 22])
    header_row(ws, ["كود المشروع", "رقم أمر التغيير", "عنوان التغيير", "طالب التغيير",
                    "معتمد التغيير", "تاريخ الطلب", "تاريخ القرار", "مبلغ التغيير",
                    "تغير التكلفة المخططة", "حالة أمر التغيير", "تنبيه الاعتماد"])
    for i in range(CO_ROWS):
        row = CO_FIRST + i
        seed = RAW_CHANGE_ORDERS[i] if i < len(RAW_CHANGE_ORDERS) else None
        if seed:
            proj = RAW_PROJECTS[seed[1]]
            vals = [proj[0], seed[0], seed[2], seed[3], seed[4], off(seed[5]),
                    off(seed[6]) if seed[6] is not None else None, seed[7], seed[8], seed[9]]
        else:
            vals = [None] * 10
        for col, v in enumerate(vals, 1):
            fmt = DATEF if col in (6, 7) else (MONEY if col in (8, 9) else None)
            put(ws, row, col, v, fill=INPUT_FILL, fmt=fmt,
                align=CENTER if col == 10 else RIGHT)
        put(ws, row, 11,
            f'=IF($A{row}="","",IF(AND(J{row}="معتمد",OR(E{row}="",E{row}=D{row})),'
            f'"✗ اعتماد ذاتي أو بلا معتمد",IF(J{row}="معتمد","✓ معتمد","—")))',
            fill=FORMULA_FILL, align=CENTER)
    dv_co = DataValidation(type="list", formula1='"مقترح,معتمد,مرفوض,ملغي"',
                           allow_blank=True)
    ws.add_data_validation(dv_co)
    dv_co.add(f"J{CO_FIRST}:J{CO_LAST}")
    ws.sheet_properties.tabColor = PLUM

    # ===== ساعات-مدفوعة-مقدما =====
    # A projectCode B title C start D end E included F rollover G overageRate
    # H allowance I elapsed% J used K remaining L overageHours M overageValue
    # N burnRate O status
    ws = wb.create_sheet(SH_RT)
    setup_sheet(ws, "استهلاك الساعات المدفوعة مقدما — معدل الاستهلاك فوق 1 يعني نفادا مبكرا (SAMPLE)",
                [11, 36, 12, 12, 12, 12, 14, 13, 11, 12, 12, 12, 14, 13, 22])
    header_row(ws, ["كود المشروع", "عنوان الاتفاق", "بداية الفترة", "نهاية الفترة",
                    "ساعات مشمولة", "ساعات مرحلة", "سعر ساعة الزيادة",
                    "المشمولة + المرحلة", "نسبة الفترة المنقضية %", "ساعات مستخدمة",
                    "ساعات متبقية", "ساعات زيادة", "قيمة الزيادة", "معدل الاستهلاك", "الحالة"])
    for i in range(RT_ROWS):
        row = RT_FIRST + i
        seed = RAW_RETAINERS[i] if i < len(RAW_RETAINERS) else None
        if seed:
            proj = RAW_PROJECTS[seed[0]]
            vals = [proj[0], seed[1], off(seed[2]), off(seed[3]), seed[4], seed[5], seed[6]]
        else:
            vals = [None] * 7
        for col, v in enumerate(vals, 1):
            fmt = DATEF if col in (3, 4) else (MONEY if col in (5, 6, 7) else None)
            put(ws, row, col, v, fill=INPUT_FILL, fmt=fmt)
        put(ws, row, 8, f'=IF($A{row}="","",E{row}+F{row})', fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 9,
            f'=IF($A{row}="","",MIN(1,MAX(0,({A}!$B$3-C{row}+1)/MAX(1,D{row}-C{row}+1))))',
            fill=FORMULA_FILL, fmt=PCT)
        put(ws, row, 10,
            f'=IF($A{row}="","",SUMIFS(\'{SH_T}\'!$F${T_FIRST}:$F${T_LAST},'
            f'\'{SH_T}\'!$B${T_FIRST}:$B${T_LAST},$A{row},'
            f'\'{SH_T}\'!$G${T_FIRST}:$G${T_LAST},"نعم",'
            f'\'{SH_T}\'!$C${T_FIRST}:$C${T_LAST},">="&C{row},'
            f'\'{SH_T}\'!$C${T_FIRST}:$C${T_LAST},"<="&D{row}))',
            fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 11, f'=IF($A{row}="","",MAX(H{row}-J{row},0))',
            fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 12, f'=IF($A{row}="","",MAX(J{row}-H{row},0))',
            fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 13, f'=IF($A{row}="","",L{row}*G{row})',
            fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 14,
            f'=IF($A{row}="","",IF(OR(H{row}=0,I{row}=0),0,(J{row}/H{row})/I{row}))',
            fill=FORMULA_FILL, fmt='0.00')
        put(ws, row, 15,
            f'=IF($A{row}="","",IF(L{row}>0,"زيادة عن المشمول",'
            f'IF({A}!$B$3>D{row},"انتهت الفترة",'
            f'IF(N{row}>1,"استهلاك أسرع من الفترة","ضمن المشمول"))))',
            fill=FORMULA_FILL, align=CENTER)
    ws.sheet_properties.tabColor = PLUM

    # ===== أعمار-العمل-غير-المفوتر =====
    ws = wb.create_sheet(SH_WIP)
    setup_sheet(ws, "العمل غير المفوتر حسب قدمه — الفواتير تغطي الأقدم أولا (SAMPLE)",
                [26, 16, 20, 44])
    put(ws, 3, 1, "تاريخ الحساب من ورقة أعمار المستحقات", fill=PatternFill("solid", fgColor="F6ECD7"))
    put(ws, 3, 3, f"='{SH_A}'!B3", fill=FORMULA_FILL, fmt=DATEF, align=CENTER)
    header_row(ws, ["فئة قدم العمل غير المفوتر", "عدد القيود", "القيمة غير المفوترة", "ملاحظة"], row=5)
    wip_buckets = [("حتى 30 يوما", f'">="&{A}!$B$3-30', None, "حديث — فوتر في الدورة العادية"),
                   ("31-60 يوما", f'">="&{A}!$B$3-60', f'"<"&{A}!$B$3-30', "تابع سبب التأخير"),
                   ("61-90 يوما", f'">="&{A}!$B$3-90', f'"<"&{A}!$B$3-60', "اسأل قائد المشروع"),
                   ("أكثر من 90 يوما", None, f'"<"&{A}!$B$3-90', "الأقدم — قرار فوترة أو شطب")]
    for i, (label, lo, hi, note) in enumerate(wip_buckets):
        row = 6 + i
        crit = f'\'{SH_T}\'!$L${T_FIRST}:$L${T_LAST},">0"'
        if lo:
            crit += f',\'{SH_T}\'!$C${T_FIRST}:$C${T_LAST},{lo}'
        if hi:
            crit += f',\'{SH_T}\'!$C${T_FIRST}:$C${T_LAST},{hi}'
        put(ws, row, 1, label, fill=PatternFill("solid", fgColor="F6ECD7"), align=CENTER)
        put(ws, row, 2, f'=COUNTIFS({crit})', fill=FORMULA_FILL, fmt='0', align=CENTER)
        put(ws, row, 3, f'=SUMIFS(\'{SH_T}\'!$L${T_FIRST}:$L${T_LAST},{crit})',
            fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 4, note)
    put(ws, 10, 1, "إجمالي العمل غير المفوتر", fill=PatternFill("solid", fgColor="F6ECD7"), align=CENTER)
    put(ws, 10, 2, "=SUM(B6:B9)", fill=FORMULA_FILL, fmt='0', align=CENTER)
    put(ws, 10, 3, "=SUM(C6:C9)", fill=FORMULA_FILL, fmt=MONEY)
    ws.sheet_properties.tabColor = GOLD

    # ===== استغلال-المنفذين =====
    ws = wb.create_sheet(SH_UT)
    setup_sheet(ws, "استغلال كل منفذ: اسم المنفذ في الخلية الصفراء وباقي الأعمدة معادلات (SAMPLE)",
                [20, 16, 16, 14, 14, 16, 16])
    header_row(ws, ["المنفذ", "ساعات قابلة للفوترة", "ساعات غير قابلة للفوترة",
                    "إجمالي الساعات", "نسبة القابلة %", "قيمة الفوترة", "التكلفة"])
    for i in range(12):
        row = 3 + i
        put(ws, row, 1, ROLES[i] if i < len(ROLES) else None, fill=INPUT_FILL)
        put(ws, row, 2,
            f'=IF($A{row}="","",SUMIFS(\'{SH_T}\'!$F${T_FIRST}:$F${T_LAST},'
            f'\'{SH_T}\'!$E${T_FIRST}:$E${T_LAST},$A{row},'
            f'\'{SH_T}\'!$G${T_FIRST}:$G${T_LAST},"نعم"))', fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 3,
            f'=IF($A{row}="","",SUMIFS(\'{SH_T}\'!$F${T_FIRST}:$F${T_LAST},'
            f'\'{SH_T}\'!$E${T_FIRST}:$E${T_LAST},$A{row},'
            f'\'{SH_T}\'!$G${T_FIRST}:$G${T_LAST},"لا"))', fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 4, f'=IF($A{row}="","",B{row}+C{row})', fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 5, f'=IF($A{row}="","",IF(D{row}=0,0,B{row}/D{row}))',
            fill=FORMULA_FILL, fmt=PCT)
        put(ws, row, 6,
            f'=IF($A{row}="","",SUMIFS(\'{SH_T}\'!$J${T_FIRST}:$J${T_LAST},'
            f'\'{SH_T}\'!$E${T_FIRST}:$E${T_LAST},$A{row}))', fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 7,
            f'=IF($A{row}="","",SUMIFS(\'{SH_T}\'!$K${T_FIRST}:$K${T_LAST},'
            f'\'{SH_T}\'!$E${T_FIRST}:$E${T_LAST},$A{row}))', fill=FORMULA_FILL, fmt=MONEY)
    ws.sheet_properties.tabColor = GOLD

    # ===== إغلاق-المشاريع =====
    ws = wb.create_sheet(SH_CLO)
    setup_sheet(ws, "قائمة إغلاق المشاريع: الموانع تمنع الإكمال والمستحق تنبيه متابعة (SAMPLE)",
                [9, 30, 13, 16, 16, 16, 16, 16, 14])
    header_row(ws, ["الكود", "المشروع", "الحالة", "عمل غير مفوتر", "مراحل جاهزة للفوترة",
                    "متبقي دفعة مقدمة", "أوامر تغيير مقترحة", "مستحق على العميل (تنبيه)",
                    "جاهز للإغلاق"])
    for i in range(P_ROWS):
        row, prow = P_FIRST + i, P_FIRST + i
        put(ws, row, 1, f'=IF(\'{SH_P}\'!$A{prow}="","",\'{SH_P}\'!A{prow})',
            fill=FORMULA_FILL)
        put(ws, row, 2, f'=IF($A{row}="","",\'{SH_P}\'!B{prow})', fill=FORMULA_FILL)
        put(ws, row, 3, f'=IF($A{row}="","",\'{SH_P}\'!E{prow})',
            fill=FORMULA_FILL, align=CENTER)
        put(ws, row, 4, f'=IF($A{row}="","",\'{SH_P}\'!R{prow})',
            fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 5,
            f'=IF($A{row}="","",SUMIFS(\'{SH_M}\'!$F${M_FIRST}:$F${M_LAST},'
            f'\'{SH_M}\'!$A${M_FIRST}:$A${M_LAST},$A{row},'
            f'\'{SH_M}\'!$G${M_FIRST}:$G${M_LAST},"منجزة"))', fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 6, f'=IF($A{row}="","",\'{SH_P}\'!W{prow})',
            fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 7,
            f'=IF($A{row}="","",COUNTIFS(\'{SH_CO}\'!$A${CO_FIRST}:$A${CO_LAST},$A{row},'
            f'\'{SH_CO}\'!$J${CO_FIRST}:$J${CO_LAST},"مقترح"))',
            fill=FORMULA_FILL, fmt='0', align=CENTER)
        put(ws, row, 8, f'=IF($A{row}="","",\'{SH_P}\'!O{prow})',
            fill=FORMULA_FILL, fmt=MONEY)
        put(ws, row, 9,
            f'=IF($A{row}="","",IF(AND(D{row}<=0,E{row}<=0,F{row}<=0,G{row}=0),'
            f'"جاهز","غير جاهز"))', fill=FORMULA_FILL, align=CENTER)
    ws.sheet_properties.tabColor = "2E7D5B"

    # ===== الرئيسية (Home) أولًا =====
    ws = wb.create_sheet(SH_HOME, 0)
    setup_sheet(ws, "ProjectLedger — الرئيسية (SAMPLE) — الإصدار 4 — 01/01/2027", [38, 22, 60])
    put(ws, 2, 1, "ابدأ من هنا. الخلايا الصفراء للإدخال، والزرقاء فيها معادلات فلا تكتب فوقها. امسح بيانات SAMPLE من الخلايا الصفراء وأدخل بياناتك الفعلية. التواريخ بصيغة يوم/شهر/سنة.",
        fill=PatternFill("solid", fgColor="F6ECD7"))
    ws.merge_cells("A2:C2")
    links = [(SH_P, "المشاريع والعقود والتكلفة المخططة"), (SH_M, "مراحل الفوترة"),
             (SH_T, "الساعات والمهام"), (SH_I, "الفواتير ومتابعة التحصيل"),
             (SH_CO, "أوامر التغيير وقيمة العقد المعدلة"),
             (SH_RT, "استهلاك الساعات المدفوعة مقدما"),
             (SH_B, "التكلفة المخططة مقابل الفعلي"), (SH_CL, "ربحية العملاء"),
             (SH_A, "أعمار المستحقات على العملاء"),
             (SH_WIP, "العمل غير المفوتر حسب قدمه"), (SH_UT, "استغلال كل منفذ"),
             (SH_CLO, "قائمة إغلاق المشاريع"), (SH_D, "لوحة المؤشرات"),
             (SH_C, "فحوصات المطابقة"), (SH_GUIDE, "الدليل والشرح")]
    r = 4
    for name, desc in links:
        c = put(ws, r, 1, f"➜ {name}", fill=PatternFill("solid", fgColor="F6ECD7"))
        c.hyperlink = f"#'{name}'!A1"
        c.font = Font(name="Calibri", bold=True, color="55245F", size=12)
        put(ws, r, 3, desc)
        r += 1
    r += 1
    for label, ref, fmt in [("مبلغ الفواتير الصادرة", f"='{SH_D}'!B5", MONEY),
                            ("المستحق على العملاء", f"='{SH_D}'!B7", MONEY),
                            ("عمل منفذ لم تصدر به فاتورة", f"='{SH_D}'!B9", MONEY),
                            ("الجاهز للفوترة من المراحل المنجزة", f"='{SH_D}'!B21", MONEY),
                            ("متبقي التكلفة المخططة", f"='{SH_D}'!B24", MONEY),
                            ("قيمة العقود المعدلة", f"='{SH_D}'!B28", MONEY),
                            ("ساعات مدفوعة مقدما متبقية", f"='{SH_D}'!B30", MONEY)]:
        put(ws, r, 1, label, fill=PatternFill("solid", fgColor="F6ECD7"))
        put(ws, r, 2, ref, fill=FORMULA_FILL, fmt=fmt)
        r += 1
    ws.sheet_properties.tabColor = GOLD

    # ترتيب نهائي: الرئيسية أولا والدليل أخيرا
    order = [SH_HOME, SH_P, SH_M, SH_T, SH_I, SH_CO, SH_RT, SH_B, SH_CL, SH_A,
             SH_WIP, SH_UT, SH_CLO, SH_D, SH_C, SH_GUIDE]
    wb._sheets = [wb[n] for n in order]

    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "ProjectLedger — Services & Projects ERP (SAMPLE)"
    wb.properties.description = "Fictional SAMPLE data only."
    wb.active = wb[SH_HOME]
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else \
        Path(__file__).resolve().parent / "services-projects-erp.xlsx"
    print("Wrote", build(out))
