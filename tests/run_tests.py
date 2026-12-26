#!/usr/bin/env python3
"""Tests for ProjectLedger SAMPLE suite.

- Extracts the pure JS logic from index.html and runs assertions under node
  (seed totals, zero checks, aging boundaries, live-entry + earned cap).
- Responsive CSS markers (viewport, breakpoints, touch targets, 16px
  inputs, safe-area, overflow handling).
- Workbook structure/formulas with openpyxl; LibreOffice headless recalc
  verifies zero checks and no formula errors (if available).
- Forbidden-claims scan. Prints PASS/FAIL counts; exits non-zero on failure.
"""
import csv
import io
import json
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PASS = FAIL = 0
FAILURES = []


def check(name, cond, detail=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"PASS  {name}")
    else:
        FAIL += 1
        FAILURES.append(name)
        print(f"FAIL  {name}  {detail}")


html = (ROOT / "index.html").read_text(encoding="utf-8")
readme = (ROOT / "README.md").read_text(encoding="utf-8")
build_src = (ROOT / "build_workbook.py").read_text(encoding="utf-8")
preview = (ROOT / "preview.svg").read_text(encoding="utf-8")

m = re.search(r"/\*PURE_START\*/(.*?)/\*PURE_END\*/", html, re.S)
check("pure JS block extractable", bool(m))
script_m = re.search(r"<script>(.*?)</script>", html, re.S)
check("script block present", bool(script_m))
check("no external deps / no CDN",
      "<link" not in html.lower() and "jsdelivr" not in html.lower()
      and not re.findall(r'src\s*=\s*"https?://', html))
check("SAMPLE marked in app", html.count("SAMPLE") >= 5)
check("RTL Arabic app", 'lang="ar" dir="rtl"' in html)
check("localStorage persistence", "localStorage" in html)
check("CSV export/import present",
      "btnExportProjects" in html and "fileImport" in html and "parseCsvRows" in html)
check("v2 real-use markers",
      all(x in html for x in ["الإصدار 2 — 2026-12-27","modeBar","btnExportExcel",
      "btnBackup","btnRestore","guidePanel","importPreview","data-report",
      "validateProject","validateInvoice","validateTimeEntry","importSheets",
      "validateBackup","buildExcelXml","clientStatements","fInvStatus"])
      and 'mode:"empty"' in html and "اكتب: مسح" in html)
check("CRUD forms present", all(x in html for x in
      ["projectForm", "invoiceForm", "timeForm", "data-edit-project",
       "data-del-invoice", "data-edit-time"]))
check("print styles present", "@media print" in html and "@page" in html)

# ---------- responsive markers ----------
check("viewport meta + viewport-fit",
      'name="viewport"' in html and "width=device-width" in html
      and "viewport-fit=cover" in html)
for bp in ["1280px", "1024px", "820px", "768px", "480px", "360px"]:
    check(f"media query breakpoint {bp}", f"@media (max-width:{bp})" in html)
check("no horizontal page overflow", "overflow-x:hidden" in html)
check("tables scroll horizontally", ".table-wrap{overflow-x:auto" in html
      and "-webkit-overflow-scrolling:touch" in html)
check("touch targets >=44px", "min-height:44px" in html and "min-width:44px" in html)
check("inputs font-size 16px (iOS zoom)", bool(re.search(
      r"input,select,textarea\{[^}]*font-size:16px", html, re.S)))
check("safe-area insets", html.count("env(safe-area-inset") >= 4)
check("fluid grids (auto-fit minmax)", html.count("repeat(auto-fit,minmax(min(") >= 4)
check("fluid chart bars", "max-width:100%" in html and ".bar-fill" in html)
check("fluid type (clamp)", "clamp(" in html)

# ---------- README / preview / CSV ----------
check("README v2 real-use + live link",
      "https://ahmedezzat72.github.io/services-projects-erp/" in readme
      and "الإصدار 2 — 2026-12-27" in readme and "بداية فارغة" in readme)
check("README portfolio + GitHub links",
      "https://ahmedezzat72.github.io/" in readme
      and "https://github.com/ahmedezzat72" in readme)
check("README illustration note + honest SAMPLE",
      "ليست لقطة شاشة" in readme and "SAMPLE" in readme)
check("README AI-assistance + designer honesty",
      "بمساعدة الذكاء الاصطناعي" in readme and "أحمد عزت أحمد" in readme
      and "Cairo & Remote" in readme)
check("preview is SAMPLE illustration, not screenshot",
      "SAMPLE" in preview and "not a screenshot" in preview
      and "181,000" in preview and "165,800" in preview)
rows = list(csv.DictReader(io.StringIO(
    (ROOT / "sample-data.csv").read_text(encoding="utf-8"))))
check("sample-data.csv 12 SAMPLE projects", len(rows) == 12
      and all(r["sample"] == "SAMPLE" for r in rows))
check("sample-data.csv contract sum matches seed",
      sum(float(r["contract_value"]) for r in rows) == 1194000)
check("sample-data.csv codes P01..P12",
      [r["code"] for r in rows] == [f"P{i:02d}" for i in range(1, 13)])

# ---------- forbidden claims ----------
FORBIDDEN = ["POS", "Odoo", "SAP", "Oracle", "QuickBooks", "Xero", "Power BI",
             "IFRS", "CMA", "ACCA", "Excel Specialist", "Senior Accountant",
             "Chief Accountant", "خبير ضرائب", "راتب", "مرتب", "Shebin",
             "شبين"]
blob = html + readme + build_src
# word-boundary match so e.g. مرتب inside مرتبطة (related) is not a hit
hits = [w for w in FORBIDDEN
        if re.search(r"(?<![\w\u0600-\u06FF])" + re.escape(w) +
                     r"(?![\w\u0600-\u06FF])", blob)]
check("no forbidden claims", not hits, f"found {hits}")

# ---------- JS logic via node ----------
node = shutil.which("node")
check("node available", bool(node))
if node and script_m:
    with tempfile.TemporaryDirectory() as td:
        js = Path(td) / "app.js"
        js.write_text(script_m.group(1), encoding="utf-8")
        r = subprocess.run([node, "--check", str(js)],
                           capture_output=True, text=True)
        check("JS syntax check (node --check)", r.returncode == 0, r.stderr[:400])

if node and m:
    harness = m.group(1) + r"""
const out = {};
const seed = seedData("2026-12-26");
out.nProjects = seed.projects.length;
out.nInvoices = seed.invoices.length;
out.nTime = seed.timeEntries.length;
const st = computeState(seed.projects, seed.invoices, seed.timeEntries, "2026-12-26");
out.tot = st.totals; out.aging = st.aging; out.agingCount = st.agingCount;
out.checks = zeroChecks(seed.projects, seed.invoices, seed.timeEntries, "2026-12-26")
  .map(c => c.value);
out.buckets = ["2026-12-27","2026-12-26","2026-12-25","2026-11-26","2026-11-25",
               "2026-10-27","2026-10-26","2026-09-27","2026-09-26"]
  .map(d => agingBucket(d, "2026-12-26"));
out.statuses = [
  invoiceStatus({amount:100,collected:100,due:"2026-12-01"}, "2026-12-26"),
  invoiceStatus({amount:100,collected:40,due:"2027-01-10"}, "2026-12-26"),
  invoiceStatus({amount:100,collected:0,due:"2027-01-10"}, "2026-12-26"),
  invoiceStatus({amount:100,collected:10,due:"2026-12-20"}, "2026-12-26")];
// live entry: earned capped at contract, WIP then overbilled
const p = [{id:"x1",code:"PX",name:"Live",client:"C",type:"تنفيذ",status:"جارٍ",
  contractValue:10000,hourlyRate:600,retainerReceived:3000,retainerApplied:1000,
  directCosts:500}];
const te = [{id:"t1",projectId:"x1",date:"2026-12-20",task:"t",person:"r",
  hours:20,billable:"yes",rate:600,costRate:300},
  {id:"t2",projectId:"x1",date:"2026-12-21",task:"t",person:"r",
  hours:5,billable:"no",rate:600,costRate:300}];
let inv = [{id:"i1",number:"I1",projectId:"x1",issue:"2026-12-22",
  due:"2027-01-05",amount:4000,collected:1000}];
let s2 = computeState(p, inv, te, "2026-12-26");
out.live = {earned:s2.totals.earned, wip:s2.totals.wip, ar:s2.totals.ar,
  held:s2.totals.retainerHeld, cost:s2.totals.cost, margin:s2.totals.margin,
  util:s2.totals.utilization,
  checks:zeroChecks(p, inv, te, "2026-12-26").map(c=>c.value)};
inv.push({id:"i2",number:"I2",projectId:"x1",issue:"2026-12-23",
  due:"2027-01-06",amount:8000,collected:0});
s2 = computeState(p, inv, te, "2026-12-26");
out.live2 = {wip:s2.totals.wip, over:s2.totals.overbilled,
  checks:zeroChecks(p, inv, te, "2026-12-26").map(c=>c.value)};
// empty state stays zero
out.emptyChecks = zeroChecks([], [], [], "2026-12-26").map(c=>c.value);

// v2: validation
out.valDup = validateProject({code:"p01",name:"x",client:"y",type:"تنفيذ",status:"جارٍ",
  contractValue:1,hourlyRate:1,retainerReceived:0,retainerApplied:5,directCosts:0,
  start:"2026-02-01",end:"2026-01-01"}, seed.projects, null).errors.length;
out.valInv = validateInvoice({number:"INV-1001",projectId:seed.projects[0].id,
  issue:"2026-12-10",due:"2026-12-01",amount:100,collected:200},
  seed.projects, seed.invoices, null).errors.length;
out.valInvWarn = validateInvoice({number:"INV-NEW",projectId:seed.projects[3].id,
  issue:"2026-12-10",due:"2027-01-01",amount:1000,collected:0},
  seed.projects, seed.invoices, null).warnings.length;
out.valTime = validateTimeEntry({projectId:seed.projects[0].id,date:"2026-13-01",
  task:"",hours:0,billable:"maybe",rate:-1,costRate:0}, seed.projects).errors.length;
// v2: Arabic-header import with numbered errors
const imp = importSheets([
  [["الكود","اسم المشروع","العميل","كود العميل","النوع","الحالة","قيمة العقد","سعر ساعة الفوترة","البداية","النهاية"],
   ["PX1","مشروع فعلي","عميل فعلي","CX1","تنفيذ","جارٍ","٥٠٠٠٠","700","2026-12-01","2027-03-01"],
   ["PX1","مكرر","عميل","CX1","تنفيذ","جارٍ","1000","700","",""]],
  [["رقم الفاتورة","كود المشروع","تاريخ الإصدار","تاريخ الاستحقاق","المبلغ","المحصّل"],
   ["INV-X1","PX1","2026-12-05","2027-01-05","20000","5000"],
   ["INV-X2","ZZZ","2026-12-05","2027-01-05","1000","0"]],
  [["كود المشروع","التاريخ","المهمة","المنفذ","الساعات","قابلة للفوترة","سعر الفوترة","تكلفة الساعة"],
   ["PX1","2026-12-06","شغل فعلي","محاسب","10","نعم","700","300"]]
], []);
out.imp = {p:imp.projects.length, i:imp.invoices.length, t:imp.timeEntries.length,
  errs:imp.errors, contract:imp.projects[0].contractValue};
// v2: backup round-trip + rejection
const bk = makeBackup({projects:seed.projects,invoices:seed.invoices,
  timeEntries:seed.timeEntries,asOf:"2026-12-26",mode:"sample"});
const rt = validateBackup(JSON.parse(JSON.stringify(bk)));
out.backup = {ok:rt.ok, p:rt.projects.length, i:rt.invoices.length, t:rt.timeEntries.length,
  bad:validateBackup({app:"other"}).ok};
const xml = buildExcelXml({projects:seed.projects,invoices:seed.invoices,
  timeEntries:seed.timeEntries}, "2026-12-26");
out.xml = {sheets:(xml.match(/<Worksheet /g)||[]).length,
  hasClient:xml.includes("كشوف العملاء"), hasAging:xml.includes("أعمار الذمم")};
out.clients = clientStatements(seed.projects, seed.invoices, seed.timeEntries, "2026-12-26")
  .reduce((a,g)=>a+g.ar,0);
console.log(JSON.stringify(out));
"""
    with tempfile.TemporaryDirectory() as td:
        hp = Path(td) / "harness.js"
        hp.write_text(harness, encoding="utf-8")
        r = subprocess.run([node, str(hp)], capture_output=True, text=True)
        check("node harness runs", r.returncode == 0, r.stderr[:400])
        if r.returncode == 0:
            o = json.loads(r.stdout)
            t = o["tot"]
            check("seed counts 12/18/45",
                  (o["nProjects"], o["nInvoices"], o["nTime"]) == (12, 18, 45))
            expected = {"contract": 1194000, "billed": 702000, "collected": 521000,
                        "ar": 181000, "earned": 861300, "wip": 165800,
                        "overbilled": 6500, "cost": 585870, "margin": 116130,
                        "marginPct": 16.54, "retainerReceived": 215000,
                        "retainerApplied": 133000, "retainerHeld": 82000,
                        "billableHours": 1169, "nonBillableHours": 191,
                        "totalHours": 1360, "utilization": 85.96,
                        "remainingToBill": 492000, "overdueAmount": 142000,
                        "overdueCount": 6}
            for k, v in expected.items():
                check(f"seed total {k}={v}", t[k] == v, f"got {t[k]}")
            check("seed aging buckets", o["aging"] == {
                "غير مستحق": 39000, "1-30": 37000, "31-60": 25000,
                "61-90": 40000, "أكثر من 90": 40000}, str(o["aging"]))
            check("seed zero checks all 0.00",
                  len(o["checks"]) == 6 and all(v == 0 for v in o["checks"]),
                  str(o["checks"]))
            check("aging bucket boundaries", o["buckets"] == [
                "غير مستحق", "غير مستحق", "1-30", "1-30", "31-60",
                "31-60", "61-90", "61-90", "أكثر من 90"], str(o["buckets"]))
            check("invoice statuses", o["statuses"] ==
                  ["مسددة", "جزئية", "مفتوحة", "متأخرة"], str(o["statuses"]))
            lv = o["live"]
            check("live entry earned capped at contract", lv["earned"] == 10000)
            check("live entry WIP/AR/held", (lv["wip"], lv["ar"], lv["held"])
                  == (6000, 3000, 2000), str(lv))
            check("live entry cost/margin/util",
                  (lv["cost"], lv["margin"], lv["util"]) == (8000, -4000, 80))
            check("live entry checks zero", all(v == 0 for v in lv["checks"]))
            check("overbilled flips WIP to 0",
                  o["live2"]["wip"] == 0 and o["live2"]["over"] == 2000
                  and all(v == 0 for v in o["live2"]["checks"]))
            check("empty state checks zero",
                  all(v == 0 for v in o["emptyChecks"]))
            check("v2 project validation catches dup/retainer/dates",
                  o["valDup"] >= 3, str(o["valDup"]))
            check("v2 invoice validation catches dup/due/overcollect",
                  o["valInv"] >= 3, str(o["valInv"]))
            check("v2 invoice over-contract warning", o["valInvWarn"] >= 1)
            check("v2 time validation catches bad date/hours/billable",
                  o["valTime"] >= 4, str(o["valTime"]))
            check("v2 Arabic import projects/invoices/time + Arabic numerals",
                  (o["imp"]["p"], o["imp"]["i"], o["imp"]["t"]) == (1, 1, 1)
                  and o["imp"]["contract"] == 50000, str(o["imp"]))
            check("v2 import numbered row errors",
                  len(o["imp"]["errs"]) == 2
                  and all("صف" in e for e in o["imp"]["errs"]), str(o["imp"]["errs"]))
            check("v2 JSON backup round-trip + foreign rejection",
                  o["backup"]["ok"] and o["backup"]["p"] == 12
                  and o["backup"]["i"] == 18 and o["backup"]["t"] == 45
                  and o["backup"]["bad"] is False, str(o["backup"]))
            check("v2 Excel XML 6 sheets incl aging + client statements",
                  o["xml"]["sheets"] == 6 and o["xml"]["hasClient"]
                  and o["xml"]["hasAging"], str(o["xml"]))
            check("v2 client statements AR ties to total",
                  o["clients"] == 181000, str(o["clients"]))

# ---------- workbook structure ----------
from openpyxl import load_workbook
xlsx = ROOT / "services-projects-erp.xlsx"
check("workbook exists", xlsx.exists())
wb = load_workbook(xlsx)
expected_sheets = ["شرح", "مشاريع-عقود", "ساعات-مهام", "فواتير-تحصيل",
                   "أعمار AR", "لوحة", "فحوصات"]
check("7 Arabic sheets", wb.sheetnames == expected_sheets, str(wb.sheetnames))
check("workbook no external links", not getattr(wb, "_external_links", []))
with zipfile.ZipFile(xlsx) as z:
    check("no macros (no vbaProject)",
          not any("vbaProject" in n for n in z.namelist()))
for name in expected_sheets:
    ws = wb[name]
    check(f"sheet RTL: {name}", ws.sheet_view.rightToLeft is True)
    check(f"sheet A4 landscape: {name}",
          ws.page_setup.orientation == "landscape"
          and str(ws.page_setup.paperSize) == str(ws.PAPERSIZE_A4))
for name in ["مشاريع-عقود", "ساعات-مهام", "فواتير-تحصيل", "لوحة", "فحوصات"]:
    ws = wb[name]
    check(f"freeze panes: {name}", bool(ws.freeze_panes))
    check(f"auto filter: {name}", bool(ws.auto_filter.ref))
ws = wb["مشاريع-عقود"]
check("yellow input / blue formula fills",
      ws["A3"].fill.fgColor.rgb.endswith("FFF3B0")
      and ws["M3"].fill.fgColor.rgb.endswith("DCE9F7"))
formulas = " ".join(str(c.value) for row in wb["مشاريع-عقود"].iter_rows()
                    for c in row if isinstance(c.value, str)
                    and c.value.startswith("="))
check("project SUMIFS formulas", formulas.count("SUMIFS") >= 30)
check("earned cap MIN + WIP MAX formulas",
      "MIN(F3,P3)" in formulas and "MAX(Q3-M3,0)" in formulas)
check("spare project rows have formulas", isinstance(ws["M32"].value, str)
      and ws["M32"].value.startswith("="))
check("data validations present",
      len(wb["مشاريع-عقود"].data_validations.dataValidation) >= 2
      and len(wb["ساعات-مهام"].data_validations.dataValidation) >= 1)
aging_f = " ".join(str(c.value) for row in wb["أعمار AR"].iter_rows()
                   for c in row if isinstance(c.value, str))
check("aging SUMIFS/COUNTIFS", "SUMIFS" in aging_f and "COUNTIFS" in aging_f)
check("as-of date cell present", wb["أعمار AR"]["B3"].value is not None)

# ---------- LibreOffice recalc ----------
soffice = shutil.which("soffice") or shutil.which("libreoffice")
if soffice:
    with tempfile.TemporaryDirectory() as td:
        r = subprocess.run([soffice, "--headless", "--calc", "--convert-to",
                            "xlsx", "--outdir", td, str(xlsx)],
                           capture_output=True, text=True, timeout=180)
        converted = Path(td) / "services-projects-erp.xlsx"
        check("LibreOffice recalc converts", r.returncode == 0
              and converted.exists(), (r.stdout + r.stderr)[:400])
        if converted.exists():
            wb2 = load_workbook(converted, data_only=True)
            vals = [wb2["فحوصات"].cell(row=rw, column=2).value
                    for rw in range(3, 9)]
            check("recalculated zero checks = 0",
                  all(v is not None and abs(v) < 0.005 for v in vals), str(vals))
            dash = wb2["لوحة"]
            check("recalculated dashboard billed/AR/WIP",
                  abs(dash["B5"].value - 702000) < 0.01
                  and abs(dash["B7"].value - 181000) < 0.01
                  and abs(dash["B9"].value - 165800) < 0.01,
                  f"{dash['B5'].value} {dash['B7'].value} {dash['B9'].value}")
            check("recalculated aging total = AR",
                  abs(wb2["أعمار AR"]["B11"].value - 181000) < 0.01)
            errors = []
            for ws2 in wb2.worksheets:
                for row in ws2.iter_rows():
                    for c in row:
                        if isinstance(c.value, str) and c.value.startswith("#"):
                            errors.append(f"{ws2.title}!{c.coordinate}={c.value}")
            check("no formula errors after recalc", not errors,
                  "; ".join(errors[:8]))
else:
    print("SKIP  LibreOffice not available")

print(f"\n{PASS} passed, {FAIL} failed")
if FAILURES:
    print("Failures:", ", ".join(FAILURES))
sys.exit(1 if FAIL else 0)

