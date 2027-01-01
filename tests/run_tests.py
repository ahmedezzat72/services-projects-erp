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
check("v4 real-use markers",
      all(x in html for x in ["الإصدار 4 — 01/01/2027","modeBar","btnExportExcel",
      "btnBackup","btnRestore","guidePanel","importPreview","data-report",
      "validateProject","validateInvoice","validateTimeEntry","importSheets",
      "validateBackup","buildExcelXml","clientStatements","fInvStatus",
      "milestoneForm","milestonesTable","budgetTable","clientTable","followTable",
      "validateMilestone","collectionFollowUps","wipAging","migrateState",
      "btnTheme",'data-theme="dark"',"btnExportMilestones","pBudgetCost","iPromise",
      "changeOrderForm","retainerForm","changeOrdersTable","retainersTable",
      "wipBuckets","utilTable","closureTable","validateChangeOrder",
      "validateRetainer","retainerBurndowns","wipAgingBuckets",
      "personUtilization","closureReadiness","btnExportChangeOrders",
      "btnExportRetainers","لا يمكن إكمال المشروع"])
      and 'mode:"empty"' in html and "اكتب كلمة: مسح" in html)
check("no shadda in app/readme/workbook text", "ّ" not in html+readme+build_src+preview)
check("dates shown day/month/year in app", "29/12/2026" in html and "fmtDateDMY" in html
      and "يوم/شهر/سنة" in html)
check("dark mode persisted + no CDN theme",
      "projectLedger.theme" in html and 'html[data-theme="dark"]' in html)
check("CRUD forms present", all(x in html for x in
      ["projectForm", "invoiceForm", "timeForm", "milestoneForm",
       "data-edit-project", "data-del-invoice", "data-edit-time",
       "data-edit-milestone", "data-del-milestone", "changeOrderForm",
       "retainerForm", "data-edit-change-order", "data-del-retainer"]))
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
check("README v4 real-use + live link",
      "https://ahmedezzat72.github.io/services-projects-erp/" in readme
      and "الإصدار 4 — 01/01/2027" in readme and "يبدأ فارغا" in readme
      and "أوامر التغيير" in readme and "الساعات المدفوعة مقدما" in readme
      and "مراحل" in readme and "التكلفة المخططة" in readme
      and "يوم/شهر/سنة" in readme)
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
check("sample-data.csv dates are DD/MM/YYYY",
      all(re.fullmatch(r"\d{2}/\d{2}/\d{4}", r["start"])
          and re.fullmatch(r"\d{2}/\d{2}/\d{4}", r["end"]) for r in rows))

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
const st = computeState(seed.projects, seed.invoices, seed.timeEntries, "2026-12-26", seed.milestones, seed.changeOrders, seed.retainers);
out.tot = st.totals; out.aging = st.aging; out.agingCount = st.agingCount;
out.nMs = seed.milestones.length;
out.checks = zeroChecks(seed.projects, seed.invoices, seed.timeEntries, "2026-12-26", seed.milestones, seed.changeOrders, seed.retainers)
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
const p = [{id:"x1",code:"PX",name:"Live",client:"C",type:"تنفيذ",status:"قيد التنفيذ",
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
out.valDup = validateProject({code:"p01",name:"x",client:"y",type:"تنفيذ",status:"قيد التنفيذ",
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
   ["PX1","مشروع فعلي","عميل فعلي","CX1","تنفيذ","جارٍ","٥٠٠٠٠","700","01/12/2026","01/03/2027"],
   ["PX1","مكرر","عميل","CX1","تنفيذ","قيد التنفيذ","1000","700","",""]],
  [["رقم الفاتورة","كود المشروع","تاريخ الإصدار","تاريخ الاستحقاق","المبلغ","المحصّل"],
   ["INV-X1","PX1","05/12/2026","05/01/2027","20000","5000"],
   ["INV-X2","ZZZ","2026-12-05","2027-01-05","1000","0"]],
  [["كود المشروع","التاريخ","المهمة","المنفذ","الساعات","قابلة للفوترة","سعر الفوترة","تكلفة الساعة"],
   ["PX1","06/12/2026","شغل فعلي","محاسب","10","نعم","700","300"]]
], []);
out.imp = {p:imp.projects.length, i:imp.invoices.length, t:imp.timeEntries.length,
  errs:imp.errors, contract:imp.projects[0].contractValue};
// v2: backup round-trip + rejection
const bk = makeBackup({projects:seed.projects,invoices:seed.invoices,
  timeEntries:seed.timeEntries,milestones:seed.milestones,
  changeOrders:seed.changeOrders,retainers:seed.retainers,asOf:"2026-12-26",mode:"sample"});
const rt = validateBackup(JSON.parse(JSON.stringify(bk)));
out.backup = {ok:rt.ok, p:rt.projects.length, i:rt.invoices.length, t:rt.timeEntries.length,
  m:rt.milestones.length, co:rt.changeOrders.length, rt:rt.retainers.length,
  version:bk.version,
  bad:validateBackup({app:"other"}).ok,
  v2ok:validateBackup({app:"services-projects-erp",version:2,projects:seed.projects,
    invoices:seed.invoices,timeEntries:seed.timeEntries}).ok,
  v3ok:validateBackup({app:"services-projects-erp",version:3,projects:seed.projects,
    invoices:seed.invoices,timeEntries:seed.timeEntries,milestones:seed.milestones}).ok};
const xml = buildExcelXml({projects:seed.projects,invoices:seed.invoices,
  timeEntries:seed.timeEntries,milestones:seed.milestones,
  changeOrders:seed.changeOrders,retainers:seed.retainers}, "2026-12-26");
out.xml = {sheets:(xml.match(/<Worksheet /g)||[]).length,
  hasClient:xml.includes("كشوف العملاء"), hasAging:xml.includes("أعمار المستحقات"),
  hasMs:xml.includes("مراحل الفوترة"), hasBudget:xml.includes("التكلفة المخططة مقابل الفعلية"),
  hasFollow:xml.includes("متابعة التحصيل"),
  hasCo:xml.includes("أوامر التغيير"), hasRt:xml.includes("الساعات المدفوعة مقدما"),
  hasWipAge:xml.includes("أعمار العمل غير المفوتر"),
  hasUtil:xml.includes("استغلال المنفذين"), hasClosure:xml.includes("إغلاق المشاريع")};
out.clients = clientStatements(seed.projects, seed.invoices, seed.timeEntries, "2026-12-26", seed.milestones, seed.changeOrders)
  .reduce((a,g)=>a+g.ar,0);
out.clientMargin = clientStatements(seed.projects, seed.invoices, seed.timeEntries, "2026-12-26", seed.milestones, seed.changeOrders)
  .reduce((a,g)=>a+g.margin,0);
// v3: milestone validation + derived states + import
out.valMs = validateMilestone({projectId:seed.projects[0].id,title:"",due:"2026-13-01",
  amount:-5,status:"؟"}, seed.projects, seed.milestones, null).errors.length;
out.valMsWarn = validateMilestone({projectId:seed.projects[9].id,title:"زيادة",
  due:"2027-02-01",amount:999999,status:"مخططة"}, seed.projects, seed.milestones, null).warnings.length;
out.msStates = [milestoneState({status:"مخططة",due:"2026-12-20"},"2026-12-26"),
  milestoneState({status:"مخططة",due:"2027-01-05"},"2026-12-26"),
  milestoneState({status:"منجزة",due:"2026-12-01"},"2026-12-26"),
  milestoneState({status:"مفوترة",due:"2026-12-01"},"2026-12-26")];
const impMs = importSheets([[["كود المشروع","اسم المرحلة","موعد المرحلة","مبلغ المرحلة","حالة المرحلة"],
  ["P01","مرحلة مستوردة","2027-01-15","10000","منجزة"],
  ["ZZZ","خاطئة","2027-01-15","1000","مخططة"]]], seed.projects);
out.impMs = {m:impMs.milestones.length, errs:impMs.errors.length};
// v3: follow-ups, wip aging, budget state, migration
out.fuBroken = collectionFollowUps(seed.projects, seed.invoices, "2026-12-26")
  .filter(x=>x.promiseBroken).length;
out.wipOldest = wipAging(seed.projects, seed.invoices, seed.timeEntries, "2026-12-26", seed.milestones)[0].ageDays;
out.nCo = seed.changeOrders.length; out.nRt = seed.retainers.length;
out.budgetStates = Object.values(st.byProject).map(s=>s.budgetState);
const migrated = migrateState(JSON.parse(JSON.stringify(
  {projects:[{id:"a",code:"A"}],invoices:[{id:"i"}],timeEntries:[]})));
out.migrated = {ms:migrated.milestones.length, budget:migrated.projects[0].budgetCost,
  owner:migrated.invoices[0].followOwner,
  co:migrated.changeOrders.length, rt:migrated.retainers.length};

// dates: DMY + ISO + Excel serial + Arabic month, display DMY
out.dateParse = [parseDateLoose("29/12/2026"), parseDateLoose("2026-12-29"),
  parseDateLoose(46385), parseDateLoose("46385"), parseDateLoose("29 ديسمبر 2026"),
  parseDateLoose("31/02/2026"), fmtDateDMY("2026-12-29"), fmtDateDMY(46385)];
out.numParse = [parseNumberLoose("1,234.50"), parseNumberLoose("(1,234.50)"),
  parseNumberLoose("١٢٣٤٫٥"), parseNumberLoose("500 ج")];
// semicolon CSV (Egyptian Excel) with DMY dates
const semi = parseCsvRows("الكود;اسم المشروع;العميل;قيمة العقد;تاريخ البداية\nPX9;مشروع;عميل;10000;29/12/2026");
const impSemi = importSheets([semi], []);
out.semi = {p:impSemi.projects.length, start:impSemi.projects[0] && impSemi.projects[0].start,
  contract:impSemi.projects[0] && impSemi.projects[0].contractValue, errs:impSemi.errors};
// REAL round-trip: own Excel export -> parse sheets -> re-import -> totals equal
function sheetsFromXmlForTest(xmlText){
  return xmlText.split("<Worksheet ").slice(1).map(function(part){
    const rows=[];
    part.split("<Row").slice(1).forEach(function(rp){
      const cells=[];
      rp.split("<Cell").slice(1).forEach(function(cp){
        const mm=cp.match(/<Data[^>]*>([^<]*)<\/Data>/);
        cells.push(mm?mm[1]:"");
        const mg=cp.match(/MergeAcross="(\d+)"/);
        if(mg) for(let k=0;k<Number(mg[1]);k++) cells.push("");
      });
      if(cells.some(c=>String(c).trim()!=="")) rows.push(cells);
    });
    return rows;
  });
}
const rtImp = importSheets(sheetsFromXmlForTest(xml), []);
const rtSt = computeState(rtImp.projects||[], rtImp.invoices||[],
  rtImp.timeEntries||[], "2026-12-26", rtImp.milestones||[],
  rtImp.changeOrders||[], rtImp.retainers||[]);
out.roundTrip = {errs:rtImp.errors, p:(rtImp.projects||[]).length,
  i:(rtImp.invoices||[]).length, t:(rtImp.timeEntries||[]).length,
  m:(rtImp.milestones||[]).length, co:(rtImp.changeOrders||[]).length,
  rt:(rtImp.retainers||[]).length, tot:rtSt.totals,
  follow:(rtImp.invoices||[]).filter(x=>x.followOwner||x.promiseDate).length,
  firstStart:rtImp.projects && rtImp.projects[0] && rtImp.projects[0].start,
  types:(rtImp.projects||[]).every(x=>typeof x.contractValue==="number")
    && (rtImp.invoices||[]).every(x=>typeof x.amount==="number")};
out.xmlTyped = {dateStyle:xml.includes('ss:Format="dd/mm/yyyy"'),
  dateTime:xml.includes('ss:Type="DateTime">2026-'),
  number:xml.includes('ss:Type="Number">180000'),
  noTextIsoDate:!/<Data ss:Type="String">\d{4}-\d{2}-\d{2}/.test(xml),
  titleDmy:xml.includes("حتى 26/12/2026")};

// v4: change orders, retainer burn-down, WIP buckets, closure, utilisation
out.v4 = {};
const wb4 = wipAgingBuckets(seed.projects, seed.invoices, seed.timeEntries,
  "2026-12-26", seed.milestones, seed.changeOrders);
out.v4.wipBuckets = wb4.buckets; out.v4.wipCounts = wb4.counts;
const rb4 = retainerBurndowns(seed.projects, seed.timeEntries, seed.retainers, "2026-12-26");
out.v4.rbTot = rb4.totals;
out.v4.rbRows = rb4.rows.map(x => ({code:x.project.code, used:x.used,
  rem:x.remaining, over:x.overageHours, overVal:x.overageValue, burn:x.burnRate}));
out.v4.pu = personUtilization(seed.timeEntries)
  .map(g => ({person:g.person, total:g.totalHours, util:g.utilization}));
const cr4 = closureReadiness(seed.projects, seed.invoices, seed.timeEntries,
  "2026-12-26", seed.milestones, seed.changeOrders, seed.retainers);
out.v4.ready = cr4.filter(x => x.ready).map(x => x.project.code);
out.v4.blocked = cr4.filter(x => !x.ready).length;
// self-approval rejected; approved by another person accepted; pending no effect
out.v4.selfApprove = validateChangeOrder({number:"CO-99",projectId:seed.projects[0].id,
  title:"x",requester:"محاسب",approver:"محاسب",requestedDate:"2026-12-01",
  decisionDate:"2026-12-02",amount:1000,budgetDelta:0,status:"معتمد"},
  seed.projects, seed.changeOrders, null).errors;
out.v4.noApprover = validateChangeOrder({number:"CO-98",projectId:seed.projects[0].id,
  title:"x",requester:"محاسب",approver:"",requestedDate:"2026-12-01",
  decisionDate:"2026-12-02",amount:1000,budgetDelta:0,status:"معتمد"},
  seed.projects, seed.changeOrders, null).errors.length;
out.v4.dupCo = validateChangeOrder({number:"co-01",projectId:seed.projects[0].id,
  title:"x",requester:"a",approver:"b",requestedDate:"2026-12-01",
  decisionDate:"2026-12-02",amount:1000,budgetDelta:0,status:"معتمد"},
  seed.projects, seed.changeOrders, null).errors.length;
out.v4.rtBad = validateRetainer({projectId:seed.projects[0].id,title:"x",
  periodStart:"2026-12-10",periodEnd:"2026-12-01",includedHours:-5,
  rolloverHours:0,overageRate:0}, seed.projects, seed.retainers, null).errors.length;
// Arabic import of change orders + retainers with numbered errors
const imp4 = importSheets([
  [["كود المشروع","رقم أمر التغيير","عنوان التغيير","طالب التغيير","معتمد التغيير",
    "تاريخ الطلب","تاريخ القرار","مبلغ التغيير","حالة أمر التغيير"],
   ["P01","CO-50","تغيير مستورد","محاسب","مدير العميل","01/12/2026","02/12/2026","7000","معتمد"],
   ["P01","CO-51","اعتماد ذاتي","محاسب","محاسب","01/12/2026","02/12/2026","1000","معتمد"]],
  [["كود المشروع","عنوان الساعات المدفوعة مقدما","بداية الفترة","نهاية الفترة",
    "ساعات مشمولة","ساعات مرحلة","سعر ساعة الزيادة"],
   ["P03","اتفاق مستورد","01/12/2026","31/12/2026","40","4","650"],
   ["ZZZ","خاطئ","01/12/2026","31/12/2026","10","0","0"]]
], seed.projects);
out.v4.imp = {co:imp4.changeOrders.length, rt:imp4.retainers.length,
  errs:imp4.errors};
// old WIP lands in >90 bucket (synthetic, FIFO)
const oldP = [{id:"op",code:"OP",name:"old",client:"c",type:"تنفيذ",status:"قيد التنفيذ",
  contractValue:100000,hourlyRate:1000,retainerReceived:0,retainerApplied:0,directCosts:0}];
const oldTe = [{id:"ot",projectId:"op",date:"2026-08-01",task:"t",person:"محاسب",
  hours:10,billable:"yes",rate:1000,costRate:300}];
out.v4.oldWip = wipAgingBuckets(oldP, [], oldTe, "2026-12-26", [], []).buckets;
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
                        "remainingToBill": 521000, "overdueAmount": 142000,
                        "overdueCount": 6}
            for k, v in expected.items():
                check(f"seed total {k}={v}", t[k] == v, f"got {t[k]}")
            check("seed aging buckets", o["aging"] == {
                "غير مستحق": 39000, "1-30": 37000, "31-60": 25000,
                "61-90": 40000, "أكثر من 90": 40000}, str(o["aging"]))
            check("seed zero checks all 0.00",
                  len(o["checks"]) == 14 and all(v == 0 for v in o["checks"]),
                  str(o["checks"]))
            check("v3 seed milestones ready/overdue/budget",
                  o["nMs"] == 21 and t["msReady"] == 145000
                  and t["msOverdue"] == 33000 and t["budgetCost"] == 753000
                  and t["budgetRemaining"] == 167130, str(t))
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
            check("v4 JSON backup round-trip + v2/v3 accepted + foreign rejection",
                  o["backup"]["ok"] and o["backup"]["p"] == 12
                  and o["backup"]["i"] == 18 and o["backup"]["t"] == 45
                  and o["backup"]["m"] == 21 and o["backup"]["co"] == 6
                  and o["backup"]["rt"] == 3 and o["backup"]["version"] == 4
                  and o["backup"]["v2ok"] and o["backup"]["v3ok"]
                  and o["backup"]["bad"] is False,
                  str(o["backup"]))
            check("v4 Excel XML 14 sheets incl change orders/retainers/closure",
                  o["xml"]["sheets"] == 14 and o["xml"]["hasClient"]
                  and o["xml"]["hasAging"] and o["xml"]["hasMs"]
                  and o["xml"]["hasBudget"] and o["xml"]["hasFollow"]
                  and o["xml"]["hasCo"] and o["xml"]["hasRt"]
                  and o["xml"]["hasWipAge"] and o["xml"]["hasUtil"]
                  and o["xml"]["hasClosure"], str(o["xml"]))
            check("v3 milestone validation + over-contract warning",
                  o["valMs"] >= 4 and o["valMsWarn"] >= 1, str(o["valMs"]))
            check("v3 milestone derived states", o["msStates"] ==
                  ["متأخرة", "قريبة", "جاهزة للفوترة", "مفوترة"], str(o["msStates"]))
            check("v3 milestone Arabic import + numbered error",
                  o["impMs"]["m"] == 1 and o["impMs"]["errs"] == 1, str(o["impMs"]))
            check("v3 follow-up broken promises + wip aging",
                  o["fuBroken"] >= 1 and o["wipOldest"] >= 60,
                  f"{o['fuBroken']} {o['wipOldest']}")
            check("v3 budget states include overrun/at-risk",
                  "تجاوز" in o["budgetStates"], str(o["budgetStates"]))
            check("v4 client margin ties + migration defaults",
                  o["clientMargin"] == 116130 and o["migrated"]["ms"] == 0
                  and o["migrated"]["budget"] == 0
                  and o["migrated"]["owner"] == ""
                  and o["migrated"]["co"] == 0 and o["migrated"]["rt"] == 0,
                  str(o["migrated"]))
            check("v2 client statements AR ties to total",
                  o["clients"] == 181000, str(o["clients"]))
            check("date parsing DMY/ISO/serial/Arabic month + DMY display",
                  o["dateParse"] == ["2026-12-29"] * 5 + ["", "29/12/2026",
                  "29/12/2026"], str(o["dateParse"]))
            check("number parsing thousands/parentheses/Arabic digits/currency",
                  o["numParse"] == [1234.5, -1234.5, 1234.5, 500],
                  str(o["numParse"]))
            check("semicolon CSV import with DMY date",
                  o["semi"]["p"] == 1 and o["semi"]["start"] == "2026-12-29"
                  and o["semi"]["contract"] == 10000 and not o["semi"]["errs"],
                  str(o["semi"]))
            rt2 = o["roundTrip"]
            check("Excel export re-imports cleanly (counts, no errors)",
                  (rt2["p"], rt2["i"], rt2["t"], rt2["m"], rt2["co"], rt2["rt"])
                  == (12, 18, 45, 21, 6, 3)
                  and not rt2["errs"], str(rt2["errs"][:4]))
            check("Excel round-trip totals preserved",
                  rt2["tot"]["contract"] == 1194000
                  and rt2["tot"]["billed"] == 702000
                  and rt2["tot"]["collected"] == 521000
                  and rt2["tot"]["ar"] == 181000
                  and rt2["tot"]["budgetCost"] == 753000
                  and rt2["tot"]["msReady"] == 145000
                  and rt2["tot"]["revisedContract"] == 1223000
                  and rt2["tot"]["approvedChange"] == 29000
                  and rt2["tot"]["pendingChange"] == 27000
                  and rt2["tot"]["totalHours"] == 1360, str(rt2["tot"]))
            check("Excel round-trip follow-up fields + typed numbers/dates",
                  rt2["follow"] >= 1 and rt2["types"]
                  and re.fullmatch(r"\d{4}-\d{2}-\d{2}", rt2["firstStart"] or ""),
                  str(rt2))
            check("Excel export typed date/number cells dd/mm/yyyy",
                  all(o["xmlTyped"].values()), str(o["xmlTyped"]))
            v4 = o["v4"]
            check("v4 seed change orders approved/pending/revised",
                  o["nCo"] == 6 and o["nRt"] == 3
                  and t["approvedChange"] == 29000 and t["pendingChange"] == 27000
                  and t["revisedContract"] == 1223000 and t["coTotal"] == 71000,
                  str(t))
            check("v4 WIP aging buckets sum to WIP (FIFO)",
                  v4["wipBuckets"] == {"حتى 30 يوما": 126190, "31-60 يوما": 39610,
                                       "61-90 يوما": 0, "أكثر من 90 يوما": 0}
                  and sum(v4["wipBuckets"].values()) == 165800,
                  str(v4["wipBuckets"]))
            check("v4 old synthetic WIP lands in >90 bucket",
                  v4["oldWip"]["أكثر من 90 يوما"] == 10000, str(v4["oldWip"]))
            check("v4 retainer burn-down totals + overage",
                  v4["rbTot"] == {"included": 90, "rollover": 6, "used": 81,
                                  "remaining": 21, "overageHours": 6,
                                  "overageValue": 5400, "count": 3}
                  and any(r["code"] == "P01" and r["over"] == 6
                          and r["overVal"] == 5400 for r in v4["rbRows"]),
                  str(v4["rbTot"]))
            check("v4 utilisation by person sums to total hours",
                  sum(g["total"] for g in v4["pu"]) == 1360
                  and len(v4["pu"]) == 4, str(v4["pu"]))
            check("v4 closure readiness ready/blocked",
                  v4["ready"] == ["P04", "P07", "P10", "P12"]
                  and v4["blocked"] == 8, str(v4["ready"]))
            check("v4 self-approval + missing approver + dup CO rejected",
                  len(v4["selfApprove"]) >= 1 and v4["noApprover"] >= 1
                  and v4["dupCo"] >= 1, str(v4["selfApprove"]))
            check("v4 retainer validation catches period/hours",
                  v4["rtBad"] >= 2, str(v4["rtBad"]))
            check("v4 Arabic import CO/retainer + numbered errors",
                  v4["imp"]["co"] == 1 and v4["imp"]["rt"] == 1
                  and len(v4["imp"]["errs"]) == 2
                  and all("صف" in e for e in v4["imp"]["errs"]),
                  str(v4["imp"]))

# ---------- workbook structure ----------
from openpyxl import load_workbook
xlsx = ROOT / "services-projects-erp.xlsx"
check("workbook exists", xlsx.exists())
wb = load_workbook(xlsx)
expected_sheets = ["الرئيسية", "مشاريع-عقود", "مراحل-فوترة", "ساعات-مهام",
                   "فواتير-تحصيل", "أوامر-تغيير", "ساعات-مدفوعة-مقدما",
                   "موازنة-مقابل-فعلي", "ربحية-عملاء", "أعمار المستحقات",
                   "أعمار-العمل-غير-المفوتر", "استغلال-المنفذين", "إغلاق-المشاريع",
                   "لوحة", "فحوصات", "شرح"]
check("16 Arabic sheets Home first guide last",
      wb.sheetnames == expected_sheets, str(wb.sheetnames))
check("home links to sheets + back-to-home links",
      wb["الرئيسية"]["A4"].hyperlink is not None
      and any(c.value == "⬅ الرئيسية" and c.hyperlink is not None
              for c in wb["مشاريع-عقود"][1])
      and any(c.value == "⬅ الرئيسية" for c in wb["شرح"][1]))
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
for name in ["مشاريع-عقود", "مراحل-فوترة", "ساعات-مهام", "فواتير-تحصيل",
             "أوامر-تغيير", "ساعات-مدفوعة-مقدما", "موازنة-مقابل-فعلي",
             "ربحية-عملاء", "أعمار-العمل-غير-المفوتر", "استغلال-المنفذين",
             "إغلاق-المشاريع", "لوحة", "فحوصات"]:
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
check("earned cap MIN revised + WIP MAX formulas",
      "MIN(AJ3,P3)" in formulas and "MAX(Q3-M3,0)" in formulas)
check("spare project rows have formulas", isinstance(ws["M32"].value, str)
      and ws["M32"].value.startswith("="))
check("data validations present",
      len(wb["مشاريع-عقود"].data_validations.dataValidation) >= 2
      and len(wb["ساعات-مهام"].data_validations.dataValidation) >= 1
      and len(wb["مراحل-فوترة"].data_validations.dataValidation) >= 1
      and len(wb["أوامر-تغيير"].data_validations.dataValidation) >= 1)
aging_f = " ".join(str(c.value) for row in wb["أعمار المستحقات"].iter_rows()
                   for c in row if isinstance(c.value, str))
check("aging SUMIFS/COUNTIFS", "SUMIFS" in aging_f and "COUNTIFS" in aging_f)
check("as-of date cell present", wb["أعمار المستحقات"]["B3"].value is not None)
import datetime as _dt
_date_cells = [c for wsx in wb.worksheets for row in wsx.iter_rows() for c in row
               if isinstance(c.value, (_dt.date, _dt.datetime))]
check("workbook date cells are real dates formatted dd/mm/yyyy",
      len(_date_cells) >= 100
      and all(c.number_format == "dd/mm/yyyy" for c in _date_cells),
      f"{len(_date_cells)} cells, formats "
      f"{sorted(set(c.number_format for c in _date_cells))}")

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
                    for rw in range(3, 17)]
            check("recalculated zero checks = 0",
                  all(v is not None and abs(v) < 0.005 for v in vals), str(vals))
            dash = wb2["لوحة"]
            check("recalculated dashboard billed/AR/WIP",
                  abs(dash["B5"].value - 702000) < 0.01
                  and abs(dash["B7"].value - 181000) < 0.01
                  and abs(dash["B9"].value - 165800) < 0.01,
                  f"{dash['B5'].value} {dash['B7'].value} {dash['B9'].value}")
            check("recalculated aging total = AR",
                  abs(wb2["أعمار المستحقات"]["B11"].value - 181000) < 0.01)
            check("recalculated v3 dashboard ready/budget",
                  abs(dash["B21"].value - 145000) < 0.01
                  and abs(dash["B23"].value - 753000) < 0.01
                  and abs(dash["B24"].value - 167130) < 0.01,
                  f"{dash['B21'].value} {dash['B23'].value} {dash['B24'].value}")
            check("recalculated v4 dashboard revised/retainer/blocked",
                  abs(dash["B27"].value - 29000) < 0.01
                  and abs(dash["B28"].value - 1223000) < 0.01
                  and abs(dash["B29"].value - 27000) < 0.01
                  and abs(dash["B30"].value - 21) < 0.01
                  and abs(dash["B31"].value - 6) < 0.01
                  and abs(dash["B32"].value - 5400) < 0.01
                  and dash["B34"].value == 8,
                  f"{dash['B27'].value} {dash['B28'].value} {dash['B30'].value} "
                  f"{dash['B32'].value} {dash['B34'].value}")
            check("recalculated v4 WIP aging total + utilisation hours",
                  abs(wb2["أعمار-العمل-غير-المفوتر"]["C10"].value - 165800) < 0.01
                  and abs(sum(wb2["استغلال-المنفذين"].cell(row=rw, column=4).value or 0
                              for rw in range(3, 7)) - 1360) < 0.01)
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

