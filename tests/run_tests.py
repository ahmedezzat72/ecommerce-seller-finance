#!/usr/bin/env python3
"""Tests for SellerLedger v5 (real-use) suite.

- Extracts the pure JS logic from index.html and runs assertions under node
  (seed totals, zero checks, filters, live entry, variance logic, payout
  exceptions, channel aging, returns, month lock, validation, AR/EN import,
  backup round-trip, Excel XML export, CSV round-trip).
- Checks responsive/CSS markers (viewport, breakpoints, touch targets,
  16px inputs, safe-area, overflow handling).
- Checks workbook structure/formulas with openpyxl.
- If LibreOffice is available, headless-recalculates the workbook and
  verifies the zero-difference checks are 0 and no formula errors exist.
- Forbidden-claims scan across delivered text files.
Prints PASS/FAIL counts; exits non-zero on any failure.
"""
import csv
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PASS = 0
FAIL = 0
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


def approx(a, b, tol=0.01):
    return a is not None and abs(float(a) - b) <= tol


# ---------- HTML / CSS markers ----------
html = (ROOT / "index.html").read_text(encoding="utf-8")
m = re.search(r"/\*PURE_START\*/(.*?)/\*PURE_END\*/", html, re.S)
check("pure JS block extractable", bool(m))
scripts = re.findall(r"<script>(.*?)</script>", html, re.S)
check("script blocks present (pure + UI)", len(scripts) >= 2)
head = html.split("<script>")[0]
allowed = head.replace("https://ahmedezzat72.github.io/", "").replace(
    "https://github.com/ahmedezzat72", "")
check("no external deps / no CDN", "http" not in allowed
      and "jsdelivr" not in html.lower() and "cdn" not in html.lower()
      and "<link" not in html.lower() and "src=" not in head
      and not re.findall(r'src\s*=\s*"https?://', html))
check("SAMPLE marked in app", html.count("SAMPLE") >= 8)
check("RTL Arabic app", 'lang="ar" dir="rtl"' in html)
check("localStorage persistence", "localStorage" in html)
check("CSV export/import present", "btnExport" in html and "fileImport" in html and "parseCsvRows" in html)
check("v5 fee-audit/forecast/disposition markers",
      all(x in html for x in ["الإصدار 5 — 02/01/2027", "feeAuditTable",
          "payoutForecastTable", "returnDispositionTable", "feeAuditReport",
          "payoutForecastReport", "returnDispositionReport", "v5Alerts",
          "normalizeOrderV5", "settlementDaysFor", "fFeeClaim", "fDisposition",
          "fPayoutForecast", "oActualCommission", "oActualGatewayFee",
          "oFeeClaimStatus", "oReturnDisposition", "data-settlement",
          'data-report="feeAudit"', 'data-report="payoutForecast"',
          'data-report="returnDisposition"', "تدقيق الرسوم", "توقع التحويلات",
          "مصير المرتجعات", "لا يحسب مرتين", "ليس وعدا من القناة"]))
check("v4 clearing/reserve/dispute/deposit markers",
      all(x in html for x in ["clearingTable", "disputesTable",
          "unshippedTable", "clearingReport", "disputeRegister", "paidUnshippedReport",
          "v4Alerts", "normalizeOrderV4", "fDispute", "fClearingFlag", "oReserveHeld",
          "oDisputeStatus", "oBankDeposit", 'data-report="clearing"',
          'data-report="disputes"', "الحساب الوسيط لكل قناة", "مدفوع ولم يشحن"]))
check("v3 margin grade ad markers",
      all(x in html for x in ["adTable", "marginGrade", "adBreakEven", "skuAdReport", "modeBar", "btnExportExcel",
          "btnBackup", "btnRestore", "guidePanel", "importPreview",
          "exceptionsTable", "agingTable", "returnsTable", "btnLock",
          "btnBulkClassify", "data-report", "validateOrder", "importSheets",
          "validateBackup", "buildExcelXml", "channelAging",
          "exceptionSummary", "isMonthLocked", "مسح كل البيانات",
          'prompt("للتأكيد النهائي اكتب كلمة: مسح")']))
check("empty start + migration (no seed on first open)",
      'mode: "empty"' in html and "migrate existing users" in html)
check("no shadda in app text", "ّ" not in html)
check("print styles present", "@media print" in html)
check("CRUD present", "orderForm" in html and "data-edit" in html and "data-del" in html)
check("reset SAMPLE + clear present", "btnReset" in html and "btnClear" in html)
check("xlsx/xls import parsing present (local, no CDN)",
      "sheetsFromXlsx" in html and "rowsFromSpreadsheetML" in html
      and "DecompressionStream" in html)

# ---------- Responsive markers ----------
check("viewport meta with viewport-fit", 'name="viewport"' in html
      and "width=device-width" in html and "viewport-fit=cover" in html)
for bp in (320, 390, 768, 820, 1024, 1280):
    check(f"media query breakpoint {bp}px", f"max-width:{bp}px" in html)
check("no horizontal overflow (body overflow-x hidden)", "overflow-x:hidden" in html)
check("tables scroll horizontally (table-wrap overflow-x auto)",
      ".table-wrap{overflow-x:auto" in html)
check("touch targets >= 44px", "min-height:44px" in html and "min-width:44px" in html)
check("iOS zoom prevention: inputs font-size 16px",
      re.search(r"input,select,textarea\{[^}]*font-size:16px", html) is not None)
check("safe-area insets", html.count("env(safe-area-inset-") >= 4)
check("fluid charts (SVG viewBox + % bar widths)",
      'viewBox="0 0 300 8"' in html and "width:'+w+'%" in html)
check("fluid KPI grid (auto-fit minmax)", "repeat(auto-fit,minmax(min(168px,100%),1fr))" in html)
check("images/svg max fluid", "svg.chart{width:100%" in html)

# ---------- JS logic via node ----------
node = shutil.which("node")
check("node available", bool(node))
if node and scripts:
    with tempfile.TemporaryDirectory() as td:
        for i, s in enumerate(scripts):
            js = Path(td) / f"app{i}.js"
            js.write_text(s, encoding="utf-8")
            r = subprocess.run([node, "--check", str(js)], capture_output=True, text=True)
            check(f"JS syntax check script {i} (node --check)", r.returncode == 0, r.stderr[:400])

EXPECTED = dict(gross=24100, refund=2250, net=21850, shipCharged=495, shipCost=1345,
                commission=1408.30, gateway=275.65, fees=1683.95, expected=19316.05,
                received=16743.55, variance=-145, pendingExpected=2427.50,
                cogs=13250, contribution=6066.05)
if node and m:
    harness = m.group(1) + r"""
const out = {};
const seed = seedData("2026-12-26");
out.orders = seed.orders.length;
out.channels = seed.channels.length;
out.skus = seed.skus.length;
out.firstDate = seed.orders[0].date;
out.lastDate = seed.orders[seed.orders.length-1].date;
const enr = filterOrders(seed.orders, {}, seed.channels);
const st = computeState(enr);
out.total = st.total;
out.checks = zeroChecks(enr).map(c=>c.value);
out.byChannelNet = {}; Object.keys(st.byChannel).forEach(k=>out.byChannelNet[k]=st.byChannel[k].net);
out.byChannelVar = {}; Object.keys(st.byChannel).forEach(k=>out.byChannelVar[k]=st.byChannel[k].variance);
out.skuG = st.bySku["SKU-G"].contribution;
out.alertCount = st.alerts.length;
out.hasNegSkuAlert = st.alerts.some(a=>a.text.indexOf("SKU-G")>=0 && a.level==="bad");
out.hasShortfallAlert = st.alerts.some(a=>a.text.indexOf("عجز تحويل")>=0);
out.hasReturnAlert = st.alerts.some(a=>a.text.indexOf("مرتجعات")>=0);
// filters
out.fMarket = filterOrders(seed.orders,{channel:"market"},seed.channels).length;
out.fReturned = filterOrders(seed.orders,{status:"returned"},seed.channels).length;
out.fRefunded = filterOrders(seed.orders,{status:"refunded"},seed.channels).length;
out.fShortfall = filterOrders(seed.orders,{payout:"shortfall"},seed.channels).length;
out.fPending = filterOrders(seed.orders,{payout:"pending"},seed.channels).length;
out.fSearch = filterOrders(seed.orders,{search:"sku-a"},seed.channels).length;
out.fCategory = filterOrders(seed.orders,{category:"منزل"},seed.channels).length;
const fSt = computeState(filterOrders(seed.orders,{channel:"market"},seed.channels));
out.fMarketNet = fSt.total.net;
out.fChecks = zeroChecks(filterOrders(seed.orders,{channel:"market"},seed.channels)).map(c=>c.value);
// live entry: add one own-store order, totals must move exactly
const live = { id:"ORD-LIVE", date:"2026-12-26", channel:"own", sku:"SKU-E",
  product:"زجاجة حرارية SAMPLE", category:"منزل", qty:2, unitPrice:420, unitCost:210,
  refund:0, shipCharged:50, shipCost:60, status:"delivered", received:null };
const liveEnr = enrichOrder(live, seed.channels);
out.liveExpected = liveEnr.expected;      // 840+50-0-22.25-60 = 807.75
out.liveContribution = liveEnr.contribution; // 840-420-22.25-10 = 387.75
const st2 = computeState(enr.concat([liveEnr]));
out.liveNet = st2.total.net;
out.liveChecks = zeroChecks(enr.concat([liveEnr])).map(c=>c.value);
// variance logic: received below expected -> shortfall; blank -> pending
out.varShort = enrichOrder(Object.assign({},live,{received:700}),seed.channels).payoutState;
out.varOver = enrichOrder(Object.assign({},live,{received:900}),seed.channels).payoutState;
out.varMatch = enrichOrder(Object.assign({},live,{received:807.75}),seed.channels).payoutState;
out.varPending = liveEnr.payoutState;
out.varValue = enrichOrder(Object.assign({},live,{received:700}),seed.channels).variance;
// returned order: COGS 0, net 0
const ret = enrichOrder({id:"R",date:"2026-12-26",channel:"market",sku:"SKU-B",product:"x",
  category:"إكسسوارات",qty:1,unitPrice:850,unitCost:460,refund:850,shipCharged:0,
  shipCost:65,status:"returned",received:-65}, seed.channels);
out.retCogs = ret.cogs; out.retNet = ret.net; out.retExpected = ret.expected;

// ---- v2: exceptions / aging / returns ----
const exc = exceptionSummary(enr);
out.excCount = exc.count; out.excUnexplained = exc.unexplained; out.excTotal = exc.total;
out.excOrder = exc.list.map(o=>o.id);
out.excByReason = {}; exc.byReason.forEach(r=>out.excByReason[r.reason]=[r.count,r.total]);
const aging = channelAging(enr, "2026-12-26");
out.agingGrand = aging.grand; out.agingCount = aging.count;
out.agingBuckets = aging.totals;
out.agingRows = {}; aging.rows.forEach(r=>out.agingRows[r.channel]=r.total);
out.bucketBounds = [0,7,8,14,15,30,31,60,61].map(agingBucketFor);
out.rets = returnsList(enr).map(o=>[o.id,o.returnStatus]);
out.fException = filterOrders(seed.orders,{exception:"unexplained"},seed.channels).map(o=>o.id);
out.fReturn = filterOrders(seed.orders,{returnStatus:"pending"},seed.channels).map(o=>o.id);
// ---- v2: validation + month lock ----
const base = {id:"T-1",date:"2026-12-20",channel:"market",sku:"SKU-A",product:"x",
  category:"c",qty:1,unitPrice:100,unitCost:50,refund:0,shipCharged:0,shipCost:0,
  status:"delivered",received:null,returnStatus:"none",exceptionReason:"",note:""};
out.valOk = validateOrder(base, [], null, seed.channels, []).errors.length;
out.valRefund = validateOrder(Object.assign({},base,{refund:101}), [], null, seed.channels, []).errors.length;
out.valDup = validateOrder(base, [base], null, seed.channels, []).errors.length;
out.valQty = validateOrder(Object.assign({},base,{qty:1.5}), [], null, seed.channels, []).errors.length;
out.valLocked = validateOrder(base, [], null, seed.channels, ["market|2026-12"]).errors;
out.lockedOtherChannel = isMonthLocked(["market|2026-12"], "own", "2026-12-20");
out.valBadChannel = validateOrder(Object.assign({},base,{channel:"nope"}), [], null, seed.channels, []).errors.length;
// ---- v2: import EN + AR headers, numbered errors, lock ----
const enRows = [["id","date","channel","sku","qty","unitPrice","unitCost","refund",
    "shipCharged","shipCost","status","received","returnStatus","exceptionReason"],
  ["IMP-1","2026-12-20","market","SKU-A","2","1200","720","0","0","80","delivered","1952","",""],
  ["IMP-2","2026-12-21","own","SKU-E","1","420","210","9999","0","60","delivered","","",""],
  ["IMP-3","bad-date","social","SKU-B","1","850","460","0","50","65","delivered","","",""]];
const impEn = importSheets([enRows], seed.channels, []);
out.impEnCount = impEn.orders.length; out.impEnErrors = impEn.errors;
const arRows = [["رقم الطلب","التاريخ","قناة البيع","SKU","الكمية","سعر الوحدة","تكلفة الوحدة",
    "المسترد","الشحن المحصل","تكلفة الشحن","الحالة","التحويل المستلم","حالة المرتجع","سبب الاستثناء"],
  ["AR-1","20/12/2026","منصة بيع","SKU-D","1","1600","980","0","0","90","تم التسليم","1273","لا مرتجع","فرق عمولة قناة"],
  ["AR-2","2026-12-22","متجر خاص","SKU-C","2","640","350","0","60","70","قيد الشحن","","",""]];
const impAr = importSheets([arRows], seed.channels, []);
out.impArCount = impAr.orders.length; out.impArErrors = impAr.errors;
out.impArFirst = impAr.orders[0] && [impAr.orders[0].channel, impAr.orders[0].date,
  impAr.orders[0].exceptionReason, impAr.orders[0].received];
out.impArPending = impAr.orders[1] && impAr.orders[1].received;
const impLocked = importSheets([enRows], seed.channels, ["market|2026-12"]);
out.impLockedCount = impLocked.orders.length; out.impLockedErrors = impLocked.errors;
out.impNoHeader = importSheets([[["a","b"],["1","2"]]], seed.channels, []).orders;
// ---- v2: backup round-trip + tamper ----
const bk = makeBackup({channels:seed.channels, orders:seed.orders,
  lockedMonths:["market|2026-11"], mode:"sample"});
const rt = validateBackup(JSON.parse(JSON.stringify(bk)));
out.backupOk = rt.ok; out.backupOrders = rt.orders.length;
out.backupLocked = rt.lockedMonths; out.backupMode = rt.mode;
out.backupWrongApp = validateBackup({app:"other",channels:[],orders:[]}).ok;
const tampered = JSON.parse(JSON.stringify(bk)); tampered.orders[0].refund = 999999;
out.backupTampered = validateBackup(tampered).ok;
// ---- v2: Excel XML + CSV round-trip ----
const xml = buildExcelXml({channels:seed.channels, orders:seed.orders,
  lockedMonths:[]}, "2026-12-26");
out.xmlSheets = ["ملخص","الطلبات","مطابقة القنوات","استثناءات التحويل",
  "أعمار مستحقات القنوات","المرتجعات","هامش SKU"]
  .every(n=>xml.indexOf('ss:Name="'+n+'"')>=0);
out.xmlHasException = xml.indexOf("ORD-1016")>=0 && xml.indexOf("غير مصنف")>=0;
const csvRt = importSheets([parseCsvRows(ordersToCsv(seed.orders))], seed.channels, []);
out.csvRtCount = csvRt.orders.length; out.csvRtErrors = csvRt.errors;
const fake={sku:"X",product:"X",net:1000,contribution:250,marginPct:25,refundRatePct:5,orders:5};
const be=adBreakEven(fake,600,{targetProfitPct:10,safetyPct:25});
out.be=[be.grade,be.breakEvenRoas,be.targetRoas,be.safetyRoas,be.actualRoas,be.maxCpa,be.verdict,be.contributionAfterAds];
out.gradeF=marginGrade({net:100,contribution:-1,marginPct:-1,refundRatePct:0}).grade;
const bk3=makeBackup({channels:seed.channels,orders:seed.orders,lockedMonths:[],mode:"sample",adSpend:{"SKU-A":450},adSettings:{targetProfitPct:12,safetyPct:30}});
const rt3=validateBackup(bk3); out.bk3=[bk3.version,rt3.ok,rt3.adSpend["SKU-A"],rt3.adSettings.targetProfitPct];
const rt2=validateBackup({app:"ecommerce-seller-finance",version:2,channels:seed.channels,orders:seed.orders,lockedMonths:[],mode:"real"});
out.bk2=[rt2.ok,Object.keys(rt2.adSpend).length,rt2.adSettings.safetyPct];

// dates + numbers + semicolon CSV
out.dateParse=[parseDateLoose("29/12/2026"),parseDateLoose("2026-12-29"),
  parseDateLoose(46385),parseDateLoose("29 ديسمبر 2026"),parseDateLoose("31/02/2026"),
  fmtDateDMY("2026-12-29"),fmtMonthMY("2026-12")];
out.numParse=[parseNumberLoose("1,234.50"),parseNumberLoose("(1,234.50)"),
  parseNumberLoose("١٢٣٤٫٥")];
const semi=importSheets([parseCsvRows(
  "رقم الطلب;التاريخ;قناة البيع;SKU;الكمية;سعر الوحدة;تكلفة الوحدة;التحويل المستلم\n"+
  "SEMI-1;29/12/2026;متجر خاص;SKU-A;1;1000;500;900")],seed.channels,[]);
out.semi={n:semi.orders.length,date:semi.orders[0]&&semi.orders[0].date,errs:semi.errors};
// REAL round-trip: own Excel export -> parse -> re-import -> totals equal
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
const rtImp=importSheets(sheetsFromXmlForTest(xml),seed.channels,[]);
const rtTot=computeState((rtImp.orders||[]).map(function(o){
  return enrichOrder(o,seed.channels); })).total;
out.roundTrip={errs:rtImp.errors,n:(rtImp.orders||[]).length,tot:rtTot,
  types:(rtImp.orders||[]).every(o=>typeof o.unitPrice==="number"
    &&typeof o.refund==="number"&&typeof o.shipCost==="number")};
out.xmlTyped={dateStyle:xml.includes('ss:Format="dd/mm/yyyy"'),
  dateTime:xml.includes('ss:Type="DateTime">2026-'),
  number:xml.includes('ss:Type="Number">1200'),
  noTextIsoDate:!/<Data ss:Type="String">\d{4}-\d{2}-\d{2}/.test(xml),
  titleDmy:xml.includes("حتى 26/12/2026")};
out.csvDmy=/\d{2}\/\d{2}\/\d{4}/.test(ordersToCsv(seed.orders))
  && !/\d{4}-\d{2}-\d{2}/.test(ordersToCsv(seed.orders));
// ---- v4: clearing / reserve / disputes / deposit gap / paid-unshipped ----
const clr = clearingReport(enr, "2026-12-26");
out.clearingTotal = clr.total;
out.clearingRows = {}; clr.rows.forEach(r=>out.clearingRows[r.id]=r);
out.regIds = disputeRegister(enr,"2026-12-26").map(o=>o.id);
out.pu = paidUnshippedReport(enr,"2026-12-26");
out.pu = {count:out.pu.count, value:out.pu.value, expected:out.pu.expected,
  oldest:out.pu.oldestAgeDays, ids:out.pu.rows.map(o=>o.id)};
out.v4AlertCount = v4Alerts(enr,"2026-12-26").length;
out.fDisputeOpen = filterOrders(seed.orders,{dispute:"open",asOf:"2026-12-26"},seed.channels).map(o=>o.id);
out.fReserveOverdue = filterOrders(seed.orders,{clearingFlag:"reserve_overdue",asOf:"2026-12-26"},seed.channels).map(o=>o.id);
out.fDepositGap = filterOrders(seed.orders,{clearingFlag:"deposit_gap",asOf:"2026-12-26"},seed.channels).map(o=>o.id).sort();
out.fUnshipped = filterOrders(seed.orders,{clearingFlag:"paid_unshipped",asOf:"2026-12-26"},seed.channels).map(o=>o.id).sort();
// synthetic lost dispute + validation rules
const lost = enrichOrder(Object.assign({},base,{received:80,disputeStatus:"lost",
  disputeAmount:15,disputeFee:5,disputeDate:"2026-12-20",disputeDueDate:"2026-12-22"}),seed.channels);
out.lostLoss = lost.disputeLoss; out.lostNet = lost.net;
out.valReserve = validateOrder(Object.assign({},base,{reserveHeld:10,reserveReleased:11}),
  [],null,seed.channels,[]).errors.length;
out.valDisputeCap = validateOrder(Object.assign({},base,{disputeStatus:"open",
  disputeAmount:101,disputeDueDate:"2026-12-25"}),[],null,seed.channels,[]).errors.length;
out.valDisputeNoneAmt = validateOrder(Object.assign({},base,{disputeAmount:5}),
  [],null,seed.channels,[]).errors.length;
out.valBadDates = validateOrder(Object.assign({},base,{reserveHeld:5,
  reserveReleaseDate:"2026-13-01",bankDepositDate:"2026-12-20"}),
  [],null,seed.channels,[]).errors.length;
out.valV4Ok = validateOrder(Object.assign({},base,{reserveHeld:10,reserveReleased:4,
  reserveReleaseDate:"2027-01-05",disputeStatus:"open",disputeAmount:20,disputeFee:2,
  disputeDate:"2026-12-20",disputeDueDate:"2026-12-27",bankDeposit:90,
  bankDepositDate:"2026-12-21",received:95}),[],null,seed.channels,[]).errors;
// v4 import EN + AR headers for new fields, numbered error
const v4Rows = [["id","date","channel","sku","qty","unitPrice","unitCost","status","received",
    "reserveHeld","reserveReleased","reserveReleaseDate","disputeStatus","disputeAmount",
    "disputeFee","disputeDueDate","disputeOwner","bankDeposit","bankDepositDate"],
  ["V4-1","20/12/2026","market","SKU-A","1","1200","720","delivered","900",
   "100","40","05/01/2027","open","80","5","25/12/2026","Owner SAMPLE","850","22/12/2026"],
  ["V4-2","20/12/2026","market","SKU-A","1","1200","720","delivered","900",
   "10","99","","none","0","0","","","",""]];
const impV4 = importSheets([v4Rows], seed.channels, []);
out.impV4 = {n:impV4.orders.length, errs:impV4.errors,
  first:impV4.orders[0] && [impV4.orders[0].reserveHeld,impV4.orders[0].reserveReleased,
    impV4.orders[0].reserveReleaseDate,impV4.orders[0].disputeStatus,
    impV4.orders[0].disputeAmount,impV4.orders[0].bankDeposit,
    impV4.orders[0].bankDepositDate]};
const arV4 = [["رقم الطلب","التاريخ","قناة البيع","SKU","الكمية","سعر الوحدة","تكلفة الوحدة",
    "الحالة","التحويل المستلم","الاحتياطي المحتجز","حالة النزاع","مبلغ النزاع",
    "مبلغ الإيداع البنكي","تاريخ الإيداع البنكي"],
  ["ARV4-1","20/12/2026","منصة بيع","SKU-D","1","1600","980","تم التسليم","1200",
   "50","نزاع مفتوح","60","1150","22/12/2026"]];
const impArV4 = importSheets([arV4], seed.channels, []);
out.impArV4 = {n:impArV4.orders.length, errs:impArV4.errors,
  first:impArV4.orders[0] && [impArV4.orders[0].reserveHeld,
    impArV4.orders[0].disputeStatus,impArV4.orders[0].disputeAmount,
    impArV4.orders[0].bankDeposit]};
// backup v4 + v3/v2 migration defaults
const bk4 = makeBackup({channels:seed.channels,orders:seed.orders,lockedMonths:[],
  mode:"sample",adSpend:{},adSettings:{targetProfitPct:10,safetyPct:25}});
const rt4 = validateBackup(JSON.parse(JSON.stringify(bk4)));
out.bk4 = [bk4.version, rt4.ok, rt4.orders.filter(o=>o.id==="ORD-1016")[0].disputeStatus,
  rt4.orders.filter(o=>o.id==="ORD-1005")[0].reserveHeld];
const oldOrders = seed.orders.map(o=>{ const c=Object.assign({},o);
  ["reserveHeld","reserveReleased","reserveReleaseDate","disputeStatus","disputeAmount",
   "disputeFee","disputeDate","disputeDueDate","disputeOwner","disputeNextAction",
   "bankDeposit","bankDepositDate"].forEach(k=>delete c[k]); return c; });
const rtOld3 = validateBackup({app:"ecommerce-seller-finance",version:3,
  channels:seed.channels,orders:oldOrders,lockedMonths:[],mode:"real",
  adSpend:{"SKU-A":450},adSettings:{targetProfitPct:12,safetyPct:30}});
out.bkOld3 = [rtOld3.ok, rtOld3.orders[0].reserveHeld, rtOld3.orders[0].disputeStatus,
  rtOld3.orders[0].bankDeposit];
const rtOld2 = validateBackup({app:"ecommerce-seller-finance",version:2,
  channels:seed.channels,orders:oldOrders,lockedMonths:[],mode:"real"});
out.bkOld2 = [rtOld2.ok, rtOld2.orders[0].reserveOutstanding===undefined,
  rtOld2.orders[0].disputeAmount];
out.bkBadVer = validateBackup({app:"ecommerce-seller-finance",version:99,
  channels:seed.channels,orders:[]}).ok;
// Excel export v4 sheets + CSV round-trip keeps v4 fields
out.xmlV4Sheets = ["حساب وسيط القنوات","احتياطي ونزاعات","مدفوع ولم يشحن"]
  .every(n=>xml.indexOf('ss:Name="'+n+'"')>=0);
out.csvV4 = csvRt.orders.filter(o=>o.id==="ORD-1016")[0].disputeStatus === "open"
  && csvRt.orders.filter(o=>o.id==="ORD-1005")[0].reserveHeld === 100
  && csvRt.orders.filter(o=>o.id==="ORD-1013")[0].bankDeposit === null;

// ---- v5: fee audit / payout forecast / return disposition ----
const fa = feeAuditReport(enr, "2026-12-26");
out.fee = fa.total;
out.feeRows = fa.rows.filter(o=>o.feeClaimable>0.01).map(o=>[o.id,o.commissionDiff,o.gatewayDiff,o.feeClaimable,o.claimOverdue]);
out.seedActual = seed.orders.map(o=>[o.id,o.actualCommission,o.actualGatewayFee,o.feeClaimStatus,o.returnDisposition]);
out.seedSettlement = seed.channels.map(c=>[c.id,c.settlementDays]);
out.settleDefaults = [settlementDaysFor({id:"own"}),settlementDaysFor({id:"market"}),
  settlementDaysFor({id:"social"}),settlementDaysFor({id:"other"}),
  settlementDaysFor({id:"own",settlementDays:0}),settlementDaysFor({id:"own",settlementDays:91}),
  settlementDaysFor({id:"own",settlementDays:2.5})];
out.normalizeOldChannel = normalizeChannel({id:"market",name:"x"}).settlementDays;
// synthetic negative + unrecorded + partial fee audit
const negFee = enrichOrder(Object.assign({},base,{received:95,actualCommission:10,
  actualGatewayFee:null}),seed.channels); // expected commission 12, diff -2
out.negFee = [negFee.commission,negFee.commissionDiff,negFee.gatewayDiff,
  negFee.feeDiffTotal,negFee.feeClaimable,negFee.feeAudited,negFee.feePartiallyAudited,
  negFee.expected,negFee.net];
const faSynth = feeAuditReport([negFee,
  enrichOrder(Object.assign({},base,{id:"T-2",received:80,actualCommission:20,
    actualGatewayFee:3,feeClaimStatus:"open",feeClaimOwner:"x",
    feeClaimDueDate:"2026-12-20"}),seed.channels)],"2026-12-26").total;
out.faSynth = faSynth;
out.v5AlertTexts = v5Alerts(enr,"2026-12-26").map(a=>a.text);
out.fFeeClaim = filterOrders(seed.orders,{feeClaim:"open",asOf:"2026-12-26"},seed.channels).map(o=>o.id);
out.fDisposition = filterOrders(seed.orders,{returnDisposition:"pending",asOf:"2026-12-26"},seed.channels).map(o=>o.id);
out.fForecastOverdue = filterOrders(seed.orders,{payoutForecast:"overdue",asOf:"2026-12-26"},seed.channels).map(o=>o.id);
out.fForecastWithin = filterOrders(seed.orders,{payoutForecast:"within7",asOf:"2026-12-26"},seed.channels).map(o=>o.id);
// payout forecast buckets + boundaries 7/14
const pf = payoutForecastReport(enr,"2026-12-26");
out.forecast = {buckets:pf.buckets.map(b=>[b.key,b.count,b.amount]),total:pf.total,
  rows:pf.rows.map(o=>[o.id,o.expectedPayoutDate,o.daysUntilExpected,o.forecastBucket,o.expected])};
out.forecastBounds = [-1,0,7,8,14,15].map(payoutForecastBucket);
const pfSynth = payoutForecastReport([0,7,8,14,15,-1].map(function(d,i){
  return enrichOrder(Object.assign({},base,{id:"PF-"+i,received:null,
    date:addDays("2026-12-26",d-14)}),seed.channels); }),"2026-12-26");
out.pfSynth = pfSynth.buckets.map(b=>[b.key,b.count]);
// return disposition synthetic: restock/discount/writeoff/pending/supplier
function retOrder(id,disp,recovery,handling){
  return enrichOrder({id:id,date:"2026-12-20",channel:"market",sku:"SKU-B",product:"x",
    category:"c",qty:2,unitPrice:850,unitCost:460,refund:1700,shipCharged:0,
    shipCost:65,status:"returned",received:-65,returnDisposition:disp,
    returnRecoveryValue:recovery,returnHandlingCost:handling},seed.channels); }
const rdSynthOrders=[retOrder("RD-1","restock",920,10),retOrder("RD-2","discount",500,15),
  retOrder("RD-3","writeoff",0,5),retOrder("RD-4","pending",0,0),
  retOrder("RD-5","supplier",700,20)];
out.rdSynth = rdSynthOrders.map(o=>[o.returnDisposition,o.returnCost,o.dispositionLoss,o.cogs,o.contribution]);
out.rdSynthTotal = returnDispositionReport(rdSynthOrders).total;
out.rdSeed = returnDispositionReport(enr).total;
out.rdChecks = zeroChecks(rdSynthOrders,"2026-12-26").map(c=>c.value);
// validation v5 errors
out.valV5 = {
  actualNeg: validateOrder(Object.assign({},base,{actualCommission:-1}),[],null,seed.channels,[]).errors.length,
  claimBad: validateOrder(Object.assign({},base,{feeClaimStatus:"nope"}),[],null,seed.channels,[]).errors.length,
  claimDueBad: validateOrder(Object.assign({},base,{feeClaimDueDate:"2026-13-01"}),[],null,seed.channels,[]).errors.length,
  dispNonReturn: validateOrder(Object.assign({},base,{returnDisposition:"restock",
    returnRecoveryValue:50}),[],null,seed.channels,[]).errors.length,
  recoveryOver: validateOrder(Object.assign({},base,{status:"returned",refund:100,
    returnDisposition:"discount",returnRecoveryValue:51}),[],null,seed.channels,[]).errors.length,
  handlingNeg: validateOrder(Object.assign({},base,{status:"returned",refund:100,
    returnDisposition:"pending",returnHandlingCost:-1}),[],null,seed.channels,[]).errors.length,
  restockLow: validateOrder(Object.assign({},base,{status:"returned",refund:100,
    returnDisposition:"restock",returnRecoveryValue:49}),[],null,seed.channels,[]).errors,
  ok: validateOrder(Object.assign({},base,{actualCommission:12,actualGatewayFee:0,
    feeClaimStatus:"open",feeClaimOwner:"x",feeClaimDueDate:"2026-12-27"}),
    [],null,seed.channels,[]).errors,
  settleBad: validateOrder(base,[],null,[{id:"market",name:"m",commissionPct:0.12,
    gatewayPct:0,settlementDays:91}],[]).errors.length
};
// import v5 EN + AR headers, numbered errors
const v5Rows=[["id","date","channel","sku","qty","unitPrice","unitCost","refund","status","received",
    "actualCommission","actualGatewayFee","feeClaimStatus","feeClaimOwner","feeClaimDueDate",
    "returnDisposition","returnRecoveryValue","returnHandlingCost"],
  ["V5-1","20/12/2026","market","SKU-D","1","1600","980","0","delivered","1273",
   "237","0","open","Owner SAMPLE","25/12/2026","none","0","0"],
  ["V5-2","20/12/2026","market","SKU-B","1","850","460","850","returned","-65",
   "0","0","none","","","discount","200","10"],
  ["V5-3","20/12/2026","market","SKU-B","1","850","460","850","returned","-65",
   "0","0","none","","","restock","100","0"]];
const impV5=importSheets([v5Rows],seed.channels,[]);
out.impV5={n:impV5.orders.length,errs:impV5.errors,
  first:impV5.orders[0]&&[impV5.orders[0].actualCommission,impV5.orders[0].feeClaimStatus,
    impV5.orders[0].feeClaimDueDate],
  second:impV5.orders[1]&&[impV5.orders[1].returnDisposition,
    impV5.orders[1].returnRecoveryValue,impV5.orders[1].returnHandlingCost]};
const arV5=[["رقم الطلب","التاريخ","قناة البيع","SKU","الكمية","سعر الوحدة","تكلفة الوحدة",
    "المبلغ المسترد","الحالة","التحويل المستلم","العمولة الفعلية","رسوم بوابة الدفع الفعلية",
    "حالة مطالبة الرسوم","مصير المرتجع","قيمة استرداد المرتجع","تكلفة مناولة المرتجع"],
  ["ARV5-1","20/12/2026","منصة بيع","SKU-B","1","850","460","850","مرتجع","-65",
   "0","0","لا مطالبة","شطب تالف","0","5"]];
const impArV5=importSheets([arV5],seed.channels,[]);
out.impArV5={n:impArV5.orders.length,errs:impArV5.errors,
  first:impArV5.orders[0]&&[impArV5.orders[0].actualCommission,
    impArV5.orders[0].feeClaimStatus,impArV5.orders[0].returnDisposition,
    impArV5.orders[0].returnHandlingCost]};
// backup v5 + v4/v3/v2 migration defaults + settlement migration
const bk5=makeBackup({channels:seed.channels,orders:seed.orders,lockedMonths:[],
  mode:"sample",adSpend:{},adSettings:{targetProfitPct:10,safetyPct:25}});
const rt5=validateBackup(JSON.parse(JSON.stringify(bk5)));
out.bk5=[bk5.version,rt5.ok,rt5.channels.map(c=>c.settlementDays),
  rt5.orders.filter(o=>o.id==="ORD-1002")[0].actualCommission,
  rt5.orders.filter(o=>o.id==="ORD-1005")[0].actualCommission,
  rt5.orders.filter(o=>o.id==="ORD-1008")[0].returnDisposition,
  rt5.orders.filter(o=>o.id==="ORD-1015")[0].returnDisposition];
const oldOrdersV5=seed.orders.map(o=>{ const c=Object.assign({},o);
  ["actualCommission","actualGatewayFee","feeClaimStatus","feeClaimOwner",
   "feeClaimDueDate","returnDisposition","returnRecoveryValue",
   "returnHandlingCost"].forEach(k=>delete c[k]); return c; });
const oldChannels=seed.channels.map(c=>{ const x=Object.assign({},c);
  delete x.settlementDays; return x; });
[4,3,2].forEach(function(v){
  const rtOld=validateBackup({app:"ecommerce-seller-finance",version:v,
    channels:oldChannels,orders:oldOrdersV5,lockedMonths:[],mode:"real",
    adSpend:{},adSettings:{targetProfitPct:10,safetyPct:25}});
  out["bkOldV"+v]=[rtOld.ok,rtOld.channels.map(c=>c.settlementDays),
    rtOld.orders[0].actualCommission,rtOld.orders[0].feeClaimStatus,
    rtOld.orders.filter(o=>o.id==="ORD-1008")[0].returnDisposition,
    rtOld.orders.filter(o=>o.id==="ORD-1008")[0].returnRecoveryValue,
    rtOld.orders[0].returnDisposition]; });
out.bkBadSettle=validateBackup({app:"ecommerce-seller-finance",version:5,
  channels:[{id:"own",name:"x",commissionPct:0,gatewayPct:0,settlementDays:91}],
  orders:[],lockedMonths:[],mode:"real"}).ok;
// Excel export v5 sheets/order + CSV round-trip v5 fields
out.xmlV5Sheets=["تدقيق الرسوم","توقع التحويلات","مصير المرتجعات","دليل الاستخدام"]
  .every(n=>xml.indexOf('ss:Name="'+n+'"')>=0);
out.xmlSheetOrder=[...xml.matchAll(/ss:Name="([^"]+)"/g)].map(m=>m[1]);
out.csvV5=csvRt.orders.filter(o=>o.id==="ORD-1002")[0].actualCommission===237
  && csvRt.orders.filter(o=>o.id==="ORD-1005")[0].actualCommission===null
  && csvRt.orders.filter(o=>o.id==="ORD-1008")[0].returnDisposition==="restock"
  && csvRt.orders.filter(o=>o.id==="ORD-1008")[0].returnRecoveryValue===460;
console.log(JSON.stringify(out));
"""
    with tempfile.TemporaryDirectory() as td:
        js = Path(td) / "harness.js"
        js.write_text(harness, encoding="utf-8")
        r = subprocess.run([node, str(js)], capture_output=True, text=True)
        check("node harness runs", r.returncode == 0, r.stderr[:400])
        if r.returncode == 0:
            d = json.loads(r.stdout)
            check("seed 18 orders / 3 channels / 7 SKUs",
                  d["orders"] == 18 and d["channels"] == 3 and d["skus"] == 7)
            check("seed dates relative to open day",
                  d["firstDate"] == "2026-12-25" and d["lastDate"] == "2026-12-08")
            for k, v in EXPECTED.items():
                check(f"seed total {k} = {v}", approx(d["total"][k], v), str(d["total"].get(k)))
            check("seed margin % ~27.76", approx(d["total"]["marginPct"], 27.76, 0.05))
            check("seed refund rate % ~9.34", approx(d["total"]["refundRatePct"], 9.34, 0.05))
            check("16 zero checks = 0", len(d["checks"]) == 16 and all(abs(v) < 0.005 for v in d["checks"]),
                  str(d["checks"]))
            check("channel net own/market/social",
                  approx(d["byChannelNet"]["own"], 8090) and approx(d["byChannelNet"]["market"], 10290)
                  and approx(d["byChannelNet"]["social"], 3470))
            check("channel variance own -20 / market -125 / social 0",
                  approx(d["byChannelVar"]["own"], -20) and approx(d["byChannelVar"]["market"], -125)
                  and approx(d["byChannelVar"]["social"], 0))
            check("SKU-G negative contribution", approx(d["skuG"], -24.36))
            check("alerts: negative SKU + shortfall + high returns",
                  d["hasNegSkuAlert"] and d["hasShortfallAlert"] and d["hasReturnAlert"]
                  and d["alertCount"] >= 5)
            check("filters market/returned/refunded/shortfall/pending/search/category",
                  d["fMarket"] == 8 and d["fReturned"] == 2 and d["fRefunded"] == 1
                  and d["fShortfall"] == 3 and d["fPending"] == 2
                  and d["fSearch"] == 3 and d["fCategory"] == 5,
                  json.dumps({k: d[k] for k in d if k.startswith("f") and isinstance(d[k], int)}))
            check("filtered market net + checks zero",
                  approx(d["fMarketNet"], 10290) and all(abs(v) < 0.005 for v in d["fChecks"]))
            check("live entry expected/contribution exact",
                  approx(d["liveExpected"], 807.75) and approx(d["liveContribution"], 387.75))
            check("live entry moves net and checks stay zero",
                  approx(d["liveNet"], 21850 + 840)
                  and all(abs(v) < 0.005 for v in d["liveChecks"]))
            check("variance states shortfall/overpaid/matched/pending",
                  d["varShort"] == "shortfall" and d["varOver"] == "overpaid"
                  and d["varMatch"] == "matched" and d["varPending"] == "pending")
            check("variance value = received - expected", approx(d["varValue"], -107.75))
            check("returned order COGS 0 / net 0 / expected -65",
                  d["retCogs"] == 0 and d["retNet"] == 0 and approx(d["retExpected"], -65))
            # ---- v2 assertions ----
            check("exceptions: 3 total, 1 unexplained, total -145, sorted desc",
                  d["excCount"] == 3 and d["excUnexplained"] == 1
                  and approx(d["excTotal"], -145)
                  and d["excOrder"] == ["ORD-1016", "ORD-1002", "ORD-1009"],
                  json.dumps(d["excOrder"]))
            check("exceptions by reason commission/shipping/unexplained",
                  d["excByReason"].get("commission") == [1, -45]
                  and d["excByReason"].get("shipping") == [1, -20]
                  and d["excByReason"].get("unexplained") == [1, -80],
                  json.dumps(d["excByReason"], ensure_ascii=False))
            check("channel aging grand = pending 2427.50, 2 orders",
                  approx(d["agingGrand"], 2427.50) and d["agingCount"] == 2
                  and approx(d["agingRows"]["own"], 1236.50)
                  and approx(d["agingRows"]["market"], 1191))
            check("aging buckets seed + boundary mapping",
                  approx(d["agingBuckets"]["0-7 أيام"], 1236.50)
                  and approx(d["agingBuckets"]["8-14 يوم"], 1191)
                  and d["bucketBounds"] == ["0-7 أيام", "0-7 أيام", "8-14 يوم",
                      "8-14 يوم", "15-30 يوم", "15-30 يوم", "31-60 يوم",
                      "31-60 يوم", "أكثر من 60 يوم"],
                  json.dumps(d["bucketBounds"], ensure_ascii=False))
            check("returns list with statuses",
                  d["rets"] == [["ORD-1008", "received"],
                                ["ORD-1010", "refund_pending"],
                                ["ORD-1015", "pending"]],
                  json.dumps(d["rets"]))
            check("filters exception/returnStatus",
                  d["fException"] == ["ORD-1016"] and d["fReturn"] == ["ORD-1015"])
            check("validation ok/refund> gross/dup/fractional qty/bad channel",
                  d["valOk"] == 0 and d["valRefund"] >= 1 and d["valDup"] >= 1
                  and d["valQty"] >= 1 and d["valBadChannel"] >= 1)
            check("month lock blocks same channel-month only",
                  any("مقفل" in e for e in d["valLocked"])
                  and d["lockedOtherChannel"] is False,
                  json.dumps(d["valLocked"], ensure_ascii=False))
            check("import EN headers: 1 ok, numbered row errors",
                  d["impEnCount"] == 1 and len(d["impEnErrors"]) == 2
                  and "صف 3" in d["impEnErrors"][0] and "صف 4" in d["impEnErrors"][1],
                  json.dumps(d["impEnErrors"], ensure_ascii=False))
            check("import AR headers + Arabic channel/status/reason + d/m/Y date",
                  d["impArCount"] == 2 and not d["impArErrors"]
                  and d["impArFirst"] == ["market", "2026-12-20", "commission", 1273]
                  and d["impArPending"] is None,
                  json.dumps(d["impArErrors"], ensure_ascii=False))
            check("import into locked month rejected per row",
                  d["impLockedCount"] == 0
                  and any("مقفل" in e for e in d["impLockedErrors"]),
                  json.dumps(d["impLockedErrors"], ensure_ascii=False))
            check("import without valid headers -> null orders",
                  d["impNoHeader"] is None)
            check("backup round-trip ok (orders/locks/mode)",
                  d["backupOk"] and d["backupOrders"] == 18
                  and d["backupLocked"] == ["market|2026-11"]
                  and d["backupMode"] == "sample")
            check("backup wrong app + tampered refund rejected",
                  d["backupWrongApp"] is False and d["backupTampered"] is False)
            check("Excel XML export: 8 sheets + exception row",
                  d["xmlSheets"] and d["xmlHasException"])
            check("v3 grade B + break-even/target/safety/actual/CPA/below",
                  d["be"] == ["B", 4, 6.67, 5, 1.67, 50, "below", -350], str(d["be"]))
            check("v3 grade F negative margin", d["gradeF"] == "F")
            check("backup ad spend/settings round-trip (now v5)",
                  d["bk3"] == [5, True, 450, 12], str(d["bk3"]))
            check("v2 backup accepted with ad defaults",
                  d["bk2"] == [True, 0, 25], str(d["bk2"]))
            check("CSV export->import round-trip 18 orders no errors",
                  d["csvRtCount"] == 18 and not d["csvRtErrors"],
                  json.dumps(d["csvRtErrors"], ensure_ascii=False))
            check("date parsing DMY/ISO/serial/Arabic month + DMY/MM-YYYY display",
                  d["dateParse"] == ["2026-12-29"] * 4 + ["", "29/12/2026",
                  "12/2026"], str(d["dateParse"]))
            check("number parsing thousands/parentheses/Arabic digits",
                  d["numParse"] == [1234.5, -1234.5, 1234.5], str(d["numParse"]))
            check("semicolon CSV import with DMY date",
                  d["semi"]["n"] == 1 and d["semi"]["date"] == "2026-12-29"
                  and not d["semi"]["errs"], str(d["semi"]))
            rt2 = d["roundTrip"]
            check("Excel export re-imports cleanly (18 orders, no errors)",
                  rt2["n"] == 18 and not rt2["errs"], str(rt2["errs"][:4]))
            check("Excel round-trip totals preserved",
                  approx(rt2["tot"]["gross"], EXPECTED["gross"])
                  and approx(rt2["tot"]["refund"], EXPECTED["refund"])
                  and approx(rt2["tot"]["net"], EXPECTED["net"])
                  and approx(rt2["tot"]["expected"], EXPECTED["expected"])
                  and approx(rt2["tot"]["received"], EXPECTED["received"])
                  and approx(rt2["tot"]["variance"], EXPECTED["variance"])
                  and approx(rt2["tot"]["contribution"], EXPECTED["contribution"]),
                  str(rt2["tot"]))
            check("Excel round-trip numbers typed as numbers", rt2["types"])
            check("Excel export typed date/number cells dd/mm/yyyy",
                  all(d["xmlTyped"].values()), str(d["xmlTyped"]))
            check("CSV export dates are DD/MM/YYYY only", d["csvDmy"])
            ct = d["clearingTotal"]
            check("v4 clearing identity expected=received+pending-variance",
                  approx(ct["expected"], ct["received"] + ct["pendingExpected"] - ct["variance"])
                  and approx(ct["clearingBalance"], 2572.50)
                  and approx(ct["clearingBalance"], ct["pendingExpected"] - ct["variance"]))
            check("v4 reserve held/released/outstanding/overdue",
                  approx(ct["reserveHeld"], 240) and approx(ct["reserveReleased"], 80)
                  and approx(ct["reserveOutstanding"], 160)
                  and ct["reserveOverdueCount"] == 1 and approx(ct["reserveOverdue"], 100))
            check("v4 disputes open/won/overdue, remainder earmarked not added",
                  ct["openDisputeCount"] == 1 and approx(ct["openDisputeAmount"], 80)
                  and ct["disputeOverdueCount"] == 1 and approx(ct["wonAmount"], 40)
                  and approx(ct["explainedClearing"], 240)
                  and approx(ct["clearingRemainder"], 2332.50))
            check("v4 deposit gap total/recorded/no-deposit/count",
                  approx(ct["bankDeposited"], 15007.55) and approx(ct["depositGapTotal"], 1736)
                  and approx(ct["recordedDepositShortfall"], 100)
                  and approx(ct["receivedNoDeposit"], 1636) and ct["depositGapCount"] == 2)
            check("v4 clearing per channel own/market/social balances",
                  approx(d["clearingRows"]["own"]["clearingBalance"], 1256.50)
                  and approx(d["clearingRows"]["market"]["clearingBalance"], 1316)
                  and approx(d["clearingRows"]["social"]["clearingBalance"], 0))
            check("v4 register ids + paid-unshipped memo",
                  d["regIds"] == ["ORD-1003", "ORD-1004", "ORD-1005", "ORD-1007",
                                  "ORD-1013", "ORD-1014", "ORD-1016"]
                  and d["pu"] == {"count": 2, "value": 2790, "expected": 2427.5,
                                  "oldest": 14, "ids": ["ORD-1014", "ORD-1005"]},
                  json.dumps(d["pu"]))
            check("v4 alerts reserve/dispute/deposit/unshipped = 4",
                  d["v4AlertCount"] == 4, str(d["v4AlertCount"]))
            check("v4 filters dispute/reserve-overdue/deposit-gap/unshipped",
                  d["fDisputeOpen"] == ["ORD-1016"] and d["fReserveOverdue"] == ["ORD-1005"]
                  and d["fDepositGap"] == ["ORD-1004", "ORD-1013"]
                  and d["fUnshipped"] == ["ORD-1005", "ORD-1014"])
            check("v4 lost dispute loss separate, net unchanged",
                  approx(d["lostLoss"], 20) and approx(d["lostNet"], 100))
            check("v4 validation reserve/dispute cap/none-amount/bad dates/ok",
                  d["valReserve"] >= 1 and d["valDisputeCap"] >= 1
                  and d["valDisputeNoneAmt"] >= 1 and d["valBadDates"] >= 2
                  and d["valV4Ok"] == [], str(d["valV4Ok"]))
            check("v4 import EN headers + numbered reserve error",
                  d["impV4"]["n"] == 1 and len(d["impV4"]["errs"]) == 1
                  and "صف 3" in d["impV4"]["errs"][0]
                  and d["impV4"]["first"] == [100, 40, "2027-01-05", "open", 80, 850,
                                              "2026-12-22"],
                  json.dumps(d["impV4"], ensure_ascii=False))
            check("v4 import AR headers dispute/reserve/deposit",
                  d["impArV4"]["n"] == 1 and not d["impArV4"]["errs"]
                  and d["impArV4"]["first"] == [50, "open", 60, 1150],
                  json.dumps(d["impArV4"], ensure_ascii=False))
            check("backup now version5 + dispute/reserve round-trip",
                  d["bk4"] == [5, True, "open", 100], str(d["bk4"]))
            check("v3 and v2 backups migrate with v4 defaults",
                  d["bkOld3"] == [True, 0, "none", None]
                  and d["bkOld2"] == [True, True, 0], str([d["bkOld3"], d["bkOld2"]]))
            check("backup unsupported version rejected", d["bkBadVer"] is False)
            check("Excel export v4 sheets + CSV round-trip keeps v4 fields",
                  d["xmlV4Sheets"] and d["csvV4"])
            # ---- v5 assertions ----
            fee = d["fee"]
            check("v5 SAMPLE fee audit expected/actual/diff/claimable",
                  approx(fee["expectedCommissionRecorded"], 1234.30)
                  and approx(fee["actualCommission"], 1279.30)
                  and approx(fee["commissionDiff"], 45)
                  and approx(fee["expectedGatewayRecorded"], 242.15)
                  and approx(fee["actualGatewayFee"], 262.15)
                  and approx(fee["gatewayDiff"], 20)
                  and approx(fee["totalDiff"], 65)
                  and approx(fee["claimable"], 65)
                  and approx(fee["negativeDiff"], 0), str(fee))
            check("v5 SAMPLE audited 16 / unaudited 2 / claims open 2 overdue 1",
                  fee["audited"] == 16 and fee["unaudited"] == 2
                  and fee["partiallyAudited"] == 0 and fee["openClaims"] == 2
                  and approx(fee["openClaimAmount"], 65)
                  and fee["overdueClaims"] == 1
                  and approx(fee["overdueClaimAmount"], 45))
            check("v5 SAMPLE claim rows ORD-1002 +45 overdue / ORD-1009 +20 future",
                  d["feeRows"] == [["ORD-1002", 45, 0, 45, True],
                                   ["ORD-1009", 0, 20, 20, False]],
                  str(d["feeRows"]))
            check("v5 seed settlement days own3/market14/social7 + defaults",
                  d["seedSettlement"] == [["own", 3], ["market", 14], ["social", 7]]
                  and d["settleDefaults"] == [3, 14, 7, 7, 0, 3, 3]
                  and d["normalizeOldChannel"] == 14)
            check("v5 negative/unrecorded fee diff, claimable excludes negative",
                  d["negFee"] == [12, -2, None, -2, 0, False, True, 88, 100]
                  and approx(d["faSynth"]["totalDiff"], 9)
                  and approx(d["faSynth"]["claimable"], 11)
                  and approx(d["faSynth"]["negativeDiff"], -2)
                  and d["faSynth"]["audited"] == 1
                  and d["faSynth"]["partiallyAudited"] == 1
                  and d["faSynth"]["overdueClaims"] == 1, str(d["faSynth"]))
            check("v5 alerts claim overdue + payout overdue + pending return",
                  len(d["v5AlertTexts"]) == 3
                  and "مطالبة فرق رسوم" in d["v5AlertTexts"][0]
                  and "فات تاريخه المتوقع" in d["v5AlertTexts"][1]
                  and "بانتظار الفحص" in d["v5AlertTexts"][2],
                  str(d["v5AlertTexts"]))
            check("v5 filters fee claim / disposition / forecast",
                  d["fFeeClaim"] == ["ORD-1002", "ORD-1009"]
                  and d["fDisposition"] == ["ORD-1015"]
                  and d["fForecastOverdue"] == ["ORD-1005"]
                  and d["fForecastWithin"] == ["ORD-1014"])
            check("v5 SAMPLE payout forecast buckets",
                  d["forecast"]["buckets"] == [["overdue", 1, 1236.5],
                      ["within7", 1, 1191], ["days8_14", 0, 0], ["later", 0, 0]]
                  and approx(d["forecast"]["total"], 2427.50)
                  and d["forecast"]["rows"] == [
                      ["ORD-1005", "2026-12-24", -2, "overdue", 1236.5],
                      ["ORD-1014", "2026-12-26", 0, "within7", 1191]],
                  str(d["forecast"]))
            check("v5 forecast boundaries -1/0/7/8/14/15 + synthetic buckets",
                  d["forecastBounds"] == ["overdue", "within7", "within7",
                      "days8_14", "days8_14", "later"]
                  and d["pfSynth"] == [["overdue", 1], ["within7", 2],
                      ["days8_14", 2], ["later", 1]], str(d["pfSynth"]))
            check("v5 SAMPLE return disposition totals",
                  d["rdSeed"]["count"] == 2
                  and approx(d["rdSeed"]["returnCost"], 1180)
                  and approx(d["rdSeed"]["recoveryValue"], 460)
                  and approx(d["rdSeed"]["dispositionLoss"], 0)
                  and approx(d["rdSeed"]["handlingCost"], 25)
                  and approx(d["rdSeed"]["totalDispositionCost"], 25)
                  and d["rdSeed"]["pendingInspection"] == 1, str(d["rdSeed"]))
            check("v5 disposition COGS restock/discount/writeoff/pending/supplier",
                  d["rdSynth"] == [["restock", 920, 0, 0, -65],
                      ["discount", 920, 420, 420, -485],
                      ["writeoff", 920, 920, 920, -985],
                      ["pending", 920, 0, 0, -65],
                      ["supplier", 920, 0, 0, -65]], str(d["rdSynth"]))
            check("v5 disposition synthetic totals + zero checks",
                  approx(d["rdSynthTotal"]["returnCost"], 4600)
                  and approx(d["rdSynthTotal"]["recoveryValue"], 1420)
                  and approx(d["rdSynthTotal"]["dispositionLoss"], 1340)
                  and approx(d["rdSynthTotal"]["handlingCost"], 50)
                  and approx(d["rdSynthTotal"]["totalDispositionCost"], 1390)
                  and approx(d["rdSynthTotal"]["supplierRecoveryExpected"], 700)
                  and all(abs(v) < 0.005 for v in d["rdChecks"]),
                  str(d["rdSynthTotal"]))
            check("v5 validation errors + restock-low is an error + ok case",
                  d["valV5"]["actualNeg"] >= 1 and d["valV5"]["claimBad"] >= 1
                  and d["valV5"]["claimDueBad"] >= 1
                  and d["valV5"]["dispNonReturn"] >= 1
                  and d["valV5"]["recoveryOver"] >= 1
                  and d["valV5"]["handlingNeg"] >= 1
                  and len(d["valV5"]["restockLow"]) >= 1
                  and d["valV5"]["ok"] == [] and d["valV5"]["settleBad"] >= 1,
                  str(d["valV5"]))
            check("v5 import EN headers + numbered restock error",
                  d["impV5"]["n"] == 2 and len(d["impV5"]["errs"]) == 1
                  and "صف 4" in d["impV5"]["errs"][0]
                  and d["impV5"]["first"] == [237, "open", "2026-12-25"]
                  and d["impV5"]["second"] == ["discount", 200, 10],
                  str(d["impV5"]))
            check("v5 import AR headers disposition/claim",
                  d["impArV5"]["n"] == 1 and not d["impArV5"]["errs"]
                  and d["impArV5"]["first"] == [0, "none", "writeoff", 5],
                  str(d["impArV5"]))
            check("v5 backup version5 + settlement/actual/disposition round-trip",
                  d["bk5"] == [5, True, [3, 14, 7], 237, None, "restock", "pending"],
                  str(d["bk5"]))
            check("v4/v3/v2 backups migrate v5 defaults + settlement defaults",
                  all(d[f"bkOldV{v}"] == [True, [3, 14, 7], None, "none",
                      "pending", 0, "none"] for v in (4, 3, 2)),
                  str([d["bkOldV4"], d["bkOldV3"], d["bkOldV2"]]))
            check("v5 backup bad settlementDays rejected",
                  d["bkBadSettle"] is False)
            check("Excel export v5 sheets, details before summary, guide last",
                  d["xmlV5Sheets"] and d["xmlSheetOrder"][0] == "الطلبات"
                  and d["xmlSheetOrder"][-2] == "ملخص"
                  and d["xmlSheetOrder"][-1] == "دليل الاستخدام",
                  str(d["xmlSheetOrder"]))
            check("CSV round-trip keeps v5 fields (null actual preserved)",
                  d["csvV5"])

# ---------- sample-data.csv matches seed ----------
csv_path = ROOT / "sample-data.csv"
check("sample-data.csv exists", csv_path.exists())
if csv_path.exists():
    rows = list(csv.DictReader(csv_path.read_text(encoding="utf-8").splitlines()))
    check("csv 18 SAMPLE orders", len(rows) == 18
          and all("SAMPLE" in r["product"] for r in rows))
    gross = sum(float(r["qty"]) * float(r["unitPrice"]) for r in rows)
    refund = sum(float(r["refund"]) for r in rows)
    received = sum(float(r["received"]) for r in rows if r["received"] != "")
    check("sample-data.csv dates are DD/MM/YYYY",
          all(__import__("re").fullmatch(r"\d{2}/\d{2}/\d{4}", r["date"])
              for r in rows))
    check("csv v5 columns actual fees/claim/disposition",
          rows[1]["actualCommission"] == "237.0"
          and rows[8]["actualGatewayFee"] == "57.75"
          and rows[4]["actualCommission"] == ""
          and rows[1]["feeClaimStatus"] == "open"
          and rows[7]["returnDisposition"] == "restock"
          and rows[7]["returnRecoveryValue"] == "460"
          and rows[14]["returnDisposition"] == "pending",
          str([rows[1], rows[7]]))
    check("csv v4 columns reserve/dispute/deposit",
          rows[4]["reserveHeld"] == "100" and rows[15]["disputeStatus"] == "open"
          and rows[12]["bankDeposit"] == "" and rows[3]["bankDeposit"] == "876",
          str([rows[4], rows[15]]))
    check("csv gross/refund/received match seed totals",
          approx(gross, EXPECTED["gross"]) and approx(refund, EXPECTED["refund"])
          and approx(received, EXPECTED["received"]),
          f"{gross} {refund} {received}")

# ---------- preview.svg / README ----------
svg = (ROOT / "preview.svg").read_text(encoding="utf-8")
check("preview.svg is illustration with SAMPLE values",
      "SAMPLE" in svg and "21,850" in svg and "not a screenshot" in svg
      and 'viewBox="0 0 1200 630"' in svg)
readme = (ROOT / "README.md").read_text(encoding="utf-8")
check("README live URL + v5 features",
      "https://ahmedezzat72.github.io/ecommerce-seller-finance/" in readme
      and "الإصدار 5 — 02/01/2027" in readme and "درجة" in readme and "استثناءات التحويل" in readme
      and "الحساب الوسيط" in readme and "الاحتياطي المحتجز" in readme
      and "فجوة الإيداع" in readme and "مدفوع ولم يشحن" in readme
      and "تدقيق الرسوم" in readme and "توقع التحويلات" in readme
      and "مصير المرتجعات" in readme and "أيام التسوية" in readme
      and "version 5" in readme
      and "أعمار مستحقات القنوات" in readme and "قفل شهر قناة بيع" in readme
      and "يوم/شهر/سنة" in readme)
check("no shadda in app/readme/workbook/preview",
      "ّ" not in readme + html + svg
      + (ROOT / "build_workbook.py").read_text(encoding="utf-8"))
check("README portfolio + GitHub links",
      "https://ahmedezzat72.github.io/" in readme
      and "https://github.com/ahmedezzat72" in readme)
check("README preview illustration note + honest SAMPLE",
      "ليست لقطة شاشة" in readme and "SAMPLE" in readme)
check("README English summary", "## English summary" in readme)

# ---------- Workbook structure (openpyxl) ----------
from openpyxl import load_workbook  # noqa: E402

xlsx = ROOT / "ecommerce-seller-finance.xlsx"
check("workbook exists", xlsx.exists())
wb = load_workbook(xlsx)
check("15 sheets Home first guide last", wb.sheetnames == ["الرئيسية", "طلبات",
      "قنوات وعمولات", "مطابقة التحويلات", "حساب وسيط القنوات", "تدقيق الرسوم",
      "توقع التحويلات", "مصير المرتجعات", "استثناءات التحويل",
      "أعمار مستحقات القنوات", "هامش SKU", "درجة الصنف والإعلان", "لوحة",
      "فحوصات", "دليل الاستخدام"], str(wb.sheetnames))
check("home links + back links",
      wb["الرئيسية"]["B6"].hyperlink.location == "'طلبات'!A1"
      and wb["طلبات"]["BE1"].hyperlink.location == "'الرئيسية'!A1"
      and wb["دليل الاستخدام"]["B1"].hyperlink.location == "'الرئيسية'!A1"
      and wb["حساب وسيط القنوات"]["O1"].hyperlink.location == "'الرئيسية'!A1")
check("orders v5 columns AP-BD + seed values",
      wb["طلبات"]["AP1"].value == "العمولة الفعلية"
      and wb["طلبات"]["AR1"].value == "حالة مطالبة الرسوم"
      and wb["طلبات"]["AY1"].value == "تاريخ التحويل المتوقع"
      and wb["طلبات"]["AZ1"].value == "مصير المرتجع"
      and wb["طلبات"]["BD1"].value == "خسارة مصير المرتجع"
      and wb["طلبات"]["AP3"].value == 237
      and wb["طلبات"]["AR3"].value == "مطالبة مفتوحة"
      and wb["طلبات"]["AP6"].value is None
      and wb["طلبات"]["AZ9"].value == "إعادة إلى المخزون"
      and wb["طلبات"]["BA9"].value == 460
      and str(wb["طلبات"]["AU3"].value).startswith("=IF")
      and str(wb["طلبات"]["AY3"].value).startswith("=IF")
      and "INDEX" in str(wb["طلبات"]["AY3"].value)
      and wb["قنوات وعمولات"]["N1"].value == "أيام التسوية المتوقعة"
      and [wb["قنوات وعمولات"].cell(row=r, column=14).value for r in (2, 3, 4)] == [3, 14, 7]
      and wb["قنوات وعمولات"]["O1"].hyperlink.location == "'الرئيسية'!A1"
      and wb["تدقيق الرسوم"]["E1"].hyperlink.location == "'الرئيسية'!A1"
      and wb["توقع التحويلات"]["D1"].hyperlink.location == "'الرئيسية'!A1"
      and wb["مصير المرتجعات"]["H1"].hyperlink.location == "'الرئيسية'!A1")
check("orders v4 columns AA-AO + seed values",
      wb["طلبات"]["AA1"].value == "الاحتياطي المحتجز"
      and wb["طلبات"]["AE1"].value == "حالة النزاع"
      and wb["طلبات"]["AO1"].value == "قيمة مذكرة مدفوع ولم يشحن"
      and wb["طلبات"]["AA6"].value == 100
      and wb["طلبات"]["AE17"].value == "نزاع مفتوح"
      and str(wb["طلبات"]["AD6"].value).startswith("=IF")
      and str(wb["طلبات"]["AN5"].value).startswith("=IF"))
check("orders v2 columns X/Y/Z + seed values",
      wb["طلبات"]["X1"].value == "حالة المرتجع" and wb["طلبات"]["Y1"].value == "سبب الاستثناء"
      and wb["طلبات"]["Z1"].value == "ملاحظة" and wb["طلبات"]["Y3"].value == "فرق عمولة قناة"
      and wb["طلبات"]["X9"].value == "تم استلام المرتجع")
check("all sheets RTL", all(wb[s].sheet_view.rightToLeft for s in wb.sheetnames))
check("workbook no external links", not getattr(wb, "_external_links", []))
ws = wb["طلبات"]
check("orders freeze + filter", ws.freeze_panes == "A2" and bool(ws.auto_filter.ref))
check("orders print A4 landscape fit", ws.page_setup.orientation == "landscape"
      and str(ws.page_setup.paperSize) == str(ws.PAPERSIZE_A4)
      and ws.sheet_properties.pageSetUpPr.fitToPage)
check("orders seed 18 + spare formula rows",
      ws["A2"].value == "ORD-1001" and ws["A19"].value == "ORD-1018"
      and ws["A20"].value is None and str(ws["J61"].value).startswith("=IF"))
check("orders formulas INDEX/MATCH commission+gateway",
      "INDEX" in str(ws["O2"].value) and "MATCH" in str(ws["P2"].value))
check("yellow input / blue formula fills",
      ws["A2"].fill.fgColor.rgb.endswith("FFF2B8")
      and ws["J2"].fill.fgColor.rgb.endswith("DCE9F7"))
check("data validations present (channel/sku/status/return/reason/dispute/reserve/claim/disposition)",
      len(ws.data_validations.dataValidation) >= 12
      and len(wb["قنوات وعمولات"].data_validations.dataValidation) >= 1)
for sheet in ("قنوات وعمولات", "مطابقة التحويلات", "هامش SKU",
              "حساب وسيط القنوات",
              "استثناءات التحويل", "أعمار مستحقات القنوات"):
    formulas = " ".join(str(c.value) for row in wb[sheet].iter_rows() for c in row
                        if isinstance(c.value, str) and c.value.startswith("="))
    check(f"{sheet} live SUMIFS/COUNTIFS", "SUMIFS" in formulas and "COUNTIFS" in formulas)
check("dashboard formulas live", str(wb["لوحة"]["B12"].value).startswith("=SUM"))
check("18 workbook checks formulas", all(str(wb["فحوصات"].cell(row=r, column=2).value).startswith("=")
                                       for r in range(2, 20)))
check("dashboard v4 KPI formulas rows 23-29",
      all(str(wb["لوحة"].cell(row=r, column=2).value).startswith("=")
          for r in range(23, 30)))
check("dashboard v5 KPI formulas rows 30-37",
      all(str(wb["لوحة"].cell(row=r, column=2).value).startswith("=")
          for r in range(30, 38)))
import datetime as _dt
_date_cells = [c for wsx in wb.worksheets for row in wsx.iter_rows() for c in row
               if isinstance(c.value, (_dt.date, _dt.datetime))]
check("workbook date cells are real dates formatted dd/mm/yyyy",
      len(_date_cells) >= 18
      and all(c.number_format == "dd/mm/yyyy" for c in _date_cells),
      f"{len(_date_cells)} cells, formats "
      f"{sorted(set(c.number_format for c in _date_cells))}")
check("build_workbook.py standalone present",
      (ROOT / "build_workbook.py").exists()
      and "openpyxl" in (ROOT / "build_workbook.py").read_text(encoding="utf-8"))

# ---------- LibreOffice recalculation ----------
soffice = shutil.which("libreoffice") or shutil.which("soffice")
if soffice:
    with tempfile.TemporaryDirectory() as td:
        env = dict(os.environ, HOME=td)
        r = subprocess.run([soffice, "--headless", "--calc", "--convert-to", "xlsx",
                            "--outdir", td, str(xlsx)],
                           capture_output=True, text=True, timeout=180, env=env)
        out = Path(td) / xlsx.name
        check("LibreOffice headless recalc converts", r.returncode == 0 and out.exists(),
              (r.stdout + r.stderr)[:400])
        if out.exists():
            wb2 = load_workbook(out, data_only=True)
            vals = [wb2["فحوصات"].cell(row=r, column=2).value for r in range(2, 20)]
            check("recalculated 18 checks = 0.00",
                  all(v is not None and abs(float(v)) < 0.005 for v in vals), str(vals))
            dash = wb2["لوحة"]
            check("recalculated dashboard gross/net/expected/variance/contribution",
                  approx(dash["B3"].value, EXPECTED["gross"])
                  and approx(dash["B6"].value, EXPECTED["net"])
                  and approx(dash["B12"].value, EXPECTED["expected"])
                  and approx(dash["B14"].value, EXPECTED["variance"])
                  and approx(dash["B17"].value, EXPECTED["contribution"]),
                  str([dash[c].value for c in ("B3", "B6", "B12", "B14", "B17")]))
            check("recalculated dashboard v4 clearing/reserve/dispute/deposit/unshipped",
                  approx(dash["B23"].value, 2572.50) and approx(dash["B24"].value, 160)
                  and dash["B25"].value == 1 and approx(dash["B26"].value, 0)
                  and approx(dash["B27"].value, 1736) and dash["B28"].value == 2
                  and approx(dash["B29"].value, 2790),
                  str([dash[c].value for c in ("B23", "B24", "B25", "B26", "B27", "B28", "B29")]))
            clr_ws = wb2["حساب وسيط القنوات"]
            check("recalculated clearing sheet total row",
                  approx(clr_ws["B12"].value, 19316.05) and approx(clr_ws["F12"].value, 2572.50)
                  and approx(clr_ws["G12"].value, 160) and approx(clr_ws["H12"].value, 80)
                  and approx(clr_ws["I12"].value, 2332.50) and approx(clr_ws["K12"].value, 1736)
                  and approx(clr_ws["M12"].value, 2790) and clr_ws["N12"].value == 1,
                  str([clr_ws[c].value for c in ("B12", "F12", "G12", "H12", "I12", "K12", "M12")]))
            check("recalculated dashboard v5 fee/forecast/disposition",
                  approx(dash["B30"].value, 65) and approx(dash["B31"].value, 65)
                  and dash["B32"].value == 2 and dash["B33"].value >= 1
                  and approx(dash["B35"].value, 0) and approx(dash["B36"].value, 25)
                  and dash["B37"].value == 1,
                  str([dash[c].value for c in ("B30", "B31", "B32", "B33",
                                               "B34", "B35", "B36", "B37")]))
            check("recalculated v5 sheets fee/forecast/disposition totals",
                  approx(wb2["تدقيق الرسوم"]["B9"].value, 65)
                  and approx(wb2["تدقيق الرسوم"]["B10"].value, 65)
                  and wb2["تدقيق الرسوم"]["B11"].value == 16
                  and wb2["تدقيق الرسوم"]["B12"].value == 2
                  and approx(wb2["توقع التحويلات"]["C6"].value, 2427.50)
                  and wb2["توقع التحويلات"]["B6"].value == 2
                  and approx(wb2["مصير المرتجعات"]["C8"].value, 1180)
                  and approx(wb2["مصير المرتجعات"]["D8"].value, 460)
                  and approx(wb2["مصير المرتجعات"]["E8"].value, 0)
                  and approx(wb2["مصير المرتجعات"]["G8"].value, 25),
                  str([wb2["تدقيق الرسوم"]["B9"].value,
                       wb2["توقع التحويلات"]["C6"].value,
                       wb2["مصير المرتجعات"]["C8"].value]))
            check("recalculated dashboard v2: 1 unexplained, 2 open returns",
                  dash["B21"].value == 1 and dash["B22"].value == 2,
                  str([dash["B21"].value, dash["B22"].value]))
            exc_ws = wb2["استثناءات التحويل"]
            check("recalculated exceptions total count 3 / sum -145",
                  exc_ws["B9"].value == 3 and approx(exc_ws["C9"].value, -145),
                  str([exc_ws["B9"].value, exc_ws["C9"].value]))
            age_ws = wb2["أعمار مستحقات القنوات"]
            check("recalculated aging total = pending 2427.50",
                  approx(age_ws["G6"].value, 2427.50) and age_ws["H6"].value == 2,
                  str([age_ws["G6"].value, age_ws["H6"].value]))
            errors = []
            for s in wb2.sheetnames:
                for row in wb2[s].iter_rows():
                    for c in row:
                        if isinstance(c.value, str) and c.value.startswith("#"):
                            errors.append(f"{s}!{c.coordinate}={c.value}")
            check("no formula errors after recalc", not errors, "; ".join(errors[:5]))
else:
    print("SKIP  LibreOffice not available")

# ---------- Forbidden claims scan ----------
forbidden = [r"\bPOS\b", r"\bOdoo\b", r"\bSAP\b", r"\bOracle\b", r"\bQuickBooks\b",
             r"\bXero\b", r"Power BI", r"\bIFRS\b", r"\bCMA\b", r"\bACCA\b",
             r"Excel Specialist", r"\bsenior\b", r"Amazon", r"\bNoon\b", r"Jumia",
             r"Shopify", r"eBay", r"Etsy", r"18,000", r"20,000", r"18000", r"20000"]
hits = []
for name in ("index.html", "README.md", "preview.svg", "sample-data.csv", "build_workbook.py"):
    text = (ROOT / name).read_text(encoding="utf-8")
    for pat in forbidden:
        if re.search(pat, text, re.I):
            hits.append(f"{name}:{pat}")
check("forbidden claims/brands/salary scan clean", not hits, "; ".join(hits))

print(f"\n{PASS} passed, {FAIL} failed")
if FAILURES:
    print("Failures:", ", ".join(FAILURES))
sys.exit(1 if FAIL else 0)

