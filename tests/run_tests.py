#!/usr/bin/env python3
"""Tests for SellerLedger SAMPLE suite.

- Extracts the pure JS logic from index.html and runs assertions under node
  (seed totals, zero checks, filters, live entry, variance logic).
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
check("no external CDN/deps", "http" not in allowed and "cdn" not in html.lower()
      and "<link" not in html.lower() and "src=" not in head)
check("SAMPLE marked in app", html.count("SAMPLE") >= 8)
check("RTL Arabic app", 'lang="ar" dir="rtl"' in html)
check("localStorage persistence", "localStorage" in html)
check("CSV export/import present", "btnExport" in html and "fileImport" in html and "parseCsv" in html)
check("print styles present", "@media print" in html)
check("CRUD present", "orderForm" in html and "data-edit" in html and "data-del" in html)
check("reset SAMPLE + clear present", "btnReset" in html and "btnClear" in html)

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
            check("6 zero checks = 0", len(d["checks"]) == 6 and all(abs(v) < 0.005 for v in d["checks"]),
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
check("README demo placeholder marked not yet published",
      "https://ahmedezzat72.github.io/ecommerce-seller-finance/" in readme
      and "not yet published" in readme)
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
check("7 sheets in order", wb.sheetnames == ["شرح", "طلبات", "قنوات وعمولات",
      "مطابقة Payout", "هامش SKU", "لوحة", "فحوصات"], str(wb.sheetnames))
check("all sheets RTL", all(wb[s].sheet_view.rightToLeft for s in wb.sheetnames))
check("no external links", not getattr(wb, "_external_links", []))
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
check("data validations present (channel/sku/status)",
      len(ws.data_validations.dataValidation) >= 3)
for sheet in ("قنوات وعمولات", "مطابقة Payout", "هامش SKU"):
    formulas = " ".join(str(c.value) for row in wb[sheet].iter_rows() for c in row
                        if isinstance(c.value, str) and c.value.startswith("="))
    check(f"{sheet} live SUMIFS/COUNTIFS", "SUMIFS" in formulas and "COUNTIFS" in formulas)
check("dashboard formulas live", str(wb["لوحة"]["B12"].value).startswith("=SUM"))
check("7 workbook checks formulas", all(str(wb["فحوصات"].cell(row=r, column=2).value).startswith("=")
                                       for r in range(2, 9)))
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
            vals = [wb2["فحوصات"].cell(row=r, column=2).value for r in range(2, 9)]
            check("recalculated 7 checks = 0.00",
                  all(v is not None and abs(float(v)) < 0.005 for v in vals), str(vals))
            dash = wb2["لوحة"]
            check("recalculated dashboard gross/net/expected/variance/contribution",
                  approx(dash["B3"].value, EXPECTED["gross"])
                  and approx(dash["B6"].value, EXPECTED["net"])
                  and approx(dash["B12"].value, EXPECTED["expected"])
                  and approx(dash["B14"].value, EXPECTED["variance"])
                  and approx(dash["B17"].value, EXPECTED["contribution"]),
                  str([dash[c].value for c in ("B3", "B6", "B12", "B14", "B17")]))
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
