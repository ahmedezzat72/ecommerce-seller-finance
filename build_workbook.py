#!/usr/bin/env python3
"""Build ecommerce-seller-finance.xlsx — SellerLedger workbook v5 (02/01/2027).

Standalone (openpyxl only). Usage:
    python3 build_workbook.py            # writes ecommerce-seller-finance.xlsx beside this file
    python3 build_workbook.py out.xlsx   # optional output path

All data is fictional SAMPLE. Yellow = input, blue = formula.
Logic: net = gross - refund; commission = net * channel commission %;
gateway = (net + shipCharged) * channel gateway %;
expected payout = net + shipCharged - commission - gateway - shipCost;
variance = received - expected (blank until payout arrives);
COGS = disposition loss for returned discount/writeoff orders, else
0 for other returned orders and qty * unitCost otherwise;
v5 fee audit: actual commission/gateway from settlement statement, blank
= not recorded (never zero); fee difference explains payout variance and
never changes net sales or expected payout. Expected payout date =
order date + channel settlement days (administrative estimate, not a
channel promise). Return disposition loss enters COGS only for
discount/writeoff; supplier recovery is an expected memo amount.
contribution = net - COGS - commission - gateway - (shipCost - shipCharged).
v4 clearing per channel: expected = received + pending - variance;
clearing balance = expected - received = pending - variance;
reserve outstanding and open disputes are an earmarked part of that balance
(amounts already withheld/clawed inside pending or the received shortfall,
never added again); deposit gap = received - bank deposited (a later step
than payout variance); paid-unshipped (shipped orders) is a memo liability
only and changes no other total. Open disputes never change net sales;
won = recovered inside received; lost loss = dispute amount + its fee.
Seed dates are relative to the build date.
"""
import sys
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink

CHANNELS = [  # name, commission %, gateway %, settlement days
    ("متجر خاص SAMPLE", 0.0, 0.025, 3),
    ("منصة بيع SAMPLE", 0.12, 0.0, 14),
    ("قناة اجتماعية SAMPLE", 0.05, 0.018, 7),
]
FEE_CLAIM_AR = ["لا مطالبة", "مطالبة مفتوحة", "تم استرداد فرق الرسوم", "تم رفض المطالبة"]
DISPOSITION_AR = ["لا مصير بعد", "بانتظار الفحص", "إعادة إلى المخزون",
                  "خصم القيمة (بيع مخفض)", "شطب تالف", "إرجاع إلى المورد"]
SKUS = [  # sku, product, category, price, cost
    ("SKU-A", "سماعات لاسلكية SAMPLE", "إلكترونيات", 1200, 720),
    ("SKU-B", "حقيبة ظهر SAMPLE", "إكسسوارات", 850, 460),
    ("SKU-C", "مصباح مكتب SAMPLE", "منزل", 640, 350),
    ("SKU-D", "حذاء رياضي SAMPLE", "أزياء", 1600, 980),
    ("SKU-E", "زجاجة حرارية SAMPLE", "منزل", 420, 210),
    ("SKU-F", "لوحة مفاتيح SAMPLE", "إلكترونيات", 1450, 1050),
    ("SKU-G", "غطاء هاتف SAMPLE", "إكسسوارات", 180, 150),
]
STATUS_AR = {"delivered": "تم التسليم", "returned": "مرتجع",
             "refunded": "مسترد جزئيًا", "shipped": "قيد الشحن"}
RETURN_AR = ["لا مرتجع", "مرتجع بانتظار الاستلام", "تم استلام المرتجع",
             "استرداد بانتظار التنفيذ", "تمت التسوية"]
REASON_AR = ["فرق عمولة قناة", "فرق رسوم بوابة دفع", "فرق شحن",
             "مرتجع/استرداد لم يظهر بعد", "تسوية/خصم من القناة", "سبب آخر"]
DISPUTE_AR = ["لا نزاع", "نزاع مفتوح", "نزاع تم كسبه", "نزاع تمت خسارته"]
# v4 seed by order id: reserveHeld, reserveReleased, releaseDaysFromToday,
# disputeStatusAr, disputeAmount, disputeFee, disputeDaysAgo, dueDaysFromToday,
# owner, nextAction, bankDepositMode (same|none|minus100)
SEED_V4 = {
    "ORD-1005": (100, 0, -1, "لا نزاع", 0, 0, None, None, "", "", "same"),
    "ORD-1014": (80, 20, 10, "لا نزاع", 0, 0, None, None, "", "", "same"),
    "ORD-1003": (60, 60, -1, "لا نزاع", 0, 0, None, None, "", "", "same"),
    "ORD-1016": (0, 0, None, "نزاع مفتوح", 80, 0, 2, -1,
                 "البائع SAMPLE", "إرسال إثبات التسليم SAMPLE", "same"),
    "ORD-1007": (0, 0, None, "نزاع تم كسبه", 40, 0, 5, -2,
                 "البائع SAMPLE", "تم الاسترداد SAMPLE", "same"),
    "ORD-1013": (0, 0, None, "لا نزاع", 0, 0, None, None, "", "", "none"),
    "ORD-1004": (0, 0, None, "لا نزاع", 0, 0, None, None, "", "", "minus100"),
}
# seed return status / exception reason / note by order id (v2)
SEED_V2 = {
    "ORD-1002": ("لا مرتجع", "فرق عمولة قناة", "SAMPLE: عمولة المنصة أعلى من المتفق عليه"),
    "ORD-1008": ("تم استلام المرتجع", "", ""),
    "ORD-1009": ("لا مرتجع", "فرق شحن", "SAMPLE: خصم شحن إضافي من البوابة"),
    "ORD-1010": ("استرداد بانتظار التنفيذ", "", ""),
    "ORD-1015": ("مرتجع بانتظار الاستلام", "", ""),
}
# daysAgo, channelIdx, skuIdx, qty, refund, shipCharged, shipCost, status, payoutDelta|None
SEED = [
    (1, 0, 0, 2, 0, 60, 75, "delivered", 0),
    (2, 1, 3, 1, 0, 0, 90, "delivered", -45),
    (3, 2, 1, 1, 0, 50, 65, "delivered", 0),
    (4, 1, 0, 1, 0, 0, 80, "delivered", 0),
    (5, 0, 2, 2, 0, 60, 70, "shipped", None),
    (6, 1, 6, 4, 0, 0, 60, "delivered", 0),
    (7, 2, 4, 2, 0, 45, 60, "delivered", 0),
    (8, 1, 1, 1, 850, 0, 65, "returned", 0),
    (9, 0, 5, 1, 0, 60, 85, "delivered", -20),
    (10, 1, 2, 1, 200, 0, 70, "refunded", 0),
    (11, 2, 3, 1, 0, 70, 95, "delivered", 0),
    (12, 1, 4, 4, 0, 0, 60, "delivered", 0),
    (13, 0, 1, 2, 0, 60, 80, "delivered", 0),
    (14, 1, 5, 1, 0, 0, 85, "shipped", None),
    (15, 2, 0, 1, 1200, 0, 75, "returned", 0),
    (16, 1, 3, 2, 0, 0, 110, "delivered", -80),
    (17, 0, 4, 3, 0, 50, 65, "delivered", 0),
    (18, 2, 6, 1, 0, 40, 55, "delivered", 0),
]

INDIGO = "241A5E"
CORAL = "FF7A59"
YELLOW = PatternFill("solid", fgColor="FFF2B8")   # input
BLUE = PatternFill("solid", fgColor="DCE9F7")     # formula
HEADER_FILL = PatternFill("solid", fgColor=INDIGO)
TITLE_FILL = PatternFill("solid", fgColor="3B2E7A")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=15)
BOLD = Font(name="Calibri", bold=True, size=11)
NORMAL = Font(name="Calibri", size=11)
THIN = Border(*[Side(style="thin", color="B9B0DD")] * 4)
MONEY = '#,##0.00'
PCT = '0.0%'
ORDERS_LAST = 61          # header + 60 rows (18 seed + spare)
CH_LAST = 10              # channel rows 2..10
SKU_LAST = 15             # sku rows 2..15


def r2(n):
    return round(n + 1e-9, 2)


def expected_payout(row):
    _, ch, sk, qty, refund, ship_ch, ship_cost, _, _ = row
    gross = qty * SKUS[sk][3]
    net = gross - refund
    commission = r2(net * CHANNELS[ch][1])
    gateway = r2((net + ship_ch) * CHANNELS[ch][2])
    return r2(net + ship_ch - commission - gateway - ship_cost)


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN
    ws.row_dimensions[row].height = 34


def setup_sheet(ws, widths, freeze="A2", landscape=True):
    ws.sheet_view.rightToLeft = True
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    if freeze:
        ws.freeze_panes = freeze
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:1"


def put(ws, row, col, value, fill=None, fmt=None, font=NORMAL, align=None):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = font
    cell.border = THIN
    if fill:
        cell.fill = fill
    if fmt:
        cell.number_format = fmt
    if align:
        cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    return cell


def back_link(ws, col):
    c = put(ws, 1, col, "عودة إلى الرئيسية", font=Font(name="Calibri", bold=True,
            color="0563C1", underline="single", size=11))
    c.hyperlink = Hyperlink(ref=c.coordinate, location="'الرئيسية'!A1")
    ws.column_dimensions[get_column_letter(col)].width = 22
    return c


def build(out_path):
    today = date.today()
    wb = Workbook()

    # ---------- الرئيسية (Home, first) ----------
    ws = wb.active
    ws.title = "الرئيسية"
    setup_sheet(ws, [46, 22, 62], freeze=None, landscape=False)
    put(ws, 1, 1, "SellerLedger — مالية بائع إلكتروني (بيانات SAMPLE)",
        fill=TITLE_FILL, font=TITLE_FONT)
    ws.merge_cells("A1:C1")
    put(ws, 2, 1, "الإصدار 5 — 02/01/2027 · أعده أحمد عزت أحمد · القاهرة وعن بعد",
        font=BOLD)
    ws.merge_cells("A2:C2")
    put(ws, 3, 1, "كل البيانات تجريبية ومكتوب عليها SAMPLE. الخلايا الصفراء للإدخال "
                  "والزرقاء فيها معادلات. ابدأ من ورقة الطلبات، ودليل الاستخدام في آخر ورقة.")
    ws.merge_cells("A3:C3")
    ws.row_dimensions[3].height = 34
    home_links = [
        ("طلبات", "إدخال الطلبات والرسوم الفعلية ومصير المرتجعات والاحتياطي والنزاعات والإيداع البنكي"),
        ("قنوات وعمولات", "نسب العمولة ورسوم البوابة ومجاميع كل قناة"),
        ("مطابقة التحويلات", "المتوقع مقابل المستلم والفرق وبانتظار التحويل"),
        ("حساب وسيط القنوات", "إثبات رصيد الوسيط والاحتياطي والنزاعات وفجوة الإيداع"),
        ("تدقيق الرسوم", "العمولة ورسوم البوابة الفعلية مقابل المتوقعة ومطالبات فروق الرسوم"),
        ("توقع التحويلات", "شرائح التحويلات المنتظرة حسب تاريخ التحويل المتوقع"),
        ("مصير المرتجعات", "تكلفة المرتجع وقيمة الاسترداد وخسارة المصير والمناولة"),
        ("استثناءات التحويل", "مجموع الفروق حسب السبب"),
        ("أعمار مستحقات القنوات", "بانتظار التحويل حسب مدة الانتظار"),
        ("هامش SKU", "هامش مساهمة كل صنف"),
        ("درجة الصنف والإعلان", "درجة A إلى F ونقطة تعادل الإعلان ROAS"),
        ("لوحة", "المؤشرات الرئيسية"),
        ("فحوصات", "فحوصات مطابقة يجب أن تكون كلها 0.00"),
        ("دليل الاستخدام", "شرح طريقة الحساب والافتراضات خطوة بخطوة"),
    ]
    put(ws, 5, 1, "الورقة", font=BOLD)
    put(ws, 5, 2, "رابط", font=BOLD)
    put(ws, 5, 3, "ما فيها", font=BOLD)
    style_header(ws, 5, 3)
    for i, (name, desc) in enumerate(home_links, 6):
        put(ws, i, 1, name, font=BOLD)
        c = put(ws, i, 2, "افتح " + name,
                font=Font(name="Calibri", bold=True, color="0563C1",
                          underline="single", size=11))
        c.hyperlink = Hyperlink(ref=c.coordinate, location=f"'{name}'!A1")
        put(ws, i, 3, desc)
    kpi_start = 6 + len(home_links) + 1
    put(ws, kpi_start, 1, "مؤشرات سريعة (من ورقة لوحة)", font=BOLD)
    for i, (label, ref) in enumerate([
            ("صافي المبيعات", "لوحة!B6"), ("التحويل المتوقع", "لوحة!B12"),
            ("فرق التحويل", "لوحة!B14"), ("رصيد الحساب الوسيط المتبقي", "لوحة!B23"),
            ("احتياطي محتجز متبق", "لوحة!B24"), ("فجوة الإيداع البنكي", "لوحة!B27"),
            ("مدفوع ولم يشحن — قيمة مذكرة", "لوحة!B29"),
            ("فرق الرسوم المسجلة", "لوحة!B30"),
            ("قابل للمطالبة من فرق الرسوم", "لوحة!B31"),
            ("تحويلات متأخرة عن التاريخ المتوقع", "لوحة!B34"),
            ("خسارة مصير المرتجعات", "لوحة!B35")], kpi_start + 1):
        put(ws, i, 1, label)
        put(ws, i, 2, f"={ref}", fill=BLUE, fmt=MONEY)

    # ---------- دليل الاستخدام (guide, created now, moved last at the end) ----------
    ws = wb.create_sheet("دليل الاستخدام")
    setup_sheet(ws, [110, 22], freeze=None, landscape=False)
    back_link(ws, 2)
    lines = [
        ("SellerLedger — مالية بائع إلكتروني (بيانات SAMPLE)", TITLE_FONT, TITLE_FILL),
        ("كل البيانات تجريبية ومكتوب عليها SAMPLE. أسماء قنوات البيع والمنتجات عامة وليست أسماء منصات أو منتجات حقيقية.", BOLD, None),
        ("الخلايا الصفراء للإدخال، والزرقاء فيها معادلات. لا توجد وحدات ماكرو ولا روابط خارجية. تواريخ البيانات التجريبية محسوبة بالنسبة إلى يوم إنشاء الملف.", NORMAL, None),
        ("طريقة الحساب والافتراضات:", BOLD, None),
        ("• إجمالي المبيعات = الكمية × سعر الوحدة. صافي المبيعات = الإجمالي − المبلغ المسترد أو قيمة المرتجع.", NORMAL, None),
        ("• عمولة القناة = صافي المبيعات × نسبة عمولة القناة.", NORMAL, None),
        ("• رسوم بوابة الدفع = (صافي المبيعات + الشحن المحصل من العميل) × نسبة رسوم البوابة.", NORMAL, None),
        ("• التحويل المتوقع = صافي المبيعات + الشحن المحصل من العميل − عمولة القناة − رسوم بوابة الدفع − تكلفة الشحن.", NORMAL, None),
        ("  افتراض واضح: تخصم تكلفة الشحن قبل التحويل في كل قنوات البيع، حتى تكون المقارنة موحدة.", NORMAL, None),
        ("• فرق التحويل = المبلغ المستلم فعلا − التحويل المتوقع، ويظهر بعد وصول التحويل فقط. اترك مبلغ التحويل المستلم فارغا إذا لم يصل بعد.", NORMAL, None),
        ("• تكلفة البضاعة المباعة: للمرتجع خصم القيمة أو الشطب تساوي خسارة المصير (تكلفة المرتجع − قيمة الاسترداد)، ولغيره من المرتجعات صفر، وفي غير المرتجع تساوي الكمية × تكلفة الوحدة.", NORMAL, None),
        ("• هامش المساهمة = صافي المبيعات − تكلفة البضاعة المباعة − عمولة القناة − رسوم بوابة الدفع − (تكلفة الشحن − الشحن المحصل).", NORMAL, None),
        ("الأوراق: الرئيسية أولا وفيها روابط لكل ورقة، ثم طلبات (60 صفا وفيها صفوف احتياطية) · قنوات وعمولات · مطابقة التحويلات · حساب وسيط القنوات · استثناءات التحويل · أعمار مستحقات القنوات · هامش SKU · درجة الصنف والإعلان · لوحة · فحوصات المطابقة، ودليل الاستخدام آخر ورقة. في كل ورقة رابط عودة إلى الرئيسية. التواريخ خلايا تاريخ حقيقية بصيغة يوم/شهر/سنة.", NORMAL, None),
        ("الإصدار 5 — 02/01/2027: تدقيق رسوم فعلي لكل طلب ومطالبات فروق الرسوم، وتوقع تاريخ التحويل حسب أيام تسوية القناة، ومصير المرتجعات وقيمة استردادها، مع الحساب الوسيط والاحتياطي والنزاعات وفجوة الإيداع ومدفوع ولم يشحن من الإصدار السابق.", BOLD, None),
        ("• تدقيق الرسوم: سجل العمولة الفعلية ورسوم بوابة الدفع الفعلية من كشف التسوية، والفارغ يعني غير مسجل ولا يفترض صفرا. فرق كل رسم = الفعلي − المتوقع، والقابل للمطالبة هو الجزء الموجب فقط. فرق الرسوم تفسير محتمل لفرق التحويل ولا يغير صافي المبيعات ولا التحويل المتوقع حتى لا يحسب مرتين، وهو سبب تحقيق وليس إثبات زيادة.", NORMAL, None),
        ("• توقع التحويلات: تاريخ التحويل المتوقع = تاريخ الطلب + أيام تسوية القناة من ورقة قنوات وعمولات، وهو تقدير إداري للمتابعة وليس وعدا من القناة. الشرائح: متأخر عن التاريخ المتوقع، خلال 7 أيام، من 8 إلى 14 يوم، بعد 14 يوم.", NORMAL, None),
        ("• مصير المرتجعات: حدد مصير كل مرتجع بعد الفحص. خسارة المصير عند خصم القيمة أو الشطب فقط تدخل تكلفة البضاعة المباعة، وإعادة المخزون وبانتظار الفحص والإرجاع للمورد لا تدخلها، وقيمة استرداد المورد متوقعة كمذكرة. إجمالي تكلفة المصير = خسارة المصير + تكلفة المناولة.", NORMAL, None),
        ("• الحساب الوسيط لكل قناة: التحويل المتوقع الكلي = المستلم + بانتظار التحويل − فرق التحويل. رصيد الوسيط المتبقي = المتوقع − المستلم، ويساوي بانتظار التحويل − فرق التحويل.", NORMAL, None),
        ("• الاحتياطي المحتجز مبلغ حجزته القناة أو البوابة من التسوية، والمفرج عنه ما عاد إليك، والمتبقي = المحتجز − المفرج عنه. سجل تاريخ الإفراج المتوقع وتابع أي متبق فات تاريخه.", NORMAL, None),
        ("• النزاع يسجل على الطلب: مفتوح أو تم كسبه أو تمت خسارته، مع المبلغ والرسوم وتاريخ استحقاق الرد والمسؤول والخطوة التالية. النزاع المفتوح يعزل في الحساب الوسيط ولا يغير صافي المبيعات، والمكسب يعني أن المبلغ استرد ودخل في المستلم، وخسارة النزاع تظهر منفصلة بمبلغه + رسومه.", NORMAL, None),
        ("• طريقة تسجيل مهمة: الاحتياطي المتبقي ومبلغ النزاع المفتوح جزء مخصص داخل رصيد الوسيط، أي مبلغ محجوز أو مخصوم فعلا داخل بانتظار التحويل أو عجز المستلم، لا مبلغ إضافي فوقهما حتى لا يحسب مرتين.", NORMAL, None),
        ("• فجوة الإيداع البنكي = التحويل المستلم − المودع في البنك، وهي خطوة لاحقة للتحويل ومختلفة عن فرق التحويل. اترك مبلغ الإيداع فارغا إذا لم يودع بعد.", NORMAL, None),
        ("• مدفوع ولم يشحن: الطلبات قيد الشحن تظهر قيمتها (صافي المبيعات + الشحن المحصل) كمذكرة التزام فقط، وليست إيرادا مكتملا، ولا تغير أي إجمالي آخر.", NORMAL, None),
        ("• استثناءات التحويل: اختر سبب كل فرق في عمود سبب الاستثناء. الفرق الذي بلا سبب يعد غير مصنف ويظهر في ورقة الاستثناءات.", NORMAL, None),
        ("• أعمار مستحقات القنوات: المبلغ المتوقع الذي لم يصل بعد، موزع حسب مدة الانتظار من تاريخ الطلب حتى التاريخ في خلية «حتى تاريخ». غير هذا التاريخ ليتحدث التوزيع.", NORMAL, None),
        ("• حالة المرتجع تتابع المرتجع أو الاسترداد حتى تتم التسوية، ولا تغير الحسابات.", NORMAL, None),
        ("• قفل شهر قناة البيع والاستيراد والنسخة الاحتياطية موجودة في تطبيق الويب. في هذا الملف يمكنك حماية الورقة يدويا إذا احتجت.", NORMAL, None),
        ("لبداية فترة جديدة: انسخ الملف، وامسح الخلايا الصفراء في ورقة الطلبات فقط، ثم ابدأ الإدخال. المعادلات جاهزة.", NORMAL, None),
        ("ما لا يفعله هذا الملف: هو نموذج لعرض الأعمال والتعليم أعده محاسب، وليس نظاما متكاملا ولا يعد إقرارات ضريبية.", NORMAL, None),
        ("أعده أحمد عزت أحمد، محاسب تقارير مالية وقوائم أرباح وخسائر ومطابقة إيرادات وأنظمة Excel، القاهرة وعن بعد.", NORMAL, None),
    ]
    for i, (text, font, fill) in enumerate(lines, 1):
        c = put(ws, i, 1, text, fill=fill, font=font, align="right")
        c.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        ws.row_dimensions[i].height = 30 if i == 1 else 22

    # ---------- طلبات ----------
    ws = wb.create_sheet("طلبات")
    headers = ["رقم الطلب", "التاريخ", "قناة البيع", "SKU", "المنتج", "التصنيف", "الكمية",
               "سعر الوحدة", "تكلفة الوحدة", "إجمالي المبيعات", "المبلغ المسترد", "صافي المبيعات",
               "الشحن المحصل", "تكلفة الشحن", "عمولة القناة", "رسوم بوابة الدفع", "التحويل المتوقع",
               "التحويل المستلم", "فرق التحويل", "تكلفة البضاعة المباعة", "هامش المساهمة", "حالة الطلب", "حالة التحويل",
               "حالة المرتجع", "سبب الاستثناء", "ملاحظة",
               "الاحتياطي المحتجز", "الاحتياطي المفرج عنه", "تاريخ الإفراج عن الاحتياطي",
               "احتياطي متبق", "حالة النزاع", "مبلغ النزاع", "رسوم النزاع",
               "تاريخ فتح النزاع", "تاريخ استحقاق الرد على النزاع",
               "مسؤول متابعة النزاع", "الخطوة التالية في النزاع",
               "مبلغ الإيداع البنكي", "تاريخ الإيداع البنكي", "فجوة الإيداع",
               "قيمة مذكرة مدفوع ولم يشحن",
               "العمولة الفعلية", "رسوم بوابة الدفع الفعلية", "حالة مطالبة الرسوم",
               "مسؤول مطالبة الرسوم", "تاريخ استحقاق مطالبة الرسوم",
               "فرق العمولة", "فرق رسوم البوابة", "إجمالي فرق الرسوم",
               "قابل للمطالبة", "تاريخ التحويل المتوقع", "مصير المرتجع",
               "قيمة استرداد المرتجع", "تكلفة مناولة المرتجع",
               "تكلفة المرتجع", "خسارة مصير المرتجع"]
    widths = [12, 12, 20, 10, 24, 13, 9, 12, 12, 14, 14, 14, 11, 11, 12, 12, 14, 14, 12, 12, 14, 13, 16, 22, 22, 30,
              14, 15, 16, 12, 16, 12, 11, 14, 17, 20, 22, 14, 15, 12, 18,
              14, 17, 20, 20, 18, 13, 15, 15, 13, 17, 20, 16, 16, 13, 15]
    setup_sheet(ws, widths)
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))
    ws.auto_filter.ref = f"A1:BD{ORDERS_LAST}"
    back_link(ws, 57)
    ch_range = f"'قنوات وعمولات'!$A$2:$A${CH_LAST}"
    for r in range(2, ORDERS_LAST + 1):
        seed = SEED[r - 2] if r - 2 < len(SEED) else None
        inputs = {}
        if seed:
            days, ch, sk, qty, refund, ship_ch, ship_cost, status, delta = seed
            received = None if delta is None else r2(expected_payout(seed) + delta)
            oid = f"ORD-{1001 + r - 2}"
            v2 = SEED_V2.get(oid, ("لا مرتجع", "", ""))
            v4 = SEED_V4.get(oid, (0, 0, None, "لا نزاع", 0, 0, None, None, "", "", "same"))
            bank = None if (received is None or v4[10] == "none") else \
                (r2(received - 100) if v4[10] == "minus100" else received)
            _net = qty * SKUS[sk][3] - refund
            _exp_comm = r2(_net * CHANNELS[ch][1])
            _exp_gw = r2((_net + ship_ch) * CHANNELS[ch][2])
            _act_comm = None if received is None else _exp_comm
            _act_gw = None if received is None else _exp_gw
            _claim = ("لا مطالبة", None, None)
            if oid == "ORD-1002":
                _act_comm = r2(_exp_comm + 45)
                _claim = ("مطالبة مفتوحة", "البائع SAMPLE", today - timedelta(days=1))
            if oid == "ORD-1009":
                _act_gw = r2(_exp_gw + 20)
                _claim = ("مطالبة مفتوحة", "البائع SAMPLE", today + timedelta(days=7))
            _disp = ("بانتظار الفحص", 0, 0) if status == "returned" else ("لا مصير بعد", 0, 0)
            if oid == "ORD-1008":
                _disp = ("إعادة إلى المخزون", qty * SKUS[sk][4], 25)
            inputs = {1: oid, 2: today - timedelta(days=days), 24: v2[0],
                      42: _act_comm, 43: _act_gw, 44: _claim[0], 45: _claim[1],
                      46: _claim[2], 52: _disp[0], 53: _disp[1], 54: _disp[2],
                      25: v2[1] or None, 26: v2[2] or None,
                      27: v4[0], 28: v4[1],
                      29: (today + timedelta(days=v4[2])) if v4[2] is not None else None,
                      31: v4[3], 32: v4[4], 33: v4[5],
                      34: (today - timedelta(days=v4[6])) if v4[6] is not None else None,
                      35: (today + timedelta(days=v4[7])) if v4[7] is not None else None,
                      36: v4[8] or None, 37: v4[9] or None,
                      38: bank,
                      39: (today - timedelta(days=days) + timedelta(days=2))
                          if bank is not None else None,
                      3: CHANNELS[ch][0], 4: SKUS[sk][0], 5: SKUS[sk][1], 6: SKUS[sk][2],
                      7: qty, 8: SKUS[sk][3], 9: SKUS[sk][4], 11: refund,
                      13: ship_ch, 14: ship_cost, 18: received, 22: STATUS_AR[status]}
        for col in (1, 2, 3, 4, 5, 6, 7, 8, 9, 11, 13, 14, 18, 22, 24, 25, 26,
                    27, 28, 29, 31, 32, 33, 34, 35, 36, 37, 38, 39,
                    42, 43, 44, 45, 46, 52, 53, 54):
            fmt = "dd/mm/yyyy" if col in (2, 29, 34, 35, 39, 46) else \
                (MONEY if col in (8, 9, 11, 13, 14, 18, 27, 28, 32, 33, 38,
                                  42, 43, 53, 54) else None)
            put(ws, r, col, inputs.get(col), fill=YELLOW, fmt=fmt)
        formulas = {
            10: f'=IF($A{r}="","",ROUND($G{r}*$H{r},2))',
            12: f'=IF($A{r}="","",$J{r}-$K{r})',
            15: f'=IF($A{r}="","",ROUND($L{r}*INDEX(\'قنوات وعمولات\'!$B$2:$B${CH_LAST},MATCH($C{r},{ch_range},0)),2))',
            16: f'=IF($A{r}="","",ROUND(($L{r}+$M{r})*INDEX(\'قنوات وعمولات\'!$C$2:$C${CH_LAST},MATCH($C{r},{ch_range},0)),2))',
            17: f'=IF($A{r}="","",$L{r}+$M{r}-$O{r}-$P{r}-$N{r})',
            19: f'=IF(OR($A{r}="",$R{r}=""),"",$R{r}-$Q{r})',
            20: (f'=IF($A{r}="","",IF($V{r}="مرتجع",'
                 f'IF(OR($AZ{r}="خصم القيمة (بيع مخفض)",$AZ{r}="شطب تالف"),$BD{r},0),'
                 f'ROUND($G{r}*$I{r},2)))'),
            21: f'=IF($A{r}="","",$L{r}-$T{r}-$O{r}-$P{r}-($N{r}-$M{r}))',
            23: (f'=IF($A{r}="","",IF($R{r}="","بانتظار التحويل",'
                 f'IF($S{r}<-0.01,"عجز",IF($S{r}>0.01,"زيادة","مطابق"))))'),
            30: f'=IF($A{r}="","",ROUND($AA{r}-$AB{r},2))',
            40: f'=IF(OR($A{r}="",$R{r}="",$AL{r}=""),"",ROUND($R{r}-$AL{r},2))',
            41: f'=IF($A{r}="","",IF($V{r}="قيد الشحن",ROUND($L{r}+$M{r},2),0))',
            47: f'=IF(OR($A{r}="",$AP{r}=""),"",ROUND($AP{r}-$O{r},2))',
            48: f'=IF(OR($A{r}="",$AQ{r}=""),"",ROUND($AQ{r}-$P{r},2))',
            49: f'=IF(AND($AU{r}="",$AV{r}=""),"",ROUND(IF($AU{r}="",0,$AU{r})+IF($AV{r}="",0,$AV{r}),2))',
            50: f'=IF($A{r}="","",ROUND(MAX(IF($AU{r}="",0,$AU{r}),0)+MAX(IF($AV{r}="",0,$AV{r}),0),2))',
            51: (f'=IF($A{r}="","",$B{r}+IF(INDEX(\'قنوات وعمولات\'!$N$2:$N${CH_LAST},'
                 f'MATCH($C{r},{ch_range},0))="",7,'
                 f'INDEX(\'قنوات وعمولات\'!$N$2:$N${CH_LAST},MATCH($C{r},{ch_range},0))))'),
            55: f'=IF($A{r}="","",IF($V{r}="مرتجع",ROUND($G{r}*$I{r},2),0))',
            56: (f'=IF($A{r}="","",IF(AND($V{r}="مرتجع",'
                 f'OR($AZ{r}="خصم القيمة (بيع مخفض)",$AZ{r}="شطب تالف")),'
                 f'ROUND($BC{r}-$BA{r},2),0))'),
        }
        for col, f in formulas.items():
            fmt = "dd/mm/yyyy" if col == 51 else (MONEY if col != 23 else None)
            put(ws, r, col, f, fill=BLUE, fmt=fmt)
    dv_ch = DataValidation(type="list", formula1='"' + ",".join(c[0] for c in CHANNELS) + '"', allow_blank=True)
    dv_sku = DataValidation(type="list", formula1='"' + ",".join(s[0] for s in SKUS) + '"', allow_blank=True)
    dv_st = DataValidation(type="list", formula1='"' + ",".join(STATUS_AR.values()) + '"', allow_blank=True)
    dv_ret = DataValidation(type="list", formula1='"' + ",".join(RETURN_AR) + '"', allow_blank=True)
    dv_rsn = DataValidation(type="list", formula1='"' + ",".join(REASON_AR) + '"', allow_blank=True)
    dv_dis = DataValidation(type="list", formula1='"' + ",".join(DISPUTE_AR) + '"', allow_blank=True)
    dv_nonneg = DataValidation(type="decimal", operator="greaterThanOrEqual",
                               formula1="0", allow_blank=True,
                               showErrorMessage=True,
                               errorTitle="قيمة غير صالحة",
                               error="أدخل رقما غير سالب")
    dv_nonneg2 = DataValidation(type="decimal", operator="greaterThanOrEqual",
                               formula1="0", allow_blank=True,
                               showErrorMessage=True,
                               errorTitle="قيمة غير صالحة",
                               error="أدخل رقما غير سالب")
    dv_released = DataValidation(type="decimal", operator="lessThanOrEqual",
                                 formula1="AA2", allow_blank=True,
                                 showErrorMessage=True,
                                 errorTitle="احتياطي غير صالح",
                                 error="المفرج عنه لا يزيد على المحتجز")
    dv_claim = DataValidation(type="list", formula1='"' + ",".join(FEE_CLAIM_AR) + '"', allow_blank=True)
    dv_disp = DataValidation(type="list", formula1='"' + ",".join(DISPOSITION_AR) + '"', allow_blank=True)
    dv_nonneg3 = DataValidation(type="decimal", operator="greaterThanOrEqual",
                               formula1="0", allow_blank=True,
                               showErrorMessage=True,
                               errorTitle="قيمة غير صالحة",
                               error="أدخل رقما غير سالب أو اتركه فارغا إذا لم يسجل")
    dv_recovery = DataValidation(type="decimal", operator="lessThanOrEqual",
                                 formula1="BC2", allow_blank=True,
                                 showErrorMessage=True,
                                 errorTitle="قيمة استرداد غير صالحة",
                                 error="قيمة الاسترداد لا تزيد على تكلفة المرتجع")
    for dv, rng in ((dv_ch, f"C2:C{ORDERS_LAST}"), (dv_sku, f"D2:D{ORDERS_LAST}"),
                    (dv_st, f"V2:V{ORDERS_LAST}"), (dv_ret, f"X2:X{ORDERS_LAST}"),
                    (dv_rsn, f"Y2:Y{ORDERS_LAST}"), (dv_dis, f"AE2:AE{ORDERS_LAST}"),
                    (dv_nonneg, f"AA2:AA{ORDERS_LAST}"),
                    (dv_released, f"AB2:AB{ORDERS_LAST}"),
                    (dv_nonneg2, f"AF2:AG{ORDERS_LAST}"),
                    (dv_claim, f"AR2:AR{ORDERS_LAST}"),
                    (dv_disp, f"AZ2:AZ{ORDERS_LAST}"),
                    (dv_nonneg3, f"AP2:AQ{ORDERS_LAST}"),
                    (dv_recovery, f"BA2:BA{ORDERS_LAST}")):
        ws.add_data_validation(dv)
        dv.add(rng)

    O = f"طلبات!$A$2:$W${ORDERS_LAST}"  # noqa: F841 (documented range)
    def oc(col):  # orders column range
        return f"طلبات!${col}$2:${col}${ORDERS_LAST}"

    # ---------- قنوات وعمولات ----------
    ws = wb.create_sheet("قنوات وعمولات")
    back_link(ws, 15)
    headers = ["قناة البيع", "عمولة القناة %", "بوابة الدفع %", "عدد الطلبات", "إجمالي المبيعات",
               "المسترد", "صافي المبيعات", "العمولات", "رسوم البوابات", "التحويل المتوقع",
               "التحويل المستلم", "فرق التحويل", "بانتظار التحويل",
               "أيام التسوية المتوقعة"]
    setup_sheet(ws, [24, 14, 14, 12, 15, 12, 15, 12, 13, 15, 15, 13, 15, 17])
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))
    ws.auto_filter.ref = f"A1:N{CH_LAST}"
    for r in range(2, CH_LAST + 1):
        ch = CHANNELS[r - 2] if r - 2 < len(CHANNELS) else (None, None, None, None)
        put(ws, r, 1, ch[0], fill=YELLOW)
        put(ws, r, 2, ch[1], fill=YELLOW, fmt=PCT)
        put(ws, r, 3, ch[2], fill=YELLOW, fmt=PCT)
        put(ws, r, 14, ch[3], fill=YELLOW)
        crit = f"{oc('C')},$A{r}"
        formulas = {
            4: f'=IF($A{r}="","",COUNTIFS({crit}))',
            5: f'=IF($A{r}="","",SUMIFS({oc("J")},{crit}))',
            6: f'=IF($A{r}="","",SUMIFS({oc("K")},{crit}))',
            7: f'=IF($A{r}="","",SUMIFS({oc("L")},{crit}))',
            8: f'=IF($A{r}="","",SUMIFS({oc("O")},{crit}))',
            9: f'=IF($A{r}="","",SUMIFS({oc("P")},{crit}))',
            10: f'=IF($A{r}="","",SUMIFS({oc("Q")},{crit}))',
            11: f'=IF($A{r}="","",SUMIFS({oc("R")},{crit}))',
            12: f'=IF($A{r}="","",SUMIFS({oc("S")},{crit}))',
            13: f'=IF($A{r}="","",$J{r}-($K{r}-$L{r}))',
        }
        for col, f in formulas.items():
            put(ws, r, col, f, fill=BLUE, fmt=None if col == 4 else MONEY)
    dv_settle = DataValidation(type="whole", operator="between",
                               formula1="0", formula2="90", allow_blank=True,
                               showErrorMessage=True,
                               errorTitle="أيام تسوية غير صالحة",
                               error="أدخل عددا صحيحا من 0 إلى 90 يوم")
    ws.add_data_validation(dv_settle)
    dv_settle.add(f"N2:N{CH_LAST}")
    tr = CH_LAST + 2
    put(ws, tr, 1, "الإجمالي", font=BOLD)
    for col in range(4, 14):
        letter = get_column_letter(col)
        put(ws, tr, col, f"=SUM({letter}2:{letter}{CH_LAST})", fill=BLUE,
            fmt=None if col == 4 else MONEY, font=BOLD)

    # ---------- مطابقة Payout ----------
    ws = wb.create_sheet("مطابقة التحويلات")
    back_link(ws, 9)
    headers = ["قناة البيع", "التحويل المتوقع الكلي", "التحويل المستلم", "فرق التحويل",
               "بانتظار التحويل", "طلبات بعجز", "طلبات بانتظار التحويل", "الحالة"]
    setup_sheet(ws, [26, 20, 18, 16, 18, 14, 20, 16])
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))
    for r in range(2, CH_LAST + 1):
        put(ws, r, 1, f"=IF('قنوات وعمولات'!$A{r}=\"\",\"\",'قنوات وعمولات'!$A{r})", fill=BLUE)
        crit = f"{oc('C')},$A{r}"
        formulas = {
            2: f'=IF($A{r}="","",SUMIFS({oc("Q")},{crit}))',
            3: f'=IF($A{r}="","",SUMIFS({oc("R")},{crit}))',
            4: f'=IF($A{r}="","",SUMIFS({oc("S")},{crit}))',
            5: f'=IF($A{r}="","",$B{r}-($C{r}-$D{r}))',
            6: f'=IF($A{r}="","",COUNTIFS({crit},{oc("S")},"<-0.01"))',
            7: f'=IF($A{r}="","",COUNTIFS({crit},{oc("W")},"بانتظار التحويل"))',
            8: f'=IF($A{r}="","",IF($D{r}<-0.01,"عجز — راجع الكشف",IF($D{r}>0.01,"زيادة","مطابق")))',
        }
        for col, f in formulas.items():
            put(ws, r, col, f, fill=BLUE, fmt=MONEY if col in (2, 3, 4, 5) else None)
    put(ws, CH_LAST + 2, 1, "الإجمالي", font=BOLD)
    for col in (2, 3, 4, 5, 6, 7):
        letter = get_column_letter(col)
        put(ws, CH_LAST + 2, col, f"=SUM({letter}2:{letter}{CH_LAST})", fill=BLUE,
            fmt=MONEY if col in (2, 3, 4, 5) else None, font=BOLD)

    # ---------- حساب وسيط القنوات (v4) ----------
    ws = wb.create_sheet("حساب وسيط القنوات")
    back_link(ws, 15)
    headers = ["قناة البيع", "التحويل المتوقع", "المستلم", "بانتظار التحويل",
               "فرق التحويل", "رصيد الوسيط المتبقي", "احتياطي متبق",
               "نزاعات مفتوحة (مبلغ)", "باقي رصيد الوسيط", "المودع في البنك",
               "فجوة الإيداع البنكي", "خسائر نزاعات", "مدفوع ولم يشحن (مذكرة)",
               "نزاعات مفتوحة (عدد)"]
    setup_sheet(ws, [24, 16, 14, 16, 13, 17, 13, 17, 16, 15, 16, 13, 18, 16])
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))
    for r in range(2, CH_LAST + 1):
        put(ws, r, 1, f"=IF('قنوات وعمولات'!$A{r}=\"\",\"\",'قنوات وعمولات'!$A{r})", fill=BLUE)
        crit = f"{oc('C')},$A{r}"
        formulas = {
            2: f'=IF($A{r}="","",SUMIFS({oc("Q")},{crit}))',
            3: f'=IF($A{r}="","",SUMIFS({oc("R")},{crit}))',
            4: f'=IF($A{r}="","",$B{r}-($C{r}-$E{r}))',
            5: f'=IF($A{r}="","",SUMIFS({oc("S")},{crit}))',
            6: f'=IF($A{r}="","",$B{r}-$C{r})',
            7: f'=IF($A{r}="","",SUMIFS({oc("AD")},{crit}))',
            8: f'=IF($A{r}="","",SUMIFS({oc("AF")},{crit},{oc("AE")},"نزاع مفتوح"))',
            9: f'=IF($A{r}="","",$F{r}-$G{r}-$H{r})',
            10: f'=IF($A{r}="","",SUMIFS({oc("AL")},{crit}))',
            11: f'=IF($A{r}="","",$C{r}-$J{r})',
            12: (f'=IF($A{r}="","",SUMIFS({oc("AF")},{crit},{oc("AE")},"نزاع تمت خسارته")'
                 f'+SUMIFS({oc("AG")},{crit},{oc("AE")},"نزاع تمت خسارته"))'),
            13: f'=IF($A{r}="","",SUMIFS({oc("AO")},{crit}))',
            14: f'=IF($A{r}="","",COUNTIFS({crit},{oc("AE")},"نزاع مفتوح"))',
        }
        for col, f in formulas.items():
            put(ws, r, col, f, fill=BLUE, fmt=None if col == 14 else MONEY)
    clr_total = CH_LAST + 2
    put(ws, clr_total, 1, "الإجمالي", font=BOLD)
    for col in range(2, 15):
        letter = get_column_letter(col)
        put(ws, clr_total, col, f"=SUM({letter}2:{letter}{CH_LAST})", fill=BLUE,
            fmt=None if col == 14 else MONEY, font=BOLD)
    put(ws, clr_total + 2, 1,
        "المتوقع = المستلم + بانتظار التحويل − فرق التحويل · رصيد الوسيط = المتوقع − المستلم "
        "= بانتظار التحويل − فرق التحويل. الاحتياطي المتبقي والنزاعات المفتوحة جزء مخصص داخل "
        "رصيد الوسيط لا يضاف فوقه. فجوة الإيداع = المستلم − المودع في البنك. "
        "مدفوع ولم يشحن مذكرة التزام فقط.")
    ws.merge_cells(start_row=clr_total + 2, start_column=1,
                   end_row=clr_total + 2, end_column=14)
    ws.row_dimensions[clr_total + 2].height = 36

    # ---------- تدقيق الرسوم (v5) ----------
    ws = wb.create_sheet("تدقيق الرسوم")
    back_link(ws, 5)
    setup_sheet(ws, [44, 18, 18, 62], landscape=False)
    for c, htxt in enumerate(["المؤشر", "العمولة", "رسوم بوابة الدفع", "ملاحظة"], 1):
        ws.cell(row=1, column=c, value=htxt)
    style_header(ws, 1, 4)
    fee_rows = [
        ("المتوقع للطلبات المسجلة",
         f'=SUMPRODUCT(--(طلبات!$AP$2:$AP${ORDERS_LAST}<>""),طلبات!$O$2:$O${ORDERS_LAST})',
         f'=SUMPRODUCT(--(طلبات!$AQ$2:$AQ${ORDERS_LAST}<>""),طلبات!$P$2:$P${ORDERS_LAST})',
         "الفعلي الفارغ غير مسجل ولا يفترض صفرا"),
        ("الفعلي من كشف التسوية",
         f"=SUM({oc('AP')})", f"=SUM({oc('AQ')})", ""),
        ("الفرق (فعلي − متوقع)",
         f"=SUM({oc('AU')})", f"=SUM({oc('AV')})",
         "تفسير محتمل لفرق التحويل، لا يغير صافي المبيعات ولا التحويل المتوقع"),
        ("قابل للمطالبة (الجزء الموجب)",
         f'=SUMIF({oc("AU")},">0")', f'=SUMIF({oc("AV")},">0")', ""),
        ("فروق سالبة",
         f'=SUMIF({oc("AU")},"<0")', f'=SUMIF({oc("AV")},"<0")', ""),
        ("عدد الطلبات المسجلة الرسوم",
         f"=COUNT({oc('AP')})", f"=COUNT({oc('AQ')})", ""),
    ]
    for i, (label, fc, fg, note) in enumerate(fee_rows, 2):
        put(ws, i, 1, label, font=BOLD)
        put(ws, i, 2, fc, fill=BLUE, fmt=None if i == 7 else MONEY)
        put(ws, i, 3, fg, fill=BLUE, fmt=None if i == 7 else MONEY)
        put(ws, i, 4, note)
    fee_extra = [
        ("إجمالي فرق الرسوم المسجلة", f"=SUM({oc('AW')})", MONEY),
        ("إجمالي قابل للمطالبة", f"=SUM({oc('AX')})", MONEY),
        ("طلبات مدققة (الرسمان مسجلان)",
         f"=SUMPRODUCT(--ISNUMBER({oc('AP')}),--ISNUMBER({oc('AQ')}))", None),
        ("طلبات غير مدققة (لا رسم مسجل)",
         f'=COUNTA({oc("A")})-SUMPRODUCT(--(ISNUMBER({oc("AP")})+ISNUMBER({oc("AQ")})>0))', None),
        ("مطالبات مفتوحة", f'=COUNTIF({oc("AR")},"مطالبة مفتوحة")', None),
        ("مبلغ المطالبات المفتوحة القابل للمطالبة",
         f'=SUMIFS({oc("AX")},{oc("AR")},"مطالبة مفتوحة")', MONEY),
        ("مطالبات فات تاريخ استحقاقها",
         f'=COUNTIFS({oc("AR")},"مطالبة مفتوحة",{oc("AT")},"<"&TODAY(),{oc("AT")},"<>"&"")', None),
        ("مبلغ المطالبات المتأخرة القابل للمطالبة",
         f'=SUMIFS({oc("AX")},{oc("AR")},"مطالبة مفتوحة",{oc("AT")},"<"&TODAY())', MONEY),
    ]
    for i, (label, formula, fmt) in enumerate(fee_extra, 9):
        put(ws, i, 1, label, font=BOLD)
        put(ws, i, 2, formula, fill=BLUE, fmt=fmt)
    put(ws, 18, 1, "الفرق سبب تحقيق وليس إثبات زيادة. تابع كل مطالبة بمسؤول وتاريخ استحقاق في ورقة الطلبات.")
    ws.merge_cells("A18:D18")

    # ---------- توقع التحويلات (v5) ----------
    ws = wb.create_sheet("توقع التحويلات")
    back_link(ws, 4)
    setup_sheet(ws, [36, 16, 20], landscape=False)
    for c, htxt in enumerate(["شريحة التوقع", "عدد الطلبات", "المبلغ المتوقع"], 1):
        ws.cell(row=1, column=c, value=htxt)
    style_header(ws, 1, 3)
    forecast_crit = [
        ("متأخر عن التاريخ المتوقع",
         [f'{oc("AY")},"<"&TODAY()']),
        ("خلال 7 أيام",
         [f'{oc("AY")},">="&TODAY()', f'{oc("AY")},"<="&TODAY()+7']),
        ("من 8 إلى 14 يوم",
         [f'{oc("AY")},">"&TODAY()+7', f'{oc("AY")},"<="&TODAY()+14']),
        ("بعد 14 يوم",
         [f'{oc("AY")},">"&TODAY()+14']),
    ]
    for i, (label, crit) in enumerate(forecast_crit, 2):
        put(ws, i, 1, label, font=BOLD)
        put(ws, i, 2, f'=COUNTIFS({oc("R")},"=",{oc("A")},"<>",' + ",".join(crit) + ")",
            fill=BLUE)
        put(ws, i, 3, f'=SUMIFS({oc("Q")},{oc("R")},"=",{oc("A")},"<>",'
            + ",".join(crit) + ")", fill=BLUE, fmt=MONEY)
    put(ws, 6, 1, "الإجمالي بانتظار التحويل", font=BOLD)
    put(ws, 6, 2, "=SUM(B2:B5)", fill=BLUE, font=BOLD)
    put(ws, 6, 3, "=SUM(C2:C5)", fill=BLUE, fmt=MONEY, font=BOLD)
    put(ws, 8, 1, "تاريخ التحويل المتوقع = تاريخ الطلب + أيام تسوية القناة. "
                   "تقدير إداري للمتابعة وليس وعدا من القناة.")
    ws.merge_cells("A8:C8")
    ws.row_dimensions[8].height = 34

    # ---------- مصير المرتجعات (v5) ----------
    ws = wb.create_sheet("مصير المرتجعات")
    back_link(ws, 8)
    setup_sheet(ws, [28, 12, 16, 16, 16, 16, 20])
    for c, htxt in enumerate(["مصير المرتجع", "العدد", "تكلفة المرتجع",
                              "قيمة الاسترداد", "خسارة المصير",
                              "تكلفة المناولة", "إجمالي تكلفة المصير"], 1):
        ws.cell(row=1, column=c, value=htxt)
    style_header(ws, 1, 7)
    for i, disp in enumerate(DISPOSITION_AR, 2):
        put(ws, i, 1, disp, font=BOLD)
        crit = f'{oc("AZ")},$A{i},{oc("V")},"مرتجع"'
        put(ws, i, 2, f"=COUNTIFS({crit})", fill=BLUE)
        put(ws, i, 3, f"=SUMIFS({oc('BC')},{crit})", fill=BLUE, fmt=MONEY)
        put(ws, i, 4, f"=SUMIFS({oc('BA')},{crit})", fill=BLUE, fmt=MONEY)
        put(ws, i, 5, f"=SUMIFS({oc('BD')},{crit})", fill=BLUE, fmt=MONEY)
        put(ws, i, 6, f"=SUMIFS({oc('BB')},{crit})", fill=BLUE, fmt=MONEY)
        put(ws, i, 7, f"=E{i}+F{i}", fill=BLUE, fmt=MONEY)
    put(ws, 8, 1, "الإجمالي", font=BOLD)
    for col in range(2, 8):
        letter = get_column_letter(col)
        put(ws, 8, col, f"=SUM({letter}2:{letter}7)", fill=BLUE,
            fmt=None if col == 2 else MONEY, font=BOLD)
    put(ws, 10, 1, "بانتظار الفحص (بانتظار الفحص + لا مصير بعد)", font=BOLD)
    put(ws, 10, 2, '=COUNTIFS(' + oc("V") + ',"مرتجع",' + oc("AZ") + ',"بانتظار الفحص")'
        '+COUNTIFS(' + oc("V") + ',"مرتجع",' + oc("AZ") + ',"لا مصير بعد")', fill=BLUE)
    put(ws, 11, 1, "قيمة استرداد إرجاع للمورد متوقعة كمذكرة", font=BOLD)
    put(ws, 11, 2, f'=SUMIFS({oc("BA")},{oc("AZ")},"إرجاع إلى المورد",{oc("V")},"مرتجع")',
        fill=BLUE, fmt=MONEY)
    put(ws, 13, 1, "خسارة الخصم/الشطب فقط تدخل تكلفة البضاعة المباعة. "
                   "إجمالي تكلفة المصير = خسارة المصير + تكلفة المناولة.")
    ws.merge_cells("A13:G13")


    # ---------- استثناءات التحويل (v2) ----------
    ws = wb.create_sheet("استثناءات التحويل")
    back_link(ws, 5)
    setup_sheet(ws, [34, 14, 16, 52])
    for c, htxt in enumerate(["سبب الاستثناء", "عدد الاستثناءات", "مجموع الفروق", "ملاحظة"], 1):
        ws.cell(row=1, column=c, value=htxt)
    style_header(ws, 1, 4)
    exc_rows = REASON_AR + ["غير مصنف — يحتاج مراجعة"]
    for i, reason in enumerate(exc_rows, 2):
        put(ws, i, 1, reason)
        if reason.startswith("غير مصنف"):
            put(ws, i, 2, f'=COUNTIFS({oc("S")},"<-0.01",{oc("Y")},"")'
                          f'+COUNTIFS({oc("S")},">0.01",{oc("Y")},"")', fill=BLUE)
            put(ws, i, 3, f'=SUMIFS({oc("S")},{oc("S")},"<-0.01",{oc("Y")},"")'
                          f'+SUMIFS({oc("S")},{oc("S")},">0.01",{oc("Y")},"")',
                fill=BLUE, fmt=MONEY)
            put(ws, i, 4, "اختر السبب في عمود سبب الاستثناء في ورقة الطلبات")
        else:
            put(ws, i, 2, f'=COUNTIFS({oc("Y")},$A{i},{oc("S")},"<-0.01")'
                          f'+COUNTIFS({oc("Y")},$A{i},{oc("S")},">0.01")', fill=BLUE)
            put(ws, i, 3, f'=SUMIFS({oc("S")},{oc("Y")},$A{i},{oc("S")},"<-0.01")'
                          f'+SUMIFS({oc("S")},{oc("Y")},$A{i},{oc("S")},">0.01")',
                fill=BLUE, fmt=MONEY)
            put(ws, i, 4, "")
    exc_total = len(exc_rows) + 2
    put(ws, exc_total, 1, "الإجمالي", font=BOLD)
    put(ws, exc_total, 2, f"=SUM(B2:B{exc_total - 1})", fill=BLUE, font=BOLD)
    put(ws, exc_total, 3, f"=SUM(C2:C{exc_total - 1})", fill=BLUE, fmt=MONEY, font=BOLD)
    put(ws, exc_total, 4, "يجب أن يساوي فرق التحويل في اللوحة (فحص صفري)")

    # ---------- أعمار مستحقات القنوات (v2) ----------
    ws = wb.create_sheet("أعمار مستحقات القنوات")
    back_link(ws, 9)
    setup_sheet(ws, [24, 14, 14, 14, 14, 16, 14, 14])
    put(ws, 1, 1, "حتى تاريخ", font=BOLD)
    put(ws, 1, 2, "=TODAY()", fill=YELLOW, fmt="dd/mm/yyyy")
    put(ws, 1, 3, "قيمة متوقعة بانتظار التحويل حسب عمر الطلب — غير التاريخ ليتحدث التوزيع")
    buckets = ["0-7 أيام", "8-14 يوم", "15-30 يوم", "31-60 يوم", "أكثر من 60 يوم"]
    for c, htxt in enumerate(["قناة البيع"] + buckets + ["الإجمالي", "طلبات بانتظار التحويل"], 1):
        ws.cell(row=2, column=c, value=htxt)
    style_header(ws, 2, 8)
    # date criteria per bucket relative to $B$1 (age = asOf - order date)
    crit = [
        [f'{oc("B")},">="&$B$1-7'],
        [f'{oc("B")},">="&$B$1-14', f'{oc("B")},"<"&$B$1-7'],
        [f'{oc("B")},">="&$B$1-30', f'{oc("B")},"<"&$B$1-14'],
        [f'{oc("B")},">="&$B$1-60', f'{oc("B")},"<"&$B$1-30'],
        [f'{oc("B")},"<"&$B$1-60'],
    ]
    for i, (ch_name, _c, _g, _s) in enumerate(CHANNELS, 3):
        put(ws, i, 1, ch_name)
        for j, cr in enumerate(crit, 2):
            put(ws, i, j, f'=SUMIFS({oc("Q")},{oc("C")},$A{i},{oc("R")},"=",'
                          + ",".join(cr) + ")", fill=BLUE, fmt=MONEY)
        put(ws, i, 7, f"=SUM(B{i}:F{i})", fill=BLUE, fmt=MONEY, font=BOLD)
        put(ws, i, 8, f'=COUNTIFS({oc("C")},$A{i},{oc("R")},"=")', fill=BLUE)
    aging_total = 3 + len(CHANNELS)
    put(ws, aging_total, 1, "الإجمالي", font=BOLD)
    for col in range(2, 9):
        letter = get_column_letter(col)
        put(ws, aging_total, col, f"=SUM({letter}3:{letter}{aging_total - 1})",
            fill=BLUE, fmt=MONEY if col < 8 else None, font=BOLD)

    # ---------- هامش SKU ----------
    ws = wb.create_sheet("هامش SKU")
    back_link(ws, 15)
    headers = ["SKU", "المنتج", "التصنيف", "عدد الطلبات", "إجمالي المبيعات", "المسترد",
               "صافي المبيعات", "تكلفة البضاعة المباعة", "العمولات والرسوم", "صافي تكلفة الشحن", "هامش المساهمة",
               "هامش %", "معدل المرتجع %", "تنبيه"]
    setup_sheet(ws, [11, 26, 13, 12, 15, 12, 15, 12, 15, 12, 15, 10, 14, 18])
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))
    ws.auto_filter.ref = f"A1:N{SKU_LAST}"
    for r in range(2, SKU_LAST + 1):
        sk = SKUS[r - 2] if r - 2 < len(SKUS) else (None, None, None)
        put(ws, r, 1, sk[0], fill=YELLOW)
        put(ws, r, 2, sk[1], fill=YELLOW)
        put(ws, r, 3, sk[2], fill=YELLOW)
        crit = f"{oc('D')},$A{r}"
        formulas = {
            4: f'=IF($A{r}="","",COUNTIFS({crit}))',
            5: f'=IF($A{r}="","",SUMIFS({oc("J")},{crit}))',
            6: f'=IF($A{r}="","",SUMIFS({oc("K")},{crit}))',
            7: f'=IF($A{r}="","",SUMIFS({oc("L")},{crit}))',
            8: f'=IF($A{r}="","",SUMIFS({oc("T")},{crit}))',
            9: f'=IF($A{r}="","",SUMIFS({oc("O")},{crit})+SUMIFS({oc("P")},{crit}))',
            10: f'=IF($A{r}="","",SUMIFS({oc("N")},{crit})-SUMIFS({oc("M")},{crit}))',
            11: f'=IF($A{r}="","",SUMIFS({oc("U")},{crit}))',
            12: f'=IF($A{r}="","",IF($G{r}=0,0,$K{r}/$G{r}))',
            13: f'=IF($A{r}="","",IF($E{r}=0,0,$F{r}/$E{r}))',
            14: f'=IF($A{r}="","",IF($K{r}<-0.01,"هامش سالب",IF($M{r}>0.15,"مرتجع مرتفع","—")))',
        }
        for col, f in formulas.items():
            fmt = PCT if col in (12, 13) else (None if col in (4, 14) else MONEY)
            put(ws, r, col, f, fill=BLUE, fmt=fmt)
    tr = SKU_LAST + 2
    put(ws, tr, 1, "الإجمالي", font=BOLD)
    for col in (4, 5, 6, 7, 8, 9, 10, 11):
        letter = get_column_letter(col)
        put(ws, tr, col, f"=SUM({letter}2:{letter}{SKU_LAST})", fill=BLUE,
            fmt=None if col == 4 else MONEY, font=BOLD)


    # ---------- درجة الصنف والإعلان ----------
    ws = wb.create_sheet("درجة الصنف والإعلان")
    back_link(ws, 19)
    headers = ["SKU","الدرجة","الهامش %","المرتجعات %","إنفاق الإعلان","الهامش قبل الإعلان","الهامش بعد الإعلان",
               "نقطة تعادل ROAS","هدف ROAS","أمان ROAS","ROAS الفعلي","أقصى CPA للطلب","حكم الإعلان","الإجراء المقترح",
               "صافي مبيعات","طلبات"]
    setup_sheet(ws,[11,9,11,11,14,15,15,12,12,12,12,13,24,34,14,10])
    for c,h in enumerate(headers,1): ws.cell(row=1,column=c,value=h)
    style_header(ws,1,len(headers)); ws.auto_filter.ref=f"A1:P{SKU_LAST}"
    put(ws,1,18,"ربح مستهدف %",font=BOLD); put(ws,2,18,0.10,fill=YELLOW,fmt=PCT)
    put(ws,3,18,"هامش الأمان %",font=BOLD); put(ws,4,18,0.25,fill=YELLOW,fmt=PCT)
    seed_ad={"SKU-A":450,"SKU-D":900,"SKU-G":300}
    for r in range(2,SKU_LAST+1):
        sk=SKUS[r-2][0] if r-2<len(SKUS) else None
        put(ws,r,1,f'=IF(\'هامش SKU\'!A{r}="","",\'هامش SKU\'!A{r})',fill=BLUE)
        put(ws,r,2,f'=IF($A{r}="","",IF(OR($O{r}<=0,$F{r}<=-0.01),"F",IF(AND($C{r}>=0.35,$D{r}<=0.15),"A",IF(AND($C{r}>=0.25,$D{r}<=0.25),"B",IF($C{r}>=0.10,"C","D")))))',fill=BLUE)
        put(ws,r,3,f'=IF($A{r}="","",\'هامش SKU\'!L{r})',fill=BLUE,fmt=PCT)
        put(ws,r,4,f'=IF($A{r}="","",\'هامش SKU\'!M{r})',fill=BLUE,fmt=PCT)
        put(ws,r,5,seed_ad.get(sk,0) if sk else None,fill=YELLOW,fmt=MONEY)
        put(ws,r,6,f'=IF($A{r}="","",\'هامش SKU\'!K{r})',fill=BLUE,fmt=MONEY)
        put(ws,r,7,f'=IF($A{r}="","",$F{r}-$E{r})',fill=BLUE,fmt=MONEY)
        put(ws,r,8,f'=IF($A{r}="","",IF($F{r}<=0.01,"لا هامش",$O{r}/$F{r}))',fill=BLUE,fmt='0.00')
        put(ws,r,9,f'=IF($A{r}="","",IF($F{r}-$R$2*$O{r}<=0.01,"غير ممكن",$O{r}/($F{r}-$R$2*$O{r})))',fill=BLUE,fmt='0.00')
        put(ws,r,10,f'=IF(OR($A{r}="",NOT(ISNUMBER($H{r}))),"",$H{r}*(1+$R$4))',fill=BLUE,fmt='0.00')
        put(ws,r,11,f'=IF($A{r}="","",IF($E{r}<=0.01,"لم يدخل",$O{r}/$E{r}))',fill=BLUE,fmt='0.00')
        put(ws,r,12,f'=IF($A{r}="","",IF($P{r}=0,"",$F{r}/$P{r}))',fill=BLUE,fmt=MONEY)
        put(ws,r,13,f'=IF($A{r}="","",IF(NOT(ISNUMBER($H{r})),"لا يوجد هامش للإعلان",IF(NOT(ISNUMBER($K{r})),"لم يتم إدخال إنفاق إعلان",IF($K{r}<$H{r},"تحت التعادل",IF(AND(ISNUMBER($I{r}),$K{r}<$I{r}),"فوق التعادل وتحت الهدف","فوق الهدف")))))',fill=BLUE)
        put(ws,r,14,f'=IF($A{r}="","",IF($B{r}="A","حافظ على المخزون واختبر زيادة الإعلان بحذر",IF($B{r}="B","أعلن في حدود التعادل",IF($B{r}="C","حسن السعر أو التكلفة",IF($B{r}="D","لا تزد الإعلان","أوقف الإعلان وراجع الهامش")))))',fill=BLUE)
        put(ws,r,15,f'=IF($A{r}="","",\'هامش SKU\'!G{r})',fill=BLUE,fmt=MONEY)
        put(ws,r,16,f'=IF($A{r}="","",\'هامش SKU\'!D{r})',fill=BLUE)
    tr=SKU_LAST+2; put(ws,tr,1,"الإجمالي",font=BOLD)
    for col in (5,6,7,15):
        letter=get_column_letter(col)
        put(ws,tr,col,f"=SUM({letter}2:{letter}{SKU_LAST})",fill=BLUE,fmt=MONEY,font=BOLD)

    # ---------- لوحة ----------
    ws = wb.create_sheet("لوحة")
    back_link(ws, 4)
    setup_sheet(ws, [42, 20, 52], freeze=None, landscape=False)
    ws.cell(row=1, column=1, value="المؤشر")
    ws.cell(row=1, column=2, value="القيمة (جنيه — SAMPLE)")
    ws.cell(row=1, column=3, value="ملاحظة")
    style_header(ws, 1, 3)
    kpis = [
        ("عدد الطلبات", f"=COUNTA({oc('A')})", None, "طلبات مسجلة في ورقة الطلبات"),
        ("إجمالي المبيعات Gross", f"=SUM({oc('J')})", MONEY, "كمية × سعر"),
        ("المسترد / المرتجع", f"=SUM({oc('K')})", MONEY, ""),
        ("معدل المرتجع %", "=IF(B3=0,0,B4/B3)", PCT, "المسترد ÷ الإجمالي"),
        ("صافي المبيعات Net", f"=SUM({oc('L')})", MONEY, "إجمالي − مسترد"),
        ("شحن محصل من العميل", f"=SUM({oc('M')})", MONEY, ""),
        ("تكلفة الشحن", f"=SUM({oc('N')})", MONEY, ""),
        ("صافي تكلفة الشحن", "=B8-B7", MONEY, "تكلفة − محصل"),
        ("عمولات القنوات", f"=SUM({oc('O')})", MONEY, "على صافي المبيعات"),
        ("رسوم بوابات الدفع", f"=SUM({oc('P')})", MONEY, "على الصافي + الشحن المحصل"),
        ("التحويل المتوقع", f"=SUM({oc('Q')})", MONEY, "صافي المبيعات + الشحن المحصل − العمولة − رسوم البوابة − تكلفة الشحن"),
        ("التحويل المستلم", f"=SUM({oc('R')})", MONEY, "الفعلي الواصل فقط"),
        ("فرق التحويل Variance", f"=SUM({oc('S')})", MONEY, "مستلم − متوقع (للواصل فقط)"),
        ("بانتظار التحويل", "=B12-(B13-B14)", MONEY, "متوقع لم يصل بعد"),
        ("تكلفة البضاعة المباعة", f"=SUM({oc('T')})", MONEY, "لا تكلفة للمرتجع لأنه عاد إلى المخزون"),
        ("هامش المساهمة", f"=SUM({oc('U')})", MONEY, "بعد الرسوم وصافي الشحن"),
        ("هامش المساهمة %", "=IF(B6=0,0,B17/B6)", PCT, "من صافي المبيعات"),
        ("طلبات بعجز تحويل", f'=COUNTIFS({oc("S")},"<-0.01")', None, "تحتاج مراجعة كشف التحويلات"),
        ("طلبات بانتظار التحويل", f'=COUNTIFS({oc("W")},"بانتظار التحويل")', None, ""),
        ("استثناءات تحويل غير مصنفة",
         f'=COUNTIFS({oc("S")},"<-0.01",{oc("Y")},"")+COUNTIFS({oc("S")},">0.01",{oc("Y")},"")',
         None, "اختر سببها في ورقة الطلبات"),
        ("مرتجعات/استرداد مفتوح",
         f'=COUNTIF({oc("X")},"مرتجع بانتظار الاستلام")+COUNTIF({oc("X")},"استرداد بانتظار التنفيذ")',
         None, "بانتظار الاستلام أو التنفيذ"),
        ("رصيد الحساب الوسيط المتبقي", "=B12-B13", MONEY,
         "المتوقع − المستلم = بانتظار التحويل − فرق التحويل"),
        ("احتياطي محتجز متبق", f"=SUM({oc('AD')})", MONEY,
         "المحتجز − المفرج عنه، جزء مخصص داخل رصيد الوسيط"),
        ("نزاعات مفتوحة (عدد ومبلغ في الملاحظة)",
         f'=COUNTIF({oc("AE")},"نزاع مفتوح")', None,
         "المبلغ في ورقة حساب وسيط القنوات، معزول ولا يغير صافي المبيعات"),
        ("خسائر نزاعات (مبلغ + رسوم)",
         f'=SUMIFS({oc("AF")},{oc("AE")},"نزاع تمت خسارته")'
         f'+SUMIFS({oc("AG")},{oc("AE")},"نزاع تمت خسارته")', MONEY,
         "تظهر منفصلة عن صافي المبيعات"),
        ("فجوة الإيداع البنكي", f"=B13-SUM({oc('AL')})", MONEY,
         "المستلم − المودع في البنك، مختلفة عن فرق التحويل"),
        ("مدفوع ولم يشحن (عدد)", f'=COUNTIF({oc("V")},"قيد الشحن")', None,
         "مذكرة التزام فقط، ليس إيرادا مكتملا"),
        ("مدفوع ولم يشحن — قيمة مذكرة", f"=SUM({oc('AO')})", MONEY,
         "صافي المبيعات + الشحن المحصل لطلبات قيد الشحن"),
        ("فرق الرسوم المسجلة", f"=SUM({oc('AW')})", MONEY,
         "فعلي مسجل − متوقع مقابل، تفسير محتمل لفرق التحويل"),
        ("قابل للمطالبة من فرق الرسوم", f"=SUM({oc('AX')})", MONEY,
         "الجزء الموجب فقط من فروق الرسوم"),
        ("مطالبات فرق رسوم مفتوحة",
         f'=COUNTIF({oc("AR")},"مطالبة مفتوحة")', None, ""),
        ("مطالبات رسوم فات استحقاقها",
         f'=COUNTIFS({oc("AR")},"مطالبة مفتوحة",{oc("AT")},"<"&TODAY(),{oc("AT")},"<>"&"")',
         None, ""),
        ("تحويلات متأخرة عن التاريخ المتوقع", "='توقع التحويلات'!C2", MONEY,
         "تقدير إداري وليس وعدا من القناة"),
        ("خسارة مصير المرتجعات", f"=SUM({oc('BD')})", MONEY,
         "خصم القيمة/الشطب فقط، وتدخل تكلفة البضاعة المباعة"),
        ("تكلفة مناولة المرتجعات", f"=SUM({oc('BB')})", MONEY, "منفصلة عن المساهمة"),
        ("مرتجعات بانتظار الفحص", "='مصير المرتجعات'!B10", None,
         "بانتظار الفحص أو بلا مصير بعد"),
    ]
    for i, (label, formula, fmt, note) in enumerate(kpis, 2):
        put(ws, i, 1, label, font=BOLD)
        put(ws, i, 2, formula, fill=BLUE, fmt=fmt)
        put(ws, i, 3, note)

    # ---------- فحوصات ----------
    ws = wb.create_sheet("فحوصات")
    back_link(ws, 4)
    setup_sheet(ws, [72, 20, 30], freeze=None, landscape=False)
    ws.cell(row=1, column=1, value="فحص المطابقة (يجب أن يكون 0.00)")
    ws.cell(row=1, column=2, value="الفرق")
    ws.cell(row=1, column=3, value="الحالة")
    style_header(ws, 1, 3)
    ch_total = CH_LAST + 2
    sku_total = SKU_LAST + 2
    checks = [
        ("إجمالي المبيعات − المسترد − صافي المبيعات", "=لوحة!B3-لوحة!B4-لوحة!B6"),
        ("التحويل المتوقع − (الصافي + شحن محصل − عمولات − بوابات − تكلفة شحن)",
         "=لوحة!B12-(لوحة!B6+لوحة!B7-لوحة!B10-لوحة!B11-لوحة!B8)"),
        ("فرق التحويل − (المستلم − متوقع الطلبات المستلمة)",
         f"=لوحة!B14-(لوحة!B13-(لوحة!B12-لوحة!B15))"),
        ("هامش المساهمة − (التحويل المتوقع − تكلفة البضاعة المباعة)", "=لوحة!B17-(لوحة!B12-لوحة!B16)"),
        ("مجموع صافي القنوات − صافي المبيعات", f"='قنوات وعمولات'!G{ch_total}-لوحة!B6"),
        ("مجموع هامش الأصناف − هامش المساهمة", f"='هامش SKU'!K{sku_total}-لوحة!B17"),
        ("مجموع فرق تحويل القنوات − فرق التحويل الكلي",
         f"='مطابقة التحويلات'!D{ch_total}-لوحة!B14"),
        ("مجموع أعمار مستحقات القنوات − بانتظار التحويل",
         f"='أعمار مستحقات القنوات'!G{aging_total}-لوحة!B15"),
        ("مجموع استثناءات التحويل حسب السبب − فرق التحويل الكلي",
         f"='استثناءات التحويل'!C{exc_total}-لوحة!B14"),
        ("مجموع الهامش بعد الإعلان − (هامش المساهمة − إنفاق الإعلان)",
         f"='درجة الصنف والإعلان'!G{sku_total}-(لوحة!B17-'درجة الصنف والإعلان'!E{sku_total})"),
        ("الحساب الوسيط: المتوقع − (المستلم + بانتظار التحويل − فرق التحويل)",
         f"='حساب وسيط القنوات'!B{clr_total}-('حساب وسيط القنوات'!C{clr_total}"
         f"+'حساب وسيط القنوات'!D{clr_total}-'حساب وسيط القنوات'!E{clr_total})"),
        ("رصيد الوسيط − (احتياطي متبق + نزاعات مفتوحة + باقي الرصيد)",
         f"='حساب وسيط القنوات'!F{clr_total}-('حساب وسيط القنوات'!G{clr_total}"
         f"+'حساب وسيط القنوات'!H{clr_total}+'حساب وسيط القنوات'!I{clr_total})"),
        ("فجوة الإيداع البنكي − (المستلم − المودع في البنك)",
         f"='حساب وسيط القنوات'!K{clr_total}-('حساب وسيط القنوات'!C{clr_total}"
         f"-'حساب وسيط القنوات'!J{clr_total})"),
        ("مجموع احتياطي متبق الطلبات − احتياطي متبق الحساب الوسيط",
         f"=SUM({oc('AD')})-'حساب وسيط القنوات'!G{clr_total}"),
        ("فرق الرسوم المسجلة − (الفعلي المسجل − المتوقع المقابل)",
         "='تدقيق الرسوم'!B9-(('تدقيق الرسوم'!B3+'تدقيق الرسوم'!C3)"
         "-('تدقيق الرسوم'!B2+'تدقيق الرسوم'!C2))"),
        ("القابل للمطالبة + الفروق السالبة − إجمالي فرق الرسوم",
         "='تدقيق الرسوم'!B10+('تدقيق الرسوم'!B6+'تدقيق الرسوم'!C6)-'تدقيق الرسوم'!B9"),
        ("مجموع شرائح توقع التحويلات − بانتظار التحويل",
         "='توقع التحويلات'!C6-لوحة!B15"),
        ("خسارة مصير الخصم/الشطب + قيمة استردادهما − تكلفتهما",
         "=('مصير المرتجعات'!E5+'مصير المرتجعات'!E6)"
         "+('مصير المرتجعات'!D5+'مصير المرتجعات'!D6)"
         "-('مصير المرتجعات'!C5+'مصير المرتجعات'!C6)"),
    ]
    for i, (label, formula) in enumerate(checks, 2):
        put(ws, i, 1, label)
        put(ws, i, 2, formula, fill=BLUE, fmt=MONEY)
        put(ws, i, 3, f'=IF(ABS(B{i})<0.005,"مطابق ✓","فرق — راجع")', fill=BLUE)

    wb.move_sheet("دليل الاستخدام", offset=len(wb.sheetnames))
    wb.active = wb["الرئيسية"]
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    default = Path(__file__).resolve().parent / "ecommerce-seller-finance.xlsx"
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else default
    build(out)
    print(f"Wrote {out}")
