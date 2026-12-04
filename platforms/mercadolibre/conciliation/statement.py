# -*- coding: utf-8 -*-
"""The monthly statement built FROM the Conciliación reports (对账基准财务报表).

Every money figure (sales, refunds, fees, withheld tax, Reventa, cash) is a sum
of rows of the two Conciliación reports. Three other inputs are read, each for
what the reports do not carry:

    the SKU cost table (core/sku_costs)     unit cost -> cost of goods, profit
    the returns inspection report           what became of a returned unit
    the Full stock snapshot                 stock on hand

and one is read only to CHECK the reports, never to produce a number:

    the month's bill (Facturación + Notas de crédito)   fees, type by type

Rules on top of model.py's (which hold here unchanged):

  * A sale row with a positive amount is a sale; its units are units sold.
    Rows with amount 0 are charges only (or a sale cancelled before payment):
    no units, no revenue.
  * A row with a negative amount is a refund, booked on the day it happened:
      - under REFUND_FULL of the sale: a partial refund, no unit comes back
      - the inspection report says "back on sale": the units came back, no cost
      - the inspection report says anything else: the units are lost, cost stays
      - no inspection record, shipping charge given back: cancelled before
        delivery, the units never left, no cost
      - no inspection record, shipping charge kept: returned, not inspected
        yet; cost stays until the platform says the unit can be sold again
  * Cost of goods = (units sold + Reventa units - units that came back) x unit
    cost, by SKU. Withheld tax is a prepayment of tax, shown apart, not a cost.
  * Charges without a SKU (ads, Full storage, Full pickup, store page) are in
    the profit and loss, and on the SKU sheet as one unallocated line each.
"""
import collections
import datetime
import re

import pandas as pd

from platforms.mercadolibre.conciliation import model, periods, readers

REFUND_FULL = 0.95          # a refund of at least this share of the sale gives the units back
SHIP_BACK_RE = re.compile(r"anulaci[oó]n.*env[ií]o", re.I)
BACK_ON_SALE = "Producto quedó nuevamente para la venta"

# refund class -> (Chinese label, the units come back without cost?)
REFUND_CLASSES = collections.OrderedDict([
    ("cancel", ("取消（运费已退回，视为未送达）", True)),
    ("back", ("退货：质检可再售", True)),
    ("lost", ("退货：质检不可再售", False)),
    ("pending", ("退货：尚无质检记录（运费未退）", False)),
    ("partial", ("部分退款（不退货）", False)),
])
INSPECTION_ZH = {
    BACK_ON_SALE: "商品重新上架销售",
    "Producto para retirar en centro de distribución": "需卖家到配送中心自提",
    "Producto devuelto al comprador": "退货被驳回，商品退回买家",
    "Producto archivado en centro de distribución": "商品在配送中心封存",
}
PER_ORDER = ("commission", "shipping", "return", "affiliate")     # charge groups with their own SKU column
TOL = model.TOL


def stitch(frames):
    """Several files of one report -> one table in which every day comes from
    one file only (files overlap: a month and a week inside it). The file with
    the longest range wins a day. frames: [(d0, d1, DataFrame)]."""
    covered, parts = set(), []
    for d0, d1, df in sorted(frames, key=lambda f: (-(f[1] - f[0]).days, f[0])):
        days = set(d0 + datetime.timedelta(days=i) for i in range((d1 - d0).days + 1))
        new = days - covered
        if not new or df is None or not len(df):
            covered |= days
            continue
        parts.append(df[df["date"].map(lambda d: d in new).astype(bool)])
        covered |= days
    if not parts:
        return (frames[0][2].iloc[0:0] if frames else pd.DataFrame()), covered
    out = pd.concat(parts, ignore_index=True)
    out.attrs = dict(frames[0][2].attrs)
    return out, covered


def file_range(path):
    """(d0, d1) from a report's file name: …_01_10_2026_a_31_10_2026.xlsx."""
    m = re.search(r"(\d{2})_(\d{2})_(\d{4})_a_(\d{2})_(\d{2})_(\d{4})", path)
    if not m:
        raise ValueError("文件名里没有日期范围：%s" % path)
    g = [int(x) for x in m.groups()]
    return datetime.date(g[2], g[1], g[0]), datetime.date(g[5], g[4], g[3])


def month_bounds(month):
    y, m = int(month[:4]), int(month[5:7])
    d0 = datetime.date(y, m, 1)
    d1 = (datetime.date(y + (m == 12), m % 12 + 1, 1) - datetime.timedelta(days=1))
    return d0, d1


# ------------------------------------------------------------------ refunds

def inspection_index(returns):
    """The returns inspection report -> {order: (date, state, result, money)}."""
    out = {}
    if returns is None or not len(returns) or "Número de orden" not in returns.columns:
        return out
    for x in returns.to_dict("records"):
        op = readers.text(x.get("Número de orden"))
        fr = x.get("fr")
        out[op] = (fr.date() if fr is not None and fr == fr else None,
                   readers.text(x.get("Estado del producto")), readers.text(x.get("Resultado de la revisión")),
                   readers.text(x.get("Estado del dinero")))
    return out


def classify_refund(row, inspection):
    """One refund row -> (class key, units that come back without cost, share refunded)."""
    orig = row.valor - row.desc_seller + row.buyer_ship
    share = min(abs(row.gross) / orig, 1.0) if orig > 0.004 else 1.0
    units = int(round((row.qty or 0) * share))
    if share < REFUND_FULL and units < (row.qty or 0):
        seen = inspection.get(row.op)
        if seen and seen[2] == BACK_ON_SALE and units:
            return "back", units, share
        if units == 0:
            return "partial", 0, share
    seen = inspection.get(row.op)
    if seen:
        return ("back", units, share) if seen[2] == BACK_ON_SALE else ("lost", 0, share)
    if any(SHIP_BACK_RE.search(n) for n, _a, _p in row.charges):
        return "cancel", units, share
    return "pending", 0, share


def refunds(S, inspection):
    """The refund rows of the period, classified: list of dicts."""
    out = []
    v = S[(S["tipo"] == model.VENTA) & (S["gross"] < 0)]
    for x in v.itertuples(index=False):
        key, units, share = classify_refund(x, inspection)
        seen = inspection.get(x.op)
        out.append({"date": x.date, "sale_date": x.sale_date, "op": x.op, "sku": x.sku, "title": x.title,
                    "estado": x.estado, "qty": x.qty, "gross": x.gross, "withheld": x.withheld,
                    "charged": x.charged, "net": x.net, "class": key, "units_back": units, "share": share,
                    "inspected": seen[0] if seen else None, "product_state": seen[1] if seen else "",
                    "result": seen[2] if seen else "", "money": seen[3] if seen else ""})
    return out


# ------------------------------------------------------------------ SKU

def _blank_sku():
    d = collections.OrderedDict((k, 0.0) for k in (
        "units", "sales", "refunds", "rv_units", "rv_sales", "commission", "shipping", "return", "affiliate",
        "other", "old_stock", "units_back", "withheld", "net"))
    d["title"] = ""
    return d


def sku_table(S, refund_rows):
    """Per SKU: units, sales, refunds, Reventa, the per-order charges, the units
    that came back. Returns (OrderedDict sku -> figures, unallocated [(key, label, amount)])."""
    T, loose = collections.OrderedDict(), collections.OrderedDict()
    back = collections.Counter()
    for r in refund_rows:
        back[(r["op"], r["date"], r["gross"])] += r["units_back"]

    def cell(sku, title):
        d = T.setdefault(sku or "（无 SKU）", _blank_sku())
        if title and not d["title"]:
            d["title"] = title
        return d

    for x in S.itertuples(index=False):
        if x.tipo == model.BILL_PAYMENT or (x.tipo == model.REVENTA and x.estado == model.CANCELLED):
            continue
        has_sku = bool(x.sku)
        d = cell(x.sku, x.title) if has_sku or x.tipo in (model.VENTA, model.REVENTA) else None
        if x.tipo == model.REVENTA:
            d["rv_units"] += x.qty
            d["rv_sales"] += x.gross
        elif x.tipo == model.VENTA:
            if x.gross > 0:
                d["units"] += x.qty
                d["sales"] += x.gross
            elif x.gross < 0:
                d["refunds"] += x.gross
                d["units_back"] += back.get((x.op, x.date, x.gross), 0)
        if d is not None:
            d["withheld"] += x.withheld
            d["net"] += x.net
        for name, amt, _post in x.charges:
            key, zh = model.charge_group(name)
            if d is None:
                loose.setdefault(key, [zh, 0.0])[1] += amt
            elif key in PER_ORDER:
                d[key] += amt
            elif key == "full_old_stock":
                d["old_stock"] += amt
            else:
                d["other"] += amt
    order = sorted(T, key=lambda k: -(T[k]["sales"] + T[k]["rv_sales"]))
    return collections.OrderedDict((k, T[k]) for k in order), [(k, v[0], v[1]) for k, v in loose.items()]


# ------------------------------------------------------------------ cash

RELEASE_KEYS = ("release", "clawback")


def cash_progress(S, R_all, covered_to):
    """How much of the period's sales has been paid out, by order.
    Returns {"expected", "with_release", "released", "open": [(op, tipo, sale date, sku, expected)], …}."""
    sales = S[S["tipo"].isin([model.VENTA, model.REVENTA])]
    sales = sales[~((sales["tipo"] == model.REVENTA) & (sales["estado"] == model.CANCELLED))]
    exp = collections.OrderedDict()
    for x in sales.itertuples(index=False):
        e = exp.setdefault(x.op, {"tipo": x.tipo, "date": x.date, "sku": x.sku, "net": 0.0, "sold": False})
        e["net"] += x.net
        e["sold"] = e["sold"] or x.gross > 0
        e["date"] = min(e["date"], x.date)
    paid = collections.defaultdict(float)
    if R_all is not None and len(R_all):
        rel = R_all[R_all["tipo"].map(lambda t: model.RELEASE_GROUPS.get(t, (None,))[0] in RELEASE_KEYS).astype(bool)]
        for op, net in zip(rel["op"], rel["net"]):
            paid[op] += net
    out = {"covered_to": covered_to, "n_orders": 0, "expected": 0.0, "n_paid": 0, "expected_paid": 0.0,
           "released": 0.0, "n_open": 0, "expected_open": 0.0, "open": []}
    for op, e in exp.items():
        if not e["sold"]:                # a refund or a late charge of an earlier sale: not a sale of this period
            continue
        out["n_orders"] += 1
        out["expected"] += e["net"]
        if op in paid:
            out["n_paid"] += 1
            out["expected_paid"] += e["net"]
            out["released"] += paid[op]
        elif abs(e["net"]) > 0.004:
            out["n_open"] += 1
            out["expected_open"] += e["net"]
            out["open"].append((op, e["tipo"], e["date"], e["sku"], e["net"]))
    out["open"].sort(key=lambda t: (t[2], t[0]))
    return out


# ------------------------------------------------------------------ the bill, as a check

def bill_by_group(bill, d0, d1):
    """The month's bill rows (bill_report.readers.read_invoice frames, concatenated)
    -> {charge group key: [label, amount]} for charge dates in the period, signed
    as the Conciliación reports sign charges (a charge +, its reversal -)."""
    out = collections.OrderedDict()
    if bill is None or not len(bill):
        return out
    for x in bill.itertuples(index=False):
        if not x.charge_date or not (d0 <= x.charge_date <= d1):
            continue
        key, zh = model.charge_group(x.detalle)
        amt = abs(x.amount or 0.0) * (-1.0 if readers.REVERSAL_RE.match(x.detalle or "") else 1.0)
        out.setdefault(key, [zh, 0.0])[1] += amt
    return out


def fees(S, bill_groups):
    counted = S[~((S["tipo"] == model.REVENTA) & (S["estado"] == model.CANCELLED)) & (S["tipo"] != model.BILL_PAYMENT)]
    acc = collections.OrderedDict()
    for cs in counted["charges"]:
        for name, amt, post in cs:
            key, zh = model.charge_group(name)
            c = acc.setdefault(key, {"zh": zh, "post": False, "plus": 0.0, "minus": 0.0})
            c["post"] = c["post"] or bool(post)
            c["plus" if amt >= 0 else "minus"] += amt
    lines = []
    for key, c in acc.items():
        b = bill_groups.get(key)
        lines.append({"key": key, "zh": c["zh"], "post": c["post"], "plus": c["plus"], "minus": c["minus"],
                      "net": c["plus"] + c["minus"], "bill": b[1] if b else (0.0 if bill_groups else None)})
    for key, (zh, amt) in bill_groups.items():
        if key not in acc and abs(amt) > 0.004:
            lines.append({"key": key, "zh": zh, "post": None, "plus": 0.0, "minus": 0.0, "net": 0.0, "bill": amt})
    lines.sort(key=lambda l: (bool(l["post"]), -abs(l["net"])))
    return lines


# ------------------------------------------------------------------ stock

def stock_rows(stock, skus, days):
    """The Full stock snapshot next to the period's units: list of dicts."""
    out = []
    if stock is None or not len(stock):
        return out
    sold = dict((k, v["units"] + v["rv_units"]) for k, v in skus.items())
    seen, by = set(), collections.OrderedDict()
    fields = (("sellable", "sellable"), ("unsellable", "unsellable"), ("in_transit", "in_transit"),
              ("returned", "returned"), ("aged", "aged"), ("total", "total_u"), ("sales30", "sales30_u"))
    for x in stock.to_dict("records"):               # one SKU can have several listings: add them up
        sku = readers.text(x.get("sku"))
        d = by.setdefault(sku, {"sku": sku, "title": readers.text(x.get("title")), "listings": 0})
        d["listings"] += 1
        for k, col in fields:
            try:
                d[k] = d.get(k, 0.0) + float(x.get(col) or 0)
            except (TypeError, ValueError):
                d.setdefault(k, 0.0)
    for sku, d in by.items():
        u = sold.get(sku, 0.0)
        if d["total"] <= 0 and u <= 0:
            continue
        seen.add(sku)
        d["period_units"] = u
        d["cover_days"] = (d["sellable"] / (u / days)) if u > 0 else None
        out.append(d)
    for sku, u in sold.items():
        if sku not in seen and u > 0:
            out.append({"sku": sku, "title": skus[sku]["title"], "sellable": None, "unsellable": None,
                        "in_transit": None, "returned": None, "aged": None, "total": None, "sales30": None,
                        "period_units": u, "cover_days": None, "absent": True})
    out.sort(key=lambda r: -(r["period_units"] or 0))
    return out


# ------------------------------------------------------------------ everything

def whole_month(d0, d1):
    """'2026-10' when the range is exactly that calendar month, else None."""
    month = d0.strftime("%Y-%m")
    return month if (d0, d1) == month_bounds(month) else None


def bill_covers(facts, d0, d1):
    """Whether the bill files read hold every charge of the range: each month
    the range touches has a closed bill, or an open one whose last charge is
    AFTER d1. An open bill's last day is only part of a day (EWTTO_SM, bill
    updated 11 Nov 13:05: ads and storage of the 11th were short by 684.43), so
    that day does not count as covered."""
    need = set(a.strftime("%Y-%m") for a, _b in periods.month_slices(d0, d1))
    for month in need:
        mine = [f for f in facts if f.get("bill_month") == month and f.get("doc") != "NC"]
        if not mine:
            return False
        if not any((not f.get("open")) or (f.get("last") and f["last"] > d1) for f in mine):
            return False
    return True


def status(d0, d1, facts, covered):
    """(final?, Chinese reason). Final = a whole calendar month whose bill is
    closed and was checked; anything else is provisional."""
    month = whole_month(d0, d1)
    if not month:
        return False, "不是完整的自然月（周报或月初至今）"
    if not covered:
        return False, "本月账单还没有下载或没有覆盖到月末，费用未经账单核对"
    if any(f.get("open") for f in facts if f.get("bill_month") == month):
        return False, "本月账单尚未关账"
    return True, "完整自然月，账单已关账并已核对"


def build(store, d0, d1, S_all, R_all, release_covered=None, returns=None, stock=None, stock_note="",
          bill=None, bill_facts=None, unit_costs=None, returns_note=""):
    """Everything the statement shows for one store and one date range (a week,
    a month to date, a whole month)."""
    d0, d1 = periods.day(d0), periods.day(d1)
    bill_facts = bill_facts or []
    covered = bill is not None and len(bill) > 0 and bill_covers(bill_facts, d0, d1)
    if not covered:
        bill = None
    final, why = status(d0, d1, bill_facts, covered)
    base = model.build(S_all, R_all, d0, d1)
    S, R = base["S"], base["R"]
    inspection = inspection_index(returns)
    refund_rows = refunds(S, inspection)
    skus, loose = sku_table(S, refund_rows)
    v_sale = S[(S["tipo"] == model.VENTA) & (S["gross"] > 0)]
    covered_to = max(release_covered) if release_covered else (R_all["date"].max() if len(R_all) else None)
    bill_groups = bill_by_group(bill, d0, d1)
    M = {"store": store, "d0": d0, "d1": d1, "final": final, "status_reason": why,
         "label": whole_month(d0, d1) or "%s 至 %s" % (d0, d1), "base": base, "S": S, "R": R,
         "figs": base["total"]["sales"], "rel": base["total"]["releases"],
         "list_value": v_sale["valor"].sum(), "seller_discount": v_sale["desc_seller"].sum(),
         "buyer_shipping": v_sale["buyer_ship"].sum(), "units_sold": v_sale["qty"].sum(),
         "refunds": refund_rows, "skus": skus, "loose": loose,
         "cash": cash_progress(S, R_all, covered_to), "fees": fees(S, bill_groups),
         "bill_facts": bill_facts if covered else [], "has_bill": bool(bill_groups),
         "stock": stock_rows(stock, skus, (d1 - d0).days + 1), "stock_note": stock_note,
         "has_stock": stock is not None and len(stock) > 0,
         "has_returns": bool(inspection), "returns_note": returns_note,
         "unit_costs": unit_costs or {}, "attention": base["attention"]}
    M["checks"] = checks(M)
    return M


def checks(M):
    """[(name, ok, detail, severity)] — the reports' own identities, the SKU
    table against the totals, and the bill fee by fee."""
    out = [(n, bool(ok), d, "error") for n, ok, d in M["base"]["checks"]]
    f, skus = M["figs"], M["skus"]
    s_sales = sum(v["sales"] + v["refunds"] + v["rv_sales"] for v in skus.values())
    out.append(("SKU 表的销售净额 = 损益表的销售净额", abs(s_sales - f["sales_net"]) < TOL,
                "SKU 表 %.2f，损益表 %.2f" % (s_sales, f["sales_net"]), "error"))
    s_fees = (sum(v["commission"] + v["shipping"] + v["return"] + v["affiliate"] + v["other"] + v["old_stock"]
                  for v in skus.values()) + sum(a for _k, _z, a in M["loose"]))
    out.append(("SKU 表的费用（含未分摊）= 损益表的平台费用", abs(s_fees - (f["charged"] + f["postpaid"])) < TOL,
                "SKU 表 %.2f，损益表 %.2f" % (s_fees, f["charged"] + f["postpaid"]), "error"))
    if M["has_bill"]:
        for l in M["fees"]:
            diff = l["net"] - (l["bill"] or 0.0)
            out.append(("月度账单核对：%s" % l["zh"], abs(diff) < TOL,
                        "对账报表 %.2f，账单 %.2f，差 %.2f" % (l["net"], l["bill"] or 0.0, diff), "warn"))
    else:
        out.append(("月度账单核对", False, "账单还没有覆盖本期（未关账或未下载），费用未与账单核对；月结时会核对", "info"))
    return out
