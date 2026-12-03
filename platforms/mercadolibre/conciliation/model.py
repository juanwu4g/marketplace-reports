# -*- coding: utf-8 -*-
"""The numbers of the reconciliation workbook, from the two reports of one
date range. Every figure is a sum of rows of the reports; nothing is estimated.

Rules (the accounting policy of this workbook, stated on its first sheet):

  * The sales report is booked by EVENT DATE (`Fecha de la operación`): a sale on
    the day it was made, a cancellation or refund as its own negative line on
    the day it happened. An earlier period is therefore never restated.
  * Direct sales ("Venta"): sale events are the rows with a positive gross
    amount, cancellations and refunds the rows with a negative one. Rows with
    gross 0 carry charges only (a sale cancelled before it was paid, a charge
    taken later) and count in the charges.
  * Reventa: the amount MercadoLibre pays. Rows with state "Cancelado" are NOT
    revenue: the report keeps them as positive rows, so they are left out and
    listed. A Reventa sale refunded after payment shows on the cash side
    ("Bonificación de liberación").
  * Withheld tax is what the report withholds on the day, split IVA / ISR; a
    cancellation gives it back on its own row.
  * Charges taken from the sale (commission, shipping …) and charges billed on
    the monthly invoice (ads, Full storage, affiliates …) are kept apart: the
    first reduce the money released, the second are paid with the invoice.
  * "Pago de facturas" is the payment of an invoice: cash, not an expense.
  * The release report is the movement of the Mercado Pago balance by the day
    money was released. A release that carries a CFDI is a Reventa payment.
"""
import collections

from platforms.mercadolibre.conciliation import periods

VENTA, REVENTA, BILL_PAYMENT = "Venta", "Reventa", "Pago de facturas"
CANCELLED = "Cancelado"
TOL = 0.05

# charge name (as the report writes it, an "Anulación del cargo por …" folded onto
# its charge) -> (key, Chinese label). Unknown names keep their own text.
CHARGE_GROUPS = collections.OrderedDict([
    ("venta con afiliados", ("affiliate", "联盟推广佣金")),
    ("cargo por venta", ("commission", "销售佣金")),
    ("envíos de mercado libre", ("shipping", "平台运费")),
    ("devolución", ("return", "退货费")),
    ("cobrar con", ("payment", "收款手续费")),
    ("product ads", ("ads_product", "广告：Product Ads")),
    ("products ads", ("ads_product", "广告：Product Ads")),
    ("display ads", ("ads_display", "广告：Display Ads")),
    ("seguidores", ("ads_followers", "广告：粉丝推广")),
    ("almacenamiento full", ("full_storage", "Full 仓储费")),
    ("stock antiguo", ("full_old_stock", "Full 滞销库存费")),
    ("colecta full", ("full_collect", "Full 揽收费")),
    ("retiro de stock", ("full_withdraw", "Full 取回费")),
    ("incumplimiento", ("full_penalty", "Full 送仓违约费")),
    ("mi página", ("store_page", "店铺页面维护费")),
])

RELEASE_GROUPS = collections.OrderedDict([
    ("Liberación", ("release", "销售回款")),
    ("Liberación individual", ("release", "销售回款")),
    ("Liberación de envío", ("release", "销售回款")),
    ("Bonificación de liberación", ("clawback", "退款扣回")),
    ("Impuesto al valor agregado", ("tax_iva", "税款：IVA")),
    ("Impuesto sobre la renta", ("tax_isr", "税款：ISR")),
    ("Cashback", ("cashback", "返现")),
    ("Pago de facturas", ("bill_payment", "支付平台账单")),
    ("Retiro", ("withdrawal", "提现")),
    ("Transferencia entre cuentas", ("transfer", "账户间转账")),
])
RELEASE_ORDER = ["release", "clawback", "tax_iva", "tax_isr", "cashback", "bill_payment", "withdrawal", "transfer"]
RELEASE_ZH = dict((k, zh) for k, zh in RELEASE_GROUPS.values())


def charge_group(name):
    low = (name or "").lower()
    for needle, (key, zh) in CHARGE_GROUPS.items():
        if needle in low:
            return key, zh
    return "other:" + (name or "?"), name or "?"


def _slice(df, d0, d1):
    if df is None or not len(df):
        return df
    return df[df["date"].map(lambda d: d is not None and d0 <= d <= d1).astype(bool)]


def _charge_sums(df):
    """{(postpaid, key): [label, amount]} over the rows' parsed charges."""
    out = collections.OrderedDict()
    for cs in df["charges"]:
        for name, amt, post in cs:
            key, zh = charge_group(name)
            cell = out.setdefault((bool(post), key), [zh, 0.0])
            cell[1] += amt
    return out


def sales_figures(S):
    """The figures of a set of sales-report rows (one slice of a range)."""
    f = collections.OrderedDict()
    v = S[S["tipo"] == VENTA]
    rv = S[S["tipo"] == REVENTA]
    rv_ok, rv_cancel = rv[rv["estado"] != CANCELLED], rv[rv["estado"] == CANCELLED]
    pay = S[S["tipo"] == BILL_PAYMENT]
    other = S[~S["tipo"].isin([VENTA, REVENTA, BILL_PAYMENT])]
    counted = S[~S.index.isin(rv_cancel.index) & ~S.index.isin(pay.index)]

    f["direct_sales"] = v.loc[v["gross"] > 0, "gross"].sum()
    f["direct_reversals"] = v.loc[v["gross"] < 0, "gross"].sum()
    f["direct_net"] = f["direct_sales"] + f["direct_reversals"]
    f["n_direct_sales"] = int((v["gross"] > 0).sum())
    f["n_direct_reversals"] = int((v["gross"] < 0).sum())
    f["reventa_sales"] = rv_ok["gross"].sum()
    f["n_reventa"] = int(len(rv_ok))
    f["reventa_units"] = rv_ok["qty"].sum()
    f["reventa_cancelled"] = rv_cancel["gross"].sum()
    f["n_reventa_cancelled"] = int(len(rv_cancel))
    f["sales_net"] = f["direct_net"] + f["reventa_sales"]
    f["iva"] = counted["iva"].sum()
    f["isr"] = counted["isr"].sum()
    f["tax_other"] = counted["tax_other"].sum()
    f["withheld"] = counted["withheld"].sum()
    sums = _charge_sums(counted)
    f["charged_lines"] = [(k, zh, a) for (post, k), (zh, a) in sums.items() if not post]
    f["postpaid_lines"] = [(k, zh, a) for (post, k), (zh, a) in sums.items() if post]
    f["charged"] = counted["charged"].sum()
    f["postpaid"] = counted["postpaid"].sum()
    f["released_net"] = f["sales_net"] + f["withheld"] - f["charged"]
    f["result"] = f["released_net"] - f["postpaid"]
    f["bill_payments"] = pay["postpaid"].sum()
    f["report_net"] = counted["net"].sum()
    f["n_rows"] = int(len(S))
    f["other_types"] = sorted(set(other["tipo"]))
    return f


def release_figures(R):
    f = collections.OrderedDict((k, 0.0) for k in RELEASE_ORDER)
    f["other_lines"] = []
    other = collections.OrderedDict()
    for tipo, net in zip(R["tipo"], R["net"]):
        key = RELEASE_GROUPS.get(tipo, (None, None))[0]
        if key:
            f[key] += net
        else:
            other[tipo] = other.get(tipo, 0.0) + net
    f["other_lines"] = list(other.items())
    f["other"] = sum(other.values())
    # .astype(bool): on an empty table .map() gives an object column, and indexing
    # with it would select columns instead of rows
    rel = R[R["tipo"].map(lambda t: RELEASE_GROUPS.get(t, (None,))[0] == "release").astype(bool)]
    with_cfdi = rel[rel["cfdi"] != ""]
    f["release_reventa"] = with_cfdi["net"].sum()
    f["n_release_reventa"] = int(len(with_cfdi))
    f["release_direct"] = f["release"] - f["release_reventa"]
    f["n_release"] = int(len(rel))
    f["release_gross"] = rel["gross"].sum()
    f["release_withheld"] = rel["withheld"].sum()
    f["release_charged"] = rel["charged"].sum()
    f["release_claims"] = rel["claims"].sum()
    f["balance_change"] = R["net"].sum()
    f["n_rows"] = int(len(R))
    return f


def daily(S, R, d0, d1):
    """One line per day of the range: the main figures of both reports."""
    import datetime
    out, d = [], d0
    while d <= d1:
        s = sales_figures(S[S["date"] == d]) if len(S) else None
        r = release_figures(R[R["date"] == d]) if len(R) else None
        out.append((d, s, r))
        d += datetime.timedelta(days=1)
    return out


def attention(S, R, d0, d1):
    """Rows a person should look at: [(kind, date, op, text, amount)]."""
    rows = []
    for r in S.itertuples(index=False):
        if r.tipo == VENTA and r.gross < 0 and r.sale_date and r.sale_date < d0:
            rows.append(("以前期间的销售在本期取消/退款", r.date, r.op,
                         "销售日 %s，%s" % (r.sale_date, r.estado), r.gross))
        elif r.tipo == REVENTA and r.estado == CANCELLED:
            rows.append(("Reventa 已取消（未计入销售额）", r.date, r.op, r.sku or r.title[:40], r.gross))
        elif r.estado == "Pago requerido":
            rows.append(("平台要求付款（Pago requerido）", r.date, r.op, r.tipo, r.net))
        for name, amt, _post in r.charges:
            if charge_group(name)[0].startswith("other:"):
                rows.append(("没见过的费用名称（按原文列示）", r.date, r.op, name, amt))
    known = set(RELEASE_GROUPS)
    for r in R.itertuples(index=False):
        if r.tipo not in known:
            rows.append(("没见过的资金变动类型（按原文列示）", r.date, r.op or r.release_no, r.tipo, r.net))
    return rows


def checks(S, R, total):
    """Internal checks of the two files: [(name, ok, detail)]."""
    out = []
    s = total["sales"]
    d = abs(s["released_net"] - s["report_net"])
    out.append(("销售净额 = 报表「Monto neto después de cargos」合计", d < TOL,
                "本表 %.2f，报表 %.2f，差 %.2f" % (s["released_net"], s["report_net"], d)))
    d = abs(s["iva"] + s["isr"] + s["tax_other"] - s["withheld"])
    out.append(("代扣税明细（IVA+ISR）= 「Retenciones」合计", d < TOL, "差 %.2f" % d))
    d = abs(sum(a for _k, _z, a in s["charged_lines"]) - s["charged"])
    out.append(("销售时扣除的费用明细 = 「Monto total de cargos」合计", d < TOL, "差 %.2f" % d))
    d = abs(sum(a for _k, _z, a in s["postpaid_lines"]) - s["postpaid"])
    out.append(("账单后付费用明细 = 「Monto total de cargos pospagos」合计（不含支付账单）", d < TOL, "差 %.2f" % d))
    r = total["releases"]
    out.append(("回款报表里没有不认识的资金变动类型", not r["other_lines"],
                "、".join("%s %.2f" % (t, a) for t, a in r["other_lines"]) or "无"))
    for name, df in (("销售报表", S), ("回款报表", R)):
        miss = df.attrs.get("missing_columns") or []
        out.append(("%s的列齐全" % name, not miss, "缺：%s" % "、".join(miss) if miss else "齐全"))
    return out


def build(S, R, d0, d1):
    """Everything the workbook shows for one store and one range."""
    d0, d1 = periods.day(d0), periods.day(d1)
    S_in, R_in = _slice(S, d0, d1), _slice(R, d0, d1)
    slices = []
    for a, b in periods.month_slices(d0, d1):
        slices.append({"d0": a, "d1": b, "sales": sales_figures(_slice(S_in, a, b)),
                       "releases": release_figures(_slice(R_in, a, b))})
    total = {"d0": d0, "d1": d1, "sales": sales_figures(S_in), "releases": release_figures(R_in)}
    M = {"d0": d0, "d1": d1, "slices": slices, "total": total,
         "daily": daily(S_in, R_in, d0, d1), "attention": attention(S_in, R_in, d0, d1),
         "outside": (int(len(S) - len(S_in)), int(len(R) - len(R_in))), "S": S_in, "R": R_in}
    M["checks"] = checks(S, R, total)
    return M
