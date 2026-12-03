# -*- coding: utf-8 -*-
"""The reconciliation workbook (对账报表) of one store or one country, for one
date range, from model.build(). Values only (no formulas): every cell is a sum
of report rows, so the file needs no recalculation and opens the same anywhere.

Sheets: 说明 · 销售汇总 · 回款汇总 · 逐日 · 需要看的行 · 销售明细 · 回款明细.
A store's summary sheets have one column per month the range touches plus the
total (a week across a month end books to two months); the country workbook has
one column per store plus the total, and no detail sheets.
"""
import collections

from openpyxl import Workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from core import report_kit as K
from platforms.mercadolibre.conciliation import model, periods

SHEETS = ["说明", "销售汇总", "回款汇总", "逐日", "需要看的行", "销售明细", "回款明细"]

POLICY = [
    "数据来源：美客多卖家后台「Facturación → Conciliación」的两份报表，原样求和，不做估算。",
    "销售汇总按「事件日期」记账：销售记在成交当天；取消或退款是独立的一行负数，记在它发生的那天。"
    "所以已经出过的周不会因为后来的退款而改动——后来的退款记在后来那一周。",
    "直接销售：金额为正的行是成交，金额为负的行是取消/退款；金额为 0 的行只带费用（未付款即取消的订单、事后补收的费用），计入费用。",
    "Reventa（平台买断转售）：金额是平台支付的净额，没有佣金、运费和代扣税。状态为「Cancelado」的 Reventa 行不算销售额"
    "（报表仍把它们列成正数），只在「需要看的行」里列出。付款后才退的 Reventa 在回款汇总的「退款扣回」里体现。",
    "代扣税：按报表当天代扣的金额，分 IVA 和 ISR；订单取消时在取消那一行冲回。",
    "费用分两类：销售时直接从货款里扣的（佣金、运费等），和计入月度账单后付的（广告、Full 仓储、联盟推广等）。"
    "「支付平台账单」是付款，不是费用，只出现在回款汇总。",
    "回款汇总是 Mercado Pago 账户余额的变动，按资金到账（可提现）当天记。带 CFDI 的销售回款是 Reventa 的回款。",
    "周报是暂定数：平台的税务发票和代扣税凭证仍然按月出具，正式月结以月度报表（账单基准）为准。",
]


def _money(decimals):
    return K.money_format(decimals)


def _cell(ws, row, col, value, fmt=None, bold=False, fill=None, color="000000", wrap=False, size=10):
    c = ws.cell(row=row, column=col, value=value)
    c.font = K.F(size, bold, color)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = K.fill(fill)
    if wrap:
        c.alignment = Alignment(wrap_text=True, vertical="top")
    return c


def _f(x):
    """A figure for a cell: plain float / int (numpy types unwrapped)."""
    if x is None:
        return None
    try:
        return int(x) if isinstance(x, (bool, int)) else round(float(x), 2)
    except (TypeError, ValueError):
        return x


def _dynamic(columns, part, key):
    """The union of the dynamic lines (charges) over the columns, first seen
    first: [(line key, label)]."""
    seen = collections.OrderedDict()
    for _label, figs in columns:
        for k, zh, _a in figs[part][key]:
            seen.setdefault(k, zh)
    return list(seen.items())


def _line_amount(figs, key, k):
    return sum(a for kk, _z, a in figs[key] if kk == k)


def sales_rows(columns):
    """The rows of 销售汇总: [(kind, label, [value per column], fmt)], kind in
    section / line / total / count / memo."""
    def col(fn):
        return [fn(f["sales"]) for _l, f in columns]
    rows = [("section", "一、直接销售", None, None),
            ("line", "销售额（成交，已扣卖家折扣，含买家付的运费）", col(lambda s: s["direct_sales"]), "m"),
            ("line", "取消与退款（发生在本期的）", col(lambda s: s["direct_reversals"]), "m"),
            ("total", "直接销售净额", col(lambda s: s["direct_net"]), "m"),
            ("section", "二、Reventa（平台买断转售）", None, None),
            ("line", "Reventa 销售额（平台支付净额）", col(lambda s: s["reventa_sales"]), "m"),
            ("total", "销售净额合计", col(lambda s: s["sales_net"]), "m"),
            ("section", "三、代扣税", None, None),
            ("line", "代扣 IVA", col(lambda s: s["iva"]), "m"),
            ("line", "代扣 ISR", col(lambda s: s["isr"]), "m")]
    if any(abs(f["sales"]["tax_other"]) > 0.004 for _l, f in columns):
        rows.append(("line", "其他代扣税", col(lambda s: s["tax_other"]), "m"))
    rows += [("total", "代扣税合计", col(lambda s: s["withheld"]), "m"),
             ("section", "四、销售时从货款里扣除的费用", None, None)]
    for k, zh in _dynamic(columns, "sales", "charged_lines"):
        rows.append(("line", zh, col(lambda s, k=k: -_line_amount(s, "charged_lines", k)), "m"))
    rows += [("total", "销售时扣除的费用合计", col(lambda s: -s["charged"]), "m"),
             ("grand", "销售净入账额（销售净额 + 代扣税 + 销售时扣除的费用）", col(lambda s: s["released_net"]), "m"),
             ("section", "五、计入月度账单的后付费用", None, None)]
    for k, zh in _dynamic(columns, "sales", "postpaid_lines"):
        rows.append(("line", zh, col(lambda s, k=k: -_line_amount(s, "postpaid_lines", k)), "m"))
    rows += [("total", "后付费用合计", col(lambda s: -s["postpaid"]), "m"),
             ("grand", "扣除全部费用后的结余", col(lambda s: s["result"]), "m"),
             ("section", "备注（不参与上面的合计）", None, None),
             ("memo", "直接销售成交笔数", col(lambda s: s["n_direct_sales"]), "i"),
             ("memo", "直接销售取消/退款笔数", col(lambda s: s["n_direct_reversals"]), "i"),
             ("memo", "Reventa 笔数", col(lambda s: s["n_reventa"]), "i"),
             ("memo", "Reventa 件数", col(lambda s: s["reventa_units"]), "i"),
             ("memo", "Reventa 已取消金额（未计入销售额）", col(lambda s: s["reventa_cancelled"]), "m"),
             ("memo", "本期支付平台账单（付款，不是费用）", col(lambda s: s["bill_payments"]), "m")]
    return rows


def release_rows(columns):
    def col(fn):
        return [fn(f["releases"]) for _l, f in columns]
    rows = [("section", "一、经营性资金", None, None),
            ("line", "销售回款：直接销售", col(lambda r: r["release_direct"]), "m"),
            ("line", "销售回款：Reventa（带 CFDI）", col(lambda r: r["release_reventa"]), "m"),
            ("total", "销售回款合计", col(lambda r: r["release"]), "m"),
            ("line", model.RELEASE_ZH["clawback"], col(lambda r: r["clawback"]), "m"),
            ("line", model.RELEASE_ZH["tax_iva"], col(lambda r: r["tax_iva"]), "m"),
            ("line", model.RELEASE_ZH["tax_isr"], col(lambda r: r["tax_isr"]), "m"),
            ("line", model.RELEASE_ZH["cashback"], col(lambda r: r["cashback"]), "m")]
    others = collections.OrderedDict()
    for _l, f in columns:
        for t, _a in f["releases"]["other_lines"]:
            others.setdefault(t, None)
    for t in others:
        rows.append(("line", "其他：%s" % t,
                     col(lambda r, t=t: sum(a for tt, a in r["other_lines"] if tt == t)), "m"))
    rows += [("grand", "经营性资金净流入",
              col(lambda r: r["release"] + r["clawback"] + r["tax_iva"] + r["tax_isr"] + r["cashback"] + r["other"]), "m"),
             ("section", "二、付款与资金调拨", None, None),
             ("line", model.RELEASE_ZH["bill_payment"], col(lambda r: r["bill_payment"]), "m"),
             ("line", model.RELEASE_ZH["withdrawal"], col(lambda r: r["withdrawal"]), "m"),
             ("line", model.RELEASE_ZH["transfer"], col(lambda r: r["transfer"]), "m"),
             ("grand", "账户余额变动合计", col(lambda r: r["balance_change"]), "m"),
             ("section", "备注：销售回款的构成", None, None),
             ("memo", "回款笔数", col(lambda r: r["n_release"]), "i"),
             ("memo", "其中 Reventa 回款笔数", col(lambda r: r["n_release_reventa"]), "i"),
             ("memo", "回款对应的销售毛额", col(lambda r: r["release_gross"]), "m"),
             ("memo", "回款时已扣的代扣税", col(lambda r: r["release_withheld"]), "m"),
             ("memo", "回款时已扣的费用", col(lambda r: -r["release_charged"]), "m"),
             ("memo", "回款行上的退款/纠纷金额", col(lambda r: r["release_claims"]), "m")]
    return rows


def _summary(ws, title, sub, columns, rows, money):
    K.title_rows(ws, title, sub)
    K.header_cells(ws, 4, ["项目"] + [c[0] for c in columns])
    ws.row_dimensions[4].height = 32
    ws.column_dimensions["A"].width = 58
    for i in range(len(columns)):
        ws.column_dimensions[get_column_letter(2 + i)].width = 18
    r = 5
    for kind, label, values, fmt in rows:
        if kind == "section":
            _cell(ws, r, 1, label, bold=True, fill=K.C_SUB)
            for i in range(len(columns)):
                _cell(ws, r, 2 + i, None, fill=K.C_SUB)
        else:
            bold = kind in ("total", "grand")
            fill = K.C_TOTAL if kind == "grand" else (K.C_CALC if kind == "total" else None)
            _cell(ws, r, 1, ("  " if kind in ("line", "memo") else "") + label, bold=bold, fill=fill,
                  color=K.C_GREY if kind == "memo" else "000000")
            for i, v in enumerate(values):
                _cell(ws, r, 2 + i, _f(v), fmt=money if fmt == "m" else K.INT, bold=bold, fill=fill,
                      color=K.C_GREY if kind == "memo" else "000000")
        r += 1
    ws.freeze_panes = "B5"
    return r


def _daily(ws, M, money, who):
    K.title_rows(ws, "逐日 — %s" % who, "%s；左半边来自销售报表（按事件日期），右半边来自回款报表（按到账日期）"
                 % periods.describe(M["d0"], M["d1"]))
    heads = ["日期", "直接销售额", "取消与退款", "Reventa 销售额", "代扣税", "销售时扣除的费用", "后付费用", "结余",
             "销售回款", "退款扣回", "税款与返现等", "支付平台账单", "提现", "账户间转账", "余额变动"]
    K.header_cells(ws, 4, heads)
    ws.row_dimensions[4].height = 32
    ws.column_dimensions["A"].width = 13
    for i in range(2, len(heads) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 15
    r, tot = 5, [0.0] * (len(heads) - 1)
    for d, s, rel in M["daily"]:
        vals = [0.0] * (len(heads) - 1)
        if s:
            vals[:7] = [s["direct_sales"], s["direct_reversals"], s["reventa_sales"], s["withheld"],
                        -s["charged"], -s["postpaid"], s["result"]]
        if rel:
            vals[7:] = [rel["release"], rel["clawback"], rel["tax_iva"] + rel["tax_isr"] + rel["cashback"] + rel["other"],
                        rel["bill_payment"], rel["withdrawal"], rel["transfer"], rel["balance_change"]]
        _cell(ws, r, 1, d, fmt="yyyy-mm-dd")
        for i, v in enumerate(vals):
            _cell(ws, r, 2 + i, _f(v), fmt=money)
            tot[i] += float(v)
        r += 1
    _cell(ws, r, 1, "合计", bold=True, fill=K.C_TOTAL)
    for i, v in enumerate(tot):
        _cell(ws, r, 2 + i, _f(v), fmt=money, bold=True, fill=K.C_TOTAL)
    ws.freeze_panes = "B5"


def _attention(ws, items, money, who):
    K.title_rows(ws, "需要看的行 — %s" % who, "这些行不一定有错，但做账时应当知道；空表表示本期没有")
    heads = ["店铺", "情况", "日期", "操作号", "说明", "金额"]
    K.header_cells(ws, 4, heads)
    for col, w in zip("ABCDEF", (22, 34, 13, 20, 50, 16)):
        ws.column_dimensions[col].width = w
    r = 5
    for store, (kind, d, op, text, amt) in items:
        _cell(ws, r, 1, store)
        _cell(ws, r, 2, kind)
        _cell(ws, r, 3, d, fmt="yyyy-mm-dd")
        _cell(ws, r, 4, op)
        _cell(ws, r, 5, text)
        _cell(ws, r, 6, _f(amt), fmt=money)
        r += 1
    if r == 5:
        _cell(ws, r, 1, "（本期没有）", color=K.C_GREY)
    ws.freeze_panes = "A5"


def _charge_text(cs):
    return "；".join("%s %.2f%s" % (model.charge_group(n)[1], a, "（后付）" if post else "") for n, a, post in cs)


def _detail_sales(ws, S, money, who):
    K.title_rows(ws, "销售明细 — %s" % who, "销售报表的每一行（按事件日期），金额符号与报表一致；费用为正数表示扣除")
    heads = ["事件日期", "操作号", "类型", "状态", "销售日", "SKU", "商品", "数量", "毛额", "代扣 IVA", "代扣 ISR",
             "销售时扣除的费用", "后付费用", "净额", "费用明细", "预计回款日", "账单月份"]
    K.header_cells(ws, 4, heads)
    for i, w in enumerate((12, 19, 20, 14, 12, 16, 40, 7, 14, 12, 12, 14, 12, 14, 50, 12, 10), 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    r = 5
    for x in S.sort_values(["date", "op"], kind="stable").itertuples(index=False):
        vals = [x.date, x.op, x.tipo, x.estado, x.sale_date, x.sku, x.title, x.qty or None, x.gross, x.iva, x.isr,
                x.charged, x.postpaid, x.net, _charge_text(x.charges), x.release_est, x.bill_period]
        for i, v in enumerate(vals, 1):
            fmt = "yyyy-mm-dd" if i in (1, 5, 16) else (money if i in (9, 10, 11, 12, 13, 14) else None)
            _cell(ws, r, i, _f(v) if i in (8, 9, 10, 11, 12, 13, 14) else v, fmt=fmt)
        r += 1
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = "A4:%s%d" % (get_column_letter(len(heads)), max(r - 1, 4))


def _detail_releases(ws, R, money, who):
    K.title_rows(ws, "回款明细 — %s" % who, "回款报表的每一行（按到账日期）；净额是账户余额的变动")
    heads = ["到账日期", "回款号", "类型", "销售日", "操作号", "状态", "SKU", "数量", "毛额", "退款/纠纷", "代扣税",
             "已扣费用", "净额", "CFDI 号", "CFDI 序列", "CFDI UUID"]
    K.header_cells(ws, 4, heads)
    for i, w in enumerate((12, 16, 24, 12, 19, 14, 16, 7, 14, 12, 12, 12, 14, 9, 9, 38), 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    r = 5
    for x in R.sort_values(["date", "release_no"], kind="stable").itertuples(index=False):
        vals = [x.date, x.release_no, x.tipo, x.sale_date, x.op, x.estado, x.sku, x.qty or None, x.gross, x.claims,
                x.withheld, x.charged, x.net, x.cfdi, x.cfdi_series, x.cfdi_uuid]
        for i, v in enumerate(vals, 1):
            fmt = "yyyy-mm-dd" if i in (1, 4) else (money if i in (9, 10, 11, 12, 13) else None)
            _cell(ws, r, i, _f(v) if i in (8, 9, 10, 11, 12, 13) else v, fmt=fmt)
        r += 1
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = "A4:%s%d" % (get_column_letter(len(heads)), max(r - 1, 4))


def _readme(ws, title, who, M, sources, checks, built):
    K.title_rows(ws, title, "%s；%s" % (who, periods.describe(M["d0"], M["d1"])), "生成时间：%s" % built)
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 46
    ws.column_dimensions["C"].width = 70
    r = 5
    _cell(ws, r, 1, "一、检查", bold=True, fill=K.C_SUB)
    _cell(ws, r, 2, None, fill=K.C_SUB)
    _cell(ws, r, 3, None, fill=K.C_SUB)
    r += 1
    for store, (name, ok, detail) in checks:
        _cell(ws, r, 1, store)
        _cell(ws, r, 2, name, wrap=True)
        _cell(ws, r, 3, ("通过　" if ok else "未通过　") + detail, fill=K.C_OK if ok else K.C_BAD, wrap=True)
        r += 1
    r += 1
    _cell(ws, r, 1, "二、数据来源", bold=True, fill=K.C_SUB)
    _cell(ws, r, 2, None, fill=K.C_SUB)
    _cell(ws, r, 3, None, fill=K.C_SUB)
    r += 1
    for store, kind, name, note in sources:
        _cell(ws, r, 1, store)
        _cell(ws, r, 2, "%s：%s" % (periods.KIND_ZH.get(kind, kind), name), wrap=True)
        _cell(ws, r, 3, note, wrap=True)
        r += 1
    r += 1
    _cell(ws, r, 1, "三、记账规则", bold=True, fill=K.C_SUB)
    _cell(ws, r, 2, None, fill=K.C_SUB)
    _cell(ws, r, 3, None, fill=K.C_SUB)
    r += 1
    for i, text in enumerate(POLICY, 1):
        c = _cell(ws, r, 1, "%d. %s" % (i, text), wrap=True)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        ws.row_dimensions[r].height = K.est_height(text, per_line=72)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        r += 1


def write(path, title, who, M, columns, sources, checks, attention, built, decimals=2, details=True):
    """One workbook. columns: [(label, {"sales": figures, "releases": figures})];
    sources: [(store, kind, file, note)]; checks: [(store, (name, ok, detail))];
    attention: [(store, (kind, date, op, text, amount))]."""
    money = _money(decimals)
    wb = Workbook()
    ws = wb.active
    ws.title = SHEETS[0]
    _readme(ws, title, who, M, sources, checks, built)
    sub = "%s；%s" % (who, periods.describe(M["d0"], M["d1"]))
    _summary(wb.create_sheet(SHEETS[1]), "销售汇总（按事件日期）", sub, columns, sales_rows(columns), money)
    _summary(wb.create_sheet(SHEETS[2]), "回款汇总（按到账日期）", sub, columns, release_rows(columns), money)
    _daily(wb.create_sheet(SHEETS[3]), M, money, who)
    _attention(wb.create_sheet(SHEETS[4]), attention, money, who)
    if details:
        _detail_sales(wb.create_sheet(SHEETS[5]), M["S"], money, who)
        _detail_releases(wb.create_sheet(SHEETS[6]), M["R"], money, who)
    bad = any(not ok for _s, (_n, ok, _d) in checks)
    wb[SHEETS[0]].sheet_properties.tabColor = K.C_RED if bad else K.C_GREEN
    tmp = path + ".part"
    wb.save(tmp)
    import os
    os.replace(tmp, path)
    return path


def store_columns(M):
    """A store's summary columns: one per month slice when the range touches
    two months, then the total."""
    cols = []
    if len(M["slices"]) > 1:
        for s in M["slices"]:
            cols.append(("%s\n%s–%s" % (s["d0"].strftime("%Y-%m"), s["d0"].strftime("%m/%d"), s["d1"].strftime("%m/%d")), s))
    cols.append(("合计" if cols else "本期", M["total"]))
    return cols
