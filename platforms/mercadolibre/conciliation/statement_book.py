# -*- coding: utf-8 -*-
"""The workbook of statement.build(): the monthly statement whose money figures
all come from the Conciliación reports (对账基准财务报表).

Sheets: ① 阅读说明 · ② 损益表 · ③ 平台费用 · ④ 资金与回款 · ⑤ SKU盈利 ·
⑥ 退货与退款 · ⑦ 库存 · ⑧ 待办与提醒 · ⑨ 销售明细 · ⑩ 回款明细.

Figures are written as values. The only formulas are the ones that depend on
the unit cost a person may type on ⑤ (cost of goods, profit, margin, and the
two lines of ② that follow from them), so a cost typed there flows through.
"""
import collections
import os

from openpyxl import Workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter as L

from core import report_kit as K
from platforms.mercadolibre.conciliation import model, statement, workbook as W

SHEETS = ["① 阅读说明", "② 损益表", "③ 平台费用", "④ 资金与回款", "⑤ SKU盈利", "⑥ 退货与退款", "⑦ 库存",
          "⑧ 待办与提醒", "⑨ 销售明细", "⑩ 回款明细"]
SKU = "'%s'" % SHEETS[4]

POLICY = [
    "本报表的全部金额（销售、退款、平台费用、代扣税、Reventa、回款）都来自美客多「Facturación → Conciliación」"
    "的两份报表，原样求和，不做估算。金额含 IVA，与平台报表一致。",
    "另外只读三样平台对账报表里没有的东西：商品成本表（单位成本）、退货质检报表（退回的货能不能再卖）、"
    "Full 仓库存快照（手上还有多少货）。",
    "月度账单（Facturación、Notas de crédito）只用来核对，不产生任何数字：③ 把每一种费用和账单逐项比对，对不上会标出来。",
    "按「事件日期」记账：销售记在成交当天；取消或退款是独立的一行负数，记在它发生的那天。"
    "所以上个月卖出、这个月才退的订单，退款记在这个月；已经出过的月份不会再变。",
    "金额为正的销售行才算成交、才算件数。金额为 0 的行只带费用（未付款即取消的订单、事后补收的费用），不算销售也不算件数。",
    "退款行的处理：退款不到原销售额 95% 的是部分退款，货不回来；质检报表判定「重新上架」的，货回到库存、不计成本；"
    "质检判定其他结果的，货已损失、成本照计；没有质检记录时，运费已退回的视为未送达即取消（不计成本），"
    "运费未退的视为已退货但尚未质检（成本照计，直到平台判定可再售）。",
    "商品成本 =（成交件数 + Reventa 件数 − 回到库存件数）× 单位成本，按 SKU 计算。单位成本在 ⑤ 的黄色列填写，"
    "填了以后 ② 的商品成本和税前经营利润会自动算出。没填成本的 SKU 成本按 0 计，利润会偏高。",
    "Reventa（平台买断转售）的金额是平台支付的净额，没有佣金、运费和代扣税；状态为「Cancelado」的不算销售额。",
    "代扣税（IVA、ISR）是平台替税务机关预扣的税款，不是费用，不计入税前经营利润，在 ② 单独列示。",
    "广告、Full 仓储、Full 揽收、店铺页面这些费用平台没有给到 SKU，② 全额计入，⑤ 各列一行「未分摊」。",
    "④ 的回款是 Mercado Pago 账户余额的变动，按到账日期记；「本期销售的回款进度」按订单号把本期的销售和回款报表对上。",
]


def _c(ws, r, c, v, fmt=None, bold=False, fill=None, color="000000", wrap=False):
    return W._cell(ws, r, c, v, fmt=fmt, bold=bold, fill=fill, color=color, wrap=wrap)


def _band(ws, r, text, width):
    for i in range(1, width + 1):
        _c(ws, r, i, text if i == 1 else None, bold=True, fill=K.C_SUB)


def _widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[L(i)].width = w


def _sub(M):
    return "%s；%s 至 %s；%s" % (M["store"], M["d0"], M["d1"], "正式" if M["final"] else "暂定")


# ------------------------------------------------------------------ ① readme

def _readme(ws, M, sources, built):
    K.title_rows(ws, "财务报表（对账基准）— %s　%s 至 %s" % (M["store"], M["d0"], M["d1"]), _sub(M),
                 "生成时间：%s" % built)
    _widths(ws, (46, 16, 86))
    r = 5
    _band(ws, r, "一、这份报表的结论", 3)
    r += 1
    f = M["figs"]
    bad = [c for c in M["checks"] if not c[1] and c[3] == "error"]
    warn = [c for c in M["checks"] if not c[1] and c[3] == "warn"]
    unchecked = [c for c in M["checks"] if not c[1] and c[3] == "info"]
    for label, text in (
            ("报表期间", "%s 至 %s（%d 天）" % (M["d0"], M["d1"], (M["d1"] - M["d0"]).days + 1)),
            ("报表状态", ("正式：" if M["final"] else "暂定：") + M["status_reason"]),
            ("内部检查", "全部通过" if not bad else "%d 项未通过，见下表" % len(bad)),
            ("与月度账单核对", "尚未核对（账单未覆盖本期）" if unchecked else (
                "逐项一致" if not warn else "%d 项有差异，见下表和 ③" % len(warn))),
            ("销售净额合计", "%s（直接销售 %s，Reventa %s）" % (_n(f["sales_net"]), _n(f["direct_net"]), _n(f["reventa_sales"]))),
            ("平台费用合计", _n(f["charged"] + f["postpaid"])),
            ("商品成本与利润", "见 ②；单位成本在 ⑤ 黄色列填写" + ("（已从成本表带入 %d 个 SKU）" % len(M["unit_costs"])
                                                    if M["unit_costs"] else "（目前未填，利润行暂等于平台费用后结余）"))):
        _c(ws, r, 1, label, bold=True)
        c = _c(ws, r, 2, text, wrap=True)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        r += 1
    r += 1
    _band(ws, r, "二、检查", 3)
    r += 1
    for name, ok, detail, sev in M["checks"]:
        _c(ws, r, 1, name, wrap=True)
        _c(ws, r, 2, "通过" if ok else {"error": "未通过", "warn": "有差异"}.get(sev, "未核对"),
           fill=K.C_OK if ok else {"error": K.C_BAD, "warn": K.C_WARN}.get(sev))
        _c(ws, r, 3, detail, wrap=True)
        r += 1
    r += 1
    _band(ws, r, "三、数据来源", 3)
    r += 1
    for role, name, note in sources:
        _c(ws, r, 1, role, wrap=True)
        c = _c(ws, r, 2, "%s　%s" % (name, note), wrap=True)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = K.est_height("%s %s" % (name, note), per_line=90)
        r += 1
    r += 1
    _band(ws, r, "四、记账规则", 3)
    r += 1
    for i, text in enumerate(POLICY, 1):
        c = _c(ws, r, 1, "%d. %s" % (i, text), wrap=True)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        ws.row_dimensions[r].height = K.est_height(text, per_line=86)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        r += 1


def _n(x):
    return "{:,.2f}".format(x or 0.0)


# ------------------------------------------------------------------ ⑤ SKU (written first: ② refers to its total row)

SKU_HEADS = ["SKU", "商品", "成交件数", "成交额", "退款额", "Reventa 件数", "Reventa 金额", "销售净额", "销售佣金",
             "平台运费", "退货费", "联盟推广佣金", "Full 滞销库存费", "其他费用", "平台费用合计", "费用后结余",
             "回到库存件数", "计成本件数", "单位成本\n（填这里）", "商品成本", "毛利", "毛利率", "代扣税\n（不计入利润）"]
C_NET, C_FEES, C_AFTER, C_BACK, C_UNITS, C_COST, C_COGS, C_PROFIT, C_MARGIN, C_TAX = 8, 15, 16, 17, 18, 19, 20, 21, 22, 23


def _sku(ws, M, money):
    """Returns (first data row, last SKU row, total row)."""
    K.title_rows(ws, "SKU 盈利 — %s" % M["store"], _sub(M),
                 "费用以负数列示。黄色列填单位成本（到岸成本），商品成本、毛利和 ② 的利润会随之计算；未填的按 0 计")
    K.header_cells(ws, 4, SKU_HEADS)
    ws.row_dimensions[4].height = 34
    _widths(ws, (18, 44, 9, 14, 13, 9, 13, 14, 13, 12, 11, 12, 12, 11, 14, 14, 9, 9, 12, 14, 14, 9, 13))
    r = first = 5
    for sku, v in M["skus"].items():
        net = v["sales"] + v["refunds"] + v["rv_sales"]
        fees = v["commission"] + v["shipping"] + v["return"] + v["affiliate"] + v["old_stock"] + v["other"]
        vals = [sku, v["title"], v["units"], v["sales"], v["refunds"], v["rv_units"], v["rv_sales"], net,
                -v["commission"], -v["shipping"], -v["return"], -v["affiliate"], -v["old_stock"], -v["other"],
                -fees, net - fees, v["units_back"], v["units"] + v["rv_units"] - v["units_back"]]
        for i, x in enumerate(vals, 1):
            _c(ws, r, i, W._f(x) if i > 2 else x, fmt=K.INT if i in (3, 6, 17, 18) else (money if i > 2 else None))
        cost = M["unit_costs"].get(sku)
        _c(ws, r, C_COST, W._f(cost) if cost is not None else None, fmt=money, fill=K.C_INPUT)
        _c(ws, r, C_COGS, "=-%s%d*N(%s%d)" % (L(C_UNITS), r, L(C_COST), r), fmt=money)
        _c(ws, r, C_PROFIT, "=%s%d+%s%d" % (L(C_AFTER), r, L(C_COGS), r), fmt=money)
        _c(ws, r, C_MARGIN, '=IF(%s%d=0,"",%s%d/%s%d)' % (L(C_NET), r, L(C_PROFIT), r, L(C_NET), r), fmt=K.PCT)
        _c(ws, r, C_TAX, W._f(v["withheld"]), fmt=money, color=K.C_GREY)
        r += 1
    last = r - 1
    for _key, zh, amt in M["loose"]:
        _c(ws, r, 1, "（未分摊）", color=K.C_GREY)
        _c(ws, r, 2, zh, color=K.C_GREY)
        _c(ws, r, C_FEES, W._f(-amt), fmt=money)
        _c(ws, r, C_AFTER, W._f(-amt), fmt=money)
        _c(ws, r, C_PROFIT, "=%s%d" % (L(C_AFTER), r), fmt=money)
        r += 1
    total = r
    _c(ws, total, 1, "合计", bold=True, fill=K.C_TOTAL)
    _c(ws, total, 2, None, fill=K.C_TOTAL)
    for i in range(3, len(SKU_HEADS) + 1):
        if i == C_COST:
            _c(ws, total, i, None, fill=K.C_TOTAL)
        elif i == C_MARGIN:
            _c(ws, total, i, '=IF(%s%d=0,"",%s%d/%s%d)' % (L(C_NET), total, L(C_PROFIT), total, L(C_NET), total),
               fmt=K.PCT, bold=True, fill=K.C_TOTAL)
        else:
            _c(ws, total, i, "=SUM(%s%d:%s%d)" % (L(i), first, L(i), total - 1),
               fmt=K.INT if i in (3, 6, 17, 18) else money, bold=True, fill=K.C_TOTAL)
    ws.freeze_panes = "C5"
    return first, last, total


# ------------------------------------------------------------------ ② profit and loss

def _pl(ws, M, money, sku_rows):
    first, last, total = sku_rows
    f = M["figs"]
    K.title_rows(ws, "损益表 — %s" % M["store"], _sub(M), "按事件日期记账；金额含 IVA；费用以负数列示")
    K.header_cells(ws, 4, ["项目", "金额", "占销售净额"])
    _widths(ws, (58, 18, 14))
    net = f["sales_net"]
    rows = [("section", "一、销售收入"),
            ("line", "直接销售成交额（已扣卖家折扣，含买家付的运费）", f["direct_sales"]),
            ("line", "取消与退款（发生在本期的）", f["direct_reversals"]),
            ("total", "直接销售净额", f["direct_net"]),
            ("line", "Reventa 销售额（平台买断，支付净额）", f["reventa_sales"]),
            ("grand", "销售净额合计", net),
            ("section", "二、销售时从货款里扣除的平台费用")]
    for _k, zh, a in f["charged_lines"]:
        rows.append(("line", zh, -a))
    rows += [("total", "销售时扣除的费用合计", -f["charged"]), ("section", "三、计入月度账单后付的平台费用")]
    for _k, zh, a in f["postpaid_lines"]:
        rows.append(("line", zh, -a))
    rows += [("total", "后付费用合计", -f["postpaid"]),
             ("total", "平台费用合计", -(f["charged"] + f["postpaid"])),
             ("grand", "四、平台费用后结余", net - f["charged"] - f["postpaid"])]
    r = 5
    for row in rows:
        kind, label = row[0], row[1]
        if kind == "section":
            _band(ws, r, label, 3)
        else:
            bold = kind in ("total", "grand")
            fill = K.C_TOTAL if kind == "grand" else (K.C_CALC if kind == "total" else None)
            _c(ws, r, 1, ("  " if kind == "line" else "") + label, bold=bold, fill=fill)
            _c(ws, r, 2, W._f(row[2]), fmt=money, bold=bold, fill=fill)
            _c(ws, r, 3, (row[2] / net) if abs(net) > 0.004 else None, fmt=K.PCT, bold=bold, fill=fill)
        r += 1
    after = r - 1
    _band(ws, r, "五、商品成本与利润（单位成本在 ⑤ 黄色列填写）", 3)
    r += 1
    _c(ws, r, 1, "  商品成本（计成本件数 × 单位成本）")
    _c(ws, r, 2, "=%s!%s%d" % (SKU, L(C_COGS), total), fmt=money)
    _c(ws, r, 3, '=IF(B%d=0,"",B%d/%s)' % (r, r, repr(round(float(net), 2)) if abs(net) > 0.004 else "1"), fmt=K.PCT)
    cogs = r
    r += 1
    _c(ws, r, 1, "税前经营利润（平台费用后结余 − 商品成本）", bold=True, fill=K.C_TOTAL)
    _c(ws, r, 2, "=B%d+B%d" % (after, cogs), fmt=money, bold=True, fill=K.C_TOTAL)
    _c(ws, r, 3, '=B%d/%s' % (r, repr(round(float(net), 2)) if abs(net) > 0.004 else "1"), fmt=K.PCT, bold=True, fill=K.C_TOTAL)
    r += 1
    _c(ws, r, 1, "  有销量但未填单位成本的 SKU 数（不为 0 时利润偏高）", color=K.C_GREY)
    _c(ws, r, 2, '=SUMPRODUCT((%s!%s%d:%s%d>0)*(%s!%s%d:%s%d=""))' % (
        SKU, L(C_UNITS), first, L(C_UNITS), max(last, first), SKU, L(C_COST), first, L(C_COST), max(last, first)),
       fmt=K.INT, color=K.C_GREY)
    r += 2
    _band(ws, r, "六、代扣税（平台预扣的税款，不是费用，不计入上面的利润）", 3)
    r += 1
    for label, v in (("  代扣 IVA", f["iva"]), ("  代扣 ISR", f["isr"])) + (
            (("  其他代扣税", f["tax_other"]),) if abs(f["tax_other"]) > 0.004 else ()):
        _c(ws, r, 1, label)
        _c(ws, r, 2, W._f(v), fmt=money)
        _c(ws, r, 3, (v / net) if abs(net) > 0.004 else None, fmt=K.PCT)
        r += 1
    _c(ws, r, 1, "代扣税合计", bold=True, fill=K.C_CALC)
    _c(ws, r, 2, W._f(f["withheld"]), fmt=money, bold=True, fill=K.C_CALC)
    _c(ws, r, 3, (f["withheld"] / net) if abs(net) > 0.004 else None, fmt=K.PCT, bold=True, fill=K.C_CALC)
    r += 2
    _band(ws, r, "七、从销售到入账", 3)
    r += 1
    for label, v, bold in (("  销售净额合计", net, False), ("  − 销售时扣除的费用", -f["charged"], False),
                           ("  − 代扣税", f["withheld"], False),
                           ("销售净入账额（平台应付给店铺的货款，④ 看实际到账）", f["released_net"], True),
                           ("  后付费用另随月度账单支付", -f["postpaid"], False)):
        _c(ws, r, 1, label, bold=bold, fill=K.C_CALC if bold else None)
        _c(ws, r, 2, W._f(v), fmt=money, bold=bold, fill=K.C_CALC if bold else None)
        _c(ws, r, 3, None, fill=K.C_CALC if bold else None)
        r += 1
    r += 1
    _band(ws, r, "备注（不参与上面的合计）", 3)
    r += 1
    for label, v, fmt in (("直接销售成交笔数", f["n_direct_sales"], K.INT), ("直接销售成交件数", M["units_sold"], K.INT),
                          ("直接销售取消/退款笔数", f["n_direct_reversals"], K.INT),
                          ("商品标价金额（成交订单）", M["list_value"], money),
                          ("卖家承担的折扣（成交订单）", -M["seller_discount"], money),
                          ("买家支付的运费（成交订单）", M["buyer_shipping"], money),
                          ("Reventa 笔数", f["n_reventa"], K.INT), ("Reventa 件数", f["reventa_units"], K.INT),
                          ("Reventa 已取消金额（未计入销售额）", f["reventa_cancelled"], money),
                          ("本期支付平台账单（付款，不是费用）", f["bill_payments"], money)):
        _c(ws, r, 1, "  " + label, color=K.C_GREY)
        _c(ws, r, 2, W._f(v), fmt=fmt, color=K.C_GREY)
        r += 1
    ws.freeze_panes = "B5"


# ------------------------------------------------------------------ ③ fees

def _fees(ws, M, money):
    K.title_rows(ws, "平台费用 — %s" % M["store"], _sub(M),
                 "对账报表里的每一种费用；右边两列与月度账单逐项核对（账单只用来核对，不产生数字）")
    K.header_cells(ws, 4, ["费用", "结算方式", "收取", "冲回", "净额", "占销售净额", "月度账单", "差异（对账报表 − 账单）", "核对"])
    ws.row_dimensions[4].height = 32
    _widths(ws, (30, 16, 15, 14, 15, 11, 15, 16, 10))
    net, r = M["figs"]["sales_net"], 5
    tot = collections.Counter()
    for l in M["fees"]:
        how = "账单后付" if l["post"] else ("销售时扣除" if l["post"] is False else "只在账单里")
        diff = None if l["bill"] is None else l["net"] - l["bill"]
        ok = diff is not None and abs(diff) < statement.TOL
        for i, v in enumerate([l["zh"], how, l["plus"], l["minus"], l["net"],
                               (l["net"] / net) if abs(net) > 0.004 else None, l["bill"], diff], 1):
            _c(ws, r, i, W._f(v) if i in (3, 4, 5, 7, 8) else v, fmt=K.PCT if i == 6 else (money if i > 2 else None))
        _c(ws, r, 9, "未核对" if diff is None else ("一致" if ok else "有差异"),
           fill=None if diff is None else (K.C_OK if ok else K.C_WARN))
        for k in ("plus", "minus", "net"):
            tot[k] += l[k]
        tot["bill"] += l["bill"] or 0.0
        r += 1
    _c(ws, r, 1, "合计", bold=True, fill=K.C_TOTAL)
    _c(ws, r, 2, None, fill=K.C_TOTAL)
    has = M["has_bill"]
    for i, v in enumerate([tot["plus"], tot["minus"], tot["net"], (tot["net"] / net) if abs(net) > 0.004 else None,
                           tot["bill"] if has else None, (tot["net"] - tot["bill"]) if has else None], 3):
        _c(ws, r, i, W._f(v) if i != 6 else v, fmt=K.PCT if i == 6 else money, bold=True, fill=K.C_TOTAL)
    _c(ws, r, 9, None, fill=K.C_TOTAL)
    r += 2
    for b in M["bill_facts"]:
        _c(ws, r, 1, "账单文件：%s（%d 行，%s 至 %s%s）" % (b["name"], b["rows"], b["first"], b["last"],
                                                   "，账单未关账" if b.get("open") else ""), color=K.C_GREY)
        r += 1
    if not has:
        _c(ws, r, 1, "账单还没有覆盖本期（未关账或未下载）：右边两列为空，月结时核对。", color=K.C_GREY)
    ws.freeze_panes = "A5"


# ------------------------------------------------------------------ ④ cash

def _cash(ws, M, money):
    K.title_rows(ws, "资金与回款 — %s" % M["store"], _sub(M), "Mercado Pago 账户余额的变动，按到账日期记")
    _widths(ws, (58, 18, 16, 16, 18))
    K.header_cells(ws, 4, ["一、本期账户余额变动", "金额"])
    r = 5
    for kind, label, values, fmt in W.release_rows([("本期", M["base"]["total"])]):
        if kind == "section":
            _band(ws, r, label, 2)
        else:
            bold = kind in ("total", "grand")
            fill = K.C_TOTAL if kind == "grand" else (K.C_CALC if kind == "total" else None)
            grey = K.C_GREY if kind == "memo" else "000000"
            _c(ws, r, 1, ("  " if kind in ("line", "memo") else "") + label, bold=bold, fill=fill, color=grey)
            _c(ws, r, 2, W._f(values[0]), fmt=money if fmt == "m" else K.INT, bold=bold, fill=fill, color=grey)
        r += 1
    r += 1
    c = M["cash"]
    K.header_cells(ws, r, ["二、本期销售的回款进度（按订单号对照回款报表，回款报表覆盖至 %s）" % c["covered_to"], "金额", "订单数"])
    ws.row_dimensions[r].height = 30
    r += 1
    for label, amt, n, bold in (
            ("本期成交订单的销售净入账额（销售报表）", c["expected"], c["n_orders"], False),
            ("  其中：回款报表里已有记录的订单", c["expected_paid"], c["n_paid"], False),
            ("        这些订单实际到账净额（含之后的退款扣回）", c["released"], None, False),
            ("  其中：回款报表里还没有记录的订单（待回款）", c["expected_open"], c["n_open"], True)):
        _c(ws, r, 1, label, bold=bold, fill=K.C_TOTAL if bold else None)
        _c(ws, r, 2, W._f(amt), fmt=money, bold=bold, fill=K.C_TOTAL if bold else None)
        _c(ws, r, 3, n, fmt=K.INT, bold=bold, fill=K.C_TOTAL if bold else None)
        r += 1
    _c(ws, r, 1, "  说明：实际到账净额与销售净入账额的差，是这些订单在回款报表覆盖期内发生的退款扣回和纠纷。", color=K.C_GREY)
    r += 2
    K.header_cells(ws, r, ["三、待回款订单明细", "应入账净额", "类型", "销售日", "SKU"])
    r += 1
    if not c["open"]:
        _c(ws, r, 1, "（没有：本期成交的订单在回款报表里都已有记录）", color=K.C_GREY)
    for op, tipo, d, sku, net in c["open"]:
        _c(ws, r, 1, op)
        _c(ws, r, 2, W._f(net), fmt=money)
        _c(ws, r, 3, tipo)
        _c(ws, r, 4, d, fmt="yyyy-mm-dd")
        _c(ws, r, 5, sku)
        r += 1
    ws.freeze_panes = "A5"


# ------------------------------------------------------------------ ⑥ refunds

def _refunds(ws, M, money):
    K.title_rows(ws, "退货与退款 — %s" % M["store"], _sub(M),
                 "发生在本期的每一笔取消/退款（销售可能在更早的月份）。%s" % (M["returns_note"] or ""))
    heads = ["分类", "笔数", "退款额", "冲回的费用", "冲回的代扣税", "净额影响", "回到库存件数", "成本处理"]
    K.header_cells(ws, 4, heads)
    _widths(ws, (34, 12, 19, 14, 14, 14, 13, 30, 14, 12, 26, 26, 30))
    by = collections.OrderedDict((k, collections.Counter()) for k in statement.REFUND_CLASSES)
    for x in M["refunds"]:
        b = by[x["class"]]
        b["n"] += 1
        for k in ("gross", "charged", "withheld", "net", "units_back"):
            b[k] += x[k]
    r, tot = 5, collections.Counter()
    for key, (zh, free) in statement.REFUND_CLASSES.items():
        b = by[key]
        vals = [zh, b["n"], b["gross"], -b["charged"], b["withheld"], b["net"], b["units_back"],
                "部分退款，货未退回" if key == "partial" else ("货回到库存，不计成本" if free else "货未回到可售库存，成本照计")]
        for i, v in enumerate(vals, 1):
            _c(ws, r, i, W._f(v) if 1 < i < 8 else v, fmt=K.INT if i in (2, 7) else (money if 2 < i < 7 else None))
        tot.update(b)
        r += 1
    _c(ws, r, 1, "合计", bold=True, fill=K.C_TOTAL)
    for i, v in enumerate([tot["n"], tot["gross"], -tot["charged"], tot["withheld"], tot["net"], tot["units_back"], None], 2):
        _c(ws, r, i, W._f(v), fmt=K.INT if i in (2, 7) else money, bold=True, fill=K.C_TOTAL)
    r += 1
    f = M["figs"]
    fee = sum(a for k, _z, a in f["charged_lines"] if k == "return")
    _c(ws, r, 1, "本期平台收取的退货费（已计入 ②③）", color=K.C_GREY)
    _c(ws, r, 3, W._f(-fee), fmt=money, color=K.C_GREY)
    r += 1
    earlier = [x for x in M["refunds"] if x["sale_date"] and x["sale_date"] < M["d0"]]
    _c(ws, r, 1, "其中：销售在本期之前、本期才退的", color=K.C_GREY)
    _c(ws, r, 2, len(earlier), fmt=K.INT, color=K.C_GREY)
    _c(ws, r, 3, W._f(sum(x["gross"] for x in earlier)), fmt=money, color=K.C_GREY)
    r += 2
    heads = ["退款日", "销售日", "订单号", "SKU", "状态", "数量", "退款额", "退款比例", "分类", "回到库存件数", "质检日",
             "质检：商品状态", "质检：结果"]
    K.header_cells(ws, r, heads)
    r += 1
    for x in sorted(M["refunds"], key=lambda x: (x["date"], x["op"])):
        vals = [x["date"], x["sale_date"], x["op"], x["sku"], x["estado"], x["qty"], x["gross"], x["share"],
                statement.REFUND_CLASSES[x["class"]][0], x["units_back"], x["inspected"], x["product_state"],
                statement.INSPECTION_ZH.get(x["result"], x["result"])]
        for i, v in enumerate(vals, 1):
            fmt = "yyyy-mm-dd" if i in (1, 2, 11) else (money if i == 7 else (K.PCT if i == 8 else (K.INT if i in (6, 10) else None)))
            _c(ws, r, i, W._f(v) if i in (6, 7, 10) else v, fmt=fmt)
        r += 1
    ws.freeze_panes = "A5"


# ------------------------------------------------------------------ ⑦ stock

def _stock(ws, M):
    K.title_rows(ws, "库存 — %s" % M["store"], _sub(M),
                 "Full 仓库存快照（%s）旁边列出本期件数。快照是下载当时的数量，不是月末余额。" % (M["stock_note"] or "无"))
    heads = ["SKU", "商品", "可售", "不可售", "在途", "退货处理中", "老库存", "库存合计", "平台近 30 天销量",
             "本期售出件数\n（含 Reventa）", "可售天数\n（按本期日均）", "备注"]
    K.header_cells(ws, 4, heads)
    ws.row_dimensions[4].height = 34
    _widths(ws, (18, 46, 9, 9, 9, 11, 9, 10, 12, 13, 12, 30))
    r = 5
    if not M["has_stock"]:
        _c(ws, r, 1, "没有可读的库存报表：%s" % (M["stock_note"] or "本次没有提供"), color=K.C_RED)
        return
    for x in M["stock"]:
        note = "库存报表里没有这个 SKU" if x.get("absent") else (
            "可售库存不足 15 天" if x.get("cover_days") is not None and x["cover_days"] < 15 else "")
        vals = [x["sku"], x["title"], x.get("sellable"), x.get("unsellable"), x.get("in_transit"), x.get("returned"),
                x.get("aged"), x.get("total"), x.get("sales30"), x["period_units"],
                round(x["cover_days"], 0) if x.get("cover_days") is not None else None, note]
        for i, v in enumerate(vals, 1):
            _c(ws, r, i, v, fmt=K.INT if 2 < i < 12 else None,
               fill=K.C_WARN if (i == 11 and note.startswith("可售")) else None)
        r += 1
    ws.freeze_panes = "C5"


# ------------------------------------------------------------------ ⑧ to do

def _todo(ws, M, money):
    K.title_rows(ws, "待办与提醒 — %s" % M["store"], _sub(M))
    K.header_cells(ws, 4, ["类别", "事项", "日期", "订单/操作号", "金额"])
    _widths(ws, (26, 78, 12, 20, 15))
    r = 5
    for name, ok, detail, sev in M["checks"]:
        if not ok:
            _c(ws, r, 1, {"error": "检查未通过", "warn": "与账单有差异"}.get(sev, "尚未核对"),
               fill=K.C_BAD if sev == "error" else K.C_WARN)
            _c(ws, r, 2, "%s：%s" % (name, detail), wrap=True)
            r += 1
    for text in M.get("notes") or []:
        _c(ws, r, 1, "数据缺口", fill=K.C_WARN)
        _c(ws, r, 2, text, wrap=True)
        r += 1
    pend = [x for x in M["refunds"] if x["class"] == "pending"]
    if pend:
        _c(ws, r, 1, "退货待质检", fill=K.C_WARN)
        _c(ws, r, 2, "%d 笔退款没有质检记录且运费未退，成本暂按损失计；质检报表更新后会重新归类（见 ⑥）" % len(pend), wrap=True)
        _c(ws, r, 5, W._f(sum(x["gross"] for x in pend)), fmt=money)
        r += 1
    for kind, d, op, text, amt in M["attention"]:
        _c(ws, r, 1, kind, wrap=True)
        _c(ws, r, 2, text, wrap=True)
        _c(ws, r, 3, d, fmt="yyyy-mm-dd")
        _c(ws, r, 4, op)
        _c(ws, r, 5, W._f(amt), fmt=money)
        r += 1
    if r == 5:
        _c(ws, r, 1, "（没有需要处理的事项）", color=K.C_GREY)
    ws.freeze_panes = "A5"


# ------------------------------------------------------------------ the file

def write(path, M, sources, built, decimals=2, recalc=True):
    """Write the workbook; returns (path, recalculated?, note)."""
    money = K.money_format(decimals)
    wb = Workbook()
    sheets = collections.OrderedDict()
    for i, name in enumerate(SHEETS):
        sheets[name] = wb.active if i == 0 else wb.create_sheet(name)
    wb.active.title = SHEETS[0]
    sku_rows = _sku(sheets[SHEETS[4]], M, money)
    _readme(sheets[SHEETS[0]], M, sources, built)
    _pl(sheets[SHEETS[1]], M, money, sku_rows)
    _fees(sheets[SHEETS[2]], M, money)
    _cash(sheets[SHEETS[3]], M, money)
    _refunds(sheets[SHEETS[5]], M, money)
    _stock(sheets[SHEETS[6]], M)
    _todo(sheets[SHEETS[7]], M, money)
    W._detail_sales(sheets[SHEETS[8]], M["S"], money, M["store"])
    W._detail_releases(sheets[SHEETS[9]], M["R"], money, M["store"])
    bad = any(not ok and sev == "error" for _n2, ok, _d, sev in M["checks"])
    warn = any(not ok for _n2, ok, _d, _s in M["checks"]) or not M["final"]
    sheets[SHEETS[0]].sheet_properties.tabColor = K.C_RED if bad else (K.C_AMBER if warn else K.C_GREEN)
    tmp = path + ".part.xlsx"
    wb.save(tmp)
    os.replace(tmp, path)
    if not recalc:
        return path, False, "未重算"
    try:
        res = K.recalc(path)
    except Exception as e:                           # noqa: BLE001 — the formulas are right either way
        return path, False, "重算失败：%s" % e
    ok = res[0] if isinstance(res, tuple) else bool(res)
    return path, bool(ok), (res[1] if isinstance(res, tuple) and len(res) > 1 else "")
