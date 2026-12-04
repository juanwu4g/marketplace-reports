# -*- coding: utf-8 -*-
"""The monthly statement built from the Conciliación reports: refunds and what
they do to the units, the SKU table against the totals, the bill as a check,
the workbook. Synthetic files only."""
import datetime

import pandas as pd
from openpyxl import Workbook, load_workbook

from platforms.mercadolibre.conciliation import readers, statement, statement_book

D = datetime.date
CARGO = "{Cargo %d\nID da tarifa: 1;\nNombre del cargo : %s;\nMonto neto: $ %s;\nPospago: %s;}"
S_HEADS = ["Fecha de la operación", "N.º de la operación", "Tipo de operación", "Estado de la operación",
           "Fecha de la venta", "SKU", "Producto", "Cantidad de productos", "Valor del producto",
           "Descuento del vendedor para el comprador (-)", "Envío pagado por el comprador (+)", "Monto bruto (=)",
           "Retenciones", "Monto total de cargos (descuento ya aplicado)", "Monto total de cargos pospagos",
           "Monto neto después de cargos", "Detalles de cargos"]
R_HEADS = ["Fecha de liberación", "N.º de la liberación", "N.º de la operación", "Tipo de operación",
           "Estado de la operación", "Valor bruto (=)", "Reclamos y devoluciones", "Retenciones",
           "Monto total de cargos (descuento ya aplicado)", "Monto total de cargos pospagos",
           "Monto neto después de cargos", "Número de CFDI"]


def cargos(*items):
    return "\n\n".join(CARGO % (i, n, a, p) for i, (n, a, p) in enumerate(items, 1))


def write(path, sheet, heads, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(["nota"])
    ws.append(["grupo"])
    ws.append(heads)
    for r in rows:
        ws.append(r)
    wb.save(str(path))
    return str(path)


def sale(day, op, sku, qty, valor, disc, gross, charged, text, estado="Pagado", sale_day=None, tipo="Venta", post=0.0):
    return [day, op, tipo, estado, sale_day or day, sku, "Producto " + (sku or ""), qty, valor, disc, 0.0, gross,
            0.0, charged, post, gross - charged, text]


def forms(tmp_path):
    fee = cargos(("Cargo por venta", "100,00", "0"), ("Cargo por envíos de Mercado Libre", "50,00", "0"))
    back_all = cargos(("Anulación del cargo por venta", "100,00", "0"),
                      ("Anulación del cargo por envíos de Mercado Libre", "50,00", "0"))
    back_fee = cargos(("Anulación del cargo por venta", "100,00", "0"))
    rows = [
        sale("05/10/2026", "A1", "A", 2, 1200.0, 200.0, 1000.0, 150.0, fee),
        sale("06/10/2026", "A2", "A", 1, 1000.0, 0.0, 1000.0, 150.0, fee),
        sale("07/10/2026", "A2", "A", 1, 1000.0, 0.0, -1000.0, -150.0, back_all, "Cancelado", "06/10/2026"),   # cancel
        sale("08/10/2026", "B0", "B", 1, 1000.0, 0.0, -1000.0, -100.0, back_fee, "Cancelado", "20/09/2026"),   # back on sale
        sale("09/10/2026", "B1", "B", 1, 1000.0, 0.0, -1000.0, -100.0, back_fee, "Cancelado", "21/09/2026"),   # lost
        sale("10/10/2026", "B2", "B", 1, 1000.0, 0.0, -1000.0, -100.0, back_fee, "Cancelado", "22/09/2026"),   # pending
        sale("11/10/2026", "A1", "A", 2, 1200.0, 200.0, -50.0, 0.0, None, "Parcialmente devuelto", "05/10/2026"),  # partial
        sale("12/10/2026", "Z1", "A", 1, 1000.0, 0.0, 0.0, 0.0, None, "Cancelado"),                              # never paid
        sale("13/10/2026", "RV1", "A", 3, 600.0, 0.0, 600.0, 0.0, None, tipo="Reventa"),
        sale("13/10/2026", "RV2", "A", 1, 200.0, 0.0, 200.0, 0.0, None, "Cancelado", tipo="Reventa"),
        sale("14/10/2026", "AD", None, None, 0.0, 0.0, 0.0, 0.0,
             cargos(("Cargo por campaña de publicidad de Product Ads", "40,00", "40.0")),
             None, tipo="Publicaciones MClicks", post=40.0),
    ]
    s = write(tmp_path / "Reporte_conciliacion_por_ventas_01_10_2026_a_31_10_2026.xlsx", "DAILY_CONCILIATION", S_HEADS, rows)
    rel = [["08/10/2026", "L1", "A1", "Liberación", "Pagado", 1000.0, 0.0, 0.0, 150.0, 0.0, 850.0, None],
           ["03/11/2026", "L2", "RV1", "Liberación", "Pagado", 600.0, 0.0, 0.0, 0.0, 0.0, 600.0, "F1"]]
    r1 = write(tmp_path / "Reporte_conciliacion_por_liberacion_01_10_2026_a_31_10_2026.xlsx", "PAYMENT_RELEASE", R_HEADS, rel[:1])
    r2 = write(tmp_path / "Reporte_conciliacion_por_liberacion_01_11_2026_a_07_11_2026.xlsx", "PAYMENT_RELEASE", R_HEADS, rel[1:])
    return s, [r1, r2]


FACTS = [{"name": "Reporte_Facturacion_MercadoLibre_Oct2026.xlsx", "doc": "FAC", "bill_month": "2026-10",
          "open": False, "first": D(2026, 10, 1), "last": D(2026, 10, 30), "rows": 3, "updated": "2026-11-02"}]


def built(tmp_path, bill=None, facts=None, d0=D(2026, 10, 1), d1=D(2026, 10, 31)):
    s, rels = forms(tmp_path)
    S, _ = statement.stitch([statement.file_range(s) + (readers.read_sales(s),)])
    R, cov = statement.stitch([statement.file_range(p) + (readers.read_releases(p),) for p in rels])
    returns = pd.DataFrame({"Número de orden": ["B0", "B1"],
                            "Resultado de la revisión": [statement.BACK_ON_SALE, "Producto para retirar en centro de distribución"],
                            "Estado del producto": ["-", "Producto dañado"], "Estado del dinero": ["", ""],
                            "fr": [pd.Timestamp("2026-10-09"), pd.Timestamp("2026-10-10")]})
    stock = pd.DataFrame({"sku": ["A", "A", "C"], "title": ["a", "a", "c"], "sellable": [10, 5, 0],
                          "total_u": [10, 6, 0], "sales30_u": [3, 1, 0]})
    return statement.build("T", d0, d1, S, R, cov, returns, stock, "快照", bill, facts)


def test_overlapping_files_give_each_day_once():
    def frame(days):
        return pd.DataFrame({"date": days, "x": range(len(days))})
    month = (D(2026, 10, 1), D(2026, 10, 31), frame([D(2026, 10, 1), D(2026, 10, 30)]))
    week = (D(2026, 10, 26), D(2026, 11, 1), frame([D(2026, 10, 30), D(2026, 11, 1)]))
    out, covered = statement.stitch([week, month])
    assert sorted(out["date"]) == [D(2026, 10, 1), D(2026, 10, 30), D(2026, 11, 1)]
    assert D(2026, 11, 1) in covered and D(2026, 11, 2) not in covered


def test_each_refund_is_classified_and_only_some_give_the_units_back(tmp_path):
    M = built(tmp_path)
    got = dict((x["op"], (x["class"], x["units_back"])) for x in M["refunds"])
    assert got == {"A2": ("cancel", 1), "B0": ("back", 1), "B1": ("lost", 0), "B2": ("pending", 0),
                   "A1": ("partial", 0)}


def test_units_and_money_by_sku_tie_to_the_totals(tmp_path):
    M = built(tmp_path)
    a, b = M["skus"]["A"], M["skus"]["B"]
    assert (a["units"], a["rv_units"], a["units_back"]) == (3, 3, 1)       # the unpaid sale and the cancelled Reventa are no units
    assert (a["sales"], a["refunds"], a["rv_sales"]) == (2000.0, -1050.0, 600.0)
    assert (b["units"], b["refunds"], b["units_back"]) == (0, -3000.0, 1)
    assert M["loose"] == [("ads_product", "广告：Product Ads", 40.0)]
    assert all(ok for n, ok, _d, sev in M["checks"] if sev == "error" and "列齐全" not in n)   # the test files are sparse


def test_cash_progress_follows_the_orders_of_the_month(tmp_path):
    c = built(tmp_path)["cash"]
    assert c["covered_to"] == D(2026, 11, 7)
    assert (c["n_orders"], c["n_paid"], c["n_open"]) == (3, 2, 0)           # A1, A2, RV1; A2 nets to 0: nothing is owed
    assert c["released"] == 1450.0


def test_the_bill_is_a_check_and_never_a_number(tmp_path):
    bill = pd.DataFrame({"charge_date": [D(2026, 10, 5), D(2026, 10, 14), D(2026, 11, 2)],
                         "detalle": ["Cargo por venta", "Cargo por campaña de publicidad de Product Ads", "Cargo por venta"],
                         "amount": [100.0, 45.0, 999.0]})
    M = built(tmp_path, bill, FACTS)
    ads = [l for l in M["fees"] if l["key"] == "ads_product"][0]
    assert (ads["net"], ads["bill"]) == (40.0, 45.0)                         # ours stays 40; the bill's 45 is shown beside it
    bad = [n for n, ok, _d, sev in M["checks"] if not ok]
    assert any("Product Ads" in n for n in bad)
    assert all(sev == "warn" for n, ok, _d, sev in M["checks"] if not ok and "列齐全" not in n)
    assert M["figs"]["postpaid"] == 40.0


def test_stock_adds_the_listings_of_a_sku(tmp_path):
    rows = dict((r["sku"], r) for r in built(tmp_path)["stock"])
    assert (rows["A"]["sellable"], rows["A"]["total"], rows["A"]["period_units"]) == (15.0, 16.0, 6)
    assert "C" not in rows


def test_the_workbook_and_its_cost_formulas(tmp_path):
    M = built(tmp_path)
    M["unit_costs"] = {"A": 100.0}
    path, _done, _note = statement_book.write(str(tmp_path / "out.xlsx"), M, [("销售报表", "s.xlsx", "")], "now", recalc=False)
    wb = load_workbook(path)
    assert wb.sheetnames == statement_book.SHEETS
    ws = wb[statement_book.SHEETS[4]]
    row = [r for r in range(5, 12) if ws.cell(r, 1).value == "A"][0]
    assert ws.cell(row, statement_book.C_UNITS).value == 5 and ws.cell(row, statement_book.C_COST).value == 100.0
    assert ws.cell(row, statement_book.C_COGS).value.startswith("=-")
    pl = wb[statement_book.SHEETS[1]]
    formulas = [c.value for r in pl.iter_rows() for c in r if isinstance(c.value, str) and c.value.startswith("=")]
    assert any(statement_book.SHEETS[4] in f for f in formulas) and not any("np." in f for f in formulas)



def test_final_only_for_a_whole_month_with_a_closed_checked_bill(tmp_path):
    bill = pd.DataFrame({"charge_date": [D(2026, 10, 5)], "detalle": ["Cargo por venta"], "amount": [100.0]})
    assert built(tmp_path, bill, FACTS)["final"] is True
    no_bill = built(tmp_path)
    assert no_bill["final"] is False and "账单" in no_bill["status_reason"]
    assert [sev for _n, ok, _d, sev in no_bill["checks"] if not ok and "账单" in _n] == ["info"]
    still_open = [dict(FACTS[0], open=True, last=D(2026, 10, 20))]
    assert built(tmp_path, bill, still_open)["final"] is False              # an open bill that stops before month end
    week = built(tmp_path, bill, FACTS, D(2026, 10, 5), D(2026, 10, 11))
    assert week["final"] is False and week["has_bill"] is True              # a week inside a closed month: checked, still provisional
    assert week["figs"]["direct_sales"] == 2000.0 and week["label"] == "2026-10-05 至 2026-10-11"


def test_an_open_bill_checks_a_week_it_already_covers():
    open_nov = [{"doc": "FAC", "bill_month": "2026-11", "open": True, "last": D(2026, 11, 11)}]
    assert statement.bill_covers(open_nov, D(2026, 11, 2), D(2026, 11, 8)) is True
    assert statement.bill_covers(open_nov, D(2026, 11, 5), D(2026, 11, 11)) is False     # its last day is half a day
    assert statement.bill_covers(open_nov, D(2026, 11, 9), D(2026, 11, 15)) is False
    assert statement.bill_covers(open_nov, D(2026, 10, 26), D(2026, 11, 1)) is False     # October's bill is not there


def test_the_file_name_carries_the_range():
    from platforms.mercadolibre.conciliation import run_statement
    assert run_statement.file_name("EWTTO_SM", D(2026, 10, 1), D(2026, 10, 31)) == \
        "EWTTO_SM_财务报表_对账基准_2026-10-01_至_2026-10-31.xlsx"
