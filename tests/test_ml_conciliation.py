# -*- coding: utf-8 -*-
"""MercadoLibre Conciliación downloads: date ranges, the report list's rows, the
folders. No browser, no store: page texts are the ones seen live on 2026-12-03."""
import datetime
import os

import pytest

from core import layout
from platforms.mercadolibre.conciliation import page, periods, run_downloads

D = datetime.date


def test_week_is_monday_to_sunday():
    assert periods.week_of("2026-12-03") == (D(2026, 11, 30), D(2026, 12, 6))
    assert periods.week_of(D(2026, 11, 29)) == (D(2026, 11, 23), D(2026, 11, 29))
    assert periods.parse_week("2026-W48") == (D(2026, 11, 23), D(2026, 11, 29))
    assert periods.week_label(D(2026, 11, 23)) == "2026-W48"
    with pytest.raises(periods.PeriodError):
        periods.parse_week("2026-48")


def test_last_closed_week_is_over_on_every_weekday():
    for today in (D(2026, 11, 30), D(2026, 12, 3), D(2026, 12, 6)):      # Monday, Thursday, Sunday
        assert periods.last_closed_week(today) == (D(2026, 11, 23), D(2026, 11, 29))
    assert periods.last_closed_week(D(2026, 12, 7)) == (D(2026, 11, 30), D(2026, 12, 6))


def test_month_to_date_ends_yesterday():
    assert periods.month_to_date(D(2026, 12, 3)) == (D(2026, 12, 1), D(2026, 12, 2))
    assert periods.month_to_date(D(2026, 12, 2)) == (D(2026, 12, 1), D(2026, 12, 1))
    # on the 1st: the whole month that just ended
    assert periods.month_to_date(D(2026, 12, 1)) == (D(2026, 11, 1), D(2026, 11, 30))


def test_a_week_across_a_month_end_is_cut_in_two():
    assert periods.month_slices(D(2026, 11, 30), D(2026, 12, 6)) == [
        (D(2026, 11, 30), D(2026, 11, 30)), (D(2026, 12, 1), D(2026, 12, 6))]
    assert periods.month_slices(D(2026, 11, 23), D(2026, 11, 29)) == [(D(2026, 11, 23), D(2026, 11, 29))]


def test_the_page_limits_are_said_before_a_store_is_opened():
    today = D(2026, 12, 3)
    assert periods.check("2026-11-23", "2026-11-29", today) == (D(2026, 11, 23), D(2026, 11, 29))
    periods.check(D(2026, 11, 2), D(2026, 12, 2), today)                 # 31 days, ends yesterday
    for d0, d1 in ((D(2026, 11, 1), D(2026, 12, 2)),                     # 32 days
                   (D(2026, 12, 1), D(2026, 12, 3)),                     # today is not over
                   (D(2026, 12, 2), D(2026, 12, 1))):
        with pytest.raises(periods.PeriodError):
            periods.check(d0, d1, today)


def test_range_folders_are_never_taken_for_monthly_runs(tmp_path):
    name = periods.folder_name(D(2026, 11, 23), D(2026, 11, 29))
    assert name == "p20261123-20261129" and periods.parse_folder(name) == (D(2026, 11, 23), D(2026, 11, 29))
    assert periods.parse_folder("20261123_010203_m202611") is None
    # legacy-shaped tree: <base>/<store>/<run>/ and the conciliation folder beside the runs
    base = tmp_path / "downloads"
    (base / "S1" / "20261203_010203_m202611").mkdir(parents=True)
    (base / "S1" / layout.CONCILIATION / name).mkdir(parents=True)
    assert [n for n, _ in layout.run_folders("S1", base=str(base))] == ["20261203_010203_m202611"]
    assert not layout.CONCILIATION.startswith("20") and not name.startswith("20")


def test_rows_of_the_report_list():
    cells = [
        ["23/nov/2026 a 29/nov/2026", "Por venta", "GENERANDO REPORTE", "3/dic/2026", "Descargar"],
        ["1/oct/2026 a 31/oct/2026", "Por liberación de dinero", "DISPONIBLE", "11/nov/2026", "Descargar"],
        ["1/set/2026 a 30/set/2026", "Por operación", "DISPONIBLE", "19/nov/2026", "Descargar"],     # Peru
        ["No tienes reportes"],
    ]
    rows = page.parse_rows(cells)
    assert [(r["index"], r["kind"], r["state"]) for r in rows] == [
        (0, periods.BY_SALE, page.PENDING), (1, periods.BY_RELEASE, page.READY), (2, periods.BY_SALE, page.READY)]
    assert (rows[0]["d0"], rows[0]["d1"]) == (D(2026, 11, 23), D(2026, 11, 29))
    assert (rows[2]["d0"], rows[2]["d1"]) == (D(2026, 9, 1), D(2026, 9, 30))
    assert page.state_of("ERROR") == "ERROR"                               # unknown states are kept as said
    assert page.parse_period("1/xyz/2026 a 2/xyz/2026") is None


def test_chile_writes_its_list_dates_in_portuguese():
    got = page.parse_rows([["1/dez/2026 a 2/dez/2026", "Por operación", "GENERANDO REPORTE", "3/dez/2026", "Descargar"]])
    assert [(r["d0"], r["d1"], r["kind"], r["state"]) for r in got] == [
        (datetime.date(2026, 12, 1), datetime.date(2026, 12, 2), periods.BY_SALE, page.PENDING)]


def test_a_store_meli_has_not_prepared_is_said_at_once_not_waited_for(monkeypatch):
    class D(object):
        def set_script_timeout(self, s):
            pass

        def execute_async_script(self, src, path):
            return self.answer
    d = D()
    d.answer = {"availableToUseExperience": True, "isProcessed": False, "dataStartDate": None}
    assert page.store_prepared(d) is False
    d.answer = {"isProcessed": True}
    assert page.store_prepared(d) is True
    d.answer = None                                   # the page did not say: carry on as before
    assert page.store_prepared(d) is True
    d.answer = {"isProcessed": False}
    monkeypatch.setattr(page, "open_list", lambda *a, **k: None)
    monkeypatch.setattr(page, "find", lambda *a, **k: (1, {"state": page.PENDING, "created": ""}))
    monkeypatch.setattr(page, "wait_ready", lambda *a, **k: pytest.fail("must not wait"))
    with pytest.raises(page.PageError) as e:
        page.fetch(d, "https://x", "out", periods.BY_SALE, datetime.date(2026, 11, 23), datetime.date(2026, 11, 29))
    assert "排队" in str(e.value)


def test_date_picker_value_has_no_leading_zeros():
    assert page.picker_value(D(2026, 11, 23), D(2026, 11, 29)) == "23-11-2026:29-11-2026"
    assert page.picker_value(D(2026, 12, 1), D(2026, 12, 2)) == "1-12-2026:2-12-2026"


def test_an_error_page_saved_as_xlsx_is_not_a_workbook(tmp_path):
    good, bad = tmp_path / "a.xlsx", tmp_path / "b.xlsx"
    good.write_bytes(b"PK\x03\x04rest")
    bad.write_bytes(b'<?xml version="1.0"?><Error><Code>RequestHeaderSectionTooLarge</Code></Error>')
    assert page.is_workbook(str(good)) and not page.is_workbook(str(bad))
    assert not page.is_workbook(str(tmp_path / "missing.xlsx"))


def _args(*argv):
    return run_downloads.parse_args(["--stores", "S1"] + list(argv))


def test_ranges_of_a_run():
    today = D(2026, 12, 3)
    assert run_downloads.ranges_for(_args(), today) == [("2026-W48", D(2026, 11, 23), D(2026, 11, 29))]
    assert run_downloads.ranges_for(_args("--mtd"), today) == [
        ("2026-W48", D(2026, 11, 23), D(2026, 11, 29)), ("月初至今", D(2026, 12, 1), D(2026, 12, 2))]
    assert run_downloads.ranges_for(_args("--mtd", "--no-week"), today) == [("月初至今", D(2026, 12, 1), D(2026, 12, 2))]
    assert run_downloads.ranges_for(_args("--from", "2026-11-01", "--to", "2026-11-30"), today) == [
        ("自定义", D(2026, 11, 1), D(2026, 11, 30))]
    with pytest.raises(periods.PeriodError):
        run_downloads.ranges_for(_args("--week", "2026-W49"), today)       # that week is not over
    with pytest.raises(periods.PeriodError):
        run_downloads.ranges_for(_args("--from", "2026-11-01"), today)


def test_a_file_is_kept_only_when_meta_names_a_real_workbook(tmp_path):
    folder = str(tmp_path)
    assert run_downloads.have(folder, periods.BY_SALE) is None
    (tmp_path / "r.xlsx").write_bytes(b"PK\x03\x04")
    run_downloads.write_meta(folder, {"files": {periods.BY_SALE: {"file": "r.xlsx"}}})
    assert run_downloads.have(folder, periods.BY_SALE) == "r.xlsx"
    assert run_downloads.have(folder, periods.BY_RELEASE) is None
    (tmp_path / "r.xlsx").write_bytes(b"<Error/>")
    assert run_downloads.have(folder, periods.BY_SALE) is None
    assert not os.path.exists(os.path.join(folder, run_downloads.META + ".part"))


def test_exit_code():
    ok = {"store": "A", "errors": [], "items": [{"status": "downloaded"}, {"status": "kept"}]}
    bad = {"store": "B", "errors": ["x"], "items": [{"status": "failed"}]}
    assert run_downloads.exit_code([ok]) == 0 and run_downloads.exit_code([ok, bad]) == 1
    assert run_downloads.exit_code([ok, {"store": "C", "errors": ["no"], "items": [], "not_allowed": True}]) == 3


# ------------------------------------------------------------------ reading and the workbook
# Synthetic files in the layout seen live: a note row, a group row, the header row.

from openpyxl import Workbook, load_workbook                                      # noqa: E402

from platforms.mercadolibre.conciliation import model, readers, run_reports, workbook   # noqa: E402

CARGO = "{Cargo %d\nID da tarifa: 1;\nNombre del cargo : %s;\nMonto bruto: $ %s;\nDescuento aplicado: $ 0,00;\nMonto neto: $ %s;\nPospago: %s;}"
TAX = "{Retención 1\nTipo: iva;\nValor: $ %s;}\n\n{Retención 2\nTipo: isr;\nValor: $ %s;}"


def _cargos(*items):
    return "\n\n".join(CARGO % (i, n, a, a, p) for i, (n, a, p) in enumerate(items, 1))


def _write(path, sheet, headers, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(["Este reporte consolida los datos detallados"])
    ws.append(["Operación"])
    ws.append(headers)
    for r in rows:
        ws.append([r.get(h) for h in headers] if isinstance(r, dict) else list(r))
    wb.save(str(path))
    return str(path)


def make_sales(path):
    H = list(readers.SALES)
    def row(date, op, tipo, estado=None, sale=None, gross=0.0, wh=0.0, charged=0.0, post=0.0, cargos=None, tax=None,
            qty=None, sku=None):
        return {"Fecha de la operación": date, "N.º de la operación": op, "Tipo de operación": tipo,
                "Estado de la operación": estado, "Fecha de la venta": sale, "SKU": sku, "Cantidad de productos": qty,
                "Monto bruto (=)": gross, "Retenciones": wh, "Monto total de cargos (descuento ya aplicado)": charged,
                "Monto total de cargos pospagos": post, "Monto neto después de cargos": gross + wh - charged,
                "Detalles de cargos": cargos, "Detalles de impuestos": tax}
    rows = [
        # a direct sale: 1,000 - tax 90 - commission 150 - shipping 50 = 710
        row("30/11/2026", "S1", "Venta", "Pagado", "30/11/2026", 1000.0, -90.0, 200.0, qty=1, sku="A",
            cargos=_cargos(("Cargo por venta", "150,00", "0"), ("Cargo por envíos de Mercado Libre", "50,00", "0")),
            tax=TAX % ("-70,00", "-20,00")),
        # an October sale cancelled in this range: everything comes back
        row("01/12/2026", "S0", "Venta", "Cancelado", "20/10/2026", -500.0, 45.0, -100.0, qty=1, sku="A",
            cargos=_cargos(("Anulación del cargo por venta", "100,00", "0")), tax=TAX % ("35,00", "10,00")),
        # a sale with an affiliate charge billed later
        row("02/12/2026", "S2", "Venta", "Pagado", "02/12/2026", 400.0, -36.0, 60.0, post=8.0, qty=2, sku="B",
            cargos=_cargos(("Cargo por venta", "60,00", "0"), ("Cargo por venta con afiliados", "8,00", "8.0")),
            tax=TAX % ("-28,00", "-8,00")),
        row("01/12/2026", "R1", "Reventa", "Pagado", "01/12/2026", 300.0, qty=1, sku="A"),
        row("01/12/2026", "R2", "Reventa", "Cancelado", "01/12/2026", 120.0, qty=1, sku="B"),
        row("02/12/2026", "AD1", "Publicaciones MClicks", post=25.5,
            cargos=_cargos(("Cargo por campaña de publicidad de Product Ads", "25,50", "25.5"))),
        row("02/12/2026", "ST1", "Almacenamiento Full", post=4.5,
            cargos=_cargos(("Cargo por servicio de almacenamiento Full", "4,50", "4.5"))),
        row("02/12/2026", "NEW1", "Algo nuevo", post=1.0, cargos=_cargos(("Cargo por algo nuevo", "1,00", "1.0"))),
        row("02/12/2026", "PAY1", "Pago de facturas", post=-77.0),
    ]
    return _write(path, "DAILY_CONCILIATION", H, rows)


def make_releases(path):
    H = list(readers.RELEASES)
    def row(date, no, tipo, op=None, estado=None, sale=None, gross=0.0, claims=0.0, wh=0.0, charged=0.0, net=None,
            cfdi=None):
        return {"Fecha de liberación": date, "N.º de la liberación": no, "Tipo de operación": tipo,
                "N.º de la operación": op, "Estado de la operación": estado, "Fecha de operación": sale,
                "Valor bruto (=)": gross, "Reclamos y devoluciones": claims, "Retenciones": wh,
                "Monto total de cargos (descuento ya aplicado)": charged, "Monto total de cargos pospagos": 0.0,
                "Monto neto después de cargos": gross + wh - charged if net is None else net,
                "Número de CFDI": cfdi,
                "Detalles de CFDI": "{Factura 1\nEmisión: 01/12/2026;\nFolio Fiscal (UUID): ABC-1;\nSerie: FSMI;}" if cfdi else None}
    rows = [
        row("30/11/2026", "L1", "Liberación", "S1", "Pagado", "2026-11-28", 1000.0, wh=-90.0, charged=200.0),
        row("01/12/2026", "L2", "Liberación", "R1", "Pagado", "2026-12-01", 300.0, cfdi=24),
        row("01/12/2026", "L3", "Bonificación de liberación", "S0", "Cancelado", "2026-10-20", -500.0, net=-355.0),
        row("02/12/2026", "L4", "Retiro", net=-600.0),
        row("02/12/2026", "L5", "Transferencia entre cuentas", net=250.0),
        row("02/12/2026", "L6", "Pago de facturas", net=-77.0),
        row("02/12/2026", "L7", "Movimiento raro", net=-3.0),
    ]
    return _write(path, "PAYMENT_RELEASE", H, rows)


def test_detail_blocks_are_parsed_with_their_signs():
    assert readers.amount("$ 1.557,82") == 1557.82 and readers.amount("$ -66,79") == -66.79
    assert readers.amount("178.98") == 178.98 and readers.amount(None) == 0.0 and readers.amount("1,234.50") == 1234.5
    cs = readers.charges(_cargos(("Cargo por venta", "557,82", "0"), ("Anulación del cargo por venta", "100,00", "0"),
                                 ("Cargo por venta con afiliados", "8,00", "8.0")))
    assert cs == [("Cargo por venta", 557.82, False), ("Anulación del cargo por venta", -100.0, False),
                  ("Cargo por venta con afiliados", 8.0, True)]
    assert readers.taxes(TAX % ("-70,00", "-20,00")) == {"iva": -70.0, "isr": -20.0}
    assert readers.charges(None) == [] and readers.taxes(float("nan")) == {}
    assert model.charge_group("Anulación del cargo por venta con afiliados")[0] == "affiliate"
    assert model.charge_group("Cargo por venta")[0] == "commission"
    assert model.charge_group("Cargo por algo nuevo") == ("other:Cargo por algo nuevo", "Cargo por algo nuevo")


def test_a_country_without_withholding_and_with_other_headings_reads(tmp_path):
    """Peru (2026-12-03): no Retenciones, no CFDI, plain numbers, "Monto bruto (=)"
    in the release report, a doubled space in a heading, ads as their own rows."""
    cargo = "{Cargo 1\nID da tarifa: 1;\nNombre del cargo: Cargo por venta;\nMonto neto: 16,99;\nPospago: 0;}"
    ad = ("{Cargo 1\nID da tarifa: 2;\nNombre del cargo: Cargo por campaña de publicidad de Product Ads;\n"
          "Monto neto: 30,88;\nPospago: 30.88;}")
    sales = str(tmp_path / "s.xlsx")
    _write(sales, "DAILY_CONCILIATION",
           ["Fecha de la operación", "N.º de la operación", "Tipo de operación", "Estado de la operación",
            "Monto bruto (=)", "Monto total de cargos (descuento ya aplicado)", "Monto total de cargos pospagos",
            "Monto neto después de cargos", "Detalles de cargos"],
           [["24/11/2026", "2000019745717562", "Venta", "Pagado", 141.55, 16.99, 0, 124.56, cargo],
            ["23/11/2026", "76268077282", "Publicaciones MClicks", None, 0, 0, 30.88, 0, ad]])
    rel = str(tmp_path / "r.xlsx")
    _write(rel, "PAYMENT_RELEASE",
           ["Fecha de liberación", "N.º de la operación", "Tipo de operación", "Monto bruto (=)",
            "Envío pagado por el comprador  (+)", "Reclamos y devoluciones",
            "Monto total de cargos (descuento ya aplicado)", "Monto total de cargos pospagos",
            "Monto neto después de cargos", "Número de factura", "Detalles de factura"],
           [["26/11/2026", "2000019745717562", "Liberación", 141.55, 0, 0, 16.99, 0, 124.56, None, None]])
    S, R = readers.read_sales(sales), readers.read_releases(rel)
    assert "Retenciones" not in S.attrs["missing_columns"] and "Retenciones" in S.attrs["absent_optional"]
    assert "Número de CFDI" not in R.attrs["missing_columns"]
    M = model.build(S, R, "2026-11-23", "2026-11-29")
    f = M["total"]["sales"]
    assert (f["direct_sales"], f["withheld"], f["charged"], f["postpaid"]) == (141.55, 0.0, 16.99, 30.88)
    assert [k for k, _zh, _a in f["postpaid_lines"]] == ["ads_product"]
    assert abs(M["total"]["releases"]["release_gross"] - 141.55) < 1e-9
    assert all(ok for _n, ok, _d in M["checks"][:5])


def test_a_file_that_is_not_the_report_is_refused(tmp_path):
    p = _write(tmp_path / "x.xlsx", "X", ["a", "b"], [{"a": 1, "b": 2}])
    with pytest.raises(readers.ReportFormatError):
        readers.read_sales(p)


@pytest.fixture
def week(tmp_path):
    S = readers.read_sales(make_sales(tmp_path / "s.xlsx"))
    R = readers.read_releases(make_releases(tmp_path / "r.xlsx"))
    return model.build(S, R, "2026-11-30", "2026-12-06")


def test_sales_figures_follow_the_stated_rules(week):
    s = week["total"]["sales"]
    assert (s["direct_sales"], s["direct_reversals"], s["direct_net"]) == (1400.0, -500.0, 900.0)
    assert (s["n_direct_sales"], s["n_direct_reversals"]) == (2, 1)
    # a cancelled Reventa row is not revenue, and is said
    assert (s["reventa_sales"], s["n_reventa"], s["reventa_cancelled"], s["n_reventa_cancelled"]) == (300.0, 1, 120.0, 1)
    assert s["sales_net"] == 1200.0
    assert (s["iva"], s["isr"], s["withheld"]) == (-63.0, -18.0, -81.0)
    assert dict((k, a) for k, _z, a in s["charged_lines"]) == {"commission": 110.0, "shipping": 50.0}
    assert s["charged"] == 160.0 and s["released_net"] == pytest.approx(1200.0 - 81.0 - 160.0)
    # the bill payment is cash, not an expense
    assert dict((k, a) for k, _z, a in s["postpaid_lines"]) == {
        "affiliate": 8.0, "ads_product": 25.5, "full_storage": 4.5, "other:Cargo por algo nuevo": 1.0}
    assert s["postpaid"] == 39.0 and s["bill_payments"] == -77.0
    assert s["result"] == pytest.approx(959.0 - 39.0)
    assert all(ok for _n, ok, _d in week["checks"][:4])


def test_a_week_across_a_month_end_has_both_months(week):
    assert [(x["d0"], x["d1"]) for x in week["slices"]] == [(D(2026, 11, 30), D(2026, 11, 30)), (D(2026, 12, 1), D(2026, 12, 6))]
    nov, dec = (x["sales"] for x in week["slices"])
    assert nov["direct_sales"] == 1000.0 and dec["direct_sales"] == 400.0
    for key in ("sales_net", "withheld", "charged", "postpaid", "result"):
        assert nov[key] + dec[key] == pytest.approx(week["total"]["sales"][key]), key
    assert [c[0] for c in workbook.store_columns(week)][-1] == "合计" and len(workbook.store_columns(week)) == 3


def test_release_figures(week):
    r = week["total"]["releases"]
    assert (r["release"], r["release_reventa"], r["release_direct"], r["n_release_reventa"]) == (1010.0, 300.0, 710.0, 1)
    assert (r["clawback"], r["withdrawal"], r["transfer"], r["bill_payment"]) == (-355.0, -600.0, 250.0, -77.0)
    assert r["other_lines"] == [("Movimiento raro", -3.0)]
    assert r["balance_change"] == pytest.approx(1010.0 - 355.0 - 600.0 + 250.0 - 77.0 - 3.0)
    # an unknown movement fails its check, so it cannot pass unseen
    assert [ok for n, ok, _d in week["checks"] if "资金变动类型" in n] == [False]


def test_rows_to_look_at(week):
    kinds = [a[0] for a in week["attention"]]
    assert "以前期间的销售在本期取消/退款" in kinds and "Reventa 已取消（未计入销售额）" in kinds
    assert "没见过的费用名称（按原文列示）" in kinds and "没见过的资金变动类型（按原文列示）" in kinds


def test_days_add_up_to_the_range(week):
    assert [d for d, _s, _r in week["daily"]] == [D(2026, 11, 30) + datetime.timedelta(days=i) for i in range(7)]
    assert sum(s["result"] for _d, s, _r in week["daily"]) == pytest.approx(week["total"]["sales"]["result"])
    assert sum(r["balance_change"] for _d, _s, r in week["daily"]) == pytest.approx(week["total"]["releases"]["balance_change"])


def test_rows_outside_the_range_are_left_out(tmp_path):
    S = readers.read_sales(make_sales(tmp_path / "s.xlsx"))
    R = readers.read_releases(make_releases(tmp_path / "r.xlsx"))
    m = model.build(S, R, "2026-12-01", "2026-12-02")
    assert m["total"]["sales"]["direct_sales"] == 400.0 and m["outside"] == (1, 1)


def test_the_workbook(week, tmp_path):
    path = str(tmp_path / run_reports.file_name("S1", week["d0"], week["d1"]))
    workbook.write(path, "对账报表 — S1", "S1", week, workbook.store_columns(week), [("S1", periods.BY_SALE, "s.xlsx", "")],
                   [("S1", c) for c in week["checks"]], [("S1", a) for a in week["attention"]], "2026-12-07 09:00")
    assert os.path.basename(path) == "S1_对账_2026-11-30_2026-12-06.xlsx" and not os.path.exists(path + ".part")
    wb = load_workbook(path)
    assert wb.sheetnames == workbook.SHEETS
    ws = wb["销售汇总"]
    rows = dict((str(r[0]).strip(), r[1:]) for r in ws.iter_rows(min_row=5, values_only=True) if r[0])
    assert rows["直接销售净额"] == (1000.0, -100.0, 900.0)
    assert rows["销售佣金"] == (-150.0, 40.0, -110.0)                        # expenses are shown negative
    assert rows["扣除全部费用后的结余"][-1] == 920.0
    assert rows["Cargo por algo nuevo"][-1] == -1.0                         # an unknown charge keeps its own name
    rel = dict((str(r[0]).strip(), r[1:]) for r in wb["回款汇总"].iter_rows(min_row=5, values_only=True) if r[0])
    assert rel["账户余额变动合计"][-1] == 225.0 and rel["其他：Movimiento raro"][-1] == -3.0
    assert wb["销售明细"].max_row == 4 + 9 and wb["回款明细"].max_row == 4 + 7
    assert wb["说明"].sheet_properties.tabColor.rgb.endswith(workbook.K.C_RED)   # the unknown movement fails a check
    # no formula anywhere: the file needs no recalculation
    assert not any(isinstance(c.value, str) and c.value.startswith("=") for s in wb for r in s.iter_rows() for c in r)


def test_folder_labels_and_file_names():
    assert run_reports.label_of("2026-W48", D(2026, 11, 23), D(2026, 11, 29)) == "2026-W48"
    assert run_reports.label_of("月初至今", D(2026, 12, 1), D(2026, 12, 2)) == "2026-12_月初至今"
    assert run_reports.label_of("自定义", D(2026, 11, 1), D(2026, 11, 30)) == "2026-11_整月"
    assert run_reports.label_of("自定义", D(2026, 11, 1), D(2026, 11, 20)) == "2026-11-01_2026-11-20"
    assert run_reports.decimals_of("cl") == 0 and run_reports.decimals_of("mx") == 2


# ------------------------------------------------------------------ the weekly command

from platforms.mercadolibre.conciliation import run_weekly                          # noqa: E402


def test_weekly_run_downloads_then_builds_for_the_same_stores_and_ranges():
    a = run_weekly.parse_args(["--region", "MX", "--stores", "S1", "S2"])
    (w1, c1), (w2, c2) = run_weekly.commands(a, ["S1", "S2"])
    assert (w1, w2) == ("下载", "出表")
    assert c1[2:] == ["-m", "platforms.mercadolibre.conciliation.run_downloads", "--stores", "S1", "S2", "--mtd"]
    assert c2[2:] == ["-m", "platforms.mercadolibre.conciliation.run_reports", "--stores", "S1", "S2", "--mtd"]
    a = run_weekly.parse_args(["--region", "MX", "--week", "2026-W48", "--no-mtd", "--reports-only"])
    assert [(w, c[4:]) for w, c in run_weekly.commands(a, ["S1"])] == [("出表", ["--stores", "S1", "--week", "2026-W48"])]


def test_month_close_takes_the_whole_month_and_nothing_else():
    a = run_weekly.parse_args(["--region", "MX", "--month", "last", "--reports-only"])
    month = run_weekly.close_month(a, D(2026, 12, 4))
    assert month == (D(2026, 11, 1), D(2026, 11, 30))
    assert [c[4:] for _w, c in run_weekly.commands(a, ["S1"], month)] == [
        ["--stores", "S1", "--from", "2026-11-01", "--to", "2026-11-30"]]
    a = run_weekly.parse_args(["--region", "MX", "--month", "2026-12"])
    assert run_weekly.close_month(a, D(2027, 1, 3)) == (D(2026, 12, 1), D(2026, 12, 31))
    assert run_weekly.close_month(run_weekly.parse_args(["--region", "MX"]), D(2026, 12, 4)) is None


def test_weekly_cmd_is_ascii_and_at_the_root():
    from core import paths
    raw = open(os.path.join(paths.ROOT, "run_weekly.cmd"), "rb").read()
    assert all(b < 128 for b in raw) and b"run_weekly.py %*" in raw
