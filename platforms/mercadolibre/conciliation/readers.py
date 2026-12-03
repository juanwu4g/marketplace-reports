# -*- coding: utf-8 -*-
"""Read the two Conciliación reports into plain tables (FORMS.md, reports 16, 17).

    read_sales(path)     -> DataFrame, one row per event of the sales report
    read_releases(path)  -> DataFrame, one row per movement of the release report

Columns are found by their header text, wherever the header row is. Amounts are
floats, dates are datetime.date, and the three text-block columns are parsed:

    charges   [(name, amount, postpaid)]: amount signed (a charge +, an
              "Anulación …" of a charge -); postpaid True when the charge is
              billed on the monthly invoice and was not taken from the sale
    iva, isr  the withheld taxes of the row, signed as the report signs them
              (withheld -, given back on a cancellation +)

Nothing is decided here: no row is dropped, no amount is classified.
"""
import collections
import datetime
import re
import warnings

import pandas as pd

KEY_HEADER = "N.º de la operación"

COMMON = collections.OrderedDict([
    ("N.º de la operación", "op"), ("Tipo de operación", "tipo"), ("Estado de la operación", "estado"),
    ("ID del producto", "item"), ("Producto", "title"), ("SKU", "sku"),
    ("Cantidad de productos", "qty"), ("Valor del producto", "valor"),
    ("Descuentos de Mercado Libre | Rebate (-)", "rebate"),
    ("Descuento del vendedor para el comprador (-)", "desc_seller"),
    ("Envío pagado por el comprador (+)", "buyer_ship"),
    ("Beneficios dados por Mercado Libre al comprador", "benefit"),
    ("Retenciones", "withheld"), ("Detalles de impuestos", "tax_text"),
    ("Monto total de cargos (descuento ya aplicado)", "charged"),
    ("Monto total de cargos pospagos", "postpaid"),
    ("Monto neto después de cargos", "net"), ("Detalles de cargos", "charge_text"),
    ("Número del paquete", "pack"), ("Método de envío", "ship_method"),
    ("Período de facturación", "bill_period"), ("Detalles del pago", "pay_text"),
])
SALES = collections.OrderedDict(COMMON)
SALES.update([("Fecha de la operación", "date"), ("Fecha de la venta", "sale_date"),
              ("Monto bruto (=)", "gross"), ("Fecha estimada de liberación", "release_est")])
RELEASES = collections.OrderedDict(COMMON)
RELEASES.update([("Fecha de liberación", "date"), ("N.º de la liberación", "release_no"),
                 ("Fecha de operación", "sale_date"), ("Valor bruto (=)", "gross"),
                 ("Reclamos y devoluciones", "claims"), ("Número de CFDI", "cfdi"),
                 ("Detalles de CFDI", "cfdi_text")])

MONEY = ("qty", "valor", "rebate", "desc_seller", "buyer_ship", "benefit", "withheld", "charged",
         "postpaid", "net", "gross", "claims")
DATES = ("date", "sale_date", "release_est")
TEXT = ("op", "tipo", "estado", "item", "title", "sku", "pack", "ship_method", "bill_period", "release_no", "cfdi")
REQUIRED = ("date", "op", "tipo", "gross", "charged", "postpaid", "net")
# Columns a country may not have: Peru's files carry no withholding and no CFDI
# (seen 2026-12-03). Their absence reads as 0 / "" and is not reported.
OPTIONAL = ("withheld", "tax_text", "rebate", "cfdi", "cfdi_text")
# The same column under another country's heading -> the heading of the maps above.
ALIASES = {
    "Monto bruto (=)": "Valor bruto (=)",              # release report, Peru
    "Número de factura": "Número de CFDI",
    "Detalles de factura": "Detalles de CFDI",
    "Aporte de Mercado Libre en promociones": "Descuentos de Mercado Libre | Rebate (-)",
}
SPACES_RE = re.compile(r"\s+")

BLOCK_RE = re.compile(r"\{([^{}]*)\}")
REVERSAL_RE = re.compile(r"^\s*(anulaci[oó]n|bonificaci[oó]n)\b", re.I)


class ReportFormatError(ValueError):
    """The file is not the report it should be (header not found, columns gone)."""


def amount(text):
    """'$ 1.557,82' / '$ -66,79' / '178.98' / 12.5 -> float (0.0 for nothing)."""
    if text is None:
        return 0.0
    if isinstance(text, (int, float)):
        return 0.0 if text != text else float(text)             # NaN -> 0
    t = str(text).replace("$", "").replace("\xa0", "").replace(" ", "").strip()
    if t in ("", "-", "nan", "None"):
        return 0.0
    if "," in t and "." in t:
        t = t.replace(".", "").replace(",", ".") if t.rfind(",") > t.rfind(".") else t.replace(",", "")
    elif "," in t:
        t = t.replace(",", ".")
    try:
        return float(t)
    except ValueError:
        return 0.0


def blocks(text):
    """'{Cargo 1\\nNombre del cargo : X;\\nMonto neto: $ 1,00;}\\n\\n{Cargo 2 …}' ->
    [OrderedDict(field -> text)]. Lines without a colon (the block's title) are
    kept under "_title"."""
    out = []
    if not isinstance(text, str):
        return out
    for body in BLOCK_RE.findall(text):
        d = collections.OrderedDict()
        for line in body.split("\n"):
            line = line.strip().rstrip(";").strip()
            if not line:
                continue
            if ":" in line:
                k, v = line.split(":", 1)
                d[k.strip()] = v.strip()
            else:
                d.setdefault("_title", line)
        if d:
            out.append(d)
    return out


def charges(text):
    """The charge blocks of a row -> [(name, amount, postpaid)]."""
    out = []
    for b in blocks(text):
        name = b.get("Nombre del cargo") or b.get("_title") or "?"
        sign = -1.0 if REVERSAL_RE.match(name) else 1.0
        out.append((name, sign * amount(b.get("Monto neto")), abs(amount(b.get("Pospago"))) > 0.004))
    return out


def taxes(text):
    """The withholding blocks of a row -> {"iva": x, "isr": y, other types as named}."""
    out = collections.OrderedDict()
    for b in blocks(text):
        kind = (b.get("Tipo") or "?").strip().lower()
        out[kind] = out.get(kind, 0.0) + amount(b.get("Valor"))
    return out


def cfdi(text):
    """The invoice blocks of a row -> [(uuid, series, issued)]."""
    return [(b.get("Folio Fiscal (UUID)", ""), b.get("Serie", ""), b.get("Emisión", "")) for b in blocks(text)]


def date(value):
    """'31/10/2026', '2026-10-20', a datetime -> date; None for nothing."""
    if value is None or value != value:
        return None
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    t = str(value).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.datetime.strptime(t, fmt).date()
        except ValueError:
            pass
    return None


def text(value):
    if value is None or value != value:
        return ""
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    return str(value).strip()


def _table(path, columns):
    with warnings.catch_warnings():                 # the files carry no default style: openpyxl says so every time
        warnings.simplefilter("ignore", UserWarning)
        raw = pd.read_excel(path, header=None, dtype=object)
    head = None
    for i in range(min(len(raw), 12)):
        if KEY_HEADER in [text(v) for v in raw.iloc[i].tolist()]:
            head = i
            break
    if head is None:
        raise ReportFormatError("找不到表头行（没有「%s」这一列）：%s" % (KEY_HEADER, path))
    names = [SPACES_RE.sub(" ", text(v)) for v in raw.iloc[head].tolist()]
    names = [ALIASES[n] if n in ALIASES and ALIASES[n] in columns and ALIASES[n] not in names else n
             for n in names]
    out, missing = collections.OrderedDict(), []
    body = raw.iloc[head + 1:].reset_index(drop=True)
    for header, key in columns.items():
        if header in names:
            out[key] = body.iloc[:, names.index(header)]
        else:
            missing.append((key, header))
            out[key] = pd.Series([None] * len(body))
    gone = [h for k, h in missing if k in REQUIRED]
    if gone:
        raise ReportFormatError("报表缺少必需的列 %s：%s" % ("、".join(gone), path))
    df = pd.DataFrame(out)
    df = df[df["op"].map(text).ne("") | df["tipo"].map(text).ne("")].reset_index(drop=True)
    for c in df.columns:
        if c in MONEY:
            df[c] = df[c].map(amount)
        elif c in DATES:
            df[c] = df[c].map(date)
        elif c in TEXT:
            df[c] = df[c].map(text)
    df["charges"] = df["charge_text"].map(charges)
    tx = df["tax_text"].map(taxes)
    df["iva"] = tx.map(lambda t: t.get("iva", 0.0))
    df["isr"] = tx.map(lambda t: t.get("isr", 0.0))
    df["tax_other"] = tx.map(lambda t: sum(v for k, v in t.items() if k not in ("iva", "isr")))
    df.attrs["missing_columns"] = [h for k, h in missing if k not in OPTIONAL]
    df.attrs["absent_optional"] = [h for k, h in missing if k in OPTIONAL]
    df.attrs["unknown_columns"] = [n for n in names if n and n not in columns]
    return df


def read_sales(path):
    return _table(path, SALES)


def read_releases(path):
    df = _table(path, RELEASES)
    inv = df["cfdi_text"].map(cfdi)
    df["cfdi_uuid"] = inv.map(lambda x: x[0][0] if x else "")
    df["cfdi_series"] = inv.map(lambda x: x[0][1] if x else "")
    return df
