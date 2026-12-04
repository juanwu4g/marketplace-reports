# -*- coding: utf-8 -*-
"""Build the monthly statement from the Conciliación reports (对账基准财务报表).

    python -m platforms.mercadolibre.conciliation.run_statement --store EWTTO_SM --month 2026-10 \\
        --sales <by-sale file> [...] --releases <by-release file> [...] \\
        [--aux <monthly download folder> ...] --out-dir <folder>

--sales / --releases   the Conciliación files. The sales files must cover the
                       month; give release files for the month AND the weeks
                       after it, so that ④ can say what has been paid since.
--aux                  monthly download folders, newest first. Read for three
                       things only: the returns inspection report, the Full
                       stock snapshot, and the month's bill (as a check). A
                       file that cannot be read is skipped for the next folder.

Opens no store. Exit codes: 0 written, 1 written with a failed check, 4 input.
"""
import argparse
import datetime
import glob
import os
import sys

import pandas as pd

from core import console  # noqa: F401  中文输出编码保护
from core import sku_costs as SC
from platforms.mercadolibre import meli_site
from platforms.mercadolibre.bill_report import readers as bill_readers
from platforms.mercadolibre.conciliation import periods, readers, statement, statement_book
from platforms.mercadolibre.report import loading, site as report_site

NAME = "对账基准"


def parse_args(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--store", required=True)
    ap.add_argument("--month", required=True, help="YYYY-MM")
    ap.add_argument("--site", default="mx", help="mx / cl / pe")
    ap.add_argument("--sales", nargs="+", required=True)
    ap.add_argument("--releases", nargs="+", required=True)
    ap.add_argument("--aux", nargs="*", default=[])
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--no-recalc", action="store_true")
    return ap.parse_args(argv)


def file_name(store, month):
    return "%s_%s_%s.xlsx" % (store, month, NAME)


def read_forms(paths, read):
    frames = [statement.file_range(p) + (read(p),) for p in paths]
    table, covered = statement.stitch(frames)
    return table, covered


def first_readable(folders, load, ok):
    """The first folder whose file reads: (folder, result) or (None, None);
    `skipped` lists the files that were there but could not be read."""
    skipped = []
    for folder in folders:
        errors = []
        res = load(folder, errors)
        if ok(res):
            return folder, res, skipped
        skipped += [e[0] for e in errors]
    return None, None, skipped


def read_bill(folders, d0, d1):
    """The bill rows whose charge date is in the month, from the first folder
    that has them: (frame, facts)."""
    for folder in folders:
        frames, facts = [], []
        for p in sorted(glob.glob(os.path.join(folder, "Reporte_Facturacion*.xlsx")) +
                        glob.glob(os.path.join(folder, "Reporte_Notas_Credito*.xlsx"))):
            try:
                df, fact = bill_readers.read_invoice(p)
            except Exception:                       # noqa: BLE001 — an unreadable bill is no bill
                continue
            if fact["first"] and fact["last"] and fact["first"] <= d1 and fact["last"] >= d0:
                frames.append(df)
                facts.append(fact)
        if frames:
            return pd.concat(frames, ignore_index=True), facts
    return None, []


def unit_costs(site_code, month, skus):
    """{sku: unit cost} from the configured cost table; {} when there is none."""
    try:
        table = SC.load_configured()
        if table is None:
            return {}
        cur = meli_site.get(site_code)["currency"]
        items = [SC.Item(k, v["title"], v["units"] + v["rv_units"], v["units_back"], v["sales"] + v["rv_sales"])
                 for k, v in skus.items()]
        res = SC.apply(table, "ML", site_code.upper(), cur, month, items)
        out = {}
        for k in skus:
            line = res.line(k)
            if line is not None and line.unit_cost is not None:
                out[k] = line.unit_cost
        return out
    except Exception as e:                           # noqa: BLE001 — the workbook has the entry column either way
        print("  [提醒] 成本表没有带入：%s" % e)
        return {}


def main(argv=None):
    a = parse_args(argv)
    d0, d1 = statement.month_bounds(a.month)
    report_site.set_site(a.site)
    S, s_cov = read_forms(a.sales, readers.read_sales)
    R, r_cov = read_forms(a.releases, readers.read_releases)
    days = set(d0 + datetime.timedelta(days=i) for i in range((d1 - d0).days + 1))
    notes = []
    if days - s_cov:
        print("销售报表没有覆盖整个月：缺 %d 天（%s 起）" % (len(days - s_cov), min(days - s_cov)))
        return 4
    if days - r_cov:
        notes.append("回款报表没有覆盖整个月：缺 %d 天（%s 起），④ 的本月余额变动不完整" % (len(days - r_cov), min(days - r_cov)))

    sources = [("销售报表（按销售）", os.path.basename(p), "") for p in a.sales]
    sources += [("回款报表（按回款）", os.path.basename(p), "") for p in a.releases]

    folder, res, skipped = first_readable(a.aux, loading.load_returns, lambda r: r[0] is not None and len(r[1]))
    returns, returns_note = (res[1] if res else None), ""
    if res:
        last = res[1]["fr"].max()
        returns_note = "质检报表 %s，质检日最晚到 %s" % (os.path.basename(res[0]),
                                               last.date() if last == last else "?")
        sources.append(("退货质检报表", os.path.basename(res[0]), "只用来判断退回的货能否再售"))
    else:
        notes.append("没有可读的退货质检报表：退款只能按运费是否退回来归类（⑥）")
    if skipped:
        notes.append("这些文件下载下来不是有效的表格，已跳过：%s" % "、".join(sorted(set(skipped))))

    folder, res, skipped2 = first_readable(a.aux, loading.load_stock, lambda r: r[0] is not None and len(r[2]))
    stock, stock_note = (res[2] if res else None), ""
    if res:
        stock_note = "%s；%s" % (os.path.basename(res[0]), res[1] or "快照时间未知")
        sources.append(("Full 仓库存快照", os.path.basename(res[0]), res[1] or ""))
    else:
        stock_note = "没有可读的库存报表"
        notes.append("没有可读的 Full 仓库存报表：⑦ 为空")
    extra = sorted(set(skipped2) - set(skipped))
    if extra:
        notes.append("这些文件下载下来不是有效的表格，已跳过：%s" % "、".join(extra))

    bill, facts = read_bill(a.aux, d0, d1)
    for f in facts:
        sources.append(("月度账单（只用于核对）", f["name"], "%d 行，更新于 %s" % (f["rows"], f["updated"] or "?")))

    M = statement.build(a.store, a.month, S, R, r_cov, returns, stock, stock_note, bill, facts,
                        returns_note=returns_note)
    M["unit_costs"] = unit_costs(a.site, a.month, M["skus"])
    M["notes"] = notes
    os.makedirs(a.out_dir, exist_ok=True)
    path = os.path.join(a.out_dir, file_name(a.store, a.month))
    built = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    decimals = 0 if meli_site.get(a.site)["currency"] == "CLP" else 2
    _p, done, note = statement_book.write(path, M, sources, built, decimals, recalc=not a.no_recalc)
    print("%s（%s，%s）" % (path, periods.describe(d0, d1), "已重算" if done else note))
    bad = [c for c in M["checks"] if not c[1]]
    for name, _ok, detail, sev in bad:
        print("  [%s] %s：%s" % ("未通过" if sev == "error" else "有差异", name, detail))
    for n in notes:
        print("  [数据缺口] %s" % n)
    return 1 if any(c[3] == "error" for c in bad) else 0


if __name__ == "__main__":
    sys.exit(main())
