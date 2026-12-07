# -*- coding: utf-8 -*-
"""The month close of the Conciliación statement as a part of the monthly run.

core/run_monthly.py calls `plan` after a MercadoLibre country's monthly reports
are written (its conciliation_hook): the whole month's two Conciliación reports
are downloaded for the stores of the run, and the statement is built from them
(the same children the weekly run uses, run_weekly.commands). The monthly
download has just fetched the month's bill, which is what makes the statement
final once the bill is closed.

A run that only builds reports (--step report) opens no store here either: the
statement is rebuilt for the stores whose whole-month files are already on disk.
"""
import argparse

from core import markets
from platforms.mercadolibre import meli_site
from platforms.mercadolibre.conciliation import periods, run_downloads, run_reports, statement

DOWNLOAD, REPORT = "conciliation_download", "conciliation_report"      # the step names in the run's summary
CHILD = {DOWNLOAD: "download", REPORT: "report"}                       # how the log classifies their lines
MINUTES_PER_STORE = 15                                                 # the download's time limit, per store


def applies(unit):
    """Only MercadoLibre has the Conciliación reports."""
    return markets.unit_platform(unit) == markets.DEFAULT_PLATFORM and markets.SEP not in str(unit)


def stores_with_files(stores, d0, d1):
    out = []
    for s in stores:
        try:
            run_reports.form_files(s, d0, d1)
        except LookupError:
            continue
        out.append(s)
    return out


def plan(unit, month, stores, step, out_dir=None, today=None):
    """What the monthly run adds for one country: {"skip": reason} or
    {"d0", "d1", "stores", "commands": [(step name, label, argv)], "minutes"}."""
    if not applies(unit):
        return {"skip": "只有美客多有对账报表"}
    if step not in ("both", "report"):
        return {"skip": "这一轮不出报表"}
    site = unit.lower()
    d0, d1 = statement.month_bounds(month)
    try:
        periods.check(d0, d1, today or run_downloads.site_today(site))
    except periods.PeriodError as e:
        return {"skip": "%s 在%s还没过完，整月的对账报表还取不了（%s）" % (month, meli_site.get(site)["name"], e)}
    names = list(stores)
    download = step == "both"
    if not download:
        names = stores_with_files(names, d0, d1)
        if not names:
            return {"skip": "这些店还没有 %s 整月的对账报表文件（下载并出报表时会取）" % month}
    from platforms.mercadolibre.conciliation import run_weekly
    a = argparse.Namespace(week=None, no_mtd=True, reports_only=not download, no_restart=False, out_dir=None)
    cmds = []
    for what, argv in run_weekly.commands(a, names, (d0, d1)):
        key = DOWNLOAD if what == "下载" else REPORT
        if key == REPORT and out_dir:
            argv = argv + ["--reports-root", out_dir]
        cmds.append((key, "对账基准财务报表（月结）：%s" % ("下载整月对账报表" if key == DOWNLOAD else "出表"), argv))
    return {"d0": d0, "d1": d1, "stores": names, "commands": cmds,
            "minutes": max(60, MINUTES_PER_STORE * len(names))}
