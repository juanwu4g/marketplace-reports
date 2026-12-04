# -*- coding: utf-8 -*-
"""Build the reconciliation workbooks (对账报表) from downloaded Conciliación reports.

    python -m platforms.mercadolibre.conciliation.run_reports --stores A B              # last closed week
    python -m platforms.mercadolibre.conciliation.run_reports --region MX --week 2026-W48 --mtd
    python -m platforms.mercadolibre.conciliation.run_reports --stores A --from 2026-11-01 --to 2026-11-30

Opens no store: it reads what run_downloads left in each store's conciliation
folder. Per store and range: the statement built from the reports
(run_statement: profit and loss, fees, cash, SKU, refunds, stock), its date
range in the file name. Per country with more than one store: the summary
workbook (workbook.py), stores side by side. Output: core/layout.reconciliation_dir(<label>, <market>) or --out-dir.

Exit codes: 0 every store built, 1 a store has no files for a range or a file
could not be read, 4 configuration or dates.
"""
import argparse
import datetime
import os
import sys
import traceback

import pandas as pd

from core import console  # noqa: F401  中文输出编码保护
from core import layout, markets, store_config
from core.store_config import StoreConfigError
from platforms.mercadolibre import meli_site
from platforms.mercadolibre.conciliation import (model, periods, readers, run_downloads, run_statement,
                                                 workbook)

NAME = "对账"


def parse_args(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--stores", nargs="+", default=None)
    ap.add_argument("--region", default=None, help="MX / CL / PE: every MercadoLibre store of the country in config.json")
    ap.add_argument("--week", default=None)
    ap.add_argument("--from", dest="d0", default=None)
    ap.add_argument("--to", dest="d1", default=None)
    ap.add_argument("--mtd", action="store_true")
    ap.add_argument("--no-week", action="store_true")
    ap.add_argument("--out-dir", default=None, help="write here instead of the configured report folder")
    ap.add_argument("--reports-root", default=None,
                    help="the report root to write under (reconciliation/<label>/<market> below it); "
                         "default: the folder chosen in the window, else the layout's")
    ap.add_argument("--no-combined", action="store_true")
    a = ap.parse_args(argv)
    if not a.stores and not a.region:
        ap.error("give --stores or --region")
    a.kinds = list(periods.KINDS)
    return a


def label_of(label, d0, d1):
    """The folder label of a range: the week, the month for a month to date, the dates otherwise."""
    if label == "月初至今":
        return "%s_月初至今" % d0.strftime("%Y-%m")
    if label == "自定义":
        month = statement_month(d0, d1)
        return "%s_整月" % month if month else "%s_%s" % (d0.isoformat(), d1.isoformat())
    if label.endswith(" 整月"):
        return label.replace(" ", "_")
    return label


def statement_month(d0, d1):
    from platforms.mercadolibre.conciliation import statement
    return statement.whole_month(d0, d1)


def file_name(who, d0, d1):
    return "%s_%s_%s_%s.xlsx" % (who, NAME, d0.isoformat(), d1.isoformat())


def decimals_of(site_code):
    return 0 if meli_site.get(site_code)["currency"] == "CLP" else 2


def load_store(store, d0, d1):
    """(S, R, sources) of one store and range; raises LookupError when a file is not there."""
    folder = layout.conciliation_dir(store, periods.folder_name(d0, d1))
    meta = run_downloads.read_meta(folder)
    frames, sources = {}, []
    for kind, read in ((periods.BY_SALE, readers.read_sales), (periods.BY_RELEASE, readers.read_releases)):
        info = (meta.get("files") or {}).get(kind) or {}
        name = info.get("file")
        if not name or not os.path.isfile(os.path.join(folder, name)):
            raise LookupError("没有%s报表（%s）：先运行下载" % (periods.KIND_ZH[kind], folder))
        frames[kind] = read(os.path.join(folder, name))
        sources.append((store, kind, name, "平台生成于 %s；下载于 %s" % (info.get("created_on_page") or "?",
                                                                 info.get("downloaded_at") or "?")))
    return frames[periods.BY_SALE], frames[periods.BY_RELEASE], sources


def form_files(store, d0, d1):
    """The files on disk for one store and range: (sales file of the range,
    [release files: the range's first, then every other one on disk],
    [monthly download folders, newest first]). Raises LookupError like load_store."""
    folder = layout.conciliation_dir(store, periods.folder_name(d0, d1))
    meta = (run_downloads.read_meta(folder).get("files") or {})
    own = {}
    for kind in periods.KINDS:
        name = (meta.get(kind) or {}).get("file")
        if not name or not os.path.isfile(os.path.join(folder, name)):
            raise LookupError("没有%s报表（%s）：先运行下载" % (periods.KIND_ZH[kind], folder))
        own[kind] = os.path.join(folder, name)
    releases = [own[periods.BY_RELEASE]]
    root = layout.conciliation_root(store)
    for name in sorted(os.listdir(root)) if os.path.isdir(root) else []:
        other = os.path.join(root, name)
        if os.path.abspath(other) == os.path.abspath(folder) or not periods.parse_folder(name):
            continue
        f = ((run_downloads.read_meta(other).get("files") or {}).get(periods.BY_RELEASE) or {}).get("file")
        if f and os.path.isfile(os.path.join(other, f)):
            releases.append(os.path.join(other, f))
    aux = [p for _n, p in layout.run_folders(store)]
    return own[periods.BY_SALE], releases, aux


def build_store(store, site_code, d0, d1, out_dir, built):
    """One store's workbook for the range: the statement (run_statement). The
    plain tables are kept in the result for the country summary."""
    _S, _R, sources = load_store(store, d0, d1)
    sales, releases, aux = form_files(store, d0, d1)
    b = run_statement.build_for(store, site_code, d0, d1, [sales], releases, aux, out_dir, built=built)
    M = b["M"]["base"]
    return {"store": store, "M": M, "S": M["S"], "R": M["R"], "sources": sources, "path": b["path"],
            "statement": b["M"], "notes": b["notes"]}


def build_combined(country, built_stores, d0, d1, out_dir, built, site_code):
    S = pd.concat([b["M"]["S"] for b in built_stores], ignore_index=True)
    R = pd.concat([b["M"]["R"] for b in built_stores], ignore_index=True)
    M = model.build(S, R, d0, d1)
    cols = [(b["store"], b["M"]["total"]) for b in built_stores] + [("合计", M["total"])]
    who = "%s 美客多 %d 家店" % (meli_site.get(site_code)["name"], len(built_stores))
    path = os.path.join(out_dir, file_name("%s_ML_全店" % country.upper(), d0, d1))
    workbook.write(path, "对账报表 — %s" % who, who, M, cols,
                   [s for b in built_stores for s in b["sources"]],
                   [(b["store"], c) for b in built_stores for c in b["M"]["checks"]],
                   [(b["store"], a) for b in built_stores for a in b["M"]["attention"]], built,
                   decimals=decimals_of(site_code), details=False)
    return path


def main(argv=None):
    args = parse_args(argv)
    names = list(args.stores) if args.stores else store_config.stores_for_region(args.region)
    store_config.require_platform(names, "ML")
    built = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    by_site = {}
    for n in names:
        by_site.setdefault(meli_site.of_store(n), []).append(n)
    problems, written = [], []
    # the report root is the window's choice (gui_settings.json), else the layout's: the one rule
    # the monthly reports follow (run_monthly.resolve_out_dir)
    from core import run_monthly
    root, _src = run_monthly.resolve_out_dir(args.reports_root)
    for site_code, stores in by_site.items():
        today = run_downloads.site_today(site_code)
        market = markets.market_id(markets.DEFAULT_PLATFORM, site_code.upper())
        for label, d0, d1 in run_downloads.ranges_for(args, today):
            if label == "自定义" and statement_month(d0, d1):
                label = "%s 整月" % statement_month(d0, d1)
            out_dir = args.out_dir or layout.reconciliation_dir(label_of(label, d0, d1), market, override=root)
            os.makedirs(out_dir, exist_ok=True)
            print("\n%s %s（%s）→ %s" % (site_code.upper(), label, periods.describe(d0, d1), out_dir))
            done = []
            for n in stores:
                try:
                    b = build_store(n, site_code, d0, d1, out_dir, built)
                except LookupError as e:
                    problems.append("%s %s：%s" % (n, label, e))
                    print("  [警告][缺文件] %s：%s" % (n, e))
                    continue
                except PermissionError as e:
                    problems.append("%s %s：写不进去，文件多半正被 Excel 打开（%s）" % (n, label, e))
                    print("  [警告][未能写入] %s：关闭 Excel 里的这个文件后再生成一次" % n)
                    continue
                except Exception as e:                  # noqa: BLE001 — one store failing leaves the others to build
                    problems.append("%s %s：%s: %s" % (n, label, e.__class__.__name__, e))
                    print("  [失败] %s：%s: %s" % (n, e.__class__.__name__, e))
                    traceback.print_exc()
                    continue
                found = run_statement.problems_of(b["statement"])
                bad = [name for sev, name, _d in found if sev == "error"]
                diff = [name for sev, name, _d in found if sev == "warn"]
                print("  %s  %s（%s）%s%s" % (n, os.path.basename(b["path"]), "正式" if b["statement"]["final"] else "暂定",
                                         "" if not bad else "  ← [失败] 检查未通过：" + "；".join(bad),
                                         "" if not diff else "  ← [警告] 与账单有差异：" + "；".join(diff)))
                if bad:
                    problems.append("%s %s：检查未通过（%s）" % (n, label, "；".join(bad)))
                if diff:
                    problems.append("%s %s：与账单有差异（%s）" % (n, label, "；".join(diff)))
                done.append(b)
                written.append(b["path"])
            if len(done) > 1 and not args.no_combined:
                try:
                    p = build_combined(site_code, done, d0, d1, out_dir, built, site_code)
                    written.append(p)
                    print("  汇总  %s" % os.path.basename(p))
                except PermissionError:
                    problems.append("%s %s 汇总：写不进去，文件多半正被 Excel 打开" % (site_code.upper(), label))
                    print("  [警告][未能写入] 汇总：关闭 Excel 里的这个文件后再生成一次")
    print("\n写出 %d 个文件%s" % (len(written), "" if not problems else "；有 %d 处需要看：" % len(problems)))
    for p in problems:
        print("  - %s" % p)
    return 1 if problems else 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (StoreConfigError, periods.PeriodError) as e:
        print("\n配置或日期有问题：%s" % e)
        sys.exit(4)
