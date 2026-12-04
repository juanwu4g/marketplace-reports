# -*- coding: utf-8 -*-
"""The weekly reconciliation run: download the Conciliación reports, then build
the workbooks. What the weekly scheduled task calls (through run_weekly.cmd).

    python run_weekly.py --region MX                 # every MercadoLibre store of Mexico in config.json
    python run_weekly.py --region CL --stores A B    # only these stores
    python run_weekly.py --region MX --week 2026-W48 --no-mtd
    python run_weekly.py --region MX --reports-only  # build again from what is on disk
    python run_weekly.py --region MX --month last    # month close: the whole previous month, final once the bill is closed

By default: the last closed week (Monday to Sunday) AND the month to date. Run
it once the week is over in the selling country: Sunday ends in Mexico at 14:00
on Monday in China, so schedule it for Monday evening or Tuesday morning (China).
Run earlier, it says which week it took and why.

Two child processes, like the monthly runner (a browser crash must not take the
workbooks down): run_downloads, then run_reports for the same stores and ranges.
Exit codes: 0 all done, 1 something needs a look (files missing, a check
failed), 2 Ziniao client, 3 a store is not on the allowlist, 4 configuration.
"""
import argparse
import datetime
import io
import os
import subprocess
import sys

from core import console  # noqa: F401  中文输出编码保护
from core import layout, paths, store_config
from core.store_config import StoreConfigError
from platforms.mercadolibre import meli_site
from platforms.mercadolibre.conciliation import periods, run_downloads

PKG = "platforms.mercadolibre.conciliation"


def parse_args(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--region", required=True, help="MX / CL / PE")
    ap.add_argument("--stores", nargs="+", default=None, help="only these stores (default: the country's stores in config.json)")
    ap.add_argument("--week", default=None, help="e.g. 2026-W48 (default: the last closed week)")
    ap.add_argument("--no-mtd", action="store_true", help="the week only, without the month to date")
    ap.add_argument("--month", default=None,
                    help="month close: the whole month YYYY-MM, or 'last' for the previous month; no week, no month to date")
    ap.add_argument("--reports-only", action="store_true", help="open no store: build from the files on disk")
    ap.add_argument("--no-restart", action="store_true")
    ap.add_argument("--out-dir", default=None)
    ap.add_argument("--dry-run", action="store_true")
    return ap.parse_args(argv)


def stores_of(args):
    """The stores of the run: named ones, else the country's configured MercadoLibre stores."""
    names = list(args.stores) if args.stores else store_config.stores_for_region(args.region.upper())
    if not names:
        raise StoreConfigError("config.json 里没有 %s 的美客多店铺，也没有给 --stores" % args.region.upper())
    store_config.require_platform(names, "ML")
    wrong = [n for n in names if meli_site.of_store(n) != args.region.lower()]
    if wrong:
        raise StoreConfigError("这些店不属于 %s：%s" % (args.region.upper(), "、".join(wrong)))
    return [store_config.require_allowed(n) for n in names]


def close_month(args, today):
    """(d0, d1) of --month, or None. 'last' = the month before the store country's today."""
    if not args.month:
        return None
    month = args.month
    if month == "last":
        month = (today.replace(day=1) - datetime.timedelta(days=1)).strftime("%Y-%m")
    y, m = int(month[:4]), int(month[5:7])
    d0 = datetime.date(y, m, 1)
    return d0, datetime.date(y + (m == 12), m % 12 + 1, 1) - datetime.timedelta(days=1)


def commands(args, names, month=None):
    """[(what, argv)] of the child processes."""
    if month:
        rng = ["--from", month[0].isoformat(), "--to", month[1].isoformat()]
    else:
        rng = (["--week", args.week] if args.week else []) + ([] if args.no_mtd else ["--mtd"])
    out = []
    if not args.reports_only:
        out.append(("下载", [sys.executable, "-u", "-m", PKG + ".run_downloads", "--stores"] + names + rng
                    + (["--no-restart"] if args.no_restart else [])))
    out.append(("出表", [sys.executable, "-u", "-m", PKG + ".run_reports", "--stores"] + names + rng
                + (["--out-dir", args.out_dir] if args.out_dir else [])))
    return out


def run_logged(cmd, log):
    """Run a child, its output to the screen and to the run's log. Returns its exit code."""
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    p = subprocess.Popen(cmd, cwd=paths.ROOT, env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    for raw in iter(p.stdout.readline, b""):
        line = raw.decode("utf-8", "replace").rstrip("\r\n")
        say(line, log)
    return p.wait()


def say(line, log):
    print(line, flush=True)
    log.write(line + "\n")
    log.flush()


def main(argv=None):
    args = parse_args(argv)
    names = stores_of(args)
    today = run_downloads.site_today(args.region.lower())
    month = close_month(args, today)
    d0, d1 = month or (periods.parse_week(args.week) if args.week else periods.last_closed_week(today))
    periods.check(d0, d1, today)
    if month:
        head = ("对账月结：%s，%d 家店。%s 当地今天是 %s，取整月 %s"
                % (args.region.upper(), len(names), meli_site.get(args.region.lower())["name"], today,
                   periods.describe(d0, d1)))
    else:
        head = ("对账周报：%s，%d 家店。%s 当地今天是 %s，取 %s（%s）%s"
                % (args.region.upper(), len(names), meli_site.get(args.region.lower())["name"], today,
                   periods.week_label(d0), periods.describe(d0, d1), "" if args.no_mtd else "，外加月初至今"))
    if args.dry_run:
        print(head)
        for what, cmd in commands(args, names, month):
            print("[%s] %s" % (what, " ".join(cmd[1:])))
        return 0
    os.makedirs(layout.logs_dir(), exist_ok=True)
    path = os.path.join(layout.logs_dir(), "weekly_%s_%s.log"
                        % (args.region.upper(), datetime.datetime.now().strftime("%Y%m%d_%H%M%S")))
    worst = 0
    with io.open(path, "w", encoding="utf-8") as log:
        say(head, log)
        for what, cmd in commands(args, names, month):
            say("\n" + "=" * 20 + " %s " % what + "=" * 20, log)
            rc = run_logged(cmd, log)
            say("[%s] 退出码 %d" % (what, rc), log)
            if rc in (2, 3, 4):
                # the client is down, a store is off the allowlist, the config is wrong:
                # workbooks built now would be last time's files under a new date
                worst = rc
                break
            worst = max(worst, rc)
        say("\n日志：%s" % path, log)
    return worst


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (StoreConfigError, periods.PeriodError) as e:
        print("\n配置或日期有问题：%s" % e)
        sys.exit(4)
