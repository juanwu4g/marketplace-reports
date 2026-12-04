# -*- coding: utf-8 -*-
"""The weekly reconciliation run: download the Conciliación reports, then build
the workbooks. What the weekly scheduled task and the window's 对账报表 tab call
(through run_weekly.cmd / run_weekly.py).

    python run_weekly.py --region MX                 # every MercadoLibre store of Mexico in config.json
    python run_weekly.py --region CL --stores A B    # only these stores
    python run_weekly.py --region MX,CL              # several countries, one after the other
    python run_weekly.py --region ALL                # every country that has MercadoLibre stores
    python run_weekly.py --region MX --week 2026-W48 --no-mtd
    python run_weekly.py --region MX --reports-only  # build again from what is on disk
    python run_weekly.py --region MX --month last    # month close: the whole previous month, final once the bill is closed

By default: the last closed week (Monday to Sunday) AND the month to date. Run
it once the week is over in the selling country: Sunday ends in Mexico at 14:00
on Monday in China, so schedule it for Monday evening or Tuesday morning (China).
Run earlier, it says which week it took and why.

It is a run like the monthly one (core/runlog.py): its log is
logs/runs/<run_id>.log in the six-column format, its summary <run_id>.json
(kind "weekly"), and while it runs it holds logs/current.json and the monthly
lock, so the window shows it, can stop it, and no second run drives Ziniao at
the same time. A scheduled run that finds the lock taken waits for it
(--wait-hours) instead of losing its week.

Per country two child processes, like the monthly runner (a browser crash must
not take the workbooks down): run_downloads, then run_reports for the same
stores and ranges.
Exit codes: 0 all done, 1 something needs a look (files missing, a check
failed), 2 Ziniao client, 3 a store is not on the allowlist, 4 configuration,
5 another run holds the lock, 6 stopped by a person.
"""
import argparse
import datetime
import os
import sys
import time

from core import console  # noqa: F401  中文输出编码保护
from core import run_monthly as RM
from core import runlog, store_config
from core.store_config import StoreConfigError
from platforms.mercadolibre import meli_site
from platforms.mercadolibre.conciliation import periods, run_downloads

PKG = "platforms.mercadolibre.conciliation"
ALL = "ALL"
KIND = "weekly"                 # the summary's "kind": the window keeps these runs apart from monthly ones
WAIT_SCHEDULED = 8.0            # hours a scheduled run waits for the lock (a monthly run of every country)
WAIT_POLL = 60


def parse_args(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--region", required=True, help="MX / CL / PE, several with commas (MX,CL), or ALL")
    ap.add_argument("--stores", nargs="+", default=None,
                    help="only these stores (default: the country's stores in config.json); with several "
                         "countries, a country none of them belongs to runs all its stores")
    ap.add_argument("--week", default=None, help="e.g. 2026-W48 (default: the last closed week)")
    ap.add_argument("--no-mtd", action="store_true", help="the week only, without the month to date")
    ap.add_argument("--month", default=None,
                    help="month close: the whole month YYYY-MM, or 'last' for the previous month; no week, no month to date")
    ap.add_argument("--reports-only", action="store_true", help="open no store: build from the files on disk")
    ap.add_argument("--no-restart", action="store_true")
    ap.add_argument("--out-dir", default=None)
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--entrance", choices=list(runlog.ENTRANCES), default="cli",
                    help="who started it: manual (the window), scheduled (the weekly task), cli")
    ap.add_argument("--wait-hours", type=float, default=None,
                    help="how long to wait when another run holds the lock (default: %g for --entrance "
                         "scheduled, 0 otherwise)" % WAIT_SCHEDULED)
    return ap.parse_args(argv)


def regions_of(region):
    """--region -> the country codes of the run, in the site table's order for ALL."""
    arg = str(region or "").upper()
    if arg == ALL:
        codes = [c.upper() for c in meli_site.SITES if store_config.stores_for_region(c.upper())]
        if not codes:
            raise StoreConfigError("config.json 里没有任何美客多店铺")
        return codes
    codes = [c for c in arg.split(",") if c]
    for c in codes:
        meli_site.get(c.lower())
    if not codes:
        raise StoreConfigError("--region 没有给国家")
    return codes


def stores_of(args, region=None, multi=False):
    """The stores of one country: named ones, else the country's configured
    MercadoLibre stores. With several countries, --stores narrows only the
    countries its stores belong to (the window: a fully ticked country is not listed)."""
    region = (region or args.region).upper()
    names = list(args.stores) if args.stores else None
    if names and multi:
        names = [n for n in names if meli_site.of_store(n) == region.lower()] or None
    if not names:
        names = store_config.stores_for_region(region)
    if not names:
        raise StoreConfigError("config.json 里没有 %s 的美客多店铺，也没有给 --stores" % region)
    store_config.require_platform(names, "ML")
    wrong = [n for n in names if meli_site.of_store(n) != region.lower()]
    if wrong:
        raise StoreConfigError("这些店不属于 %s：%s" % (region, "、".join(wrong)))
    return [store_config.require_allowed(n) for n in names]


def close_month(args, today):
    """(d0, d1) of --month, or None. 'last' = the month before the store country's today."""
    if not args.month:
        return None
    month = args.month
    if month == "last":
        month = (today.replace(day=1) - datetime.timedelta(days=1)).strftime("%Y-%m")
    try:
        y, m = int(month[:4]), int(month[5:7])
        d0 = datetime.date(y, m, 1)
    except ValueError:
        raise periods.PeriodError("--month 的写法是 2026-11 或 last，收到的是 %r" % (args.month,))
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


CHILD_KEY = {"下载": "download", "出表": "report"}      # runlog.LineClassifier's names for the two steps


def plan_region(args, region, multi=False):
    """One country's part of the run: {"region", "stores", "label", "head",
    "commands"}. Raises StoreConfigError / PeriodError before anything is opened."""
    names = stores_of(args, region, multi)
    today = run_downloads.site_today(region.lower())
    month = close_month(args, today)
    d0, d1 = month or (periods.parse_week(args.week) if args.week else periods.last_closed_week(today))
    periods.check(d0, d1, today)
    country = meli_site.get(region.lower())["name"]
    if month:
        label = "对账月结 %s" % d0.strftime("%Y-%m")
        head = ("对账月结：%s，%d 家店。%s 当地今天是 %s，取整月 %s"
                % (region, len(names), country, today, periods.describe(d0, d1)))
    else:
        label = "对账 %s" % periods.week_label(d0)
        head = ("对账周报：%s，%d 家店。%s 当地今天是 %s，取 %s（%s）%s"
                % (region, len(names), country, today, periods.week_label(d0), periods.describe(d0, d1),
                   "" if args.no_mtd else "，外加月初至今"))
    return {"region": region, "stores": names, "label": label, "head": head,
            "commands": commands(args, names, month)}


def build_plans(args):
    regions = regions_of(args.region)
    multi = len(regions) > 1
    if multi and args.stores:
        stray = [n for n in args.stores if meli_site.of_store(n).upper() not in regions]
        if stray:
            raise StoreConfigError("--stores 里有店不在所选的国家里：%s" % "、".join(stray))
    return [plan_region(args, r, multi) for r in regions]


def wait_hours(args):
    if args.wait_hours is not None:
        return max(0.0, args.wait_hours)
    return WAIT_SCHEDULED if args.entrance == "scheduled" else 0.0


def acquire(log, hours, run_id, sleep=time.sleep):
    """The monthly lock (one run drives Ziniao at a time). A run that may wait
    asks again every minute; a stop request ends the wait. True when held."""
    S = runlog.STEP_START
    deadline = time.time() + hours * 3600
    told = False
    while True:
        notes = []
        if RM.acquire(lambda level, text: notes.append((level, text))):
            for level, text in notes:                  # a stale lock taken over: worth a line
                log.write(S, level, text)
            return True
        if time.time() >= deadline or runlog.stop_requested(run_id):
            for level, text in notes:
                log.write(S, level, text)
            return False
        if not told:
            log.warn(S, "另一轮还在跑，这一轮先等着（最多 %g 小时），它结束后接着跑。" % hours)
            told = True
        sleep(WAIT_POLL)


def execute(args, plans=None):
    """Run it. `plans` (tests): replaces build_plans' result; the flow is the same."""
    plans = build_plans(args) if plans is None else plans
    multi = len(plans) > 1
    if args.dry_run:
        for p in plans:
            print(p["head"])
            for what, cmd in p["commands"]:
                print("[%s] %s" % (what, " ".join(cmd[1:])))
        return 0

    run_id = runlog.make_run_id(args.entrance)
    paths = runlog.run_paths(run_id)
    log = runlog.RunLog(run_id, args.entrance)
    S, E = runlog.STEP_START, runlog.STEP_END
    region = ",".join(p["region"] for p in plans)
    steps, attention = [], []
    doc = {"run_id": run_id, "kind": KIND, "entrance": args.entrance, "pid": os.getpid(),
           "region": region, "month": plans[0]["label"],
           "step": "report" if args.reports_only else "both",
           "stores": args.stores or "all", "began": RM.now(), "ended": None, "status": "running",
           "steps": steps, "exit": None, "attention": attention, "log": paths["log"],
           "regions": [{"region": p["region"], "exit": None, "status": None,
                        "all_stores": not args.stores} for p in plans] if multi else None,
           "commands": [{"region": p["region"], "step": CHILD_KEY[w], "cmd": c}
                        for p in plans for w, c in p["commands"]]}

    def save(**kw):
        doc.update(kw)
        try:
            runlog.write_json(paths["json"], doc)
        except Exception as e:                          # noqa: BLE001 — the log still tells the story
            log.warn(E, "[警告] 摘要写不进去：%s" % str(e)[:100])

    def finish(status, code):
        text = EXIT_TEXT.get(code) or runlog.exit_meaning(code)[0]
        save(status=status, exit=code, ended=RM.now(), exit_text=text)
        log.write(E, runlog.INFO if code == 0 else runlog.WARN if code in (1, 5, 6) else runlog.ERROR,
                  "本轮结束：退出码 %d —— %s" % (code, text))
        log.close()
        return code

    log.info(S, "入口　　：%s —— %s" % (runlog.ENTRANCE_ZH[args.entrance], WHAT[args.entrance]))
    for p in plans:
        log.info(S, p["head"])
    log.info(S, "代码版本：%s" % runlog.code_version())
    save()
    if not acquire(log, wait_hours(args), run_id):
        if runlog.stop_requested(run_id):
            runlog.clear_stop(run_id)
            return finish("aborted", 6)
        return finish("skipped", 5)

    runlog.clear_stop(run_id)
    current = {"run_id": run_id, "pid": os.getpid(), "entrance": args.entrance, "log": paths["log"],
               "started": doc["began"], "month": doc["month"], "region": region, "step": doc["step"],
               "kind": KIND}
    runlog.write_current(current)
    worst, aborted = 0, False
    try:
        for i, p in enumerate(plans, 1):
            rlog = RM.RegionLog(log, p["region"]) if multi else log
            if multi:
                runlog.write_current(dict(current, current_region=p["region"], region_index=i,
                                          region_count=len(plans)))
                save(current_region=p["region"])
            code = 0
            for what, cmd in p["commands"]:
                key = CHILD_KEY[what]
                step = runlog.LineClassifier.BASE[key]
                rlog.info(step, ">>> %s：%s" % (what, RM.show(cmd)))
                try:
                    r = RM.run_child(rlog, key, cmd, run_id, stores=p["stores"])
                except Exception as e:                  # noqa: BLE001 — a child that cannot start is a failed step
                    rlog.error(step, "[失败] 起不来：%s: %s" % (e.__class__.__name__, e))
                    r = {"code": 2, "seconds": 0, "ended": "exit"}
                rc = RM.norm(r["code"])
                steps.append({"region": p["region"], "step": key, "code": rc, "seconds": r["seconds"],
                              "ended": r["ended"]})
                save()
                if r["ended"] == "aborted":
                    aborted = True
                    rlog.warn(step, "[中止] 有人点了中止，这一轮到此为止。")
                    break
                rlog.write(step, runlog.INFO if rc == 0 else runlog.WARN if rc == 1 else runlog.ERROR,
                           "[%s] 退出码 %d，用时 %d 秒" % (what, rc, r["seconds"]))
                code = RM.worst_code([code, rc])
                if rc in (2, 3, 4):
                    # the client is down, a store is off the allowlist, the config is wrong:
                    # workbooks built now would be last time's files under a new date
                    attention.append("%s：%s没跑成（退出码 %d），没有接着出表" % (p["region"], what, rc))
                    break
            if multi:
                doc["regions"][i - 1].update(exit=code, status="aborted" if aborted else "done")
            worst = RM.worst_code([worst, code])
            if aborted:
                break
    except Exception:                                   # noqa: BLE001 — said in the log, then the lock is released
        import traceback
        log.error(E, "运行器内部出错：\n" + traceback.format_exc())
        worst = RM.worst_code([worst, 2])
    finally:
        RM.release()
        runlog.clear_current(run_id)
        runlog.clear_stop(run_id)
    if aborted:
        return finish("aborted", 6)
    return finish("done" if worst < 2 else "failed", worst)


WHAT = {"manual": "有人在「月度报表」窗口的「对账报表」页里点按钮跑的",
        "scheduled": "Windows 计划任务拉起的（每周自动运行）",
        "cli": "有人直接敲命令（或双击 run_weekly.cmd）跑的"}

# What the exit codes mean for this run (runlog.EXIT_MEANING speaks of the monthly workbook).
EXIT_TEXT = {
    0: "全部正常",
    1: "跑完了，但有需要看的项 —— 看日志里标黄标红的行，或报表的「⑧ 待办与提醒」",
    2: "没跑成：紫鸟客户端出错，或下载没有完成；没有接着出表",
    5: "没跑：另一轮还在跑，这次被跳过了",
    6: "被人中止了",
}


def main(argv=None):
    args = parse_args(argv)
    return execute(args)


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (StoreConfigError, periods.PeriodError) as e:
        print("\n配置或日期有问题：%s" % e)
        sys.exit(4)
