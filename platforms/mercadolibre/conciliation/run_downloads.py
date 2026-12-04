# -*- coding: utf-8 -*-
"""Download the Conciliación reports of MercadoLibre stores.

    python -m platforms.mercadolibre.conciliation.run_downloads --stores A B            # last closed week
    python -m platforms.mercadolibre.conciliation.run_downloads --stores A --week 2026-W48
    python -m platforms.mercadolibre.conciliation.run_downloads --stores A --mtd        # + month to date
    python -m platforms.mercadolibre.conciliation.run_downloads --stores A --from 2026-11-01 --to 2026-11-30
    python -m platforms.mercadolibre.conciliation.run_downloads --stores A --dry-run    # opens nothing

For every store and every date range it obtains both reports (by sale, by money
release): the one already in the store's list, or a new one it generates. Files
land in the store's conciliation folder, one folder per range
(core/layout.conciliation_dir), with a meta.json saying what is there.

`--stores` is required: a store is never opened unless it was named.

Exit codes (as the other download commands): 0 all files obtained, 1 something
is missing, 2 Ziniao client, 3 a store is not on the allowlist, 4 configuration
or a date range the page refuses. Last line: [CONCILIATION_SUMMARY_JSON] <path>.
"""
import argparse
import datetime
import io
import json
import os
import sys
import time
import traceback

from core import console  # noqa: F401  中文输出编码保护
from core import layout, site_time, store_config
from core.browser_kit import PageError
from core.store_config import StoreConfigError
from core.ziniao_client import StoreNotAllowed, ZiniaoClient, ZiniaoError
from platforms.mercadolibre import meli_forms, meli_site, run_downloads as monthly
from platforms.mercadolibre.conciliation import page, periods

META = "meta.json"
SUMMARY_TAG = "[CONCILIATION_SUMMARY_JSON]"


def parse_args(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--stores", nargs="+", required=True, help="exact Ziniao store names (on the allowlist)")
    ap.add_argument("--week", default=None, help="an ISO week, e.g. 2026-W48 (default: the last closed week)")
    ap.add_argument("--from", dest="d0", default=None, help="first day of a custom range, YYYY-MM-DD")
    ap.add_argument("--to", dest="d1", default=None, help="last day of a custom range, YYYY-MM-DD")
    ap.add_argument("--mtd", action="store_true", help="also the month to date (1st of the month to yesterday)")
    ap.add_argument("--no-week", action="store_true", help="with --mtd: only the month to date")
    ap.add_argument("--kinds", nargs="+", choices=periods.KINDS, default=list(periods.KINDS))
    ap.add_argument("--force", action="store_true", help="download again even when the file is already there")
    ap.add_argument("--no-restart", action="store_true", help="reuse a Ziniao client that is already listening")
    ap.add_argument("--skip-ip-check", action="store_true")
    ap.add_argument("--dry-run", action="store_true", help="print the plan; open nothing")
    return ap.parse_args(argv)


def ranges_for(args, today):
    """[(label, d0, d1)] for one store, `today` being its country's date."""
    out = []
    if args.d0 or args.d1:
        if not (args.d0 and args.d1):
            raise periods.PeriodError("--from 和 --to 要一起给")
        out.append(("自定义", periods.day(args.d0), periods.day(args.d1)))
    elif not (args.mtd and args.no_week):
        d0, d1 = periods.parse_week(args.week) if args.week else periods.last_closed_week(today)
        out.append((periods.week_label(d0), d0, d1))
    if args.mtd:
        d0, d1 = periods.month_to_date(today)
        if not any((d0, d1) == (a, b) for _l, a, b in out):
            out.append(("月初至今", d0, d1))
    for _label, d0, d1 in out:
        periods.check(d0, d1, today)
    return out


def site_today(site_code):
    facts = meli_site.get(site_code)
    site_time.set_site(facts["tz"], facts["utc_offset"])
    return site_time.site_today()


def read_meta(folder):
    try:
        with io.open(os.path.join(folder, META), encoding="utf-8") as fh:
            return json.load(fh)
    except (OSError, ValueError):
        return {}


def write_meta(folder, meta):
    tmp = os.path.join(folder, META + ".part")
    with io.open(tmp, "w", encoding="utf-8") as fh:
        fh.write(json.dumps(meta, ensure_ascii=False, indent=1, sort_keys=True))
    os.replace(tmp, os.path.join(folder, META))


def have(folder, kind):
    """The file of `kind` already in the folder (per meta.json), or None."""
    name = (read_meta(folder).get("files") or {}).get(kind, {}).get("file")
    return name if name and page.is_workbook(os.path.join(folder, name)) else None


def run_store(client, name, args):
    """One store: every range x kind. Returns the summary row; raises only when
    the store cannot be opened."""
    store_config.require_allowed(name)
    store_config.require_platform([name], "ML")
    store = client.find_store(name)
    store_config.check_ziniao_platform(name, store.get("platform_name"), "ML")
    site_code = meli_site.of_store(name, store.get("platform_name"))
    meli_forms.set_site(site_code)
    host = meli_site.get(site_code)["seller_host"]
    today = site_today(site_code)
    row = {"store": name, "site": site_code, "today": today.isoformat(), "items": [], "errors": []}
    print("店铺：%s | 站点 %s | 当地日期 %s" % (name, site_code, today))

    with client.open_store(store, close_when_done=True) as session:
        d = session.driver
        if not args.skip_ip_check:
            print("IP 检测：%s" % ("通过" if session.check_ip() else "失败"))
        try:
            meli_forms.ensure_language(d)
        except Exception as e:                          # noqa: BLE001 — said, then the page check decides
            print("  [警告] 界面语言没确认：%s" % str(e)[:160])
        blocked = monthly.page_blocked(d)
        if blocked:
            row["errors"].append("停在登录/验证页：%s" % blocked)
            print("  [失败] 浏览器停在登录或验证页，需要人处理：%s" % blocked)
            return row
        for label, d0, d1 in ranges_for(args, today):
            folder = layout.conciliation_dir(name, periods.folder_name(d0, d1))
            os.makedirs(folder, exist_ok=True)
            print("  %s（%s）→ %s" % (label, periods.describe(d0, d1), folder))
            for kind in args.kinds:
                item = {"label": label, "d0": d0.isoformat(), "d1": d1.isoformat(), "kind": kind,
                        "folder": folder, "file": None, "status": "failed"}
                row["items"].append(item)
                old = None if args.force else have(folder, kind)
                if old:
                    item.update(file=old, status="kept")
                    print("    %s：已有 %s，不重复下载" % (periods.KIND_ZH[kind], old))
                    continue
                print("    %s：" % periods.KIND_ZH[kind])
                try:
                    got = page.fetch(d, host, folder, kind, d0, d1)
                except PageError as e:
                    item["reason"] = str(e)
                    row["errors"].append("%s %s：%s" % (label, periods.KIND_ZH[kind], e))
                    print("      [失败] %s" % e)
                    continue
                except Exception as e:                  # noqa: BLE001 — one report failing leaves the rest to run
                    item["reason"] = "%s: %s" % (e.__class__.__name__, str(e)[:300])
                    row["errors"].append("%s %s：%s" % (label, periods.KIND_ZH[kind], item["reason"]))
                    print("      [失败] %s" % item["reason"])
                    traceback.print_exc()
                    continue
                item.update(file=got["file"], status="downloaded", generated=got["generated"])
                meta = read_meta(folder)
                meta.update(store=name, site=site_code, d0=d0.isoformat(), d1=d1.isoformat())
                meta.setdefault("files", {})[kind] = {
                    "file": got["file"], "generated_here": got["generated"], "created_on_page": got["created"],
                    "downloaded_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "site_date": today.isoformat()}
                write_meta(folder, meta)
                print("      + %s" % got["file"])
        monthly._to_launcher(session, "对账报表下完")
    return row


def exit_code(rows):
    if any(r.get("not_allowed") for r in rows):
        return 3
    bad = any(r["errors"] or any(i["status"] == "failed" for i in r["items"]) or r.get("failed") for r in rows)
    return 1 if bad else 0


def main(argv=None):
    args = parse_args(argv)
    names = [store_config.require_allowed(n) for n in args.stores]
    store_config.require_platform(names, "ML")
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

    if args.dry_run:
        print("计划（不打开任何店铺）：")
        for n in names:
            site_code = meli_site.of_store(n)
            for label, d0, d1 in ranges_for(args, site_today(site_code)):
                print("  %s [%s] %s %s：%s → %s" % (n, site_code, label, periods.describe(d0, d1),
                      "、".join(periods.KIND_ZH[k] for k in args.kinds),
                      layout.conciliation_dir(n, periods.folder_name(d0, d1))))
        return 0
    for n in names:                                    # a bad range is said before Ziniao is touched
        ranges_for(args, site_today(meli_site.of_store(n)))

    client = ZiniaoClient()
    client.start(restart=not args.no_restart)
    rows, began = [], time.time()
    for i, n in enumerate(names, 1):
        print("\n# [%d/%d] %s" % (i, len(names), n))
        try:
            rows.append(run_store(client, n, args))
        except StoreNotAllowed as e:
            print("  [跳过] %s" % e)
            rows.append({"store": n, "items": [], "errors": [str(e)], "not_allowed": True})
        except Exception as e:                          # noqa: BLE001 — store 2 dying leaves store 3 to run
            print("  [失败] %s: %s" % (e.__class__.__name__, e))
            traceback.print_exc()
            rows.append({"store": n, "items": [], "errors": ["%s: %s" % (e.__class__.__name__, e)], "failed": True})

    code = exit_code(rows)
    print("\n" + "=" * 60)
    for r in rows:
        ok = sum(1 for i in r["items"] if i["status"] in ("downloaded", "kept"))
        print("  %-24s %d/%d 份%s" % (r["store"], ok, len(r["items"]),
                                     "" if not r["errors"] else "  ← " + "；".join(r["errors"])[:200]))
    os.makedirs(layout.logs_dir(), exist_ok=True)
    path = os.path.join(layout.logs_dir(), "conciliation_%s.json" % stamp)
    with io.open(path, "w", encoding="utf-8") as fh:
        fh.write(json.dumps({"stamp": stamp, "seconds": int(time.time() - began), "exit_code": code,
                             "stores": rows}, ensure_ascii=False, indent=1))
    print("%s %s" % (SUMMARY_TAG, os.path.abspath(path)))
    return code


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (StoreConfigError, periods.PeriodError) as e:
        print("\n配置或日期有问题：%s" % e)
        sys.exit(4)
    except StoreNotAllowed as e:
        print("\n店铺不在白名单：%s" % e)
        sys.exit(3)
    except ZiniaoError as e:
        print("\n紫鸟客户端错误：%s" % e)
        sys.exit(2)
