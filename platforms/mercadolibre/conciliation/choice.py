# -*- coding: utf-8 -*-
"""What the window's 对账报表 tab offers and what it runs: every rule of the tab
as a pure function (no tkinter), like core/period_report/choice.py.

The tab runs run_weekly.py (the root file) with --entrance manual; the weekly
scheduled task runs run_weekly.cmd with --entrance scheduled. Both are runs in
the sense of core/runlog.py: the log on the right, the banner and the stop
button work for them as for a monthly run.
"""
import datetime
import os

from core import layout, markets
from core.paths import ROOT
from platforms.mercadolibre.conciliation import periods

RUNNER = os.path.join(ROOT, "run_weekly.py")
RUNNER_CMD = os.path.join(ROOT, "run_weekly.cmd")
TASK = "对账周报"                 # the weekly scheduled task's name
TASK_DESCRIPTION = "每周自动下载美客多的对账报表并生成对账基准财务报表（上周 + 本月至今）。由 月度报表.cmd（app.py）创建。"
TIME_LIMIT = "PT12H"             # the run may wait hours for a monthly run to end (run_weekly.WAIT_SCHEDULED)

# the monthly task of the same reports: the whole previous month (month close)
MONTH_TASK = "对账月结"
MONTH_TASK_DESCRIPTION = "每月自动下载美客多上个月整月的对账报表并生成对账基准财务报表（月结）。由 月度报表.cmd（app.py）创建。"
DEFAULT_MONTH_DAYS, DEFAULT_MONTH_HOUR, DEFAULT_MONTH_MINUTE = (2,), 20, 0

AUTO, WEEK, MONTH = "auto", "week", "month"
MODES = ((AUTO, "上周 + 本月至今（每周用这个）"), (WEEK, "指定某一周"), (MONTH, "整月（月结）"))

# (the task XML's name, what the window says); Monday first, like the weeks of the reports
WEEKDAYS = (("Monday", "周一"), ("Tuesday", "周二"), ("Wednesday", "周三"), ("Thursday", "周四"),
            ("Friday", "周五"), ("Saturday", "周六"), ("Sunday", "周日"))
DEFAULT_WEEKDAY, DEFAULT_HOUR, DEFAULT_MINUTE = "Monday", 22, 0


def tree(full):
    """The window's platform → country → store tree, MercadoLibre only: the
    Conciliación reports exist there and nowhere else."""
    return [p for p in full if p.code == markets.DEFAULT_PLATFORM]


def weeks(today=None, n=8):
    """The closed weeks to choose from, newest first: ['2026-W48（11-23 至 11-29）', …].
    Counted from yesterday: the selling countries are half a day behind this
    computer, and there the week ends later than here."""
    today = periods.day(today or datetime.date.today()) - datetime.timedelta(days=1)
    d0, d1 = periods.last_closed_week(today)
    out = []
    for _ in range(n):
        out.append("%s（%s 至 %s）" % (periods.week_label(d0), d0.strftime("%m-%d"), d1.strftime("%m-%d")))
        d0, d1 = d0 - datetime.timedelta(days=7), d1 - datetime.timedelta(days=7)
    return out


def week_code(text):
    """'2026-W48（11-23 至 11-29）' -> '2026-W48'."""
    return str(text or "").split("（")[0].strip()


def what_text(mode, week=None, month=None):
    """What the choice builds, in the window's words."""
    if mode == MONTH:
        return "%s 整月（月结）" % month
    if mode == WEEK:
        return "%s 这一周" % (week or "")
    return "上周 + 本月至今"


def run_args(entrance, mode, region, stores=None, week=None, month=None, reports_only=False):
    """run_weekly.py's arguments for the tab's choice (or the task's: mode AUTO)."""
    a = ["--region", region, "--entrance", entrance]
    if mode == MONTH:
        a += ["--month", month]
    elif mode == WEEK:
        a += ["--week", week_code(week), "--no-mtd"]
    if stores:
        a += ["--stores"] + list(stores)
    if reports_only:
        a += ["--reports-only"]
    return a


def command(py, mode, region, stores=None, week=None, month=None, reports_only=False):
    return [py, "-u", RUNNER] + run_args("manual", mode, region, stores, week, month, reports_only)


def task_args(region):
    """What the weekly task passes to run_weekly.cmd: the countries, nothing else
    (the week and the month to date are worked out when it runs)."""
    return " ".join(run_args("scheduled", AUTO, region))


def month_task_args(region):
    """What the monthly task passes to run_weekly.cmd: the countries and
    `--month last` (the month before the run's day, in each country's date)."""
    return " ".join(run_args("scheduled", MONTH, region, month="last"))


def month_task_when(st):
    """'每月 2 号 20:00' of the registered monthly task; '未登记' for None."""
    if not st:
        return "未登记"
    return "每月 %s 号 %s" % ("、".join(str(d) for d in st.get("DAYS") or []) or "?", st.get("TIME", "?"))


def args_region(args):
    """The --region of a registered task's arguments; ALL when it has none."""
    parts = str(args or "").split()
    return parts[parts.index("--region") + 1].upper() if "--region" in parts[:-1] else "ALL"


def weekday_cn(name):
    return dict(WEEKDAYS).get(name, name)


def weekday_name(cn):
    return dict((c, n) for n, c in WEEKDAYS).get(cn, DEFAULT_WEEKDAY)


def task_when(st):
    """'每周一 22:00' of a registered task (win_tasks.parse_state); '未登记' for None."""
    if not st:
        return "未登记"
    days = "、".join(weekday_cn(n) for n in st.get("WEEKDAYS") or []) or "?"
    return "每%s %s" % (days, st.get("TIME", "?"))


def confirm_text(mode, scope, n_stores, week=None, month=None, reports_only=False):
    """(title, text) of the question asked before a run starts."""
    what = what_text(mode, week, month)
    if reports_only:
        return ("只出对账报表",
                "用已经下载好的对账报表重新生成：%s。\n%s\n\n不打开店铺、不开浏览器，约 1 分钟。继续？" % (what, scope))
    return ("下载对账报表并出表",
            "要生成：%s。\n%s\n\n"
            "会依次打开这 %d 家店（紫鸟会先重启），在美客多后台生成并下载对账报表，然后出表。\n"
            "· 这些店现在不能有人在用。\n"
            "· 每生成一份报表，美客多会给店铺的邮箱发一封通知邮件，这是正常的。\n"
            "· 已经下载过的不会重复下载。\n\n开始？" % (what, scope, n_stores))


def folder(reports_root):
    """The folder 打开对账报表目录 opens: where the reconciliation reports of every
    range live under the report root; None when nothing was written yet."""
    d = os.path.dirname(os.path.dirname(layout.reconciliation_dir("x", "ML-MX", override=reports_root)))
    return d if os.path.isdir(d) else None
