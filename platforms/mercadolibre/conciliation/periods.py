# -*- coding: utf-8 -*-
"""Which date ranges the Conciliación reports are asked for. No browser here.

Facts of the page (verified live 2026-12-03, store EWTTO_SM):
  * a range is at most 31 days and ends yesterday at the latest (the selling
    country's date): today is disabled in the date picker
  * asking again for a range that already has a report returns that same report
    ("DUPLICATED"), it is not refreshed. So a range is asked for once it is
    over: a week on the Monday after, a month to date up to yesterday (a
    different range every day, hence always a fresh report)
"""
import datetime
import re

BY_SALE = "by_sale"
BY_RELEASE = "by_money_release"
KINDS = (BY_SALE, BY_RELEASE)
KIND_ZH = {BY_SALE: "按销售", BY_RELEASE: "按回款"}

MAX_DAYS = 31
WEEK_RE = re.compile(r"^(\d{4})-W(\d{1,2})$")


class PeriodError(ValueError):
    """A range the page would refuse, said before a store is opened."""


def day(value):
    """'2026-11-23' or a date -> date."""
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    return datetime.datetime.strptime(str(value), "%Y-%m-%d").date()


def week_of(d):
    """The Monday-to-Sunday week holding `d`: (monday, sunday)."""
    d = day(d)
    monday = d - datetime.timedelta(days=d.weekday())
    return monday, monday + datetime.timedelta(days=6)


def last_closed_week(today):
    """The newest week that is over on `today` (the site's date): its Sunday is
    yesterday or earlier."""
    monday, _ = week_of(day(today))
    return monday - datetime.timedelta(days=7), monday - datetime.timedelta(days=1)


def parse_week(text):
    """'2026-W48' (ISO week: Monday to Sunday) -> (monday, sunday)."""
    m = WEEK_RE.match(str(text).strip().upper())
    if not m:
        raise PeriodError("周的写法是 2026-W48，收到的是 %r" % (text,))
    try:
        monday = datetime.date.fromisocalendar(int(m.group(1)), int(m.group(2)), 1)
    except ValueError:
        raise PeriodError("没有这一周：%s" % text)
    return monday, monday + datetime.timedelta(days=6)


def week_label(d0):
    """(2026-11-23) -> '2026-W48'."""
    y, w, _ = day(d0).isocalendar()
    return "%04d-W%02d" % (y, w)


def month_to_date(today):
    """The 1st of the month to yesterday. On the 1st there is no day of this
    month to ask for yet: the answer is the whole previous month."""
    yesterday = day(today) - datetime.timedelta(days=1)
    return yesterday.replace(day=1), yesterday


def month_slices(d0, d1):
    """[d0, d1] cut at month ends: [(a, b)] each inside one month. A week across
    a month end books to two months; the workbook needs both halves."""
    d0, d1 = day(d0), day(d1)
    out, a = [], d0
    while a <= d1:
        nxt = (a.replace(day=28) + datetime.timedelta(days=4)).replace(day=1)
        b = min(d1, nxt - datetime.timedelta(days=1))
        out.append((a, b))
        a = b + datetime.timedelta(days=1)
    return out


def check(d0, d1, today):
    """Raise PeriodError unless the page accepts [d0, d1] on `today`."""
    d0, d1, today = day(d0), day(d1), day(today)
    if d1 < d0:
        raise PeriodError("结束日 %s 早于开始日 %s" % (d1, d0))
    if (d1 - d0).days + 1 > MAX_DAYS:
        raise PeriodError("%s 至 %s 是 %d 天，平台一次最多 %d 天"
                          % (d0, d1, (d1 - d0).days + 1, MAX_DAYS))
    if d1 >= today:
        raise PeriodError("%s 还没过完（店铺所在国今天是 %s）：平台只给到昨天为止的数据"
                          % (d1, today))
    return d0, d1


def folder_name(d0, d1):
    """The folder of one range under the store's conciliation folder. It must
    not start with "20": core/layout.run_folders takes such folders for monthly
    download runs."""
    return "p%s-%s" % (day(d0).strftime("%Y%m%d"), day(d1).strftime("%Y%m%d"))


def parse_folder(name):
    m = re.match(r"^p(\d{8})-(\d{8})$", name or "")
    if not m:
        return None
    try:
        return tuple(datetime.datetime.strptime(g, "%Y%m%d").date() for g in m.groups())
    except ValueError:
        return None


def describe(d0, d1):
    return "%s 至 %s" % (day(d0).isoformat(), day(d1).isoformat())
