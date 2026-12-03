# -*- coding: utf-8 -*-
"""The browser route of the Conciliación reports: find or generate one report
for a date range, wait until it is ready, download it.

Verified live 2026-12-03 (EWTTO_SM, Mexico). The page:

    <seller host>/reconciliations/overview/reports?page=N&type=by_sale%2Cby_money_release

  * a table of the reports generated so far, 10 per page, newest first:
    Período | Tipo de conciliación | Estado | Fecha de creación | Acción
    ("23/nov/2026 a 29/nov/2026", "Por venta", "DISPONIBLE", "3/dic/2026", Descargar)
  * button "Generar reporte" opens a dialog: two radios (#report-type-by-sale,
    #report-type-by-money-release), one range date picker, "Generar reporte".
    The row appears at once as "GENERANDO REPORTE" and turns "DISPONIBLE" within
    seconds (7 s for a week of 200 rows); MercadoLibre also mails the account.
  * a range that already has a report is answered with that same report (the
    page's request comes back "DUPLICATED"): nothing new is generated
  * "Descargar" is a link without address (the page fetches the file and saves
    it): it needs a real mouse click, like the card on the billing page

Three mechanics that are easy to get wrong:
  * date-picker days are `td[data-day="YYYY-MM-DD"] button`; the picker opens on
    the current month and only "Mes anterior" is ever needed (no future dates)
  * what was picked is read back from the dialog's hidden input,
    "23-11-2026:29-11-2026" (no leading zeros), before "Generar" is pressed
  * the type cell says "Por venta" in Mexico and "Por operación" elsewhere; only
    "liberación" is told apart, anything else is the sales report
"""
import datetime
import os
import re
import shutil
import time

from core import browser_kit
from core.browser_kit import PageError
from platforms.mercadolibre.conciliation import periods

LIST_PATH = "/reconciliations/overview/reports?page=%d&type=by_sale%%2Cby_money_release"
MAX_PAGES = 12                 # 10 reports a page: far more than a year of weeks is on later pages
READY, PENDING = "ready", "pending"

# Months as the table abbreviates them. Peru writes September "set"; Chile's page
# (interface in Spanish) writes its dates in Portuguese: "1/dez/2026" (2026-12-03).
MONTHS = {"ene": 1, "feb": 2, "mar": 3, "abr": 4, "may": 5, "jun": 6, "jul": 7, "ago": 8,
          "sep": 9, "set": 9, "sept": 9, "oct": 10, "nov": 11, "dic": 12,
          "jan": 1, "fev": 2, "mai": 5, "out": 10, "dez": 12}
AVAILABILITY_PATH = "/reconciliations/overview/api/reports/availability"
JS_AVAILABILITY = """
var cb = arguments[arguments.length - 1];
fetch(arguments[0], {credentials: 'include'}).then(function(r){ return r.json(); })
  .then(function(j){ cb(j); }).catch(function(e){ cb(null); });
"""
PERIOD_RE = re.compile(r"(\d{1,2})/([a-záéíóú]+)\.?/(\d{4})\s+a\s+(\d{1,2})/([a-záéíóú]+)\.?/(\d{4})", re.I)

JS_ROWS = """
return [...document.querySelectorAll('tbody tr')].map(function(r){
  return [...r.querySelectorAll('td')].map(function(c){
    return (c.innerText||'').trim().replace(/\\s+/g,' ');});});
"""
JS_HAS_GENERATE = """
return [...document.querySelectorAll('button')].some(function(b){
  return /^generar reporte$/i.test((b.innerText||'').trim());});
"""
JS_MODAL_INPUT = """
var i=document.querySelector('.report-generation-modal input[hidden], .andes-modal input[hidden]');
return i ? i.value : null;
"""
JS_MODAL_OPEN = "return !!document.querySelector('.report-generation-modal, .andes-modal');"
JS_RADIOS = """
return [...document.querySelectorAll('.andes-modal input[type=radio]')]
       .filter(function(i){return i.checked;}).map(function(i){return i.value;});
"""


def parse_period(text):
    """'23/nov/2026 a 29/nov/2026' -> (date, date); None when it is not a period."""
    m = PERIOD_RE.search(text or "")
    if not m:
        return None
    try:
        a = datetime.date(int(m.group(3)), MONTHS[m.group(2).lower()], int(m.group(1)))
        b = datetime.date(int(m.group(6)), MONTHS[m.group(5).lower()], int(m.group(4)))
    except (KeyError, ValueError):
        return None
    return a, b


def kind_of(text):
    """The type cell -> by_sale / by_money_release."""
    return periods.BY_RELEASE if re.search(r"liberaci", text or "", re.I) else periods.BY_SALE


def state_of(text):
    """The state cell -> READY / PENDING / the cell's own text for anything else."""
    t = (text or "").strip().upper()
    if t.startswith("DISPONIBLE"):
        return READY
    if "GENERANDO" in t or "PROCESANDO" in t or "PENDIENTE" in t or "GERANDO" in t or "PROGRAMADO" in t:
        return PENDING
    return text or ""


def parse_rows(cells):
    """The table's rows (lists of cell texts) -> [{index, d0, d1, kind, state, created}].
    Rows that are not a report (an empty-state line) are left out."""
    out = []
    for i, row in enumerate(cells or []):
        if len(row) < 3:
            continue
        p = parse_period(row[0])
        if not p:
            continue
        out.append({"index": i, "d0": p[0], "d1": p[1], "kind": kind_of(row[1]),
                    "state": state_of(row[2]), "created": row[3] if len(row) > 3 else ""})
    return out


def picker_value(d0, d1):
    """What the dialog's hidden input holds for a range: '23-11-2026:29-11-2026'."""
    return "%d-%d-%d:%d-%d-%d" % (d0.day, d0.month, d0.year, d1.day, d1.month, d1.year)


# ------------------------------------------------------------------ the page

def open_list(d, host, page=1, settle=8):
    """Open the report list. Raises PageError when the store has no Conciliación
    section (MercadoLibre is rolling it out) or the page did not load."""
    d.get(host + LIST_PATH % page)
    ok = browser_kit.wait_for(lambda: d.execute_script(JS_HAS_GENERATE), timeout=40)
    if not ok:
        raise PageError("没有打开「Conciliación」报表页（当前地址 %s）：这家店可能还没有这个功能，"
                        "或者页面没加载出来" % (d.current_url or "")[:120])
    time.sleep(settle)                       # the table fills after the button is there


def store_prepared(d):
    """Whether MercadoLibre has prepared this store's data for the reports (the
    page's availability answer, `isProcessed`). True when the page does not say:
    only a clear "no" changes what the run does.

    A store that is not prepared takes the request, lists the report as
    generating and leaves it there for hours (Tecnohub_CL, 2026-12-03: status
    SCHEDULED, no data dates), where a prepared store answers in seconds."""
    try:
        d.set_script_timeout(30)
        answer = d.execute_async_script(JS_AVAILABILITY, AVAILABILITY_PATH)
    except Exception:                        # noqa: BLE001 — not knowing is not a "no"
        return True
    return not (isinstance(answer, dict) and answer.get("isProcessed") is False)


def rows(d):
    return parse_rows(d.execute_script(JS_ROWS))


def find(d, host, kind, d0, d1, pages=MAX_PAGES, here_first=True):
    """The row of (kind, d0, d1), looking through the pages: (page, row) or None.
    Leaves the browser on the page where the row is."""
    if here_first:
        for r in rows(d):
            if (r["kind"], r["d0"], r["d1"]) == (kind, d0, d1):
                return None, r
    for page in range(1, pages + 1):
        open_list(d, host, page, settle=5)
        found = rows(d)
        for r in found:
            if (r["kind"], r["d0"], r["d1"]) == (kind, d0, d1):
                return page, r
        if len(found) < 10:                  # a short page is the last one
            break
    return None


def _button(d, scope, label):
    for b in d.find_elements("css selector", scope + " button"):
        if (b.text or "").strip().lower() == label:
            return b
    return None


def _pick_day(d, value):
    sel = 'td[data-day="%s"]:not([data-outside]) button' % value.isoformat()
    for _ in range(14):                      # back at most 14 months
        if d.find_elements("css selector", sel):
            break
        prev = d.find_elements("css selector", ".andes-datepicker__button--previous")
        if not prev or prev[0].get_attribute("disabled") is not None:
            raise PageError("日期选择器里翻不到 %s" % value)
        prev[0].click()
        time.sleep(0.6)
    else:
        raise PageError("日期选择器里翻不到 %s" % value)
    b = d.find_elements("css selector", sel)[0]
    if b.get_attribute("disabled") is not None:
        raise PageError("日期选择器里 %s 不可选（平台只给到昨天为止的数据）" % value)
    browser_kit.real_click(d, b)
    time.sleep(0.8)


def generate(d, kind, d0, d1):
    """Fill the "Generar reporte" dialog and press its button. The caller is on
    the list page. Raises PageError when the dialog does not hold what was asked."""
    b = _button(d, "", "generar reporte")
    if b is None:
        raise PageError("页面上没有「Generar reporte」按钮")
    browser_kit.real_click(d, b)
    if not browser_kit.wait_for(lambda: d.execute_script(JS_MODAL_OPEN), timeout=15):
        raise PageError("点了「Generar reporte」，对话框没有出现")
    time.sleep(1.5)
    try:
        if kind == periods.BY_RELEASE:
            card = d.find_elements("css selector", '.andes-modal label[data-testid="card-by-money-release"]')
            if not card:
                raise PageError("对话框里没有「Por liberación de dinero」这一项")
            browser_kit.real_click(d, card[0])
            time.sleep(0.6)
        picked = d.execute_script(JS_RADIOS)
        if picked != [kind]:
            raise PageError("对话框里选中的报表类型是 %s，要的是 %s" % (picked, kind))
        trigger = d.find_elements("css selector", ".andes-modal .andes-datepicker__trigger")
        if not trigger:
            raise PageError("对话框里没有日期选择器")
        browser_kit.real_click(d, trigger[0])
        time.sleep(1.5)
        _pick_day(d, d0)
        _pick_day(d, d1)
        time.sleep(0.8)
        got, want = d.execute_script(JS_MODAL_INPUT), picker_value(d0, d1)
        if got != want:
            raise PageError("日期选择器里选成了 %r，要的是 %r" % (got, want))
        go = _button(d, ".andes-modal", "generar reporte")
        if go is None or go.get_attribute("disabled") is not None:
            raise PageError("对话框里的「Generar reporte」按钮不可用")
        browser_kit.real_click(d, go)
    except Exception:
        _close_modal(d)
        raise
    if not browser_kit.wait_for(lambda: not d.execute_script(JS_MODAL_OPEN), timeout=30):
        text = d.execute_script("var m=document.querySelector('.andes-modal'); return m?m.innerText:'';") or ""
        _close_modal(d)
        raise PageError("点了生成，对话框没有关闭：%s" % " ".join(text.split())[-160:])
    time.sleep(2)


def _close_modal(d):
    try:
        x = d.find_elements("css selector", ".andes-modal__close-button")
        if x:
            x[0].click()
            time.sleep(1)
    except Exception:                        # noqa: BLE001 — closing is best effort
        pass


def wait_ready(d, host, kind, d0, d1, timeout=600, poll=6, reload_every=30):
    """Wait until the row of (kind, d0, d1) is ready. Returns the row; raises
    PageError when it never shows or never turns ready.

    The page refreshes a generating row by itself, so the row is first read
    where the browser is; every `reload_every` seconds the list is loaded anew,
    in case the page stopped refreshing (a row that stays "GENERANDO" on screen
    while the report is in fact ready)."""
    end, last, hit, loaded = time.time() + timeout, None, None, time.time()
    while time.time() < end:
        fresh = time.time() - loaded >= reload_every
        hit = find(d, host, kind, d0, d1, pages=2, here_first=not fresh)   # a new report is on page 1
        if fresh:
            loaded = time.time()
        if hit and hit[1]["state"] == READY:
            return hit[1]
        if hit and hit[1]["state"] != last:
            last = hit[1]["state"]
            print("      状态：%s" % state_zh(last))
        time.sleep(poll)
    if not hit:
        raise PageError("申请了报表，但列表里一直没有出现这一行")
    raise PageError("报表等了 %d 秒还没生成好（状态：%s）。它留在店铺的报表列表里，下次运行会直接去取"
                    % (timeout, state_zh(hit[1]["state"])))


def state_zh(state):
    return {READY: "可下载", PENDING: "生成中"}.get(state, state)


def is_workbook(path):
    """A real .xlsx starts with the zip signature. MercadoLibre has served error
    pages under an .xlsx name (the stock reports of 2026-10-30): such a file is
    not a download."""
    try:
        with open(path, "rb") as fh:
            return fh.read(4) == b"PK\x03\x04"
    except OSError:
        return False


def download(d, row, out_dir, timeout=180):
    """Click the row's "Descargar" and bring the file into `out_dir`. Returns
    the file name. The browser must be on the page showing `row`."""
    trs = d.find_elements("css selector", "tbody tr")
    if row["index"] >= len(trs):
        raise PageError("列表变了，找不到要下载的那一行")
    links = [a for a in trs[row["index"]].find_elements("css selector", 'a[data-action="DOWNLOAD"], a, button')
             if "descargar" in (a.text or "").strip().lower()]
    if not links:
        raise PageError("这一行没有「Descargar」")
    # Into a scratch folder first: a second download of the same report would
    # land as "name (1).xlsx" next to the first one.
    tmp = os.path.join(out_dir, "_incoming")
    shutil.rmtree(tmp, ignore_errors=True)
    browser_kit.set_download_dir(d, tmp)
    try:
        before = browser_kit.snapshot(tmp)
        d.execute_script("arguments[0].scrollIntoView({block:'center'})", links[0])
        time.sleep(0.5)
        browser_kit.real_click(d, links[0])
        new = browser_kit.wait_new_files(tmp, before, timeout=timeout, settle=3, start_timeout=60)
        if not new:
            raise PageError("点了「Descargar」，60 秒内没有文件开始下载")
        if len(new) > 1:
            raise PageError("点了一次「Descargar」，却下来了 %d 个文件：%s" % (len(new), "、".join(new)))
        name = new[0]
        src = os.path.join(tmp, name)
        if not is_workbook(src):
            size = os.path.getsize(src)
            os.remove(src)
            raise PageError("下载到的 %s 不是 Excel 文件（%d 字节，多半是平台的报错页），没有保留" % (name, size))
        os.replace(src, os.path.join(out_dir, name))
        return name
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
        browser_kit.set_download_dir(d, out_dir)


def fetch(d, host, out_dir, kind, d0, d1, timeout=600):
    """One report into `out_dir`: use the existing one or generate it, wait,
    download. Returns {"file", "generated", "created"}; raises PageError."""
    open_list(d, host)
    hit = find(d, host, kind, d0, d1)
    generated = False
    if hit is None:
        open_list(d, host, settle=4)
        generate(d, kind, d0, d1)
        generated = True
        print("      已申请生成")
    elif hit[1]["state"] == READY:
        print("      列表里已有这份报表（生成于 %s）" % hit[1]["created"])
    if hit and hit[1]["state"] == READY:
        row = hit[1]
    elif not store_prepared(d):
        raise PageError("美客多还没有为这家店准备好对账数据（平台侧处理中）：报表已排队，"
                        "留在店铺的报表列表里，准备好后下次运行会直接取到")
    else:
        row = wait_ready(d, host, kind, d0, d1, timeout)
    name = download(d, row, out_dir)
    return {"file": name, "generated": generated, "created": row["created"]}
