# -*- coding: utf-8 -*-
"""The weekly reconciliation run as a run of core/runlog.py (log, summary, lock,
stop), the window's 对账报表 tab and the weekly scheduled task. No store is
opened and no real task is registered: child commands are small python -c
programs, the window is the fake tkinter of tests/fake_tk.py."""
import datetime
import io
import json
import os
import sys

import pytest

import fake_tk
from core import run_monthly as RM
from core import region_choice as RC
from core import runlog, scope, store_config
from core import win_tasks as W
from platforms.mercadolibre.conciliation import choice as WC
from platforms.mercadolibre.conciliation import run_weekly

D = datetime.date
CFG = {"default": "BOCINA_SM",
       "allowed": ["BOCINA_SM", "EWTTO_SM", "Tecnohub_CL", "Andes_CL", "AIS_CL-Fala"],
       "catalog": {"BOCINA_SM": {"platform": "ML", "country": "MX"},
                   "EWTTO_SM": {"platform": "ML", "country": "MX"},
                   "Tecnohub_CL": {"platform": "ML", "country": "CL"},
                   "Andes_CL": {"platform": "ML", "country": "CL"},
                   "AIS_CL-Fala": {"platform": "FA", "country": "CL"}},
       "batches": {"ML-MX": ["BOCINA_SM", "EWTTO_SM"], "ML-CL": ["Tecnohub_CL", "Andes_CL"],
                   "FA-CL": ["AIS_CL-Fala"]}}


@pytest.fixture
def cfg(monkeypatch):
    d = json.loads(json.dumps(CFG))
    monkeypatch.setattr(store_config, "_stores", lambda: d)
    return d


@pytest.fixture
def logs(tmp_path, monkeypatch):
    d = str(tmp_path / "logs")
    monkeypatch.setattr(runlog, "LOG_DIR", d)
    monkeypatch.setattr(RM, "LOCK", os.path.join(d, "monthly.lock"))
    return d


def py(code):
    return [sys.executable, "-c", code]


def plan(region, stores, commands, label="对账 2026-W48"):
    return {"region": region, "stores": stores, "label": label, "head": "对账周报：%s" % region,
            "commands": commands}


def summary_of(logs):
    names = [n for n in os.listdir(os.path.join(logs, "runs")) if n.endswith(".json")]
    assert len(names) == 1
    with io.open(os.path.join(logs, "runs", names[0]), encoding="utf-8") as f:
        return names[0][:-5], json.load(f)


# ------------------------------------------------------------------ countries and stores

def test_regions_and_stores_of_the_run(cfg):
    assert run_weekly.regions_of("all") == ["MX", "CL"]            # Peru has no store here
    assert run_weekly.regions_of("cl,mx") == ["CL", "MX"]
    with pytest.raises(store_config.StoreConfigError):
        run_weekly.regions_of("XX")
    a = run_weekly.parse_args(["--region", "MX,CL", "--stores", "Andes_CL"])
    # a country none of the named stores belongs to runs all of its stores (the window's rule)
    assert run_weekly.stores_of(a, "MX", multi=True) == ["BOCINA_SM", "EWTTO_SM"]
    assert run_weekly.stores_of(a, "CL", multi=True) == ["Andes_CL"]
    with pytest.raises(store_config.StoreConfigError):               # one country: a foreign store is an error
        run_weekly.stores_of(run_weekly.parse_args(["--region", "MX", "--stores", "Andes_CL"]))
    with pytest.raises(store_config.StoreConfigError):               # a store of a country that is not in the run
        run_weekly.build_plans(run_weekly.parse_args(["--region", "MX,PE", "--stores", "Andes_CL"]))


def test_plans_one_per_country_with_their_own_week(cfg, monkeypatch):
    from platforms.mercadolibre.conciliation import run_downloads
    monkeypatch.setattr(run_downloads, "site_today", lambda site: D(2026, 12, 4))
    plans = run_weekly.build_plans(run_weekly.parse_args(["--region", "ALL"]))
    assert [(p["region"], p["stores"], p["label"]) for p in plans] == [
        ("MX", ["BOCINA_SM", "EWTTO_SM"], "对账 2026-W48"), ("CL", ["Tecnohub_CL", "Andes_CL"], "对账 2026-W48")]
    assert [w for w, _c in plans[0]["commands"]] == ["下载", "出表"]
    month = run_weekly.build_plans(run_weekly.parse_args(["--region", "MX", "--month", "last", "--reports-only"]))
    assert month[0]["label"] == "对账月结 2026-11" and [w for w, _c in month[0]["commands"]] == ["出表"]
    assert month[0]["commands"][0][1][-4:] == ["--from", "2026-11-01", "--to", "2026-11-30"]


# ------------------------------------------------------------------ the run itself

def test_a_run_writes_the_run_log_and_summary_and_frees_the_lock(logs):
    a = run_weekly.parse_args(["--region", "MX", "--entrance", "manual"])
    code = run_weekly.execute(a, [plan("MX", ["S1"], [
        ("下载", py("print('# [1/1] S1'); print('    + Reporte.xlsx')")),
        ("出表", py("print('  S1  S1_财务报表_对账基准_2026-11-23_至_2026-11-29.xlsx（暂定）')"))])])
    assert code == 0
    run_id, doc = summary_of(logs)
    assert run_id.endswith("_manual") and doc["kind"] == "weekly" and doc["status"] == "done"
    assert doc["region"] == "MX" and doc["month"] == "对账 2026-W48" and doc["exit"] == 0
    assert [(s["step"], s["code"]) for s in doc["steps"]] == [("download", 0), ("report", 0)]
    assert runlog.active_run(logs) is None and not os.path.exists(RM.LOCK)
    with io.open(os.path.join(logs, "runs", run_id + ".log"), encoding="utf-8") as f:
        recs = [runlog.parse_line(line.rstrip("\n")) for line in f]
    assert all(recs)                                                 # every line is in the six-column format
    row = [r for r in recs if r["message"].strip().startswith("+ Reporte.xlsx")][0]
    assert (row["entrance"], row["step"], row["store"]) == ("手动", "下载", "S1")
    # the window: the run reads as a finished weekly run, in its own words
    st = runlog.run_state(run_id, logs)
    assert st["state"] == "finished" and st["text"] == "全部正常" and st["month"] == "对账 2026-W48"
    assert "对账 2026-W48" in runlog.run_label({"run_id": run_id, "when": datetime.datetime.now(),
                                                "entrance": "manual"}, logs)


def test_a_failed_download_does_not_build_from_old_files(logs):
    a = run_weekly.parse_args(["--region", "MX"])
    code = run_weekly.execute(a, [plan("MX", ["S1"], [
        ("下载", py("import sys; print('紫鸟客户端错误：没起来'); sys.exit(2)")),
        ("出表", py("print('must not run')"))])])
    _id, doc = summary_of(logs)
    assert code == 2 and doc["status"] == "failed" and [s["step"] for s in doc["steps"]] == ["download"]
    assert doc["attention"] and "没有接着出表" in doc["attention"][0]
    assert not os.path.exists(RM.LOCK)


def test_a_check_that_fails_is_exit_1_and_the_next_country_still_runs(logs):
    a = run_weekly.parse_args(["--region", "MX,CL"])
    code = run_weekly.execute(a, [
        plan("MX", ["S1"], [("出表", py("import sys; print('  S1 x.xlsx  ← [失败] 检查未通过：a'); sys.exit(1)"))]),
        plan("CL", ["S2"], [("出表", py("print('  S2 y.xlsx')"))])])
    run_id, doc = summary_of(logs)
    assert code == 1 and doc["region"] == "MX,CL"
    assert [(r["region"], r["exit"]) for r in doc["regions"]] == [("MX", 1), ("CL", 0)]
    with io.open(os.path.join(logs, "runs", run_id + ".log"), encoding="utf-8") as f:
        text = f.read()
    assert "[MX]   S1 x.xlsx" in text and "[CL]   S2 y.xlsx" in text      # every line says its country
    assert "退出码 1 —— 跑完了，但有需要看的项" in text


def test_the_lock_of_another_run_skips_a_manual_run_and_a_scheduled_one_waits(logs, monkeypatch):
    os.makedirs(logs)
    with io.open(RM.LOCK, "w", encoding="utf-8") as f:
        f.write("pid=%d 起于 x" % os.getpid())                        # a live run holds it
    a = run_weekly.parse_args(["--region", "MX", "--entrance", "manual"])
    assert run_weekly.wait_hours(a) == 0
    assert run_weekly.execute(a, [plan("MX", ["S1"], [("出表", py("print('no')"))])]) == 5
    _id, doc = summary_of(logs)
    assert doc["status"] == "skipped" and doc["steps"] == []
    assert os.path.exists(RM.LOCK)                                   # not ours: left alone

    # scheduled: asks again until the other run lets go
    assert run_weekly.wait_hours(run_weekly.parse_args(["--region", "MX", "--entrance", "scheduled"])) == 8
    naps = []

    def nap(seconds):
        naps.append(seconds)
        os.remove(RM.LOCK)                                           # the monthly run ended meanwhile

    said = []

    class Log(object):
        def write(self, step, level, text, store=None):
            said.append(text)

        def warn(self, step, text):
            said.append(text)

    assert run_weekly.acquire(Log(), 8.0, "x_scheduled", sleep=nap) is True
    assert naps == [run_weekly.WAIT_POLL] and any("先等着" in t for t in said)
    RM.release()


def test_weekly_runs_do_not_count_as_a_market_s_last_monthly_run(logs):
    a = run_weekly.parse_args(["--region", "MX"])
    run_weekly.execute(a, [plan("MX", ["S1"], [("出表", py("print('ok')"))])])
    assert scope.last_results(logs) == {}


# ------------------------------------------------------------------ the tab's rules

def test_the_weeks_offered_are_closed_ones_newest_first():
    got = WC.weeks(D(2026, 12, 4), n=3)
    assert got == ["2026-W48（11-23 至 11-29）", "2026-W47（11-16 至 11-22）", "2026-W46（11-09 至 11-15）"]
    # Monday here is still Sunday in the Americas: last week is not offered yet
    assert WC.weeks(D(2026, 11, 30), n=1) == ["2026-W47（11-16 至 11-22）"]
    assert WC.weeks(D(2026, 12, 1), n=1) == ["2026-W48（11-23 至 11-29）"]
    assert WC.week_code(got[0]) == "2026-W48"


def test_the_command_of_each_choice():
    assert WC.command("py", WC.AUTO, "ALL")[2:] == [WC.RUNNER, "--region", "ALL", "--entrance", "manual"]
    assert WC.command("py", WC.WEEK, "MX", ["S1"], week="2026-W47（11-16 至 11-22）")[3:] == [
        "--region", "MX", "--entrance", "manual", "--week", "2026-W47", "--no-mtd", "--stores", "S1"]
    assert WC.command("py", WC.MONTH, "MX,CL", month="2026-11", reports_only=True)[3:] == [
        "--region", "MX,CL", "--entrance", "manual", "--month", "2026-11", "--reports-only"]
    # what the tab builds is what run_weekly understands
    a = run_weekly.parse_args(WC.command("py", WC.MONTH, "MX", month="2026-11", reports_only=True)[3:])
    assert (a.month, a.reports_only, a.entrance) == ("2026-11", True, "manual")
    assert WC.task_args("ALL") == "--region ALL --entrance scheduled"
    assert WC.args_region(WC.task_args("MX,CL")) == "MX,CL" and WC.args_region("") == "ALL"


def test_the_weekly_task_is_a_weekly_trigger_on_run_weekly_cmd():
    x = W.task_xml(WC.task_args("ALL"), hour=22, minute=0, weekday="Monday", runner=WC.RUNNER_CMD,
                   description=WC.TASK_DESCRIPTION, time_limit=WC.TIME_LIMIT, who="PC\\meli")
    assert "<ScheduleByWeek><DaysOfWeek><Monday/></DaysOfWeek><WeeksInterval>1</WeeksInterval>" in x
    assert "ScheduleByMonth" not in x and "run_weekly.cmd</Command>" in x
    assert "<Arguments>--region ALL --entrance scheduled</Arguments>" in x and "PT12H" in x
    # read back the way Windows exports it
    st = W.parse_state({"EXISTS": "1", "XML": x.replace("<Monday/>", " <Monday /> ")})
    assert st["WEEKDAYS"] == ["Monday"] and st["TIME"] == "22:00" and st["DAYS"] == []
    assert WC.task_when(st) == "每周一 22:00" and WC.task_when(None) == "未登记"
    with pytest.raises(ValueError):
        W.task_xml(weekday="Lunes", who="x")
    # the monthly task is what it was
    monthly = W.task_xml(day=15, who="PC\\meli")
    assert "ScheduleByMonth" in monthly and "run_monthly.cmd</Command>" in monthly
    assert W.parse_state({"EXISTS": "1", "XML": monthly})["WEEKDAYS"] == []


# ------------------------------------------------------------------ the window

@pytest.fixture
def app(tmp_path, monkeypatch, cfg):
    saved = fake_tk.install()
    fake_tk.ANSWERS[:] = []
    fake_tk.SHOWN[:] = []
    try:
        logs = str(tmp_path / "logs")
        monkeypatch.setattr(runlog, "LOG_DIR", logs)
        from core import entrance
        monkeypatch.setattr(entrance, "SETTINGS", str(tmp_path / "gui_settings.json"))
        spawned = []

        class P(object):
            returncode = None

            def poll(self):
                return None

        monkeypatch.setattr(runlog, "spawn_detached",
                            lambda cmd, cwd=None, stderr_path=None: spawned.append(cmd) or P())
        from core import app as app_mod
        monkeypatch.setattr(app_mod, "LOG_DIR", logs)
        a = app_mod.App(fake_tk.Tk(), tab="weekly")
        a.spawned = spawned
        yield a
    finally:
        fake_tk.uninstall(saved)


def test_the_tab_lists_mercadolibre_only_and_starts_the_weekly_run(app):
    tv = app.weekly_picker.tv
    assert tv.get_children("") == ("p:ML",)                          # Falabella has no such report
    assert tv.get_children("p:ML") == ("u:MX", "u:CL")
    assert app.weekly_scope_var.get() == "已选：美客多：墨西哥 2 家、智利 2 家 —— 共 4 家　｜　出：上周 + 本月至今"
    assert app.weekly_week.cget("state") == "disabled" and app.weekly_month.cget("state") == "disabled"
    fake_tk.ANSWERS[:] = [True]
    app.btn_weekly.invoke()
    kind, title, text = fake_tk.SHOWN[-1]
    assert kind == "askokcancel" and title == "下载对账报表并出表"
    assert "会依次打开这 4 家店" in text and "通知邮件" in text
    assert app.spawned[-1][2].endswith("run_weekly.py")
    assert app.spawned[-1][3:] == ["--region", "ALL", "--entrance", "manual"]
    # a run is starting: every button that starts one is off, on this tab and on the monthly one
    assert app.btn_weekly.cget("state") == "disabled" and app.btn_weekly_report.cget("state") == "disabled"
    assert app.btn_run.cget("state") == "disabled"


def test_month_close_for_one_store_from_the_files_on_disk(app):
    app.weekly_picker.set_all(False)
    assert app.btn_weekly.cget("state") == "disabled"
    app.btn_weekly.invoke()
    assert app.spawned == []
    app.weekly_picker.toggle("s:MX:EWTTO_SM")
    app.weekly_mode.set(WC.MONTH)
    app._weekly_changed()
    assert app.weekly_month.cget("state") == "readonly"
    assert app.weekly_scope_var.get().endswith("出：%s 整月（月结）" % app.months[0])
    fake_tk.ANSWERS[:] = [False]
    app.btn_weekly_report.invoke()
    assert app.spawned == []                                         # cancelled
    fake_tk.ANSWERS[:] = [True]
    app.btn_weekly_report.invoke()
    assert "不打开店铺" in fake_tk.SHOWN[-1][2]
    assert app.spawned[-1][3:] == ["--region", "MX", "--entrance", "manual", "--month", app.months[0],
                                   "--stores", "EWTTO_SM", "--reports-only"]


def test_a_monthly_run_in_progress_locks_the_tab(app):
    assert app.btn_weekly.cget("state") == "normal"
    app._lock(True)
    assert app.btn_weekly.cget("state") == "disabled" and app.btn_weekly_report.cget("state") == "disabled"
    app._lock(False)
    assert app.btn_weekly.cget("state") == "normal"


def test_the_weekly_task_takes_the_mercadolibre_countries_ticked_for_automation(app, monkeypatch):
    got = {}
    monkeypatch.setattr(W, "install", lambda name, xml: got.update(name=name, xml=xml) or (0, ""))
    monkeypatch.setattr(W, "current_user", lambda: "PC\\meli")
    monkeypatch.setattr(os.path, "exists", lambda p, real=os.path.exists: True if p == WC.RUNNER_CMD else real(p))
    ran = []
    monkeypatch.setattr(app, "_work", lambda fn, done, label="", lock=True: ran.append((fn(), done)))
    for btn in app.weekly_task_buttons:                              # off on this box: tasks are a Windows thing
        btn.configure(state="normal")
    # the automation page's own scope: Falabella is ticked too, but has no such report
    assert app.sched_picker.tv.get_children("") == ("p:ML", "p:FA")
    app.weekly_day.set("周二")
    app.weekly_hour.set(3)
    fake_tk.ANSWERS[:] = [True]
    app.btn_weekly_install.invoke()
    assert "以后每周二 03:00" in fake_tk.SHOWN[-1][2] and "墨西哥 2 家、智利 2 家" in fake_tk.SHOWN[-1][2]
    assert "Falabella" not in fake_tk.SHOWN[-1][2]
    assert got["name"] == "对账周报" and "<Tuesday/>" in got["xml"] and "T03:00:00" in got["xml"]
    assert "<Arguments>--region ALL --entrance scheduled</Arguments>" in got["xml"]
    # only Chile ticked for automation: the weekly task takes Chile
    app.sched_picker.set_all(False)
    app.sched_picker.toggle("u:CL")
    fake_tk.ANSWERS[:] = [True]
    app.btn_weekly_install.invoke()
    assert "<Arguments>--region CL --entrance scheduled</Arguments>" in got["xml"]
    # no MercadoLibre country ticked: nothing to register
    app.sched_picker.set_all(False)
    app.sched_picker.toggle("u:FA-CL")
    n = len(ran)
    app.btn_weekly_install.invoke()
    assert len(ran) == n and fake_tk.SHOWN[-1][0] == "showwarning"
    # the state read back from Windows is shown
    app._show_weekly_task({WC.TASK: W.parse_state({"EXISTS": "1", "XML": got["xml"], "NEXT": "2026-12-08 03:00",
                                                   "LAST": "", "RESULT": "0"})})
    assert app.weekly_task_head.get() == "✓ 已设置：每周二 03:00 自动跑。"
    assert "会跑：美客多：智利 2 家" in app.weekly_task_detail.get()
    app._show_weekly_task({WC.TASK: None})
    assert app.weekly_task_head.get() == "还没有设置每周自动运行。"


def test_the_monthly_task_of_the_same_reports_takes_the_whole_previous_month(app, monkeypatch):
    got = {}
    monkeypatch.setattr(W, "install", lambda name, xml: got.update(name=name, xml=xml) or (0, ""))
    monkeypatch.setattr(W, "current_user", lambda: "PC\\meli")
    monkeypatch.setattr(os.path, "exists", lambda p, real=os.path.exists: True if p == WC.RUNNER_CMD else real(p))
    ran = []
    monkeypatch.setattr(app, "_work", lambda fn, done, label="", lock=True: ran.append((fn(), done)))
    for btn in app.weekly_task_buttons:
        btn.configure(state="normal")
    assert app.concil_days.get() == "2" and app.concil_hour.get() == 20
    app.concil_days.set("0")                                         # not a day of the month
    app.btn_concil_month_install.invoke()
    assert fake_tk.SHOWN[-1][0] == "showwarning" and ran == []
    app.concil_days.set("2, 12")
    fake_tk.ANSWERS[:] = [True]
    app.btn_concil_month_install.invoke()
    assert "以后每月 2、12 号 20:00" in fake_tk.SHOWN[-1][2] and "上个月整月" in fake_tk.SHOWN[-1][2]
    assert got["name"] == "对账月结" and "<Day>2</Day><Day>12</Day>" in got["xml"]
    assert "run_weekly.cmd</Command>" in got["xml"]
    assert "<Arguments>--region ALL --entrance scheduled --month last</Arguments>" in got["xml"]
    # what the task passes is a month close of the previous month for run_weekly
    a = run_weekly.parse_args(WC.month_task_args("MX,CL").split())
    assert (a.region, a.month, a.entrance) == ("MX,CL", "last", "scheduled") and run_weekly.wait_hours(a) == 8
    st = W.parse_state({"EXISTS": "1", "XML": got["xml"], "NEXT": "2027-01-02 20:00", "LAST": "", "RESULT": "0"})
    app._show_weekly_task({WC.TASK: None, WC.MONTH_TASK: st})
    assert app.concil_month_head.get() == "✓ 已设置：每月 2、12 号 20:00 自动出上个月整月的。"
    assert app.weekly_task_head.get() == "还没有设置每周自动运行。"
    app._show_weekly_task({WC.TASK: None, WC.MONTH_TASK: None})
    assert app.concil_month_head.get() == "还没有设置每月自动出月结。"
    fake_tk.ANSWERS[:] = [True]
    app.btn_concil_month_delete.invoke()
    assert fake_tk.SHOWN[-1][0] == "showinfo"                        # nothing registered: nothing to remove


def test_the_legacy_section_shows_only_when_this_pc_has_a_legacy_task(app):
    assert not app.legacy_section.winfo_ismapped()
    mx = {"EXISTS": "1", "STATE": "Ready", "ARGS": "--entrance scheduled", "DAY": "15", "DAYS": [15],
          "TIME": "02:00", "RESULT": "0"}
    states = dict((name, None) for _r, name in RC.legacy_tasks())
    states[RC.ALL_TASK] = None
    states[RC.task_name("MX")] = mx
    app._show_schedule(states)
    assert app.legacy_section.winfo_ismapped()
    states[RC.task_name("MX")] = None
    app._show_schedule(states)
    assert not app.legacy_section.winfo_ismapped()


# ------------------------------------------------------------------ the month close inside the monthly run

from platforms.mercadolibre.conciliation import month_close                         # noqa: E402


def test_month_close_plan_for_a_mercadolibre_country(cfg, monkeypatch):
    assert month_close.plan("FA-CL", "2026-11", ["AIS_CL-Fala"], "both")["skip"]
    assert month_close.plan("MX", "2026-11", ["S1"], "download")["skip"]
    # the month is not over there yet
    assert "还没过完" in month_close.plan("MX", "2026-11", ["S1"], "both", today=D(2026, 11, 30))["skip"]
    p = month_close.plan("MX", "2026-11", ["BOCINA_SM", "EWTTO_SM"], "both", out_dir="/out", today=D(2026, 12, 3))
    assert [(k, c[3].rsplit(".", 1)[-1]) for k, _l, c in p["commands"]] == [
        ("conciliation_download", "run_downloads"), ("conciliation_report", "run_reports")]
    dl, rp = p["commands"][0][2], p["commands"][1][2]
    assert dl[4:] == ["--stores", "BOCINA_SM", "EWTTO_SM", "--from", "2026-11-01", "--to", "2026-11-30"]
    assert rp[-2:] == ["--reports-root", "/out"] and p["minutes"] == 60
    # reports only: no store is opened, and only stores whose files are on disk are built
    monkeypatch.setattr(month_close, "stores_with_files", lambda stores, d0, d1: ["EWTTO_SM"])
    p = month_close.plan("MX", "2026-11", ["BOCINA_SM", "EWTTO_SM"], "report", today=D(2026, 12, 3))
    assert [k for k, _l, _c in p["commands"]] == ["conciliation_report"] and p["stores"] == ["EWTTO_SM"]
    monkeypatch.setattr(month_close, "stores_with_files", lambda stores, d0, d1: [])
    assert "还没有" in month_close.plan("MX", "2026-11", ["BOCINA_SM"], "report", today=D(2026, 12, 3))["skip"]


class _Log(object):
    def __init__(self):
        self.lines = []
        self.path = None

    def write(self, step, level, text, store=None):
        self.lines.append((step, level, text))

    def info(self, step, text, store=None):
        self.write(step, runlog.INFO, text)

    def warn(self, step, text, store=None):
        self.write(step, runlog.WARN, text)


def _hook(monkeypatch, logs, commands, step="both", **kw):
    monkeypatch.setattr(RM, "CONCILIATION_WITH_FAKE_PLANS", True)
    monkeypatch.setattr(RM, "LOG_DIR", logs)
    monkeypatch.setattr(RM, "conciliation_plan",
                        lambda unit, month, stores, st, out: {"stores": stores, "minutes": 60, "commands": commands})
    args = RM.parse_args(["--region", "MX", "--step", step] + list(kw.get("argv", [])))
    log, rec = _Log(), {"steps": []}
    aborted = RM.conciliation_hook(log, args, "2026-11", "/out", "MX", ["S1"], "x_cli", rec, injected=True)
    return aborted, log, rec


def test_the_monthly_run_builds_the_month_close_after_its_reports(logs, monkeypatch):
    aborted, log, rec = _hook(monkeypatch, logs, [
        ("conciliation_download", "下载", py("print('# [1/1] S1')")),
        ("conciliation_report", "出表", py("print('  S1 x.xlsx（正式）')"))])
    assert not aborted and [(s["step"], s["code"]) for s in rec["steps"]] == [
        ("conciliation_download", 0), ("conciliation_report", 0)]
    assert "period_notes" not in rec
    # its steps do not pass for the monthly ones (exit texts, "did the report step run")
    assert not RM.report_ran(rec["steps"])


def test_a_month_close_that_fails_is_a_note_and_never_the_run_s_exit_code(logs, monkeypatch):
    aborted, log, rec = _hook(monkeypatch, logs, [
        ("conciliation_download", "下载", py("import sys; sys.exit(2)")),
        ("conciliation_report", "出表", py("print('must not run')"))])
    assert not aborted and [s["step"] for s in rec["steps"]] == ["conciliation_download"]
    assert "没有出表" in rec["period_notes"][0] and "对账报表" in rec["period_notes"][0]
    # a difference against the bill (exit 1 of the report step) is in the log, not on the to-do list
    aborted, log, rec = _hook(monkeypatch, logs, [("conciliation_report", "出表", py("import sys; sys.exit(1)"))])
    assert "period_notes" not in rec and any(level == runlog.WARN for _s, level, _t in log.lines)


def test_month_close_can_be_switched_off_and_is_skipped_with_fake_plans(logs, monkeypatch):
    aborted, log, rec = _hook(monkeypatch, logs, [("conciliation_report", "出表", py("print(1)"))],
                              argv=["--no-conciliation"])
    assert rec["steps"] == []
    monkeypatch.setattr(RM, "CONCILIATION_WITH_FAKE_PLANS", False)
    args = RM.parse_args(["--region", "MX"])
    assert RM.conciliation_hook(_Log(), args, "2026-11", "/out", "MX", ["S1"], "x_cli", rec, injected=True) is False
    assert rec["steps"] == []
