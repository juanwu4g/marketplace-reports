# CLAUDE.md — context for Claude Code sessions in this repo

## What this is

A system that downloads seller reports from marketplace back offices through the
Ziniao anti-detect browser and builds monthly financial workbooks (one per store,
one combined per country). MercadoLibre is done for Mexico, Chile and Peru; Falabella for Chile
(`platforms/falabella/`, market `FA-CL`); Amazon for Mexico (`platforms/amazon/`, market
`AZ-MX`, store `SM-Amazon` only — `PW-Amazon` is idle, never open it); Liverpool
for Mexico (`platforms/liverpool/`, market `LV-MX`, store `Liverpool Order 子账号(Nikki)` for
both sites; the portal sign-in comes from config.json `portal_login`). The
goal is to add more platforms (TikTok Shop, Temu, Falabella, Walmart, Amazon,
SHEIN …) to this same repo, each as `platforms/<name>/`, sharing `core/` and the
one window, with "sister" reports that look like one family.

The owner is not a developer: explain in plain words, give step-by-step commands
for git and deployment, and say which folder/branch you mean. Operators and
finance read Chinese; all UI text, logs and workbook labels are Simplified
Chinese. Developer docs are English.

## Read before changing anything

- `docs/ARCHITECTURE.md` — layout, run flow, invariants, extension points (§5 lists
  what must change when platform #2 arrives)
- `docs/NEW_PLATFORM_SOP.md` — the procedure for a new platform
- `docs/REPORT_FAMILY.md` — what every platform's workbook must look like
- `docs/PLATFORM_PLAYBOOK.zh.md` — lessons from MercadoLibre that hold on any platform
- `platforms/mercadolibre/README.md`, `FORMS.md` — the reference implementation

## Hard rules

- **Never open a store unless it is meant for this test.** The production machine
  runs the monthly job for real stores; opening a store someone or something is
  using breaks their session. Discovery and test runs happen in the Windows test
  VM (below), whose `config.json` allowlist holds only the stores being tested.
  Always pass explicit `--stores`; never start a batch without a store list.
- **Never commit `config.json` or anything under `downloads/` or `logs/`** (or the
  data folder of the new layout) — credentials and customer personal data. Tests
  use synthetic fixtures.
- **Folders come from `core/layout.py` only** (docs/DATA_LAYOUT.md). Old layout:
  data under `downloads/` and `logs/` in the code folder; new layout:
  `config.json` → `paths.data_root` (raw/, reports/, results/, work/, logs/).
  Never join "downloads" or "logs" onto ROOT in new code.
- **Numbers must not move silently.** `tests/test_golden.py` rebuilds real
  store-months (data outside git in `~/report-golden/`, private) cell by cell. Only
  rebaseline after the owner/finance accept a change. Accounting rule changes are
  the owner's decision — ask, don't decide.
- `run_monthly.cmd` stays at the root (scheduled tasks call it). `.cmd` files are
  ASCII only (Chinese messages go in `launcher/*.txt`).
- Don't push; the owner pushes (this box has no GitHub credentials). Commit only
  when asked or at clear checkpoints, as `JW <jw2021grad@gmail.com>` with a
  `Co-Authored-By: Claude …` trailer, on a feature branch, never on `main`.

## Commands

```
# tests (Ubuntu dev box)
.venv/bin/python -m pytest tests -q
cd pipelines && ../.venv/bin/python -m pytest tests -q   # the Mexican cleaning package
.venv/bin/python -m pytest tests/test_golden.py -rs   # see which golden cases ran

# Windows / production
.venv\Scripts\python run_monthly.py --region CL --stores "<store>" --month 2026-09
.venv\Scripts\python run_monthly.py --region FA-CL --stores "<store>" --month 2026-09   # Falabella Chile
.venv\Scripts\python run_monthly.py --region AZ-MX --stores SM-Amazon --month 2026-09     # Amazon Mexico
.venv\Scripts\python run_monthly.py --region LV-MX --stores "Liverpool Order 子账号(Nikki)" --month 2026-09   # Liverpool Mexico
run_weekly.cmd --region MX --stores "<store>"              # MercadoLibre Conciliación statement: last week + month to date
run_weekly.cmd --region MX --stores "<store>" --month last --reports-only   # month close from files on disk (opens nothing)
.venv\Scripts\python list_stores.py --mx|--cl|--pe       # lists, opens nothing
.venv\Scripts\python -m tools.probe_pages --store <name> --out <dir> <url> …
.venv\Scripts\python -m tools.probe_session --store <name> --cmd-dir <dir> --out <dir>

# new platform (dev box): scaffold, then register in core/markets.py by hand
.venv/bin/python -m tools.new_platform AZ amazon "亚马逊" MX
.venv/bin/python -m pytest tests/test_platform_contract.py -q
```

## Where things are (this machine)

- Branches: `main` (old), `unify-entrances` (Mexico refactor), `multi-region`
  (+ Chile, Peru, one window), `platform-core` (this folder: core/ + platforms/
  layout + docs). Each newer branch contains the older ones. Other folders on this
  box are worktrees of the same repo: `~/meli-mx-pipeline` (main),
  `~/meli-mx-unify`, `~/meli-ml-multi` (multi-region).
- Windows test VM: `~/vm/win11/` (start `run-vm.sh`; SSH `-p 2222` with
  `id_ed25519`; VNC 127.0.0.1:5901). Test folder for this branch
  `C:\Users\meli\marketplace-reports`; copy code with `~/vm/win11/syncp`, run on the VM
  desktop with `~/vm/win11/pljob <name> <script> args…` (log in
  `logs\job_<name>.log`, ends with `EXIT=<code>`). Ziniao cannot open windows from
  the SSH session — use the job helpers.
- Golden data: `~/report-golden/{mx,cl,pe,cl-fa,mx-az,mx-lv}/<store>/` + `<case>.baseline.json`.
