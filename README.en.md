# UPB Local Monthly Reporting Tool

**Raw Excel exports → auditable monthly metrics and cohort LTV → human review → a shareable PNG. Everything runs locally.**

[中文说明](README.md) · [Calculation internals](docs/CALCULATION.en.md) · [Rendering internals](docs/RENDERING.en.md)

A Python application for macOS with a local browser interface. Python reads exports, deduplicates orders, calculates monthly facts, writes an Excel report with formulas and cached results, and draws the report image with Pillow. It uses **no AI API, cloud database, or remote image service**. Initial dependency installation requires internet access; normal use can be offline.

![Report preview — entirely synthetic data](docs/assets/report-demo.png)

> Every workbook, screenshot, and preview committed to this repository contains synthetic data. Actual workbooks, customer identities, raw exports, generated results, and production configuration stay outside Git.

## Two workflows

| Task | Input | Action | Output |
| --- | --- | --- | --- |
| Regenerate an image after editing a workbook | Latest saved monthly report | Select year and cutoff month; generate image | Full-resolution PNG |
| Update or recalculate business months | Raw exports and a baseline report | Select data root and month range; calculate | Formula-based Excel, transaction CSVs, source manifest, review notes |

```mermaid
flowchart LR
    A[Raw Excel exports] --> B[Read and normalize fields]
    B --> C[SQLite deduplication<br/>Choose latest record first]
    C --> D[Status, direction and currency filters]
    D --> E[Monthly facts and UID sets]
    R[UID and earliest registration month] --> F[Cohort profit aggregation]
    D --> F
    H[Baseline report<br/>History and manual snapshots] --> G[Excel formulas and caches]
    E --> G
    F --> G
    D -.-> Q[CSV detail and audit notes]
    E -.-> Q
    G --> M[Human review and manual inputs]
    M --> P[Local Pillow renderer]
    P --> I[Monthly PNG]
```

## Quick start

**Requirements: macOS and Python 3.10+.** The only application dependencies are `openpyxl` and `Pillow`. Node, Codex, Excel add-ins, and AI API keys are unnecessary. Microsoft Excel does not have to be installed to generate a workbook or image.

```bash
git clone https://github.com/Karso1/upb-monthly-report-tool.git
cd upb-monthly-report-tool
python3 -m venv .venv
source .venv/bin/activate
python3 -m pip install -r requirements.txt
python3 examples/generate_demo.py
python3 app/main.py
```

Alternatively, double-click **`双击启动.command`**. The launcher finds a compatible installed Python environment, or creates a project-local `.venv` and installs dependencies. The UI opens at a random `http://127.0.0.1:port/`. Close the launcher's terminal window to stop it.

### Configure real inputs locally

```bash
cp settings.example.json settings.local.json
```

Edit the ignored local file:

```json
{
  "source": "/your/path/latest-report.xlsx",
  "root": "/your/path/UPB-raw-data",
  "annual_active": {},
  "rules": {
    "hkd_usd": 0.1282,
    "physical_cost": 35.0,
    "virtual_cost": 1.5,
    "recharge_rate": 0.003,
    "shared_rate": 0.003,
    "fx_rate": 0.01,
    "shared": ["Replace with your confirmed shared merchants"],
    "fx_bases": {"Passto":"HKD", "Reap":"USD", "StraitsX":"SGD", "光子易":null}
  }
}
```

Paths can be absolute, home-relative, or relative to the repository root. Configuration precedence is `settings.example.json` → legacy `设置.json` → `settings.local.json`; FX bases merge by channel. The committed merchant is a fictional example. **Set your actual confirmed merchant list before production calculations.**

`annual_active` optionally supplies a verified year-wide distinct transaction UID count, such as `{"2025": 123}`; 123 is illustrative. Without that input, annual active users are blank. Monthly active counts are never summed to manufacture annual unique users.

## How calculations work

### 1. Deduplicate before testing eligibility

| Dataset | Key | Record selection | Business month |
| --- | --- | --- | --- |
| Registration | UID | Earliest creation date | Earliest registration month |
| Transaction | Channel + ID; fallback main ID / unique transaction ID | Updated time, then posting time / transaction time | Transaction time |
| Recharge | Order number; fallback ID | Updated time, then creation time | Creation time |
| Standard card | Order number; fallback ID | Card completion time, then application time | Completion time, otherwise application time |

Conflicting records with identical timestamps are audited and resolved using source-file modification time. Eligibility follows deduplication, so an old successful row cannot survive a newer cancellation merely because success was filtered first.

Eligible transactions are **purchase or cash withdrawal, authorized successfully or settled, main order, outgoing**. Refunds are not separately subtracted. Negative amounts and unsupported ledger currencies are excluded and counted. This implements the agreed outgoing-transaction-volume definition.

### 2. Ledger amounts and FX classification use different fields

| Channel | Ledger amount and currency | USD conversion | FX classification |
| --- | --- | --- | --- |
| Passto | `交易金额`, `交易币种=HKD` | HKD × 0.1282 | `原始币种` is not HKD |
| Reap | `交易金额`, `交易币种=USD` | Use USD directly | `原始交易币种` is not USD |
| StraitsX | Prefer `交易原始金额`, `交易原始币种=USD` | Use USD directly | **`原始交易币种` is not SGD** |
| Photon / 光子易 | Current export's USD ledger amount | Use USD directly | `null` FX base means unclassified and reviewed |

**For STX, `交易原始币种` and `原始交易币种` are different fields.** The former belongs to the ledger amount; the latter classifies FX. Missing original currency or an unconfirmed channel base does not produce assumed FX profit.

### 3. Four profit components

| Component | Formula | Implementation |
| --- | --- | --- |
| Card profit | Collected paid-card fees − paid physical cards × 35 − paid virtual cards × 1.5 | `calculate.py` → `report.py` |
| Recharge profit | Successful recharge principal × 0.3% | Parameter-linked Excel formula |
| Shared-merchant transaction profit | Eligible purchase/withdrawal USD amount for configured merchants × 0.3% | Whitespace-insensitive, case-insensitive merchant matching |
| FX transaction profit | Eligible FX purchase/withdrawal USD amount × 1% | Channel-specific original-currency classification |
| Total profit | Sum of the four components | Excel formula on the main report |

A USD 100 transaction qualifying for both shared-merchant and FX profit contributes USD 0.30 + 1.00 = 1.30. This **does not apply a flat 1.3% to every transaction**. The source recharge fee is displayed but not counted again; legacy 0.2% or 0.7% deductions are not additionally applied.

Eligible card states include completed/successful, manufacturing, and awaiting activation. Paid card count requires **collected fee > 0**; zero-fee cards are audited separately. A manual card additionally requires successful binding, confirmed collection, and no matching standard order/card ID. Placeholders such as `--` are not paid receipts. Offline card counts without fees and UID details do not generate assumed profit or LTV.

### 4. Activity changes and cohort LTV

For current-month active UID set A and previous-month set B: newly active = `|A−B|`, lost = `|B−A|`, net change = `|A|−|B|`. Newly active includes returning users, not only new registrations. Missing prior detail or a disagreement with the baseline's prior active count produces a review note instead of an inconsistent movement.

```mermaid
flowchart LR
    U[Fixed registration-month UID cohort] --> M0[Registration-month profit]
    U --> M1[Next business-month profit]
    U --> MN[Later business-month profit]
    N[Original cohort size] --> V[M0 LTV = M0 profit / size]
    M0 --> V
    M0 --> S[Cumulative profit through cutoff]
    M1 --> S
    MN --> S
    S --> L[Observed LTV = cumulative profit / size]
    N --> L
```

- **M0 LTV** is that cohort's registration-month profit divided by its original registration count. Adding later months does not change it unless historical inputs are corrected.
- **Observed LTV** includes profit through the report cutoff. It changes as the observation window grows; it is not fixed monthly profit or predicted lifetime value.
- Rerunning a business month replaces that month's cohort facts before summing, preventing duplicate accumulation.
- Unmatched registration UIDs remain in overall monthly profit but are not arbitrarily allocated to a cohort.

## Excel audit structure

| Worksheet | Purpose |
| --- | --- |
| `UPB月报` | Horizontal monthly report, formulas, calculation notes at the right |
| `月度底数` | Raw monthly facts and existing manual snapshots |
| `同期群月度` | Registration month × business month and component formulas |
| `参数` | Profit rates and cost/FX explanations |
| `复核与来源` | Coverage, exceptions, changes from baseline |
| `源文件清单` | Files, business type, channel, rows read |

[`app/xlsx.py`](app/xlsx.py) writes the OOXML ZIP directly, including **formulas and result caches**. An exported workbook can immediately feed the renderer; Excel is set to recalculate automatically on opening. Source exports and the baseline are not modified in place. The new workbook carries the monthly facts and manual snapshots this tool needs; it does not clone unrelated pivots, macros, or other business-line sheets.

Changing the three profit rates on the output's parameter sheet updates the related formulas. **FX conversion and per-card cost happen during ingestion**: change local settings and rerun affected raw months to change those assumptions, rather than editing only their informational parameter cells.

## How image rendering works

```mermaid
flowchart LR
    E[Saved monthly workbook] --> R[openpyxl<br/>data_only=True]
    R --> K[Resolve metrics by label<br/>Not fixed row numbers]
    K --> Y[Select year and cutoff]
    Y --> A[Previous-year flows and closing snapshots]
    Y --> T[Current-year monthly values]
    A --> P[Pillow + local macOS fonts]
    T --> P
    P --> PNG[Full-resolution PNG<br/>Deterministic table layout]
```

- Rendering reads **saved workbook results**, not raw orders. It does not recalculate business data.
- Metric labels survive row insertion. Renamed labels need mapping updates.
- Annual flows are summed; balances and cumulative counts use December closing values. Annual active users require a distinct year-wide UID count.
- Pillow draws the rounded frame, section bands, alternating fills, labels, and numbers. Large amounts display in USD 10,000 units; the workbook retains original precision.
- The default image includes activity changes, cards, balances, API count, M0, and observed LTV. Profit rows, footer notes, and pending-definition parentheses are hidden in the image; calculation and workbook audit notes remain intact.
- macOS Chinese fonts and Arial are used. Configure available Chinese fonts before rendering on another operating system.

## Input folders

```text
data/UPB/                    # Local only; ignored by Git
├── 注册用户/历史/*.xlsx
├── 消费数据/                # Legacy name: 消费
│   ├── UPB/Q*/.../*.xlsx
│   ├── 每日自动下载/YYYY-MM/*.xlsx
│   └── 历史补充/...
├── 充值数据/.../*.xlsx      # Legacy name: 充值
├── 开卡/.../*.xlsx
└── 手动开卡/*.xlsx
```

Paths select candidate exports; record dates determine final business months. The reader handles stale `A1` worksheet dimensions and reads the first raw sheet. File presence is not proof of complete coverage: inspect missing days, channels, and audit notes. New schemas, channels, or ledger currencies require explicit contract changes.

## Running and testing

```bash
python3 app/main.py
python3 app/main.py --image /your/path/report.xlsx --year 2026 --month 11
python3 app/test_program.py
python3 examples/generate_demo.py
```

Regression tests use synthetic data and cover latest-record selection, excluded child/incoming orders, FX field mapping, shared+FX overlap, eligible/zero-fee cards, missing collected fees, earliest registration, activity set differences, absent months, cached formulas, manual snapshots, and rerun-safe LTV. GitHub Actions runs these checks without production data.

Each run writes a separate `输出/timestamp_random-id/` folder. The HTTP service binds only to loopback and protects requests with a session token; there is no telemetry or upload code.

## Source map

```text
app/
├── main.py          # Local HTTP interface, jobs and CLI
├── index.html       # Forms, progress, preview and download
├── common.py        # Configuration, Excel reading and snapshot mappings
├── calculate.py     # Discovery, SQLite dedup, filters, facts and cohorts
├── report.py        # Workbook structure, formulas, merging and review notes
├── xlsx.py          # OOXML and cached formula output
├── render.py        # Fixed-layout PNG renderer
└── test_program.py  # Synthetic regression checks
```

See [calculation internals](docs/CALCULATION.en.md) and [rendering internals](docs/RENDERING.en.md) for code-level details and boundaries.
