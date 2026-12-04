# Local image-rendering internals

[中文](RENDERING.md) · [README](../README.en.md)

## Input contract

`render.render(source, output, year, month, annual_active)` accepts a saved monthly workbook. `common.snapshot()` resolves `UPB月报` metric labels and `YYYY-MM` period columns through stable `LABELS` keys. Values, blanks, and text placeholders remain distinct. Cutoff-dependent observed-LTV and cumulative-profit labels are recognized.

The renderer reads Excel's **cached formula values**; it is not a formula evaluator. After changing formulas, recalculate and save in Excel. Missing required caches produce an explicit error rather than fabricated zeros.

## Period aggregation

- Display January through the selected cutoff month.
- Sum previous-year amounts, registrations, and transaction counts only with all 12 numeric months.
- Use December closing balances and cumulative user/card/API counts.
- Supply year-wide distinct active UIDs through optional `annual_active`; never sum monthly unique users.
- Do not manufacture annual M0, mixed-cohort observed LTV, or activity-change measures.

## Drawing pipeline

[`app/render.py`](../app/render.py) uses Pillow `Image`, `ImageDraw`, and `ImageFont`:

1. Create a white RGB canvas sized for the selected number of columns; the 11-month example is 3000×1610.
2. Measure local Chinese-font and Arial text bounding boxes to align titles, headers, and values.
3. Draw the green header, rounded frame, section bands, and alternating fills.
4. Format counts, percentages, signed activity changes, and money independently. Selected large amounts display in USD 10,000 units.
5. Draw absent snapshots as an em dash and preserve explicit manual-input markers. Omit the offline-card row when it has no values.
6. Save an optimized PNG. No AI inference, network rendering, or screenshot stitching is involved.

The sharing layout omits profit detail, footnotes, and pending-definition parentheses. Audit information remains in the workbook and review files. A source named `demo_monthly.xlsx` adds a visible synthetic-data label.

## Local interface

`main.py` runs a `ThreadingHTTPServer` on a random `127.0.0.1` port. The browser sends local file paths and period controls to Python. A background worker performs the task, the page polls progress, and local download endpoints provide results.

Mutations and status requests require a session token. Downloads are restricted to the corresponding job's output folder. Native macOS pickers use fixed AppleScript calls, without shell-interpolating user input. There is no remote upload endpoint.

## Changing the layout

The `groups` list in `render.py` owns visible rows. Colors, dimensions, number formats, and font paths are in the same module. Regenerate the synthetic image and inspect all labels, values, and columns after layout changes.

Image titles and metric labels are currently Chinese. The English documentation explains their meaning and implementation. English image labels would require a separate display-label set, while retaining the same metric keys.
