# Calculation internals and data contracts

[中文](CALCULATION.md) · [README](../README.en.md)

## Call chain

`main.execute()` → `calculate.run_raw()` → `report.build()` → `xlsx.save()`.

Each job gets a separate output directory. `run_raw()` builds detailed CSVs and monthly facts; `build()` merges baseline history and cohort facts and creates auditable formulas; `save()` exports standard `.xlsx` with formulas and cached results.

## Reading and deduplication

`common.rows()` uses `openpyxl.load_workbook(read_only=True, data_only=True)` and reads the first worksheet. `reset_dimensions()` handles exports whose declared range is `A1` despite containing many rows. `ALIASES` normalizes known headers. UID text, numbers, dates, and missing values are handled separately.

`calculate.discover()` locates registration, transaction, recharge, standard-card and manual-card exports. Transaction filenames identify supported channels; explicit UPW/UWallet folders are excluded. Month directories, filenames, and quarters select candidates; record dates determine the actual business month.

SQLite's temporary `records` table has primary key `(kind, key)` and stores comparison timestamp, source modification time, path, and original row JSON. Transaction keys include the channel. Conflicting equal-time rows are audited and resolved by source-file modification time. If both timestamps and modification times match, the later row in sorted ingestion order wins, making manual review of that conflict necessary.

Eligibility is checked only after deduplication. Missing keys, invalid states, unsupported currencies, unknown card types, and unclassified FX are counted or reported. Invalid required amounts/dates terminate the job rather than silently becoming zero.

## Main source fields

| Dataset | Key fields |
| --- | --- |
| Registration | `UID`, `创建日期` |
| Transaction | `ID` / `主ID` / `交易唯一ID`, `用户UID`, `交易时间`, business/state/order/direction, ledger and original-currency fields, historical merchant |
| Recharge | `订单号` / `ID`, `用户UID`, `创建时间`, `状态`, `实付金额`, `实付币种`, fee and fee currency |
| Standard card | Order/ID, user ID, card state/type, collected fee/currency, completion/application time, card ID |
| Manual card | Order, UID, card ID, binding state, confirmed collected amount, card name, binding/application date |

Nonempty recharge fee currency must be USDT. Missing fee currency can be included, while missing source fees are audited. Source fees are informational; recharge profit is principal × configured margin.

## Calculation layers

1. **Detailed facts:** eligible deduplicated amounts, UID, card costs, shared/FX flags, and source paths. CSVs support order/transaction-level review.
2. **Monthly facts:** counts, amounts, receipts, principal, chargeable volume, costs, and manual snapshots.
3. **Excel formulas:** activity rates, averages, component/total profit, M0, and observed LTV. Missing required components are not converted to healthy zero totals.
4. **Review:** coverage, exclusion counts, baseline differences, unmatched registration UIDs, and unclassified FX. Review tables do not feed the financial formulas.

```text
Recharge profit = recharge principal × parameter rate
Shared profit   = shared chargeable volume × parameter rate
FX profit       = FX chargeable volume × parameter rate
Card profit     = collected card fees − card costs
Total profit    = four components, requiring all four inputs
M0 profit       = SUMIFS(cohort total profit, registration month, column month,
                        business month, column month)
Cumulative      = SUMIFS(cohort total profit, registration month, column month,
                        business month, <= cutoff)
LTV             = relevant profit / original registration-cohort size
```

`report.py` uses `ISNUMBER` and expected divide-by-zero handling to distinguish numbers, missing inputs, and undefined rates. `xlsx.Formula` carries both the expression and the Python-calculated cache. A cache enables immediate rendering, but is not proof of a native Excel recalculation.

## History and reruns

`common.snapshot()` resolves metric labels instead of fixed row positions and imports old `注册同期群` details or the new `同期群月度` format.

`report.build()` preserves history outside the selected months. Selected business-month cohort facts are removed before replacement. Cumulative values are then summed across the observation window, so repeating a month does not double-count profit.

Manual funds, API, cumulative-card and offline-card snapshots are preserved. Missing new-month snapshots require manual input. Registration roll-forward is checked against raw cumulative UIDs. A prior-month active-count disagreement prevents inconsistent activity-change output.

## Boundaries

- Accumulation uses Python `float`: counts are checked exactly and amounts with small tolerances. Display rounding does not imply per-transaction rounding before summation.
- Complete daily filenames do not prove complete source-system data.
- Standard cards deduplicate by order; manual supplements additionally compare card IDs. Standard orders are not universally collapsed by physical card ID.
- Unconfirmed Photon FX is excluded from FX profit, while eligible overall transaction volume remains included.
- Old exports missing direction are not automatically assumed outgoing. Use an explicitly reviewed historical contract or retain verified baseline history.
- The dedicated monthly workbook is rebuilt; unrelated original workbook objects are not cloned.
- Internal `reuse_dedup` is restricted to recovery/verification of identical unchanged source files. Normal UI jobs always start with a fresh deduplication table.
