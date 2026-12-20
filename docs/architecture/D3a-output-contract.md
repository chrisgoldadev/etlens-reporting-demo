# D3a output contract

## Snapshot identity

`fact_Operations` is the authoritative physical load. Every row from one evaluation carries the same `SnapshotId`, `EvaluationTimestampUtc`, and `Status`. Both identity values are created once with `DateTimeZone.FixedUtcNow()`; `EvaluationTimestampUtc` is stable ISO-8601 UTC text and `SnapshotId` is its compact UTC identifier. They identify one completed evaluation, not a refresh attempt. `STATUS.RowCount` is the number of evaluated source rows; for `VALID`/`WARNING` it equals the published `FACT` count, while `INVALID` remains fail-closed and may publish zero `FACT` rows despite a non-zero evaluated-row count.

## Record types

| RecordType | Emitted when | Required fields |
| --- | --- | --- |
| `STATUS` | every completed controlled evaluation | `Status`, timestamp, counts, `REFRESH_STATUS` |
| `FACT` | `VALID` or `WARNING` only | lineage, date, plant, five source values, `GoodUnits` |
| `DIAGNOSTIC` | whenever an error, warning, or informational event exists | severity, stable code, message, lineage where known |
| `AGGREGATE` | `VALID` or `WARNING` only | level, scope, week, totals and nullable ratios |

## Example records

```text
STATUS      | VALID   | REFRESH_STATUS | files=3; rows=12; weeks=4; diagnostics=0
FACT        | VALID   | plant-a.xlsx   | A | 2026-12-14 | planned=1000 | produced=1020 | scrap=20 | good=1000
AGGREGATE   | VALID   | PLANT          | A | 2026-12-14 | 1000 | 1020 | 20 | 1000 | 1.02 | 0.019607...
AGGREGATE   | VALID   | ORGANIZATION   | Organization | 2026-12-14 | 3000 | 3000 | 70 | 2930 | 1 | 0.023333...
```

For `INVALID`, only `STATUS` and `DIAGNOSTIC` records are emitted. `FACT` and `AGGREGATE` records from a prior evaluation are not reused by the query. A later Excel presentation must render unavailable ratios as `N/A`, never as zero.

## Consumer rules for D4

1. Load only `fact_Operations` to the technical snapshot table.
2. Filter `RecordType = AGGREGATE` for plant and organization weekly views.
3. Filter `RecordType = FACT` for validated row detail.
4. Filter `RecordType = DIAGNOSTIC` for Quality.
5. Filter `RecordType = STATUS` for the status card and last completed evaluation timestamp.
6. If `Status = INVALID`, suppress all KPI cards, trends, and plant comparisons even if cached cells exist.

The contract does not promise atomic behavior for an unexpected Excel engine crash or cancellation. A cached last-completed snapshot must never be reported as proof of the cancelled attempt. The operator must verify the status record, identity and timestamp after Refresh All; D3c/D5 must record the observed behavior before release decisions.
