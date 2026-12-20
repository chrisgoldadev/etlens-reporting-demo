// Authoritative tagged snapshot. This is the only query intended for a
// physical Excel load; all other views filter this result connection-only.
let
    SnapshotColumns = {
        "RecordType", "SnapshotId", "EvaluationTimestampUtc", "Status", "Severity", "Code", "Message",
        "SourceFile", "SourceRow", "Plant", "WeekStart", "PlannedUnits", "ProducedUnits", "ScrapUnits", "GoodUnits",
        "MetricLevel", "MetricScope", "PlannedTotal", "ProducedTotal", "ScrapTotal", "GoodTotal", "Attainment", "ScrapRate"
    },
    Validation = dq_Validation,
    StatusSeverity = if Validation[Status] = "INVALID" then "ERROR" else if Validation[Status] = "WARNING" then "WARNING" else "INFO",
    StatusMessage = "Evaluation " & Validation[Status] & "; files=" & Text.From(Validation[FileCount]) & "; rows=" & Text.From(Validation[RowCount]) & "; weeks=" & Text.From(Validation[WeekCount]) & "; diagnostics=" & Text.From(Validation[DiagnosticCount]),
    StatusRecord = [
        RecordType = "STATUS", SnapshotId = Validation[SnapshotId], EvaluationTimestampUtc = Validation[EvaluationTimestampUtc], Status = Validation[Status],
        Severity = StatusSeverity, Code = "REFRESH_STATUS", Message = StatusMessage, SourceFile = null, SourceRow = null, Plant = null, WeekStart = null,
        PlannedUnits = null, ProducedUnits = null, ScrapUnits = null, GoodUnits = null, MetricLevel = "STATUS", MetricScope = "Organization",
        PlannedTotal = null, ProducedTotal = null, ScrapTotal = null, GoodTotal = null, Attainment = null, ScrapRate = null
    ],
    DiagnosticRecords = List.Transform(
        Table.ToRecords(Validation[Diagnostics]),
        (diagnostic as record) => [
            RecordType = "DIAGNOSTIC", SnapshotId = Validation[SnapshotId], EvaluationTimestampUtc = Validation[EvaluationTimestampUtc], Status = Validation[Status],
            Severity = diagnostic[Severity], Code = diagnostic[Code], Message = diagnostic[Message], SourceFile = diagnostic[SourceFile], SourceRow = diagnostic[RowReference],
            Plant = diagnostic[Plant], WeekStart = diagnostic[WeekStart], PlannedUnits = null, ProducedUnits = null, ScrapUnits = null, GoodUnits = null,
            MetricLevel = "DIAGNOSTIC", MetricScope = null, PlannedTotal = null, ProducedTotal = null, ScrapTotal = null, GoodTotal = null, Attainment = null, ScrapRate = null
        ]
    ),
    FactRecords =
        if Validation[Status] = "INVALID" then
            {}
        else
            List.Transform(
                Table.ToRecords(Validation[Rows]),
                (row as record) => [
                    RecordType = "FACT", SnapshotId = Validation[SnapshotId], EvaluationTimestampUtc = Validation[EvaluationTimestampUtc], Status = Validation[Status],
                    Severity = null, Code = null, Message = null, SourceFile = row[SourceFile], SourceRow = row[SourceRow], Plant = row[Plant], WeekStart = row[WeekStart],
                    PlannedUnits = row[PlannedUnits], ProducedUnits = row[ProducedUnits], ScrapUnits = row[ScrapUnits], GoodUnits = row[GoodUnits], MetricLevel = "ROW", MetricScope = row[Plant],
                    PlannedTotal = null, ProducedTotal = null, ScrapTotal = null, GoodTotal = null, Attainment = null, ScrapRate = null
                ]
            ),
    AggregateRecords =
        if Validation[Status] = "INVALID" then
            {}
        else
            List.Transform(
                Table.ToRecords(Validation[Aggregates]),
                (aggregate as record) => [
                    RecordType = "AGGREGATE", SnapshotId = Validation[SnapshotId], EvaluationTimestampUtc = Validation[EvaluationTimestampUtc], Status = Validation[Status],
                    Severity = null, Code = null, Message = null, SourceFile = null, SourceRow = null, Plant = aggregate[Plant], WeekStart = aggregate[WeekStart],
                    PlannedUnits = null, ProducedUnits = null, ScrapUnits = null, GoodUnits = null, MetricLevel = aggregate[MetricLevel], MetricScope = aggregate[MetricScope],
                    PlannedTotal = aggregate[PlannedTotal], ProducedTotal = aggregate[ProducedTotal], ScrapTotal = aggregate[ScrapTotal], GoodTotal = aggregate[GoodTotal],
                    Attainment = aggregate[Attainment], ScrapRate = aggregate[ScrapRate]
                ]
            ),
    Records = List.Combine({{StatusRecord}, DiagnosticRecords, FactRecords, AggregateRecords}),
    Result = Table.FromRecords(Records, SnapshotColumns, MissingField.UseNull)
in
    Result
