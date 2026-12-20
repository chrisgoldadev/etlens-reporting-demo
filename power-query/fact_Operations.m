// Authoritative tagged snapshot. This is the only query intended for a
// physical Excel load; all other views filter this result connection-only.
let
    SnapshotColumns = {
        "RecordType", "SnapshotId", "EvaluationTimestampUtc", "Status", "Severity", "Code", "Message",
        "SourceFile", "SourceRow", "Plant", "WeekStart", "PlannedUnits", "ProducedUnits", "ScrapUnits", "GoodUnits",
        "MetricLevel", "MetricScope", "PlannedTotal", "ProducedTotal", "ScrapTotal", "GoodTotal", "Attainment", "ScrapRate",
        "FileCount", "RowCount", "WeekCount", "FirstWeek", "LastWeek", "DiagnosticCount", "ErrorCount", "WarningCount"
    },
    Validation = dq_Validation,
    StatusSeverity = if Validation[Status] = "INVALID" then "ERROR" else if Validation[Status] = "WARNING" then "WARNING" else "INFO",
    StatusMessage = "Evaluation " & Validation[Status] & "; files=" & Text.From(Validation[FileCount]) & "; rows=" & Text.From(Validation[RowCount]) & "; weeks=" & Text.From(Validation[WeekCount]) & "; diagnostics=" & Text.From(Validation[DiagnosticCount]),
    StatusRecord = [
        RecordType = "STATUS", SnapshotId = Validation[SnapshotId], EvaluationTimestampUtc = Validation[EvaluationTimestampUtc], Status = Validation[Status],
        Severity = StatusSeverity, Code = "REFRESH_STATUS", Message = StatusMessage, SourceFile = null, SourceRow = null, Plant = null, WeekStart = null,
        PlannedUnits = null, ProducedUnits = null, ScrapUnits = null, GoodUnits = null, MetricLevel = "STATUS", MetricScope = "Organization",
        PlannedTotal = null, ProducedTotal = null, ScrapTotal = null, GoodTotal = null, Attainment = null, ScrapRate = null,
        FileCount = Validation[FileCount], RowCount = Validation[RowCount], WeekCount = Validation[WeekCount], FirstWeek = Validation[FirstWeek], LastWeek = Validation[LastWeek],
        DiagnosticCount = Validation[DiagnosticCount], ErrorCount = Validation[ErrorCount], WarningCount = Validation[WarningCount]
    ],
    DiagnosticRecords = List.Transform(
        Table.ToRecords(Validation[Diagnostics]),
        (diagnostic as record) => [
            RecordType = "DIAGNOSTIC", SnapshotId = Validation[SnapshotId], EvaluationTimestampUtc = Validation[EvaluationTimestampUtc], Status = Validation[Status],
            Severity = diagnostic[Severity], Code = diagnostic[Code], Message = diagnostic[Message], SourceFile = diagnostic[SourceFile], SourceRow = diagnostic[RowReference],
            Plant = diagnostic[Plant], WeekStart = diagnostic[WeekStart], PlannedUnits = null, ProducedUnits = null, ScrapUnits = null, GoodUnits = null,
            MetricLevel = "DIAGNOSTIC", MetricScope = null, PlannedTotal = null, ProducedTotal = null, ScrapTotal = null, GoodTotal = null, Attainment = null, ScrapRate = null,
            FileCount = null, RowCount = null, WeekCount = null, FirstWeek = null, LastWeek = null, DiagnosticCount = null, ErrorCount = null, WarningCount = null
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
                    PlannedTotal = null, ProducedTotal = null, ScrapTotal = null, GoodTotal = null, Attainment = null, ScrapRate = null,
                    FileCount = null, RowCount = null, WeekCount = null, FirstWeek = null, LastWeek = null, DiagnosticCount = null, ErrorCount = null, WarningCount = null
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
                    Attainment = aggregate[Attainment], ScrapRate = aggregate[ScrapRate],
                    FileCount = null, RowCount = null, WeekCount = null, FirstWeek = null, LastWeek = null, DiagnosticCount = null, ErrorCount = null, WarningCount = null
                ]
            ),
    Records = List.Combine({{StatusRecord}, DiagnosticRecords, FactRecords, AggregateRecords}),
    Result = Table.FromRecords(Records, SnapshotColumns, MissingField.UseNull),
    TypedResult = Table.TransformColumnTypes(
        Result,
        {
            {"RecordType", type text}, {"SnapshotId", type text}, {"EvaluationTimestampUtc", type text}, {"Status", type text},
            {"Severity", type text}, {"Code", type text}, {"Message", type text}, {"SourceFile", type text}, {"SourceRow", Int64.Type},
            {"Plant", type text}, {"WeekStart", type date}, {"PlannedUnits", Int64.Type}, {"ProducedUnits", Int64.Type},
            {"ScrapUnits", Int64.Type}, {"GoodUnits", Int64.Type}, {"MetricLevel", type text}, {"MetricScope", type text},
            {"PlannedTotal", Int64.Type}, {"ProducedTotal", Int64.Type}, {"ScrapTotal", Int64.Type}, {"GoodTotal", Int64.Type},
            {"Attainment", type number}, {"ScrapRate", type number}, {"FileCount", Int64.Type}, {"RowCount", Int64.Type},
            {"WeekCount", Int64.Type}, {"FirstWeek", type date}, {"LastWeek", type date}, {"DiagnosticCount", Int64.Type},
            {"ErrorCount", Int64.Type}, {"WarningCount", Int64.Type}
        }
    )
in
    TypedResult
