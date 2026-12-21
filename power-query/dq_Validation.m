// Business validation and the authoritative evaluation record. This query is
// deliberately explicit about error precedence and never converts bad rows
// into apparently valid facts.
let
    EmptyDiagnostics = #table(
        {"Severity", "Code", "SourceFile", "Plant", "WeekStart", "RowReference", "Message"},
        {}
    ),
    EmptyAggregates = #table(
        {"RecordType", "MetricLevel", "MetricScope", "WeekStart", "Plant", "PlannedTotal", "ProducedTotal", "ScrapTotal", "GoodTotal", "Attainment", "ScrapRate"},
        {}
    ),
    Diagnostic = (code as text, plant as nullable text, week as nullable date, message as text) as record =>
        [Severity = "ERROR", Code = code, SourceFile = null, Plant = plant, WeekStart = week, RowReference = null, Message = message],
    Stage = stg_Operations,
    Rows = Stage[Rows],
    StageDiagnostics = Stage[Diagnostics],
    ExistingErrors = Table.RowCount(Table.SelectRows(StageDiagnostics, each [Severity] = "ERROR")),
    CanEvaluateBusinessRules = ExistingErrors = 0,
    CleanRows = if CanEvaluateBusinessRules then Table.SelectRows(Rows, each List.Count([RowErrorCodes]) = 0) else #table(Table.ColumnNames(Rows), {}),
    EmptyDatasetDiagnostics =
        if Table.RowCount(CleanRows) = 0 and ExistingErrors = 0 then
            #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("EMPTY_DATASET", null, null, "No valid Operations rows were found."))})
        else
            EmptyDiagnostics,
    KeyCounts = Table.Group(CleanRows, {"WeekStart", "Plant"}, {{"Count", each Table.RowCount(_), Int64.Type}}),
    DuplicateDiagnostics =
        if not CanEvaluateBusinessRules then
            EmptyDiagnostics
        else
            Table.FromRecords(
                List.Transform(
                    Table.ToRecords(Table.SelectRows(KeyCounts, each [Count] > 1)),
                    (row as record) => Diagnostic("DUPLICATE_BUSINESS_KEY", row[Plant], row[WeekStart], "WeekStart and Plant must be unique.")
                ),
                Table.ColumnNames(EmptyDiagnostics)
            ),
    ObservedWeeks = List.Sort(List.Distinct(List.RemoveNulls(CleanRows[WeekStart]))),
    ExpectedWeeks =
        if List.Count(ObservedWeeks) = 0 then
            {}
        else
            List.Dates(
                List.Min(ObservedWeeks),
                Number.IntegerDivide(Duration.Days(List.Max(ObservedWeeks) - List.Min(ObservedWeeks)), 7) + 1,
                #duration(7, 0, 0, 0)
            ),
    MissingWeeks = List.Difference(ExpectedWeeks, ObservedWeeks),
    MissingWeekDiagnostics =
        if not CanEvaluateBusinessRules then
            EmptyDiagnostics
        else
            Table.FromRecords(
                List.Transform(MissingWeeks, each Diagnostic("MISSING_INTERNAL_WEEK", null, _, "A whole Monday week is missing between the first and last observed week.")),
                Table.ColumnNames(EmptyDiagnostics)
            ),
    WeeksForPlantCheck = List.Difference(ExpectedWeeks, MissingWeeks),
    MissingPlantPairs =
        List.Combine(
            List.Transform(
                WeeksForPlantCheck,
                (week as date) => List.Transform(
                    {"A", "B", "C"},
                    (plant as text) =>
                        if Table.RowCount(Table.SelectRows(CleanRows, each [WeekStart] = week and [Plant] = plant)) = 0
                        then [Plant = plant, WeekStart = week]
                        else null
                )
            )
        ),
    MissingPlantDiagnostics =
        if not CanEvaluateBusinessRules then
            EmptyDiagnostics
        else
            Table.FromRecords(
                List.Transform(
                    List.RemoveNulls(MissingPlantPairs),
                    each Diagnostic("MISSING_PLANT_WEEK", _[Plant], _[WeekStart], "Every observed Monday must contain one row for plants A, B and C.")
                ),
                Table.ColumnNames(EmptyDiagnostics)
            ),
    WarningCodes =
        if not CanEvaluateBusinessRules then
            {}
        else
            List.Distinct(List.Combine({if List.Contains(CleanRows[PlannedUnits], 0) then {"ZERO_PLAN"} else {}, if List.Contains(CleanRows[ProducedUnits], 0) then {"ZERO_PRODUCTION"} else {}})),
    WarningDiagnostics = Table.FromRecords(
        List.Transform(
            WarningCodes,
            (code as text) => [Severity = "WARNING", Code = code, SourceFile = null, Plant = null, WeekStart = null, RowReference = null, Message = "A zero denominator affects only the corresponding KPI ratio."]
        ),
        Table.ColumnNames(EmptyDiagnostics)
    ),
    BusinessDiagnostics = Table.Combine({DuplicateDiagnostics, MissingWeekDiagnostics, MissingPlantDiagnostics}),
    Diagnostics = Table.Combine({StageDiagnostics, EmptyDatasetDiagnostics, BusinessDiagnostics, WarningDiagnostics}),
    ErrorCount = Table.RowCount(Table.SelectRows(Diagnostics, each [Severity] = "ERROR")),
    Status = if ErrorCount > 0 then "INVALID" else if List.Count(WarningCodes) > 0 then "WARNING" else "VALID",
    EvaluationTimestampValue = DateTimeZone.FixedUtcNow(),
    EvaluationTimestampUtc = DateTimeZone.ToText(EvaluationTimestampValue, "yyyy-MM-ddTHH:mm:ss.fff") & "Z",
    SnapshotId = DateTimeZone.ToText(EvaluationTimestampValue, "yyyyMMddTHHmmss.fff") & "Z",
    RowsWithGoodUnits = Table.AddColumn(CleanRows, "GoodUnits", each [ProducedUnits] - [ScrapUnits], Int64.Type),
    AggregateRecord = (groupRows as table, level as text, scope as text, week as date, plant as nullable text) as record =>
        let
            Planned = List.Sum(groupRows[PlannedUnits]),
            Produced = List.Sum(groupRows[ProducedUnits]),
            Scrap = List.Sum(groupRows[ScrapUnits]),
            Good = Produced - Scrap
        in
            [
                RecordType = "AGGREGATE",
                MetricLevel = level,
                MetricScope = scope,
                WeekStart = week,
                Plant = plant,
                PlannedTotal = Planned,
                ProducedTotal = Produced,
                ScrapTotal = Scrap,
                GoodTotal = Good,
                Attainment = if Planned = 0 then null else Produced / Planned,
                ScrapRate = if Produced = 0 then null else Scrap / Produced
            ],
    PlantGroups = Table.Group(RowsWithGoodUnits, {"WeekStart", "Plant"}, {{"Rows", each _, type table}}),
    PlantAggregates = List.Transform(Table.ToRecords(PlantGroups), each AggregateRecord(_[Rows], "PLANT", _[Plant], _[WeekStart], _[Plant])),
    OrganizationGroups = Table.Group(RowsWithGoodUnits, {"WeekStart"}, {{"Rows", each _, type table}}),
    OrganizationAggregates = List.Transform(Table.ToRecords(OrganizationGroups), each AggregateRecord(_[Rows], "ORGANIZATION", "Organization", _[WeekStart], null)),
    AggregateRecords = if Status = "INVALID" then {} else List.Combine({PlantAggregates, OrganizationAggregates}),
    Aggregates = if List.Count(AggregateRecords) = 0 then EmptyAggregates else Table.FromRecords(AggregateRecords),
    Result = [
        Rows = RowsWithGoodUnits,
        Diagnostics = Diagnostics,
        Aggregates = Aggregates,
        Status = Status,
        WarningCodes = WarningCodes,
        SnapshotId = SnapshotId,
        EvaluationTimestampUtc = EvaluationTimestampUtc,
        FileCount = List.Count(List.Distinct(List.RemoveNulls(RowsWithGoodUnits[SourceFile]))),
        RowCount = Table.RowCount(RowsWithGoodUnits),
        WeekCount = List.Count(ObservedWeeks),
        FirstWeek = if List.Count(ObservedWeeks) = 0 then null else List.Min(ObservedWeeks),
        LastWeek = if List.Count(ObservedWeeks) = 0 then null else List.Max(ObservedWeeks),
        DiagnosticCount = Table.RowCount(Diagnostics),
        ErrorCount = ErrorCount,
        WarningCount = List.Count(WarningCodes)
    ]
in
    Result
