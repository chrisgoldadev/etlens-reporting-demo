// Fixed D1 plant roster. SourceFolder remains operator-editable, but the
// plant-to-file contract is deliberately not inferred from the source folder.
// A malformed cfg_Plants table is INVALID, never silently replaced.
let
    ExpectedPlants = #table(
        {"Plant", "FileName", "NormalizedFileName"},
        {
            {"A", "plant-a.xlsx", "plant-a.xlsx"},
            {"B", "plant-b.xlsx", "plant-b.xlsx"},
            {"C", "plant-c.xlsx", "plant-c.xlsx"}
        }
    ),
    EmptyDiagnostics = #table(
        {"Severity", "Code", "SourceFile", "Plant", "WeekStart", "RowReference", "Message"},
        {}
    ),
    Diagnostic = (code as text, message as text) as record =>
        [Severity = "ERROR", Code = code, SourceFile = null, Plant = null, WeekStart = null, RowReference = null, Message = message],
    ConfigTry = try Excel.CurrentWorkbook(){[Name = "cfg_Plants"]}[Content],
    Raw = if ConfigTry[HasError] then #table({"Plant", "FileName"}, {}) else ConfigTry[Value],
    ColumnNamesTry = try Table.ColumnNames(Raw),
    ColumnNames = if ColumnNamesTry[HasError] then {} else ColumnNamesTry[Value],
    HasSchema = List.ContainsAll(ColumnNames, {"Plant", "FileName"}),
    SchemaDiagnostics =
        if ConfigTry[HasError] then
            #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("MISSING_PLANT_CONFIGURATION", "The cfg_Plants table is required and must contain the fixed A/B/C roster."))})
        else if not HasSchema then
            #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("INVALID_PLANT_CONFIGURATION_SCHEMA", "cfg_Plants must contain Plant and FileName columns."))})
        else
            EmptyDiagnostics,
    RawRecords = if HasSchema then Table.ToRecords(Raw) else {},
    NormalizedRecords = List.Transform(
        RawRecords,
        (row as record) =>
            let
                PlantTry = try Record.Field(row, "Plant"),
                FileTry = try Record.Field(row, "FileName"),
                PlantValue = if PlantTry[HasError] then null else if not Value.Is(PlantTry[Value], type text) then null else Text.Upper(Text.Trim(PlantTry[Value])),
                FileValue = if FileTry[HasError] then null else if not Value.Is(FileTry[Value], type text) then null else Text.Lower(Text.Trim(FileTry[Value]))
            in
                [Plant = PlantValue, FileName = FileValue]
    ),
    InvalidValueCount = List.Count(List.Select(NormalizedRecords, each [Plant] = null or [FileName] = null)),
    ValueDiagnostics =
        if InvalidValueCount > 0 then
            #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("INVALID_PLANT_CONFIGURATION_VALUE", "Every cfg_Plants Plant and FileName value must be text."))})
        else
            EmptyDiagnostics,
    ValidRecords = List.Select(NormalizedRecords, each [Plant] <> null and [FileName] <> null),
    PairKeys = List.Transform(ValidRecords, each [Plant] & "|" & [FileName]),
    PlantKeys = List.Transform(ValidRecords, each [Plant]),
    ExpectedKeys = {"A|plant-a.xlsx", "B|plant-b.xlsx", "C|plant-c.xlsx"},
    DuplicateDiagnostics =
        if List.Count(List.Distinct(PlantKeys)) <> List.Count(PlantKeys) then
            #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("DUPLICATE_PLANT_CONFIGURATION", "cfg_Plants contains a duplicate plant key."))})
        else
            EmptyDiagnostics,
    MissingDiagnostics =
        if List.Count(List.Difference(ExpectedKeys, PairKeys)) > 0 then
            #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("MISSING_PLANT_CONFIGURATION", "cfg_Plants must contain exactly A/plant-a.xlsx, B/plant-b.xlsx and C/plant-c.xlsx."))})
        else
            EmptyDiagnostics,
    UnexpectedDiagnostics =
        if List.Count(List.Difference(PairKeys, ExpectedKeys)) > 0 then
            #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("UNEXPECTED_PLANT_CONFIGURATION", "cfg_Plants contains a plant or filename outside the fixed D1 roster."))})
        else
            EmptyDiagnostics,
    Diagnostics = Table.Combine({SchemaDiagnostics, ValueDiagnostics, DuplicateDiagnostics, MissingDiagnostics, UnexpectedDiagnostics}),
    Result = [
        Plants = ExpectedPlants,
        Diagnostics = Diagnostics,
        Status = if Table.RowCount(Diagnostics) > 0 then "INVALID" else "VALID"
    ]
in
    Result
