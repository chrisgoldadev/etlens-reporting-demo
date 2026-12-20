// Read one binary workbook. The function only accepts a native Excel Table
// named Operations; it searches every worksheet and never assumes an active
// sheet or an A1 origin. Scalar values are forced inside explicit try scopes so
// Excel error cells and provider laziness become controlled diagnostics.
(fileBinary as binary, sourceFile as text, expectedPlant as text) as record =>
let
    RequiredColumns = {"WeekStart", "Plant", "PlannedUnits", "ProducedUnits", "ScrapUnits"},
    EmptyRows = #table(
        {"WeekStart", "Plant", "PlannedUnits", "ProducedUnits", "ScrapUnits", "SourceFile", "SourceRow", "RowErrorCodes"},
        {}
    ),
    EmptyDiagnostics = #table(
        {"Severity", "Code", "SourceFile", "Plant", "WeekStart", "RowReference", "Message"},
        {}
    ),
    Diagnostic = (severity as text, code as text, plant as nullable text, week as nullable date, rowReference as nullable number, message as text) as record =>
        [Severity = severity, Code = code, SourceFile = sourceFile, Plant = plant, WeekStart = week, RowReference = rowReference, Message = message],
    ControlledDiagnostic = (code as text, message as text) as table =>
        #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("ERROR", code, expectedPlant, null, null, message))}),
    WorkbookTry = try Excel.Workbook(fileBinary, null, true),
    WorkbookResult =
        if WorkbookTry[HasError] then
            [Rows = EmptyRows, Diagnostics = ControlledDiagnostic("CORRUPT_EXPECTED_WORKBOOK", "The expected workbook could not be opened by Excel.Workbook.")]
        else
            let
                WorkbookTablesTry = try Table.SelectRows(WorkbookTry[Value], each [Kind] = "Table" and [Item] = "Operations")
            in
                if WorkbookTablesTry[HasError] then
                    [Rows = EmptyRows, Diagnostics = ControlledDiagnostic("CORRUPT_EXPECTED_WORKBOOK", "Workbook sheet and table metadata could not be enumerated.")]
                else
                    let
                        WorkbookTables = WorkbookTablesTry[Value],
                        TableCount = Table.RowCount(WorkbookTables),
                        TableError =
                            if TableCount = 0 then
                                ControlledDiagnostic("MISSING_OPERATIONS_TABLE", "No native Operations table was found on any worksheet.")
                            else if TableCount > 1 then
                                ControlledDiagnostic("AMBIGUOUS_OPERATIONS_TABLE", "More than one native Operations table was found.")
                            else
                                EmptyDiagnostics
                    in
                        if TableCount <> 1 then
                            [Rows = EmptyRows, Diagnostics = TableError]
                        else
                            let
                                RawTableTry = try WorkbookTables{0}[Data]
                            in
                                if RawTableTry[HasError] then
                                    [Rows = EmptyRows, Diagnostics = ControlledDiagnostic("UNREADABLE_OPERATIONS_TABLE", "The Operations table could not be evaluated by the workbook provider.")]
                                else
                                    let
                                        RawTable = RawTableTry[Value],
                                        ColumnNamesTry = try Table.ColumnNames(RawTable),
                                        ColumnNames = if ColumnNamesTry[HasError] then {} else ColumnNamesTry[Value],
                                        MissingColumns = List.Difference(RequiredColumns, ColumnNames),
                                        ExtraColumns = List.Difference(ColumnNames, RequiredColumns),
                                        MissingDiagnostics = Table.FromRecords(
                                            List.Transform(
                                                MissingColumns,
                                                each Diagnostic("ERROR", "MISSING_REQUIRED_COLUMN", expectedPlant, null, null, "Required column is missing: " & _)
                                            ),
                                            Table.ColumnNames(EmptyDiagnostics)
                                        ),
                                        ExtraDiagnostics =
                                            if List.Count(ExtraColumns) = 0 then
                                                EmptyDiagnostics
                                            else
                                                #table(
                                                    Table.ColumnNames(EmptyDiagnostics),
                                                    {Record.FieldValues(Diagnostic("INFO", "INFO_EXTRA_COLUMNS", expectedPlant, null, null, "Extra columns are ignored: " & Text.Combine(ExtraColumns, ", ")))}
                                                ),
                                        Selected = Table.SelectColumns(RawTable, RequiredColumns, MissingField.UseNull),
                                        Indexed = Table.AddIndexColumn(Selected, "__RowReference", 1, 1, Int64.Type),
                                        ValidateDate = (value as any) as record =>
                                            let
                                                Safe = try value
                                            in
                                                if Safe[HasError] then
                                                    [Value = null, Code = "INVALID_TYPE"]
                                                else
                                                    let
                                                        Candidate = Safe[Value],
                                                        IsDate = Value.Is(Candidate, type date),
                                                        IsDateTime = Value.Is(Candidate, type datetime),
                                                        Midnight = if IsDateTime then Time.From(Candidate) = #time(0, 0, 0) else false,
                                                        Normalized = if IsDate then Date.From(Candidate) else if IsDateTime and Midnight then Date.From(Candidate) else null,
                                                        Code =
                                                            if Candidate = null then "NULL_VALUE"
                                                            else if IsDateTime and not Midnight then "DATE_HAS_TIME"
                                                            else if Normalized = null then "INVALID_TYPE"
                                                            else if Date.DayOfWeek(Normalized, Day.Monday) <> 0 then "NON_MONDAY_DATE"
                                                            else null
                                                    in
                                                        [Value = Normalized, Code = Code],
                                        ValidateCount = (value as any) as record =>
                                            let
                                                Safe = try value
                                            in
                                                if Safe[HasError] then
                                                    [Value = null, Code = "INVALID_TYPE"]
                                                else
                                                    let
                                                        Candidate = Safe[Value],
                                                        IsNumber = Value.Is(Candidate, type number),
                                                        IsWholeTry = if IsNumber then try Number.Mod(Candidate, 1) = 0 else [HasError = true, Value = false],
                                                        IsWhole = if IsWholeTry[HasError] then false else IsWholeTry[Value],
                                                        Int64Try = if IsNumber then try Int64.From(Candidate) else [HasError = true, Value = null],
                                                        Code =
                                                            if Candidate = null then "NULL_VALUE"
                                                            else if not IsNumber then "INVALID_TYPE"
                                                            else if IsWholeTry[HasError] then "OUT_OF_RANGE"
                                                            else if not IsWhole then "FRACTIONAL_COUNT"
                                                            else if Candidate < 0 then "NEGATIVE_COUNT"
                                                            else if Int64Try[HasError] then "OUT_OF_RANGE"
                                                            else null,
                                                        Normalized = if Code = null then Int64Try[Value] else null
                                                    in
                                                        [Value = Normalized, Code = Code],
                                        ValidateRow = (row as record) as record =>
                                            let
                                                RowReferenceTry = try Record.Field(row, "__RowReference"),
                                                RowReference = if RowReferenceTry[HasError] then null else RowReferenceTry[Value],
                                                WeekTry = try Record.Field(row, "WeekStart"),
                                                PlantTry = try Record.Field(row, "Plant"),
                                                PlannedTry = try Record.Field(row, "PlannedUnits"),
                                                ProducedTry = try Record.Field(row, "ProducedUnits"),
                                                ScrapTry = try Record.Field(row, "ScrapUnits"),
                                                WeekResult = if WeekTry[HasError] then [Value = null, Code = "INVALID_TYPE"] else ValidateDate(WeekTry[Value]),
                                                PlantValue = if PlantTry[HasError] then null else PlantTry[Value],
                                                PlantCode =
                                                    if PlantTry[HasError] then "INVALID_TYPE"
                                                    else if PlantValue = null then "NULL_VALUE"
                                                    else if not Value.Is(PlantValue, type text) then "INVALID_TYPE"
                                                    else if not List.Contains({"A", "B", "C"}, PlantValue) then "UNKNOWN_PLANT"
                                                    else if PlantValue <> expectedPlant then "PLANT_FILENAME_MISMATCH"
                                                    else null,
                                                PlannedResult = if PlannedTry[HasError] then [Value = null, Code = "INVALID_TYPE"] else ValidateCount(PlannedTry[Value]),
                                                ProducedResult = if ProducedTry[HasError] then [Value = null, Code = "INVALID_TYPE"] else ValidateCount(ProducedTry[Value]),
                                                ScrapResult = if ScrapTry[HasError] then [Value = null, Code = "INVALID_TYPE"] else ValidateCount(ScrapTry[Value]),
                                                ScrapOverflow =
                                                    if ProducedResult[Value] <> null and ScrapResult[Value] <> null and ScrapResult[Value] > ProducedResult[Value]
                                                    then "SCRAP_GREATER_THAN_PRODUCED"
                                                    else null,
                                                Codes = List.RemoveNulls({WeekResult[Code], PlantCode, PlannedResult[Code], ProducedResult[Code], ScrapResult[Code], ScrapOverflow})
                                            in
                                                [
                                                    WeekStart = WeekResult[Value],
                                                    Plant = if PlantCode = "INVALID_TYPE" then null else PlantValue,
                                                    PlannedUnits = PlannedResult[Value],
                                                    ProducedUnits = ProducedResult[Value],
                                                    ScrapUnits = ScrapResult[Value],
                                                    SourceFile = sourceFile,
                                                    SourceRow = RowReference,
                                                    RowErrorCodes = Codes
                                                ],
                                        Rows =
                                            if List.Count(MissingColumns) > 0 then
                                                EmptyRows
                                            else
                                                Table.FromRecords(
                                                    List.Transform(Table.ToRecords(Indexed), each ValidateRow(_)),
                                                    {"WeekStart", "Plant", "PlannedUnits", "ProducedUnits", "ScrapUnits", "SourceFile", "SourceRow", "RowErrorCodes"},
                                                    MissingField.UseNull
                                                ),
                                        RowDiagnostics =
                                            Table.FromRecords(
                                                List.Combine(
                                                    List.Transform(
                                                        Table.ToRecords(Rows),
                                                        (row as record) => List.Transform(
                                                            row[RowErrorCodes],
                                                            (code as text) => Diagnostic("ERROR", code, row[Plant], row[WeekStart], row[SourceRow], "Source row failed the Operations contract: " & code)
                                                        )
                                                    )
                                                ),
                                                Table.ColumnNames(EmptyDiagnostics)
                                            ),
                                        Diagnostics =
                                            if List.Count(MissingColumns) > 0 then
                                                Table.Combine({MissingDiagnostics, ExtraDiagnostics})
                                            else
                                                Table.Combine({MissingDiagnostics, ExtraDiagnostics, RowDiagnostics})
                                    in
                                        [Rows = Rows, Diagnostics = Diagnostics]
in
    WorkbookResult
