// Read one binary workbook. The function only accepts a native Excel Table
// named Operations; it never falls back to a sheet or an A1 range.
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
    WorkbookTry = try Excel.Workbook(fileBinary, null, true),
    WorkbookResult =
        if WorkbookTry[HasError] then
            [
                Rows = EmptyRows,
                Diagnostics = #table(
                    Table.ColumnNames(EmptyDiagnostics),
                    {Record.FieldValues(Diagnostic("ERROR", "CORRUPT_EXPECTED_WORKBOOK", expectedPlant, null, null, "The expected workbook could not be opened by Excel.Workbook."))}
                )
            ]
        else
            let
                WorkbookTables = Table.SelectRows(WorkbookTry[Value], each [Kind] = "Table" and [Item] = "Operations"),
                TableCount = Table.RowCount(WorkbookTables),
                TableError =
                    if TableCount = 0 then
                        #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("ERROR", "MISSING_OPERATIONS_TABLE", expectedPlant, null, null, "No native Operations table was found."))})
                    else if TableCount > 1 then
                        #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("ERROR", "AMBIGUOUS_OPERATIONS_TABLE", expectedPlant, null, null, "More than one native Operations table was found."))})
                    else
                        EmptyDiagnostics,
                Extracted =
                    if TableCount <> 1 then
                        [Rows = EmptyRows, Diagnostics = TableError]
                    else
                        let
                            RawTable = WorkbookTables{0}[Data],
                            ColumnNames = Table.ColumnNames(RawTable),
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
                            Indexed = Table.AddIndexColumn(RawTable, "__RowReference", 1, 1, Int64.Type),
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
                                            IsWhole = if IsNumber then Number.Mod(Candidate, 1) = 0 else false,
                                            Code =
                                                if Candidate = null then "NULL_VALUE"
                                                else if not IsNumber then "INVALID_TYPE"
                                                else if not IsWhole then "FRACTIONAL_COUNT"
                                                else if Candidate < 0 then "NEGATIVE_COUNT"
                                                else null,
                                            Normalized = if Code = null then Int64.From(Candidate) else null
                                        in
                                            [Value = Normalized, Code = Code],
                            ValidateRow = (row as record) as record =>
                                let
                                    RowReference = Record.Field(row, "__RowReference"),
                                    WeekResult = ValidateDate(Record.FieldOrDefault(row, "WeekStart", null)),
                                    PlantTry = try Record.FieldOrDefault(row, "Plant", null),
                                    PlantValue = if PlantTry[HasError] then null else PlantTry[Value],
                                    PlantCode =
                                        if PlantTry[HasError] then "INVALID_TYPE"
                                        else if PlantValue = null then "NULL_VALUE"
                                        else if not Value.Is(PlantValue, type text) then "INVALID_TYPE"
                                        else if not List.Contains({"A", "B", "C"}, PlantValue) then "UNKNOWN_PLANT"
                                        else if PlantValue <> expectedPlant then "PLANT_FILENAME_MISMATCH"
                                        else null,
                                    PlannedResult = ValidateCount(Record.FieldOrDefault(row, "PlannedUnits", null)),
                                    ProducedResult = ValidateCount(Record.FieldOrDefault(row, "ProducedUnits", null)),
                                    ScrapResult = ValidateCount(Record.FieldOrDefault(row, "ScrapUnits", null)),
                                    ScrapOverflow =
                                        if ProducedResult[Value] <> null and ScrapResult[Value] <> null and ScrapResult[Value] > ProducedResult[Value]
                                        then "SCRAP_GREATER_THAN_PRODUCED"
                                        else null,
                                    Codes = List.RemoveNulls({WeekResult[Code], PlantCode, PlannedResult[Code], ProducedResult[Code], ScrapResult[Code], ScrapOverflow})
                                in
                                    [
                                        WeekStart = WeekResult[Value],
                                        Plant = PlantValue,
                                        PlannedUnits = PlannedResult[Value],
                                        ProducedUnits = ProducedResult[Value],
                                        ScrapUnits = ScrapResult[Value],
                                        SourceFile = sourceFile,
                                        SourceRow = RowReference,
                                        RowErrorCodes = Codes
                                    ],
                            Rows = Table.FromRecords(
                                List.Transform(Table.ToRecords(Indexed), each ValidateRow(_)),
                                {"WeekStart", "Plant", "PlannedUnits", "ProducedUnits", "ScrapUnits", "SourceFile", "SourceRow", "RowErrorCodes"},
                                MissingField.UseNull
                            ),
                            RowDiagnostics = Table.FromRecords(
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
                            Diagnostics = if List.Count(MissingColumns) > 0 then Table.Combine({MissingDiagnostics, ExtraDiagnostics}) else Table.Combine({MissingDiagnostics, ExtraDiagnostics, RowDiagnostics})
                        in
                            if List.Count(MissingColumns) > 0 then [Rows = EmptyRows, Diagnostics = Diagnostics] else [Rows = Rows, Diagnostics = Diagnostics]
            in
                Extracted
    Result = WorkbookResult
in
    Result
