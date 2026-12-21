// Read one binary workbook. The function only accepts a native Excel Table
// named Operations; it searches every worksheet and never assumes an active
// sheet or an A1 origin. Scalar values are forced inside explicit try scopes so
// Excel error cells and provider laziness become controlled diagnostics.
(fileBinary as binary, sourceFile as text, expectedPlant as text) as record =>
let
    RequiredColumns = {"WeekStart", "Plant", "PlannedUnits", "ProducedUnits", "ScrapUnits"},
    SupportedExcelDateSystem = "1900",
    Excel1900Origin = #date(1899, 12, 30),
    MinimumExcelSerial = 1,
    MaximumExcelSerial = 2958465,
    EmptyRows = #table(
        {"WeekStart", "Plant", "PlannedUnits", "ProducedUnits", "ScrapUnits", "SourceFile", "SourceRow", "RowErrorCodes", "RowErrorMessages"},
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
                                        ObservedType = (value as any) as text =>
                                            if value = null then "null"
                                            else if Value.Is(value, type date) then "date"
                                            else if Value.Is(value, type datetime) then "datetime"
                                            else if Value.Is(value, type number) then "number"
                                            else if Value.Is(value, type text) then "text"
                                            else "unsupported",
                                        ValidateDate = (value as any, columnName as text) as record =>
                                            let
                                                Safe = try value
                                            in
                                                if Safe[HasError] then
                                                    [Value = null, Code = "INVALID_TYPE", Message = columnName & " could not be read (observed type error)."]
                                                else
                                                    let
                                                        Candidate = Safe[Value],
                                                        IsDate = Value.Is(Candidate, type date),
                                                        IsDateTime = Value.Is(Candidate, type datetime),
                                                        IsNumber = Value.Is(Candidate, type number),
                                                        Midnight = if IsDateTime then Time.From(Candidate) = #time(0, 0, 0) else false,
                                                        TypedDate = if IsDate then Date.From(Candidate) else if IsDateTime and Midnight then Date.From(Candidate) else null,
                                                        TypedCode =
                                                            if Candidate = null then "NULL_VALUE"
                                                            else if IsDateTime and not Midnight then "DATE_HAS_TIME"
                                                            else if not IsDate and not IsDateTime then "INVALID_TYPE"
                                                            else if Date.DayOfWeek(TypedDate, Day.Monday) <> 0 then "NON_MONDAY_DATE"
                                                            else null,
                                                        TypedMessage =
                                                            if Candidate = null then columnName & " is null (observed type null)."
                                                            else if IsDateTime and not Midnight then columnName & " has a non-midnight datetime (observed type datetime)."
                                                            else if not IsDate and not IsDateTime and not IsNumber then columnName & " is not a supported date representation (observed type " & ObservedType(Candidate) & ")."
                                                            else if TypedCode = "NON_MONDAY_DATE" then columnName & " is not a Monday after date normalization (observed type " & ObservedType(Candidate) & ")."
                                                            else null,
                                                        SerialTry = if IsNumber then try Number.From(Candidate) else [HasError = true, Value = null],
                                                        Serial = if SerialTry[HasError] then null else SerialTry[Value],
                                                        FractionTry = if SerialTry[HasError] then [HasError = true, Value = null] else try Number.Mod(Serial, 1),
                                                        FiniteTry = if SerialTry[HasError] then [HasError = true, Value = false] else try Number.Abs(Serial) <= 1E+308,
                                                        Finite = if FiniteTry[HasError] then false else if Value.Is(FiniteTry[Value], type logical) then FiniteTry[Value] else false,
                                                        RangeTry = if SerialTry[HasError] or not Finite then [HasError = true, Value = false] else try Serial >= MinimumExcelSerial and Serial <= MaximumExcelSerial,
                                                        FractionalTry = if FractionTry[HasError] then [HasError = true, Value = false] else try FractionTry[Value] <> 0,
                                                        Fractional = if FractionalTry[HasError] then false else if Value.Is(FractionalTry[Value], type logical) then FractionalTry[Value] else false,
                                                        InRange = if RangeTry[HasError] then false else if Value.Is(RangeTry[Value], type logical) then RangeTry[Value] else false,
                                                        ReservedSerial = if SerialTry[HasError] then false else Serial = 60,
                                                        WholeDateSerial = if SerialTry[HasError] then null else if ReservedSerial then null else if Serial < 60 then Serial + 1 else Serial,
                                                        SerialDateTry = if not IsNumber or SerialTry[HasError] or FractionTry[HasError] or not InRange or Fractional or ReservedSerial then [HasError = true, Value = null] else try Date.AddDays(Excel1900Origin, WholeDateSerial),
                                                        SerialDate = if SerialDateTry[HasError] then null else SerialDateTry[Value],
                                                        SerialCode =
                                                            if not IsNumber then TypedCode
                                                            else if SerialTry[HasError] or not Finite or FractionTry[HasError] or not InRange or ReservedSerial then "INVALID_TYPE"
                                                            else if Fractional then "DATE_HAS_TIME"
                                                            else if SerialDateTry[HasError] then "INVALID_TYPE"
                                                            else if Date.DayOfWeek(SerialDate, Day.Monday) <> 0 then "NON_MONDAY_DATE"
                                                            else null,
                                                        SerialMessage =
                                                            if not IsNumber then TypedMessage
                                                            else if SerialTry[HasError] or not Finite or FractionTry[HasError] or not InRange or ReservedSerial then columnName & " has a non-finite, unsupported or out-of-range Excel " & SupportedExcelDateSystem & " serial (observed type number)."
                                                            else if Fractional then columnName & " has a fractional Excel " & SupportedExcelDateSystem & " serial date (observed type number)."
                                                            else if SerialDateTry[HasError] then columnName & " could not be normalized as an Excel " & SupportedExcelDateSystem & " serial date (observed type number)."
                                                            else if SerialCode = "NON_MONDAY_DATE" then columnName & " is not a Monday after Excel " & SupportedExcelDateSystem & " serial normalization (observed type number)."
                                                            else null,
                                                        Normalized = if IsNumber then SerialDate else TypedDate,
                                                        Code = if IsNumber then SerialCode else TypedCode,
                                                        Message = if IsNumber then SerialMessage else TypedMessage
                                                    in
                                                        [Value = Normalized, Code = Code, Message = Message],
                                        ValidateCount = (value as any, columnName as text) as record =>
                                            let
                                                Safe = try value
                                            in
                                                if Safe[HasError] then
                                                    [Value = null, Code = "INVALID_TYPE", Message = columnName & " could not be read (observed type error)."]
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
                                                        Message =
                                                            if Candidate = null then columnName & " is null (observed type null)."
                                                            else if not IsNumber then columnName & " is not a supported count (observed type " & ObservedType(Candidate) & ")."
                                                            else if IsWholeTry[HasError] or Int64Try[HasError] then columnName & " is outside the supported integer range (observed type number)."
                                                            else if not IsWhole then columnName & " is fractional (observed type number)."
                                                            else if Candidate < 0 then columnName & " is negative (observed type number)."
                                                            else null,
                                                        Normalized = if Code = null then Int64Try[Value] else null
                                                    in
                                                        [Value = Normalized, Code = Code, Message = Message],
                                        ValidateRow = (row as record) as record =>
                                            let
                                                RowReferenceTry = try Record.Field(row, "__RowReference"),
                                                RowReference = if RowReferenceTry[HasError] then null else RowReferenceTry[Value],
                                                WeekTry = try Record.Field(row, "WeekStart"),
                                                PlantTry = try Record.Field(row, "Plant"),
                                                PlannedTry = try Record.Field(row, "PlannedUnits"),
                                                ProducedTry = try Record.Field(row, "ProducedUnits"),
                                                ScrapTry = try Record.Field(row, "ScrapUnits"),
                                                WeekResult = if WeekTry[HasError] then [Value = null, Code = "INVALID_TYPE", Message = "WeekStart could not be read (observed type error)."] else ValidateDate(WeekTry[Value], "WeekStart"),
                                                PlantValue = if PlantTry[HasError] then null else PlantTry[Value],
                                                PlantValidation =
                                                    if PlantTry[HasError] then [Code = "INVALID_TYPE", Message = "Plant could not be read (observed type error)."]
                                                    else if PlantValue = null then [Code = "NULL_VALUE", Message = "Plant is null (observed type null)."]
                                                    else if not Value.Is(PlantValue, type text) then [Code = "INVALID_TYPE", Message = "Plant is not text (observed type " & ObservedType(PlantValue) & ")."]
                                                    else if not List.Contains({"A", "B", "C"}, PlantValue) then [Code = "UNKNOWN_PLANT", Message = "Plant is outside the configured roster (observed type text)."]
                                                    else if PlantValue <> expectedPlant then [Code = "PLANT_FILENAME_MISMATCH", Message = "Plant does not match the expected source file (observed type text)."]
                                                    else [Code = null, Message = null],
                                                PlannedResult = if PlannedTry[HasError] then [Value = null, Code = "INVALID_TYPE", Message = "PlannedUnits could not be read (observed type error)."] else ValidateCount(PlannedTry[Value], "PlannedUnits"),
                                                ProducedResult = if ProducedTry[HasError] then [Value = null, Code = "INVALID_TYPE", Message = "ProducedUnits could not be read (observed type error)."] else ValidateCount(ProducedTry[Value], "ProducedUnits"),
                                                ScrapResult = if ScrapTry[HasError] then [Value = null, Code = "INVALID_TYPE", Message = "ScrapUnits could not be read (observed type error)."] else ValidateCount(ScrapTry[Value], "ScrapUnits"),
                                                ScrapOverflow =
                                                    if ProducedResult[Value] <> null and ScrapResult[Value] <> null and ScrapResult[Value] > ProducedResult[Value]
                                                    then [Code = "SCRAP_GREATER_THAN_PRODUCED", Message = "ScrapUnits exceeds ProducedUnits (observed type number)."]
                                                    else null,
                                                ErrorResults = List.RemoveNulls({WeekResult, PlantValidation, PlannedResult, ProducedResult, ScrapResult, ScrapOverflow}),
                                                Codes = List.RemoveNulls(List.Transform(ErrorResults, each _[Code])),
                                                Messages = List.RemoveNulls(List.Transform(ErrorResults, each _[Message]))
                                            in
                                                [
                                                    WeekStart = WeekResult[Value],
                                                    Plant = if PlantValidation[Code] = "INVALID_TYPE" then null else PlantValue,
                                                    PlannedUnits = PlannedResult[Value],
                                                    ProducedUnits = ProducedResult[Value],
                                                    ScrapUnits = ScrapResult[Value],
                                                    SourceFile = sourceFile,
                                                    SourceRow = RowReference,
                                                    RowErrorCodes = Codes,
                                                    RowErrorMessages = Messages
                                                ],
                                        Rows =
                                            if List.Count(MissingColumns) > 0 then
                                                EmptyRows
                                            else
                                                Table.FromRecords(
                                                    List.Transform(Table.ToRecords(Indexed), each ValidateRow(_)),
                                                    {"WeekStart", "Plant", "PlannedUnits", "ProducedUnits", "ScrapUnits", "SourceFile", "SourceRow", "RowErrorCodes", "RowErrorMessages"},
                                                    MissingField.UseNull
                                                ),
                                        RowDiagnostics =
                                            Table.FromRecords(
                                                List.Combine(
                                                    List.Transform(
                                                        Table.ToRecords(Rows),
                                                        (row as record) => List.Transform(
                                                            List.Zip({row[RowErrorCodes], row[RowErrorMessages]}),
                                                            (error as list) => Diagnostic("ERROR", error{0}, row[Plant], row[WeekStart], row[SourceRow], error{1})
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
