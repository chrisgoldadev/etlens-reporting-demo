// Consolidate the unique expected workbooks returned by stg_SourceFiles.
// Every row is retained with RowErrorCodes and internal diagnostic messages;
// no invalid row is silently dropped.
let
    EmptyRows = #table(
        {"WeekStart", "Plant", "PlannedUnits", "ProducedUnits", "ScrapUnits", "SourceFile", "SourceRow", "RowErrorCodes", "RowErrorMessages"},
        {}
    ),
    EmptyDiagnostics = #table(
        {"Severity", "Code", "SourceFile", "Plant", "WeekStart", "RowReference", "Message"},
        {}
    ),
    Discovery = stg_SourceFiles,
    FileRecords = Table.ToRecords(Discovery[Files]),
    ReadResults = List.Transform(
        FileRecords,
        (file as record) =>
            let
                ReadTry = try fn_ReadOperations(file[Content], file[SourceFile], file[ExpectedPlant]),
                Fallback = [
                    Rows = EmptyRows,
                    Diagnostics = #table(
                        Table.ColumnNames(EmptyDiagnostics),
                        {{"ERROR", "CORRUPT_EXPECTED_WORKBOOK", file[SourceFile], file[ExpectedPlant], null, null, "The workbook reader failed before a controlled result was returned."}}
                    )
                ]
            in
                if ReadTry[HasError] then Fallback else ReadTry[Value]
    ),
    ReadRows = if List.Count(ReadResults) = 0 then EmptyRows else Table.Combine(List.Transform(ReadResults, each _[Rows])),
    ReadDiagnostics = if List.Count(ReadResults) = 0 then EmptyDiagnostics else Table.Combine(List.Transform(ReadResults, each _[Diagnostics])),
    Diagnostics = Table.Combine({Discovery[Diagnostics], ReadDiagnostics}),
    Result = [Rows = ReadRows, Diagnostics = Diagnostics, Status = if Table.RowCount(Table.SelectRows(Diagnostics, each [Severity] = "ERROR")) > 0 then "INVALID" else "VALID"]
in
    Result
