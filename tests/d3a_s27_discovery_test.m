// Isolated native M test query. Add this query only to a disposable operator
// workbook; it is not part of the production load plan.
let
    EmptyBinary = Binary.FromText("", BinaryEncoding.Base64),
    SyntheticContents = #table(
        {"Name", "Content"},
        {
            {"PLANT-A.XLSX", EmptyBinary},
            {"plant-a.xlsx", EmptyBinary},
            {"plant-b.xlsx", EmptyBinary},
            {"plant-c.xlsx", EmptyBinary}
        }
    ),
    Discovery = fn_DiscoverExpectedFiles(SyntheticContents, cfg_Plants[Plants]),
    Result = [
        Status = Discovery[Status],
        ErrorCodes = List.Sort(Table.Column(Table.SelectRows(Discovery[Diagnostics], each [Severity] = "ERROR"), "Code")),
        HasMissingExpectedFile = List.Contains(Table.Column(Table.SelectRows(Discovery[Diagnostics], each [Severity] = "ERROR"), "Code"), "MISSING_EXPECTED_FILE"),
        HasAmbiguousExpectedFile = List.Contains(Table.Column(Table.SelectRows(Discovery[Diagnostics], each [Severity] = "ERROR"), "Code"), "AMBIGUOUS_EXPECTED_FILE")
    ]
in
    Result
