// Shared discovery/classification logic. Production supplies Folder.Contents;
// the isolated native S27 query supplies a synthetic table with the same
// Name/Content columns. No test-only switch is exposed to the product.
(inputContents as table, plants as table) as record =>
let
    EmptyFiles = #table({"SourceFile", "NormalizedFileName", "ExpectedPlant", "Content"}, {}),
    EmptyDiagnostics = #table(
        {"Severity", "Code", "SourceFile", "Plant", "WeekStart", "RowReference", "Message"},
        {}
    ),
    Diagnostic = (severity as text, code as text, sourceFile as nullable text, plant as nullable text, message as text) as record =>
        [Severity = severity, Code = code, SourceFile = sourceFile, Plant = plant, WeekStart = null, RowReference = null, Message = message],
    ExpectedNames = plants[NormalizedFileName],
    WithFileFlag = Table.AddColumn(inputContents, "IsFile", each try Value.Is([Content], type binary) otherwise false, type logical),
    WithNormalizedName = Table.AddColumn(WithFileFlag, "NormalizedFileName", each Text.Lower(Text.From([Name])), type text),
    FilesOnly = Table.SelectRows(WithNormalizedName, each [IsFile]),
    ExpectedCandidates = Table.SelectRows(FilesOnly, each List.Contains(ExpectedNames, [NormalizedFileName])),
    CandidateGroups = Table.Group(ExpectedCandidates, {"NormalizedFileName"}, {{"Matches", each _, type table}}),
    UniqueGroups = Table.SelectRows(CandidateGroups, each Table.RowCount([Matches]) = 1),
    UniqueFiles = Table.FromRecords(
        List.Transform(
            Table.ToRecords(UniqueGroups),
            (group as record) =>
                let
                    Match = group[Matches]{0},
                    PlantIndex = List.PositionOf(ExpectedNames, group[NormalizedFileName]),
                    Plant = if PlantIndex < 0 then null else plants{PlantIndex}[Plant]
                in
                    [SourceFile = Match[Name], NormalizedFileName = group[NormalizedFileName], ExpectedPlant = Plant, Content = Match[Content]]
        ),
        Table.ColumnNames(EmptyFiles)
    ),
    DuplicateDiagnostics = Table.FromRecords(
        List.Transform(
            Table.ToRecords(Table.SelectRows(CandidateGroups, each Table.RowCount([Matches]) > 1)),
            (group as record) =>
                let
                    PlantIndex = List.PositionOf(ExpectedNames, group[NormalizedFileName]),
                    Plant = if PlantIndex < 0 then null else plants{PlantIndex}[Plant],
                    Names = Text.Combine(List.Transform(group[Matches][Name], each Text.From(_)), ", ")
                in
                    Diagnostic("ERROR", "AMBIGUOUS_EXPECTED_FILE", Names, Plant, "More than one direct file matches the expected name after case normalization.")
        ),
        Table.ColumnNames(EmptyDiagnostics)
    ),
    MissingDiagnostics = Table.FromRecords(
        List.RemoveNulls(
            List.Transform(
                ExpectedNames,
                (expectedName as text) =>
                    if Table.RowCount(Table.SelectRows(CandidateGroups, each [NormalizedFileName] = expectedName)) = 0 then
                        let
                            PlantIndex = List.PositionOf(ExpectedNames, expectedName),
                            Plant = if PlantIndex < 0 then null else plants{PlantIndex}[Plant],
                            DisplayName = if PlantIndex < 0 then expectedName else plants{PlantIndex}[FileName]
                        in
                            Diagnostic("ERROR", "MISSING_EXPECTED_FILE", DisplayName, Plant, "Expected source file was not found in the configured folder.")
                    else
                        null
            )
        ),
        Table.ColumnNames(EmptyDiagnostics)
    ),
    LockDiagnostics = Table.FromRecords(
        List.Transform(
            Table.ToRecords(Table.SelectRows(FilesOnly, each Text.StartsWith([Name], "~$"))),
            (row as record) => Diagnostic("INFO", "INFO_LOCK_FILE", row[Name], null, "Excel lock file was ignored without opening its content.")
        ),
        Table.ColumnNames(EmptyDiagnostics)
    ),
    UnrelatedDiagnostics = Table.FromRecords(
        List.Transform(
            Table.ToRecords(Table.SelectRows(FilesOnly, each not Text.StartsWith([Name], "~$") and not List.Contains(ExpectedNames, [NormalizedFileName]))),
            (row as record) => Diagnostic("INFO", "INFO_UNRELATED_FILE", row[Name], null, "Unrelated direct file was ignored without opening its content.")
        ),
        Table.ColumnNames(EmptyDiagnostics)
    ),
    DirectoryRows = Table.SelectRows(WithFileFlag, each not [IsFile]),
    SubfolderDiagnostics =
        if Table.RowCount(DirectoryRows) = 0 then
            EmptyDiagnostics
        else
            #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("INFO", "INFO_SUBFOLDER_IGNORED", null, null, "Subfolders were ignored; discovery is direct-level only."))}),
    Diagnostics = Table.Combine({DuplicateDiagnostics, MissingDiagnostics, LockDiagnostics, UnrelatedDiagnostics, SubfolderDiagnostics})
in
    [
        Files = UniqueFiles,
        Diagnostics = Diagnostics,
        Status = if Table.RowCount(Table.SelectRows(Diagnostics, each [Severity] = "ERROR")) > 0 then "INVALID" else "VALID"
    ]
