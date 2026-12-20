// Direct-folder discovery. Folder.Contents is intentionally used instead of
// Folder.Files so subfolders are never traversed or opened.
let
    EmptyFiles = #table({"SourceFile", "NormalizedFileName", "ExpectedPlant", "Content"}, {}),
    EmptyDiagnostics = #table(
        {"Severity", "Code", "SourceFile", "Plant", "WeekStart", "RowReference", "Message"},
        {}
    ),
    Diagnostic = (severity as text, code as text, sourceFile as nullable text, plant as nullable text, message as text) as record =>
        [Severity = severity, Code = code, SourceFile = sourceFile, Plant = plant, WeekStart = null, RowReference = null, Message = message],
    PlantConfig = cfg_Plants,
    SettingsConfig = cfg_Settings,
    Plants = PlantConfig[Plants],
    ExpectedNames = Plants[NormalizedFileName],
    SourceFolder = SettingsConfig[SourceFolder],
    ConfigurationDiagnostics = Table.Combine({PlantConfig[Diagnostics], SettingsConfig[Diagnostics]}),
    ConfigurationHasErrors = Table.RowCount(Table.SelectRows(ConfigurationDiagnostics, each [Severity] = "ERROR")) > 0,
    FolderResult = if ConfigurationHasErrors or SourceFolder = null or Text.Trim(SourceFolder) = "" then null else try Folder.Contents(SourceFolder),
    FolderError =
        if ConfigurationHasErrors then
            EmptyDiagnostics
        else if FolderResult = null then
            #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("ERROR", "INVALID_FOLDER_CONFIGURATION", null, null, "The configured source folder is empty or unavailable."))})
        else if FolderResult[HasError] then
            #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("ERROR", "INVALID_FOLDER_CONFIGURATION", null, null, "The configured source folder could not be enumerated."))})
        else
            EmptyDiagnostics,
    DirectContents =
        if FolderResult = null then
            #table({"Name", "Content"}, {})
        else if FolderResult[HasError] then
            #table({"Name", "Content"}, {})
        else
            FolderResult[Value],
    WithFileFlag = Table.AddColumn(DirectContents, "IsFile", each try Value.Is([Content], type binary) otherwise false, type logical),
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
                    Plant = if PlantIndex < 0 then null else Plants{PlantIndex}[Plant]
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
                    Plant = if PlantIndex < 0 then null else Plants{PlantIndex}[Plant],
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
                            Plant = if PlantIndex < 0 then null else Plants{PlantIndex}[Plant],
                            DisplayName = if PlantIndex < 0 then expectedName else Plants{PlantIndex}[FileName]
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
    Diagnostics = Table.Combine({ConfigurationDiagnostics, FolderError, DuplicateDiagnostics, MissingDiagnostics, LockDiagnostics, UnrelatedDiagnostics, SubfolderDiagnostics}),
    Result = [
        Files = if ConfigurationHasErrors then Table.FromRecords({}, Table.ColumnNames(EmptyFiles)) else UniqueFiles,
        Diagnostics = Diagnostics,
        Status = if Table.RowCount(Table.SelectRows(Diagnostics, each [Severity] = "ERROR")) > 0 then "INVALID" else "VALID"
    ]
in
    Result
