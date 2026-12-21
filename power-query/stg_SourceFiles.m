// Downstream discovery/composition over the isolated source-access boundary.
// src_SourceFolder owns the only direct Folder.Contents access so this query
// does not combine a data source with references to configuration queries.
let
    EmptyFiles = #table({"SourceFile", "NormalizedFileName", "ExpectedPlant", "Content"}, {}),
    EmptyDiagnostics = #table(
        {"Severity", "Code", "SourceFile", "Plant", "WeekStart", "RowReference", "Message"},
        {}
    ),
    Diagnostic = (severity as text, code as text, sourceFile as nullable text, plant as nullable text, message as text) as record =>
        [Severity = severity, Code = code, SourceFile = sourceFile, Plant = plant, WeekStart = null, RowReference = null, Message = message],
    SourceAccess = src_SourceFolder,
    PlantConfig = cfg_Plants,
    SettingsConfig = cfg_Settings,
    Plants = PlantConfig[Plants],
    ExpectedNames = Plants[NormalizedFileName],
    ConfigurationDiagnostics = Table.Combine({PlantConfig[Diagnostics], SettingsConfig[Diagnostics]}),
    ConfigurationHasErrors = Table.RowCount(Table.SelectRows(ConfigurationDiagnostics, each [Severity] = "ERROR")) > 0,
    DirectContents = SourceAccess[Contents],
    FolderEnumerationFailed = SourceAccess[FolderEnumerationFailed],
    DiscoveryAvailable = if ConfigurationHasErrors then false else if FolderEnumerationFailed then false else true,
    FolderError =
        if ConfigurationHasErrors then
            EmptyDiagnostics
        else if FolderEnumerationFailed then
            #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("ERROR", "INVALID_FOLDER_CONFIGURATION", null, null, "The configured source folder could not be enumerated."))})
        else
            EmptyDiagnostics,
    Discovery = if DiscoveryAvailable then fn_DiscoverExpectedFiles(DirectContents, Plants) else [Files = Table.FromRecords({}, Table.ColumnNames(EmptyFiles)), Diagnostics = EmptyDiagnostics, Status = "INVALID"],
    Diagnostics = Table.Combine({ConfigurationDiagnostics, FolderError, Discovery[Diagnostics]}),
    Result = [
        Files = if DiscoveryAvailable then Discovery[Files] else Table.FromRecords({}, Table.ColumnNames(EmptyFiles)),
        Diagnostics = Diagnostics,
        Status = if Table.RowCount(Table.SelectRows(Diagnostics, each [Severity] = "ERROR")) > 0 then "INVALID" else "VALID"
    ]
in
    Result
