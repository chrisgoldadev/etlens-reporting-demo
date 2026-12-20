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
    FolderEnumerationFailed = if FolderResult = null then true else FolderResult[HasError],
    DiscoveryAvailable = if ConfigurationHasErrors then false else if FolderEnumerationFailed then false else true,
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
    Discovery = if DiscoveryAvailable then fn_DiscoverExpectedFiles(DirectContents, Plants) else [Files = Table.FromRecords({}, Table.ColumnNames(EmptyFiles)), Diagnostics = EmptyDiagnostics, Status = "INVALID"],
    Diagnostics = Table.Combine({ConfigurationDiagnostics, FolderError, Discovery[Diagnostics]}),
    Result = [
        Files = if DiscoveryAvailable then Discovery[Files] else Table.FromRecords({}, Table.ColumnNames(EmptyFiles)),
        Diagnostics = Diagnostics,
        Status = if Table.RowCount(Table.SelectRows(Diagnostics, each [Severity] = "ERROR")) > 0 then "INVALID" else "VALID"
    ]
in
    Result
