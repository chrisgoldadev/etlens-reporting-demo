// Operator-editable settings with deterministic, fail-closed validation.
// Defaults are documented for the operator but are not silently substituted
// when the workbook table is missing, duplicated or malformed.
let
    EmptySettings = #table({"Setting", "Value"}, {}),
    EmptyDiagnostics = #table(
        {"Severity", "Code", "SourceFile", "Plant", "WeekStart", "RowReference", "Message"},
        {}
    ),
    Diagnostic = (code as text, message as text) as record =>
        [Severity = "ERROR", Code = code, SourceFile = null, Plant = null, WeekStart = null, RowReference = null, Message = message],
    RequiredSettings = {"SourceFolder", "TargetAttainment", "TargetScrap", "TimestampZone"},
    SettingsTry = try Excel.CurrentWorkbook(){[Name = "cfg_Settings"]}[Content],
    Raw = if SettingsTry[HasError] then EmptySettings else SettingsTry[Value],
    ColumnNamesTry = try Table.ColumnNames(Raw),
    ColumnNames = if ColumnNamesTry[HasError] then {} else ColumnNamesTry[Value],
    HasSchema = List.ContainsAll(ColumnNames, {"Setting", "Value"}),
    SchemaDiagnostics =
        if SettingsTry[HasError] then
            #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("MISSING_SETTINGS_CONFIGURATION", "The cfg_Settings table is required."))})
        else if not HasSchema then
            #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("INVALID_SETTINGS_CONFIGURATION_SCHEMA", "cfg_Settings must contain Setting and Value columns."))})
        else
            EmptyDiagnostics,
    RawRecords = if HasSchema then Table.ToRecords(Raw) else {},
    TypedRecords = List.Transform(
        RawRecords,
        (row as record) =>
            let
                NameTry = try Record.Field(row, "Setting"),
                ValueTry = try Record.Field(row, "Value"),
                NameValue = if NameTry[HasError] then null else if not Value.Is(NameTry[Value], type text) then null else Text.Trim(NameTry[Value]),
                ValueValue = if ValueTry[HasError] then null else if not Value.Is(ValueTry[Value], type text) then null else ValueTry[Value]
            in
                [Setting = NameValue, Value = ValueValue]
    ),
    InvalidValueCount = List.Count(List.Select(TypedRecords, each [Setting] = null or [Value] = null)),
    ValueDiagnostics =
        if InvalidValueCount > 0 then
            #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("INVALID_SETTINGS_CONFIGURATION_VALUE", "Every cfg_Settings Setting and Value must be text."))})
        else
            EmptyDiagnostics,
    DuplicateNames = List.Select(RequiredSettings, (name as text) => List.Count(List.Select(TypedRecords, each [Setting] = name)) > 1),
    MissingNames = List.Select(RequiredSettings, (name as text) => List.Count(List.Select(TypedRecords, each [Setting] = name)) = 0),
    DuplicateDiagnostics =
        if List.Count(DuplicateNames) > 0 then
            #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("DUPLICATE_SETTINGS_KEY", "cfg_Settings contains a duplicate required setting key."))})
        else
            EmptyDiagnostics,
    MissingDiagnostics =
        if List.Count(MissingNames) > 0 then
            #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("MISSING_SETTINGS_KEY", "cfg_Settings is missing one or more required setting keys."))})
        else
            EmptyDiagnostics,
    ReadValue = (name as text) as any =>
        let matches = List.Select(TypedRecords, each [Setting] = name)
        in if List.Count(matches) = 1 then matches{0}[Value] else null,
    SourceFolderRaw = ReadValue("SourceFolder"),
    TargetAttainmentRaw = ReadValue("TargetAttainment"),
    TargetScrapRaw = ReadValue("TargetScrap"),
    TimestampZoneRaw = ReadValue("TimestampZone"),
    SourceFolderInvalid = if SourceFolderRaw = null then true else Text.Trim(Text.From(SourceFolderRaw)) = "",
    TargetAttainmentTry = try Number.FromText(Text.From(TargetAttainmentRaw), "en-US"),
    TargetScrapTry = try Number.FromText(Text.From(TargetScrapRaw), "en-US"),
    TimestampZoneInvalid = if TimestampZoneRaw = null then true else TimestampZoneRaw <> "UTC",
    KeysValid = List.Count(DuplicateNames) = 0 and List.Count(MissingNames) = 0,
    ValueRangeDiagnostics =
        if KeysValid and (SourceFolderInvalid or TargetAttainmentTry[HasError] or TargetScrapTry[HasError] or TimestampZoneInvalid) then
            #table(Table.ColumnNames(EmptyDiagnostics), {Record.FieldValues(Diagnostic("INVALID_SETTINGS_VALUE", "SourceFolder, numeric targets and TimestampZone=UTC must be valid and deterministic."))})
        else
            EmptyDiagnostics,
    Diagnostics = Table.Combine({SchemaDiagnostics, ValueDiagnostics, DuplicateDiagnostics, MissingDiagnostics, ValueRangeDiagnostics}),
    Result = [
        Settings = if HasSchema then Raw else EmptySettings,
        SourceFolder = if SourceFolderInvalid then null else Text.Trim(Text.From(SourceFolderRaw)),
        TargetAttainment = if TargetAttainmentTry[HasError] then null else TargetAttainmentTry[Value],
        TargetScrap = if TargetScrapTry[HasError] then null else TargetScrapTry[Value],
        TimestampZone = if TimestampZoneRaw = null then null else Text.From(TimestampZoneRaw),
        Diagnostics = Diagnostics,
        Status = if Table.RowCount(Diagnostics) > 0 then "INVALID" else "VALID"
    ]
in
    Result
