// Formula Firewall source-access boundary.
// This query intentionally references no other Power Query query. It reads
// the operator-owned workbook tables locally, validates that they are usable,
// and only then accesses the configured folder. Downstream discovery and
// diagnostics are composed by stg_SourceFiles.
let
    EmptyContents = #table({"Content", "Name", "Extension", "Date accessed", "Date modified", "Date created", "Attributes", "Folder Path"}, {}),
    EmptySettings = #table({"Setting", "Value"}, {}),
    EmptyPlants = #table({"Plant", "FileName"}, {}),
    RequiredSettings = {"SourceFolder", "TargetAttainment", "TargetScrap", "TimestampZone"},
    ExpectedPlantKeys = {"A|plant-a.xlsx", "B|plant-b.xlsx", "C|plant-c.xlsx"},

    SettingsTry = try Excel.CurrentWorkbook(){[Name = "cfg_Settings"]}[Content],
    SettingsRaw = if SettingsTry[HasError] then EmptySettings else SettingsTry[Value],
    SettingsColumnsTry = try Table.ColumnNames(SettingsRaw),
    SettingsColumns = if SettingsColumnsTry[HasError] then {} else SettingsColumnsTry[Value],
    SettingsHasSchema = List.ContainsAll(SettingsColumns, {"Setting", "Value"}),
    SettingsRecords = if SettingsHasSchema then Table.ToRecords(SettingsRaw) else {},
    SettingsTyped = List.Transform(
        SettingsRecords,
        (row as record) =>
            let
                NameTry = try Record.Field(row, "Setting"),
                ValueTry = try Record.Field(row, "Value"),
                NameValue = if NameTry[HasError] then null else if not Value.Is(NameTry[Value], type text) then null else Text.Trim(NameTry[Value]),
                ValueValue = if ValueTry[HasError] then null else if not Value.Is(ValueTry[Value], type text) then null else ValueTry[Value]
            in
                [Setting = NameValue, Value = ValueValue]
    ),
    InvalidSettingsValueCount = List.Count(List.Select(SettingsTyped, each [Setting] = null or [Value] = null)),
    DuplicateSettings = List.Select(RequiredSettings, (name as text) => List.Count(List.Select(SettingsTyped, each [Setting] = name)) > 1),
    MissingSettings = List.Select(RequiredSettings, (name as text) => List.Count(List.Select(SettingsTyped, each [Setting] = name)) = 0),
    SettingsKeysValid = List.Count(DuplicateSettings) = 0 and List.Count(MissingSettings) = 0,
    ReadSetting = (name as text) as any =>
        let matches = List.Select(SettingsTyped, each [Setting] = name)
        in if List.Count(matches) = 1 then matches{0}[Value] else null,
    SourceFolderRaw = ReadSetting("SourceFolder"),
    TargetAttainmentRaw = ReadSetting("TargetAttainment"),
    TargetScrapRaw = ReadSetting("TargetScrap"),
    TimestampZoneRaw = ReadSetting("TimestampZone"),
    SourceFolderInvalid = if SourceFolderRaw = null then true else Text.Trim(Text.From(SourceFolderRaw)) = "",
    TargetAttainmentTry = try Number.FromText(Text.From(TargetAttainmentRaw), "en-US"),
    TargetScrapTry = try Number.FromText(Text.From(TargetScrapRaw), "en-US"),
    TimestampZoneInvalid = if TimestampZoneRaw = null then true else TimestampZoneRaw <> "UTC",
    SettingsValid =
        not SettingsTry[HasError]
            and SettingsHasSchema
            and InvalidSettingsValueCount = 0
            and SettingsKeysValid
            and not SourceFolderInvalid
            and not TargetAttainmentTry[HasError]
            and not TargetScrapTry[HasError]
            and not TimestampZoneInvalid,

    PlantsTry = try Excel.CurrentWorkbook(){[Name = "cfg_Plants"]}[Content],
    PlantsRaw = if PlantsTry[HasError] then EmptyPlants else PlantsTry[Value],
    PlantsColumnsTry = try Table.ColumnNames(PlantsRaw),
    PlantsColumns = if PlantsColumnsTry[HasError] then {} else PlantsColumnsTry[Value],
    PlantsHasSchema = List.ContainsAll(PlantsColumns, {"Plant", "FileName"}),
    PlantsRecords = if PlantsHasSchema then Table.ToRecords(PlantsRaw) else {},
    PlantsTyped = List.Transform(
        PlantsRecords,
        (row as record) =>
            let
                PlantTry = try Record.Field(row, "Plant"),
                FileTry = try Record.Field(row, "FileName"),
                PlantValue = if PlantTry[HasError] then null else if not Value.Is(PlantTry[Value], type text) then null else Text.Upper(Text.Trim(PlantTry[Value])),
                FileValue = if FileTry[HasError] then null else if not Value.Is(FileTry[Value], type text) then null else Text.Lower(Text.Trim(FileTry[Value]))
            in
                [Plant = PlantValue, FileName = FileValue]
    ),
    InvalidPlantValueCount = List.Count(List.Select(PlantsTyped, each [Plant] = null or [FileName] = null)),
    ValidPlantRecords = List.Select(PlantsTyped, each [Plant] <> null and [FileName] <> null),
    PlantKeys = List.Transform(ValidPlantRecords, each [Plant] & "|" & [FileName]),
    PlantsValid =
        not PlantsTry[HasError]
            and PlantsHasSchema
            and InvalidPlantValueCount = 0
            and List.Count(List.Distinct(PlantKeys)) = List.Count(PlantKeys)
            and List.Count(List.Difference(ExpectedPlantKeys, PlantKeys)) = 0
            and List.Count(List.Difference(PlantKeys, ExpectedPlantKeys)) = 0,

    ConfigurationValid = SettingsValid and PlantsValid,
    SourceFolder = if SettingsValid then Text.Trim(Text.From(SourceFolderRaw)) else null,
    FolderResult = if ConfigurationValid and SourceFolder <> null and SourceFolder <> "" then try Folder.Contents(SourceFolder) else null,
    FolderEnumerationFailed = if not ConfigurationValid then false else if FolderResult = null then true else FolderResult[HasError],
    Contents = if FolderResult = null then EmptyContents else if FolderResult[HasError] then EmptyContents else FolderResult[Value]
in
    [
        Contents = Contents,
        ConfigurationValid = ConfigurationValid,
        FolderEnumerationFailed = FolderEnumerationFailed,
        SourceFolder = SourceFolder
    ]
