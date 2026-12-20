// D3a configuration query. The operator edits the cfg_Settings Excel table,
// not this query, after moving the technical workbook.
let
    EmptySettings = #table({"Setting", "Value"}, {}),
    SettingsTry = try Excel.CurrentWorkbook(){[Name = "cfg_Settings"]}[Content],
    RawSettings = if SettingsTry[HasError] then EmptySettings else SettingsTry[Value],
    HasSchema = List.ContainsAll(Table.ColumnNames(RawSettings), {"Setting", "Value"}),
    SchemaSettings = if HasSchema then RawSettings else EmptySettings,
    TypedSettings = Table.TransformColumnTypes(SchemaSettings, {{"Setting", type text}, {"Value", type text}}),
    Defaults = #table(
        {"Setting", "Value"},
        {
            {"SourceFolder", null},
            {"TargetAttainment", "1"},
            {"TargetScrap", "0.03"},
            {"TimestampZone", "UTC"}
        }
    ),
    Combined = Table.Combine({TypedSettings, Defaults}),
    Settings = Table.Distinct(Combined, {"Setting"}),
    ReadValue = (name as text) as any => try Settings{[Setting = name]}[Value] otherwise null,
    SourceFolder = ReadValue("SourceFolder"),
    TargetAttainmentTry = try Number.FromText(Text.From(ReadValue("TargetAttainment")), "en-US"),
    TargetScrapTry = try Number.FromText(Text.From(ReadValue("TargetScrap")), "en-US"),
    TimestampZone = Text.From(ReadValue("TimestampZone")),
    Result = [
        Settings = Settings,
        SourceFolder = if SourceFolder = null then null else Text.Trim(Text.From(SourceFolder)),
        TargetAttainment = if TargetAttainmentTry[HasError] then 1 else TargetAttainmentTry[Value],
        TargetScrap = if TargetScrapTry[HasError] then 0.03 else TargetScrapTry[Value],
        TimestampZone = if TimestampZone = "" then "UTC" else TimestampZone
    ]
in
    Result
