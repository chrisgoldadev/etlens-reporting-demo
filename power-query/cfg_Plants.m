// Fixed v1 plant roster. The operator may edit the mapping table values, but
// the D1 contract remains A/B/C and exact expected filenames.
let
    Defaults = #table(
        {"Plant", "FileName"},
        {
            {"A", "plant-a.xlsx"},
            {"B", "plant-b.xlsx"},
            {"C", "plant-c.xlsx"}
        }
    ),
    PlantsTry = try Excel.CurrentWorkbook(){[Name = "cfg_Plants"]}[Content],
    RawPlants = if PlantsTry[HasError] then Defaults else PlantsTry[Value],
    HasSchema = List.ContainsAll(Table.ColumnNames(RawPlants), {"Plant", "FileName"}),
    SchemaPlants = if HasSchema then RawPlants else Defaults,
    TypedPlants = Table.TransformColumnTypes(SchemaPlants, {{"Plant", type text}, {"FileName", type text}}),
    Normalized = Table.TransformColumns(TypedPlants, {{"Plant", each Text.Upper(Text.Trim(_)), type text}, {"FileName", each Text.Trim(_), type text}}),
    WithExpectedName = Table.AddColumn(Normalized, "NormalizedFileName", each Text.Lower([FileName]), type text),
    Result = Table.Distinct(WithExpectedName, {"Plant"})
in
    Result
