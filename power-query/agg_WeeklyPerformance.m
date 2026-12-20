// Connection-only view over the authoritative tagged snapshot.
let
    Snapshot = fact_Operations,
    Weekly = Table.SelectRows(Snapshot, each [RecordType] = "AGGREGATE")
in
    Weekly
