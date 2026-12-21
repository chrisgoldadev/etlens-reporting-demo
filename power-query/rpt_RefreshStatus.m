// Connection-only status view. The timestamp is the completed evaluation
// timestamp carried by the authoritative snapshot, not an attempt timestamp.
let
    Snapshot = fact_Operations,
    RefreshStatus = Table.SelectRows(Snapshot, each [RecordType] = "STATUS")
in
    RefreshStatus
