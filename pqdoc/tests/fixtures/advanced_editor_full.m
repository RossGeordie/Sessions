// pqdoc fixture — three shared queries: Server (connector), FilePath (PQ
// parameter), Cleaned (deliberately lint-flaggable O(rows^2) pattern)
shared Server = let
    Source = Web.Contents("https://example.com/api/data"),
    Parsed = Json.Document(Source)
in
    Parsed

shared FilePath = let
    FilePath = "C:\data\sample.xlsx",
    meta [IsParameterQuery = true, Type = type text, IsParameterQueryRequired = true]
in
    FilePath

shared Cleaned = let
    Source = Server,
    Filtered = Table.SelectRows(Source, (_row) => _row[Value] > 0),
    Counted = Table.RowCount(Table.SelectRows(Source, (_r) => _r[Key] = "x")),
    Typed = Table.TransformRows(Source, (_r) => Date.FromText(Text.From(_r[Date])))
in
    Typed
