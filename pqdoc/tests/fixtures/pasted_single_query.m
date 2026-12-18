let
    Source = Csv.Document(File.Contents("C:\data\sample.csv")),
    Promoted = Table.PromoteHeaders(Source),
    Filtered = Table.SelectRows(Promoted, (_row) => _row[Value] <> null)
in
    Filtered
