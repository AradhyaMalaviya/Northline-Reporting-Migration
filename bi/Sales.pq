let
    Source = Csv.Document(File.Contents("C:\Users\deepa\Downloads\data analyst projects\data\Raw.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Headers, {{"OrderID", type text}, {"PeriodID", Int64.Type}, {"CustomerID", type text}, {"ProductID", type text}, {"Units", Int64.Type}, {"Price", Int64.Type}, {"Cost", Int64.Type}, {"Status", type text}}, "en-US"),
    Clean = Table.TransformColumns(Typed, {{"OrderID", Text.Trim, type text}, {"Status", each Text.Upper(Text.Trim(_)), type text}, {"ProductID", each Text.Upper(Text.Trim(_)), type text}, {"CustomerID", each Text.Upper(Text.Trim(_)), type text}}),
    UniqueRows = Table.Distinct(Clean),
    Checked = if Table.RowCount(UniqueRows) = Table.RowCount(Table.Distinct(UniqueRows, {"OrderID"})) then UniqueRows else error "Conflicting order IDs",
    Paid = Table.SelectRows(Checked, each [Status] = "PAID"),
    Net = Table.AddColumn(Paid, "RevenueAmount", each [Units]*[Price], Int64.Type),
    Gross = Table.AddColumn(Net, "ProfitAmount", each [Units]*([Price]-[Cost]), Int64.Type),
    Output = Table.RemoveColumns(Gross, {"Price","Cost","Status"})
in Output