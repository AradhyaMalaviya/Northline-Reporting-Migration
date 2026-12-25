let
    Source = Csv.Document(File.Contents("C:\Users\deepa\Downloads\data analyst projects\data\Period.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Headers, {{"PeriodID", Int64.Type}, {"Month", type text}}, "en-US")
in Typed