let
    Source = Csv.Document(File.Contents("C:\Users\deepa\Downloads\data analyst projects\data\Product.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Headers, {{"ProductID", type text}, {"Category", type text}}, "en-US")
in Typed