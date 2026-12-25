let
    Source = Csv.Document(File.Contents("C:\Users\deepa\Downloads\data analyst projects\data\Customer.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Headers, {{"CustomerID", type text}, {"Region", type text}}, "en-US")
in Typed