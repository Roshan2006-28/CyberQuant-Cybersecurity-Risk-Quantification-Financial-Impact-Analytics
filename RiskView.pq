let
    Source = Excel.CurrentWorkbook(){[Name="RegisterFeed"]}[Content],
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Active = Table.SelectRows(Headers, each [Asset] <> null and [Asset] <> ""),
    Fields = Table.SelectColumns(Active,{"Asset","Department","Class","Band","Residual","Appetite"}),
    Typed = Table.TransformColumnTypes(Fields,{{"Asset",type text},{"Residual",Int64.Type},{"Department",type text},{"Class",type text},{"Band",type text},{"Appetite",type text}})
in
    Typed
