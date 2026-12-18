// Extracted from the DataMashup part of Cleaning.xlsx (query: tbl_PQ_Cleaned).
// Source table inside the same workbook: tbl_RawData (sheet: RawData),
// loaded with Excel.CurrentWorkbook(). Target: PQ_Output (tbl_PQ_Cleaned).
// Re-extract at any time with: python scripts/extract_power_query.py

section Section1;

shared tbl_PQ_Cleaned = let
    Source = Excel.CurrentWorkbook(){[Name="tbl_RawData"]}[Content],
    #"Changed Type" = Table.TransformColumnTypes(Source,{{"First Name", type text}, {"Last Name", type text}, {"Phone", type text}, {"Street Address", type text}, {"Zipcode", type text}, {"Req Date", type datetime}}),
    #"Inserted Merged Column" = Table.AddColumn(#"Changed Type", "Full Name", each Text.Combine({[First Name], [Last Name]}, " "), type text),
    #"Inserted Text Between Delimiters" = Table.AddColumn(#"Inserted Merged Column", "Text Between Delimiters", each Text.BetweenDelimiters([Phone], "(", ")"), type text),
    #"Renamed Columns" = Table.RenameColumns(#"Inserted Text Between Delimiters",{{"Text Between Delimiters", "Area Code"}}),
    #"Inserted Text After Delimiter" = Table.AddColumn(#"Renamed Columns", "Text After Delimiter", each Text.AfterDelimiter([Phone], " "), type text),
    #"Renamed Columns1" = Table.RenameColumns(#"Inserted Text After Delimiter",{{"Text After Delimiter", "Phone Number"}}),
    #"Replaced Value" = Table.ReplaceValue(#"Renamed Columns1",")","",Replacer.ReplaceText,{"Phone"}),
    #"Replaced Value1" = Table.ReplaceValue(#"Replaced Value","(","",Replacer.ReplaceText,{"Phone"}),
    #"Replaced Value2" = Table.ReplaceValue(#"Replaced Value1"," ","",Replacer.ReplaceText,{"Phone"}),
    #"Replaced Value3" = Table.ReplaceValue(#"Replaced Value2","-","",Replacer.ReplaceText,{"Phone"}),
    #"Inserted Text After Delimiter1" = Table.AddColumn(#"Replaced Value3", "Text After Delimiter", each Text.AfterDelimiter([Street Address], " "), type text),
    #"Renamed Columns2" = Table.RenameColumns(#"Inserted Text After Delimiter1",{{"Text After Delimiter", "Street Name"}}),
    #"Inserted Merged Column1" = Table.AddColumn(#"Renamed Columns2", "Street & Zipcode", each Text.Combine({[Street Name], [Zipcode]}, " - "), type text),
    #"Added Custom" = Table.AddColumn(#"Inserted Merged Column1", "Custom", each Text.Upper(Text.Start([First Name], 3)) & Text.Upper(Text.Start([Last Name], 3)) & [Area Code]),
    #"Renamed Columns3" = Table.RenameColumns(#"Added Custom",{{"Custom", "ID"}}),
    #"Replaced Value4" = Table.ReplaceValue(#"Renamed Columns3","St.","Street",Replacer.ReplaceText,{"Street Address"}),
    #"Inserted Text Before Delimiter" = Table.AddColumn(#"Replaced Value4", "Text Before Delimiter", each Text.BeforeDelimiter([Street Address], " "), type text),
    #"Renamed Columns4" = Table.RenameColumns(#"Inserted Text Before Delimiter",{{"Text Before Delimiter", "House Number"}}),
    #"Inserted Date" = Table.AddColumn(#"Renamed Columns4", "Date", each DateTime.Date([Req Date]), type date),
    #"Inserted Year" = Table.AddColumn(#"Inserted Date", "Year", each Date.Year([Date]), Int64.Type),
    #"Renamed Columns5" = Table.RenameColumns(#"Inserted Year",{{"Date", "Date Only"}})
in
    #"Renamed Columns5";
