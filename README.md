# Data Cleaning and Preprocessing Using Excel Power Query

## Power Query M Code

```powerquery
let
    Source = Excel.Workbook(File.Contents("marketing_campaign.xlsx"), null, true),marketing_campaign_Sheet = Source{[Item="marketing_campaign",Kind="Sheet"]}[Data], #"Promoted Headers" = Table.PromoteHeaders(marketing_campaign_Sheet, [PromoteAllScalars=true]),
    
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{
        {"ID", Int64.Type},
        {"year_birth", type date},
        {"education", type text},
        {"marital_status", type text},
        {"income", Int64.Type},
        {"kidhome", Int64.Type},
        {"teen_home", Int64.Type},
        {"dt_customer", type date},
        {"recency", Int64.Type}
    }),
    
    #"Removed Duplicates" = Table.Distinct(#"Changed Type"),
    
    #"Renamed Columns" = Table.RenameColumns(#"Removed Duplicates",{
        {"Year Birth", "year_birth"},
        {"Marital Status", "marital_status"}
    }),
    
    #"Replaced Value" = Table.ReplaceValue(#"Renamed Columns","Single","single",Replacer.ReplaceText,{"marital_status"}),
    
    #"Replaced Value1" = Table.ReplaceValue(#"Replaced Value","Married","married",Replacer.ReplaceText,{"marital_status"}),
    
    #"Replaced Value2" = Table.ReplaceValue(#"Replaced Value1","Together","together",Replacer.ReplaceText,{"marital_status"}),
    
    #"Replaced Value3" = Table.ReplaceValue(#"Replaced Value2","Divorced","divorced",Replacer.ReplaceText,{"marital_status"}),
    
    #"Inserted Parsed Date" = Table.TransformColumns(#"Replaced Value3",{
        {"dt_customer", each Date.From(_), type date}
    }),
    
    #"Removed Columns" = Table.RemoveColumns(#"Inserted Parsed Date",{})
    
in
    #"Removed Columns"
```
