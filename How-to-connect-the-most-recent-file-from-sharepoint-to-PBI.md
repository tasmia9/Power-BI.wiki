1. select SharePoint folder as the data source
2. put in the root url
3. Select transform data
4. use a text filter to find out the name of your file
5. order date descending
6.keep 1st row only
7. combine file to access the data inside the folder.

M Query example below

let
   
   
    Source = SharePoint.Files("https://mfc.sharepoint.com/sites/o365g_mbpsmamnorthamerica", [ApiVersion = 15]),
    #"Filtered Rows" = Table.SelectRows(Source, each Text.Contains([Name], "Asset Servicing Daily Checklist")),
    #"Sorted Rows" = Table.Sort(#"Filtered Rows",{{"Date modified", Order.Descending}}),
    #"Kept First Rows" = Table.FirstN(#"Sorted Rows",1),
    #"Filtered Rows1" = Table.SelectRows(#"Kept First Rows", each true),
    Navigation1 = #"Filtered Rows1"{0}[Content],
    #"Imported Excel" = Excel.Workbook(Navigation1),
    #"Control Checklist_Sheet" = #"Imported Excel"{[Item="Control Checklist",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(#"Control Checklist_Sheet", [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"Master Task", type text}, {"ASSET SERVICING TASKS", type text}, {"FREQUENCY", type text}, {"Internal SLA#(lf)EST Time", type datetime}, {"Control Item", type any}, {"Control", type text}, {"STATUS", type text}})
in
    #"Changed Type"