let
  test = DateTime.LocalNow(),
  yr = Number.ToText(Date.Year(test)),
  mn = Date.MonthName(test),
  day= Number.ToText(Date.Day(test)),
  day2=Number.FromText(day),
day3= if( day2<10) then Text.PadStart(day,2,"0") else day,
yrv2=Text.End( yr,2),

mnn = Number.ToText(Date.Month(test)),
mnv2= Number.FromText(mnn),
mnv3= if( mnv2<10) then Text.PadStart(mnn,2,"0") else mnn,


  Source = Excel.Workbook(Web.Contents("https://mfc.sharepoint.com/sites/o365g_mbpsmamnorthamerica/Corporate%20Actions/"&yr&"/Daily%20Controls%20Checklist%20Dashboard/02%20"&mn&"/Asset%20Servicing%20Daily%20Checklist%20"&mnv3&day3&yrv2&".xlsx"), null, true),
  Sheet1_Sheet = Source{[Item = "Control Checklist", Kind = "Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Sheet1_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"Master Task", type text}, {"ASSET SERVICING TASKS", type text}, {"FREQUENCY", type text}, {"Internal SLA#(lf)EST Time", type datetime}, {"Control Item", type any}, {"Control", type text}, {"STATUS", type text}}),
    #"Replaced Value" = Table.ReplaceValue(#"Changed Type",null,"N",Replacer.ReplaceValue,{"STATUS"})
in
#"Replaced Value"