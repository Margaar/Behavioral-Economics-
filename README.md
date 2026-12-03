    M      = Table.AddColumn(Name, "Value €m", each
               if [Value] = null then null
               else if Number.Abs([Value]) >= 100000 then [Value] / 1000000   // введено в EUR
               else [Value], type number),                                     // уже в млн
    Unit   = Table.AddColumn(M, "Unit check", each
               if [Value] <> null and Number.Abs([Value]) >= 100000 then "EUR → /1m" else "m as is", type text),



                  Out    = Table.SelectColumns(Unit, {"BU", "Country", "Code", "Entity Name", "Item", "ItemOrder",
                                        "Year", "Value €m", "Unit check", "Currency", "File"}) 
