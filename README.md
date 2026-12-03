=====================================================================
 HMS 
=====================================================================

 0. Power BI Desktop > File > Nuovo > сохранить как "HMS_impacts.pbix".
    File > Opzioni > FILE CORRENTE > Caricamento dati > снять
    "Consenti il download in background delle anteprime dei dati".
    Home > Trasforma dati > дальше всё в Power Query.


#####################################################################
 1. ПАРАМЕТР TestMode (Gestisci parametri > Nuovo)
#####################################################################
   Nome: TestMode   Tipo: Logico   Valore: TRUE
   TRUE  = только 1 страна (быстро проверить)
   FALSE = все страны


#####################################################################
 2. fnHMS  (Query vuota > Editor avanzato > Ctrl+A > вставить > имя fnHMS)
#####################################################################
(wb as binary) as table =>
let
    Src    = Excel.Workbook(Binary.Buffer(wb), null, true),
    Sh0    = Src{[Item = "HMS impacts", Kind = "Sheet"]}[Data],
    Sh     = Table.ReplaceErrorValues(Sh0, List.Transform(Table.ColumnNames(Sh0), (c) => {c, null})),
    Raw    = List.Buffer(Table.ToRows(Sh)),
    N      = List.Count(Raw),

    Txt    = (v) => if v is text then Text.Trim(v) else null,
    IsYear = (v) => let n = if v is number then v else try Number.From(Text.Trim(v)) otherwise null
                    in n <> null and n >= 2000 and n <= 2100 and Number.Round(n) = n,
    IsHdrLbl = (v) => Txt(v) <> null and Text.StartsWith(Text.Lower(Txt(v)), "hms impact"),
    IsCode = (t as text) =>
               Text.Length(t) = 5
               and List.AllTrue(List.Transform(Text.ToList(Text.Start(t, 2)), each _ >= "A" and _ <= "Z"))
               and List.AllTrue(List.Transform(Text.ToList(Text.End(t, 3)),   each _ >= "0" and _ <= "9")),
    CodeOf = (t as text) as nullable text =>
               let c = try Text.Trim(Text.BetweenDelimiters(t, "(", ")", {0, RelativePosition.FromEnd})) otherwise null
               in if c <> null and IsCode(c) then c else null,

    Hdrs   = List.Select(List.Positions(Raw), (i) =>
               List.AnyTrue(List.Transform(Raw{i}, IsHdrLbl))
               and List.Count(List.Select(Raw{i}, IsYear)) >= 2),

    Blocks = List.Transform(Hdrs, (h) =>
        let
            hRow  = Raw{h},
            Lbls  = List.Select(List.Positions(hRow), each IsHdrLbl(hRow{_})),
            LC    = Lbls{0},
            Stop  = if List.Count(Lbls) > 1 then Lbls{1} else List.Count(hRow),
            YCols = List.Select(List.Positions(hRow), (c) => c > LC and c < Stop and IsYear(hRow{c})),
            Above = List.Reverse(List.Numbers(List.Max({0, h - 8}), List.Min({8, h}))),
            CTxt  = List.First(List.Combine(List.Transform(Above, (r) =>
                      List.Select(List.Transform(Raw{r}, Txt), each _ <> null and CodeOf(_) <> null))), null),
            Code  = if CTxt = null then null else CodeOf(CTxt),
            Comp  = if CTxt = null then null else Text.Trim(Text.BeforeDelimiter(CTxt, "(", {0, RelativePosition.FromEnd})),
            Next  = List.Numbers(h + 1, List.Max({0, List.Min({12, N - h - 1})})),
            DRows = List.FirstN(Next, (r) =>
                      Txt(Raw{r}{LC}) <> null and not Text.StartsWith(Txt(Raw{r}{LC}), "*")
                      and not List.Contains(Hdrs, r)),
            Recs  = List.Combine(List.Transform(DRows, (r) =>
                      List.Transform(YCols, (c) =>
                        let v = Raw{r}{c},
                            val = if v is number then v else if Txt(v) = "-" then 0 else try Number.From(v) otherwise null
                        in [Code = Code, Company = Comp,
                            Item = Text.Trim(Text.TrimEnd(Txt(Raw{r}{LC}), "*")),
                            ItemOrder = r - h,
                            Year = Int64.From(if hRow{c} is number then hRow{c} else Number.From(Text.Trim(hRow{c}))),
                            Value = val])))
        in Recs),

    Out = Table.FromRecords(List.Combine(Blocks), type table [
            Code = text, Company = text, Item = text, ItemOrder = Int64.Type, Year = Int64.Type, Value = number])
in
    Out


#####################################################################
 3. HMS_Files  (Carica OFF) — прямой путь в папку каждой страны
#####################################################################
let
    Root   = SharePoint.Contents("https://generali.sharepoint.com/sites/GCSC", [ApiVersion = 15]),
    Lib    = Root{[Name = "Shared Documents"]}[Content],     // ошибка здесь -> открой шаг Root, имя библиотеки
    Ctry0  = Table.SelectRows(Lib{[Name = "2. Countries"]}[Content], each [Content] is table),
    Ctry   = if TestMode then Table.SelectRows(Ctry0, each [Name] = "France") else Ctry0,

    Step   = (t as table, key as text) as nullable table =>
               let r = Table.SelectRows(t, each [Content] is table and Text.Contains(Text.Lower([Name]), Text.Lower(key)))
               in if Table.IsEmpty(r) then null else r{0}[Content],

    Files  = Table.AddColumn(Ctry, "F", each
               let a = Step([Content], "capital plan"),
                   b = if a = null then null else Step(a, "2027-29"),
                   c = if b = null then null else Step(b, "01. cdd"),
                   d = if c = null then null else (let x = Step(c, "2nd cdd") in if x = null then c else x)
               in if d = null then null
                  else Table.SelectRows(d, each [Content] is binary
                         and Text.Contains([Name], "Capital Deep Dive")
                         and List.Contains({".xlsm", ".xlsx"}, Text.Lower([Extension]))
                         and not Text.StartsWith([Name], "~$"))),
    Ok     = Table.SelectRows(Files, each [F] <> null),
    Exp    = Table.ExpandTableColumn(Table.SelectColumns(Ok, {"Name", "F"}), "F",
               {"Name", "Date modified", "Content"}, {"FileName", "DateMod", "Content"}),
    Ren    = Table.RenameColumns(Exp, {{"Name", "Country"}}),
    Sorted = Table.Buffer(Table.Sort(Ren, {{"DateMod", Order.Descending}})),
    Latest = Table.Distinct(Sorted, {"Country"})
in
    Latest

 Проверка: при TestMode = TRUE одна строка France с файлом 2nd Capital Deep Dive...xlsm.
 Если пусто — у Франции папки названы иначе; пришли скрин шага Ctry > France > Content.


#####################################################################
 4. HMS_Data  (Carica ON) — один проход: данные + статус файла
#####################################################################
let
    Res    = Table.AddColumn(HMS_Files, "R", each try fnHMS([Content])),
    St     = Table.AddColumn(Res, "Status", each if [R][HasError] then [R][Error][Message] else "OK", type text),
    Buf    = Table.Buffer(Table.RemoveColumns(St, {"Content"})),

    // строки с ошибкой файла не теряем: одна строка "ERROR" на файл
    T      = Table.AddColumn(Buf, "T", (row) =>
               if row[Status] = "OK" then
                 Table.AddColumn(Table.AddColumn(row[R][Value],
                   "Country", each row[Country], type text),
                   "File", each row[FileName], type text)
               else
                 #table(type table [Country = text, File = text, Item = text],
                        {{row[Country], row[FileName], "ERROR: " & row[Status]}})),
    Comb   = Table.Combine(T[T]),

    // единицы: >= 100 000 -> введено в EUR -> /1 000 000 ; иначе уже млн
    Val    = Table.AddColumn(Comb, "HMS €m", each
               if [Value] = null then null
               else if Number.Abs([Value]) >= 100000 then [Value] / 1000000 else [Value], type number),
    Unit   = Table.AddColumn(Val, "Unit check", each
               if [Value] = null then null
               else if Number.Abs([Value]) >= 100000 then "EUR → /1m" else "m as is", type text),

    // BU по коду компании (без EntityMap)
    CEE    = {"BG","CZ","HR","HU","PL","RO","CS","RS","SI","SK","ME"},
    BU     = Table.AddColumn(Unit, "BU", each
               let c = if [Code] = null then null else Text.Start([Code], 2),
                   n = Text.Lower(if [Company] = null then "" else [Company]) in
               if c = null then null
               else if Text.Contains(n, "europ assistance") then "Europ Assistance"
               else if c = "IT" then "Italy"
               else if c = "DE" then "Germany"
               else if List.Contains({"FR","LU","MC"}, c) then "France"
               else if c = "AT" then "Austria"
               else if List.Contains({"CH","LI"}, c) then "Switzerland"
               else if List.Contains(CEE, c) or [Code] = "NL100" then "CEE"
               else if List.Contains({"ES","PT","GR","IE","BE","NL","GB"}, c) then "International – Europe"
               else if List.Contains({"AR","BR","CL","EC","MX","CO","PE"}, c) then "International – LatAm"
               else "International – Other", type text),

    Out    = Table.SelectColumns(BU, {"BU", "Country", "Code", "Company", "Item", "ItemOrder",
                                      "Year", "HMS €m", "Unit check", "File"})
in
    Out


#####################################################################
 5. ТЕСТ -> ВСЕ СТРАНЫ
#####################################################################
 [ ] TestMode = TRUE: HMS_Data, FR033 Total Net Cash impact 2027 = 32,46 ; 2028 = 34,53 ; 2029 = 35,12
 [ ] Gestisci parametri > TestMode = FALSE > Chiudi e applica (одна загрузка всех стран)
 [ ] Строки с Item "ERROR: ..." = файлы без листа HMS impacts / другой шаблон
 [ ] Unit check: какие страны заполнили в EUR вместо млн (упомянуть в письме)


#####################################################################
 6. ВИЗУАЛ
#####################################################################
 Matrice: Righe = BU > Country > Company (+ Code) ; Colonne = Year ; Valori = HMS €m (#,##0.0)
 Filtro: Item = "Total Net Cash impact"  (или Item в строки — вся разбивка)
 Item > Ordina per colonna > ItemOrder ; Subtotali righe ON. Без фильтра Solvency.
 Excel: "..." > Esporta dati > Dati con layout corrente > .xlsx
=====================================================================
