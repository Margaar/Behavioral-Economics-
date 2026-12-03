=====================================================================
 HMS IMPACTS — ВСЕ СТРАНЫ / ВСЕ BU ИЗ 2nd CDD НА SHAREPOINT (без фильтра Solvency)
 Источник: GCS Community > Documenti > 2. Countries > <Страна> > 02.Capital Plan 
=====================================================================

ЛОГИКА
 - Страна  = имя папки сразу под "2. Countries" (из пути файла).
 - Компания и код = из заголовка над таблицей: "Generali France S.A. (FR033)".
   На листе может быть несколько компаний (несколько таблиц) — читаются все.
 - Таблица = строка "HMS impact the remittance (cash view):" + годы 2027/2028/2029,
   под ней строки до пустой подписи или сноски "*".
 - Правая копия таблицы (блок Instructions / "Company #") отрезается.
 - "-" = 0.
 - BU и полное имя = из EntityMap (как в таблице FTC) по коду.
 - Делаем в ТОМ ЖЕ .pbix, где FTC (там уже есть EntityMap). Код я не запускала.


#####################################################################
 1. ФУНКЦИЯ fnHMS  (Query vuota > Editor avanzato > вставить > имя fnHMS)
#####################################################################
(wb as binary) as table =>
let
    Src    = Excel.Workbook(wb, null, true),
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

    // строки-заголовки таблиц: есть "HMS impact..." и минимум 2 года
    Hdrs   = List.Select(List.Positions(Raw), (i) =>
               List.AnyTrue(List.Transform(Raw{i}, IsHdrLbl))
               and List.Count(List.Select(Raw{i}, IsYear)) >= 2),

    Blocks = List.Transform(Hdrs, (h) =>
        let
            hRow   = Raw{h},
            Lbls   = List.Select(List.Positions(hRow), each IsHdrLbl(hRow{_})),
            LC     = Lbls{0},
            Stop   = if List.Count(Lbls) > 1 then Lbls{1} else List.Count(hRow),   // отрезаем правую копию
            YCols  = List.Select(List.Positions(hRow), (c) => c > LC and c < Stop and IsYear(hRow{c})),

            // компания: ближайший текст "...(XX999)" выше заголовка (до 8 строк)
            Above  = List.Reverse(List.Numbers(List.Max({0, h - 8}), List.Min({8, h}))),
            CTxt   = List.First(List.Combine(List.Transform(Above, (r) =>
                       List.Select(List.Transform(Raw{r}, Txt), each _ <> null and CodeOf(_) <> null))), null),
            Code   = if CTxt = null then null else CodeOf(CTxt),
            Comp   = if CTxt = null then null
                     else Text.Trim(Text.BeforeDelimiter(CTxt, "(", {0, RelativePosition.FromEnd})),

            // строки данных: подряд, пока есть подпись и это не сноска
            Next   = List.Numbers(h + 1, List.Max({0, List.Min({12, N - h - 1})})),
            DRows  = List.FirstN(Next, (r) =>
                       Txt(Raw{r}{LC}) <> null and not Text.StartsWith(Txt(Raw{r}{LC}), "*")
                       and not List.Contains(Hdrs, r)),

            Recs   = List.Combine(List.Transform(DRows, (r) =>
                       List.Transform(YCols, (c) =>
                         let v = Raw{r}{c},
                             val = if v is number then v
                                   else if Txt(v) = "-" then 0
                                   else try Number.From(v) otherwise null
                         in [Code = Code, Company = Comp,
                             Item = Text.Trim(Text.TrimEnd(Txt(Raw{r}{LC}), "*")),
                             ItemOrder = r - h,
                             Year = Int64.From(if hRow{c} is number then hRow{c} else Number.From(Text.Trim(hRow{c}))),
                             Value = val])))
        in
            Recs),

    Out = Table.FromRecords(List.Combine(Blocks), type table [
            Code = text, Company = text, Item = text, ItemOrder = Int64.Type, Year = Int64.Type, Value = number])
in
    Out


#####################################################################
 2. ЗАПРОС HMS_Files (Carica OFF) — только дерево "2. Countries", не весь сайт
#####################################################################
let
    Root    = SharePoint.Contents("https://generali.sharepoint.com/sites/GCSC", [ApiVersion = 15]),
    Lib     = Root{[Name = "Shared Documents"]}[Content],        // если ошибка: открой шаг Root, проверь имя (может быть "Documenti condivisi")
    Ctry    = Lib{[Name = "2. Countries"]}[Content],

    Walk    = (tbl as table, path as text) as table =>
                let
                    F    = Table.AddColumn(Table.SelectRows(tbl, each [Content] is binary),
                                           "Path", each path, type text),
                    Subs = Table.SelectRows(tbl, each [Content] is table),
                    Deep = List.Transform(Table.ToRecords(Subs), (r) => @Walk(r[Content], path & r[Name] & "/"))
                in
                    Table.Combine({F} & Deep),

    // по каждой стране отдельно, чтобы знать её имя
    Countries = Table.SelectRows(Ctry, each [Content] is table),
    PerCtry   = Table.AddColumn(Countries, "Files", each Walk([Content], [Name] & "/")),
    Exp       = Table.ExpandTableColumn(Table.SelectColumns(PerCtry, {"Name", "Files"}), "Files",
                  {"Name", "Extension", "Date modified", "Content", "Path"},
                  {"FileName", "Extension", "Date modified", "Content", "Path"}),
    Ren       = Table.RenameColumns(Exp, {{"Name", "Country"}}),

    Cdd       = Table.SelectRows(Ren, each
                  Text.Contains([Path], "2026_Plan 2027-29")
                  and Text.Contains([Path], "CDD")
                  and Text.Contains([FileName], "Capital Deep Dive")
                  and List.Contains({".xlsm", ".xlsx"}, Text.Lower([Extension]))
                  and not Text.StartsWith([FileName], "~$")),

    // если в папке несколько версий — самая свежая по каждой стране
    Sorted    = Table.Buffer(Table.Sort(Cdd, {{"Date modified", Order.Descending}})),
    Latest    = Table.Distinct(Sorted, {"Country"})
in
    Latest

 ВНИМАНИЕ: если в одной стране несколько ФАЙЛОВ CDD по разным BU (не версии одного),
 замени последнюю строку на  Latest = Table.Distinct(Sorted, {"Path", "FileName"})
 и смотри дубли в HMS_Check (шаг 5).


#####################################################################
 3. ЗАПРОС HMS_Data (Carica ON)
#####################################################################
let
    Src    = HMS_Files,
    Res    = Table.AddColumn(Src, "R", each try fnHMS([Content])),
    St     = Table.AddColumn(Res, "Status", each if [R][HasError] then [R][Error][Message] else "OK", type text),
    OK     = Table.SelectRows(St, each [Status] = "OK"),
    T      = Table.AddColumn(OK, "T", (row) =>
               Table.AddColumn(Table.AddColumn(Table.AddColumn(row[R][Value],
                 "Country", each row[Country], type text),
                 "File", each row[FileName], type text),
                 "Modified", each row[Date modified], type datetime)),
    Comb   = Table.Combine(T[T]),

    // имя и BU из EntityMap (та же таблица, что в FTC)
    J      = Table.NestedJoin(Comb, {"Code"}, EntityMap, {"Legal Entity Code"}, "E", JoinKind.LeftOuter),
    E      = Table.ExpandTableColumn(J, "E", {"Legal Entity Name", "BU", "Currency"}),
    Name   = Table.AddColumn(E, "Entity Name", each
               if [Legal Entity Name] <> null then [Legal Entity Name] else [Company], type text),
    // единицы: заголовок "Million of EUR", но цифры выглядят как EUR (32 457 448) — делим на 1e6
    M      = Table.AddColumn(Name, "Value €m", each if [Value] = null then null else [Value] / 1000000, type number),
    Out    = Table.SelectColumns(M, {"BU", "Country", "Code", "Entity Name", "Item", "ItemOrder",
                                     "Year", "Value €m", "Currency", "File", "Modified"})
in
    Out

 Если в EntityMap нет колонки BU — убери "BU" из шагов E и Out
 (или добавь блок BU из инструкции FTC). Страна уже есть из папки.


#####################################################################
 4. HMS_Errors (Carica ON) — какие файлы не прочитались
#####################################################################
let
    Res  = Table.AddColumn(HMS_Files, "R", each try fnHMS([Content])),
    Bad  = Table.SelectRows(Res, each [R][HasError]),
    Msg  = Table.AddColumn(Bad, "Error", each [R][Error][Message], type text),
    Keep = Table.SelectColumns(Msg, {"Country", "FileName", "Path", "Error"})
in
    Keep
 Типичная ошибка "La chiave non corrisponde" = в файле нет листа "HMS impacts".


#####################################################################
 5. ПРОВЕРКА
#####################################################################
 [ ] HMS_Files: по строке на страну, путь содержит "2026_Plan 2027-29 / 01. CDD".
 [ ] HMS_Data, FR033 Generali France:
       Total Net Cash impact      2027 32,46 | 2028 34,53 | 2029 35,12
       Total AG HMS invoices      2027 38,60 | 2028 38,97 | 2029 39,64
       Other HMS related ...      2027 -6,14 | 2028 -4,44 | 2029 -4,51
       ... not eligible (-)       0
 [ ] Code не пустой у всех строк (если пусто — у компании в заголовке нет "(XX999)").
 [ ] Entity Name/BU заполнены (если пусто — кода нет в 7.4 / EntityMap).
 [ ] Нет дублей: Raggruppa per Code + Item + Year -> Conteggio = 1.
 [ ] ЕДИНИЦЫ: сверь одну цифру с PDF "Capital Deep Dive_<Country>.pdf" в той же папке.
     Если там 32,5 — деление на 1e6 верно. Если там 32 457 448 — убери шаг M.


#####################################################################
 6. ВИЗУАЛ (новая страница)
#####################################################################
 Matrice:
   Righe:   BU > Country > Entity Name   (Layout a gradini OFF, если нужен код рядом: + Code)
   Colonne: Year
   Valori:  Value €m (Somma), формат #,##0.0
   Filtro:  Item = "Total Net Cash impact"
   (или Item в строки под Entity Name — тогда видна вся разбивка)
 Subtotali righe: ON (по BU и стране). Без фильтра Regime/Solvency.
 Порядок Item: Item > Ordina per colonna > ItemOrder.
 Для Excel: "..." > Esporta dati > Dati con layout corrente > .xlsx

 Заголовок:
   HMS impacts on remittance (cash view) – Plan 2027-29
   by BU / country / legal entity · EUR m · source: 2nd CDD, SharePoint GCS Community
=====================================================================
