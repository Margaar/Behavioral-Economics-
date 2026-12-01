=====================================================================
 CDD POW
=====================================================================

ИДЕЯ (проще, чем прошлый план)
 - Читаем листы MIRROR REPORTING SECTION каждого CP-Tool (SII - Solvency analysis,
   Free Tangible Capital analysis, ...). Это те же цифры, что потом попадают в CP-CoRE и CDD.
 - Никакого словаря CPMap: строки берём с их РОДНЫМИ подписями из CP-Tool
   ("Free Tangible Capital", "(-) Goodwill, Intangibles...").
 - FactData получает те же колонки, что раньше (Topic, Block, Entity, Item, Period, Value...),
   поэтому таблицы/матрицы с DimItem[Item] в строках заработают сами.
 - Ручная работа одна: меры DAX, где зашиты старые названия строк/периодов CDD (шаг 9).

ЧЕСТНО О ПОСЛЕДСТВИЯХ
 - Суммы в МЕСТНОЙ валюте (в файлах "Unit of EUR", но это не так для HU/PL/CZ/RO/CH...).
   Колонка Currency есть; пересчёт в EUR — когда будут плановые курсы.
 - Страниц, для которых в CP-Tool нет данных (ручной ввод BU в CDD), не будет:
   SAA, Debt Management, Initiatives, Local RAF, Options, HMS (если не в LGAAP TCAP).
   Их скрываем (шаг 10), не удаляем.
 - Названия строк и периодов станут как в CP-Tool ("Forecast 2026" вместо старых меток CDD).
 - Код в Power BI я не запускала: после каждого шага проверка.


#####################################################################
 ШАГ 0. ПОДГОТОВКА (10 минут, НЕ ПРОПУСКАТЬ)
#####################################################################
 [ ] File > Salva con nome > "CDD_CPTool_v1.pbix" (работаем в копии).
 [ ] Скрин BlockConfig: колонки Topic и Sheet. Нужны точные имена Topic —
     на них стоят фильтры страниц.
 [ ] Список мер, где зашиты Item/Period/Topic:
     Visualizzazione query DAX (иконка слева) > New query > вставить > Esegui:

     EVALUATE
     SELECTCOLUMNS (
         FILTER ( INFO.MEASURES (),
             CONTAINSSTRING ( [Expression], "[Item]" )
             || CONTAINSSTRING ( [Expression], "[Period]" )
             || CONTAINSSTRING ( [Expression], "[Topic]" )
             || CONTAINSSTRING ( [Expression], "[Block]" ) ),
         "Measure", [Name], "Expression", [Expression] )

     Результат > Copia > вставить в Excel "Measures_to_fix.xlsx". Это список работы для шага 9.
 [ ] Проверить VPN: https://generali.sharepoint.com/sites/GCSC открывается в браузере.
 [ ] File > Opzioni > FILE CORRENTE > Caricamento dati > снять
     "Consenti il download in background delle anteprime dei dati".


#####################################################################
 ШАГ 1. ЧТО ОСТАВИТЬ / УДАЛИТЬ / СОЗДАТЬ
#####################################################################
 ОСТАВИТЬ как есть:
   _Measures (все меры), Thresholds, SummaryIndex, AuditTool (если это таблица
   результатов аудита), MarketData, fnECB, MktStart, все страницы отчёта.
 ОСТАВИТЬ, НО ЗАМЕНИТЬ КОД (имя НЕ менять, на них висят связи и меры):
   FactData, DimItem, DimPeriod, DimEntity, SiteUrl, FileFilter, CPSheets, fnCPRead,
   CP_Files, CP_Read, CP_Raw, CP_Errors, CP_Catalog.
 УДАЛИТЬ (после шага 4, когда FactData уже на новом коде):
   Старая цепочка CDD:  Workbook, fnReadSheet, BlockConfig, CheckBlocks, fnReadList,
                        List_Options, List_ORMT, List_Initiatives, List_DebtExisting,
                        List_Debt, List_RAF, DebugSAA, EntityList, CompanyMap, FolderPath,
                        Files, FactData_CDD
   Старая цепочка CMP:  CMP_Raw, CMP_Accounts, CDD_Items, AccountMap, CMP_Fact, IncludeCMP
   Эксперименты:        CPMap, PeriodFix, FXRates, CcyByEntity, FactData_CP, DataSource,
                        CP_Raw_TEST, TEST, Query1 (если есть)
 ⚠ Если List_* или EntityList используются в визуалах — Power BI покажет пустой/битый
   визуал на соответствующей странице. Это страницы из шага 10, их скрываем.
 Если Power Query не даёт удалить ("query a cui fanno riferimento altre query") —
 удаляй снизу вверх: сначала то, что никем не используется.


#####################################################################
 ШАГ 2. ПАРАМЕТРЫ (Home > Gestisci parametri)
#####################################################################
  SiteUrl     Testo   https://generali.sharepoint.com/sites/GCSC
  SPFolder    Testo   путь к ВЕРХНЕЙ папке с CP-Tool, с "/" в конце
                      (взять из колонки Folder Path любого CP-Tool), например
                      https://generali.sharepoint.com/sites/GCSC/Shared Documents/.../
  FileFilter  Testo   CP-Tool 27-29
  DevMode     Logico  TRUE   (= только 5 файлов, пока настраиваем)


#####################################################################
 ШАГ 3. НОВЫЕ ЗАПРОСЫ (Query vuota > Editor avanzato > Ctrl+A > вставить)
#####################################################################

---------------------------------------------------------------------
 3.1 CPSheets  (Carica OFF) — какой лист CP-Tool = какой Topic отчёта
---------------------------------------------------------------------
 Колонку Topic ЗАМЕНИ на точные имена из BlockConfig (скрин из шага 0),
 тогда фильтры страниц продолжат работать.

let
    T = #table(type table [CPSheet = text, Topic = text, Include = logical], {
        {"SII - Solvency analysis",        "Solvency",        true},
        {"SII - SCR analysis",             "SCR",             true},
        {"Remittance & CapNeeds analysis", "Remittance",      true},
        {"Free Tangible Capital analysis", "FTC",             true},
        {"LGAAP TCAP analysis",            "LGAAP TCAP",      true},
        {"Sensitivities analysis",         "Sensitivities",   true},
        {"ORMT analysis",                  "ORMT",            true},
        {"Capital Movement analysis",      "Solvency AoM",    true},
        {"SII - BS analysis",              "Balance Sheet",   false},
        {"Local Solvency analysis",        "Local Solvency",  false}
    })
in
    T

---------------------------------------------------------------------
 3.2 fnCPRead  (функция) — ФИНАЛЬНАЯ версия, заменить целиком
---------------------------------------------------------------------
 Уже включено: ошибки #VALUE!/#N/A -> пусто, буфер строк, отрезание дубля блока справа,
 код компании из первых 6 строк листа.

(wb as binary, fileName as text, sheets as list) as table =>
let
    Src    = Excel.Workbook(wb, null, true),
    Sh0    = Table.SelectRows(Src, each [Kind] = "Sheet" and List.Contains(sheets, [Name])),
    Sh     = Table.TransformColumns(Sh0, {{"Data", (t) =>
               Table.ReplaceErrorValues(t, List.Transform(Table.ColumnNames(t), (c) => {c, null}))}}),

    IsCode = (t as text) as logical =>
               Text.Length(t) = 5
               and List.AllTrue(List.Transform(Text.ToList(Text.Start(t, 2)), each _ >= "A" and _ <= "Z"))
               and List.AllTrue(List.Transform(Text.ToList(Text.End(t, 3)),   each _ >= "0" and _ <= "9")),

    ParsePeriod = (v as any) as nullable record =>
        let
            s   = if v is text then Text.Trim(v)
                  else if v is number and v >= 2000 and v <= 2100 then Text.From(v) else null,
            w   = if s = null then {} else Text.Split(s, " "),
            yr  = List.First(List.Select(List.Transform(w, each try Number.From(_) otherwise null),
                                         each _ <> null and _ >= 2000 and _ <= 2100), null),
            typ = if s = null or yr = null then null
                  else if Text.StartsWith(s, "Actual")   then "Actual"
                  else if Text.StartsWith(s, "Forecast") then "Forecast"
                  else if Text.StartsWith(s, "Plan")     then "Plan"
                  else if s = Text.From(yr)              then "Year"
                  else null
        in
            if typ = null then null
            else [Label = s, Type = typ, Year = yr,
                  Scenario = if Text.Contains(s, "Review") then "SII Review" else "Base"],

    TopTxt = List.Combine(List.Transform(Sh[Data], (t) =>
               List.Combine(List.Transform(Table.ToRows(Table.FirstN(t, 6)),
                   (r) => List.Select(r, each _ is text))))),
    Hit    = List.First(List.Select(TopTxt, each IsCode(Text.Trim(Text.BeforeDelimiter(_, " - ")))), null),
    ECode  = if Hit = null then null else Text.Trim(Text.BeforeDelimiter(Hit, " - ")),
    EName  = if Hit = null then null else Text.Trim(Text.AfterDelimiter(Hit, " - ")),

    ReadOne = (tbl as table, sh as text) as list =>
        let
            Raw   = List.Buffer(Table.ToRows(tbl)),
            N     = List.Count(Raw),
            Hdrs  = List.Select(List.Positions(Raw), (i) =>
                        List.Count(List.Select(Raw{i}, each ParsePeriod(_) <> null)) >= 2),
            Blocks = List.Transform(List.Positions(Hdrs), (k) =>
                let
                    h     = Hdrs{k},
                    hEnd  = if k < List.Count(Hdrs) - 1 then Hdrs{k + 1} else N,
                    hRow  = Raw{h},
                    Cols0 = List.Select(List.Positions(hRow), (c) => ParsePeriod(hRow{c}) <> null),
                    Cols  = List.Accumulate(Cols0, [seen = {}, out = {}, stop = false], (st, c) =>
                                let l = ParsePeriod(hRow{c})[Label] in
                                if st[stop] or List.Contains(st[seen], l) then st & [stop = true]
                                else [seen = st[seen] & {l}, out = st[out] & {c}, stop = false])[out],
                    LeftTxt = List.Select(List.FirstN(List.Positions(hRow), Cols{0}), each hRow{_} is text),
                    LC    = if List.IsEmpty(LeftTxt) then 1 else List.Last(LeftTxt),
                    Sec   = if hRow{LC} is text then Text.Trim(hRow{LC}) else null,
                    RowsIx = List.Numbers(h + 1, hEnd - h - 1),
                    Recs  = List.Combine(List.Transform(RowsIx, (r) =>
                                let row = Raw{r}, it = row{LC} in
                                if not (it is text) or Text.Trim(it) = "" or Text.StartsWith(Text.Trim(it), "*") then {}
                                else List.Transform(List.Select(Cols, each row{_} is number), (c) =>
                                    let p = ParsePeriod(hRow{c}) in
                                    [Sheet = sh, SectionNo = k + 1, Section = Sec, RowNo = r + 1,
                                     Item = Text.Trim(it), PeriodLabel = p[Label], PeriodType = p[Type],
                                     Year = p[Year], Scenario = p[Scenario], Value = row{c}])))
                in
                    Recs)
        in
            List.Combine(Blocks),

    All  = List.Combine(List.Transform(Table.ToRecords(Sh), each ReadOne([Data], [Name]))),
    Tbl  = Table.FromRecords(All, type table [
              Sheet = text, SectionNo = Int64.Type, Section = text, RowNo = Int64.Type,
              Item = text, PeriodLabel = text, PeriodType = text, Year = Int64.Type,
              Scenario = text, Value = number]),
    Out  = Table.AddColumn(Table.AddColumn(Tbl,
              "EntityCode", each ECode, type text),
              "EntityName", each EName, type text)
in
    Out

---------------------------------------------------------------------
 3.3 CP_Files  (Carica OFF) — только папка SPFolder и подпапки, не весь сайт
---------------------------------------------------------------------
let
    Root   = SharePoint.Contents(SiteUrl, [ApiVersion = 15]),
    Parts  = List.Select(Text.Split(Text.AfterDelimiter(SPFolder, SiteUrl & "/"), "/"), each _ <> ""),
    Top    = List.Accumulate(Parts, Root, (t, p) => t{[Name = p]}[Content]),
    Walk   = (tbl as table, path as text) as table =>
               let
                   Files = Table.AddColumn(Table.SelectRows(tbl, each [Content] is binary),
                                           "Folder Path", each path, type text),
                   Subs  = Table.SelectRows(tbl, each [Content] is table),
                   Deep  = List.Transform(Table.ToRecords(Subs), (r) => @Walk(r[Content], path & r[Name] & "/"))
               in
                   Table.Combine({Files} & Deep),
    All    = Walk(Top, SPFolder),
    Xl     = Table.SelectRows(All, each
               Text.Contains([Name], FileFilter)
               and List.Contains({".xlsx", ".xlsm"}, Text.Lower([Extension]))
               and not Text.StartsWith([Name], "~$")),
    Keep   = Table.SelectColumns(Xl, {"Name", "Folder Path", "Date modified", "Content"}),
    Out    = if DevMode then Table.FirstN(Keep, 5) else Keep
in
    Out

 Ошибка на шаге Top ("La chiave non corrisponde"): имя библиотеки в SPFolder отличается
 от SharePoint ("Shared Documents" vs "Documenti condivisi"). Открой шаг Root, посмотри
 колонку Name и поправь это слово в SPFolder.

---------------------------------------------------------------------
 3.4 CP_Read  (Carica OFF) — файлы читаются ОДИН раз
---------------------------------------------------------------------
let
    Sheets = List.Buffer(Table.SelectRows(CPSheets, each [Include] = true)[CPSheet]),
    Res    = Table.AddColumn(CP_Files, "R", each try fnCPRead([Content], [Name], Sheets)),
    St     = Table.AddColumn(Res, "Status", each if [R][HasError] then [R][Error][Message] else "OK", type text),
    Buf    = Table.Buffer(Table.RemoveColumns(St, {"Content"}))
in
    Buf

---------------------------------------------------------------------
 3.5 CP_Raw  (Carica OFF) — по каждой компании последний файл
---------------------------------------------------------------------
let
    OK     = Table.SelectRows(CP_Read, each [Status] = "OK"),
    T      = Table.AddColumn(OK, "T", (row) =>
               Table.AddColumn(Table.AddColumn(row[R][Value],
                 "File", each row[Name], type text),
                 "Modified", each row[Date modified], type datetime)),
    Comb   = Table.Combine(T[T]),
    Key    = Table.AddColumn(Comb, "EntityKey", each if [EntityCode] = null then [File] else [EntityCode], type text),
    Mx     = Table.Group(Key, {"EntityKey"}, {{"MaxMod", each List.Max([Modified]), type datetime}}),
    J      = Table.ExpandTableColumn(Table.NestedJoin(Key, {"EntityKey"}, Mx, {"EntityKey"}, "M", JoinKind.Inner), "M", {"MaxMod"}),
    Latest = Table.RemoveColumns(Table.SelectRows(J, each [Modified] = [MaxMod]), {"MaxMod"}),
    Buf    = Table.Buffer(Latest)
in
    Buf

---------------------------------------------------------------------
 3.6 FactData  (Carica ON) — ЗАМЕНИТЬ КОД, ИМЯ НЕ МЕНЯТЬ
---------------------------------------------------------------------
 - Topic из CPSheets.
 - Measure: строка = "Ratio", если по всем компаниям |значение| < 50 (коэффициенты, %),
   иначе "Amount" -> делим на 1 000 000 (m).
 - SignHint из "(-)" / "(+)" в начале подписи.
 - IsTotal: подпись начинается с "Total" или совпадает с заголовком блока.
   (Жирный шрифт Power Query не видит — если нужно точнее, поправим списком.)

let
    Src   = CP_Raw,
    J1    = Table.NestedJoin(Src, {"Sheet"}, CPSheets, {"CPSheet"}, "S", JoinKind.LeftOuter),
    E1    = Table.ExpandTableColumn(J1, "S", {"Topic"}),
    Mx    = Table.Group(E1, {"Sheet", "Section", "Item"},
              {{"MaxAbs", each List.Max(List.Transform([Value], Number.Abs)), type number}}),
    J2    = Table.NestedJoin(E1, {"Sheet", "Section", "Item"}, Mx, {"Sheet", "Section", "Item"}, "X", JoinKind.LeftOuter),
    E2    = Table.ExpandTableColumn(J2, "X", {"MaxAbs"}),
    Meas  = Table.AddColumn(E2, "Measure", each
              if [MaxAbs] <> null and [MaxAbs] > 0 and [MaxAbs] < 50 then "Ratio" else "Amount", type text),
    Val   = Table.AddColumn(Meas, "V", each
              if [Measure] = "Amount" then [Value] / 1000000 else [Value], type number),
    Sign  = Table.AddColumn(Val, "SignHint", each
              if Text.StartsWith([Item], "(-)") then "-"
              else if Text.StartsWith([Item], "(+)") then "+" else null, type text),
    Tot   = Table.AddColumn(Sign, "IsTotal", each
              Text.StartsWith(Text.Lower([Item]), "total") or [Item] = [Section], type logical),
    Ent   = Table.AddColumn(Tot, "Entity", each
              [EntityKey] & (if [EntityName] = null then "" else " – " & [EntityName]), type text),
    Grp   = Table.AddColumn(Ent, "Group", each
              if [EntityCode] = null then null else Text.Start([EntityCode], 2), type text),
    Blk   = Table.AddColumn(Grp, "Block", each [Section], type text),
    Out   = Table.SelectColumns(Blk, {
              "Topic", "Sheet", "SectionNo", "Block", "Entity", "EntityCode", "EntityName", "Group",
              "Scenario", "Section", "RowNo", "Item", "SignHint", "IsTotal",
              "PeriodLabel", "PeriodType", "Year", "Measure", "V", "File", "Modified"}),
    Ren   = Table.RenameColumns(Out, {{"SectionNo", "BlockNo"}, {"PeriodLabel", "Period"}, {"V", "Value"}}),
    Final = Table.AddColumn(Ren, "Source", each "CP-Tool", type text)
in
    Final

---------------------------------------------------------------------
 3.7 DimPeriod  (ON) — заменить код
---------------------------------------------------------------------
let
    P = Table.Distinct(Table.SelectColumns(FactData, {"Period", "PeriodType", "Year", "Scenario"}), {"Period"}),
    O = Table.AddColumn(P, "PeriodOrder", each
          [Year] * 10
          + (if [PeriodType] = "Actual" then 1 else if [PeriodType] = "Forecast" then 2
             else if [PeriodType] = "Plan" then 3 else 4)
          + (if [Scenario] = "SII Review" then 5 else 0), Int64.Type)
in
    O

---------------------------------------------------------------------
 3.8 DimItem  (ON) — твой текущий код подходит, оставить
---------------------------------------------------------------------
 (Group по Item, ItemOrder = min RowNo.) Ничего не менять.

---------------------------------------------------------------------
 3.9 DimEntity  (ON) — заменить код
---------------------------------------------------------------------
let
    E    = Table.Distinct(Table.SelectColumns(FactData, {"Entity", "EntityCode", "EntityName", "Group"}), {"Entity"}),
    Ctry = [AT="Austria", BE="Belgium", BG="Bulgaria", CH="Switzerland", CS="Serbia", RS="Serbia",
            CZ="Czech Republic", DE="Germany", ES="Spain", FR="France", GR="Greece", HR="Croatia",
            HU="Hungary", IE="Ireland", IT="Italy", LI="Liechtenstein", LU="Luxembourg", MC="Monaco",
            ME="Montenegro", NL="Netherlands", PL="Poland", PT="Portugal", RO="Romania", SI="Slovenia",
            SK="Slovakia", GB="United Kingdom", AR="Argentina", BR="Brazil", CL="Chile", EC="Ecuador",
            MX="Mexico", MY="Malaysia", PH="Philippines", IN="India", CN="China", HK="Hong Kong",
            TH="Thailand", ID="Indonesia", US="United States", TR="Turkey"],
    Ccy  = [CH="CHF", LI="CHF", CS="RSD", RS="RSD", CZ="CZK", HU="HUF", PL="PLN", RO="RON",
            GB="GBP", AR="ARS", BR="BRL", CL="CLP", EC="USD", MX="MXN", MY="MYR", PH="PHP",
            IN="INR", CN="CNY", HK="HKD", TH="THB", ID="IDR", US="USD", TR="TRY"],
    SII  = {"AT","BE","BG","HR","CY","CZ","DK","EE","FI","FR","DE","GR","HU","IE","IT","LV","LT",
            "LU","MT","NL","PL","PT","RO","SK","SI","ES","SE","NO","IS","LI"},
    CEE  = {"BG","CZ","HR","HU","PL","RO","CS","RS","SI","SK","ME"},
    A1   = Table.AddColumn(E,  "Country",  each if [Group] = null then null else Record.FieldOrDefault(Ctry, [Group], [Group]), type text),
    A2   = Table.AddColumn(A1, "Currency", each if [Group] = null then null else Record.FieldOrDefault(Ccy, [Group], "EUR"), type text),
    A3   = Table.AddColumn(A2, "Regime",   each
             if [EntityCode] = "FR158" then "Local Solvency (non-SII)"
             else if List.Contains(SII, [Group]) then "Solvency II"
             else if [Group] = "CH" then "SST (CH)" else "Non-SII", type text),
    A4   = Table.AddColumn(A3, "BU", each
             let n = Text.Lower(if [EntityName] = null then "" else [EntityName]), c = [Group] in
             if Text.Contains(n, "europ assistance") or Text.Contains(n, "europäische reise")
                or Text.Contains(n, "európai utazási") then "Europ Assistance"
             else if c = "IT" then "Italy"
             else if c = "DE" then "Germany"
             else if List.Contains({"FR","LU","MC"}, c) then "France"
             else if c = "AT" then "Austria"
             else if List.Contains({"CH","LI"}, c) then "Switzerland"
             else if List.Contains(CEE, c) or [EntityCode] = "NL100" then "CEE"
             else if List.Contains({"ES","PT","GR","IE","BE","NL","GB"}, c) then "International – Europe"
             else if List.Contains({"AR","BR","CL","EC","MX","CO","PE"}, c) then "International – LatAm"
             else "International – Other", type text)
in
    A4

---------------------------------------------------------------------
 3.10 Контроль: CP_Errors (ON), CP_Catalog (ON), Check_FTC (ON)
---------------------------------------------------------------------
--- CP_Errors ---
let
    Bad  = Table.SelectRows(CP_Read, each [Status] <> "OK"),
    Keep = Table.SelectColumns(Bad, {"Name", "Folder Path", "Status"})
in
    Keep

--- CP_Catalog --- (какие строки есть на каждом Topic: нужен для шага 9)
let
    G = Table.Group(FactData, {"Topic", "BlockNo", "Block", "Item"}, {
          {"Entities", each List.Count(List.Distinct([Entity])), Int64.Type},
          {"Row",      each List.Min([RowNo]), Int64.Type},
          {"Measure",  each List.First([Measure]), type text}}),
    S = Table.Sort(G, {{"Topic", Order.Ascending}, {"BlockNo", Order.Ascending}, {"Row", Order.Ascending}})
in
    S

--- Check_FTC --- FTC = Tangible Capital + "(-) Tangible Capital to cover OTR" (должно быть 0 в Diff)
let
    F  = Table.SelectRows(FactData, each [Topic] = "FTC" and List.Contains(
           {"Tangible Capital", "(-) Tangible Capital to cover OTR - Upper Corridor", "Free Tangible Capital"}, [Item])
           and [Block] = "Free Tangible Capital Reconciliation vs LGAAP SHs' Equity"),
    P  = Table.Pivot(Table.SelectColumns(F, {"Entity", "Period", "Item", "Value"}),
           {"Tangible Capital", "(-) Tangible Capital to cover OTR - Upper Corridor", "Free Tangible Capital"},
           "Item", "Value", List.Sum),
    D  = Table.AddColumn(P, "Diff", each
           Number.Round((([Tangible Capital] ?? 0) + ([#"(-) Tangible Capital to cover OTR - Upper Corridor"] ?? 0))
                        - ([Free Tangible Capital] ?? 0), 3), type number)
in
    D
 (Если у тебя Topic FTC называется иначе — поправь "FTC" в первой строке.)


#####################################################################
 ШАГ 4. ТЕСТ (DevMode = TRUE, 5 файлов)
#####################################################################
 Кликать по одному и ждать:
 [ ] CP_Files  — 5 строк, Content = Binary
 [ ] CP_Read   — Status = OK
 [ ] CP_Raw    — есть EntityCode (IT050...), Item, PeriodLabel
 [ ] FactData  — для IT050 Alleanza, Topic FTC, Item "Free Tangible Capital":
                 Forecast 2026 = 1 353,46 ; Forecast 2026 SII Review = 1 430,36 ; Actual 2025 = 1 934,75
 [ ] CP_Errors — пусто
 Затем удалить запросы из списка "УДАЛИТЬ" (шаг 1).


#####################################################################
 ШАГ 5. Carica (правый клик > Abilita caricamento)
#####################################################################
 ON : FactData, DimItem, DimPeriod, DimEntity, CP_Errors, CP_Catalog, Check_FTC,
      _Measures, Thresholds, SummaryIndex, MarketData
 OFF: CPSheets, fnCPRead, CP_Files, CP_Read, CP_Raw, параметры
 > Chiudi e applica. Визуалы с ошибками — нормально, чиним в шагах 6–10.


#####################################################################
 ШАГ 6. МОДЕЛЬ (Visualizzazione modello)
#####################################################################
 [ ] Связи (1 -> *, filtro singolo):
       DimItem[Item]     -> FactData[Item]
       DimPeriod[Period] -> FactData[Period]
       DimEntity[Entity] -> FactData[Entity]
     Старые связи на удалённые таблицы (EntityList, CompanyMap, List_*) исчезнут сами.
 [ ] Ordina per colonna: DimItem[Item] -> ItemOrder ; DimPeriod[Period] -> PeriodOrder
 [ ] Non riepilogare: Year, RowNo, BlockNo
 [ ] Value: formato #,##0.0


#####################################################################
 ШАГ 7. ФИЛЬТРЫ СТРАНИЦ
#####################################################################
 На каждой странице: панель Filtri > "Filtri in questa pagina" > Topic.
 Если Topic в CPSheets совпадает со старым — ничего не делать.
 Если нет — выбрать новое значение.
 Добавить на все страницы слайсер DimEntity[Country] / [BU] и фильтр Regime = Solvency II
 (Sincronizza filtri dei dati: Visualizza > Sincronizza filtri dei dati).


#####################################################################
 ШАГ 8. СООТВЕТСТВИЕ СТРАНИЦ CDD -> ЛИСТЫ CP-TOOL
#####################################################################
 Страница CDD                          Лист CP-Tool (Topic)
 Solvency, Sens on Net Result & Solv.  SII - Solvency analysis, Sensitivities analysis
 Solvency AoM                          Capital Movement analysis
 SCR                                   SII - SCR analysis
 Free Tangible Capital                 Free Tangible Capital analysis
 Remittance Holding / by Company,
 Capital Needs                         Remittance & CapNeeds analysis
 ORMT                                  ORMT analysis
 LGAAP / HMS impacts                   LGAAP TCAP analysis (HMS — проверить, есть ли)
 Balance Sheet (если есть)             SII - BS analysis (включить Include = true)
 НЕТ ИСТОЧНИКА в CP-Tool (шаг 10):     SAA, Debt Management, Initiatives, Local RAF,
                                       Options, Model Changes, Life/Non-Life KPIs*
 * Life Details / Non-Life Details в CP-Tool есть, но это листы ввода с другой
   структурой (Gross/Net of Re без периодов) — отдельный этап 2.


#####################################################################
 ШАГ 9. МЕРЫ С ЗАШИТЫМИ НАЗВАНИЯМИ (главная ручная работа)
#####################################################################
 1) Открой Measures_to_fix.xlsx (шаг 0) и таблицу CP_Catalog (Visualizzazione tabella).
 2) Для каждой меры замени старые строки на подписи из CP_Catalog, например:
      FactData[Item] = "<старое имя CDD>"  ->  FactData[Item] = "Free Tangible Capital"
      FactData[Period] = "<старый период>" ->  FactData[Period] = "Forecast 2026"
 3) Лучше сразу через переменные периодов, чтобы следующий цикл не ломал меры:
      VAR _cur = MAX ( DimPeriod[PeriodOrder] )   -- или фильтр по PeriodType/Year
 4) Thresholds / SummaryIndex: если там колонка Item/Topic — тоже обновить имена.
 → Пришли мне Measures_to_fix и скрин CP_Catalog по нужному Topic —
   я перепишу меры пачкой.


#####################################################################
 ШАГ 10. СТРАНИЦЫ БЕЗ ИСТОЧНИКА
#####################################################################
 Правый клик по вкладке > Nascondi pagina (не удалять — пригодятся, когда
 появится ввод BU на SharePoint). На Summary убрать соответствующие строки
 из SummaryIndex (или поставить им статус "n.a.").


#####################################################################
 ШАГ 11. ВКЛЮЧИТЬ ВСЕ ФАЙЛЫ
#####################################################################
 [ ] DevMode = FALSE > Aggiorna. Первое обновление всех CP-Tool — несколько минут.
 [ ] CP_Errors: какие файлы не прочитались (другой шаблон, нет листов).
 [ ] Check_FTC: Diff = 0 у всех. Если нет — у компании сдвинут шаблон.
 [ ] Сверка с таблицей FTC pre/post: IT050 1 353,46 / 1 430,36 ; GR002 0 / 9,37.
 [ ] Сохранить, опубликовать (когда будет workspace).

 ЕСЛИ ВСЁ РАВНО МЕДЛЕННО
 - В CPSheets выключить листы, которые пока не используются на страницах.
 - Если в папке много старых версий одного CP-Tool ("Invio 2026xxxx"), сложить
   старые в подпапку "Archive" и в CP_Files добавить фильтр:
     and not Text.Contains([Folder Path], "Archive")
=====================================================================
