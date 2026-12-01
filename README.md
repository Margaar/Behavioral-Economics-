=====================================================================
 CDD + CP-TOOL 
=====================================================================

ЧТО СЛОМАНО И ПОЧЕМУ
 1) FactData / DimItem с ошибкой:
    - запрос называется "FactData_ CDD" (ПРОБЕЛ после "_"), а FactData ищет "FactData_CDD";
    - запроса CPMap ещё нет, а FactData_CP на него ссылается;
    - DimItem берёт данные из FactData, поэтому ломается вместе с ней.
 2) TEST: "non ci sono elementi sufficienti" = файла с "FR002" в имени нет.
    ВНИМАНИЕ: у части файлов кода в имени нет вообще (например GR002 = "CP-Tool 27-29_v2.3_Final"),
    поэтому для теста бери файл, где код есть в имени (FR014, FR005, FR158...).
 3) FactData_CP "anteprima annullata" — не ошибка, просто тяжёлая загрузка.


#####################################################################
 ШАГ 0. СНАЧАЛА ВЕРНУТЬ ОТЧЁТ В РАБОЧЕЕ СОСТОЯНИЕ (1 минута)
#####################################################################
 Home > Gestisci parametri > DataSource > Valore corrente:  CDD
 -> FactData = старые данные CDD, все страницы работают как раньше.
 На CP-Tool переключимся, когда будет готов CPMap.


#####################################################################
 ШАГ 1. ПЕРЕИМЕНОВАТЬ FactData_CDD
#####################################################################
 Правый клик "FactData_ CDD" > Rinomina > FactData_CDD  (без пробела) > Enter
 Проверка: FactData и DimItem без значка ошибки (при DataSource = CDD).


#####################################################################
 ШАГ 2. TEST — заменить код целиком
#####################################################################
let
    Code = "FR014",                                   // любой код, который ЕСТЬ в имени файла
    F    = Table.SelectRows(SharePoint.Files(SiteUrl, [ApiVersion = 15]),
             each Text.Contains([Name], Code) and not Text.StartsWith([Name], "~$")),
    R    = if Table.IsEmpty(F)
           then error ("Нет файла с '" & Code & "' в имени")
           else fnCPRead(F{0}[Content], F{0}[Name], {"Free Tangible Capital analysis"})
in
    R

 Проверка FR014: Item "Free Tangible Capital", Forecast 2026 ~ 13,43 m (13 430 000),
 Forecast 2026 SII Review ~ 23,27 m — как в таблице FTC pre/post.
 Entity = FR014 (берётся из B2, а не из имени файла).


#####################################################################
 ШАГ 3. ВРЕМЕННЫЙ CPMap (чтобы FactData_CP не падала)
#####################################################################
 Nuova origine > Query vuota > Editor avanzato > вставить > имя: CPMap  (Carica: OFF)
 Одна тестовая строка: FTC. Значения CPSection/Topic/CDDSheet/Block/Item
 ЗАМЕНИ на точные из CP_Catalog и BlockConfig/DimItem (иначе join ничего не найдёт).

let
    T = #table(
          type table [CPSheet = text, CPSection = text, CPItem = text, Include = logical,
                      Topic = text, CDDSheet = text, BlockNo = Int64.Type, Block = text,
                      Section = text, Group = text, Item = text, ItemOrder = Int64.Type,
                      SignHint = text, IsTotal = logical, Measure = text, Scale = number],
          {
            {"Free Tangible Capital analysis",
             "Free Tangible Capital Reconciliation vs LGAAP SHs' Equity",   // <- из CP_Catalog[Section]
             "Free Tangible Capital",                                       // <- из CP_Catalog[Item]
             true,
             "FTC",                                                         // <- Topic из BlockConfig
             "Free Tangible Capital",                                       // <- Sheet CDD из BlockConfig
             1, "Free Tangible Capital", null, null,
             "Free Tangible Capital",                                       // <- Item ТОЧНО как в DimItem
             30, null, false, null, 0.000001}
          })
in
    T

 Потом (шаг 6) этот запрос заменим на чтение CPMap.xlsx с SharePoint.


#####################################################################
 ШАГ 4. ЕСЛИ ЕЩЁ НЕ СДЕЛАНО — ОДИН ПРОХОД ПО ФАЙЛАМ + РЕЖИМ РАЗРАБОТКИ
#####################################################################
 a) CP_Files — в конце:
        Keep = Table.SelectColumns(Xl, {"Name", "Folder Path", "Date modified", "Content"}),
        Dev  = Table.FirstN(Keep, 5)          // ВРЕМЕННО
    in
        Dev
 b) Запрос CP_Read (OFF):
    let
        Sheets = List.Buffer(Table.SelectRows(CPSheets, each [Include] = true)[CPSheet]),
        Res    = Table.AddColumn(CP_Files, "R", each try fnCPRead([Content], [Name], Sheets)),
        Status = Table.AddColumn(Res, "Status", each if [R][HasError] then [R][Error][Message] else "OK", type text),
        Buf    = Table.Buffer(Table.RemoveColumns(Status, {"Content"}))
    in
        Buf
 c) CP_Raw: строки Sheets / Res / OK заменить одной:
        OK = Table.SelectRows(CP_Read, each [Status] = "OK"),
 d) CP_Errors:
    let
        Bad  = Table.SelectRows(CP_Read, each [Status] <> "OK"),
        Keep = Table.SelectColumns(Bad, {"Name", "Folder Path", "Status"})
    in
        Keep
 e) CPSheets: true только у "Free Tangible Capital analysis" и "SII - Solvency analysis".
 f) CP_Raw_TEST — если это копия для проверки, после теста удалить.

 Кликай по запросам по одному и жди, пока не исчезнет колёсико.


#####################################################################
 ШАГ 5. ПРОВЕРКА ЦЕПОЧКИ
#####################################################################
 [ ] CP_Errors пустая или понятно почему
 [ ] CP_Catalog: есть строка Sheet = Free Tangible Capital analysis, Item = Free Tangible Capital
     -> скопируй ТОЧНЫЙ Section в CPMap (шаг 3)
 [ ] FactData_CP: строки FTC, Entity "FR014 – ...", Value в m, Source = CP-Tool
 [ ] DataSource = Both > Chiudi e applica > страница Free Tangible Capital:
     слайсер/фильтр Source = CP-Tool показывает цифры по компаниям
 [ ] Сравни Period: если CP-Tool даёт "Forecast 2026", а в DimPeriod CDD "2026" и т.п. —
     поправь PeriodFix (левая часть = как в CP-Tool, правая = как в DimPeriod)


#####################################################################
 ШАГ 6. ПОТОМ: CPMap В EXCEL НА SHAREPOINT (полный словарь)
#####################################################################
 1) CP_Catalog > выделить таблицу > Copia tabella > вставить в новый Excel.
 2) Переименовать колонки Sheet/Section/Item -> CPSheet/CPSection/CPItem,
    добавить колонки: Include, Topic, CDDSheet, BlockNo, Block, Section, Group, Item,
    ItemOrder, SignHint, IsTotal, Measure, Scale (как в шаге 3).
 3) Ctrl+T > Progettazione tabella > Nome tabella: CPMap.
 4) Сохранить как CPMap.xlsx в ту же библиотеку SharePoint (сайт GCSC).
 5) Заменить код запроса CPMap:
    let
        F   = Table.SelectRows(SharePoint.Files(SiteUrl, [ApiVersion = 15]), each [Name] = "CPMap.xlsx"){0}[Content],
        Wb  = Excel.Workbook(F, null, true),
        T   = Wb{[Item = "CPMap", Kind = "Table"]}[Data],
        Ty  = Table.TransformColumnTypes(T, {
                {"Include", type logical}, {"BlockNo", Int64.Type}, {"ItemOrder", Int64.Type},
                {"IsTotal", type logical}, {"Scale", type number}}),
        Inc = Table.SelectRows(Ty, each [Include] = true)
    in
        Inc
 6) Когда всё замаплено: убрать Dev в CP_Files, включить нужные листы в CPSheets,
    DataSource = CP-Tool (или Both для листов, которых нет в CP-Tool).

 ЧТО ПРИСЛАТЬ МНЕ, ЧТОБЫ Я ЗАПОЛНИЛА CPMap:
  - скрин CP_Catalog (листы FTC и SII - Solvency),
  - скрин BlockConfig (Topic + Sheet),
  - скрин DimPeriod и DimItem (фильтр по Topic = FTC и Solvency).
=====================================================================
