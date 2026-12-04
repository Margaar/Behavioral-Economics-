=====================================================================
 SOLVENCY RATIO YE26 PRE / POST SII REVIEW — по образцу таблицы FTC
 Источник: CP-Tool 27-29 (SharePoint GCSC), лист "SII - Solvency analysis"
   Pre  = колонка "Forecast 2026"
   Post = колонка "Forecast 2026 

ГЛАВНОЕ ОТЛИЧИЕ ОТ FTC
 - Ratio нельзя суммировать по компаниям -> итог либо выключен,
   либо считается как сумма EOF / сумма SCR (корректно только в одной валюте).
 - В колонке SII Review у части компаний SCR = 0 (не заполнен) -> ratio 0%.
   Поэтому ratio считаем сами: EOF / SCR, при SCR = 0 -> пусто ("n.a.").
 - Ratio в файле хранится как доля (2,902 = 290,2%) -> НЕ делим на 1e6.


#####################################################################
 1. ФУНКЦИЯ fnCPSolv  (Query vuota > Editor avanzato > вставить > имя fnCPSolv)
#####################################################################
(wb as binary, fileName as text) as table =>
let
    Labels  = {"Eligible Own Funds", "Solvency Capital Requirement", "Solvency Ratio (%)"},
    Src     = Excel.Workbook(Binary.Buffer(wb), null, true),
    Sh0     = Src{[Item = "SII - Solvency analysis", Kind = "Sheet"]}[Data],
    Sh      = Table.ReplaceErrorValues(Sh0, List.Transform(Table.ColumnNames(Sh0), (c) => {c, null})),
    Raw     = List.Buffer(Table.ToRows(Sh)),
    Txt     = List.Transform(Raw, (r) => List.Transform(r, each if _ is text then Text.Lower(Text.Trim(_)) else null)),
    Idx     = List.Positions(Txt),

    // колонки по заголовкам
    HdrI    = List.First(List.Select(Idx, each List.Contains(Txt{_}, "forecast 2026 sii review"))),
    Hdr     = Txt{HdrI},
    cPre    = List.PositionOf(Hdr, "forecast 2026"),
    cPost   = List.PositionOf(Hdr, "forecast 2026 sii review"),

    // код компании из первых строк ("IT050 - Alleanza ...")
    IsCode  = (t as text) as logical =>
                Text.Length(t) = 5
                and List.AllTrue(List.Transform(Text.ToList(Text.Start(t, 2)), each _ >= "A" and _ <= "Z"))
                and List.AllTrue(List.Transform(Text.ToList(Text.End(t, 3)),   each _ >= "0" and _ <= "9")),
    Cands   = List.Combine(List.Transform(List.FirstN(Raw, 6), (r) => List.Select(r, each _ is text))),
    Hit     = List.First(List.Select(Cands, each IsCode(Text.Trim(Text.BeforeDelimiter(_, " - ")))), null),
    IFICC   = if Hit <> null then Text.Trim(Text.BeforeDelimiter(Hit, " - ")) else fileName,

    // строки: первое совпадение ниже строки заголовков
    Out     = List.Transform(Labels, (L) =>
                let i = List.First(List.Select(Idx, each _ > HdrI and List.Contains(Txt{_}, Text.Lower(L))))
                in  [ IFICC = IFICC, File = fileName, Item = L,
                      Pre   = if i = null then null else Raw{i}{cPre},
                      Post  = if i = null then null else Raw{i}{cPost} ]),
    Tbl     = Table.FromRecords(Out),
    Typed   = Table.TransformColumnTypes(Tbl, {{"Pre", type number}, {"Post", type number},
                                               {"Item", type text}, {"IFICC", type text}})
in
    Typed


#####################################################################
 2. ЗАПРОС SR_Data  (Carica ON)
 Тот же источник и та же логика "последний файл по компании", что в CP_Data.
#####################################################################
let
    Sites    = { "https://generali.sharepoint.com/sites/GCSC" },
    AllFiles = Table.Combine(List.Transform(Sites, each SharePoint.Files(_, [ApiVersion = 15]))),
    Files    = Table.SelectRows(AllFiles, each
                 Text.Contains([Name], "CP-Tool 27-29")
                 and List.Contains({".xlsx", ".xlsm"}, Text.Lower([Extension]))
                 and not Text.StartsWith([Name], "~$")),
    Res      = Table.AddColumn(Files, "Res", each try fnCPSolv([Content], [Name])),
    Status   = Table.AddColumn(Res, "Status", each if [Res][HasError] then [Res][Error][Message] else "OK", type text),
    OK       = Table.SelectRows(Status, each [Status] = "OK"),
    Data     = Table.AddColumn(OK, "T", (row) =>
                 Table.AddColumn(row[Res][Value], "Modified", each DateTime.From(row[Date modified]), type datetime)),
    Comb     = Table.Combine(Data[T]),
    MaxMod   = Table.Group(Comb, {"IFICC"}, {{"MaxMod", each List.Max([Modified]), type datetime}}),
    J        = Table.ExpandTableColumn(Table.NestedJoin(Comb, {"IFICC"}, MaxMod, {"IFICC"}, "M", JoinKind.Inner), "M", {"MaxMod"}),
    Latest   = Table.SelectRows(J, each [Modified] = [MaxMod]),
    Dedup    = Table.Distinct(Latest, {"IFICC", "Item"}),
    Out      = Table.RemoveColumns(Dedup, {"MaxMod", "Modified"})
in
    Out

 Быстрее: если CP_Data уже читает те же файлы, можно не скачивать их второй раз —
 но для простоты оставляем отдельный запрос. Если загрузка будет долгой,
 у CP_Data / CP_Errors сними "Includi nell'aggiornamento del report".


#####################################################################
 3. МОДЕЛЬ
#####################################################################
 Связь: EntityMap[Legal Entity Code]  1 -> *  SR_Data[IFICC]   (filtro singolo)
 (Связь EntityMap -> CP_Data остаётся, второй факт-таблице это не мешает.)


#####################################################################
 4. МЕРЫ DAX  (папка "Solvency\SII Review")
#####################################################################
EOF Pre  = DIVIDE ( CALCULATE ( SUM ( SR_Data[Pre] ),  SR_Data[Item] = "Eligible Own Funds" ), 1e6 )
EOF Post = DIVIDE ( CALCULATE ( SUM ( SR_Data[Post] ), SR_Data[Item] = "Eligible Own Funds" ), 1e6 )
SCR Pre  = DIVIDE ( CALCULATE ( SUM ( SR_Data[Pre] ),  SR_Data[Item] = "Solvency Capital Requirement" ), 1e6 )
SCR Post = DIVIDE ( CALCULATE ( SUM ( SR_Data[Post] ), SR_Data[Item] = "Solvency Capital Requirement" ), 1e6 )

-- ratio = EOF / SCR ; SCR = 0 или пусто -> BLANK (n.a.)
-- на уровне итога = сумма EOF / сумма SCR (только если одна валюта)
SR Pre =
IF ( HASONEVALUE ( EntityMap[Currency] ) || HASONEVALUE ( EntityMap[Legal Entity Code] ),
     IF ( [SCR Pre] > 0, DIVIDE ( [EOF Pre], [SCR Pre] ) ) )

SR Post =
IF ( HASONEVALUE ( EntityMap[Currency] ) || HASONEVALUE ( EntityMap[Legal Entity Code] ),
     IF ( [SCR Post] > 0, DIVIDE ( [EOF Post], [SCR Post] ) ) )

SR Δ p.p. =
IF ( NOT ISBLANK ( [SR Pre] ) && NOT ISBLANK ( [SR Post] ),
     ( [SR Post] - [SR Pre] ) * 100 )

SR Post Status =
SWITCH ( TRUE (),
    ISBLANK ( [SCR Pre] ) && ISBLANK ( [SCR Post] ), BLANK (),
    [SCR Post] = 0 || ISBLANK ( [SCR Post] ), "SII Review not filled",
    "OK" )

 Формат: SR Pre / SR Post -> Percentuale, 1 decimale (290,2%)
         SR Δ p.p.         -> Personalizzato:  +0.0" p.p.";-0.0" p.p.";0.0" p.p."
         EOF / SCR         -> #,##0.0 (m, local currency)

 Цвета (как в FTC): Formattazione condizionale > Colore carattere > Valore del campo
SR Δ Font Color =
SWITCH ( TRUE (), ISBLANK ( [SR Δ p.p.] ), BLANK (),
         [SR Δ p.p.] > 0.05, "#1E7B34", [SR Δ p.p.] < -0.05, "#C00000", "#666666" )


#####################################################################
 5. ВИЗУАЛ
#####################################################################
 Copia della tabella FTC (Ctrl+C / Ctrl+V sulla nuova pagina) e sostituisci i valori:
   Righe:  BU > Legal Entity Code > Legal Entity Name (come FTC)
   Valori: SR Pre | SR Post | SR Δ p.p. | SR Post Status
   (opzionale per backup: EOF Pre, SCR Pre, EOF Post, SCR Post)
 Filtri: Regime = Solvency II (slicer già presente), filtro visivo "SR Pre non è vuoto".
 Totali: OFF (oppure ON solo con un'unica valuta: allora è EOF tot / SCR tot).

 Titolo:  Solvency II Ratio – YE26 pre vs post SII Review
 Sottotitolo: by legal entity · source: CP-Tool 27-29, sheet "SII - Solvency analysis"


#####################################################################
 6. ПРОВЕРКА
#####################################################################
 [ ] IT050 Alleanza: SR Pre = 290,2%  (EOF 8 409,1 / SCR 2 897,7)
     SR Post: SCR SII Review = 0 sul file -> "SII Review not filled", NON 0%.
 [ ] Сверить 2–3 компании с файлом: D11 (Forecast 2026) и колонка SII Review, строка 11.
 [ ] Если у многих компаний SCR SII Review = 0: SCR post, вероятно, лежит
     на другом листе (es. "SII - SCR analysis") -> pisarlo nel commento / 
