=====================================================================
 CDD + 
=====================================================================

ПОЧЕМУ ДОЛГО
 1) DataSource = CP-Tool -> FactData, DimItem, DimPeriod, DimEntity и все страницы
    каждый раз тянут всю цепочку CP-Tool.
 2) SharePoint.Files(SiteUrl) перебирает ВСЕ файлы ВСЕГО сайта GCSC, и так делают
    несколько запросов (CP_Files, TEST, CPMap) — каждый заново.
 3) Парсер проходит по всем ячейкам каждого листа каждого файла.

ОШИБКА "Impossibile risolvere il nome remoto 'generali.sharepoint.com'"
 = нет связи с SharePoint (VPN / не корпоративная сеть / сеть пропала). Код ни при чём.


#####################################################################
 ШАГ 0. ВЕРНУТЬ ОТЧЁТ НА CDD (обязательно первым)
#####################################################################
 Home > Gestisci parametri > DataSource > Valore corrente: CDD > OK
 Теперь FactData/DimItem/страницы не трогают CP-Tool.


#####################################################################
 ШАГ 1. ПРОВЕРИТЬ СЕТЬ
#####################################################################
 [ ] В браузере открывается https://generali.sharepoint.com/sites/GCSC
 [ ] Если нет — включить VPN / подключиться к корпоративной сети.
 [ ] Power Query: Home > Aggiorna anteprima > Aggiorna tutto.


#####################################################################
 ШАГ 2. ОТКЛЮЧИТЬ ФОНОВЫЕ ПРЕВЬЮ
#####################################################################
 File > Opzioni e impostazioni > Opzioni > FILE CORRENTE > Caricamento dati >
 снять флажок "Consenti il download in background delle anteprime dei dati" > OK.
 Теперь пересчитывается только запрос, на который кликнула.


#####################################################################
 ШАГ 3. УЗНАТЬ ПУТЬ К ПАПКЕ CP-TOOL И СОЗДАТЬ ПАРАМЕТР SPFolder
#####################################################################
 a) Открой CP_Files (старый вариант ещё работает) > колонка "Folder Path" >
    правый клик по значению > Copia.
    Вид: https://generali.sharepoint.com/sites/GCSC/Shared Documents/.../.../
 b) Проверь: у ВСЕХ файлов один и тот же Folder Path?
      ДА  -> идём дальше (шаг 4A).
      НЕТ (файлы по подпапкам стран) -> шаг 4B.
 c) Gestisci parametri > Nuovo:
      Nome: SPFolder   Tipo: Testo   Valore: <вставить путь из a), с "/" в конце>


#####################################################################
 ШАГ 4A. CP_Files — ВСЕ ФАЙЛЫ В ОДНОЙ ПАПКЕ (самый быстрый вариант)
#####################################################################
 CP_Files > Editor avanzato > Ctrl+A > вставить:

let
    Root   = SharePoint.Contents(SiteUrl, [ApiVersion = 15]),
    Parts  = List.Select(Text.Split(Text.AfterDelimiter(SPFolder, SiteUrl & "/"), "/"), each _ <> ""),
    Folder = List.Accumulate(Parts, Root, (t, p) => t{[Name = p]}[Content]),
    Xl     = Table.SelectRows(Folder, each
               Text.Contains([Name], FileFilter)
               and List.Contains({".xlsx", ".xlsm"}, Text.Lower([Extension]))
               and not Text.StartsWith([Name], "~$")),
    Keep   = Table.SelectColumns(Xl, {"Name", "Date modified", "Content"}),
    Path   = Table.AddColumn(Keep, "Folder Path", each SPFolder, type text),
    Dev    = Table.FirstN(Path, 5)          // ВРЕМЕННО: 5 файлов на время настройки
in
    Dev

 Если ошибка на шаге Folder ("La chiave non corrisponde"):
   имя библиотеки в пути отличается от имени в SharePoint.Contents
   (например "Shared Documents" vs "Documenti condivisi").
   Открой шаг Root, посмотри колонку Name и поправь это слово в SPFolder.


#####################################################################
 ШАГ 4B. CP_Files — ФАЙЛЫ В ПОДПАПКАХ (если в шаге 3b ответ НЕТ)
#####################################################################
 SPFolder = общая верхняя папка, внутри которой лежат все подпапки.

let
    Root   = SharePoint.Contents(SiteUrl, [ApiVersion = 15]),
    Parts  = List.Select(Text.Split(Text.AfterDelimiter(SPFolder, SiteUrl & "/"), "/"), each _ <> ""),
    Top    = List.Accumulate(Parts, Root, (t, p) => t{[Name = p]}[Content]),

    // рекурсивный обход только этой папки (не всего сайта)
    Walk   = (tbl as table, path as text) as table =>
               let
                   Files = Table.AddColumn(
                             Table.SelectRows(tbl, each [Content] is binary),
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
    Dev    = Table.FirstN(Keep, 5)          // ВРЕМЕННО
in
    Dev


#####################################################################
 ШАГ 5. TEST — брать файл из CP_Files, а не со всего сайта
#####################################################################
 TEST > Editor avanzato > Ctrl+A > вставить:

let
    Code = "FR014",                       // код, который ЕСТЬ в имени файла
    F    = Table.SelectRows(CP_Files, each Text.Contains([Name], Code)),
    R    = if Table.IsEmpty(F)
           then error ("Нет '" & Code & "' среди файлов CP_Files (проверь Dev = первые 5)")
           else fnCPRead(F{0}[Content], F{0}[Name], {"Free Tangible Capital analysis"})
in
    R

 Если FR014 не попал в первые 5 файлов — поставь Code одного из файлов, видных в CP_Files.


#####################################################################
 ШАГ 6. fnCPRead — читать строки листа в память один раз
#####################################################################
 fnCPRead > Editor avanzato > найти внутри ReadOne строку:
            Raw   = Table.ToRows(tbl),
 заменить на:
            Raw   = List.Buffer(Table.ToRows(tbl)),


#####################################################################
 ШАГ 7. ЧИСТКА (меньше лишних пересчётов)
#####################################################################
 [ ] CPSheets: true только у "Free Tangible Capital analysis" и "SII - Solvency analysis".
 [ ] CP_Raw_TEST — удалить, если это копия для проверки.
 [ ] Carica (правый клик > Abilita caricamento) ВЫКЛЮЧИТЬ у:
       fnCPRead, CP_Files, CP_Read, CP_Raw, CPSheets, CPMap, PeriodFix, FXRates,
       CcyByEntity, FactData_CP, FactData_CDD, TEST.
     ВКЛЮЧЕНЫ остаются: FactData, Dim*, CP_Catalog, CP_Errors.
 [ ] Параметр FolderPath (M:\...) — не трогать, он нужен старой CDD-цепочке.


#####################################################################
 ШАГ 8. ПРОВЕРКА
#####################################################################
 Кликать по одному, дожидаясь окончания:
 [ ] CP_Files   — 5 строк, есть Content (Binary)          (секунды)
 [ ] TEST       — строки FTC: FR014 13,43 m pre / 23,27 m post   (секунды)
 [ ] CP_Read    — колонка Status = OK
 [ ] CP_Errors  — пусто
 [ ] CP_Catalog — список Sheet / Section / Item            (< 1 минуты)
 -> скрин CP_Catalog прислать мне для заполнения CPMap.

 Когда CPMap готов:
 [ ] убрать Dev в CP_Files (последние строки: in Path / in Keep),
 [ ] включить нужные листы в CPSheets,
 [ ] DataSource = Both > сравнить CDD vs CP-Tool > потом CP-Tool.
=====================================================================
