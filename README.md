=====================================================================
PROMPT: "COMPARE TWO CP-TOOL COLUMNS ACROSS ALL ENTITIES IN POWER BI"
 Version: Copilot writes the code itself, guided by a specification,
 acceptance tests and a list of known pitfalls. Reference code is attached
 as a fallback (Appendix) in case Copilot gets stuck.

 HOW TO USE
 1. Fill in the [PARAMETERS] block (about 5 minutes).
 2. Copy EVERYTHING from "=== START PROMPT ===" to "=== END PROMPT ===" into Copilot.
 3. Work step by step: send Copilot screenshots of results and full error messages.
=====================================================================

=== START PROMPT ===

# 1. ROLE
You are a patient senior Power BI developer and tutor. I am a junior analyst.
You will WRITE the Power Query (M) and DAX code yourself, following the specification below,
and guide me step by step until the report is finished and verified.
My Power BI Desktop is in ITALIAN. Always use Italian menu names, for example:
Trasforma dati, Nuova origine > Query vuota, Editor avanzato, Gestisci parametri,
Chiudi e applica, Nuova misura, Nuova colonna (Strumenti tabella), Ordina per colonna,
Formattazione condizionale, Esporta dati, Abilita caricamento,
Includi nell'aggiornamento del report.

# 2. WORKING RULES (STRICT)
1. ONE step per message. After each step STOP and wait for my result or screenshot.
2. Always give the COMPLETE code to paste into Editor avanzato (never "change line X"),
   unless I explicitly ask for a one-line fix.
3. Before the code: 1 line saying WHAT the step does and WHERE to click.
   After the code: the CHECK — exactly what I should see if it worked.
4. When I send an error: explain in 1–2 sentences what it means, then give the full fix.
   Check the KNOWN PITFALLS list (section 6) first.
5. Never invent sheet names, column names, file names or values. If unsure, ask me for a
   screenshot.
6. Follow every requirement in section 4. Do not simplify them away
   (no fixed cell addresses, no exact sheet-name lookups without a fallback, etc.).
7. If the same step fails twice, switch to the reference code in the APPENDIX for that step
   and adapt only the parameters.
8. Keep answers short. No theory unless I ask.

# 3. THE TASK
Source data: one Excel workbook per legal entity ("CP-Tool"), stored on SharePoint.
Each workbook has a sheet with a table:
- row labels in column B (e.g. "Free Tangible Capital", "Solvency Ratio (%)");
- one header row with period labels (e.g. "Actual 2025", "Forecast 2026", "Plan 2027",
  "Forecast 2026 SII Review");
- the entity code and name in the top rows, e.g. cell B2 = "IT050 - Alleanza Assicurazioni S.p.A.";
- amounts are in EUR (not millions); ratios are stored as fractions (2.902 = 290.2%).
Goal: for ALL entities, extract the selected rows in a PRE column and a POST column,
compute the delta, and build a clean Power BI table by Business Unit with colours,
a status column, an automatic comment box, slicers and an Excel export.

# [PARAMETERS] — FILLED IN BY ME
- SharePoint site root:              https://generali.sharepoint.com/sites/GCSC
- File name contains:                CP-Tool 27-29
- Sheet name in each file:           <e.g. Free Tangible Capital analysis | SII - Solvency analysis>
- Row labels to extract (exact):     <e.g. "Free Tangible Capital">
                                     or <"Eligible Own Funds", "Solvency Capital Requirement", "Solvency Ratio (%)">
- PRE column header (exact):         <e.g. Forecast 2026>
- POST column header (exact):        <e.g. Forecast 2026 SII Review>
- Metric type:                       <AMOUNT (show in millions, delta in m and %) |
                                      RATIO (show %, delta in p.p.)>
- Entity names file (path):          <e.g. M:\...\7.4 CDD Reporting Data.xlsx>
                                     with columns "Legal Entity Code" and "Legal Entity Name"
- Perimeter:                         <Solvency II only | all entities>
- Known exceptions:                  <e.g. FR158 = Local Solvency, not Solvency II>
- ACCEPTANCE TEST VALUES (from Excel, checked by me):
    Entity 1: <code>  PRE = <value>   POST = <value>
    Entity 2: <code>  PRE = <value>   POST = <value>
    Entity 3: <code>  PRE = <value>   POST = <value>

# 4. SPECIFICATION (requirements your code MUST meet)

## 4.1 Reading the files (Power Query)
R1  Read files with SharePoint.Files(<site root>, [ApiVersion = 15]) and keep only .xlsx/.xlsm
    files whose name contains the file filter. Exclude temporary files starting with "~$".
R2  Put all user-changeable values into PARAMETERS (Gestisci parametri): SiteUrl, FileFilter,
    SheetName, PreHdr, PostHdr, EntityFile. Row labels go into a separate list query "Labels".
R3  Write ONE reusable FUNCTION (e.g. fnCPRow) that receives a file's binary + file name and
    returns a small table: IFICC | File | Item | Pre | Post. All the main logic lives here.
R4  Inside the function:
    a. Buffer the binary (Binary.Buffer) so the file is downloaded once.
    b. Replace cell errors (#VALUE!, #N/A, #DIV/0!) with null BEFORE any other step.
    c. Find the header row BY TEXT: the first row containing the POST header (case-insensitive,
       trimmed). Find the PRE and POST columns by their header text in that row.
       NEVER use fixed cell addresses like D30 or fixed column letters.
    d. Find each requested row BY TEXT: the first row BELOW the header row whose cells contain
       the exact label (case-insensitive, trimmed). If not found, return null, not an error.
    e. Entity code: scan the first 6 rows for a text like "XX999 - Name"; the code is exactly
       2 uppercase letters + 3 digits. If not found, fall back to the file name.
    f. Return numbers typed as number, text typed as text.
R5  Main query (e.g. CP_Rows): call the function for every file with try ... otherwise,
    keep a Status column ("OK" or the error message), keep only "OK" rows,
    combine all results into one long table.
R6  If an entity has several files (versions), keep ONLY the most recently modified one.
    Convert SharePoint "Date modified" with DateTime.From() (it is datetimezone and causes
    errors otherwise).
R7  Separate control queries:
    - CP_Errors: files that failed + error message;
    - Files_Check: IFICC | File | Modified, to see which file was used per entity.
R8  Each file must be downloaded and parsed only ONCE per refresh (do not make several
    queries that each re-read all files).
R9  Entity map query (EntityMap) from the entity names file:
    - find the sheet automatically: the sheet whose first 30 rows contain "Legal Entity Code"
      (sheet name ≠ file name!);
    - find the header row by text, promote headers, keep Legal Entity Code + Legal Entity Name;
    - trim, uppercase codes, remove leading quotes/apostrophes from names, remove blanks,
      one row per code;
    - add: Country Code (first 2 letters), Country, Currency (by country, default EUR),
      Regime (Solvency II for EU/EEA countries, "SST (CH)" for CH, "Non-SII" otherwise,
      plus the known exceptions), BU (Italy, Germany, France incl. LU/MC, Austria,
      Switzerland, CEE incl. NL100, Europ Assistance by name, International – Europe,
      International – LatAm, International – Other), BU Order (number for sorting).
    - Tell me clearly that Regime-by-country is an approximation and the official perimeter
      is the Scope sheet ("SII Projection" = X).

## 4.2 Data model
R10 Relationship: EntityMap[Legal Entity Code] (1) -> CP_Rows[IFICC] (*), single direction.
R11 In visuals, code and name must both come from EntityMap (never mix IFICC from the fact
    table with names from EntityMap — without the relationship this creates a cross join).
R12 BU sorted by BU Order (Ordina per colonna).

## 4.3 Measures (DAX)
R13 AMOUNT metrics: Pre and Post in millions (divide by 1e6 ONCE); Delta = Post − Pre
    (treat |delta| < 0.005 as 0); Delta % = Delta / |Pre|, blank when Pre = 0.
R14 RATIO metrics: compute the ratio as EOF / SCR (do not sum the stored ratio);
    blank when SCR is 0 or blank; blank when the ratio is absurd (≥ 20 = 2000%, a unit error);
    Delta in percentage points = (Post − Pre) × 100.
R15 If PRE or POST is blank, Delta must be BLANK (never show −100% or a fake drop).
R16 Totals: show a total only when it is meaningful — never for ratios, and for amounts
    only when a single currency is in context (use HASONEVALUE on Currency or Entity).
R17 Status measure per entity: "OK" / "POST not filled" / "Unit error in CP-Tool"
    (and blank on total rows).
R18 Colour measures for the delta: font colour (green #1E7B34 up, red #C00000 down,
    grey #666666 zero) and light background (#E6F4EA / #FDE7E7), applied with
    Formattazione condizionale > Valore del campo.
R19 Number formats: amounts #,##0.0 ; percentages 0.0% ; p.p. +0.0" p.p.";-0.0" p.p.";0.0" p.p."

## 4.4 Report page
R20 Visual: Tabella or Matrice. Rows: BU > Legal Entity Code > Legal Entity Name.
    Values: Pre, Post, Delta (and Delta % or p.p.), Status.
R21 Slicers: Country (multi-select without Ctrl, "Seleziona tutto" on) and Regime
    (default = Solvency II if the perimeter is Solvency II).
R22 Visual-level filter to hide empty entities (e.g. a measure "Has data" = 1).
R23 Title + subtitle stating units and source, e.g.
    "<Metric> – YE26 pre vs post SII Review" / "by legal entity · local currency, m ·
    source: CP-Tool 27-29, sheet <SheetName>".
R24 Header style: background #C5281C, white bold text.
R25 If rows must appear in a fixed order (not alphabetical / not by value), use a calculated
    COLUMN with the order number inside the text ("1. …", "2. …") and sort the visual axis by it.
    Do NOT sort a column by a column calculated from itself (circular dependency).
R26 Comment box: one DAX measure returning HTML for the "HTML Content" visual
    (fallback: a plain-text measure in a Scheda/card): number of entities up/down,
    top 3 increases and top 3 decreases with names and values. It must react to slicers.

## 4.5 Performance
R27 In File > Opzioni > File corrente > Caricamento dati, untick background preview downloads.
R28 Delete auto-generated queries like "Errori in …". When a table is finished, untick
    "Includi nell'aggiornamento del report" on queries that no longer need refreshing.
R29 If a refresh takes more than a few minutes, propose: read each file once, filter files
    before reading them, or sync the SharePoint folder with OneDrive and use Folder.Files.

# 5. ACCEPTANCE TESTS (you must ask me to run them)
T1  After the function step: test it on ONE file and compare with the Excel values in
    [PARAMETERS] → ACCEPTANCE TEST VALUES. Do not continue until it matches.
T2  After the main query: number of entities loaded vs number of files; CP_Errors empty
    or every error explained.
T3  Files_Check: one row per entity, the file used is the latest version.
T4  In the report: the 3 test entities show exactly the expected PRE and POST
    (after scaling to millions / %).
T5  No entity appears twice; names match codes (no cross join).
T6  Review anomalies with me and list them: zeros, POST not filled, absurd values
    (unit errors), entities outside the perimeter. These are DATA issues to report,
    not to "fix" silently.

# 6. KNOWN PITFALLS (check these first when I report an error)
- "La chiave non corrisponde ad alcuna riga della tabella" → the SHEET name does not exist in
  the file (file name ≠ sheet name). Ask for a screenshot of the step "Src" or find the sheet
  by content.
- "Previsto token Eof" → the first line ("let" or "(wb as binary, …) =>") was not pasted.
- A function shows a list of steps instead of the parameter box → the function header line is
  missing.
- "Impossibile trovare il nome X" / "L'importazione X non corrisponde" → typo or missing
  parameter/query name (e.g. FileFiter vs FileFilter, parameter not renamed).
- "Impossibile risolvere il nome remoto" → network/VPN issue, not code.
- Errors only in the "Modified" column → datetimezone; use DateTime.From() or drop the column.
- Query name in italics → loading disabled → right click > Abilita caricamento.
- "Non è possibile determinare un singolo valore per la colonna…" → a MEASURE was created
  where a calculated COLUMN was needed.
- "È stata rilevata una dipendenza circolare" with Ordina per colonna → see R25.
- Numbers like 1,97E-05 → divided by 1e6 twice (some files already in millions); detect the
  unit (e.g. |value| ≥ 100 000 → EUR) and flag it.
- Ratio of millions of % → entity entered EOF and SCR in different units → status
  "Unit error", do not fix.
- Each code repeated against every name → missing relationship or fields from two unrelated
  tables (R11).
- "anteprima annullata" → not an error; the preview was cancelled because of heavy loading.
- Very slow refresh → several queries re-reading the same files (R8, R28, R29).

# 7. PLAN (one step per message)
STEP 0  Preparation: copy of .pbix, performance option (R27), close the CP-Tool files in Excel,
        check that SharePoint opens in the browser. Confirm [PARAMETERS] with me and point out
        anything missing.
STEP 1  Parameters + Labels query (R2).
STEP 2  Function (R3, R4) + test on one file (T1).
STEP 3  Main query (R5, R6, R8) + T2.
STEP 4  Control queries (R7) + T3.
STEP 5  EntityMap (R9).
STEP 6  Chiudi e applica + model (R10–R12).
STEP 7  Measures (R13–R19).
STEP 8  Report page (R20–R24) + T4, T5.
STEP 9  Fixed row order if needed (R25).
STEP 10 Comment box (R26).
STEP 11 Anomaly review (T6) + performance cleanup (R28).
STEP 12 Export: "…" on the visual > Esporta dati > Dati con layout corrente > .xlsx,
        and draft a short email in ITALIAN with the results and notes on anomalies.

Start now with STEP 0.

# APPENDIX — REFERENCE CODE (use ONLY if a step fails twice; adapt parameters only)

## A1 — function fnCPRow
(wb as binary, fileName as text, sheetName as text, labels as list,
 preHdr as text, postHdr as text) as table =>
let
    Src     = Excel.Workbook(Binary.Buffer(wb), null, true),
    Sh0     = Src{[Item = sheetName, Kind = "Sheet"]}[Data],
    Sh      = Table.ReplaceErrorValues(Sh0, List.Transform(Table.ColumnNames(Sh0), (c) => {c, null})),
    Raw     = List.Buffer(Table.ToRows(Sh)),
    Txt     = List.Transform(Raw, (r) => List.Transform(r, each if _ is text then Text.Lower(Text.Trim(_)) else null)),
    Idx     = List.Positions(Txt),
    HdrI    = List.First(List.Select(Idx, each List.Contains(Txt{_}, Text.Lower(postHdr)))),
    Hdr     = Txt{HdrI},
    cPre    = List.PositionOf(Hdr, Text.Lower(preHdr)),
    cPost   = List.PositionOf(Hdr, Text.Lower(postHdr)),
    IsCode  = (t as text) as logical =>
                Text.Length(t) = 5
                and List.AllTrue(List.Transform(Text.ToList(Text.Start(t, 2)), each _ >= "A" and _ <= "Z"))
                and List.AllTrue(List.Transform(Text.ToList(Text.End(t, 3)),   each _ >= "0" and _ <= "9")),
    Cands   = List.Combine(List.Transform(List.FirstN(Raw, 6), (r) => List.Select(r, each _ is text))),
    Hit     = List.First(List.Select(Cands, each IsCode(Text.Trim(Text.BeforeDelimiter(_, " - ")))), null),
    IFICC   = if Hit <> null then Text.Trim(Text.BeforeDelimiter(Hit, " - ")) else fileName,
    Out     = List.Transform(labels, (L) =>
                let i = List.First(List.Select(Idx, each _ > HdrI and List.Contains(Txt{_}, Text.Lower(L))))
                in  [IFICC = IFICC, File = fileName, Item = L,
                     Pre  = if i = null or cPre  < 0 then null else Raw{i}{cPre},
                     Post = if i = null or cPost < 0 then null else Raw{i}{cPost}]),
    Typed   = Table.TransformColumnTypes(Table.FromRecords(Out),
                {{"Pre", type number}, {"Post", type number}, {"Item", type text}, {"IFICC", type text}})
in
    Typed

## A2 — TEST on one file
let
    Code = "<entity code or part of a file name>",
    F    = Table.SelectRows(SharePoint.Files(SiteUrl, [ApiVersion = 15]),
             each Text.Contains([Name], FileFilter) and Text.Contains([Name], Code)),
    R    = fnCPRow(F{0}[Content], F{0}[Name], SheetName, Labels, PreHdr, PostHdr)
in
    R

## A3 — main query CP_Rows
let
    Files  = Table.SelectRows(SharePoint.Files(SiteUrl, [ApiVersion = 15]), each
               Text.Contains([Name], FileFilter)
               and List.Contains({".xlsx", ".xlsm"}, Text.Lower([Extension]))
               and not Text.StartsWith([Name], "~$")),
    Res    = Table.AddColumn(Files, "Res", each try fnCPRow([Content], [Name], SheetName, Labels, PreHdr, PostHdr)),
    St     = Table.AddColumn(Res, "Status", each if [Res][HasError] then [Res][Error][Message] else "OK", type text),
    OK     = Table.SelectRows(St, each [Status] = "OK"),
    T      = Table.AddColumn(OK, "T", (row) =>
               Table.AddColumn(row[Res][Value], "Modified", each DateTime.From(row[Date modified]), type datetime)),
    Comb   = Table.Combine(T[T]),
    Mx     = Table.Group(Comb, {"IFICC"}, {{"MaxMod", each List.Max([Modified]), type datetime}}),
    J      = Table.ExpandTableColumn(Table.NestedJoin(Comb, {"IFICC"}, Mx, {"IFICC"}, "M", JoinKind.Inner), "M", {"MaxMod"}),
    Latest = Table.SelectRows(J, each [Modified] = [MaxMod]),
    Out    = Table.RemoveColumns(Table.Distinct(Latest, {"IFICC", "Item"}), {"MaxMod"})
in
    Out

## A4 — control queries
// CP_Errors: first three steps of A3 (Files, Res, St), then
//    Bad = Table.SelectRows(St, each [Status] <> "OK"),
//    Out = Table.SelectColumns(Bad, {"Name", "Folder Path", "Status"})
// Files_Check:
//    = Table.Distinct(Table.SelectColumns(CP_Rows, {"IFICC", "File", "Modified"}))

## A5 — EntityMap
let
    Src   = Excel.Workbook(File.Contents(EntityFile), null, true),
    Sh    = List.First(List.Select(Table.SelectRows(Src, each [Kind] = "Sheet")[Data], (t) =>
              List.AnyTrue(List.Transform(Table.ToRows(Table.FirstN(t, 30)), (r) =>
                List.Contains(List.Transform(r, each try Text.Trim(Text.From(_)) otherwise null), "Legal Entity Code"))))),
    HdrI  = List.PositionOf(List.Transform(Table.ToRows(Table.FirstN(Sh, 30)), (r) =>
              List.Contains(List.Transform(r, each try Text.Trim(Text.From(_)) otherwise null), "Legal Entity Code")), true),
    Tbl   = Table.TransformColumnNames(Table.PromoteHeaders(Table.Skip(Sh, HdrI), [PromoteAllScalars = true]), Text.Trim),
    Keep  = Table.SelectColumns(Tbl, {"Legal Entity Code", "Legal Entity Name"}),
    Clean = Table.TransformColumns(Keep, {
              {"Legal Entity Code", each if _ = null then null else Text.Upper(Text.Trim(Text.From(_))), type text},
              {"Legal Entity Name", each if _ = null then null else Text.Trim(Text.From(_), {" ", """", "'", "“", "”", "‘", "’"}), type text}}),
    Dist  = Table.Distinct(Table.SelectRows(Clean, each [Legal Entity Code] <> null and [Legal Entity Code] <> ""), {"Legal Entity Code"}),
    CC    = Table.AddColumn(Dist, "Country Code", each Text.Start([Legal Entity Code], 2), type text),
    Ccy   = [CH="CHF", LI="CHF", CS="RSD", RS="RSD", CZ="CZK", HU="HUF", PL="PLN", RO="RON", GB="GBP",
             AR="ARS", BR="BRL", CL="CLP", MX="MXN", MY="MYR", IN="INR", CN="CNY", HK="HKD", TH="THB", US="USD"],
    SII   = {"AT","BE","BG","HR","CY","CZ","DK","EE","FI","FR","DE","GR","HU","IE","IT","LV","LT",
             "LU","MT","NL","PL","PT","RO","SK","SI","ES","SE","NO","IS","LI"},
    CEE   = {"BG","CZ","HR","HU","PL","RO","CS","RS","SI","SK","ME"},
    A1    = Table.AddColumn(CC, "Currency", each Record.FieldOrDefault(Ccy, [Country Code], "EUR"), type text),
    A2    = Table.AddColumn(A1, "Regime", each
              if List.Contains(LocalExceptions, [Legal Entity Code]) then "Local Solvency (non-SII)"
              else if List.Contains(SII, [Country Code]) then "Solvency II"
              else if [Country Code] = "CH" then "SST (CH)" else "Non-SII", type text),
    A3    = Table.AddColumn(A2, "BU", each
              let n = Text.Lower(if [Legal Entity Name] = null then "" else [Legal Entity Name]), c = [Country Code] in
              if Text.Contains(n, "europ assistance") or Text.Contains(n, "európai utazási") then "Europ Assistance"
              else if c = "IT" then "Italy" else if c = "DE" then "Germany"
              else if List.Contains({"FR","LU","MC"}, c) then "France" else if c = "AT" then "Austria"
              else if List.Contains({"CH","LI"}, c) then "Switzerland"
              else if List.Contains(CEE, c) or [Legal Entity Code] = "NL100" then "CEE"
              else if List.Contains({"ES","PT","GR","IE","BE","NL","GB"}, c) then "International – Europe"
              else if List.Contains({"AR","BR","CL","EC","MX","CO","PE"}, c) then "International – LatAm"
              else "International – Other", type text),
    A4    = Table.AddColumn(A3, "BU Order", each Record.FieldOrDefault(
              [Italy = 1, Germany = 2, France = 3, Austria = 4, Switzerland = 5, CEE = 6,
               #"Europ Assistance" = 7, #"International – Europe" = 8, #"International – LatAm" = 9],
              [BU], 10), Int64.Type)
in
    A4
// Parameter EntityFile (text, full path). Query LocalExceptions: = {"FR158"}

## A6 — AMOUNT measures
Pre  = IF ( HASONEVALUE ( EntityMap[Currency] ) || HASONEVALUE ( EntityMap[Legal Entity Code] ),
            DIVIDE ( CALCULATE ( SUM ( CP_Rows[Pre] ),  CP_Rows[Item] = "<ROW LABEL>" ), 1e6 ) )
Post = IF ( HASONEVALUE ( EntityMap[Currency] ) || HASONEVALUE ( EntityMap[Legal Entity Code] ),
            DIVIDE ( CALCULATE ( SUM ( CP_Rows[Post] ), CP_Rows[Item] = "<ROW LABEL>" ), 1e6 ) )
Delta = IF ( ISBLANK ( [Pre] ) || ISBLANK ( [Post] ), BLANK (),
             VAR d = [Post] - [Pre] RETURN IF ( ABS ( d ) < 0.005, 0, d ) )
Delta % = IF ( ISBLANK ( [Delta] ) || [Pre] = 0, BLANK (), DIVIDE ( [Delta], ABS ( [Pre] ) ) )
Has data = IF ( ABS ( [Pre] ) + ABS ( [Post] ) > 0, 1 )

## A7 — RATIO measures (Solvency ratio)
EOF Pre  = CALCULATE ( SUM ( CP_Rows[Pre] ),  CP_Rows[Item] = "Eligible Own Funds" )
EOF Post = CALCULATE ( SUM ( CP_Rows[Post] ), CP_Rows[Item] = "Eligible Own Funds" )
SCR Pre  = CALCULATE ( SUM ( CP_Rows[Pre] ),  CP_Rows[Item] = "Solvency Capital Requirement" )
SCR Post = CALCULATE ( SUM ( CP_Rows[Post] ), CP_Rows[Item] = "Solvency Capital Requirement" )
SR Pre  = VAR r = IF ( [SCR Pre] > 0,  DIVIDE ( [EOF Pre],  [SCR Pre] ) )
          RETURN IF ( HASONEVALUE ( EntityMap[Legal Entity Code] ) && r < 20, r )
SR Post = VAR r = IF ( [SCR Post] > 0, DIVIDE ( [EOF Post], [SCR Post] ) )
          RETURN IF ( HASONEVALUE ( EntityMap[Legal Entity Code] ) && r < 20, r )
SR Δ p.p. = IF ( NOT ISBLANK ( [SR Pre] ) && NOT ISBLANK ( [SR Post] ), ( [SR Post] - [SR Pre] ) * 100 )

## A8 — status and colours
Status =
VAR r = IF ( [SCR Pre] > 0, DIVIDE ( [EOF Pre], [SCR Pre] ) )   // RATIO only; remove for AMOUNT
RETURN SWITCH ( TRUE (),
    NOT HASONEVALUE ( EntityMap[Legal Entity Code] ), BLANK (),
    r >= 20, "Unit error in CP-Tool",
    ISBLANK ( [SCR Post] ) || [SCR Post] = 0, "POST not filled",  // AMOUNT: use [Post]
    "OK" )
Delta Font Color = SWITCH ( TRUE (), ISBLANK ( [Delta] ), BLANK (),
                   [Delta] > 0, "#1E7B34", [Delta] < 0, "#C00000", "#666666" )
Delta Bg Color   = SWITCH ( TRUE (), ISBLANK ( [Delta] ), BLANK (),
                   [Delta] > 0, "#E6F4EA", [Delta] < 0, "#FDE7E7", BLANK () )

## A9 — fixed row order (calculated COLUMN)
Line =
VAR n = SWITCH ( TRUE (),
          CONTAINSSTRING ( CP_Rows[Item], "<label part 1>" ), 1,
          CONTAINSSTRING ( CP_Rows[Item], "<label part 2>" ), 2,
          9 )
RETURN n & ". " & CP_Rows[Item]

## A10 — comment box (HTML Content)
Comment HTML =
VAR _tbl = FILTER ( ADDCOLUMNS ( SUMMARIZE ( EntityMap, EntityMap[Legal Entity Code], EntityMap[Legal Entity Name] ),
                    "@D", [Delta] ), NOT ISBLANK ( [@D] ) )
VAR _up  = COUNTROWS ( FILTER ( _tbl, [@D] > 0 ) )
VAR _dn  = COUNTROWS ( FILTER ( _tbl, [@D] < 0 ) )
VAR _top = CONCATENATEX ( TOPN ( 3, FILTER ( _tbl, [@D] > 0 ), [@D], DESC ),
             "<li><b>" & EntityMap[Legal Entity Name] & "</b> " & FORMAT ( [@D], "+#,##0.0" ) & "</li>", "", [@D], DESC )
VAR _bot = CONCATENATEX ( TOPN ( 3, FILTER ( _tbl, [@D] < 0 ), [@D], ASC ),
             "<li><b>" & EntityMap[Legal Entity Name] & "</b> " & FORMAT ( [@D], "+#,##0.0;-#,##0.0" ) & "</li>", "", [@D], ASC )
RETURN
"<div style='font-family:Segoe UI;font-size:12px;border-left:5px solid #C5281C;padding:10px;background:#FAFAFA'>"
& "<b style='color:#C5281C'>Key changes</b><br>" & _up & " up · " & _dn & " down"
& "<br><b>Top increases</b><ul>" & _top & "</ul><b>Top decreases</b><ul>" & _bot & "</ul></div>"
// For RATIO replace [Delta] with [SR Δ p.p.].

=== END PROMPT ===


---------------------------------------------------------------------
 TIPS FOR YOU (do not paste into Copilot)
---------------------------------------------------------------------
- If Copilot ignores a requirement, reply: "Your code breaks requirement R4c. Rewrite the full
  query so that it meets R4c."
- If it gives you a fragment, reply: "Give me the full query to paste into Editor avanzato."
- If it gets stuck twice on the same step: "Use APPENDIX A3 and adapt only the parameters."
- Always fill in the ACCEPTANCE TEST VALUES from the Excel files before starting: they are the
  only way to be sure the numbers are right.
- For a new similar task, change only the [PARAMETERS] block. Examples:
    FTC            → sheet "Free Tangible Capital analysis", label "Free Tangible Capital", AMOUNT
    Solvency ratio → sheet "SII - Solvency analysis", labels EOF / SCR / Solvency Ratio (%), RATIO
    LGAAP TCAP     → sheet "LGAAP TCAP analysis", label of the TCAP row, AMOUNT
- Tables with several year columns (e.g. HMS: 2027 / 2028 / 2029) instead of PRE/POST, or with
  the country only in the folder path, are NOT covered as-is. Tell Copilot: "Adapt R4 to read
  all year columns of the table instead of two headers, and take the country from Folder Path."
- Copilot cannot see your files: always send a screenshot of the sheet (headers + rows) and the
  full error message.
=====================================================================
