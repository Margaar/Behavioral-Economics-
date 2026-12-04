(wb as binary, fileName as text) as table =>
let
    Src   = Excel.Workbook(Binary.Buffer(wb), null, true),
    Sh0   = Src{[Item = "SII - Solvency analysis", Kind = "Sheet"]}[Data],
    Sh    = Table.ReplaceErrorValues(Sh0, List.Transform(Table.ColumnNames(Sh0), (c) => {c, null})),
    Raw   = List.Buffer(Table.ToRows(Sh)),
    Low   = (v) => if v is text then Text.Lower(Text.Trim(v)) else null,
    HdrI  = List.First(List.Select(List.Positions(Raw), (i) =>
              List.Contains(List.Transform(Raw{i}, Low), "ancillary own funds details")), null),
    hRow  = if HdrI = null then error "Blocco AOF non trovato" else Raw{HdrI},
    LC    = List.PositionOf(List.Transform(hRow, Low), "ancillary own funds details"),
    Cols  = List.Select(List.Positions(hRow), (c) => let s = Low(hRow{c}) in
              s <> null and (Text.StartsWith(s, "actual") or Text.StartsWith(s, "forecast") or Text.StartsWith(s, "plan"))),
    IsCode = (t as text) => Text.Length(t) = 5
              and List.AllTrue(List.Transform(Text.ToList(Text.Start(t, 2)), each _ >= "A" and _ <= "Z"))
              and List.AllTrue(List.Transform(Text.ToList(Text.End(t, 3)),   each _ >= "0" and _ <= "9")),
    Cands = List.Combine(List.Transform(List.FirstN(Raw, 6), (r) => List.Select(r, each _ is text))),
    Hit   = List.First(List.Select(Cands, each IsCode(Text.Trim(Text.BeforeDelimiter(_, " - ")))), null),
    IFICC = if Hit <> null then Text.Trim(Text.BeforeDelimiter(Hit, " - ")) else fileName,
    Names = {"AOF total", "AOF Tier II", "AOF Tier III"},
    Out   = List.Combine(List.Transform({1, 2, 3}, (k) =>
              List.Transform(Cols, (c) =>
                [IFICC = IFICC, File = fileName, Item = Names{k - 1}, ItemOrder = k,
                 Period = Text.Trim(hRow{c}), Value = Raw{HdrI + k}{c}]))),
    T     = Table.FromRecords(Out),
    Typed = Table.TransformColumnTypes(T, {{"Value", type number}, {"ItemOrder", Int64.Type}})
in
    Typed
