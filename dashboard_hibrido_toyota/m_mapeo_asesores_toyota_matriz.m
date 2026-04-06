let
    NormalizeText = (txt as nullable text) as nullable text =>
        let
            t0 = if txt = null then null else Text.Upper(Text.Trim(Text.From(txt))),
            t1 = if t0 = null then null else Text.Replace(t0, Character.FromNumber(160), " "),
            replacements = {
                {Character.FromNumber(193), "A"},
                {Character.FromNumber(201), "E"},
                {Character.FromNumber(205), "I"},
                {Character.FromNumber(211), "O"},
                {Character.FromNumber(218), "U"},
                {Character.FromNumber(192), "A"},
                {Character.FromNumber(200), "E"},
                {Character.FromNumber(204), "I"},
                {Character.FromNumber(210), "O"},
                {Character.FromNumber(217), "U"},
                {Character.FromNumber(196), "A"},
                {Character.FromNumber(203), "E"},
                {Character.FromNumber(207), "I"},
                {Character.FromNumber(214), "O"},
                {Character.FromNumber(220), "U"},
                {Character.FromNumber(209), "N"},
                {".", " "},
                {",", " "},
                {";", " "},
                {":", " "},
                {"-", " "},
                {"_", " "},
                {"/", " "},
                {"(", " "},
                {")", " "},
                {"'", " "}
            },
            t2 = List.Accumulate(replacements, t1, (state, pair) => if state = null then null else Text.Replace(state, pair{0}, pair{1})),
            parts = if t2 = null then {} else List.Select(Text.SplitAny(t2, " "), each _ <> ""),
            result = if List.Count(parts) = 0 then null else Text.Combine(parts, " ")
        in
            result,
    Source =
        #table(
            type table [Alias = text, Canonico = text],
            {
                {"GEOVANNY SANCHEZ", "GEOVANY SANCHEZ"},
                {"VANESSA SOLIS", "VANESA SOLIS"},
                {"MARIO FERNANDO ORTIZ PAREDES", "MARIO FERNANDO ORTIZ PARE"}
            }
        ),
    Clean =
        Table.TransformColumns(
            Source,
            {
                {"Alias", each if _ = null then null else Text.Trim(Text.From(_)), type text},
                {"Canonico", each if _ = null then null else Text.Trim(Text.From(_)), type text}
            }
        ),
    Filtered = Table.SelectRows(Clean, each [Alias] <> null and [Alias] <> "" and [Canonico] <> null and [Canonico] <> ""),
    WithAliasKey = Table.AddColumn(Filtered, "AliasKey", each NormalizeText([Alias]), type text),
    WithCanonicoKey = Table.AddColumn(WithAliasKey, "CanonicoKey", each NormalizeText([Canonico]), type text),
    Deduped = Table.Distinct(WithCanonicoKey, {"AliasKey"})
in
    Deduped
