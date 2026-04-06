let
    SiteUrl = "https://autcarloslarrea.sharepoint.com/sites/Asesores_Toyota_Matriz",
    FileName = "Objetivos Toyota Matriz 2026.xlsx",
    MonthNumber = (m as nullable text) as nullable number =>
        let
            t = if m = null then null else Text.Lower(Text.Trim(Text.From(m))),
            result =
                if t = null or t = "" then null
                else if List.Contains({"ene","enero"}, t) then 1
                else if List.Contains({"feb","febrero"}, t) then 2
                else if List.Contains({"mar","marzo"}, t) then 3
                else if List.Contains({"abr","abril"}, t) then 4
                else if List.Contains({"may","mayo"}, t) then 5
                else if List.Contains({"jun","junio"}, t) then 6
                else if List.Contains({"jul","julio"}, t) then 7
                else if List.Contains({"ago","agosto"}, t) then 8
                else if List.Contains({"sep","septiembre","set","setiembre"}, t) then 9
                else if List.Contains({"oct","octubre"}, t) then 10
                else if List.Contains({"nov","noviembre"}, t) then 11
                else if List.Contains({"dic","diciembre"}, t) then 12
                else null
        in
            result,
    ToNumber = (v as any) as nullable number =>
        let
            result =
                if v = null then
                    null
                else if Value.Is(v, type number) then
                    Number.From(v)
                else
                    let
                        t = Text.Trim(Text.From(v)),
                        parsed =
                            if t = "" then
                                null
                            else if Text.EndsWith(t, "%") then
                                let
                                    p = Text.BeforeDelimiter(t, "%")
                                in
                                    try Number.FromText(p, "es-EC") / 100 otherwise try Number.FromText(p, "en-US") / 100 otherwise null
                            else
                                try Number.FromText(t, "es-EC") otherwise try Number.FromText(t, "en-US") otherwise null
                    in
                        parsed
        in
            result,
    EmptyTable =
        #table(
            type table [
                Anio = Int64.Type,
                Mes = text,
                MesNumero = Int64.Type,
                Asesor = text,
                Citas = number,
                PruebasManejo = number,
                Creditos = number,
                Tomas = number,
                Cotizaciones = number,
                Cierre = number,
                Reservas = number,
                Ventas = number,
                Trafico = number,
                Dispositivos = number,
                PeriodoFecha = date,
                Agencia = text,
                Marca = text
            ],
            {}
        ),
    Source = SharePoint.Files(SiteUrl, [ApiVersion = 15]),
    FileRows = Table.SelectRows(Source, each [Name] = FileName and [Attributes]?[Hidden]? <> true),
    Content = try FileRows{0}[Content] otherwise null,
    Workbook = if Content = null then null else Excel.Workbook(Content, null, true),
    Sheets =
        if Workbook = null then
            #table(type table [Data = table, Item = text, Kind = text, Hidden = logical], {})
        else
            Table.SelectRows(Workbook, each [Kind] = "Sheet" and [Hidden] <> true),
    Raw = if Table.RowCount(Sheets) = 0 then EmptyTable else Sheets{0}[Data],
    NonEmptyRows =
        if Value.Is(Raw, type table) then
            Table.SelectRows(Raw, each List.NonNullCount(List.Select(Record.FieldValues(_), each _ <> null and _ <> "")) > 0)
        else
            EmptyTable,
    Headers =
        if Value.Is(NonEmptyRows, type table) and Table.ColumnCount(NonEmptyRows) > 0 then
            Table.PromoteHeaders(NonEmptyRows, [PromoteAllScalars = true])
        else
            EmptyTable,
    HeaderNames = if Value.Is(Headers, type table) then Table.ColumnNames(Headers) else {},
    Renamed =
        if List.Count(HeaderNames) >= 13 then
            Table.RenameColumns(
                Headers,
                {
                    {HeaderNames{0}, "Anio"},
                    {HeaderNames{1}, "Mes"},
                    {HeaderNames{2}, "Asesor"},
                    {HeaderNames{3}, "Trafico"},
                    {HeaderNames{4}, "Citas"},
                    {HeaderNames{5}, "PruebasManejo"},
                    {HeaderNames{6}, "Creditos"},
                    {HeaderNames{7}, "Tomas"},
                    {HeaderNames{8}, "Cotizaciones"},
                    {HeaderNames{9}, "Cierre"},
                    {HeaderNames{10}, "Reservas"},
                    {HeaderNames{11}, "Ventas"},
                    {HeaderNames{12}, "Dispositivos"}
                },
                MissingField.Ignore
            )
        else
            Headers,
    Selected = Table.SelectColumns(Renamed, {"Anio", "Mes", "Asesor", "Citas", "PruebasManejo", "Creditos", "Tomas", "Cotizaciones", "Cierre", "Reservas", "Ventas", "Trafico", "Dispositivos"}, MissingField.UseNull),
    CleanText = Table.TransformColumns(Selected, {{"Mes", each if _ = null then null else Text.Proper(Text.Lower(Text.Trim(Text.From(_)))), type text}, {"Asesor", each if _ = null then null else Text.Upper(Text.Trim(Text.From(_))), type text}}),
    Parsed = Table.TransformColumns(CleanText, {{"Anio", each try Int64.From(_) otherwise null, Int64.Type}, {"Citas", each ToNumber(_), type number}, {"PruebasManejo", each ToNumber(_), type number}, {"Creditos", each ToNumber(_), type number}, {"Tomas", each ToNumber(_), type number}, {"Cotizaciones", each ToNumber(_), type number}, {"Cierre", each ToNumber(_), type number}, {"Reservas", each ToNumber(_), type number}, {"Ventas", each ToNumber(_), type number}, {"Trafico", each ToNumber(_), type number}, {"Dispositivos", each ToNumber(_), type number}}),
    WithMonth = Table.AddColumn(Parsed, "MesNumero", each MonthNumber([Mes]), Int64.Type),
    WithPeriod = Table.AddColumn(WithMonth, "PeriodoFecha", each if [Anio] <> null and [MesNumero] <> null then #date([Anio], [MesNumero], 1) else null, type date),
    WithAgency = Table.AddColumn(WithPeriod, "Agencia", each "MATRIZ", type text),
    WithBrand = Table.AddColumn(WithAgency, "Marca", each "TOYOTA", type text),
    Filtered = Table.SelectRows(WithBrand, each [Asesor] <> null and [Asesor] <> "" and [PeriodoFecha] <> null)
in
    Filtered
