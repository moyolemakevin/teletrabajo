let
    SiteUrl = "https://autcarloslarrea.sharepoint.com/sites/Asesores_Toyota_Matriz",
    FileName = "trafico toyota matriz .xlsx",
    EmptyTable =
        #table(
            type table [
                FechaCita = date,
                HoraCita = text,
                Cedula = text,
                Apellidos = text,
                Nombres = text,
                Telefono = text,
                Asesor = text,
                Modelo = text,
                CitaCDN = text,
                CitaRecuperacion = text,
                TraficoOrganico = text,
                Observacion = text,
                MesHoja = text,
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
            Table.SelectRows(Workbook, each [Kind] = "Sheet" and [Hidden] <> true and Text.Upper(Text.Trim([Item])) <> "AUX"),
    Processed =
        Table.AddColumn(
            Sheets,
            "Tabla",
            each
                let
                    MonthName = Text.Proper(Text.Lower(Text.Trim([Item]))),
                    Raw = [Data],
                    NonEmptyRows = Table.SelectRows(Raw, each List.NonNullCount(List.Select(Record.FieldValues(_), each _ <> null and _ <> "")) > 0),
                    UsefulColumns = List.Select(Table.ColumnNames(NonEmptyRows), each List.NonNullCount(List.Select(Table.Column(NonEmptyRows, _), each _ <> null and _ <> "")) > 0),
                    Trimmed = if List.Count(UsefulColumns) = 0 then EmptyTable else Table.SelectColumns(NonEmptyRows, UsefulColumns, MissingField.Ignore),
                    Headers = if Value.Is(Trimmed, type table) and Table.ColumnCount(Trimmed) > 0 then Table.PromoteHeaders(Trimmed, [PromoteAllScalars = true]) else EmptyTable,
                    NormalizeHeader = (h as text) as text =>
                        let
                            t0 = Text.Upper(Text.Trim(Text.From(h))),
                            t1 = Text.Replace(Text.Replace(Text.Replace(Text.Replace(Text.Replace(t0, "Á", "A"), "É", "E"), "Í", "I"), "Ó", "O"), "Ú", "U"),
                            t2 = Text.Replace(Text.Replace(Text.Replace(Text.Replace(Text.Replace(t1, "Ã¡", "A"), "Ã©", "E"), "Ã­", "I"), "Ã³", "O"), "Ãº", "U"),
                            t3 = Text.Replace(Text.Replace(Text.Replace(t2, "Ñ", "N"), "Ã±", "N"), "Â", ""),
                            t4 = Text.Replace(t3, "  ", " ")
                        in
                            t4,
                    FormatHour = (v as any) as nullable text =>
                        if v = null then
                            null
                        else
                            let
                                parsedTime = try Time.From(v) otherwise null
                            in
                                if parsedTime <> null then Time.ToText(parsedTime, "HH:mm") else Text.Trim(Text.From(v)),
                    NormalizedHeaders = Table.TransformColumnNames(Headers, each NormalizeHeader(_)),
                    Selected = Table.SelectColumns(NormalizedHeaders, {"FECHA CITA", "HORA DE CITA", "CEDULA", "APELLIDOS", "NOMBRES", "TELEFONO", "ASESOR", "MODELO", "CITA CDN", "CITA RECUPERACION", "TRAFICO ORGANICO", "OBSERVACION"}, MissingField.UseNull),
                    Renamed = Table.RenameColumns(Selected, {{"FECHA CITA", "FechaCita"}, {"HORA DE CITA", "HoraCita"}, {"CEDULA", "Cedula"}, {"APELLIDOS", "Apellidos"}, {"NOMBRES", "Nombres"}, {"TELEFONO", "Telefono"}, {"ASESOR", "Asesor"}, {"MODELO", "Modelo"}, {"CITA CDN", "CitaCDN"}, {"CITA RECUPERACION", "CitaRecuperacion"}, {"TRAFICO ORGANICO", "TraficoOrganico"}, {"OBSERVACION", "Observacion"}}, MissingField.Ignore),
                    AsText = Table.TransformColumns(Renamed, {{"HoraCita", each FormatHour(_), type text}, {"Cedula", each if _ = null then null else Text.From(_), type text}, {"Apellidos", each if _ = null then null else Text.From(_), type text}, {"Nombres", each if _ = null then null else Text.From(_), type text}, {"Telefono", each if _ = null then null else Text.From(_), type text}, {"Asesor", each if _ = null then null else Text.Upper(Text.Trim(Text.From(_))), type text}, {"Modelo", each if _ = null then null else Text.From(_), type text}, {"CitaCDN", each if _ = null then null else Text.From(_), type text}, {"CitaRecuperacion", each if _ = null then null else Text.From(_), type text}, {"TraficoOrganico", each if _ = null then null else Text.From(_), type text}, {"Observacion", each if _ = null then null else Text.From(_), type text}}),
                    Typed = Table.TransformColumns(AsText, {{"FechaCita", each try Date.From(_) otherwise null, type date}}),
                    WithMonth = Table.AddColumn(Typed, "MesHoja", each MonthName, type text),
                    WithAgency = Table.AddColumn(WithMonth, "Agencia", each "MATRIZ", type text),
                    WithBrand = Table.AddColumn(WithAgency, "Marca", each "TOYOTA", type text),
                    Filtered = Table.SelectRows(WithBrand, each [Asesor] <> null and [Asesor] <> "" and [FechaCita] <> null)
                in
                    Filtered,
            type table
        ),
    Combined = if Table.RowCount(Processed) = 0 then EmptyTable else Table.Combine(Processed[Tabla]),
    DistinctRows =
        Table.Distinct(
            Combined,
            {"Asesor", "FechaCita", "HoraCita", "Cedula", "Telefono", "Apellidos", "Nombres", "Modelo"}
        )
in
    DistinctRows
