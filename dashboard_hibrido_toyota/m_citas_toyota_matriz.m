let
    SiteUrl = "https://autcarloslarrea.sharepoint.com/sites/Asesores_Toyota_Matriz",
    FileName = "NUEVO REGISTRO DE CITAS TOYOTA.xlsx",
    EmptyTable =
        #table(
            type table [
                Semana = text,
                Asesor = text,
                Cliente = text,
                Cedula = text,
                Telefono = text,
                FechaCita = date,
                HoraCita = text,
                VehiculoInteres = text,
                FormaCliente = text,
                EstadoCita = text,
                CitaEfectiva = text,
                NegocioEfectivo = text,
                ComentarioAsesor = text,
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
                    Selected = Table.SelectColumns(NormalizedHeaders, {"SEMANA", "ASESOR", "CLIENTE", "CEDULA", "TELEFONO", "FECHA CITA", "HORA DE CITA", "VEHICULO DE INTERES", "FORMA CLIENTE", "ESTADO DE CITA", "CITA EFECTIVA", "NEGOCIO EFECTIVO", "COMENTARIO ASESOR"}, MissingField.UseNull),
                    Renamed = Table.RenameColumns(Selected, {{"FECHA CITA", "FechaCita"}, {"HORA DE CITA", "HoraCita"}, {"VEHICULO DE INTERES", "VehiculoInteres"}, {"FORMA CLIENTE", "FormaCliente"}, {"ESTADO DE CITA", "EstadoCita"}, {"CITA EFECTIVA", "CitaEfectiva"}, {"NEGOCIO EFECTIVO", "NegocioEfectivo"}, {"COMENTARIO ASESOR", "ComentarioAsesor"}, {"SEMANA", "Semana"}, {"ASESOR", "Asesor"}, {"CLIENTE", "Cliente"}, {"CEDULA", "Cedula"}, {"TELEFONO", "Telefono"}}, MissingField.Ignore),
                    AsText = Table.TransformColumns(Renamed, {{"Semana", each if _ = null then null else Text.From(_), type text}, {"Asesor", each if _ = null then null else Text.Upper(Text.Trim(Text.From(_))), type text}, {"Cliente", each if _ = null then null else Text.From(_), type text}, {"Cedula", each if _ = null then null else Text.From(_), type text}, {"Telefono", each if _ = null then null else Text.From(_), type text}, {"HoraCita", each FormatHour(_), type text}, {"VehiculoInteres", each if _ = null then null else Text.From(_), type text}, {"FormaCliente", each if _ = null then null else Text.From(_), type text}, {"EstadoCita", each if _ = null then null else Text.From(_), type text}, {"CitaEfectiva", each if _ = null then null else Text.From(_), type text}, {"NegocioEfectivo", each if _ = null then null else Text.From(_), type text}, {"ComentarioAsesor", each if _ = null then null else Text.From(_), type text}}),
                    Typed = Table.TransformColumns(AsText, {{"FechaCita", each try Date.From(_) otherwise null, type date}}),
                    WithMonth = Table.AddColumn(Typed, "MesHoja", each MonthName, type text),
                    WithAgency = Table.AddColumn(WithMonth, "Agencia", each "MATRIZ", type text),
                    WithBrand = Table.AddColumn(WithAgency, "Marca", each "TOYOTA", type text),
                    WithContactFlag =
                        Table.AddColumn(
                            WithBrand,
                            "TieneContacto",
                            each
                                let
                                    cliente = if [Cliente] = null then "" else Text.Trim(Text.From([Cliente])),
                                    cedula = if [Cedula] = null then "" else Text.Trim(Text.From([Cedula])),
                                    telefono = if [Telefono] = null then "" else Text.Trim(Text.From([Telefono]))
                                in
                                    cliente <> "" or cedula <> "" or telefono <> "",
                            type logical
                        ),
                    Filtered =
                        Table.SelectRows(
                            WithContactFlag,
                            each [Asesor] <> null and [Asesor] <> "" and [FechaCita] <> null and [TieneContacto] = true
                        ),
                    Final = Table.RemoveColumns(Filtered, {"TieneContacto"}, MissingField.Ignore)
                in
                    Final,
            type table
        ),
    Combined = if Table.RowCount(Processed) = 0 then EmptyTable else Table.Combine(Processed[Tabla]),
    DistinctRows =
        Table.Distinct(
            Combined,
            {"Asesor", "FechaCita", "HoraCita", "Cliente", "Cedula", "Telefono", "VehiculoInteres"}
        )
in
    DistinctRows
