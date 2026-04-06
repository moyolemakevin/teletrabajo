# Queries M Corregidas

Estas queries dejan listas las tres fuentes nuevas para Toyota Matriz.

## 1. Objetivos Toyota Matriz 2026

```powerquery
let
    SiteUrl = "https://autcarloslarrea.sharepoint.com/sites/Asesores_Toyota_Matriz",
    FileName = "Objetivos Toyota Matriz 2026.xlsx",
    EmptyTable =
        #table(
            type table [
                Anio = Int64.Type,
                Mes = text,
                Asesor = text,
                Citas = Int64.Type,
                Pruebas_de_Manejo = number,
                Creditos = number,
                Tomas = number,
                Cotizaciones = number,
                Cierre = number,
                Reservas = number,
                Ventas = Int64.Type,
                Trafico = Int64.Type,
                Dispositivos = number,
                Agencia = text,
                Marca = text
            ],
            {}
        ),
    Origen = SharePoint.Files(SiteUrl, [ApiVersion = 15]),
    Archivo = Table.SelectRows(Origen, each [Name] = FileName and [Attributes]?[Hidden]? <> true),
    Contenido = try Archivo{0}[Content] otherwise null,
    Libro = if Contenido = null then null else Excel.Workbook(Contenido, null, true),
    Hoja = if Libro = null then null else try Table.SelectRows(Libro, each [Kind] = "Sheet" and Text.StartsWith(Text.From([Item]), "2026")){0}[Data] otherwise null,
    FilasNoVacias = if Hoja = null then null else Table.SelectRows(Hoja, each List.NonNullCount(List.Select(Record.FieldValues(_), each _ <> "")) > 0),
    Encabezados = if FilasNoVacias = null then null else Table.PromoteHeaders(FilasNoVacias, [PromoteAllScalars = true]),
    Renombradas =
        if Encabezados = null then
            null
        else
            Table.RenameColumns(
                Encabezados,
                {
                    {"Año", "Anio"},
                    {"Mes ", "Mes"},
                    {"Pruebas de Manejo", "Pruebas_de_Manejo"},
                    {"Créditos", "Creditos"},
                    {"Cierres", "Cierre"},
                    {"Tráfico", "Trafico"}
                },
                MissingField.Ignore
            ),
    Tipadas =
        if Renombradas = null then
            EmptyTable
        else
            Table.TransformColumnTypes(
                Renombradas,
                {
                    {"Anio", Int64.Type},
                    {"Mes", type text},
                    {"Asesor", type text},
                    {"Citas", Int64.Type},
                    {"Pruebas_de_Manejo", type number},
                    {"Creditos", type number},
                    {"Tomas", type number},
                    {"Cotizaciones", type number},
                    {"Cierre", type number},
                    {"Reservas", type number},
                    {"Ventas", Int64.Type},
                    {"Trafico", Int64.Type},
                    {"Dispositivos", type number}
                },
                "es-EC"
            ),
    Filtradas = Table.SelectRows(Tipadas, each [Asesor] <> null and Text.Trim([Asesor]) <> ""),
    ConAgencia = Table.AddColumn(Filtradas, "Agencia", each "MATRIZ", type text),
    ConMarca = Table.AddColumn(ConAgencia, "Marca", each "TOYOTA", type text),
    SeleccionFinal =
        Table.SelectColumns(
            ConMarca,
            {
                "Anio",
                "Mes",
                "Asesor",
                "Citas",
                "Pruebas_de_Manejo",
                "Creditos",
                "Tomas",
                "Cotizaciones",
                "Cierre",
                "Reservas",
                "Ventas",
                "Trafico",
                "Dispositivos",
                "Agencia",
                "Marca"
            },
            MissingField.Ignore
        )
in
    SeleccionFinal
```

## 2. NUEVO REGISTRO DE CITAS TOYOTA

```powerquery
let
    SiteUrl = "https://autcarloslarrea.sharepoint.com/sites/Asesores_Toyota_Matriz",
    FileName = "NUEVO REGISTRO DE CITAS TOYOTA.xlsx",
    EmptyTable =
        #table(
            type table [
                SEMANA = text,
                ASESOR = text,
                CLIENTE = text,
                CEDULA = text,
                TELEFONO = text,
                FECHA_CITA = date,
                HORA_CITA = time,
                VEHICULO_DE_INTERES = text,
                FORMA_CLIENTE = text,
                ESTADO_DE_CITA = text,
                CITA_EFECTIVA = text,
                NEGOCIO_EFECTIVO = text,
                COMENTARIO_ASESOR = text,
                Mes = text,
                Agencia = text,
                Marca = text
            ],
            {}
        ),
    Origen = SharePoint.Files(SiteUrl, [ApiVersion = 15]),
    Archivo = Table.SelectRows(Origen, each [Name] = FileName and [Attributes]?[Hidden]? <> true),
    Contenido = try Archivo{0}[Content] otherwise null,
    Libro = if Contenido = null then null else Excel.Workbook(Contenido, null, true),
    Hojas =
        if Libro = null then
            #table(type table [Name = text, Data = table, Item = text, Kind = text, Hidden = logical], {})
        else
            Table.SelectRows(
                Libro,
                each [Kind] = "Sheet"
                    and ([Hidden] <> true)
                    and Text.Upper(Text.Trim([Item])) <> "AUX"
            ),
    Procesadas =
        Table.AddColumn(
            Hojas,
            "Tabla",
            each
                let
                    MesHoja = Text.Proper(Text.Trim([Item])),
                    Data0 = [Data],
                    FilasNoVacias = Table.SelectRows(Data0, each List.NonNullCount(List.Select(Record.FieldValues(_), each _ <> "")) > 0),
                    ColsNoVacias = List.Select(Table.ColumnNames(FilasNoVacias), each List.NonNullCount(List.Select(Table.Column(FilasNoVacias, _), each _ <> "")) > 0),
                    SoloUtiles = if List.Count(ColsNoVacias) = 0 then EmptyTable else Table.SelectColumns(FilasNoVacias, ColsNoVacias, MissingField.Ignore),
                    Encabezados = if Value.Is(SoloUtiles, type table) and Table.ColumnCount(SoloUtiles) > 0 then Table.PromoteHeaders(SoloUtiles, [PromoteAllScalars = true]) else EmptyTable,
                    NombresLimpios =
                        if Value.Is(Encabezados, type table) then
                            Table.TransformColumnNames(
                                Encabezados,
                                each
                                    Text.Replace(
                                        Text.Replace(
                                            Text.Replace(
                                                Text.Replace(Text.Trim(Text.Clean(_)), " ", "_"),
                                                "Á", "A"
                                            ),
                                            "É", "E"
                                        ),
                                        "Í", "I"
                                    )
                            )
                        else
                            EmptyTable,
                    Renombradas =
                        Table.RenameColumns(
                            NombresLimpios,
                            {
                                {"FECHA_CITA", "FECHA_CITA"},
                                {"HORA_DE_CITA", "HORA_CITA"},
                                {"VEHICULO_DE_INTERES", "VEHICULO_DE_INTERES"},
                                {"FORMA_CLIENTE", "FORMA_CLIENTE"},
                                {"ESTADO_DE_CITA", "ESTADO_DE_CITA"},
                                {"CITA_EFECTIVA", "CITA_EFECTIVA"},
                                {"NEGOCIO_EFECTIVO", "NEGOCIO_EFECTIVO"},
                                {"COMENTARIO_ASESOR", "COMENTARIO_ASESOR"}
                            },
                            MissingField.Ignore
                        ),
                    FilasDatos = Table.SelectRows(Renombradas, each List.NonNullCount(List.Select(Record.FieldValues(_), each _ <> "")) > 0),
                    ConMes = Table.AddColumn(FilasDatos, "Mes", each MesHoja, type text),
                    ConAgencia = Table.AddColumn(ConMes, "Agencia", each "MATRIZ", type text),
                    ConMarca = Table.AddColumn(ConAgencia, "Marca", each "TOYOTA", type text)
                in
                    ConMarca,
            type table
        ),
    Combinada =
        if Table.RowCount(Procesadas) = 0 then
            EmptyTable
        else
            Table.Combine(Procesadas[Tabla]),
    Tipadas =
        Table.TransformColumnTypes(
            Combinada,
            {
                {"SEMANA", type text},
                {"ASESOR", type text},
                {"CLIENTE", type text},
                {"CEDULA", type text},
                {"TELEFONO", type text},
                {"FECHA_CITA", type date},
                {"HORA_CITA", type time},
                {"VEHICULO_DE_INTERES", type text},
                {"FORMA_CLIENTE", type text},
                {"ESTADO_DE_CITA", type text},
                {"CITA_EFECTIVA", type text},
                {"NEGOCIO_EFECTIVO", type text},
                {"COMENTARIO_ASESOR", type text},
                {"Mes", type text},
                {"Agencia", type text},
                {"Marca", type text}
            },
            "es-EC"
        ),
    Filtradas = Table.SelectRows(Tipadas, each [ASESOR] <> null and Text.Trim([ASESOR]) <> "")
in
    Filtradas
```

## 3. trafico toyota matriz

```powerquery
let
    SiteUrl = "https://autcarloslarrea.sharepoint.com/sites/Asesores_Toyota_Matriz",
    FileName = "trafico toyota matriz .xlsx",
    EmptyTable =
        #table(
            type table [
                FECHA_CITA = date,
                HORA_CITA = time,
                CEDULA = text,
                APELLIDOS = text,
                NOMBRES = text,
                TELEFONO = text,
                ASESOR = text,
                MODELO = text,
                Cita_CDN = text,
                Cita_Recuperacion = text,
                Trafico_Organico = text,
                OBSERVACION = text,
                Mes = text,
                Agencia = text,
                Marca = text
            ],
            {}
        ),
    Origen = SharePoint.Files(SiteUrl, [ApiVersion = 15]),
    Archivo = Table.SelectRows(Origen, each [Name] = FileName and [Attributes]?[Hidden]? <> true),
    Contenido = try Archivo{0}[Content] otherwise null,
    Libro = if Contenido = null then null else Excel.Workbook(Contenido, null, true),
    Hojas =
        if Libro = null then
            #table(type table [Name = text, Data = table, Item = text, Kind = text, Hidden = logical], {})
        else
            Table.SelectRows(
                Libro,
                each [Kind] = "Sheet"
                    and ([Hidden] <> true)
                    and Text.Upper(Text.Trim([Item])) <> "AUX"
            ),
    Procesadas =
        Table.AddColumn(
            Hojas,
            "Tabla",
            each
                let
                    MesHoja = Text.Proper(Text.Trim([Item])),
                    Data0 = [Data],
                    FilasNoVacias = Table.SelectRows(Data0, each List.NonNullCount(List.Select(Record.FieldValues(_), each _ <> "")) > 0),
                    ColsNoVacias = List.Select(Table.ColumnNames(FilasNoVacias), each List.NonNullCount(List.Select(Table.Column(FilasNoVacias, _), each _ <> "")) > 0),
                    SoloUtiles = if List.Count(ColsNoVacias) = 0 then EmptyTable else Table.SelectColumns(FilasNoVacias, ColsNoVacias, MissingField.Ignore),
                    Encabezados = if Value.Is(SoloUtiles, type table) and Table.ColumnCount(SoloUtiles) > 0 then Table.PromoteHeaders(SoloUtiles, [PromoteAllScalars = true]) else EmptyTable,
                    NombresLimpios =
                        if Value.Is(Encabezados, type table) then
                            Table.TransformColumnNames(
                                Encabezados,
                                each
                                    Text.Replace(
                                        Text.Replace(
                                            Text.Replace(
                                                Text.Replace(
                                                    Text.Replace(Text.Trim(Text.Clean(_)), " ", "_"),
                                                    "Á", "A"
                                                ),
                                                "É", "E"
                                            ),
                                            "Í", "I"
                                        ),
                                        "Ó", "O"
                                    )
                            )
                        else
                            EmptyTable,
                    Renombradas =
                        Table.RenameColumns(
                            NombresLimpios,
                            {
                                {"FECHA_CITA", "FECHA_CITA"},
                                {"HORA_DE_CITA", "HORA_CITA"},
                                {"Cita_CDN", "Cita_CDN"},
                                {"Cita_Recuperación", "Cita_Recuperacion"},
                                {"Trafico_Organico", "Trafico_Organico"},
                                {"OBSERVACION_", "OBSERVACION"}
                            },
                            MissingField.Ignore
                        ),
                    FilasDatos = Table.SelectRows(Renombradas, each List.NonNullCount(List.Select(Record.FieldValues(_), each _ <> "")) > 0),
                    ConMes = Table.AddColumn(FilasDatos, "Mes", each MesHoja, type text),
                    ConAgencia = Table.AddColumn(ConMes, "Agencia", each "MATRIZ", type text),
                    ConMarca = Table.AddColumn(ConAgencia, "Marca", each "TOYOTA", type text)
                in
                    ConMarca,
            type table
        ),
    Combinada =
        if Table.RowCount(Procesadas) = 0 then
            EmptyTable
        else
            Table.Combine(Procesadas[Tabla]),
    Tipadas =
        Table.TransformColumnTypes(
            Combinada,
            {
                {"FECHA_CITA", type date},
                {"HORA_CITA", type time},
                {"CEDULA", type text},
                {"APELLIDOS", type text},
                {"NOMBRES", type text},
                {"TELEFONO", type text},
                {"ASESOR", type text},
                {"MODELO", type text},
                {"Cita_CDN", type text},
                {"Cita_Recuperacion", type text},
                {"Trafico_Organico", type text},
                {"OBSERVACION", type text},
                {"Mes", type text},
                {"Agencia", type text},
                {"Marca", type text}
            },
            "es-EC"
        ),
    Filtradas = Table.SelectRows(Tipadas, each [ASESOR] <> null and Text.Trim([ASESOR]) <> "")
in
    Filtradas
```

## Relaciones recomendadas despues de corregir queries

- `Objetivos[Asesor] -> d_Vendedor[VENDEDOR]`
- `Objetivos[Agencia] -> d_Agencia[AGENCIA]`
- `Objetivos[Marca] -> d_Marca[LINEA DE NEGOCIO]`
- `Citas[ASESOR] -> d_Vendedor[VENDEDOR]`
- `Citas[FECHA_CITA] -> d_Calendario[FECHA]`
- `Citas[Agencia] -> d_Agencia[AGENCIA]`
- `Citas[Marca] -> d_Marca[LINEA DE NEGOCIO]`
- `Trafico[ASESOR] -> d_Vendedor[VENDEDOR]`
- `Trafico[FECHA_CITA] -> d_Calendario[FECHA]`
- `Trafico[Agencia] -> d_Agencia[AGENCIA]`
- `Trafico[Marca] -> d_Marca[LINEA DE NEGOCIO]`

## Nota importante

Para `Objetivos`, lo ideal no es relacionar solo `Mes` con `Name Month Short`. Lo correcto es crear una llave de periodo tipo `YYYY-MM` tanto en `d_Calendario` como en la tabla de objetivos.
