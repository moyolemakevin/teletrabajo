$ErrorActionPreference = 'Stop'

# OBSOLETO:
# Este script corresponde a la version intermedia con tablas SP_*.
# No volver a usarlo sobre el modelo actual.
# El script vigente es: restaurar_dashboard_toyota_matriz_actual.ps1

[void][System.Reflection.Assembly]::LoadFrom('C:\Program Files\Microsoft Power BI Desktop\bin\Microsoft.AnalysisServices.Server.Core.dll')
[void][System.Reflection.Assembly]::LoadFrom('C:\Program Files\Microsoft Power BI Desktop\bin\Microsoft.AnalysisServices.Server.Tabular.dll')

$serverName = 'localhost:65001'
$databaseName = '171d0a72-435a-4801-abc3-c896b76db1c9'
$dataTableName = 'DAX MEDIDAS'

$customTableNames = @(
    'SP_CITAS_TOYOTA_MATRIZ',
    'SP_TRAFICO_TOYOTA_MATRIZ',
    'SP_OBJETIVOS_TOYOTA_MATRIZ'
)

$customMeasureDefs = @(
    @{ Name = 'TM_CITAS_REAL_SP'; Expression = 'COUNTROWS ( SP_CITAS_TOYOTA_MATRIZ )'; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_TRAFICO_REAL_SP'; Expression = 'COUNTROWS ( SP_TRAFICO_TOYOTA_MATRIZ )'; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_CITAS_SP'; Expression = 'VAR _n = COUNT ( SP_OBJETIVOS_TOYOTA_MATRIZ[Citas] ) VAR _s = SUM ( SP_OBJETIVOS_TOYOTA_MATRIZ[Citas] ) RETURN IF ( _n = 0, BLANK (), _s )'; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_PRUEBAS_SP'; Expression = 'VAR _n = COUNT ( SP_OBJETIVOS_TOYOTA_MATRIZ[PruebasManejo] ) VAR _s = SUM ( SP_OBJETIVOS_TOYOTA_MATRIZ[PruebasManejo] ) RETURN IF ( _n = 0, BLANK (), _s )'; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_CREDITOS_SP'; Expression = 'VAR _n = COUNT ( SP_OBJETIVOS_TOYOTA_MATRIZ[Creditos] ) VAR _s = SUM ( SP_OBJETIVOS_TOYOTA_MATRIZ[Creditos] ) RETURN IF ( _n = 0, BLANK (), _s )'; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_TOMAS_SP'; Expression = 'VAR _n = COUNT ( SP_OBJETIVOS_TOYOTA_MATRIZ[Tomas] ) VAR _s = SUM ( SP_OBJETIVOS_TOYOTA_MATRIZ[Tomas] ) RETURN IF ( _n = 0, BLANK (), _s )'; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_COTIZACIONES_SP'; Expression = 'VAR _n = COUNT ( SP_OBJETIVOS_TOYOTA_MATRIZ[Cotizaciones] ) VAR _s = SUM ( SP_OBJETIVOS_TOYOTA_MATRIZ[Cotizaciones] ) RETURN IF ( _n = 0, BLANK (), _s )'; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_CIERRE_SP'; Expression = 'VAR _n = COUNT ( SP_OBJETIVOS_TOYOTA_MATRIZ[Cierre] ) VAR _a = AVERAGE ( SP_OBJETIVOS_TOYOTA_MATRIZ[Cierre] ) VAR _v = IF ( _n = 0, BLANK (), _a ) RETURN IF ( ISBLANK ( _v ), BLANK (), IF ( _v > 1, DIVIDE ( _v, 100 ), _v ) )'; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_RESERVAS_SP'; Expression = 'VAR _n = COUNT ( SP_OBJETIVOS_TOYOTA_MATRIZ[Reservas] ) VAR _s = SUM ( SP_OBJETIVOS_TOYOTA_MATRIZ[Reservas] ) RETURN IF ( _n = 0, BLANK (), _s )'; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_VENTAS_SP'; Expression = 'VAR _n = COUNT ( SP_OBJETIVOS_TOYOTA_MATRIZ[Ventas] ) VAR _s = SUM ( SP_OBJETIVOS_TOYOTA_MATRIZ[Ventas] ) RETURN IF ( _n = 0, BLANK (), _s )'; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_TRAFICO_SP'; Expression = 'VAR _n = COUNT ( SP_OBJETIVOS_TOYOTA_MATRIZ[Trafico] ) VAR _s = SUM ( SP_OBJETIVOS_TOYOTA_MATRIZ[Trafico] ) RETURN IF ( _n = 0, BLANK (), _s )'; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_DISPOSITIVOS_SP'; Expression = 'VAR _n = COUNT ( SP_OBJETIVOS_TOYOTA_MATRIZ[Dispositivos] ) VAR _s = SUM ( SP_OBJETIVOS_TOYOTA_MATRIZ[Dispositivos] ) RETURN IF ( _n = 0, BLANK (), _s )'; Folder = 'Toyota Dashboard SP' }
)

$objectivesM = @'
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
                                let p = Text.BeforeDelimiter(t, "%")
                                in try Number.FromText(p, "es-EC") / 100 otherwise try Number.FromText(p, "en-US") / 100 otherwise null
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
    Sheets = if Workbook = null then #table(type table [Data = table, Item = text, Kind = text, Hidden = logical], {}) else Table.SelectRows(Workbook, each [Kind] = "Sheet" and [Hidden] <> true),
    Raw = if Table.RowCount(Sheets) = 0 then EmptyTable else Sheets{0}[Data],
    NonEmptyRows = if Value.Is(Raw, type table) then Table.SelectRows(Raw, each List.NonNullCount(List.Select(Record.FieldValues(_), each _ <> null and _ <> "")) > 0) else EmptyTable,
    Headers = if Value.Is(NonEmptyRows, type table) and Table.ColumnCount(NonEmptyRows) > 0 then Table.PromoteHeaders(NonEmptyRows, [PromoteAllScalars = true]) else EmptyTable,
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
    Filtered = Table.SelectRows(WithBrand, each [Asesor] <> null and [Asesor] <> "")
in
    Filtered
'@

$citasM = @'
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
                    Selected = Table.SelectColumns(Headers, {"SEMANA", "ASESOR", "CLIENTE", "CEDULA", "TELEFONO", "FECHA CITA", "HORA DE CITA", "VEHICULO DE INTERES", "FORMA CLIENTE", "ESTADO DE CITA", "CITA EFECTIVA", "NEGOCIO EFECTIVO", "COMENTARIO ASESOR"}, MissingField.UseNull),
                    Renamed = Table.RenameColumns(Selected, {{"FECHA CITA", "FechaCita"}, {"HORA DE CITA", "HoraCita"}, {"VEHICULO DE INTERES", "VehiculoInteres"}, {"FORMA CLIENTE", "FormaCliente"}, {"ESTADO DE CITA", "EstadoCita"}, {"CITA EFECTIVA", "CitaEfectiva"}, {"NEGOCIO EFECTIVO", "NegocioEfectivo"}, {"COMENTARIO ASESOR", "ComentarioAsesor"}, {"SEMANA", "Semana"}, {"ASESOR", "Asesor"}, {"CLIENTE", "Cliente"}, {"CEDULA", "Cedula"}, {"TELEFONO", "Telefono"}}, MissingField.Ignore),
                    AsText = Table.TransformColumns(Renamed, {{"Semana", each if _ = null then null else Text.From(_), type text}, {"Asesor", each if _ = null then null else Text.Upper(Text.Trim(Text.From(_))), type text}, {"Cliente", each if _ = null then null else Text.From(_), type text}, {"Cedula", each if _ = null then null else Text.From(_), type text}, {"Telefono", each if _ = null then null else Text.From(_), type text}, {"HoraCita", each if _ = null then null else if Value.Is(_, type time) then Time.ToText(_, "HH:mm") else Text.From(_), type text}, {"VehiculoInteres", each if _ = null then null else Text.From(_), type text}, {"FormaCliente", each if _ = null then null else Text.From(_), type text}, {"EstadoCita", each if _ = null then null else Text.From(_), type text}, {"CitaEfectiva", each if _ = null then null else Text.From(_), type text}, {"NegocioEfectivo", each if _ = null then null else Text.From(_), type text}, {"ComentarioAsesor", each if _ = null then null else Text.From(_), type text}}),
                    Typed = Table.TransformColumns(AsText, {{"FechaCita", each try Date.From(_) otherwise null, type date}}),
                    WithMonth = Table.AddColumn(Typed, "MesHoja", each MonthName, type text),
                    WithAgency = Table.AddColumn(WithMonth, "Agencia", each "MATRIZ", type text),
                    WithBrand = Table.AddColumn(WithAgency, "Marca", each "TOYOTA", type text),
                    Filtered = Table.SelectRows(WithBrand, each [Asesor] <> null and [Asesor] <> "" and [FechaCita] <> null)
                in
                    Filtered,
            type table
        ),
    Combined = if Table.RowCount(Processed) = 0 then EmptyTable else Table.Combine(Processed[Tabla])
in
    Combined
'@

$traficoM = @'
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
                    Selected = Table.SelectColumns(Headers, {"FECHA CITA", "HORA DE CITA", "CEDULA", "APELLIDOS", "NOMBRES", "TELEFONO", "ASESOR", "MODELO", "Cita CDN", "Cita Recuperación", "Trafico Organico", "OBSERVACION "}, MissingField.UseNull),
                    Renamed = Table.RenameColumns(Selected, {{"FECHA CITA", "FechaCita"}, {"HORA DE CITA", "HoraCita"}, {"CEDULA", "Cedula"}, {"APELLIDOS", "Apellidos"}, {"NOMBRES", "Nombres"}, {"TELEFONO", "Telefono"}, {"ASESOR", "Asesor"}, {"MODELO", "Modelo"}, {"Cita CDN", "CitaCDN"}, {"Cita Recuperación", "CitaRecuperacion"}, {"Trafico Organico", "TraficoOrganico"}, {"OBSERVACION ", "Observacion"}}, MissingField.Ignore),
                    AsText = Table.TransformColumns(Renamed, {{"HoraCita", each if _ = null then null else if Value.Is(_, type time) then Time.ToText(_, "HH:mm") else Text.From(_), type text}, {"Cedula", each if _ = null then null else Text.From(_), type text}, {"Apellidos", each if _ = null then null else Text.From(_), type text}, {"Nombres", each if _ = null then null else Text.From(_), type text}, {"Telefono", each if _ = null then null else Text.From(_), type text}, {"Asesor", each if _ = null then null else Text.Upper(Text.Trim(Text.From(_))), type text}, {"Modelo", each if _ = null then null else Text.From(_), type text}, {"CitaCDN", each if _ = null then null else Text.From(_), type text}, {"CitaRecuperacion", each if _ = null then null else Text.From(_), type text}, {"TraficoOrganico", each if _ = null then null else Text.From(_), type text}, {"Observacion", each if _ = null then null else Text.From(_), type text}}),
                    Typed = Table.TransformColumns(AsText, {{"FechaCita", each try Date.From(_) otherwise null, type date}}),
                    WithMonth = Table.AddColumn(Typed, "MesHoja", each MonthName, type text),
                    WithAgency = Table.AddColumn(WithMonth, "Agencia", each "MATRIZ", type text),
                    WithBrand = Table.AddColumn(WithAgency, "Marca", each "TOYOTA", type text),
                    Filtered = Table.SelectRows(WithBrand, each [Asesor] <> null and [Asesor] <> "" and [FechaCita] <> null)
                in
                    Filtered,
            type table
        ),
    Combined = if Table.RowCount(Processed) = 0 then EmptyTable else Table.Combine(Processed[Tabla])
in
    Combined
'@

function New-DataColumn {
    param(
        [string]$Name,
        [string]$SourceColumn,
        [Microsoft.AnalysisServices.Tabular.DataType]$DataType
    )

    $column = New-Object Microsoft.AnalysisServices.Tabular.DataColumn
    $column.Name = $Name
    $column.SourceColumn = $SourceColumn
    $column.DataType = $DataType
    return $column
}

function New-ImportTable {
    param(
        [string]$Name,
        [string]$Expression,
        [array]$Columns
    )

    $table = New-Object Microsoft.AnalysisServices.Tabular.Table
    $table.Name = $Name

    foreach ($colDef in $Columns) {
        $table.Columns.Add((New-DataColumn -Name $colDef.Name -SourceColumn $colDef.SourceColumn -DataType $colDef.DataType))
    }

    $partition = New-Object Microsoft.AnalysisServices.Tabular.Partition
    $partition.Name = $Name
    $source = New-Object Microsoft.AnalysisServices.Tabular.MPartitionSource
    $source.Expression = $Expression
    $partition.Source = $source
    $table.Partitions.Add($partition)
    return $table
}

function Add-Relationship {
    param(
        [Microsoft.AnalysisServices.Tabular.Model]$Model,
        [string]$Name,
        [string]$FromTable,
        [string]$FromColumn,
        [string]$ToTable,
        [string]$ToColumn,
        [switch]$DatePartOnly
    )

    $existing = $Model.Relationships.Find($Name)
    if ($existing) {
        return
    }

    $relationship = New-Object Microsoft.AnalysisServices.Tabular.SingleColumnRelationship
    $relationship.Name = $Name
    $relationship.FromColumn = $Model.Tables.Find($FromTable).Columns.Find($FromColumn)
    $relationship.ToColumn = $Model.Tables.Find($ToTable).Columns.Find($ToColumn)
    $relationship.FromCardinality = [Microsoft.AnalysisServices.Tabular.RelationshipEndCardinality]::Many
    $relationship.ToCardinality = [Microsoft.AnalysisServices.Tabular.RelationshipEndCardinality]::One
    $relationship.IsActive = $true
    $relationship.CrossFilteringBehavior = [Microsoft.AnalysisServices.Tabular.CrossFilteringBehavior]::OneDirection
    if ($DatePartOnly) {
        $relationship.JoinOnDateBehavior = [Microsoft.AnalysisServices.Tabular.DateTimeRelationshipBehavior]::DatePartOnly
    }
    $Model.Relationships.Add($relationship)
}

$server = New-Object Microsoft.AnalysisServices.Tabular.Server
$server.Connect("DataSource=$serverName")
$db = $server.Databases.FindByName($databaseName)
if (-not $db) {
    $db = $server.Databases[0]
}
if (-not $db) {
    throw 'No se encontro una base tabular activa.'
}

$model = $db.Model
$measureTable = $model.Tables.Find($dataTableName)
if (-not $measureTable) {
    throw "No se encontro la tabla $dataTableName."
}

# Limpieza segura para re-ejecucion
$relationshipsToRemove = @($model.Relationships | Where-Object { $customTableNames -contains $_.FromTable.Name -or $customTableNames -contains $_.ToTable.Name })
foreach ($rel in $relationshipsToRemove) {
    [void]$model.Relationships.Remove($rel)
}

foreach ($measureDef in $customMeasureDefs) {
    $existingMeasure = $measureTable.Measures.Find($measureDef.Name)
    if ($existingMeasure) {
        [void]$measureTable.Measures.Remove($existingMeasure)
    }
}

foreach ($tableName in $customTableNames) {
    $existingTable = $model.Tables.Find($tableName)
    if ($existingTable) {
        [void]$model.Tables.Remove($existingTable)
    }
}

$model.SaveChanges()

$objColumns = @(
    @{ Name = 'Anio'; SourceColumn = 'Anio'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::Int64 },
    @{ Name = 'Mes'; SourceColumn = 'Mes'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'MesNumero'; SourceColumn = 'MesNumero'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::Int64 },
    @{ Name = 'Asesor'; SourceColumn = 'Asesor'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Citas'; SourceColumn = 'Citas'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::Double },
    @{ Name = 'PruebasManejo'; SourceColumn = 'PruebasManejo'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::Double },
    @{ Name = 'Creditos'; SourceColumn = 'Creditos'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::Double },
    @{ Name = 'Tomas'; SourceColumn = 'Tomas'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::Double },
    @{ Name = 'Cotizaciones'; SourceColumn = 'Cotizaciones'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::Double },
    @{ Name = 'Cierre'; SourceColumn = 'Cierre'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::Double },
    @{ Name = 'Reservas'; SourceColumn = 'Reservas'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::Double },
    @{ Name = 'Ventas'; SourceColumn = 'Ventas'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::Double },
    @{ Name = 'Trafico'; SourceColumn = 'Trafico'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::Double },
    @{ Name = 'Dispositivos'; SourceColumn = 'Dispositivos'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::Double },
    @{ Name = 'PeriodoFecha'; SourceColumn = 'PeriodoFecha'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::DateTime },
    @{ Name = 'Agencia'; SourceColumn = 'Agencia'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Marca'; SourceColumn = 'Marca'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String }
)

$citasColumns = @(
    @{ Name = 'Semana'; SourceColumn = 'Semana'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Asesor'; SourceColumn = 'Asesor'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Cliente'; SourceColumn = 'Cliente'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Cedula'; SourceColumn = 'Cedula'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Telefono'; SourceColumn = 'Telefono'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'FechaCita'; SourceColumn = 'FechaCita'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::DateTime },
    @{ Name = 'HoraCita'; SourceColumn = 'HoraCita'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'VehiculoInteres'; SourceColumn = 'VehiculoInteres'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'FormaCliente'; SourceColumn = 'FormaCliente'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'EstadoCita'; SourceColumn = 'EstadoCita'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'CitaEfectiva'; SourceColumn = 'CitaEfectiva'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'NegocioEfectivo'; SourceColumn = 'NegocioEfectivo'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'ComentarioAsesor'; SourceColumn = 'ComentarioAsesor'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'MesHoja'; SourceColumn = 'MesHoja'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Agencia'; SourceColumn = 'Agencia'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Marca'; SourceColumn = 'Marca'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String }
)

$traficoColumns = @(
    @{ Name = 'FechaCita'; SourceColumn = 'FechaCita'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::DateTime },
    @{ Name = 'HoraCita'; SourceColumn = 'HoraCita'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Cedula'; SourceColumn = 'Cedula'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Apellidos'; SourceColumn = 'Apellidos'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Nombres'; SourceColumn = 'Nombres'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Telefono'; SourceColumn = 'Telefono'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Asesor'; SourceColumn = 'Asesor'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Modelo'; SourceColumn = 'Modelo'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'CitaCDN'; SourceColumn = 'CitaCDN'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'CitaRecuperacion'; SourceColumn = 'CitaRecuperacion'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'TraficoOrganico'; SourceColumn = 'TraficoOrganico'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Observacion'; SourceColumn = 'Observacion'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'MesHoja'; SourceColumn = 'MesHoja'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Agencia'; SourceColumn = 'Agencia'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Marca'; SourceColumn = 'Marca'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String }
)

$model.Tables.Add((New-ImportTable -Name 'SP_OBJETIVOS_TOYOTA_MATRIZ' -Expression $objectivesM -Columns $objColumns))
$model.Tables.Add((New-ImportTable -Name 'SP_CITAS_TOYOTA_MATRIZ' -Expression $citasM -Columns $citasColumns))
$model.Tables.Add((New-ImportTable -Name 'SP_TRAFICO_TOYOTA_MATRIZ' -Expression $traficoM -Columns $traficoColumns))

$model.SaveChanges()

foreach ($tableName in $customTableNames) {
    $table = $model.Tables.Find($tableName)
    $table.RequestRefresh([Microsoft.AnalysisServices.Tabular.RefreshType]::Full)
}

$model.SaveChanges()

Add-Relationship -Model $model -Name 'REL_SP_OBJ_VENDEDOR' -FromTable 'SP_OBJETIVOS_TOYOTA_MATRIZ' -FromColumn 'Asesor' -ToTable 'd_Vendedor' -ToColumn 'VENDEDOR'
Add-Relationship -Model $model -Name 'REL_SP_OBJ_AGENCIA' -FromTable 'SP_OBJETIVOS_TOYOTA_MATRIZ' -FromColumn 'Agencia' -ToTable 'd_Agencia' -ToColumn 'AGENCIA'
Add-Relationship -Model $model -Name 'REL_SP_OBJ_MARCA' -FromTable 'SP_OBJETIVOS_TOYOTA_MATRIZ' -FromColumn 'Marca' -ToTable 'd_Marca' -ToColumn 'LINEA DE NEGOCIO'
Add-Relationship -Model $model -Name 'REL_SP_OBJ_FECHA' -FromTable 'SP_OBJETIVOS_TOYOTA_MATRIZ' -FromColumn 'PeriodoFecha' -ToTable 'd_Calendario' -ToColumn 'FECHA' -DatePartOnly

Add-Relationship -Model $model -Name 'REL_SP_CITAS_VENDEDOR' -FromTable 'SP_CITAS_TOYOTA_MATRIZ' -FromColumn 'Asesor' -ToTable 'd_Vendedor' -ToColumn 'VENDEDOR'
Add-Relationship -Model $model -Name 'REL_SP_CITAS_AGENCIA' -FromTable 'SP_CITAS_TOYOTA_MATRIZ' -FromColumn 'Agencia' -ToTable 'd_Agencia' -ToColumn 'AGENCIA'
Add-Relationship -Model $model -Name 'REL_SP_CITAS_MARCA' -FromTable 'SP_CITAS_TOYOTA_MATRIZ' -FromColumn 'Marca' -ToTable 'd_Marca' -ToColumn 'LINEA DE NEGOCIO'
Add-Relationship -Model $model -Name 'REL_SP_CITAS_FECHA' -FromTable 'SP_CITAS_TOYOTA_MATRIZ' -FromColumn 'FechaCita' -ToTable 'd_Calendario' -ToColumn 'FECHA' -DatePartOnly

Add-Relationship -Model $model -Name 'REL_SP_TRAF_VENDEDOR' -FromTable 'SP_TRAFICO_TOYOTA_MATRIZ' -FromColumn 'Asesor' -ToTable 'd_Vendedor' -ToColumn 'VENDEDOR'
Add-Relationship -Model $model -Name 'REL_SP_TRAF_AGENCIA' -FromTable 'SP_TRAFICO_TOYOTA_MATRIZ' -FromColumn 'Agencia' -ToTable 'd_Agencia' -ToColumn 'AGENCIA'
Add-Relationship -Model $model -Name 'REL_SP_TRAF_MARCA' -FromTable 'SP_TRAFICO_TOYOTA_MATRIZ' -FromColumn 'Marca' -ToTable 'd_Marca' -ToColumn 'LINEA DE NEGOCIO'
Add-Relationship -Model $model -Name 'REL_SP_TRAF_FECHA' -FromTable 'SP_TRAFICO_TOYOTA_MATRIZ' -FromColumn 'FechaCita' -ToTable 'd_Calendario' -ToColumn 'FECHA' -DatePartOnly

$model.SaveChanges()

foreach ($measureDef in $customMeasureDefs) {
    $measure = New-Object Microsoft.AnalysisServices.Tabular.Measure
    $measure.Name = $measureDef.Name
    $measure.Expression = $measureDef.Expression
    $measure.DisplayFolder = $measureDef.Folder
    $measureTable.Measures.Add($measure)
}

$model.RequestRefresh([Microsoft.AnalysisServices.Tabular.RefreshType]::Calculate)
$model.SaveChanges()

$summary = foreach ($tableName in $customTableNames) {
    $table = $model.Tables.Find($tableName)
    [PSCustomObject]@{
        Table = $tableName
        Columns = $table.Columns.Count
        Partitions = $table.Partitions.Count
        RefreshedTime = $table.RefreshedTime
    }
}

$summary | Format-Table -AutoSize

$server.Disconnect()
