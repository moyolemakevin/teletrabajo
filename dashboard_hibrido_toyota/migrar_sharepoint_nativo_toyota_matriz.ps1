$ErrorActionPreference = 'Stop'

[void][System.Reflection.Assembly]::LoadFrom('C:\Program Files\Microsoft Power BI Desktop\bin\Microsoft.AnalysisServices.Server.Core.dll')
[void][System.Reflection.Assembly]::LoadFrom('C:\Program Files\Microsoft Power BI Desktop\bin\Microsoft.AnalysisServices.Server.Tabular.dll')

$serverName = 'localhost:65001'
$databaseName = '171d0a72-435a-4801-abc3-c896b76db1c9'
$measureTableName = 'DAX MEDIDAS'

$spTables = @(
    'SP_OBJETIVOS_TOYOTA_MATRIZ',
    'SP_CITAS_TOYOTA_MATRIZ',
    'SP_TRAFICO_TOYOTA_MATRIZ'
)

$nativeTables = @(
    'Objetivos Toyota Matriz 2026',
    'NUEVO REGISTRO DE CITAS TOYOTA',
    'trafico toyota matriz'
)

$allAffectedTables = @($spTables + $nativeTables)

$nativeMeasureDefs = @(
    @{ Name = 'TM_CITAS_REAL_SP'; Expression = "COUNTROWS ( 'NUEVO REGISTRO DE CITAS TOYOTA' )"; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_TRAFICO_REAL_SP'; Expression = "COUNTROWS ( 'trafico toyota matriz' )"; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_CITAS_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Citas] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[Citas] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_PRUEBAS_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[PruebasManejo] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[PruebasManejo] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_CREDITOS_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Creditos] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[Creditos] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_TOMAS_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Tomas] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[Tomas] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_COTIZACIONES_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Cotizaciones] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[Cotizaciones] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_CIERRE_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Cierre] ) VAR _a = AVERAGE ( 'Objetivos Toyota Matriz 2026'[Cierre] ) VAR _v = IF ( _n = 0, BLANK (), _a ) RETURN IF ( ISBLANK ( _v ), BLANK (), IF ( _v > 1, DIVIDE ( _v, 100 ), _v ) )"; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_RESERVAS_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Reservas] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[Reservas] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_VENTAS_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Ventas] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[Ventas] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_TRAFICO_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Trafico] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[Trafico] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard SP' },
    @{ Name = 'TM_OBJ_DISPOSITIVOS_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Dispositivos] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[Dispositivos] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard SP' }
)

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

function Ensure-Annotation {
    param(
        [Microsoft.AnalysisServices.Tabular.MetadataObject]$Object,
        [string]$Name,
        [string]$Value
    )

    $annotation = $Object.Annotations.Find($Name)
    if ($null -eq $annotation) {
        $annotation = New-Object Microsoft.AnalysisServices.Tabular.Annotation
        $annotation.Name = $Name
        $annotation.Value = $Value
        $Object.Annotations.Add($annotation)
    }
    else {
        $annotation.Value = $Value
    }
}

function Ensure-PartitionExpression {
    param(
        [Microsoft.AnalysisServices.Tabular.Table]$Table,
        [string]$Expression
    )

    if ($Table.Partitions.Count -eq 0) {
        $partition = New-Object Microsoft.AnalysisServices.Tabular.Partition
        $partition.Name = $Table.Name
        $Table.Partitions.Add($partition)
    }

    $partition = $Table.Partitions[0]
    $partition.Name = $Table.Name
    $partition.Mode = [Microsoft.AnalysisServices.Tabular.ModeType]::Import
    $source = New-Object Microsoft.AnalysisServices.Tabular.MPartitionSource
    $source.Expression = $Expression
    $partition.Source = $source

    while ($Table.Partitions.Count -gt 1) {
        [void]$Table.Partitions.RemoveAt($Table.Partitions.Count - 1)
    }
}

function Replace-UserColumns {
    param(
        [Microsoft.AnalysisServices.Tabular.Table]$Table,
        [array]$Columns
    )

    $toRemove = @($Table.Columns | Where-Object { $_.Name -notlike 'RowNumber-*' })
    foreach ($col in $toRemove) {
        [void]$Table.Columns.Remove($col)
    }

    foreach ($colDef in $Columns) {
        $Table.Columns.Add((New-DataColumn -Name $colDef.Name -SourceColumn $colDef.SourceColumn -DataType $colDef.DataType))
    }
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
        [void]$Model.Relationships.Remove($existing)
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
$measureTable = $model.Tables.Find($measureTableName)
if (-not $measureTable) {
    throw "No se encontro la tabla $measureTableName."
}

$spObjTable = $model.Tables.Find('SP_OBJETIVOS_TOYOTA_MATRIZ')
$spCitasTable = $model.Tables.Find('SP_CITAS_TOYOTA_MATRIZ')
$spTrafTable = $model.Tables.Find('SP_TRAFICO_TOYOTA_MATRIZ')

if (-not $spObjTable -or -not $spCitasTable -or -not $spTrafTable) {
    throw 'No se encontraron las tablas SP_* necesarias para migrar la logica.'
}

$objectivesM = $spObjTable.Partitions[0].Source.Expression
$citasM = $spCitasTable.Partitions[0].Source.Expression
$traficoM = $spTrafTable.Partitions[0].Source.Expression

# Remover relaciones sobre tablas afectadas antes de tocar columnas
$relationshipsToRemove = @(
    $model.Relationships | Where-Object {
        $allAffectedTables -contains $_.FromTable.Name -or $allAffectedTables -contains $_.ToTable.Name
    }
)
foreach ($rel in $relationshipsToRemove) {
    [void]$model.Relationships.Remove($rel)
}

$objNative = $model.Tables.Find('Objetivos Toyota Matriz 2026')
$citasNative = $model.Tables.Find('NUEVO REGISTRO DE CITAS TOYOTA')
$trafNative = $model.Tables.Find('trafico toyota matriz')

if (-not $objNative -or -not $citasNative -or -not $trafNative) {
    throw 'No se encontraron las tablas nativas esperadas para la migracion.'
}

Ensure-Annotation -Object $objNative -Name 'PBI_NavigationStepName' -Value 'Navegación'
Ensure-Annotation -Object $objNative -Name 'PBI_ResultType' -Value 'Table'
Ensure-PartitionExpression -Table $objNative -Expression $objectivesM
Replace-UserColumns -Table $objNative -Columns $objColumns

Ensure-Annotation -Object $citasNative -Name 'PBI_NavigationStepName' -Value 'Navegación'
Ensure-Annotation -Object $citasNative -Name 'PBI_ResultType' -Value 'Table'
Ensure-PartitionExpression -Table $citasNative -Expression $citasM
Replace-UserColumns -Table $citasNative -Columns $citasColumns

Ensure-Annotation -Object $trafNative -Name 'PBI_NavigationStepName' -Value 'Navegación'
Ensure-Annotation -Object $trafNative -Name 'PBI_ResultType' -Value 'Table'
Ensure-PartitionExpression -Table $trafNative -Expression $traficoM
Replace-UserColumns -Table $trafNative -Columns $traficoColumns

foreach ($measureDef in $nativeMeasureDefs) {
    $measure = $measureTable.Measures.Find($measureDef.Name)
    if ($measure) {
        $measure.Expression = $measureDef.Expression
        $measure.DisplayFolder = $measureDef.Folder
    }
    else {
        $measure = New-Object Microsoft.AnalysisServices.Tabular.Measure
        $measure.Name = $measureDef.Name
        $measure.Expression = $measureDef.Expression
        $measure.DisplayFolder = $measureDef.Folder
        $measureTable.Measures.Add($measure)
    }
}

$model.SaveChanges()

foreach ($table in @($objNative, $citasNative, $trafNative)) {
    $table.RequestRefresh([Microsoft.AnalysisServices.Tabular.RefreshType]::Full)
}
$model.SaveChanges()

Add-Relationship -Model $model -Name 'REL_TM_OBJ_VENDEDOR' -FromTable 'Objetivos Toyota Matriz 2026' -FromColumn 'Asesor' -ToTable 'd_Vendedor' -ToColumn 'VENDEDOR'
Add-Relationship -Model $model -Name 'REL_TM_OBJ_AGENCIA' -FromTable 'Objetivos Toyota Matriz 2026' -FromColumn 'Agencia' -ToTable 'd_Agencia' -ToColumn 'AGENCIA'
Add-Relationship -Model $model -Name 'REL_TM_OBJ_MARCA' -FromTable 'Objetivos Toyota Matriz 2026' -FromColumn 'Marca' -ToTable 'd_Marca' -ToColumn 'LINEA DE NEGOCIO'
Add-Relationship -Model $model -Name 'REL_TM_OBJ_FECHA' -FromTable 'Objetivos Toyota Matriz 2026' -FromColumn 'PeriodoFecha' -ToTable 'd_Calendario' -ToColumn 'FECHA' -DatePartOnly

Add-Relationship -Model $model -Name 'REL_TM_CITAS_VENDEDOR' -FromTable 'NUEVO REGISTRO DE CITAS TOYOTA' -FromColumn 'Asesor' -ToTable 'd_Vendedor' -ToColumn 'VENDEDOR'
Add-Relationship -Model $model -Name 'REL_TM_CITAS_AGENCIA' -FromTable 'NUEVO REGISTRO DE CITAS TOYOTA' -FromColumn 'Agencia' -ToTable 'd_Agencia' -ToColumn 'AGENCIA'
Add-Relationship -Model $model -Name 'REL_TM_CITAS_MARCA' -FromTable 'NUEVO REGISTRO DE CITAS TOYOTA' -FromColumn 'Marca' -ToTable 'd_Marca' -ToColumn 'LINEA DE NEGOCIO'
Add-Relationship -Model $model -Name 'REL_TM_CITAS_FECHA' -FromTable 'NUEVO REGISTRO DE CITAS TOYOTA' -FromColumn 'FechaCita' -ToTable 'd_Calendario' -ToColumn 'FECHA' -DatePartOnly

Add-Relationship -Model $model -Name 'REL_TM_TRAF_VENDEDOR' -FromTable 'trafico toyota matriz' -FromColumn 'Asesor' -ToTable 'd_Vendedor' -ToColumn 'VENDEDOR'
Add-Relationship -Model $model -Name 'REL_TM_TRAF_AGENCIA' -FromTable 'trafico toyota matriz' -FromColumn 'Agencia' -ToTable 'd_Agencia' -ToColumn 'AGENCIA'
Add-Relationship -Model $model -Name 'REL_TM_TRAF_MARCA' -FromTable 'trafico toyota matriz' -FromColumn 'Marca' -ToTable 'd_Marca' -ToColumn 'LINEA DE NEGOCIO'
Add-Relationship -Model $model -Name 'REL_TM_TRAF_FECHA' -FromTable 'trafico toyota matriz' -FromColumn 'FechaCita' -ToTable 'd_Calendario' -ToColumn 'FECHA' -DatePartOnly

$model.SaveChanges()

# Retiro de la capa SP_* que estaba provocando inconsistencia en Desktop
$relationshipsToRemove = @(
    $model.Relationships | Where-Object {
        $spTables -contains $_.FromTable.Name -or $spTables -contains $_.ToTable.Name -or $_.Name -like 'REL_SP_*'
    }
)
foreach ($rel in $relationshipsToRemove) {
    [void]$model.Relationships.Remove($rel)
}

foreach ($tableName in $spTables) {
    $table = $model.Tables.Find($tableName)
    if ($table) {
        [void]$model.Tables.Remove($table)
    }
}

$model.RequestRefresh([Microsoft.AnalysisServices.Tabular.RefreshType]::Calculate)
$model.SaveChanges()

$summary = [PSCustomObject]@{
    ObjetivosNativeRows = $objNative.RowCount
    CitasNativeRows = $citasNative.RowCount
    TraficoNativeRows = $trafNative.RowCount
    SPTablesRemaining = (@($spTables | Where-Object { $model.Tables.Find($_) -ne $null })).Count
}

$summary | Format-List

$server.Disconnect()
