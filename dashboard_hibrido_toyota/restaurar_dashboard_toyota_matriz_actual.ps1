param(
    [string]$ServerName = '',
    [string]$DatabaseName = '',
    [string]$MeasureTableName = 'DAX MEDIDAS',
    [string]$ProjectRoot = 'C:\xampp\htdocs\teletrabajo\dashboard_hibrido_toyota'
)

$ErrorActionPreference = 'Stop'

function Get-PowerBIAssemblyBase {
    $candidates = @()

    $storeRoot = 'C:\Program Files\WindowsApps'
    if (Test-Path $storeRoot) {
        $candidates += Get-ChildItem -Path $storeRoot -Directory -Filter 'Microsoft.MicrosoftPowerBIDesktop_*_x64__8wekyb3d8bbwe' -ErrorAction SilentlyContinue |
            Sort-Object LastWriteTime -Descending |
            ForEach-Object { Join-Path $_.FullName 'bin' }
    }

    $classicBin = 'C:\Program Files\Microsoft Power BI Desktop\bin'
    if (Test-Path $classicBin) {
        $candidates += $classicBin
    }

    foreach ($candidate in $candidates | Select-Object -Unique) {
        $coreDll = Join-Path $candidate 'Microsoft.AnalysisServices.Server.Core.dll'
        $tabularDll = Join-Path $candidate 'Microsoft.AnalysisServices.Server.Tabular.dll'
        if ((Test-Path $coreDll) -and (Test-Path $tabularDll)) {
            return $candidate
        }
    }

    throw 'No se encontro una instalacion valida de Power BI Desktop para cargar los ensamblados TOM.'
}

function Get-ActivePowerBIServerName {
    $workspaceRoots = @(
        (Join-Path $env:USERPROFILE 'Microsoft\Power BI Desktop Store App\AnalysisServicesWorkspaces'),
        (Join-Path $env:LOCALAPPDATA 'Microsoft\Power BI Desktop\AnalysisServicesWorkspaces')
    ) | Where-Object { Test-Path $_ }

    $portFiles = foreach ($root in $workspaceRoots) {
        Get-ChildItem -Path $root -Recurse -Filter 'msmdsrv.port.txt' -ErrorAction SilentlyContinue
    }

    $portFile = $portFiles | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if ($null -eq $portFile) {
        throw 'No se encontro un workspace activo de Power BI Desktop.'
    }

    $digits = (Get-Content -LiteralPath $portFile.FullName -Raw) -replace '\D', ''
    if ([string]::IsNullOrWhiteSpace($digits)) {
        throw "No se pudo leer el puerto desde $($portFile.FullName)."
    }

    return "localhost:$digits"
}

if ([string]::IsNullOrWhiteSpace($ServerName)) {
    $ServerName = Get-ActivePowerBIServerName
}

$asmBase = Get-PowerBIAssemblyBase
[void][System.Reflection.Assembly]::LoadFrom((Join-Path $asmBase 'Microsoft.AnalysisServices.Server.Core.dll'))
[void][System.Reflection.Assembly]::LoadFrom((Join-Path $asmBase 'Microsoft.AnalysisServices.Server.Tabular.dll'))

$sourceScript = Join-Path $ProjectRoot 'aplicar_sharepoint_toyota_matriz.ps1'
$dash1File = Join-Path $ProjectRoot 'dashboard_html_hibrido_toyota.dax'
$dash2File = Join-Path $ProjectRoot 'dashboard_html_cards_asesores_toyota.dax'
$periodFile = Join-Path $ProjectRoot 'tm_periodo_html_toyota.dax'
$objectivesMFile = Join-Path $ProjectRoot 'm_objetivos_toyota_matriz.m'
$citasMFile = Join-Path $ProjectRoot 'm_citas_toyota_matriz.m'
$traficoMFile = Join-Path $ProjectRoot 'm_trafico_toyota_matriz.m'
$mappingMFile = Join-Path $ProjectRoot 'm_mapeo_asesores_toyota_matriz.m'

function Get-HereStringContent {
    param(
        [string]$Text,
        [string]$VariableName
    )

    $pattern = '(?s)\$' + [regex]::Escape($VariableName) + "\s*=\s*@'\r?\n(.*?)\r?\n'@"
    $match = [regex]::Match($Text, $pattern)
    if (-not $match.Success) {
        throw "No se pudo extraer la expresion $VariableName."
    }
    return $match.Groups[1].Value
}

function Get-MeasureExpressionFromFile {
    param(
        [string]$Path,
        [string]$MeasureName
    )

    $text = Get-Content -LiteralPath $Path -Raw
    $pattern = '(?s)' + [regex]::Escape($MeasureName) + '\s*=\s*(.*)$'
    $match = [regex]::Match($text, $pattern)
    if (-not $match.Success) {
        throw "No se pudo extraer la medida $MeasureName desde $Path."
    }
    return $match.Groups[1].Value.Trim()
}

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

function New-CalculatedColumn {
    param(
        [string]$Name,
        [string]$Expression,
        [Microsoft.AnalysisServices.Tabular.DataType]$DataType,
        [bool]$IsHidden = $false
    )

    $column = New-Object Microsoft.AnalysisServices.Tabular.CalculatedColumn
    $column.Name = $Name
    $column.Expression = $Expression
    $column.DataType = $DataType
    $column.IsHidden = $IsHidden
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
    $partition.Mode = [Microsoft.AnalysisServices.Tabular.ModeType]::Import
    $source = New-Object Microsoft.AnalysisServices.Tabular.MPartitionSource
    $source.Expression = $Expression
    $partition.Source = $source
    $table.Partitions.Add($partition)

    Ensure-Annotation -Object $table -Name 'PBI_NavigationStepName' -Value 'Navegación'
    Ensure-Annotation -Object $table -Name 'PBI_ResultType' -Value 'Table'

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

function Upsert-Measure {
    param(
        [Microsoft.AnalysisServices.Tabular.Table]$Table,
        [string]$Name,
        [string]$Expression,
        [string]$DisplayFolder
    )

    $measure = $Table.Measures.Find($Name)
    if ($measure) {
        $measure.Expression = $Expression
        $measure.DisplayFolder = $DisplayFolder
    }
    else {
        $measure = New-Object Microsoft.AnalysisServices.Tabular.Measure
        $measure.Name = $Name
        $measure.Expression = $Expression
        $measure.DisplayFolder = $DisplayFolder
        $Table.Measures.Add($measure)
    }
}

function Upsert-CalculatedColumn {
    param(
        [Microsoft.AnalysisServices.Tabular.Table]$Table,
        [string]$Name,
        [string]$Expression,
        [Microsoft.AnalysisServices.Tabular.DataType]$DataType,
        [bool]$IsHidden = $false
    )

    $existing = $Table.Columns.Find($Name)
    if ($existing -and -not ($existing -is [Microsoft.AnalysisServices.Tabular.CalculatedColumn])) {
        [void]$Table.Columns.Remove($existing)
        $existing = $null
    }

    if ($existing) {
        $existing.Expression = $Expression
        $existing.DataType = $DataType
        $existing.IsHidden = $IsHidden
    }
    else {
        $Table.Columns.Add((New-CalculatedColumn -Name $Name -Expression $Expression -DataType $DataType -IsHidden $IsHidden))
    }
}

function Get-NormalizedKeyExpression {
    param(
        [string]$Reference
    )

$template = @'
VAR _s0 = UPPER ( TRIM ( {0} & "" ) )
VAR _s1 = SUBSTITUTE ( _s0, UNICHAR ( 160 ), " " )
VAR _s2 = SUBSTITUTE ( _s1, UNICHAR ( 193 ), "A" )
VAR _s3 = SUBSTITUTE ( _s2, UNICHAR ( 201 ), "E" )
VAR _s4 = SUBSTITUTE ( _s3, UNICHAR ( 205 ), "I" )
VAR _s5 = SUBSTITUTE ( _s4, UNICHAR ( 211 ), "O" )
VAR _s6 = SUBSTITUTE ( _s5, UNICHAR ( 218 ), "U" )
VAR _s7 = SUBSTITUTE ( _s6, UNICHAR ( 192 ), "A" )
VAR _s8 = SUBSTITUTE ( _s7, UNICHAR ( 200 ), "E" )
VAR _s9 = SUBSTITUTE ( _s8, UNICHAR ( 204 ), "I" )
VAR _s10 = SUBSTITUTE ( _s9, UNICHAR ( 210 ), "O" )
VAR _s11 = SUBSTITUTE ( _s10, UNICHAR ( 217 ), "U" )
VAR _s12 = SUBSTITUTE ( _s11, UNICHAR ( 196 ), "A" )
VAR _s13 = SUBSTITUTE ( _s12, UNICHAR ( 203 ), "E" )
VAR _s14 = SUBSTITUTE ( _s13, UNICHAR ( 207 ), "I" )
VAR _s15 = SUBSTITUTE ( _s14, UNICHAR ( 214 ), "O" )
VAR _s16 = SUBSTITUTE ( _s15, UNICHAR ( 220 ), "U" )
VAR _s17 = SUBSTITUTE ( _s16, UNICHAR ( 209 ), "N" )
VAR _s18 = SUBSTITUTE ( _s17, ".", " " )
VAR _s19 = SUBSTITUTE ( _s18, ",", " " )
VAR _s20 = SUBSTITUTE ( _s19, ";", " " )
VAR _s21 = SUBSTITUTE ( _s20, ":", " " )
VAR _s22 = SUBSTITUTE ( _s21, "-", " " )
VAR _s23 = SUBSTITUTE ( _s22, "_", " " )
VAR _s24 = SUBSTITUTE ( _s23, "/", " " )
VAR _s25 = SUBSTITUTE ( _s24, "(", " " )
VAR _s26 = SUBSTITUTE ( _s25, ")", " " )
VAR _s27 = SUBSTITUTE ( _s26, "'", " " )
VAR _s28 = TRIM ( _s27 )
VAR _s29 = SUBSTITUTE ( _s28, "  ", " " )
VAR _s30 = SUBSTITUTE ( _s29, "  ", " " )
VAR _s31 = SUBSTITUTE ( _s30, "  ", " " )
RETURN IF ( _s31 = "", BLANK (), _s31 )
'@

    return [string]::Format($template, $Reference)
}

function Get-CanonicalKeyExpression {
    param(
        [string]$Reference
    )

    $normalized = Get-NormalizedKeyExpression -Reference $Reference
    $template = @'
VAR _rawKey =
{0}
VAR _mappedKey =
    LOOKUPVALUE (
        'TM_MAPEO_ASESORES'[CanonicoKey],
        'TM_MAPEO_ASESORES'[AliasKey], _rawKey
    )
RETURN COALESCE ( _mappedKey, _rawKey )
'@

    return [string]::Format($template, $normalized)
}

function Get-CanonicalNameExpression {
    param(
        [string]$KeyReference,
        [string]$RawReference
    )

    $template = @'
VAR _canonKey = {0}
VAR _vendorName =
    LOOKUPVALUE (
        'd_Vendedor'[VENDEDOR],
        'd_Vendedor'[TM_VENDEDOR_KEY], _canonKey
    )
VAR _mappedName =
    LOOKUPVALUE (
        'TM_MAPEO_ASESORES'[Canonico],
        'TM_MAPEO_ASESORES'[CanonicoKey], _canonKey
    )
VAR _rawName = TRIM ( {1} & "" )
RETURN COALESCE ( _vendorName, _mappedName, IF ( _rawName = "", BLANK (), _rawName ) )
'@

    return [string]::Format($template, $KeyReference, $RawReference)
}

$scriptText = Get-Content -LiteralPath $sourceScript -Raw
$objectivesM =
    if (Test-Path $objectivesMFile) {
        Get-Content -LiteralPath $objectivesMFile -Raw
    }
    else {
        Get-HereStringContent -Text $scriptText -VariableName 'objectivesM'
    }
$citasM =
    if (Test-Path $citasMFile) {
        Get-Content -LiteralPath $citasMFile -Raw
    }
    else {
        Get-HereStringContent -Text $scriptText -VariableName 'citasM'
    }
$traficoM =
    if (Test-Path $traficoMFile) {
        Get-Content -LiteralPath $traficoMFile -Raw
    }
    else {
        Get-HereStringContent -Text $scriptText -VariableName 'traficoM'
    }
$mappingM =
    if (Test-Path $mappingMFile) {
        Get-Content -LiteralPath $mappingMFile -Raw
    }
    else {
        @"
let
    Source = #table(type table [Alias = text, Canonico = text, AliasKey = text, CanonicoKey = text], {})
in
    Source
"@
    }
$dash1Expression = Get-MeasureExpressionFromFile -Path $dash1File -MeasureName 'Dashboard_HTML_Hibrido_Toyota'
$dash2Expression = Get-MeasureExpressionFromFile -Path $dash2File -MeasureName 'Dashboard_HTML_Cards_Asesores_Toyota'
$periodExpression = Get-MeasureExpressionFromFile -Path $periodFile -MeasureName 'TM_PERIODO_HTML_TOYOTA'

$targetTables = @(
    'Objetivos Toyota Matriz 2026',
    'NUEVO REGISTRO DE CITAS TOYOTA',
    'trafico toyota matriz'
)
$mappingTableName = 'TM_MAPEO_ASESORES'

$targetMeasureDefs = @(
    @{ Name = 'TM_CITAS_REAL_SP'; Expression = "COALESCE ( COUNTROWS ( 'NUEVO REGISTRO DE CITAS TOYOTA' ), 0 )"; Folder = 'Toyota Dashboard' },
    @{ Name = 'TM_TRAFICO_REAL_SP'; Expression = "COALESCE ( COUNTROWS ( 'trafico toyota matriz' ), 0 )"; Folder = 'Toyota Dashboard' },
    @{ Name = 'TM_OBJ_CITAS_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Citas] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[Citas] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard' },
    @{ Name = 'TM_OBJ_PRUEBAS_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[PruebasManejo] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[PruebasManejo] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard' },
    @{ Name = 'TM_OBJ_CREDITOS_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Creditos] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[Creditos] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard' },
    @{ Name = 'TM_OBJ_TOMAS_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Tomas] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[Tomas] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard' },
    @{ Name = 'TM_OBJ_COTIZACIONES_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Cotizaciones] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[Cotizaciones] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard' },
    @{ Name = 'TM_OBJ_CIERRE_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Cierre] ) VAR _a = AVERAGE ( 'Objetivos Toyota Matriz 2026'[Cierre] ) VAR _v = IF ( _n = 0, BLANK (), _a ) RETURN IF ( ISBLANK ( _v ), BLANK (), IF ( _v > 1, DIVIDE ( _v, 100 ), _v ) )"; Folder = 'Toyota Dashboard' },
    @{ Name = 'TM_OBJ_RESERVAS_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Reservas] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[Reservas] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard' },
    @{ Name = 'TM_OBJ_VENTAS_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Ventas] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[Ventas] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard' },
    @{ Name = 'TM_OBJ_TRAFICO_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Trafico] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[Trafico] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard' },
    @{ Name = 'TM_OBJ_DISPOSITIVOS_SP'; Expression = "VAR _n = COUNT ( 'Objetivos Toyota Matriz 2026'[Dispositivos] ) VAR _s = SUM ( 'Objetivos Toyota Matriz 2026'[Dispositivos] ) RETURN IF ( _n = 0, BLANK (), _s )"; Folder = 'Toyota Dashboard' },
    @{ Name = 'TM_PERIODO_HTML_TOYOTA'; Expression = $periodExpression; Folder = 'Toyota Dashboard' }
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

$mappingColumns = @(
    @{ Name = 'Alias'; SourceColumn = 'Alias'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'Canonico'; SourceColumn = 'Canonico'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'AliasKey'; SourceColumn = 'AliasKey'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String },
    @{ Name = 'CanonicoKey'; SourceColumn = 'CanonicoKey'; DataType = [Microsoft.AnalysisServices.Tabular.DataType]::String }
)

$server = New-Object Microsoft.AnalysisServices.Tabular.Server
$server.Connect("DataSource=$ServerName")
$db =
    if (-not [string]::IsNullOrWhiteSpace($DatabaseName)) {
        $server.Databases.FindByName($DatabaseName)
    }
    else {
        $null
    }
if (-not $db) {
    $db = $server.Databases[0]
}
if (-not $db) {
    throw 'No se encontro una base tabular activa.'
}

$model = $db.Model
$measureTable = $model.Tables.Find($MeasureTableName)
if (-not $measureTable) {
    throw "No se encontro la tabla $MeasureTableName."
}

# Limpieza de relaciones y tablas objetivo si existen
$relationshipsToRemove = @(
    $model.Relationships | Where-Object {
        $_.Name -like 'REL_TM_*' -or $targetTables -contains $_.FromTable.Name -or $targetTables -contains $_.ToTable.Name
    }
)
foreach ($rel in $relationshipsToRemove) {
    [void]$model.Relationships.Remove($rel)
}

foreach ($tableName in $targetTables) {
    $existing = $model.Tables.Find($tableName)
    if ($existing) {
        [void]$model.Tables.Remove($existing)
    }
}

$model.SaveChanges()

$model.Tables.Add((New-ImportTable -Name 'Objetivos Toyota Matriz 2026' -Expression $objectivesM -Columns $objColumns))
$model.Tables.Add((New-ImportTable -Name 'NUEVO REGISTRO DE CITAS TOYOTA' -Expression $citasM -Columns $citasColumns))
$model.Tables.Add((New-ImportTable -Name 'trafico toyota matriz' -Expression $traficoM -Columns $traficoColumns))

$mappingTable = $model.Tables.Find($mappingTableName)
if ($mappingTable) {
    $requiredMappingColumns = @('Alias', 'Canonico', 'AliasKey', 'CanonicoKey')
    $missingMappingColumns = $requiredMappingColumns | Where-Object { -not $mappingTable.Columns.Find($_) }
    if ($missingMappingColumns.Count -gt 0) {
        [void]$model.Tables.Remove($mappingTable)
        $mappingTable = $null
    }
}
if (-not $mappingTable) {
    $mappingTable = New-ImportTable -Name $mappingTableName -Expression $mappingM -Columns $mappingColumns
    $mappingTable.IsHidden = $true
    $model.Tables.Add($mappingTable)
}

$model.SaveChanges()

foreach ($tableName in $targetTables) {
    $table = $model.Tables.Find($tableName)
    $table.RequestRefresh([Microsoft.AnalysisServices.Tabular.RefreshType]::Full)
}
$model.Tables.Find($mappingTableName).RequestRefresh([Microsoft.AnalysisServices.Tabular.RefreshType]::Full)
$model.SaveChanges()

$vendorTable = $model.Tables.Find('d_Vendedor')
Upsert-CalculatedColumn -Table $vendorTable -Name 'TM_VENDEDOR_KEY' -Expression (Get-NormalizedKeyExpression -Reference "'d_Vendedor'[VENDEDOR]") -DataType ([Microsoft.AnalysisServices.Tabular.DataType]::String) -IsHidden $true

$objTable = $model.Tables.Find('Objetivos Toyota Matriz 2026')
Upsert-CalculatedColumn -Table $objTable -Name 'AsesorCanonicoKey' -Expression (Get-CanonicalKeyExpression -Reference "'Objetivos Toyota Matriz 2026'[Asesor]") -DataType ([Microsoft.AnalysisServices.Tabular.DataType]::String) -IsHidden $true
Upsert-CalculatedColumn -Table $objTable -Name 'AsesorCanonico' -Expression (Get-CanonicalNameExpression -KeyReference "'Objetivos Toyota Matriz 2026'[AsesorCanonicoKey]" -RawReference "'Objetivos Toyota Matriz 2026'[Asesor]") -DataType ([Microsoft.AnalysisServices.Tabular.DataType]::String)

$citasTable = $model.Tables.Find('NUEVO REGISTRO DE CITAS TOYOTA')
Upsert-CalculatedColumn -Table $citasTable -Name 'AsesorCanonicoKey' -Expression (Get-CanonicalKeyExpression -Reference "'NUEVO REGISTRO DE CITAS TOYOTA'[Asesor]") -DataType ([Microsoft.AnalysisServices.Tabular.DataType]::String) -IsHidden $true
Upsert-CalculatedColumn -Table $citasTable -Name 'AsesorCanonico' -Expression (Get-CanonicalNameExpression -KeyReference "'NUEVO REGISTRO DE CITAS TOYOTA'[AsesorCanonicoKey]" -RawReference "'NUEVO REGISTRO DE CITAS TOYOTA'[Asesor]") -DataType ([Microsoft.AnalysisServices.Tabular.DataType]::String)

$traficoTable = $model.Tables.Find('trafico toyota matriz')
Upsert-CalculatedColumn -Table $traficoTable -Name 'AsesorCanonicoKey' -Expression (Get-CanonicalKeyExpression -Reference "'trafico toyota matriz'[Asesor]") -DataType ([Microsoft.AnalysisServices.Tabular.DataType]::String) -IsHidden $true
Upsert-CalculatedColumn -Table $traficoTable -Name 'AsesorCanonico' -Expression (Get-CanonicalNameExpression -KeyReference "'trafico toyota matriz'[AsesorCanonicoKey]" -RawReference "'trafico toyota matriz'[Asesor]") -DataType ([Microsoft.AnalysisServices.Tabular.DataType]::String)

$model.RequestRefresh([Microsoft.AnalysisServices.Tabular.RefreshType]::Calculate)
$model.SaveChanges()

Add-Relationship -Model $model -Name 'REL_TM_OBJ_VENDEDOR' -FromTable 'Objetivos Toyota Matriz 2026' -FromColumn 'AsesorCanonicoKey' -ToTable 'd_Vendedor' -ToColumn 'TM_VENDEDOR_KEY'
Add-Relationship -Model $model -Name 'REL_TM_OBJ_AGENCIA' -FromTable 'Objetivos Toyota Matriz 2026' -FromColumn 'Agencia' -ToTable 'd_Agencia' -ToColumn 'AGENCIA'
Add-Relationship -Model $model -Name 'REL_TM_OBJ_MARCA' -FromTable 'Objetivos Toyota Matriz 2026' -FromColumn 'Marca' -ToTable 'd_Marca' -ToColumn 'LINEA DE NEGOCIO'
Add-Relationship -Model $model -Name 'REL_TM_OBJ_FECHA' -FromTable 'Objetivos Toyota Matriz 2026' -FromColumn 'PeriodoFecha' -ToTable 'd_Calendario' -ToColumn 'FECHA' -DatePartOnly
Add-Relationship -Model $model -Name 'REL_TM_CITAS_VENDEDOR' -FromTable 'NUEVO REGISTRO DE CITAS TOYOTA' -FromColumn 'AsesorCanonicoKey' -ToTable 'd_Vendedor' -ToColumn 'TM_VENDEDOR_KEY'
Add-Relationship -Model $model -Name 'REL_TM_CITAS_AGENCIA' -FromTable 'NUEVO REGISTRO DE CITAS TOYOTA' -FromColumn 'Agencia' -ToTable 'd_Agencia' -ToColumn 'AGENCIA'
Add-Relationship -Model $model -Name 'REL_TM_CITAS_MARCA' -FromTable 'NUEVO REGISTRO DE CITAS TOYOTA' -FromColumn 'Marca' -ToTable 'd_Marca' -ToColumn 'LINEA DE NEGOCIO'
Add-Relationship -Model $model -Name 'REL_TM_CITAS_FECHA' -FromTable 'NUEVO REGISTRO DE CITAS TOYOTA' -FromColumn 'FechaCita' -ToTable 'd_Calendario' -ToColumn 'FECHA' -DatePartOnly
Add-Relationship -Model $model -Name 'REL_TM_TRAF_VENDEDOR' -FromTable 'trafico toyota matriz' -FromColumn 'AsesorCanonicoKey' -ToTable 'd_Vendedor' -ToColumn 'TM_VENDEDOR_KEY'
Add-Relationship -Model $model -Name 'REL_TM_TRAF_AGENCIA' -FromTable 'trafico toyota matriz' -FromColumn 'Agencia' -ToTable 'd_Agencia' -ToColumn 'AGENCIA'
Add-Relationship -Model $model -Name 'REL_TM_TRAF_MARCA' -FromTable 'trafico toyota matriz' -FromColumn 'Marca' -ToTable 'd_Marca' -ToColumn 'LINEA DE NEGOCIO'
Add-Relationship -Model $model -Name 'REL_TM_TRAF_FECHA' -FromTable 'trafico toyota matriz' -FromColumn 'FechaCita' -ToTable 'd_Calendario' -ToColumn 'FECHA' -DatePartOnly
$model.SaveChanges()

foreach ($measureDef in $targetMeasureDefs) {
    Upsert-Measure -Table $measureTable -Name $measureDef.Name -Expression $measureDef.Expression -DisplayFolder $measureDef.Folder
}

Upsert-Measure -Table $measureTable -Name 'Dashboard_HTML_Hibrido_Toyota' -Expression $dash1Expression -DisplayFolder 'Dashboard HTML'
Upsert-Measure -Table $measureTable -Name 'Dashboard_HTML_Cards_Asesores_Toyota' -Expression $dash2Expression -DisplayFolder 'Dashboard HTML'

$model.RequestRefresh([Microsoft.AnalysisServices.Tabular.RefreshType]::Calculate)
$model.SaveChanges()

$summary = [PSCustomObject]@{
    Database = $db.Name
    Server = $ServerName
    TablesRestored = ($targetTables -join ', ')
    TMMeasures = $targetMeasureDefs.Count
    HtmlMeasures = 2
}

$summary | Format-List

$server.Disconnect()
