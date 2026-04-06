# Analisis del modelo semantico para dashboard hibrido Toyota

## Objetivo
Construir un dashboard HTML moderno dentro de Power BI, usando una sola medida HTML, reaprovechando el modelo semantico nativo existente y dejando preparados los huecos que luego se completaran con SharePoint y/o Excel.

## Modelo analizado
- Archivo abierto: [BI_ACLT_ASESORES.pbix](C:/Users/Administrador/Downloads/BI_ACLT_ASESORES.pbix)
- Workspace tabular inspeccionado: `AnalysisServicesWorkspace_816c3aed-6aca-496f-af39-4c2d63aed6a8`
- Tablas principales detectadas:
  - `DAX MEDIDAS`
  - `d_Vendedor`
  - `d_Agencia`
  - `d_Marca`
  - `d_Calendario`
  - `COT_VEHICULOS_ACL`
  - `VEH_PRUEBAS_MANEJO_ACL`
  - `VEH_VENTAS_ACL`
  - `ING_EJECUTIVO_ACL`
  - `Utilidad_Vendedor`

## Lo que si sirve para el dashboard

### Filas por vendedor
- El modelo ya tiene dimension de vendedores en `d_Vendedor[VENDEDOR]`.
- Las tablas de cotizaciones, pruebas, ventas y recepciones ya estan relacionadas con `d_Vendedor`.
- Eso permite que una sola medida HTML arme filas dinamicas por asesor sin crear otra tabla visual.

### Medidas reutilizables
- `COTIZACIONES`
  - Formula: `DISTINCTCOUNT(COT_VEHICULOS_ACL[CEDULA_DEUDOR])`
- `Cantidad_test_drive`
  - Formula: `COUNTROWS(VEH_PRUEBAS_MANEJO_ACL)`
- `RECEPCIONES`
  - Formula: `SUM(ING_EJECUTIVO_ACL[AUX FLOTAS])`
- `UNIDADES`
  - Formula: `COUNTROWS(VEH_VENTAS_ACL)`
- `Ventas Financieras totales`
  - Formula: `[Ventas financieras nuevos] + [Ventas financieras usados]`
- `TASA CIERRE`
  - Formula: `DIVIDE([UNIDADES],[COTIZACIONES])`
- `UNIDADES REQUERIDAS VENDEDOR`
  - Formula: `SUM(Utilidad_Vendedor[OBJETIVO UNIDADES])`

## Lo que no conviene usar directamente
- `COTIZACIONES POR VENDEDOR`
  - Es un promedio derivado, no el valor real del vendedor en fila.
- `UNIDADES POR VENDEDOR`
  - Tambien es un promedio, no la venta real por fila.
- Las medidas de `TASA ...` sirven para KPI o columna de cierre, pero no para columnas que deben mostrarse como cantidades.

## Objetivos ya presentes en el modelo
- `Utilidad_Vendedor` ya viene desde SharePoint:
  - Origen detectado en Power Query:
    `https://autcarloslarrea.sharepoint.com/sites/objetivos_acl`
- Esa tabla ya trae:
  - `AGENCIA`
  - `ASESOR`
  - `OBJETIVO UTILIDAD`
  - `OBJETIVO UNIDADES`
  - `MES`
  - `Anio`

## Mapeo recomendado de columnas del tablero

### Ya cubiertas con el modelo actual
- `Pruebas de Manejo`
  - Real: `Cantidad_test_drive`
  - Objetivo: derivar desde cotizaciones objetivo x `OBJETIVO_TEST_DRIVE`
- `Creditos`
  - Real: `Ventas Financieras totales`
  - Objetivo: `UNIDADES REQUERIDAS VENDEDOR` x `OBJETIVO FINANCIERAS`
- `Tomas`
  - Real: `RECEPCIONES`
  - Objetivo: `UNIDADES REQUERIDAS VENDEDOR` x `OBJETIVO RECEPCION`
- `Cierre`
  - Real: `TASA CIERRE`
  - Objetivo: `OBJETIVO CIERRE`
- `Ventas`
  - Real: `UNIDADES`
  - Objetivo: `UNIDADES REQUERIDAS VENDEDOR`
- `Cotizaciones`
  - Real: `COTIZACIONES`
  - Objetivo: `UNIDADES REQUERIDAS VENDEDOR / OBJETIVO CIERRE`

### Faltantes para segunda fase
- `Citas`
  - No existe medida ni tabla detectada en este modelo.
  - Debe entrar por Excel/SharePoint.
- `Reservas`
  - No existe medida ni tabla detectada en este modelo.
  - Debe entrar por Excel/SharePoint.
- `Trafico`
  - No existe dentro de este modelo principal.
  - Hay otro modelo aparte de trafico, pero todavia no forma parte de `BI_ACLT_ASESORES`.

### KPI laterales faltantes
- `SSI`
- `NPS`
- `IKIGAI`
- `Proceso de Ventas`

No se detectaron medidas con esos nombres en el modelo inspeccionado.

## Decision tecnica
- Primera version del dashboard:
  - Se construye con una sola medida HTML.
  - Reutiliza el modelo existente.
  - Renderiza filas por vendedor + total agencia.
  - Deja `Citas`, `Reservas`, `Tráfico` y los 4 KPI laterales como pendientes visuales.
- Segunda version:
  - Se agrega carpeta/lista de SharePoint.
  - Se crean medidas faltantes.
  - Se reemplazan los placeholders del HTML sin rehacer el dashboard.

## Recomendacion de implementacion
- Visual sugerido en Power BI:
  - `HTML Content` o visual equivalente que renderice HTML desde una medida.
- Filtros recomendados para la pagina:
  - `d_Agencia[AGENCIA]`
  - `d_Marca[LINEA DE NEGOCIO]`
  - `d_Calendario[Year]`
  - `d_Calendario[Name Month Short]`

## Entregable creado
- Medida lista para pegar: [dashboard_html_hibrido_toyota.dax](C:/xampp/htdocs/teletrabajo/dashboard_html_hibrido_toyota.dax)
