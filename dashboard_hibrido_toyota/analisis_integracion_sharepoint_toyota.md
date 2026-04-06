# Analisis General Power BI + SharePoint Toyota Matriz

## Estado actual del modelo

El modelo `BI_ACLT_ASESORES.pbix` ya contiene las tablas historicas del negocio y tambien las tres tablas nuevas cargadas desde SharePoint:

- `NUEVO REGISTRO DE CITAS TOYOTA`
- `Objetivos Toyota Matriz 2026`
- `trafico toyota matriz`

El dashboard HTML `Dashboard_HTML_Hibrido_Toyota` ya quedo limitado a:

- Marca: `TOYOTA`
- Agencia: `MATRIZ`
- Asesores:
  - `MARCELO ARROYO`
  - `GEOVANY SANCHEZ`
  - `MARIO FERNANDO ORTIZ PARE`
  - `VANESA SOLIS`

Tambien se elimino el uso de `Utilidad_Vendedor` como fuente de objetivos dentro del dashboard, porque esa no es la fuente correcta para este proyecto.

## Hallazgo critico

Las tres tablas nuevas de SharePoint si estan cargadas en el modelo, pero dos de ellas entraron mal estructuradas desde Power Query. El problema no es el Excel; el problema es la transformacion M que se aplico al combinar archivos/hojas.

## Diagnostico por tabla

### 1. `Objetivos Toyota Matriz 2026`

Es la tabla correcta para objetivos del nuevo dashboard.

Columnas actuales en el modelo:

- `Año`
- `Mes `
- `Asesor`
- `Citas`
- `Pruebas de Manejo`
- `Créditos`
- `Tomas`
- `Cotizaciones`
- `Cierre`
- `Reservas`
- `Ventas`
- `Tráfico`
- `Dispositivos`

Problemas detectados:

- Entraron columnas basura por una promocion de encabezados incorrecta:
  - `Objetivos Toyota Matriz 2026.xlsx`
  - `2026`
  - `2026_1`
  - `false`
- Solo tiene una relacion:
  - `Objetivos Toyota Matriz 2026[Año] -> Aux anio objetivos[Año]`
- No esta relacionada aun con:
  - `d_Calendario` por mes
  - `d_Vendedor` por asesor
  - `d_Agencia` por agencia

Conclusión:

Esta tabla es rescatable y debe convertirse en la fuente oficial de objetivos del tablero.

### 2. `NUEVO REGISTRO DE CITAS TOYOTA`

Esta tabla entro mal combinada.

Columnas actuales en el modelo:

- `NUEVO REGISTRO DE CITAS TOYOTA.xlsx`
- `Marzo`
- `Column3` ... `Column30`
- `Marzo_1`
- `Sheet`
- `false`

Problema tecnico:

Se expandio el contenido del workbook y se promovieron encabezados demasiado pronto, mezclando:

- nombre del archivo
- nombre de la hoja
- contenido real de la hoja
- metadatos del workbook

Conclusión:

No esta lista para usarse en medidas. Debe rehacerse la query para:

- expandir hojas
- filtrar solo `Kind = Sheet`
- excluir `AUX`
- promover encabezados dentro de cada hoja
- agregar columna `Mes`
- combinar hojas en una sola tabla normalizada

### 3. `trafico toyota matriz`

Esta tabla tambien entro mal estructurada.

Columnas actuales en el modelo:

- `Source.Name`
- `Name`
- `Data.Column1` ... `Data.Column12`
- `Item`
- `Kind`
- `Hidden`

Problema tecnico:

La query se quedo en la expansion cruda del workbook y nunca hizo:

- promocion final de encabezados
- limpieza de primera columna vacia
- estandarizacion de mes por hoja
- filtro de hoja `AUX`

Conclusión:

No esta lista para modelo semantico. Debe rehacerse igual que citas, pero con estructura de trafico.

## Lectura de los Excel entregados

### `Objetivos Toyota Matriz 2026.xlsx`

Es la estructura correcta para objetivos futuros.

Campos esperados:

- `Año`
- `Mes`
- `Asesor`
- `Citas`
- `Pruebas de Manejo`
- `Créditos`
- `Tomas`
- `Cotizaciones`
- `Cierres`
- `Reservas`
- `Ventas`
- `Tráfico`
- `Dispositivos`

Recomendacion:

- agregar una columna fija `Agencia = MATRIZ`
- agregar una columna fija `Marca = TOYOTA`
- homologar nombres de asesor desde el origen

### `NUEVO REGISTRO DE CITAS TOYOTA.xlsx`

Sirve para la metrica real de `Citas`.

Campos utiles:

- `ASESOR`
- `FECHA CITA`
- `HORA DE CITA`
- `ESTADO DE CITA`
- `CITA EFECTIVA`
- `NEGOCIO EFECTIVO`

### `trafico toyota matriz .xlsx`

Sirve para la metrica real de `Tráfico`.

Campos utiles:

- `FECHA CITA`
- `ASESOR`
- `MODELO`
- `Cita CDN`
- `Cita Recuperación`
- `Trafico Organico`
- `OBSERVACION`

## Reglas de modelado recomendadas

### Dimensiones

Reutilizar dimensiones existentes:

- `d_Calendario`
- `d_Vendedor`
- `d_Agencia`
- `d_Marca`

### Tablas nuevas corregidas

#### `f_objetivos_toyota_matriz`

Columnas objetivo:

- `Año`
- `Mes`
- `Asesor`
- `Agencia`
- `Marca`
- `Citas`
- `Pruebas de Manejo`
- `Créditos`
- `Tomas`
- `Cotizaciones`
- `Cierres`
- `Reservas`
- `Ventas`
- `Tráfico`
- `Dispositivos`

#### `f_citas_toyota_matriz`

Columnas objetivo:

- `Fecha`
- `Mes`
- `Año`
- `Asesor`
- `Agencia`
- `Marca`
- `Estado Cita`
- `Cita Efectiva`
- `Negocio Efectivo`

#### `f_trafico_toyota_matriz`

Columnas objetivo:

- `Fecha`
- `Mes`
- `Año`
- `Asesor`
- `Agencia`
- `Marca`
- `Cita CDN`
- `Cita Recuperación`
- `Trafico Organico`

## Relacionamiento recomendado

- `f_objetivos_toyota_matriz[Asesor] -> d_Vendedor[VENDEDOR]`
- `f_objetivos_toyota_matriz[Mes/Año] -> d_Calendario`
- `f_objetivos_toyota_matriz[Agencia] -> d_Agencia[AGENCIA]`

- `f_citas_toyota_matriz[Asesor] -> d_Vendedor[VENDEDOR]`
- `f_citas_toyota_matriz[Fecha] -> d_Calendario[FECHA]`
- `f_citas_toyota_matriz[Agencia] -> d_Agencia[AGENCIA]`

- `f_trafico_toyota_matriz[Asesor] -> d_Vendedor[VENDEDOR]`
- `f_trafico_toyota_matriz[Fecha] -> d_Calendario[FECHA]`
- `f_trafico_toyota_matriz[Agencia] -> d_Agencia[AGENCIA]`

## Diseño correcto del dashboard

### Lo que si debe mostrar

- Reales del modelo actual para:
  - `Pruebas de Manejo`
  - `Créditos`
  - `Tomas`
  - `Cotizaciones`
  - `Ventas`
  - `Cierre`
- Reales nuevos desde SharePoint para:
  - `Citas`
  - `Tráfico`
- Objetivos nuevos desde SharePoint para:
  - todas las columnas del tablero

### Lo que no debe volver a usar

- `Utilidad_Vendedor`
- objetivo heredado de `UNIDADES REQUERIDAS VENDEDOR`

## Prioridad de implementacion

1. Corregir Power Query de las 3 tablas nuevas.
2. Relacionarlas con calendario, vendedor y agencia.
3. Crear medidas nuevas de objetivos desde `Objetivos Toyota Matriz 2026`.
4. Crear medidas reales de `Citas` y `Tráfico`.
5. Reemplazar `Pend.` del dashboard HTML con esas medidas nuevas.

## Riesgos si no se corrige antes

- Objetivos historicos mal acumulados.
- Mes incorrecto por no tener contexto univoco.
- Asesores no homologados.
- Conteos errados por hojas AUX o encabezados mal promovidos.
- Visuales correctos en apariencia pero incorrectos en dato.

## Decision recomendada

No seguir avanzando con objetivos dentro del dashboard hasta corregir las queries de SharePoint. El siguiente paso profesional no es DAX; es Power Query + modelado.
