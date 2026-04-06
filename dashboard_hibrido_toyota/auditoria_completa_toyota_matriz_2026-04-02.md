# Auditoria Completa Toyota Matriz

Fecha de auditoria: 2 de abril de 2026

## Resumen ejecutivo

El modelo `BI_ACLT_ASESORES.pbix` tiene dos realidades distintas:

- Las metricas historicas de negocio que ya existian en el modelo si estan conectadas y si devuelven datos reales para 2026.
- Las tres nuevas tablas de SharePoint para `Objetivos`, `Citas` y `Trafico` si estan cargadas, pero todavia no estan listas para alimentar dashboards porque dos entraron mal transformadas y ninguna esta integrada semanticamente de forma completa.

## Hallazgos criticos

### 1. Las tres tablas de SharePoint si estan importadas, pero no estan listas para negocio

Tablas detectadas en el modelo:

- `NUEVO REGISTRO DE CITAS TOYOTA`
- `Objetivos Toyota Matriz 2026`
- `trafico toyota matriz`

Conteos actuales dentro del modelo:

- `NUEVO REGISTRO DE CITAS TOYOTA`: `1489` filas
- `Objetivos Toyota Matriz 2026`: `40` filas
- `trafico toyota matriz`: `1487` filas

Conclusion:

- `Objetivos` si tiene estructura utilizable, aunque con ruido.
- `Citas` y `Trafico` estan infladas por filas vacias, hojas auxiliares y rangos ocultos de Excel.

### 2. `Citas` y `Trafico` estan mal transformadas desde Power Query

`NUEVO REGISTRO DE CITAS TOYOTA` tiene columnas como:

- `Marzo`
- `Column3` ... `Column30`
- `Marzo_1`
- `Sheet`
- `false`

`trafico toyota matriz` tiene columnas como:

- `Source.Name`
- `Name`
- `Data.Column1` ... `Data.Column12`
- `Item`
- `Kind`
- `Hidden`

Se confirmo que ambas queries estan trayendo tambien:

- hojas auxiliares `AUX`
- rangos ocultos tipo `_xlnm._FilterDatabase`
- filas completamente vacias
- encabezados como si fueran datos

Conclusion:

- Hoy no se pueden usar en medidas confiables.
- Primero hay que limpiarlas en Power Query.

### 3. `Objetivos Toyota Matriz 2026` entro mejor, pero sigue incompleta para modelo semantico

Columnas actuales en el modelo:

- `Año`
- `Mes`
- `Asesor`
- `Trafico`
- `Citas`
- `Pruebas de Manejo`
- `Créditos`
- `Tomas`
- `Cotizaciones`
- `Cierre`
- `Reservas`
- `Ventas`
- `Dispositivos`

Tambien arrastra columnas basura:

- `Objetivos Toyota Matriz 2026.xlsx`
- `2026`
- `2026_1`
- `Sheet`
- `false`

Relaciones actuales:

- `Objetivos Toyota Matriz 2026[Año] -> Aux anio objetivos[Año]`

No existen relaciones con:

- `d_Vendedor`
- `d_Agencia`
- `d_Marca`
- `d_Calendario` por fecha o periodo completo

Conclusion:

- Es la fuente correcta para metas futuras.
- Aun no esta lista para filtrar bien por mes + asesor + marca + agencia.

### 4. Los dashboards HTML nuevos no consumen todavia las tablas nuevas de SharePoint

Se revisaron las medidas del modelo y hoy no existe ninguna medida que referencie:

- `NUEVO REGISTRO DE CITAS TOYOTA`
- `Objetivos Toyota Matriz 2026`
- `trafico toyota matriz`

Eso significa:

- cargar la carpeta a SharePoint no hizo que el dashboard cambie automaticamente
- todavia falta modelado y medidas nuevas

### 5. Las metricas reales del dashboard si salen de fuentes correctas del modelo historico

Medidas reales verificadas:

- `UNIDADES = COUNTROWS(VEH_VENTAS_ACL)`
- `COTIZACIONES = DISTINCTCOUNT(COT_VEHICULOS_ACL[CEDULA_DEUDOR])`
- `Cantidad_test_drive = COUNTROWS(VEH_PRUEBAS_MANEJO_ACL)`
- `Ventas Financieras totales = [Ventas financieras nuevos] + [Ventas financieras usados]`
- `RECEPCIONES = SUM(ING_EJECUTIVO_ACL[AUX FLOTAS])`

Relaciones confirmadas:

- ventas, cotizaciones, pruebas, ingresos y financieros si estan conectados a `d_Vendedor`, `d_Agencia`, `d_Calendario` y, salvo cotizaciones, tambien a `d_Marca`

Conclusion:

- Los datos reales del dashboard no estan inventados.
- Si una card muestra cero o blanco, hoy eso responde al dato del modelo.

### 6. Para abril de 2026 el modelo actual devuelve muy poca actividad en esos 4 asesores

Filtro auditado:

- Marca: `TOYOTA`
- Agencia: `MATRIZ`
- Asesores:
  - `MARCELO ARROYO`
  - `GEOVANY SANCHEZ`
  - `MARIO FERNANDO ORTIZ PARE`
  - `VANESA SOLIS`

Resultado actual para `abr 2026`:

- `Cotizaciones`: si devuelve datos
- `Ventas`: cero o blanco
- `Pruebas`: cero o blanco
- `Creditos`: cero o blanco
- `Tomas`: cero o blanco

Conclusion:

- Si hoy ves cards casi vacias en abril, no es un fallo del HTML.
- Es el dato que existe en el modelo para ese periodo.

### 7. Los Excel locales de ejemplo no coinciden 100% con lo que hoy esta en el modelo

Archivos revisados:

- [NUEVO REGISTRO DE CITAS TOYOTA.xlsx](C:/xampp/htdocs/teletrabajo/sharepointejemplo/NUEVO%20REGISTRO%20DE%20CITAS%20TOYOTA.xlsx)
- [Objetivos Toyota Matriz 2026.xlsx](C:/xampp/htdocs/teletrabajo/sharepointejemplo/Objetivos%20Toyota%20Matriz%202026.xlsx)
- [trafico toyota matriz .xlsx](C:/xampp/htdocs/teletrabajo/sharepointejemplo/trafico%20toyota%20matriz%20.xlsx)

Hallazgos:

- `Objetivos Toyota Matriz 2026.xlsx` local tiene `40` filas de objetivos, pero hoy esta en blanco en sus metricas.
- Sin embargo, el modelo vivo si muestra valores en marzo para esa tabla.
- Eso indica una de estas dos situaciones:
  - el archivo de SharePoint no coincide con el archivo local de ejemplo
  - el modelo no esta refrescado contra exactamente el mismo archivo que revisaste localmente

Conclusion:

- no se debe asumir que la carpeta local `sharepointejemplo` es un espejo exacto del archivo online actual

## Evidencia de los Excel locales

### Citas local

Carga limpia esperada desde el archivo local:

- `9` filas utiles
- una fila de ejemplo en cada hoja mensual de abril a diciembre
- `Marzo` vacio
- hoja `AUX` no debe importarse

### Trafico local

Carga limpia esperada desde el archivo local:

- `0` filas utiles
- solo encabezados en hojas mensuales
- hoja `AUX` no debe importarse

### Objetivos local

Carga limpia esperada desde el archivo local:

- `40` filas utiles
- todas las metricas vacias por ahora
- incluye `ANDRES SOLIS`, que no forma parte del scope final del dashboard pedido

## Estado del dashboard HTML

Medidas personalizadas auditadas:

- `DAX MEDIDAS[Dashboard_HTML_Hibrido_Toyota]`
- `DAX MEDIDAS[Dashboard_HTML_Cards_Asesores_Toyota]`

Estado correcto actual:

- filtran solo `TOYOTA`
- filtran solo `MATRIZ`
- filtran solo:
  - `MARCELO ARROYO`
  - `GEOVANY SANCHEZ`
  - `MARIO FERNANDO ORTIZ PARE`
  - `VANESA SOLIS`
- no usan `Utilidad_Vendedor` como objetivo
- dejan `Pend.` donde todavia no existe fuente valida conectada

## Riesgos actuales

### Riesgo alto

Las tablas nuevas de SharePoint todavia no alimentan el dashboard. Si el jefe llena esos Excel hoy, el dashboard no reflejara `Objetivos`, `Citas` ni `Trafico` hasta corregir queries, relaciones y medidas.

### Riesgo medio

`Objetivos Toyota Matriz 2026` incluye `ANDRES SOLIS`. Si luego se conecta directo a objetivos, el total puede contaminarse si no se filtra por los 4 asesores definidos.

### Riesgo medio

Si se relaciona `Mes` solo contra `Name Month Short`, se vuelve un filtro debil. Lo correcto es crear un identificador de periodo tipo `YYYY-MM`.

## Conclusion final

La auditoria confirma esto:

1. El dashboard HTML si esta leyendo metricas reales correctas del modelo historico.
2. Las nuevas tablas de SharePoint si estan dentro del PBIX, pero todavia no sirven para negocio.
3. `Citas` y `Trafico` estan mal cargadas desde Power Query.
4. `Objetivos` esta medio rescatada, pero mal relacionada.
5. El siguiente paso correcto no es tocar el diseño; es corregir las 3 queries y luego crear medidas nuevas para que el dashboard empiece a consumir esas fuentes.
