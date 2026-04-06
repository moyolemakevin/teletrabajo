# Auditoria Final Toyota Matriz

Fecha: 2026-04-03

## Estado auditado

Se audito el modelo activo de Power BI `BI_ACLT_ASESORES` y los archivos tecnicos de soporte en la carpeta `dashboard_hibrido_toyota`.

## Resultado ejecutivo

- Tablas nativas SharePoint activas:
  - `Objetivos Toyota Matriz 2026`
  - `NUEVO REGISTRO DE CITAS TOYOTA`
  - `trafico toyota matriz`
- Relaciones activas del bloque Toyota Matriz:
  - `12`
- Medidas activas del bloque Toyota Matriz:
  - `12` medidas `TM_*`
  - `2` medidas HTML
- Tablas tecnicas con error eliminadas:
  - `Consulta1`
  - `Query1`

## Roster final validado

El roster fijo vigente del dashboard queda alineado con la fuente viva de objetivos:

- `ANDRES SOLIS`
- `GEOVANY SANCHEZ`
- `MARIO FERNANDO ORTIZ PARE`
- `VANESA SOLIS`

Se reemplazo a `MARCELO ARROYO` porque la tabla `Objetivos Toyota Matriz 2026` no trae objetivos para ese asesor en el estado actual del SharePoint auditado.

## Validaciones funcionales

- `TM_OBJ_VENTAS_SP = 37`
- `TM_OBJ_CITAS_SP = 74`
- `TM_CITAS_REAL_SP = 0`
- `TM_TRAFICO_REAL_SP = 0`

Validacion de consistencia:

- objetivos marzo 2026 con el roster final del dashboard:
  - `Ventas = 37`
  - `Citas = 74`

Esto elimina el subreporte que existia cuando el roster incluia `MARCELO ARROYO`.

## Hallazgo resuelto en citas

Se endurecio la logica de `NUEVO REGISTRO DE CITAS TOYOTA` para que una fila solo cuente como cita real cuando cumpla estas condiciones:

- `Asesor` no vacio
- `FechaCita` valida
- al menos uno de estos campos con dato real:
  - `Cliente`
  - `Cedula`
  - `Telefono`

Resultado actual auditado:

- el archivo cargado hoy contiene filas plantilla sin datos reales de cliente/contacto
- por eso `TM_CITAS_REAL_SP` queda correctamente en `0`
- cuando ingresen citas reales en el Excel y se actualice el modelo, esas filas si se reflejaran en el dashboard

## Hallazgo pendiente de datos

La tabla `trafico toyota matriz` esta tecnicamente correcta dentro del modelo, pero actualmente carga sin filas utiles.

Impacto:

- los KPIs de trafico muestran `0`
- no es un fallo de relaciones ni de medidas
- el siguiente punto a revisar, si se quiere cerrar al 100%, es la fuente o estructura del archivo de trafico en SharePoint

## Soporte tecnico vigente

Archivos vigentes para mantenimiento:

- `restaurar_dashboard_toyota_matriz_actual.ps1`
- `dashboard_html_hibrido_toyota.dax`
- `dashboard_html_cards_asesores_toyota.dax`
- `m_objetivos_toyota_matriz.m`
- `m_citas_toyota_matriz.m`
- `m_trafico_toyota_matriz.m`
- `documentacion_cambios_powerbi_toyota_matriz.md`
- `prompt_restauracion_dashboard_toyota_matriz.md`

## Nota de version

Los archivos historicos mas antiguos de analisis o auditoria pueden mencionar el roster anterior con `MARCELO ARROYO`. El estado vigente y correcto es el documentado en esta auditoria final.
