# Documentacion de Cambios Power BI Toyota Matriz

Fecha de actualizacion: 2026-04-03

## Estado final

La version final ya no usa la capa intermedia `SP_*`.

Esa capa se creo inicialmente para estructurar mejor SharePoint, pero luego se retiro porque Power BI Desktop siguio lanzando el error:

- `Non-null assertion failure: query`

La solucion aplicada fue migrar la misma logica limpia a las 3 tablas nativas de SharePoint que ya existian dentro del `PBIX`:

- `Objetivos Toyota Matriz 2026`
- `NUEVO REGISTRO DE CITAS TOYOTA`
- `trafico toyota matriz`

Por lo tanto, el estado vigente del modelo es:

- `SP_OBJETIVOS_TOYOTA_MATRIZ` eliminado
- `SP_CITAS_TOYOTA_MATRIZ` eliminado
- `SP_TRAFICO_TOYOTA_MATRIZ` eliminado
- `Consulta1` eliminado
- `Query1` eliminado
- medidas `TM_*` conservadas, pero apuntando a tablas nativas
- relaciones finales creadas sobre tablas nativas

## Alcance

Esta documentacion resume los cambios creados en el modelo abierto de Power BI `BI_ACLT_ASESORES.pbix` para el dashboard de `Toyota Matriz`.

El objetivo de estos cambios fue:

- incorporar 3 fuentes nuevas desde SharePoint
- conectar esas fuentes con el modelo semantico existente
- crear medidas nuevas para consumir objetivos y reales
- alimentar 2 dashboards HTML enfocados solo en `TOYOTA` + `MATRIZ`

## Tablas finales usadas

Las tablas finales que quedaron activas para Toyota Matriz son estas 3 tablas nativas:

1. `Objetivos Toyota Matriz 2026`
   - Fuente: SharePoint
   - Uso: objetivos mensuales por asesor
   - Estructura final:
     - `Anio`
     - `Mes`
     - `MesNumero`
     - `Asesor`
     - `Citas`
     - `PruebasManejo`
     - `Creditos`
     - `Tomas`
     - `Cotizaciones`
     - `Cierre`
     - `Reservas`
     - `Ventas`
     - `Trafico`
     - `Dispositivos`
     - `PeriodoFecha`
     - `Agencia`
     - `Marca`

2. `NUEVO REGISTRO DE CITAS TOYOTA`
   - Fuente: SharePoint
   - Uso: citas reales
   - Regla final de carga:
     - solo cuenta filas con `Asesor` y `FechaCita`
     - exige al menos un dato real en `Cliente`, `Cedula` o `Telefono`
   - Estructura final:
     - `Semana`
     - `Asesor`
     - `Cliente`
     - `Cedula`
     - `Telefono`
     - `FechaCita`
     - `HoraCita`
     - `VehiculoInteres`
     - `FormaCliente`
     - `EstadoCita`
     - `CitaEfectiva`
     - `NegocioEfectivo`
     - `ComentarioAsesor`
     - `MesHoja`
     - `Agencia`
     - `Marca`

3. `trafico toyota matriz`
   - Fuente: SharePoint
   - Uso: trafico real
   - Estructura final:
     - `FechaCita`
     - `HoraCita`
     - `Cedula`
     - `Apellidos`
     - `Nombres`
     - `Telefono`
     - `Asesor`
     - `Modelo`
     - `CitaCDN`
     - `CitaRecuperacion`
     - `TraficoOrganico`
     - `Observacion`
     - `MesHoja`
     - `Agencia`
     - `Marca`

## Medidas nuevas creadas

Las medidas nuevas se crearon en la tabla `DAX MEDIDAS`.

Carpeta de medidas:

- `Toyota Dashboard`

Lista de medidas:

1. `TM_CITAS_REAL_SP`
   - Cuenta las citas reales desde `NUEVO REGISTRO DE CITAS TOYOTA`

2. `TM_TRAFICO_REAL_SP`
   - Cuenta el trafico real desde `trafico toyota matriz`

3. `TM_OBJ_CITAS_SP`
   - Suma el objetivo de citas desde `Objetivos Toyota Matriz 2026`

4. `TM_OBJ_PRUEBAS_SP`
   - Suma el objetivo de pruebas de manejo

5. `TM_OBJ_CREDITOS_SP`
   - Suma el objetivo de creditos

6. `TM_OBJ_TOMAS_SP`
   - Suma el objetivo de tomas

7. `TM_OBJ_COTIZACIONES_SP`
   - Suma el objetivo de cotizaciones

8. `TM_OBJ_CIERRE_SP`
   - Suma el objetivo de cierre

9. `TM_OBJ_RESERVAS_SP`
   - Suma el objetivo de reservas

10. `TM_OBJ_VENTAS_SP`
    - Suma el objetivo de ventas

11. `TM_OBJ_TRAFICO_SP`
    - Suma el objetivo de trafico

12. `TM_OBJ_DISPOSITIVOS_SP`
    - Suma el objetivo de dispositivos

## Medidas HTML actualizadas

Se dejaron activas estas medidas HTML dentro de `DAX MEDIDAS`:

1. `Dashboard_HTML_Hibrido_Toyota`
   - Dashboard principal tipo tablero
   - Alcance fijo:
     - `TOYOTA`
     - `MATRIZ`
     - asesores definidos para Toyota Matriz

2. `Dashboard_HTML_Cards_Asesores_Toyota`
   - Dashboard alterno tipo cards por asesor
   - Alcance fijo:
     - `TOYOTA`
     - `MATRIZ`
     - asesores definidos para Toyota Matriz

Roster fijo vigente del dashboard:

- `ANDRES SOLIS`
- `GEOVANY SANCHEZ`
- `MARIO FERNANDO ORTIZ PARE`
- `VANESA SOLIS`

Nota:

- `MARCELO ARROYO` fue retirado del roster fijo porque la fuente viva de objetivos auditada ya no trae metas para ese asesor en el estado actual del SharePoint.

## Relaciones finales creadas

Las relaciones vigentes del modelo son estas:

1. `REL_TM_OBJ_VENDEDOR`
   - `Objetivos Toyota Matriz 2026[Asesor] -> d_Vendedor[VENDEDOR]`

2. `REL_TM_OBJ_AGENCIA`
   - `Objetivos Toyota Matriz 2026[Agencia] -> d_Agencia[AGENCIA]`

3. `REL_TM_OBJ_MARCA`
   - `Objetivos Toyota Matriz 2026[Marca] -> d_Marca[LINEA DE NEGOCIO]`

4. `REL_TM_OBJ_FECHA`
   - `Objetivos Toyota Matriz 2026[PeriodoFecha] -> d_Calendario[FECHA]`

5. `REL_TM_CITAS_VENDEDOR`
   - `NUEVO REGISTRO DE CITAS TOYOTA[Asesor] -> d_Vendedor[VENDEDOR]`

6. `REL_TM_CITAS_AGENCIA`
   - `NUEVO REGISTRO DE CITAS TOYOTA[Agencia] -> d_Agencia[AGENCIA]`

7. `REL_TM_CITAS_MARCA`
   - `NUEVO REGISTRO DE CITAS TOYOTA[Marca] -> d_Marca[LINEA DE NEGOCIO]`

8. `REL_TM_CITAS_FECHA`
   - `NUEVO REGISTRO DE CITAS TOYOTA[FechaCita] -> d_Calendario[FECHA]`

9. `REL_TM_TRAF_VENDEDOR`
   - `trafico toyota matriz[Asesor] -> d_Vendedor[VENDEDOR]`

10. `REL_TM_TRAF_AGENCIA`
    - `trafico toyota matriz[Agencia] -> d_Agencia[AGENCIA]`

11. `REL_TM_TRAF_MARCA`
    - `trafico toyota matriz[Marca] -> d_Marca[LINEA DE NEGOCIO]`

12. `REL_TM_TRAF_FECHA`
    - `trafico toyota matriz[FechaCita] -> d_Calendario[FECHA]`

## Archivos tecnicos relacionados

Estos archivos quedaron en la carpeta local del proyecto para soporte tecnico:

- `dashboard_html_hibrido_toyota.dax`
- `dashboard_html_cards_asesores_toyota.dax`
- `m_citas_toyota_matriz.m`
- `m_trafico_toyota_matriz.m`
- `aplicar_sharepoint_toyota_matriz.ps1`
- `migrar_sharepoint_nativo_toyota_matriz.ps1`
- `restaurar_dashboard_toyota_matriz_actual.ps1`
- `prompt_restauracion_dashboard_toyota_matriz.md`
- `auditoria_final_toyota_matriz_2026-04-03.md`
- `auditoria_completa_toyota_matriz_2026-04-02.md`
- `queries_sharepoint_corregidas_toyota_matriz.md`
- `analisis_integracion_sharepoint_toyota.md`

## Observaciones importantes

- La primera version trabajo con una capa `SP_*`, pero esa capa fue retirada por estabilidad.
- La solucion final reutiliza las tablas nativas que ya existian en Power Query.
- La query de citas se endurecio para excluir filas plantilla o vacias; por eso una fila sin cliente/contacto ya no suma como cita real.
- El proyecto ya cuenta con 3 archivos M dedicados para soporte y restauracion:
  - `m_objetivos_toyota_matriz.m`
  - `m_citas_toyota_matriz.m`
  - `m_trafico_toyota_matriz.m`
- Las medidas HTML dependen del contexto de `d_Calendario`, por eso el filtro recomendado de mes debe venir de esa dimension.
- Si en el futuro se renombran tablas o medidas, este archivo debe actualizarse para mantener trazabilidad.
