# Prompt Profesional Para Continuar La Integracion

Actua como arquitecto de datos, analista BI senior y disenador de dashboards ejecutivos en Power BI.

Contexto:

- Existe un modelo Power BI operativo llamado `BI_ACLT_ASESORES.pbix`.
- El dashboard objetivo es solo para `TOYOTA` `MATRIZ`.
- Solo deben considerarse estos asesores:
  - `ANDRES SOLIS`
  - `GEOVANY SANCHEZ`
  - `MARIO FERNANDO ORTIZ PARE`
  - `VANESA SOLIS`
- Las fuentes nuevas cargadas desde SharePoint son:
  - `NUEVO REGISTRO DE CITAS TOYOTA.xlsx`
  - `Objetivos Toyota Matriz 2026.xlsx`
  - `trafico toyota matriz .xlsx`
- Estas fuentes aun estan vacias o parcialmente llenas, pero deben quedar listas desde ahora para cuando el jefe de ventas las complete.

Objetivo:

Corregir el modelo semantico y dejarlo preparado para que el dashboard HTML y cualquier visual nativo de Power BI consuman correctamente datos reales y objetivos por mes.

Requisitos tecnicos:

1. No usar `Utilidad_Vendedor` como fuente de objetivos para este dashboard.
2. Usar `Objetivos Toyota Matriz 2026.xlsx` como futura fuente oficial de objetivos.
3. Corregir la importacion de `NUEVO REGISTRO DE CITAS TOYOTA` para que quede una tabla limpia por filas.
4. Corregir la importacion de `trafico toyota matriz` para que quede una tabla limpia por filas.
5. Excluir hojas `AUX`.
6. Agregar columnas fijas `Marca = TOYOTA` y `Agencia = MATRIZ` cuando sea necesario.
7. Relacionar las nuevas tablas con:
   - `d_Calendario`
   - `d_Vendedor`
   - `d_Agencia`
8. Homologar nombres de asesores exactamente con la dimension `d_Vendedor`.
9. Preparar medidas para:
   - objetivos por metrica
   - reales por metrica
   - comparacion `Real vs Objetivo`
10. Mantener un enfoque profesional, auditable y sin duplicar logica innecesaria.

Resultado esperado:

- Un modelo semantico limpio.
- Queries de SharePoint robustas y mantenibles.
- Un dashboard Toyota Matriz confiable, visualmente ejecutivo y sin errores de agregacion historica.
- Base replicable para una futura version Suzuki.
