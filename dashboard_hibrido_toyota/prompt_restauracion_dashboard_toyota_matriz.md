# Prompt Restauracion Dashboard Toyota Matriz

Objetivo:

Restaurar en el modelo activo de Power BI el dashboard operativo de `Toyota Matriz` usando las fuentes de SharePoint y el modelo semantico existente.

Alcance esperado:

- recrear las tablas:
  - `Objetivos Toyota Matriz 2026`
  - `NUEVO REGISTRO DE CITAS TOYOTA`
  - `trafico toyota matriz`
- recrear las medidas `TM_*`
- recrear las relaciones `REL_TM_*`
- restaurar las medidas:
  - `Dashboard_HTML_Hibrido_Toyota`
  - `Dashboard_HTML_Cards_Asesores_Toyota`
- limitar la logica del dashboard a:
  - `TOYOTA`
  - `MATRIZ`
  - `ANDRES SOLIS`
  - `GEOVANY SANCHEZ`
  - `MARIO FERNANDO ORTIZ PARE`
  - `VANESA SOLIS`

Criterios de calidad:

- no usar `Utilidad_Vendedor` como objetivo
- usar SharePoint para `Objetivos`, `Citas` y `Trafico`
- mantener un layout ejecutivo, compacto y sin scroll
- dejar trazabilidad tecnica en la carpeta `dashboard_hibrido_toyota`
