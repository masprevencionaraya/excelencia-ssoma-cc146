# Excelencia SSOMA · CC-146

Tablero de indicadores OKR/KPI SSOMA 2026 del centro de trabajo **CC-146** de Salfa Montajes,
con los criterios de evaluación de la matriz corporativa SalfaCorp. Replica el diseño del tablero
consolidado de Salfa Montajes, dedicado solo a este centro.

## Contenido

| Ruta | Qué es |
|---|---|
| `index.html` | El tablero (se publica con GitHub Pages). Se genera, no se edita a mano. |
| `planilla/Matriz OKR-KPI 2026 - CC-146.xlsx` | Planilla de carga: 28 indicadores, 4 focos, 12 meses. |
| `herramientas/generar_tablero.py` | Lee la planilla y escribe `index.html`. |
| `herramientas/plantilla.html` | Diseño del tablero; el generador inserta los datos en `__DATOS__`. |
| `herramientas/crear_planilla.py` | Vuelve a crear la planilla vacía desde `herramientas/catalogo.json` (metas y ponderaciones base). |

## Actualizar el tablero cada mes

1. Abra la planilla y complete **Meses** (dotación, LMG) y **Registro mensual** (Aplica, Real).
2. Cambie **Incluir en tablero** a «Sí» en los meses completos y guarde.
3. Suba la planilla al repositorio (en GitHub: *Add file → Upload files*, misma ruta y nombre).
4. La acción **Generar tablero** actualiza `index.html` sola en uno o dos minutos.

Para generarlo en un computador: `pip install openpyxl` y luego `python herramientas/generar_tablero.py`.

## Cómo se calcula

- Puntaje de cada indicador según su regla (hoja *Indicadores*): proporcional a la meta,
  proporcional al real, o «cumple si real ≤ meta». «Sin eventos» entrega el puntaje completo y
  «No» saca el indicador del foco ese mes.
- Cada foco = suma de puntajes ÷ ponderación de los indicadores que aplican.
- Excelencia SSOMA = promedio de los 4 focos (Alertas Tempranas, Gestión Preventiva,
  Aprendizaje Continuo, Excelencia en la Gestión). Meta 95 %.
- El año es el promedio de los meses incluidos.

Las reglas se validaron contra el tablero consolidado: con los datos de CC-141 (julio a octubre)
el generador reproduce exactamente sus notas (91,1 %, 96,5 %, 96,8 % y 96,8 %).

Salfa Montajes S.A. · Uso interno.
