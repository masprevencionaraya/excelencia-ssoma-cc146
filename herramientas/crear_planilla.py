"""Crea la planilla «Matriz OKR-KPI 2026 - CC-146.xlsx» (vacía, lista para cargar datos).

Uso:  python herramientas/crear_planilla.py herramientas/catalogo.json "planilla/Matriz OKR-KPI 2026 - CC-146.xlsx"
El catálogo trae los 28 indicadores con su foco, tipo, meta y ponderación base.
"""
import json, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule

CAT = json.load(open(sys.argv[1], encoding="utf-8"))["cat"]
OUT = sys.argv[2]

F = "Arial"
NAVY, COBRE, LIGHT, INPUT, GRIS = "23343D", "B5562B", "EEF2F4", "FFF2CC", "6B7B84"
FOCOS = {"AT": "Alertas Tempranas", "GP": "Gestión Preventiva", "AC": "Aprendizaje Continuo", "EG": "Excelencia en la Gestión"}
MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]
REGLA = {"precur": "Cumple si real ≤ meta", "ad_paes": "Proporcional al real"}
PROP = "Proporcional a la meta"
thin = Side(style="thin", color="C9D3D8")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)


def st(c, bold=False, color="1D262B", size=10, fill=None, h="left", wrap=True, italic=False, fmt=None, border=True):
    c.font = Font(name=F, bold=bold, color=color, size=size, italic=italic)
    c.alignment = Alignment(horizontal=h, vertical="center", wrap_text=wrap)
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    if border:
        c.border = BOX
    if fmt:
        c.number_format = fmt


def head(ws, row, titles, widths=None):
    for j, t in enumerate(titles):
        st(ws.cell(row, 2 + j, t), bold=True, color="FFFFFF", fill=NAVY, h="center")
    ws.row_dimensions[row].height = 32
    if widths:
        for j, w in enumerate(widths):
            ws.column_dimensions[openpyxl.utils.get_column_letter(2 + j)].width = w


def title(ws, text, sub):
    ws.column_dimensions["A"].width = 2
    ws["B1"] = text
    st(ws["B1"], bold=True, size=15, border=False, wrap=False)
    ws["B2"] = sub
    st(ws["B2"], italic=True, color=GRIS, border=False, wrap=False)
    ws.sheet_view.showGridLines = False


wb = openpyxl.Workbook()
ins = wb.active
ins.title = "Instrucciones"
gen = wb.create_sheet("Datos generales")
ind = wb.create_sheet("Indicadores")
mes = wb.create_sheet("Meses")
reg = wb.create_sheet("Registro mensual")
res = wb.create_sheet("Resumen")
lis = wb.create_sheet("Listas")

# ---- Listas ----
for i, v in enumerate(["Sí", "No", "Sin eventos"]):
    lis.cell(2 + i, 1, v)
for i, v in enumerate(["Sí", "No"]):
    lis.cell(2 + i, 2, v)
lis["A1"], lis["B1"] = "Aplica", "Incluir"
lis.sheet_state = "hidden"

# ---- Datos generales ----
title(gen, "Datos generales del centro de trabajo", "Celdas amarillas: completar. El nombre de la obra aparece como subtítulo en el tablero.")
gen.column_dimensions["B"].width = 30
gen.column_dimensions["C"].width = 60
for i, (k, v) in enumerate([("Centro de trabajo", "CC-146"), ("Nombre de la obra / contrato", ""), ("Empresa", "Salfa Montajes S.A."), ("Mandante / división", ""), ("Año", 2026), ("Meta Excelencia SSOMA", 0.95)]):
    r = 4 + i
    st(gen.cell(r, 2, k), bold=True, fill=LIGHT)
    c = gen.cell(r, 3, v)
    st(c, fill=INPUT if i in (1, 3) else None, fmt="0%" if i == 5 else None)

# ---- Indicadores ----
title(ind, "Catálogo de indicadores OKR · KPI 2026", "Meta y ponderación base de cada indicador (tomadas del tablero de referencia, octubre 2026). Se copian a cada mes del Registro mensual.")
head(ind, 4, ["N°", "ID", "Foco", "Indicador", "Tipo", "Regla de puntaje", "Meta base", "Ponderación base"], [5, 11, 24, 40, 11, 22, 11, 13])
for i, k in enumerate(CAT):
    r = 5 + i
    vals = [i + 1, k["id"], FOCOS[k["foco"]], k["nombre"], "Porcentaje" if k["tipo"] == "pct" else "Número", REGLA.get(k["id"], PROP), k["meta"], k["pond"]]
    for j, v in enumerate(vals):
        c = ind.cell(r, 2 + j, v)
        fmt = None
        if j == 6:
            fmt = "0%" if k["tipo"] == "pct" else "0"
        if j == 7:
            fmt = "0%"
        st(c, h="center" if j not in (2, 3) else "left", fmt=fmt)
r = 5 + len(CAT) + 1
st(ind.cell(r, 4, "Suma de ponderaciones por foco"), bold=True, fill=LIGHT)
for i, (fid, fn) in enumerate(FOCOS.items()):
    st(ind.cell(r + 1 + i, 4, fn), fill=LIGHT)
    c = ind.cell(r + 1 + i, 9, f'=SUMIF($D$5:$D${4 + len(CAT)},"{fn}",$I$5:$I${4 + len(CAT)})')
    st(c, h="center", fmt="0%", bold=True)
ind.cell(r + 6, 2, "Gestión Preventiva suma 110 % en la base porque incluye el simulacro documental (10 %), que solo aplica algunos meses. El foco se calcula sobre la ponderación de los indicadores que aplican en el mes.")
st(ind.cell(r + 6, 2), italic=True, color=GRIS, border=False, wrap=False)
ind.freeze_panes = "B5"

# ---- Meses ----
title(mes, "Meses del año", "Marque «Sí» en Incluir cuando el mes esté completo; solo esos meses entran al tablero.")
head(mes, 4, ["N°", "Mes", "Incluir en tablero", "Dotación (N° trabajadores)", "Integrantes LMG Central", "Integrantes LMG Operativa", "Indicadores sin dato real"], [5, 14, 12, 16, 14, 14, 14])
dv_inc = DataValidation(type="list", formula1="=Listas!$B$2:$B$3", allow_blank=True)
mes.add_data_validation(dv_inc)
REG0 = 5
NREG = 12 * len(CAT)
REG1 = REG0 + NREG - 1
for i, m in enumerate(MESES):
    r = 5 + i
    st(mes.cell(r, 2, i + 1), h="center")
    st(mes.cell(r, 3, m), bold=True)
    c = mes.cell(r, 4, "No")
    st(c, fill=INPUT, h="center")
    dv_inc.add(c.coordinate)
    for col in (5, 6, 7):
        st(mes.cell(r, col), fill=INPUT, h="center", fmt="0")
    f = f"=COUNTIFS('Registro mensual'!$B${REG0}:$B${REG1},C{r},'Registro mensual'!$H${REG0}:$H${REG1},\"Sí\",'Registro mensual'!$K${REG0}:$K${REG1},\"\")"
    st(mes.cell(r, 8, f), h="center")
mes.conditional_formatting.add("H5:H16", CellIsRule(operator="greaterThan", formula=["0"], font=Font(name=F, bold=True, color="C0392B")))
mes.freeze_panes = "B5"

# ---- Registro mensual ----
title(reg, "Registro mensual de indicadores · CC-146", "Una fila por indicador y mes. Complete Aplica, Real y, si cambian, Meta y Ponderación. Use el filtro de la columna Mes.")
head(reg, 4, ["Mes", "N° mes", "Foco", "ID", "Indicador", "Aplica", "Meta", "Ponderación", "Real", "Puntaje", "Logro", "Estado", "Observación"], [12, 7, 22, 10, 38, 12, 10, 12, 11, 10, 10, 12, 36])
dv_ap = DataValidation(type="list", formula1="=Listas!$A$2:$A$4", allow_blank=False, error="Elija Sí, No o Sin eventos.")
reg.add_data_validation(dv_ap)
r = REG0
for n, m in enumerate(MESES, start=1):
    for k in CAT:
        pct = k["tipo"] == "pct"
        vals = [m, n, FOCOS[k["foco"]], k["id"], k["nombre"]]
        for j, v in enumerate(vals):
            st(reg.cell(r, 2 + j, v), h="center" if j in (1, 3) else "left", fill=LIGHT if n % 2 == 0 else None)
        c = reg.cell(r, 7, "Sí")
        st(c, fill=INPUT, h="center")
        st(reg.cell(r, 8, k["meta"]), fill=INPUT, h="center", fmt="0%" if pct else "0")
        st(reg.cell(r, 9, k["pond"]), fill=INPUT, h="center", fmt="0%")
        st(reg.cell(r, 10), fill=INPUT, h="center", fmt="0.0%" if pct else "0")
        rg = f"INDEX(Indicadores!$G$5:$G${4 + len(CAT)},MATCH($E{r},Indicadores!$C$5:$C${4 + len(CAT)},0))"
        pts = (f'=IF(G{r}="No","",IF(G{r}="Sin eventos",I{r},IF(J{r}="","",IF({rg}="Cumple si real ≤ meta",IF(J{r}<=H{r},I{r},0),'
               f'IF({rg}="Proporcional al real",I{r}*MIN(1,J{r}),I{r}*MIN(1,IF(H{r}=0,1,J{r}/H{r})))))))')
        st(reg.cell(r, 11, pts), h="center", fmt="0.00%")
        st(reg.cell(r, 12, f'=IF(K{r}="","",IF(I{r}=0,"",K{r}/I{r}))'), h="center", fmt="0%")
        st(reg.cell(r, 13, f'=IF(G{r}="No","No aplica",IF(AND(G{r}="Sí",J{r}=""),"Falta dato",IF(L{r}="","",IF(L{r}>=0.95,"En meta",IF(L{r}>=0.6,"En riesgo","Crítico")))))'), h="center", bold=True)
        st(reg.cell(r, 14), fill=INPUT)
        r += 1
dv_ap.add(f"G{REG0}:G{REG1}")
for txt, fill, col in [("En meta", "D5EFDD", "2F8A55"), ("En riesgo", "FCEBC0", "9A6A00"), ("Crítico", "F6D5D1", "C0392B"), ("Falta dato", "F6D5D1", "C0392B")]:
    reg.conditional_formatting.add(f"M{REG0}:M{REG1}", CellIsRule(operator="equal", formula=[f'"{txt}"'], fill=PatternFill("solid", fgColor=fill), font=Font(name=F, bold=True, color=col)))
reg.auto_filter.ref = f"B4:N{REG1}"
reg.freeze_panes = "G5"

# ---- Resumen ----
title(res, "Resumen Excelencia SSOMA · CC-146", "Se calcula solo. Cada foco = suma de puntajes / ponderación de los indicadores que aplican. Excelencia = promedio de los 4 focos. Meta 95 %.")
head(res, 4, ["N°", "Mes", "Incluido", "Alertas Tempranas", "Gestión Preventiva", "Aprendizaje Continuo", "Excelencia en la Gestión", "EXCELENCIA SSOMA", "Estado"], [5, 14, 10, 14, 14, 14, 14, 14, 12])
R = f"'Registro mensual'!"
for i, m in enumerate(MESES):
    r = 5 + i
    st(res.cell(r, 2, i + 1), h="center")
    st(res.cell(r, 3, m), bold=True)
    st(res.cell(r, 4, f"=Meses!D{5 + i}"), h="center")
    for j, fn in enumerate(FOCOS.values()):
        den = f'SUMIFS({R}$I${REG0}:$I${REG1},{R}$B${REG0}:$B${REG1},$C{r},{R}$D${REG0}:$D${REG1},"{fn}",{R}$G${REG0}:$G${REG1},"<>No")'
        num = f'SUMIFS({R}$K${REG0}:$K${REG1},{R}$B${REG0}:$B${REG1},$C{r},{R}$D${REG0}:$D${REG1},"{fn}",{R}$G${REG0}:$G${REG1},"<>No")'
        st(res.cell(r, 5 + j, f'=IF($D{r}<>"Sí","",IF({den}=0,"",{num}/{den}))'), h="center", fmt="0.0%")
    st(res.cell(r, 9, f'=IF(COUNT(E{r}:H{r})=0,"",AVERAGE(E{r}:H{r}))'), h="center", fmt="0.0%", bold=True)
    st(res.cell(r, 10, f"=IF(I{r}=\"\",\"\",IF(I{r}>='Datos generales'!$C$9,\"En meta\",IF(I{r}>=0.6,\"En riesgo\",\"Crítico\")))"), h="center", bold=True)
r = 17
st(res.cell(r, 3, "AÑO (meses incluidos)"), bold=True, fill=LIGHT)
st(res.cell(r, 4, '=COUNTIF(D5:D16,"Sí")&" meses"'), h="center", fill=LIGHT)
for c in range(5, 10):
    col = openpyxl.utils.get_column_letter(c)
    st(res.cell(r, c, f'=IF(COUNT({col}5:{col}16)=0,"",AVERAGE({col}5:{col}16))'), h="center", fmt="0.0%", bold=True, fill=LIGHT)
st(res.cell(r, 10, f"=IF(I{r}=\"\",\"\",IF(I{r}>='Datos generales'!$C$9,\"En meta\",IF(I{r}>=0.6,\"En riesgo\",\"Crítico\")))"), h="center", bold=True, fill=LIGHT)
for rng in ("J5:J17",):
    for txt, fill, col in [("En meta", "D5EFDD", "2F8A55"), ("En riesgo", "FCEBC0", "9A6A00"), ("Crítico", "F6D5D1", "C0392B")]:
        res.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{txt}"'], fill=PatternFill("solid", fgColor=fill), font=Font(name=F, bold=True, color=col)))

# ---- Instrucciones ----
title(ins, "Matriz OKR · KPI 2026 – CC-146", "Planilla de carga del tablero Excelencia SSOMA del centro de trabajo CC-146. Uso interno.")
ins.column_dimensions["B"].width = 4
ins.column_dimensions["C"].width = 115
pasos = [
    ("Datos generales", "Complete el nombre de la obra o contrato y el mandante."),
    ("Meses", "Ingrese dotación e integrantes de LMG del mes. Cambie Incluir a «Sí» cuando el mes esté completo."),
    ("Registro mensual", "Filtre por el mes. Para cada indicador elija Aplica (Sí / No / Sin eventos) e ingrese el valor Real. Ajuste Meta o Ponderación solo si cambian ese mes."),
    ("Reglas de puntaje", "Según la columna Regla de puntaje de la hoja Indicadores: «Proporcional a la meta» = ponderación × mín(1, real / meta); «Proporcional al real» = ponderación × mín(1, real); «Cumple si real ≤ meta» = puntaje completo o cero. «Sin eventos» (por ejemplo, sin IAP en el mes) entrega el puntaje completo. «No» excluye el indicador del foco."),
    ("Resumen", "Muestra cada foco y la nota Excelencia SSOMA por mes y del año. La meta es 95 %."),
    ("Tablero", "Guarde la planilla y ejecute «python herramientas/generar_tablero.py» para actualizar index.html (ver README del repositorio)."),
]
for i, (t, d) in enumerate(pasos):
    rr = 4 + i * 2
    st(ins.cell(rr, 2, i + 1), bold=True, color="FFFFFF", fill=COBRE, h="center")
    st(ins.cell(rr, 3, t), bold=True, fill=LIGHT)
    st(ins.cell(rr + 1, 3, d), border=False)
    ins.row_dimensions[rr + 1].height = 30
st(ins.cell(17, 3, "Ejemplo de fila en Registro mensual:  Octubre | Gestión Preventiva | Adhesión PAES | Aplica: Sí | Meta 95 % | Ponderación 10 % | Real 88 % → Puntaje 9,26 % | Logro 93 % | En riesgo"), italic=True, fill=INPUT)
st(ins.cell(18, 3, "Leyenda: celdas amarillas = datos a completar · celdas blancas o grises = cálculo automático (no modificar)."), italic=True, color=GRIS, border=False)

for s in (gen, ind, mes, reg, res, ins):
    s.page_setup.orientation = "landscape"
    s.page_setup.fitToWidth = 1
    s.page_setup.fitToHeight = 0
    s.sheet_properties.pageSetUpPr.fitToPage = True
wb.active = 4
wb.save(OUT)
print("ok", OUT, REG0, REG1)
