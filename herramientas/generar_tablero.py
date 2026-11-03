"""Genera index.html (tablero Excelencia SSOMA CC-146) a partir de la planilla.

Uso (desde la raíz del repositorio):
    python herramientas/generar_tablero.py
    python herramientas/generar_tablero.py "planilla/Matriz OKR-KPI 2026 - CC-146.xlsx" index.html

Lee solo los datos ingresados (Aplica, Meta, Ponderación, Real) y recalcula los
puntajes en Python, así no depende de que Excel haya guardado los cálculos.
"""
import json, sys, datetime, pathlib
import openpyxl

RAIZ = pathlib.Path(__file__).resolve().parent.parent
XLSX = pathlib.Path(sys.argv[1]) if len(sys.argv) > 1 else RAIZ / "planilla" / "Matriz OKR-KPI 2026 - CC-146.xlsx"
OUT = pathlib.Path(sys.argv[2]) if len(sys.argv) > 2 else RAIZ / "index.html"
PLANTILLA = RAIZ / "herramientas" / "plantilla.html"

FOCOS = {"Alertas Tempranas": "AT", "Gestión Preventiva": "GP", "Aprendizaje Continuo": "AC", "Excelencia en la Gestión": "EG"}
MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]


def num(v):
    if v is None or v == "":
        return None
    if isinstance(v, str):
        v = v.replace("%", "").replace(",", ".").strip()
        try:
            v = float(v) / 100
        except ValueError:
            return None
    return float(v)


def main():
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    gen, ind, mes, reg = wb["Datos generales"], wb["Indicadores"], wb["Meses"], wb["Registro mensual"]

    centro = gen["C4"].value or "CC-146"
    obra = gen["C5"].value or "Centro de trabajo"

    kpis, regla = [], {}
    r = 5
    while ind.cell(r, 3).value:
        kid = ind.cell(r, 3).value
        kpis.append({"id": kid, "foco": FOCOS[ind.cell(r, 4).value], "nombre": ind.cell(r, 5).value,
                     "tipo": "pct" if ind.cell(r, 6).value == "Porcentaje" else "int"})
        regla[kid] = ind.cell(r, 7).value or "Proporcional a la meta"
        r += 1
    pos = {k["id"]: i for i, k in enumerate(kpis)}

    info = {}
    for i in range(12):
        rr = 5 + i
        info[i + 1] = {"incluir": mes.cell(rr, 4).value == "Sí", "dot": num(mes.cell(rr, 5).value),
                       "lc": num(mes.cell(rr, 6).value), "lo": num(mes.cell(rr, 7).value)}

    filas = {}
    r = 5
    while reg.cell(r, 2).value:
        n = int(reg.cell(r, 3).value)
        kid = reg.cell(r, 5).value
        aplica = reg.cell(r, 7).value or "Sí"
        meta, pond, real = num(reg.cell(r, 8).value), num(reg.cell(r, 9).value) or 0.0, num(reg.cell(r, 10).value)
        if aplica == "No":
            k = [meta, pond, real, pond, 0]
        elif aplica == "Sin eventos":
            k = [meta, pond, None, pond, 1]
        elif real is None:
            k = [meta, pond, None, 0.0, 1]
        elif regla[kid] == "Cumple si real ≤ meta":
            k = [meta, pond, real, pond if real <= (meta or 0) else 0.0, 1]
        elif regla[kid] == "Proporcional al real":
            k = [meta, pond, real, pond * min(1.0, real), 1]
        else:
            k = [meta, pond, real, pond * min(1.0, 1.0 if not meta else real / meta), 1]
        filas.setdefault(n, [None] * len(kpis))[pos[kid]] = [None if x is None else round(x, 4) if isinstance(x, float) else x for x in k]
        r += 1

    meses, avisos = [], []
    for n in range(1, 13):
        if not info[n]["incluir"]:
            continue
        ks = filas[n]
        faltan = [kpis[i]["nombre"] for i, q in enumerate(ks) if q[4] and q[2] is None and q[3] == 0]
        if faltan:
            avisos.append(f"{MESES[n-1]}: {len(faltan)} indicadores sin dato real ({', '.join(faltan[:3])}{'…' if len(faltan) > 3 else ''})")
        f = {}
        for fid in ("AT", "GP", "AC", "EG"):
            idx = [i for i, k in enumerate(kpis) if k["foco"] == fid and ks[i][4]]
            den = sum(ks[i][1] for i in idx)
            f[fid] = round(sum(ks[i][3] for i in idx) / den, 4) if den else 1.0
        meses.append({"n": n, "mes": MESES[n - 1], "nc": None, "dot": info[n]["dot"], "lc": info[n]["lc"], "lo": info[n]["lo"],
                      "exc": round(sum(f.values()) / 4, 4), "f": f, "k": ks})

    datos = {"generado": datetime.datetime.now().strftime("%d-%m-%Y %H:%M"), "obra": obra,
             "kpis": kpis, "centros": [{"id": "cc146", "nombre": centro, "meses": meses}]}
    html = PLANTILLA.read_text(encoding="utf-8").replace("__DATOS__", json.dumps(datos, ensure_ascii=False).replace("</", "<\\/"))
    OUT.write_text(html, encoding="utf-8")
    print(f"Tablero generado: {OUT}  ·  meses incluidos: {', '.join(m['mes'] for m in meses) or 'ninguno'}")
    for a in avisos:
        print("  Aviso:", a)


if __name__ == "__main__":
    main()
