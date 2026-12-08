# -*- coding: utf-8 -*-
"""Extrae datos y solución de las sumarias (versión docente recalculada) a JSON para la PPT."""
import json, sys
from openpyxl import load_workbook
sys.path.insert(0, ".")
from build_sumarias import EX

def fmt(v, nf):
    if isinstance(v, str) or v is None:
        return v or ""
    if nf and "%" in nf:
        return f"{v*100:.1f}%".replace(".", ",").replace(",0%", "%")
    if nf and nf.startswith("0.0000"):
        return f"{v:.5f}".replace(".", ",")
    s = f"{round(v):,}".replace(",", ".")
    return ("$" + s) if nf and "$" in nf else s

wb = load_workbook(sys.argv[1], data_only=True)
out = []
for e in EX:
    ws = wb[e["sheet"]]
    datos = []
    r = 10
    for lab, _, nf, _ in e["datos"]:
        datos.append([lab, fmt(ws[f"C{r}"].value, nf)]); r += 1
    calcs = []
    r += 2
    for lab, _, nf, guia in e["calc"]:
        calcs.append([lab, fmt(ws[f"C{r}"].value, nf), guia]); r += 1
    r += 1
    asientos = []
    for glosa, lines in e["asientos"]:
        nslots = max(3, len(lines) + 1)
        sol = []
        for i in range(len(lines)):
            rr = r + 2 + i
            d, h = ws[f"C{rr}"].value, ws[f"D{rr}"].value
            sol.append([ws[f"B{rr}"].value, fmt(d, "$") if d else "", fmt(h, "$") if h else ""])
        asientos.append({"glosa": glosa, "n": len(lines), "sol": sol})
        r = r + 3 + nslots + 2
    out.append(dict(code=e["code"], titulo=e["titulo"], bloque=e["bloque"], norma=e["norma"],
                    contexto=e["contexto"], datos=datos, calcs=calcs, asientos=asientos,
                    pista=e["pista"], expl=e["expl"]))
json.dump(out, open(sys.argv[2], "w"), ensure_ascii=False, indent=1)
print(len(out))
