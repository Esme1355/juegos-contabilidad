# -*- coding: utf-8 -*-
"""Sumarias de contabilización: plantas portadoras (NIC 16 / NIC 36 / NIC 12 / NIC 23) y fruta (NIC 41).

Genera dos archivos: versión alumno (en blanco) y versión docente (resuelta).
Uso: python build_sumarias.py <carpeta_salida>
"""
import re
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, DataBarRule
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter as L

FONT = "Arial"
VERDE = "1F5C3A"; VERDE2 = "2E7D4F"; VERDE_CLARO = "E3F1E7"; CEREZA = "9B1B30"
AMAR = "FFF2B3"; AZUL = "0000FF"; GRIS = "F2F2F2"
CLP = '$#,##0;($#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'
thin = Side(style="thin", color="BFBFBF")
BORDE = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def f(bold=False, color="000000", size=10, italic=False):
    return Font(name=FONT, bold=bold, color=color, size=size, italic=italic)


def fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


def put(ws, ref, value, bold=False, color="000000", fmt=None, bg=None, align=None, size=10, italic=False, border=True):
    c = ws[ref]
    c.value = value
    c.font = f(bold, color, size, italic)
    if fmt:
        c.number_format = fmt
    if bg:
        c.fill = fill(bg)
    c.alignment = align or WRAP
    if border:
        c.border = BORDE
    return c


def band(ws, text, sub, ncols):
    for c in range(1, ncols + 1):
        ws.cell(row=1, column=c).fill = fill(VERDE)
        ws.cell(row=2, column=c).fill = fill(VERDE2)
    ws["A1"] = text; ws["A1"].font = f(True, "FFFFFF", 15)
    ws["A2"] = sub; ws["A2"].font = f(False, "FFFFFF", 10, True)
    ws.row_dimensions[1].height = 28


def head(ws, row, labels, col0=2, color=VERDE2):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=col0 + i, value=lab)
        c.font = f(True, "FFFFFF"); c.fill = fill(color); c.alignment = CENTER; c.border = BORDE


# ---------------------------------------------------------------------------
# PLAN DE CUENTAS
# ---------------------------------------------------------------------------
CUENTAS = [
    ("Banco", "Activo", "Deudora"),
    ("Clientes / Deudores comerciales", "Activo", "Deudora"),
    ("Inventario de insumos agrícolas (NIC 2)", "Activo", "Deudora"),
    ("Inventario de fruta cosechada (NIC 2)", "Activo", "Deudora"),
    ("Activo biológico – Fruta en desarrollo (NIC 41)", "Activo – cuenta acumuladora de la temporada", "Deudora"),
    ("Plantaciones en formación (NIC 16)", "Activo – cuenta acumuladora (obra en curso)", "Deudora"),
    ("Plantas portadoras en producción (NIC 16)", "Activo", "Deudora"),
    ("Depreciación acumulada plantas portadoras", "Complementaria de activo", "Acreedora"),
    ("Deterioro acumulado plantas portadoras", "Complementaria de activo", "Acreedora"),
    ("Activo por impuesto diferido", "Activo", "Deudora"),
    ("Proveedores / Cuentas por pagar", "Pasivo", "Acreedora"),
    ("Remuneraciones por pagar", "Pasivo", "Acreedora"),
    ("Intereses por pagar", "Pasivo", "Acreedora"),
    ("Pasivo por impuesto diferido", "Pasivo", "Acreedora"),
    ("Superávit de revaluación (ORI)", "Patrimonio – Otros resultados integrales", "Acreedora"),
    ("Resultados acumulados", "Patrimonio", "Acreedora"),
    ("Ingresos de actividades ordinarias", "Resultado – ingreso", "Acreedora"),
    ("Costo de ventas", "Resultado – gasto", "Deudora"),
    ("Gasto por depreciación", "Resultado – gasto", "Deudora"),
    ("Gastos de administración", "Resultado – gasto", "Deudora"),
    ("Gasto por intereses", "Resultado – gasto", "Deudora"),
    ("Pérdida por siniestro (costo anormal)", "Resultado – gasto", "Deudora"),
    ("Pérdida por deterioro (resultado)", "Resultado – gasto", "Deudora"),
    ("Reverso de pérdida por deterioro (resultado)", "Resultado – ingreso", "Acreedora"),
    ("Pérdida por revaluación (resultado)", "Resultado – gasto", "Deudora"),
    ("Ganancia por reverso de revaluación (resultado)", "Resultado – ingreso", "Acreedora"),
    ("Ganancia por cambio en VR menos costos de venta (NIC 41)", "Resultado – ingreso", "Acreedora"),
    ("Pérdida por cambio en VR menos costos de venta (NIC 41)", "Resultado – gasto", "Deudora"),
    ("Pérdida en baja de PP&E (resultado)", "Resultado – gasto", "Deudora"),
    ("Ingreso por impuesto diferido (resultado)", "Resultado – ingreso", "Acreedora"),
    ("Gasto por impuesto diferido (resultado)", "Resultado – gasto", "Deudora"),
]
ACC = {n.split(" (")[0].split(" /")[0].split(" –")[0]: n for n, _, _ in CUENTAS}
BAN, CLI, INS, INVF, AB, PF, PP, DEP, DET, AID, PRO, REM, INT, PID, SUP, RAC, ING, CV, GDEP, GADM, GINT, SIN, PDET, RDET, PREV, GREV, GVR, PVR, PBAJA, IID, GID = [c[0] for c in CUENTAS]

# ---------------------------------------------------------------------------
# LAS 25 SUMARIAS
#   datos: (etiqueta, valor o "=fórmula con {tokens}", formato, fuente)
#   calc : (etiqueta, fórmula con tokens, formato, guía)
#   asientos: (glosa, [(cuenta, debe_token|None, haber_token|None)])
#   tokens: {dN} dato N, {cN} cálculo N, {S04.c2} cálculo de otra sumaria
# ---------------------------------------------------------------------------
EX = [
 dict(code="S01", sheet="S01_Plantacion", bloque="A · Plantación en formación (cuenta acumuladora)",
      titulo="Preparación de suelo y plantación de un huerto de cerezos",
      norma="NIC 16.7, 16.16–17, 16.22A",
      contexto="Año 2022. Agrícola Los Aromos SpA prepara 20 ha y planta cerezos. Todo se paga por banco. El huerto producirá fruta varias temporadas: es una PLANTA PORTADORA en construcción.",
      datos=[("Superficie plantada (ha)", 20, "#,##0", "Dato"),
             ("Preparación de suelo (CLP/ha)", 2500000, CLP, "Factura contratista"),
             ("Plantas por hectárea", 1250, "#,##0", "Marco de plantación 4 × 2 m"),
             ("Precio por planta injertada (CLP)", 6800, CLP, "Factura vivero"),
             ("Mano de obra de plantación (CLP/ha)", 600000, CLP, "Planilla")],
      calc=[("Costo de preparación de suelo", "={d1}*{d2}", CLP, "ha × CLP/ha"),
            ("Costo de plantas", "={d1}*{d3}*{d4}", CLP, "ha × plantas/ha × precio"),
            ("Costo de mano de obra de plantación", "={d1}*{d5}", CLP, "ha × CLP/ha"),
            ("Total a acumular en Plantaciones en formación", "={c1}+{c2}+{c3}", CLP, "Suma de los tres")],
      asientos=[("Registro de costos de establecimiento", [(PF, "{c4}", None), (BAN, None, "{c4}")])],
      expl="Son costos directamente atribuibles a dejar la planta portadora en condiciones de producir (NIC 16.16–17). Se cargan a una cuenta ACUMULADORA ('Plantaciones en formación', equivalente a una obra en curso) que no se deprecia. NIC 16.22A: hasta que la planta está en la ubicación y condición necesarias para producir, se contabiliza igual que un activo autoconstruido.",
      pista="¿El huerto ya produce? Si no, el costo no va a resultados ni a NIC 41: se acumula en un activo NIC 16 que todavía no se deprecia."),
 dict(code="S02", sheet="S02_Labores_formacion", bloque="A · Plantación en formación (cuenta acumuladora)",
      titulo="Labores de formación: qué se capitaliza y qué no",
      norma="NIC 16.16–19, 16.22A",
      contexto="Años 1 y 2 del huerto. Se aplican fertilizantes de bodega, se devengan remuneraciones del personal de campo y se contrata la poda de formación. Además, la oficina en Santiago incurre en gastos de administración general.",
      datos=[("Fertilizantes retirados de bodega y aplicados", 18000000, CLP, "Vale de bodega"),
             ("Remuneraciones del personal de campo (devengadas)", 26000000, CLP, "Libro de remuneraciones"),
             ("Servicio de poda de formación (proveedor)", 9000000, CLP, "Factura"),
             ("Gastos de administración general de la oficina (pagados)", 4000000, CLP, "Comprobantes")],
      calc=[("Total capitalizable en Plantaciones en formación", "={d1}+{d2}+{d3}", CLP, "Solo costos directamente atribuibles a la formación del huerto")],
      asientos=[("Capitalización de labores de formación", [(PF, "{c1}", None), (INS, None, "{d1}"), (REM, None, "{d2}"), (PRO, None, "{d3}")]),
                ("Gastos de administración (NO se capitalizan)", [(GADM, "{d4}", None), (BAN, None, "{d4}")])],
      expl="Se capitalizan los costos directamente atribuibles a la formación (insumos aplicados, mano de obra del huerto, poda de formación). NIC 16.19: los costos de administración general NO forman parte del costo del activo y se reconocen en resultados. Regla práctica: si el costo no existiría sin la plantación, va a la cuenta acumuladora; si existiría igual, es gasto.",
      pista="Pregunta por cada costo: ¿existiría si no estuviera formando el huerto? Revisa NIC 16.19."),
 dict(code="S03", sheet="S03_Intereses_NIC23", bloque="A · Plantación en formación (cuenta acumuladora)",
      titulo="Intereses del crédito de plantación capitalizables (NIC 23)",
      norma="NIC 23.5, 23.8, 23.12; NIC 16.22A",
      contexto="Para financiar la plantación se tomó un crédito específico. Una plantación que tarda años en producir es un activo apto (calificado). Parte de los fondos se invirtió temporalmente en un depósito a plazo.",
      datos=[("Crédito específico para la plantación (CLP)", 200000000, CLP, "Contrato de crédito"),
             ("Tasa de interés anual", 0.08, PCT, "Contrato"),
             ("Meses del año en que el huerto estuvo en formación", 12, "0", "Dato"),
             ("Rendimiento de la inversión temporal de fondos no usados", 1200000, CLP, "Cartola depósito a plazo")],
      calc=[("Interés devengado del año", "={d1}*{d2}*{d3}/12", CLP, "Capital × tasa × meses/12"),
            ("Interés neto capitalizado", "={c1}-{d4}", CLP, "Interés − rendimiento de la inversión temporal (NIC 23.12)")],
      asientos=[("Devengo de intereses capitalizables", [(PF, "{c1}", None), (INT, None, "{c1}")]),
                ("Rendimiento de la inversión temporal (rebaja el costo capitalizado)", [(BAN, "{d4}", None), (PF, None, "{d4}")])],
      expl="NIC 23.8: los costos por préstamos atribuibles a un activo apto se capitalizan. Con un crédito específico se capitaliza el interés real menos el rendimiento de la inversión temporal de esos fondos (NIC 23.12). La capitalización cesa cuando la plantación alcanza su madurez productiva (NIC 23.22). Desde ahí los intereses son gasto.",
      pista="El huerto en formación es un activo apto. ¿El interés va a gasto o a la cuenta acumuladora? ¿Qué pasa con el rendimiento del depósito?"),
 dict(code="S04", sheet="S04_Helada_formacion", bloque="A · Plantación en formación (cuenta acumuladora)",
      titulo="Helada mata el 10% de las plantas en formación (desperdicio anormal)",
      norma="NIC 16.22, 16.67–68",
      contexto="En el año 2 una helada severa mata 2.500 plantas en formación. Se reemplazan con plantas nuevas compradas a crédito.",
      datos=[("Saldo de Plantaciones en formación antes de la helada", "={S01.c4}+{S02.c1}+{S03.c2}", CLP, "Vínculo S01 + S02 + S03"),
             ("Plantas totales del huerto", "={S01.d1}*{S01.d3}", "#,##0", "Vínculo S01"),
             ("Plantas muertas por la helada", 2500, "#,##0", "Informe técnico"),
             ("Costo de cada planta de reposición (CLP)", 7000, CLP, "Factura vivero")],
      calc=[("Costo acumulado promedio por planta", "={d1}/{d2}", CLP, "Saldo ÷ plantas totales"),
            ("Costo de las plantas muertas a dar de baja", "={d3}*{c1}", CLP, "Plantas muertas × costo promedio"),
            ("Costo de reposición a capitalizar", "={d3}*{d4}", CLP, "Plantas × precio")],
      asientos=[("Baja de plantas muertas (pérdida anormal)", [(SIN, "{c2}", None), (PF, None, "{c2}")]),
                ("Reposición de plantas", [(PF, "{c3}", None), (PRO, None, "{c3}")])],
      expl="NIC 16.22: las cantidades anormales de desperdicio (una helada que mata el 10% del huerto) NO se capitalizan. El costo acumulado de esas plantas se da de baja contra resultados. La reposición sí se capitaliza, porque es necesaria para completar el huerto. Si hubiera seguro, la indemnización se reconoce en resultados cuando sea exigible (NIC 16.65).",
      pista="¿Es normal perder el 10% por helada? Lo anormal no se acumula: sale de la cuenta acumuladora."),
 dict(code="S05", sheet="S05_Venta_antes_uso", bloque="A · Plantación en formación (cuenta acumuladora)",
      titulo="Venta de fruta producida ANTES de la madurez productiva",
      norma="NIC 16.17(e), 16.20A (modificación 2020, vigente desde 2022)",
      contexto="En el año 3 el huerto aún está en formación, pero da una pequeña cosecha que se vende. El costo de producir esa fruta (medido según NIC 2) era 9 millones.",
      datos=[("Kg de cereza vendidos", 8000, "#,##0", "Guías de despacho"),
             ("Precio de venta (CLP/kg)", 3500, CLP, "Liquidación exportadora"),
             ("Costo de la fruta vendida (NIC 2)", 9000000, CLP, "Costeo")],
      calc=[("Ingreso por la venta", "={d1}*{d2}", CLP, "kg × precio"),
            ("Margen reconocido en resultados", "={c1}-{d3}", CLP, "Ingreso − costo")],
      asientos=[("Venta de la fruta", [(CLI, "{c1}", None), (ING, None, "{c1}")]),
                ("Costo de la fruta vendida", [(CV, "{d3}", None), (INVF, None, "{d3}")])],
      expl="Desde la modificación de NIC 16 de 2020 (vigente desde 2022), lo obtenido por vender elementos producidos mientras el activo se acerca a su condición de uso NO rebaja el costo de la plantación. Se reconoce en resultados junto con su costo (NIC 16.20A). Antes, muchas empresas acreditaban esta venta a 'Plantaciones en formación'; hoy eso es un error.",
      pista="¿El ingreso de esta venta rebaja la cuenta acumuladora? Revisa NIC 16.20A."),
 dict(code="S06", sheet="S06_Capitalizacion", bloque="A · Plantación en formación (cuenta acumuladora)",
      titulo="Madurez productiva: traspaso de la cuenta acumuladora a Plantas en producción",
      norma="NIC 16.16(b), 16.20, 16.55; NIC 23.22",
      contexto="Al 01-01-2025 el huerto alcanza su madurez productiva (política contable: el año en que se espera al menos el 70% del rendimiento normal). Durante el año 3 se capitalizaron además 41 millones en labores.",
      datos=[("Saldo de Plantaciones en formación tras la helada y la reposición", "={S04.d1}-{S04.c2}+{S04.c3}", CLP, "Vínculo S04"),
             ("Labores del año 3 ya registradas en Plantaciones en formación", 41000000, CLP, "Mayor contable"),
             ("Fecha de madurez productiva", "01-01-2025", None, "Política contable")],
      calc=[("Saldo total a traspasar (costo de la planta portadora)", "={d1}+{d2}", CLP, "Saldo acumulado + labores año 3")],
      asientos=[("Cierre de la cuenta acumuladora (capitalización)", [(PP, "{c1}", None), (PF, None, "{c1}")])],
      expl="Cuando la planta portadora está en la ubicación y condición necesarias para producir (NIC 16.16(b)), la cuenta acumuladora se cierra y su saldo se traspasa a 'Plantas portadoras en producción'. Desde esa fecha: (1) comienza la depreciación (NIC 16.55); (2) dejan de capitalizarse costos y los intereses pasan a gasto (NIC 16.20 y NIC 23.22); (3) los costos de cada temporada se acumulan en la fruta en desarrollo (NIC 41) o van a gasto. Documenta el criterio de madurez en la política contable.",
      pista="El huerto ya produce comercialmente. ¿Qué cuenta se cierra y a cuál se traspasa?"),
 dict(code="S07", sheet="S07_Depreciacion", bloque="B · Modelo del costo",
      titulo="Depreciación anual de la planta portadora (modelo del costo)",
      norma="NIC 16.43, 16.50, 16.53, 16.55",
      contexto="31-12-2025. Primer año de producción. Línea recta sobre la vida productiva estimada. Al final de su vida los árboles se venden como leña (valor residual).",
      datos=[("Costo de la planta portadora", "={S06.c1}", CLP, "Vínculo S06"),
             ("Valor residual (venta de leña)", 8320000, CLP, "Estimación técnica"),
             ("Vida útil productiva (años)", 20, "0", "Informe agronómico")],
      calc=[("Importe depreciable", "={d1}-{d2}", CLP, "Costo − valor residual"),
            ("Depreciación anual", "={c1}/{d3}", CLP, "Importe depreciable ÷ vida útil")],
      asientos=[("Depreciación del año", [(GDEP, "{c2}", None), (DEP, None, "{c2}")])],
      expl="La planta portadora se deprecia desde que está disponible para producir. Se usa el importe depreciable (costo − valor residual) en la vida útil productiva (NIC 16.50 y 16.55). Muchas empresas agrícolas cargan esta depreciación al costo de producción de la fruta ('Activo biológico'). Ambas formas son aceptables, porque al cierre la fruta se ajusta a VR − CV y el efecto neto en resultados es el mismo.",
      pista="Importe depreciable = costo − valor residual."),
 dict(code="S08", sheet="S08_Deterioro_costo", bloque="B · Modelo del costo",
      titulo="Deterioro de la planta portadora bajo el modelo del costo",
      norma="NIC 36.9, 36.12, 36.18, 36.59–60",
      contexto="31-12-2027 (3 años depreciados). Una caída sostenida del precio de la cereza en China es un indicio de deterioro. Se estima el monto recuperable.",
      datos=[("Costo de la planta portadora", "={S07.d1}", CLP, "Vínculo S07"),
             ("Años depreciados", 3, "0", "2025–2027"),
             ("Depreciación anual", "={S07.c2}", CLP, "Vínculo S07"),
             ("Valor razonable menos costos de disposición", 230000000, CLP, "Tasación"),
             ("Valor en uso (flujos descontados)", 245000000, CLP, "Modelo de flujos")],
      calc=[("Depreciación acumulada", "={d2}*{d3}", CLP, "Años × depreciación anual"),
            ("Valor libro antes del deterioro", "={d1}-{c1}", CLP, "Costo − depreciación acumulada"),
            ("Monto recuperable", "=MAX({d4},{d5})", CLP, "El MAYOR entre VR − CD y valor en uso (NIC 36.18)"),
            ("Pérdida por deterioro", "=MAX(0,{c2}-{c3})", CLP, "Valor libro − monto recuperable")],
      asientos=[("Reconocimiento del deterioro", [(PDET, "{c4}", None), (DET, None, "{c4}")])],
      expl="Con el modelo del costo, toda la pérdida por deterioro va a resultados (NIC 36.60). Se registra en una cuenta complementaria ('Deterioro acumulado') para conservar el costo histórico. El monto recuperable es el MAYOR entre el valor razonable menos costos de disposición y el valor en uso.",
      pista="Monto recuperable = el mayor de dos valores. Bajo el modelo del costo, ¿dónde va la pérdida?"),
 dict(code="S09", sheet="S09_Dep_post_deterioro", bloque="B · Modelo del costo",
      titulo="Depreciación posterior al deterioro",
      norma="NIC 36.63; NIC 16.51",
      contexto="31-12-2028. Después del deterioro se recalcula la depreciación sobre el nuevo valor libro y la vida remanente (17 años).",
      datos=[("Valor libro después del deterioro (= monto recuperable)", "={S08.c3}", CLP, "Vínculo S08"),
             ("Valor residual", "={S07.d2}", CLP, "Vínculo S07"),
             ("Vida útil remanente (años)", 17, "0", "20 − 3")],
      calc=[("Nueva depreciación anual (redondeada al peso)", "=ROUND(({d1}-{d2})/{d3},0)", CLP, "(Valor libro − residual) ÷ vida remanente")],
      asientos=[("Depreciación del año", [(GDEP, "{c1}", None), (DEP, None, "{c1}")])],
      expl="NIC 36.63: después de reconocer un deterioro, la depreciación se ajusta para distribuir el valor libro revisado (menos el residual) en la vida útil remanente. Por eso el gasto baja de 16,0 a 13,9 millones anuales.",
      pista="La nueva base es el valor libro después del deterioro, no el costo original."),
 dict(code="S10", sheet="S10_Reverso_deterioro", bloque="B · Modelo del costo",
      titulo="Reversión del deterioro con tope (modelo del costo)",
      norma="NIC 36.110, 36.114, 36.117, 36.119",
      contexto="31-12-2029. Los precios se recuperan y el nuevo monto recuperable es 260 millones. Han pasado 2 años desde el deterioro (2028 y 2029 depreciados con la nueva cuota).",
      datos=[("Costo de la planta portadora", "={S07.d1}", CLP, "Vínculo S07"),
             ("Depreciación acumulada real (3 años de 16,0 MM + 2 de la nueva cuota)", "={S08.c1}+2*{S09.c1}", CLP, "Vínculo S08 y S09"),
             ("Deterioro acumulado", "={S08.c4}", CLP, "Vínculo S08"),
             ("Nuevo monto recuperable", 260000000, CLP, "Modelo de flujos"),
             ("Depreciación acumulada que habría existido SIN deterioro (5 años)", "=5*{S07.c2}", CLP, "5 × depreciación original")],
      calc=[("Valor libro actual", "={d1}-{d2}-{d3}", CLP, "Costo − dep. acumulada − deterioro acumulado"),
            ("Tope: valor libro que habría tenido sin deterioro", "={d1}-{d5}", CLP, "NIC 36.117"),
            ("Reverso a reconocer", "=MAX(0,MIN({d4},{c2})-{c1})", CLP, "MIN(recuperable, tope) − valor libro actual")],
      asientos=[("Reverso del deterioro", [(DET, "{c3}", None), (RDET, None, "{c3}")])],
      expl="NIC 36.117: el valor libro aumentado por un reverso NO puede superar el que se habría determinado (neto de depreciación) si nunca se hubiera reconocido el deterioro. Aunque el recuperable es 260 MM, el tope es 248,3 MM. Con el modelo del costo, el reverso va a resultados (NIC 36.119).",
      pista="El recuperable no es el límite final: compáralo con el valor libro 'sin deterioro'."),
 dict(code="S11", sheet="S11_Reval_eliminacion", bloque="C · Modelo de revaluación",
      titulo="Primera revaluación: método de ELIMINACIÓN de la depreciación ('reversar la depreciación')",
      norma="NIC 16.31, 16.35(b), 16.39; NIC 8.17",
      contexto="Escenario alternativo a S08. Al 31-12-2026 (2 años depreciados) la entidad adopta el modelo de revaluación para toda la clase 'cerezos'. La tasación (costo de reposición depreciado) es 350 millones.",
      datos=[("Costo de la planta portadora", "={S07.d1}", CLP, "Vínculo S07"),
             ("Depreciación acumulada (2 años)", "=2*{S07.c2}", CLP, "Vínculo S07"),
             ("Valor razonable según tasación", 350000000, CLP, "Informe del tasador")],
      calc=[("Valor libro antes de revaluar", "={d1}-{d2}", CLP, "Costo − depreciación acumulada"),
            ("Superávit de revaluación", "={d3}-{c1}", CLP, "VR − valor libro")],
      asientos=[("Eliminación ('reverso') de la depreciación acumulada contra el valor bruto", [(DEP, "{d2}", None), (PP, None, "{d2}")]),
                ("Revaluación al valor razonable", [(PP, "{c2}", None), (SUP, None, "{c2}")])],
      expl="NIC 16.35(b): la depreciación acumulada se ELIMINA contra el importe bruto del activo y luego el neto se lleva al valor revaluado. Esto es lo que en la práctica se llama 'reversar la depreciación'. No es un ingreso: es una reclasificación dentro del activo. El aumento va a ORI como superávit de revaluación (NIC 16.39). NIC 8.17: la adopción del modelo de revaluación se trata como una revaluación, no se reexpresan periodos anteriores.",
      pista="Primero deja el activo neto en una sola cuenta y después súbelo al VR. ¿El aumento va a resultados o a ORI?"),
 dict(code="S12", sheet="S12_Imp_diferido_ORI", bloque="C · Modelo de revaluación",
      titulo="Impuesto diferido sobre el superávit de revaluación",
      norma="NIC 12.20, 12.61A, 12.62(a)",
      contexto="La revaluación contable no tiene efecto tributario en Chile: la base tributaria sigue siendo el costo. Se genera una diferencia temporaria imponible. Tasa de impuesto de primera categoría del régimen general: 27%.",
      datos=[("Superávit de revaluación bruto", "={S11.c2}", CLP, "Vínculo S11"),
             ("Tasa de impuesto (régimen general)", 0.27, PCT, "Ley sobre Impuesto a la Renta (régimen Pro Pyme: 25%)")],
      calc=[("Pasivo por impuesto diferido", "=ROUND({d1}*{d2},0)", CLP, "Superávit × tasa"),
            ("Superávit neto de impuesto en el patrimonio", "={d1}-{c1}", CLP, "Superávit − impuesto diferido")],
      asientos=[("Impuesto diferido de la revaluación", [(SUP, "{c1}", None), (PID, None, "{c1}")])],
      expl="NIC 12.61A: el impuesto de una partida reconocida en ORI también se reconoce en ORI. El superávit queda neto de impuesto en el patrimonio y NO pasa por el gasto tributario del resultado.",
      pista="Si la partida original fue a ORI, ¿dónde va su impuesto diferido?"),
 dict(code="S13", sheet="S13_Reval_proporcional", bloque="C · Modelo de revaluación",
      titulo="Alternativa: método de REEXPRESIÓN PROPORCIONAL de bruto y depreciación",
      norma="NIC 16.35(a)",
      contexto="Mismos datos que S11, pero la entidad reexpresa proporcionalmente el importe bruto y la depreciación acumulada (útil cuando la tasación se hace con índices sobre el costo de reposición).",
      datos=[("Costo bruto", "={S11.d1}", CLP, "Vínculo S11"),
             ("Depreciación acumulada", "={S11.d2}", CLP, "Vínculo S11"),
             ("Valor razonable", "={S11.d3}", CLP, "Vínculo S11")],
      calc=[("Valor libro", "={d1}-{d2}", CLP, "Bruto − depreciación"),
            ("Factor de reexpresión", "={d3}/{c1}", "0.00000", "VR ÷ valor libro (5 decimales)"),
            ("Nuevo importe bruto", "=ROUND({d1}*{c2},0)", CLP, "Bruto × factor"),
            ("Nueva depreciación acumulada", "=ROUND({d2}*{c2},0)", CLP, "Depreciación × factor"),
            ("Ajuste al importe bruto", "={c3}-{d1}", CLP, "Nuevo bruto − bruto"),
            ("Ajuste a la depreciación acumulada", "={c4}-{d2}", CLP, "Nueva dep. − dep."),
            ("Superávit de revaluación", "={c5}-{c6}", CLP, "Ajuste bruto − ajuste depreciación")],
      asientos=[("Revaluación por reexpresión proporcional", [(PP, "{c5}", None), (DEP, None, "{c6}"), (SUP, None, "{c7}")])],
      expl="NIC 16.35(a): se reexpresan bruto y depreciación con el mismo factor, de modo que el valor libro iguale el valor revaluado. El superávit es el mismo que con el método de eliminación (S11); cambia solo la presentación del bruto y la depreciación en las notas.",
      pista="Ambos métodos llegan al mismo superávit. Aquí la depreciación acumulada NO se elimina, se reexpresa."),
 dict(code="S14", sheet="S14_Dep_reval_transfer", bloque="C · Modelo de revaluación",
      titulo="Depreciación sobre el valor revaluado y transferencia del superávit a resultados acumulados",
      norma="NIC 16.41; NIC 12.64",
      contexto="31-12-2027. Se deprecia el valor revaluado (vida remanente 18 años). La entidad transfiere cada año la porción realizada del superávit a resultados acumulados, sin pasar por resultados.",
      datos=[("Valor revaluado", "={S11.d3}", CLP, "Vínculo S11"),
             ("Valor residual", "={S07.d2}", CLP, "Vínculo S07"),
             ("Vida útil remanente (años)", 18, "0", "20 − 2"),
             ("Depreciación anual basada en el costo histórico", "={S07.c2}", CLP, "Vínculo S07"),
             ("Tasa de impuesto", "={S12.d2}", PCT, "Vínculo S12")],
      calc=[("Depreciación anual sobre valor revaluado", "=ROUND(({d1}-{d2})/{d3},0)", CLP, "(VR − residual) ÷ vida remanente"),
            ("Exceso de depreciación por la revaluación", "={c1}-{d4}", CLP, "Depreciación revaluada − histórica"),
            ("Reverso del pasivo por impuesto diferido", "=ROUND({c2}*{d5},0)", CLP, "Exceso × tasa"),
            ("Transferencia neta del superávit a resultados acumulados", "={c2}-{c3}", CLP, "Exceso − impuesto")],
      asientos=[("Depreciación del año", [(GDEP, "{c1}", None), (DEP, None, "{c1}")]),
                ("Reverso del impuesto diferido", [(PID, "{c3}", None), (IID, None, "{c3}")]),
                ("Transferencia del superávit realizado (NO pasa por resultados)", [(SUP, "{c4}", None), (RAC, None, "{c4}")])],
      expl="NIC 16.41: el superávit NO se recicla a resultados. Puede transferirse directamente a resultados acumulados a medida que el activo se usa (exceso de depreciación sobre el costo, neto de impuesto) o al darlo de baja. El pasivo por impuesto diferido se revierte contra el resultado, porque la depreciación que origina la reversión se reconoce en resultados.",
      pista="El superávit se 'realiza' con el uso. ¿Va a resultados o directo a resultados acumulados?"),
 dict(code="S15", sheet="S15_Reval_baja_c_superavit", bloque="C · Modelo de revaluación",
      titulo="Revaluación a la BAJA con superávit previo (ORI primero, luego resultados)",
      norma="NIC 16.40; NIC 12.61A",
      contexto="31-12-2027 (continúa S14). Una nueva tasación arroja 270 millones. La base tributaria del activo es su costo histórico depreciado.",
      datos=[("Plantas portadoras (bruto tras eliminación en S11)", "={S11.d3}", CLP, "Vínculo S11"),
             ("Depreciación acumulada 2027", "={S14.c1}", CLP, "Vínculo S14"),
             ("Superávit bruto remanente (antes de impuesto)", "={S11.c2}-{S14.c2}", CLP, "S11 − realizado en S14"),
             ("Tasa de impuesto", "={S12.d2}", PCT, "Vínculo S12"),
             ("Nuevo valor razonable", 270000000, CLP, "Tasación"),
             ("Base tributaria (costo − depreciación tributaria de 3 años)", "={S07.d1}-3*{S07.c2}", CLP, "Registros tributarios")],
      calc=[("Valor libro antes de la nueva revaluación", "={d1}-{d2}", CLP, "Bruto − depreciación"),
            ("Disminución total", "={c1}-{d5}", CLP, "Valor libro − nuevo VR"),
            ("Porción contra el superávit (ORI)", "=MIN({c2},{d3})", CLP, "Hasta agotar el superávit bruto"),
            ("Porción a resultados", "={c2}-{c3}", CLP, "Exceso"),
            ("Reverso del pasivo por impuesto diferido", "=ROUND({c3}*{d4},0)", CLP, "Porción ORI × tasa"),
            ("Activo por impuesto diferido (base tributaria > valor libro)", "=ROUND(MAX(0,{d6}-{d5})*{d4},0)", CLP, "(Base tributaria − nuevo VR) × tasa")],
      asientos=[("Eliminación de la depreciación acumulada", [(DEP, "{d2}", None), (PP, None, "{d2}")]),
                ("Disminución de la revaluación", [(SUP, "{c3}", None), (PREV, "{c4}", None), (PP, None, "{c2}")]),
                ("Reverso del impuesto diferido en ORI", [(PID, "{c5}", None), (SUP, None, "{c5}")]),
                ("Activo por impuesto diferido por la diferencia deducible", [(AID, "{c6}", None), (IID, None, "{c6}")])],
      expl="NIC 16.40: una disminución se carga primero al superávit del MISMO activo (en ORI) hasta agotarlo y el exceso va a resultados. El impuesto diferido sigue a la partida: la parte en ORI revierte en ORI. Cuando el valor libro queda bajo la base tributaria, surge un activo por impuesto diferido en resultados (sujeto a recuperabilidad, NIC 12.24).",
      pista="Orden: primero agota el superávit, después resultados. El impuesto sigue a la partida."),
 dict(code="S16", sheet="S16_Reval_baja_s_superavit", bloque="C · Modelo de revaluación",
      titulo="Primera revaluación A LA BAJA (sin superávit previo)",
      norma="NIC 16.40",
      contexto="Escenario alternativo: al 31-12-2026, al adoptar el modelo de revaluación, la tasación es 260 millones (inferior al valor libro).",
      datos=[("Costo de la planta portadora", "={S07.d1}", CLP, "Vínculo S07"),
             ("Depreciación acumulada (2 años)", "=2*{S07.c2}", CLP, "Vínculo S07"),
             ("Valor razonable según tasación", 260000000, CLP, "Tasación")],
      calc=[("Valor libro", "={d1}-{d2}", CLP, "Costo − depreciación"),
            ("Pérdida por revaluación", "={c1}-{d3}", CLP, "Valor libro − VR")],
      asientos=[("Eliminación de la depreciación acumulada", [(DEP, "{d2}", None), (PP, None, "{d2}")]),
                ("Disminución de la revaluación a resultados", [(PREV, "{c2}", None), (PP, None, "{c2}")])],
      expl="Sin superávit previo del mismo activo, toda la disminución va a resultados (NIC 16.40). No se puede cargar ORI de OTRO activo ni de otra clase.",
      pista="¿Hay superávit previo de este activo contra el cual cargar?"),
 dict(code="S17", sheet="S17_Reval_alza_reverso", bloque="C · Modelo de revaluación",
      titulo="Revaluación al ALZA que revierte una pérdida previa en resultados",
      norma="NIC 16.39",
      contexto="Continúa S16. Al 31-12-2027 se deprecia el año (vida remanente 18 años) y una nueva tasación arroja 300 millones.",
      datos=[("Valor revaluado anterior (S16)", "={S16.d3}", CLP, "Vínculo S16"),
             ("Valor residual", "={S07.d2}", CLP, "Vínculo S07"),
             ("Vida útil remanente (años)", 18, "0", "Dato"),
             ("Pérdida por revaluación reconocida antes en resultados", "={S16.c2}", CLP, "Vínculo S16"),
             ("Nuevo valor razonable", 300000000, CLP, "Tasación")],
      calc=[("Depreciación 2027", "=ROUND(({d1}-{d2})/{d3},0)", CLP, "(VR − residual) ÷ vida"),
            ("Valor libro antes de revaluar", "={d1}-{c1}", CLP, "VR anterior − depreciación"),
            ("Aumento total", "={d5}-{c2}", CLP, "Nuevo VR − valor libro"),
            ("Porción a resultados (reverso de la pérdida previa)", "=MIN({c3},{d4})", CLP, "Hasta la pérdida antes reconocida"),
            ("Porción a ORI (superávit)", "={c3}-{c4}", CLP, "Exceso")],
      asientos=[("Depreciación del año", [(GDEP, "{c1}", None), (DEP, None, "{c1}")]),
                ("Eliminación de la depreciación acumulada", [(DEP, "{c1}", None), (PP, None, "{c1}")]),
                ("Revaluación al alza", [(PP, "{c3}", None), (GREV, None, "{c4}"), (SUP, None, "{c5}")])],
      expl="NIC 16.39: el aumento se reconoce en resultados en la medida en que revierte una disminución del mismo activo antes reconocida en resultados; el exceso va a ORI. Simplificación docente: el tope se toma igual a la pérdida original; en la práctica algunas entidades lo ajustan por el menor gasto de depreciación posterior. Explicita la política.",
      pista="Primero se 'devuelve' a resultados lo que antes se cargó a resultados."),
 dict(code="S18", sheet="S18_Deterioro_revaluado", bloque="D · Deterioro en el modelo de revaluación",
      titulo="Deterioro de una planta portadora REVALUADA (¿el deterioro queda fuera del avalúo?)",
      norma="NIC 36.4, 36.5, 36.60–61; NIC 16.40",
      contexto="Escenario alternativo a S15. Al 31-12-2027 se detecta cáncer bacterial en el huerto revaluado (indicio de deterioro). No se ha hecho una nueva tasación. Valor en uso: 245 MM. VR − costos de disposición: 238 MM.",
      datos=[("Valor libro revaluado antes del deterioro", "={S15.c1}", CLP, "Vínculo S15"),
             ("Superávit bruto remanente del activo", "={S15.d3}", CLP, "Vínculo S15"),
             ("Tasa de impuesto", "={S12.d2}", PCT, "Vínculo S12"),
             ("Valor en uso", 245000000, CLP, "Modelo de flujos"),
             ("Valor razonable menos costos de disposición", 238000000, CLP, "Tasación")],
      calc=[("Monto recuperable", "=MAX({d4},{d5})", CLP, "El mayor de los dos"),
            ("Pérdida por deterioro total", "=MAX(0,{d1}-{c1})", CLP, "Valor libro − recuperable"),
            ("Porción contra el superávit (ORI)", "=MIN({c2},{d2})", CLP, "Hasta agotar el superávit"),
            ("Porción a resultados", "={c2}-{c3}", CLP, "Exceso"),
            ("Reverso del pasivo por impuesto diferido", "=ROUND({c3}*{d3},0)", CLP, "Porción ORI × tasa")],
      asientos=[("Reconocimiento del deterioro", [(SUP, "{c3}", None), (PDET, "{c4}", None), (DET, None, "{c2}")]),
                ("Impuesto diferido de la porción ORI", [(PID, "{c5}", None), (SUP, None, "{c5}")])],
      expl="RESPUESTA A LA DUDA: el deterioro NO desaparece con la revaluación. NIC 36 se sigue aplicando: hay que evaluar indicios en cada cierre ('el deterioro continúa'). Pero tampoco es independiente del avalúo: en un activo revaluado, la pérdida por deterioro se trata como una DISMINUCIÓN DE REVALUACIÓN. Va primero contra el superávit de ese activo en ORI y el exceso a resultados (NIC 36.60–61). Si el activo está a VR al día, solo habría deterioro por los costos de disposición o si el valor en uso es menor (NIC 36.5). En la próxima revaluación, el deterioro acumulado se elimina junto con la depreciación.",
      pista="En el modelo de revaluación, el deterioro se trata como una disminución de revaluación. ¿Qué cuenta se carga primero?"),
 dict(code="S19", sheet="S19_Reverso_det_revaluado", bloque="D · Deterioro en el modelo de revaluación",
      titulo="Reversión del deterioro de una planta portadora revaluada",
      norma="NIC 36.119–120",
      contexto="31-12-2028. El tratamiento contra el cáncer bacterial fue exitoso. El reverso total, ya limitado según NIC 36.117, asciende a 45 millones.",
      datos=[("Pérdida por deterioro reconocida antes en resultados", "={S18.c4}", CLP, "Vínculo S18"),
             ("Reverso total determinado", 45000000, CLP, "Cálculo NIC 36.117"),
             ("Tasa de impuesto", "={S12.d2}", PCT, "Vínculo S12")],
      calc=[("Porción a resultados", "=MIN({d2},{d1})", CLP, "Hasta la pérdida antes reconocida en resultados"),
            ("Porción a ORI (superávit)", "={d2}-{c1}", CLP, "Exceso"),
            ("Pasivo por impuesto diferido sobre la porción ORI", "=ROUND({c2}*{d3},0)", CLP, "Porción ORI × tasa")],
      asientos=[("Reverso del deterioro", [(DET, "{d2}", None), (RDET, None, "{c1}"), (SUP, None, "{c2}")]),
                ("Impuesto diferido de la porción ORI", [(SUP, "{c3}", None), (PID, None, "{c3}")])],
      expl="NIC 36.119–120: el reverso del deterioro de un activo revaluado se trata como un aumento de revaluación. Va a resultados en la medida en que revierte una pérdida antes reconocida en resultados y el resto a ORI (superávit).",
      pista="Es el espejo de S18: primero se devuelve a resultados lo que se cargó a resultados."),
 dict(code="S20", sheet="S20_Baja_huerto", bloque="D · Deterioro en el modelo de revaluación",
      titulo="Arranque y baja del huerto revaluado al fin de su vida útil",
      norma="NIC 16.41, 16.67–71",
      contexto="Al final de su vida productiva los cerezos se arrancan y se vende la leña. La entidad optó por NO transferir el superávit año a año, por lo que queda un saldo pendiente.",
      datos=[("Plantas portadoras (importe bruto)", 300000000, CLP, "Mayor"),
             ("Depreciación acumulada", 291680000, CLP, "Mayor"),
             ("Venta de leña (cobrada)", 6000000, CLP, "Factura"),
             ("Superávit de revaluación neto remanente", 12000000, CLP, "Mayor ORI")],
      calc=[("Valor libro a la fecha de baja", "={d1}-{d2}", CLP, "Bruto − depreciación"),
            ("Pérdida en la baja", "={c1}-{d3}", CLP, "Valor libro − importe recibido")],
      asientos=[("Baja del huerto", [(BAN, "{d3}", None), (DEP, "{d2}", None), (PBAJA, "{c2}", None), (PP, None, "{d1}")]),
                ("Traspaso del superávit remanente (sin reciclaje a resultados)", [(SUP, "{d4}", None), (RAC, None, "{d4}")])],
      expl="NIC 16.68: la ganancia o pérdida por baja va a resultados (no se presenta como ingreso de actividades ordinarias). NIC 16.41: el superávit remanente se transfiere directamente a resultados acumulados y NUNCA se recicla al resultado del periodo.",
      pista="La baja afecta resultados. ¿El superávit también pasa por resultados?"),
 dict(code="S21", sheet="S21_Costos_temporada", bloque="E · La fruta (NIC 41)",
      titulo="Costos de la temporada acumulados en la fruta en desarrollo",
      norma="NIC 41.5A, 41.12; NIC 16.6",
      contexto="Temporada 2026-27 de un huerto en producción. Los costos de producir la cosecha se acumulan en la cuenta acumuladora de la temporada (activo biológico), que al cierre se ajusta a valor razonable.",
      datos=[("Insumos de bodega aplicados (fertilizantes, fitosanitarios)", 22000000, CLP, "Vales de bodega"),
             ("Mano de obra de la temporada (devengada)", 30000000, CLP, "Remuneraciones"),
             ("Arriendo de colmenas para polinización", 4000000, CLP, "Factura")],
      calc=[("Total de costos de la temporada", "={d1}+{d2}+{d3}", CLP, "Suma")],
      asientos=[("Acumulación de costos de la temporada", [(AB, "{c1}", None), (INS, None, "{d1}"), (REM, None, "{d2}"), (PRO, None, "{d3}")])],
      expl="Una vez en producción, el árbol (NIC 16) ya no acumula costos. Los costos de la temporada se cargan a la fruta en desarrollo, un activo biológico NIC 41 que funciona como cuenta acumuladora de la cosecha. Si al 31-12 aún no hay fruta (solo yemas), no existe activo NIC 41 y esos costos son un punto de juicio.",
      pista="El árbol ya está capitalizado. ¿Qué activo se beneficia de estos costos?"),
 dict(code="S22", sheet="S22_Ajuste_VR", bloque="E · La fruta (NIC 41)",
      titulo="Ajuste de la fruta en el árbol a VR menos costos de venta al cierre",
      norma="NIC 41.12, 41.26; NIIF 13",
      contexto="31-12-2026. La fruta en el árbol se valoriza con el enfoque de ingreso (ver juego 'Cosecha de Valor', hoja 3).",
      datos=[("Saldo acumulado en el activo biológico antes de esta temporada", 20000000, CLP, "Mayor"),
             ("Costos de la temporada", "={S21.c1}", CLP, "Vínculo S21"),
             ("VR menos costos de venta de la fruta al cierre", 180000000, CLP, "Valorización NIIF 13 (Nivel 3)")],
      calc=[("Saldo del activo biológico antes del ajuste", "={d1}+{d2}", CLP, "Saldo previo + costos"),
            ("Ganancia por cambio en VR − CV", "={d3}-{c1}", CLP, "VR − CV − saldo")],
      asientos=[("Ajuste a valor razonable", [(AB, "{c2}", None), (GVR, None, "{c2}")])],
      expl="NIC 41.26: la ganancia o pérdida por cambios en VR − CV de la fruta va a RESULTADOS del periodo. A diferencia del modelo de revaluación de NIC 16, en NIC 41 no existe ORI ni superávit.",
      pista="¿Este aumento es un superávit de revaluación (ORI) o un resultado?"),
 dict(code="S23", sheet="S23_Cosecha", bloque="E · La fruta (NIC 41)",
      titulo="Cosecha: de activo biológico a inventario",
      norma="NIC 41.13, 41.28; NIC 2.20",
      contexto="Enero 2027. Se cosecha la fruta. Su VR − CV en el punto de cosecha es 195 millones.",
      datos=[("Saldo del activo biológico (VR − CV al cierre)", "={S22.d3}", CLP, "Vínculo S22"),
             ("VR − CV en el punto de cosecha", 195000000, CLP, "Valorización")],
      calc=[("Ganancia adicional en el punto de cosecha", "={d2}-{d1}", CLP, "VR − CV cosecha − saldo")],
      asientos=[("Ajuste a VR − CV en el punto de cosecha", [(AB, "{c1}", None), (GVR, None, "{c1}")]),
                ("Traspaso a inventario (costo atribuido)", [(INVF, "{d2}", None), (AB, None, "{d2}")])],
      expl="NIC 41.13: el producto cosechado se mide a VR − CV en el punto de cosecha, y la diferencia va a resultados (NIC 41.28). Ese valor es el costo para NIC 2 (NIC 2.20). Así se cierra la cuenta acumuladora de la temporada.",
      pista="Primero ajusta al valor del punto de cosecha y luego traspasa."),
 dict(code="S24", sheet="S24_Helada_fruta", bloque="E · La fruta (NIC 41)",
      titulo="Helada destruye fruta en el árbol (pérdida NIC 41)",
      norma="NIC 41.26, 41.53",
      contexto="Escenario alternativo a S23. Antes de la cosecha una helada destruye el 25% de la fruta.",
      datos=[("VR − CV de la fruta antes de la helada", "={S22.d3}", CLP, "Vínculo S22"),
             ("% de fruta destruida", 0.25, PCT, "Informe técnico")],
      calc=[("Pérdida por cambio en VR − CV", "={d1}*{d2}", CLP, "VR × %"),
            ("VR − CV remanente", "={d1}-{c1}", CLP, "VR − pérdida")],
      asientos=[("Pérdida por helada", [(PVR, "{c1}", None), (AB, None, "{c1}")])],
      expl="La disminución del VR − CV de la fruta va a resultados (NIC 41.26). No es deterioro NIC 36, porque NIC 36 no aplica a activos biológicos a VR. Revela el hecho si es material (NIC 41.53).",
      pista="¿Se aplica NIC 36 a la fruta medida a VR?"),
 dict(code="S25", sheet="S25_Venta_fruta", bloque="E · La fruta (NIC 41)",
      titulo="Packing y venta de la fruta cosechada",
      norma="NIC 2.10–12; NIIF 15",
      contexto="Febrero 2027. La fruta cosechada (S23) se procesa en packing (costo de conversión) y se vende a la exportadora.",
      datos=[("Costo atribuido de la fruta en inventario", "={S23.d2}", CLP, "Vínculo S23"),
             ("Packing, embalaje y frío (proveedor)", 12000000, CLP, "Factura"),
             ("Precio de venta", 240000000, CLP, "Liquidación")],
      calc=[("Costo total del inventario vendido", "={d1}+{d2}", CLP, "Costo atribuido + packing"),
            ("Margen bruto", "={d3}-{c1}", CLP, "Precio − costo")],
      asientos=[("Packing (costo de conversión)", [(INVF, "{d2}", None), (PRO, None, "{d2}")]),
                ("Venta", [(CLI, "{d3}", None), (ING, None, "{d3}")]),
                ("Costo de ventas", [(CV, "{c1}", None), (INVF, None, "{c1}")])],
      expl="Después de la cosecha rige NIC 2: el packing se suma al costo del inventario (costo de conversión, NIC 2.12). Al vender, se reconoce el ingreso (NIIF 15) y el costo de ventas. El margen es menor porque parte del resultado ya se reconoció como ganancia por VR en S22 y S23.",
      pista="El packing ocurre después de la cosecha: ¿NIC 41 o NIC 2?"),
 dict(code="S26", sheet="S26_Revision_vida_util", bloque="B · Modelo del costo",
      titulo="Revisión anual de la vida útil y del valor residual (la depreciación sigue y se reevalúa)",
      norma="NIC 16.51, 16.55, 16.61; NIC 8.36–38",
      contexto="31-12-2028. Escenario alternativo a S08 (sin deterioro). Una plaga de la madera acorta la vida productiva de los cerezos: el agrónomo estima que quedan 12 años (no 17) y que el valor residual será de solo 5 millones. Es un cambio de estimación contable.",
      datos=[("Costo de la planta portadora", "={S07.d1}", CLP, "Vínculo S07"),
             ("Depreciación acumulada 2025–2027 (3 años)", "=3*{S07.c2}", CLP, "Vínculo S07"),
             ("Nueva vida útil remanente desde el 01-01-2028 (años)", 12, "0", "Informe agronómico"),
             ("Nuevo valor residual", 5000000, CLP, "Informe agronómico")],
      calc=[("Valor libro al inicio de 2028", "={d1}-{d2}", CLP, "Costo − depreciación acumulada"),
            ("Nueva depreciación anual (redondeada al peso)", "=ROUND(({c1}-{d4})/{d3},0)", CLP, "(Valor libro − nuevo residual) ÷ nueva vida remanente"),
            ("Aumento del gasto anual vs. la cuota original", "={c2}-{S07.c2}", CLP, "Nueva cuota − cuota original")],
      asientos=[("Depreciación 2028 con la nueva estimación", [(GDEP, "{c2}", None), (DEP, None, "{c2}")])],
      expl="La depreciación NO se detiene ni con el modelo del costo ni con el de revaluación. Además, NIC 16.51 exige revisar la vida útil y el valor residual al menos al cierre de cada año (y el método, NIC 16.61). Un cambio es un CAMBIO DE ESTIMACIÓN (NIC 8.36): se aplica en forma prospectiva, desde el periodo del cambio, sin reexpresar años anteriores ni ajustar la depreciación acumulada. NIC 16.55: la depreciación tampoco se detiene porque el huerto esté temporalmente ocioso, salvo que se use el método de unidades de producción.",
      pista="¿Se corrige la depreciación de años anteriores o se ajusta solo hacia adelante?"),
]
CODES = {e["code"]: e for e in EX}


def build(path, docente, present=False):
    wb = Workbook()
    wsI = wb.active; wsI.title = "Sumaria_General"
    wsC = wb.create_sheet("Conceptos_Clave")
    wsP = wb.create_sheet("Plan_de_Cuentas")
    sheets = {e["code"]: wb.create_sheet(e["sheet"]) for e in EX}
    wsX = wb.create_sheet("Clave")
    wsL = wb.create_sheet("Listas")

    # Listas
    for i, (n, _, _) in enumerate(CUENTAS):
        wsL.cell(row=2 + i, column=1, value=n).font = f()
    LISTA = f"Listas!$A$2:$A${1 + len(CUENTAS)}"

    # ---------------- 1ª pasada: posiciones ----------------
    pos = {}       # code -> dict(data={k:row}, calc={k:row}, ...)
    krow = 2       # fila en Clave
    for e in EX:
        p = {"data": {}, "calc": {}, "ckey": {}, "asi": [], "txt": None}
        r = 10
        for k in range(len(e["datos"])):
            p["data"][k + 1] = r; r += 1
        r += 2                         # encabezado cálculos
        p["calc_hdr"] = r - 1
        for k in range(len(e["calc"])):
            p["calc"][k + 1] = r
            p["ckey"][k + 1] = krow; krow += 1
            r += 1
        r += 1
        for glosa, lines in e["asientos"]:
            nslots = max(3, len(lines) + 1)
            a = {"hdr": r, "sub": r + 1, "slots": list(range(r + 2, r + 2 + nslots)),
                 "tot": r + 2 + nslots, "chk": r + 3 + nslots, "keys": list(range(krow, krow + len(lines)))}
            krow += len(lines)
            p["asi"].append(a)
            r = a["chk"] + 2
        p["fund"] = r
        p["txt"] = krow; krow += 1
        pos[e["code"]] = p

    def resolve(tmpl, code, mode):
        """mode: 'clave' (cálculos → Clave), 'local' (cálculos → celda de la hoja)."""
        def rep(m):
            ref = m.group(1)
            if "." in ref:
                c2, k = ref.split(".")
                local = False
            else:
                c2, k = code, ref
                local = True
            kind, n = k[0], int(k[1:])
            sh = CODES[c2]["sheet"]; pp = pos[c2]
            if kind == "d":
                return f"C{pp['data'][n]}" if (local and mode == "local") else f"'{sh}'!$C${pp['data'][n]}"
            if mode == "local" and local:
                return f"C{pp['calc'][n]}"
            return f"Clave!$D${pp['ckey'][n]}"
        return re.sub(r"\{((?:S\d+\.)?[dc]\d+)\}", rep, tmpl)

    # ---------------- Clave ----------------
    head(wsX, 1, ["Sumaria", "Tipo", "Concepto / cuenta", "Valor o Debe", "Haber", "Fundamento", "Pista"], col0=1)
    for c, w in zip("ABCDEFG", [9, 10, 55, 18, 18, 80, 50]):
        wsX.column_dimensions[c].width = w
    for e in EX:
        p = pos[e["code"]]
        for k, (lab, fo, fmt, _) in enumerate(e["calc"], start=1):
            r = p["ckey"][k]
            wsX.cell(row=r, column=1, value=e["code"]); wsX.cell(row=r, column=2, value="Cálculo")
            wsX.cell(row=r, column=3, value=lab)
            c = wsX.cell(row=r, column=4, value=resolve(fo, e["code"], "clave")); c.number_format = fmt
        for a, (glosa, lines) in zip(p["asi"], e["asientos"]):
            for r, (acc, dtok, htok) in zip(a["keys"], lines):
                wsX.cell(row=r, column=1, value=e["code"]); wsX.cell(row=r, column=2, value="Asiento")
                wsX.cell(row=r, column=3, value=acc)
                wsX.cell(row=r, column=4, value=("=" + resolve(dtok, e["code"], "clave")) if dtok else 0).number_format = CLP
                wsX.cell(row=r, column=5, value=("=" + resolve(htok, e["code"], "clave")) if htok else 0).number_format = CLP
        r = p["txt"]
        wsX.cell(row=r, column=1, value=e["code"]); wsX.cell(row=r, column=2, value="Texto")
        wsX.cell(row=r, column=6, value=e["expl"]); wsX.cell(row=r, column=7, value=e["pista"])
    for row in wsX.iter_rows(min_row=2):
        for c in row:
            c.font = f(); c.alignment = WRAP

    green_fill = fill("C6EFCE"); red_fill = fill("FFC7CE")

    def cf(ws, rng):
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"✔"'], fill=green_fill,
                                                      font=Font(name=FONT, color="006100", bold=True, size=13)))
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"✘"'], fill=red_fill,
                                                      font=Font(name=FONT, color="9C0006", bold=True, size=13)))

    def unlock(c):
        c.protection = Protection(locked=False)

    # ---------------- Hojas de sumarias ----------------
    for e in EX:
        ws = sheets[e["code"]]; p = pos[e["code"]]; code = e["code"]
        band(ws, f"SUMARIA {code} · {e['titulo']}", f"{e['bloque']}   |   Norma: {e['norma']}", 8)
        for c, w in zip("ABCDEFGH", [3, 62, 20, 20, 52, 3, 16, 9]):
            ws.column_dimensions[c].width = w
        put(ws, "B4", f"Ref. sumaria: {code}", bold=True)
        put(ws, "B5", f"Norma: {e['norma']}", italic=True)
        put(ws, "C4", "Preparado por:", bold=True); put(ws, "C5", "Revisado por:", bold=True)
        for ref in ("D4", "D5"):
            c = put(ws, ref, None, bg=AMAR); unlock(c)
        ws.merge_cells("D4:E4"); ws.merge_cells("D5:E5")
        # Marcador
        put(ws, "G3", "MARCADOR", bold=True, color="FFFFFF", bg=CEREZA, align=CENTER); ws.merge_cells("G3:H3")
        put(ws, "G4", "Cálculos ✔", bold=True); put(ws, "G5", "de", align=Alignment(horizontal="right"))
        put(ws, "G6", "Asientos ✔", bold=True); put(ws, "G7", "de", align=Alignment(horizontal="right"))
        c1r, cNr = p["calc"][1], p["calc"][len(e["calc"])]
        a1, aN = p["asi"][0]["hdr"], p["asi"][-1]["chk"]
        ws["H4"] = f'=COUNTIF(D{c1r}:D{cNr},"✔")'; ws["H5"] = len(e["calc"])
        ws["H6"] = f'=COUNTIF(C{a1}:C{aN},"✔")'; ws["H7"] = len(e["asientos"])
        for ref in ("H4", "H5", "H6", "H7"):
            ws[ref].font = f(True, size=12); ws[ref].alignment = CENTER; ws[ref].border = BORDE
        # Contexto
        put(ws, "B7", "Contexto: " + e["contexto"]); ws.merge_cells("B7:E7")
        ws.row_dimensions[7].height = 58
        # Datos
        head(ws, 9, ["1. DATOS DEL CASO", "Valor", "Fuente / vínculo"]); ws.merge_cells("D9:E9")
        for k, (lab, val, fmt, src) in enumerate(e["datos"], start=1):
            r = p["data"][k]
            put(ws, f"B{r}", lab)
            if isinstance(val, str) and val.startswith("="):
                c = put(ws, f"C{r}", resolve(val, code, "clave"), color="008000", fmt=fmt)
            else:
                c = put(ws, f"C{r}", val, color=AZUL, fmt=fmt); unlock(c)
            c.alignment = Alignment(horizontal="right", vertical="top")
            put(ws, f"D{r}", src, italic=True, size=9); ws.merge_cells(f"D{r}:E{r}")
        # Cálculos
        h = p["calc_hdr"]
        head(ws, h, ["2. CÁLCULOS (tu respuesta, redondea al peso)", "Resultado", "✔/✘", "Guía de cálculo"])
        for k, (lab, fo, fmt, guia) in enumerate(e["calc"], start=1):
            r = p["calc"][k]; kr = p["ckey"][k]
            put(ws, f"B{r}", lab)
            c = put(ws, f"C{r}", resolve(fo, code, "local") if docente else None, fmt=fmt, bg=AMAR)
            c.alignment = Alignment(horizontal="right", vertical="top"); unlock(c)
            tol = f"IF(ABS(Clave!$D${kr})<10,0.0005,1)"
            ws[f"D{r}"] = f'=IF(C{r}="","—",IF(ABS(C{r}-Clave!$D${kr})<={tol},"✔","✘"))'
            ws[f"D{r}"].alignment = CENTER; ws[f"D{r}"].border = BORDE; ws[f"D{r}"].font = f(True, size=13)
            put(ws, f"E{r}", guia, italic=True, size=9)
        cf(ws, f"D{c1r}:D{cNr}")
        # Asientos
        for n, (a, (glosa, lines)) in enumerate(zip(p["asi"], e["asientos"]), start=1):
            put(ws, f"B{a['hdr']}", f"3.{n} ASIENTO – {glosa}", bold=True, color="FFFFFF", bg=CEREZA)
            ws.merge_cells(f"B{a['hdr']}:E{a['hdr']}")
            head(ws, a["sub"], ["Cuenta ▼", "Debe", "Haber", "Glosa / comentario"])
            dv = DataValidation(type="list", formula1="=" + LISTA, allow_blank=True)
            dv.prompt = "Elige la cuenta del plan de cuentas"; dv.error = "Usa una cuenta de la lista"
            ws.add_data_validation(dv)
            for i, r in enumerate(a["slots"]):
                for col in "BCD":
                    c = ws[f"{col}{r}"]; c.fill = fill(AMAR); c.border = BORDE; c.font = f(); unlock(c)
                    if col != "B":
                        c.number_format = CLP
                dv.add(f"B{r}")
                c = put(ws, f"E{r}", None, size=9); unlock(c)
                if docente and i < len(lines):
                    acc, dtok, htok = lines[i]
                    ws[f"B{r}"] = acc
                    if dtok:
                        ws[f"C{r}"] = "=" + resolve(dtok, code, "local")
                    if htok:
                        ws[f"D{r}"] = "=" + resolve(htok, code, "local")
                        ws[f"B{r}"].alignment = Alignment(indent=3)
            s0, s1 = a["slots"][0], a["slots"][-1]
            put(ws, f"B{a['tot']}", "Totales", bold=True, align=Alignment(horizontal="right"))
            for col in "CD":
                ws[f"{col}{a['tot']}"] = f"=SUM({col}{s0}:{col}{s1})"
                ws[f"{col}{a['tot']}"].number_format = CLP; ws[f"{col}{a['tot']}"].font = f(True); ws[f"{col}{a['tot']}"].border = BORDE
            ws[f"E{a['tot']}"] = (f'=IF(COUNTA(B{s0}:B{s1})=0,"",IF(ABS(C{a["tot"]}-D{a["tot"]})<=1,"Debe = Haber ✔",'
                                  f'"Descuadre de "&FIXED(C{a["tot"]}-D{a["tot"]},0)))')
            ws[f"E{a['tot']}"].font = f(True, size=9); ws[f"E{a['tot']}"].border = BORDE
            Bs = f"$B${s0}:$B${s1}"; Cs = f"$C${s0}:$C${s1}"; Ds = f"$D${s0}:$D${s1}"
            conds = []
            for kr in a["keys"]:
                conds.append(f"ABS(SUMIFS({Cs},{Bs},Clave!$C${kr})-Clave!$D${kr})<=1")
                conds.append(f"ABS(SUMIFS({Ds},{Bs},Clave!$C${kr})-Clave!$E${kr})<=1")
            k0, k1 = a["keys"][0], a["keys"][-1]
            conds.append(f"ABS(SUM({Cs})-SUM(Clave!$D${k0}:$D${k1}))<=1")
            conds.append(f"ABS(SUM({Ds})-SUM(Clave!$E${k0}:$E${k1}))<=1")
            put(ws, f"B{a['chk']}", "¿Asiento correcto? (cuentas y montos, en cualquier orden)", bold=True, align=Alignment(horizontal="right"))
            ws[f"C{a['chk']}"] = f'=IF(COUNTA(B{s0}:B{s1})=0,"—",IF(AND({",".join(conds)}),"✔","✘"))'
            ws[f"C{a['chk']}"].alignment = CENTER; ws[f"C{a['chk']}"].border = BORDE; ws[f"C{a['chk']}"].font = f(True, size=13)
            cf(ws, f"C{a['chk']}")
        # Fundamento
        fr = p["fund"]; t = p["txt"]
        put(ws, f"B{fr}", "4. FUNDAMENTO NORMATIVO Y CONCLUSIÓN", bold=True, color="FFFFFF", bg=VERDE2)
        ws.merge_cells(f"B{fr}:E{fr}")
        ws[f"B{fr+1}"] = (f'=IF(AND(H4=H5,H6=H7),"✔ "&Clave!$F${t},'
                          f'"🔒 Completa correctamente cálculos y asientos para desbloquear el fundamento.  Pista: "&Clave!$G${t})')
        ws[f"B{fr+1}"].font = f(size=10); ws[f"B{fr+1}"].alignment = WRAP; ws[f"B{fr+1}"].border = BORDE
        ws.merge_cells(f"B{fr+1}:E{fr+1}")
        ws.row_dimensions[fr + 1].height = 95
        put(ws, f"B{fr+3}", "← Volver a la Sumaria General", color="0563C1", border=False)
        ws[f"B{fr+3}"].hyperlink = "#'Sumaria_General'!A1"
        ws.freeze_panes = "A9"
        ws.sheet_view.showGridLines = False
        ws.protection.sheet = True; ws.protection.formatColumns = False; ws.protection.formatRows = False
        ws.sheet_properties.tabColor = {"A": VERDE2, "B": "1F4E79", "C": "7030A0", "D": CEREZA, "E": "C55A11"}[e["bloque"][0]]
        ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    # ---------------- Sumaria general ----------------
    band(wsI, "SUMARIA GENERAL · Contabilización de plantas portadoras (NIC 16 / 36 / 12 / 23) y fruta (NIC 41)",
         "26 sumarias resueltas paso a paso: datos → cálculos → asientos → fundamento. Caso: Agrícola Los Aromos SpA (ficticio).", 11)
    for c, w in zip("ABCDEFGHIJK", [3, 8, 34, 58, 30, 10, 8, 10, 8, 10, 16]):
        wsI.column_dimensions[c].width = w
    if docente:
        put(wsI, "B3", "VERSIÓN DOCENTE: todas las sumarias están resueltas y la hoja Clave está visible.", bold=True, color="FFFFFF", bg=CEREZA)
        wsI.merge_cells("B3:K3")
    inst = ["Cómo usar: abre cada sumaria (enlace en la columna B), lee el contexto y los DATOS (azul = editable por el docente; verde = vínculo con otra sumaria).",
            "Completa los CÁLCULOS (celdas amarillas, redondea al peso) y arma cada ASIENTO eligiendo la cuenta ▼ y digitando el monto en Debe o Haber (el orden de las líneas no importa).",
            "Al completar todo correctamente se desbloquea el FUNDAMENTO NORMATIVO. La hoja Conceptos_Clave resume la teoría (deterioro vs. revaluación, ORI, cuentas acumuladoras)."]
    for i, t in enumerate(inst):
        put(wsI, f"B{4+i}", t, size=9); wsI.merge_cells(f"B{4+i}:K{4+i}")
    head(wsI, 8, ["Ref.", "Bloque", "Operación", "Norma", "Cálc. ✔", "de", "Asient. ✔", "de", "% logro", "Estado"])
    for i, e in enumerate(EX):
        r = 9 + i; sh = e["sheet"]
        c = put(wsI, f"B{r}", e["code"], bold=True, color="0563C1", align=CENTER)
        c.hyperlink = f"#'{sh}'!A1"
        put(wsI, f"C{r}", e["bloque"], size=9)
        put(wsI, f"D{r}", e["titulo"], size=9)
        put(wsI, f"E{r}", e["norma"], size=9, italic=True)
        for col, src in zip("FGHI", ("H4", "H5", "H6", "H7")):
            wsI[f"{col}{r}"] = f"='{sh}'!{src}"
        wsI[f"J{r}"] = f"=IF(G{r}+I{r}=0,0,(F{r}+H{r})/(G{r}+I{r}))"
        wsI[f"K{r}"] = f'=IF(F{r}+H{r}=0,"Pendiente",IF(J{r}=1,"✔ Cerrada","En revisión"))'
        for col in "FGHIJK":
            wsI[f"{col}{r}"].border = BORDE; wsI[f"{col}{r}"].alignment = CENTER; wsI[f"{col}{r}"].font = f(col == "K", size=9)
        wsI[f"J{r}"].number_format = "0%"
        wsI.row_dimensions[r].height = 30
    last = 8 + len(EX); tr = last + 1
    put(wsI, f"D{tr}", "TOTAL", bold=True, bg=VERDE_CLARO, align=Alignment(horizontal="right"))
    for col in "FGHI":
        wsI[f"{col}{tr}"] = f"=SUM({col}9:{col}{last})"
    wsI[f"J{tr}"] = f"=IF(G{tr}+I{tr}=0,0,(F{tr}+H{tr})/(G{tr}+I{tr}))"
    wsI[f"K{tr}"] = f"=IF(J{tr}<0.6,1+3*J{tr}/0.6,4+3*(J{tr}-0.6)/0.4)"
    for col in "FGHIJK":
        c = wsI[f"{col}{tr}"]; c.font = f(True, size=11); c.border = BORDE; c.fill = fill(VERDE_CLARO); c.alignment = CENTER
    wsI[f"J{tr}"].number_format = "0%"; wsI[f"K{tr}"].number_format = '"Nota "0.0'
    wsI.conditional_formatting.add(f"J9:J{last}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="2E7D4F"))
    wsI.conditional_formatting.add(f"K9:K{last}", CellIsRule(operator="equal", formula=['"✔ Cerrada"'], fill=green_fill))
    put(wsI, f"B{tr+2}", "Nota en escala 1,0 – 7,0 con 60% de exigencia. Cada cálculo y cada asiento vale un punto.", italic=True, size=9, border=False)
    wsI.merge_cells(f"B{tr+2}:K{tr+2}")
    wsI.freeze_panes = "A9"
    wsI.sheet_view.showGridLines = False
    wsI.protection.sheet = True; wsI.protection.formatColumns = False

    # ---------------- Plan de cuentas ----------------
    band(wsP, "PLAN DE CUENTAS DEL CASO", "Las listas desplegables de los asientos usan estas cuentas.", 4)
    for c, w in zip("ABCD", [3, 60, 42, 14]):
        wsP.column_dimensions[c].width = w
    head(wsP, 4, ["Cuenta", "Clasificación", "Naturaleza"])
    for i, (n, t, nat) in enumerate(CUENTAS):
        r = 5 + i
        bg = VERDE_CLARO if "acumuladora" in t else ("EDE2F6" if "Otros resultados" in t else None)
        put(wsP, f"B{r}", n, bold=bool(bg), bg=bg); put(wsP, f"C{r}", t, bg=bg); put(wsP, f"D{r}", nat, align=CENTER, bg=bg)
    put(wsP, f"B{6+len(CUENTAS)}", "Verde: cuentas ACUMULADORAS (se cargan durante la formación o la temporada y se cierran al capitalizar o cosechar). "
        "Morado: patrimonio – ORI (nunca se recicla a resultados).", italic=True, size=9, border=False)
    wsP.merge_cells(f"B{6+len(CUENTAS)}:D{6+len(CUENTAS)}")
    wsP.sheet_view.showGridLines = False; wsP.protection.sheet = True

    # ---------------- Conceptos clave ----------------
    band(wsC, "CONCEPTOS CLAVE · Respuestas a las dudas de la sesión", "Deterioro vs. revaluación · ORI · 'reversar la depreciación' · cuentas acumuladoras", 5)
    for c, w in zip("ABCDE", [3, 30, 45, 45, 45]):
        wsC.column_dimensions[c].width = w
    r = 4
    put(wsC, f"B{r}", "1. ¿El deterioro queda fuera del avalúo (revaluación) y 'continúa'?", bold=True, color="FFFFFF", bg=CEREZA)
    wsC.merge_cells(f"B{r}:E{r}"); r += 1
    txt = ("Estás en lo correcto en una parte: la revaluación NO reemplaza a NIC 36. El deterioro se sigue evaluando en cada cierre (indicios: plagas, virus, heladas, "
           "caída de precios, NIC 36.12) aunque el activo esté revaluado. En ese sentido, 'continúa'.\n"
           "Lo que hay que corregir: el deterioro NO es independiente del superávit de revaluación. En un activo revaluado, la pérdida por deterioro se trata como una "
           "DISMINUCIÓN DE REVALUACIÓN (NIC 36.60–61): primero se carga al superávit de ese activo en ORI y solo el exceso va a resultados. El reverso sigue el camino "
           "inverso (NIC 36.119–120): primero a resultados hasta lo antes cargado a resultados y el resto a ORI.\n"
           "Además: (a) si el activo está a VR al día, el deterioro solo surge por los costos de disposición o por un valor en uso menor (NIC 36.5); "
           "(b) en la siguiente revaluación, el deterioro acumulado se elimina junto con la depreciación acumulada; "
           "(c) en el modelo del costo, todo el deterioro va a resultados (NIC 36.60). Practica en S08–S10 (costo) y S18–S19 (revaluación).\n"
           "(d) La FRUTA medida a VR − CV (NIC 41) no se somete a NIC 36 (NIC 36.2(g)): sus bajas de valor van directo a resultados (S24).")
    put(wsC, f"B{r}", txt); wsC.merge_cells(f"B{r}:E{r}"); wsC.row_dimensions[r].height = 175; r += 2

    put(wsC, f"B{r}", "2. Cuadro comparativo", bold=True, color="FFFFFF", bg=CEREZA); wsC.merge_cells(f"B{r}:E{r}"); r += 1
    head(wsC, r, ["Concepto", "NIC 16 – Modelo del costo", "NIC 16 – Modelo de revaluación", "NIC 41 – Fruta en el árbol"]); r += 1
    tabla = [
        ("Medición posterior", "Costo − depreciación − deterioro", "VR a la fecha de revaluación − depreciación y deterioro posteriores", "VR − costos de venta en cada cierre"),
        ("Depreciación", "Sí, sobre el costo", "Sí, sobre el valor revaluado", "No se deprecia"),
        ("Aumentos de valor", "No se reconocen", "ORI (superávit), salvo que reviertan una baja previa en resultados", "Resultados (NIC 41.26)"),
        ("Disminuciones de valor", "Vía deterioro (NIC 36) a resultados", "Primero contra el superávit del activo (ORI), el exceso a resultados", "Resultados"),
        ("Deterioro NIC 36", "Sí; todo a resultados", "Sí; primero contra el superávit (ORI), el exceso a resultados", "No aplica (NIC 36.2)"),
        ("Reverso del deterioro", "A resultados, con tope NIC 36.117", "Resultados hasta lo antes cargado a resultados; el resto a ORI", "No aplica"),
        ("¿Recicla a resultados?", "—", "NUNCA. Se transfiere a resultados acumulados (NIC 16.41)", "—"),
        ("Impuesto diferido (Chile)", "Por diferencias con la base tributaria", "Sobre el superávit, en ORI (NIC 12.61A)", "Sobre el ajuste a VR, en resultados"),
        ("Frecuencia", "—", "Regular; toda la clase de activos a la vez (NIC 16.34 y 16.36)", "Cada fecha de reporte"),
    ]
    for row in tabla:
        for i, v in enumerate(row):
            put(wsC, f"{L(2+i)}{r}", v, bold=(i == 0), bg=VERDE_CLARO if i == 0 else None, size=9)
        wsC.row_dimensions[r].height = 40; r += 1
    r += 1
    put(wsC, f"B{r}", "3. 'Reversar la depreciación' al revaluar: dos métodos (NIC 16.35)", bold=True, color="FFFFFF", bg=CEREZA)
    wsC.merge_cells(f"B{r}:E{r}"); r += 1
    put(wsC, f"B{r}", "(b) Eliminación (S11): se carga la depreciación acumulada contra el importe bruto (D Dep. acumulada / H Plantas) y luego se ajusta el neto al VR contra el superávit (ORI). "
        "Es lo que en la práctica se llama 'reversar la depreciación'. No genera ingreso: es una reclasificación dentro del activo.\n"
        "(a) Reexpresión proporcional (S13): bruto y depreciación se multiplican por el mismo factor. El superávit es idéntico; solo cambia la presentación en notas.\n"
        "Después de revaluar, la depreciación se calcula sobre el valor revaluado y la porción realizada del superávit puede transferirse a resultados acumulados (S14).")
    wsC.merge_cells(f"B{r}:E{r}"); wsC.row_dimensions[r].height = 85; r += 2
    put(wsC, f"B{r}", "4. Cuentas acumuladoras (cuenta 'pozo' o puente): de la plantación a la planta productora", bold=True, color="FFFFFF", bg=CEREZA)
    wsC.merge_cells(f"B{r}:E{r}"); r += 1
    put(wsC, f"B{r}", "• Durante la formación (S01–S05) todo costo directamente atribuible se carga a 'Plantaciones en formación' (NIC 16), cuenta que NO se deprecia.\n"
        "• En la fecha de madurez productiva (S06) se cierra la cuenta acumuladora: D Plantas portadoras en producción / H Plantaciones en formación. Desde ese momento se deprecia y no se capitalizan más costos.\n"
        "• Criterio de madurez: la planta está en la ubicación y condición para producir como lo prevé la gerencia (NIC 16.16(b)). En la práctica se fija en la política contable "
        "(p. ej., el año en que se alcanza el 70% del rendimiento normal) y se aplica de forma uniforme por especie.\n"
        "• Desde la madurez, la cuenta acumuladora de cada temporada es 'Activo biológico – Fruta en desarrollo' (NIC 41) (S21). Al cierre se ajusta a VR − CV (S22) y al cosechar pasa a inventario NIC 2 (S23).\n"
        "• IMPORTANTE: la planta NO se capitaliza 'desde la cosecha'. La fruta es un activo distinto del árbol. Cargar costos de la fruta al árbol (o al revés) mezcla NIC 16 con NIC 41.")
    wsC.merge_cells(f"B{r}:E{r}"); wsC.row_dimensions[r].height = 140; r += 2
    put(wsC, f"B{r}", "5. Durante la formación: ¿a qué se carga cada costo?", bold=True, color="FFFFFF", bg=CEREZA); wsC.merge_cells(f"B{r}:E{r}"); r += 1
    head(wsC, r, ["Costo", "¿Se capitaliza?", "Cuenta", "Fundamento"]); r += 1
    cap = [("Preparación de suelo, plantas, plantación", "Sí", "Plantaciones en formación", "NIC 16.16–17"),
           ("Fertilizantes, riego, poda de formación, mano de obra del huerto", "Sí", "Plantaciones en formación", "NIC 16.17, 22A"),
           ("Intereses del crédito específico (activo apto)", "Sí, neto del rendimiento de inversiones temporales", "Plantaciones en formación", "NIC 23.8, 23.12"),
           ("Administración general, oficina central", "No", "Gastos de administración", "NIC 16.19"),
           ("Plantas muertas por helada (desperdicio anormal)", "No", "Pérdida por siniestro", "NIC 16.22"),
           ("Venta de fruta antes de la madurez", "No rebaja el costo", "Ingresos y costo de ventas", "NIC 16.20A"),
           ("Costos después de la madurez productiva", "No (van a la fruta NIC 41 o a gasto)", "Activo biológico / gasto", "NIC 16.20"),
           ("Riego tecnificado, mallas, techos", "Sí, como PP&E separado", "Otro PP&E (no en este caso)", "NIC 16.43–44")]
    for row in cap:
        for i, v in enumerate(row):
            put(wsC, f"{L(2+i)}{r}", v, bold=(i == 0), size=9, bg=VERDE_CLARO if i == 0 else None)
        wsC.row_dimensions[r].height = 30; r += 1
    r += 1
    put(wsC, f"B{r}", "6. ¿La depreciación se 'congela' al revaluar? ¿Cuándo se detiene?", bold=True, color="FFFFFF", bg=CEREZA)
    wsC.merge_cells(f"B{r}:E{r}"); r += 1
    put(wsC, f"B{r}", "• NO se detiene al revaluar: NIC 16.31 define el valor revaluado como VR en la fecha de revaluación MENOS la depreciación y el deterioro POSTERIORES. "
        "Después de cada revaluación se deprecia el nuevo valor en la vida remanente (S14, S17).\n"
        "• Se REEVALÚA cada año: la vida útil y el valor residual se revisan al menos al cierre de cada ejercicio (NIC 16.51) y el método también (NIC 16.61). "
        "Un cambio es una estimación: se aplica hacia adelante, sin reexpresar (NIC 8.36) (S26).\n"
        "• La depreciación SÍ se detiene solo cuando: (a) el activo se clasifica como mantenido para la venta (NIIF 5.25); (b) se da de baja (NIC 16.55); "
        "(c) el valor residual iguala o supera el valor libro (NIC 16.54); o (d) el activo está totalmente depreciado.\n"
        "• NO se detiene porque el huerto esté ocioso o fuera de uso temporal (NIC 16.55), salvo que se use el método de unidades de producción.\n"
        "• Al revaluar, la depreciación ACUMULADA se elimina o se reexpresa (S11 y S13), pero el GASTO de depreciación continúa en los años siguientes.\n"
        "• La fruta (NIC 41) nunca se deprecia: se mide a VR − CV.")
    wsC.merge_cells(f"B{r}:E{r}"); wsC.row_dimensions[r].height = 150; r += 1
    put(wsC, f"B{r+1}", "Referencias: NIC 2, 8, 12, 16, 23, 36, 41; NIIF 13; NIIF 15. Tasa de impuesto: 27% régimen general (25% Pro Pyme). "
        "Verifica la redacción vigente y la tasa aplicable a la empresa.", italic=True, size=9, border=False)
    wsC.merge_cells(f"B{r+1}:E{r+1}")
    wsC.sheet_view.showGridLines = False; wsC.protection.sheet = True; wsC.protection.formatRows = False

    # visibilidad
    wsL.sheet_state = "hidden"
    wsX.protection.sheet = True
    if not docente:
        wsX.sheet_state = "hidden"
    for ws in (wsI, wsC, wsP):
        ws.sheet_properties.tabColor = VERDE
    if present:
        from openpyxl.formatting.formatting import ConditionalFormattingList
        HID = AMAR
        for e in EX:
            ws = sheets[e["code"]]; p = pos[e["code"]]
            ws.conditional_formatting = ConditionalFormattingList()
            def hide(ref, color):
                c = ws[ref]; fo = c.font
                c.font = Font(name=FONT, bold=fo.bold, italic=fo.italic, size=fo.size, color=color)
            for k, r in p["calc"].items():
                hide(f"C{r}", HID); hide(f"D{r}", "FFFFFF")
            for a in p["asi"]:
                for r in a["slots"]:
                    for col in "BCD":
                        hide(f"{col}{r}", HID)
                for col in "CDE":
                    hide(f"{col}{a['tot']}", "FFFFFF")
                hide(f"C{a['chk']}", "FFFFFF")
            hide(f"B{p['fund']+1}", "FFFFFF")
            for ref in ("H4", "H6"):
                hide(ref, "FFFFFF")
            ws["B3"] = ("MODO PRESENTACIÓN: las respuestas están escritas pero ocultas (letra del mismo color de la celda). "
                        "Para mostrarlas: selecciona las celdas o la fila → Inicio → Color de fuente → Negro.")
            ws["B3"].font = Font(name=FONT, bold=True, color=CEREZA, size=9)
            ws.merge_cells("B3:E3")
        for ws in wb.worksheets:
            ws.protection.sheet = False
        wsI.conditional_formatting = ConditionalFormattingList()
        for r in range(9, 9 + len(EX) + 1):
            for col in "FHJK":
                c = wsI[f"{col}{r}"]; c.font = Font(name=FONT, size=9, color="FFFFFF")
        wsX.sheet_state = "hidden"
    wb.active = 0
    wb.save(path)


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "."
    build(f"{out}/NIC16_NIC41_Sumarias_Contables_ALUMNO.xlsx", docente=False)
    build(f"{out}/NIC16_NIC41_Sumarias_Contables_DOCENTE.xlsx", docente=True)
    build(f"{out}/NIC16_NIC41_Sumarias_DOCENTE_PRESENTACION.xlsx", docente=True, present=True)
    print("ok")
