# -*- coding: utf-8 -*-
"""Genera el juego interactivo NIC 41 / NIC 16 / NIIF 13 (versión participante y versión docente).

Uso:  python build_nic41.py <carpeta_salida>
"""
import sys
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as L

FONT = "Arial"
VERDE = "1F5C3A"; VERDE2 = "2E7D4F"; VERDE_CLARO = "E3F1E7"; CEREZA = "9B1B30"
AMAR = "FFF2B3"; GRIS = "F2F2F2"; AZUL = "0000FF"
CLP = '$#,##0;($#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'
thin = Side(style="thin", color="BFBFBF")
BORDE = Border(left=thin, right=thin, top=thin, bottom=thin)


def f(bold=False, color="000000", size=10, italic=False):
    return Font(name=FONT, bold=bold, color=color, size=size, italic=italic)


def fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def title(ws, text, sub=None, width_cols=10):
    ws["A1"] = text
    ws["A1"].font = f(True, "FFFFFF", 16)
    for c in range(1, width_cols + 1):
        ws.cell(row=1, column=c).fill = fill(VERDE)
        ws.cell(row=2, column=c).fill = fill(VERDE2)
    ws.row_dimensions[1].height = 30
    if sub:
        ws["A2"] = sub
        ws["A2"].font = f(False, "FFFFFF", 10, True)


def header(ws, row, labels, col0=1, color=VERDE2):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=col0 + i, value=lab)
        c.font = f(True, "FFFFFF")
        c.fill = fill(color)
        c.alignment = CENTER
        c.border = BORDE


def cellw(ws, ref, value, bold=False, color="000000", fmt=None, bg=None, wrap=True, align=None, size=10, italic=False):
    c = ws[ref]
    c.value = value
    c.font = f(bold, color, size, italic)
    if fmt:
        c.number_format = fmt
    if bg:
        c.fill = fill(bg)
    c.alignment = align or (WRAP if wrap else Alignment(vertical="top"))
    c.border = BORDE
    return c


def inp(ws, ref, value=None, fmt=None):
    """Celda de supuesto editable: texto azul."""
    c = cellw(ws, ref, value, color=AZUL, fmt=fmt)
    c.protection = Protection(locked=False)
    return c


# ---------------------------------------------------------------------------
# LISTAS DESPLEGABLES
# ---------------------------------------------------------------------------
TRAT = [
    "NIC 16 – Planta portadora en formación (capitalizar)",
    "NIC 16 – Otro PP&E (estructuras, maquinaria, riego)",
    "NIC 41 – Costo acumulado en fruta en desarrollo (luego a VR)",
    "NIC 2 – Inventario de insumos (no aplicados)",
    "NIC 2 – Costo del producto agrícola cosechado",
    "Gasto de venta (resultado)",
    "Gasto del periodo / administración (resultado)",
    "NIC 20 – Subvención gubernamental",
]
NORMAS = [
    "NIC 16 – Propiedades, planta y equipo",
    "NIC 41 – Agricultura",
    "NIC 2 – Inventarios",
    "NIIF 15 – Ingresos de contratos con clientes",
    "NIC 20 – Subvenciones del gobierno",
    "NIIF 16 – Arrendamientos",
    "Ninguna – no existe activo reconocible",
]
MEDICION = [
    "Costo (acumulación de costos de establecimiento y formación)",
    "Costo menos depreciación y deterioro (o modelo de revaluación)",
    "VR menos costos de venta",
    "VR menos costos de venta en el punto de cosecha (= costo atribuido)",
    "Menor entre costo y valor neto realizable",
    "Precio de transacción asignado a obligaciones de desempeño",
    "No se mide – no hay activo",
    "Valor presente de todas las cosechas futuras",
]
EXISTE = [
    "Sí – fruta existente en transformación biológica (NIC 41)",
    "No – solo yemas / cosecha futura (no hay activo)",
    "No – planta en formación sin fruta comercial (NIC 16)",
    "Sí – pero medir al costo (NIC 41.24, poca transformación)",
    "Sí – incluir también la cosecha de la temporada siguiente",
    "No – la fruta ya fue cosechada y está en NIC 2",
    "Sí – medir junto con la planta portadora como un solo activo",
]
CUENTAS = [
    "Banco",
    "Proveedores / Cuentas por pagar",
    "Remuneraciones por pagar",
    "Clientes / Deudores comerciales",
    "Inventario de insumos agrícolas (NIC 2)",
    "Inventario de fruta cosechada (NIC 2)",
    "Terrenos agrícolas (NIC 16)",
    "Plantas portadoras en formación (NIC 16)",
    "Plantas portadoras en producción (NIC 16)",
    "Depreciación acumulada plantas portadoras",
    "Activo biológico – Fruta en desarrollo (NIC 41)",
    "Ganancia por cambio en VR menos costos de venta (resultado)",
    "Pérdida por cambio en VR menos costos de venta (resultado)",
    "Ingresos de actividades ordinarias (NIIF 15)",
    "Costo de ventas",
    "Costo de explotación agrícola (resultado)",
    "Gasto de venta",
    "Ingreso por subvención gubernamental (resultado)",
    "Subvención diferida (pasivo)",
]
CUENTAS_RESULTADO = [
    "Ganancia por cambio en VR menos costos de venta (resultado)",
    "Pérdida por cambio en VR menos costos de venta (resultado)",
    "Ingresos de actividades ordinarias (NIIF 15)",
    "Costo de ventas",
    "Costo de explotación agrícola (resultado)",
    "Gasto de venta",
    "Ingreso por subvención gubernamental (resultado)",
]
MAPA = [
    "NIC 16 – Planta portadora",
    "NIC 16 – Terreno u otro PP&E",
    "NIC 41 – Activo biológico (VR − costos de venta)",
    "NIC 2 – Inventario",
    "NIC 40 – Propiedad de inversión",
    "NIIF 16 – Activo por derecho de uso",
    "No se reconoce como activo (separado)",
]
ESCENARIOS = [
    ("Base", 1.00, 1.00),
    ("Optimista – precios altos", 1.10, 1.05),
    ("Pesimista – caída de precios", 0.85, 0.95),
    ("Helada en floración", 1.00, 0.60),
    ("Apreciación del peso (TC −10%)", 0.90, 1.00),
    ("Lluvia en cosecha (partidura)", 0.92, 0.80),
]

# ---------------------------------------------------------------------------
# DATOS DEL CASO (ficticio)
# ---------------------------------------------------------------------------
PARC = ["P01", "P02", "P03", "P04", "P05", "P06", "P07", "P08"]
D = {
    "Cultivo": ["Cerezo", "Cerezo", "Almendro", "Almendro", "Duraznero", "Duraznero", "Naranjo", "Naranjo"],
    "Variedad": ["Regina", "Santina", "Nonpareil", "Independence (plantado 2024)", "Conservero Andross",
                 "Elegant Lady (fresco)", "Lane Late", "Navelina"],
    "Estado": [
        "Fruta en pinta en el árbol; cosecha 10–25 ene 2027",
        "Cosechada en nov 2026; solo yemas florales para la temporada 2027-28",
        "Fruto cuajado, llenado de pepa; cosecha mar 2027",
        "Plantación en formación (año 3), sin producción comercial; 1ª cosecha esperada 2028",
        "Fruto en crecimiento (endurecimiento de carozo); cosecha feb 2027",
        "Fruto en maduración; cosecha ene 2027",
        "Fruto recién cuajado (cuaja nov 2026); cosecha jul–ago 2027",
        "Fruto en crecimiento; cosecha may 2027",
    ],
    "ha": [12, 10, 20, 8, 10, 6, 15, 9],
    "kgha": [12000, 11000, 2800, 800, 40000, 30000, 45000, 40000],
    "pexp": [0.80, 0.80, 0.90, 0.90, 0.0, 0.55, 0.60, 0.65],
    "pr_exp": [5800, 5800, 4600, 4600, 0, 1500, 900, 850],
    "pr_int": [900, 900, 3000, 3000, 230, 600, 400, 380],
    "c_pend": [450000, 3200000, 900000, 2500000, 1200000, 600000, 2800000, 1900000],
    "c_cos": [600, 600, 700, 700, 45, 120, 80, 80],
    "c_trans": [1300, 1300, 250, 250, 15, 450, 280, 260],
    "c_venta": [0.08, 0.08, 0.05, 0.05, 0.0, 0.08, 0.08, 0.08],
    "c_contr": [350000, 3800000, 600000, 1500000, 500000, 300000, 1400000, 1000000],
    "prob": [0.92, 0.80, 0.85, 0.70, 0.88, 0.90, 0.75, 0.80],
    "meses": [1, 11, 3, 15, 2, 1, 7, 5],
    "acum": [95000000, 0, 70000000, 0, 38000000, 30000000, 28000000, 30000000],
    "anio_pl": [2016, 2017, 2014, 2024, 2018, 2020, 2012, 2015],
    "costo_pp": [28000000, 27000000, 18000000, 14000000, 12000000, 13000000, 16000000, 15000000],
    "anio_prod": [2019, 2020, 2018, 2028, 2021, 2023, 2016, 2019],
    "vida": [20, 20, 25, 25, 15, 15, 30, 30],
    "terreno": [30000000, 30000000, 25000000, 25000000, 22000000, 22000000, 20000000, 20000000],
    "riego": [3500000, 3500000, 3000000, 4200000, 2800000, 2800000, 3200000, 3200000],
}
KEY_EXISTE = [EXISTE[0], EXISTE[1], EXISTE[0], EXISTE[2], EXISTE[0], EXISTE[0], EXISTE[0], EXISTE[0]]
ALT_EXISTE = ["", "", "", "", "", "", EXISTE[3], ""]

# Líneas de costos de insumos: (parcela, etapa, actividad, unidad, cantidad, costo unit, clave, alt, ok, bad)
COSTOS = [
    ("P01", "Receso / brotación", "Aplicación de cianamida hidrogenada (rompe receso, uniforma floración)", "lt", 260, 9500, TRAT[2], "",
     "Insumo aplicado a la producción de la fruta de la temporada en curso: se acumula en el activo biológico y al cierre se ajusta a VR − CV (NIC 41.12).",
     "Es un insumo ya aplicado que busca producir la fruta de esta temporada; no mejora la planta portadora ni queda en bodega."),
    ("P01", "Floración", "Arriendo de colmenas para polinización", "colmena", 96, 38000, TRAT[2], "",
     "La polinización origina la fruta de la temporada: costo de transformación biológica de la fruta (NIC 41).",
     "Piensa qué activo se beneficia: la polinización crea fruta, no la planta."),
    ("P01", "Crecimiento del fruto", "Nitrato de calcio aplicado (firmeza del fruto)", "kg", 2400, 950, TRAT[2], "",
     "Insumo aplicado a la fruta en desarrollo → activo biológico NIC 41.",
     "Ya fue aplicado (no es inventario) y su objetivo es la calidad de la fruta de esta temporada."),
    ("P01", "Crecimiento del fruto", "Techos plásticos antilluvia (estructura con vida útil de 5 años)", "ha", 12, 9500000, TRAT[1], "",
     "Estructura que se usa durante varias temporadas: PP&E bajo NIC 16, separada de la planta portadora y depreciada en su vida útil.",
     "Dura más de un periodo y no es un ser vivo: no es NIC 41 ni gasto."),
    ("P01", "Bodega", "Fungicida comprado y NO aplicado al 31-12", "lt", 300, 28000, TRAT[3], "",
     "Mientras no se aplique es un insumo en bodega: inventario NIC 2.",
     "Si aún está en bodega no ha participado en ninguna transformación biológica."),
    ("P01", "Venta", "Comisión de la exportadora por cerezas tempranas ya vendidas en dic-2026", "% venta", 1, 14500000, TRAT[5], "",
     "Costo incremental de la venta ya realizada: gasto de venta del periodo.",
     "La fruta ya se vendió: el costo no puede acumularse en un activo que ya no existe."),
    ("P02", "Post-cosecha", "Embalaje, frío y packing de cerezas cosechadas en nov-2026 (en stock)", "caja 5 kg", 22000, 1650, TRAT[4], "",
     "Después de la cosecha la fruta es inventario (NIC 2.20): los costos de conversión se suman al costo atribuido (VR − CV en el punto de cosecha).",
     "Una vez cosechada, la fruta deja NIC 41. ¿Qué norma rige el procesamiento posterior?"),
    ("P02", "Post-cosecha (yemas)", "Fertilización post-cosecha para formación de yemas 2027-28", "kg", 1500, 900, TRAT[6], "",
     "Al 31-12 no existe fruta de la temporada 2027-28: no hay activo biológico NIC 41 que acumule el costo. Posición técnica: gasto del periodo (mantención de la planta portadora, NIC 16.12). OJO: algunas entidades lo activan como 'costo de la temporada siguiente'; es un punto de juicio para debatir.",
     "¿Existe hoy fruta de la próxima temporada? Si no hay activo NIC 41, el costo no puede acumularse ahí."),
    ("P03", "Floración", "Arriendo de colmenas para polinización", "colmena", 160, 40000, TRAT[2], "",
     "Costo de transformación biológica de la almendra de la temporada en curso → NIC 41.",
     "La polinización crea fruta, no planta portadora."),
    ("P03", "Crecimiento del fruto", "Energía de bombeo para riego de la temporada", "kWh", 85000, 130, TRAT[2], "",
     "Costo de producción de la cosecha en curso: se acumula en el activo biológico.",
     "Es un costo de operar el huerto en la temporada, no una mejora del sistema de riego."),
    ("P03", "Crecimiento del fruto", "Insecticida aplicado contra polilla", "lt", 400, 32000, TRAT[2], "",
     "Insumo aplicado para proteger la fruta en desarrollo → NIC 41.",
     "Ya fue aplicado y protege la cosecha de la temporada."),
    ("P03", "Activo fijo", "Remecedor de almendros (maquinaria de cosecha)", "unidad", 1, 48000000, TRAT[1], "",
     "Maquinaria usada durante muchas temporadas: NIC 16 (otro PP&E).",
     "Dura varios años y no es un ser vivo."),
    ("P04", "Formación", "Plantas injertadas para reposición de fallas", "planta", 400, 6500, TRAT[0], "",
     "Huerto aún no productivo: los costos de establecimiento y formación se capitalizan como planta portadora en formación (NIC 16.22A, similar a un activo autoconstruido).",
     "El huerto no produce aún: no hay fruta que valorar. ¿A qué activo de largo plazo pertenece?"),
    ("P04", "Formación", "Poda de formación y conducción de árboles jóvenes", "jornada", 60, 45000, TRAT[0], "",
     "Labor necesaria para dejar la planta en condiciones de producir: se capitaliza en la planta portadora en formación.",
     "La poda de formación construye la estructura del árbol (futura planta portadora)."),
    ("P04", "Formación", "Fertilización de plantas en formación", "kg", 1600, 900, TRAT[0], "",
     "Hasta que la planta esté en la condición necesaria para producir, los costos se capitalizan (NIC 16.22A).",
     "No hay fruta comercial: el costo construye el activo NIC 16."),
    ("P05", "Cuaja y raleo", "Raleo manual de frutos", "jornada", 220, 42000, TRAT[2], "",
     "El raleo determina calibre y calidad de la fruta de la temporada → NIC 41.",
     "La labor actúa sobre la fruta, no sobre el árbol."),
    ("P05", "Crecimiento del fruto", "Fertilización potásica aplicada", "kg", 3000, 780, TRAT[2], "",
     "Insumo aplicado a la producción en curso → activo biológico.",
     "Ya fue aplicado, por lo que no es inventario."),
    ("P05", "Administración", "Honorarios de contabilidad y gerencia general del fundo", "mes", 12, 2200000, TRAT[6], "",
     "Costo de administración general, no atribuible a la transformación biológica: gasto del periodo.",
     "¿Este costo hace crecer la fruta o mantiene la empresa?"),
    ("P06", "Crecimiento del fruto", "Fungicida aplicado contra monilia", "lt", 120, 30000, TRAT[2], "",
     "Protege la fruta en desarrollo → NIC 41.",
     "Ya aplicado y destinado a la cosecha en curso."),
    ("P06", "Bodega", "Cartón de embalaje en bodega para la cosecha de enero", "unidad", 2000, 3200, TRAT[3], "",
     "Material aún no usado: inventario de insumos NIC 2.",
     "Está en bodega: no ha participado en la transformación ni en el procesamiento."),
    ("P07", "Cuaja", "Ácido giberélico para fijación de fruto", "lt", 90, 85000, TRAT[2], "",
     "Insumo aplicado a la fruta recién cuajada → NIC 41 (al cierre podría usarse costo como aproximación a VR si la transformación es poca, NIC 41.24).",
     "El insumo fija la fruta de esta temporada."),
    ("P07", "Crecimiento del fruto", "Mano de obra de riego y fertirriego", "jornada", 150, 40000, TRAT[2], "",
     "Costo de producir la cosecha de la temporada → NIC 41.",
     "Es una labor de la temporada, no una mejora del activo fijo."),
    ("P07", "Activo fijo", "Ventiladores de control de heladas", "unidad", 3, 22000000, TRAT[1], "",
     "Equipo de varios años de vida útil → NIC 16.",
     "Es un equipo, no un insumo consumido en la temporada."),
    ("P08", "Crecimiento del fruto", "Fertilizante foliar aplicado", "lt", 600, 14000, TRAT[2], "",
     "Insumo aplicado a la fruta en desarrollo → NIC 41.",
     "Ya fue aplicado y beneficia la cosecha en curso."),
]

# Ciclo biológico: (etapa, situación, norma, alt_norma, medición, alt_med, ok, bad)
CICLO = [
    ("1. Preparación de suelo y plantación", "Se compran plantas de cerezo y se plantan en la parcela (año 0).",
     NORMAS[0], "", MEDICION[0], "",
     "Planta portadora en construcción: NIC 16, se acumulan costos hasta que esté en condiciones de producir (NIC 16.22A).",
     "Un árbol que producirá fruta por varias temporadas es planta portadora (NIC 16.6)."),
    ("2. Formación (años 1 a 3)", "Árboles jóvenes, sin producción comercial; se podan, fertilizan y riegan.",
     NORMAS[0], "", MEDICION[0], "",
     "Siguen siendo plantas portadoras en formación: costo acumulado, sin depreciar.",
     "No hay fruta comercial: no existe activo NIC 41 que medir."),
    ("3. Árbol en producción (el árbol)", "Cerezo adulto que produce fruta cada temporada.",
     NORMAS[0], "", MEDICION[1], "",
     "Planta portadora en producción: costo − depreciación − deterioro (o revaluación) y se deprecia desde que está disponible para producir.",
     "El árbol no se mide a VR desde la modificación de 2014 (NIC 16 / NIC 41 'plantas productoras')."),
    ("4. Receso invernal", "Solo hay yemas florales; la fruta de la temporada siguiente aún no existe.",
     NORMAS[6], "", MEDICION[6], "",
     "Las yemas forman parte de la planta portadora; no hay fruta (activo biológico) que reconocer por separado.",
     "¿Existe ya un producto agrícola en crecimiento?"),
    ("5. Cuaja", "Flor fecundada; el fruto ya está formado en el árbol.",
     NORMAS[1], "", MEDICION[2], "",
     "Desde que existe fruto en el árbol hay producto en crecimiento: NIC 41, a VR − CV (salvo NIC 41.24 si la transformación es aún mínima).",
     "El fruto en crecimiento sobre una planta portadora es un activo biológico (NIC 41.5A)."),
    ("6. Crecimiento y maduración (al 31-12)", "Fruta en crecimiento en el árbol a la fecha de cierre.",
     NORMAS[1], "", MEDICION[2], "",
     "Se mide en cada cierre a VR − CV y la variación va a resultados (NIC 41.12 y 41.26).",
     "Fruta existente en transformación biológica a la fecha de medición."),
    ("7. Punto de cosecha", "La fruta se separa del árbol.",
     NORMAS[1], "", MEDICION[3], "",
     "NIC 41.13: el producto agrícola se mide a VR − CV en el punto de cosecha; ese valor es el costo para NIC 2.",
     "La medición en el punto de cosecha aún la exige NIC 41; luego pasa a NIC 2."),
    ("8. Post-cosecha (frío / packing)", "Cerezas embaladas en cámara de frío esperando embarque.",
     NORMAS[2], "", MEDICION[4], "",
     "Producto cosechado = inventario NIC 2: menor entre costo (costo atribuido + procesamiento) y VNR.",
     "La transformación biológica terminó con la cosecha."),
    ("9. Venta al cliente / exportadora", "Se transfiere el control de la fruta al cliente.",
     NORMAS[3], "", MEDICION[5], "",
     "Ingreso NIIF 15 por el precio de transacción; el inventario pasa a costo de ventas.",
     "Al vender se aplica la norma de ingresos."),
    ("10. Vivero de plantines para venta", "Plantines producidos para vender a otros agricultores.",
     NORMAS[1], "", MEDICION[2], "",
     "Plantas cultivadas para venderse como producto NO son plantas portadoras (NIC 41.5A–5C): activo biológico a VR − CV.",
     "Una planta portadora se usa para producir; esta se vende."),
    ("11. Naranjos viejos que se arrancarán y venderán como leña", "Huerto productivo que al fin de su vida se venderá como leña.",
     NORMAS[0], "", MEDICION[1], "",
     "La venta como leña es incidental (chatarra): siguen siendo plantas portadoras NIC 16 (NIC 16.6).",
     "Revisa la definición de planta portadora y la excepción por 'ventas incidentales como desecho'."),
]

# Mapa de activos al 31-12: (partida, clave, alt, ok, bad)
MAPA_ITEMS = [
    ("Árboles de cerezo P01 en producción", MAPA[0], "",
     "Planta portadora: NIC 16 al costo menos depreciación.", "El árbol produce varias temporadas."),
    ("Cerezas en pinta en los árboles de P01 al 31-12", MAPA[2], "",
     "Producto en crecimiento sobre planta portadora: NIC 41 a VR − CV.", "Es fruta existente en transformación."),
    ("Yemas florales de P02 (temporada 2027-28)", MAPA[6], "",
     "No son un activo separado: forman parte de la planta portadora; la fruta aún no existe.", "¿Hay fruta hoy en P02?"),
    ("Almendros P04 en formación", MAPA[0], "",
     "Planta portadora en formación (NIC 16), acumulando costos.", "Producirán varias temporadas."),
    ("Almendras en llenado de pepa en P03", MAPA[2], "",
     "Fruta existente → NIC 41.", "Ya hay fruto en el árbol."),
    ("Duraznos ya cosechados en cámara de frío", MAPA[3], "",
     "Producto cosechado → NIC 2 (costo atribuido = VR − CV en el punto de cosecha).", "La transformación biológica terminó."),
    ("Terreno agrícola del fundo", MAPA[1], "",
     "Terreno: NIC 16, no se deprecia y se mide separado de la plantación (NIC 41.25 / NIC 16).", "No es un ser vivo y se usa en la producción."),
    ("Techos antilluvia y sistema de riego", MAPA[1], "",
     "PP&E NIC 16 separado; se considera vía cargo contributivo al valorizar la fruta.", "No es un activo biológico."),
    ("Plantines de vivero para venta a terceros", MAPA[2], "",
     "No son plantas portadoras (se venden como producto): NIC 41.", "Revisa NIC 41.5C."),
    ("Huerto arrendado a un tercero (el fundo es arrendatario, 10 años)", MAPA[5], "",
     "El arrendatario reconoce un activo por derecho de uso (NIIF 16).", "El fundo no es dueño; usa el activo bajo contrato."),
    ("Terreno sin uso agrícola mantenido para plusvalía", MAPA[4], "",
     "Terreno mantenido para apreciación: propiedad de inversión NIC 40.", "No se usa en la producción."),
    ("Valor presente de las cosechas 2027-2036", MAPA[6], "",
     "Las cosechas futuras no existen: no son un activo; su potencial está en la planta portadora.", "¿Existe hoy un recurso controlado por sucesos pasados?"),
    ("Naranjos viejos que se venderán como leña al final de su vida", MAPA[0], "",
     "Venta incidental como desecho: siguen siendo plantas portadoras (NIC 16.6).", "Revisa la excepción de ventas incidentales."),
]

# Preguntas de criterio técnico: (tema, pregunta, [7 opciones], índice correcto, alt_idx, ok, bad)
QUIZ = [
    ("Separación NIC 16 / NIC 41",
     "Al 31-12 la parcela P01 tiene cerezos adultos con fruta en pinta. ¿Cuál es la unidad de cuenta correcta?",
     ["Un solo activo: huerto completo a VR (NIC 41)",
      "Un solo activo: huerto completo al costo (NIC 16)",
      "Terreno y planta portadora (NIC 16) + fruta en el árbol a VR − CV (NIC 41)",
      "Planta portadora a VR (NIC 41) y fruta al costo (NIC 2)",
      "Terreno NIC 40, planta portadora NIC 16 y fruta NIC 2",
      "Solo la fruta es activo; árbol y terreno son gasto",
      "Planta portadora y fruta a VR − CV; terreno al costo"], 2, None,
     "Desde la modificación de 2014 la planta portadora es NIC 16 y el producto que crece en ella es NIC 41 (NIC 41.5A, NIC 16.6).",
     "Separa el árbol (produce varias temporadas) de la fruta (se cosecha)."),
    ("Separación NIC 16 / NIC 41",
     "En la práctica, ¿cómo se determina el valor de la fruta separado del valor del árbol?",
     ["Asignando a la fruta un % del valor libro de la planta portadora",
      "Siempre al costo acumulado de la temporada (NIC 41.24 por defecto)",
      "Precio × kg esperados, sin ninguna deducción",
      "VP de todas las cosechas de la vida útil menos valor libro del árbol",
      "Ingreso directo sobre la fruta con cargos por activos contributivos, o residual NIC 41.25 (huerto − terreno − planta); ambos válidos si se evita el doble conteo",
      "Tasación del terreno menos el costo de la planta",
      "Valor de seguro de la cosecha"], 4, None,
     "Enfoque directo: flujos de la cosecha en curso menos costos pendientes y un cargo por usar tierra, planta y riego. Enfoque residual (NIC 41.25): VR del activo combinado menos VR de terreno y planta. Concilia ambos.",
     "El método debe aislar la fruta existente sin incluir el valor del árbol ni las cosechas futuras."),
    ("Separación NIC 16 / NIC 41",
     "¿Por qué se deduce un 'cargo por activos contributivos' en el flujo de la fruta?",
     ["Porque NIC 16 obliga a depreciar dos veces",
      "Para incluir el costo de financiamiento",
      "Porque la fruta no genera flujos sin usar tierra, árbol y riego; un participante de mercado pagaría por usarlos, y así se evita contar dos veces su valor",
      "Para reflejar el impuesto a la renta diferido",
      "Porque es un costo de venta según NIC 41.5",
      "Para incorporar el valor de las cosechas futuras",
      "No se debe deducir nunca"], 2, None,
     "El cargo contributivo (renta implícita de tierra, planta portadora y riego) quita de los flujos de la fruta el rendimiento de los activos NIC 16, que ya están reconocidos por separado.",
     "Piensa en el doble conteo entre el activo NIC 16 y el NIC 41."),
    ("NIIF 13 – Jerarquía",
     "La fruta en el árbol se valoriza con flujos descontados, con rendimientos y precios esperados estimados internamente. ¿Nivel de jerarquía?",
     ["Nivel 1", "Nivel 1, porque hay precio cotizado de la cereza cosechada", "Nivel 2",
      "Nivel 2, porque el tipo de cambio es observable", "Nivel 3",
      "No aplica la jerarquía a activos biológicos", "Costo = VR, sin jerarquía"], 4, None,
     "Datos no observables significativos (rendimiento, % exportable, probabilidad de cosecha) → Nivel 3 (NIIF 13.86), con revelaciones ampliadas (NIIF 13.93).",
     "La categoría depende del dato significativo de menor nivel."),
    ("NIIF 13 – Precio",
     "¿Qué precio se usa para proyectar los ingresos de la fruta en el árbol?",
     ["El de los contratos forward firmados por la empresa",
      "Promedio histórico de los últimos 5 años",
      "El precio esperado por la gerencia, sin contraste con el mercado",
      "El esperado al momento de la cosecha según supuestos de participantes del mercado principal",
      "El precio spot del día de cierre de la fruta cosechada, sin ajustes",
      "El costo de producción más un margen",
      "El precio mínimo garantizado por la exportadora"], 3, None,
     "VR = precio de salida con supuestos de participantes de mercado (NIIF 13.22) en el mercado principal (13.16). Los precios de contratos propios no son necesariamente VR (NIC 41.16).",
     "VR es una medición de mercado, no específica de la entidad."),
    ("NIIF 13 – Transporte",
     "El flete y el packing hasta el puerto (mercado principal), ¿cómo se tratan?",
     ["Son costos de venta NIC 41",
      "No se consideran",
      "Se capitalizan en la planta portadora",
      "Se deducen para llegar al VR en el mercado principal (NIIF 13.26); no son costos de venta",
      "Se presentan como gasto financiero",
      "Se suman al precio",
      "Solo se deducen si el escenario es pesimista"], 3, None,
     "NIIF 13.26: si la ubicación es una característica del activo, el precio se ajusta por el costo de transporte al mercado. Los costos de transacción (comisiones) son los 'costos de venta' NIC 41.",
     "Diferencia costo de transporte (ajusta el precio) y costo de transacción (costo de venta)."),
    ("NIC 41 – Costos de venta",
     "¿Qué incluyen los 'costos de venta' en NIC 41.5?",
     ["Flete a puerto y frío",
      "Costos financieros e impuesto a la renta",
      "Comisiones a corredores o exportadoras, tasas de organismos reguladores y otros costos incrementales de la venta",
      "Costos pendientes de cultivo",
      "Depreciación de la planta portadora",
      "Mano de obra de cosecha",
      "Gastos de administración"], 2, None,
     "Costos de venta = costos incrementales directamente atribuibles a la disposición, excluidos costos financieros e impuestos a las ganancias (NIC 41.5).",
     "Busca costos incrementales de la transacción de venta."),
    ("NIC 41 – Flujos excluidos",
     "¿Qué flujos se EXCLUYEN al descontar los flujos de la fruta (NIC 41.22)?",
     ["Costos pendientes hasta la cosecha",
      "Costos de cosecha",
      "Comisión de la exportadora",
      "Financiamiento de los activos y re-establecimiento de activos biológicos después de la cosecha (replantación)",
      "Cargo por activos contributivos",
      "Riesgo climático",
      "Transporte al mercado"], 3, None,
     "NIC 41.22 (texto vigente desde 2022): no se incluyen flujos de financiamiento ni de re-establecimiento de activos biológicos después de la cosecha.",
     "Revisa NIC 41.22."),
    ("Fruta existente vs futura",
     "Al cierre, la medición NIC 41 de la fruta en el árbol debe considerar:",
     ["Todas las cosechas de la vida productiva del huerto",
      "Solo los costos incurridos a la fecha",
      "Solo la fruta existente en transformación a la fecha, con flujos hasta su cosecha y venta, costos pendientes, costos de venta y riesgos de un participante de mercado",
      "La fruta existente más la próxima temporada",
      "El precio de venta sin costos pendientes",
      "La fruta existente, solo si la cosecha es en menos de 30 días",
      "La fruta existente, descontada a la tasa libre de riesgo sin ajuste de riesgos"], 2, None,
     "Coincide con el planteamiento de la consulta: se mide el activo que existe (NIC 41.10 y 41.12), con flujos hasta su realización y supuestos de mercado.",
     "Solo se mide lo que existe a la fecha de medición."),
    ("Cosechas futuras",
     "La gerencia propone reconocer como activo biológico el VP de las cosechas 2027-2036 (ver monto en la hoja 3). ¿Tratamiento?",
     ["Reconocerlo como activo biológico NIC 41",
      "Reconocerlo como intangible",
      "Reconocer solo la próxima temporada",
      "Reconocer el 50% por prudencia",
      "No reconocerlo: no existe un recurso controlado por sucesos pasados; el potencial productivo está en la planta portadora (NIC 16, al costo)",
      "Reconocerlo como mayor valor del terreno",
      "Reconocerlo en otros resultados integrales"], 4, None,
     "Las cosechas que no existen no cumplen la definición de activo (Marco Conceptual 4.3) ni el criterio de NIC 41.10. Incluirlas duplicaría el valor de la planta portadora, que NIC 16 mide al costo precisamente para no reconocer ese valor auto-generado.",
     "¿Hay hoy fruta de 2030 en el árbol?"),
    ("Cosechas futuras",
     "Las yemas florales de P02 al 31-12 (fruta de la temporada 2027-28 aún no formada) son:",
     ["Activo biológico NIC 41 a VR",
      "Inventario NIC 2",
      "Parte de la planta portadora; no se reconocen por separado",
      "Activo biológico al costo",
      "Gasto anticipado",
      "Activo contingente revelado",
      "Ingreso diferido"], 2, None,
     "Mientras no hay producto agrícola en crecimiento, las yemas son parte del árbol (NIC 16).",
     "¿Hay fruta todavía?"),
    ("NIC 41.24",
     "P07 tiene naranjas recién cuajadas y faltan 7 meses para cosechar. ¿Cuándo puede usarse el costo como aproximación al VR?",
     ["Nunca",
      "Siempre que la gerencia lo prefiera",
      "Cuando ha ocurrido poca transformación biológica desde el costo inicial, o no se espera que la transformación tenga impacto material en el precio",
      "Cuando el VR es mayor que el costo",
      "Cuando la empresa es pequeña",
      "Solo para árboles en formación",
      "Cuando no hay contratos de venta"], 2, None,
     "NIC 41.24: el costo puede aproximar el VR si hubo poca transformación biológica. Evalúa P07 con juicio y documenta.",
     "Revisa NIC 41.24."),
    ("NIC 41.30",
     "Si NO puede medirse el VR con fiabilidad:",
     ["Se mide siempre al costo",
      "Solo en el reconocimiento inicial y si no hay precios de mercado y las alternativas son claramente no fiables: costo − depreciación − deterioro",
      "Se usa el valor de seguro",
      "No se reconoce",
      "Se usa el precio de contratos",
      "Se mide a VNR",
      "Se usa el VR del año anterior"], 1, None,
     "NIC 41.30 presume que el VR es medible con fiabilidad; la excepción es estrecha y solo en el reconocimiento inicial.",
     "La presunción es refutable solo en un caso acotado."),
    ("Presentación",
     "La ganancia o pérdida por el ajuste de la fruta a VR − CV al cierre se presenta:",
     ["En otros resultados integrales",
      "En el resultado del periodo en que surge (NIC 41.26)",
      "Directamente en patrimonio",
      "Como menor costo de la planta portadora",
      "Diferida hasta la venta",
      "Como ingreso NIIF 15",
      "Solo en notas"], 1, None,
     "NIC 41.26: las ganancias o pérdidas por cambios en VR − CV se incluyen en el resultado del periodo.",
     "No es revaluación NIC 16."),
    ("NIIF 13 – Revelaciones",
     "Para la fruta medida a VR Nivel 3, ¿qué debe revelarse como mínimo?",
     ["Solo el monto total",
      "Nada adicional a NIC 41",
      "Técnica de valoración, datos no observables significativos (precio, rendimiento, tasa, riesgo), conciliación de saldos y descripción de sensibilidad",
      "El precio de cada contrato",
      "Solo la tasa de descuento",
      "El costo histórico",
      "Las cosechas futuras estimadas"], 2, None,
     "NIIF 13.93 (d), (e), (h) + NIC 41.40-50: técnica, datos significativos, conciliación y sensibilidad narrativa.",
     "Nivel 3 exige más revelación."),
    ("Subvenciones",
     "El fundo recibe una subvención estatal INCONDICIONAL vinculada a la fruta medida a VR − CV. ¿Cuándo se reconoce el ingreso?",
     ["Cuando se cobra",
      "Diferida en la vida útil del árbol",
      "Cuando la subvención sea exigible, en resultados (NIC 41.34)",
      "Como menor valor del activo",
      "En patrimonio",
      "Al cosechar",
      "Nunca, se revela"], 2, None,
     "NIC 41.34: subvención incondicional relacionada con un activo biológico medido a VR − CV → resultados cuando sea exigible.",
     "Para activos biológicos a VR rige NIC 41.34–35, no NIC 20."),
]

# Asientos: (fecha, hecho, monto_formula, debe, alt_debe, haber, alt_haber, ok, bad)
#   monto se completa después con referencias a otras hojas.


def build(path, docente=False):
    wb = Workbook()
    ws0 = wb.active
    ws0.title = "Inicio"
    wsM = wb.create_sheet("Marco_Tecnico")
    wsD = wb.create_sheet("Datos_Fundo")
    wsC = wb.create_sheet("1_Ciclo_Biologico")
    wsK = wb.create_sheet("2_Control_Costos")
    wsV = wb.create_sheet("3_Valorizacion_NIIF13")
    wsS = wb.create_sheet("4_Separacion_NIC16_41")
    wsA = wb.create_sheet("5_Asientos")
    wsQ = wb.create_sheet("6_Criterio_Tecnico")
    wsL = wb.create_sheet("Listas")
    wsX = wb.create_sheet("Clave")

    # ---------------- LISTAS ----------------
    listas = {}

    def put_list(col, name, items):
        wsL.cell(row=1, column=col, value=name).font = f(True)
        for i, it in enumerate(items):
            wsL.cell(row=2 + i, column=col, value=it).font = f()
        ref = f"Listas!${L(col)}$2:${L(col)}${1 + len(items)}"
        listas[name] = ref
        return ref

    put_list(1, "TRAT", TRAT)
    put_list(2, "NORMAS", NORMAS)
    put_list(3, "MEDICION", MEDICION)
    put_list(4, "EXISTE", EXISTE)
    put_list(5, "CUENTAS", CUENTAS)
    put_list(6, "MAPA", MAPA)
    put_list(7, "ESC", [e[0] for e in ESCENARIOS])
    put_list(8, "RESULT", CUENTAS_RESULTADO)
    for qi, q in enumerate(QUIZ):
        put_list(9 + qi, f"Q{qi+1}", q[2])
    for c in range(1, 9 + len(QUIZ)):
        wsL.column_dimensions[L(c)].width = 40

    # ---------------- CLAVE ----------------
    header(wsX, 1, ["ID", "Respuesta correcta", "Respuesta alternativa aceptada", "Retroalimentación si acierta",
                    "Pista si se equivoca", "Módulo", "Parcela", "Monto (CLP)"])
    for c, w in zip("ABCDEFGH", [8, 55, 40, 70, 55, 14, 9, 16]):
        wsX.column_dimensions[c].width = w
    clave_row = [1]

    def add_key(mod, key, alt, ok, bad, parcela=None, monto=None):
        clave_row[0] += 1
        r = clave_row[0]
        vals = [f"{mod}-{r-1:03d}", key, alt or None, ok, bad, mod, parcela, monto]
        for i, v in enumerate(vals):
            c = wsX.cell(row=r, column=i + 1, value=v)
            c.font = f()
            c.alignment = WRAP
        wsX.cell(row=r, column=8).number_format = CLP
        return r

    dvs = {}

    def dv_for(ws, listname):
        k = (ws.title, listname)
        if k not in dvs:
            dv = DataValidation(type="list", formula1="=" + listas[listname], allow_blank=True,
                                showDropDown=False)
            dv.error = "Elige una opción de la lista."
            dv.errorTitle = "Opción no válida"
            dv.prompt = "Despliega la lista y elige tu respuesta"
            dv.promptTitle = "Tu respuesta"
            ws.add_data_validation(dv)
            dvs[k] = dv
        return dvs[k]

    def answer_cell(ws, ref, listname, keyrow, keytext):
        c = ws[ref]
        c.fill = fill(AMAR)
        c.font = f(False, "000000")
        c.alignment = WRAP
        c.border = BORDE
        c.protection = Protection(locked=False)
        if docente:
            c.value = keytext
        dv_for(ws, listname).add(ref)

    def result_formula(ans, r):
        return (f'=IF({ans}="","—",IF(OR({ans}=Clave!$B${r},AND(Clave!$C${r}<>"",{ans}=Clave!$C${r})),"✔","✘"))')

    def fb_formula(ans, res, r):
        return f'=IF({ans}="","",IF({res}="✔","✔ "&Clave!$D${r},"✘ Pista: "&Clave!$E${r}))'

    def res_style(ws, ref):
        c = ws[ref]
        c.font = f(True, "000000", 14)
        c.alignment = CENTER
        c.border = BORDE

    green_fill = fill("C6EFCE"); red_fill = fill("FFC7CE")

    def cf_results(ws, rng):
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"✔"'], fill=green_fill,
                                                      font=Font(name=FONT, color="006100", bold=True, size=14)))
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"✘"'], fill=red_fill,
                                                      font=Font(name=FONT, color="9C0006", bold=True, size=14)))

    # =====================================================================
    # DATOS_FUNDO
    # =====================================================================
    title(wsD, "DATOS DEL FUNDO – Agrícola Los Aromos SpA (caso ficticio)",
          "Supuestos del caso. Texto AZUL = supuesto editable por el relator. Montos en pesos chilenos (CLP).", 11)
    wsD.column_dimensions["A"].width = 58
    wsD.column_dimensions["B"].width = 16
    for c in "CDEFGHIJ":
        wsD.column_dimensions[c].width = 17
    wsD.column_dimensions["K"].width = 4

    cellw(wsD, "A4", "Fecha de medición (cierre)", bold=True)
    inp(wsD, "B4", dt.date(2026, 12, 31), "dd-mm-yyyy")
    cellw(wsD, "A5", "Tasa de descuento anual de participante de mercado (ajustada por riesgo de mercado)", bold=True)
    inp(wsD, "B5", 0.11, PCT)
    cellw(wsD, "A6", "ESCENARIO NIIF 13 SELECCIONADO  ▼ (cambia y observa la hoja 3)", bold=True, bg=AMAR)
    c = wsD["B6"]; c.value = "Base"; c.fill = fill(AMAR); c.font = f(True, AZUL); c.border = BORDE
    c.protection = Protection(locked=False)
    wsD.merge_cells("B6:C6")
    dv_for(wsD, "ESC").add("B6")
    cellw(wsD, "A7", "Factor de precio del escenario", bold=True)
    wsD["B7"] = "=INDEX($F$5:$F$10,MATCH($B$6,$E$5:$E$10,0))"
    wsD["B7"].number_format = "0.00x"; wsD["B7"].font = f(); wsD["B7"].border = BORDE
    cellw(wsD, "A8", "Factor de rendimiento del escenario", bold=True)
    wsD["B8"] = "=INDEX($G$5:$G$10,MATCH($B$6,$E$5:$E$10,0))"
    wsD["B8"].number_format = "0.00x"; wsD["B8"].font = f(); wsD["B8"].border = BORDE
    cellw(wsD, "A9", "Temporadas futuras incluidas en la propuesta de la gerencia (trampa: cosechas futuras)", bold=True)
    inp(wsD, "B9", 10, "0")

    header(wsD, 4, ["Escenario", "Factor precio", "Factor rendimiento"], col0=5)
    for i, (n, p, r) in enumerate(ESCENARIOS):
        cellw(wsD, f"E{5+i}", n)
        inp(wsD, f"F{5+i}", p, "0.00x")
        inp(wsD, f"G{5+i}", r, "0.00x")
    wsD.column_dimensions["E"].width = 30

    header(wsD, 12, ["Parámetro por parcela", "Unidad"] + PARC)
    rows_d = [
        ("Cultivo", "", "Cultivo", None),
        ("Variedad", "", "Variedad", None),
        ("Estado fenológico al 31-12-2026", "", "Estado", None),
        ("Superficie plantada", "ha", "ha", "#,##0.0"),
        ("Rendimiento esperado (base)", "kg/ha", "kgha", "#,##0"),
        ("% de la cosecha apta para exportación", "%", "pexp", PCT),
        ("Precio esperado a cosecha – mercado principal exportación", "CLP/kg", "pr_exp", CLP),
        ("Precio esperado a cosecha – mercado interno / agroindustria", "CLP/kg", "pr_int", CLP),
        ("Costos por incurrir hasta la cosecha (insumos y labores pendientes)", "CLP/ha", "c_pend", CLP),
        ("Costo de cosecha", "CLP/kg", "c_cos", CLP),
        ("Transporte, packing y frío hasta el mercado principal (NIIF 13.26)", "CLP/kg", "c_trans", CLP),
        ("Costos de venta: comisión exportadora / corredor (NIC 41.5)", "% ingreso", "c_venta", PCT),
        ("Cargo por activos contributivos hasta cosecha (tierra, planta portadora, riego)", "CLP/ha", "c_contr", CLP),
        ("Probabilidad de lograr la cosecha (riesgo biológico y climático)", "%", "prob", PCT),
        ("Meses hasta la cosecha y venta", "meses", "meses", "0"),
        ("Costos de temporada ya acumulados en contabilidad (fuera de la muestra de la hoja 2)", "CLP", "acum", CLP),
        ("PLANTA PORTADORA Y OTROS ACTIVOS NIC 16", None, None, None),
        ("Año de plantación", "año", "anio_pl", "0"),
        ("Costo de establecimiento y formación capitalizado", "CLP/ha", "costo_pp", CLP),
        ("Año de inicio de producción comercial (inicio de depreciación)", "año", "anio_prod", "0"),
        ("Vida útil productiva", "años", "vida", "0"),
        ("Terreno – costo", "CLP/ha", "terreno", CLP),
        ("Riego y estructuras – valor libro neto", "CLP/ha", "riego", CLP),
    ]
    DROW = {}
    r = 13
    for lab, uni, key, fmt in rows_d:
        if uni is None:
            for cc in range(1, 11):
                wsD.cell(row=r, column=cc).fill = fill(VERDE_CLARO)
            cellw(wsD, f"A{r}", lab, bold=True, bg=VERDE_CLARO)
            r += 1
            continue
        cellw(wsD, f"A{r}", lab, bold=(key in ("Cultivo",)))
        cellw(wsD, f"B{r}", uni, align=CENTER)
        for j, p in enumerate(PARC):
            v = D[key][j]
            if key in ("Cultivo", "Variedad", "Estado"):
                cellw(wsD, f"{L(3+j)}{r}", v, bold=(key == "Cultivo"), align=CENTER)
            else:
                inp(wsD, f"{L(3+j)}{r}", v, fmt)
        DROW[key] = r
        r += 1
    wsD.row_dimensions[DROW["Estado"]].height = 66
    wsD.row_dimensions[DROW["Variedad"]].height = 28
    wsD["A" + str(r + 1)] = ("Fuente: cifras ilustrativas construidas por el relator para fines docentes; no corresponden a una empresa real. "
                             "Ajústalas a la realidad de la clienta si se desea.")
    wsD["A" + str(r + 1)].font = f(italic=True, color="595959", size=9)
    wsD.freeze_panes = "C13"

    def dref(key, j, absolute=False):
        col = L(3 + j)
        return f"Datos_Fundo!${col}${DROW[key]}" if absolute else f"Datos_Fundo!{col}{DROW[key]}"

    # =====================================================================
    # 2_CONTROL_COSTOS
    # =====================================================================
    title(wsK, "MÓDULO 2 · CONTROL DE COSTOS DE INSUMOS POR PARCELA",
          "Clasifica cada costo (celdas amarillas ▼). El resumen inferior acumula automáticamente el costo de la fruta en desarrollo (NIC 41) por parcela.", 12)
    widths = [5, 8, 11, 18, 46, 10, 10, 13, 15, 44, 8, 70]
    for i, w in enumerate(widths):
        wsK.column_dimensions[L(i + 1)].width = w
    header(wsK, 4, ["N°", "Parcela", "Cultivo", "Etapa fenológica", "Insumo / actividad", "Unidad", "Cantidad",
                    "Costo unit. (CLP)", "Total (CLP)", "TRATAMIENTO CONTABLE ▼ (tu respuesta)", "✔/✘", "Retroalimentación"])
    wsK.row_dimensions[4].height = 32
    K0 = 5
    cost_rows = {}
    for i, (p, et, act, un, q, cu, key, alt, ok, bad) in enumerate(COSTOS):
        r = K0 + i
        j = PARC.index(p)
        cellw(wsK, f"A{r}", i + 1, align=CENTER)
        cellw(wsK, f"B{r}", p, bold=True, align=CENTER)
        wsK[f"C{r}"] = f"={dref('Cultivo', j)}"; wsK[f"C{r}"].font = f(color="008000"); wsK[f"C{r}"].border = BORDE
        cellw(wsK, f"D{r}", et)
        cellw(wsK, f"E{r}", act)
        cellw(wsK, f"F{r}", un, align=CENTER)
        inp(wsK, f"G{r}", q, "#,##0")
        inp(wsK, f"H{r}", cu, CLP)
        wsK[f"I{r}"] = f"=G{r}*H{r}"; wsK[f"I{r}"].number_format = CLP; wsK[f"I{r}"].font = f(); wsK[f"I{r}"].border = BORDE
        kr = add_key("COS", key, alt, ok, bad, parcela=p, monto=f"='2_Control_Costos'!I{r}")
        answer_cell(wsK, f"J{r}", "TRAT", kr, key)
        wsK[f"K{r}"] = result_formula(f"J{r}", kr); res_style(wsK, f"K{r}")
        wsK[f"L{r}"] = fb_formula(f"J{r}", f"K{r}", kr); wsK[f"L{r}"].font = f(size=9); wsK[f"L{r}"].alignment = WRAP
        wsK[f"L{r}"].border = BORDE
        wsK.row_dimensions[r].height = 48
        cost_rows[i + 1] = r
    KL = K0 + len(COSTOS) - 1
    cf_results(wsK, f"K{K0}:K{KL}")
    rt = KL + 1
    cellw(wsK, f"H{rt}", "TOTAL", bold=True)
    wsK[f"I{rt}"] = f"=SUM(I{K0}:I{KL})"; wsK[f"I{rt}"].number_format = CLP; wsK[f"I{rt}"].font = f(True)
    wsK[f"I{rt}"].border = BORDE

    # Resumen por parcela
    rs = rt + 3
    wsK.merge_cells(f"A{rs-1}:L{rs-1}")
    cellw(wsK, f"A{rs-1}", "RESUMEN DE CONTROL DE COSTOS POR PARCELA (según clasificación correcta)", bold=True, color="FFFFFF", bg=CEREZA)
    header(wsK, rs, ["", "Parcela", "Cultivo", "Hectáreas", "Costo muestra → NIC 41 (fruta)", "Costo muestra → NIC 16",
                     "Costo muestra → NIC 2", "Costo muestra → Resultado", "Acumulado contable previo",
                     "COSTO TOTAL ACUMULADO ACTIVO BIOLÓGICO", "", "Costo NIC 41 por ha (CLP/ha)  |  por kg esperado (CLP/kg)"])
    wsK.row_dimensions[rs].height = 45
    clave_first = 2
    clave_last = 1 + len(COSTOS)
    KSUM = {}
    for j, p in enumerate(PARC):
        r = rs + 1 + j
        cellw(wsK, f"B{r}", p, bold=True, align=CENTER)
        wsK[f"C{r}"] = f"={dref('Cultivo', j)}"
        wsK[f"D{r}"] = f"={dref('ha', j)}"
        G = f"Clave!$G${clave_first}:$G${clave_last}"; Hm = f"Clave!$H${clave_first}:$H${clave_last}"; B = f"Clave!$B${clave_first}:$B${clave_last}"
        wsK[f"E{r}"] = f'=SUMIFS({Hm},{G},B{r},{B},"NIC 41*")'
        wsK[f"F{r}"] = f'=SUMIFS({Hm},{G},B{r},{B},"NIC 16*")'
        wsK[f"G{r}"] = f'=SUMIFS({Hm},{G},B{r},{B},"NIC 2 –*")'
        wsK[f"H{r}"] = f'=SUMIFS({Hm},{G},B{r},{B},"Gasto*")'
        wsK[f"I{r}"] = f"={dref('acum', j)}"
        wsK[f"J{r}"] = f"=E{r}+I{r}"
        wsK[f"L{r}"] = (f'=IF(J{r}=0,"Sin costo acumulado en fruta (no hay activo NIC 41)",'
                        f'"$"&FIXED(J{r}/D{r},0)&" /ha  |  "&"$"&FIXED(IFERROR(J{r}/(\'3_Valorizacion_NIIF13\'!{L(3+j)}13),0),0)&" /kg")')
        for col in "CDEFGHIJL":
            c = wsK[f"{col}{r}"]
            c.border = BORDE
            c.font = f(col == "J", "008000" if col in "CDI" else "000000")
            c.number_format = "#,##0.0" if col == "D" else CLP
        KSUM[p] = r
    rtot = rs + 1 + len(PARC)
    cellw(wsK, f"B{rtot}", "TOTAL", bold=True)
    for col in "DEFGHIJ":
        wsK[f"{col}{rtot}"] = f"=SUM({col}{rs+1}:{col}{rtot-1})"
        wsK[f"{col}{rtot}"].font = f(True); wsK[f"{col}{rtot}"].border = BORDE
        wsK[f"{col}{rtot}"].number_format = "#,##0.0" if col == "D" else CLP
    cellw(wsK, f"A{rtot+2}", "Nota: el resumen usa la clasificación CORRECTA (no la tuya) para que la hoja 3 parta de cifras confiables. "
          "Compara: si clasificaste mal, ¿cuánto se habría inflado o subestimado el activo biológico?", italic=True, size=9)
    wsK.merge_cells(f"A{rtot+2}:L{rtot+2}")
    wsK.row_dimensions[rtot + 2].height = 30
    wsK.freeze_panes = "F5"

    # =====================================================================
    # 3_VALORIZACION_NIIF13
    # =====================================================================
    title(wsV, "MÓDULO 3 · VALORIZACIÓN DE LA FRUTA EN EL ÁRBOL – NIC 41 + NIIF 13 (enfoque de ingreso)",
          "Paso 1: decide en la fila 8 si existe activo NIC 41 en cada parcela. Paso 2: cambia el escenario en Datos_Fundo!B6 y observa la sensibilidad.", 12)
    wsV.column_dimensions["A"].width = 6
    wsV.column_dimensions["B"].width = 62
    for c in "CDEFGHIJ":
        wsV.column_dimensions[c].width = 19
    wsV.column_dimensions["K"].width = 19
    wsV.column_dimensions["L"].width = 50
    header(wsV, 4, ["", "Concepto"] + PARC + ["TOTAL", "Comentario técnico"])
    cellw(wsV, "B3", "Escenario activo:", bold=True)
    wsV["C3"] = "=Datos_Fundo!B6"; wsV["C3"].font = f(True, CEREZA, 12)
    wsV.merge_cells("C3:E3")

    V = {}
    vrows = [
        (5, "Cultivo", "text", lambda j: f"={dref('Cultivo', j)}", None, ""),
        (6, "Variedad", "text", lambda j: f"={dref('Variedad', j)}", None, ""),
        (7, "Estado fenológico al 31-12-2026", "text", lambda j: f"={dref('Estado', j)}", None, "Lee el estado antes de responder la fila 8."),
    ]
    for rr, lab, kind, fn, fmt, com in vrows:
        cellw(wsV, f"B{rr}", lab, bold=True)
        for j in range(8):
            ref = f"{L(3+j)}{rr}"
            wsV[ref] = fn(j); wsV[ref].font = f(rr == 5, "008000"); wsV[ref].alignment = CENTER; wsV[ref].border = BORDE
        cellw(wsV, f"L{rr}", com, italic=True, size=9)
    wsV.row_dimensions[7].height = 80
    wsV.row_dimensions[6].height = 28

    # Fila 8 respuestas
    cellw(wsV, "A8", "▼", bold=True, align=CENTER, bg=AMAR)
    cellw(wsV, "B8", "¿EXISTE ACTIVO BIOLÓGICO (fruta) A LA FECHA DE MEDICIÓN?  ▼ tu respuesta", bold=True, bg=AMAR)
    exist_keyrows = []
    for j in range(8):
        kr = add_key("VAL", KEY_EXISTE[j], ALT_EXISTE[j],
                     {0: "Fruta existente en el árbol: se mide a VR − CV (NIC 41.12).",
                      1: "Correcto: al 31-12 P02 ya cosechó; solo hay yemas de la temporada siguiente. Las cosechas futuras no son activo (no hay recurso controlado por sucesos pasados).",
                      2: "Fruta en llenado: activo biológico NIC 41.",
                      3: "Correcto: plantación en formación, sin producto agrícola en crecimiento. Solo existe la planta portadora NIC 16 (en formación).",
                      4: "Fruta existente: NIC 41. Ojo con el resultado: el VR puede quedar bajo el costo acumulado (pérdida NIC 41.26).",
                      5: "Fruta en maduración: NIC 41.",
                      6: "Fruta recién cuajada: existe activo NIC 41. Se acepta también medirla al costo si la transformación biológica ha sido poca (NIC 41.24); documenta el juicio.",
                      7: "Fruta en crecimiento: NIC 41."}[j],
                     {1: "Mira el estado: la cosecha 2026 ya se hizo. ¿Hay fruta hoy en el árbol?",
                      3: "Es un huerto que aún no produce: ¿qué norma rige el árbol en formación?"}.get(j, "Lee el estado fenológico: ¿hay fruto formado en el árbol a la fecha?"),
                     parcela=PARC[j])
        exist_keyrows.append(kr)
        answer_cell(wsV, f"{L(3+j)}8", "EXISTE", kr, KEY_EXISTE[j])
    wsV.row_dimensions[8].height = 75
    cellw(wsV, "B9", "Resultado", bold=True)
    for j in range(8):
        ref = f"{L(3+j)}9"
        wsV[ref] = result_formula(f"{L(3+j)}8", exist_keyrows[j]); res_style(wsV, ref)
    cf_results(wsV, "C9:J9")
    cellw(wsV, "B10", "Retroalimentación", bold=True)
    for j in range(8):
        ref = f"{L(3+j)}10"
        wsV[ref] = fb_formula(f"{L(3+j)}8", f"{L(3+j)}9", exist_keyrows[j])
        wsV[ref].font = f(size=8); wsV[ref].alignment = WRAP; wsV[ref].border = BORDE
    wsV.row_dimensions[10].height = 110

    # Cálculo
    cellw(wsV, "B11", "A. VOLUMEN E INGRESOS ESPERADOS (supuestos de participante de mercado)", bold=True, color="FFFFFF", bg=VERDE2)
    calc = [
        (12, "Hectáreas", lambda c, j: f"={dref('ha', j)}", "#,##0.0", "", True),
        (13, "Kg esperados = ha × rendimiento × factor escenario", lambda c, j: f"={dref('ha', j)}*{dref('kgha', j)}*Datos_Fundo!$B$8", "#,##0", "Rendimiento: dato no observable (Nivel 3). Debe ser el que estimaría un participante del mercado, no el 'récord' del huerto.", False),
        (14, "Precio medio ponderado esperado (CLP/kg) × factor escenario",
         lambda c, j: f"=({dref('pexp', j)}*{dref('pr_exp', j)}+(1-{dref('pexp', j)})*{dref('pr_int', j)})*Datos_Fundo!$B$7", CLP,
         "Mezcla exportación / mercado interno según calidad esperada. Precio esperado a cosecha (curvas de mercado), no el de contratos propios (NIC 41.16).", False),
        (15, "Ingreso bruto esperado", lambda c, j: f"={c}13*{c}14", CLP, "", False),
        (16, "B. DEDUCCIONES PARA LLEGAR AL VALOR RAZONABLE", None, None, None, None),
        (17, "(−) Costos por incurrir hasta la cosecha", lambda c, j: f"=-{dref('ha', j)}*{dref('c_pend', j)}", CLP, "Un comprador del fruto en el árbol tendría que asumirlos.", False),
        (18, "(−) Costos de cosecha", lambda c, j: f"=-{c}13*{dref('c_cos', j)}", CLP, "", False),
        (19, "(−) Transporte, packing y frío hasta el mercado principal (NIIF 13.26)", lambda c, j: f"=-{c}13*{dref('c_trans', j)}", CLP, "Ajusta el PRECIO por ubicación: NO es costo de venta.", False),
        (20, "(−) Cargo por activos contributivos (tierra, planta portadora, riego)", lambda c, j: f"=-{dref('ha', j)}*{dref('c_contr', j)}", CLP, "Separa el rendimiento de los activos NIC 16 → evita doble conteo con la planta portadora.", False),
        (21, "(=) Valor razonable bruto esperado (antes de costos de venta)", lambda c, j: f"=SUM({c}15,{c}17:{c}20)", CLP, "", False),
        (22, "(−) Costos de venta: comisión exportadora / corredor (NIC 41.5)", lambda c, j: f"=-{c}15*{dref('c_venta', j)}", CLP, "Costos incrementales de la venta; excluye financiamiento e impuestos a las ganancias.", False),
        (23, "(=) Flujo neto esperado de la fruta existente", lambda c, j: f"={c}21+{c}22", CLP, "", False),
        (24, "C. RIESGO Y VALOR TEMPORAL", None, None, None, None),
        (25, "Probabilidad de lograr la cosecha (riesgo biológico y climático)", lambda c, j: f"={dref('prob', j)}", PCT, "El riesgo se refleja en los flujos O en la tasa, nunca en ambos (NIIF 13.B14 y B23–B30).", False),
        (26, "Flujo ajustado por riesgo", lambda c, j: f"={c}23*{c}25", CLP, "", False),
        (27, "Meses hasta cosecha y venta", lambda c, j: f"={dref('meses', j)}", "0", "", False),
        (28, "Factor de descuento = 1/(1+tasa)^(meses/12)", lambda c, j: f"=1/(1+Datos_Fundo!$B$5)^({c}27/12)", "0.0000", "NIC 41.22: no incluir flujos de financiamiento ni de replantación.", False),
        (29, "VR − CV potencial (si existiera fruta)", lambda c, j: f"=MAX(0,{c}26*{c}28)", CLP, "", False),
        (30, "D. RESULTADO", None, None, None, None),
        (31, "VR − CV CORRECTO DE LA FRUTA EN EL ÁRBOL (NIC 41)", lambda c, j: f'=IF(LEFT(Clave!$B${exist_keyrows[j]},2)="Sí",{c}29,0)', CLP, "Solo la fruta existente. P02 y P04 = 0.", True),
        (32, "VR − CV según TU respuesta de la fila 8", lambda c, j: f'=IF(LEFT({c}8,2)="Sí",{c}29,0)', CLP, "Si respondiste 'Sí' donde no hay fruta, estás reconociendo una cosecha futura.", True),
        (33, "Diferencia (tu respuesta − correcto)", lambda c, j: f"={c}32-{c}31", CLP, "≠ 0 → error de reconocimiento.", True),
        (34, "Costo acumulado del activo biológico (desde hoja 2)", lambda c, j: f"='2_Control_Costos'!J{KSUM[PARC[j]]}", CLP, "Costos de la temporada acumulados en el activo biológico antes del ajuste.", True),
        (35, "AJUSTE A VR − CV: GANANCIA / (PÉRDIDA) DEL PERIODO (NIC 41.26)", lambda c, j: f"={c}31-{c}34", CLP, "Va a resultados del periodo. Una pérdida (P05) muestra que VR puede ser menor que el costo.", True),
    ]
    for rr, lab, fn, fmt, com, totaliza in calc:
        if fn is None:
            cellw(wsV, f"B{rr}", lab, bold=True, color="FFFFFF", bg=VERDE2)
            continue
        strong = rr in (21, 23, 29, 31, 35)
        cellw(wsV, f"B{rr}", lab, bold=strong, bg=VERDE_CLARO if rr in (31, 35) else None)
        for j in range(8):
            col = L(3 + j)
            ref = f"{col}{rr}"
            wsV[ref] = fn(col, j)
            wsV[ref].number_format = fmt
            wsV[ref].font = f(strong, "008000" if fn(col, j).startswith("=Datos") or fn(col, j).startswith("=-Datos") else "000000")
            wsV[ref].border = BORDE
            if rr in (31, 35):
                wsV[ref].fill = fill(VERDE_CLARO)
        if totaliza or rr in (15, 17, 18, 19, 20, 21, 22, 23, 26):
            wsV[f"K{rr}"] = f"=SUM(C{rr}:J{rr})"
            wsV[f"K{rr}"].number_format = fmt; wsV[f"K{rr}"].font = f(True); wsV[f"K{rr}"].border = BORDE
        cellw(wsV, f"L{rr}", com, italic=True, size=9)
    wsV.conditional_formatting.add("C33:K33", CellIsRule(operator="notEqual", formula=["0"], fill=red_fill))
    wsV.conditional_formatting.add("C35:K35", CellIsRule(operator="lessThan", formula=["0"], fill=red_fill))

    # Trampa de la gerencia
    cellw(wsV, "B38", "E. PROPUESTA DE LA GERENCIA (¿cosechas futuras?)", bold=True, color="FFFFFF", bg=CEREZA)
    cellw(wsV, "B39", "Flujo neto anual esperado de todo el fundo en una temporada normal (fila 23, total)")
    wsV["C39"] = "=K23"; wsV["C39"].number_format = CLP; wsV["C39"].border = BORDE; wsV["C39"].font = f()
    cellw(wsV, "B40", "N° de temporadas futuras (Datos_Fundo!B9)")
    wsV["C40"] = "=Datos_Fundo!B9"; wsV["C40"].font = f(color="008000"); wsV["C40"].border = BORDE
    cellw(wsV, "B41", "VP de las cosechas futuras propuesto como 'activo biológico'", bold=True)
    wsV["C41"] = "=PV(Datos_Fundo!B5,C40,-C39)"; wsV["C41"].number_format = CLP; wsV["C41"].font = f(True, CEREZA)
    wsV["C41"].border = BORDE
    cellw(wsV, "B42", "Sobrevaloración del activo si se aceptara (vs. VR correcto)")
    wsV["C42"] = "=C41-K31"; wsV["C42"].number_format = CLP; wsV["C42"].border = BORDE; wsV["C42"].font = f(True)
    cellw(wsV, "D39", "→ Responde la pregunta 10 de la hoja 6. Pista: ¿existe hoy la fruta de 2030? ¿Dónde está reflejado el potencial productivo del huerto?",
          italic=True, size=9)
    wsV.merge_cells("D39:G42")

    # Sensibilidad rápida (NIIF 13.93(h))
    cellw(wsV, "B45", "F. SENSIBILIDAD DEL VR TOTAL A DATOS NO OBSERVABLES (NIIF 13.93 h)", bold=True, color="FFFFFF", bg=VERDE2)
    header(wsV, 46, ["Variación", "VR total aproximado", "Δ vs escenario activo"], col0=2)
    sens = [("Escenario activo", "=K31"),
            ("Precio −10%", "=K31-0.1*SUMPRODUCT((C31:J31>0)*(C15:J15+C22:J22)*C25:J25*C28:J28)"),
            ("Rendimiento −10%", "=K31-0.1*SUMPRODUCT((C31:J31>0)*(C15:J15+C18:J18+C19:J19+C22:J22)*C25:J25*C28:J28)"),
            ("Tasa de descuento +2 pp", "=SUMPRODUCT((C31:J31>0)*C26:J26/(1+Datos_Fundo!B5+0.02)^(C27:J27/12))")]
    for i, (lab, fo) in enumerate(sens):
        r = 47 + i
        cellw(wsV, f"B{r}", lab)
        wsV[f"C{r}"] = fo; wsV[f"C{r}"].number_format = CLP; wsV[f"C{r}"].border = BORDE; wsV[f"C{r}"].font = f()
        wsV[f"D{r}"] = f"=C{r}-$C$47"; wsV[f"D{r}"].number_format = CLP; wsV[f"D{r}"].border = BORDE; wsV[f"D{r}"].font = f()
    cellw(wsV, "B51", "Aproximación lineal sobre las parcelas con fruta (ignora el piso en cero). Úsala para discutir qué dato no observable pesa más.",
          italic=True, size=9)

    ch = BarChart()
    ch.type = "col"; ch.title = "VR − CV de la fruta en el árbol por parcela (CLP)"
    ch.y_axis.title = "CLP"; ch.x_axis.title = "Parcela"
    data = Reference(wsV, min_col=2, max_col=10, min_row=31, max_row=31)
    ch.add_data(data, from_rows=True, titles_from_data=True)
    data2 = Reference(wsV, min_col=2, max_col=10, min_row=34, max_row=34)
    ch.add_data(data2, from_rows=True, titles_from_data=True)
    ch.set_categories(Reference(wsV, min_col=3, max_col=10, min_row=4, max_row=4))
    ch.height = 9; ch.width = 20
    ch.roundedCorners = False
    ch.legend.position = "b"; ch.legend.overlay = False
    ch.title.overlay = False
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ch.y_axis.numFmt = '#,##0,,"MM"'
    wsV.add_chart(ch, "F45")
    wsV.freeze_panes = "C5"

    # =====================================================================
    # 4_SEPARACION
    # =====================================================================
    title(wsS, "MÓDULO 4 · SEPARACIÓN DEL HUERTO: TERRENO + PLANTA PORTADORA (NIC 16) + FRUTA (NIC 41)",
          "Parte A: cálculo automático de cada componente. Parte B: método residual NIC 41.25. Parte C: mapa de activos (responde ▼).", 12)
    wsS.column_dimensions["A"].width = 5
    wsS.column_dimensions["B"].width = 58
    for c in "CDEFGHIJK":
        wsS.column_dimensions[c].width = 18
    wsS.column_dimensions["L"].width = 55
    header(wsS, 4, ["", "A. Componente del huerto"] + PARC + ["TOTAL", "Norma y medición"])
    S = [
        (5, "Cultivo", lambda c, j: f"={dref('Cultivo', j)}", None, ""),
        (6, "Hectáreas", lambda c, j: f"={dref('ha', j)}", "#,##0.0", ""),
        (7, "Terreno (no se deprecia)", lambda c, j: f"={dref('ha', j)}*{dref('terreno', j)}", CLP, "NIC 16 – costo"),
        (8, "Riego y estructuras – valor libro neto", lambda c, j: f"={dref('ha', j)}*{dref('riego', j)}", CLP, "NIC 16 – costo − depreciación"),
        (9, "Planta portadora – costo de establecimiento y formación", lambda c, j: f"={dref('ha', j)}*{dref('costo_pp', j)}", CLP, "NIC 16.22A: costo acumulado hasta que puede producir"),
        (10, "Estado de la planta portadora", lambda c, j: f'=IF({dref("anio_prod", j)}>YEAR(Datos_Fundo!$B$4),"En formación","En producción")', None, ""),
        (11, "Años depreciados al cierre", lambda c, j: f'=IF({dref("anio_prod", j)}>YEAR(Datos_Fundo!$B$4),0,MIN({dref("vida", j)},YEAR(Datos_Fundo!$B$4)-{dref("anio_prod", j)}+1))', "0", "Depreciación desde el inicio de la producción comercial"),
        (12, "Depreciación anual", lambda c, j: f'=IF({c}11=0,0,{c}9/{dref("vida", j)})', CLP, "Lineal sobre la vida productiva"),
        (13, "Depreciación acumulada", lambda c, j: f"=-{c}12*{c}11", CLP, ""),
        (14, "Planta portadora – VALOR LIBRO", lambda c, j: f"={c}9+{c}13", CLP, "NIC 16 – costo − depreciación − deterioro"),
        (15, "Fruta en el árbol – VR − CV (desde hoja 3)", lambda c, j: f"='3_Valorizacion_NIIF13'!{c}31", CLP, "NIC 41 – VR − costos de venta"),
        (16, "TOTAL ACTIVOS DEL HUERTO EN EL BALANCE", lambda c, j: f"={c}7+{c}8+{c}14+{c}15", CLP, ""),
        (17, "% del huerto que se mide a valor razonable", lambda c, j: f"=IF({c}16=0,0,{c}15/{c}16)", PCT, "Solo la fruta se mide a VR"),
    ]
    for rr, lab, fn, fmt, com in S:
        strong = rr in (14, 15, 16)
        cellw(wsS, f"B{rr}", lab, bold=strong, bg=VERDE_CLARO if strong else None)
        for j in range(8):
            col = L(3 + j)
            wsS[f"{col}{rr}"] = fn(col, j)
            if fmt:
                wsS[f"{col}{rr}"].number_format = fmt
            wsS[f"{col}{rr}"].font = f(strong or rr == 5, "008000" if rr in (5, 6, 15) else "000000")
            wsS[f"{col}{rr}"].border = BORDE
            wsS[f"{col}{rr}"].alignment = Alignment(horizontal="center") if rr in (5, 10) else Alignment()
        if fmt == CLP:
            wsS[f"K{rr}"] = f"=SUM(C{rr}:J{rr})"
            wsS[f"K{rr}"].number_format = CLP; wsS[f"K{rr}"].font = f(True); wsS[f"K{rr}"].border = BORDE
        cellw(wsS, f"L{rr}", com, italic=True, size=9)
    wsS["K17"] = "=IF(K16=0,0,K15/K16)"; wsS["K17"].number_format = PCT; wsS["K17"].font = f(True); wsS["K17"].border = BORDE

    # Parte B residual
    cellw(wsS, "B20", "B. MÉTODO RESIDUAL NIC 41.25 – Conciliación para P01 (cerezo con fruta)", bold=True, color="FFFFFF", bg=CEREZA)
    rb = [
        (21, "VR del huerto en pie CON fruta (tasación de mercado, CLP/ha)", 77000000, True),
        (22, "(−) VR del terreno desnudo (CLP/ha)", 30000000, True),
        (23, "(−) VR de la planta portadora + riego (costo de reposición depreciado, CLP/ha)", 20500000, True),
    ]
    for rr, lab, v, isinp in rb:
        cellw(wsS, f"B{rr}", lab)
        inp(wsS, f"C{rr}", v, CLP)
    cellw(wsS, "B24", "(=) VR implícito de la fruta por ha (residual)", bold=True)
    wsS["C24"] = "=C21-C22-C23"; wsS["C24"].number_format = CLP; wsS["C24"].font = f(True); wsS["C24"].border = BORDE
    cellw(wsS, "B25", "VR de la fruta por ha según enfoque de ingreso (hoja 3, P01)", bold=True)
    wsS["C25"] = "=IF(C6=0,0,C15/C6)"; wsS["C25"].number_format = CLP; wsS["C25"].font = f(True, "008000"); wsS["C25"].border = BORDE
    cellw(wsS, "B26", "Diferencia entre métodos (%)", bold=True)
    wsS["C26"] = "=IF(C25=0,0,C24/C25-1)"; wsS["C26"].number_format = PCT; wsS["C26"].font = f(True); wsS["C26"].border = BORDE
    cellw(wsS, "D21", "Para discutir: si la diferencia es material, revisa los supuestos (rendimiento, precio, cargo contributivo) o la "
          "comparabilidad de la tasación. NIIF 13.63: si se usan varias técnicas, evalúa la razonabilidad del rango. "
          "Tasación: dato ilustrativo del relator.", italic=True, size=9)
    wsS.merge_cells("D21:H26")

    # Parte C mapa
    cellw(wsS, "B29", "C. MAPA DE ACTIVOS AL 31-12-2026  ▼ clasifica cada partida", bold=True, color="FFFFFF", bg=VERDE2)
    header(wsS, 30, ["N°", "Partida", "TU CLASIFICACIÓN ▼", "", "", "✔/✘", "Retroalimentación"], col0=1)
    wsS.merge_cells("G30:L30")
    MAPA_RES = []
    for i, (part, key, alt, ok, bad) in enumerate(MAPA_ITEMS):
        r = 31 + i
        cellw(wsS, f"A{r}", i + 1, align=CENTER)
        cellw(wsS, f"B{r}", part)
        kr = add_key("MAP", key, alt, ok, bad)
        wsS.merge_cells(f"C{r}:E{r}")
        answer_cell(wsS, f"C{r}", "MAPA", kr, key)
        wsS[f"F{r}"] = result_formula(f"C{r}", kr); res_style(wsS, f"F{r}")
        wsS.merge_cells(f"G{r}:L{r}")
        wsS[f"G{r}"] = fb_formula(f"C{r}", f"F{r}", kr); wsS[f"G{r}"].font = f(size=9); wsS[f"G{r}"].alignment = WRAP
        wsS.row_dimensions[r].height = 30
        MAPA_RES.append(f"F{r}")
    cf_results(wsS, f"F31:F{30+len(MAPA_ITEMS)}")
    wsS.freeze_panes = "C5"

    # =====================================================================
    # 1_CICLO
    # =====================================================================
    title(wsC, "MÓDULO 1 · DEL VIVERO A LA VENTA: ¿QUÉ NORMA Y QUÉ BASE DE MEDICIÓN?",
          "Para cada etapa del ciclo biológico elige la norma aplicable y la base de medición (celdas amarillas ▼).", 9)
    for c, w in zip("ABCDEFGHI", [5, 32, 42, 34, 7, 40, 7, 55, 55]):
        wsC.column_dimensions[c].width = w
    header(wsC, 4, ["", "Etapa", "Situación", "NORMA APLICABLE ▼", "✔/✘", "BASE DE MEDICIÓN ▼", "✔/✘",
                    "Retroalimentación norma", "Retroalimentación medición"])
    for i, (et, sit, kn, an, km, am, ok, bad) in enumerate(CICLO):
        r = 5 + i
        cellw(wsC, f"A{r}", "🌱" if i < 4 else ("🍒" if i < 7 else "📦"), align=CENTER)
        cellw(wsC, f"B{r}", et, bold=True)
        cellw(wsC, f"C{r}", sit)
        kr1 = add_key("CIC", kn, an, ok, bad)
        kr2 = add_key("CIC", km, am, ok, bad)
        answer_cell(wsC, f"D{r}", "NORMAS", kr1, kn)
        answer_cell(wsC, f"F{r}", "MEDICION", kr2, km)
        wsC[f"E{r}"] = result_formula(f"D{r}", kr1); res_style(wsC, f"E{r}")
        wsC[f"G{r}"] = result_formula(f"F{r}", kr2); res_style(wsC, f"G{r}")
        wsC[f"H{r}"] = fb_formula(f"D{r}", f"E{r}", kr1)
        wsC[f"I{r}"] = fb_formula(f"F{r}", f"G{r}", kr2)
        for col in "HI":
            wsC[f"{col}{r}"].font = f(size=9); wsC[f"{col}{r}"].alignment = WRAP; wsC[f"{col}{r}"].border = BORDE
        wsC.row_dimensions[r].height = 62
    CL = 4 + len(CICLO)
    cf_results(wsC, f"E5:E{CL}"); cf_results(wsC, f"G5:G{CL}")
    cellw(wsC, f"B{CL+2}", "Línea de tiempo de una temporada de cerezo (Chile central)", bold=True)
    tl = [("Jun–Ago", "Receso: yemas", "NIC 16 (árbol)"), ("Sep", "Floración", "NIC 16 (árbol)"),
          ("Oct", "Cuaja", "NIC 41 empieza"), ("Nov–Dic", "Crecimiento / pinta", "NIC 41 a VR − CV"),
          ("Dic–Ene", "Cosecha", "NIC 41.13 → NIC 2"), ("Ene–Feb", "Packing / frío / embarque", "NIC 2"),
          ("Feb–Mar", "Venta en destino", "NIIF 15")]
    for i, (m, e, n) in enumerate(tl):
        r = CL + 3 + i
        cellw(wsC, f"B{r}", m, bold=True, bg=VERDE_CLARO)
        cellw(wsC, f"C{r}", e)
        cellw(wsC, f"D{r}", n, color=CEREZA, bold=True)
    wsC.freeze_panes = "D5"

    # =====================================================================
    # 5_ASIENTOS
    # =====================================================================
    title(wsA, "MÓDULO 5 · CONTABILIZACIONES DEL CASO (elige la cuenta DEBE y HABER ▼)",
          "Los montos se calculan desde las hojas anteriores. Al final verás el efecto en resultados de TUS asientos vs. el correcto.", 10)
    for c, w in zip("ABCDEFGHI", [5, 12, 58, 18, 40, 7, 40, 7, 70]):
        wsA.column_dimensions[c].width = w
    header(wsA, 4, ["N°", "Fecha", "Hecho económico", "Monto (CLP)", "CUENTA DEBE ▼", "✔/✘", "CUENTA HABER ▼", "✔/✘", "Retroalimentación"])
    c_ = lambda n: f"'2_Control_Costos'!I{cost_rows[n]}"
    AB = "Activo biológico – Fruta en desarrollo (NIC 41)"
    ASI = [
        ("15-05-2026", "Compra de plantas injertadas para reponer fallas en P04 (huerto en formación), pagadas con transferencia.", f"={c_(13)}",
         CUENTAS[7], "", CUENTAS[0], "",
         "Planta portadora en formación (NIC 16.22A) contra Banco.", "El huerto aún no produce: ¿qué activo de largo plazo se está construyendo?"),
        ("30-06-2026", "Poda de formación en P04 (remuneraciones devengadas).", f"={c_(14)}",
         CUENTAS[7], "", CUENTAS[2], "",
         "Se capitaliza en la planta portadora en formación; la contrapartida es la remuneración por pagar.", "La labor construye el árbol."),
        ("31-12-2026", "Depreciación anual de las plantas portadoras en producción (hoja 4).", "='4_Separacion_NIC16_41'!K12",
         CUENTAS[15], AB, CUENTAS[9], "",
         "Costo de producción del periodo. Alternativa aceptada: capitalizarla en el activo biológico (el ajuste a VR la absorbe y el efecto neto en resultados es el mismo).",
         "La planta portadora se deprecia; el haber va a una cuenta complementaria de activo."),
        ("20-11-2026", "Aplicación en P01 de nitrato de calcio que estaba en bodega.", f"={c_(3)}",
         AB, "", CUENTAS[4], "",
         "El insumo sale de inventario NIC 2 y se acumula en la fruta en desarrollo.", "El insumo estaba en bodega: ¿qué cuenta disminuye?"),
        ("10-09-2026", "Arriendo de colmenas para polinización de P03, facturado por el apicultor.", f"={c_(9)}",
         AB, "", CUENTAS[1], "",
         "Costo de transformación biológica de la almendra → activo biológico, contra proveedores.", "La polinización crea fruta."),
        ("31-12-2026", "Ajuste de la fruta en el árbol a VR − CV al cierre (hoja 3, total fila 35). Monto en valor absoluto.",
         "=ABS('3_Valorizacion_NIIF13'!K35)",
         f"=IF('3_Valorizacion_NIIF13'!K35>=0,\"{AB}\",\"{CUENTAS[12]}\")", "",
         f"=IF('3_Valorizacion_NIIF13'!K35>=0,\"{CUENTAS[11]}\",\"{AB}\")", "",
         "NIC 41.26: el cambio de VR − CV se reconoce en resultados del periodo. Si el total es pérdida, el asiento se invierte.",
         "Compara VR − CV con el costo acumulado: ¿ganancia o pérdida? ¿Dónde se reconoce?"),
        ("20-01-2027", "Cosecha de P01: la fruta se separa del árbol a VR − CV en el punto de cosecha (dato tasado).", "=D30",
         CUENTAS[5], "", AB, "",
         "NIC 41.13: el producto agrícola cosechado se mide a VR − CV y ese valor pasa a ser su costo para NIC 2.",
         "Con la cosecha termina la transformación biológica."),
        ("15-02-2027", "Venta de las cerezas de P01 a la exportadora (precio de transacción, dato).", "=D31",
         CUENTAS[3], "", CUENTAS[13], "",
         "NIIF 15: ingreso al transferir el control.", "Se reconoce el ingreso por la venta."),
        ("15-02-2027", "Costo de la fruta vendida de P01 (costo atribuido en el punto de cosecha).", "=D30",
         CUENTAS[14], "", CUENTAS[5], "",
         "El inventario sale al costo de ventas.", "Sale el inventario de fruta cosechada."),
        ("05-03-2027", "Granizo destruye el 30% de la fruta en el árbol de P05 antes de la cosecha.", "=0.3*'3_Valorizacion_NIIF13'!G31",
         CUENTAS[12], "", AB, "",
         "Disminución del VR − CV del activo biológico: pérdida en resultados (NIC 41.26).", "La fruta destruida reduce el activo biológico."),
        ("31-12-2026", "Subvención estatal INCONDICIONAL vinculada a la fruta medida a VR, ya exigible y cobrada (dato).", "=D32",
         CUENTAS[0], "", CUENTAS[17], "",
         "NIC 41.34: subvención incondicional de un activo a VR − CV → resultados cuando sea exigible.", "No se difiere bajo NIC 41.34."),
        ("31-12-2026", "Comisión de la exportadora por cerezas tempranas vendidas en diciembre.", f"={c_(6)}",
         CUENTAS[16], "", CUENTAS[1], "",
         "Gasto de venta del periodo.", "La fruta ya se vendió."),
        ("30-11-2026", "Embalaje y frío de cerezas de P02 ya cosechadas y en stock.", f"={c_(7)}",
         CUENTAS[5], "", CUENTAS[1], "",
         "Costo de conversión de un inventario NIC 2: se suma al inventario de fruta cosechada.", "La fruta ya es inventario."),
        ("01-07-2028", "P04 comienza su producción comercial: reclasificación del costo acumulado de la planta portadora.", "='4_Separacion_NIC16_41'!F9",
         CUENTAS[8], "", CUENTAS[7], "",
         "Al estar en condiciones de producir se reclasifica a 'en producción' y empieza la depreciación.",
         "Cambia el estado del activo NIC 16, no su norma."),
    ]
    A_RES = []
    KEY_D = []; KEY_H = []
    for i, (fe, hecho, monto, kd, ad, kh, ah, ok, bad) in enumerate(ASI):
        r = 5 + i
        cellw(wsA, f"A{r}", i + 1, align=CENTER)
        cellw(wsA, f"B{r}", fe, align=CENTER)
        cellw(wsA, f"C{r}", hecho)
        wsA[f"D{r}"] = monto; wsA[f"D{r}"].number_format = CLP; wsA[f"D{r}"].font = f(color="008000"); wsA[f"D{r}"].border = BORDE
        krd = add_key("ASI", kd, ad, ok, bad)
        krh = add_key("ASI", kh, ah, ok, bad)
        KEY_D.append(krd); KEY_H.append(krh)
        kd_txt = AB if kd.startswith("=") else kd
        kh_txt = CUENTAS[11] if kh.startswith("=") else kh
        answer_cell(wsA, f"E{r}", "CUENTAS", krd, kd_txt)
        answer_cell(wsA, f"G{r}", "CUENTAS", krh, kh_txt)
        wsA[f"F{r}"] = result_formula(f"E{r}", krd); res_style(wsA, f"F{r}")
        wsA[f"H{r}"] = result_formula(f"G{r}", krh); res_style(wsA, f"H{r}")
        wsA[f"I{r}"] = (f'=IF(AND(E{r}="",G{r}=""),"",IF(AND(F{r}="✔",H{r}="✔"),"✔ "&Clave!$D${krd},'
                        f'"✘ "&IF(F{r}<>"✔","DEBE: "&Clave!$E${krd}&" ","")&IF(H{r}<>"✔","HABER: revisa la contrapartida.","")))')
        wsA[f"I{r}"].font = f(size=9); wsA[f"I{r}"].alignment = WRAP; wsA[f"I{r}"].border = BORDE
        wsA.row_dimensions[r].height = 48
        A_RES += [f"F{r}", f"H{r}"]
    AL = 4 + len(ASI)
    cf_results(wsA, f"F5:F{AL}"); cf_results(wsA, f"H5:H{AL}")
    # datos de entrada de asientos
    cellw(wsA, "C29", "Datos del relator para los asientos 7 a 11", bold=True, bg=VERDE_CLARO)
    cellw(wsA, "C30", "VR − CV de las cerezas de P01 en el punto de cosecha (ene-2027)")
    wsA["D30"] = "=ROUND('3_Valorizacion_NIIF13'!C31*1.03,-5)"; wsA["D30"].number_format = CLP; wsA["D30"].border = BORDE
    wsA["D30"].font = f(); wsA["D30"].comment = Comment("Supuesto: +3% sobre el VR al cierre por la maduración de enero. Editable.", "Relator")
    cellw(wsA, "C31", "Precio de venta de las cerezas de P01 a la exportadora")
    wsA["D31"] = "=ROUND(D30*1.12,-5)"; wsA["D31"].number_format = CLP; wsA["D31"].border = BORDE; wsA["D31"].font = f()
    wsA["D31"].comment = Comment("Supuesto: 12% sobre el costo atribuido (cubre comisión, packing y margen). Editable.", "Relator")
    cellw(wsA, "C32", "Subvención estatal incondicional (dato)")
    inp(wsA, "D32", 15000000, CLP)

    # Efecto en resultados
    cellw(wsA, "C34", "EFECTO EN RESULTADOS (asientos del ejercicio 2026: N° 1–6, 11 y 12)", bold=True, color="FFFFFF", bg=CEREZA)
    rows26 = [5, 6, 7, 8, 9, 10, 15, 16]
    RES = listas["RESULT"]

    def efecto(colD, colH):
        parts = []
        for r in rows26:
            parts.append(f"D{r}*(ISNUMBER(MATCH({colH(r)},{RES},0))-ISNUMBER(MATCH({colD(r)},{RES},0)))")
        return "=" + "+".join(parts)
    cellw(wsA, "C35", "Resultado 2026 según TUS asientos")
    wsA["D35"] = efecto(lambda r: f"E{r}", lambda r: f"G{r}")
    cellw(wsA, "C36", "Resultado 2026 correcto")
    wsA["D36"] = efecto(lambda r: f"Clave!$B${KEY_D[r-5]}", lambda r: f"Clave!$B${KEY_H[r-5]}")
    cellw(wsA, "C37", "Diferencia")
    wsA["D37"] = "=D35-D36"
    for rr in (35, 36, 37):
        wsA[f"D{rr}"].number_format = CLP; wsA[f"D{rr}"].font = f(True); wsA[f"D{rr}"].border = BORDE
    wsA.conditional_formatting.add("D37", CellIsRule(operator="notEqual", formula=["0"], fill=red_fill))
    wsA.conditional_formatting.add("D37", CellIsRule(operator="equal", formula=["0"], fill=green_fill))
    cellw(wsA, "E35", "Solo considera cuentas de resultado (ganancia + / gasto −). Si capitalizaste la depreciación en el activo biológico "
          "(alternativa aceptada en el asiento 3) la diferencia es la depreciación: se compensa al recalcular el ajuste a VR.",
          italic=True, size=9)
    wsA.merge_cells("E35:I37")
    wsA.freeze_panes = "E5"

    # =====================================================================
    # 6_CRITERIO
    # =====================================================================
    title(wsQ, "MÓDULO 6 · CRITERIO TÉCNICO: LAS PREGUNTAS DE LA CLIENTA",
          "Cada pregunta tiene 7 alternativas (▼). Solo una es la mejor respuesta técnica.", 6)
    for c, w in zip("ABCDEF", [5, 24, 60, 60, 7, 70]):
        wsQ.column_dimensions[c].width = w
    header(wsQ, 4, ["N°", "Tema", "Pregunta / caso", "TU RESPUESTA ▼", "✔/✘", "Retroalimentación"])
    Q_RES = []
    for i, (tema, preg, opts, k, alt, ok, bad) in enumerate(QUIZ):
        r = 5 + i
        cellw(wsQ, f"A{r}", i + 1, align=CENTER)
        cellw(wsQ, f"B{r}", tema, bold=True)
        if i == 9:
            wsQ[f"C{r}"] = ('="La gerencia propone reconocer como activo biológico el VP de "&Datos_Fundo!B9&" cosechas futuras: "'
                            '&"$"&FIXED(\'3_Valorizacion_NIIF13\'!C41,0)&" (vs. VR correcto de la fruta existente de "'
                            '&"$"&FIXED(\'3_Valorizacion_NIIF13\'!K31,0)&"). ¿Tratamiento?"')
            wsQ[f"C{r}"].font = f(); wsQ[f"C{r}"].alignment = WRAP; wsQ[f"C{r}"].border = BORDE
        else:
            cellw(wsQ, f"C{r}", preg)
        kr = add_key("CRI", opts[k], opts[alt] if alt is not None else "", ok, bad)
        answer_cell(wsQ, f"D{r}", f"Q{i+1}", kr, opts[k])
        wsQ[f"E{r}"] = result_formula(f"D{r}", kr); res_style(wsQ, f"E{r}")
        wsQ[f"F{r}"] = fb_formula(f"D{r}", f"E{r}", kr); wsQ[f"F{r}"].font = f(size=9); wsQ[f"F{r}"].alignment = WRAP
        wsQ[f"F{r}"].border = BORDE
        wsQ.row_dimensions[r].height = 75
        Q_RES.append(f"E{r}")
    cf_results(wsQ, f"E5:E{4+len(QUIZ)}")
    wsQ.freeze_panes = "D5"

    # =====================================================================
    # MARCO TÉCNICO
    # =====================================================================
    title(wsM, "MARCO TÉCNICO · Opinión sobre las consultas planteadas para la sesión",
          "NIC 16 · NIC 41 · NIIF 13. Úsalo como guion de la exposición y como solucionario conceptual.", 3)
    wsM.column_dimensions["A"].width = 30
    wsM.column_dimensions["B"].width = 120
    wsM.column_dimensions["C"].width = 30
    MT = [
        ("0. Alcance", "¿Qué es NIC 16 y qué es NIC 41 en un huerto?",
         "• Planta portadora (NIC 16.6): planta viva que (a) se usa en la producción o suministro de productos agrícolas, (b) se espera que produzca por más de un periodo y "
         "(c) tiene una probabilidad remota de venderse como producto agrícola, salvo ventas incidentales como desecho. Cerezos, almendros, durazneros y naranjos lo son.\n"
         "• Se contabiliza como PP&E: costo acumulado mientras está en formación (similar a un activo autoconstruido, NIC 16.22A) y luego costo menos depreciación y deterioro (o revaluación).\n"
         "• El producto que crece en la planta portadora (la fruta) es un activo biológico dentro de NIC 41 (NIC 41.5A–5C) y se mide a VR menos costos de venta en cada cierre (NIC 41.12).\n"
         "• Al cosechar, la fruta se mide a VR − CV en el punto de cosecha (NIC 41.13) y desde ahí es inventario NIC 2.",
         "Hojas 1 y 4"),
        ("1. Valorización separada", "¿Cómo distinguir y determinar en la práctica el valor de la plantación y de la fruta?",
         "Coincido con el planteamiento: son dos unidades de cuenta distintas.\n"
         "• Planta portadora: NO se mide a valor razonable. Su valor libro sale del registro de costos de establecimiento y formación (control de costos por parcela) menos la depreciación desde el inicio de la producción comercial.\n"
         "• Fruta en el árbol: VR − CV. En la práctica hay dos enfoques:\n"
         "   (a) Enfoque directo de ingreso (el más usado): flujos de la cosecha en curso (kg × precio esperado) menos costos pendientes hasta cosecha, costos de cosecha, transporte al mercado y "
         "un CARGO POR ACTIVOS CONTRIBUTIVOS (renta implícita de tierra, planta portadora, riego y estructuras). Este cargo es la clave para separar: retira de los flujos de la fruta el rendimiento que "
         "corresponde a los activos NIC 16, evitando contar dos veces su valor.\n"
         "   (b) Enfoque residual (NIC 41.25): cuando hay precios de mercado del activo combinado (huerto en pie con fruta), VR de la fruta = VR del conjunto − VR del terreno − VR de la planta portadora y mejoras.\n"
         "• Recomendación: aplicar (a) y usar (b) como contraste de razonabilidad (NIIF 13.63). La hoja 4 concilia ambos para P01.\n"
         "• Los costos de la temporada se acumulan en el activo biológico y al cierre se ajustan a VR − CV; la diferencia va a resultados (NIC 41.26).",
         "Hojas 2, 3 y 4"),
        ("2. Aplicación de NIIF 13", "¿Cómo se aplica concretamente el valor razonable a la fruta en el árbol? ¿Qué variables y supuestos?",
         "• Definición: precio que se recibiría por vender el activo en una transacción ordenada entre participantes de mercado a la fecha de medición (NIIF 13.9) – precio de salida, con supuestos de mercado, no de la entidad (NIIF 13.22).\n"
         "• Mercado principal (13.16): normalmente exportación vía exportadora; si la ubicación es una característica del activo, el precio se ajusta por el costo de transporte a ese mercado (13.26). "
         "Las comisiones son costos de transacción → 'costos de venta' NIC 41, no ajustan el VR (13.25).\n"
         "• Técnica: como no existe un mercado activo para 'fruta verde en el árbol', se usa el enfoque de ingreso (13.62, B10–B11), con flujos esperados (B23–B30).\n"
         "• Variables: superficie productiva; rendimiento esperado (kg/ha); calidad y % exportable / calibre; precio esperado a la cosecha según curvas o estimaciones de mercado (no contratos propios, NIC 41.16); "
         "tipo de cambio; costos pendientes hasta cosecha; costos de cosecha; transporte, packing y frío al mercado; comisión de venta; cargo por activos contributivos; riesgo biológico y climático (heladas, lluvia, granizo, plagas); "
         "tiempo hasta la cosecha y tasa de descuento de mercado.\n"
         "• El riesgo se incorpora en los flujos (probabilidad) o en la tasa, nunca en ambos. Se excluyen flujos de financiamiento y de re-establecimiento después de la cosecha (NIC 41.22).\n"
         "• Jerarquía: Nivel 3 (datos no observables significativos) → revelar técnica, datos no observables, conciliación y sensibilidad (NIIF 13.93; NIC 41.40–50).\n"
         "• Excepción práctica: si ha habido poca transformación biológica (p. ej., fruta recién cuajada), el costo puede aproximar el VR (NIC 41.24).",
         "Hoja 3 (cambia el escenario en Datos_Fundo!B6)"),
        ("3. Fruta existente", "¿La medición NIC 41 se limita a la fruta existente y en transformación a la fecha de cierre?",
         "Sí, es correcto. NIC 41.10 reconoce un activo biológico cuando la entidad lo controla como resultado de sucesos pasados, es probable que fluyan beneficios y puede medirse con fiabilidad. "
         "A la fecha de cierre ese activo es la fruta que efectivamente existe en el árbol. Su medición considera los flujos esperados hasta su cosecha y venta, los costos pendientes, los costos de venta y "
         "los riesgos que asumiría un participante de mercado que la 'comprara en el árbol'. Ejemplo en el caso: P01, P03, P05–P08 tienen fruta; P02 (ya cosechada) y P04 (en formación) no.",
         "Hoja 3, fila 8"),
        ("4. Cosechas futuras", "¿Es correcto concluir que las cosechas futuras que aún no existen no se incorporan como activo biológico?",
         "Sí. Fundamentos:\n"
         "• No existe un recurso económico presente controlado como resultado de sucesos pasados (Marco Conceptual 4.3–4.4; NIC 41.10(a)). Las flores y frutos de temporadas futuras aún no se han producido.\n"
         "• El potencial de producir cosechas futuras está incorporado en la planta portadora, que NIC 16 mide al costo. La modificación de 2014 (Agricultura: Plantas productoras) sacó los árboles de NIC 41 "
         "precisamente para no reconocer a valor razonable ese valor auto-generado; incluir cosechas futuras en NIC 41 lo reintroduciría y duplicaría el activo.\n"
         "• NIC 41.22 excluye los flujos de re-establecimiento de activos biológicos después de la cosecha: la medición se limita al activo actual.\n"
         "• Las yemas florales de la temporada siguiente forman parte del árbol. Los costos incurridos después de la cosecha para la próxima temporada son un punto de juicio "
         "(la posición más sólida es reconocerlos en resultados como mantención de la planta portadora; algunas entidades los difieren como 'costos de la temporada siguiente').\n"
         "• En el caso, la propuesta de la gerencia de reconocer el VP de 10 temporadas sobrevalora el activo en el monto que muestra la hoja 3, sección E.",
         "Hoja 3 sección E y hoja 6"),
        ("5. Contabilizaciones tipo", "Secuencia de asientos de una temporada",
         "1) Costos de formación → D Planta portadora en formación / H Banco o remuneraciones.  2) Inicio de producción → reclasificación a 'en producción' y depreciación.  "
         "3) Insumos y labores de la temporada → D Activo biológico (fruta) / H Inventario de insumos o proveedores.  4) Cierre → ajuste a VR − CV contra resultados (ganancia o pérdida).  "
         "5) Cosecha → D Inventario de fruta (NIC 2) / H Activo biológico, a VR − CV en el punto de cosecha.  6) Venta → NIIF 15 y costo de ventas.  "
         "7) Siniestros (helada, granizo) → pérdida por cambio de VR.  8) Subvención incondicional → resultados cuando sea exigible (NIC 41.34).",
         "Hoja 5"),
    ]
    header(wsM, 4, ["Tema", "Consulta y opinión técnica", "Dónde se practica en el juego"])
    r = 5
    for tema, preg, resp, donde in MT:
        cellw(wsM, f"A{r}", tema, bold=True, color="FFFFFF", bg=CEREZA)
        cellw(wsM, f"B{r}", preg, bold=True, bg=VERDE_CLARO)
        cellw(wsM, f"C{r}", donde, italic=True)
        wsM.merge_cells(f"A{r}:A{r+1}")
        cellw(wsM, f"B{r+1}", resp)
        cellw(wsM, f"C{r+1}", "")
        nlines = resp.count("\n") + 1 + len(resp) // 150
        wsM.row_dimensions[r + 1].height = min(409, 14 * nlines + 10)
        r += 2
    cellw(wsM, f"B{r+1}", "Referencias: NIC 16 (6, 22A); NIC 41 (5, 5A–5C, 10, 12, 13, 16, 22, 24, 25, 26, 30, 34, 40–50); NIIF 13 (9, 16, 22, 25, 26, 61–63, 86, 93, B10–B30); "
          "Marco Conceptual (4.3–4.4). Verifica la redacción vigente en la versión de las NIIF adoptada por el CMF/Colegio de Contadores.", italic=True, size=9)

    # =====================================================================
    # INICIO
    # =====================================================================
    title(ws0, "🍒 COSECHA DE VALOR · Juego interactivo NIC 41 · NIC 16 · NIIF 13",
          "Caso: Agrícola Los Aromos SpA (ficticio) – cerezos, almendros, durazneros y naranjos. Cierre 31-12-2026.", 9)
    for c, w in zip("ABCDEFGHI", [4, 36, 12, 14, 13, 13, 12, 22, 30]):
        ws0.column_dimensions[c].width = w
    cellw(ws0, "B4", "CÓMO JUGAR", bold=True, color="FFFFFF", bg=CEREZA)
    pasos = [
        "1. Lee el Marco_Tecnico (respuestas fundamentadas a las consultas de la sesión).",
        "2. Revisa Datos_Fundo: 8 parcelas con superficie, rendimientos, precios y costos (texto azul = supuestos editables).",
        "3. Responde en las celdas AMARILLAS ▼ de los módulos 1 a 6. Cada lista tiene 7 u 8 alternativas plausibles.",
        "4. Al elegir, aparece ✔ / ✘ y una retroalimentación con el fundamento normativo.",
        "5. Cambia el ESCENARIO en Datos_Fundo!B6 (helada, lluvia, precios, tipo de cambio) y observa el VR y el resultado.",
        "6. Este tablero suma tus aciertos y calcula la nota (escala chilena 1,0 – 7,0, exigencia 60%).",
    ]
    for i, p in enumerate(pasos):
        cellw(ws0, f"B{5+i}", p)
        ws0.merge_cells(f"B{5+i}:I{5+i}")
    cellw(ws0, "B12", "LEYENDA", bold=True, color="FFFFFF", bg=CEREZA)
    cellw(ws0, "B13", "Tu respuesta (lista ▼)", bg=AMAR)
    c = cellw(ws0, "B14", "Supuesto editable (relator)"); c.font = f(color=AZUL)
    c = cellw(ws0, "B15", "Vínculo desde otra hoja"); c.font = f(color="008000")
    cellw(ws0, "B16", "Fórmula (no editar)")

    header(ws0, 18, ["", "Módulo", "Ítems", "Respondidos", "Correctos", "% logro", "Nota", "Estado", "Ir al módulo"])
    mods = [
        ("1 · Ciclo biológico: norma y medición", "1_Ciclo_Biologico", [f"'1_Ciclo_Biologico'!E5:E{CL}", f"'1_Ciclo_Biologico'!G5:G{CL}"], 2 * len(CICLO)),
        ("2 · Control de costos por parcela", "2_Control_Costos", [f"'2_Control_Costos'!K{K0}:K{KL}"], len(COSTOS)),
        ("3 · ¿Existe fruta? Valorización NIIF 13", "3_Valorizacion_NIIF13", ["'3_Valorizacion_NIIF13'!C9:J9"], 8),
        ("4 · Mapa de activos NIC 16 / NIC 41", "4_Separacion_NIC16_41", [f"'4_Separacion_NIC16_41'!F31:F{30+len(MAPA_ITEMS)}"], len(MAPA_ITEMS)),
        ("5 · Contabilizaciones", "5_Asientos", [f"'5_Asientos'!F5:F{AL}", f"'5_Asientos'!H5:H{AL}"], 2 * len(ASI)),
        ("6 · Criterio técnico", "6_Criterio_Tecnico", [f"'6_Criterio_Tecnico'!E5:E{4+len(QUIZ)}"], len(QUIZ)),
    ]
    for i, (name, sh, rngs, n) in enumerate(mods):
        r = 19 + i
        cellw(ws0, f"B{r}", name, bold=True)
        ws0[f"C{r}"] = n
        ws0[f"D{r}"] = "=" + "+".join(f'COUNTIF({g},"✔")+COUNTIF({g},"✘")' for g in rngs)
        ws0[f"E{r}"] = "=" + "+".join(f'COUNTIF({g},"✔")' for g in rngs)
        ws0[f"F{r}"] = f"=IF(C{r}=0,0,E{r}/C{r})"
        ws0[f"G{r}"] = f"=IF(F{r}<0.6,1+3*F{r}/0.6,4+3*(F{r}-0.6)/0.4)"
        ws0[f"H{r}"] = f'=IF(D{r}=0,"Sin empezar",IF(D{r}<C{r},"En curso",IF(F{r}>=0.9,"Dominado","Completado")))'
        ws0[f"I{r}"] = f'=HYPERLINK("#\'{sh}\'!A1","→ Abrir {sh}")'
        for col in "CDEFGHI":
            cc = ws0[f"{col}{r}"]
            cc.border = BORDE; cc.font = f(col == "G", "0563C1" if col == "I" else "000000")
            cc.alignment = Alignment(horizontal="center", vertical="center")
        ws0[f"F{r}"].number_format = PCT; ws0[f"G{r}"].number_format = "0.0"
    rt0 = 19 + len(mods)
    cellw(ws0, f"B{rt0}", "TOTAL", bold=True, bg=VERDE_CLARO)
    for col in "CDE":
        ws0[f"{col}{rt0}"] = f"=SUM({col}19:{col}{rt0-1})"
    ws0[f"F{rt0}"] = f"=IF(C{rt0}=0,0,E{rt0}/C{rt0})"
    ws0[f"G{rt0}"] = f"=IF(F{rt0}<0.6,1+3*F{rt0}/0.6,4+3*(F{rt0}-0.6)/0.4)"
    ws0[f"H{rt0}"] = (f'=IF(D{rt0}=0,"¡A cosechar!",IF(F{rt0}>=0.9,"🏆 Socio técnico NIC 41",IF(F{rt0}>=0.75,"Gerente de auditoría",'
                      f'IF(F{rt0}>=0.6,"Senior","Junior: repasa el Marco"))))')
    for col in "CDEFGH":
        cc = ws0[f"{col}{rt0}"]
        cc.font = f(True, "000000", 12); cc.border = BORDE; cc.fill = fill(VERDE_CLARO)
        cc.alignment = Alignment(horizontal="center", vertical="center")
    ws0[f"F{rt0}"].number_format = PCT; ws0[f"G{rt0}"].number_format = "0.0"
    ws0.merge_cells(f"H{rt0}:I{rt0}")
    ws0.conditional_formatting.add(f"G19:G{rt0}", CellIsRule(operator="lessThan", formula=["4"], font=Font(name=FONT, color="C00000", bold=True)))
    ws0.conditional_formatting.add(f"G19:G{rt0}", CellIsRule(operator="greaterThanOrEqual", formula=["4"], font=Font(name=FONT, color="006100", bold=True)))
    from openpyxl.formatting.rule import DataBarRule
    ws0.conditional_formatting.add(f"F19:F{rt0-1}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="2E7D4F"))

    cellw(ws0, f"B{rt0+2}", "Indicadores clave del caso (cambian con el escenario)", bold=True, color="FFFFFF", bg=CEREZA)
    kpis = [("Escenario activo", "=Datos_Fundo!B6", None),
            ("VR − CV total de la fruta en el árbol", "='3_Valorizacion_NIIF13'!K31", CLP),
            ("Costo acumulado del activo biológico", "='3_Valorizacion_NIIF13'!K34", CLP),
            ("Ganancia / (pérdida) por cambio en VR del periodo", "='3_Valorizacion_NIIF13'!K35", CLP),
            ("Planta portadora – valor libro total (NIC 16)", "='4_Separacion_NIC16_41'!K14", CLP),
            ("VP de cosechas futuras propuesto por gerencia (NO es activo)", "='3_Valorizacion_NIIF13'!C41", CLP)]
    for i, (lab, fo, fmt) in enumerate(kpis):
        r = rt0 + 3 + i
        cellw(ws0, f"B{r}", lab)
        ws0.merge_cells(f"C{r}:E{r}")
        ws0[f"C{r}"] = fo; ws0[f"C{r}"].font = f(True, "008000"); ws0[f"C{r}"].border = BORDE
        if fmt:
            ws0[f"C{r}"].number_format = fmt

    ch = BarChart()
    ch.type = "bar"; ch.title = "% de logro por módulo"
    ch.add_data(Reference(ws0, min_col=6, min_row=18, max_row=18 + len(mods)), titles_from_data=True)
    ch.set_categories(Reference(ws0, min_col=2, min_row=19, max_row=18 + len(mods)))
    ch.y_axis.scaling.min = 0; ch.y_axis.scaling.max = 1; ch.y_axis.numFmt = "0%"
    ch.height = 7.5; ch.width = 16; ch.legend = None
    ch.roundedCorners = False; ch.title.overlay = False
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ws0.add_chart(ch, f"F{rt0+2}")
    if docente:
        cellw(ws0, "B3", "VERSIÓN DOCENTE: todas las respuestas correctas ya están cargadas y la hoja Clave está visible.",
              bold=True, color="FFFFFF", bg=CEREZA)
        ws0.merge_cells("B3:I3")

    # ---------------- Protección y visibilidad ----------------
    for ws in (ws0, wsM, wsD, wsC, wsK, wsV, wsS, wsA, wsQ):
        ws.protection.sheet = True
        ws.protection.formatColumns = False
        ws.protection.formatRows = False
        ws.sheet_view.showGridLines = False
        ws.sheet_properties.tabColor = VERDE2
    for ws in (wsC, wsK, wsV, wsS, wsA, wsQ):
        ws.sheet_properties.tabColor = CEREZA
    wsX.protection.sheet = True
    if not docente:
        wsL.sheet_state = "hidden"
        wsX.sheet_state = "hidden"
    else:
        wsL.sheet_state = "hidden"
    # Fuente Arial en todo lo que quedó sin estilo
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None and (c.font is None or c.font.name != FONT):
                    c.font = Font(name=FONT, bold=c.font.bold, color=c.font.color, size=c.font.size or 10)
    wb.active = 0
    wb.save(path)


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "."
    build(f"{out}/NIC41_Cosecha_de_Valor_Participantes.xlsx", docente=False)
    build(f"{out}/NIC41_Cosecha_de_Valor_DOCENTE.xlsx", docente=True)
    print("ok")
