"""
ECO PYME - Huella de carbono e hídrica para PYMES
=================================================
Aplicación Streamlit (Python, Pandas, NumPy, Plotly, ReportLab, openpyxl).

Metodologías de referencia: GHG Protocol (Corporate Standard y Scope 3),
ISO 14064-1, directrices IPCC, Water Footprint Network (WFN) e ISO 14046.

Almacenamiento: st.session_state (NO es permanente). Use los respaldos JSON/Excel.

Los factores incluidos son DEMOSTRATIVOS (valores de referencia aproximados para
mostrar el funcionamiento). Para reportar, reemplácelos por factores oficiales
vigentes y registre su fuente en la pestaña "Factores".
"""
from __future__ import annotations

import io
import json
import math
import re
from datetime import date, datetime
from xml.sax.saxutils import escape

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# =============================================================================
# 1. CONSTANTES
# =============================================================================
APP_NAME = "ECO PYME"
APP_VERSION = "1.0"
PALETTE = ["#2E7D5B", "#1F77B4", "#F2A541", "#8DB600", "#5BA8A0", "#B5651D", "#6C8EAD", "#C0504D"]

QUALITY = ["Medido", "Estimado", "Cero", "No disponible"]
FACTOR_TYPES = ["Oficial", "Demostrativo"]
TRANSVERSAL = "Transversal (toda la empresa)"

CATEGORIES = {
    1: ["Combustión estacionaria", "Combustión móvil", "Emisiones fugitivas (refrigerantes)", "Emisiones de proceso"],
    2: ["Electricidad adquirida"],
    3: [
        "3.1 Bienes y servicios comprados (materiales)",
        "3.4 Transporte y distribución aguas arriba",
        "3.5 Residuos generados en las operaciones",
        "3.6 Viajes de negocios",
        "3.7 Desplazamiento de trabajadores",
        "3.9 Transporte y distribución aguas abajo",
    ],
}
ALL_CATS = [c for s in CATEGORIES.values() for c in s]
CAT_SCOPE = {c: s for s, cs in CATEGORIES.items() for c in cs}
FUEL_CATS = ["Combustión estacionaria", "Combustión móvil"]

# Unidades: nombre -> (dimensión, factor hacia la unidad base de la dimensión)
UNITS = {
    "kg": ("masa", 1.0), "g": ("masa", 1e-3), "t": ("masa", 1e3), "lb": ("masa", 0.45359237),
    "L": ("volumen", 1.0), "mL": ("volumen", 1e-3), "m3": ("volumen", 1000.0), "gal": ("volumen", 3.785411784),
    "kWh": ("energía", 1.0), "MWh": ("energía", 1000.0), "MJ": ("energía", 1 / 3.6), "GJ": ("energía", 1000 / 3.6),
    "km": ("distancia", 1.0), "mi": ("distancia", 1.609344),
    "t·km": ("masa-distancia", 1.0), "kg·km": ("masa-distancia", 1e-3),
    "pasajero·km": ("pasajero-distancia", 1.0),
}
VOLUME_UNITS = [u for u, (d, _) in UNITS.items() if d == "volumen"]

# Concentraciones -> mg/L  (1 g/m3 = 1 mg/L ; 1 kg/m3 = 1000 mg/L)
CONC_UNITS = {"mg/L": 1.0, "µg/L": 1e-3, "g/L": 1e3, "g/m3": 1.0, "kg/m3": 1e3}
SPECIAL_PARAMS = {"pH": "unid. pH", "Temperatura": "°C"}  # no son cargas másicas
GREY_PARAMS = ["DBO5", "DQO", "SST", "Aceites y grasas", "Nitrógeno total", "Fósforo total", "Amoniaco"]
EFFLUENT_PARAMS = ["pH", "Temperatura"] + GREY_PARAMS + ["Otro (mg/L)"]

FLOWS = [
    "Extracción", "Reutilización interna", "Descarga de efluente",
    "Incorporado al producto", "Evaporación y pérdidas", "Cambio de almacenamiento",
]
WATER_SOURCES = ["Red pública", "Pozo", "Agua superficial", "Camión cisterna", "Agua de lluvia"]
WATER_DEST = ["Alcantarillado", "Cuerpo receptor", "Riego / uso externo"]
REUSE_SOURCES = ["Recirculación interna", "Agua tratada reutilizada"]

PLAN_STATES = ["Planificada", "En ejecución", "Completada", "Suspendida"]

SCHEMAS = {
    "instalaciones": ["id", "nombre", "tipo", "area_m2", "descripcion"],
    "procesos": ["id", "nombre", "instalacion", "descripcion"],
    "actividades": ["id", "periodo", "proceso", "alcance", "categoria", "descripcion", "cantidad",
                    "unidad", "factor_id", "calidad", "observaciones"],
    "factores": ["id", "nombre", "categoria", "alcance", "valor", "unidad_actividad", "unidad_resultado",
                 "tipo", "anio", "region", "fuente", "notas"],
    "agua": ["id", "periodo", "proceso", "tipo_flujo", "fuente", "volumen", "unidad", "calidad", "observaciones"],
    "efluentes": ["id", "periodo", "proceso", "parametro", "concentracion", "unidad_conc", "c_max", "c_nat",
                  "c_ent", "volumen", "unidad_vol", "calidad", "observaciones"],
    "insumos_agua": ["id", "periodo", "proceso", "coef_id", "cantidad", "unidad", "calidad", "observaciones"],
    "coef_agua": ["id", "nombre", "valor", "unidad_actividad", "unidad_resultado", "tipo", "anio", "region",
                  "fuente", "notas"],
    "plan": ["id", "medida", "objetivo", "indicador", "meta", "valor_actual", "responsable", "presupuesto",
             "moneda", "fecha_inicio", "fecha_fin", "avance", "estado", "area"],
}
NUM_COLS = {
    "instalaciones": ["area_m2"], "actividades": ["alcance", "cantidad"], "factores": ["alcance", "valor", "anio"],
    "agua": ["volumen"], "efluentes": ["concentracion", "c_max", "c_nat", "c_ent", "volumen"],
    "insumos_agua": ["cantidad"], "coef_agua": ["valor", "anio"],
    "plan": ["meta", "valor_actual", "presupuesto", "avance"],
}
INT_COLS = {"actividades": ["alcance"], "factores": ["alcance", "anio"], "coef_agua": ["anio"]}

METHODOLOGY = [
    ("Marco general",
     "Inventario de GEI conforme al GHG Protocol (Corporate Accounting and Reporting Standard y Scope 3 Standard) "
     "e ISO 14064-1. Huella hídrica conforme a Water Footprint Network (Water Footprint Assessment Manual) e "
     "ISO 14046. Los gases se expresan en CO2e usando el potencial de calentamiento global (PCG) indicado en cada factor."),
    ("Emisiones de GEI",
     "Emisiones = Actividad x Factor de emisión. La cantidad registrada se convierte a la unidad del factor "
     "(solo entre unidades de la misma dimensión) y el resultado se expresa en kg y t CO2e. "
     "Alcance 1: combustión estacionaria y móvil, fugitivas (refrigerantes: kg fugados x PCG) y proceso. "
     "Alcance 2: electricidad adquirida (método basado en ubicación). "
     "Alcance 3: categorías 3.1, 3.4, 3.5, 3.6, 3.7 y 3.9."),
    ("Balance hídrico",
     "Entradas externas (extracción) = descarga + agua incorporada al producto + evaporación y pérdidas + "
     "cambio de almacenamiento + residuo no explicado. El agua reutilizada/recirculada internamente se registra "
     "aparte y NO se suma a la extracción (evita doble conteo). Consumo neto = extracción - descarga. "
     "El residuo del balance se informa explícitamente (no se oculta)."),
    ("Huella hídrica azul",
     "Huella azul = agua incorporada al producto + evaporación y pérdidas (uso consuntivo, WFN). "
     "El consumo neto (extracción - descarga) se informa como indicador complementario."),
    ("Huella hídrica gris",
     "HH gris = L / (Cmax - Cnat), con L = (Cefl - Cent) x V (carga contaminante) en kg, y concentraciones en kg/m3; "
     "equivale a (Cefl - Cent) x V / (Cmax - Cnat) en m3 si las concentraciones están en mg/L y V en m3. "
     "Se calcula por parámetro; el parámetro crítico (mayor valor) define la huella gris de cada "
     "proceso y periodo. pH y temperatura se registran pero no son cargas másicas. "
     "El volumen descargado NO es la huella gris: solo es un insumo del cálculo."),
    ("Calidad del dato",
     "Cada dato se clasifica como Medido, Estimado, Cero (valor 0 verificado) o No disponible (sin dato; se excluye "
     "del cálculo y se informa). Los datos no disponibles nunca se tratan como cero."),
    ("Factores",
     "Los factores se clasifican como Oficial (con fuente verificable) o Demostrativo (valores de referencia no "
     "oficiales incluidos solo para demostración). Los resultados con factores demostrativos NO deben reportarse "
     "como inventarios oficiales."),
]

# =============================================================================
# 2. UTILIDADES GENERALES
# =============================================================================
def fmt(x, d: int = 2, suffix: str = "") -> str:
    if x is None or pd.isna(x):
        return "—"
    return f"{x:,.{d}f}{suffix}"


def convert(value: float, u_from: str, u_to: str) -> float:
    """Convierte entre unidades de la misma dimensión. Lanza ValueError si no es posible."""
    if u_from not in UNITS:
        raise ValueError(f"unidad desconocida '{u_from}'")
    if u_to not in UNITS:
        raise ValueError(f"unidad desconocida '{u_to}'")
    d1, f1 = UNITS[u_from]
    d2, f2 = UNITS[u_to]
    if d1 != d2:
        raise ValueError(f"'{u_from}' ({d1}) no es convertible a '{u_to}' ({d2})")
    return value * f1 / f2


def compatible_units(unit: str):
    if unit not in UNITS:
        return list(UNITS)
    dim = UNITS[unit][0]
    return [u for u, (d, _) in UNITS.items() if d == dim]


def to_mgL(value: float, unit: str) -> float:
    if unit not in CONC_UNITS:
        raise ValueError(f"unidad de concentración desconocida '{unit}'")
    return value * CONC_UNITS[unit]


PERIOD_RE = re.compile(r"^\d{4}-(0[1-9]|1[0-2])$")


def period_from_date(d: date) -> str:
    return d.strftime("%Y-%m")


def next_id(df: pd.DataFrame, prefix: str, width: int = 4) -> str:
    nums = []
    for i in df["id"].astype(str):
        m = re.search(r"(\d+)$", i)
        if m:
            nums.append(int(m.group(1)))
    return f"{prefix}{(max(nums) + 1 if nums else 1):0{width}d}"


def empty_df(name: str) -> pd.DataFrame:
    return normalize(name, pd.DataFrame(columns=SCHEMAS[name]))


def normalize(name: str, df) -> pd.DataFrame:
    """Fuerza el esquema de una tabla: columnas, orden y tipos."""
    cols = SCHEMAS[name]
    num = NUM_COLS.get(name, [])
    ints = INT_COLS.get(name, [])
    d = pd.DataFrame(df).copy() if df is not None else pd.DataFrame()
    for c in cols:
        if c not in d.columns:
            d[c] = np.nan if c in num else ""
    d = d[cols].copy()
    for c in cols:
        if c in num:
            d[c] = pd.to_numeric(d[c], errors="coerce")
            if c in ints:
                d[c] = d[c].round().astype("Int64")
            else:
                d[c] = d[c].astype(float)
        else:
            d[c] = d[c].fillna("").astype(str)
    return d.reset_index(drop=True)


def flash(kind: str, msg: str):
    st.session_state["flash"] = (kind, msg)


def show_flash():
    f = st.session_state.pop("flash", None)
    if f:
        {"success": st.success, "error": st.error, "warning": st.warning, "info": st.info}[f[0]](f[1])


def show_df(df: pd.DataFrame, **kw):
    st.dataframe(df, width="stretch", hide_index=True, **kw)


def show_fig(fig):
    fig.update_layout(template="plotly_white", colorway=PALETTE, margin=dict(l=10, r=10, t=50, b=10))
    st.plotly_chart(fig, width="stretch")


def errors_box(errs):
    for e in errs:
        st.error(e)


# =============================================================================
# 3. DATOS DEMOSTRATIVOS (SINTÉTICOS)
# =============================================================================
DEMO_SRC = ("Valor de referencia DEMOSTRATIVO (no oficial). Sustituir por factor oficial vigente "
            "(p. ej., IPCC EFDB / autoridad nacional) antes de reportar.")


def demo_factors() -> pd.DataFrame:
    def f(i, nombre, cat, valor, unidad, region="Genérico", notas=""):
        return dict(id=i, nombre=nombre, categoria=cat, alcance=CAT_SCOPE[cat], valor=valor,
                    unidad_actividad=unidad, unidad_resultado="kg CO2e", tipo="Demostrativo", anio=2024,
                    region=region, fuente=DEMO_SRC, notas=notas)
    c1, c2 = FUEL_CATS
    rows = [
        f("FE-001", "Diésel - combustión estacionaria", c1, 2.68, "L"),
        f("FE-002", "GLP - combustión estacionaria", c1, 1.51, "L"),
        f("FE-003", "Gas natural - combustión estacionaria", c1, 2.0, "m3"),
        f("FE-004", "Gasolina - combustión móvil", c2, 2.31, "L"),
        f("FE-005", "Diésel - combustión móvil", c2, 2.68, "L"),
        f("FE-006", "Refrigerante R-410A (PCG)", "Emisiones fugitivas (refrigerantes)", 2088.0, "kg",
          notas="PCG 100 años (AR4). Actividad = kg fugados."),
        f("FE-007", "Refrigerante R-134a (PCG)", "Emisiones fugitivas (refrigerantes)", 1430.0, "kg",
          notas="PCG 100 años (AR4). Actividad = kg fugados."),
        f("FE-008", "Refrigerante R-404A (PCG)", "Emisiones fugitivas (refrigerantes)", 3922.0, "kg",
          notas="PCG 100 años (AR4). Actividad = kg fugados."),
        f("FE-010", "Electricidad red nacional (ubicación)", "Electricidad adquirida", 0.25, "kWh",
          region="Perú (referencial)"),
        f("FE-020", "Envase de vidrio", "3.1 Bienes y servicios comprados (materiales)", 0.85, "kg"),
        f("FE-021", "Cartón corrugado", "3.1 Bienes y servicios comprados (materiales)", 1.0, "kg"),
        f("FE-022", "Envase PET", "3.1 Bienes y servicios comprados (materiales)", 2.6, "kg"),
        f("FE-023", "Azúcar", "3.1 Bienes y servicios comprados (materiales)", 0.9, "kg"),
        f("FE-030", "Transporte terrestre de carga (aguas arriba)", "3.4 Transporte y distribución aguas arriba",
          0.11, "t·km"),
        f("FE-031", "Transporte terrestre de carga (aguas abajo)", "3.9 Transporte y distribución aguas abajo",
          0.11, "t·km"),
        f("FE-040", "Residuos orgánicos a relleno sanitario", "3.5 Residuos generados en las operaciones", 0.45, "kg"),
        f("FE-041", "Residuos no peligrosos mezclados a relleno", "3.5 Residuos generados en las operaciones",
          0.25, "kg"),
        f("FE-050", "Viaje de negocios en automóvil", "3.6 Viajes de negocios", 0.17, "pasajero·km"),
        f("FE-060", "Desplazamiento en bus", "3.7 Desplazamiento de trabajadores", 0.08, "pasajero·km"),
        f("FE-061", "Desplazamiento en automóvil", "3.7 Desplazamiento de trabajadores", 0.17, "pasajero·km"),
    ]
    return normalize("factores", pd.DataFrame(rows))


def demo_coef() -> pd.DataFrame:
    note = "Valor ILUSTRATIVO; no usar para reportar. Reemplazar con coeficientes WFN o fuente local verificable."
    rows = [
        dict(id="CA-001", nombre="Agua virtual - fruta fresca (insumo)", valor=1000.0, unidad_actividad="t",
             unidad_resultado="m3", tipo="Demostrativo", anio=2024, region="Genérico", fuente=DEMO_SRC, notas=note),
        dict(id="CA-002", nombre="Agua virtual - azúcar (insumo)", valor=1500.0, unidad_actividad="t",
             unidad_resultado="m3", tipo="Demostrativo", anio=2024, region="Genérico", fuente=DEMO_SRC, notas=note),
    ]
    return normalize("coef_agua", pd.DataFrame(rows))


def build_demo() -> dict:
    rng = np.random.default_rng(2025)
    empresa = dict(
        nombre="AlimentosAndinos Demo S.A.C. (EMPRESA FICTICIA)", ruc="00000000000",
        actividad="Procesamiento y conservación de frutas (conservas y néctares)", ciiu="1030",
        pais="Perú", region="Arequipa", ciudad="Arequipa", trabajadores=48, anio_base=2025,
        descripcion="Empresa ficticia con datos sintéticos para demostrar ECO PYME.", ficticia=True,
    )
    instal = pd.DataFrame([
        dict(id="IN-0001", nombre="Planta de procesamiento", tipo="Planta de producción", area_m2=1800.0,
             descripcion="Línea de lavado, cocción, envasado y CIP"),
        dict(id="IN-0002", nombre="Almacén refrigerado", tipo="Almacén", area_m2=350.0,
             descripcion="Cámara frigorífica de producto terminado"),
        dict(id="IN-0003", nombre="Oficinas administrativas", tipo="Oficina", area_m2=220.0, descripcion=""),
    ])
    procesos = pd.DataFrame([
        dict(id="PR-0001", nombre="Recepción y lavado", instalacion="Planta de procesamiento", descripcion=""),
        dict(id="PR-0002", nombre="Cocción y pasteurizado", instalacion="Planta de procesamiento", descripcion=""),
        dict(id="PR-0003", nombre="Envasado", instalacion="Planta de procesamiento", descripcion=""),
        dict(id="PR-0004", nombre="Cámara frigorífica", instalacion="Almacén refrigerado", descripcion=""),
        dict(id="PR-0005", nombre="Limpieza y sanitización (CIP)", instalacion="Planta de procesamiento",
             descripcion=""),
        dict(id="PR-0006", nombre="Administración", instalacion="Oficinas administrativas", descripcion=""),
    ])
    P = list(procesos["nombre"])
    months = [f"2025-{m:02d}" for m in range(1, 13)]
    act = []

    def add(per, proc, cat, desc, qty, unit, fid, cal):
        act.append(dict(periodo=per, proceso=proc, alcance=CAT_SCOPE[cat], categoria=cat, descripcion=desc,
                        cantidad=qty, unidad=unit, factor_id=fid, calidad=cal, observaciones="Dato sintético"))

    elec = {P[0]: 2500, P[1]: 4200, P[2]: 3600, P[3]: 6800, P[4]: 1200, P[5]: 900}
    for i, m in enumerate(months):
        s = 1 + 0.15 * math.sin(2 * math.pi * i / 12) + rng.normal(0, 0.04)
        add(m, P[1], FUEL_CATS[0], "Diésel caldero", round(1500 * s, 1), "L", "FE-001", "Medido")
        add(m, P[1], FUEL_CATS[0], "GLP marmitas", round(600 * s, 1), "L", "FE-002", "Medido")
        add(m, P[0], FUEL_CATS[1], "Diésel montacargas", round(220 * (1 + rng.normal(0, .05)), 1), "L", "FE-005",
            "Medido")
        add(m, P[5], FUEL_CATS[1], "Gasolina vehículo de reparto", round(150 * (1 + rng.normal(0, .08)), 1), "L",
            "FE-004", "Medido")
        leak = {2: 1.2, 8: 0.8}.get(i)
        add(m, P[3], "Emisiones fugitivas (refrigerantes)", "Recarga R-404A cámara",
            leak if leak else 0.0, "kg", "FE-008", "Estimado" if leak else "Cero")
        for p, kwh in elec.items():
            q = round(kwh * s, 0)
            if p == P[5] and m == "2025-08":
                add(m, p, "Electricidad adquirida", "Consumo eléctrico", np.nan, "kWh", "FE-010", "No disponible")
            else:
                add(m, p, "Electricidad adquirida", "Consumo eléctrico", q, "kWh", "FE-010", "Medido")
        c31 = CATEGORIES[3][0]
        add(m, TRANSVERSAL, c31, "Envases de vidrio", round(8 * s, 2), "t", "FE-020", "Estimado")
        add(m, TRANSVERSAL, c31, "Cartón corrugado", round(3 * s, 2), "t", "FE-021", "Estimado")
        add(m, TRANSVERSAL, c31, "Envases PET", round(0.8 * s, 2), "t", "FE-022", "Estimado")
        add(m, TRANSVERSAL, c31, "Azúcar", round(6 * s, 2), "t", "FE-023", "Estimado")
        add(m, TRANSVERSAL, CATEGORIES[3][1], "Transporte de fruta (45 t x 120 km)", round(5400 * s), "t·km",
            "FE-030", "Estimado")
        add(m, TRANSVERSAL, CATEGORIES[3][5], "Distribución de producto (30 t x 250 km)", round(7500 * s), "t·km",
            "FE-031", "Estimado")
        if m == "2025-03":
            add(m, TRANSVERSAL, CATEGORIES[3][2], "Residuos orgánicos", np.nan, "t", "FE-040", "No disponible")
        else:
            add(m, TRANSVERSAL, CATEGORIES[3][2], "Residuos orgánicos", round(3.2 * s, 2), "t", "FE-040", "Estimado")
        add(m, TRANSVERSAL, CATEGORIES[3][2], "Residuos no peligrosos mezclados", round(0.6 * s, 2), "t", "FE-041",
            "Estimado")
        add(m, TRANSVERSAL, CATEGORIES[3][3], "Viajes comerciales en auto", round(800 * (1 + rng.normal(0, .15))),
            "pasajero·km", "FE-050", "Estimado")
        add(m, TRANSVERSAL, CATEGORIES[3][4], "Traslado del personal en bus", 8900, "pasajero·km", "FE-060",
            "Estimado")
    actividades = pd.DataFrame(act)
    actividades.insert(0, "id", [f"AC-{i + 1:04d}" for i in range(len(actividades))])

    prof = {  # proceso: (E base m3/mes, fuente, fracción descarga, incorporado, evaporación/pérdidas)
        P[0]: (220, "Pozo", .80, .08, .10), P[1]: (120, "Pozo", .55, .12, .30),
        P[2]: (60, "Red pública", .70, .20, .08), P[3]: (15, "Red pública", .30, .0, .66),
        P[4]: (140, "Red pública", .88, .0, .09), P[5]: (12, "Red pública", .85, .0, .13),
    }
    agua, efl, ins = [], [], []
    base = {P[0]: (140, 90, 12), P[1]: (260, 150, 45), P[2]: (110, 60, 8), P[4]: (320, 180, 30)}
    cmax = {"DBO5": (15, 2), "DQO": (40, 5), "SST": (25, 5), "Aceites y grasas": (5, 0.5)}
    for i, m in enumerate(months):
        s = 1 + 0.15 * math.sin(2 * math.pi * i / 12) + rng.normal(0, 0.04)
        for p, (e0, src, fd, fp, fv) in prof.items():
            E = e0 * s * (1 + rng.normal(0, .03))
            D, Pr, V = E * fd * (1 + rng.normal(0, .02)), E * fp, E * fv * (1 + rng.normal(0, .03))
            for tf, fuente, v in [("Extracción", src, E), ("Descarga de efluente", "Alcantarillado", D),
                                  ("Incorporado al producto", "N/A", Pr), ("Evaporación y pérdidas", "N/A", V)]:
                if tf == "Incorporado al producto" and fp == 0:
                    agua.append(dict(periodo=m, proceso=p, tipo_flujo=tf, fuente=fuente, volumen=0.0, unidad="m3",
                                     calidad="Cero", observaciones="Dato sintético"))
                else:
                    agua.append(dict(periodo=m, proceso=p, tipo_flujo=tf, fuente=fuente, volumen=round(v, 1),
                                     unidad="m3", calidad="Medido" if tf != "Evaporación y pérdidas" else "Estimado",
                                     observaciones="Dato sintético"))
            if p == P[0]:
                agua.append(dict(periodo=m, proceso=p, tipo_flujo="Reutilización interna",
                                 fuente="Recirculación interna", volumen=round(18 * s, 1), unidad="m3",
                                 calidad="Estimado", observaciones="Dato sintético"))
            if p in base:
                dbo, sst, ag = base[p]
                vals = {"DBO5": dbo, "DQO": dbo * 2.1, "SST": sst, "Aceites y grasas": ag}
                efl.append(dict(periodo=m, proceso=p, parametro="pH", concentracion=round(6.8 + rng.normal(0, .3), 2),
                                unidad_conc="unid. pH", c_max=np.nan, c_nat=np.nan, c_ent=np.nan,
                                volumen=round(D, 1), unidad_vol="m3", calidad="Medido", observaciones="Dato sintético"))
                for par, v in vals.items():
                    efl.append(dict(periodo=m, proceso=p, parametro=par,
                                    concentracion=round(v * math.exp(rng.normal(0, .1)), 1), unidad_conc="mg/L",
                                    c_max=cmax[par][0], c_nat=cmax[par][1], c_ent=0.0, volumen=round(D, 1),
                                    unidad_vol="m3", calidad="Medido",
                                    observaciones="Dato sintético; Cmax/Cnat demostrativos"))
        ins.append(dict(periodo=m, proceso=TRANSVERSAL, coef_id="CA-001", cantidad=round(45 * s, 1), unidad="t",
                        calidad="Estimado", observaciones="Dato sintético"))
        ins.append(dict(periodo=m, proceso=TRANSVERSAL, coef_id="CA-002", cantidad=round(6 * s, 2), unidad="t",
                        calidad="Estimado", observaciones="Dato sintético"))
    agua = pd.DataFrame(agua); agua.insert(0, "id", [f"AG-{i + 1:04d}" for i in range(len(agua))])
    efl = pd.DataFrame(efl); efl.insert(0, "id", [f"EF-{i + 1:04d}" for i in range(len(efl))])
    ins = pd.DataFrame(ins); ins.insert(0, "id", [f"IA-{i + 1:04d}" for i in range(len(ins))])
    plan = pd.DataFrame([
        dict(id="PL-0001", medida="Cambio a luminarias LED y sensores de presencia",
             objetivo="Reducir 8 % el consumo eléctrico de planta", indicador="kWh/mes totales", meta=19000.0,
             valor_actual=21000.0, responsable="Jefe de mantenimiento", presupuesto=8500.0, moneda="PEN",
             fecha_inicio="2026-01-15", fecha_fin="2026-06-30", avance=40.0, estado="En ejecución", area="Energía"),
        dict(id="PL-0002", medida="Aislamiento de tuberías de vapor y mantenimiento del caldero",
             objetivo="Reducir 10 % el diésel del caldero", indicador="L diésel/mes", meta=1400.0,
             valor_actual=1560.0, responsable="Jefe de producción", presupuesto=12000.0, moneda="PEN",
             fecha_inicio="2026-02-01", fecha_fin="2026-08-31", avance=15.0, estado="En ejecución",
             area="Combustibles"),
        dict(id="PL-0003", medida="Recirculación de agua de enjuague en lavado",
             objetivo="Aumentar la reutilización interna de agua", indicador="m3 reutilizados/mes", meta=40.0,
             valor_actual=18.0, responsable="Jefe de calidad", presupuesto=6000.0, moneda="PEN",
             fecha_inicio="2026-03-01", fecha_fin="2026-09-30", avance=0.0, estado="Planificada", area="Agua"),
    ])
    return {
        "empresa": empresa, "instalaciones": normalize("instalaciones", instal),
        "procesos": normalize("procesos", procesos), "actividades": normalize("actividades", actividades),
        "factores": demo_factors(), "agua": normalize("agua", agua), "efluentes": normalize("efluentes", efl),
        "insumos_agua": normalize("insumos_agua", ins), "coef_agua": demo_coef(),
        "plan": normalize("plan", plan), "escenarios": [],
    }


def build_empty() -> dict:
    d = {k: empty_df(k) for k in SCHEMAS}
    d["empresa"] = dict(nombre="", ruc="", actividad="", ciiu="", pais="", region="", ciudad="", trabajadores=0,
                        anio_base=date.today().year, descripcion="", ficticia=False)
    d["factores"] = demo_factors()
    d["coef_agua"] = demo_coef()
    d["escenarios"] = []
    return d


# =============================================================================
# 4. MOTOR DE CÁLCULO
# =============================================================================
CARBON_COLS = ["id", "periodo", "proceso", "alcance", "categoria", "descripcion", "calidad", "cantidad", "unidad",
               "factor_id", "factor_nombre", "factor_valor", "factor_unidad", "factor_tipo", "factor_anio",
               "factor_fuente", "cantidad_conv", "emisiones_kg", "emisiones_t", "estado"]


def compute_carbon(act: pd.DataFrame, fac: pd.DataFrame) -> pd.DataFrame:
    """Emisiones = Actividad x Factor, con conversión de unidades y trazabilidad."""
    fmap = {r["id"]: r for r in fac.to_dict("records")}
    rows = []
    for r in act.to_dict("records"):
        f = fmap.get(r["factor_id"])
        out = dict(id=r["id"], periodo=r["periodo"], proceso=r["proceso"], alcance=r["alcance"],
                   categoria=r["categoria"], descripcion=r["descripcion"], calidad=r["calidad"],
                   cantidad=r["cantidad"], unidad=r["unidad"], factor_id=r["factor_id"], factor_nombre=None,
                   factor_valor=np.nan, factor_unidad=None, factor_tipo=None, factor_anio=None, factor_fuente=None,
                   cantidad_conv=np.nan, emisiones_kg=np.nan, estado="OK")
        if f is None:
            out["estado"] = "Factor no encontrado"
        else:
            out.update(factor_nombre=f["nombre"], factor_valor=f["valor"], factor_unidad=f"kg CO2e/{f['unidad_actividad']}",
                       factor_tipo=f["tipo"], factor_anio=f["anio"], factor_fuente=f["fuente"])
            q = r["cantidad"]
            if r["calidad"] == "No disponible" or pd.isna(q):
                out["estado"] = "Sin dato (excluido)"
            elif pd.isna(f["valor"]):
                out["estado"] = "Factor sin valor"
            else:
                try:
                    qc = convert(float(q), r["unidad"], f["unidad_actividad"])
                    out["cantidad_conv"] = qc
                    out["emisiones_kg"] = qc * float(f["valor"])
                except ValueError as e:
                    out["estado"] = f"Error de unidad: {e}"
        rows.append(out)
    df = pd.DataFrame(rows, columns=CARBON_COLS)
    df["emisiones_t"] = df["emisiones_kg"] / 1000.0
    df["alcance_txt"] = "Alcance " + df["alcance"].astype(str)
    return df


def compute_flows(agua: pd.DataFrame) -> pd.DataFrame:
    df = agua.copy()
    vols, est = [], []
    for r in df.to_dict("records"):
        if r["calidad"] == "No disponible" or pd.isna(r["volumen"]):
            vols.append(np.nan); est.append("Sin dato (excluido)")
        else:
            try:
                vols.append(convert(float(r["volumen"]), r["unidad"], "m3")); est.append("OK")
            except ValueError as e:
                vols.append(np.nan); est.append(f"Error de unidad: {e}")
    df["vol_m3"] = pd.Series(vols, index=df.index, dtype=float)
    df["estado"] = pd.Series(est, index=df.index, dtype=object)
    return df


BAL_COLS = ["grupo", "extraccion", "reutilizacion", "descarga", "incorporado", "evaporacion", "almacenamiento",
            "consumo_neto", "huella_azul", "residuo", "residuo_pct"]


def water_balance(flows: pd.DataFrame, by: str | None = None) -> pd.DataFrame:
    """Balance hídrico. Extracción = Descarga + Incorporado + Evaporación/pérdidas + ΔAlmacenamiento + residuo.
    La reutilización interna NO entra en el balance de entradas externas (evita doble conteo)."""
    ok = flows[flows["estado"] == "OK"].copy()
    if ok.empty:
        return pd.DataFrame(columns=BAL_COLS)
    if by is None:
        ok["_g"] = "Total"; by = "_g"
    pv = ok.pivot_table(index=by, columns="tipo_flujo", values="vol_m3", aggfunc="sum", fill_value=0.0)
    for f in FLOWS:
        if f not in pv.columns:
            pv[f] = 0.0
    pv = pv[FLOWS]
    out = pd.DataFrame({
        "grupo": pv.index, "extraccion": pv["Extracción"].values, "reutilizacion": pv["Reutilización interna"].values,
        "descarga": pv["Descarga de efluente"].values, "incorporado": pv["Incorporado al producto"].values,
        "evaporacion": pv["Evaporación y pérdidas"].values, "almacenamiento": pv["Cambio de almacenamiento"].values,
    })
    out["consumo_neto"] = out["extraccion"] - out["descarga"]
    out["huella_azul"] = out["incorporado"] + out["evaporacion"]
    out["residuo"] = out["extraccion"] - out["descarga"] - out["incorporado"] - out["evaporacion"] - out["almacenamiento"]
    out["residuo_pct"] = np.where(out["extraccion"] > 0, out["residuo"] / out["extraccion"].replace(0, np.nan) * 100, np.nan)
    return out[BAL_COLS]


GREY_COLS = ["id", "periodo", "proceso", "parametro", "calidad", "c_ef_mgL", "c_ent_mgL", "c_max_mgL", "c_nat_mgL",
             "vol_m3", "carga_kg", "hh_gris_m3", "estado"]


def grey_footprint(c_ef: float, c_ent: float, v_m3: float, c_max: float, c_nat: float):
    """HH gris = L/(Cmax-Cnat);  L = (Cef - Cent)·V.  Concentraciones en mg/L, V en m3.
    Devuelve (L en kg, HH gris en m3)."""
    if c_max <= c_nat:
        raise ValueError("Cmax debe ser mayor que Cnat")
    load_kg = max(c_ef - c_ent, 0.0) * v_m3 / 1000.0            # mg/L x m3 = g  -> kg
    hh = load_kg / ((c_max - c_nat) / 1000.0)                    # kg / (kg/m3) = m3
    return load_kg, hh


def compute_grey(efl: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for r in efl.to_dict("records"):
        o = dict(id=r["id"], periodo=r["periodo"], proceso=r["proceso"], parametro=r["parametro"],
                 calidad=r["calidad"], c_ef_mgL=np.nan, c_ent_mgL=np.nan, c_max_mgL=np.nan, c_nat_mgL=np.nan,
                 vol_m3=np.nan, carga_kg=np.nan, hh_gris_m3=np.nan, estado="OK")
        if r["parametro"] in SPECIAL_PARAMS:
            o["estado"] = "No aplica (no es carga másica)"
        elif r["calidad"] == "No disponible" or pd.isna(r["concentracion"]):
            o["estado"] = "Sin dato (excluido)"
        else:
            try:
                if pd.isna(r["volumen"]):
                    raise ValueError("falta volumen descargado")
                if pd.isna(r["c_max"]) or pd.isna(r["c_nat"]):
                    raise ValueError("faltan Cmax o Cnat")
                v = convert(float(r["volumen"]), r["unidad_vol"], "m3")
                ce = to_mgL(float(r["concentracion"]), r["unidad_conc"])
                cm = to_mgL(float(r["c_max"]), r["unidad_conc"])
                cn = to_mgL(float(r["c_nat"]), r["unidad_conc"])
                ci = to_mgL(0.0 if pd.isna(r["c_ent"]) else float(r["c_ent"]), r["unidad_conc"])
                if min(ce, ci, cn, v) < 0:
                    raise ValueError("valores negativos")
                load, hh = grey_footprint(ce, ci, v, cm, cn)
                o.update(c_ef_mgL=ce, c_ent_mgL=ci, c_max_mgL=cm, c_nat_mgL=cn, vol_m3=v, carga_kg=load,
                         hh_gris_m3=hh)
            except ValueError as e:
                o["estado"] = f"Error: {e}"
        rows.append(o)
    return pd.DataFrame(rows, columns=GREY_COLS)


def critical_grey(grey: pd.DataFrame) -> pd.DataFrame:
    """Parámetro crítico (máx. HH gris) por periodo y proceso (WFN)."""
    ok = grey[grey["estado"] == "OK"]
    if ok.empty:
        return pd.DataFrame(columns=GREY_COLS)
    idx = ok.groupby(["periodo", "proceso"])["hh_gris_m3"].idxmax()
    return ok.loc[idx].reset_index(drop=True)


def compute_indirect(ins: pd.DataFrame, coef: pd.DataFrame) -> pd.DataFrame:
    cmap = {r["id"]: r for r in coef.to_dict("records")}
    rows = []
    for r in ins.to_dict("records"):
        c = cmap.get(r["coef_id"])
        o = dict(id=r["id"], periodo=r["periodo"], proceso=r["proceso"], coef_id=r["coef_id"],
                 coef_nombre=None, coef_valor=np.nan, coef_unidad=None, coef_tipo=None, cantidad=r["cantidad"],
                 unidad=r["unidad"], calidad=r["calidad"], agua_virtual_m3=np.nan, estado="OK")
        if c is None:
            o["estado"] = "Coeficiente no encontrado"
        else:
            o.update(coef_nombre=c["nombre"], coef_valor=c["valor"], coef_unidad=f"m3/{c['unidad_actividad']}",
                     coef_tipo=c["tipo"])
            if r["calidad"] == "No disponible" or pd.isna(r["cantidad"]):
                o["estado"] = "Sin dato (excluido)"
            else:
                try:
                    o["agua_virtual_m3"] = convert(float(r["cantidad"]), r["unidad"], c["unidad_actividad"]) * float(c["valor"])
                except ValueError as e:
                    o["estado"] = f"Error de unidad: {e}"
        rows.append(o)
    return pd.DataFrame(rows, columns=["id", "periodo", "proceso", "coef_id", "coef_nombre", "coef_valor",
                                       "coef_unidad", "coef_tipo", "cantidad", "unidad", "calidad",
                                       "agua_virtual_m3", "estado"])


def compute_base(db: dict) -> dict:
    flows = compute_flows(db["agua"])
    return {"carbon": compute_carbon(db["actividades"], db["factores"]), "flows": flows,
            "grey": compute_grey(db["efluentes"]), "indirect": compute_indirect(db["insumos_agua"], db["coef_agua"])}


def summarize(base: dict, p0=None, p1=None, procs=None, scopes=None) -> dict:
    def flt(df):
        d = df
        if p0:
            d = d[d["periodo"] >= p0]
        if p1:
            d = d[d["periodo"] <= p1]
        if procs is not None:
            d = d[d["proceso"].isin(procs)]
        return d
    c = flt(base["carbon"])
    if scopes:
        c = c[c["alcance"].isin(scopes)]
    flows = flt(base["flows"])
    grey = flt(base["grey"])
    return {"carbon": c, "flows": flows, "bal_total": water_balance(flows),
            "bal_proc": water_balance(flows, "proceso"), "bal_period": water_balance(flows, "periodo"),
            "grey": grey, "grey_crit": critical_grey(grey), "indirect": flt(base["indirect"])}


def kpis(S: dict, trabajadores) -> dict:
    c = S["carbon"]; ok = c[c["emisiones_kg"].notna()]
    tot = ok["emisiones_t"].sum()
    k = {"total_t": tot, **{f"s{s}_t": ok.loc[ok["alcance"] == s, "emisiones_t"].sum() for s in (1, 2, 3)}}
    k["por_trabajador"] = tot / trabajadores if trabajadores and trabajadores > 0 else np.nan
    bt = S["bal_total"]
    if len(bt):
        b = bt.iloc[0]
        k.update(E=b["extraccion"], D=b["descarga"], neto=b["consumo_neto"], azul=b["huella_azul"],
                 residuo_pct=b["residuo_pct"], reuso=b["reutilizacion"])
    else:
        k.update(E=np.nan, D=np.nan, neto=np.nan, azul=np.nan, residuo_pct=np.nan, reuso=np.nan)
    gc = S["grey_crit"]
    k["gris"] = gc["hh_gris_m3"].sum() if len(gc) else np.nan
    k["indirecta"] = S["indirect"]["agua_virtual_m3"].sum() if S["indirect"]["agua_virtual_m3"].notna().any() else np.nan
    k["demo_pct"] = (ok.loc[ok["factor_tipo"] == "Demostrativo", "emisiones_kg"].sum() / ok["emisiones_kg"].sum() * 100
                     if ok["emisiones_kg"].sum() > 0 else np.nan)
    return k


# ---------------------------------------------------------------- estadística
def describe_series(s) -> dict:
    s = pd.Series(s, dtype=float).dropna()
    n = len(s)
    if n == 0:
        return dict(n=0, media=np.nan, mediana=np.nan, minimo=np.nan, maximo=np.nan, varianza=np.nan,
                    desv_est=np.nan, cv_pct=np.nan)
    mean = s.mean()
    var = s.var(ddof=1) if n > 1 else np.nan
    sd = s.std(ddof=1) if n > 1 else np.nan
    cv = sd / mean * 100 if n > 1 and mean != 0 else np.nan
    return dict(n=n, media=mean, mediana=s.median(), minimo=s.min(), maximo=s.max(), varianza=var,
                desv_est=sd, cv_pct=cv)


def monthly_series(S: dict, variable: str, group: str) -> pd.DataFrame:
    """Serie mensual (periodo, grupo, valor). Un mes sin registros queda ausente (no se asume cero)."""
    if variable.startswith("Emisiones"):
        c = S["carbon"]; c = c[c["emisiones_kg"].notna()].copy()
        gcol = {"Total": None, "Alcance": "alcance_txt", "Proceso": "proceso", "Categoría": "categoria"}[group]
        val = "emisiones_t"
    else:
        gcol = {"Total": None, "Proceso": "proceso"}.get(group)
        fl = S["flows"]; fl = fl[fl["estado"] == "OK"]
        if variable.startswith("Huella gris"):
            c = S["grey_crit"].copy(); val = "hh_gris_m3"
        else:
            tipos = {"Extracción de agua (m3)": ["Extracción"], "Descarga de efluente (m3)": ["Descarga de efluente"],
                     "Huella azul (m3)": ["Incorporado al producto", "Evaporación y pérdidas"]}[variable]
            c = fl[fl["tipo_flujo"].isin(tipos)].copy(); val = "vol_m3"
    if c.empty:
        return pd.DataFrame(columns=["periodo", "grupo", "valor"])
    c["_g"] = "Total" if gcol is None else c[gcol].astype(str)
    out = c.groupby(["periodo", "_g"])[val].sum(min_count=1).reset_index()
    out.columns = ["periodo", "grupo", "valor"]
    return out


STAT_VARIABLES = ["Emisiones GEI (t CO2e)", "Extracción de agua (m3)", "Descarga de efluente (m3)",
                  "Huella azul (m3)", "Huella gris (m3)"]


def stats_table(S: dict, variable: str, group: str) -> pd.DataFrame:
    ms = monthly_series(S, variable, group)
    rows = []
    for g, sub in ms.groupby("grupo"):
        rows.append({"grupo": g, **describe_series(sub["valor"])})
    return pd.DataFrame(rows, columns=["grupo", "n", "media", "mediana", "minimo", "maximo", "varianza",
                                       "desv_est", "cv_pct"])


# ---------------------------------------------------------------- simulador
def simulate(carbon: pd.DataFrame, fac: pd.DataFrame, bal: dict, grey_total: float, p: dict) -> dict:
    """Calcula un escenario sobre COPIAS de los resultados (no modifica los datos reales)."""
    c = carbon[carbon["emisiones_kg"].notna()].copy()
    c["sim_kg"] = c["emisiones_kg"]
    fmap = {r["id"]: r for r in fac.to_dict("records")}
    m_el = c["categoria"] == "Electricidad adquirida"
    c.loc[m_el, "sim_kg"] = c.loc[m_el, "sim_kg"] * (1 - p["red_elec"] / 100)
    m_ref = c["categoria"] == "Emisiones fugitivas (refrigerantes)"
    c.loc[m_ref, "sim_kg"] = c.loc[m_ref, "sim_kg"] * (1 - p["red_ref"] / 100)
    if p.get("fuel_from") and p.get("fuel_to") and p["pct_sub"] > 0:
        ff, ft = fmap[p["fuel_from"]], fmap[p["fuel_to"]]
        for idx in c.index[c["factor_id"] == p["fuel_from"]]:
            q_to = convert(c.at[idx, "cantidad_conv"], ff["unidad_actividad"], ft["unidad_actividad"]) * p["equiv"]
            keep = c.at[idx, "emisiones_kg"] * (1 - p["pct_sub"] / 100)
            new = q_to * (p["pct_sub"] / 100) * float(ft["valor"])
            c.at[idx, "sim_kg"] = keep + new
    m_f = c["categoria"].isin(FUEL_CATS)
    c.loc[m_f, "sim_kg"] = c.loc[m_f, "sim_kg"] * (1 - p["red_comb"] / 100)
    base_t, sim_t = c["emisiones_kg"].sum() / 1000, c["sim_kg"].sum() / 1000
    by_scope = c.groupby("alcance")[["emisiones_kg", "sim_kg"]].sum() / 1000

    E, D, azul = bal["extraccion"], bal["descarga"], bal["huella_azul"]
    ef, re_, cr = p["ef_agua"] / 100, p["reuso"] / 100, p["red_carga"] / 100
    E1, azul1, D1 = E * (1 - ef), azul * (1 - ef), D * (1 - ef)
    reuse_vol = E1 * re_
    E2, D2 = E1 - reuse_vol, max(D1 - reuse_vol, 0.0)
    grey2 = grey_total * ((D2 / D) if D > 0 else 1.0) * (1 - cr) if not pd.isna(grey_total) else np.nan
    return dict(base_t=base_t, sim_t=sim_t, by_scope=by_scope, E0=E, E1=E2, D0=D, D1=D2, azul0=azul, azul1=azul1,
                gris0=grey_total, gris1=grey2)


# ---------------------------------------------------------------- validaciones
def find_duplicates(df: pd.DataFrame, keys) -> pd.DataFrame:
    if df.empty:
        return df
    k = df[keys].astype(str).apply(lambda s: s.str.strip().str.lower())
    return df[k.duplicated(keep=False).values]


def validate_activity(periodo, proceso, categoria, descripcion, cantidad, unidad, factor, calidad, existing):
    errs = []
    if not PERIOD_RE.match(periodo or ""):
        errs.append("El periodo debe tener formato AAAA-MM.")
    if not proceso:
        errs.append("Seleccione un proceso (o 'Transversal').")
    if not descripcion.strip():
        errs.append("Ingrese una descripción de la actividad.")
    if factor is None:
        errs.append("Seleccione un factor de emisión.")
    elif pd.isna(factor["valor"]):
        errs.append("El factor seleccionado no tiene valor.")
    if calidad == "No disponible":
        pass
    else:
        if cantidad is None or pd.isna(cantidad) or cantidad < 0:
            errs.append("La cantidad debe ser un número ≥ 0.")
        elif calidad == "Cero" and cantidad != 0:
            errs.append("Calidad 'Cero' exige cantidad = 0.")
        elif calidad in ("Medido", "Estimado") and cantidad == 0:
            errs.append("Cantidad 0: use la calidad 'Cero' (o 'No disponible' si se desconoce el dato).")
    if factor is not None:
        try:
            convert(1.0, unidad, factor["unidad_actividad"])
        except ValueError as e:
            errs.append(f"Unidad incompatible con el factor: {e}.")
    if descripcion.strip() and factor is not None and not existing.empty:
        dup = existing[(existing["periodo"] == periodo) & (existing["proceso"] == proceso)
                       & (existing["categoria"] == categoria)
                       & (existing["descripcion"].str.strip().str.lower() == descripcion.strip().lower())
                       & (existing["factor_id"] == factor["id"])]
        if len(dup):
            errs.append(f"Registro duplicado (ya existe {dup.iloc[0]['id']} con el mismo periodo, proceso, "
                        "categoría, descripción y factor).")
    return errs


def usage_of_process(db: dict, name: str) -> int:
    return sum(int((db[t]["proceso"] == name).sum()) for t in ("actividades", "agua", "efluentes", "insumos_agua"))


# ---------------------------------------------------------------- calidad de datos
def quality_report(db: dict, base: dict) -> list:
    """Devuelve lista de (nivel, texto, dataframe|None)."""
    out = []
    keys = {"actividades": ["periodo", "proceso", "categoria", "descripcion", "factor_id"],
            "agua": ["periodo", "proceso", "tipo_flujo", "fuente"],
            "efluentes": ["periodo", "proceso", "parametro"],
            "insumos_agua": ["periodo", "proceso", "coef_id"],
            "factores": ["nombre", "unidad_actividad", "region", "anio"]}
    for t, k in keys.items():
        d = find_duplicates(db[t], k)
        out.append(("error", f"{t}: {len(d)} registros duplicados.", d) if len(d) else ("ok", f"{t}: sin duplicados.", None))
    c = base["carbon"]
    for estado, msg in [("Factor no encontrado", "actividades con factor inexistente"),
                        ("Error de unidad", "actividades con unidad incompatible con su factor"),
                        ("Sin dato", "actividades 'No disponible' (excluidas del total)")]:
        d = c[c["estado"].str.startswith(estado)]
        if len(d):
            out.append(("error" if estado != "Sin dato" else "warning", f"{len(d)} {msg}.",
                        d[["id", "periodo", "proceso", "descripcion", "estado"]]))
    a = db["actividades"]
    bad = a[((a["calidad"] == "Cero") & (a["cantidad"].fillna(-1) != 0))
            | (a["calidad"].isin(["Medido", "Estimado"]) & (a["cantidad"].isna() | (a["cantidad"] <= 0)))]
    if len(bad):
        out.append(("error", f"{len(bad)} actividades con calidad inconsistente con la cantidad.", bad))
    miss = a[(a["periodo"].str.match(PERIOD_RE) == False) | (a["proceso"] == "") | (a["factor_id"] == "")]  # noqa: E712
    if len(miss):
        out.append(("error", f"{len(miss)} actividades con campos obligatorios vacíos.", miss))
    if not a.empty:
        per = sorted(p for p in a["periodo"].unique() if PERIOD_RE.match(p))
        if per:
            full = pd.period_range(per[0], per[-1], freq="M").strftime("%Y-%m").tolist()
            gaps = []
            for (pr, cat, de), sub in a.groupby(["proceso", "categoria", "descripcion"]):
                faltan = [m for m in full if m not in set(sub["periodo"])]
                if faltan:
                    gaps.append(dict(proceso=pr, categoria=cat, descripcion=de, meses_sin_registro=", ".join(faltan)))
            if gaps:
                out.append(("warning", f"{len(gaps)} series de actividad con meses sin registro "
                                       f"(entre {per[0]} y {per[-1]}).", pd.DataFrame(gaps)))
    ok = c[c["emisiones_kg"].notna()]
    if len(ok) and (ok["factor_tipo"] == "Demostrativo").any():
        pct = ok.loc[ok["factor_tipo"] == "Demostrativo", "emisiones_kg"].sum() / ok["emisiones_kg"].sum() * 100
        out.append(("warning", f"{pct:.1f} % de las emisiones calculadas usa factores DEMOSTRATIVOS: "
                               "reemplácelos por factores oficiales antes de reportar.", None))
    fl = base["flows"]
    d = fl[fl["estado"].str.startswith("Error")]
    if len(d):
        out.append(("error", f"{len(d)} flujos de agua con unidad inválida.", d))
    sd = fl[fl["estado"].str.startswith("Sin dato")]
    if len(sd):
        out.append(("warning", f"{len(sd)} flujos de agua sin dato (excluidos).", sd))
    re_bad = db["agua"][(db["agua"]["tipo_flujo"] == "Extracción")
                        & db["agua"]["fuente"].str.lower().str.contains("reutiliz|recircul", regex=True)]
    if len(re_bad):
        out.append(("error", "Agua reutilizada registrada como extracción (doble conteo).", re_bad))
    bp = water_balance(fl, "proceso")
    if len(bp):
        bad = bp[bp["residuo_pct"].abs() > 10]
        if len(bad):
            out.append(("warning", "Procesos con residuo del balance hídrico > 10 % de la extracción.", bad))
        neg = bp[bp["residuo"] < -1e-9]
        if len(neg):
            out.append(("error", "Procesos con salidas mayores que la extracción (residuo negativo): revise datos.", neg))
    g = base["grey"]
    d = g[g["estado"].str.startswith("Error")]
    if len(d):
        out.append(("error", f"{len(d)} registros de efluentes con error de cálculo (Cmax ≤ Cnat, unidades, faltantes).", d))
    # coherencia entre volumen de efluente y descarga registrada
    ev = db["efluentes"].copy()
    if len(ev) and len(fl):
        ev["v_m3"] = [convert(v, u, "m3") if (pd.notna(v) and u in UNITS) else np.nan
                      for v, u in zip(ev["volumen"], ev["unidad_vol"])]
        ev = ev.groupby(["periodo", "proceso"])["v_m3"].max().reset_index()
        dc = fl[(fl["tipo_flujo"] == "Descarga de efluente") & (fl["estado"] == "OK")]
        dc = dc.groupby(["periodo", "proceso"])["vol_m3"].sum().reset_index()
        mg = ev.merge(dc, on=["periodo", "proceso"], how="left")
        mg["dif_pct"] = (mg["v_m3"] - mg["vol_m3"]) / mg["vol_m3"].replace(0, np.nan) * 100
        bad = mg[(mg["vol_m3"].isna()) | (mg["dif_pct"].abs() > 10)]
        if len(bad):
            out.append(("warning", "Volumen de efluente caracterizado difiere (>10 %) de la descarga del balance o no existe descarga.", bad))
    return out


# ---------------------------------------------------------------- conclusiones
def build_conclusions(db: dict, S: dict) -> list:
    k = kpis(S, db["empresa"].get("trabajadores", 0))
    out = []
    c = S["carbon"]; ok = c[c["emisiones_kg"].notna()]
    if ok.empty:
        out.append("No hay emisiones calculadas con los datos disponibles.")
    else:
        out.append(f"Las emisiones totales calculadas son {fmt(k['total_t'])} t CO2e "
                   f"(Alcance 1: {fmt(k['s1_t'])}; Alcance 2: {fmt(k['s2_t'])}; Alcance 3: {fmt(k['s3_t'])}).")
        bycat = ok.groupby("categoria")["emisiones_t"].sum().sort_values(ascending=False)
        out.append(f"La categoría con mayor aporte es '{bycat.index[0]}' con {fmt(bycat.iloc[0])} t CO2e "
                   f"({bycat.iloc[0] / k['total_t'] * 100:.1f} % del total).")
        if not np.isnan(k["demo_pct"]) and k["demo_pct"] > 0:
            out.append(f"{k['demo_pct']:.1f} % de las emisiones se calculó con factores demostrativos: el resultado es "
                       "ilustrativo y no debe reportarse como inventario oficial hasta sustituirlos por factores oficiales.")
        nd = int((c["estado"].str.startswith("Sin dato")).sum())
        if nd:
            out.append(f"{nd} registros de actividad sin dato fueron excluidos (no se asumieron como cero); "
                       "los totales pueden estar subestimados.")
        est = ok.groupby("calidad")["emisiones_kg"].sum()
        if "Estimado" in est and est.sum() > 0:
            out.append(f"{est['Estimado'] / est.sum() * 100:.1f} % de las emisiones proviene de datos estimados.")
    if not np.isnan(k["E"]):
        out.append(f"Extracción de agua: {fmt(k['E'])} m3; descarga: {fmt(k['D'])} m3; consumo neto: {fmt(k['neto'])} m3; "
                   f"huella azul: {fmt(k['azul'])} m3. El residuo del balance es {fmt(k['residuo_pct'], 1)} % de la extracción.")
        if not np.isnan(k["reuso"]) and k["reuso"] > 0:
            out.append(f"Se reutilizaron internamente {fmt(k['reuso'])} m3, no sumados a la extracción.")
    if not np.isnan(k["gris"]):
        out.append(f"Huella gris (parámetro crítico por proceso y periodo): {fmt(k['gris'])} m3"
                   + (f", equivalente a {k['gris'] / k['E']:.1f} veces la extracción." if k["E"] and k["E"] > 0 else "."))
    pl = db["plan"]
    if len(pl):
        out.append(f"El plan de mejora contiene {len(pl)} medidas, con avance promedio de {pl['avance'].mean():.0f} % "
                   f"y presupuesto total registrado de {fmt(pl['presupuesto'].sum(), 0)} (según la moneda de cada medida).")
    return out


# =============================================================================
# 5. INFORMES (Excel y PDF)
# =============================================================================
def pdf_txt(v) -> str:
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return ""
    if isinstance(v, (float, np.floating)):
        return f"{v:,.2f}"
    return str(v).replace("₂", "2").replace("−", "-").replace("≥", ">=").replace("≤", "<=")


def report_tables(db: dict, base: dict, S: dict) -> dict:
    c = S["carbon"]; ok = c[c["emisiones_kg"].notna()]
    by_scope = ok.groupby("alcance_txt")["emisiones_t"].sum().reset_index().rename(columns={"alcance_txt": "Alcance", "emisiones_t": "t CO2e"})
    by_cat = ok.groupby(["alcance", "categoria"])["emisiones_t"].sum().reset_index().rename(columns={"emisiones_t": "t CO2e"})
    used = db["factores"][db["factores"]["id"].isin(c["factor_id"].unique())]
    st_rows = []
    for v in STAT_VARIABLES:
        t = stats_table(S, v, "Total")
        if len(t):
            t.insert(0, "variable", v); st_rows.append(t)
    stats = pd.concat(st_rows, ignore_index=True) if st_rows else pd.DataFrame()
    return dict(by_scope=by_scope, by_cat=by_cat, used_factors=used, stats=stats)


def build_excel(db: dict, base: dict, S: dict) -> bytes:
    from openpyxl.chart import BarChart, Reference
    from openpyxl.styles import Font, PatternFill
    T = report_tables(db, base, S)
    k = kpis(S, db["empresa"].get("trabajadores", 0))
    emp = pd.DataFrame([{"campo": a, "valor": str(b)} for a, b in db["empresa"].items()])
    meth = pd.DataFrame(METHODOLOGY, columns=["tema", "descripcion"])
    resumen = pd.DataFrame([
        ("Emisiones totales (t CO2e)", k["total_t"]), ("Alcance 1 (t CO2e)", k["s1_t"]),
        ("Alcance 2 (t CO2e)", k["s2_t"]), ("Alcance 3 (t CO2e)", k["s3_t"]),
        ("Extracción de agua (m3)", k["E"]), ("Descarga de efluente (m3)", k["D"]),
        ("Consumo neto (m3)", k["neto"]), ("Huella azul (m3)", k["azul"]), ("Huella gris (m3)", k["gris"]),
        ("Residuo del balance (% de extracción)", k["residuo_pct"]),
        ("Agua virtual de insumos (m3, ilustrativa)", k["indirecta"]),
    ], columns=["indicador", "valor"])
    concl = pd.DataFrame({"conclusion": build_conclusions(db, S)})
    sheets = {
        "Empresa": emp, "Metodologia": meth, "Factores_usados": T["used_factors"],
        "Factores_biblioteca": db["factores"], "Coef_hidricos": db["coef_agua"],
        "Resumen": resumen, "Carbono_por_alcance": T["by_scope"], "Carbono_por_categoria": T["by_cat"],
        "Carbono_trazabilidad": S["carbon"].drop(columns=["alcance_txt"], errors="ignore"),
        "Agua_flujos": S["flows"], "Balance_hidrico": S["bal_total"], "Balance_por_proceso": S["bal_proc"],
        "HH_gris_detalle": S["grey"], "HH_gris_critica": S["grey_crit"], "Agua_virtual_insumos": S["indirect"],
        "Estadistica": T["stats"], "Plan_mejora": db["plan"], "Conclusiones": concl,
    }
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for name, df in sheets.items():
            (df if len(df.columns) else pd.DataFrame({"sin_datos": []})).to_excel(w, sheet_name=name[:31], index=False)
        for ws in w.book.worksheets:
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="2E7D5B")
            for col in ws.columns:
                width = max((len(str(c.value)) if c.value is not None else 0) for c in list(col)[:200])
                ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 10), 60)
        for sheet, ncol, title in [("Carbono_por_alcance", 2, "Emisiones por alcance (t CO2e)"),
                                   ("Carbono_por_categoria", 3, "Emisiones por categoría (t CO2e)")]:
            ws = w.book[sheet]
            if ws.max_row >= 2:
                ch = BarChart(); ch.title = title; ch.y_axis.title = "t CO2e"
                ch.add_data(Reference(ws, min_col=ncol, min_row=1, max_row=ws.max_row), titles_from_data=True)
                ch.set_categories(Reference(ws, min_col=ncol - 1, min_row=2, max_row=ws.max_row))
                ch.height, ch.width = 9, 20
                ws.add_chart(ch, f"{'E' if ncol == 2 else 'F'}2")
        ws = w.book["Balance_hidrico"]
        if ws.max_row >= 2 and ws.max_column >= 8:
            ch = BarChart(); ch.title = "Balance hídrico (m3)"
            for col in (2, 4, 5, 6, 10):
                ch.add_data(Reference(ws, min_col=col, min_row=1, max_row=ws.max_row), titles_from_data=True)
            ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=ws.max_row))
            ch.height, ch.width = 9, 20
            ws.add_chart(ch, "N2")
    return buf.getvalue()


def build_pdf(db: dict, base: dict, S: dict) -> bytes:
    from reportlab.graphics.charts.barcharts import VerticalBarChart
    from reportlab.graphics.shapes import Drawing, String
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    green = colors.HexColor("#2E7D5B")
    ss = getSampleStyleSheet()
    H1 = ParagraphStyle("H1", parent=ss["Heading1"], textColor=green, fontSize=16)
    H2 = ParagraphStyle("H2", parent=ss["Heading2"], textColor=colors.HexColor("#14506b"), fontSize=12)
    B = ParagraphStyle("B", parent=ss["BodyText"], fontSize=9, leading=12)
    CELL = ParagraphStyle("C", parent=ss["BodyText"], fontSize=7, leading=8.5)
    W = A4[0] - 4 * cm

    def table(df, widths=None, max_rows=45):
        if df is None or df.empty:
            return Paragraph("Sin datos.", B)
        data = [[Paragraph(f"<b>{escape(pdf_txt(c))}</b>", CELL) for c in df.columns]]
        for r in df.head(max_rows).itertuples(index=False):
            data.append([Paragraph(escape(pdf_txt(v)), CELL) for v in r])
        t = Table(data, colWidths=widths or [W / len(df.columns)] * len(df.columns), repeatRows=1)
        t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#DCEFE4")),
                               ("GRID", (0, 0), (-1, -1), 0.25, colors.grey), ("VALIGN", (0, 0), (-1, -1), "TOP")]))
        return t

    def bars(labels, values, title):
        d = Drawing(W, 190)
        d.add(String(W / 2, 176, pdf_txt(title), textAnchor="middle", fontSize=10))
        if not len(values):
            return d
        bc = VerticalBarChart(); bc.x, bc.y, bc.width, bc.height = 50, 50, W - 70, 105
        bc.data = [[float(v) for v in values]]
        bc.categoryAxis.categoryNames = [pdf_txt(x)[:22] for x in labels]
        bc.categoryAxis.labels.angle = 25; bc.categoryAxis.labels.fontSize = 6
        bc.categoryAxis.labels.boxAnchor = "ne"; bc.categoryAxis.labels.dx = -2; bc.categoryAxis.labels.dy = -2
        bc.valueAxis.valueMin = 0; bc.valueAxis.labels.fontSize = 7
        bc.bars[0].fillColor = green
        d.add(bc)
        return d

    T = report_tables(db, base, S)
    k = kpis(S, db["empresa"].get("trabajadores", 0))
    e = db["empresa"]
    el = []
    el += [Paragraph(f"{APP_NAME} - Informe de huella de carbono e hídrica", H1),
           Paragraph(f"Generado: {datetime.now():%Y-%m-%d %H:%M}. Metodologías: GHG Protocol, ISO 14064-1, IPCC, "
                     "Water Footprint Network, ISO 14046.", B)]
    if e.get("ficticia"):
        el.append(Paragraph("<b>AVISO:</b> empresa ficticia con datos sintéticos de demostración.", B))
    if k.get("demo_pct", 0) and not np.isnan(k["demo_pct"]) and k["demo_pct"] > 0:
        el.append(Paragraph(f"<b>AVISO:</b> {k['demo_pct']:.1f} % de las emisiones usa factores demostrativos; "
                            "no reportar como inventario oficial.", B))
    el += [Paragraph("1. Datos de la empresa", H2)]
    el.append(table(pd.DataFrame([(a.replace("_", " "), b) for a, b in e.items()], columns=["Campo", "Valor"]),
                    [W * .3, W * .7]))
    el += [Paragraph("Instalaciones", H2), table(db["instalaciones"][["nombre", "tipo", "area_m2", "descripcion"]]),
           Paragraph("Procesos", H2), table(db["procesos"][["nombre", "instalacion", "descripcion"]])]
    el += [Paragraph("2. Metodología", H2)]
    for t, d in METHODOLOGY:
        el.append(Paragraph(f"<b>{escape(t)}.</b> {escape(pdf_txt(d))}", B)); el.append(Spacer(1, 3))
    el += [PageBreak(), Paragraph("3. Factores utilizados (trazabilidad)", H2)]
    uf = T["used_factors"][["id", "nombre", "valor", "unidad_actividad", "tipo", "anio", "region", "fuente"]]
    el.append(table(uf, [W * .09, W * .22, W * .07, W * .08, W * .12, W * .06, W * .1, W * .26]))
    el += [Paragraph("4. Resultados de huella de carbono", H2),
           Paragraph(f"Total: <b>{fmt(k['total_t'])} t CO2e</b> | Alcance 1: {fmt(k['s1_t'])} | Alcance 2: {fmt(k['s2_t'])} "
                     f"| Alcance 3: {fmt(k['s3_t'])} | Intensidad: {fmt(k['por_trabajador'], 2)} t CO2e/trabajador.", B),
           bars(T["by_scope"]["Alcance"], T["by_scope"]["t CO2e"], "Emisiones por alcance (t CO2e)")]
    cat = T["by_cat"].copy()
    el.append(bars([c[:20] for c in cat["categoria"]], cat["t CO2e"], "Emisiones por categoría (t CO2e)"))
    el.append(table(cat.rename(columns={"alcance": "Alcance", "categoria": "Categoría"}), [W * .1, W * .7, W * .2]))
    ok = S["carbon"][S["carbon"]["emisiones_kg"].notna()]
    el += [Paragraph("Cálculos: actividad x factor (primeros registros)", H2)]
    calc = ok[["periodo", "proceso", "descripcion", "cantidad", "unidad", "factor_id", "factor_valor", "factor_unidad",
               "emisiones_kg"]].head(40)
    el.append(table(calc))
    el += [PageBreak(), Paragraph("5. Resultados de huella hídrica", H2)]
    bt = S["bal_total"]
    if len(bt):
        b = bt.iloc[0]
        el.append(bars(["Extracción", "Descarga", "Incorp.", "Evap./pérd.", "Consumo neto", "HH azul", "HH gris"],
                       [b["extraccion"], b["descarga"], b["incorporado"], b["evaporacion"], b["consumo_neto"],
                        b["huella_azul"], 0 if np.isnan(k["gris"]) else k["gris"]], "Balance y huellas (m3)"))
    el.append(table(S["bal_total"].round(2)))
    el += [Paragraph("Balance por proceso", H2), table(S["bal_proc"].round(2))]
    el += [Paragraph("Huella gris - parámetro crítico por proceso y periodo (primeros 40)", H2),
           table(S["grey_crit"][["periodo", "proceso", "parametro", "c_ef_mgL", "c_max_mgL", "c_nat_mgL", "vol_m3",
                                 "carga_kg", "hh_gris_m3"]].round(2).head(40))]
    el += [Paragraph("6. Estadística descriptiva (series mensuales)", H2), table(T["stats"].round(3))]
    el += [Paragraph("7. Plan de mejora", H2),
           table(db["plan"][["medida", "objetivo", "indicador", "responsable", "presupuesto", "moneda",
                             "fecha_fin", "avance", "estado"]])]
    el += [Paragraph("8. Conclusiones y limitaciones", H2)]
    for c in build_conclusions(db, S):
        el.append(Paragraph("• " + escape(pdf_txt(c)), B))
    el.append(Paragraph("Los datos de la aplicación se almacenan en la sesión del navegador y no son permanentes.", B))
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=2 * cm, rightMargin=2 * cm, topMargin=1.8 * cm,
                            bottomMargin=1.8 * cm, title="ECO PYME - Informe", author=APP_NAME)
    doc.build(el)
    return buf.getvalue()


# =============================================================================
# 6. RESPALDO (JSON / Excel)
# =============================================================================
def db_to_json(db: dict) -> str:
    payload = {"app": APP_NAME, "version": APP_VERSION, "exportado": datetime.now().isoformat(timespec="seconds"),
               "empresa": db["empresa"], "escenarios": db.get("escenarios", []),
               "tablas": {t: json.loads(db[t].to_json(orient="records", force_ascii=False)) for t in SCHEMAS}}
    return json.dumps(payload, ensure_ascii=False, indent=1, default=str)


def db_from_json(text: str) -> dict:
    p = json.loads(text)
    if p.get("app") != APP_NAME or "tablas" not in p:
        raise ValueError("El archivo no es un respaldo válido de ECO PYME.")
    db = build_empty()
    db["empresa"].update(p.get("empresa", {}))
    for t in SCHEMAS:
        if t in p["tablas"]:
            db[t] = normalize(t, pd.DataFrame(p["tablas"][t]))
    db["escenarios"] = p.get("escenarios", [])
    return db


def db_to_excel(db: dict) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        pd.DataFrame([{"app": APP_NAME, "version": APP_VERSION, "exportado": datetime.now().isoformat(timespec="seconds")}]).to_excel(w, sheet_name="meta", index=False)
        pd.DataFrame([{"campo": k, "valor": json.dumps(v, ensure_ascii=False)} for k, v in db["empresa"].items()]).to_excel(w, sheet_name="empresa", index=False)
        pd.DataFrame([{"json": json.dumps(db.get("escenarios", []), ensure_ascii=False)}]).to_excel(w, sheet_name="escenarios", index=False)
        for t in SCHEMAS:
            db[t].to_excel(w, sheet_name=t[:31], index=False)
    return buf.getvalue()


def db_from_excel(data: bytes) -> dict:
    sheets = pd.read_excel(io.BytesIO(data), sheet_name=None, dtype=object, keep_default_na=False, na_values=[""])
    if "meta" not in sheets or str(sheets["meta"].iloc[0].get("app", "")) != APP_NAME:
        raise ValueError("El archivo Excel no es un respaldo válido de ECO PYME (falta la hoja 'meta').")
    db = build_empty()
    if "empresa" in sheets:
        for _, r in sheets["empresa"].iterrows():
            try:
                db["empresa"][str(r["campo"])] = json.loads(str(r["valor"]))
            except Exception:
                db["empresa"][str(r["campo"])] = r["valor"]
    for t in SCHEMAS:
        if t in sheets:
            db[t] = normalize(t, sheets[t].replace({np.nan: None}))
    if "escenarios" in sheets and len(sheets["escenarios"]):
        try:
            db["escenarios"] = json.loads(str(sheets["escenarios"].iloc[0]["json"]))
        except Exception:
            db["escenarios"] = []
    return db


# =============================================================================
# 7. PRUEBAS INTERNAS DE CÁLCULO
# =============================================================================
def self_tests() -> list:
    res = []

    def t(name, cond, detail=""):
        res.append((name, bool(cond), detail))

    t("Conversión t→kg", convert(1, "t", "kg") == 1000)
    t("Conversión m3→L", convert(1, "m3", "L") == 1000)
    t("Conversión MWh→kWh", convert(1, "MWh", "kWh") == 1000)
    t("Conversión MJ→kWh (3,6 MJ = 1 kWh)", math.isclose(convert(3.6, "MJ", "kWh"), 1.0))
    t("Conversión gal→L", math.isclose(convert(1, "gal", "L"), 3.785411784))
    try:
        convert(1, "kg", "L"); ok = False
    except ValueError:
        ok = True
    t("Unidades incompatibles rechazadas (kg→L)", ok)
    t("Concentración 1 kg/m3 = 1000 mg/L", to_mgL(1, "kg/m3") == 1000)
    fac = normalize("factores", pd.DataFrame([dict(id="X", nombre="Diésel", categoria=FUEL_CATS[0], alcance=1, valor=2.68,
                                                   unidad_actividad="L", unidad_resultado="kg CO2e", tipo="Demostrativo")]))
    act = normalize("actividades", pd.DataFrame([
        dict(id="1", periodo="2025-01", proceso="P", alcance=1, categoria=FUEL_CATS[0], descripcion="d", cantidad=100,
             unidad="L", factor_id="X", calidad="Medido"),
        dict(id="2", periodo="2025-01", proceso="P", alcance=1, categoria=FUEL_CATS[0], descripcion="d2", cantidad=1,
             unidad="m3", factor_id="X", calidad="Medido"),
        dict(id="3", periodo="2025-02", proceso="P", alcance=1, categoria=FUEL_CATS[0], descripcion="d3", cantidad=np.nan,
             unidad="L", factor_id="X", calidad="No disponible"),
        dict(id="4", periodo="2025-02", proceso="P", alcance=1, categoria=FUEL_CATS[0], descripcion="d4", cantidad=0,
             unidad="L", factor_id="X", calidad="Cero")]))
    c = compute_carbon(act, fac).set_index("id")
    t("Emisión 100 L x 2,68 = 268 kg CO2e", math.isclose(c.loc["1", "emisiones_kg"], 268.0))
    t("Conversión previa al factor (1 m3 = 1000 L → 2680 kg)", math.isclose(c.loc["2", "emisiones_kg"], 2680.0))
    t("'No disponible' se excluye (NaN, no cero)", pd.isna(c.loc["3", "emisiones_kg"]))
    t("'Cero' calcula 0 kg", c.loc["4", "emisiones_kg"] == 0)
    load, hh = grey_footprint(100, 0, 10, 20, 0)
    t("Carga L = 100 mg/L x 10 m3 = 1 kg", math.isclose(load, 1.0))
    t("HH gris = 1 kg / 0,02 kg/m3 = 50 m3", math.isclose(hh, 50.0))
    t("HH gris con Cent y Cnat: (100-10)x10/(20-5) = 60 m3", math.isclose(grey_footprint(100, 10, 10, 20, 5)[1], 60.0))
    try:
        grey_footprint(10, 0, 1, 5, 5); ok = False
    except ValueError:
        ok = True
    t("Cmax ≤ Cnat rechazado", ok)
    efl = normalize("efluentes", pd.DataFrame([dict(id="a", periodo="2025-01", proceso="P", parametro="DBO5",
                                                    concentracion=0.1, unidad_conc="kg/m3", c_max=0.02, c_nat=0,
                                                    c_ent=0, volumen=10000, unidad_vol="L", calidad="Medido")]))
    g = compute_grey(efl)
    t("HH gris con conversión de unidades (kg/m3, L) = 50 m3", math.isclose(g.loc[0, "hh_gris_m3"], 50.0))
    fl = compute_flows(normalize("agua", pd.DataFrame([
        dict(id="1", periodo="2025-01", proceso="P", tipo_flujo="Extracción", fuente="Pozo", volumen=100, unidad="m3", calidad="Medido"),
        dict(id="2", periodo="2025-01", proceso="P", tipo_flujo="Descarga de efluente", fuente="Alcantarillado", volumen=70000, unidad="L", calidad="Medido"),
        dict(id="3", periodo="2025-01", proceso="P", tipo_flujo="Incorporado al producto", fuente="N/A", volumen=10, unidad="m3", calidad="Medido"),
        dict(id="4", periodo="2025-01", proceso="P", tipo_flujo="Evaporación y pérdidas", fuente="N/A", volumen=18, unidad="m3", calidad="Estimado"),
        dict(id="5", periodo="2025-01", proceso="P", tipo_flujo="Reutilización interna", fuente="Recirculación interna", volumen=50, unidad="m3", calidad="Medido")])))
    b = water_balance(fl).iloc[0]
    t("Balance: extracción 100 (sin sumar reutilización)", math.isclose(b["extraccion"], 100.0))
    t("Balance: consumo neto = 100 - 70 = 30", math.isclose(b["consumo_neto"], 30.0))
    t("Balance: huella azul = 10 + 18 = 28", math.isclose(b["huella_azul"], 28.0))
    t("Balance: residuo = 2 m3 (2 %)", math.isclose(b["residuo"], 2.0) and math.isclose(b["residuo_pct"], 2.0))
    t("Reutilización registrada aparte = 50", math.isclose(b["reutilizacion"], 50.0))
    s = describe_series([2, 4, 4, 4, 5, 5, 7, 9])
    t("Estadística: media 5, mediana 4,5, mín 2, máx 9", s["media"] == 5 and s["mediana"] == 4.5 and s["minimo"] == 2 and s["maximo"] == 9)
    t("Estadística: varianza muestral = 32/7", math.isclose(s["varianza"], 32 / 7))
    t("Estadística: desv. est. y CV", math.isclose(s["desv_est"], math.sqrt(32 / 7)) and math.isclose(s["cv_pct"], math.sqrt(32 / 7) / 5 * 100))
    t("Estadística: n=1 no inventa varianza", math.isnan(describe_series([3])["varianza"]))
    return res


# =============================================================================
# 8. INTERFAZ
# =============================================================================
def factor_label(r) -> str:
    return f"{r['id']} · {r['nombre']} · {r['valor']:g} kg CO2e/{r['unidad_actividad']} · {r['tipo']}"


def process_options(db: dict) -> list:
    return [TRANSVERSAL] + db["procesos"]["nombre"].tolist()


def delete_form(db: dict, table: str, label_fn, key: str, guard=None):
    df = db[table]
    if df.empty:
        st.caption("No hay registros para eliminar.")
        return
    with st.form(f"del_{key}", clear_on_submit=True):
        sel = st.selectbox("Registro a eliminar", df["id"].tolist(),
                           format_func=lambda i: label_fn(df[df["id"] == i].iloc[0]))
        if st.form_submit_button("🗑️ Eliminar registro"):
            msg = guard(sel) if guard else None
            if msg:
                st.error(msg)
            else:
                db[table] = df[df["id"] != sel].reset_index(drop=True)
                flash("success", f"Registro {sel} eliminado.")
                st.rerun()


def quality_badge(df: pd.DataFrame, col="calidad"):
    if df.empty:
        return
    cnt = df[col].value_counts().reindex(QUALITY).fillna(0).astype(int)
    st.caption(" · ".join(f"{q}: {n}" for q, n in cnt.items()))


# ---------------------------------------------------------------- Perfil
def page_profile(db: dict):
    st.header("🏭 Perfil empresarial")
    emp = db["empresa"]
    if emp.get("ficticia"):
        st.info("Se muestran datos SINTÉTICOS de una empresa ficticia. Edite el perfil o vaya a *Datos y calidad* → "
                "«Vaciar datos» para empezar con su empresa.")
    with st.form("form_empresa"):
        c1, c2 = st.columns(2)
        nombre = c1.text_input("Razón social / nombre", emp.get("nombre", ""))
        ruc = c2.text_input("RUC / identificador tributario (opcional)", emp.get("ruc", ""))
        actividad = c1.text_input("Actividad económica", emp.get("actividad", ""))
        ciiu = c2.text_input("Código CIIU (opcional)", emp.get("ciiu", ""))
        pais = c1.text_input("País", emp.get("pais", ""))
        region = c2.text_input("Región / departamento", emp.get("region", ""))
        ciudad = c1.text_input("Ciudad / localidad", emp.get("ciudad", ""))
        trab = c2.number_input("Número de trabajadores", min_value=0, value=int(emp.get("trabajadores", 0) or 0), step=1)
        anio = c1.number_input("Año base del inventario", min_value=1990, max_value=2100,
                               value=int(emp.get("anio_base", date.today().year) or date.today().year), step=1)
        desc = st.text_area("Descripción", emp.get("descripcion", ""))
        if st.form_submit_button("💾 Guardar perfil", type="primary"):
            errs = []
            if not nombre.strip():
                errs.append("El nombre de la empresa es obligatorio.")
            if not actividad.strip():
                errs.append("Indique la actividad económica.")
            if trab < 1:
                errs.append("El número de trabajadores debe ser ≥ 1.")
            if errs:
                errors_box(errs)
            else:
                emp.update(nombre=nombre.strip(), ruc=ruc.strip(), actividad=actividad.strip(), ciiu=ciiu.strip(),
                           pais=pais.strip(), region=region.strip(), ciudad=ciudad.strip(), trabajadores=int(trab),
                           anio_base=int(anio), descripcion=desc.strip())
                if emp.get("ficticia") and nombre.strip() != "AlimentosAndinos Demo S.A.C. (EMPRESA FICTICIA)":
                    emp["ficticia"] = False
                flash("success", "Perfil guardado.")
                st.rerun()

    t1, t2 = st.tabs(["Instalaciones", "Procesos"])
    with t1:
        show_df(db["instalaciones"].rename(columns={"area_m2": "área (m²)"}))
        with st.form("form_inst", clear_on_submit=True):
            c1, c2, c3 = st.columns(3)
            n = c1.text_input("Nombre de la instalación")
            tp = c2.selectbox("Tipo", ["Planta de producción", "Almacén", "Oficina", "Taller / mantenimiento", "Otra"])
            ar = c3.number_input("Área (m²)", min_value=0.0, step=10.0)
            d = st.text_input("Descripción (opcional)")
            if st.form_submit_button("➕ Agregar instalación"):
                if not n.strip():
                    st.error("Ingrese un nombre.")
                elif (db["instalaciones"]["nombre"].str.lower() == n.strip().lower()).any():
                    st.error("Ya existe una instalación con ese nombre.")
                else:
                    row = dict(id=next_id(db["instalaciones"], "IN-"), nombre=n.strip(), tipo=tp, area_m2=ar, descripcion=d)
                    db["instalaciones"] = normalize("instalaciones", pd.concat([db["instalaciones"], pd.DataFrame([row])]))
                    flash("success", "Instalación agregada."); st.rerun()
        delete_form(db, "instalaciones", lambda r: f"{r['id']} · {r['nombre']}", "inst",
                    lambda i: "Hay procesos asociados a esta instalación; elimínelos primero."
                    if (db["procesos"]["instalacion"] == db["instalaciones"].set_index("id").loc[i, "nombre"]).any() else None)
    with t2:
        show_df(db["procesos"])
        with st.form("form_proc", clear_on_submit=True):
            c1, c2 = st.columns(2)
            n = c1.text_input("Nombre del proceso")
            inst = c2.selectbox("Instalación", db["instalaciones"]["nombre"].tolist() or ["(sin instalaciones)"])
            d = st.text_input("Descripción (opcional)")
            if st.form_submit_button("➕ Agregar proceso"):
                if not n.strip():
                    st.error("Ingrese un nombre.")
                elif db["instalaciones"].empty:
                    st.error("Primero registre al menos una instalación.")
                elif (db["procesos"]["nombre"].str.lower() == n.strip().lower()).any() or n.strip() == TRANSVERSAL:
                    st.error("Ya existe un proceso con ese nombre.")
                else:
                    row = dict(id=next_id(db["procesos"], "PR-"), nombre=n.strip(), instalacion=inst, descripcion=d)
                    db["procesos"] = normalize("procesos", pd.concat([db["procesos"], pd.DataFrame([row])]))
                    flash("success", "Proceso agregado."); st.rerun()
        delete_form(db, "procesos", lambda r: f"{r['id']} · {r['nombre']}", "proc",
                    lambda i: (lambda nm, u: f"El proceso tiene {u} registros asociados; elimínelos primero." if u else None)(
                        db["procesos"].set_index("id").loc[i, "nombre"],
                        usage_of_process(db, db["procesos"].set_index("id").loc[i, "nombre"])))


# ---------------------------------------------------------------- Carbono
def page_carbon(db: dict, base: dict):
    st.header("🌿 Huella de carbono")
    st.caption("Emisiones = Actividad × Factor de emisión · GHG Protocol / ISO 14064-1 · resultados en kg y t CO₂e")
    tab1, tab2, tab3 = st.tabs(["Registrar actividad", "Registros y trazabilidad", "Resultados"])
    with tab1:
        cat = st.selectbox("Categoría de emisión", ALL_CATS,
                           format_func=lambda c: f"Alcance {CAT_SCOPE[c]} · {c}")
        fac = db["factores"]
        cands = fac[fac["categoria"] == cat]
        if cands.empty:
            cands = fac[fac["alcance"] == CAT_SCOPE[cat]]
        if cands.empty:
            st.warning("No hay factores para esta categoría. Agréguelos en la pestaña Factores.")
        else:
            fsel = st.selectbox("Factor de emisión", cands["id"].tolist(),
                                format_func=lambda i: factor_label(cands[cands["id"] == i].iloc[0]))
            frow = fac[fac["id"] == fsel].iloc[0]
            if frow["tipo"] == "Demostrativo":
                st.warning("Factor DEMOSTRATIVO: el resultado no es oficial.")
            with st.form("form_act", clear_on_submit=False):
                c1, c2, c3 = st.columns(3)
                per = c1.date_input("Mes del registro", value=date.today().replace(day=1))
                proc = c2.selectbox("Proceso", process_options(db))
                cal = c3.selectbox("Calidad del dato", QUALITY)
                desc = st.text_input("Descripción de la actividad (p. ej., «Diésel caldero»)")
                c4, c5 = st.columns(2)
                qty = c4.number_input("Cantidad (ignorada si es «No disponible»)", min_value=0.0, step=1.0, format="%.4f")
                units = compatible_units(frow["unidad_actividad"])
                unit = c5.selectbox("Unidad", units, index=units.index(frow["unidad_actividad"]) if frow["unidad_actividad"] in units else 0)
                obs = st.text_input("Observaciones / fuente del dato (factura, medidor, estimación...)")
                if st.form_submit_button("➕ Agregar actividad", type="primary"):
                    periodo = period_from_date(per)
                    q = np.nan if cal == "No disponible" else qty
                    errs = validate_activity(periodo, proc, cat, desc, q, unit, frow, cal, db["actividades"])
                    if errs:
                        errors_box(errs)
                    else:
                        row = dict(id=next_id(db["actividades"], "AC-"), periodo=periodo, proceso=proc,
                                   alcance=CAT_SCOPE[cat], categoria=cat, descripcion=desc.strip(), cantidad=q,
                                   unidad=unit, factor_id=fsel, calidad=cal, observaciones=obs)
                        db["actividades"] = normalize("actividades", pd.concat([db["actividades"], pd.DataFrame([row])]))
                        res = compute_carbon(pd.DataFrame([row]).pipe(lambda d: normalize("actividades", d)), fac).iloc[0]
                        flash("success", f"Actividad {row['id']} agregada: {fmt(res['emisiones_kg'], 2)} kg CO2e "
                                         f"({fmt(res['cantidad_conv'], 3)} {frow['unidad_actividad']} × {frow['valor']:g}).")
                        st.rerun()
    with tab2:
        c = base["carbon"]
        f1, f2, f3 = st.columns(3)
        fs = f1.multiselect("Alcance", [1, 2, 3], default=[1, 2, 3])
        fp = f2.multiselect("Proceso", process_options(db))
        fe = f3.multiselect("Estado del cálculo", sorted(c["estado"].unique()))
        v = c[c["alcance"].isin(fs)]
        if fp:
            v = v[v["proceso"].isin(fp)]
        if fe:
            v = v[v["estado"].isin(fe)]
        quality_badge(v)
        show_df(v[["id", "periodo", "proceso", "alcance", "categoria", "descripcion", "calidad", "cantidad", "unidad",
                   "factor_id", "factor_nombre", "factor_valor", "factor_unidad", "factor_tipo", "cantidad_conv",
                   "emisiones_kg", "emisiones_t", "estado"]])
        delete_form(db, "actividades", lambda r: f"{r['id']} · {r['periodo']} · {r['proceso']} · {r['descripcion']}", "act")
    with tab3:
        ok = base["carbon"][base["carbon"]["emisiones_kg"].notna()]
        if ok.empty:
            st.info("Aún no hay emisiones calculadas.")
        else:
            c1, c2 = st.columns(2)
            by_s = ok.groupby("alcance_txt")["emisiones_t"].sum().reset_index()
            fig = px.pie(by_s, names="alcance_txt", values="emisiones_t", hole=.45, title="Emisiones por alcance (t CO₂e)")
            with c1:
                show_fig(fig)
            by_c = ok.groupby("categoria")["emisiones_t"].sum().reset_index().sort_values("emisiones_t")
            with c2:
                show_fig(px.bar(by_c, x="emisiones_t", y="categoria", orientation="h", title="Por categoría (t CO₂e)"))
            tab = ok.groupby(["alcance", "categoria"]).agg(emisiones_kg=("emisiones_kg", "sum"), emisiones_t=("emisiones_t", "sum"),
                                                          registros=("id", "count")).reset_index()
            tab["% del total"] = tab["emisiones_t"] / tab["emisiones_t"].sum() * 100
            show_df(tab.round(3))
            st.metric("Total (t CO₂e)", fmt(ok["emisiones_t"].sum(), 3))


# ---------------------------------------------------------------- Agua
def page_water(db: dict, base: dict):
    st.header("💧 Huella hídrica")
    st.caption("WFN / ISO 14046 · balance hídrico, huella azul y gris · el agua reutilizada NO se suma a la extracción")
    t1, t2, t3, t4 = st.tabs(["Flujos de agua", "Calidad de efluentes", "Agua virtual de insumos", "Balance y huellas"])
    with t1:
        flow = st.selectbox("Tipo de flujo", FLOWS)
        opts = {"Extracción": WATER_SOURCES, "Descarga de efluente": WATER_DEST, "Reutilización interna": REUSE_SOURCES}.get(flow, ["N/A"])
        hints = {"Extracción": "Agua tomada de una fuente externa (red, pozo, superficial, cisterna, lluvia).",
                 "Reutilización interna": "Agua recirculada/tratada que vuelve a usarse: se registra aparte y NO es extracción.",
                 "Descarga de efluente": "Volumen vertido. No es la huella gris; solo es insumo del cálculo gris.",
                 "Incorporado al producto": "Agua que sale dentro del producto.",
                 "Evaporación y pérdidas": "Evaporación, fugas y pérdidas no retornadas.",
                 "Cambio de almacenamiento": "Variación del volumen almacenado (+ aumento, − disminución)."}
        st.info(hints[flow])
        with st.form("form_agua", clear_on_submit=False):
            c1, c2, c3 = st.columns(3)
            per = c1.date_input("Mes", value=date.today().replace(day=1), key="agua_per")
            proc = c2.selectbox("Proceso", process_options(db), key="agua_proc")
            cal = c3.selectbox("Calidad del dato", QUALITY, key="agua_cal")
            c4, c5, c6 = st.columns(3)
            fuente = c4.selectbox("Fuente / destino", opts)
            vol = c5.number_input("Volumen", step=1.0, format="%.3f",
                                  min_value=None if flow == "Cambio de almacenamiento" else 0.0)
            unit = c6.selectbox("Unidad", VOLUME_UNITS, index=VOLUME_UNITS.index("m3"))
            obs = st.text_input("Observaciones (medidor, estimación...)", key="agua_obs")
            if st.form_submit_button("➕ Agregar flujo", type="primary"):
                periodo, errs = period_from_date(per), []
                v = np.nan if cal == "No disponible" else vol
                if cal != "No disponible":
                    if cal == "Cero" and vol != 0:
                        errs.append("Calidad 'Cero' exige volumen = 0.")
                    if cal in ("Medido", "Estimado") and vol == 0:
                        errs.append("Volumen 0: use la calidad 'Cero'.")
                if flow == "Extracción" and re.search("reutiliz|recircul", fuente.lower()):
                    errs.append("No registre agua reutilizada como extracción (doble conteo).")
                d = db["agua"]
                if len(d[(d["periodo"] == periodo) & (d["proceso"] == proc) & (d["tipo_flujo"] == flow) & (d["fuente"] == fuente)]):
                    errs.append("Registro duplicado (mismo periodo, proceso, flujo y fuente/destino).")
                if errs:
                    errors_box(errs)
                else:
                    row = dict(id=next_id(d, "AG-"), periodo=periodo, proceso=proc, tipo_flujo=flow, fuente=fuente,
                               volumen=v, unidad=unit, calidad=cal, observaciones=obs)
                    db["agua"] = normalize("agua", pd.concat([d, pd.DataFrame([row])]))
                    flash("success", f"Flujo {row['id']} agregado."); st.rerun()
        c = base["flows"]
        quality_badge(c)
        show_df(c[["id", "periodo", "proceso", "tipo_flujo", "fuente", "volumen", "unidad", "vol_m3", "calidad", "estado"]])
        delete_form(db, "agua", lambda r: f"{r['id']} · {r['periodo']} · {r['proceso']} · {r['tipo_flujo']}", "agua")
    with t2:
        st.markdown("**HH gris = L / (Cmax − Cnat)**, con L = (Cefl − Cent) × V. Se calcula por parámetro; el crítico define la huella gris.")
        par = st.selectbox("Parámetro", EFFLUENT_PARAMS)
        special = par in SPECIAL_PARAMS
        with st.form("form_efl", clear_on_submit=False):
            c1, c2, c3 = st.columns(3)
            per = c1.date_input("Mes", value=date.today().replace(day=1), key="efl_per")
            proc = c2.selectbox("Proceso", process_options(db), key="efl_proc")
            cal = c3.selectbox("Calidad del dato", QUALITY, key="efl_cal")
            nombre_otro = st.text_input("Nombre del parámetro «Otro»", disabled=par != "Otro (mg/L)")
            c4, c5 = st.columns(2)
            conc = c4.number_input("Concentración del efluente (Cefl)", min_value=0.0, step=0.1, format="%.4f")
            if special:
                unit = c5.selectbox("Unidad", [SPECIAL_PARAMS[par]])
            else:
                unit = c5.selectbox("Unidad de concentración (aplica a Cefl, Cmax, Cnat, Cent)", list(CONC_UNITS))
            c6, c7, c8 = st.columns(3)
            cmax = c6.number_input("Cmax (concentración máxima aceptable)", min_value=0.0, step=0.1, format="%.4f", disabled=special)
            cnat = c7.number_input("Cnat (concentración natural)", min_value=0.0, step=0.1, format="%.4f", disabled=special)
            cent = c8.number_input("Cent (concentración en el agua de entrada)", min_value=0.0, step=0.1, format="%.4f", disabled=special)
            c9, c10 = st.columns(2)
            vol = c9.number_input("Volumen de efluente caracterizado", min_value=0.0, step=1.0, format="%.3f")
            uv = c10.selectbox("Unidad de volumen", VOLUME_UNITS, index=VOLUME_UNITS.index("m3"))
            obs = st.text_input("Observaciones (laboratorio, método, norma de Cmax...)", key="efl_obs")
            if st.form_submit_button("➕ Agregar caracterización", type="primary"):
                periodo, errs = period_from_date(per), []
                name = nombre_otro.strip() if par == "Otro (mg/L)" else par
                if not name:
                    errs.append("Indique el nombre del parámetro.")
                if cal != "No disponible":
                    if par == "pH" and not (0 <= conc <= 14):
                        errs.append("El pH debe estar entre 0 y 14.")
                    if not special:
                        if cmax <= cnat:
                            errs.append("Cmax debe ser mayor que Cnat (si no, la huella gris no está definida).")
                        if vol <= 0 and cal != "Cero":
                            errs.append("El volumen debe ser > 0.")
                        if cal == "Cero" and conc != 0:
                            errs.append("Calidad 'Cero' exige concentración = 0.")
                    if cal in ("Medido", "Estimado") and conc == 0 and not special:
                        errs.append("Concentración 0: use la calidad 'Cero'.")
                d = db["efluentes"]
                if len(d[(d["periodo"] == periodo) & (d["proceso"] == proc) & (d["parametro"] == name)]):
                    errs.append("Registro duplicado (mismo periodo, proceso y parámetro).")
                if errs:
                    errors_box(errs)
                else:
                    row = dict(id=next_id(d, "EF-"), periodo=periodo, proceso=proc, parametro=name,
                               concentracion=np.nan if cal == "No disponible" else conc, unidad_conc=unit,
                               c_max=np.nan if special else cmax, c_nat=np.nan if special else cnat,
                               c_ent=np.nan if special else cent, volumen=vol, unidad_vol=uv, calidad=cal, observaciones=obs)
                    db["efluentes"] = normalize("efluentes", pd.concat([d, pd.DataFrame([row])]))
                    flash("success", f"Caracterización {row['id']} agregada."); st.rerun()
        g = base["grey"]
        show_df(g.drop(columns=["calidad"]).round(4))
        delete_form(db, "efluentes", lambda r: f"{r['id']} · {r['periodo']} · {r['proceso']} · {r['parametro']}", "efl")
    with t3:
        st.caption("Huella hídrica indirecta (agua virtual de insumos) = cantidad × coeficiente. Se informa aparte; "
                   "los coeficientes demostrativos son ilustrativos.")
        coef = db["coef_agua"]
        if coef.empty:
            st.warning("No hay coeficientes hídricos. Agréguelos en la pestaña Factores.")
        else:
            with st.form("form_ins", clear_on_submit=False):
                c1, c2, c3 = st.columns(3)
                per = c1.date_input("Mes", value=date.today().replace(day=1), key="ins_per")
                proc = c2.selectbox("Proceso", process_options(db), key="ins_proc")
                cal = c3.selectbox("Calidad del dato", QUALITY, key="ins_cal")
                cid = st.selectbox("Insumo / coeficiente", coef["id"].tolist(),
                                   format_func=lambda i: f"{i} · {coef.set_index('id').loc[i, 'nombre']} · {coef.set_index('id').loc[i, 'valor']:g} m3/{coef.set_index('id').loc[i, 'unidad_actividad']} · {coef.set_index('id').loc[i, 'tipo']}")
                c4, c5 = st.columns(2)
                qty = c4.number_input("Cantidad", min_value=0.0, step=1.0, format="%.4f")
                unit = c5.selectbox("Unidad", list(UNITS))
                if st.form_submit_button("➕ Agregar insumo", type="primary"):
                    periodo, errs = period_from_date(per), []
                    crow = coef[coef["id"] == cid].iloc[0]
                    try:
                        convert(1, unit, crow["unidad_actividad"])
                    except ValueError as e:
                        errs.append(f"Unidad incompatible: {e}.")
                    if cal in ("Medido", "Estimado") and qty == 0:
                        errs.append("Cantidad 0: use la calidad 'Cero'.")
                    if cal == "Cero" and qty != 0:
                        errs.append("Calidad 'Cero' exige cantidad = 0.")
                    d = db["insumos_agua"]
                    if len(d[(d["periodo"] == periodo) & (d["proceso"] == proc) & (d["coef_id"] == cid)]):
                        errs.append("Registro duplicado (mismo periodo, proceso e insumo).")
                    if errs:
                        errors_box(errs)
                    else:
                        row = dict(id=next_id(d, "IA-"), periodo=periodo, proceso=proc, coef_id=cid,
                                   cantidad=np.nan if cal == "No disponible" else qty, unidad=unit, calidad=cal, observaciones="")
                        db["insumos_agua"] = normalize("insumos_agua", pd.concat([d, pd.DataFrame([row])]))
                        flash("success", f"Insumo {row['id']} agregado."); st.rerun()
        show_df(base["indirect"])
        delete_form(db, "insumos_agua", lambda r: f"{r['id']} · {r['periodo']} · {r['coef_id']}", "ins")
    with t4:
        S = summarize(base)
        bt = S["bal_total"]
        if bt.empty:
            st.info("Registre flujos de agua para ver el balance.")
        else:
            b = bt.iloc[0]
            c = st.columns(5)
            c[0].metric("Extracción (m³)", fmt(b["extraccion"]))
            c[1].metric("Consumo neto (m³)", fmt(b["consumo_neto"]))
            c[2].metric("Huella azul (m³)", fmt(b["huella_azul"]))
            k = kpis(S, db["empresa"].get("trabajadores", 0))
            c[3].metric("Huella gris (m³)", fmt(k["gris"]))
            c[4].metric("Residuo del balance", fmt(b["residuo_pct"], 1, " %"))
            show_df(bt.round(2))
            if abs(b["residuo_pct"]) > 10:
                st.warning("El residuo del balance supera 10 %: revise mediciones o flujos faltantes.")
            bp = S["bal_proc"]
            fig = go.Figure()
            for col, nm in [("extraccion", "Extracción"), ("descarga", "Descarga"), ("huella_azul", "Huella azul")]:
                fig.add_bar(x=bp["grupo"], y=bp[col], name=nm)
            fig.update_layout(barmode="group", title="Balance por proceso (m³)")
            show_fig(fig)
            show_df(bp.round(2))
        gc = S["grey_crit"]
        if len(gc):
            st.subheader("Huella gris por parámetro crítico")
            show_df(gc.drop(columns=["calidad", "estado"]).round(3))


# ---------------------------------------------------------------- Factores
def page_factors(db: dict):
    st.header("📚 Biblioteca de factores")
    st.warning("Los factores marcados «Demostrativo» son valores de referencia NO oficiales. Para reportar, reemplácelos "
               "o edítelos con la fuente oficial y cambie el tipo a «Oficial» (requiere fuente y año).")
    t1, t2 = st.tabs(["Factores de emisión (kg CO₂e)", "Coeficientes hídricos (m³)"])
    for tab, table, prefix, cats in [(t1, "factores", "FE-", True), (t2, "coef_agua", "CA-", False)]:
        with tab:
            df = db[table]
            used_ids = set(db["actividades"]["factor_id"]) if table == "factores" else set(db["insumos_agua"]["coef_id"])
            st.caption("Edite valores en la tabla y pulse «Guardar cambios».")
            cc = {"id": st.column_config.TextColumn(disabled=True),
                  "unidad_resultado": st.column_config.TextColumn(disabled=True),
                  "valor": st.column_config.NumberColumn(min_value=0.0, format="%.6g"),
                  "tipo": st.column_config.SelectboxColumn(options=FACTOR_TYPES, required=True),
                  "unidad_actividad": st.column_config.SelectboxColumn("unidad de actividad", options=list(UNITS), required=True),
                  "anio": st.column_config.NumberColumn("año", min_value=1900, max_value=2100, step=1, format="%d")}
            if table == "factores":
                cc["alcance"] = st.column_config.SelectboxColumn(options=[1, 2, 3], required=True)
                cc["categoria"] = st.column_config.SelectboxColumn("categoría", options=ALL_CATS, required=True)
            ed = st.data_editor(df, column_config=cc, hide_index=True, width="stretch", num_rows="fixed", key=f"ed_{table}")
            if st.button("💾 Guardar cambios", key=f"save_{table}"):
                new = normalize(table, ed)
                errs = []
                if new["nombre"].str.strip().eq("").any():
                    errs.append("Todos los factores necesitan nombre.")
                if new["valor"].isna().any() or (new["valor"] < 0).any():
                    errs.append("Todos los valores deben ser números ≥ 0.")
                if (~new["tipo"].isin(FACTOR_TYPES)).any():
                    errs.append("Tipo inválido.")
                of = new[new["tipo"] == "Oficial"]
                if of["fuente"].str.strip().eq("").any() or of["anio"].isna().any():
                    errs.append("Un factor «Oficial» requiere fuente y año.")
                if of["fuente"].str.contains("DEMOSTRATIVO", case=False).any():
                    errs.append("Un factor «Oficial» no puede conservar la fuente demostrativa: escriba la fuente real.")
                if table == "factores":
                    bad_cat = new[[CAT_SCOPE.get(c) != a for c, a in zip(new["categoria"], new["alcance"])]]
                    if len(bad_cat):
                        errs.append("El alcance no corresponde a la categoría en: " + ", ".join(bad_cat["id"]))
                if errs:
                    errors_box(errs)
                else:
                    db[table] = new
                    flash("success", "Cambios guardados. Los resultados se recalcularon con los nuevos valores.")
                    st.rerun()
            st.subheader("Agregar nuevo")
            with st.form(f"add_{table}", clear_on_submit=True):
                c1, c2 = st.columns(2)
                nombre = c1.text_input("Nombre")
                if cats:
                    cat = c2.selectbox("Categoría", ALL_CATS, format_func=lambda c: f"Alcance {CAT_SCOPE[c]} · {c}")
                valor = c1.number_input("Valor" + (" (kg CO₂e por unidad de actividad)" if cats else " (m³ por unidad)"),
                                        min_value=0.0, format="%.6f", step=0.01)
                ua = c2.selectbox("Unidad de actividad", list(UNITS))
                c3, c4, c5 = st.columns(3)
                tipo = c3.selectbox("Tipo", FACTOR_TYPES, index=1)
                anio = c4.number_input("Año de referencia", min_value=1900, max_value=2100, value=2024, step=1)
                region = c5.text_input("Región / ámbito", value="Genérico")
                fuente = st.text_input("Fuente (documento, autoridad, enlace)")
                notas = st.text_input("Notas (PCG usado, supuestos)")
                if st.form_submit_button("➕ Agregar"):
                    errs = []
                    if not nombre.strip():
                        errs.append("Ingrese un nombre.")
                    if valor <= 0:
                        errs.append("El valor debe ser > 0.")
                    if tipo == "Oficial" and not fuente.strip():
                        errs.append("Un factor oficial requiere fuente verificable.")
                    if tipo == "Demostrativo" and not fuente.strip():
                        fuente = "Valor DEMOSTRATIVO definido por el usuario"
                    if len(df[(df["nombre"].str.lower() == nombre.strip().lower()) & (df["unidad_actividad"] == ua) & (df["region"] == region)]):
                        errs.append("Ya existe un factor con ese nombre, unidad y región.")
                    if errs:
                        errors_box(errs)
                    else:
                        row = dict(id=next_id(df, prefix, 3), nombre=nombre.strip(), valor=valor, unidad_actividad=ua,
                                   unidad_resultado="kg CO2e" if cats else "m3", tipo=tipo, anio=anio, region=region,
                                   fuente=fuente, notas=notas)
                        if cats:
                            row.update(categoria=cat, alcance=CAT_SCOPE[cat])
                        db[table] = normalize(table, pd.concat([df, pd.DataFrame([row])]))
                        flash("success", f"Agregado {row['id']}."); st.rerun()
            st.subheader("Eliminar")
            if df.empty:
                st.caption("No hay registros.")
            else:
                with st.form(f"del_{table}", clear_on_submit=True):
                    sel = st.selectbox("Registro", df["id"].tolist(),
                                       format_func=lambda i: f"{i} · {df.set_index('id').loc[i, 'nombre']}")
                    if st.form_submit_button("🗑️ Eliminar"):
                        if sel in used_ids:
                            st.error("El factor está en uso por registros de actividad; elimine o reasigne esos registros primero.")
                        else:
                            db[table] = df[df["id"] != sel].reset_index(drop=True)
                            flash("success", f"{sel} eliminado."); st.rerun()


# ---------------------------------------------------------------- Dashboard
def global_filters(db, base, key):
    pers = sorted(set(base["carbon"]["periodo"]) | set(base["flows"]["periodo"]) | set(base["grey"]["periodo"]))
    pers = [p for p in pers if PERIOD_RE.match(p)]
    c1, c2, c3, c4 = st.columns(4)
    if pers:
        p0 = c1.selectbox("Desde", pers, index=0, key=f"{key}_p0")
        p1 = c2.selectbox("Hasta", pers, index=len(pers) - 1, key=f"{key}_p1")
    else:
        p0 = p1 = None
    procs = c3.multiselect("Procesos", process_options(db), default=process_options(db), key=f"{key}_pr")
    scopes = c4.multiselect("Alcances (carbono)", [1, 2, 3], default=[1, 2, 3], key=f"{key}_sc")
    if p0 and p1 and p0 > p1:
        st.error("«Desde» no puede ser posterior a «Hasta».")
        return None
    return summarize(base, p0, p1, procs, scopes), (p0, p1)


def page_dashboard(db, base):
    st.header("📊 Dashboard")
    r = global_filters(db, base, "dash")
    if r is None:
        return
    S, _ = r
    k = kpis(S, db["empresa"].get("trabajadores", 0))
    c = st.columns(5)
    c[0].metric("Emisiones totales (t CO₂e)", fmt(k["total_t"]))
    c[1].metric("Alcance 1", fmt(k["s1_t"]))
    c[2].metric("Alcance 2", fmt(k["s2_t"]))
    c[3].metric("Alcance 3", fmt(k["s3_t"]))
    c[4].metric("t CO₂e / trabajador", fmt(k["por_trabajador"], 3))
    c = st.columns(5)
    c[0].metric("Extracción (m³)", fmt(k["E"]))
    c[1].metric("Consumo neto (m³)", fmt(k["neto"]))
    c[2].metric("Huella azul (m³)", fmt(k["azul"]))
    c[3].metric("Huella gris (m³)", fmt(k["gris"]))
    c[4].metric("Residuo balance", fmt(k["residuo_pct"], 1, " %"))
    if not np.isnan(k["demo_pct"]) and k["demo_pct"] > 0:
        st.warning(f"{k['demo_pct']:.1f} % de las emisiones usa factores demostrativos (no oficiales).")
    tc, tw, tt = st.tabs(["Carbono", "Agua", "Trazabilidad"])
    ok = S["carbon"][S["carbon"]["emisiones_kg"].notna()]
    with tc:
        if ok.empty:
            st.info("Sin emisiones en el filtro seleccionado.")
        else:
            m = ok.groupby(["periodo", "alcance_txt"])["emisiones_t"].sum().reset_index()
            show_fig(px.bar(m, x="periodo", y="emisiones_t", color="alcance_txt", title="Emisiones mensuales por alcance (t CO₂e)"))
            c1, c2 = st.columns(2)
            by_p = ok.groupby("proceso")["emisiones_t"].sum().reset_index().sort_values("emisiones_t")
            with c1:
                show_fig(px.bar(by_p, x="emisiones_t", y="proceso", orientation="h", title="Por proceso (t CO₂e)"))
            by_f = ok.groupby("factor_nombre")["emisiones_t"].sum().reset_index().sort_values("emisiones_t").tail(12)
            with c2:
                show_fig(px.bar(by_f, x="emisiones_t", y="factor_nombre", orientation="h", title="Por fuente / factor (top 12)"))
            show_fig(px.treemap(ok, path=["alcance_txt", "categoria", "descripcion"], values="emisiones_t", title="Estructura de emisiones"))
            q = ok.groupby("calidad")["emisiones_t"].sum().reset_index()
            show_fig(px.pie(q, names="calidad", values="emisiones_t", hole=.4, title="Emisiones por calidad de dato"))
    with tw:
        bp, bm = S["bal_period"], S["bal_proc"]
        if bm.empty:
            st.info("Sin datos de agua en el filtro seleccionado.")
        else:
            fig = go.Figure()
            for col, nm in [("extraccion", "Extracción"), ("descarga", "Descarga"), ("huella_azul", "Huella azul")]:
                fig.add_bar(x=bp["grupo"], y=bp[col], name=nm)
            fig.update_layout(barmode="group", title="Agua por periodo (m³)")
            show_fig(fig)
            c1, c2 = st.columns(2)
            with c1:
                show_fig(px.bar(bm, x="grupo", y=["extraccion", "huella_azul"], barmode="group", title="Por proceso (m³)"))
            fl = S["flows"]; fl = fl[(fl["estado"] == "OK") & (fl["tipo_flujo"] == "Extracción")]
            with c2:
                if len(fl):
                    show_fig(px.pie(fl.groupby("fuente")["vol_m3"].sum().reset_index(), names="fuente", values="vol_m3", hole=.4, title="Extracción por fuente"))
            gc = S["grey_crit"]
            if len(gc):
                g1 = gc.groupby("periodo")["hh_gris_m3"].sum().reset_index()
                show_fig(px.line(g1, x="periodo", y="hh_gris_m3", markers=True, title="Huella gris mensual (m³, parámetro crítico)"))
                g2 = gc.groupby("parametro")["hh_gris_m3"].sum().reset_index()
                show_fig(px.bar(g2, x="parametro", y="hh_gris_m3", title="Huella gris por parámetro crítico (m³)"))
            show_df(bm.round(2))
    with tt:
        st.caption("Cadena de trazabilidad: actividad → conversión → factor (valor, unidad, tipo, año, fuente) → resultado.")
        show_df(S["carbon"].drop(columns=["alcance_txt"]).round(4))


# ---------------------------------------------------------------- Estadística
def page_stats(db, base):
    st.header("📐 Estadística descriptiva")
    r = global_filters(db, base, "stat")
    if r is None:
        return
    S, _ = r
    c1, c2 = st.columns(2)
    var = c1.selectbox("Variable (serie mensual)", STAT_VARIABLES)
    groups = ["Total", "Alcance", "Proceso", "Categoría"] if var.startswith("Emisiones") else ["Total", "Proceso"]
    grp = c2.selectbox("Agrupar por", groups)
    ms = monthly_series(S, var, grp)
    if ms.empty:
        st.info("No hay datos para esta variable con el filtro seleccionado.")
        return
    tab = stats_table(S, var, grp)
    show_df(tab.round(4))
    st.caption("n = número de meses con dato; varianza y desviación estándar muestrales (n−1); CV = desv. est. / media × 100. "
               "Los meses sin registro no se cuentan como cero.")
    c1, c2 = st.columns(2)
    with c1:
        show_fig(px.line(ms, x="periodo", y="valor", color="grupo", markers=True, title="Serie mensual"))
    with c2:
        show_fig(px.box(ms, x="grupo", y="valor", points="all", title="Distribución"))


# ---------------------------------------------------------------- Simulador
def page_simulator(db, base):
    st.header("🔮 Simulador de escenarios")
    st.caption("Compara escenarios sobre COPIAS de los resultados: los datos reales no se modifican.")
    S = summarize(base)
    ok = S["carbon"][S["carbon"]["emisiones_kg"].notna()]
    if ok.empty or S["bal_total"].empty:
        st.info("Se necesitan emisiones y flujos de agua calculados para simular.")
        return
    bal = S["bal_total"].iloc[0].to_dict()
    gt = kpis(S, 0)["gris"]
    fac = db["factores"]
    fuels = fac[fac["categoria"].isin(FUEL_CATS)]
    used_fuels = fuels[fuels["id"].isin(ok["factor_id"])]
    with st.form("form_sim"):
        name = st.text_input("Nombre del escenario", "Escenario A")
        st.markdown("**Energía y combustibles**")
        c1, c2, c3 = st.columns(3)
        red_elec = c1.slider("Ahorro de electricidad (%)", 0, 100, 10)
        red_comb = c2.slider("Eficiencia en combustibles (%)", 0, 100, 5)
        red_ref = c3.slider("Reducción de fugas de refrigerante (%)", 0, 100, 0)
        st.markdown("**Sustitución de combustible** (opcional)")
        c4, c5, c6, c7 = st.columns(4)
        ff = c4.selectbox("Combustible actual", ["(ninguno)"] + used_fuels["id"].tolist(),
                          format_func=lambda i: i if i == "(ninguno)" else f"{i} · {fuels.set_index('id').loc[i, 'nombre']}")
        ft = c5.selectbox("Combustible sustituto", ["(ninguno)"] + fuels["id"].tolist(),
                          format_func=lambda i: i if i == "(ninguno)" else f"{i} · {fuels.set_index('id').loc[i, 'nombre']}")
        pct = c6.slider("% de actividad sustituida", 0, 100, 0)
        eq = c7.number_input("Cantidad de sustituto por unidad del actual (equivalencia)", min_value=0.0, value=1.0, step=0.1,
                             help="Defínala con el poder calorífico real de cada combustible; la app no la inventa.")
        st.markdown("**Agua**")
        c8, c9, c10 = st.columns(3)
        ef = c8.slider("Eficiencia de uso de agua (%)", 0, 100, 5)
        reuso = c9.slider("Reutilización adicional (% de la extracción)", 0, 100, 10)
        rc = c10.slider("Reducción de carga contaminante (%)", 0, 100, 20)
        go_ = st.form_submit_button("▶️ Calcular escenario", type="primary")
    if go_:
        errs = []
        if pct > 0 and (ff == "(ninguno)" or ft == "(ninguno)" or ff == ft):
            errs.append("Para sustituir combustible elija dos combustibles distintos.")
        elif pct > 0:
            try:
                convert(1, fuels.set_index("id").loc[ff, "unidad_actividad"], fuels.set_index("id").loc[ft, "unidad_actividad"])
            except ValueError as e:
                errs.append(f"Combustibles con unidades no convertibles: {e}.")
        if errs:
            errors_box(errs)
        else:
            p = dict(red_elec=red_elec, red_comb=red_comb, red_ref=red_ref, fuel_from=None if ff == "(ninguno)" else ff,
                     fuel_to=None if ft == "(ninguno)" else ft, pct_sub=pct, equiv=eq, ef_agua=ef, reuso=reuso, red_carga=rc)
            st.session_state["sim_last"] = dict(nombre=name, params=p, res=simulate(base["carbon"], fac, bal, gt, p))
    last = st.session_state.get("sim_last")
    if last:
        r = last["res"]
        st.subheader(f"Resultado: {last['nombre']}")
        c = st.columns(4)
        c[0].metric("Emisiones (t CO₂e)", fmt(r["sim_t"]), f"{r['sim_t'] - r['base_t']:+,.2f} t", delta_color="inverse")
        c[1].metric("Extracción (m³)", fmt(r["E1"]), f"{r['E1'] - r['E0']:+,.1f}", delta_color="inverse")
        c[2].metric("Descarga (m³)", fmt(r["D1"]), f"{r['D1'] - r['D0']:+,.1f}", delta_color="inverse")
        c[3].metric("Huella gris (m³)", fmt(r["gris1"]), None if pd.isna(r["gris1"]) else f"{r['gris1'] - r['gris0']:+,.1f}", delta_color="inverse")
        cmp = pd.DataFrame({"Indicador": ["Emisiones (t CO₂e)", "Extracción (m³)", "Descarga (m³)", "Huella azul (m³)", "Huella gris (m³)"],
                            "Base": [r["base_t"], r["E0"], r["D0"], r["azul0"], r["gris0"]],
                            "Escenario": [r["sim_t"], r["E1"], r["D1"], r["azul1"], r["gris1"]]})
        cmp["Variación"] = cmp["Escenario"] - cmp["Base"]
        cmp["Variación %"] = cmp["Variación"] / cmp["Base"].replace(0, np.nan) * 100
        show_df(cmp.round(3))
        bs = r["by_scope"].reset_index()
        bs["alcance"] = "Alcance " + bs["alcance"].astype(str)
        fig = go.Figure()
        fig.add_bar(x=bs["alcance"], y=bs["emisiones_kg"], name="Base"); fig.add_bar(x=bs["alcance"], y=bs["sim_kg"], name="Escenario")
        fig.update_layout(barmode="group", title="Emisiones por alcance (t CO₂e)")
        show_fig(fig)
        st.caption("Supuestos: la eficiencia de agua reduce extracción, descarga y uso consuntivo en la misma proporción; "
                   "la reutilización reduce extracción y descarga en igual volumen (la huella azul no cambia por reutilizar); "
                   "la huella gris escala con el volumen descargado y con la carga contaminante. Resultados indicativos.")
        if st.button("💾 Guardar escenario para comparar"):
            row = dict(nombre=last["nombre"], **{k: (None if (isinstance(v, float) and np.isnan(v)) else v) for k, v in
                                               {"base_t": r["base_t"], "sim_t": r["sim_t"], "E0": r["E0"], "E1": r["E1"], "D0": r["D0"], "D1": r["D1"],
                                                "azul0": r["azul0"], "azul1": r["azul1"], "gris0": r["gris0"], "gris1": r["gris1"]}.items()})
            row["params"] = last["params"]
            db["escenarios"] = [e for e in db["escenarios"] if e["nombre"] != row["nombre"]] + [row]
            flash("success", f"Escenario «{row['nombre']}» guardado."); st.rerun()
    if db["escenarios"]:
        st.subheader("Escenarios guardados")
        t = pd.DataFrame([{k: v for k, v in e.items() if k != "params"} for e in db["escenarios"]])
        t["Δ emisiones (t)"] = t["sim_t"] - t["base_t"]
        show_df(t.round(2))
        show_fig(px.bar(t, x="nombre", y="sim_t", title="Emisiones por escenario (t CO₂e)"))
        with st.form("del_esc", clear_on_submit=True):
            s = st.selectbox("Escenario", [e["nombre"] for e in db["escenarios"]])
            if st.form_submit_button("🗑️ Eliminar escenario"):
                db["escenarios"] = [e for e in db["escenarios"] if e["nombre"] != s]
                flash("success", "Escenario eliminado."); st.rerun()


# ---------------------------------------------------------------- Plan de mejora
def page_plan(db):
    st.header("🛠️ Plan de mejora")
    pl = db["plan"]
    if len(pl):
        c = st.columns(4)
        c[0].metric("Medidas", len(pl)); c[1].metric("Avance promedio", fmt(pl["avance"].mean(), 0, " %"))
        c[2].metric("Presupuesto total", fmt(pl["presupuesto"].sum(), 0)); c[3].metric("Completadas", int((pl["estado"] == "Completada").sum()))
        show_df(pl)
        show_fig(px.bar(pl, x="avance", y="medida", orientation="h", color="estado", range_x=[0, 100], title="Avance por medida (%)"))
    else:
        st.info("Aún no hay medidas registradas.")
    t1, t2, t3 = st.tabs(["Nueva medida", "Registrar avance", "Eliminar"])
    with t1:
        with st.form("form_plan", clear_on_submit=True):
            medida = st.text_input("Medida")
            objetivo = st.text_input("Objetivo")
            c1, c2, c3 = st.columns(3)
            ind = c1.text_input("Indicador (con unidad)")
            meta = c2.number_input("Meta", step=1.0, format="%.2f")
            actual = c3.number_input("Valor actual del indicador", step=1.0, format="%.2f")
            c4, c5, c6 = st.columns(3)
            resp = c4.text_input("Responsable")
            pres = c5.number_input("Presupuesto", min_value=0.0, step=100.0)
            mon = c6.selectbox("Moneda", ["PEN", "USD", "EUR", "Otra"])
            c7, c8, c9 = st.columns(3)
            fi = c7.date_input("Inicio", value=date.today())
            ff = c8.date_input("Fin previsto", value=date.today())
            area = c9.selectbox("Área", ["Energía", "Combustibles", "Agua", "Residuos", "Refrigerantes", "Transporte", "Otra"])
            if st.form_submit_button("➕ Agregar medida", type="primary"):
                errs = []
                if not medida.strip() or not objetivo.strip() or not ind.strip() or not resp.strip():
                    errs.append("Medida, objetivo, indicador y responsable son obligatorios.")
                if ff < fi:
                    errs.append("La fecha fin no puede ser anterior al inicio.")
                if len(pl[pl["medida"].str.lower() == medida.strip().lower()]):
                    errs.append("Ya existe una medida con ese nombre.")
                if errs:
                    errors_box(errs)
                else:
                    row = dict(id=next_id(pl, "PL-"), medida=medida.strip(), objetivo=objetivo.strip(), indicador=ind.strip(),
                               meta=meta, valor_actual=actual, responsable=resp.strip(), presupuesto=pres, moneda=mon,
                               fecha_inicio=fi.isoformat(), fecha_fin=ff.isoformat(), avance=0.0, estado="Planificada", area=area)
                    db["plan"] = normalize("plan", pd.concat([pl, pd.DataFrame([row])]))
                    flash("success", "Medida agregada."); st.rerun()
    with t2:
        if pl.empty:
            st.caption("No hay medidas.")
        else:
            with st.form("form_avance"):
                sel = st.selectbox("Medida", pl["id"].tolist(), format_func=lambda i: f"{i} · {pl.set_index('id').loc[i, 'medida']}")
                row = pl[pl["id"] == sel].iloc[0]
                c1, c2, c3 = st.columns(3)
                av = c1.slider("Avance (%)", 0, 100, int(row["avance"]))
                est = c2.selectbox("Estado", PLAN_STATES, index=PLAN_STATES.index(row["estado"]) if row["estado"] in PLAN_STATES else 0)
                val = c3.number_input("Valor actual del indicador", value=float(0 if pd.isna(row["valor_actual"]) else row["valor_actual"]), format="%.2f")
                if st.form_submit_button("💾 Actualizar avance", type="primary"):
                    if av == 100:
                        est = "Completada"
                    i = pl.index[pl["id"] == sel][0]
                    db["plan"].loc[i, ["avance", "estado", "valor_actual"]] = [float(av), est, val]
                    db["plan"] = normalize("plan", db["plan"])
                    flash("success", "Avance actualizado."); st.rerun()
    with t3:
        delete_form(db, "plan", lambda r: f"{r['id']} · {r['medida']}", "plan")


# ---------------------------------------------------------------- Informes
def page_reports(db, base):
    st.header("📄 Informes")
    r = global_filters(db, base, "rep")
    if r is None:
        return
    S, rng_ = r
    st.caption("Los informes incluyen datos empresariales, metodología, factores, cálculos, resultados, gráficos y conclusiones "
               "para el filtro seleccionado.")
    c1, c2 = st.columns(2)
    if c1.button("⚙️ Generar informe PDF", type="primary"):
        try:
            st.session_state["rep_pdf"] = build_pdf(db, base, S)
        except Exception as e:  # noqa: BLE001
            st.error(f"No se pudo generar el PDF: {e}")
    if c2.button("⚙️ Generar informe Excel", type="primary"):
        try:
            st.session_state["rep_xlsx"] = build_excel(db, base, S)
        except Exception as e:  # noqa: BLE001
            st.error(f"No se pudo generar el Excel: {e}")
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    if "rep_pdf" in st.session_state:
        c1.download_button("⬇️ Descargar PDF", st.session_state["rep_pdf"], f"eco_pyme_informe_{stamp}.pdf", "application/pdf")
    if "rep_xlsx" in st.session_state:
        c2.download_button("⬇️ Descargar Excel", st.session_state["rep_xlsx"], f"eco_pyme_informe_{stamp}.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.subheader("Vista previa de conclusiones")
    for c in build_conclusions(db, S):
        st.markdown(f"- {c}")


# ---------------------------------------------------------------- Datos y calidad
def page_data(db, base):
    st.header("🗄️ Datos, respaldo y calidad")
    st.error("⚠️ Los datos se guardan solo en la sesión del navegador (st.session_state). Se pierden al cerrar o recargar la "
             "página. Exporte un respaldo JSON o Excel con frecuencia.")
    t1, t2, t3 = st.tabs(["Respaldo", "Calidad de datos", "Verificación de cálculos"])
    with t1:
        c1, c2 = st.columns(2)
        stamp = datetime.now().strftime("%Y%m%d_%H%M")
        c1.download_button("⬇️ Exportar respaldo JSON", db_to_json(db), f"eco_pyme_respaldo_{stamp}.json", "application/json")
        c2.download_button("⬇️ Exportar respaldo Excel", db_to_excel(db), f"eco_pyme_respaldo_{stamp}.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.subheader("Importar respaldo (reemplaza los datos actuales)")
        up = st.file_uploader("Archivo .json o .xlsx", type=["json", "xlsx"], key=f"up_{st.session_state.get('up_n', 0)}")
        if st.button("📥 Importar", disabled=up is None):
            try:
                new = db_from_json(up.getvalue().decode("utf-8")) if up.name.lower().endswith(".json") else db_from_excel(up.getvalue())
                st.session_state["db"] = new
                st.session_state["up_n"] = st.session_state.get("up_n", 0) + 1
                for k in ("rep_pdf", "rep_xlsx", "sim_last"):
                    st.session_state.pop(k, None)
                flash("success", "Respaldo importado correctamente.")
                st.rerun()
            except Exception as e:  # noqa: BLE001
                st.error(f"No se pudo importar: {e}")
        st.subheader("Restablecer")
        c1, c2 = st.columns(2)
        with c1.form("f_demo"):
            ok = st.checkbox("Confirmo: reemplazar todo por los datos de demostración")
            if st.form_submit_button("🔄 Cargar datos de demostración") and ok:
                st.session_state["db"] = build_demo(); flash("success", "Datos de demostración cargados."); st.rerun()
        with c2.form("f_clear"):
            ok = st.checkbox("Confirmo: vaciar todos los datos (se conservan los factores demostrativos)")
            if st.form_submit_button("🧹 Vaciar datos") and ok:
                st.session_state["db"] = build_empty(); flash("success", "Datos vaciados."); st.rerun()
    with t2:
        rep = quality_report(db, base)
        for lvl, msg, df in rep:
            {"ok": st.success, "warning": st.warning, "error": st.error}[lvl](msg)
            if df is not None and len(df):
                with st.expander("Ver detalle"):
                    show_df(df)
        a = base["carbon"]
        if len(a):
            show_fig(px.pie(a.groupby("calidad").size().reset_index(name="n"), names="calidad", values="n", hole=.4,
                            title="Actividades por calidad de dato"))
    with t3:
        if st.button("▶️ Ejecutar pruebas de cálculo"):
            res = self_tests()
            ok_n = sum(1 for _, ok, _ in res if ok)
            (st.success if ok_n == len(res) else st.error)(f"{ok_n}/{len(res)} pruebas superadas")
            show_df(pd.DataFrame([{"prueba": n, "resultado": "✅" if o else "❌"} for n, o, _ in res]))


# ---------------------------------------------------------------- Main
CSS = """
<style>
[data-testid="stSidebar"]{background:linear-gradient(180deg,#0f3d2e 0%,#1b5e47 60%,#14506b 100%);}
[data-testid="stSidebar"] *{color:#eaf6ef !important;}
.eco-hero{background:linear-gradient(90deg,#2E7D5B,#1F77B4);padding:14px 22px;border-radius:12px;color:#fff;margin-bottom:10px;}
.eco-hero h2{margin:0;color:#fff;font-size:1.5rem;} .eco-hero p{margin:2px 0 0;opacity:.92;font-size:.9rem;}
div[data-testid="stMetric"]{background:#f3faf6;border:1px solid #d4eadf;border-radius:10px;padding:8px 12px;}
div[data-testid="stMetric"] *{color:#14392b !important;}
</style>
"""
PAGES = ["Perfil empresarial", "Huella de carbono", "Huella hídrica", "Factores", "Dashboard", "Estadística",
         "Simulador", "Plan de mejora", "Informes", "Datos y calidad"]


def main():
    st.set_page_config(page_title="ECO PYME", page_icon="🌿", layout="wide")
    st.markdown(CSS, unsafe_allow_html=True)
    if "db" not in st.session_state:
        st.session_state["db"] = build_demo()
    db = st.session_state["db"]
    with st.sidebar:
        st.markdown("## 🌿 ECO PYME")
        st.caption("Huella de carbono e hídrica para PYMES")
        page = st.radio("Navegación", PAGES, label_visibility="collapsed")
        st.divider()
        st.caption("⚠️ Datos solo en la sesión del navegador: exporte un respaldo en *Datos y calidad*.")
        st.caption("GHG Protocol · ISO 14064-1 · IPCC · WFN · ISO 14046")
    emp = db["empresa"]
    st.markdown(f"<div class='eco-hero'><h2>ECO PYME</h2><p>{escape(emp.get('nombre') or 'Empresa sin nombre')} · "
                f"{escape(emp.get('actividad') or '')}</p></div>", unsafe_allow_html=True)
    show_flash()
    base = compute_base(db)
    if page == "Perfil empresarial":
        page_profile(db)
    elif page == "Huella de carbono":
        page_carbon(db, base)
    elif page == "Huella hídrica":
        page_water(db, base)
    elif page == "Factores":
        page_factors(db)
    elif page == "Dashboard":
        page_dashboard(db, base)
    elif page == "Estadística":
        page_stats(db, base)
    elif page == "Simulador":
        page_simulator(db, base)
    elif page == "Plan de mejora":
        page_plan(db)
    elif page == "Informes":
        page_reports(db, base)
    else:
        page_data(db, base)


if __name__ == "__main__":
    main()
