# -*- coding: utf-8 -*-
"""
Created on Mon Nov 30 17:24:07 2026

@author: river
"""

# -*- coding: utf-8 -*-
"""
Reporte automatizado en PDF - Bitácora digital de tanques móviles (Power Apps)

Lee la exportación de la lista de SharePoint (.xlsx), limpia los datos, calcula
indicadores de uso y de calidad de datos, genera gráficos (calendarios con
calplot + gráficos de barras con matplotlib) y arma un PDF con reportlab.

Novedades de esta versión
-------------------------
1. Calidad de datos: revisión de los guardados simultáneos (la app guarda 3
   registros a la vez y los 3 tanques deben ser distintos).
2. Gráfico de limpiezas y desinfecciones (total y a lo largo del tiempo).
3. Gráficos de pastel de retornos y de tanques en 7 días o menos vs. más de 7
   días, y diagrama de caja de los tiempos entre registros del mismo tanque.
4. Porcentaje de retornos y de tanques en periodo de 7 días o menos / más de
   7 días (contexto), también en el cuadro de indicadores de la primera página.
5. Objetivo 4: cumplimiento de metas de reducción (agua DI, sanitizante, ciclos de
   desinfección, tiempo de consulta) y estimación con la base.
"""

import re
import tempfile
import textwrap
import unicodedata
from datetime import datetime, time as dtime
from pathlib import Path

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from scipy import stats

from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.lib.utils import ImageReader
from reportlab.platypus import (Image, KeepTogether, PageBreak, Paragraph,
                                SimpleDocTemplate, Spacer, Table, TableStyle)

# =============================================================================
# CONFIGURACIÓN
# =============================================================================
RUTA_EXCEL = Path("Tanques CL.xlsx")
CARPETA_SALIDA = Path(".")

TITULO = "Bitácora digital de tanques móviles"
SUBTITULO = "Reporte de uso de la aplicación y calidad de los datos"

# Criterios de análisis
UMBRAL_DUPLICADO_H = 1        # registros del mismo tanque separados por menos de X h = probable captura duplicada
UMBRAL_REPROCESO_H = 24       # registros del mismo tanque separados por menos de X h = intervalo corto a revisar
MAX_SESION_MIN = 120          # sesiones más largas que esto se consideran no confiables (sesión abierta)
UMBRAL_CIERRE_REPETIDO = 10   # una misma hora de cierre repetida >= X veces se considera posible edición masiva

# --- Vigencia / retorno de tanques (contexto) ---
UMBRAL_VIGENCIA_DIAS = 7      # periodo de referencia entre registros consecutivos de un mismo tanque
USAR_DIAS_HABILES = False     # False = días naturales (como la línea base 0-7 días);
                              # True  = días hábiles lun-vie (como dice la URS: "siete días hábiles")
EXCLUIR_DUPLICADOS_VIGENCIA = True   # True = no cuenta como retorno lo que está a menos de UMBRAL_DUPLICADO_H

# --- Guardado simultáneo ---
TAMANO_LOTE = 3               # la app guarda 3 registros a la vez (3 tanques distintos)
TOL_LOTE_SEG = 2              # registros del mismo usuario separados <= X segundos = mismo guardado

# --- Gráfico de limpiezas y desinfecciones ---
GRANULARIDAD_TIPO = "W"       # "D" = diario, "W" = semanal, "M" = mensual

# --- Objetivo 4: contribución del sistema a la eficiencia del proceso CIP ---
OBJETIVO_4 = ("Evaluar la contribución del sistema digital a la eficiencia del proceso de limpieza CIP "
              "mediante el análisis de los registros de lavado y la estimación de la proporción de ciclos "
              "en los que sería posible reducir el consumo de agua y detergente.")
PILOTO_MESES = 3              # duración de la prueba piloto de la que salen los resultados
PALABRA_DESINFECCION = "desinfec"   # un tipo de limpieza que contenga esto = receta CON desinfección;
                                    # cualquier otro tipo = receta SIN desinfección
# Datos de la tabla de indicadores del proyecto (reducciones anuales absolutas)
INDICADORES_OBJ4 = [
    {"nombre": "Consumo de sanitizante", "unidad": "kg/año", "base": 1950, "meta_abs": 643, "res_abs": 858},
    {"nombre": "Consumo de agua DI por ciclo CIP", "unidad": "m³/año", "base": 46.91, "meta_abs": 15.48, "res_abs": 20.64},
    {"nombre": "Ciclos de desinfección", "unidad": "ciclos/año", "base": 2311, "meta_abs": 763, "res_abs": 1017},
]
# Tiempo de consulta del estado de un tanque (segundos): línea base 12 min, meta 5 min, resultado 12 s
TIEMPO_CONSULTA = {"base_s": 12 * 60, "meta_s": 5 * 60, "res_s": 12}

# Unifica nombres escritos de forma distinta (edita o deja vacío)
ALIAS_USUARIOS = {
    "Dalia Itzel Coss Lopez": "Coss Lopez, Dalia Itzel",
}

# =============================================================================
# CONSTANTES AUXILIARES
# =============================================================================
COL_PRIM_HEX = "#1F4E79"
COL_PRIM = colors.HexColor(COL_PRIM_HEX)
COL_SEC = "#7FB3D5"
COL_ALERTA = "#E59866"
COLORES_TIPO = ["#1F4E79", "#7FB3D5", "#E59866", "#A9CCE3"]
ETQ_DIAS = "días hábiles" if USAR_DIAS_HABILES else "días"

MESES = {"ene": 1, "feb": 2, "mar": 3, "abr": 4, "may": 5, "jun": 6, "jul": 7,
         "ago": 8, "sep": 9, "sept": 9, "oct": 10, "nov": 11, "dic": 12}
MESES_NOMBRE = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
                "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
MESES_ABR = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep",
             "Oct", "Nov", "Dic"]
DIAS = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"]

COLUMNAS_REQUERIDAS = ["Fecha_Registro", "Hora_Registro", "Número_TM",
                       "Tipo_limpieza", "Registro_Usuario",
                       "Hora_Inicio de sesion", "Hora_Cierre de sesion"]


def _pct(k, n):
    """Porcentaje en texto; 'n/d' si la base es cero."""
    return f"{k / n:.1%}" if n else "n/d"


# =============================================================================
# 1) LECTURA Y LIMPIEZA
# =============================================================================
def _parse_fecha(valor):
    """Convierte '04-ago-2026' / '17-Sep-2026' (o fechas reales) a Timestamp."""
    if pd.isna(valor):
        return pd.NaT
    if isinstance(valor, (pd.Timestamp, datetime)):
        return pd.Timestamp(valor).normalize()
    m = re.match(r"^\s*(\d{1,2})[-/ ]([A-Za-zñÑ]+)\.?[-/ ](\d{4})\s*$", str(valor))
    if not m:
        return pd.to_datetime(valor, errors="coerce", dayfirst=True)
    dia, mes, anio = m.groups()
    n = MESES.get(mes.lower()) or MESES.get(mes.lower()[:3])
    return pd.Timestamp(int(anio), n, int(dia)) if n else pd.NaT


def _parse_hora(valor):
    """Convierte '10:56:25 AM' (o a. m./p. m., o 24 h) a datetime.time."""
    if pd.isna(valor):
        return None
    if isinstance(valor, datetime):
        return valor.time()
    if isinstance(valor, dtime):
        return valor
    t = str(valor).strip().upper()
    for a, b in (("A. M.", "AM"), ("P. M.", "PM"), ("A.M.", "AM"), ("P.M.", "PM")):
        t = t.replace(a, b)
    t = re.sub(r"\s+", " ", t)
    for fmt in ("%I:%M:%S %p", "%I:%M %p", "%H:%M:%S", "%H:%M"):
        try:
            return datetime.strptime(t, fmt).time()
        except ValueError:
            continue
    return None


def _combinar(fechas, horas):
    salida = []
    for f, h in zip(fechas, horas):
        t = _parse_hora(h)
        salida.append(datetime.combine(f.date(), t) if (pd.notna(f) and t) else pd.NaT)
    return pd.Series(pd.to_datetime(salida), index=fechas.index)


def _limpiar_usuario(nombre):
    n = re.sub(r"\s+", " ", str(nombre)).strip()
    n = re.sub(r"\s+,", ",", n)
    return ALIAS_USUARIOS.get(n, n)


def asignar_lotes(df):
    """
    Identifica los guardados simultáneos: registros del mismo usuario cuya hora de
    registro difiere TOL_LOTE_SEG segundos o menos forman un 'lote'. En cada lote
    (normalmente de 3 registros) los tanques deben ser distintos.
    """
    d = df.sort_values(["usuario", "t_registro"])
    brecha = d.groupby("usuario")["t_registro"].diff().dt.total_seconds()
    nuevo = brecha.isna() | (brecha > TOL_LOTE_SEG)
    df["lote"] = nuevo.cumsum().reindex(df.index)
    g = df.groupby("lote")["tm"]
    df["lote_n"] = g.transform("size")
    df["q_tanque_repetido_lote"] = g.transform(lambda s: s.duplicated(keep=False)).astype(bool)
    df["q_lote_excede"] = df["lote_n"] > TAMANO_LOTE
    return df


def cargar_datos(ruta):
    df = pd.read_excel(ruta, sheet_name=0)
    df.columns = [re.sub(r"\s+", " ", str(c)).strip().replace(" _", "_")
                  for c in df.columns]
    faltan = [c for c in COLUMNAS_REQUERIDAS if c not in df.columns]
    if faltan:
        raise KeyError(f"Faltan columnas en el Excel: {faltan}")
    if "ID" in df.columns:
        df = df.drop_duplicates(subset="ID")

    df["fecha"] = df["Fecha_Registro"].map(_parse_fecha)
    df["t_registro"] = _combinar(df["fecha"], df["Hora_Registro"])
    df["t_inicio"] = _combinar(df["fecha"], df["Hora_Inicio de sesion"])
    df["t_cierre"] = _combinar(df["fecha"], df["Hora_Cierre de sesion"])
    df["tm"] = pd.to_numeric(df["Número_TM"], errors="coerce")
    df["tipo"] = df["Tipo_limpieza"].astype(str).str.strip()
    df["usuario"] = df["Registro_Usuario"].map(_limpiar_usuario)
    df = df.dropna(subset=["fecha", "t_registro", "tm"]).copy()
    df["tm"] = df["tm"].astype(int)

    # --- banderas de calidad de la sesión ---
    df["dur_min"] = (df["t_cierre"] - df["t_inicio"]).dt.total_seconds() / 60
    rep = df["Hora_Cierre de sesion"].map(df["Hora_Cierre de sesion"].value_counts())
    df["q_sin_inicio"] = df["t_inicio"].isna()
    df["q_sin_cierre"] = df["t_cierre"].isna()
    df["q_cierre_masivo"] = rep.fillna(0) >= UMBRAL_CIERRE_REPETIDO
    df["q_sesion_larga"] = df["dur_min"] > MAX_SESION_MIN
    df["q_dur_negativa"] = df["dur_min"] < 0
    df["sesion_confiable"] = ~(df[["q_sin_inicio", "q_sin_cierre", "q_cierre_masivo",
                                   "q_sesion_larga", "q_dur_negativa"]].any(axis=1))
    df = df.sort_values("t_registro").reset_index(drop=True)

    # --- banderas de guardado simultáneo (3 registros, 3 tanques distintos) ---
    return asignar_lotes(df)


# =============================================================================
# 2) INDICADORES
# =============================================================================
def _dias_entre(t0, t1):
    """Días entre dos series de fechas-hora (naturales, o hábiles si USAR_DIAS_HABILES)."""
    if USAR_DIAS_HABILES:
        a = t0.to_numpy().astype("datetime64[D]")
        b = t1.to_numpy().astype("datetime64[D]")
        return pd.Series(np.busday_count(a, b).astype(float), index=t1.index)
    return (t1 - t0).dt.total_seconds() / 86400


def _resumen_lotes(df):
    """Una fila por guardado simultáneo: cuántos registros y qué tanques."""
    def _lista(s):
        return ", ".join(str(int(x)) for x in s)

    def _repetidos(s):
        return ", ".join(str(int(k)) for k, v in s.value_counts().items() if v > 1)

    lotes = df.groupby("lote").agg(
        t_registro=("t_registro", "min"), usuario=("usuario", "first"),
        n=("tm", "size"), n_unicos=("tm", "nunique"),
        tanques=("tm", _lista), repetidos=("tm", _repetidos))
    return lotes.sort_values("t_registro")


def _num(x):
    """Número con separador de miles y hasta 2 decimales sin ceros sobrantes."""
    return f"{x:,.2f}".rstrip("0").rstrip(".")


def _u(unidad):
    """Unidad apta para Paragraph de reportlab (m³ -> m con superíndice)."""
    return unidad.replace("m³", "m<super>3</super>")


def _con_desinfeccion(tipo):
    t = unicodedata.normalize("NFD", str(tipo).lower())
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    return PALABRA_DESINFECCION in t


def calcular_objetivo4(df):
    """
    Objetivo 4: cumplimiento de metas con los resultados del piloto, en valores absolutos
    (consumo anual: línea base, consumo meta y consumo obtenido) y en porcentaje de reducción,
    más un contraste con la proporción observada en la base de registros.
    La proporción de registros con receta sin desinfección es el KPI 'Ciclos de desinfección':
    registros con receta sin desinfección / total de registros evaluados.
    """
    con = df["tipo"].map(_con_desinfeccion)
    n, k = len(df), int((~con).sum())
    p = k / n if n else np.nan
    lo, hi = _wilson(k, n)

    def _fila(nombre, unidad, base, meta_abs, res_abs, **extra):
        return {"nombre": nombre, "unidad": unidad, "base": base,
                "meta_abs": meta_abs, "res_abs": res_abs,              # reducciones (ganancia)
                "meta_cons": base - meta_abs, "res_cons": base - res_abs,  # consumos resultantes
                "meta_pct": meta_abs / base, "res_pct": res_abs / base,
                "cumplimiento": res_abs / meta_abs, **extra}

    filas = []
    for ind in INDICADORES_OBJ4:
        b = ind["base"]
        filas.append(_fila(ind["nombre"], ind["unidad"], b, ind["meta_abs"], ind["res_abs"],
                           est_abs=b * p, est_lo=b * lo, est_hi=b * hi))
    t = TIEMPO_CONSULTA
    consulta = {"base_s": t["base_s"], "meta_s": t["meta_s"], "res_s": t["res_s"],
                "red_meta": 1 - t["meta_s"] / t["base_s"], "red_res": 1 - t["res_s"] / t["base_s"]}
    fila_t = _fila("Tiempo de consulta del estado de un tanque", "s", t["base_s"],
                   t["base_s"] - t["meta_s"], t["base_s"] - t["res_s"])
    return {"n": n, "k_sin": k, "p": p, "lo": lo, "hi": hi, "filas": filas, "todos": filas + [fila_t],
            "consulta": consulta,
            "tipos_con": sorted(df.loc[con, "tipo"].unique()),
            "tipos_sin": sorted(df.loc[~con, "tipo"].unique())}


def calcular(df):
    m = {"n": len(df)}
    m["n_tm"] = df["tm"].nunique()
    m["f_ini"], m["f_fin"] = df["fecha"].min(), df["fecha"].max()
    m["dias_activos"] = df["fecha"].nunique()
    m["dias_periodo"] = (m["f_fin"] - m["f_ini"]).days + 1
    m["n_usuarios"] = df["usuario"].nunique()

    m["por_dia"] = df.groupby("fecha").size()
    m["por_mes"] = df.groupby([df["fecha"].dt.year, df["fecha"].dt.month]).size()
    m["tipos"] = df["tipo"].value_counts()
    m["por_tm"] = df.groupby("tm").size().sort_values(ascending=False)
    m["usuario_tipo"] = (df.groupby(["usuario", "tipo"]).size().unstack(fill_value=0)
                         .assign(total=lambda x: x.sum(axis=1))
                         .sort_values("total", ascending=False))
    m["por_diasem"] = df.groupby(df["fecha"].dt.weekday).size().reindex(range(7), fill_value=0)
    m["por_hora"] = df.groupby(df["t_registro"].dt.hour).size().reindex(range(24), fill_value=0)

    # --- intervalos entre registros consecutivos del mismo tanque ---
    d = df.sort_values(["tm", "t_registro"]).copy()
    d["t_prev"] = d.groupby("tm")["t_registro"].shift()
    d["h_prev"] = (d["t_registro"] - d["t_prev"]).dt.total_seconds() / 3600
    d["tipo_prev"] = d.groupby("tm")["tipo"].shift()
    con_prev = d.dropna(subset=["h_prev"]).copy()
    con_prev["dias_prev"] = _dias_entre(con_prev["t_prev"], con_prev["t_registro"])
    m["intervalos"] = con_prev
    m["dup"] = con_prev[con_prev["h_prev"] < UMBRAL_DUPLICADO_H]
    m["corto"] = con_prev[(con_prev["h_prev"] >= UMBRAL_DUPLICADO_H)
                          & (con_prev["h_prev"] < UMBRAL_REPROCESO_H)]
    m["corto_mismo_tipo"] = int((m["corto"]["tipo"] == m["corto"]["tipo_prev"]).sum())
    m["mediana_intervalo_dias"] = con_prev["h_prev"].median() / 24 if len(con_prev) else np.nan

    # --- retorno de tanques: 7 días o menos vs. más de 7 días (contexto) ---
    base = con_prev[con_prev["h_prev"] >= UMBRAL_DUPLICADO_H] if EXCLUIR_DUPLICADOS_VIGENCIA else con_prev
    base = base.assign(dentro=base["dias_prev"] <= UMBRAL_VIGENCIA_DIAS)
    n_v = len(base)
    n_dentro = int(base["dentro"].sum())
    vt = base.groupby("tm")["dentro"].agg(dentro="sum", total="size")
    vt["dentro"] = vt["dentro"].astype(int)
    vt["fuera"] = vt["total"] - vt["dentro"]
    m["vig"] = {"n": n_v, "dentro": n_dentro, "fuera": n_v - n_dentro, "n_tm": len(vt),
                "tm_todos_dentro": int((vt["fuera"] == 0).sum()),
                "tm_con_fuera": int((vt["fuera"] > 0).sum())}
    m["vig_tm"] = vt

    # --- guardados simultáneos ---
    lotes = _resumen_lotes(df)
    m["lotes"] = lotes
    m["lotes_res"] = {
        "total": len(lotes),
        "conformes": int(((lotes["n"] == TAMANO_LOTE) & (lotes["n_unicos"] == lotes["n"])).sum()),
        "repetidos": int((lotes["n_unicos"] < lotes["n"]).sum()),
        "menores": int((lotes["n"] < TAMANO_LOTE).sum()),
        "mayores": int((lotes["n"] > TAMANO_LOTE).sum()),
    }

    # --- calidad ---
    m["calidad"] = {
        "Sin hora de inicio de sesión": int(df["q_sin_inicio"].sum()),
        "Sin hora de cierre de sesión": int(df["q_sin_cierre"].sum()),
        "Cierre idéntico repetido (posible edición masiva)": int(df["q_cierre_masivo"].sum()),
        f"Sesión mayor a {MAX_SESION_MIN} min (posible sesión abierta)": int(df["q_sesion_larga"].sum()),
        "Duración negativa": int(df["q_dur_negativa"].sum()),
        "Tanque repetido dentro de un mismo guardado simultáneo": int(df["q_tanque_repetido_lote"].sum()),
        f"Guardado simultáneo con más de {TAMANO_LOTE} registros": int(df["q_lote_excede"].sum()),
    }
    m["n_confiables"] = int(df["sesion_confiable"].sum())
    m["obj4"] = calcular_objetivo4(df)
    m["estad"] = analisis_estadistico(df, m)
    return m


# =============================================================================
# 2b) ANÁLISIS ESTADÍSTICO EXPLORATORIO
# =============================================================================
def _p_txt(p):
    return "<0.001" if p < 0.001 else f"{p:.3f}"


def _wilson(k, n, z=1.96):
    """Intervalo de confianza de Wilson (95%) para una proporción."""
    if n == 0:
        return np.nan, np.nan
    p = k / n
    den = 1 + z ** 2 / n
    centro = (p + z ** 2 / (2 * n)) / den
    mitad = z * np.sqrt(p * (1 - p) / n + z ** 2 / (4 * n ** 2)) / den
    return centro - mitad, centro + mitad


def _boot_mediana(x, n_boot=5000, seed=42):
    """IC 95% de la mediana por bootstrap percentil."""
    rng = np.random.default_rng(seed)
    x = np.asarray(x)
    meds = np.median(rng.choice(x, size=(n_boot, len(x)), replace=True), axis=1)
    return np.percentile(meds, [2.5, 97.5])


def _chi2_tabla(tab, minimo=10):
    """Chi cuadrada de independencia con V de Cramér; usa solo filas con >= 'minimo' registros."""
    tab = tab[tab.sum(axis=1) >= minimo]
    tab = tab.loc[:, tab.sum() > 0]
    if tab.shape[0] < 2 or tab.shape[1] < 2:
        return None
    chi, p, gl, esp = stats.chi2_contingency(tab)
    n = tab.to_numpy().sum()
    v = float(np.sqrt(chi / (n * (min(tab.shape) - 1))))
    return chi, p, gl, v, bool((esp < 5).any())


def analisis_estadistico(df, m):
    e = {}
    ip = m["intervalos"]
    dias = m["por_dia"]

    # --- 1) Intervalos entre registros del mismo tanque (excluye probables duplicados) ---
    x = (ip.loc[ip["h_prev"] >= UMBRAL_DUPLICADO_H, "h_prev"] / 24).to_numpy()
    e["intervalos"] = []
    if len(x) >= 5:
        lo, hi = _boot_mediana(x)
        e["intervalos"] = [
            ("Intervalos analizados (sin probables duplicados)", f"{len(x)}"),
            ("Mediana (IC 95% bootstrap)", f"{np.median(x):.1f} días ({lo:.1f} a {hi:.1f})"),
            ("Media y desviación estándar", f"{x.mean():.1f} y {x.std(ddof=1):.1f} días"),
            ("Cuartiles P25 / P75", f"{np.percentile(x, 25):.1f} / {np.percentile(x, 75):.1f} días"),
            ("Percentil 90", f"{np.percentile(x, 90):.1f} días"),
            ("Máximo", f"{x.max():.1f} días"),
            ("Asimetría (valores mayores a 1 indican cola larga)", f"{stats.skew(x):.2f}"),
        ]

    # --- 2) Proporciones con IC 95% (Wilson) ---
    props = []

    def agregar(nombre, k, n):
        if n > 0:
            lo_, hi_ = _wilson(k, n)
            props.append((nombre, int(k), int(n), k / n, lo_, hi_))

    agregar(f'Registros de tipo "{m["tipos"].index[0]}"', m["tipos"].iloc[0], m["n"])
    agregar(f"Intervalos menores a {UMBRAL_REPROCESO_H} h (de registros con previo)",
            len(m["dup"]) + len(m["corto"]), len(ip))
    agregar(f"Probables duplicados (menos de {UMBRAL_DUPLICADO_H} h)", len(m["dup"]), len(ip))
    agregar(f"Retornos en {UMBRAL_VIGENCIA_DIAS} {ETQ_DIAS} o menos", m["vig"]["dentro"], m["vig"]["n"])
    agregar(f"Guardados simultáneos con tanque repetido", m["lotes_res"]["repetidos"], m["lotes_res"]["total"])
    agregar("Registros con sesión confiable", m["n_confiables"], m["n"])
    e["props"] = props

    # --- 3) Pruebas de hipótesis (nombre, pregunta, resultado, p, lectura) ---
    tests = []

    if len(dias) >= 5 and dias.mean() > 0:
        n = len(dias)
        idx = dias.var(ddof=1) / dias.mean()
        chi = (n - 1) * idx
        p = stats.chi2.sf(chi, n - 1)
        tests.append(("Índice de dispersión (varianza/media)",
                      "¿Los registros diarios varían más de lo esperable por azar (Poisson)?",
                      f"Índice = {idx:.1f}; Chi2 = {chi:.1f}, gl = {n - 1}", p,
                      "Sobredispersión: la captura diaria es muy irregular." if p < 0.05
                      else "Compatible con variación aleatoria."))

    grupos = [g_.to_numpy() for _, g_ in dias.groupby(dias.index.weekday) if len(g_) >= 2]
    if len(grupos) >= 2:
        H, p = stats.kruskal(*grupos)
        tests.append(("Kruskal-Wallis",
                      "¿Los registros por día difieren según el día de la semana?",
                      f"H = {H:.2f}, gl = {len(grupos) - 1}", p,
                      "Hay diferencias entre días de la semana." if p < 0.05
                      else "Sin evidencia de diferencias entre días (con pocos días por grupo)."))

    if len(dias) >= 5:
        orden = (dias.index - dias.index[0]).days
        rho, p = stats.spearmanr(orden, dias.values)
        tests.append(("Correlación de Spearman",
                      "¿Hay tendencia en los registros diarios a lo largo del periodo?",
                      f"rho = {rho:.2f}", p,
                      ("Tendencia a la baja." if rho < 0 else "Tendencia al alza.") if p < 0.05
                      else "Sin evidencia de tendencia monótona."))

    r = _chi2_tabla(pd.crosstab(df["usuario"], df["tipo"]))
    if r:
        chi, p, gl, v, aviso = r
        lect = (f"El tipo de limpieza difiere según el usuario (V de Cramer = {v:.2f})." if p < 0.05
                else "Sin evidencia de que el tipo dependa del usuario.")
        tests.append(("Chi cuadrada: usuario x tipo",
                      "¿El tipo de limpieza registrado depende del usuario? (usuarios con 10 o más registros)",
                      f"Chi2 = {chi:.1f}, gl = {gl}", p,
                      lect + (" Frecuencias esperadas menores a 5: interpretar con cautela." if aviso else "")))

    r = _chi2_tabla(pd.crosstab(df["fecha"].dt.weekday, df["tipo"]))
    if r:
        chi, p, gl, v, aviso = r
        lect = (f"El tipo de limpieza difiere según el día (V de Cramer = {v:.2f})." if p < 0.05
                else "Sin evidencia de que el tipo dependa del día de la semana.")
        tests.append(("Chi cuadrada: día x tipo",
                      "¿El tipo de limpieza registrado depende del día de la semana?",
                      f"Chi2 = {chi:.1f}, gl = {gl}", p,
                      lect + (" Frecuencias esperadas menores a 5: interpretar con cautela." if aviso else "")))

    if len(m["tipos"]) >= 2:
        t1, t2 = m["tipos"].index[:2]
        base = ip[ip["h_prev"] >= UMBRAL_DUPLICADO_H]
        a = (base.loc[base["tipo"] == t1, "h_prev"] / 24).to_numpy()
        b = (base.loc[base["tipo"] == t2, "h_prev"] / 24).to_numpy()
        if len(a) >= 5 and len(b) >= 5:
            U, p = stats.mannwhitneyu(a, b, alternative="two-sided")
            tests.append(("Mann-Whitney U",
                          f'¿El tiempo desde el registro anterior difiere entre "{t1}" y "{t2}"?',
                          f"U = {U:.0f}; medianas {np.median(a):.1f} vs {np.median(b):.1f} días", p,
                          "Los intervalos difieren según el tipo de limpieza." if p < 0.05
                          else "Sin evidencia de diferencia entre tipos."))
    e["tests"] = tests

    # --- 4) Gráfica de individuos (I) con rango móvil para registros por día ---
    e["ichart"] = None
    if len(dias) >= 6:
        mr = dias.diff().abs().dropna().mean()
        cl = dias.mean()
        e["ichart"] = {"cl": cl, "ucl": cl + 2.66 * mr, "lcl": max(0.0, cl - 2.66 * mr)}
        fuera = dias[(dias > e["ichart"]["ucl"]) | (dias < e["ichart"]["lcl"])]
        e["ichart"]["fuera"] = [(d, int(v)) for d, v in fuera.items()]
    return e


def _fmt_f(f):
    return f"{f.day:02d}/{f.month:02d}/{f.year}"


def generar_hallazgos(m):
    h = []
    h.append(f"Se analizaron {m['n']:,} registros de {m['n_tm']} tanques móviles entre el "
             f"{_fmt_f(m['f_ini'])} y el {_fmt_f(m['f_fin'])} ({m['dias_activos']} días con captura).")
    tipos = "; ".join(f"{k}: {v} ({v / m['n']:.0%})" for k, v in m["tipos"].items())
    h.append(f"Tipo de limpieza registrada: {tipos}.")
    meses = "; ".join(f"{MESES_NOMBRE[mes - 1]} {anio}: {v}" for (anio, mes), v in m["por_mes"].items())
    dia_max = m["por_dia"].idxmax()
    h.append(f"Registros por mes: {meses}. El día de mayor captura fue el {_fmt_f(dia_max)} "
             f"con {m['por_dia'].max()} registros.")
    top5 = m["usuario_tipo"]["total"].head(5).sum() / m["n"]
    h.append(f"{m['n_usuarios']} usuarios registraron en la app; los 5 con mayor captura concentran "
             f"{top5:.0%} de los registros.")

    v = m["vig"]
    if v["n"]:
        h.append(f"Retorno de tanques (contexto): de {v['n']} retornos, {v['dentro']} ({_pct(v['dentro'], v['n'])}) "
                 f"ocurrieron en {UMBRAL_VIGENCIA_DIAS} {ETQ_DIAS} o menos y {v['fuera']} "
                 f"({_pct(v['fuera'], v['n'])}) en más de {UMBRAL_VIGENCIA_DIAS} {ETQ_DIAS}. "
                 f"De {v['n_tm']} tanques con retorno, {v['tm_con_fuera']} ({_pct(v['tm_con_fuera'], v['n_tm'])}) "
                 f"tuvieron al menos un retorno en más de {UMBRAL_VIGENCIA_DIAS} {ETQ_DIAS}.")

    n_corto = len(m["dup"]) + len(m["corto"])
    h.append(f"{n_corto} registros ocurren a menos de {UMBRAL_REPROCESO_H} h del registro anterior del "
             f"mismo tanque: {len(m['dup'])} a menos de {UMBRAL_DUPLICADO_H} h (probables capturas "
             f"duplicadas) y {len(m['corto'])} entre {UMBRAL_DUPLICADO_H} y {UMBRAL_REPROCESO_H} h, de "
             f"los cuales {m['corto_mismo_tipo']} repiten el mismo tipo de limpieza. La mediana entre "
             f"registros consecutivos de un mismo tanque es de {m['mediana_intervalo_dias']:.1f} días.")

    L = m["lotes_res"]
    h.append(f"Guardado simultáneo: de {L['total']} guardados detectados, {L['conformes']} "
             f"({_pct(L['conformes'], L['total'])}) tienen {TAMANO_LOTE} registros con tanques distintos; "
             f"{L['repetidos']} ({_pct(L['repetidos'], L['total'])}) repiten algún tanque "
             f"({m['calidad']['Tanque repetido dentro de un mismo guardado simultáneo']} registros afectados) y "
             f"{L['mayores']} contienen más de {TAMANO_LOTE} registros.")

    o4 = m["obj4"]
    sup = (sum(r["res_abs"] >= r["meta_abs"] for r in o4["filas"])
           + int(o4["consulta"]["res_s"] <= o4["consulta"]["meta_s"]))
    h.append(f"Objetivo 4 (sección 7): con los datos del piloto de {PILOTO_MESES} meses, {sup} de "
             f"{len(o4['filas']) + 1} indicadores (consumo, ciclos y tiempo de consulta) alcanzan o superan su meta. "
             f"En esta base, {o4['p']:.1%} de los registros ({o4['k_sin']} de {o4['n']}) corresponden a una "
             f"receta sin desinfección, es decir, ciclos donde sería posible reducir agua y detergente.")
    h.append(f"{m['n_confiables']} de {m['n']} registros ({m['n_confiables'] / m['n']:.0%}) tienen datos de "
             f"sesión confiables. Las incidencias de calidad no son excluyentes entre sí (ver tabla).")
    tests = m["estad"]["tests"]
    if tests:
        sig = [t[0] for t in tests if t[3] < 0.05]
        h.append(f"Análisis estadístico exploratorio (sección 6): {len(sig)} de {len(tests)} pruebas "
                 f"resultaron significativas (p < 0.05)" + (f": {'; '.join(sig)}." if sig else "."))
    h.append("La base no incluye consumo de agua, receta CIP ni producto previo, por lo que este reporte "
             "mide uso y frecuencia de registro, no ahorro de agua. Un intervalo corto es un indicio a "
             "validar con el personal de lavado, no una prueba de re-lavado evitable.")
    return h


# =============================================================================
# 3) GRÁFICOS
# =============================================================================
def _guardar(fig, ruta):
    fig.savefig(ruta, dpi=200, bbox_inches="tight")
    plt.close(fig)
    return ruta


def _calendario_matplotlib(serie, titulo, ruta, cmap):
    """Alternativa si calplot no está instalado o falla: mapa de calor tipo calendario."""
    ini = serie.index.min() - pd.Timedelta(days=serie.index.min().weekday())
    fin = serie.index.max() + pd.Timedelta(days=6 - serie.index.max().weekday())
    dias = pd.date_range(ini, fin)
    n_sem = len(dias) // 7
    mat = np.full((7, n_sem), np.nan)
    for i, dia in enumerate(dias):
        if dia in serie.index:
            mat[dia.weekday(), i // 7] = serie[dia]
    fig, ax = plt.subplots(figsize=(max(7, n_sem * 0.6 + 2), 3.0))
    cm = plt.get_cmap(cmap).copy()
    cm.set_bad("whitesmoke")
    im = ax.imshow(np.ma.masked_invalid(mat), cmap=cm, aspect="equal", vmin=0)
    for (r, c), v in np.ndenumerate(mat):
        if not np.isnan(v):
            ax.text(c, r, f"{int(v)}", ha="center", va="center", fontsize=6)
    for j in range(n_sem):
        d0 = dias[j * 7]
        if j == 0 or d0.month != dias[(j - 1) * 7].month:
            ax.text(j, -0.9, MESES_ABR[d0.month - 1], fontsize=8, ha="left")
    ax.set_yticks(range(7))
    ax.set_yticklabels(DIAS, fontsize=7)
    ax.set_xticks([])
    for s in ax.spines.values():
        s.set_visible(False)
    ax.set_title(titulo, fontsize=10, pad=18)
    fig.colorbar(im, ax=ax, shrink=0.7, pad=0.01)
    return _guardar(fig, ruta)


def calendario(serie, titulo, ruta, cmap="YlGn"):
    """Calendario de actividad con calplot (con alternativa en matplotlib)."""
    serie = serie[serie > 0]  # los días sin actividad quedan en gris
    try:
        import calplot
        fig, _ = calplot.calplot(serie, cmap=cmap, suptitle=titulo, colorbar=True,
                                 how="sum", figsize=(11, 2.8), fillcolor="whitesmoke")
        return _guardar(fig, ruta)
    except Exception as e:  # calplot ausente o incompatible con la versión de pandas/matplotlib
        print(f"  [aviso] calplot no disponible ({type(e).__name__}: {e}). "
              f"Se usa el calendario alternativo en matplotlib.")
        return _calendario_matplotlib(serie, titulo, ruta, cmap)


def grafico_tipos(df, m, ruta):
    """Limpiezas vs. desinfecciones: total (izquierda) y a lo largo del tiempo (derecha)."""
    tipos = list(m["tipos"].index)
    periodo = df["fecha"].dt.to_period(GRANULARIDAD_TIPO).dt.start_time
    tab = pd.crosstab(periodo, df["tipo"]).reindex(columns=tipos, fill_value=0)
    nombre_per = {"D": "día", "W": "semana (inicio lunes)", "M": "mes"}.get(GRANULARIDAD_TIPO, "periodo")
    fmt = "%m/%Y" if GRANULARIDAD_TIPO == "M" else "%d/%m"

    fig, (a1, a2) = plt.subplots(1, 2, figsize=(10, 3.6), gridspec_kw={"width_ratios": [1, 2.3]})
    colores = [COLORES_TIPO[i % len(COLORES_TIPO)] for i in range(len(tipos))]
    a1.bar(tipos, m["tipos"].values, color=colores)
    for i, v in enumerate(m["tipos"].values):
        a1.text(i, v, f"{v}\n({v / m['n']:.0%})", ha="center", va="bottom", fontsize=8)
    a1.set_ylim(0, m["tipos"].max() * 1.22)
    a1.set_title("Total por tipo de limpieza", fontsize=10)
    a1.set_ylabel("Registros")
    a1.tick_params(axis="x", labelsize=8)

    x = np.arange(len(tab))
    fondo = np.zeros(len(tab))
    for i, t in enumerate(tipos):
        a2.bar(x, tab[t].values, bottom=fondo, label=t, color=colores[i])
        fondo += tab[t].values
    paso = max(1, int(np.ceil(len(tab) / 14)))
    a2.set_xticks(x[::paso])
    a2.set_xticklabels([f.strftime(fmt) for f in tab.index[::paso]], rotation=45, ha="right", fontsize=8)
    a2.set_ylabel("Registros")
    a2.set_title(f"Registros por {nombre_per} y tipo de limpieza", fontsize=10)
    a2.legend(fontsize=8)
    for a in (a1, a2):
        a.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()
    return _guardar(fig, ruta)


def grafico_vigencia(m, ruta):
    """Gráficos de pastel: retornos (izq.) y tanques (der.) en 7 días o menos vs. más de 7 días."""
    v = m["vig"]
    et_in = f"{UMBRAL_VIGENCIA_DIAS} {ETQ_DIAS} o menos"
    et_out = f"Más de {UMBRAL_VIGENCIA_DIAS} {ETQ_DIAS}"
    cols = [COL_PRIM_HEX, COL_ALERTA]

    def pastel(ax, vals, leyenda, titulo):
        total = sum(vals)
        ax.pie(vals, colors=cols, startangle=90, counterclock=False,
               autopct=lambda p: f"{p:.1f}%\n({int(round(p * total / 100))})" if p >= 5 else "",
               pctdistance=0.62, textprops={"color": "white", "fontsize": 9, "fontweight": "bold"},
               wedgeprops={"edgecolor": "white", "linewidth": 1.5})
        ax.set_title(titulo, fontsize=10)
        etiquetas = [f"{t}: {k} ({_pct(k, total)})" for t, k in zip(leyenda, vals)]
        ax.legend(etiquetas, loc="upper center", bbox_to_anchor=(0.5, 0.02), fontsize=8, frameon=False)

    fig, (a1, a2) = plt.subplots(1, 2, figsize=(9, 4.0))
    pastel(a1, [v["dentro"], v["fuera"]], [et_in, et_out],
           f"Retornos (n = {v['n']})")
    pastel(a2, [v["tm_todos_dentro"], v["tm_con_fuera"]],
           [f"Todos sus retornos en {et_in}", f"Al menos un retorno en {et_out.lower()}"],
           f"Tanques (n = {v['n_tm']})")
    fig.tight_layout()
    return _guardar(fig, ruta)


def grupos_tiempos(m):
    """Tiempos (en días) entre registros consecutivos del mismo tanque: global y por tipo de limpieza."""
    ip = m["intervalos"]
    base = ip[ip["h_prev"] >= UMBRAL_DUPLICADO_H] if EXCLUIR_DUPLICADOS_VIGENCIA else ip
    grupos = [("Global", base["dias_prev"].to_numpy())]
    grupos += [(t, base.loc[base["tipo"] == t, "dias_prev"].to_numpy()) for t in m["tipos"].index]
    return [(n, x) for n, x in grupos if len(x) >= 2]


def grafico_cajas(m, ruta):
    """Diagrama de caja de los tiempos entre registros del mismo tanque (global y por tipo)."""
    grupos = grupos_tiempos(m)
    fig, ax = plt.subplots(figsize=(9, max(2.6, 0.75 * len(grupos) + 1.4)))
    opciones = dict(patch_artist=True, showmeans=True, widths=0.55,
                    medianprops={"color": "black", "linewidth": 1.5},
                    meanprops={"marker": "D", "markerfacecolor": "white", "markeredgecolor": "black", "markersize": 5},
                    flierprops={"marker": "o", "markersize": 3, "markerfacecolor": "grey", "alpha": 0.6})
    try:  # matplotlib >= 3.10
        bp = ax.boxplot([x for _, x in grupos], orientation="horizontal", **opciones)
    except TypeError:  # versiones anteriores
        bp = ax.boxplot([x for _, x in grupos], vert=False, **opciones)
    for i, caja in enumerate(bp["boxes"]):
        caja.set_facecolor(COLORES_TIPO[i % len(COLORES_TIPO)])
        caja.set_alpha(0.85)
    ax.set_yticks(range(1, len(grupos) + 1))
    ax.set_yticklabels([f"{n}\n(n = {len(x)})" for n, x in grupos], fontsize=8)
    ax.invert_yaxis()
    ax.axvline(UMBRAL_VIGENCIA_DIAS, color="#C0392B", ls="--", lw=1)
    ax.text(UMBRAL_VIGENCIA_DIAS, 0.4, f" {UMBRAL_VIGENCIA_DIAS} {ETQ_DIAS}", color="#C0392B", fontsize=8,
            va="bottom")
    ax.set_xlim(left=0)
    ax.set_xlabel(f"{ETQ_DIAS.capitalize()} entre registros consecutivos del mismo tanque")
    ax.set_title("Dispersión del tiempo entre registros del mismo tanque", fontsize=10)
    ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()
    return _guardar(fig, ruta)


def grafico_objetivo4_absoluto(o4, ruta):
    """Barras en valores absolutos por rubro: línea base, consumo meta y consumo obtenido."""
    todos = o4["todos"]
    nrows = int(np.ceil(len(todos) / 2))
    fig, axs = plt.subplots(nrows, 2, figsize=(9, 3.2 * nrows))
    axs = np.atleast_1d(axs).ravel()
    for ax, r in zip(axs, todos):
        vals = [r["base"], r["meta_cons"], r["res_cons"]]
        pcts = [None, r["meta_pct"], r["res_pct"]]
        barras = ax.bar(["Línea base", "Meta", "Resultado"], vals, color=["#95A5A6", COL_SEC, COL_PRIM_HEX])
        for b_, v_, p_ in zip(barras, vals, pcts):
            txt = _num(v_) + (f"\n(-{p_:.1%})" if p_ is not None else "")
            ax.text(b_.get_x() + b_.get_width() / 2, v_, txt, ha="center", va="bottom", fontsize=8)
        ax.set_ylim(0, r["base"] * 1.28)
        ax.set_title(textwrap.fill(r["nombre"], 34), fontsize=9)
        ax.set_ylabel(r["unidad"], fontsize=8)
        ax.tick_params(axis="x", labelsize=8)
        ax.spines[["top", "right"]].set_visible(False)
    for ax in axs[len(todos):]:
        ax.set_visible(False)
    fig.suptitle("Objetivo 4: consumo anual en valores absolutos", fontsize=10)
    fig.tight_layout()
    return _guardar(fig, ruta)


def grafico_objetivo4_lineas(o4, ruta):
    """Líneas con el porcentaje de reducción (beneficio): meta vs. resultado por rubro."""
    todos = o4["todos"]
    x = np.arange(len(todos))
    meta = [r["meta_pct"] * 100 for r in todos]
    res = [r["res_pct"] * 100 for r in todos]
    fig, ax = plt.subplots(figsize=(9, 3.8))
    ax.plot(x, meta, marker="o", lw=2, color=COL_SEC, label="Meta")
    ax.plot(x, res, marker="s", lw=2, color=COL_PRIM_HEX, label="Resultado del piloto")
    ax.fill_between(x, meta, res, color=COL_PRIM_HEX, alpha=0.08)
    for xi, m_, r_ in zip(x, meta, res):
        ax.text(xi, r_ + 2.5, f"{r_:.1f}%", ha="center", va="bottom", fontsize=8, color=COL_PRIM_HEX)
        ax.text(xi, m_ - 2.5, f"{m_:.1f}%", ha="center", va="top", fontsize=8, color="#2E86C1")
    ax.set_xticks(x)
    ax.set_xticklabels([textwrap.fill(r["nombre"], 16) for r in todos], fontsize=8)
    ax.set_xlim(-0.4, len(todos) - 0.6)
    ax.set_ylim(0, max(meta + res) * 1.25)
    ax.set_ylabel("Reducción respecto a la línea base (%)", fontsize=9)
    ax.set_title("Objetivo 4: porcentaje de reducción (beneficio) por rubro", fontsize=10)
    ax.legend(fontsize=8, loc="upper left", frameon=False)
    ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()
    return _guardar(fig, ruta)


def generar_graficos(df, m, carpeta):
    g = {}
    carpeta = Path(carpeta)

    # --- calendarios (calplot) ---
    g["cal_total"] = calendario(m["por_dia"], "Registros por día (todos los tipos)",
                                carpeta / "cal_total.png", "YlGn")
    for i, (tipo, cmap) in enumerate(zip(m["tipos"].index, ["Blues", "Oranges", "Purples", "Greys"])):
        serie = df[df["tipo"] == tipo].groupby("fecha").size()
        g[f"cal_tipo_{i}"] = calendario(serie, f"Registros por día: {tipo}",
                                        carpeta / f"cal_tipo_{i}.png", cmap)

    # --- por usuario (apilado por tipo) ---
    ut = m["usuario_tipo"].drop(columns="total").iloc[::-1]
    fig, ax = plt.subplots(figsize=(8, max(2.5, 0.4 * len(ut) + 1)))
    izq = np.zeros(len(ut))
    for i, tipo in enumerate(ut.columns):
        ax.barh(ut.index, ut[tipo], left=izq, label=tipo, color=COLORES_TIPO[i % 4])
        izq += ut[tipo].values
    for y, tot in enumerate(izq):
        ax.text(tot + 0.5, y, f"{int(tot)}", va="center", fontsize=8)
    ax.set_xlabel("Registros")
    ax.set_title("Registros por usuario y tipo de limpieza", fontsize=10)
    ax.legend(fontsize=8, loc="lower right")
    ax.tick_params(axis="y", labelsize=8)
    ax.spines[["top", "right"]].set_visible(False)
    g["usuario"] = _guardar(fig, carpeta / "usuario.png")

    # --- limpiezas y desinfecciones ---
    g["tipos"] = grafico_tipos(df, m, carpeta / "tipos.png")
    g["obj4_abs"] = grafico_objetivo4_absoluto(m["obj4"], carpeta / "obj4_abs.png")
    g["obj4_lin"] = grafico_objetivo4_lineas(m["obj4"], carpeta / "obj4_lin.png")

    # --- día de la semana y hora ---
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(10, 3.2))
    a1.bar(DIAS, m["por_diasem"].values, color=COL_PRIM_HEX)
    a1.set_title("Registros por día de la semana", fontsize=10)
    a2.bar(m["por_hora"].index, m["por_hora"].values, color=COL_PRIM_HEX)
    a2.set_title("Registros por hora del día", fontsize=10)
    a2.set_xlabel("Hora")
    a2.set_xticks(range(0, 24, 2))
    for a in (a1, a2):
        a.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()
    g["semana_hora"] = _guardar(fig, carpeta / "semana_hora.png")

    # --- tanques con más registros ---
    top = m["por_tm"].head(10).iloc[::-1]
    fig, ax = plt.subplots(figsize=(6, 3.3))
    ax.barh([f"TM {i}" for i in top.index], top.values, color=COL_PRIM_HEX)
    for y, v in enumerate(top.values):
        ax.text(v + 0.05, y, str(v), va="center", fontsize=8)
    ax.set_title("10 tanques con más registros", fontsize=10)
    ax.set_xlabel("Registros")
    ax.spines[["top", "right"]].set_visible(False)
    g["top_tm"] = _guardar(fig, carpeta / "top_tm.png")

    # --- distribución de intervalos entre registros del mismo tanque ---
    dias = (m["intervalos"]["h_prev"] / 24).clip(upper=30)
    fig, ax = plt.subplots(figsize=(8, 3.2))
    ax.hist(dias, bins=30, color=COL_PRIM_HEX, edgecolor="white")
    ax.axvline(UMBRAL_REPROCESO_H / 24, color="#C0392B", ls="--", lw=1)
    ax.text(UMBRAL_REPROCESO_H / 24 + 0.3, ax.get_ylim()[1] * 0.9,
            f"{UMBRAL_REPROCESO_H} h", color="#C0392B", fontsize=8)
    ax.set_xlabel("Días entre registros consecutivos del mismo tanque (acotado a 30)")
    ax.set_ylabel("Frecuencia")
    ax.set_title("Intervalos entre registros por tanque", fontsize=10)
    ax.spines[["top", "right"]].set_visible(False)
    g["intervalos"] = _guardar(fig, carpeta / "intervalos.png")

    # --- retornos en 7 días o menos vs. más de 7 días (pastel) y diagrama de caja ---
    if m["vig"]["n"]:
        g["vigencia"] = grafico_vigencia(m, carpeta / "vigencia.png")
    if grupos_tiempos(m):
        g["cajas"] = grafico_cajas(m, carpeta / "cajas.png")

    # --- gráfica de individuos (I) de registros por día ---
    ic = m["estad"]["ichart"]
    if ic:
        serie = m["por_dia"]
        fig, ax = plt.subplots(figsize=(9, 3.2))
        ax.plot(serie.index, serie.values, marker="o", ms=4, lw=1, color=COL_PRIM_HEX)
        fuera = serie[(serie > ic["ucl"]) | (serie < ic["lcl"])]
        ax.scatter(fuera.index, fuera.values, color="#C0392B", zorder=3, s=30, label="Fuera de límites")
        ax.axhline(ic["cl"], color="grey", lw=1)
        ax.axhline(ic["ucl"], color="#C0392B", ls="--", lw=1)
        if ic["lcl"] > 0:
            ax.axhline(ic["lcl"], color="#C0392B", ls="--", lw=1)
        x0 = serie.index.max()
        ax.text(x0, ic["cl"], f" Media {ic['cl']:.1f}", fontsize=7, va="bottom", ha="right", color="grey")
        ax.text(x0, ic["ucl"], f" LCS {ic['ucl']:.1f}", fontsize=7, va="bottom", ha="right", color="#C0392B")
        ax.xaxis.set_major_formatter(mdates.DateFormatter("%d/%m"))
        ax.set_ylabel("Registros por día")
        ax.set_title("Gráfica de individuos: registros por día (días con captura)", fontsize=10)
        ax.spines[["top", "right"]].set_visible(False)
        fig.autofmt_xdate()
        if len(fuera):
            ax.legend(fontsize=8, loc="upper left")
        g["ichart"] = _guardar(fig, carpeta / "ichart.png")
    return g


# =============================================================================
# 4) PDF (reportlab)
# =============================================================================
def _estilos():
    base = getSampleStyleSheet()
    return {
        "titulo": ParagraphStyle("t", parent=base["Title"], fontName="Helvetica-Bold",
                                 fontSize=20, textColor=COL_PRIM, alignment=0, spaceAfter=2),
        "sub": ParagraphStyle("s", parent=base["Normal"], fontSize=11, textColor=colors.grey),
        "h1": ParagraphStyle("h1", parent=base["Heading1"], fontSize=13, textColor=COL_PRIM,
                             spaceBefore=10, spaceAfter=6),
        "h2": ParagraphStyle("h2", parent=base["Heading2"], fontName="Helvetica-Bold", fontSize=10.5,
                             textColor=COL_PRIM, spaceBefore=8, spaceAfter=4),
        "txt": ParagraphStyle("p", parent=base["Normal"], fontSize=9.5, leading=13),
        "bullet": ParagraphStyle("b", parent=base["Normal"], fontSize=9.5, leading=13,
                                 leftIndent=12, bulletIndent=0, spaceAfter=3),
        "pie": ParagraphStyle("f", parent=base["Normal"], fontSize=8, leading=10,
                              textColor=colors.grey),
    }


def _img(ruta, ancho, max_alto=None):
    """Imagen escalada a 'ancho'; si excede 'max_alto', se reduce manteniendo proporción."""
    w, h = ImageReader(str(ruta)).getSize()
    alto = ancho * h / w
    if max_alto and alto > max_alto:
        ancho, alto = ancho * max_alto / alto, max_alto
    return Image(str(ruta), width=ancho, height=alto)


def _tabla(filas, anchos, col_num_desde=1):
    t = Table(filas, colWidths=anchos, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), COL_PRIM),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F2F6FA")]),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#C8D3DE")),
        *([("ALIGN", (col_num_desde, 0), (-1, -1), "RIGHT")] if col_num_desde is not None else []),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    return t


def _pie_pagina(canvas, doc):
    canvas.saveState()
    canvas.setFont("Helvetica", 8)
    canvas.setFillColor(colors.grey)
    canvas.drawString(2 * cm, 1.1 * cm, TITULO)
    canvas.drawRightString(letter[0] - 2 * cm, 1.1 * cm, f"Página {doc.page}")
    canvas.restoreState()


def construir_pdf(df, m, g, ruta_pdf):
    st = _estilos()
    ancho = 17 * cm
    doc = SimpleDocTemplate(str(ruta_pdf), pagesize=letter, leftMargin=2 * cm,
                            rightMargin=2 * cm, topMargin=1.8 * cm, bottomMargin=1.8 * cm,
                            title=TITULO)
    s = []
    v = m["vig"]
    U = UMBRAL_VIGENCIA_DIAS

    # ---- Encabezado y KPIs ----
    ahora = datetime.now()
    s += [Paragraph(TITULO, st["titulo"]), Paragraph(SUBTITULO, st["sub"]),
          Paragraph(f"Generado el {ahora.day:02d}/{ahora.month:02d}/{ahora.year} "
                    f"a las {ahora:%H:%M}", st["pie"]), Spacer(1, 10)]

    pm = m["por_tm"]
    celda = ParagraphStyle("k", parent=st["txt"], fontSize=8.5, leading=10.5)
    datos = [
        ("Registros totales", f"{m['n']:,}", "Periodo", f"{_fmt_f(m['f_ini'])} a {_fmt_f(m['f_fin'])}"),
        ("Tanques móviles distintos", f"{m['n_tm']}", "Días con captura", f"{m['dias_activos']} de {m['dias_periodo']}"),
        ("Usuarios que registraron", f"{m['n_usuarios']}", "Registros por tanque (media / mediana / máx.)",
         f"{pm.mean():.1f} / {pm.median():.0f} / {pm.max()}"),
        ("Mediana entre registros del mismo tanque", f"{m['mediana_intervalo_dias']:.1f} días",
         "Sesiones con datos confiables", f"{m['n_confiables'] / m['n']:.0%}"),
        (f"Retornos en {U} {ETQ_DIAS} o menos", f"{_pct(v['dentro'], v['n'])} ({v['dentro']} de {v['n']})",
         f"Retornos en más de {U} {ETQ_DIAS}", f"{_pct(v['fuera'], v['n'])} ({v['fuera']} de {v['n']})"),
    ]
    kpis = [[Paragraph(f"<b>{a}</b>", celda), Paragraph(b, celda),
             Paragraph(f"<b>{c}</b>", celda), Paragraph(d, celda)] for a, b, c, d in datos]
    t = Table(kpis, colWidths=[4.6 * cm, 3.2 * cm, 5.0 * cm, 4.2 * cm])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F2F6FA")),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#C8D3DE")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 5), ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    s += [t, Paragraph("Hallazgos principales", st["h1"])]
    for texto in generar_hallazgos(m):
        s.append(Paragraph(texto, st["bullet"], bulletText="•"))

    # ---- 1. Uso en el tiempo ----
    s += [PageBreak(), Paragraph("1. Uso de la aplicación en el tiempo", st["h1"]),
          Paragraph("Los calendarios muestran el número de registros por día; los días sin actividad "
                    "aparecen en gris.", st["txt"]), Spacer(1, 6)]
    for clave in [k for k in g if k.startswith("cal_")]:
        s += [_img(g[clave], ancho, max_alto=4.6 * cm), Spacer(1, 4)]
    s.append(_img(g["semana_hora"], ancho, max_alto=5.3 * cm))

    # ---- 2. Usuarios ----
    s += [PageBreak(), Paragraph("2. Registros por usuario", st["h1"]), _img(g["usuario"], 14 * cm, max_alto=9 * cm),
          Spacer(1, 8)]
    tipos = [c for c in m["usuario_tipo"].columns if c != "total"]
    filas = [["Usuario"] + tipos + ["Total", "% del total"]]
    for usuario, r in m["usuario_tipo"].iterrows():
        filas.append([usuario] + [int(r[c]) for c in tipos] + [int(r["total"]), f"{r['total'] / m['n']:.1%}"])
    s.append(_tabla(filas, [5.8 * cm] + [3.7 * cm] * len(tipos) + [1.6 * cm, 2.1 * cm]))

    # ---- 3. Limpiezas y desinfecciones ----
    filas = [["Tipo de limpieza", "Registros", "% del total"]]
    for tipo, k in m["tipos"].items():
        filas.append([tipo, int(k), f"{k / m['n']:.1%}"])
    filas.append(["Total", m["n"], "100.0%"])
    s += [PageBreak(), Paragraph("3. Limpiezas y desinfecciones", st["h1"]),
          Paragraph("Registros por tipo de limpieza, en total y a lo largo del periodo.", st["txt"]),
          Spacer(1, 6), _img(g["tipos"], ancho, max_alto=7.5 * cm), Spacer(1, 8),
          _tabla(filas, [11.5 * cm, 2.8 * cm, 2.7 * cm])]

    # ---- 4. Tanques, intervalos y retorno ----
    s += [PageBreak(), Paragraph("4. Tanques móviles e intervalos entre registros", st["h1"]),
          _img(g["top_tm"], 11 * cm, max_alto=6.5 * cm), Spacer(1, 6),
          _img(g["intervalos"], 14 * cm, max_alto=6.5 * cm), Spacer(1, 8)]
    ip = m["intervalos"]
    filas = [["Intervalo respecto al registro anterior del mismo tanque", "Registros", "%"],
             [f"Menos de {UMBRAL_DUPLICADO_H} h (probable captura duplicada)", len(m["dup"]),
              _pct(len(m["dup"]), len(ip))],
             [f"Entre {UMBRAL_DUPLICADO_H} y {UMBRAL_REPROCESO_H} h (intervalo corto a revisar)",
              len(m["corto"]), _pct(len(m["corto"]), len(ip))],
             ["   de los cuales, mismo tipo de limpieza que el anterior", m["corto_mismo_tipo"], ""],
             [f"{UMBRAL_REPROCESO_H} h o más", len(ip) - len(m["dup"]) - len(m["corto"]),
              _pct(len(ip) - len(m["dup"]) - len(m["corto"]), len(ip))]]
    s.append(_tabla(filas, [11.5 * cm, 2.8 * cm, 2.7 * cm]))
    s.append(Paragraph(f"Base: {len(ip)} registros que tienen un registro previo del mismo tanque.", st["pie"]))

    # 4.1 Retorno en 7 días o menos vs. más de 7 días
    if "vigencia" in g:
        filas = [["Indicador (contexto)", "Cantidad", "%"],
                 [f"Retornos en {U} {ETQ_DIAS} o menos", v["dentro"], _pct(v["dentro"], v["n"])],
                 [f"Retornos en más de {U} {ETQ_DIAS}", v["fuera"], _pct(v["fuera"], v["n"])],
                 [f"Tanques con todos sus retornos en {U} {ETQ_DIAS} o menos", v["tm_todos_dentro"],
                  _pct(v["tm_todos_dentro"], v["n_tm"])],
                 [f"Tanques con al menos un retorno en más de {U} {ETQ_DIAS}", v["tm_con_fuera"],
                  _pct(v["tm_con_fuera"], v["n_tm"])]]
        nota_dup = (f" Se excluyen los probables duplicados (menos de {UMBRAL_DUPLICADO_H} h)."
                    if EXCLUIR_DUPLICADOS_VIGENCIA else "")
        s.append(KeepTogether([
            Paragraph(f"4.1 Retorno de tanques en {U} {ETQ_DIAS} o menos vs. más de {U} {ETQ_DIAS}", st["h2"]),
            _img(g["vigencia"], 14 * cm, max_alto=7.5 * cm), Spacer(1, 6),
            _tabla(filas, [11.5 * cm, 2.8 * cm, 2.7 * cm]),
            Paragraph(f"Base: {v['n']} retornos de {v['n_tm']} tanques (cada retorno es un registro con un registro "
                      f"previo del mismo tanque; los tanques con un solo registro no cuentan).{nota_dup} "
                      f"Porcentajes de tanques sobre los {v['n_tm']} tanques con al menos un retorno.", st["pie"])]))

    # 4.2 Diagrama de caja de los tiempos entre registros
    if "cajas" in g:
        filas = [["Grupo", "n", "Q1", "Mediana", "Q3", "RIC", "Máximo", f"% > {U} {ETQ_DIAS}"]]
        for nombre, x in grupos_tiempos(m):
            q1, q2, q3 = np.percentile(x, [25, 50, 75])
            filas.append([nombre, len(x), f"{q1:.1f}", f"{q2:.1f}", f"{q3:.1f}", f"{q3 - q1:.1f}",
                          f"{x.max():.1f}", _pct(int((x > U).sum()), len(x))])
        s.append(KeepTogether([
            Paragraph("4.2 Dispersión del tiempo entre registros del mismo tanque", st["h2"]),
            _img(g["cajas"], 15 * cm, max_alto=7.5 * cm), Spacer(1, 6),
            _tabla(filas, [3.8 * cm, 1.4 * cm, 1.8 * cm, 2.0 * cm, 1.8 * cm, 1.8 * cm, 2.0 * cm, 2.4 * cm]),
            Paragraph(f"Valores en {ETQ_DIAS}. La caja va de Q1 a Q3 (RIC = rango intercuartílico), la línea negra es la "
                      f"mediana, el rombo blanco la media, los bigotes llegan a 1.5 veces el RIC y los puntos son valores "
                      f"atípicos. La línea roja marca {U} {ETQ_DIAS}. Una media mayor que la mediana indica cola larga "
                      f"hacia tiempos altos.", st["pie"])]))

    # ---- 5. Calidad de datos ----
    filas = [["Indicador", "Registros", "% del total"]]
    for k, val in m["calidad"].items():
        filas.append([k, val, f"{val / m['n']:.1%}"])
    filas.append(["Registros con sesión confiable", m["n_confiables"], f"{m['n_confiables'] / m['n']:.1%}"])
    s.append(KeepTogether([Paragraph("5. Calidad de los datos", st["h1"]),
                           _tabla(filas, [11.5 * cm, 2.8 * cm, 2.7 * cm]),
                           Paragraph("Un registro puede caer en más de una incidencia. Las dos últimas incidencias "
                                     "de guardado simultáneo no se usan para definir la sesión confiable.", st["pie"])]))

    # 5.1 Guardado simultáneo
    L = m["lotes_res"]
    lotes = m["lotes"]
    filas = [["Guardados simultáneos", "Guardados", "% de guardados"],
             ["Guardados detectados", L["total"], "100.0%"],
             [f"Con {TAMANO_LOTE} registros y tanques distintos (conformes)", L["conformes"],
              _pct(L["conformes"], L["total"])],
             ["Con algún tanque repetido", L["repetidos"], _pct(L["repetidos"], L["total"])],
             [f"Con menos de {TAMANO_LOTE} registros", L["menores"], _pct(L["menores"], L["total"])],
             [f"Con más de {TAMANO_LOTE} registros", L["mayores"], _pct(L["mayores"], L["total"])]]
    bloque = [Paragraph(f"5.1 Guardado simultáneo: {TAMANO_LOTE} registros, {TAMANO_LOTE} tanques distintos", st["h2"]),
              Paragraph(f"La app guarda hasta {TAMANO_LOTE} registros a la vez y los tanques de un mismo guardado "
                        f"deben ser diferentes. Se considera un mismo guardado a los registros del mismo usuario con "
                        f"hora de registro separada por {TOL_LOTE_SEG} s o menos.", st["txt"]), Spacer(1, 4),
              _tabla(filas, [11.5 * cm, 2.8 * cm, 2.7 * cm]),
              Paragraph(f"Las categorías no son excluyentes. Un guardado con menos de {TAMANO_LOTE} registros puede "
                        f"ser legítimo (el usuario capturó menos tanques); uno con más de {TAMANO_LOTE} o con tanques "
                        f"repetidos debe revisarse.", st["pie"])]
    s.append(KeepTogether(bloque))

    rep = lotes[lotes["n_unicos"] < lotes["n"]]
    if len(rep):
        c8 = ParagraphStyle("c8", parent=st["txt"], fontSize=8, leading=10)
        filas = [["Fecha y hora", "Usuario", "Registros", "Tanques capturados", "Repetidos"]]
        for _, r in rep.head(20).iterrows():
            filas.append([f"{r['t_registro']:%d/%m/%Y %H:%M:%S}", Paragraph(str(r["usuario"]), c8),
                          int(r["n"]), Paragraph(r["tanques"], c8), Paragraph(r["repetidos"], c8)])
        s.append(KeepTogether([
            Paragraph("Guardados con tanque repetido (revisar en la lista de SharePoint)", st["h2"]),
            _tabla(filas, [3.4 * cm, 4.8 * cm, 1.8 * cm, 4.4 * cm, 2.6 * cm], col_num_desde=None),
            Paragraph(f"Se muestran {min(len(rep), 20)} de {len(rep)} guardados con tanque repetido."
                      if len(rep) > 20 else f"{len(rep)} guardados con tanque repetido.", st["pie"])]))

    # ---- 6. Análisis estadístico ----
    est = m["estad"]
    celda = ParagraphStyle("c", parent=st["txt"], fontSize=8, leading=10)
    s += [PageBreak(), Paragraph("6. Análisis estadístico exploratorio", st["h1"]),
          Paragraph("Los resultados describen el comportamiento de la base disponible. Con pocos días de "
                    "captura y registros que se repiten por tanque y por usuario, los valores p deben "
                    "leerse como indicios, no como pruebas concluyentes.", st["txt"])]

    if est["intervalos"]:
        s += [Paragraph("6.1 Tiempo entre registros consecutivos del mismo tanque", st["h2"]),
              _tabla([["Estadístico", "Valor"]] + [list(r) for r in est["intervalos"]],
                     [9.5 * cm, 7.5 * cm])]

    if est["props"]:
        filas = [["Indicador", "Casos", "Base", "Proporción", "IC 95% (Wilson)"]]
        for nombre, k, n, p_, lo, hi in est["props"]:
            filas.append([Paragraph(nombre, celda), k, n, f"{p_:.1%}", f"{lo:.1%} a {hi:.1%}"])
        s += [Paragraph("6.2 Proporciones con intervalo de confianza", st["h2"]),
              _tabla(filas, [8 * cm, 1.6 * cm, 1.6 * cm, 2.4 * cm, 3.4 * cm])]

    if est["tests"]:
        filas = [["Prueba", "Pregunta", "Resultado", "p", "Lectura"]]
        for nombre, preg, res, p_, lect in est["tests"]:
            filas.append([Paragraph(nombre, celda), Paragraph(preg, celda), Paragraph(res, celda),
                          _p_txt(p_), Paragraph(lect, celda)])
        s += [Paragraph("6.3 Pruebas de hipótesis", st["h2"]),
              _tabla(filas, [3.2 * cm, 4.6 * cm, 3.6 * cm, 1.4 * cm, 4.2 * cm], col_num_desde=None),
              Paragraph("Nivel de significancia 0.05. No se corrigió por comparaciones múltiples.", st["pie"])]

    if "ichart" in g:
        ic = est["ichart"]
        if ic["fuera"]:
            fuera_txt = "Días fuera de límites: " + "; ".join(f"{_fmt_f(d)} ({v_} registros)" for d, v_ in ic["fuera"]) + "."
        else:
            fuera_txt = "Ningún día quedó fuera de los límites de control."
        s.append(KeepTogether([
            Paragraph("6.4 Control de la captura diaria", st["h2"]),
            _img(g["ichart"], 15 * cm, max_alto=6.5 * cm),
            Paragraph(f"Línea central = {ic['cl']:.1f} registros por día; límites = media más o menos "
                      f"2.66 veces el rango móvil promedio. {fuera_txt}", st["pie"])]))

    # ---- 7. Objetivo 4 ----
    o4 = m["obj4"]
    c8 = ParagraphStyle("o4", parent=st["txt"], fontSize=8, leading=10)
    cur = ParagraphStyle("cur", parent=st["txt"], fontName="Helvetica-Oblique")
    P = lambda t: Paragraph(t, c8)

    def _estado(r):
        if r["res_abs"] > r["meta_abs"]:
            return "Meta superada"
        return "Meta cumplida" if r["res_abs"] == r["meta_abs"] else "Por debajo de la meta"

    filas = [["Indicador", "Línea base", "Meta", "Resultado", "Cumplimiento", "Estado"]]
    for r in o4["todos"]:
        u = _u(r["unidad"])
        dif = (r["res_pct"] - r["meta_pct"]) * 100
        filas.append([P(r["nombre"]), P(f"{_num(r['base'])} {u}"),
                      P(f"<b>{_num(r['meta_cons'])} {u}</b><br/>reducción de {_num(r['meta_abs'])} ({r['meta_pct']:.1%})"),
                      P(f"<b>{_num(r['res_cons'])} {u}</b><br/>reducción de {_num(r['res_abs'])} ({r['res_pct']:.1%})"),
                      P(f"{r['cumplimiento']:.0%} ({dif:+.1f} puntos porcentuales)"), P(_estado(r))])
    s += [PageBreak(), Paragraph("7. Objetivo 4: contribución del sistema a la eficiencia del proceso CIP", st["h1"]),
          Paragraph(f"Objetivo: {OBJETIVO_4}", cur), Spacer(1, 6),
          Paragraph(f"7.1 Cumplimiento de metas (resultados de la prueba piloto de {PILOTO_MESES} meses)", st["h2"]),
          Paragraph("En Meta y Resultado se muestra el consumo (en negritas) y la reducción lograda. Los valores "
                    "absolutos evidencian la ganancia (beneficio) en cada rubro; los porcentajes dimensionan esa "
                    "ganancia respecto a la línea base.", st["txt"]), Spacer(1, 4),
          _tabla(filas, [3.0 * cm, 2.1 * cm, 3.6 * cm, 3.7 * cm, 2.9 * cm, 1.7 * cm], col_num_desde=None),
          Paragraph("Consumo meta = línea base - reducción meta; consumo obtenido = línea base - reducción obtenida. "
                    "Cumplimiento = reducción obtenida / reducción meta. Consumos y reducciones en base anual; "
                    "tiempo de consulta en segundos (reducción = (tiempo de línea base - tiempo obtenido) / "
                    "tiempo de línea base).", st["pie"]), Spacer(1, 6),
          _img(g["obj4_abs"], ancho, max_alto=12 * cm), Spacer(1, 6),
          _img(g["obj4_lin"], ancho, max_alto=7.5 * cm)]

    meta_c = o4["filas"][-1]["meta_pct"]
    res_c = o4["filas"][-1]["res_pct"]
    filas = [["Concepto", "Valor"],
             ["Registros evaluados en esta base", f"{o4['n']:,}"],
             ["Registros con receta sin desinfección", f"{o4['k_sin']:,}"],
             ["Proporción de ciclos sin desinfección (IC 95% Wilson)",
              f"{o4['p']:.1%} ({o4['lo']:.1%} a {o4['hi']:.1%})"],
             ["Meta de reducción de ciclos de desinfección", f"{meta_c:.1%}"],
             ["Resultado del piloto", f"{res_c:.1%}"]]
    filas2 = [["Indicador", "Línea base", "Reducción estimada", "Consumo resultante", "IC 95% (reducción)"]]
    for r in o4["filas"]:
        u = _u(r["unidad"])
        filas2.append([P(r["nombre"]), P(f"{_num(r['base'])} {u}"),
                       P(f"{_num(r['est_abs'])} {u} ({o4['p']:.1%})"),
                       P(f"{_num(r['base'] - r['est_abs'])} {u}"),
                       P(f"{_num(r['est_lo'])} a {_num(r['est_hi'])} {u}")])
    sup_meta = "supera" if o4["p"] >= meta_c else "no alcanza"
    lim_meta = "supera" if o4["lo"] >= meta_c else "no supera"
    dif_p = (o4["p"] - res_c) * 100
    concl = (f"En los {o4['n']:,} registros de esta base, {o4['p']:.1%} corresponden a una receta sin desinfección, "
             f"proporción que {sup_meta} la meta de {meta_c:.1%}; el límite inferior del intervalo de confianza "
             f"({o4['lo']:.1%}) {lim_meta} la meta. La diferencia contra el resultado del piloto "
             f"({res_c:.1%}) es de {dif_p:+.1f} puntos porcentuales.")
    clasif = (f"Clasificación de tipos de limpieza: con desinfección = {', '.join(o4['tipos_con']) or 'ninguno'}; "
              f"sin desinfección = {', '.join(o4['tipos_sin']) or 'ninguno'}.")
    s.append(KeepTogether([
        Paragraph("7.2 Contraste con los registros de lavado de esta base (estimación)", st["h2"]),
        Paragraph("Los resultados de 7.1 son los obtenidos en el piloto. Este apartado los contrasta con la "
                  "proporción observada en los registros de esta base: registros con receta sin desinfección / "
                  "total de registros evaluados x 100, aplicada a la línea base anual de cada rubro.", st["txt"]),
        Spacer(1, 4),
        _tabla(filas, [11.5 * cm, 5.5 * cm]), Spacer(1, 6),
        _tabla(filas2, [4.0 * cm, 2.8 * cm, 3.8 * cm, 3.2 * cm, 3.2 * cm], col_num_desde=None),
        Spacer(1, 4), Paragraph(concl, st["txt"]),
        Paragraph(clasif + " Supuesto: el consumo de agua DI y de sanitizante es proporcional al número de ciclos "
                  "con desinfección que se evitan, y el comportamiento observado se mantiene durante el año.",
                  st["pie"])]))

    # ---- 8. Notas ----
    s += [Paragraph("8. Notas metodológicas", st["h1"])]
    notas = [
        "Fuente: exportación de la lista de SharePoint de la aplicación (una fila por ciclo registrado).",
        f"Intervalo duplicado: menos de {UMBRAL_DUPLICADO_H} h; intervalo corto: menos de "
        f"{UMBRAL_REPROCESO_H} h. Son criterios configurables en el script, no definiciones normativas.",
        f"Retorno en {U} {ETQ_DIAS} o menos: tiempo entre un registro y el registro previo del mismo tanque, "
        f"contado en {'días hábiles (lunes a viernes)' if USAR_DIAS_HABILES else 'días naturales'}; "
        f"se presenta como contexto y se puede cambiar el umbral y el tipo de día en la configuración.",
        "Diagrama de caja: tiempos entre registros consecutivos del mismo tanque (sin probables duplicados si así se "
        "configura), global y según el tipo del registro que regresa.",
        f"Guardado simultáneo: registros del mismo usuario separados por {TOL_LOTE_SEG} s o menos; se espera "
        f"que contengan hasta {TAMANO_LOTE} registros con tanques distintos.",
        f"Sesión no confiable: sin hora de inicio o cierre, duración negativa o mayor a {MAX_SESION_MIN} min, "
        f"o una misma hora de cierre repetida {UMBRAL_CIERRE_REPETIDO} o más veces.",
        "La hora de registro se toma tal como viene en la base; no se verificó contra el proceso físico.",
        "Estadística: IC de proporciones por método de Wilson; IC de la mediana por bootstrap (5,000 remuestreos, "
        "semilla fija); pruebas no paramétricas para variables asimétricas; gráfica de individuos con rango móvil.",
        "Objetivo 4: las metas, líneas base y resultados del piloto provienen de la tabla de indicadores del "
        "proyecto (configuración OBJETIVO_4 / INDICADORES_OBJ4); la estimación de la sección 7.2 usa la base de "
        "este reporte y clasifica como 'con desinfección' los tipos de limpieza que contienen la palabra "
        f"'{PALABRA_DESINFECCION}'.",
        "El reporte no incluye consumo de agua ni receta CIP porque esos datos no están en la base.",
    ]
    for n in notas:
        s.append(Paragraph(n, st["bullet"], bulletText="•"))

    doc.build(s, onFirstPage=_pie_pagina, onLaterPages=_pie_pagina)


# =============================================================================
# 5) PRINCIPAL
# =============================================================================
def main():
    print(f"Leyendo: {RUTA_EXCEL}")
    df = cargar_datos(RUTA_EXCEL)
    print(f"  {len(df)} registros válidos.")
    m = calcular(df)

    CARPETA_SALIDA.mkdir(parents=True, exist_ok=True)
    ruta_pdf = CARPETA_SALIDA / f"Reporte_tanques_moviles_{datetime.now():%Y%m%d_%H%M}.pdf"

    with tempfile.TemporaryDirectory() as tmp:
        print("Generando gráficos...")
        g = generar_graficos(df, m, tmp)
        print("Construyendo PDF...")
        construir_pdf(df, m, g, ruta_pdf)

    print(f"Listo: {ruta_pdf.resolve()}")
    return ruta_pdf


if __name__ == "__main__":
    main()