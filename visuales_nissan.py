import os
import re
import unicodedata

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle
from matplotlib.widgets import Button, CheckButtons, RadioButtons


try:
    CARPETA = os.path.dirname(os.path.abspath(__file__))
except NameError:
    CARPETA = os.getcwd()
ARCHIVO_OMC = os.path.join(CARPETA, "BASE OMC NissanT1T2Fac.xlsx")
ARCHIVO_INEGI = os.path.join(CARPETA, "InegiNov26.xlsx")
HOJA_OMC = 0
HOJA_INEGI = 0

# Parametros del visual 1
# MODO_INTERACTIVO = True abre una ventana con casillas para elegir FY y meses en vivo.
# Con False usa FY_ACTUAL y MESES_SELECCIONADOS tal cual.
MODO_INTERACTIVO = True
FY_ACTUAL = 26
MESES_SELECCIONADOS = ["Apr", "May", "Jun", "Jul", "Aug", "Sep"]
IGUALAR_MESES_DISPONIBLES = True
MARCA_FOCO = "NISSAN"
MARCAS_V1 = ["NISSAN", "CHEVROLET", "VW", "TOYOTA", "KIA", "MAZDA", "MG MOTOR", "GEELY", "BYD", "HYUNDAI"]
ESCALA_V1 = 0.75

# Parametros del visual 2
TIPO_ANIO_V2 = "CY"
ANIOS_V2 = [2024, 2025, 2026]
ORDENAR_V2_POR = 2025
TOP_N_V2 = 30

# Si la inversion en la base viene en pesos deja 1; si viene en miles pon 1000
FACTOR_INVERSION = 1

COL_OMC_ANIO = "YEAR"
COL_OMC_MES = "Mes"
COL_OMC_MEDIO = "Medio"
COL_OMC_MARCA = "Anunciante"
COL_OMC_INVERSION = "Inversion Final"
ANUNCIANTES_EXCLUIDOS = ["ND", "NULL", "EXCLUIR", ""]

COL_INEGI_MARCA = "MARCAS"
COL_INEGI_VENTAS = "VENTAS_INEGI"
COL_INEGI_MES = "MONTH_INEGI"
COL_INEGI_ANIO = "CY_INEGI"

MARCAS_CHINAS = [
    "BYD", "BESTUNE", "GEELY", "JAC", "MG MOTOR", "JETOUR", "JIM", "JMC", "HAVAL",
    "CHIREY", "JAECOO", "ORA", "POER", "HONGQI", "OMODA", "SOUEAST", "TANK", "WULING",
    "GAC MOTOR", "CHANGAN", "DONGFENG", "FOTON", "ZEEKR", "BAIC", "DFSK", "LEAPMOTOR", "LYNKCO"
]

ALIAS_MARCAS = {
    "VOLKSWAGEN": "VW",
    "VOLKS WAGEN": "VW",
    "MG": "MG MOTOR",
    "MGMOTOR": "MG MOTOR",
    "GWM POER": "POER",
    "GWM HAVAL": "HAVAL",
    "GWM ORA": "ORA",
    "GWM TANK": "TANK",
    "GREAT WALL POER": "POER",
    "MERCEDES BENZ": "MERCEDES-BENZ",
    "MERCEDES": "MERCEDES-BENZ",
    "RAM TRUCKS": "RAM",
}

ALIAS_INEGI = {
    "GENERAL MOTORS": "CHEVROLET",
}

MEDIOS_ORDEN = ["DIGITAL", "PRESS", "RADIO", "MAGAZINE", "OPEN TV", "PAID TV", "REGIONAL TV", "OOH"]

MAPA_MEDIOS = {
    "ON": "DIGITAL",
    "OOH": "OOH",
    "PERIODICOS": "PRESS",
    "RADIO - AM": "RADIO",
    "RADIO - FM": "RADIO",
    "REVISTA": "MAGAZINE",
    "TELEVISION ABIERTA LOCAL": "REGIONAL TV",
    "TELEVISION ABIERTA NACIONAL": "OPEN TV",
    "TELEVISION DE PAGA": "PAID TV",
}
MEDIOS_EXCLUIDOS = ["VENTAS"]

MESES_EN = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
MESES_FY = ["Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec", "Jan", "Feb", "Mar"]
MAPA_MES_TEXTO = {
    "JAN": 1, "ENE": 1, "JANUARY": 1, "ENERO": 1,
    "FEB": 2, "FEBRUARY": 2, "FEBRERO": 2,
    "MAR": 3, "MARCH": 3, "MARZO": 3,
    "APR": 4, "ABR": 4, "APRIL": 4, "ABRIL": 4,
    "MAY": 5, "MAYO": 5,
    "JUN": 6, "JUNE": 6, "JUNIO": 6,
    "JUL": 7, "JULY": 7, "JULIO": 7,
    "AUG": 8, "AGO": 8, "AUGUST": 8, "AGOSTO": 8,
    "SEP": 9, "SEPT": 9, "SET": 9, "SEPTEMBER": 9, "SEPTIEMBRE": 9,
    "OCT": 10, "OCTOBER": 10, "OCTUBRE": 10,
    "NOV": 11, "NOVEMBER": 11, "NOVIEMBRE": 11,
    "DEC": 12, "DIC": 12, "DECEMBER": 12, "DICIEMBRE": 12,
}

ROJO_OSCURO = "#8E1B1B"
ROJO = "#C0392B"
ROJO_CLARO = "#D9534F"
GRIS_OSCURO = "#9E9E9E"
GRIS = "#C8C8C8"
GRIS_CLARO = "#E6E6E6"
GRIS_FONDO = "#F4F4F4"
BEIGE = "#EBDCCB"
BLANCO = "#FFFFFF"
TEXTO = "#333333"


def normalizar_texto(x):
    x = "" if pd.isna(x) else str(x)
    x = unicodedata.normalize("NFKD", x).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", x).strip().upper()


def normalizar_marca(x):
    m = normalizar_texto(x)
    return ALIAS_MARCAS.get(m, m)


def mes_a_numero(x):
    if pd.isna(x):
        return np.nan
    if isinstance(x, (pd.Timestamp, np.datetime64)) or hasattr(x, "month"):
        return pd.Timestamp(x).month
    if isinstance(x, (int, np.integer, float, np.floating)):
        return int(x)
    t = normalizar_texto(x)
    if t.isdigit():
        return int(t)
    if t in MAPA_MES_TEXTO:
        return MAPA_MES_TEXTO[t]
    if t[:3] in MAPA_MES_TEXTO:
        return MAPA_MES_TEXTO[t[:3]]
    try:
        return pd.to_datetime(x).month
    except Exception:
        return np.nan


def mapear_medio(x):
    t = normalizar_texto(x)
    if t in MEDIOS_EXCLUIDOS:
        return None
    return MAPA_MEDIOS.get(t, "OTROS")


def buscar_columna(df, nombre):
    objetivo = normalizar_texto(nombre)
    for c in df.columns:
        if normalizar_texto(c) == objetivo:
            return c
    raise KeyError(f"No encontre la columna '{nombre}' en la base OMC. Columnas: {list(df.columns)}")


def fy_a_meses(fy, meses):
    anio_inicio = 2000 + fy
    salida = []
    for m in meses:
        n = MESES_EN.index(m) + 1
        salida.append((anio_inicio if n >= 4 else anio_inicio + 1, n))
    return salida


def etiqueta_periodo(fy, meses):
    orden = [m for m in MESES_FY if m in meses]
    if orden == MESES_FY:
        suf = ""
    elif orden == MESES_FY[:6]:
        suf = " H1"
    elif orden == MESES_FY[6:]:
        suf = " H2"
    elif orden == MESES_FY[:3]:
        suf = " Q1"
    elif orden == MESES_FY[3:6]:
        suf = " Q2"
    elif orden == MESES_FY[6:9]:
        suf = " Q3"
    elif orden == MESES_FY[9:]:
        suf = " Q4"
    elif len(orden) == 1:
        suf = f" {orden[0]}"
    else:
        idx = [MESES_FY.index(m) for m in orden]
        if idx == list(range(idx[0], idx[-1] + 1)):
            suf = f" {orden[0]}-{orden[-1]}"
        else:
            suf = " " + "+".join(orden)
    return f"FY{fy}{suf}"


def cargar_omc():
    df = pd.read_excel(ARCHIVO_OMC, sheet_name=HOJA_OMC)
    c_anio = buscar_columna(df, COL_OMC_ANIO)
    c_mes = buscar_columna(df, COL_OMC_MES)
    c_medio = buscar_columna(df, COL_OMC_MEDIO)
    c_marca = buscar_columna(df, COL_OMC_MARCA)
    c_inv = buscar_columna(df, COL_OMC_INVERSION)

    out = pd.DataFrame({
        "MARCA": df[c_marca].map(normalizar_marca),
        "MEDIO": df[c_medio].map(mapear_medio),
        "INVERSION": pd.to_numeric(df[c_inv], errors="coerce").fillna(0) * FACTOR_INVERSION,
        "MES": df[c_mes].map(mes_a_numero),
        "ANIO": pd.to_numeric(df[c_anio], errors="coerce"),
    })
    otros = df.loc[out["MEDIO"] == "OTROS", c_medio].unique()
    if len(otros):
        print(f"Aviso: medios sin mapear (cuentan en la inversion pero no en el media mix): {list(otros)}")

    out = out[out["MEDIO"].notna()]
    out = out[~out["MARCA"].isin(ANUNCIANTES_EXCLUIDOS)]
    out = out.dropna(subset=["MES", "ANIO"])
    out["MES"] = out["MES"].astype(int)
    out["ANIO"] = out["ANIO"].astype(int)
    out["FY"] = np.where(out["MES"] >= 4, out["ANIO"] - 2000, out["ANIO"] - 2001)
    return out


def cargar_inegi():
    df = pd.read_excel(ARCHIVO_INEGI, sheet_name=HOJA_INEGI)
    df.columns = [str(c).strip() for c in df.columns]
    out = pd.DataFrame({
        "MARCA": df[COL_INEGI_MARCA].map(normalizar_marca).replace(ALIAS_INEGI),
        "VENTAS": pd.to_numeric(df[COL_INEGI_VENTAS], errors="coerce").fillna(0),
        "MES": df[COL_INEGI_MES].map(mes_a_numero),
        "ANIO": pd.to_numeric(df[COL_INEGI_ANIO], errors="coerce"),
    }).dropna(subset=["MES", "ANIO"])
    out["MES"] = out["MES"].astype(int)
    out["ANIO"] = out["ANIO"].astype(int)
    return out


def filtrar_periodo(df, pares):
    claves = set(pares)
    return df[[(a, m) in claves for a, m in zip(df["ANIO"], df["MES"])]]


def calcular_visual1(omc, inegi, fy, meses_sel):
    meses = [m for m in MESES_FY if m in meses_sel]
    pares_act = fy_a_meses(fy, meses)
    if IGUALAR_MESES_DISPONIBLES:
        disponibles_inegi = set(zip(inegi["ANIO"], inegi["MES"]))
        disponibles_omc = set(zip(omc["ANIO"], omc["MES"]))
        meses_ok = [m for m, p in zip(meses, pares_act) if p in disponibles_inegi or p in disponibles_omc]
        if meses_ok and len(meses_ok) < len(meses):
            print(f"Aviso: sin datos para {[m for m in meses if m not in meses_ok]} de FY{fy}; se comparan solo {meses_ok}.")
            meses = meses_ok
            pares_act = fy_a_meses(fy, meses)
    pares_ant = fy_a_meses(fy - 1, meses)

    v_act = filtrar_periodo(inegi, pares_act).groupby("MARCA")["VENTAS"].sum()
    v_ant = filtrar_periodo(inegi, pares_ant).groupby("MARCA")["VENTAS"].sum()
    i_act_df = filtrar_periodo(omc, pares_act)
    i_ant_df = filtrar_periodo(omc, pares_ant)
    i_act = i_act_df.groupby("MARCA")["INVERSION"].sum()
    i_ant = i_ant_df.groupby("MARCA")["INVERSION"].sum()

    rank_ventas = v_act.rank(ascending=False, method="min")
    rank_inv = i_act.rank(ascending=False, method="min")

    tot_v_act, tot_v_ant = v_act.sum(), v_ant.sum()
    tot_i_act, tot_i_ant = i_act.sum(), i_ant.sum()

    mix_marca = i_act_df.pivot_table(index="MEDIO", columns="MARCA", values="INVERSION", aggfunc="sum").fillna(0)
    mix_ind = i_act_df.groupby("MEDIO")["INVERSION"].sum()

    def div(a, b):
        return a / b if b else np.nan

    datos = {}
    for marca in ["INDUSTRY"] + MARCAS_V1:
        if marca == "INDUSTRY":
            va, vp, ia, ip = tot_v_act, tot_v_ant, tot_i_act, tot_i_ant
            mix = mix_ind
        else:
            va, vp = v_act.get(marca, 0), v_ant.get(marca, 0)
            ia, ip = i_act.get(marca, 0), i_ant.get(marca, 0)
            mix = mix_marca[marca] if marca in mix_marca.columns else pd.Series(dtype=float)
        som_a, som_p = div(va, tot_v_act), div(vp, tot_v_ant)
        soi_a, soi_p = div(ia, tot_i_act), div(ip, tot_i_ant)
        tot_mix = mix.sum()
        datos[marca] = {
            "rank_ventas": rank_ventas.get(marca, np.nan),
            "rank_inv": rank_inv.get(marca, np.nan),
            "som_a": som_a, "som_p": som_p,
            "ventas_a": va, "ventas_p": vp,
            "soi_a": soi_a, "soi_p": soi_p,
            "ai_a": div(soi_a, som_a), "ai_p": div(soi_p, som_p),
            "inv_a": ia, "inv_p": ip,
            "mix": {m: div(mix.get(m, 0), tot_mix) for m in MEDIOS_ORDEN},
        }
    etiq_a = etiqueta_periodo(fy, meses)
    etiq_p = etiqueta_periodo(fy - 1, meses)
    return datos, etiq_a, etiq_p


def fmt_pct(x, dec=2, vacio_si_cero=False):
    if x is None or pd.isna(x):
        return ""
    if vacio_si_cero and abs(x) < 1e-12:
        return ""
    return f"{x * 100:.{dec}f}%"


def fmt_num(x):
    return "" if pd.isna(x) else f"{x:,.0f}"


def fmt_mdp(x):
    return "" if pd.isna(x) else f"${x / 1e6:,.2f} M"


def fmt_ratio(x):
    return "" if pd.isna(x) or np.isinf(x) else f"{x:.2f}"


def fmt_rank(x):
    return "" if pd.isna(x) else f"{int(x)}"


def celda(ax, x, y, w, h, texto="", fondo=BLANCO, color=TEXTO, size=10, bold=False, ha="center", borde="#FFFFFF", lw=1.2, escala=1.0):
    ax.add_patch(Rectangle((x, y), w, h, facecolor=fondo, edgecolor=borde, linewidth=lw))
    if texto != "":
        tx = x + w / 2 if ha == "center" else (x + w - 0.08 if ha == "right" else x + 0.08)
        ax.text(tx, y + h / 2, texto, ha=ha, va="center", fontsize=size * escala, color=color,
                fontweight="bold" if bold else "normal")


W_SEC, W_LAB, W_IND, W_MARCA = 0.7, 1.6, 2.0, 1.75
FILAS_RANK = ("rank_ventas", "rank_inv")


def filas_visual1():
    filas = [
        ("SALES", "header", 0.9),
        ("SALES", "rank_ventas", 0.6),
        ("SALES", "som_a", 0.6),
        ("SALES", "som_p", 0.45),
        ("SALES", "ventas_a", 0.35),
        ("SALES", "ventas_p", 0.35),
        (None, "gap", 0.35),
        ("INVESTMENT", "rank_inv", 0.6),
        ("INVESTMENT", "soi_a", 0.6),
        ("INVESTMENT", "soi_p", 0.45),
        ("INVESTMENT", "ai_a", 0.6),
        ("INVESTMENT", "ai_p", 0.45),
        ("INVESTMENT", "inv_a", 0.35),
        ("INVESTMENT", "inv_p", 0.35),
        (None, "gap", 0.35),
    ]
    filas += [("MEDIA MIX", f"mix_{m}", 0.45) for m in MEDIOS_ORDEN]
    return filas


def tamano_visual1():
    alto = sum(h for _, _, h in filas_visual1()) + 0.3
    ancho = W_SEC + W_LAB + W_IND + W_MARCA * len(MARCAS_V1)
    return ancho, alto


def dibujar_visual1_en_ax(ax, datos, etiq_a, etiq_p, escala=1.0):
    marcas = MARCAS_V1
    w_sec, w_lab, w_ind, w_m = W_SEC, W_LAB, W_IND, W_MARCA
    filas = filas_visual1()
    alto_total = sum(h for _, _, h in filas)
    ancho_total = w_sec + w_lab + w_ind + w_m * len(marcas)
    ax.clear()
    ax.set_xlim(0, ancho_total)
    ax.set_ylim(0, alto_total + 0.3)
    ax.axis("off")
    ax.set_facecolor(GRIS_FONDO)

    def c(*args, **kw):
        celda(*args, escala=escala, **kw)

    x_ind = w_sec + w_lab
    x_marca = {m: x_ind + w_ind + i * w_m for i, m in enumerate(marcas)}
    y = alto_total
    secciones = {}

    etiquetas_fila = {
        "som_a": (etiq_a, "SOM"), "som_p": (etiq_p, None),
        "ventas_a": (etiq_a, None), "ventas_p": (etiq_p, None),
        "rank_ventas": ("", "Rank by Sales"),
        "rank_inv": ("", "Rank by Inv."),
        "soi_a": (etiq_a, "SOI"), "soi_p": (etiq_p, None),
        "ai_a": (etiq_a, "AI"), "ai_p": (etiq_p, None),
        "inv_a": (etiq_a, None), "inv_p": (etiq_p, None),
    }

    for sec, clave, h in filas:
        y -= h
        if clave == "gap":
            continue
        secciones.setdefault(sec, [y + h, y])
        secciones[sec][1] = y

        if clave == "header":
            c(ax, w_sec, y, w_lab, h, "", GRIS_FONDO)
            c(ax, x_ind, y, w_ind, h, "INDUSTRY", GRIS_CLARO, size=15)
            for m in marcas:
                foco = m == MARCA_FOCO
                c(ax, x_marca[m], y, w_m, h, m, ROJO if foco else BLANCO,
                  BLANCO if foco else TEXTO, size=14, bold=foco)
            continue

        if clave.startswith("mix_"):
            medio = clave[4:]
            c(ax, w_sec, y, w_lab, h, medio, GRIS, size=9, ha="right", bold=True)
            c(ax, x_ind, y, w_ind, h, fmt_pct(datos["INDUSTRY"]["mix"][medio], vacio_si_cero=True), BLANCO, size=13)
            for m in marcas:
                foco = m == MARCA_FOCO
                c(ax, x_marca[m], y, w_m, h, fmt_pct(datos[m]["mix"][medio], vacio_si_cero=True),
                  ROJO if foco else BLANCO, BLANCO if foco else TEXTO, size=13)
            continue

        lab, grande = etiquetas_fila[clave]
        actual = clave.endswith("_a")
        principal = clave in ("som_a", "soi_a", "ai_a") + FILAS_RANK
        c(ax, w_sec, y, w_lab, h, lab, GRIS if principal else GRIS_CLARO,
          size=12 if principal else 8, ha="right", bold=principal)

        if clave in ("ventas_a", "ventas_p"):
            c(ax, x_ind, y, w_ind, h, fmt_num(datos["INDUSTRY"][clave]), BLANCO, size=9)
        elif clave in ("inv_a", "inv_p"):
            c(ax, x_ind, y, w_ind, h, fmt_mdp(datos["INDUSTRY"][clave]), BLANCO, size=9, bold=True)
        elif clave in ("som_p", "soi_p", "ai_p"):
            pass
        elif clave in FILAS_RANK:
            c(ax, x_ind, y, w_ind, h, grande, GRIS_FONDO, size=14, ha="right")

        for m in marcas:
            d = datos[m]
            foco = m == MARCA_FOCO
            if clave in ("som_a", "som_p", "soi_a", "soi_p"):
                txt = fmt_pct(d[clave])
            elif clave in ("ai_a", "ai_p"):
                txt = fmt_ratio(d[clave])
            elif clave in ("ventas_a", "ventas_p"):
                txt = fmt_num(d[clave])
            elif clave in ("inv_a", "inv_p"):
                txt = fmt_mdp(d[clave])
            else:
                txt = fmt_rank(d[clave])

            if foco:
                fondo = ROJO_OSCURO if (principal and clave not in FILAS_RANK) or clave in ("ventas_a", "inv_a") else ROJO_CLARO
                color = BLANCO
            else:
                fondo = GRIS if principal and clave not in FILAS_RANK else (GRIS_CLARO if not actual else BLANCO)
                if clave in FILAS_RANK:
                    fondo = BLANCO
                color = TEXTO
            size = 18 if principal else (12 if clave in ("som_p", "soi_p", "ai_p") else 9)
            if foco and principal:
                size = 20
            c(ax, x_marca[m], y, w_m, h, txt, fondo, color, size=size, bold=foco)

    y_cursor = alto_total
    pos = {}
    for sec, clave, h in filas:
        pos[clave] = (y_cursor - h, h)
        y_cursor -= h

    ys, hs = pos["som_a"]
    yb = pos["som_p"][0]
    c(ax, x_ind, yb, w_ind, ys + hs - yb, "", GRIS)
    ax.text(x_ind + w_ind - 0.1, ys + hs / 2, "SOM", ha="right", va="center", fontsize=16 * escala, color=TEXTO)
    for k1, k2, t in (("soi_a", "soi_p", "SOI"), ("ai_a", "ai_p", "AI")):
        ya, ha_ = pos[k1]
        yb = pos[k2][0]
        c(ax, x_ind, yb, w_ind, ya + ha_ - yb, "", GRIS)
        ax.text(x_ind + w_ind - 0.1, ya + ha_ / 2, t, ha="right", va="center", fontsize=16 * escala, color=TEXTO)

    for sec, (ytop, ybot) in secciones.items():
        if sec is None:
            continue
        ax.add_patch(Rectangle((0.05, ybot), w_sec - 0.15, ytop - ybot, facecolor=GRIS_OSCURO, edgecolor="none"))
        ax.text(w_sec / 2 - 0.05, (ytop + ybot) / 2, sec, rotation=90, ha="center", va="center",
                fontsize=15 * escala, color="#555555")



def dibujar_visual1(datos, etiq_a, etiq_p, archivo_salida="visual1_nissan.png"):
    ancho, alto = tamano_visual1()
    fig, ax = plt.subplots(figsize=(ancho, alto))
    fig.patch.set_facecolor(GRIS_FONDO)
    dibujar_visual1_en_ax(ax, datos, etiq_a, etiq_p)
    plt.tight_layout()
    fig.savefig(archivo_salida, dpi=200, bbox_inches="tight", facecolor=fig.get_facecolor())
    print(f"Visual 1 guardado en: {archivo_salida}")
    return fig


def calcular_visual2(omc):
    columna = "ANIO" if TIPO_ANIO_V2.upper() == "CY" else "FY"
    anios = ANIOS_V2 if columna == "ANIO" else [a % 100 if a > 100 else a for a in ANIOS_V2]
    tabla = omc[omc[columna].isin(anios)].pivot_table(index="MARCA", columns=columna, values="INVERSION", aggfunc="sum").fillna(0)
    for a in anios:
        if a not in tabla.columns:
            tabla[a] = 0.0
    tabla = tabla[anios]
    totales = tabla.sum()
    ranks = tabla.rank(ascending=False, method="min")
    chinas = tabla.loc[tabla.index.isin(MARCAS_CHINAS)].sum()

    orden_col = ORDENAR_V2_POR if columna == "ANIO" else (ORDENAR_V2_POR % 100 if ORDENAR_V2_POR > 100 else ORDENAR_V2_POR)
    if orden_col not in anios:
        orden_col = anios[-1]
    resto = tabla.drop(index=[MARCA_FOCO], errors="ignore").sort_values(orden_col, ascending=False).head(TOP_N_V2)

    filas = []
    if MARCA_FOCO in tabla.index:
        filas.append((MARCA_FOCO, tabla.loc[MARCA_FOCO], ranks.loc[MARCA_FOCO], "foco"))
    filas.append(("CHINESE BRANDS", chinas, pd.Series(np.nan, index=anios), "foco"))
    for marca, fila in resto.iterrows():
        filas.append((marca, fila, ranks.loc[marca], "china" if marca in MARCAS_CHINAS else "normal"))
    etiquetas = [str(a) if columna == "ANIO" else f"FY{a}" for a in anios]
    return filas, anios, etiquetas, totales


def dibujar_visual2(filas, anios, etiquetas, totales, archivo_salida="visual2_soi.png"):
    w_marca = 2.4
    w_cols = [0.9, 1.7, 1.4, 0.9]
    w_bloque = sum(w_cols)
    h_fila, h_tit, h_sub = 0.36, 0.42, 0.38
    ancho = w_marca + w_bloque * len(anios)
    alto = h_tit + h_sub + h_fila * len(filas)

    fig, ax = plt.subplots(figsize=(ancho * 0.95, alto * 0.95))
    ax.set_xlim(0, ancho)
    ax.set_ylim(0, alto)
    ax.axis("off")
    fig.patch.set_facecolor(BLANCO)

    colores_tit = [ROJO, "#3A3A3A"]
    y_tit = alto - h_tit
    y_sub = y_tit - h_sub
    celda(ax, 0, y_sub, w_marca, h_tit + h_sub, "", "#3A3A3A", borde="#3A3A3A")
    for i, (a, et) in enumerate(zip(anios, etiquetas)):
        x0 = w_marca + i * w_bloque
        c = colores_tit[i % 2]
        celda(ax, x0, y_tit, w_bloque, h_tit, et, c, BLANCO, size=14, bold=True, borde=c)
        x = x0
        for w, t in zip(w_cols, ["Rank", "Investment", "INV (MDP)", "SOI"]):
            celda(ax, x, y_sub, w, h_sub, t, c, BLANCO, size=11, bold=True, borde=c)
            x += w

    for j, (marca, valores, ranks, tipo) in enumerate(filas):
        y = y_sub - (j + 1) * h_fila
        if tipo == "foco":
            fondo, color, bold = ROJO_CLARO, BLANCO, True
        elif tipo == "china":
            fondo, color, bold = BEIGE, TEXTO, False
        else:
            fondo, color, bold = (GRIS_FONDO if j % 2 == 0 else BLANCO), TEXTO, False
        celda(ax, 0, y, w_marca, h_fila, marca, fondo, color, size=11, bold=bold, ha="left", borde="#BBBBBB", lw=0.5)
        for i, a in enumerate(anios):
            x = w_marca + i * w_bloque
            v = valores[a]
            soi = v / totales[a] if totales[a] else np.nan
            textos = [
                fmt_rank(ranks[a]) if v > 0 else "",
                f"{v:,.0f}" if v else "",
                f"$ {v / 1e6:,.1f}" if v else "",
                f"{soi * 100:.0f}%" if not pd.isna(soi) else "",
            ]
            alins = ["center", "right", "right", "center"]
            for w, t, al in zip(w_cols, textos, alins):
                celda(ax, x, y, w, h_fila, t, fondo, color, size=10.5, bold=bold, ha=al, borde="#BBBBBB", lw=0.5)
                x += w
    for i in range(1, len(anios)):
        xv = w_marca + i * w_bloque
        ax.plot([xv, xv], [0, y_sub], color="#555555", lw=1.5)

    plt.tight_layout()
    fig.savefig(archivo_salida, dpi=200, bbox_inches="tight", facecolor=fig.get_facecolor())
    print(f"Visual 2 guardado en: {archivo_salida}")
    return fig


def fys_disponibles(omc, inegi):
    fy_inegi = set(np.where(inegi["MES"] >= 4, inegi["ANIO"] - 2000, inegi["ANIO"] - 2001))
    fy_omc = set(omc["FY"])
    fys = sorted(f for f in fy_inegi | fy_omc if (f - 1) in (fy_inegi | fy_omc))
    return fys or sorted(fy_inegi | fy_omc)


def etiquetas_meses(fy):
    return [f"{m} {a}" for m, (a, _) in zip(MESES_FY, fy_a_meses(fy, MESES_FY))]


def visual1_interactivo(omc, inegi):
    fys = fys_disponibles(omc, inegi)
    fy_ini = FY_ACTUAL if FY_ACTUAL in fys else fys[-1]
    estado = {"fy": fy_ini, "datos": None, "etiq": None}

    ancho, alto = tamano_visual1()
    ancho_panel = 3.0
    fig = plt.figure(figsize=((ancho + ancho_panel) * ESCALA_V1, alto * ESCALA_V1))
    fig.patch.set_facecolor(GRIS_FONDO)
    frac = ancho / (ancho + ancho_panel)
    ax = fig.add_axes([0.0, 0.0, frac, 1.0])
    x_panel = frac + 0.01
    w_panel = 1 - x_panel - 0.01

    fig.text(x_panel, 0.97, "Fiscal Year", fontsize=11, fontweight="bold", va="top")
    ax_fy = fig.add_axes([x_panel, 0.80, w_panel, 0.13], facecolor=BLANCO)
    radio = RadioButtons(ax_fy, [f"FY{f}" for f in fys], active=fys.index(fy_ini))

    fig.text(x_panel, 0.775, "Meses", fontsize=11, fontweight="bold", va="top")
    ax_meses = fig.add_axes([x_panel, 0.30, w_panel, 0.44], facecolor=BLANCO)
    checks = CheckButtons(ax_meses, etiquetas_meses(fy_ini), [m in MESES_SELECCIONADOS for m in MESES_FY])

    ax_b1 = fig.add_axes([x_panel, 0.23, w_panel / 2 - 0.005, 0.05])
    ax_b2 = fig.add_axes([x_panel + w_panel / 2 + 0.005, 0.23, w_panel / 2 - 0.005, 0.05])
    ax_b3 = fig.add_axes([x_panel, 0.16, w_panel / 2 - 0.005, 0.05])
    ax_b4 = fig.add_axes([x_panel + w_panel / 2 + 0.005, 0.16, w_panel / 2 - 0.005, 0.05])
    ax_b5 = fig.add_axes([x_panel, 0.09, w_panel, 0.05])
    ax_b6 = fig.add_axes([x_panel, 0.02, w_panel, 0.05])
    b_h1 = Button(ax_b1, "H1")
    b_h2 = Button(ax_b2, "H2")
    b_todo = Button(ax_b3, "Todo")
    b_nada = Button(ax_b4, "Ninguno")
    b_aplicar = Button(ax_b5, "Aplicar", color=ROJO_CLARO, hovercolor=ROJO)
    b_guardar = Button(ax_b6, "Guardar PNG")

    def meses_marcados():
        return [m for m, v in zip(MESES_FY, checks.get_status()) if v]

    def redibujar(_=None):
        meses = meses_marcados()
        if not meses:
            print("Selecciona al menos un mes.")
            return
        datos, etiq_a, etiq_p = calcular_visual1(omc, inegi, estado["fy"], meses)
        estado["datos"], estado["etiq"] = datos, (etiq_a, etiq_p)
        dibujar_visual1_en_ax(ax, datos, etiq_a, etiq_p, escala=ESCALA_V1)
        fig.canvas.draw_idle()

    def marcar(seleccion):
        for i, m in enumerate(MESES_FY):
            if checks.get_status()[i] != (m in seleccion):
                checks.set_active(i)
        redibujar()

    def cambiar_fy(etiqueta):
        estado["fy"] = int(etiqueta.replace("FY", ""))
        for txt, nueva in zip(checks.labels, etiquetas_meses(estado["fy"])):
            txt.set_text(nueva)
        redibujar()

    def guardar(_):
        if estado["datos"] is None:
            return
        etiq_a, etiq_p = estado["etiq"]
        nombre = os.path.join(CARPETA, f"visual1_nissan_{etiq_a.replace(' ', '_').replace('+', '_')}.png")
        f = dibujar_visual1(estado["datos"], etiq_a, etiq_p, nombre)
        plt.close(f)

    radio.on_clicked(cambiar_fy)
    b_h1.on_clicked(lambda _: marcar(MESES_FY[:6]))
    b_h2.on_clicked(lambda _: marcar(MESES_FY[6:]))
    b_todo.on_clicked(lambda _: marcar(MESES_FY))
    b_nada.on_clicked(lambda _: marcar([]))
    b_aplicar.on_clicked(redibujar)
    b_guardar.on_clicked(guardar)

    fig._controles = (radio, checks, b_h1, b_h2, b_todo, b_nada, b_aplicar, b_guardar)
    redibujar()
    return fig


def main():
    omc = cargar_omc()
    inegi = cargar_inegi()

    faltan_inegi = [m for m in MARCAS_V1 if m not in set(inegi["MARCA"])]
    faltan_omc = [m for m in MARCAS_V1 if m not in set(omc["MARCA"])]
    if faltan_inegi:
        print(f"Aviso: marcas sin ventas INEGI (revisa ALIAS_MARCAS): {faltan_inegi}")
    if faltan_omc:
        print(f"Aviso: marcas sin inversion OMC (revisa ALIAS_MARCAS): {faltan_omc}")

    if MODO_INTERACTIVO:
        visual1_interactivo(omc, inegi)
    else:
        datos, etiq_a, etiq_p = calcular_visual1(omc, inegi, FY_ACTUAL, MESES_SELECCIONADOS)
        dibujar_visual1(datos, etiq_a, etiq_p, os.path.join(CARPETA, "visual1_nissan.png"))

    filas, anios, etiquetas, totales = calcular_visual2(omc)
    dibujar_visual2(filas, anios, etiquetas, totales, os.path.join(CARPETA, "visual2_soi.png"))

    plt.show()


if __name__ == "__main__":
    main()
