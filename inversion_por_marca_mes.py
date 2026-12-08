import os
import unicodedata

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


try:
    CARPETA = os.path.dirname(os.path.abspath(__file__))
except NameError:
    CARPETA = os.getcwd()

ARCHIVO_OMC = os.path.join(CARPETA, "BASE OMC NissanActC.xlsx")
HOJA_OMC = 0
ARCHIVO_SALIDA = os.path.join(CARPETA, "Inversion_Anunciantes_Abr-Oct_2026.xlsx")

# Periodo a reportar (anio, mes) inclusive
DESDE = (2026, 4)
HASTA = (2026, 10)

COL_ANIO = "YEAR"
COL_MES = "Mes"
COL_MEDIO = "Medio"
COL_ANUNCIANTE = "Anunciante"
COL_INVERSION = "Inversion Final"

ANUNCIANTES_EXCLUIDOS = ["ND", "NULL", "EXCLUIR", ""]
MEDIOS_EXCLUIDOS = ["VENTAS"]

MESES = {
    "ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4, "MAYO": 5, "JUNIO": 6,
    "JULIO": 7, "AGOSTO": 8, "SEPTIEMBRE": 9, "SETIEMBRE": 9, "OCTUBRE": 10,
    "NOVIEMBRE": 11, "DICIEMBRE": 12,
}
NOMBRE_MES = {1: "Ene", 2: "Feb", 3: "Mar", 4: "Abr", 5: "May", 6: "Jun",
              7: "Jul", 8: "Ago", 9: "Sep", 10: "Oct", 11: "Nov", 12: "Dic"}


def normalizar(x):
    x = "" if pd.isna(x) else str(x)
    x = unicodedata.normalize("NFKD", x).encode("ascii", "ignore").decode("ascii")
    return " ".join(x.split()).upper()


def buscar_columna(df, nombre):
    for c in df.columns:
        if normalizar(c) == normalizar(nombre):
            return c
    raise KeyError(f"No encontre la columna '{nombre}'. Columnas: {list(df.columns)}")


def mes_a_numero(x):
    if pd.isna(x):
        return None
    if isinstance(x, (int, float)):
        return int(x)
    t = normalizar(x)
    if t.isdigit():
        return int(t)
    return MESES.get(t)


def cargar_base():
    df = pd.read_excel(ARCHIVO_OMC, sheet_name=HOJA_OMC)
    out = pd.DataFrame({
        "ANUNCIANTE": df[buscar_columna(df, COL_ANUNCIANTE)].map(normalizar),
        "MEDIO": df[buscar_columna(df, COL_MEDIO)].map(normalizar),
        "ANIO": pd.to_numeric(df[buscar_columna(df, COL_ANIO)], errors="coerce"),
        "MES": df[buscar_columna(df, COL_MES)].map(mes_a_numero),
        "INVERSION": pd.to_numeric(df[buscar_columna(df, COL_INVERSION)], errors="coerce").fillna(0),
    })
    sin_mes = out["MES"].isna().sum()
    if sin_mes:
        print(f"Aviso: {sin_mes} filas con mes no reconocido se omiten.")
    out = out.dropna(subset=["ANIO", "MES"])
    out["ANIO"] = out["ANIO"].astype(int)
    out["MES"] = out["MES"].astype(int)
    out = out[~out["ANUNCIANTE"].isin(ANUNCIANTES_EXCLUIDOS)]
    out = out[~out["MEDIO"].isin(MEDIOS_EXCLUIDOS)]
    return out


def periodos():
    lista = []
    anio, mes = DESDE
    while (anio, mes) <= HASTA:
        lista.append((anio, mes))
        mes += 1
        if mes > 12:
            anio, mes = anio + 1, 1
    return lista


def construir_tabla(base):
    meses = periodos()
    base = base[[(a, m) in set(meses) for a, m in zip(base["ANIO"], base["MES"])]]
    tabla = base.pivot_table(index="ANUNCIANTE", columns=["ANIO", "MES"], values="INVERSION",
                             aggfunc="sum", fill_value=0)
    tabla = tabla.reindex(columns=pd.MultiIndex.from_tuples(meses), fill_value=0)
    tabla.columns = [f"{NOMBRE_MES[m]}-{str(a)[2:]}" for a, m in meses]
    tabla["TOTAL"] = tabla.sum(axis=1)
    tabla = tabla.sort_values("TOTAL", ascending=False)
    tabla.index.name = "ANUNCIANTE"
    return tabla


def escribir_excel(tabla):
    total_general = tabla["TOTAL"].sum()
    salida = tabla.copy()
    salida["SOI"] = salida["TOTAL"] / total_general if total_general else 0
    salida = salida.reset_index()
    salida.insert(0, "RANK", range(1, len(salida) + 1))
    fila_tot = salida.drop(columns=["RANK", "ANUNCIANTE"]).sum()
    fila_tot["SOI"] = 1.0 if total_general else 0
    fila_tot["RANK"], fila_tot["ANUNCIANTE"] = None, "TOTAL"
    n_marcas = len(salida)
    salida = pd.concat([salida, fila_tot.to_frame().T[salida.columns]], ignore_index=True)

    with pd.ExcelWriter(ARCHIVO_SALIDA, engine="openpyxl") as writer:
        salida.to_excel(writer, sheet_name="Inversion", index=False, startrow=2)
        ws = writer.sheets["Inversion"]

        n_cols = len(salida.columns)
        fila_ini = 4
        fila_fin = fila_ini + n_marcas - 1
        fila_total = fila_fin + 1

        desde = f"{NOMBRE_MES[DESDE[1]]} {DESDE[0]}"
        hasta = f"{NOMBRE_MES[HASTA[1]]} {HASTA[0]}"
        ws["A1"] = f"Inversion Final por Anunciante y Mes ({desde} - {hasta})"
        ws["A1"].font = Font(bold=True, size=14, color="C0392B")

        col_soi = n_cols
        rojo = PatternFill("solid", fgColor="C0392B")
        gris = PatternFill("solid", fgColor="E6E6E6")
        rosa = PatternFill("solid", fgColor="F8D7D5")
        delgado = Side(style="thin", color="BBBBBB")
        borde = Border(left=delgado, right=delgado, top=delgado, bottom=delgado)

        for c in range(1, n_cols + 1):
            celda = ws.cell(row=3, column=c)
            celda.fill = rojo
            celda.font = Font(bold=True, color="FFFFFF")
            celda.alignment = Alignment(horizontal="center", vertical="center")
            celda.border = borde

        for r in range(fila_ini, fila_total + 1):
            es_total = r == fila_total
            es_nissan = ws.cell(row=r, column=2).value == "NISSAN"
            for c in range(1, n_cols + 1):
                celda = ws.cell(row=r, column=c)
                celda.border = borde
                if c >= 3 and c < col_soi:
                    celda.number_format = '$#,##0;-$#,##0;"-"'
                elif c == col_soi:
                    celda.number_format = "0.00%"
                if c == 1:
                    celda.alignment = Alignment(horizontal="center")
                if es_total:
                    celda.fill = gris
                    celda.font = Font(bold=True)
                elif es_nissan:
                    celda.fill = rosa
                    celda.font = Font(bold=True)

        ws.column_dimensions["A"].width = 7
        ws.column_dimensions["B"].width = 26
        for c in range(3, n_cols + 1):
            ws.column_dimensions[get_column_letter(c)].width = 16
        ws.column_dimensions[get_column_letter(col_soi)].width = 10
        ws.freeze_panes = "C4"
        ws.auto_filter.ref = f"A3:{get_column_letter(n_cols)}{fila_fin}"

    print(f"Archivo generado: {ARCHIVO_SALIDA}")
    print(f"Anunciantes: {n_marcas} | Inversion total: ${total_general:,.0f}")


def main():
    base = cargar_base()
    tabla = construir_tabla(base)
    if tabla.empty:
        print("No hay datos en el periodo seleccionado.")
        return
    escribir_excel(tabla)


if __name__ == "__main__":
    main()
