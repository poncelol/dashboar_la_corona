"""
Arma "BASE LA CORONA 2024-2026.xlsx" a partir de las extracciones de los cubos (tablas dinámicas en formato tabular):
  ventas.xlsx  -> VENTAS MENSUAL:  UNIDAD OPERATIVA | CLAVE ARTICULO | ARTICULO | PRODUCTO | ANIO | DSC MES |
                                   IMPORTE SURTIDO VENTA | PIEZAS TOTALES SURTIDAS
  compras.xlsx -> COMPRAS MENSUAL: UNIDAD OPERATIVA | CLAVE ARTICULO | ARTICULO | PRODUCTO | ANIO | DSC MES |
                                   IMPORTE SURTIDO COSTO | IMPORTE PEDIDO | PIEZAS TOTALES SURTIDAS

Uso:  python construir_base.py <carpeta con ventas.xlsx y compras.xlsx>
"""
import sys
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

CARPETA = Path(__file__).parent
SALIDA = CARPETA / "BASE LA CORONA 2024-2026.xlsx"
MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre",
         "Noviembre", "Diciembre"]
GUINDA, DORADO, VERDE, CLARO = "9D2449", "BC955C", "235B4E", "F7F3EA"
DINERO = '"$"#,##0.00'
# Nombres de las columnas de detalle en el Excel (el tablero los lee con estos nombres)
COL_COMPRAS = {"IMPORTE": "IMPORTE SURTIDO (COSTO)", "PIEZAS": "PIEZAS SURTIDAS"}
COL_VENTAS = {"IMPORTE": "IMPORTE VENTA", "PIEZAS": "PIEZAS VENDIDAS"}
ENTERO = "#,##0"


def leer(ruta: Path, medidas: list) -> pd.DataFrame:
    vista = pd.read_excel(ruta, header=None, nrows=20)
    fila = next(i for i in range(len(vista)) if str(vista.iat[i, 0]).strip() == "UNIDAD OPERATIVA")
    d = pd.read_excel(ruta, header=fila)
    d.columns = ["UNIDAD OPERATIVA", "CLAVE ARTICULO", "ARTICULO", "PRODUCTO", "AÑO", "MES", *medidas]
    d = d[pd.to_numeric(d["AÑO"], errors="coerce").notna()].copy()
    d["AÑO"] = d["AÑO"].astype(int)
    d["CLAVE ARTICULO"] = pd.to_numeric(d["CLAVE ARTICULO"], errors="coerce").astype("Int64").astype(str)
    d["MES"] = d["MES"].astype(str).str.strip().str.capitalize()
    d["NUM MES"] = d["MES"].map({m: i for i, m in enumerate(MESES, start=1)}).astype(int)
    for m in medidas:
        d[m] = pd.to_numeric(d[m], errors="coerce").fillna(0)
    for c in ("UNIDAD OPERATIVA", "ARTICULO", "PRODUCTO"):
        d[c] = d[c].astype(str).str.strip()
    d = d[(d[medidas] != 0).any(axis=1)]
    orden = ["AÑO", "NUM MES", "MES", "UNIDAD OPERATIVA", "CLAVE ARTICULO", "ARTICULO", "PRODUCTO", *medidas]
    return d[orden].sort_values(["AÑO", "NUM MES", "UNIDAD OPERATIVA", "CLAVE ARTICULO"]).reset_index(drop=True)


def uo_por_mes(d: pd.DataFrame) -> pd.DataFrame:
    """Unidad operativa en renglones; cada mes de cada año en columnas, con total por año."""
    p = d.pivot_table(index="UNIDAD OPERATIVA", columns=["AÑO", "NUM MES"], values="IMPORTE", aggfunc="sum",
                      fill_value=0)
    cols = {}
    for anio in sorted({a for a, _ in p.columns}):
        for m in range(1, 13):
            if (anio, m) in p.columns:
                cols[f"{MESES[m - 1][:3]} {anio}"] = p[(anio, m)]
        cols[f"TOTAL {anio}"] = p.loc[:, [c for c in p.columns if c[0] == anio]].sum(axis=1)
    t = pd.DataFrame(cols)
    t = t.loc[t[[c for c in t.columns if c.startswith("TOTAL")]].sum(axis=1).sort_values(ascending=False).index]
    t.loc["TOTAL"] = t.sum()
    return t.reset_index().rename(columns={"index": "UNIDAD OPERATIVA"})


def formato(ws, monedas=(), enteros=(), anchos=None, total=False, titulo=None):
    borde = Border(bottom=Side(style="thin", color="E5E7EB"))
    fila_cab = 3 if titulo else 1
    if titulo:
        ws.insert_rows(1, 2)
        ws["A1"] = titulo
        ws["A1"].font = Font(bold=True, size=14, color=GUINDA)
    for c in ws[fila_cab]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=GUINDA)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[fila_cab].height = 30
    for fila in ws.iter_rows(min_row=fila_cab + 1):
        for c in fila:
            c.border = borde
            if c.column in monedas:
                c.number_format = DINERO
            elif c.column in enteros:
                c.number_format = ENTERO
    if total:
        for c in ws[ws.max_row]:
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor=CLARO)
    for i in range(1, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(i)].width = (anchos or {}).get(i, 15)
    ws.freeze_panes = ws.cell(row=fila_cab + 1, column=2)
    ws.auto_filter.ref = f"A{fila_cab}:{get_column_letter(ws.max_column)}{ws.max_row - (1 if total else 0)}"


def por_pedido(ruta: Path, catalogo: pd.DataFrame) -> pd.DataFrame:
    """Surtido acomodado en el mes en que se hizo cada pedido.
    pedidos.xlsx: UNIDAD OPERATIVA | CLAVE ARTICULO | PEDIDO | ANIO | DSC MES | IMPORTE SURTIDO COSTO | IMPORTE PEDIDO,
    con 2023 incluido para alcanzar los pedidos de fin de 2023 que se surtieron en 2024.
    Cada pedido (unidad operativa + número de pedido) se fecha en el primer mes en que tiene importe pedido; todo lo
    que se surtió de ese pedido, en ese mes o después, cuenta para ese mes."""
    vista = pd.read_excel(ruta, header=None, nrows=20)
    fila = next(i for i in range(len(vista)) if str(vista.iat[i, 0]).strip() == "UNIDAD OPERATIVA")
    d = pd.read_excel(ruta, header=fila)
    d.columns = ["UNIDAD OPERATIVA", "CLAVE ARTICULO", "PEDIDO", "AÑO", "MES", "IMPORTE SURTIDO", "IMPORTE PEDIDO"]
    d = d[pd.to_numeric(d["AÑO"], errors="coerce").notna()].copy()
    d["AÑO"] = d["AÑO"].astype(int)
    d["CLAVE ARTICULO"] = pd.to_numeric(d["CLAVE ARTICULO"], errors="coerce").astype("Int64").astype(str)
    d["PEDIDO"] = d["PEDIDO"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    d["UNIDAD OPERATIVA"] = d["UNIDAD OPERATIVA"].astype(str).str.strip()
    d["NUM MES"] = d["MES"].astype(str).str.strip().str.capitalize().map(
        {m: i for i, m in enumerate(MESES, start=1)}).astype(int)
    for m in ("IMPORTE SURTIDO", "IMPORTE PEDIDO"):
        d[m] = pd.to_numeric(d[m], errors="coerce").fillna(0)
    d["PERIODO"] = d["AÑO"] * 100 + d["NUM MES"]
    llave = ["UNIDAD OPERATIVA", "PEDIDO"]
    # Mes del pedido: el primero con importe pedido; si nunca lo tuvo en el rango, el primero en que aparece
    con_ped = d[d["IMPORTE PEDIDO"] != 0].groupby(llave)["PERIODO"].min()
    cualquiera = d.groupby(llave)["PERIODO"].min()
    fecha = con_ped.reindex(cualquiera.index).fillna(cualquiera).astype(int).rename("PERIODO PEDIDO")
    d = d.join(fecha, on=llave)
    d["DESFASE"] = d["PERIODO"] != d["PERIODO PEDIDO"]
    r = (d.groupby(["PERIODO PEDIDO", "UNIDAD OPERATIVA", "CLAVE ARTICULO", "PEDIDO"])
          [["IMPORTE PEDIDO", "IMPORTE SURTIDO"]].sum().reset_index())
    r["AÑO"] = r["PERIODO PEDIDO"] // 100
    r["NUM MES"] = r["PERIODO PEDIDO"] % 100
    r = r[r["AÑO"] >= 2024]
    r["MES"] = r["NUM MES"].map(lambda m: MESES[m - 1])
    cat = catalogo.drop_duplicates("CLAVE ARTICULO").set_index("CLAVE ARTICULO")[["ARTICULO", "PRODUCTO"]]
    r = r.join(cat, on="CLAVE ARTICULO")
    r = r[(r[["IMPORTE PEDIDO", "IMPORTE SURTIDO"]] != 0).any(axis=1)]
    orden = ["AÑO", "NUM MES", "MES", "UNIDAD OPERATIVA", "PEDIDO", "CLAVE ARTICULO", "ARTICULO", "PRODUCTO",
             "IMPORTE PEDIDO", "IMPORTE SURTIDO"]
    return r[orden].sort_values(["AÑO", "NUM MES", "UNIDAD OPERATIVA", "PEDIDO", "CLAVE ARTICULO"]).reset_index(drop=True)


def main(origen: Path):
    v = leer(origen / "ventas.xlsx", ["IMPORTE", "PIEZAS"])
    c = leer(origen / "compras.xlsx", ["IMPORTE", "IMPORTE PEDIDO", "PIEZAS"])

    # Resumen mensual: compras y ventas por año y mes
    rc = c.groupby(["AÑO", "NUM MES", "MES"])["IMPORTE"].sum().rename("COMPRAS SURTIDAS")
    rv = v.groupby(["AÑO", "NUM MES", "MES"])[["IMPORTE", "PIEZAS"]].sum().rename(
        columns={"IMPORTE": "VENTAS", "PIEZAS": "PIEZAS VENDIDAS"})
    res = pd.concat([rc, rv], axis=1).fillna(0).reset_index().sort_values(["AÑO", "NUM MES"])
    res["VENTAS / COMPRAS"] = (res["VENTAS"] / res["COMPRAS SURTIDAS"]).where(res["COMPRAS SURTIDAS"] > 0)
    res = res.drop(columns="NUM MES")
    anual = res.groupby("AÑO")[["COMPRAS SURTIDAS", "VENTAS", "PIEZAS VENDIDAS"]].sum().reset_index()
    anual["VENTAS / COMPRAS"] = anual["VENTAS"] / anual["COMPRAS SURTIDAS"]

    with pd.ExcelWriter(SALIDA, engine="openpyxl") as w:
        anual.to_excel(w, sheet_name="Resumen", index=False, startrow=0)
        res.to_excel(w, sheet_name="Resumen mensual", index=False)
        uo_por_mes(c).to_excel(w, sheet_name="Compras UO x mes", index=False)
        uo_por_mes(v).to_excel(w, sheet_name="Ventas UO x mes", index=False)
        c.rename(columns=COL_COMPRAS).to_excel(w, sheet_name="Compras", index=False)
        v.rename(columns=COL_VENTAS).to_excel(w, sheet_name="Ventas", index=False)
        if (origen / "pedidos.xlsx").exists():
            pp = por_pedido(origen / "pedidos.xlsx", pd.concat([c, v]))
            pp.to_excel(w, sheet_name="Pedido vs surtido", index=False)
            formato(w.sheets["Pedido vs surtido"], monedas=(9, 10),
                    anchos={1: 7, 2: 8, 3: 12, 4: 30, 5: 14, 6: 12, 7: 42, 8: 26, 9: 18, 10: 18})
            print(f"pedido vs surtido: {len(pp):,} renglones")

        formato(w.sheets["Resumen"], monedas=(2, 3), enteros=(4,), anchos={1: 10, 2: 22, 3: 22, 4: 18, 5: 16},
                titulo="La Corona (CVE 217) · Compras surtidas y ventas por año")
        for celda in w.sheets["Resumen"]["E"][3:]:
            celda.number_format = '0.00"x"'
        formato(w.sheets["Resumen mensual"], monedas=(3, 4), enteros=(5,),
                anchos={1: 8, 2: 13, 3: 20, 4: 20, 5: 17, 6: 15})
        for celda in w.sheets["Resumen mensual"]["F"][1:]:
            celda.number_format = '0.00"x"'
        for hoja in ("Compras UO x mes", "Ventas UO x mes"):
            ws = w.sheets[hoja]
            formato(ws, monedas=tuple(range(2, ws.max_column + 1)), anchos={1: 34}, total=True)
            for i, c_ in enumerate(ws[1], start=1):
                if str(c_.value).startswith("TOTAL"):
                    c_.fill = PatternFill("solid", fgColor=DORADO)
                    ws.column_dimensions[get_column_letter(i)].width = 18
                    for fila in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                        fila[0].font = Font(bold=True)
        formato(w.sheets["Compras"], monedas=(8, 9), enteros=(10,),
                anchos={1: 7, 2: 8, 3: 12, 4: 30, 5: 12, 6: 42, 7: 26, 8: 18, 9: 18, 10: 12})
        formato(w.sheets["Ventas"], monedas=(8,), enteros=(9,),
                anchos={1: 7, 2: 8, 3: 12, 4: 30, 5: 12, 6: 42, 7: 26, 8: 18, 9: 12})
        notas = w.book.create_sheet("Notas", 0)
        texto = [
            ("La Corona · Base de datos de compras surtidas y ventas 2024–2026", True),
            ("Proveedor: FÁBRICA DE JABÓN LA CORONA, S.A. DE C.V. (CVE 217)", False),
            ("", False),
            ("Compras surtidas: cubo COMPRAS MENSUAL, medida IMPORTE SURTIDO COSTO. Filtros: corporativo DICONSA "
             "(nueva estructura), programa de Abasto Rural, tipos de inventario 1, 6, 57, 301 y 302, movimientos "
             "-1, 26, 151 y 152 (los mismos del reporte «COMPRAS MENSUALES UO»).", False),
            ("Ventas: cubo VENTAS MENSUAL, medida IMPORTE SURTIDO VENTA y PIEZAS TOTALES SURTIDAS. Filtros: "
             "corporativo DICONSA (nueva estructura), programa de Abasto Rural (los mismos del reporte "
             "«VENTAS MENSUAL UO»).", False),
            ("Artículos del proveedor: los que el catálogo asigna a la clave de proveedor 217.", False),
            ("", False),
            ("Hojas: Resumen (por año) · Resumen mensual · Compras UO x mes · Ventas UO x mes · Compras y Ventas "
             "(detalle por año, mes, unidad operativa y artículo).", False),
            (f"2026 incluye hasta {MESES[int(v.loc[v['AÑO'] == v['AÑO'].max(), 'NUM MES'].max()) - 1].lower()} "
             "(el mes en curso puede ir incompleto).", False),
        ]
        for i, (t, negrita) in enumerate(texto, start=1):
            notas.cell(row=i, column=1, value=t).font = Font(bold=negrita, size=14 if negrita else 11,
                                                             color=GUINDA if negrita else "1F2937")
            notas.cell(row=i, column=1).alignment = Alignment(wrap_text=True, vertical="top")
        notas.column_dimensions["A"].width = 120
    print(f"{SALIDA.name}: compras {len(c):,} renglones (${c['IMPORTE'].sum():,.2f}), "
          f"ventas {len(v):,} renglones (${v['IMPORTE'].sum():,.2f})")


if __name__ == "__main__":
    main(Path(sys.argv[1]) if len(sys.argv) > 1 else CARPETA)
