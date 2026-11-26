"""
pncp_core.py
Logica de los .ado del PNCP traducida a Python (pandas):
  pncp_cuadro_total, pncp_contrib_op, pncp_tabla_efectos, pncp_heatmap, pncp_top_op
No depende de Streamlit: se puede usar tambien desde Jupyter.
"""
from __future__ import annotations

import io
import numpy as np
import pandas as pd

# ---------------------------------------------------------------------------
# Etiquetas
# ---------------------------------------------------------------------------
OP_NOMBRES = {
    1: "Infraestructura económica y social",
    2: "Capital humano",
    3: "Ciencia, tecnología e innovación",
    4: "Financiamiento",
    5: "Mercado laboral",
    6: "Ambiente de negocios",
    7: "Comercio exterior",
    8: "Institucionalidad",
    9: "Sostenibilidad ambiental",
}

LAB = {
    "PBI": "PBI real", "PBI_nominal": "PBI nominal",
    "Produccion_F": "Producción bruta formal", "Produccion_II": "Producción bruta informal",
    "Consumo": "Consumo real de los hogares", "Consumo_F": "Consumo de bienes formales",
    "Consumo_II": "Consumo de bienes informales", "Consumo_IM": "Consumo de bienes importados",
    "Inversion_F": "Inversión privada formal", "Inversion_II": "Inversión informal",
    "Capital_F": "Capital formal", "Capital_II": "Capital informal",
    "Insumos_F": "Insumos intermedios formales", "Insumos_II": "Insumos intermedios informales",
    "Empleo_F": "Empleo formal", "Empleo_IF": "Empleo informal en firma formal",
    "Empleo_II": "Empleo en firma informal", "Empleo_total": "Empleo total",
    "Horas": "Horas trabajadas", "Salario_F": "Salario formal",
    "Salario_IF": "Salario informal en firma formal", "Salario_II": "Salario en firma informal",
    "Masa_salarial": "Masa salarial", "Utilidades_F": "Utilidades de la firma formal",
    "Utilidades_II": "Utilidades de la firma informal", "Exportaciones": "Exportaciones",
    "Importaciones": "Importaciones", "Demanda_externa": "Demanda externa",
    "Precio_export": "Precio de las exportaciones", "Nivel_precios": "Nivel de precios",
    "Recaudacion": "Recaudación nominal", "Inv_publica_gral": "Inversión pública",
    "Informalidad_emp": "Informalidad del empleo", "Informalidad_prod": "Informalidad de la producción",
    "Celdas_racionadas": "Celdas con restricción de colateral",
    "Utilizacion_F": "Utilización del capital formal", "CEV": "Bienestar (CEV)",
    "Empleo_inf": "Empleo informal (IF + II)",
    "Productividad": "Productividad laboral (PBI por trabajador)",
    "Recaudacion_real": "Recaudación real", "Salario_real_F": "Salario formal real",
}

SHORT = {
    "PBI": "PBI real", "PBI_nominal": "PBI nominal", "Produccion_F": "Prod. formal",
    "Produccion_II": "Prod. informal", "Consumo": "Consumo", "Consumo_F": "Consumo F",
    "Consumo_II": "Consumo II", "Consumo_IM": "Consumo import.", "Inversion_F": "Inversión F",
    "Inversion_II": "Inversión II", "Capital_F": "Capital F", "Capital_II": "Capital II",
    "Insumos_F": "Insumos F", "Insumos_II": "Insumos II", "Empleo_F": "Empleo formal",
    "Empleo_IF": "Empleo IF", "Empleo_II": "Empleo II", "Empleo_total": "Empleo total",
    "Empleo_inf": "Empleo informal", "Horas": "Horas", "Salario_F": "Salario F",
    "Salario_IF": "Salario IF", "Salario_II": "Salario II", "Salario_real_F": "Salario real F",
    "Masa_salarial": "Masa salarial", "Utilidades_F": "Utilidades F", "Utilidades_II": "Utilidades II",
    "Exportaciones": "Export.", "Importaciones": "Import.", "Demanda_externa": "Demanda ext.",
    "Precio_export": "Precio export.", "Nivel_precios": "Precios", "Recaudacion": "Recaudación",
    "Recaudacion_real": "Recaudación real", "Inv_publica_gral": "Inv. pública",
    "Informalidad_emp": "Informalidad empleo (p.p.)", "Informalidad_prod": "Informalidad prod. (p.p.)",
    "Celdas_racionadas": "Celdas racionadas (p.p.)", "Utilizacion_F": "Utilización K F",
    "Productividad": "Productividad", "CEV": "Bienestar (CEV)",
}

VARS_CUADRO41 = ["PBI", "Productividad", "Empleo_total", "Empleo_F", "Informalidad_emp",
                 "Inversion_F", "Capital_F", "Exportaciones", "Consumo", "Salario_F",
                 "Recaudacion_real", "Recaudacion", "Nivel_precios", "CEV"]

VARS_HEATMAP = ["PBI", "Productividad", "Empleo_total", "Empleo_F", "Empleo_inf",
                "Informalidad_emp", "Inversion_F", "Capital_F", "Exportaciones", "Consumo",
                "Salario_real_F", "Recaudacion_real", "Nivel_precios", "CEV"]

PP_VARS = ("Informalidad_emp", "Informalidad_prod", "Celdas_racionadas")
DERIVADAS = ["Empleo_inf", "Productividad", "Recaudacion_real", "Salario_real_F"]


def lab(v):
    return LAB.get(v, v)


def short(v):
    return SHORT.get(v, v.replace("_", " "))


def unidad(v, corta=False):
    if v in PP_VARS:
        return "p.p." if corta else "dif. p.p."
    if v == "CEV":
        return "% cons." if corta else "% del consumo"
    return "%" if corta else "var. %"


# ---------------------------------------------------------------------------
# Carga de datos
# ---------------------------------------------------------------------------
def leer_excel(fuente) -> dict:
    """Lee solo las pestanas necesarias (no carga 'celdas', que es muy grande)."""
    xl = pd.ExcelFile(fuente)
    hojas = [h for h in ["nacional", "base_nacional", "regional", "diccionario"] if h in xl.sheet_names]
    out = {h: xl.parse(h, dtype={"Medida": str}) for h in hojas}
    if "nacional" not in out or "base_nacional" not in out:
        raise ValueError("El Excel debe tener las pestañas 'nacional' y 'base_nacional'.")
    return out


def leer_hitos(fuente, hoja="PNCP"):
    """Devuelve (nombres_medida: dict cod->nombre, nombres_op: dict k->nombre)."""
    h = pd.read_excel(fuente, sheet_name=hoja, dtype=str)
    h.columns = [str(c).replace(" ", "") for c in h.columns]
    for c in ["NroOP", "Nromedida", "Medida"]:
        if c not in h.columns:
            raise ValueError(f"Falta la columna {c} en la hoja {hoja} de hitos (se esperan: Nro OP, OP, Nro medida, Medida)")
    h["op"] = pd.to_numeric(h["NroOP"], errors="coerce")
    h["nm"] = pd.to_numeric(h["Nromedida"], errors="coerce")
    h = h.dropna(subset=["op", "nm"])
    h["cod1"] = h["op"].astype(int).astype(str) + "." + h["nm"].astype(int).astype(str)
    h["nombre"] = h["Medida"].fillna("").str.split().str.join(" ")
    nombres = (h[h["nombre"] != ""].sort_values(["cod1", "nm"])
               .drop_duplicates("cod1").set_index("cod1")["nombre"].to_dict())
    opn = dict(OP_NOMBRES)
    if "OP" in h.columns:
        for k in range(1, 10):
            s = h.loc[(h["op"] == k) & h["OP"].notna(), "OP"].str.strip()
            s = s[s != ""]
            if len(s):
                opn[k] = s.iloc[0]
    return nombres, opn


def preparar(datos: dict) -> pd.DataFrame:
    """Pestana nacional + derivadas + indicadores (igual que _pcb_carga/_pct_carga)."""
    base = datos["base_nacional"]
    nac = datos["nacional"].copy()
    nac["Medida"] = nac["Medida"].astype(str).str.split().str.join(" ")
    nac = nac[nac["Medida"].ne("") & nac["Medida"].ne("nan")].reset_index(drop=True)
    if "Nombre" not in nac.columns:
        nac["Nombre"] = ""
    nac["Nombre"] = nac["Nombre"].fillna("").astype(str)

    def b(v):
        s = base.loc[base["Variable"] == v, "Valor_base"]
        return float(s.mean()) if len(s) else np.nan

    nIF0, nII0 = b("Empleo_IF"), b("Empleo_II")
    if {"Empleo_IF", "Empleo_II"} <= set(nac.columns) and not np.isnan(nIF0) and not np.isnan(nII0):
        nac["Empleo_inf"] = (nIF0 * nac["Empleo_IF"] + nII0 * nac["Empleo_II"]) / (nIF0 + nII0)

    def ratio(a, c):
        return 100 * ((1 + nac[a] / 100) / (1 + nac[c] / 100) - 1)

    if {"PBI", "Empleo_total"} <= set(nac.columns):
        nac["Productividad"] = ratio("PBI", "Empleo_total")
    if {"Recaudacion", "Nivel_precios"} <= set(nac.columns):
        nac["Recaudacion_real"] = ratio("Recaudacion", "Nivel_precios")
    if {"Salario_F", "Nivel_precios"} <= set(nac.columns):
        nac["Salario_real_F"] = ratio("Salario_F", "Nivel_precios")

    nac["todas"] = nac["Medida"].str.lower().eq("todas")
    nac["conjunto"] = nac["Medida"].str.contains(r"\+", regex=True)
    nac["cod1"] = np.where(nac["conjunto"], nac["Medida"].str.split("+").str[0].str.strip(), nac["Medida"])
    op = pd.to_numeric(nac["cod1"].str.split(".").str[0], errors="coerce")
    nm = pd.to_numeric(nac["cod1"].str.split(".").str[1], errors="coerce")
    nac["OPc"] = op.where(~nac["todas"])      # OP de la (primera) medida
    nac["nm"] = nm.where(~nac["todas"])
    nac["OP"] = nac["OPc"].where(~nac["conjunto"])
    nac["indiv"] = ~nac["todas"] & ~nac["conjunto"] & nac["OP"].between(1, 9)
    nac["orden"] = np.arange(len(nac))
    return nac


def variables_disponibles(nac: pd.DataFrame) -> list:
    excl = {"todas", "conjunto", "OPc", "nm", "OP", "indiv", "orden"}
    orig = [c for c in nac.columns if c not in excl and pd.api.types.is_numeric_dtype(nac[c])
            and c not in DERIVADAS]
    return orig + [d for d in DERIVADAS if d in nac.columns]


def nombre_medida(nac, nombres_hitos=None):
    """Nombre oficial (hitos) o columna Nombre."""
    nom = nac["cod1"].map(nombres_hitos or {}).fillna("")
    return nom.where(nom != "", nac["Nombre"].str.strip())


# ---------------------------------------------------------------------------
# 1. pncp_cuadro_total
# ---------------------------------------------------------------------------
def cuadro_total(nac, medidas=("todas",), vars_=None, descomp=False):
    vars_ = list(vars_ or VARS_CUADRO41)
    medidas = list(medidas) or ["todas"]
    cols = []
    for m in medidas:
        if m.lower() == "todas" and descomp:
            cols += ["_suma", "_inter", "todas"]
        else:
            cols.append(m)
    if descomp and not any(m.lower() == "todas" for m in medidas):
        cols += ["_suma", "_inter", "todas"]

    out = pd.DataFrame({"Variable": [lab(v) for v in vars_], "Unidad": [unidad(v) for v in vars_]},
                       index=vars_)
    tot = nac.loc[nac["todas"], vars_].mean()
    suma = nac.loc[nac["indiv"], vars_].sum()
    for m in cols:
        if m == "_suma":
            out["Suma de efectos individuales"] = suma
        elif m == "_inter":
            out["Interacción"] = tot - suma
        elif m.lower() == "todas":
            out["Efecto" if len(cols) == 1 else "Todas las medidas (Decreto)"] = tot
        else:
            fila = nac.loc[nac["Medida"] == m, vars_]
            if fila.empty:
                raise ValueError(f'La medida "{m}" no está en la pestaña nacional')
            out[f"Medida {m}"] = fila.iloc[0]
    return out, int(nac["indiv"].sum())


# ---------------------------------------------------------------------------
# 2. pncp_contrib_op
# ---------------------------------------------------------------------------
def contrib_op(nac, vars_, total="todas"):
    """Devuelve C (aporte directo), P (participacion %), A (reparto) y nmed por OP."""
    itot = nac.index[nac["Medida"].str.lower() == total.lower()]
    if len(itot) == 0:
        raise ValueError(f'No se encontró la corrida conjunta "{total}"')
    itot = itot[0]
    ind = nac[nac["indiv"]]
    nmed = {k: int((ind["OP"] == k).sum()) for k in range(1, 10)}
    C = pd.DataFrame(index=vars_, columns=[f"OP{k}" for k in range(1, 10)], dtype=float)
    for k in range(1, 10):
        C[f"OP{k}"] = ind.loc[ind["OP"] == k, vars_].sum()
    S = C.sum(axis=1)
    T = nac.loc[itot, vars_].astype(float)
    C["Suma indiv."] = S
    C["Interacción"] = T - S
    C["Total"] = T

    P = C.div(T, axis=0) * 100
    P.loc[(T.abs() < 0.01) | T.isna(), :] = np.nan

    SA = C[[f"OP{k}" for k in range(1, 10)]].abs().sum(axis=1)
    A = pd.DataFrame(index=vars_, dtype=float)
    for k in range(1, 10):
        A[f"OP{k}"] = C[f"OP{k}"] + C["Interacción"] * C[f"OP{k}"].abs() / SA.replace(0, np.nan)
    A["Total"] = T.where(SA > 0)
    return C, P, A, nmed


# ---------------------------------------------------------------------------
# 3. pncp_tabla_efectos
# ---------------------------------------------------------------------------
TE_COLS = [  # (encabezado, unidad, var nacional, var regional)
    ("VA real", "var. %", "PBI", "Valor_agregado"),
    ("Consumo", "var. %", "Consumo", "Consumo"),
    ("Precios", "var. %", "Nivel_precios", "Precios"),
    ("Prod. F", "var. %", "Produccion_F", "Produccion_F"),
    ("Prod. II", "var. %", "Produccion_II", "Produccion_II"),
    ("Empleo F", "var. %", "Empleo_F", "Empleo_F"),
    ("Empleo inf.", "var. %", "Empleo_inf", "Empleo_informal"),
    ("Capital F", "var. %", "Capital_F", "Capital_F"),
    ("Inversión F", "var. %", "Inversion_F", "Inversion_F"),
    ("Horas", "var. %", "Horas", "Horas"),
    ("Inv. pública", "var. %", "Inv_publica_gral", "Inv_publica_gral"),
    ("Recaudación", "var. %", "Recaudacion", "Recaudacion"),
    ("Export.", "var. %", "Exportaciones", "Exportaciones"),
    ("Import.", "var. %", "Importaciones", "Importaciones"),
    ("Utilidades F", "var. %", "Utilidades_F", "Utilidades_F"),
    ("Transf. central", "dif. nivel", None, "Transferencia_central"),
    ("CEV", "% cons.", "CEV", "CEV"),
]


def _te_nac_cols(df):
    out = pd.DataFrame(index=df.index)
    for h, u, nv, _ in TE_COLS:
        if nv is not None:
            out[f"{h} ({u})"] = df[nv]
    return out


def tabla_op_total(nac, opn):
    ind = nac[nac["indiv"]]
    rows = []
    for k in range(1, 10):
        sub = ind[ind["OP"] == k]
        if len(sub):
            r = _te_nac_cols(sub).sum()
            rows.append(pd.concat([pd.Series({"OP": f"OP{k}", "Objetivo prioritario": opn[k]}), r]))
    t = pd.DataFrame(rows)
    num = t.columns[2:]
    suma = t[num].sum()
    rows = [pd.concat([pd.Series({"OP": "Suma OP", "Objetivo prioritario": "Suma de las medidas individuales (OP 1-9)"}), suma])]
    tod = nac[nac["todas"]]
    if len(tod):
        rows.append(pd.concat([pd.Series({"OP": "Decreto", "Objetivo prioritario": "Todas las medidas (corrida conjunta)"}),
                               _te_nac_cols(tod).iloc[0]]))
    return pd.concat([t, pd.DataFrame(rows)], ignore_index=True)


def tabla_por_op(nac, k, nombres=None, conjuntos=False):
    sub = nac[(nac["OPc"] == k) & ~nac["todas"]]
    if not conjuntos:
        sub = sub[~sub["conjunto"]]
    if sub.empty:
        return None
    sub = sub.sort_values(["conjunto", "nm", "orden"])
    nom = nombre_medida(sub, nombres)
    # sin .str: funciona aunque el OP no tenga corridas conjuntas (cualquier version de pandas)
    nom = [f"{n} (conjunta con {m.split('+', 1)[1].strip()})" if c else n
           for n, m, c in zip(nom, sub["Medida"], sub["conjunto"])]
    t = pd.concat([pd.DataFrame({"Medida": sub["Medida"].values, "Nombre de la medida": nom}),
                   _te_nac_cols(sub).reset_index(drop=True)], axis=1)
    tot = _te_nac_cols(sub[~sub["conjunto"]]).sum()
    tot = pd.concat([pd.Series({"Medida": f"Total OP{k}", "Nombre de la medida": "Suma de las medidas individuales"}), tot])
    return pd.concat([t, tot.to_frame().T], ignore_index=True)


def tabla_regional(datos, nac, medida):
    reg = datos.get("regional")
    if reg is None:
        raise ValueError("El Excel no tiene la pestaña regional")
    reg = reg.copy()
    reg["Medida"] = reg["Medida"].astype(str).str.split().str.join(" ")
    r = reg[reg["Medida"] == medida]
    if r.empty:
        return None
    orden_dep = list(dict.fromkeys(reg["Departamento"]))
    mapa = {rv: f"{h} ({u})" for h, u, _, rv in TE_COLS}
    r = r[r["Variable"].isin(mapa)]
    w = r.pivot_table(index="Departamento", columns="Variable", values="Desviacion", aggfunc="first")
    w = w.rename(columns=mapa).reindex(columns=list(mapa.values()))
    w = w.reindex([d for d in orden_dep if d in w.index])
    fila = nac[nac["Medida"] == medida]
    if len(fila):
        n = _te_nac_cols(fila).iloc[0].reindex(w.columns)
        w.loc["Nacional"] = n
    return w.reset_index().rename(columns={"index": "Departamento"})


# ---------------------------------------------------------------------------
# 4. pncp_heatmap
# ---------------------------------------------------------------------------
def heatmap_data(nac, vars_, nombres=None, op=None, medidas=None, conjuntos=False,
                 todas=False, ordenar=None, largo=55):
    sel = nac["indiv"].copy()
    if conjuntos:
        sel |= nac["conjunto"] & nac["OPc"].between(1, 9)
    if todas:
        sel |= nac["todas"]
    if op:
        sel &= nac["todas"] | nac["OPc"].isin(op)
    if medidas:
        sel = nac["Medida"].str.lower().isin([m.lower() for m in medidas])
    d = nac[sel].copy()
    if d.empty:
        raise ValueError("No quedan medidas con esa selección")
    nom = nombre_medida(d, nombres)
    nom = nom.where(nom.str.len() <= largo, nom.str[: largo - 3] + "...")
    d["rlab"] = d["Medida"] + "  " + nom
    d.loc[d["conjunto"] & (nom == ""), "rlab"] = d["Medida"] + "  (conjunta)"
    d.loc[d["todas"], "rlab"] = "Todas las medidas (Decreto)"
    if ordenar:
        d = d.sort_values(["todas", ordenar, "Medida"], ascending=[True, False, True])
    else:
        d = d.sort_values(["todas", "OPc", "conjunto", "nm", "Medida"])
    return d.reset_index(drop=True)


def heatmap_escala(d, vars_, escala="columna", modo="normal"):
    """Devuelve matriz t en [0,1] (o [-1,1] si divergente). La fila 'todas' no entra en la escala."""
    V = d[vars_].astype(float)
    ref = V[~d["todas"].values]
    if escala == "global":
        mn = pd.Series(ref.min().min(), index=vars_)
        mx = pd.Series(ref.max().max(), index=vars_)
        ma = pd.Series(ref.abs().max().max(), index=vars_)
    else:
        mn, mx, ma = ref.min(), ref.max(), ref.abs().max()
    if modo == "divergente":
        t = (V / ma.replace(0, np.nan)).clip(-1, 1).fillna(0)
    elif modo == "absoluto":
        t = (V.abs() / ma.replace(0, np.nan)).clip(0, 1).fillna(0)
    else:
        rng = (mx - mn).replace(0, np.nan)
        t = ((V - mn) / rng).clip(0, 1).fillna(0.5)
    t[V.isna()] = np.nan
    return t


# ---------------------------------------------------------------------------
# 5. pncp_top_op
# ---------------------------------------------------------------------------
TOP_IND = {
    "PBI": "PBI (var. %)",
    "Empleo_total": "Empleo total (var. %)",
    "Empleo_F": "Empleo formal (var. %)",
    "Empleo_inf": "Empleo informal (var. %, mayor reducción)",
    "CEV": "Bienestar - CEV (% del consumo)",
}


def top_op(nac, top=2, conjuntos=False, umbral=0.0005, nombres=None):
    d = nac[~nac["todas"]].copy()
    if not conjuntos:
        d = d[~d["conjunto"]]
    d = d[d["OPc"].between(1, 9)]
    d["Nombre"] = nombre_medida(d, nombres)
    opsall = sorted(d["OPc"].dropna().astype(int).unique())
    rows = []
    for i, (v, il) in enumerate(TOP_IND.items(), start=1):
        x = d[["Medida", "Nombre", "OPc", v]].rename(columns={v: "valor"}).copy()
        x = x[x["valor"].notna() & (x["valor"].abs() >= umbral)]
        if v == "Empleo_inf":
            x = x[x["valor"] < 0]
            x["_o"] = x["valor"]
        else:
            x["_o"] = -x["valor"]
        x = x.sort_values(["OPc", "_o", "Medida"])
        x["Puesto"] = x.groupby("OPc").cumcount() + 1
        x = x[x["Puesto"] <= top]
        x["ind"] = i
        x["Indicador"] = il
        x["vacio"] = False
        rows.append(x.drop(columns="_o"))
        if v == "Empleo_inf":
            faltan = [k for k in opsall if k not in set(x["OPc"])]
            if faltan:
                rows.append(pd.DataFrame({"Medida": "—", "Nombre": "Ninguna medida del OP reduce el empleo informal",
                                          "OPc": faltan, "valor": np.nan, "Puesto": 1, "ind": i,
                                          "Indicador": il, "vacio": True}))
    r = pd.concat(rows, ignore_index=True)
    r["OP"] = r["OPc"].astype(int)
    return r.sort_values(["OP", "ind", "Puesto"])[["OP", "Indicador", "Puesto", "Medida", "Nombre", "valor", "vacio"]].reset_index(drop=True)


# ---------------------------------------------------------------------------
# Exportacion
# ---------------------------------------------------------------------------
def a_excel(hojas: dict, notas: dict | None = None, decimales=2) -> bytes:
    """hojas = {nombre_hoja: (titulo, DataFrame)}"""
    buf = io.BytesIO()
    numfmt = "0" if decimales == 0 else "0." + "0" * decimales
    with pd.ExcelWriter(buf, engine="xlsxwriter") as w:
        wb = w.book
        fb = wb.add_format({"bold": True})
        fi = wb.add_format({"italic": True})
        fn = wb.add_format({"num_format": numfmt})
        for sh, (titulo, df) in hojas.items():
            sh = sh[:31]
            df.to_excel(w, sheet_name=sh, index=False, startrow=2)
            ws = w.sheets[sh]
            ws.write(0, 0, titulo, fb)
            for j, c in enumerate(df.columns):
                if pd.api.types.is_numeric_dtype(df[c]):
                    ws.set_column(j, j, 14, fn)
                else:
                    ws.set_column(j, j, max(12, min(55, int(df[c].astype(str).str.len().max() or 10) + 2)))
            if notas and sh in notas:
                ws.write(len(df) + 4, 0, notas[sh], fi)
    return buf.getvalue()


def a_word(bloques, decimales=2, dcomma=False, landscape=True, imagenes=None) -> bytes:
    """bloques = [(titulo, DataFrame, nota)]"""
    from docx import Document
    from docx.enum.section import WD_ORIENT
    from docx.shared import Pt, Inches

    doc = Document()
    sec = doc.sections[0]
    if landscape:
        sec.orientation = WD_ORIENT.LANDSCAPE
        sec.page_width, sec.page_height = sec.page_height, sec.page_width
    for m in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, m, Inches(0.5))
    st = doc.styles["Normal"]
    st.font.name = "Calibri"
    st.font.size = Pt(8)
    for i, (titulo, df, nota) in enumerate(bloques):
        if i:
            doc.add_page_break()
        doc.add_heading(titulo, level=2)
        t = doc.add_table(rows=len(df) + 1, cols=len(df.columns))
        t.style = "Light List"
        for j, c in enumerate(df.columns):
            cell = t.cell(0, j)
            cell.text = str(c)
            cell.paragraphs[0].runs[0].bold = True
        for r in range(len(df)):
            for j, c in enumerate(df.columns):
                t.cell(r + 1, j).text = fmt_num(df.iloc[r, j], decimales, dcomma)
        if nota:
            p = doc.add_paragraph()
            run = p.add_run(nota)
            run.italic = True
            run.font.size = Pt(7)
    for titulo, png in (imagenes or []):
        doc.add_page_break()
        doc.add_heading(titulo, level=2)
        doc.add_picture(io.BytesIO(png), width=Inches(9.5))
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def fmt_num(x, decimales=2, dcomma=False):
    if isinstance(x, (int, float, np.floating, np.integer)) and not isinstance(x, bool):
        if pd.isna(x):
            return "--"
        s = f"{x:.{decimales}f}"
        if dcomma:
            s = s.replace(".", ",")
        return s.replace("-", "−")
    return "" if x is None or (isinstance(x, float) and np.isnan(x)) else str(x)
