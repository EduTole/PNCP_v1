"""
app.py  -  Explorador de efectos del PNCP (Streamlit)
Ejecutar:  streamlit run app.py
"""
from pathlib import Path
import io

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

import pncp_core as pc

st.set_page_config(page_title="PNCP – Efectos de las medidas", page_icon="📊", layout="wide")

DATOS_DEFECTO = Path(__file__).parent / "datos" / "PNCP_steady_decreto_app.xlsx"
HITOS_DEFECTO = Path(__file__).parent / "datos" / "hitos_pncp.xlsx"
BLUES = ["#eff5fc", "#deebf7", "#c6dbef", "#9ecae1", "#6baed6", "#4292c6", "#2171b5", "#08519c", "#08306b"]
REDS = ["#fff5f0", "#fee0d2", "#fcbba1", "#fc9272", "#fb6a4a", "#ef3b2c", "#cb181d", "#a50f15", "#67000d"]


# ---------------------------------------------------------------------------
# Carga (cacheada)
# ---------------------------------------------------------------------------
@st.cache_data(show_spinner="Leyendo el Excel del modelo…")
def cargar(contenido: bytes | None, ruta: str | None):
    fuente = io.BytesIO(contenido) if contenido is not None else ruta
    datos = pc.leer_excel(fuente)
    return datos, pc.preparar(datos)


@st.cache_data(show_spinner=False)
def cargar_hitos(contenido: bytes | None, ruta: str | None, hoja: str):
    fuente = io.BytesIO(contenido) if contenido is not None else ruta
    return pc.leer_hitos(fuente, hoja)


# ---------------------------------------------------------------------------
# Barra lateral
# ---------------------------------------------------------------------------
with st.sidebar:
    st.header("Datos")
    up = st.file_uploader("Excel del modelo (PNCP_steady_decreto.xlsx)", type=["xlsx"],
                          help="Si no subes nada se usa la versión incluida en la app.")
    up_h = st.file_uploader("Nombres oficiales (hitos_pncp.xlsx) – opcional", type=["xlsx"])
    hoja_h = st.text_input("Hoja de hitos", "PNCP")
    st.header("Formato")
    dec = st.number_input("Decimales", 0, 6, 2)
    dcomma = st.toggle("Coma decimal", value=False)

if up is not None:
    datos, nac = cargar(up.getvalue(), None)
    fuente_txt = up.name
elif DATOS_DEFECTO.exists():
    datos, nac = cargar(None, str(DATOS_DEFECTO))
    fuente_txt = "PNCP_steady_decreto.xlsx"
else:
    st.warning("Sube el Excel del modelo en la barra lateral para empezar.")
    st.stop()

nombres, opn = {}, dict(pc.OP_NOMBRES)
try:
    if up_h is not None:
        nombres, opn = cargar_hitos(up_h.getvalue(), None, hoja_h)
    elif HITOS_DEFECTO.exists():
        nombres, opn = cargar_hitos(None, str(HITOS_DEFECTO), hoja_h)
except Exception as e:  # noqa: BLE001
    st.sidebar.error(f"hitos: {e}")

VARS_ALL = pc.variables_disponibles(nac)
MEDIDAS_ALL = nac["Medida"].tolist()
SEP = "," if dcomma else "."
NOTA_BASE = ("Desviación del estado estacionario con la(s) medida(s) respecto a la base sin política "
             "(escenario Decreto DS 203-2024-EF). % = 100(x/x0-1); p.p. = 100(x-x0); "
             "CEV = equivalente en consumo (% del consumo).")


def fmt_tabla(df, total_cols=()):
    num = [c for c in df.columns if pd.api.types.is_numeric_dtype(df[c])]
    sty = df.style.format(precision=int(dec), decimal=SEP, thousands="", subset=num, na_rep="--")
    if total_cols:
        sty = sty.set_properties(subset=[c for c in total_cols if c in df.columns], **{"font-weight": "bold"})
    return sty


def descargas(nombre, hojas, bloques, notas=None, key=""):
    c1, c2, _ = st.columns([1, 1, 4])
    c1.download_button("⬇ Excel", pc.a_excel(hojas, notas, int(dec)), f"{nombre}.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key=f"x{key}")
    c2.download_button("⬇ Word", pc.a_word(bloques, int(dec), dcomma), f"{nombre}.docx",
                       "application/vnd.openxmlformats-officedocument.wordprocessingml.document", key=f"w{key}")


def lista_vars(key, defecto):
    return st.multiselect("Variables", VARS_ALL, default=[v for v in defecto if v in VARS_ALL],
                          format_func=lambda v: f"{pc.lab(v)}  [{v}]", key=key)


# ---------------------------------------------------------------------------
st.title("Efectos de largo plazo de las medidas del PNCP")
st.caption(f"Fuente: {fuente_txt} · {int(nac['indiv'].sum())} medidas individuales, "
           f"{int(nac['conjunto'].sum())} corridas conjuntas · Modelo DSGE-PNCP")

tabs = st.tabs(["Cuadro total", "Contribución por OP", "Tablas de efectos",
                "Mapa de calor", "Top medidas por OP"])

# ===========================================================================
# 1. Cuadro total  (pncp_cuadro_total)
# ===========================================================================
with tabs[0]:
    c1, c2 = st.columns([2, 1])
    with c1:
        meds = st.multiselect("Escenarios (columnas)", MEDIDAS_ALL, default=["todas"], key="ct_m")
    with c2:
        descomp = st.toggle("Descomposición: Suma individual + Interacción = Total", key="ct_d")
        numero = st.text_input("Número de cuadro", "4.1", key="ct_n")
    vars_ct = lista_vars("ct_v", pc.VARS_CUADRO41)
    if vars_ct:
        try:
            t, nind = pc.cuadro_total(nac, meds or ["todas"], vars_ct, descomp)
            titulo = (f"Cuadro {numero}. " if numero else "") + \
                "Efectos de largo plazo de todas las medidas de la política del PNCP"
            st.subheader(titulo)
            st.caption("(diferencia % respecto al escenario base)")
            st.dataframe(fmt_tabla(t.reset_index(drop=True)), hide_index=True, width="stretch",
                         height=min(40 + 35 * len(t), 700))
            nota = NOTA_BASE + (" Productividad laboral = PBI real / empleo total; Recaudación real = "
                                "recaudación nominal deflactada por el nivel de precios.")
            if descomp:
                nota += f" Suma de efectos individuales = suma de las {nind} corridas individuales (OP 1-9); Interacción = Todas - Suma."
            st.caption(nota)
            descargas("Cuadro_total", {"Cuadro": (titulo, t)}, [(titulo, t, nota)], {"Cuadro": nota}, "ct")
        except ValueError as e:
            st.error(str(e))

# ===========================================================================
# 2. Contribucion por OP  (pncp_contrib_op)
# ===========================================================================
with tabs[1]:
    vars_co = lista_vars("co_v", ["PBI", "Productividad", "Empleo_total", "Empleo_F", "Informalidad_emp",
                                  "Inversion_F", "Exportaciones", "Consumo", "Recaudacion_real", "CEV"])
    if vars_co:
        C, P, A, nmed = pc.contrib_op(nac, vars_co)
        lab_rows = pd.DataFrame({"Variable": [pc.lab(v) for v in vars_co],
                                 "Unidad": [pc.unidad(v, True) for v in vars_co]}, index=vars_co)
        vista = st.radio("Tabla", ["Aporte directo", "Participación % del total", "Reparto de la interacción"],
                         horizontal=True, key="co_t")
        M = {"Aporte directo": C, "Participación % del total": P, "Reparto de la interacción": A}[vista]
        tabla = pd.concat([lab_rows, M], axis=1).reset_index(drop=True)
        st.dataframe(fmt_tabla(tabla, ["Total"]), hide_index=True, width="stretch")
        oplist = "; ".join(f"OP{k} = {opn[k]} ({nmed[k]})" for k in range(1, 10))
        notas = {
            "Aporte directo": "OPk = suma de los efectos individuales de sus medidas. Suma indiv. + Interacción = Total.",
            "Participación % del total": "Valores en % del Total (la fila suma 100). -- = |Total| < 0.01.",
            "Reparto de la interacción": "A_k = C_k + Interacción × |C_k| / Σ|C_j|; OP1 + … + OP9 = Total.",
        }
        st.caption(f"{NOTA_BASE} {oplist}. {notas[vista]}")
        dif = (C["Suma indiv."] + C["Interacción"] - C["Total"]).abs().max()
        st.caption(f"Control de cuadre: máx |Suma + Interacción − Total| = {dif:.2e}")

        st.markdown("#### Gráfico de cascada")
        vg = st.selectbox("Variable", vars_co, format_func=pc.lab, key="co_g")
        row = C.loc[vg]
        labels = [f"OP{k} {opn[k]} ({nmed[k]})" for k in range(1, 10)] + \
                 ["Suma de efectos individuales", "Interacción / complementariedad", "Todas las medidas (todas)"]
        st_, en_, colors, cum = [], [], [], 0.0
        for k in range(1, 10):
            v = row[f"OP{k}"]
            st_.append(cum); en_.append(cum + v); cum += v
            colors.append("rgb(76,160,92)" if v >= 0 else "rgb(214,69,65)")
        S, I, T = row["Suma indiv."], row["Interacción"], row["Total"]
        st_ += [0, S, 0]; en_ += [S, T, T]
        colors += ["rgb(150,150,150)", "rgb(240,170,50)", "rgb(40,60,110)"]
        vals = np.array(en_) - np.array(st_)
        txt = [pc.fmt_num(v, int(dec), dcomma) for v in vals]
        fig = go.Figure(go.Bar(y=labels, x=vals, base=st_, orientation="h", marker_color=colors,
                               text=txt, textposition="outside", cliponaxis=False,
                               hovertemplate="%{y}<br>%{x:.3f}<extra></extra>"))
        fig.update_yaxes(autorange="reversed")
        fig.add_vline(x=0, line_color="#bbb")
        fig.update_layout(title=f"{pc.lab(vg)} – Nacional: contribución por Objetivo Prioritario",
                          xaxis_title=f"{pc.unidad(vg)} vs base", height=520, plot_bgcolor="white",
                          margin=dict(l=10, r=40, t=60, b=40), separators=SEP + " ")
        st.plotly_chart(fig, width="stretch")
        st.caption("Verde = aumenta, rojo = reduce, gris = suma individual, naranja = interacción, azul = total conjunto. "
                   "Usa el icono 📷 del gráfico para descargarlo como PNG.")

        hojas = {"Aporte": ("Contribución de cada OP al efecto total", pd.concat([lab_rows, C], axis=1)),
                 "Participacion": ("Participación de cada OP (% del total)", pd.concat([lab_rows, P], axis=1)),
                 "Reparto": ("Contribución ajustada (interacción repartida)", pd.concat([lab_rows, A], axis=1))}
        bloques = [(t_, d_, notas[n_]) for (t_, d_), n_ in zip(hojas.values(), notas)]
        descargas("Contrib_OP", hojas, bloques, key="co")

# ===========================================================================
# 3. Tablas de efectos  (pncp_tabla_efectos)
# ===========================================================================
with tabs[2]:
    tipo = st.radio("Tabla", ["Efecto total por OP", "Una tabla por OP (por medida)", "Por departamento"],
                    horizontal=True, key="te_t")
    nota_te = NOTA_BASE + (" VA real = PBI; Empleo inf. = informal en firma formal + empleo en firma informal, "
                           "ponderados por sus niveles de la base. Total del OP = suma de los efectos individuales "
                           "(aproximación lineal, sin interacciones); Decreto = corrida conjunta.")
    if tipo == "Efecto total por OP":
        t = pc.tabla_op_total(nac, opn)
        st.subheader("Efecto total por objetivo prioritario (OP)")
        st.dataframe(fmt_tabla(t), hide_index=True, width="stretch")
        st.caption(nota_te)
        descargas("Efectos_OP_total", {"OP_total": ("Efecto total por OP", t)},
                  [("Efecto total por OP", t, nota_te)], {"OP_total": nota_te}, "te1")
    elif tipo == "Una tabla por OP (por medida)":
        c1, c2 = st.columns([2, 1])
        k = c1.selectbox("Objetivo prioritario", range(1, 10), format_func=lambda k: f"OP{k}. {opn[k]}")
        conj = c2.toggle("Incluir corridas conjuntas", key="te_c")
        t = pc.tabla_por_op(nac, k, nombres, conj)
        if t is None:
            st.info("Ese OP no tiene medidas en la pestaña nacional.")
        else:
            st.subheader(f"OP{k}. {opn[k]}: efecto de cada medida")
            st.dataframe(fmt_tabla(t), hide_index=True, width="stretch")
            st.caption(nota_te)
            hojas, bloques = {}, []
            for kk in range(1, 10):
                tk = pc.tabla_por_op(nac, kk, nombres, conj)
                if tk is not None:
                    tit = f"OP{kk}. {opn[kk]}: efecto de cada medida"
                    hojas[f"OP{kk}"] = (tit, tk)
                    bloques.append((tit, tk, nota_te))
            st.caption("Las descargas incluyen las tablas de los 9 OP.")
            descargas("Efectos_por_OP", hojas, bloques, key="te2")
    else:
        m = st.selectbox("Medida", MEDIDAS_ALL, index=len(MEDIDAS_ALL) - 1, key="te_r")
        t = pc.tabla_regional(datos, nac, m)
        if t is None:
            st.info("Esa medida no está en la pestaña regional.")
        else:
            tit = "Efectos por departamento – " + ("Todas las medidas del Decreto" if m == "todas"
                                                     else f"{m} {pc.nombre_medida(nac[nac.Medida == m], nombres).iloc[0]}")
            st.subheader(tit)
            st.dataframe(fmt_tabla(t), hide_index=True, width="stretch", height=920)
            nr = NOTA_BASE + " dif. nivel = x - x0. Fila Nacional: hoja nacional; -- = no disponible a nivel nacional."
            st.caption(nr)
            descargas("Efectos_regional", {"Regional": (tit, t)}, [(tit, t, nr)], {"Regional": nr}, "te3")

# ===========================================================================
# 4. Mapa de calor  (pncp_heatmap)
# ===========================================================================
with tabs[3]:
    vars_hm = lista_vars("hm_v", pc.VARS_HEATMAP)
    c1, c2, c3, c4 = st.columns(4)
    ops = c1.multiselect("OP", list(range(1, 10)), format_func=lambda k: f"OP{k}", key="hm_op")
    modo = c2.selectbox("Color", ["normal", "divergente", "absoluto"],
                        format_func={"normal": "Azul: menor → mayor", "divergente": "Azul + / rojo −",
                                     "absoluto": "|efecto|"}.get, key="hm_m")
    escala = c3.selectbox("Escala", ["columna", "global"],
                          format_func={"columna": "Propia de cada variable", "global": "Común a todo el cuadro"}.get)
    ordenar = c4.selectbox("Ordenar filas por", ["(por OP)"] + vars_hm, format_func=lambda v: v if v.startswith("(") else pc.lab(v))
    c5, c6, c7 = st.columns(3)
    conj = c5.toggle("Corridas conjuntas", key="hm_c")
    tod = c6.toggle("Fila Decreto (todas)", key="hm_t")
    vals_on = c7.toggle("Mostrar valores", value=True, key="hm_val")
    if vars_hm:
        try:
            d = pc.heatmap_data(nac, vars_hm, nombres, ops or None, None, conj, tod,
                                None if ordenar.startswith("(") else ordenar)
            t = pc.heatmap_escala(d, vars_hm, escala, modo)
            V = d[vars_hm].astype(float)
            if modo == "divergente":
                cs = [[0, REDS[-1]], [0.25, REDS[5]], [0.45, REDS[1]], [0.5, "#ffffff"],
                      [0.55, BLUES[1]], [0.75, BLUES[5]], [1, BLUES[-1]]]
                zmin, zmax = -1, 1
            else:
                cs = [[i / 8, c] for i, c in enumerate(BLUES)]
                zmin, zmax = 0, 1
            txt = V.map(lambda x: pc.fmt_num(x, 1, dcomma) if pd.notna(x) else "")
            fig = go.Figure(go.Heatmap(
                z=t.values, x=[pc.short(v) for v in vars_hm], y=d["rlab"], colorscale=cs, zmin=zmin, zmax=zmax,
                text=txt.values if vals_on else None, texttemplate="%{text}" if vals_on else None,
                textfont=dict(size=9), customdata=V.values, xgap=1, ygap=1, showscale=False,
                hovertemplate="%{y}<br>%{x}: %{customdata:.3f}<extra></extra>"))
            if not ordenar.startswith("("):
                pass
            else:
                for i in range(1, len(d)):
                    if d["OPc"].iloc[i] != d["OPc"].iloc[i - 1] or (d["todas"].iloc[i] and not d["todas"].iloc[i - 1]):
                        fig.add_hline(y=i - 0.5, line_color="#333", line_width=1)
            fig.update_yaxes(autorange="reversed", tickfont=dict(size=10))
            fig.update_xaxes(side="top", tickangle=-45)
            fig.update_layout(height=max(400, 120 + 18 * len(d)), margin=dict(l=10, r=10, t=120, b=10),
                              plot_bgcolor="white", title="Efecto de cada medida del PNCP por variable")
            st.plotly_chart(fig, width="stretch")
            st.caption("Valores: var. % respecto a la base sin política (Informalidad en p.p.; CEV en % del consumo). "
                       "La fila Decreto no entra en la escala de color. Pasa el cursor para ver el valor exacto.")
            tabla = d[["Medida", "rlab"] + vars_hm].rename(columns={"rlab": "Medida y nombre", **{v: pc.short(v) for v in vars_hm}})
            st.download_button("⬇ Excel (tabla del mapa)",
                               pc.a_excel({"Heatmap": ("Efecto de cada medida del PNCP por variable", tabla)}, decimales=int(dec)),
                               "Heatmap_PNCP.xlsx", key="hm_x")
        except ValueError as e:
            st.error(str(e))

# ===========================================================================
# 5. Top medidas por OP  (pncp_top_op)
# ===========================================================================
with tabs[4]:
    c1, c2, c3 = st.columns(3)
    top = c1.number_input("Top N por OP e indicador", 1, 10, 2)
    umbral = c2.number_input("Umbral |efecto| mínimo", 0.0, 1.0, 0.0005, step=0.0005, format="%.4f")
    conj = c3.toggle("Incluir corridas conjuntas", key="top_c")
    r = pc.top_op(nac, int(top), conj, umbral, nombres)
    sel_op = st.multiselect("Mostrar OP", list(range(1, 10)), default=list(range(1, 10)),
                            format_func=lambda k: f"OP{k}. {opn[k]}", key="top_op")
    for k in sel_op:
        rk = r[r["OP"] == k].drop(columns=["OP", "vacio"]).rename(columns={"valor": "Aporte"})
        if rk.empty:
            continue
        with st.expander(f"OP{k}. {opn[k]}", expanded=len(sel_op) <= 3):
            st.dataframe(fmt_tabla(rk), hide_index=True, width="stretch")
    nota_top = ("PBI, empleo total, empleo formal y bienestar: de mayor a menor aumento; empleo informal: de mayor a "
                f"menor reducción (solo medidas que lo reducen). No se rankean medidas con |efecto| < {umbral}. "
                "Fuente: Modelo DSGE-PNCP.")
    st.caption(nota_top)
    salida = r.assign(OP=r["OP"].map(lambda k: f"OP{k}. {opn[k]}")).drop(columns="vacio").rename(columns={"valor": "Aporte"})
    descargas("Top_medidas_por_OP", {"Top": ("Medidas con mayor aporte por OP", salida)},
              [("Medidas con mayor aporte por objetivo prioritario", salida, nota_top)], {"Top": nota_top}, "top")
