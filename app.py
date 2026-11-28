"""Dashboard Temporada Arándanos: Recepción, Control de estimados y Proceso.
Archivos esperados en la misma carpeta: Recepciones.xlsx, Procesos.xlsx y
CURVA TENTATIVA TEMP ARANDANOS 26-27 V4.xlsm"""
import io, os
import unicodedata
from datetime import date, datetime, timedelta
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from openpyxl import load_workbook

st.set_page_config(page_title="Temporada Arándanos", page_icon="🫐", layout="wide")

# ───────────────────────── CONFIGURACIÓN ─────────────────────────
BASE = os.path.dirname(os.path.abspath(__file__))
CAPACIDAD_LINEAS = {"SP1-L1": 36000, "SP2-L2": 18000, "SP2-L3": 14500, "SP3-L4": 14500}  # KN/día
TURNOS_POR_DIA = 2                       # capacidad por turno = capacidad día / 2
EXPORTADORAS_SIN_PROCESO = ["S&A"]       # formato bulk: no pasan por proceso
TOLERANCIA_RECLAS_KG = 1.0
TZ = ZoneInfo("America/Santiago")
# fila de la curva (en minúsculas, sin espacios extremos) -> (exportadora, condición)
MAPEO_CURVA = {
    "bluefield conv": ("Bluefield", "Convencional"),
    "bluefield orgánico": ("Bluefield", "Orgánico"),
    "rodeo orgánico": ("El Rodeo", "Orgánico"),
    "rodeo bulk orgánico": ("El Rodeo", "Orgánico"),
    "s&a bulk conv.": ("S&A", "Convencional"),
    "s&a bulk org.": ("S&A", "Orgánico"),
}
C_ACC, C_REJ = "#2E7D32", "#C62828"
COLORES_ESTADO = {"Aceptada": C_ACC, "Rechazada": C_REJ}


# ───────────────────────── UTILIDADES ─────────────────────────
def norm(txt):
    t = unicodedata.normalize("NFKD", str(txt)).encode("ascii", "ignore").decode()
    return t.strip().lower().replace(" ", "_").replace("/", "_")

def f0(x):
    return f"{x:,.0f}".replace(",", ".") if pd.notna(x) else "-"

def pct(x):
    return f"{x:.1%}".replace(".", ",") if pd.notna(x) else "-"

def etiquetas_barras(fig):
    """Etiquetas con números cerrados solo en gráficos de barras (interruptor en el menú lateral)."""
    barras = [t for t in fig.data if t.type == "bar"]
    if not barras:
        return
    if not st.session_state.get("etiquetas", True):
        fig.update_traces(selector=dict(type="bar"), text=None, texttemplate=None)
        return
    apilado = len(barras) > 1 and fig.layout.barmode in ("stack", "relative")
    for t in barras:
        t.texttemplate = "%{x:,.0f}" if t.orientation == "h" else "%{y:,.0f}"
        t.textposition = "inside" if apilado else "auto"
    fig.update_layout(uniformtext_minsize=9, uniformtext_mode="hide")   # oculta lo que no cabe
    if apilado and all(t.orientation != "h" for t in barras):
        tot, neg = {}, False
        for t in barras:
            for x, y in zip(t.x, t.y):
                if y is not None and not pd.isna(y):
                    neg = neg or y < 0
                    tot[x] = tot.get(x, 0) + y
        if tot and not neg and len(tot) <= 15:
            fig.add_scatter(x=list(tot), y=list(tot.values()), mode="text", text=[fmt_num(v) for v in tot.values()],
                            textposition="top center", showlegend=False, hoverinfo="skip", cliponaxis=False)

def mostrar(fig):
    fig.update_layout(separators=",.")          # decimal con coma, miles con punto
    fig.update_yaxes(tickformat=",.0f")
    etiquetas_barras(fig)
    try:
        st.plotly_chart(fig, width="stretch")
    except TypeError:
        st.plotly_chart(fig, use_container_width=True)

COLUMNAS_ID = {"guia", "lote", "pallet", "numero_proceso"}   # identificadores: sin separador de miles

def fmt_num(x):
    if pd.isna(x):
        return "-"
    if abs(x - round(x)) < 1e-9:
        return f"{x:,.0f}".replace(",", ".")
    return f"{x:,.1f}".replace(",", "§").replace(".", ",").replace("§", ".")

def tabla(df, key=None):
    d = df.copy()
    for c in d.columns:
        if c not in COLUMNAS_ID and pd.api.types.is_numeric_dtype(d[c]) and not pd.api.types.is_bool_dtype(d[c]):
            d[c] = d[c].map(fmt_num)
    try:
        st.dataframe(d, width="stretch", hide_index=True)
    except TypeError:
        st.dataframe(d, use_container_width=True, hide_index=True)

def boton_excel(df, nombre, key):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name="Datos")
    st.download_button("⬇️ Descargar Excel", buf.getvalue(), file_name=f"{nombre}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key=key)

def buscar_archivo(prefijo):
    for f in sorted(os.listdir(BASE)):
        if f.lower().startswith(prefijo.lower()) and f.lower().endswith((".xlsx", ".xlsm", ".xls", ".csv")):
            return os.path.join(BASE, f)
    return None

def buscar_bd(clave):
    """Busca BD_RECEPCION / BD_PROCESO (o 'BD recepcion', 'BD proceso')."""
    for f in sorted(os.listdir(BASE)):
        n = f.lower().replace("_", " ")
        if n.startswith("bd") and clave in n and n.endswith((".xlsx", ".xlsm", ".xls", ".csv")):
            return os.path.join(BASE, f)
    return None

def leer(path):
    return pd.read_csv(path) if path.lower().endswith(".csv") else pd.read_excel(path)

def corta_exportadora(x):
    t = str(x).lower()
    for clave, nombre in [("bluefield", "Bluefield"), ("rodeo", "El Rodeo"), ("s&a", "S&A"), ("cordillera", "Cordillera"),
                          ("agroex", "Agroex"), ("cato", "Cato"), ("south organic", "SOF"), ("giddings", "Giddings")]:
        if clave in t:
            return nombre
    return str(x).strip()

def limpiar_texto(s):
    return s.fillna("").astype(str).str.strip()

ALIAS_VARIEDAD = {"BRIGGITA": "BRIGITTA"}          # escrituras distintas de una misma variedad
NOMBRE_VARIEDAD = {"BRIGITTA": "Brigitta"}

def normalizar_variedad(s):
    s = limpiar_texto(s)
    clave = s.str.upper().str.replace(" ", "", regex=False).replace(ALIAS_VARIEDAD)
    modo = s.groupby(clave).agg(lambda v: v.value_counts().index[0]).str.title()
    fijo = clave.map(NOMBRE_VARIEDAD)
    return fijo.fillna(clave.map(modo)).fillna(s)

def agregar_temporada(df, col):
    """Temporada de septiembre a agosto, según la fecha."""
    ini = np.where(df[col].dt.month >= 9, df[col].dt.year, df[col].dt.year - 1)
    df["temp_ini"] = ini
    df["temporada"] = [f"{a}-{(a + 1) % 100:02d}" for a in ini]
    return df

def lunes(fechas):
    return (fechas - pd.to_timedelta(fechas.dt.weekday, unit="D")).dt.normalize()

def lunes_iso(anio, semana):
    try:
        return pd.Timestamp(date.fromisocalendar(int(anio), int(semana), 1))
    except ValueError:  # semana 53 en año que no la tiene
        return pd.Timestamp(date.fromisocalendar(int(anio), 52, 1) + timedelta(days=7))

def lbl_semana(m):
    return f"S{m.isocalendar().week:02d} · {m:%d-%m}"


# ───────────────────────── CARGA DE DATOS ─────────────────────────
def preparar_recepcion(df):
    df = df.copy()
    df.columns = [norm(c) for c in df.columns]
    df["fecha_guia"] = pd.to_datetime(df["fecha_guia"], errors="coerce")
    df = df.dropna(subset=["fecha_guia"])
    df = agregar_temporada(df, "fecha_guia")
    df["kn"] = pd.to_numeric(df["kn"], errors="coerce").fillna(0)
    for c in ["exportadora", "productor", "huerto", "condicion", "tipo_de_producto", "formato_recip", "rechazo"]:
        df[c] = limpiar_texto(df[c])
    df["exportadora"] = df["exportadora"].map(corta_exportadora)
    df["variedad"] = normalizar_variedad(df["variedad"])
    df["huerto"] = df["huerto"].replace("", "(sin huerto)")
    df["rech"] = df["rechazo"].str.lower().str.contains("rechaz")      # vacío = a proceso
    df["condicion_est"] = np.where(df["condicion"].str.lower().str.startswith("conv"), "Convencional", "Orgánico")
    df["bulk"] = df["exportadora"].isin(EXPORTADORAS_SIN_PROCESO) | df["formato_recip"].str.lower().str.contains("bulk")
    df["fecha"] = df["fecha_guia"].dt.normalize()
    df["monday"] = lunes(df["fecha_guia"])
    df["camion"] = (df["exportadora"] + "|" + df["productor"] + "|" + df["guia"].astype(str) + "|"
                    + df["fecha"].dt.strftime("%Y-%m-%d"))
    return df.reset_index(drop=True)

def preparar_proceso(df):
    df = df.copy()
    df.columns = [norm(c) for c in df.columns]
    df["fecha_proceso"] = pd.to_datetime(df["fecha_proceso"], errors="coerce")
    df = df.dropna(subset=["fecha_proceso"])
    df = agregar_temporada(df, "fecha_proceso")
    df["kn"] = pd.to_numeric(df["kn"], errors="coerce").fillna(0)
    for c in ["exportadora", "sala", "turno", "tipo_proceso", "tipo_producto", "condicion"]:
        df[c] = limpiar_texto(df[c])
    df["exportadora"] = df["exportadora"].map(corta_exportadora)
    df["sala"] = df["sala"].str.upper().str.replace(" ", "", regex=False)
    df["variedad"] = normalizar_variedad(df["variedad"])
    tp = df["tipo_producto"].str.lower()
    df["producto"] = np.select([tp.str.contains("contra"), tp.str.contains("merma"), tp.str.contains("jugo"),
                                tp.str.startswith("iqf")], ["Otro", "Merma", "IQF Jugo", "IQF"], default="Exportación")
    df["fecha"] = df["fecha_proceso"].dt.normalize()
    df["trabajadores"] = pd.to_numeric(df["numero_de_trabajadores"], errors="coerce")
    return df.reset_index(drop=True)

def reclasificar(rec, proc):
    """Si un lote procesó más KN que sus KN aceptados, la diferencia es rechazo reclasificado."""
    rec = rec.copy()
    rec["reclasificado"] = False
    if rec.empty or proc.empty:
        return rec
    procesado = proc.groupby("lote").kn.sum()
    aceptado = rec[~rec.rech].groupby("lote").kn.sum().reindex(procesado.index).fillna(0)
    exceso = (procesado - aceptado).clip(lower=0)
    rj = rec[rec.rech].sort_values(["lote", "pallet"]).copy()
    rj["cum"] = rj.groupby("lote").kn.cumsum()
    rj["exc"] = rj["lote"].map(exceso).fillna(0)
    idx = rj.index[(rj.exc > 0) & (rj.cum <= rj.exc + TOLERANCIA_RECLAS_KG)]
    rec.loc[idx, "rech"] = False
    rec.loc[idx, "reclasificado"] = True
    return rec

@st.cache_data(show_spinner="Cargando datos…")
def cargar_todo(p_rec, m_rec, p_proc, m_proc):
    rec = preparar_recepcion(leer(p_rec))
    proc = preparar_proceso(leer(p_proc))
    rec = reclasificar(rec, proc)
    cond_lote = rec.groupby("lote").condicion.agg(lambda x: x.value_counts().index[0]) if len(rec) else pd.Series(dtype=object)
    proc["condicion_rec"] = proc["lote"].map(cond_lote).fillna(proc["condicion"])
    rec["estado"] = np.where(rec["rech"], "Rechazada", "Aceptada")
    return rec, proc

@st.cache_data(show_spinner="Cargando histórico de temporadas…")
def cargar_historico(p_rec, m_rec, p_proc, m_proc):
    r, p = preparar_recepcion(leer(p_rec)), preparar_proceso(leer(p_proc))
    partes_r, partes_p = [], []
    for t in sorted(set(r.temporada) | set(p.temporada)):       # reclasificación por temporada
        rt, pt = r[r.temporada == t], p[p.temporada == t]
        partes_r.append(reclasificar(rt, pt))
        partes_p.append(pt)
    rec, proc = pd.concat(partes_r, ignore_index=True), pd.concat(partes_p, ignore_index=True)
    cond_lote = rec.groupby("lote").condicion.agg(lambda x: x.value_counts().index[0]) if len(rec) else pd.Series(dtype=object)
    proc["condicion_rec"] = proc["lote"].map(cond_lote).fillna(proc["condicion"])
    rec["estado"] = np.where(rec["rech"], "Rechazada", "Aceptada")
    return rec, proc


@st.cache_data(show_spinner="Leyendo curva de estimados…")
def cargar_estimados(path, mtime):
    ws = load_workbook(path, data_only=True).active
    filas = list(ws.iter_rows(values_only=True))
    hdr = next(i for i, r in enumerate(filas) if r[1] and str(r[1]).strip().lower() == "exportadora")
    cols = []
    for j in range(2, len(filas[hdr])):
        try:
            cols.append((j, int(float(filas[hdr][j]))))
        except (TypeError, ValueError):
            break  # termina la zona de semanas
    out = []
    for r in filas:
        clave = str(r[1]).strip().lower() if r[1] else ""
        if clave in MAPEO_CURVA:
            for j, sem in cols:
                kg = r[j] if isinstance(r[j], (int, float)) else 0
                out.append((*MAPEO_CURVA[clave], sem, float(kg)))
    return pd.DataFrame(out, columns=["exportadora", "condicion_est", "semana", "kg"])


# ───────────────────────── FILTROS ─────────────────────────
def msel(label, serie, key):
    ops = sorted(serie.dropna().unique().tolist())
    sel = st.sidebar.multiselect(label, ops, default=ops, key=key)
    return serie.isin(sel)

def sel_union(label, serie_a, serie_b, key):
    """Multiselect con opciones de recepción y proceso; devuelve los valores elegidos."""
    ops = sorted(set(serie_a.dropna().unique()) | set(serie_b.dropna().unique()))
    return st.sidebar.multiselect(label, ops, default=ops, key=key)


def rango_fechas(label, serie, key):
    if serie.empty:
        return pd.Series(True, index=serie.index)
    mn, mx = serie.min().date(), serie.max().date()
    r = st.sidebar.date_input(label, value=(mn, mx), min_value=mn, max_value=mx, key=key)
    if isinstance(r, (tuple, list)):
        ini, fin = (r[0], r[-1]) if len(r) else (mn, mx)
    else:
        ini = fin = r
    return (serie.dt.date >= ini) & (serie.dt.date <= fin)


# ───────────────────────── PÁGINA: RECEPCIÓN ─────────────────────────
def pagina_recepcion(rec):
    st.header("📥 Recepción de fruta")
    if rec.empty:
        st.info("Aún no hay recepciones cargadas.")
        return
    st.sidebar.subheader("Filtros de recepción")
    m = (msel("Exportadora", rec.exportadora, "r_exp") & rango_fechas("Fecha guía", rec.fecha, "r_fec")
         & msel("Variedad", rec.variedad, "r_var") & msel("Huerto", rec.huerto, "r_hue")
         & msel("Condición", rec.condicion, "r_con") & msel("Tipo de producto", rec.tipo_de_producto, "r_tip"))
    est = st.sidebar.radio("Estado de la fruta", ["Todas", "Aceptada", "Rechazada"], key="r_est")
    if est != "Todas":
        m &= rec.estado == est
    d = rec[m]
    if d.empty:
        st.warning("Sin datos con los filtros seleccionados.")
        return

    tot, rej = d.kn.sum(), d[d.rech].kn.sum()
    c = st.columns(6)
    c[0].metric("KN recibidos", f0(tot))
    c[1].metric("KN aceptados", f0(tot - rej))
    c[2].metric("KN rechazados", f0(rej))
    c[3].metric("% rechazo", pct(rej / tot if tot else np.nan))
    c[4].metric("Camiones", f0(d.camion.nunique()))
    c[5].metric("Pallets", f0(len(d)))

    dia = d.pivot_table(index="fecha", columns="estado", values="kn", aggfunc="sum", fill_value=0).reset_index()
    for e in ["Aceptada", "Rechazada"]:
        if e not in dia: dia[e] = 0.0
    dia["Total"] = dia.Aceptada + dia.Rechazada
    dia["Acumulado total"] = dia.Total.cumsum()
    dia["Acumulado rechazado"] = dia.Rechazada.cumsum()
    g1, g2 = st.columns(2)
    fig = px.line(dia, x="fecha", y=["Acumulado total", "Acumulado rechazado"], markers=True,
                  title="KN recibidos acumulados", color_discrete_sequence=["#1565C0", C_REJ])
    fig.update_layout(legend_title="", yaxis_title="KN", xaxis_title="")
    with g1: mostrar(fig)
    fig = px.bar(dia, x="fecha", y=["Aceptada", "Rechazada"], title="KN recibidos por día",
                 color_discrete_map=COLORES_ESTADO)
    fig.update_layout(legend_title="", yaxis_title="KN", xaxis_title="")
    with g2: mostrar(fig)

    cam = d.groupby("fecha").camion.nunique().reset_index(name="Camiones")
    g3, g4 = st.columns(2)
    fig = px.bar(cam, x="fecha", y="Camiones", title="Camiones recibidos por día", text="Camiones")
    fig.update_layout(xaxis_title="")
    with g3: mostrar(fig)
    por = d.groupby(["exportadora", "estado"]).kn.sum().reset_index()
    fig = px.bar(por, x="exportadora", y="kn", color="estado", title="KN por exportadora",
                 color_discrete_map=COLORES_ESTADO)
    fig.update_layout(legend_title="", yaxis_title="KN", xaxis_title="")
    with g4: mostrar(fig)

    g5, g6, g7 = st.columns(3)
    for col, campo, tit in [(g5, "tipo_de_producto", "Tipo de producto"), (g6, "condicion", "Condición"),
                            (g7, "variedad", "Variedad")]:
        x = d.groupby([campo, "estado"]).kn.sum().reset_index()
        if campo == "variedad":
            top = d.groupby(campo).kn.sum().nlargest(10).index
            x = x[x[campo].isin(top)]
        fig = px.bar(x, x=campo, y="kn", color="estado", title=f"KN por {tit.lower()}",
                     color_discrete_map=COLORES_ESTADO)
        fig.update_layout(legend_title="", yaxis_title="KN", xaxis_title="", showlegend=False)
        with col: mostrar(fig)

    h = d.groupby(["exportadora", "huerto"]).apply(lambda x: pd.Series({
        "KN recibidos": x.kn.sum(), "KN aceptados": x[~x.rech].kn.sum(), "KN rechazados": x[x.rech].kn.sum(),
        "Camiones": x.camion.nunique(), "Pallets": len(x)}), include_groups=False).reset_index()
    h["% rechazo"] = (h["KN rechazados"] / h["KN recibidos"]).round(3)
    h = h.sort_values("KN recibidos", ascending=False).round(0).assign(**{"% rechazo": lambda t: (h["% rechazo"] * 100).round(1)})
    st.subheader("Detalle por huerto")
    tabla(h)
    boton_excel(h, "recepcion_por_huerto", "x_r_h")
    with st.expander("Ver detalle por pallet"):
        det = d[["fecha_guia", "exportadora", "productor", "huerto", "guia", "lote", "pallet", "variedad", "condicion",
                 "tipo_de_producto", "estado", "reclasificado", "kn"]].sort_values("fecha_guia")
        tabla(det)
        boton_excel(det, "recepcion_detalle", "x_r_d")


# ───────────────────────── PÁGINA: CONTROL DE ESTIMADOS ─────────────────────────
def tabla_control(est, rec, corte):
    e = est.groupby(["exportadora", "condicion_est"]).apply(lambda x: pd.Series({
        "Estimado temporada": x.kg.sum(), "Estimado a la fecha": x[x.monday <= corte].kg.sum()}),
        include_groups=False).reset_index()
    r = rec.groupby(["exportadora", "condicion_est"]).apply(lambda x: pd.Series({
        "Recibido total": x.kn.sum(), "Recibido a la fecha": x[x.monday <= corte].kn.sum(),
        "Rechazado": x[x.rech].kn.sum()}), include_groups=False).reset_index()
    t = e.merge(r, on=["exportadora", "condicion_est"], how="outer").fillna(0)
    t["Desviación (KN)"] = t["Recibido a la fecha"] - t["Estimado a la fecha"]
    t["Desviación %"] = np.where(t["Estimado a la fecha"] > 0, t["Desviación (KN)"] / t["Estimado a la fecha"], np.nan)
    t["Por recibir (saldo)"] = t["Estimado temporada"] - t["Recibido total"]
    t["Avance %"] = np.where(t["Estimado temporada"] > 0, t["Recibido total"] / t["Estimado temporada"], np.nan)
    t["% rechazo"] = np.where(t["Recibido total"] > 0, t["Rechazado"] / t["Recibido total"], np.nan)
    return t.rename(columns={"exportadora": "Exportadora", "condicion_est": "Condición"})

def kpis_control(tot):
    c = st.columns(6)
    c[0].metric("Estimado temporada", f0(tot["Estimado temporada"]))
    c[1].metric("Recibido total", f0(tot["Recibido total"]))
    c[2].metric("Por recibir (saldo)", f0(tot["Por recibir (saldo)"]))
    c[3].metric("Avance temporada", pct(tot["Recibido total"] / tot["Estimado temporada"] if tot["Estimado temporada"] else np.nan))
    dv = tot["Desviación (KN)"]
    c[4].metric("Desviación a la fecha", f0(dv), f"{pct(dv / tot['Estimado a la fecha']) if tot['Estimado a la fecha'] else '-'}")
    c[5].metric("Rechazado", f0(tot["Rechazado"]), pct(tot["Rechazado"] / tot["Recibido total"] if tot["Recibido total"] else np.nan),
                delta_color="off")


def pagina_control(rec, est_raw, anio_ini):
    st.header("🎯 Control de recepción vs estimado (KN)")
    est = est_raw.copy()
    est["anio"] = np.where(est.semana >= 40, anio_ini, anio_ini + 1)
    est["monday"] = [lunes_iso(a, s) for a, s in zip(est.anio, est.semana)]

    st.sidebar.subheader("Filtros de control")
    exps = sorted(set(est.exportadora) | set(rec.exportadora))
    sel_e = st.sidebar.multiselect("Exportadora", exps, default=exps, key="c_exp")
    sel_c = st.sidebar.multiselect("Condición", ["Convencional", "Orgánico"], default=["Convencional", "Orgánico"], key="c_con")
    est = est[est.exportadora.isin(sel_e) & est.condicion_est.isin(sel_c)]
    rec = rec[rec.exportadora.isin(sel_e) & rec.condicion_est.isin(sel_c)]

    semanas = sorted(set(est.monday) | set(rec.monday))
    hoy = pd.Timestamp(lunes(pd.Series([pd.Timestamp(datetime.now(TZ).date())])).iloc[0])
    if hoy in semanas: ini = semanas.index(hoy)
    elif len(rec): ini = semanas.index(rec.monday.max())
    else: ini = 0
    corte = st.sidebar.selectbox("Semana de corte", semanas, index=ini, format_func=lbl_semana, key="c_cor")
    st.caption(f"Temporada {anio_ini}-{str(anio_ini + 1)[-2:]} · desviación calculada hasta la semana {lbl_semana(corte)} · "
               "el rechazo cuenta como recibido.")

    t = tabla_control(est, rec, corte)
    kpis_control(t.sum(numeric_only=True))
    por_exp = t.groupby("Exportadora").sum(numeric_only=True)
    for nombre, fila in por_exp.iterrows():
        st.markdown(f"**{nombre}**")
        kpis_control(fila)

    w = pd.DataFrame({"monday": semanas})
    w["Estimado"] = w.monday.map(est.groupby("monday").kg.sum()).fillna(0)
    w["Aceptada"] = w.monday.map(rec[~rec.rech].groupby("monday").kn.sum()).fillna(0)
    w["Rechazada"] = w.monday.map(rec[rec.rech].groupby("monday").kn.sum()).fillna(0)
    w["Semana"] = w.monday.map(lbl_semana)
    w["Estimado acumulado"] = w.Estimado.cumsum()
    w["Recibido acumulado"] = (w.Aceptada + w.Rechazada).cumsum().where(w.monday <= corte)

    g1, g2 = st.columns(2)
    fig = go.Figure()
    fig.add_bar(x=w.Semana, y=w.Aceptada, name="Recibido aceptado", marker_color=C_ACC)
    fig.add_bar(x=w.Semana, y=w.Rechazada, name="Recibido rechazado", marker_color=C_REJ)
    fig.add_scatter(x=w.Semana, y=w.Estimado, name="Estimado", mode="lines+markers", line=dict(color="#1565C0", width=3))
    fig.update_layout(barmode="stack", title="KN por semana: estimado vs recibido", yaxis_title="KN", legend_title="")
    with g1: mostrar(fig)
    fig = go.Figure()
    fig.add_scatter(x=w.Semana, y=w["Estimado acumulado"], name="Estimado acumulado", mode="lines", line=dict(color="#1565C0", width=3))
    fig.add_scatter(x=w.Semana, y=w["Recibido acumulado"], name="Recibido acumulado", mode="lines+markers", line=dict(color=C_ACC, width=3))
    fig.update_layout(title="KN acumulados: estimado vs recibido", yaxis_title="KN", legend_title="")
    with g2: mostrar(fig)

    d = t.copy()
    d["Etiqueta"] = d.Exportadora + " · " + d["Condición"]
    fig = px.bar(d, x="Etiqueta", y="Desviación (KN)", title="Desviación a la fecha por exportadora y condición (KN)",
                 color=np.where(d["Desviación (KN)"] >= 0, "Sobre estimado", "Bajo estimado"),
                 color_discrete_map={"Sobre estimado": C_ACC, "Bajo estimado": C_REJ})
    fig.update_layout(legend_title="", xaxis_title="")
    mostrar(fig)

    st.subheader("Detalle por exportadora y condición")
    out = t.drop(columns=["Etiqueta"], errors="ignore").copy()
    for col in ["Desviación %", "Avance %", "% rechazo"]:
        out[col] = (out[col] * 100).round(1)
    out = out.round(0).assign(**{c: (t[c] * 100).round(1) for c in ["Desviación %", "Avance %", "% rechazo"]})
    tabla(out)
    boton_excel(out, "control_estimados", "x_c")
    sem = w[["Semana", "Estimado", "Aceptada", "Rechazada"]].round(0)
    sem["Recibido total"] = sem.Aceptada + sem.Rechazada
    sem["Desviación"] = sem["Recibido total"] - sem.Estimado
    with st.expander("Ver detalle semanal"):
        tabla(sem)
        boton_excel(sem, "control_semanal", "x_c_s")


# ───────────────────────── PÁGINA: PROCESO ─────────────────────────
def pagina_proceso(rec, proc):
    st.header("🏭 Proceso")
    if proc.empty:
        st.info("Aún no hay proceso cargado.")
        return
    st.sidebar.subheader("Filtros de proceso")
    sel_e = sel_union("Exportadora", proc.exportadora, rec.exportadora, "p_exp")
    sel_c = sel_union("Condición", proc.condicion, rec.condicion, "p_con")
    sel_v = sel_union("Variedad", proc.variedad, rec.variedad, "p_var")
    base = proc.exportadora.isin(sel_e) & proc.condicion.isin(sel_c) & proc.variedad.isin(sel_v)
    base_rec = proc.exportadora.isin(sel_e) & proc.condicion_rec.isin(sel_c) & proc.variedad.isin(sel_v)
    m = (base & rango_fechas("Fecha proceso", proc.fecha_proceso, "p_fec") & msel("Línea (sala)", proc.sala, "p_sal")
         & msel("Turno", proc.turno, "p_tur") & msel("Tipo de proceso", proc.tipo_proceso, "p_tip"))
    d = proc[m]
    if d.empty:
        st.warning("Sin datos con los filtros seleccionados.")
        return

    tot = d.kn.sum()
    runs = d.drop_duplicates(["numero_proceso", "sala", "turno", "fecha"])
    c = st.columns(6)
    c[0].metric("KN procesados", f0(tot))
    for col, p in zip(c[1:5], ["Exportación", "IQF", "IQF Jugo", "Merma"]):
        col.metric(f"% {p}", pct(d[d.producto == p].kn.sum() / tot if tot else np.nan))
    c[5].metric("Trabajadores prom.", f"{runs.trabajadores.mean():.1f}".replace(".", ","))

    g1, g2 = st.columns(2)
    x = d.groupby(["sala", "producto"]).kn.sum().reset_index()
    fig = px.bar(x, x="sala", y="kn", color="producto", title="KN procesados por línea")
    fig.update_layout(legend_title="", yaxis_title="KN", xaxis_title="")
    with g1: mostrar(fig)
    x = d.groupby(["fecha", "sala"]).kn.sum().reset_index()
    fig = px.bar(x, x="fecha", y="kn", color="sala", title="KN procesados por día y línea")
    fig.update_layout(legend_title="", yaxis_title="KN", xaxis_title="")
    with g2: mostrar(fig)

    g3, g4 = st.columns(2)
    x = d.groupby(["turno", "sala"]).kn.sum().reset_index()
    fig = px.bar(x, x="turno", y="kn", color="sala", barmode="group", title="Comparativo por turno (KN)")
    fig.update_layout(legend_title="", yaxis_title="KN", xaxis_title="")
    with g3: mostrar(fig)
    x = d.groupby("producto").kn.sum().reset_index()
    fig = px.pie(x, names="producto", values="kn", hole=0.45, title="Rendimiento de proceso (KN por producto)")
    with g4: mostrar(fig)

    # Utilización por línea
    dl = d.groupby(["sala", "fecha"]).kn.sum().reset_index()
    u = dl.groupby("sala").agg(**{"Días operados": ("fecha", "nunique"), "KN total": ("kn", "sum"),
                                  "KN prom/día": ("kn", "mean")}).reset_index()
    u["Capacidad día"] = u.sala.map(CAPACIDAD_LINEAS)
    u["Capacidad turno"] = u["Capacidad día"] / TURNOS_POR_DIA
    u["% utilización"] = u["KN prom/día"] / u["Capacidad día"] * 100
    u["Trabajadores prom."] = u.sala.map(runs.groupby("sala").trabajadores.mean())
    u = u.rename(columns={"sala": "Línea"})
    st.subheader("Comparativo por línea y utilización de capacidad")
    tabla(u.round(1))
    boton_excel(u.round(1), "proceso_lineas", "x_p_l")
    if u["% utilización"].notna().any():
        fig = px.bar(u, x="Línea", y="% utilización", title="% utilización promedio diario vs capacidad", text_auto=".0f")
        fig.add_hline(y=100, line_dash="dash")
        mostrar(fig)
    tt = runs.groupby("turno").agg(**{"Trabajadores prom.": ("trabajadores", "mean")}).reset_index()
    tt["KN"] = tt.turno.map(d.groupby("turno").kn.sum())
    tabla(tt.round(1).rename(columns={"turno": "Turno"}))

    # Acumulado procesado vs recibido (no depende de fecha, línea, turno)
    st.subheader("Acumulado procesado vs recibido")
    st.caption("Recibido = aceptado (sin rechazo) y sin bulk. Procesado = KN totales incl. merma. "
               "Usa los filtros de exportadora, condición y variedad.")
    r = rec[~rec.bulk & rec.exportadora.isin(sel_e) & rec.variedad.isin(sel_v) & rec.condicion.isin(sel_c)]
    pr = proc[base_rec]
    dias = pd.DataFrame({"fecha": sorted(set(r.fecha) | set(pr.fecha))})
    dias["Recibido aceptado acum."] = dias.fecha.map(r[~r.rech].groupby("fecha").kn.sum()).fillna(0).cumsum()
    dias["Rechazado acum."] = dias.fecha.map(r[r.rech].groupby("fecha").kn.sum()).fillna(0).cumsum()
    dias["Procesado acum."] = dias.fecha.map(pr.groupby("fecha").kn.sum()).fillna(0).cumsum()
    dias["Pendiente de procesar"] = dias["Recibido aceptado acum."] - dias["Procesado acum."]
    fig = px.line(dias, x="fecha", y=["Recibido aceptado acum.", "Procesado acum.", "Rechazado acum."], markers=True,
                  color_discrete_sequence=["#1565C0", C_ACC, C_REJ])
    fig.update_layout(legend_title="", yaxis_title="KN", xaxis_title="")
    mostrar(fig)

    s = r.groupby(["exportadora", "condicion"]).apply(lambda x: pd.Series({
        "Recibido total": x.kn.sum(), "Rechazado": x[x.rech].kn.sum(), "Aceptado": x[~x.rech].kn.sum()}),
        include_groups=False).reset_index()
    pk = (pr.groupby(["exportadora", "condicion_rec"]).kn.sum().rename("Procesado").reset_index()
          .rename(columns={"condicion_rec": "condicion"}))
    s = s.merge(pk, on=["exportadora", "condicion"], how="left").fillna({"Procesado": 0})
    s["Pendiente por procesar"] = s.Aceptado - s.Procesado
    s["% procesado"] = (s.Procesado / s.Aceptado.replace(0, np.nan) * 100).round(1)
    s = s.rename(columns={"exportadora": "Exportadora", "condicion": "Condición"}).sort_values(["Exportadora", "Condición"])
    tot = {"Exportadora": "TOTAL", "Condición": "", **{c: s[c].sum() for c in
           ["Recibido total", "Rechazado", "Aceptado", "Procesado", "Pendiente por procesar"]}}
    tot["% procesado"] = round(tot["Procesado"] / tot["Aceptado"] * 100, 1) if tot["Aceptado"] else np.nan
    s = pd.concat([s, pd.DataFrame([tot])], ignore_index=True)
    st.subheader("Saldo pendiente de procesar por exportadora y condición")
    tabla(s.round(0).assign(**{"% procesado": s["% procesado"]}))
    boton_excel(s.round(0), "saldo_proceso", "x_p_s")
    st.caption("El procesado se asigna a la condición con que se recibió el lote.")
    cd = pr[pr.condicion != pr.condicion_rec].groupby(["exportadora", "condicion_rec", "condicion", "producto"]).agg(
        **{"KN": ("kn", "sum"), "Lotes": ("lote", "nunique")}).reset_index()
    cd = cd.rename(columns={"exportadora": "Exportadora", "condicion_rec": "Condición recibida",
                            "condicion": "Condición proceso", "producto": "Producto"})
    if len(cd):
        st.subheader("Fruta procesada con condición distinta a la recibida")
        tabla(cd.round(0))
        boton_excel(cd.round(0), "cambio_condicion", "x_p_cc")
    with st.expander("Ver acumulado diario"):
        tabla(dias.round(0))
        boton_excel(dias.round(0), "acumulado_proceso", "x_p_a")


# ───────────────────────── PÁGINA: COMPARATIVA DE TEMPORADAS ─────────────────────────
MESES = {1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril", 5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
         9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre"}
ORDEN_MESES = [9, 10, 11, 12, 1, 2, 3, 4, 5, 6, 7, 8]

def etiqueta_temp(a):
    return f"{a}-{(a + 1) % 100:02d}"

def fecha_en_temporada(t, mes, dia):
    """Misma fecha calendario (mes/día) dentro de la temporada que parte el año t."""
    y = t if mes >= 9 else t + 1
    try:
        return pd.Timestamp(y, mes, dia)
    except ValueError:                      # 29-feb
        return pd.Timestamp(y, mes, 28)

def ventana(modo, t, corte, mes, semana):
    if modo == "acum":
        return pd.Timestamp(t, 9, 1), fecha_en_temporada(t, corte.month, corte.day)
    if modo == "mes":
        ini = pd.Timestamp(t if mes >= 9 else t + 1, mes, 1)
        return ini, ini + pd.offsets.MonthEnd(0)
    ini = lunes_iso(t if semana >= 36 else t + 1, semana)
    return ini, ini + pd.Timedelta(days=6)

def fstr(f):
    return f"{f:%d-%m-%Y}" if pd.notna(f) else "-"

def calcular_periodos(rec, proc, rf, pf, temps, modo, corte, mes, semana, ref):
    filas = []
    for t in temps:
        ini, fin = ventana(modo, t, corte, mes, semana)
        r = rf[(rf.temp_ini == t) & (rf.fecha >= ini) & (rf.fecha <= fin)]
        p = pf[(pf.temp_ini == t) & (pf.fecha >= ini) & (pf.fecha <= fin)]
        filas.append({"temp_ini": t, "Temporada": etiqueta_temp(t),
                      "Inicio temporada": fstr(rec[rec.temp_ini == t].fecha.min()),
                      "Inicio proceso": fstr(proc[proc.temp_ini == t].fecha.min()),
                      "KN recibidos": r.kn.sum(), "KN rechazados": r[r.rech].kn.sum(), "KN procesados": p.kn.sum(),
                      "Camiones": r.camion.nunique()})
    T = pd.DataFrame(filas)
    T["% rechazo"] = np.where(T["KN recibidos"] > 0, T["KN rechazados"] / T["KN recibidos"] * 100, np.nan)
    fila = T[T.temp_ini == ref]
    if len(fila):
        f = fila.iloc[0]
        for col, nombre in [("KN recibidos", "recibidos"), ("KN procesados", "procesados"), ("KN rechazados", "rechazados")]:
            dif = f[col] - T[col]
            T[f"Ref. − temporada: {nombre} (KN)"] = np.where(T.temp_ini == ref, np.nan, dif)
            T[f"Ref. − temporada: {nombre} (%)"] = np.where((T.temp_ini == ref) | (T[col] == 0), np.nan, dif / T[col].replace(0, np.nan) * 100)
    return T

def ranking(T, col):
    r = T.sort_values(col, ascending=False).reset_index(drop=True)
    r.insert(0, "Posición", range(1, len(r) + 1))
    r["Dif. vs 1° (KN)"] = r[col] - r[col].iloc[0]
    return r[["Posición", "Temporada", col, "Dif. vs 1° (KN)", "Inicio temporada"]]

def x_alineada(fechas, anio_ref):
    """Lleva cada fecha al año de la temporada de referencia para superponer las curvas."""
    mes = fechas.dt.month.values
    anio = np.where(mes >= 9, anio_ref, anio_ref + 1)
    dia = np.where(mes == 2, np.minimum(fechas.dt.day.values, 28), fechas.dt.day.values)
    return pd.to_datetime(pd.DataFrame({"year": anio, "month": mes, "day": dia})).values

def curva_acum(df, anio_ref, ref_temp, x_cut):
    if df.empty:
        return pd.DataFrame(columns=["x", "Temporada", "KN"])
    d = df[["fecha", "temporada", "kn"]].copy()
    d["x"] = x_alineada(d["fecha"], anio_ref)
    idx = pd.date_range(d.x.min(), d.x.max())
    out = []
    for t, g in d.groupby("temporada"):
        serie = g.groupby("x").kn.sum().reindex(idx, fill_value=0).cumsum()
        if t == ref_temp:
            serie = serie.where(serie.index <= x_cut)
        out.append(pd.DataFrame({"x": idx, "Temporada": t, "KN": serie.values}))
    return pd.concat(out, ignore_index=True)

def pagina_comparativa(rec_act, proc_act, p_bd_rec, p_bd_proc):
    st.header("📊 Comparativa de temporadas")
    if p_bd_rec and p_bd_proc:
        h_rec, h_proc = cargar_historico(p_bd_rec, os.path.getmtime(p_bd_rec), p_bd_proc, os.path.getmtime(p_bd_proc))
        rec = pd.concat([h_rec, rec_act], ignore_index=True)
        proc = pd.concat([h_proc, proc_act], ignore_index=True)
    else:
        st.warning("No encontré BD_RECEPCION y BD_PROCESO en la carpeta: se muestra solo la temporada actual.")
        rec, proc = rec_act, proc_act
    if rec.empty and proc.empty:
        st.info("Aún no hay datos para comparar.")
        return

    st.sidebar.subheader("Filtros de comparativa")
    ayer = datetime.now(TZ).date() - timedelta(days=1)
    corte = st.sidebar.date_input("Fecha de corte", value=ayer, key="cmp_corte")
    corte = pd.Timestamp(corte if corte else ayer)
    modo_lbl = st.sidebar.radio("Comparar", ["Acumulado a la fecha de corte", "Un mes", "Una semana"], key="cmp_modo")
    modo = {"Acumulado a la fecha de corte": "acum", "Un mes": "mes", "Una semana": "sem"}[modo_lbl]
    mes = semana = None
    if modo == "mes":
        mes = st.sidebar.selectbox("Mes", ORDEN_MESES, index=ORDEN_MESES.index(corte.month), format_func=MESES.get, key="cmp_mes")
    if modo == "sem":
        sems = sorted(set(rec.fecha.dt.isocalendar().week.astype(int)) | set(proc.fecha.dt.isocalendar().week.astype(int)),
                      key=lambda w: (w < 36, w))
        sw = int(corte.isocalendar().week)
        semana = st.sidebar.selectbox("Semana ISO", sems, index=sems.index(sw) if sw in sems else 0, key="cmp_sem")

    ref_def = corte.year if corte.month >= 9 else corte.year - 1
    temps = sorted({int(x) for x in rec.temp_ini.unique()} | {int(x) for x in proc.temp_ini.unique()} | {ref_def})
    ref = st.sidebar.selectbox("Temporada de referencia", temps, index=temps.index(ref_def), format_func=etiqueta_temp, key="cmp_ref")
    sel_e = sel_union("Exportadora", rec.exportadora, proc.exportadora, "cmp_exp")
    sel_c = sel_union("Condición", rec.condicion, proc.condicion_rec, "cmp_con")
    sel_v = sel_union("Variedad", rec.variedad, proc.variedad, "cmp_var")
    rf = rec[rec.exportadora.isin(sel_e) & rec.condicion.isin(sel_c) & rec.variedad.isin(sel_v)]
    pf = proc[proc.exportadora.isin(sel_e) & proc.condicion_rec.isin(sel_c) & proc.variedad.isin(sel_v)]

    T = calcular_periodos(rec, proc, rf, pf, temps, modo, corte, mes, semana, ref)
    ref_ini, ref_fin = ventana(modo, ref, corte, mes, semana)
    periodo = {"acum": f"acumulado hasta el {corte:%d-%m} de cada temporada",
               "mes": f"mes de {MESES.get(mes, '')} de cada temporada",
               "sem": f"semana ISO {semana} de cada temporada"}[modo]
    st.caption(f"Período: {periodo} · referencia: {etiqueta_temp(ref)}. Recibido = todo el KN recepcionado (incluye rechazo, bulk "
               "e IQF de huerto); procesado = todo el KN procesado. La temporada en curso solo tiene datos hasta la última carga.")

    # KPIs de la temporada de referencia vs la anterior
    fr = T[T.temp_ini == ref].iloc[0]
    ant = T[T.temp_ini == ref - 1]
    def delta(col):
        if len(ant) and ant.iloc[0][col]:
            return f"{(fr[col] / ant.iloc[0][col] - 1) * 100:+.1f}% vs {etiqueta_temp(ref - 1)}".replace(".", ",")
        return None
    c = st.columns(5)
    c[0].metric("KN recibidos", f0(fr["KN recibidos"]), delta("KN recibidos"))
    c[1].metric("KN procesados", f0(fr["KN procesados"]), delta("KN procesados"))
    c[2].metric("KN rechazados", f0(fr["KN rechazados"]), delta("KN rechazados"), delta_color="inverse")
    c[3].metric("% rechazo", pct(fr["% rechazo"] / 100 if pd.notna(fr["% rechazo"]) else np.nan))
    c[4].metric("Camiones", f0(fr["Camiones"]), delta("Camiones"))

    largo = T.melt(id_vars="Temporada", value_vars=["KN recibidos", "KN procesados", "KN rechazados"],
                   var_name="Indicador", value_name="KN")
    fig = px.bar(largo, x="Temporada", y="KN", color="Indicador", barmode="group", title="KN por temporada en el período",
                 color_discrete_map={"KN recibidos": "#1565C0", "KN procesados": C_ACC, "KN rechazados": C_REJ})
    fig.update_layout(legend_title="", xaxis_title="", yaxis_title="KN")
    mostrar(fig)

    st.subheader("Ranking de temporadas")
    g1, g2 = st.columns(2)
    for col, campo, color in [(g1, "KN recibidos", "#1565C0"), (g2, "KN procesados", C_ACC)]:
        rk = ranking(T, campo)
        with col:
            fig = px.bar(rk, y="Temporada", x=campo, orientation="h", title=f"Ranking por {campo.lower()}",
                         color_discrete_sequence=[color])
            fig.update_yaxes(categoryorder="array", categoryarray=list(rk.Temporada[::-1]))
            fig.update_xaxes(tickformat=",.0f")
            fig.update_layout(xaxis_title="KN", yaxis_title="")
            mostrar(fig)
            tabla(rk.round(0))
            boton_excel(rk.round(0), f"ranking_{campo.replace(' ', '_').lower()}", f"x_k_{campo}")

    st.subheader("Evolución acumulada")
    ultimo = pd.concat([rec[rec.temp_ini == ref].fecha, proc[proc.temp_ini == ref].fecha]).max()
    x_corte = fecha_en_temporada(ref, corte.month, corte.day) if modo == "acum" else ultimo
    tabs = st.tabs(["Recibido acumulado", "Procesado acumulado", "Rechazado acumulado"])
    for tab, (df, titulo) in zip(tabs, [(rf, "KN recibidos acumulados"), (pf, "KN procesados acumulados"),
                                        (rf[rf.rech], "KN rechazados acumulados")]):
        with tab:
            cv = curva_acum(df, ref, etiqueta_temp(ref), x_corte)
            if cv.empty:
                st.info("Sin datos.")
                continue
            fig = px.line(cv, x="x", y="KN", color="Temporada", title=titulo)
            fig.update_traces(selector=dict(name=etiqueta_temp(ref)), line=dict(width=4))
            if modo == "acum":
                fig.add_shape(type="line", x0=x_corte.to_pydatetime(), x1=x_corte.to_pydatetime(), y0=0, y1=1,
                              yref="paper", line=dict(dash="dash", color="gray"))
            else:
                fig.add_shape(type="rect", x0=ref_ini.to_pydatetime(), x1=ref_fin.to_pydatetime(), y0=0, y1=1,
                              yref="paper", fillcolor="gray", opacity=0.15, line_width=0)
            fig.update_layout(legend_title="", xaxis_title="Fecha calendario (alineada)", yaxis_title="KN")
            fig.update_xaxes(tickformat="%d-%m")
            mostrar(fig)

    st.subheader("Detalle por temporada")
    det = T.drop(columns=["temp_ini"]).copy()
    tabla(det.round(1))
    boton_excel(det.round(1), "comparativa_temporadas", "x_cmp")



# ───────────────────────── MAIN ─────────────────────────
def main():
    st.title("🫐 Temporada Arándanos – Recepción y Proceso")
    p_rec, p_proc, p_est = buscar_archivo("Recepciones"), buscar_archivo("Procesos"), buscar_archivo("CURVA")
    faltan = [n for n, p in [("Recepciones", p_rec), ("Procesos", p_proc), ("CURVA TENTATIVA…", p_est)] if not p]
    if faltan:
        st.error(f"No encuentro estos archivos en la carpeta: {', '.join(faltan)}")
        st.stop()
    try:
        rec, proc = cargar_todo(p_rec, os.path.getmtime(p_rec), p_proc, os.path.getmtime(p_proc))
        est = cargar_estimados(p_est, os.path.getmtime(p_est))
    except Exception as e:
        st.error(f"Error leyendo los archivos: {e}")
        st.stop()

    st.sidebar.title("Navegación")
    pag = st.sidebar.radio("Dashboard", ["Recepción", "Control de estimados", "Proceso", "Comparativa de temporadas"],
                           label_visibility="collapsed")
    st.sidebar.checkbox("Mostrar etiquetas en gráficos de barras", value=True, key="etiquetas")
    if st.sidebar.button("🔄 Recargar datos"):
        st.cache_data.clear()
        st.rerun()
    mt = max(os.path.getmtime(p_rec), os.path.getmtime(p_proc))
    st.sidebar.caption(f"Archivos actualizados: {datetime.fromtimestamp(mt, TZ):%d-%m-%Y %H:%M}")
    if int(rec.reclasificado.sum()):
        st.sidebar.caption(f"♻️ {int(rec.reclasificado.sum())} pallets rechazados reclasificados (procesados).")
    st.sidebar.divider()

    if pag == "Control de estimados":
        ref = rec.fecha.max() if len(rec) else pd.Timestamp(datetime.now(TZ).date())
        base = ref.year if ref.month >= 9 else ref.year - 1
        anio = st.sidebar.selectbox("Temporada (año de inicio)", [base - 1, base, base + 1], index=1,
                                    format_func=lambda a: f"{a}-{str(a + 1)[-2:]}")
        pagina_control(rec, est, anio)
    elif pag == "Recepción":
        pagina_recepcion(rec)
    elif pag == "Comparativa de temporadas":
        pagina_comparativa(rec, proc, buscar_bd("recep"), buscar_bd("proce"))
    else:
        pagina_proceso(rec, proc)


if __name__ == "__main__":
    main()
