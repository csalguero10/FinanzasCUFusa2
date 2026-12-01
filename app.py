"""
App Streamlit — Facturación y Notas Crédito · Curaduría Urbana 2 de Fusagasugá

Lee dos Excel:
  - Facturacion_Cu2Fusa.xlsx    (FECHA, PREFIJO, NUMERO, NIT CLIENTE, NOMBRE CLIENTE, TRAMITE,
                                  EXPEDIENTE, CONSIGNACION, SUBTOTAL, VALOR IVA, TOTAL)
  - Notas_Credito_Cu2Fusa.xlsx  (Prefijo Nota, Numero Nota, Prefijo Factura, Numero Factura,
                                  Nit Cliente, Nombre Cliente, Fecha Nota, Subtotal, IVA, Total Nota)

Por defecto los busca en la carpeta ./data junto a este archivo; también se pueden subir desde
la barra lateral. Si en .streamlit/secrets.toml existe `password = "..."`, la app pide contraseña.
"""

from io import BytesIO
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Facturación Cu2Fusa", layout="wide")

DATA_DIR = Path(__file__).parent / "data"
FACT_DEFAULT = DATA_DIR / "Facturacion_Cu2Fusa.xlsx"
NC_DEFAULT = DATA_DIR / "Notas_Credito_Cu2Fusa.xlsx"

MESES = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]


# ---------------------------------------------------------------- contraseña
def check_password() -> bool:
    try:
        expected = st.secrets.get("password")
    except Exception:  # no hay secrets.toml
        expected = None
    if not expected:
        return True
    if st.session_state.get("auth_ok"):
        return True
    st.title("Acceso restringido")
    pwd = st.text_input("Contraseña", type="password")
    if pwd:
        if pwd == expected:
            st.session_state["auth_ok"] = True
            st.rerun()
        else:
            st.error("Contraseña incorrecta")
    return False


# ---------------------------------------------------------------- utilidades
def cop(x) -> str:
    """Formato de pesos colombianos: $ 1.234.567"""
    try:
        return "$ " + f"{float(x):,.0f}".replace(",", ".")
    except (TypeError, ValueError):
        return "—"


def to_excel(sheets: dict) -> bytes:
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for name, df in sheets.items():
            df.to_excel(w, sheet_name=name[:31], index=False)
    return buf.getvalue()


@st.cache_data(show_spinner="Cargando facturación…")
def load_facturacion(src) -> pd.DataFrame:
    df = pd.read_excel(src)
    df.columns = [c.strip().upper() for c in df.columns]
    df["FECHA"] = pd.to_datetime(df["FECHA"], errors="coerce")
    df["TRAMITE"] = df["TRAMITE"].fillna("SIN TRÁMITE").astype(str).str.strip()
    df["NOMBRE CLIENTE"] = df["NOMBRE CLIENTE"].astype(str).str.split().str.join(" ")
    df["EXPEDIENTE"] = df["EXPEDIENTE"].astype("string").fillna("")
    for c in ["CONSIGNACION", "SUBTOTAL", "VALOR IVA", "TOTAL"]:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    df["FACTURA"] = df["PREFIJO"].astype(str) + "-" + df["NUMERO"].astype(str)
    df["AÑO"] = df["FECHA"].dt.year
    df["MES"] = df["FECHA"].dt.month
    return df


@st.cache_data(show_spinner="Cargando notas crédito…")
def load_notas(src) -> pd.DataFrame:
    df = pd.read_excel(src)
    df.columns = [c.strip() for c in df.columns]
    fecha = pd.to_datetime(df["Fecha Nota"], errors="coerce", utc=True, format="ISO8601")
    df["Fecha Nota"] = fecha.dt.tz_convert("America/Bogota").dt.tz_localize(None)
    df["Nombre Cliente"] = df["Nombre Cliente"].astype(str).str.split().str.join(" ")
    for c in ["Subtotal", "IVA", "Total Nota"]:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    df["NOTA"] = df["Prefijo Nota"].astype(str) + "-" + df["Numero Nota"].astype(str)
    df["FACTURA"] = df["Prefijo Factura"].astype(str) + "-" + df["Numero Factura"].astype(str)
    df["AÑO"] = df["Fecha Nota"].dt.year
    df["MES"] = df["Fecha Nota"].dt.month
    return df


# ---------------------------------------------------------------- inicio
if not check_password():
    st.stop()

fact_src = FACT_DEFAULT if FACT_DEFAULT.exists() else None
nc_src = NC_DEFAULT if NC_DEFAULT.exists() else None

if fact_src is None or nc_src is None:
    st.title("Facturación y Notas Crédito")
    st.info("Coloca los dos Excel en la carpeta `data/`.")
    st.stop()

fact = load_facturacion(fact_src)
notas = load_notas(nc_src)

# Enlazar cada nota con su factura (fecha, trámite, expediente, total de la factura)
notas = notas.merge(
    fact[["FACTURA", "FECHA", "TRAMITE", "EXPEDIENTE", "TOTAL"]].rename(
        columns={"FECHA": "Fecha Factura", "TRAMITE": "Trámite", "EXPEDIENTE": "Expediente",
                 "TOTAL": "Total Factura"}),
    on="FACTURA", how="left",
)

# ---------------------------------------------------------------- filtros
st.sidebar.header("Filtros")
def filtro_desplegable(label, opciones, key, format_func=str):
    """Filtro dentro de un desplegable con opción 'Seleccionar todos'."""
    with st.sidebar.expander(label):
        todos = st.checkbox("Seleccionar todos", value=True, key=f"{key}_all")
        if todos:
            return list(opciones)
        return st.multiselect(label, opciones, default=[], key=key,
                              format_func=format_func, label_visibility="collapsed",
                              placeholder="Elige una o más opciones")


años = sorted(set(fact["AÑO"].dropna().astype(int)) | set(notas["AÑO"].dropna().astype(int)))
sel_años = filtro_desplegable("Año", años, "f_año")
sel_meses = filtro_desplegable("Mes", list(range(1, 13)), "f_mes",
                               format_func=lambda m: MESES[m - 1])
tramites = sorted(fact["TRAMITE"].unique())
sel_tram = filtro_desplegable("Trámite", tramites, "f_tram")
busca = st.sidebar.text_input("Cliente (nombre o NIT)", placeholder="Ej: PACHON o 900298031")
busca_exp = st.sidebar.text_input("Expediente / N.º factura", placeholder="Ej: 210004 o 89")


def filtra_fact(df):
    m = df["AÑO"].isin(sel_años) & df["MES"].isin(sel_meses) & df["TRAMITE"].isin(sel_tram)
    if busca:
        b = busca.strip().upper()
        m &= df["NOMBRE CLIENTE"].str.upper().str.contains(b, regex=False) | \
            df["NIT CLIENTE"].astype(str).str.contains(b, regex=False)
    if busca_exp:
        b = busca_exp.strip()
        m &= df["EXPEDIENTE"].str.contains(b, regex=False) | (df["NUMERO"].astype(str) == b)
    return df[m]


def filtra_nc(df):
    m = df["AÑO"].isin(sel_años) & df["MES"].isin(sel_meses)
    m &= df["Trámite"].isin(sel_tram) | df["Trámite"].isna()
    if busca:
        b = busca.strip().upper()
        m &= df["Nombre Cliente"].str.upper().str.contains(b, regex=False) | \
            df["Nit Cliente"].astype(str).str.contains(b, regex=False)
    if busca_exp:
        b = busca_exp.strip()
        m &= df["Expediente"].fillna("").str.contains(b, regex=False) | \
            (df["Numero Factura"].astype(str) == b)
    return df[m]


f = filtra_fact(fact)
n = filtra_nc(notas)

# ---------------------------------------------------------------- encabezado y KPIs
st.title("Facturación y Notas Crédito · Cu2Fusa")
st.caption(
    f"Facturas del {fact['FECHA'].min():%d/%m/%Y} al {fact['FECHA'].max():%d/%m/%Y} · "
    f"{len(fact):,} facturas y {len(notas)} notas crédito en total".replace(",", ".")
)

tot_fact, tot_nc = f["TOTAL"].sum(), n["Total Nota"].sum()
k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("Facturas", f"{len(f):,}".replace(",", "."))
k2.metric("Total facturado", cop(tot_fact))
k3.metric("Notas crédito", f"{len(n)}", delta=cop(-tot_nc), delta_color="inverse")
k4.metric("Neto (facturado − NC)", cop(tot_fact - tot_nc))
k5.metric("IVA neto", cop(f["VALOR IVA"].sum() - n["IVA"].sum()))

tab_res, tab_fact, tab_nc, tab_cli = st.tabs(
    ["Resumen", "Facturación", "Notas crédito", "Clientes"])

# ---------------------------------------------------------------- Resumen
with tab_res:
    if f.empty and n.empty:
        st.warning("No hay datos con los filtros seleccionados.")
    else:
        mens_f = (f.assign(Periodo=f["FECHA"].dt.to_period("M").dt.to_timestamp())
                  .groupby("Periodo")["TOTAL"].sum().rename("Facturado"))
        mens_n = (n.assign(Periodo=n["Fecha Nota"].dt.to_period("M").dt.to_timestamp())
                  .groupby("Periodo")["Total Nota"].sum().rename("Notas crédito"))
        mens = pd.concat([mens_f, mens_n], axis=1).fillna(0).reset_index()
        mens["Neto"] = mens["Facturado"] - mens["Notas crédito"]

        st.subheader("Evolución mensual")
        largo = mens.melt("Periodo", ["Facturado", "Notas crédito", "Neto"],
                          var_name="Serie", value_name="Valor")
        st.altair_chart(
            alt.Chart(largo).mark_line(point=True).encode(
                x=alt.X("Periodo:T", title=None),
                y=alt.Y("Valor:Q", title="COP", axis=alt.Axis(format="~s")),
                color=alt.Color("Serie:N", title=None,
                                scale=alt.Scale(domain=["Facturado", "Notas crédito", "Neto"],
                                                range=["#2563eb", "#dc2626", "#16a34a"])),
                tooltip=[alt.Tooltip("Periodo:T", format="%b %Y"), "Serie:N",
                         alt.Tooltip("Valor:Q", format=",.0f")],
            ).properties(height=340),
            width="stretch",
        )

        c1, c2 = st.columns(2)
        with c1:
            st.subheader("Por año")
            anual = pd.concat([
                f.groupby("AÑO").agg(Facturas=("NUMERO", "count"), Facturado=("TOTAL", "sum")),
                n.groupby("AÑO").agg(Notas=("NOTA", "count"), NC=("Total Nota", "sum")),
            ], axis=1).fillna(0)
            anual["Neto"] = anual["Facturado"] - anual["NC"]
            anual.index = anual.index.astype(int).astype(str)
            st.dataframe(
                anual.reset_index().rename(columns={"index": "Año", "AÑO": "Año",
                                                    "NC": "Valor NC"}),
                hide_index=True, width="stretch",
                column_config={c: st.column_config.NumberColumn(format="$ %,.0f")
                               for c in ["Facturado", "Valor NC", "Neto"]}
                | {c: st.column_config.NumberColumn(format="%d") for c in ["Facturas", "Notas"]},
            )
        with c2:
            st.subheader("Por tipo de trámite")
            por_t = f.groupby("TRAMITE").agg(Facturas=("NUMERO", "count"),
                                            Total=("TOTAL", "sum")).reset_index()
            st.altair_chart(
                alt.Chart(por_t).mark_bar().encode(
                    x=alt.X("Total:Q", title="COP", axis=alt.Axis(format="~s")),
                    y=alt.Y("TRAMITE:N", title=None, sort="-x"),
                    tooltip=["TRAMITE", "Facturas", alt.Tooltip("Total:Q", format=",.0f")],
                ).properties(height=220),
                width="stretch",
            )

# ---------------------------------------------------------------- Facturación
with tab_fact:
    st.subheader(f"Facturas ({len(f):,})".replace(",", "."))
    con_nc = set(notas["FACTURA"])
    vista = f.assign(**{"Con NC": f["FACTURA"].isin(con_nc)})[
        ["FECHA", "FACTURA", "NIT CLIENTE", "NOMBRE CLIENTE", "TRAMITE", "EXPEDIENTE",
         "SUBTOTAL", "VALOR IVA", "TOTAL", "Con NC"]
    ].sort_values("FECHA", ascending=False)
    st.dataframe(
        vista, hide_index=True, width="stretch", height=520,
        column_config={
            "FECHA": st.column_config.DatetimeColumn("Fecha", format="DD/MM/YYYY HH:mm"),
            "NIT CLIENTE": st.column_config.NumberColumn("NIT", format="%d"),
            "SUBTOTAL": st.column_config.NumberColumn("Subtotal", format="$ %,.0f"),
            "VALOR IVA": st.column_config.NumberColumn("IVA", format="$ %,.0f"),
            "TOTAL": st.column_config.NumberColumn("Total", format="$ %,.0f"),
            "Con NC": st.column_config.CheckboxColumn("Tiene NC"),
        },
    )
    st.download_button("Descargar facturas filtradas (Excel)",
                       to_excel({"Facturacion": vista}), "facturacion_filtrada.xlsx")

# ---------------------------------------------------------------- Notas crédito
with tab_nc:
    st.subheader(f"Notas crédito ({len(n)})")
    vista_nc = n[["Fecha Nota", "NOTA", "FACTURA", "Fecha Factura", "Nit Cliente",
                  "Nombre Cliente", "Trámite", "Expediente", "Subtotal", "IVA", "Total Nota",
                  "Total Factura"]].copy()
    vista_nc["% de la factura"] = (vista_nc["Total Nota"] / vista_nc["Total Factura"] * 100).round(1)
    vista_nc = vista_nc.sort_values("Fecha Nota", ascending=False)
    st.dataframe(
        vista_nc, hide_index=True, width="stretch", height=520,
        column_config={
            "Fecha Nota": st.column_config.DatetimeColumn(format="DD/MM/YYYY HH:mm"),
            "Fecha Factura": st.column_config.DatetimeColumn(format="DD/MM/YYYY"),
            "Nit Cliente": st.column_config.NumberColumn("NIT", format="%d"),
            "Subtotal": st.column_config.NumberColumn(format="$ %,.0f"),
            "IVA": st.column_config.NumberColumn(format="$ %,.0f"),
            "Total Nota": st.column_config.NumberColumn(format="$ %,.0f"),
            "Total Factura": st.column_config.NumberColumn(format="$ %,.0f"),
            "% de la factura": st.column_config.ProgressColumn(min_value=0, max_value=100,
                                                               format="%.1f %%"),
        },
    )
    st.download_button("Descargar notas crédito filtradas (Excel)",
                       to_excel({"Notas credito": vista_nc}), "notas_credito_filtradas.xlsx")

# ---------------------------------------------------------------- Clientes
with tab_cli:
    st.subheader("Resumen por cliente")
    cli_f = f.groupby(["NIT CLIENTE"]).agg(
        Cliente=("NOMBRE CLIENTE", "last"), Facturas=("NUMERO", "count"),
        Facturado=("TOTAL", "sum"))
    cli_n = n.groupby("Nit Cliente").agg(Notas=("NOTA", "count"), NC=("Total Nota", "sum"))
    cli = cli_f.join(cli_n, how="outer").fillna({"Facturas": 0, "Facturado": 0, "Notas": 0, "NC": 0})
    cli["Cliente"] = cli["Cliente"].fillna(
        n.drop_duplicates("Nit Cliente").set_index("Nit Cliente")["Nombre Cliente"])
    cli["Neto"] = cli["Facturado"] - cli["NC"]
    cli = cli.reset_index().rename(columns={"index": "NIT", "NIT CLIENTE": "NIT",
                                            "NC": "Valor NC"}).sort_values("Neto", ascending=False)

    top = st.slider("Mostrar los N clientes con mayor valor neto", 5, 50, 15)
    st.altair_chart(
        alt.Chart(cli.head(top)).mark_bar().encode(
            x=alt.X("Neto:Q", title="Neto COP", axis=alt.Axis(format="~s")),
            y=alt.Y("Cliente:N", sort="-x", title=None),
            tooltip=["Cliente", "NIT", "Facturas", alt.Tooltip("Neto:Q", format=",.0f")],
        ).properties(height=max(220, top * 22)),
        width="stretch",
    )
    st.dataframe(
        cli, hide_index=True, width="stretch", height=420,
        column_config={
            "NIT": st.column_config.NumberColumn(format="%d"),
            "Facturas": st.column_config.NumberColumn(format="%d"),
            "Notas": st.column_config.NumberColumn(format="%d"),
            "Facturado": st.column_config.NumberColumn(format="$ %,.0f"),
            "Valor NC": st.column_config.NumberColumn(format="$ %,.0f"),
            "Neto": st.column_config.NumberColumn(format="$ %,.0f"),
        },
    )
    st.download_button("Descargar resumen por cliente (Excel)",
                       to_excel({"Clientes": cli}), "clientes.xlsx")
