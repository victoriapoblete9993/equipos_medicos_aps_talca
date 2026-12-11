"""
Plataforma de equipos médicos de la APS de Talca
Inventario, estado, mantenciones y vida útil de los equipos de los 8 CESFAM
y sus centros asociados.

Ejecutar en el computador:   streamlit run app.py
Los datos se leen del archivo equipos_aps_talca.xlsx (hojas "Equipos" y "Mantenciones").
"""
from datetime import date
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

ARCHIVO = Path(__file__).parent / "equipos_aps_talca.xlsx"
HOY = date.today()
MES_ACTUAL = f"{HOY.year}-{HOY.month:02d}"
VERDE, AMARILLO, ROJO, GRIS = "#00a86b", "#e0a800", "#d6336c", "#b9c4bf"
COLORES_ESTADO = {"Bueno": VERDE, "Regular": AMARILLO, "Malo": ROJO, "Sin dato": GRIS}
MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]

st.set_page_config(page_title="Equipos médicos APS Talca", page_icon="🩺", layout="wide")


# ---------- utilidades ----------
def sumar_meses(ym: str, n: int) -> str:
    y, m = map(int, ym.split("-"))
    m += n
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    return f"{y}-{m:02d}"


def mes_legible(ym: str) -> str:
    if not ym:
        return ""
    return f"{MESES[int(ym[5:7]) - 1]} {ym[:4]}"


LIMITE_PROXIMA = sumar_meses(MES_ACTUAL, 2)  # próximos 60 días aprox.


def estado_mantencion(fila) -> str:
    if fila["Requiere mantención"] == "No":
        return "No requiere"
    prox = fila["Próxima mantención"]
    if prox:
        if prox < MES_ACTUAL:
            return "Vencida"
        return "Próxima" if prox <= LIMITE_PROXIMA else "Al día"
    if fila["Mantención al día (catastro)"] == "No":
        return "Vencida"
    return "Sin fecha"


def estado_vida(resto) -> str:
    if pd.isna(resto):
        return "Sin año"
    if resto <= 0:
        return "Cumplida"
    return "Se cumple en ≤ 2 años" if resto <= 2 else "Vigente"


@st.cache_data
def cargar_datos(ruta: Path):
    eq = pd.read_excel(ruta, sheet_name="Equipos", dtype=str).fillna("")
    eq["Año instalación"] = pd.to_numeric(eq["Año instalación"], errors="coerce")
    eq["Vida útil (años)"] = pd.to_numeric(eq["Vida útil (años)"], errors="coerce").fillna(8)
    eq["Estado"] = eq["Estado"].replace("", "Sin dato")
    try:
        mant = pd.read_excel(ruta, sheet_name="Mantenciones", dtype=str).fillna("")
    except ValueError:
        mant = pd.DataFrame(columns=["Fecha", "N° inventario", "ID equipo", "Tipo",
                                     "Empresa o responsable", "Estado después", "Detalle"])
    return eq, mant


def calcular(eq: pd.DataFrame) -> pd.DataFrame:
    eq = eq.copy()
    eq["Antigüedad (años)"] = HOY.year - eq["Año instalación"]
    eq["Vida útil restante (años)"] = eq["Vida útil (años)"] - eq["Antigüedad (años)"]
    eq["Estado mantención"] = eq.apply(estado_mantencion, axis=1)
    eq["Estado vida útil"] = eq["Vida útil restante (años)"].apply(estado_vida)
    return eq


# ---------- carga ----------
if not ARCHIVO.exists():
    st.error(f"No se encontró el archivo {ARCHIVO.name}. Debe estar en la misma carpeta que app.py.")
    st.stop()

equipos, mantenciones = cargar_datos(ARCHIVO)
equipos = calcular(equipos)

# ---------- encabezado e indicadores ----------
st.title("Equipos médicos de la APS de Talca")
st.caption("Inventario, estado, mantenciones y vida útil de los equipos de los 8 CESFAM de la comuna "
           "y sus centros asociados (SAR, SAPU, CECOSF, UAPO, posta rural y clínicas dentales móviles). "
           f"Datos calculados al {HOY.strftime('%d-%m-%Y')}.")

k = st.columns(6)
k[0].metric("Equipos registrados", len(equipos))
k[1].metric("En buen estado", int((equipos["Estado"] == "Bueno").sum()))
k[2].metric("Regulares o malos", int(equipos["Estado"].isin(["Regular", "Malo"]).sum()))
k[3].metric("Mantención vencida", int((equipos["Estado mantención"] == "Vencida").sum()))
k[4].metric("Mantención en 60 días", int((equipos["Estado mantención"] == "Próxima").sum()))
k[5].metric("Vida útil cumplida", int((equipos["Estado vida útil"] == "Cumplida").sum()))

# ---------- filtros (barra lateral) ----------
with st.sidebar:
    st.header("Filtros")
    texto = st.text_input("Buscar", placeholder="Equipo, marca, modelo, serie o inventario")
    f_centro = st.multiselect("Centro", sorted(equipos["Centro"].unique()))
    f_tipo = st.multiselect("Tipo de equipo", sorted(equipos["Equipo"].unique()))
    f_estado = st.multiselect("Estado", ["Bueno", "Regular", "Malo", "Sin dato"])
    f_mant = st.multiselect("Mantención", ["Vencida", "Próxima", "Al día", "Sin fecha", "No requiere"])
    f_vida = st.multiselect("Vida útil", ["Cumplida", "Se cumple en ≤ 2 años", "Vigente", "Sin año"])

vista = equipos
if texto:
    cols = ["Equipo", "Marca", "Modelo", "N° serie", "N° inventario", "Ubicación"]
    mask = vista[cols].apply(lambda c: c.str.contains(texto, case=False, regex=False)).any(axis=1)
    vista = vista[mask]
for col, sel in [("Centro", f_centro), ("Equipo", f_tipo), ("Estado", f_estado),
                 ("Estado mantención", f_mant), ("Estado vida útil", f_vida)]:
    if sel:
        vista = vista[vista[col].isin(sel)]

tab_inv, tab_mant, tab_est, tab_vida = st.tabs(["Inventario", "Mantenciones", "Establecimientos", "Vida útil"])

# ---------- inventario ----------
with tab_inv:
    st.write(f"**{len(vista)}** de {len(equipos)} equipos")
    columnas = ["Equipo", "Marca", "Modelo", "Ubicación", "Centro", "N° inventario", "N° serie",
                "Año instalación", "Estado", "Operativo", "Estado mantención", "Próxima mantención",
                "Vida útil restante (años)", "Observaciones"]
    st.dataframe(vista[columnas], hide_index=True, width="stretch",
                 column_config={"Año instalación": st.column_config.NumberColumn(format="%d"),
                                "Vida útil restante (años)": st.column_config.NumberColumn(format="%d")})
    st.download_button("Descargar esta lista (CSV)",
                       vista[columnas].to_csv(index=False, sep=";").encode("utf-8-sig"),
                       file_name=f"equipos_aps_talca_{MES_ACTUAL}.csv", mime="text/csv")

    st.subheader("Ficha del equipo")
    if len(vista):
        opciones = vista["ID"].tolist()
        etiqueta = dict(zip(vista["ID"], vista["Equipo"] + " · " + vista["Ubicación"] + " · " + vista["N° inventario"]))
        elegido = st.selectbox("Elige un equipo", opciones, format_func=lambda i: etiqueta[i])
        e = equipos.set_index("ID").loc[elegido]
        c1, c2, c3 = st.columns(3)
        c1.markdown(f"**Equipo:** {e['Equipo']}  \n**Marca:** {e['Marca'] or '—'}  \n**Modelo:** {e['Modelo'] or '—'}  \n"
                    f"**N° serie:** {e['N° serie'] or '—'}  \n**N° inventario:** {e['N° inventario'] or '—'}")
        anio = "—" if pd.isna(e["Año instalación"]) else int(e["Año instalación"])
        resto = "—" if pd.isna(e["Vida útil restante (años)"]) else int(e["Vida útil restante (años)"])
        c2.markdown(f"**Centro:** {e['Centro']}  \n**Ubicación:** {e['Ubicación']}  \n**Propiedad:** {e['Propiedad'] or '—'}  \n"
                    f"**Año de instalación:** {anio}  \n**Vida útil restante:** {resto} años ({e['Estado vida útil']})")
        c3.markdown(f"**Estado:** {e['Estado']}  \n**Operativo:** {e['Operativo'] or '—'}  \n"
                    f"**Mantención:** {e['Estado mantención']}  \n**Última:** {mes_legible(e['Última mantención']) or '—'}  \n"
                    f"**Próxima:** {mes_legible(e['Próxima mantención']) or '—'}")
        if e["Observaciones"]:
            st.info(e["Observaciones"])
        hist = mantenciones[mantenciones["ID equipo"] == elegido]
        st.markdown("**Historial de mantenciones**")
        if len(hist):
            st.dataframe(hist.sort_values("Fecha", ascending=False), hide_index=True, width="stretch")
        else:
            st.caption("Sin mantenciones registradas en la hoja Mantenciones.")
    else:
        st.caption("Ningún equipo coincide con los filtros.")

# ---------- mantenciones ----------
with tab_mant:
    c1, c2 = st.columns(2)
    venc = vista[vista["Estado mantención"] == "Vencida"].sort_values("Próxima mantención")
    prox = vista[vista["Estado mantención"] == "Próxima"].sort_values("Próxima mantención")
    c1.subheader(f"Vencidas ({len(venc)})")
    c1.dataframe(venc[["Equipo", "Ubicación", "N° inventario", "Próxima mantención", "Plan de mantención (texto original)"]],
                 hide_index=True, width="stretch")
    c2.subheader(f"Próximas en 60 días ({len(prox)})")
    c2.dataframe(prox[["Equipo", "Ubicación", "N° inventario", "Próxima mantención"]],
                 hide_index=True, width="stretch")

    st.subheader("Calendario de los próximos 12 meses")
    meses = [sumar_meses(MES_ACTUAL, i) for i in range(12)]
    cal = pd.DataFrame({"Mes": [mes_legible(m) for m in meses],
                        "Orden": range(12),
                        "Equipos": [int((vista["Próxima mantención"] == m).sum()) for m in meses]})
    st.altair_chart(alt.Chart(cal).mark_bar(color=VERDE).encode(
        x=alt.X("Mes:N", sort=alt.SortField("Orden"), title=None),
        y=alt.Y("Equipos:Q", title="Equipos con mantención programada"),
        tooltip=["Mes", "Equipos"]), width="stretch")
    sin_fecha = int((vista["Estado mantención"] == "Sin fecha").sum())
    st.caption(f"{sin_fecha} equipos no tienen fecha de mantención registrada.")

# ---------- establecimientos ----------
with tab_est:
    resumen = vista.groupby(["Centro", "Estado"]).size().reset_index(name="Equipos")
    st.altair_chart(alt.Chart(resumen).mark_bar().encode(
        y=alt.Y("Centro:N", sort="-x", title=None),
        x=alt.X("Equipos:Q", title="Cantidad de equipos"),
        color=alt.Color("Estado:N", scale=alt.Scale(domain=list(COLORES_ESTADO), range=list(COLORES_ESTADO.values()))),
        tooltip=["Centro", "Estado", "Equipos"]), width="stretch")
    tabla = vista.groupby("Centro").agg(
        Equipos=("ID", "count"),
        Regulares_o_malos=("Estado", lambda s: s.isin(["Regular", "Malo"]).sum()),
        Mantención_vencida=("Estado mantención", lambda s: (s == "Vencida").sum()),
        Vida_útil_cumplida=("Estado vida útil", lambda s: (s == "Cumplida").sum()),
    ).sort_values("Equipos", ascending=False)
    tabla.columns = ["Equipos", "Regulares o malos", "Mantención vencida", "Vida útil cumplida"]
    st.dataframe(tabla, width="stretch")

# ---------- vida útil ----------
with tab_vida:
    c1, c2 = st.columns(2)
    por_anio = vista.dropna(subset=["Año instalación"]).groupby("Año instalación").size().reset_index(name="Equipos")
    por_anio["Vida útil"] = (HOY.year - por_anio["Año instalación"]).apply(lambda a: "Cumplida (≥ 8 años)" if a >= 8 else "Vigente")
    c1.subheader("Equipos por año de instalación")
    c1.altair_chart(alt.Chart(por_anio).mark_bar().encode(
        x=alt.X("Año instalación:O", title=None),
        y=alt.Y("Equipos:Q"),
        color=alt.Color("Vida útil:N", scale=alt.Scale(domain=["Vigente", "Cumplida (≥ 8 años)"], range=[VERDE, ROJO])),
        tooltip=["Año instalación", "Equipos"]), width="stretch")
    c1.caption("Vida útil usada: 8 años para equipos médicos y dentales (criterio del informe contable), "
               "10 años para ecógrafos y mamógrafos. Se cambia en la columna \"Vida útil (años)\" del Excel.")
    rep = vista[(vista["Estado vida útil"] == "Cumplida") | (vista["Estado"] == "Malo")].sort_values("Año instalación")
    c2.subheader(f"Prioridad de reposición ({len(rep)})")
    c2.caption("Vida útil cumplida o estado malo, ordenados por antigüedad.")
    c2.dataframe(rep[["Equipo", "Ubicación", "N° inventario", "Año instalación", "Estado"]], hide_index=True,
                 width="stretch", column_config={"Año instalación": st.column_config.NumberColumn(format="%d")})
