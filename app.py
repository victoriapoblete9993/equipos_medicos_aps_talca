"""
Plataforma de equipos médicos de la APS de Talca
Inventario, estado, mantenciones y vida útil de los equipos de los 8 CESFAM
y sus centros asociados.

Ejecutar en el computador:   py -m streamlit run app.py

Datos:
- Publicada en Streamlit Cloud: el Excel se lee y se guarda en un repositorio PRIVADO
  de GitHub, usando los "Secrets" de la aplicación (CLAVE_ACCESO, GITHUB_TOKEN,
  REPO_DATOS, ARCHIVO_DATOS).
- En el computador (sin Secrets): usa el archivo equipos_aps_talca.xlsx de esta carpeta.
"""
import base64
import hmac
import io
from datetime import date, datetime
from pathlib import Path

import altair as alt
import pandas as pd
import requests
import streamlit as st

st.set_page_config(page_title="Equipos médicos APS Talca", page_icon="🩺", layout="wide")

HOY = date.today()
MES_ACTUAL = f"{HOY.year}-{HOY.month:02d}"
VERDE, AMARILLO, ROJO, GRIS = "#00a86b", "#e0a800", "#d6336c", "#b9c4bf"
COLORES_ESTADO = {"Bueno": VERDE, "Regular": AMARILLO, "Malo": ROJO, "Sin dato": GRIS}
MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
CENTROS = ["CESFAM Magisterio", "CESFAM La Florida", "CESFAM Astaburuaga", "CESFAM Las Américas",
           "CESFAM Julio Contardo", "CESFAM Carlos Trupp", "CESFAM Faustino González", "CESFAM Bicentenario",
           "CECOSF Brilla el Sol", "CECOSF Nuevo Horizonte", "Posta Rural Mercedes", "UAPO", "UAPORRINO",
           "Dental móvil y módulos", "Otro"]
COLS_EQUIPOS = ["ID", "Centro", "Ubicación", "Equipo", "Marca", "Modelo", "N° serie", "N° inventario",
                "Año instalación", "Propiedad", "Estado", "Operativo", "Requiere mantención",
                "Frecuencia mantención (meses)", "Última mantención", "Próxima mantención",
                "Mantención al día (catastro)", "Vida útil (años)", "Plan de mantención (texto original)",
                "Observaciones"]
COLS_MANT = ["Fecha", "N° inventario", "ID equipo", "Tipo", "Empresa o responsable", "Estado después", "Detalle"]
ARCHIVO_LOCAL = Path(__file__).parent / "equipos_aps_talca.xlsx"


# ---------- configuración (Secrets) ----------
def secreto(nombre, defecto=""):
    try:
        return st.secrets.get(nombre, defecto)
    except Exception:  # no hay archivo de secretos (uso en el computador)
        return defecto


CLAVE = secreto("CLAVE_ACCESO")
TOKEN = secreto("GITHUB_TOKEN")
REPO = secreto("REPO_DATOS")
RUTA = secreto("ARCHIVO_DATOS", "equipos_aps_talca.xlsx")
MODO_GITHUB = bool(TOKEN and REPO)


# ---------- acceso con clave ----------
def pedir_clave():
    if not CLAVE or st.session_state.get("autorizado"):
        return
    st.title("Equipos médicos de la APS de Talca")
    st.write("Esta plataforma es de acceso restringido. Ingresa la clave para continuar.")
    with st.form("acceso"):
        clave = st.text_input("Clave de acceso", type="password")
        entrar = st.form_submit_button("Entrar")
    if entrar:
        if hmac.compare_digest(clave.encode(), str(CLAVE).encode()):
            st.session_state["autorizado"] = True
            st.rerun()
        st.error("Clave incorrecta.")
    st.stop()


pedir_clave()


# ---------- lectura y guardado del Excel ----------
def _cabeceras():
    return {"Authorization": f"Bearer {TOKEN}", "Accept": "application/vnd.github+json",
            "X-GitHub-Api-Version": "2022-11-28"}


def _url():
    return f"https://api.github.com/repos/{REPO}/contents/{RUTA}"


@st.cache_data(ttl=60, show_spinner="Cargando datos…")
def leer_excel():
    """Devuelve (bytes del Excel, sha). sha es None en modo local."""
    if MODO_GITHUB:
        r = requests.get(_url(), headers=_cabeceras(), timeout=30)
        if r.status_code != 200:
            raise RuntimeError(f"No se pudo leer el Excel desde GitHub (código {r.status_code}). "
                               "Revisa GITHUB_TOKEN, REPO_DATOS y ARCHIVO_DATOS en los Secrets.")
        info = r.json()
        if info.get("content"):
            contenido = base64.b64decode(info["content"])
        else:  # archivos grandes: descargar el contenido aparte
            r2 = requests.get(_url(), headers={**_cabeceras(), "Accept": "application/vnd.github.raw"}, timeout=60)
            contenido = r2.content
        return contenido, info["sha"]
    return ARCHIVO_LOCAL.read_bytes(), None


def a_tablas(contenido):
    eq = pd.read_excel(io.BytesIO(contenido), sheet_name="Equipos", dtype=str).fillna("")
    for c in COLS_EQUIPOS:
        if c not in eq.columns:
            eq[c] = ""
    eq = eq[COLS_EQUIPOS]
    try:
        mant = pd.read_excel(io.BytesIO(contenido), sheet_name="Mantenciones", dtype=str).fillna("")
    except ValueError:
        mant = pd.DataFrame(columns=COLS_MANT)
    for c in COLS_MANT:
        if c not in mant.columns:
            mant[c] = ""
    return eq, mant[COLS_MANT]


def guardar(eq, mant, mensaje):
    """Escribe el Excel completo (local o en GitHub). Devuelve True si se guardó."""
    eq = eq[COLS_EQUIPOS].copy()
    for c in ["Año instalación", "Vida útil (años)", "Frecuencia mantención (meses)"]:
        eq[c] = pd.to_numeric(eq[c], errors="coerce")
    salida = io.BytesIO()
    with pd.ExcelWriter(salida, engine="openpyxl") as w:
        eq.to_excel(w, sheet_name="Equipos", index=False)
        mant[COLS_MANT].to_excel(w, sheet_name="Mantenciones", index=False)
    datos = salida.getvalue()
    if MODO_GITHUB:
        _, sha = leer_excel()
        cuerpo = {"message": mensaje, "content": base64.b64encode(datos).decode(), "sha": sha}
        r = requests.put(_url(), headers=_cabeceras(), json=cuerpo, timeout=60)
        if r.status_code == 409:
            st.error("Otra persona guardó cambios al mismo tiempo. Recarga la página e inténtalo de nuevo.")
            leer_excel.clear()
            return False
        if r.status_code not in (200, 201):
            st.error(f"No se pudo guardar en GitHub (código {r.status_code}). "
                     "Revisa que el token tenga permiso de escritura (Contents: Read and write).")
            return False
    else:
        ARCHIVO_LOCAL.write_bytes(datos)
    leer_excel.clear()
    return True


# ---------- cálculos ----------
def sumar_meses(ym, n):
    y, m = map(int, ym.split("-"))
    m += n
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    return f"{y}-{m:02d}"


def mes_legible(ym):
    return f"{MESES[int(ym[5:7]) - 1]} {ym[:4]}" if ym and len(ym) >= 7 else ""


LIMITE_PROXIMA = sumar_meses(MES_ACTUAL, 2)


def estado_mantencion(f):
    if f["Requiere mantención"] == "No":
        return "No requiere"
    prox = f["Próxima mantención"]
    if prox:
        if prox < MES_ACTUAL:
            return "Vencida"
        return "Próxima" if prox <= LIMITE_PROXIMA else "Al día"
    if f["Mantención al día (catastro)"] == "No":
        return "Vencida"
    return "Sin fecha"


def estado_vida(resto):
    if pd.isna(resto):
        return "Sin año"
    if resto <= 0:
        return "Cumplida"
    return "Se cumple en ≤ 2 años" if resto <= 2 else "Vigente"


def calcular(eq):
    eq = eq.copy()
    eq["Estado"] = eq["Estado"].replace("", "Sin dato")
    anio = pd.to_numeric(eq["Año instalación"], errors="coerce")
    vida = pd.to_numeric(eq["Vida útil (años)"], errors="coerce").fillna(8)
    eq["Año"] = anio
    eq["Vida útil restante (años)"] = vida - (HOY.year - anio)
    eq["Estado mantención"] = eq.apply(estado_mantencion, axis=1)
    eq["Estado vida útil"] = eq["Vida útil restante (años)"].apply(estado_vida)
    return eq


def nuevo_id(eq):
    nums = pd.to_numeric(eq["ID"].str.extract(r"(\d+)")[0], errors="coerce").dropna()
    return f"eq{int(nums.max() if len(nums) else 0) + 1:04d}"


def entero(v):
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return None


# ---------- carga ----------
try:
    contenido, _ = leer_excel()
except Exception as e:
    st.error(str(e) if isinstance(e, RuntimeError) else
             f"No se encontró el archivo de datos ({ARCHIVO_LOCAL.name}). Debe estar junto a app.py.")
    st.stop()
equipos_base, mantenciones = a_tablas(contenido)
equipos = calcular(equipos_base)

if msg := st.session_state.pop("aviso", None):
    st.success(msg)

# ---------- encabezado e indicadores ----------
st.title("Equipos médicos de la APS de Talca")
st.caption("Inventario, estado, mantenciones y vida útil de los equipos de los 8 CESFAM de la comuna "
           "y sus centros asociados (SAR, SAPU, CECOSF, UAPO, posta rural y clínicas dentales móviles). "
           f"Datos calculados al {HOY.strftime('%d-%m-%Y')}.")

fila1, fila2 = st.columns(3), st.columns(3)
fila1[0].metric("Equipos registrados", len(equipos))
fila1[1].metric("En buen estado", int((equipos["Estado"] == "Bueno").sum()))
fila1[2].metric("Regulares o malos", int(equipos["Estado"].isin(["Regular", "Malo"]).sum()))
fila2[0].metric("Mantención vencida", int((equipos["Estado mantención"] == "Vencida").sum()))
fila2[1].metric("Mantención en 60 días", int((equipos["Estado mantención"] == "Próxima").sum()))
fila2[2].metric("Vida útil cumplida", int((equipos["Estado vida útil"] == "Cumplida").sum()))

# ---------- filtros ----------
with st.sidebar:
    st.header("Filtros")
    texto = st.text_input("Buscar", placeholder="Equipo, marca, modelo, serie o inventario")
    f_centro = st.multiselect("Centro", sorted(equipos["Centro"].unique()))
    f_tipo = st.multiselect("Tipo de equipo", sorted(equipos["Equipo"].unique()))
    f_estado = st.multiselect("Estado", ["Bueno", "Regular", "Malo", "Sin dato"])
    f_mant = st.multiselect("Mantención", ["Vencida", "Próxima", "Al día", "Sin fecha", "No requiere"])
    f_vida = st.multiselect("Vida útil", ["Cumplida", "Se cumple en ≤ 2 años", "Vigente", "Sin año"])
    if CLAVE and st.button("Cerrar sesión"):
        st.session_state["autorizado"] = False
        st.rerun()

vista = equipos
if texto:
    cols = ["Equipo", "Marca", "Modelo", "N° serie", "N° inventario", "Ubicación"]
    vista = vista[vista[cols].apply(lambda c: c.str.contains(texto, case=False, regex=False)).any(axis=1)]
for col, sel in [("Centro", f_centro), ("Equipo", f_tipo), ("Estado", f_estado),
                 ("Estado mantención", f_mant), ("Estado vida útil", f_vida)]:
    if sel:
        vista = vista[vista[col].isin(sel)]

etiquetas = dict(zip(equipos["ID"], equipos["Equipo"] + " · " + equipos["Ubicación"] + " · " + equipos["N° inventario"]))

tab_inv, tab_mant, tab_est, tab_vida, tab_edit = st.tabs(
    ["Inventario", "Mantenciones", "Establecimientos", "Vida útil", "Agregar o editar"])

# ---------- inventario ----------
with tab_inv:
    st.write(f"**{len(vista)}** de {len(equipos)} equipos")
    columnas = ["Equipo", "Marca", "Modelo", "Ubicación", "Centro", "N° inventario", "N° serie", "Año",
                "Estado", "Operativo", "Estado mantención", "Próxima mantención", "Vida útil restante (años)",
                "Observaciones"]
    st.dataframe(vista[columnas], hide_index=True, width="stretch",
                 column_config={"Año": st.column_config.NumberColumn(format="%d"),
                                "Vida útil restante (años)": st.column_config.NumberColumn(format="%d")})
    st.download_button("Descargar esta lista (CSV)", vista[columnas].to_csv(index=False, sep=";").encode("utf-8-sig"),
                       file_name=f"equipos_aps_talca_{MES_ACTUAL}.csv", mime="text/csv")

    st.subheader("Ficha del equipo")
    if len(vista):
        elegido = st.selectbox("Elige un equipo", vista["ID"].tolist(), format_func=lambda i: etiquetas.get(i, i))
        e = equipos.set_index("ID").loc[elegido]
        c1, c2, c3 = st.columns(3)
        anio = "—" if pd.isna(e["Año"]) else int(e["Año"])
        resto = "—" if pd.isna(e["Vida útil restante (años)"]) else int(e["Vida útil restante (años)"])
        c1.markdown(f"**Equipo:** {e['Equipo']}  \n**Marca:** {e['Marca'] or '—'}  \n**Modelo:** {e['Modelo'] or '—'}  \n"
                    f"**N° serie:** {e['N° serie'] or '—'}  \n**N° inventario:** {e['N° inventario'] or '—'}")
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
            st.caption("Sin mantenciones registradas. Puedes registrarlas en la pestaña «Agregar o editar».")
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
    c2.dataframe(prox[["Equipo", "Ubicación", "N° inventario", "Próxima mantención"]], hide_index=True, width="stretch")

    st.subheader("Calendario de los próximos 12 meses")
    meses = [sumar_meses(MES_ACTUAL, i) for i in range(12)]
    cal = pd.DataFrame({"Mes": [mes_legible(m) for m in meses], "Orden": range(12),
                        "Equipos": [int((vista["Próxima mantención"] == m).sum()) for m in meses]})
    st.altair_chart(alt.Chart(cal).mark_bar(color=VERDE).encode(
        x=alt.X("Mes:N", sort=alt.SortField("Orden"), title=None),
        y=alt.Y("Equipos:Q", title="Equipos con mantención programada"),
        tooltip=["Mes", "Equipos"]), width="stretch")
    st.caption(f"{int((vista['Estado mantención'] == 'Sin fecha').sum())} equipos no tienen fecha de mantención registrada.")

    st.subheader("Últimas mantenciones registradas")
    if len(mantenciones):
        ult = mantenciones.sort_values("Fecha", ascending=False).head(20).copy()
        ult.insert(1, "Equipo", ult["ID equipo"].map(etiquetas).fillna("Equipo eliminado"))
        st.dataframe(ult, hide_index=True, width="stretch")
    else:
        st.caption("Aún no hay mantenciones registradas.")

# ---------- establecimientos ----------
with tab_est:
    resumen = vista.groupby(["Centro", "Estado"]).size().reset_index(name="Equipos")
    st.altair_chart(alt.Chart(resumen).mark_bar().encode(
        y=alt.Y("Centro:N", sort="-x", title=None),
        x=alt.X("Equipos:Q", title="Cantidad de equipos"),
        color=alt.Color("Estado:N", scale=alt.Scale(domain=list(COLORES_ESTADO), range=list(COLORES_ESTADO.values()))),
        tooltip=["Centro", "Estado", "Equipos"]), width="stretch")
    tabla = vista.groupby("Centro").agg(
        a=("ID", "count"),
        b=("Estado", lambda s: s.isin(["Regular", "Malo"]).sum()),
        c=("Estado mantención", lambda s: (s == "Vencida").sum()),
        d=("Estado vida útil", lambda s: (s == "Cumplida").sum()),
    ).sort_values("a", ascending=False)
    tabla.columns = ["Equipos", "Regulares o malos", "Mantención vencida", "Vida útil cumplida"]
    st.dataframe(tabla, width="stretch")

# ---------- vida útil ----------
with tab_vida:
    c1, c2 = st.columns(2)
    por_anio = vista.dropna(subset=["Año"]).groupby("Año").size().reset_index(name="Equipos")
    por_anio["Vida útil"] = (HOY.year - por_anio["Año"]).apply(lambda a: "Cumplida (≥ 8 años)" if a >= 8 else "Vigente")
    c1.subheader("Equipos por año de instalación")
    c1.altair_chart(alt.Chart(por_anio).mark_bar().encode(
        x=alt.X("Año:O", title=None), y=alt.Y("Equipos:Q"),
        color=alt.Color("Vida útil:N", scale=alt.Scale(domain=["Vigente", "Cumplida (≥ 8 años)"], range=[VERDE, ROJO])),
        tooltip=["Año", "Equipos"]), width="stretch")
    c1.caption("Vida útil usada: 8 años para equipos médicos y dentales (criterio del informe contable), "
               "10 años para ecógrafos y mamógrafos. Se puede cambiar al editar cada equipo.")
    rep = vista[(vista["Estado vida útil"] == "Cumplida") | (vista["Estado"] == "Malo")].sort_values("Año")
    c2.subheader(f"Prioridad de reposición ({len(rep)})")
    c2.caption("Vida útil cumplida o estado malo, ordenados por antigüedad.")
    c2.dataframe(rep[["Equipo", "Ubicación", "N° inventario", "Año", "Estado"]], hide_index=True, width="stretch",
                 column_config={"Año": st.column_config.NumberColumn(format="%d")})

# ---------- agregar o editar ----------
with tab_edit:
    accion = st.radio("¿Qué quieres hacer?", ["Agregar equipo nuevo", "Editar un equipo", "Registrar mantención"],
                      horizontal=True)

    def formulario_equipo(base, clave):
        """Muestra el formulario de equipo y devuelve (datos, enviado)."""
        def idx(lista, valor):
            return lista.index(valor) if valor in lista else 0
        with st.form(clave):
            c1, c2 = st.columns(2)
            centro = c1.selectbox("Centro *", CENTROS, index=idx(CENTROS, base.get("Centro", "")))
            ubic = c2.text_input("Ubicación / punto *", base.get("Ubicación", ""),
                                 help="Ejemplo: CESFAM Magisterio, SAR Las Américas, Box Urgencia UAPO")
            nombre = c1.text_input("Equipo *", base.get("Equipo", ""), help="Ejemplo: Electrocardiógrafo")
            marca = c2.text_input("Marca", base.get("Marca", ""))
            modelo = c1.text_input("Modelo", base.get("Modelo", ""))
            serie = c2.text_input("N° de serie", base.get("N° serie", ""))
            inv = c1.text_input("N° de inventario", base.get("N° inventario", ""))
            anio = c2.number_input("Año de instalación (0 si no se sabe)", 0, HOY.year + 1,
                                   entero(base.get("Año instalación")) or 0)
            props = ["Propio", "Arriendo", "Comodato", "LAM", ""]
            prop = c1.selectbox("Propiedad", props, index=idx(props, base.get("Propiedad", "Propio")))
            estados = ["Bueno", "Regular", "Malo", "Sin dato"]
            estado = c2.selectbox("Estado", estados, index=idx(estados, base.get("Estado", "Bueno")))
            opers = ["Sí", "No", ""]
            oper = c1.selectbox("Operativo", opers, index=idx(opers, base.get("Operativo", "Sí")))
            vida = c2.number_input("Vida útil (años)", 1, 40, entero(base.get("Vida útil (años)")) or 8)
            req = c1.selectbox("¿Requiere mantención?", ["Sí", "No"], index=idx(["Sí", "No"], base.get("Requiere mantención", "Sí")))
            frec = c2.number_input("Frecuencia de mantención (meses)", 1, 60, entero(base.get("Frecuencia mantención (meses)")) or 12)
            ult = c1.text_input("Última mantención (AAAA-MM)", base.get("Última mantención", ""), placeholder="2026-07")
            prox = c2.text_input("Próxima mantención (AAAA-MM)", base.get("Próxima mantención", ""),
                                 placeholder="Se calcula sola si la dejas vacía")
            obs = st.text_area("Observaciones", base.get("Observaciones", ""))
            enviado = st.form_submit_button("Guardar", type="primary")
        datos = {**base, "Centro": centro, "Ubicación": ubic.strip(), "Equipo": nombre.strip(), "Marca": marca.strip(),
                 "Modelo": modelo.strip(), "N° serie": serie.strip(), "N° inventario": inv.strip(),
                 "Año instalación": anio or "", "Propiedad": prop, "Estado": estado, "Operativo": oper,
                 "Vida útil (años)": vida, "Requiere mantención": req, "Frecuencia mantención (meses)": frec,
                 "Última mantención": ult.strip(), "Próxima mantención": prox.strip(), "Observaciones": obs.strip()}
        return datos, enviado

    def validar(d):
        errores = []
        if not d["Equipo"] or not d["Ubicación"]:
            errores.append("Completa los campos obligatorios (*): Equipo y Ubicación.")
        for campo in ["Última mantención", "Próxima mantención"]:
            v = d[campo]
            if v and not (len(v) == 7 and v[4] == "-" and v[:4].isdigit() and v[5:].isdigit() and 1 <= int(v[5:]) <= 12):
                errores.append(f"«{campo}» debe tener el formato AAAA-MM, por ejemplo 2026-07.")
        return errores

    def completar_fechas(d):
        if d["Requiere mantención"] == "Sí" and d["Última mantención"] and not d["Próxima mantención"]:
            d["Próxima mantención"] = sumar_meses(d["Última mantención"], int(d["Frecuencia mantención (meses)"]))
        if d["Próxima mantención"]:
            d["Mantención al día (catastro)"] = "Sí" if d["Próxima mantención"] >= MES_ACTUAL else "No"
        return d

    if accion == "Agregar equipo nuevo":
        datos, enviado = formulario_equipo({}, "nuevo")
        if enviado:
            errores = validar(datos)
            if errores:
                for err in errores:
                    st.error(err)
            else:
                datos = completar_fechas(datos)
                datos["ID"] = nuevo_id(equipos_base)
                datos.setdefault("Plan de mantención (texto original)", "")
                datos.setdefault("Mantención al día (catastro)", "")
                fila = pd.DataFrame([{c: str(datos.get(c, "") or "") for c in COLS_EQUIPOS}])
                if guardar(pd.concat([equipos_base, fila], ignore_index=True), mantenciones,
                           f"Agregar equipo {datos['ID']}: {datos['Equipo']} ({datos['Ubicación']})"):
                    st.session_state["aviso"] = f"Equipo agregado: {datos['Equipo']} en {datos['Ubicación']}."
                    st.rerun()

    elif accion == "Editar un equipo":
        elegido = st.selectbox("Equipo a editar", equipos_base["ID"].tolist(), format_func=lambda i: etiquetas.get(i, i))
        base = equipos_base.set_index("ID").loc[elegido].to_dict()
        base["ID"] = elegido
        datos, enviado = formulario_equipo(base, f"editar_{elegido}")
        if enviado:
            errores = validar(datos)
            if errores:
                for err in errores:
                    st.error(err)
            else:
                datos = completar_fechas(datos)
                nuevo = equipos_base.copy()
                pos = nuevo.index[nuevo["ID"] == elegido][0]
                for c in COLS_EQUIPOS:
                    nuevo.at[pos, c] = str(datos.get(c, "") or "")
                if guardar(nuevo, mantenciones, f"Editar equipo {elegido}: {datos['Equipo']}"):
                    st.session_state["aviso"] = f"Cambios guardados en {datos['Equipo']} ({datos['Ubicación']})."
                    st.rerun()
        with st.expander("Eliminar este equipo"):
            st.warning("Esto borra el equipo de la planilla. Si el equipo se dio de baja, también puedes "
                       "dejarlo con estado «Malo» y anotarlo en Observaciones.")
            seguro = st.checkbox("Sí, quiero eliminarlo")
            if st.button("Eliminar equipo", disabled=not seguro):
                if guardar(equipos_base[equipos_base["ID"] != elegido], mantenciones, f"Eliminar equipo {elegido}"):
                    st.session_state["aviso"] = "Equipo eliminado."
                    st.rerun()

    else:  # registrar mantención
        elegido = st.selectbox("Equipo", equipos_base["ID"].tolist(), format_func=lambda i: etiquetas.get(i, i))
        with st.form("mantencion"):
            c1, c2 = st.columns(2)
            fecha = c1.date_input("Fecha", HOY, format="DD/MM/YYYY")
            tipo = c2.selectbox("Tipo", ["Preventiva", "Correctiva", "Calibración", "Revisión técnica"])
            resp = c1.text_input("Empresa o responsable")
            est = c2.selectbox("Estado del equipo después", ["Bueno", "Regular", "Malo"])
            detalle = st.text_area("Detalle", placeholder="Qué se hizo, repuestos, N° de informe técnico…")
            enviado = st.form_submit_button("Registrar mantención", type="primary")
        if enviado:
            eq = equipos_base.copy()
            pos = eq.index[eq["ID"] == elegido][0]
            nueva = {"Fecha": fecha.isoformat(), "N° inventario": eq.at[pos, "N° inventario"], "ID equipo": elegido,
                     "Tipo": tipo, "Empresa o responsable": resp.strip(), "Estado después": est, "Detalle": detalle.strip()}
            eq.at[pos, "Estado"] = est
            eq.at[pos, "Operativo"] = "No" if est == "Malo" else "Sí"
            if tipo != "Correctiva":
                ym = fecha.strftime("%Y-%m")
                frec = entero(eq.at[pos, "Frecuencia mantención (meses)"]) or 12
                eq.at[pos, "Última mantención"] = ym
                eq.at[pos, "Próxima mantención"] = sumar_meses(ym, frec)
                eq.at[pos, "Mantención al día (catastro)"] = "Sí"
            mant = pd.concat([mantenciones, pd.DataFrame([nueva])], ignore_index=True)
            if guardar(eq, mant, f"Mantención {tipo.lower()} de {elegido} ({fecha.isoformat()})"):
                st.session_state["aviso"] = f"Mantención registrada para {etiquetas.get(elegido, elegido)}."
                st.rerun()

    st.caption(("Los cambios se guardan en el Excel del repositorio privado de GitHub y quedan registrados "
                "con fecha en su historial." if MODO_GITHUB else
                f"Modo local: los cambios se guardan en {ARCHIVO_LOCAL.name}, en la carpeta del programa.")
               + f" Última carga: {datetime.now().strftime('%H:%M')}.")
