"""
App Streamlit: Tabla de Resultados (Rex+) -> Archivo de carga Liquidaciones Detalle.

Ejecutar:
    pip install -r requirements.txt
    streamlit run app.py
"""
import io
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation
import pandas as pd
import streamlit as st

from validacion import validar_archivos

# ─────────────────────────── Lógica de transformación ───────────────────────────

CONCEPTOS_EXCLUIDOS = {"variables_empleado"}

# Conceptos que NO se pueden cargar: el usuario debe crear un concepto nuevo y reemplazarlos
CONCEPTOS_NO_PERMITIDOS = [
    "recargoMi", "remvarMi", "tratoMi", "bonsupMi", "benefMi", "otremMi", "pagosindMi",
    "sobresueldoMi", "comisionMi", "AguinaldoMi", "BonoMi", "participacionMi", "becaMi",
    "otingrMi", "viaticoMi", "gastoMi", "salaCMi", "indemMMi", "indemNMi", "indvolMi",
    "indcontMi", "asigPerdCajaMi", "AsigDesgHerrMi", "AsigTeletrabajoMi", "TraslacionMi",
    "alojamientoTrabajoMi", "imptoindMi", "cuotavivMi", "credMi", "otrdescMi", "CuotaSindMi",
    "otrosDesctoMi", "AnticipoPrestamoMi",
]


def detectar_no_permitidos(df: pd.DataFrame) -> pd.Series:
    """Cantidad de filas por cada concepto no permitido presente en la entrada."""
    sub = df[df["concepto"].isin(CONCEPTOS_NO_PERMITIDOS)]
    return sub["concepto"].value_counts().reindex(
        [c for c in CONCEPTOS_NO_PERMITIDOS if c in set(sub["concepto"])])


def aplicar_reemplazos(df: pd.DataFrame, reemplazos: dict) -> pd.DataFrame:
    """Reemplaza el Id de concepto según {concepto_no_permitido: concepto_nuevo}."""
    if not reemplazos:
        return df
    df = df.copy()
    df["concepto"] = df["concepto"].replace(reemplazos)
    return df

COLUMNAS_ENTERAS = [
    "Número de contrato", "Monto del concepto", "Afecto", "Días de licencias",
    "Días trabajados", "Total de rebajas por LLSS", "Rentas no gravadas",
    "Rebaja por zona extrema", "Días de vacaciones", "Monto Init", "Fase",
    "Parcial 7", "Parcial 8",
]

COLUMNAS_SALIDA = [
    "Fecha de proceso", "Id empleado", "Número de contrato", "Id del concepto",
    "Monto del concepto", "Afecto", "Id de institución", "Cotización de jubilación",
    "Días de licencias", "Días trabajados", "Fecha de aplicación", "Empresa",
    "Total de rebajas por LLSS", "Rentas no gravadas", "Rebaja por zona extrema",
    "Jornada", "Días de vacaciones", "Monto Init", "Fase", "Parcial 7", "Parcial 8",
]

COLUMNAS_REQUERIDAS = [
    "fechaProc", "empleado", "contrato", "concepto", "monto", "baseCalc",
    "institucion", "parcial1", "parcial2", "parcial3", "parcial4", "parcial5",
    "parcial7", "parcial8", "fechaAplic", "empresa", "montoInit", "fase_id", "datoAdic",
]


def leer_tabla_resultados(contenido: bytes) -> pd.DataFrame:
    """Lee el Excel ubicando la fila de encabezados (la que contiene 'concepto')."""
    crudo = pd.read_excel(io.BytesIO(contenido), header=None)
    filas = crudo.index[crudo.apply(
        lambda r: r.astype(str).str.strip().eq("concepto").any(), axis=1)]
    if len(filas) == 0:
        raise ValueError("No se encontró la fila de encabezados (columna 'concepto').")
    df = pd.read_excel(io.BytesIO(contenido), header=filas[0])
    df.columns = [str(c).strip() for c in df.columns]
    faltantes = [c for c in COLUMNAS_REQUERIDAS if c not in df.columns]
    if faltantes:
        raise ValueError(f"Faltan columnas en la Tabla de Resultados: {', '.join(faltantes)}")
    for c in df.select_dtypes(include=["object", "string"]).columns:
        df[c] = df[c].apply(lambda v: v.strip() if isinstance(v, str) else v)
        df[c] = df[c].replace("", None)
    df = df[df["concepto"].notna()]
    return df


def num(v, default=0):
    """Valor entero sin decimales (redondeo al entero más cercano, .5 hacia arriba)."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return default
    try:
        return int(Decimal(str(v)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    except (InvalidOperation, ValueError):
        return v


def tasa(v):
    """Vacío si no hay dato o es 0; decimales con coma (1.78 -> '1,78')."""
    if v is None or (isinstance(v, float) and pd.isna(v)) or v == 0:
        return None
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, float):
        return f"{v:g}".replace(".", ",")
    return v


def clave_contrato(empleado, contrato) -> str:
    """Clave normalizada empleado|contrato para la jornada ingresada a mano."""
    c = "" if contrato is None or pd.isna(contrato) else int(contrato)
    return f"{str(empleado).strip().upper()}|{c}"


def dias_trabajados_por_contrato(df: pd.DataFrame) -> dict:
    """Días trabajados = parcial4 de sueldoBase (respaldo: totalesEmpl)."""
    out = {}
    for concepto in ("totalesEmpl", "sueldoBase"):  # sueldoBase sobrescribe
        for _, r in df[df["concepto"] == concepto].iterrows():
            out[(r["empleado"], r["contrato"], r["fechaProc"])] = num(r["parcial4"])
    return out


def jornada_por_contrato(df: pd.DataFrame) -> dict:
    """Jornada (C/P) desde datoAdic del concepto impuesto, por (empleado, contrato, fechaProc)."""
    out = {}
    imp = df[df["concepto"] == "impuesto"]
    for e, c, f, j in zip(imp["empleado"], imp["contrato"], imp["fechaProc"], imp["datoAdic"]):
        j = str(j).strip().upper() if isinstance(j, str) else None
        if j in ("C", "P"):
            out[(e, c, f)] = j
    return out


def transformar(df: pd.DataFrame) -> pd.DataFrame:
    df = df[~df["concepto"].isin(CONCEPTOS_EXCLUIDOS)].copy()
    dias_trab = dias_trabajados_por_contrato(df)
    jornadas = jornada_por_contrato(df)
    filas = []
    for _, r in df.iterrows():
        clave = (r["empleado"], r["contrato"], r["fechaProc"])
        es_impuesto = r["concepto"] == "impuesto"
        filas.append({
            "Fecha de proceso": r["fechaProc"],
            "Id empleado": r["empleado"],
            "Número de contrato": num(r["contrato"], None),
            "Id del concepto": r["concepto"],
            "Monto del concepto": num(r["monto"]),
            "Afecto": num(r["baseCalc"]),
            "Id de institución": r["institucion"] if not pd.isna(r["institucion"]) else None,
            "Cotización de jubilación": tasa(r["parcial1"]),
            "Días de licencias": num(r["parcial5"]),
            "Días trabajados": dias_trab.get(clave, 0),
            "Fecha de aplicación": r["fechaAplic"],
            "Empresa": r["empresa"],
            "Total de rebajas por LLSS": num(r["parcial2"]) if es_impuesto else 0,
            "Rentas no gravadas": num(r["parcial3"]) if es_impuesto else 0,
            "Rebaja por zona extrema": 0,
            # Jornada: datoAdic del concepto impuesto del mismo empleado/contrato/período
            "Jornada": jornadas.get(clave),
            "Días de vacaciones": 0,
            "Monto Init": num(r["montoInit"]),
            "Fase": num(r["fase_id"], 1),
            "Parcial 7": num(r["parcial7"]),
            "Parcial 8": num(r["parcial8"]),
        })
    out = pd.DataFrame(filas, columns=COLUMNAS_SALIDA)
    # Todas las columnas numéricas como enteros (sin decimales), salvo Cotización de jubilación
    for c in COLUMNAS_ENTERAS:
        out[c] = pd.to_numeric(out[c], errors="coerce").round().astype("Int64")
    return out


def a_excel(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="Liquidaciones", index=False)
        ws = w.sheets["Liquidaciones"]
        for j, c in enumerate(COLUMNAS_SALIDA, start=1):
            if c in COLUMNAS_ENTERAS:
                for fila in range(2, ws.max_row + 1):
                    ws.cell(row=fila, column=j).number_format = "0"
    return buf.getvalue()


# ─────────────────────────────────── Interfaz ───────────────────────────────────

st.set_page_config(page_title="Tabla de Resultados → Liq. Detalle", page_icon="📄", layout="wide")
st.markdown("""
<style>
.stApp { background-color: #F0F4FA; }
h1, h2, h3 { color: #1565C0; }
.stDownloadButton button, .stButton button {
    background-color: #1565C0; color: white; border: none; border-radius: 6px;
}
.stDownloadButton button:hover, .stButton button:hover { background-color: #0D47A1; color: white; }
</style>
""", unsafe_allow_html=True)

st.title("Tabla de Resultados → Liquidaciones Detalle")
st.caption("Carga una o más Tablas de Resultados de Rex+ (de una misma empresa) y descarga el archivo de carga de liquidaciones. La Jornada se toma de datoAdic del concepto impuesto.")

archivos = st.file_uploader("Tablas de Resultados (.xlsx) — puedes subir varias",
                            type=["xlsx", "xls"], accept_multiple_files=True)

if archivos:
    # ── Validación de carga múltiple (misma empresa, sin períodos repetidos) ──
    entrada, errores = validar_archivos(archivos, leer_tabla_resultados)
    if errores:
        for e in errores:
            st.error(e)
        st.error("No se procesó ningún archivo. Corrige la carga y vuelve a intentarlo.")
        st.stop()
    st.success(f"{len(archivos)} archivo(s) validados — empresa {entrada['empresa'].iloc[0]}.")

    # ── Validación de conceptos no permitidos ──
    id_archivo = "|".join(sorted(f"{a.name}-{a.size}" for a in archivos))
    if st.session_state.get("archivo_actual") != id_archivo:
        st.session_state["archivo_actual"] = id_archivo
        st.session_state["reemplazos"] = {}
    reemplazos = st.session_state["reemplazos"]

    if st.session_state.get("jornada_actual") != id_archivo:
        st.session_state["jornada_actual"] = id_archivo
        st.session_state["jornadas_manual"] = {}
    jornadas_manual = st.session_state["jornadas_manual"]

    no_permitidos = detectar_no_permitidos(entrada)
    pendientes = [c for c in no_permitidos.index if c not in reemplazos]

    if len(no_permitidos):
        st.subheader("Conceptos no permitidos")
        if pendientes:
            st.error(f"El archivo trae {len(no_permitidos)} concepto(s) que no se pueden cargar. "
                     "Crea un concepto nuevo en Rex+ para cada uno, escribe su ID y presiona "
                     "**Aplicar cambio**.")
        else:
            st.success("Todos los conceptos no permitidos fueron reemplazados.")

        h1c, h2c, h3c, h4c = st.columns([3, 1.3, 3, 1.6])
        h1c.markdown("**Concepto no permitido**")
        h2c.markdown("**Filas**")
        h3c.markdown("**ID del concepto nuevo**")
        for concepto, n in no_permitidos.items():
            c_1, c_2, c_3, c_4 = st.columns([3, 1.3, 3, 1.6])
            c_1.markdown(f"`{concepto}`")
            c_2.markdown(f"{n}")
            nuevo = c_3.text_input("ID nuevo", key=f"nuevo_{concepto}",
                                   value=reemplazos.get(concepto, ""),
                                   label_visibility="collapsed", placeholder="Ej: AguinaldoNuevo")
            if c_4.button("Aplicar cambio", key=f"aplicar_{concepto}"):
                nuevo = (nuevo or "").strip()
                if not nuevo:
                    c_3.error("Escribe el ID del concepto nuevo.")
                elif nuevo in CONCEPTOS_NO_PERMITIDOS:
                    c_3.error(f"'{nuevo}' también es un concepto no permitido.")
                else:
                    reemplazos[concepto] = nuevo
                    st.rerun()
            if concepto in reemplazos:
                c_4.markdown(f"✅ → `{reemplazos[concepto]}`")

    try:
        salida = transformar(aplicar_reemplazos(entrada, reemplazos))
    except Exception as e:
        st.error(f"No se pudo procesar el archivo: {e}")
        st.stop()

    # Contratos sin Jornada (antes de aplicar la jornada manual)
    sin_jornada = (salida[salida["Jornada"].isna()]
                 .drop_duplicates(["Id empleado", "Número de contrato"])
                 [["Id empleado", "Número de contrato"]].reset_index(drop=True))
    if jornadas_manual:
        manual = pd.Series([jornadas_manual.get(clave_contrato(e, c)) for e, c in
                            zip(salida["Id empleado"], salida["Número de contrato"])],
                           index=salida.index)
        salida["Jornada"] = salida["Jornada"].fillna(manual)

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Filas leídas", len(entrada))
    c2.metric("Filas generadas", len(salida))
    c3.metric("Empleados", salida["Id empleado"].nunique())
    c4.metric("Períodos", ", ".join(sorted(salida["Fecha de proceso"].astype(str).unique())))

    contratos = salida.drop_duplicates(["Id empleado", "Número de contrato"])
    j1, j2, j3 = st.columns(3)
    j1.metric("Contratos jornada C", int((contratos["Jornada"] == "C").sum()))
    j2.metric("Contratos jornada P", int((contratos["Jornada"] == "P").sum()))
    pendientes_jornada = int(contratos["Jornada"].isna().sum())
    j3.metric("Sin jornada", pendientes_jornada)
    if len(sin_jornada):
        if pendientes_jornada:
            st.warning("Estos empleados/contratos no traen Jornada (datoAdic del impuesto); "
                       "su Jornada queda en blanco. Ingrésala (C o P) y presiona "
                       "**Aplicar todos los cambios**:")
        else:
            st.success("Se ingresó la Jornada de todos los contratos que no la traían.")
        tabla = sin_jornada.copy()
        tabla["Jornada"] = [jornadas_manual.get(clave_contrato(e, c)) for e, c in
                            zip(tabla["Id empleado"], tabla["Número de contrato"])]
        editada = st.data_editor(
            tabla, hide_index=True, key="editor_jornada",
            disabled=["Id empleado", "Número de contrato"],
            column_config={"Jornada": st.column_config.SelectboxColumn(
                "Jornada", options=["C", "P"], help="C: más de 30 hrs, P: 30 hrs o menos")},
        )
        if st.button("Aplicar todos los cambios", key="aplicar_jornadas"):
            st.session_state["jornadas_manual"] = {
                clave_contrato(e, c): j
                for e, c, j in zip(editada["Id empleado"], editada["Número de contrato"], editada["Jornada"])
                if j in ("C", "P")
            }
            st.rerun()

    excluidas = len(entrada) - len(salida)
    if excluidas:
        st.info(f"Se excluyeron {excluidas} fila(s) de conceptos no cargables: "
                f"{', '.join(sorted(CONCEPTOS_EXCLUIDOS))}.")

    st.subheader("Vista previa")
    vista = salida.copy()
    vista["Cotización de jubilación"] = vista["Cotización de jubilación"].map(
        lambda v: "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v))
    st.dataframe(vista, width="stretch", hide_index=True)

    if pendientes:
        st.warning("La descarga está bloqueada hasta reemplazar todos los conceptos no permitidos: "
                   + ", ".join(pendientes))
    else:
        periodos = sorted(salida["Fecha de proceso"].astype(str).unique())
        periodo = periodos[0] if len(periodos) == 1 else f"{periodos[0]}_a_{periodos[-1]}"
        st.download_button(
            "⬇️ Descargar archivo de carga",
            data=a_excel(salida),
            file_name=f"liq_detalle_{periodo}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
