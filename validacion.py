"""
Validación de carga múltiple de Tablas de Resultados (Rex+ "Consulta Resultado").

Reglas:
  1. Todos los archivos deben tener la misma estructura (mismas columnas, mismo orden).
  2. Todos los archivos deben ser de UNA sola empresa (columna `empresa`).
  3. Un mismo período (fechaProc + numeroProc) no puede venir en más de un archivo.
Si cualquier regla falla, se devuelven los errores y NO se procesa nada.
"""
import pandas as pd

COL_EMPRESA = "empresa"
COL_FECHA = "fechaProc"
COL_PROCESO = "numeroProc"
COLS_REQUERIDAS = {COL_EMPRESA, COL_FECHA, COL_PROCESO, "empleado", "contrato", "jerarquia", "monto"}


def leer_tabla_resultados(archivo) -> pd.DataFrame:
    """Lee la Tabla de Resultados detectando la fila de encabezados
    (la 1ª fila trae el título 'Consulta Resultado')."""
    if hasattr(archivo, "seek"):
        archivo.seek(0)
    crudo = pd.read_excel(archivo, header=None, dtype=str)
    fila_enc = None
    for i in range(min(10, len(crudo))):
        valores = set(crudo.iloc[i].dropna().astype(str).str.strip())
        if {COL_EMPRESA, COL_FECHA} <= valores:
            fila_enc = i
            break
    if fila_enc is None:
        raise ValueError("no se encontró la fila de encabezados (empresa / fechaProc)")
    df = crudo.iloc[fila_enc + 1:].copy()
    df.columns = crudo.iloc[fila_enc].astype(str).str.strip()
    df = df.dropna(how="all").reset_index(drop=True)
    for c in (COL_EMPRESA, COL_FECHA, COL_PROCESO):
        if c in df.columns:
            df[c] = df[c].astype(str).str.strip()
    return df


def validar_archivos(archivos):
    """Devuelve (tabla_unida, errores). Si hay errores, tabla_unida es None."""
    errores, dfs = [], []
    columnas_ref, archivo_ref = None, None
    empresa_por_archivo = {}
    periodos_por_archivo = {}

    for f in archivos:
        nombre = getattr(f, "name", str(f))
        try:
            df = leer_tabla_resultados(f)
        except Exception as e:
            errores.append(f"**{nombre}**: no se pudo leer ({e}).")
            continue

        faltan = COLS_REQUERIDAS - set(df.columns)
        if faltan:
            errores.append(f"**{nombre}**: faltan columnas {sorted(faltan)}.")
            continue

        if columnas_ref is None:
            columnas_ref, archivo_ref = list(df.columns), nombre
        elif list(df.columns) != columnas_ref:
            errores.append(f"**{nombre}**: la estructura no coincide con {archivo_ref}.")
            continue

        empresas = sorted(set(df[COL_EMPRESA].dropna()) - {"", "nan"})
        if len(empresas) != 1:
            errores.append(f"**{nombre}**: contiene {len(empresas)} empresas ({', '.join(empresas) or 'ninguna'}).")
            continue

        empresa_por_archivo[nombre] = empresas[0]
        periodos_por_archivo[nombre] = set(zip(df[COL_FECHA], df[COL_PROCESO]))
        df["archivo_origen"] = nombre
        dfs.append(df)

    # Regla 2: una sola empresa entre todos los archivos
    if len(set(empresa_por_archivo.values())) > 1:
        detalle = "\n".join(f"- {a}: empresa {e}" for a, e in empresa_por_archivo.items())
        errores.append("Los archivos corresponden a **empresas diferentes**:\n" + detalle)

    # Regla 3: un período no puede venir en dos archivos
    visto = {}
    repetidos = {}
    for nombre, periodos in periodos_por_archivo.items():
        for p in periodos:
            if p in visto:
                repetidos.setdefault(p, {visto[p]}).add(nombre)
            else:
                visto[p] = nombre
    if repetidos:
        detalle = "\n".join(
            f"- {fecha} (proceso {proc}): {', '.join(sorted(arch))}"
            for (fecha, proc), arch in sorted(repetidos.items())
        )
        errores.append("Hay **períodos repetidos** en más de un archivo:\n" + detalle)

    if errores:
        return None, errores
    return pd.concat(dfs, ignore_index=True), []


# ---------------------------------------------------------------- uso en Streamlit
# import streamlit as st
# from validacion import validar_archivos
#
# archivos = st.file_uploader("Sube una o más Tablas de Resultados",
#                             type=["xlsx"], accept_multiple_files=True)
# if archivos:
#     tabla, errores = validar_archivos(archivos)
#     if errores:
#         for e in errores:
#             st.error(e)
#         st.stop()                      # no se procesa nada
#     st.success(f"{len(archivos)} archivo(s) validados: empresa "
#                f"{tabla['empresa'].iat[0]}, períodos "
#                f"{', '.join(sorted(tabla['fechaProc'].unique()))}")
#     salida = generar_liq_detalle(tabla)   # lógica actual
