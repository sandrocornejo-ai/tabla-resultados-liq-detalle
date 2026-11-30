"""
Validación de carga múltiple de Tablas de Resultados (Rex+ "Consulta Resultado").

Reglas (si cualquiera falla, se devuelven los errores y NO se procesa nada):
  1. Todos los archivos deben tener la misma estructura (mismas columnas, mismo orden).
  2. Todos los archivos deben ser de UNA sola empresa (columna `empresa`).
  3. Un mismo período (fechaProc + numeroProc) no puede venir en más de un archivo.

La lectura de cada archivo la hace la función `lector` que entrega la app
(así se respetan los tipos de datos que espera la transformación).
"""
import pandas as pd

COL_EMPRESA = "empresa"
COL_FECHA = "fechaProc"
COL_PROCESO = "numeroProc"


def _texto(serie: pd.Series) -> pd.Series:
    """Normaliza a texto para comparar (3, 3.0 y '3' -> '3')."""
    def f(v):
        if v is None or (isinstance(v, float) and pd.isna(v)):
            return ""
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        return str(v).strip()
    return serie.map(f)


def validar_archivos(archivos, lector):
    """
    archivos: lista de UploadedFile de Streamlit (o cualquier objeto con .name y .getvalue()).
    lector:   función que recibe los bytes del archivo y devuelve un DataFrame.
    Devuelve (tabla_unida, errores). Si hay errores, tabla_unida es None.
    """
    errores, dfs = [], []
    columnas_ref, archivo_ref = None, None
    empresa_por_archivo, periodos_por_archivo = {}, {}

    for f in archivos:
        nombre = getattr(f, "name", str(f))
        try:
            df = lector(f.getvalue())
        except Exception as e:
            errores.append(f"**{nombre}**: no se pudo leer ({e}).")
            continue

        if COL_EMPRESA not in df.columns or COL_FECHA not in df.columns:
            errores.append(f"**{nombre}**: faltan las columnas '{COL_EMPRESA}' / '{COL_FECHA}'.")
            continue

        if columnas_ref is None:
            columnas_ref, archivo_ref = list(df.columns), nombre
        elif list(df.columns) != columnas_ref:
            errores.append(f"**{nombre}**: la estructura no coincide con {archivo_ref}.")
            continue

        empresas = sorted(set(_texto(df[COL_EMPRESA])) - {""})
        if len(empresas) != 1:
            errores.append(f"**{nombre}**: contiene {len(empresas)} empresas "
                           f"({', '.join(empresas) or 'ninguna'}).")
            continue

        empresa_por_archivo[nombre] = empresas[0]
        proceso = _texto(df[COL_PROCESO]) if COL_PROCESO in df.columns else pd.Series("", index=df.index)
        periodos_por_archivo[nombre] = set(zip(_texto(df[COL_FECHA]), proceso))
        dfs.append(df)

    # Regla 2: una sola empresa entre todos los archivos
    if len(set(empresa_por_archivo.values())) > 1:
        detalle = "\n".join(f"- {a}: empresa {e}" for a, e in empresa_por_archivo.items())
        errores.append("Los archivos corresponden a **empresas diferentes**:\n" + detalle)

    # Regla 3: un período no puede venir en dos archivos
    visto, repetidos = {}, {}
    for nombre, periodos in periodos_por_archivo.items():
        for p in periodos:
            if p in visto:
                repetidos.setdefault(p, {visto[p]}).add(nombre)
            else:
                visto[p] = nombre
    if repetidos:
        detalle = "\n".join(
            f"- {fecha}" + (f" (proceso {proc})" if proc else "") + f": {', '.join(sorted(arch))}"
            for (fecha, proc), arch in sorted(repetidos.items()))
        errores.append("Hay **períodos repetidos** en más de un archivo:\n" + detalle)

    if errores:
        return None, errores
    return pd.concat(dfs, ignore_index=True), []
