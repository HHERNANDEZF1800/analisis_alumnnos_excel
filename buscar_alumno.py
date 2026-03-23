"""
Operación C — Busca un alumno en todos los archivos Excel del directorio.

Detecta automáticamente si el término es email, teléfono o nombre.
El resultado muestra en qué archivos/hojas aparece y cuántas veces.

Uso desde terminal (con venv activo):
    python buscar_alumno.py "correo@ejemplo.com"
    python buscar_alumno.py "5512345678"
    python buscar_alumno.py "GARCIA LOPEZ JUAN"
    python buscar_alumno.py --directorio "C:/ruta/datos" "correo@ejemplo.com"
    python buscar_alumno.py --salida resultado.xlsx "GARCIA"

También importable desde el notebook:
    from buscar_alumno import buscar, cargar_todo
"""
import argparse
import os
import sys

import pandas as pd

# Permite importar utils/ cuando se ejecuta el script directamente
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from utils.lector import cargar_directorio
from utils.normalizador import normalizar_email, normalizar_nombre, normalizar_telefono

# Directorio de entrada: datos_entrada/ junto a este script
_DIR_DEFAULT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "datos_entrada")

# Directorio de salida: datos_salida/ junto a este script
_DIR_SALIDA = os.path.join(os.path.dirname(os.path.abspath(__file__)), "datos_salida")

# Columnas que se incluyen en el archivo de salida (en el orden que existan)
_COLS_SALIDA = [
    "_archivo", "_hoja",
    "nombre_completo",
    "correo_1", "correo_2", "correo_3",
    "telefono_1", "telefono_2",
    "certificadora", "curso_asignado", "base",
    "folio_seguimiento", "estatus", "estatus_actividad",
]


def _detectar_modo(termino: str) -> str:
    """Determina si el término es 'email', 'telefono' o 'nombre'."""
    if "@" in termino:
        return "email"
    solo_digitos = "".join(c for c in termino if c.isdigit())
    if len(solo_digitos) >= 8 and len(termino.replace(" ", "")) == len(solo_digitos):
        return "telefono"
    return "nombre"


def buscar(termino: str, df_total: pd.DataFrame) -> pd.DataFrame:
    """
    Busca un término en el DataFrame consolidado.

    Args:
        termino:   Email, teléfono (10 dígitos) o fragmento de nombre
        df_total:  DataFrame cargado con cargar_directorio()

    Returns:
        DataFrame con todas las filas que coinciden, incluyendo _archivo y _hoja
    """
    if df_total.empty:
        return pd.DataFrame()

    modo = _detectar_modo(termino)

    if modo == "email":
        t = normalizar_email(termino)
        mask = pd.Series(False, index=df_total.index)
        for col in [c for c in df_total.columns if c.startswith("correo_")]:
            mask |= df_total[col] == t

    elif modo == "telefono":
        t = normalizar_telefono(termino)
        mask = pd.Series(False, index=df_total.index)
        for col in [c for c in df_total.columns if c.startswith("telefono_")]:
            mask |= df_total[col] == t

    else:  # nombre
        t = normalizar_nombre(termino)
        if "nombre_completo" in df_total.columns:
            mask = df_total["nombre_completo"].str.contains(t, case=False, na=False)
        else:
            mask = pd.Series(False, index=df_total.index)

    resultado = df_total[mask].copy()
    cols_presentes = [c for c in _COLS_SALIDA if c in resultado.columns]
    return resultado[cols_presentes].reset_index(drop=True)


def resumen_apariciones(resultado: pd.DataFrame) -> pd.DataFrame:
    """
    Agrupa el resultado de buscar() por alumno y lista en qué archivos aparece.

    Returns:
        DataFrame con columnas: nombre_completo, apariciones, archivos
    """
    if resultado.empty or "_archivo" not in resultado.columns:
        return pd.DataFrame()
    return (
        resultado.groupby("nombre_completo", dropna=False)
        .agg(
            apariciones=("_archivo", "count"),
            archivos=("_archivo", lambda x: ", ".join(sorted(set(x)))),
        )
        .reset_index()
        .sort_values("apariciones", ascending=False)
    )


def main():
    parser = argparse.ArgumentParser(
        description="Busca un alumno (email, teléfono o nombre) en todos los archivos Excel."
    )
    parser.add_argument("termino", help="Email, teléfono o nombre a buscar")
    parser.add_argument(
        "--directorio", "-d",
        default=_DIR_DEFAULT,
        help=f"Directorio con los archivos Excel (default: {_DIR_DEFAULT})",
    )
    parser.add_argument(
        "--salida", "-o",
        default=None,
        help="Ruta completa del archivo Excel de salida (default: datos_salida/resultado_busqueda_<termino>.xlsx)",
    )
    args = parser.parse_args()

    print(f"[INFO] Cargando archivos de: {args.directorio}")
    df_total = cargar_directorio(args.directorio)
    if df_total.empty:
        print("[ERROR] No se encontraron archivos Excel en el directorio.")
        return

    print(f"[INFO] Total registros cargados: {len(df_total):,}")
    resultado = buscar(args.termino, df_total)

    if resultado.empty:
        print(f"[INFO] Sin coincidencias para: '{args.termino}'")
        return

    resumen = resumen_apariciones(resultado)
    print(f"\n[RESULTADO] {len(resultado)} filas encontradas en {resultado['_archivo'].nunique()} archivo(s)\n")
    print(resumen.to_string(index=False))

    termino_limpio = args.termino.replace("@", "_").replace(" ", "_")[:30]
    os.makedirs(_DIR_SALIDA, exist_ok=True)
    salida = args.salida or os.path.join(_DIR_SALIDA, f"resultado_busqueda_{termino_limpio}.xlsx")

    with pd.ExcelWriter(salida, engine="openpyxl") as writer:
        resultado.to_excel(writer, sheet_name="Resultados", index=False)
        resumen.to_excel(writer, sheet_name="Resumen", index=False)

    print(f"\n[OK] Guardado en: {salida}")


if __name__ == "__main__":
    main()
