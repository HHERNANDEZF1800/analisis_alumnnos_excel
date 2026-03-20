"""
Operación A — Cruza una lista de inactivos contra todas las bases para completar
sus datos de contacto.

Estrategia de match (en orden de prioridad):
  1. Email (correo_1, correo_2, correo_3)
  2. Teléfono (telefono_1, telefono_2)

El resultado tiene las columnas originales del inactivo más las columnas de la
base con prefijo "base_", y una columna "_match_tipo" que indica cómo se hizo
el match (email / telefono / sin_match).

Uso desde terminal (con venv activo):
    python cruce_inactivos.py Meta_Inactivos.xlsx
    python cruce_inactivos.py --directorio "C:/datos" Oracle_Inactivos.xlsx
    python cruce_inactivos.py --salida resultado.xlsx IBM_Inactivos.xlsx

También importable desde el notebook:
    from cruce_inactivos import cruzar, cargar_bases
"""
import argparse
import os
import sys

import pandas as pd

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from utils.lector import cargar_archivo, cargar_directorio

_DIR_DEFAULT = os.path.dirname(os.path.abspath(__file__))

# Archivos concentrado: son datos derivados, se excluyen de las bases de búsqueda
_CONCENTRADOS = {"Concentrado bases.xlsx", "Concentrado aqui.xlsx"}

# Columnas de la base que se copian al resultado (con prefijo "base_")
_COLS_BASE = [
    "nombre_completo",
    "correo_1", "correo_2", "correo_3",
    "telefono_1", "telefono_2", "telefono_3",
    "certificadora", "curso_asignado",
    "folio_seguimiento", "_archivo", "_hoja",
]


def _valores_no_vacios(row: pd.Series, prefijo: str) -> list[str]:
    """Extrae valores no vacíos de todas las columnas que empiezan con prefijo."""
    return [
        v for col in row.index
        if col.startswith(prefijo)
        and (v := str(row[col]).strip())
        and v not in ("", "nan", "None")
    ]


def _construir_indices(df: pd.DataFrame) -> tuple[dict, dict]:
    """
    Construye dos índices para búsqueda rápida:
      idx_email   : email  -> lista de índices de fila en df
      idx_telefono: teléfono -> lista de índices de fila en df
    """
    idx_email: dict[str, list] = {}
    idx_tel: dict[str, list] = {}
    for i, row in df.iterrows():
        for email in _valores_no_vacios(row, "correo_"):
            idx_email.setdefault(email, []).append(i)
        for tel in _valores_no_vacios(row, "telefono_"):
            idx_tel.setdefault(tel, []).append(i)
    return idx_email, idx_tel


def cargar_bases(directorio: str, excluir: list | None = None) -> pd.DataFrame:
    """
    Carga los archivos de bases del directorio, excluyendo concentrados y
    cualquier archivo adicional indicado en excluir.
    """
    excluir_set = _CONCENTRADOS | set(excluir or [])
    return cargar_directorio(directorio, excluir=list(excluir_set))


def cruzar(df_inactivos: pd.DataFrame, df_bases: pd.DataFrame) -> pd.DataFrame:
    """
    Enriquece cada inactivo con datos de la base que haga match.

    Args:
        df_inactivos: DataFrame de inactivos (ya normalizado con cargar_archivo/hoja)
        df_bases:     DataFrame de todas las bases (cargar_bases o cargar_directorio)

    Returns:
        DataFrame con columnas originales + columnas de la base con prefijo "base_"
        + columna "_match_tipo"
    """
    idx_email, idx_tel = _construir_indices(df_bases)
    cols_base = [c for c in _COLS_BASE if c in df_bases.columns]

    filas: list[dict] = []
    for _, inactivo in df_inactivos.iterrows():
        matches: list[int] = []
        match_tipo = "sin_match"

        # 1. Intentar por email
        for email in _valores_no_vacios(inactivo, "correo_"):
            if email in idx_email:
                matches.extend(idx_email[email])
                match_tipo = "email"
                break

        # 2. Si no hay match por email, intentar por teléfono
        if not matches:
            for tel in _valores_no_vacios(inactivo, "telefono_"):
                if tel in idx_tel:
                    matches.extend(idx_tel[tel])
                    match_tipo = "telefono"
                    break

        if matches:
            # Eliminar duplicados preservando orden
            vistos: set = set()
            matches_unicos = [i for i in matches if not (i in vistos or vistos.add(i))]
            for idx in matches_unicos:
                base_row = df_bases.loc[idx]
                fila = inactivo.to_dict()
                for col in cols_base:
                    fila[f"base_{col}"] = base_row.get(col, "")
                fila["_match_tipo"] = match_tipo
                filas.append(fila)
        else:
            fila = inactivo.to_dict()
            for col in cols_base:
                fila[f"base_{col}"] = ""
            fila["_match_tipo"] = "sin_match"
            filas.append(fila)

    return pd.DataFrame(filas)


def main():
    parser = argparse.ArgumentParser(
        description="Cruza una lista de inactivos contra las bases para completar datos de contacto."
    )
    parser.add_argument("inactivos", help="Archivo Excel de inactivos (ruta completa o nombre en el directorio)")
    parser.add_argument(
        "--directorio", "-d",
        default=_DIR_DEFAULT,
        help=f"Directorio con las bases Excel (default: {_DIR_DEFAULT})",
    )
    parser.add_argument("--salida", "-o", default=None, help="Archivo Excel de salida")
    args = parser.parse_args()

    # Resolver ruta del archivo de inactivos
    path_inactivos = args.inactivos
    if not os.path.isabs(path_inactivos):
        path_inactivos = os.path.join(args.directorio, path_inactivos)
    if not os.path.exists(path_inactivos):
        print(f"[ERROR] No se encontró el archivo: {path_inactivos}")
        return

    # Cargar inactivos
    print(f"[INFO] Cargando inactivos: {os.path.basename(path_inactivos)}")
    hojas = cargar_archivo(path_inactivos)
    if not hojas:
        print("[ERROR] No se pudo leer el archivo de inactivos.")
        return
    df_inactivos = pd.concat(list(hojas.values()), ignore_index=True)
    print(f"[INFO] Inactivos: {len(df_inactivos):,} registros")

    # Cargar bases (excluye el propio archivo de inactivos y los concentrados)
    excluir = [os.path.basename(path_inactivos)]
    print(f"[INFO] Cargando bases de: {args.directorio}")
    df_bases = cargar_bases(args.directorio, excluir=excluir)
    print(f"[INFO] Bases: {len(df_bases):,} registros totales")

    # Cruzar
    print("[INFO] Cruzando datos...")
    resultado = cruzar(df_inactivos, df_bases)

    # Resumen
    conteo = resultado["_match_tipo"].value_counts()
    print(f"\n[RESULTADO]")
    for tipo, cnt in conteo.items():
        print(f"  {tipo:12s}: {cnt:,}")

    # Guardar
    nombre_base = os.path.splitext(os.path.basename(path_inactivos))[0]
    salida = args.salida or f"cruce_{nombre_base}.xlsx"

    with pd.ExcelWriter(salida, engine="openpyxl") as writer:
        resultado.to_excel(writer, sheet_name="Cruce_completo", index=False)
        # Hoja solo con los que no tuvieron match (para revisión manual)
        sin_match = resultado[resultado["_match_tipo"] == "sin_match"]
        if not sin_match.empty:
            sin_match.to_excel(writer, sheet_name="Sin_match", index=False)

    print(f"\n[OK] Guardado en: {salida}")


if __name__ == "__main__":
    main()
