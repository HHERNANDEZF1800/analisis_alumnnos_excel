"""
Funciones de normalización para datos de contacto.
Maneja los problemas comunes de los archivos generados por formularios:
- Teléfonos en notación científica (5.549442018E+09)
- Emails con espacios o mayúsculas inconsistentes
- Nombres con espacios múltiples o capitalización mixta
"""
import re
import pandas as pd


def normalizar_telefono(val) -> str:
    """
    Convierte cualquier representación de teléfono a string de 10 dígitos.

    Casos que maneja:
      5.549442018E+09  ->  5549442018
      5549442018.0     ->  5549442018
      55 4944 2018     ->  5549442018
      525549442018     ->  5549442018  (quita código de país, toma últimos 10)
    """
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s in ("", "nan", "None", "NaN"):
        return ""
    # Convertir notación científica o float a entero
    try:
        s = str(int(float(s)))
    except (ValueError, OverflowError):
        pass
    # Dejar solo dígitos
    s = re.sub(r"\D", "", s)
    # Tomar los últimos 10 dígitos (elimina código de país si viene con 52)
    return s[-10:] if len(s) >= 10 else s


def normalizar_email(val) -> str:
    """Normaliza email: minúsculas y sin espacios."""
    if pd.isna(val):
        return ""
    s = str(val).strip().lower()
    return "" if s in ("nan", "none") else s


def normalizar_nombre(val) -> str:
    """Normaliza nombre: mayúsculas y espacios colapsados."""
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s in ("nan", "none", "NaN"):
        return ""
    return " ".join(s.upper().split())
