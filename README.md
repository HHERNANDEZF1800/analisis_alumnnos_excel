---
noteId: "ab2881e023fe11f1a32d3d45a76392ed"
tags: []

---

# Análisis de Alumnos — Documentación del proyecto

Herramientas Python para cruzar y buscar alumnos en los archivos Excel generados
por los formularios de asignación a programas corporativos (Oracle, AWS, IBM, Meta,
Accenture, SAP, Microsoft, Google, Salesforce, Softtek, Axity, Kyndryl, Ericsson, TATA).

---

## Requisitos

**Python** con el entorno virtual activado:

```
E:\datos_analisis_de_llamadas\archivos\venv_listas_alumnos\Scripts\activate
```

**Librerías** (instalar una sola vez con el venv activo):

```
pip install pandas openpyxl "xlrd==1.2.0"
pip freeze > requirements.txt
```

| Librería | Para qué |
|---|---|
| `pandas` | Manipulación y cruce de datos |
| `openpyxl` | Leer y escribir archivos `.xlsx` |
| `xlrd==1.2.0` | Leer archivos `.xls` legacy (la v2.x ya no soporta `.xls`) |

---

## Operación C — Buscar un alumno

Encuentra en cuántos archivos y en cuáles aparece un alumno.
Detecta automáticamente si el término es email, teléfono o nombre.

**Desde terminal** (ejecutar en la carpeta del proyecto):

```bash
# Por email
python buscar_alumno.py "correo@ejemplo.com"

# Por teléfono (10 dígitos)
python buscar_alumno.py "5512345678"

# Por nombre o fragmento
python buscar_alumno.py "GARCIA LOPEZ"

# Especificar directorio y archivo de salida
python buscar_alumno.py --directorio "C:\ruta\datos" --salida mi_resultado.xlsx "GARCIA"
```

**Salida Excel** (dos hojas):

| Hoja | Contenido |
|---|---|
| `Resultados` | Una fila por cada aparición: archivo, hoja, nombre, correos, teléfonos, curso, certificadora |
| `Resumen` | Agrupado por alumno: cuántas veces aparece y en qué archivos |

---

## Operación A — Cruzar inactivos con bases

Dado un archivo de inactivos, busca cada alumno en todas las bases `ok.xlsx`
y completa sus datos de contacto. El match se intenta primero por email y, si no
hay, por teléfono.

**Desde terminal**:

```bash
# Básico
python cruce_inactivos.py Meta_Inactivos.xlsx

# Especificar directorio de bases y salida
python cruce_inactivos.py --directorio "C:\ruta\datos" --salida cruce_meta.xlsx Meta_Inactivos.xlsx
```

**Salida Excel** (dos hojas):

| Hoja | Contenido |
|---|---|
| `Cruce_completo` | Todos los inactivos con columnas de la base agregadas con prefijo `base_` y columna `_match_tipo` |
| `Sin_match` | Solo los alumnos que no se encontraron en ninguna base (para revisión manual) |

**Columna `_match_tipo`**:

| Valor | Significado |
|---|---|
| `email` | Se encontró por correo electrónico |
| `telefono` | No había email o no coincidió; se encontró por teléfono |
| `sin_match` | No se encontró en ninguna base |

> Los archivos `Concentrado bases.xlsx` y `Concentrado aqui.xlsx` se excluyen
> automáticamente de las bases de búsqueda (son datos derivados).

---

## Notebook de análisis

El archivo `analisis.ipynb` permite explorar los datos de forma interactiva.
Abrir con Jupyter (con el venv activo):

```bash
pip install jupyter   # solo la primera vez
jupyter notebook analisis.ipynb
```

**Secciones del notebook**:

| Sección | Qué hace |
|---|---|
| 1. Inventario | Lista todos los archivos con tamaño y tipo detectado |
| 2. Inspeccionar archivo | Muestra hojas, columnas canónicas y columnas originales de cualquier archivo |
| 3. Cargar todo | Consolida todos los archivos en un DataFrame; muestra registros por archivo |
| 4. Calidad de datos | Porcentaje de campos vacíos; alumnos duplicados por email y por teléfono |
| 5. Operación C | Búsqueda interactiva por email, teléfono o nombre |
| 6. Operación A | Cruce de un archivo de inactivos contra las bases, con guardado de resultado |

---

## Tipos de archivos y sus estructuras

Los archivos son generados por formularios externos. La estructura no cambia
aunque cambie el contenido.

### Tipo 1 — `<Programa> ok.xlsx` (bases completas)
Son los más completos. Fuente de datos para el cruce.

```
folio_seguimiento | nombre | apellido_paterno | apellido_materno |
nombre completo   | correo | correo2 | correo_alt |
telefono | telefono2 | certificadora | area_conocimiento_curso | curso_asignado
```

### Tipo 2A — `<Partner>_Inactivos.xlsx` (Oracle-style)
Nombre separado en tres columnas, sin correo.

```
nombre | apellido_paterno | apellido_materno | telefono | telefono2 | curso_asignado | certificadora
```

### Tipo 2B — `<Partner>_Inactivos.xlsx` (Meta/IBM-style)
Nombre completo con métricas de seguimiento.

```
nombre completo | correo | telefono | telefono2 | Género | % Asist | RIESGO | CON PROGRESO | curso
```

### Tipo 3 — Concentrados
Resultado del trabajo de consolidación manual. No se usan como bases de búsqueda.

```
Nombre COMPLETO | correo | correo 2 | correo 3 | telefono | telefono2 | telefono3 | BASE | Certificadoras
```

### Legacy — `*.xls`
Export directo del sistema con campo de estatus.

```
correo | nombre_completo | correo_asignado | curso_asignado | estatus_actividad | telefono | telefono2 | certificadora | estatus
```

---

## Problemas conocidos de los datos (ya manejados automáticamente)

| Problema | Solución aplicada |
|---|---|
| Teléfonos en notación científica (`5.549442018E+09`) | Se convierten a entero y se toman los últimos 10 dígitos |
| Nombre separado en 3 columnas (Tipo 1 y 2A) | Se concatenan `nombre + apellido_paterno + apellido_materno` |
| Columnas sinónimas (`correo` / `correo2` / `correo_alt` / `correo 2`) | Se mapean a `correo_1`, `correo_2`, `correo_3` |
| Sin clave única entre archivos | El cruce usa email primero, teléfono como fallback |
| Hojas de tablas dinámicas en los concentrados | Se detectan por nombre y se omiten al cargar |

---

## Estructura del proyecto

```
proyecto_analisis_alumnos/
├── utils/
│   ├── normalizador.py     ← limpieza: teléfonos, emails, nombres
│   └── lector.py           ← carga Excel, detecta tipo, canonicaliza columnas
├── buscar_alumno.py        ← Operación C: CLI + función buscar() importable
├── cruce_inactivos.py      ← Operación A: CLI + función cruzar() importable
├── analisis.ipynb          ← notebook de exploración interactiva
└── archivos_md/            ← documentación local (no se sube al repo)
```

---

## Referencia rápida de columnas canónicas

Después de cargar cualquier archivo, las columnas se normalizan a:

| Canónica | Columnas originales que mapea |
|---|---|
| `nombre_completo` | `nombre completo`, `Nombre COMPLETO`, `nombre_completo` (o construido desde partes) |
| `correo_1` | `correo`, `correo_asignado` |
| `correo_2` | `correo2`, `correo_alt`, `correo 2` |
| `correo_3` | `correo 3` |
| `telefono_1` | `telefono` |
| `telefono_2` | `telefono2` |
| `telefono_3` | `telefono3` |
| `certificadora` | `certificadora`, `Certificadoras` |
| `curso_asignado` | `curso_asignado`, `curso` |
| `base` | `BASE` |
| `_archivo` | Nombre del archivo de origen (metadato) |
| `_hoja` | Nombre de la hoja de origen (metadato) |
