<div align="center">

<br/>

<h1>DOC API</h1>

### **NexDoc — Backend Engine**
*Motor de procesamiento, validación y empaquetado documental de alto rendimiento*


<br/>

![Python](https://img.shields.io/badge/Python-3.10+-3776AB?style=flat-square&logo=python&logoColor=white)
![FastAPI](https://img.shields.io/badge/FastAPI-0.100+-009688?style=flat-square&logo=fastapi&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-2.x-150458?style=flat-square&logo=pandas&logoColor=white)
![RapidFuzz](https://img.shields.io/badge/RapidFuzz-Matching-blueviolet?style=flat-square)
![License](https://img.shields.io/badge/License-MIT-green?style=flat-square)
![Status](https://img.shields.io/badge/Status-Production-success?style=flat-square)

<br/>

</div>

---

## Descripción General

El backend es una **API RESTful asíncrona** construida sobre [FastAPI](https://fastapi.tiangolo.com/), diseñada específicamente para la automatización de flujos documentales masivos. Su función central es recibir archivos maestros de Excel (Base Principal, Inventario, Checklist) junto a un archivo comprimido de expedientes de participantes, y devolver un paquete consolidado y correctamente estructurado.

El sistema implementa un pipeline de **siete etapas secuenciales** que va desde la extracción de datos hasta el empaquetado final: parseo de Excel, cotejo difuso por nombre o ID de documento, lectura óptica de PDFs, auditoría documental, renombramiento sistemático, construcción de inventario y compresión del resultado.

> **Principio de diseño:** separación estricta entre la capa de enrutamiento (`main.py`) y la capa de lógica de negocio (`services/`), siguiendo el patrón *Service Layer* para garantizar mantenibilidad y testabilidad independiente de cada módulo.

---

## Arquitectura

```
backend/
│
├── main.py                     # Punto de entrada · Endpoints FastAPI · Orquestación del pipeline
│
├── requirements.txt            # Dependencias del proyecto
│
├── services/                   # ── Capa de Lógica de Negocio ──────────────────────────────────
│   │
│   ├── excel_parser.py         # Extracción y parseo de la Base Principal desde .xlsx
│   ├── matcher.py              # Fuzzy Matching (RapidFuzz/Levenshtein) participante ↔ carpeta
│   ├── pdf_extractor.py        # OCR y parsing de PDFs (pdfplumber · pdf2image · pytesseract)
│   ├── checklist.py            # Auditoría de cumplimiento documental por expediente
│   ├── renamer.py              # Normativas de renombramiento sistemático de directorios
│   ├── inventory_builder.py    # Construcción y exportación del Inventario (.xlsx)
│   └── exporter.py             # Generación del Checklist consolidado final
│
└── utils/                      # ── Infraestructura Transversal ─────────────────────────────────
    │
    ├── excel_utils.py          # Formato avanzado y manejo de bajo nivel de hojas de cálculo
    ├── path_utils.py           # Gestión segura de rutas · Soporte Windows Long Paths (MAX_PATH)
    └── text.py                 # Normalización de texto: acentos, mayúsculas, caracteres especiales
```

---

## Stack Tecnológico

| Tecnología | Versión | Rol en el Sistema |
|---|---|---|
| **Python** | 3.10+ | Lenguaje base del motor de procesamiento |
| **FastAPI** | 0.100+ | Framework API asíncrono · Documentación Swagger automática |
| **Uvicorn** | Latest | Servidor ASGI de alto rendimiento |
| **Pandas** | 2.x | Manipulación analítica y lectura/escritura de `.xlsx` |
| **Openpyxl** | Latest | Escritura de celdas con formato, colores y estilos |
| **RapidFuzz** | Latest | Distancia de Levenshtein optimizada para fuzzy matching de nombres |
| **pdfplumber** | Latest | Extracción de texto estructurado de documentos PDF |
| **pdf2image** | Latest | Rasterización de páginas para OCR en PDFs escaneados |
| **pytesseract** | Latest | Motor OCR para reconocimiento óptico de caracteres |
| **Py7zr** | Latest | Extracción segura de archivos `.zip` y `.rar` |

---

## Pipeline de Procesamiento

El endpoint principal `/api/process` orquesta las siguientes etapas de manera secuencial:

```
                            ENTRADA
                               │
                               ▼
┌─────────────────────────────────────────────────────────────────┐
│  1. RECEPCIÓN          Excels + ZIP/RAR recibidos vía FormData  │
└──────────────────────────────┬──────────────────────────────────┘
                               │
                               ▼
┌─────────────────────────────────────────────────────────────────┐
│  2. EXTRACCIÓN         Descompresión en memoria · Parseo Excel  │
│                        Construcción de la matriz de participan- │
│                        tes desde la "Base Principal"            │
└──────────────────────────────┬──────────────────────────────────┘
                               │
                               ▼
┌─────────────────────────────────────────────────────────────────┐
│  3. COTEJO (MATCHING)  Fuzzy matching por nombre/predio         │
│                        Fallback: búsqueda de Case ID en DTJ PDF │
└──────────────────────────────┬──────────────────────────────────┘
                               │
                               ▼
┌─────────────────────────────────────────────────────────────────┐
│  4. LECTURA ÓPTICA     OCR sobre el documento DTJ              │
│                        Detección de Ruta Jurídica del expediente│
└──────────────────────────────┬──────────────────────────────────┘
                               │
                               ▼
┌─────────────────────────────────────────────────────────────────┐
│  5. AUDITORÍA          Validación de documentos obligatorios    │
│                        Inserción de observaciones por carpeta   │
└──────────────────────────────┬──────────────────────────────────┘
                               │
                               ▼
┌─────────────────────────────────────────────────────────────────┐
│  6. RENOMBRAMIENTO     Homogeneización de directorios           │
│     E INVENTARIO       Escritura en Inventario y Checklist      │
│                        División notarial / administrativo        │
└──────────────────────────────┬──────────────────────────────────┘
                               │
                               ▼
┌─────────────────────────────────────────────────────────────────┐
│  7. EMPAQUETADO        Compresión del resultado limpio          │
│                        Disponibilización por ID temporal        │
└──────────────────────────────┬──────────────────────────────────┘
                               │
                               ▼
                           SALIDA (.zip)
```

---

## Instalación y Configuración

### Prerrequisitos

- Python **3.10** o superior
- `pip` actualizado (`pip install --upgrade pip`)
- En Windows: permisos de administrador para habilitar Long Paths

### 1 · Clonar el repositorio y posicionarse en el backend

```bash
git clone https://github.com/miguelcamilok/backend-nexdoc.git
cd backend-nexdoc
```

### 2 · Crear y activar el entorno virtual

```bash
# Crear entorno
python -m venv venv

# Activar en Linux / macOS
source venv/bin/activate

# Activar en Windows
venv\Scripts\activate
```

### 3 · Instalar dependencias

```bash
pip install -r requirements.txt
```

### 4 · Habilitar Long Paths en Windows *(requerido)*

El sistema maneja expedientes con rutas de archivo profundamente anidadas que superan el límite de 260 caracteres de Windows. Ejecuta lo siguiente en **PowerShell como Administrador**:

```powershell
New-ItemProperty `
  -Path "HKLM:\SYSTEM\CurrentControlSet\Control\FileSystem" `
  -Name "LongPathsEnabled" `
  -Value 1 `
  -PropertyType DWORD `
  -Force
```

> En Linux/macOS este paso no es necesario.

### 5 · Levantar el servidor

```bash
python -m uvicorn main:app --reload --port 8000
```

El backend quedará disponible en:

| Recurso | URL |
|---|---|
| API Base | `http://localhost:8000` |
| Documentación Swagger | `http://localhost:8000/docs` |
| Esquema OpenAPI (JSON) | `http://localhost:8000/openapi.json` |

---

## Endpoints Principales

| Método | Ruta | Descripción |
|---|---|---|
| `GET` | `/health` | Health check · Verifica disponibilidad del servidor |
| `POST` | `/api/process` | Endpoint principal · Recibe archivos y dispara el pipeline |
| `GET` | `/api/download/{id}` | Descarga del paquete procesado por ID temporal |

---

## Notas de Desarrollo

- El módulo `matcher.py` implementa una **estrategia de doble cotejo**: primero intenta coincidencia por nombre/predio con umbral de similitud configurable; si falla, hace fallback a búsqueda directa del Case ID dentro del PDF DTJ de cada carpeta.
- El módulo `pdf_extractor.py` aplica primero extracción de texto nativa (`pdfplumber`); si el documento es escaneado y no contiene texto extraíble, activa el pipeline de rasterización + OCR (`pdf2image` + `pytesseract`).
- La detección dinámica del último lote de entrega (`ENCARPETADO N ENTREGA`) en el Excel evita conteos incorrectos causados por múltiples entregas históricas en el mismo archivo.

---

## Equipo

<div align="center">

<br/>

Desarrollado por

<h1>VΞX</h1>

*Estudio de desarrollo de software*

<br/>

| | Desarrollador | GitHub |
|---|---|---|
| <img src="https://avatars.githubusercontent.com/miguelcamilok" width="36" height="36" style="border-radius:50%"/> | **Miguel Camilo** | [@miguelcamilok](https://github.com/miguelcamilok) |
| <img src="https://avatars.githubusercontent.com/u/178514191?v=4" width="36" height="36" style="border-radius:50%"/> | **Jeferson Martinez** | [@jefermar](https://github.com/jefermar) |

<br/>

---

<sub>© 2026 VΞX — NexDoc · Todos los derechos reservados</sub>

</div>