# ⚡ APA7 Turbo Suite

**Sistema modular multi-núcleo de ultra-alto rendimiento y multipropósito para formatear cualquier documento Word (`.docx`) que exija Normas APA 7.ª edición**, sin importar la carrera o disciplina: sirve para **ensayos universitarios, tesis, anteproyectos, artículos o estudios científicos, informes de laboratorio, prácticas preprofesionales y reportes técnicos**, con soporte para portada visual a página completa (0 cm de margen), limpieza estructural, reordenamiento automático de secciones, índice condicional y procesamiento paginado por lotes.

> [!IMPORTANT]
> **Importante: qué hace el motor solo vs. qué requiere IA o script externo**
> - **`apa7_turbo_engine.py` y `Formatear_APA7.bat` NO redactan textos ni leen `insumos/` por sí solos.** Su única función es tomar archivos `.docx` **ya existentes** en `trabajos_entrada/` (o arrastrados sobre el `.bat`) y aplicarles formato APA 7.ª edición + portada visual opcional.
> - La carpeta **`insumos/`** está pensada exclusivamente para alimentar un **asistente IA** (Antigravity, Cline, ChatGPT, Claude, etc.) o un **script externo propio** que primero redacte y genere los borradores `.docx` dentro de `trabajos_entrada/` (**Flujo 2x1**).

---

## 🧠 ¿Qué es `APA7 Turbo Suite` y cómo funciona por dentro?

`APA7 Turbo Suite` transforma documentos `.docx` directamente a nivel **XML nativo en memoria** (`zipfile` + `io.BytesIO` + `lxml.etree` en C), evitando abrir Microsoft Word y logrando tiempos de decenas de milisegundos por archivo. Antes de iniciar el procesamiento, perfila el hardware real del equipo en tiempo de ejecución para ajustar automáticamente el paralelismo y dividir las tandas en lotes seguros de memoria.

### Recorrido interno de los datos

```mermaid
flowchart LR
    A["📂 insumos/\n(Materia prima opcional:\nExcel, fotos, PDFs, apuntes)"] -. "Script o Agente IA\n(opcional)" .-> B["📂 trabajos_entrada/\n(Borradores .docx)"]
    C["🖼️ caratula_entrada/\n(Portada .png/.jpg opcional)"] --> D["⚙️ apa7_turbo_engine.py\n(Motor XML nativo + lotes de 10)"]
    B --> D
    E["🖥️ hw_detector.py\n(CPU, RAM y workers óptimos)"] --> D
    F["🪟 Formatear_APA7.bat\n(Lanzador Windows con autochequeo)"] --> D
    D --> G["✅ trabajos_listos_APA7/\n(<nombre>_APA7.docx listos)"]
```

---

### 📦 Estructura del proyecto: qué contiene y para qué sirve cada archivo

| Archivo | Qué contiene por dentro | Qué acción ejecuta y para qué sirve |
| :--- | :--- | :--- |
| **`apa7_turbo_engine.py`** | Motor principal en Python (`lxml.etree` con respaldo automático a `xml.etree.ElementTree`), `ProcessPoolExecutor`, pipeline XML de 7 etapas y CLI (`argparse`). | Lee cada `.docx` en memoria (`io.BytesIO`), purga párrafos vacíos consecutivos y espacios dobles, detecta/inserta portada visual en Sección 1 (`0 cm` de margen, 100 % hoja Carta), reordena secciones fuera de secuencia (`Introducción → Desarrollo → Metodología → Resultados → Conclusión → Referencias → Anexos`), genera índice `TOC` solo en documentos extensos (`≥ 8` páginas / `≥ 2,200` palabras, `--toc` o `[INDICE]`), ordena alfabéticamente `Referencias` con sangría francesa (`1.27 cm`), protege tablas/imágenes/listas/código monoespaciado y aplica márgenes de `2.54 cm`, interlineado doble (`2.0`), fuente Times New Roman `12 pt` (o `--arial` `11 pt`) y paginación dinámica `PAGE`. Procesa en **lotes secuenciales de máximo 10 archivos** ejecutando `gc.collect()` al cierre de cada lote. |
| **`hw_detector.py`** | Funciones `get_hardware_profile()` y `print_hardware_telemetry()`, detección de modelo de CPU (registro Win32 / `/proc/cpuinfo`), núcleos físicos/lógicos y RAM total/libre vía `psutil` (con respaldo nativo Win32 `GlobalMemoryStatusEx` si falta `psutil`). | Inspecciona el equipo al arrancar, imprime la telemetría de hardware en una línea limpia y calcula `optimal_workers`: escala a alto paralelismo en equipos con `16+ GB` de RAM y limita a `1–2` workers en equipos básicos (`4–8 GB`) para evitar saturación. |
| **`Formatear_APA7.bat`** | Lanzador batch para Windows (`UTF-8`) con detección de `python`/`py -3` y autochequeo rápido de `lxml`, `psutil` y `python-docx`. | Permite operar con **doble clic** (procesando `trabajos_entrada/` → `trabajos_listos_APA7/`) o **arrastrando archivos `.docx` / carpetas** encima del `.bat`. Si falta alguna dependencia en otro equipo, ejecuta `pip install -r requirements.txt` automáticamente o activa el modo de respaldo estándar de Python si no hay conexión. |
| **`requirements.txt`** | Lista exacta de dependencias: `lxml`, `psutil`, `python-docx`. | Permite replicar el entorno en segundos con `pip install -r requirements.txt`. |

---

### 📂 Carpetas de trabajo

| Carpeta | Contenido esperado | Función dentro del flujo |
| :--- | :--- | :--- |
| **`insumos/`** | Archivos crudos (hojas `.xlsx`, fotografías de evidencia `.jpg`/`.png`, PDFs, apuntes). | Punto de entrada opcional cuando un script o asistente IA redacta borradores desde cero antes de formatear. |
| **`caratula_entrada/`** | Opcional: 1 imagen de carátula (`.png`, `.jpg` o `.jpeg`). | Si contiene una imagen, el motor la incrusta automáticamente en la **Página 1** a sangre completa (`8.5 × 11 in`, márgenes en `0 cm`, sin número de página) seguida de un salto de sección `nextPage` donde comienza el formato APA 7 desde la página 2. |
| **`trabajos_entrada/`** | Documentos Word `.docx` pendientes por formatear. | Bandeja de entrada automática cuando ejecutas `Formatear_APA7.bat` con doble clic o `python apa7_turbo_engine.py` sin argumentos. |
| **`trabajos_listos_APA7/`** | Documentos finales `<nombre>_APA7.docx`. | Bandeja de salida automática con los archivos ya formateados (nunca sobrescribe tus originales). |

---

## 🎯 Guía de Escenarios de Uso (1 sola función vs. Combo 2x1)

Elige el escenario que mejor se adapte a lo que necesitas en el momento:

| Escenario | `insumos/` | `caratula_entrada/` | `trabajos_entrada/` | `trabajos_listos_APA7/` |
| :--- | :---: | :---: | :---: | :---: |
| **A — Solo Formatear a APA 7** | Vacía | Opcional (portada) | Tus `.docx` | Recibes `*_APA7.docx` |
| **B — Solo Generar Borradores** | Materia prima | Vacía | Se generan `.docx` | Vacía (hasta revisar) |
| **C — Flujo Completo 2x1** | Materia prima | Opcional (portada) | Borradores intermedios | Recibes `*_APA7.docx` |

### 🔹 Escenario A — Solo Formatear a APA 7 (ya tienes tus archivos `.docx`)
Ideal cuando ya redactaste uno o varios trabajos en Word y solo quieres dejarlos impecables en APA 7.

1. Deja `insumos/` vacía (no la necesitas).
2. Coloca tus archivos `.docx` dentro de `trabajos_entrada/`.
3. *(Opcional)* Si quieres una carátula visual a página completa, coloca una imagen `.png` o `.jpg` dentro de `caratula_entrada/`.
4. Haz doble clic en **`Formatear_APA7.bat`** (o ejecuta `python apa7_turbo_engine.py`).
5. Recoge tus documentos terminados en **`trabajos_listos_APA7/`**.

> 💡 **Modo directo (arrastrar y soltar):** También puedes arrastrar uno o varios `.docx` (o una carpeta completa) directamente encima de `Formatear_APA7.bat`. En ese modo, los archivos `<nombre>_APA7.docx` se guardarán junto a cada documento original.

---

### 🔹 Escenario B — Solo Generar Borradores desde Materia Prima (sin pasar aún por APA 7)
Útil cuando quieres construir borradores a partir de datos crudos para revisarlos o editarlos manualmente antes del formateo final.

1. Coloca tu materia prima (archivos Excel, fotos de prácticas, PDFs o apuntes) dentro de **`insumos/`**.
2. Usa tu propio script en Python o un asistente IA (como **Antigravity**, **Cline** o **Claude**) indicándole que lea `insumos/` y genere los borradores `.docx` dentro de **`trabajos_entrada/`**.
3. Abre y revisa/edita los borradores en `trabajos_entrada/`. Cuando estés conforme, ejecuta el **Escenario A** para aplicar APA 7.

---

### 🔹 Escenario C — Flujo Completo 2x1 (Generar desde insumos + Formateo APA 7 automático)
El flujo más rápido de principio a fin: pasas de datos crudos a entregas finales listas para imprimir o subir.

1. Coloca tu materia prima (Excel, imágenes, PDFs, apuntes) en **`insumos/`**.
2. *(Opcional)* Coloca tu portada visual (`.png`/`.jpg`) en **`caratula_entrada/`**.
3. **Detalla explícitamente qué contenido y estructura necesitas** antes de pedirle a la IA (Antigravity, Cline, Claude, ChatGPT, etc.) o a tu script que genere los borradores: indica si requieres **tablas comparativas, cálculo de porcentajes, gráficos, cuadros de datos, secciones específicas, extensión aproximada o anexos con imágenes**, ya que la IA construye el contenido únicamente con base en tus instrucciones antes de que `apa7_turbo_engine.py` lo formatee.
4. Ejecuta la generación en **`trabajos_entrada/`** y encadena al final `python apa7_turbo_engine.py`.
5. Recoge los documentos terminados con portada y Normas APA 7.ª edición en **`trabajos_listos_APA7/`**.

#### 📋 Prompt modelo listo para copiar y pegar (Flujo 2x1)

```text
Analiza los archivos ubicados en la carpeta insumos/ y genera el/los borrador(es) .docx dentro de trabajos_entrada/.

ANTES DE REDACTAR, cumple exactamente con estos requisitos de contenido y estructura:
- Tema / tipo de documento: [Ej.: Informe de práctica de laboratorio / Ensayo analítico / Reporte financiero]
- Secciones obligatorias: [Ej.: Introducción, Objetivos, Marco Teórico, Metodología, Resultados, Conclusión, Referencias, Anexos]
- Extensión aproximada y tono: [Ej.: ~5 páginas, redacción directa universitaria, sin relleno ni frases cliché de IA]
- Elementos obligatorios a incluir: [Especifica con detalle todo lo que necesitas: tablas comparativas, cálculo de porcentajes o promedios, gráficos, cuadros de datos exactos del Excel, listas de control, etc.]
- Anexos visuales: [Ej.: Inspecciona las imágenes en insumos/, ubícalas en la sección/anexo que corresponda con rótulo Figura 1, Figura 2 y pie descriptivo en cursiva]
- Referencias: [Ej.: Incluye únicamente las fuentes reales proporcionadas en insumos/ o la cita institucional correspondiente]

Una vez generados los .docx en trabajos_entrada/, ejecuta `python apa7_turbo_engine.py` para aplicar automáticamente la portada de caratula_entrada/ y todas las Normas APA 7.ª edición en trabajos_listos_APA7/.
```

---

## ⚙️ Opciones Avanzadas por Línea de Comandos (CLI)

```bash
# Modo carpetas por defecto (trabajos_entrada/ -> trabajos_listos_APA7/)
python apa7_turbo_engine.py

# Procesar archivos o carpetas específicas
python apa7_turbo_engine.py ruta/trabajo1.docx ruta/carpeta_trabajos

# Usar Arial 11 pt en lugar de Times New Roman 12 pt
python apa7_turbo_engine.py --arial

# Forzar índice (TOC) incluso en documentos cortos
python apa7_turbo_engine.py --toc

# Especificar portada visual y carpeta de salida personalizadas
python apa7_turbo_engine.py trabajo.docx --cover portada.png --output-dir salida/

# Ajustar tamaño de lote o número de procesos paralelos
python apa7_turbo_engine.py --batch-size 10 --workers 4
```

---

## 🛠️ Requisitos e Instalación

### Requisitos
- **Python 3.10 o superior** (en Windows, al instalar Python recuerda marcar la casilla **"Add python.exe to PATH"** para que `Formatear_APA7.bat` y la terminal lo detecten automáticamente).
- Dependencias base en `requirements.txt`: `lxml`, `psutil` y `python-docx`.
- **Opcionales (solo para el modo 2x1 con hojas de cálculo):** `openpyxl` y/o `pandas` si tus scripts o asistente IA leen archivos `.xlsx` desde `insumos/` (`pip install openpyxl pandas`).
- **Visor de documentos:** **Microsoft Word** o **LibreOffice Writer** para abrir y revisar los archivos `.docx` generados.

### Instalación paso a paso

```bash
# 1. Clonar el repositorio
git clone https://github.com/Matalixs/APA7_Turbo_Suite.git
cd APA7_Turbo_Suite

# 2. Instalar dependencias
pip install -r requirements.txt

# 3. (Opcional) Verificar detección de hardware
python hw_detector.py
```

En Windows, también puedes hacer doble clic directamente en **`Formatear_APA7.bat`**: verificará automáticamente si faltan paquetes y los instalará por ti antes de procesar.
