---
name: tec-monterrey-docs
description: Crea entregables académicos del Tec de Monterrey con identidad visual oficial, en Word (.docx) y PowerPoint (.pptx). Úsalo siempre que un alumno o profesor del Tec pida reporte, ensayo, tarea, informe, práctica, evidencia, proyecto, portafolio, exposición, defensa, pitch, slides o deck para clase — especialmente al mencionar "Tec de Monterrey", "ITESM", "TEC", una matrícula Axxxxxxxx, o pedir "identidad/branding del Tec". La skill recoge título, materia, profesor(a), fecha y modalidad (individual o grupal con nombre+matrícula), aplica Arial, Azul Tec #0039A6 y el logotipo institucional, y entrega el archivo listo: docx con portada y cuerpo Markdown, o pptx con portada, agenda, separadores de sección, contenido, stats grandes, quotes y cierre. Actívate aunque no se diga "identidad visual" — basta el contexto académico-Tec.
license: Uso interno educativo. Los activos visuales (logos del Tec) son propiedad del Tecnológico de Monterrey; usar sólo para entregables institucionales.
---

# Skill: Tec de Monterrey — entregables académicos

Esta skill convierte el contenido que da un alumno (texto, archivo, idea, bullets) en un documento de Word **o** una presentación de PowerPoint con la identidad visual oficial del Tec, listos para entregar al profesor.

## Decide primero: documento o presentación

| El usuario quiere… | Usa… |
|---|---|
| Reporte, ensayo, tarea, informe, práctica, evidencia escrita, portafolio, paper | **`.docx`** — sigue la sección "Flujo Word" |
| Exposición de equipo, defensa de proyecto, pitch, slides, deck, presentación visual | **`.pptx`** — sigue la sección "Flujo PowerPoint" |
| Ambos (ej. "tarea + slides para presentarla") | Genera los dos archivos, uno tras otro, reutilizando los mismos datos institucionales |

Si no es obvio, **pregúntalo** con `AskUserQuestion`.

---

## Datos institucionales (siempre obligatorios)

Antes de generar **cualquier** entregable, asegúrate de tener estos datos. Si falta alguno, pregúntalo (idealmente con `AskUserQuestion`, máx. 4 preguntas a la vez):

| Dato | Ejemplo |
|------|---------|
| **Título** | "Reporte de Laboratorio 3: Filtros pasivos" |
| **Materia** | "Análisis de Circuitos" |
| **Profesor(a)** | "Dr. Ramón Martínez Vázquez" |
| **Fecha** | "Monterrey, N.L., a 27 de abril de 2026" (formato largo en español; usar la fecha de hoy si no se especifica otra) |
| **Modalidad** | `individual` o `grupal` |
| **Alumno(s)** | Nombre completo + matrícula (`A` + 8 dígitos). Una persona si individual, varias si grupal. |

Datos opcionales pero útiles:
- **Subtítulo**, **Campus**, **Nombre del equipo** (sólo grupal).

**Regla clave:** la modalidad cambia la portada en ambos formatos. Pregunta primero individual o grupal, y según la respuesta pide los datos correspondientes:
- *Individual*: nombre + matrícula del alumno.
- *Grupal*: número de integrantes y luego nombre + matrícula de cada uno (más, opcionalmente, nombre del equipo).

Si el usuario subió un documento con el contenido pero sin estos datos, pregunta sólo lo que falte.

**Nunca inventes nombres ni matrículas.** Si el usuario insiste en seguir adelante sin algún dato, deja un placeholder visible (`[Nombre completo]` / `[A01234567]`) para que lo complete a mano.

---

## Flujo Word (.docx)

### 1. Convertir contenido a Markdown si es necesario

El script acepta el contenido en **Markdown** (`contenido_md`) o como **ruta a archivo** (`contenido_path`):

- Markdown directo: úsalo tal cual.
- `.docx` o `.txt`: convierte con `pandoc input.docx -o /tmp/contenido.md`. Limpia artefactos.
- Texto plano: úsalo o ayuda a estructurarlo añadiendo `# Título`, `## Sección`, listas, tablas.
- Ideas sueltas: redacta tú el contenido en Markdown siguiendo lo que el usuario indicó. Confirma antes de generar si hay margen para malinterpretar.

Markdown soportado: headings `#`–`###`, **negrita**, *cursiva*, `código`, listas con viñeta y numeradas, tablas Markdown (`| col | col |`), línea horizontal `---`. **No** soporta imágenes embebidas ni bloques `` ``` `` (renderizan como texto plano).

### 2. Construir el JSON

```json
{
  "titulo": "Reporte de Laboratorio 3: Filtros pasivos",
  "subtitulo": "Análisis en frecuencia",
  "materia": "Análisis de Circuitos",
  "profesor": "Dr. Ramón Martínez Vázquez",
  "campus": "Campus Monterrey",
  "fecha": "Monterrey, N.L., a 27 de abril de 2026",
  "modalidad": "grupal",
  "equipo_nombre": "Equipo 2",
  "alumnos": [
    {"nombre": "Luis Fernando Franco González", "matricula": "A01234567"},
    {"nombre": "María Elena Ruiz Pérez", "matricula": "A01876543"}
  ],
  "contenido_md": "# Introducción\n\nEste reporte ...",
  "output": "/Users/.../Documents/Reporte_Lab3.docx"
}
```

### 3. Ejecutar

```bash
pip install python-docx --break-system-packages -q
python <skill-path>/scripts/build_tec_docx.py /tmp/config.json
```

### 4. Validar visualmente

Convierte a PDF y revisa portada + una página de cuerpo:

```bash
soffice --headless --convert-to pdf /ruta/del.docx --outdir /tmp/
pdftoppm -jpeg -r 110 /tmp/del.pdf /tmp/preview_page
```

Lee `preview_page-1.jpg`, `preview_page-2.jpg` y revisa: logo limpio en azul institucional, título cabe en máximo 2 líneas, alumnos completos, headings azules, tabla con encabezado azul + texto blanco, pie de página sin traslapes. Corrige y vuelve a generar si hace falta.

### 5. Entregar

Copia a la carpeta del usuario y comparte con `present_files` o link `computer://`. Cierre breve.

---

## Flujo PowerPoint (.pptx)

### 1. Decide el "tipo" de presentación

El JSON acepta un campo opcional `tipo` que ayuda al modelo a sugerir el largo y mezcla de slides; no afecta el render. Tres tipos manejados:

| `tipo` | Caso típico | Largo sugerido | Mezcla recomendada |
|--------|-------------|----------------|--------------------|
| `exposicion` | Exposición de equipo en clase (10-20 min) | 8-15 slides | cover + agenda + 2-4 secciones, cada una con 1-3 content slides + conclusiones + closing |
| `defensa` | Defensa de proyecto / final (20-40 min) | 18-30 slides | cover + agenda + 4-6 secciones (introducción, marco teórico, metodología, resultados, discusión, conclusiones) con 2-4 content/two_column/stat por sección + closing |
| `pitch` | Pitch corto (3-5 min) | 5-8 slides | cover + 1 stat o quote inicial + 2-3 content cortos + 1 stat de cierre + closing. Pocas palabras, mucho impacto. |

Si el usuario no dice qué tipo es, pregúntalo o deduce del prompt ("exposición de equipo" → exposicion).

### 2. Estructura del JSON

```json
{
  "titulo": "Sistema de Riego Inteligente",
  "subtitulo": "Etapa 2 — Validación de sensores",
  "materia": "Tópicos selectos de IoT",
  "profesor": "Dra. Ana Patricia Salazar",
  "campus": "Campus Monterrey",
  "fecha": "Monterrey, N.L., a 27 de abril de 2026",
  "modalidad": "grupal",
  "equipo_nombre": "Equipo 4 — HydroTec",
  "alumnos": [
    {"nombre": "...", "matricula": "..."}
  ],
  "tipo": "exposicion",
  "incluir_cover": true,
  "incluir_closing": true,
  "closing_texto": "¡Gracias!",
  "slides": [
    {"layout": "agenda", "items": ["Problema", "Solución", "Resultados"]},
    {"layout": "section", "titulo": "Problema", "numero": "01", "subtitulo": "..."},
    {"layout": "content", "titulo": "Contexto", "bullets": ["a", "b", "c"]},
    {"layout": "two_column", "titulo": "Antes / Después",
      "left":  {"titulo": "Antes", "bullets": ["..."]},
      "right": {"titulo": "Después", "bullets": ["..."]}},
    {"layout": "stat", "numero": "94 %", "descripcion": "de eficiencia obtenida", "fondo_azul": false},
    {"layout": "quote", "texto": "Frase memorable.", "autor": "Persona"},
    {"layout": "conclusiones", "titulo": "Lo que nos llevamos", "bullets": ["...", "..."]}
  ],
  "output": "/Users/.../Documents/expo_riego.pptx"
}
```

### 3. Layouts disponibles

Los layouts están diseñados para cubrir 95 % de las exposiciones académicas. Son:

| Layout | Para qué sirve | Campos clave |
|--------|----------------|---------------|
| `cover` | Portada (auto-generada desde metadatos top-level si `incluir_cover: true`). No se incluye en `slides`. | (auto) |
| `agenda` | Tabla de contenidos con numeración 01–0N. | `titulo` (default "Agenda"), `items` (lista de strings) |
| `section` | Separador de sección con fondo Azul Tec, título grande blanco, número de sección a la izquierda. Úsalo para abrir cada sección mayor. | `titulo`, `numero` (ej. "01"), `subtitulo` opcional |
| `content` | Slide blanco con título azul arriba y bullets o texto en el cuerpo. Workhorse de cualquier presentación. | `titulo`, `bullets` (lista) **o** `texto` (string) |
| `two_column` | Dos columnas: comparaciones, antes/después, ventajas/desventajas. Cada columna puede tener `titulo` + `bullets`/`texto`, o ser una imagen (`{"imagen": "/ruta/img.png"}`). | `titulo`, `left`, `right` |
| `stat` | Número o porcentaje gigante con descripción debajo. Ideal para pitches y resultados clave. Pásale `"fondo_azul": true` para fondo Azul Tec con número blanco. | `numero` (string), `descripcion`, `fondo_azul` opcional |
| `quote` | Cita en grande, autor abajo. Para abrir/cerrar secciones con impacto. | `texto`, `autor` opcional |
| `conclusiones` | Variante de `content` con etiqueta "CONCLUSIONES" arriba. Úsalo en el cierre lógico antes del slide de gracias. | `titulo`, `bullets` |
| `closing` | Slide final con fondo Azul Tec y "¡Gracias!" o texto que tú elijas. Auto-generado si `incluir_closing: true`. No se incluye en `slides`. | (auto, controlado por `closing_texto`) |

**Regla:** un slide bien hecho tiene **una sola idea principal**. Si te cuesta resumirlo en el `titulo`, divide en dos slides.

### 4. Ejecutar

```bash
pip install python-pptx --break-system-packages -q
python <skill-path>/scripts/build_tec_pptx.py /tmp/config.json
```

### 5. Validar visualmente

```bash
soffice --headless --convert-to pdf /ruta/de.pptx --outdir /tmp/
pdftoppm -jpeg -r 90 /tmp/de.pdf /tmp/preview
```

Lee al menos: la portada, un slide de section, un content y el closing. Revisa:
- Logo no se superpone con texto (área de protección).
- Logo blanco (calado) sobre fondo azul; logo azul sobre fondo blanco.
- Título cabe en su caja y no se corta.
- Bullets no se desbordan abajo (recomendable ≤ 6 bullets de ≤ 12 palabras cada uno).
- Stats grandes están centrados.

### 6. Entregar

Igual que el flujo Word: copia al folder del usuario, link `computer://`, cierre breve.

---

## Reglas de identidad visual (no negociables, aplican a docx y pptx)

Estas reglas vienen del *Manual de Identidad Tec de Monterrey 2017* y se respetan siempre. Detalles completos en [`references/brand.md`](references/brand.md).

1. **Color institucional Azul Tec `#0039A6`** (Pantone 286, RGB 0/57/166) es el color primario. Úsalo para títulos de portada, headings de cuerpo, encabezado de tabla, fondo de section dividers y números grandes en stats. Nunca lo cambies de tono ni le apliques degradados, sombras o transparencia.
2. **Tipografía Arial** en todo el documento (Regular, Bold, Italic, Bold Italic). El manual designa Neue Haas Grotesk como tipografía primaria del Tec, pero **Arial es la tipografía secundaria oficial "para uso de escritorio cuando Neue Haas Grotesk no esté disponible"** (manual §2.17) — y Word/PowerPoint no incluyen Neue Haas Grotesk por defecto, así que Arial es lo correcto aquí. Lo confirma la papelería oficial (hoja carta §2.27: "Cuerpo del mensaje: Arial Regular 10/12 puntos") y la firma electrónica (§2.34: "Arial Regular 12 puntos"). No sustituir por Calibri, Times, Comic Sans ni ninguna otra fuente.
3. **Logotipo institucional** (no el Escudo): usar la versión horizontal en azul (`assets/logo-horizontal-azul.png`) sobre fondo blanco. Sólo cambiar a la vertical si el espacio horizontal es muy estrecho. Sólo usar la versión blanca (calada) sobre fondos azules/oscuros (section dividers y closing slides). Mantener un área de protección equivalente a la mitad de la altura del isotipo (la antorcha) alrededor del logo.
4. **No alterar el logo:** no rotarlo, no cambiarle los colores, no añadir contorno/sombra/relieve, no abreviarlo ("TdM", "ITESM"), no recortarlo, no enmarcarlo en una figura.
5. **Datos institucionales obligatorios** en toda portada (docx y pptx): título, materia, profesor(a), fecha, modalidad con nombre(s) y matrícula(s).
6. **Bloque de alumnos no puede ir vacío.** Si el usuario no proporcionó nombres, deja un placeholder visible (`[Nombre completo]` / `[A01234567]`) para que lo complete, en vez de inventar datos.

Más detalles (paleta gris secundaria, tamaños mínimos del logo, anti-patrones específicos, distinción Escudo vs Logotipo) en [`references/brand.md`](references/brand.md).

---

## Cuándo NO usar esta skill

- El entregable es para una universidad que no es el Tec → no apliques esta skill (no uses logos del Tec en otros contextos).
- El usuario quiere un **diploma, certificado o constancia oficial firmado por el Tec** → esos documentos llevan el **Escudo** (no el Logotipo Institucional) en color Pantone 281, y están reservados a Servicios Escolares, Educación Continua o Rectoría. No es un entregable de alumno y esta skill no debe usarse para ese propósito. Más detalle en [`references/brand.md`](references/brand.md) sección 0.
- El usuario quiere un material promocional formal del Tec (folleto institucional, banner de campus, material publicitario) → esta skill produce entregables de alumno; los materiales institucionales pasan por la Vicepresidencia de Comunicación y Mercadotecnia del Tec.

---

## Estructura de la skill

```
tec-monterrey-docs/
├── SKILL.md                 ← este archivo
├── references/
│   └── brand.md             ← detalles completos de identidad visual del Tec
├── assets/
│   ├── logo-horizontal-azul.png       ← versión primaria sobre fondo claro
│   ├── logo-horizontal-blanco.png     ← sobre fondos azules/oscuros
│   ├── logo-horizontal-negro.png      ← una tinta
│   ├── logo-vertical-azul.png         ← cuando el espacio horizontal es muy estrecho
│   ├── logo-vertical-blanco.png
│   └── logo-vertical-negro.png
└── scripts/
    ├── build_tec_docx.py    ← genera Word con portada + cuerpo Markdown
    └── build_tec_pptx.py    ← genera PowerPoint con todos los layouts (cover, agenda, section, content, two_column, stat, quote, conclusiones, closing)
```
