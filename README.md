# Tec de Monterrey — Claude Skill para entregables académicos

![versión](https://img.shields.io/badge/versión-v1.0.0-0039A6)
![formato](https://img.shields.io/badge/formato-.skill-0039A6)
![licencia](https://img.shields.io/badge/licencia-MIT-0039A6)

Una **Claude Skill** que convierte cualquier idea, archivo o texto en un entregable académico del Tec de Monterrey con identidad visual oficial: Word (`.docx`) o PowerPoint (`.pptx`), listo para enviar al profesor. Aplica el Azul Tec `#0039A6`, tipografía Arial y el logotipo institucional siguiendo el *Manual de Identidad Tec de Monterrey 2017*.

Está hecha para alumnos y profesores del Tec que pierden tiempo cada semana peleándose con plantillas de Word, márgenes en PowerPoint y dónde va el logo. Le das tu contenido (Markdown, texto, archivo, ideas) y la skill arma la portada institucional, redacta el cuerpo o las slides con los layouts oficiales, y te entrega el archivo final.

## Demo

![Portada Word](docs/screenshots/portada_docx.png)
![Portada PPTX](docs/screenshots/portada_pptx.png)
![Slide stat](docs/screenshots/slide_stat.png)

> Agrega capturas reales aquí — los `EJEMPLO_*.docx` y `EJEMPLO_*.pptx` en la carpeta del autor sirven como base.

## Instalación

### Cowork (claude.ai)

1. Descarga `dist/tec-monterrey-docs.skill` de este repo (o el asset de [Releases](https://github.com/LFFranco00/tec-monterrey-docs-skill/releases/latest)).
2. En Cowork, ve a **Skills** → **Save skill** y suelta el archivo.
3. Listo: la skill se activa sola cuando detecta contexto académico Tec.

### Claude Code

```bash
# opción A — clonar el repo
git clone https://github.com/LFFranco00/tec-monterrey-docs-skill.git
claude skill install ./tec-monterrey-docs-skill/tec-monterrey-docs

# opción B — instalar desde el .skill empaquetado
claude skill install ./tec-monterrey-docs-skill/dist/tec-monterrey-docs.skill
```

### Link directo de descarga

El `.skill` también está como asset en cada release:

```
https://github.com/LFFranco00/tec-monterrey-docs-skill/releases/download/v1.0.0/tec-monterrey-docs.skill
```

## Uso

Tres prompts realistas que activan la skill:

**1. Reporte de laboratorio (Word, equipo de 3)**

> *"Necesito el reporte del Lab 3 de Análisis de Circuitos. Es para el Dr. Martínez, equipo de 3 personas, te paso mis notas en Markdown. Haz portada con identidad del Tec."*

→ La skill pregunta los nombres + matrículas faltantes, arma la portada institucional con Azul Tec y logo horizontal, convierte tus notas a `.docx` con headings azules, listas y tablas. **Salida:** `Reporte_Lab3_Filtros.docx`.

**2. Ensayo individual (Word)**

> *"Tengo que entregar un ensayo de Pensamiento Crítico para mañana, materia con la Dra. Solís. Lo redacto yo, sólo necesito el formato del Tec."*

→ La skill pide título, fecha y tu matrícula, pega tu contenido en el cuerpo del documento y entrega un `.docx` listo. **Salida:** `Ensayo_IA_Educacion.docx`.

**3. Defensa de proyecto (PowerPoint, 18+ slides)**

> *"Es la defensa final de mi proyecto de IoT, la Dra. Salazar pide 25 minutos. Equipo de 3, tipo defensa. Aquí tienes los datos del experimento, arma el deck."*

→ La skill detecta `tipo: defensa`, propone agenda con 4-6 secciones (intro, marco, metodología, resultados, conclusiones), genera section dividers azules, slides de stat con números grandes, two-column para comparaciones y closing institucional. **Salida:** `defensa_HydroTec.pptx`.

## Layouts y formatos soportados

### Word (`.docx`)

- **Portada institucional:** logo horizontal azul, título, subtítulo, materia, profesor(a), campus, fecha, modalidad (individual o grupal con todos los nombres + matrículas).
- **Encabezado y pie** automáticos en cada página.
- **Markdown → docx** con: headings `#`–`###` en Azul Tec, listas con viñeta y numeradas, **negrita**, *cursiva*, `código`, tablas Markdown con encabezado azul + texto blanco, línea horizontal `---`.
- Tipografía Arial en todo el documento.

### PowerPoint (`.pptx`) — 9 layouts

| Layout | Para qué sirve |
|---|---|
| `cover` | Portada institucional auto-generada desde los metadatos. |
| `agenda` | Tabla de contenidos numerada 01–0N. |
| `section` | Separador de sección con fondo Azul Tec, número grande y título blanco. |
| `content` | Workhorse: título azul + bullets o párrafo. |
| `two_column` | Dos columnas para antes/después, ventajas/desventajas, comparaciones. |
| `stat` | Número o porcentaje gigante con descripción debajo (con o sin fondo azul). |
| `quote` | Cita en grande, autor opcional. |
| `conclusiones` | Variante de `content` con etiqueta "CONCLUSIONES" arriba. |
| `closing` | Slide final con fondo Azul Tec y "¡Gracias!" o el texto que elijas. |

Tres "tipos" sugeridos según el caso:

| `tipo` | Caso típico | Largo sugerido |
|---|---|---|
| `exposicion` | Exposición de equipo en clase (10-20 min) | 8-15 slides |
| `defensa` | Defensa de proyecto / final (20-40 min) | 18-30 slides |
| `pitch` | Pitch corto (3-5 min) | 5-8 slides |

## Estructura del repo

```
tec-monterrey-docs-skill/
├── README.md
├── LICENSE                         ← MIT + aviso de assets de terceros
├── CHANGELOG.md
├── .gitignore
├── tec-monterrey-docs/             ← la skill desempaquetada
│   ├── SKILL.md                    ← instrucciones para Claude
│   ├── references/
│   │   └── brand.md                ← detalles completos de identidad visual
│   ├── assets/                     ← 6 logos PNG del Tec (horizontal/vertical × azul/blanco/negro)
│   ├── scripts/
│   │   ├── build_tec_docx.py
│   │   └── build_tec_pptx.py
│   └── evals/
│       └── evals.json
├── dist/
│   └── tec-monterrey-docs.skill    ← skill empaquetada lista para instalar
└── examples/
    ├── individual_ensayo.json
    ├── grupal_reporte.json
    └── grupal_presentacion.json
```

## Cómo modificar o extender la skill

1. Clona el repo.
2. Edita los archivos dentro de `tec-monterrey-docs/` (SKILL.md, scripts, assets…).
3. Re-empaqueta el `.skill`:

   ```bash
   # con el skill-creator de Anthropic instalado en Claude Code
   python -m scripts.package_skill ./tec-monterrey-docs

   # alternativa manual: zip recursivo (sin metadatos macOS)
   cd tec-monterrey-docs && zip -r ../dist/tec-monterrey-docs.skill . -x "*.DS_Store" "__pycache__/*"
   ```

4. Reinstala el `.skill` y verifica con un prompt de prueba.

Los ejemplos en `examples/` se pueden correr directamente para validar:

```bash
pip install python-docx python-pptx --break-system-packages -q
python tec-monterrey-docs/scripts/build_tec_docx.py examples/individual_ensayo.json
python tec-monterrey-docs/scripts/build_tec_pptx.py examples/grupal_presentacion.json
```

## Créditos

Identidad visual basada en el *Manual de Identidad Tec de Monterrey 2017*, documento público del Tecnológico de Monterrey. Los layouts, paleta y tipografía se construyeron siguiendo las secciones §2.17 (tipografía secundaria Arial), §2.27 (papelería oficial) y §2.34 (firma electrónica).

Skill desarrollada por **Luis Fernando Franco González** como herramienta de productividad para alumnos del Tec.

## Licencia

El **código y configuración** de esta skill (scripts, SKILL.md, JSONs de ejemplo, README) se distribuyen bajo licencia **MIT** — ver [LICENSE](LICENSE).

> **Nota sobre los logos en `tec-monterrey-docs/assets/`:** las 6 imágenes PNG del logotipo institucional son **propiedad del Tecnológico de Monterrey (ITESM)**. Se incluyen en este repositorio **únicamente para que alumnos y profesores del Tec produzcan entregables académicos institucionales** con la identidad visual oficial, conforme al *Manual de Identidad Tec de Monterrey 2017*. No deben extraerse ni reutilizarse fuera de ese contexto.
