# Identidad visual Tec de Monterrey — referencia rápida

Este archivo concentra los datos del *Manual de Identidad Tec de Monterrey 2017* (126 páginas) y la *Guía del Logotipo 2017* (17 páginas) que se necesitan para producir entregables académicos. Cuando alguna decisión de diseño no esté aquí, prevalece el manual original.

---

## 0. Distinción importante: Escudo vs Logotipo Institucional

El Tec tiene **dos marcas distintas**, con usos y colores diferentes:

| Marca | Qué es | Color oficial | Cuándo se usa |
|-------|--------|---------------|---------------|
| **Escudo** | El sello clásico (libro, antorcha, ramas, "Tecnológico de Monterrey" en círculo) | Pantone Color Bridge **281** (azul más oscuro) | Documentos institucionales formales firmados por consejo, presidente, rector, vicerrector o director de campus (diplomas oficiales, certificados, títulos). |
| **Logotipo Institucional** | El isotipo moderno (antorcha estilizada con cinco flamas en círculo) + signatura "Tecnológico de Monterrey" | Pantone Color Bridge **286**, RGB 0/57/166, Hex `#0039A6` | Todo lo demás: comunicaciones académicas, eventos estudiantiles, papelería diaria, **entregables de alumnos**, materiales promocionales, web, correo. |

**Esta skill produce entregables de alumnos**, así que **siempre** usa el **Logotipo Institucional** (los archivos en `assets/logo-horizontal-*` y `assets/logo-vertical-*`). El Escudo está reservado a documentos firmados por autoridades del Tec y no debe aparecer en tareas, reportes o ensayos.

---

## 1. Color institucional

Color del **Logotipo** (que es el que usamos):

| Color | Pantone | CMYK | RGB | HEX |
|-------|---------|------|-----|-----|
| **Azul Tec** (primario) | Pantone 286 C / Color Bridge | C100 M72 Y0 K0 | 0, 57, 166 | `#0039A6` |
| Negro institucional | Pantone Black | C0 M0 Y0 K100 | 0, 0, 0 | `#000000` |
| Blanco | — | C0 M0 Y0 K0 | 255, 255, 255 | `#FFFFFF` |

Color del **Escudo** (sólo referencia, no se usa en esta skill):

| Color | Pantone | HEX aproximado |
|-------|---------|----------------|
| Azul Escudo | Pantone Color Bridge **281** | ≈ `#1A2D5C` |

**Reglas:**

- El azul Tec del Logotipo `#0039A6` es **el color primario y debe usarse como primera opción**. Negro es alternativa para impresión a una tinta; blanco (calado) sólo va sobre fondos oscuros con suficiente contraste.
- Nunca alterar el porcentaje del color (ni mezclar, ni degradar, ni aplicar transparencia).
- Para fondos de color: cualquier tono que dé contraste, **excepto rojo y amarillo** (asemejan a otras instituciones).
- El manual sugiere paletas de fondos en azul (Pantone 072, 2755, 294, Reflex Blue, 280, 273, 286, 2735, 2745, 541, 281) y gris (Pantone 423-432, Cool Gray 8-11) cuando se necesita un fondo de color institucional, pero **para entregables académicos basta con fondo blanco**.

Paleta complementaria sugerida para acentos sutiles en gris (compatible con el manual):

| Uso | HEX |
|-----|-----|
| Gris texto secundario | `#4A4A4A` |
| Gris muy claro / fondo | `#F2F2F2` |
| Línea divisoria suave | `#D9D9D9` |

---

## 2. Tipografía

El Tec tiene una jerarquía tipográfica de **cuatro fuentes** (capítulos 2.16–2.19 del manual):

| Nivel | Fuente | Cuándo se usa según el manual |
|-------|--------|-------------------------------|
| **Primaria Sans Serif** | **Neue Haas Grotesk Disp / Text** | Toda comunicación profesional del Tec (folletos, publicaciones, materiales producidos por diseñadores). Disp para encabezados/títulos, Text para cuerpo. |
| **Secundaria Sans Serif** | **Arial** | *"Para escribir correos electrónicos. Este tipo de letra tiene el propósito de utilizarse para uso de escritorio y no para materiales producidos profesionalmente. **En casos en donde Neue Haas Grotesk no esté disponible, debe usarse la tipografía secundaria Sans Serif Arial.**"* (Manual §2.17) |
| **Primaria Serif** | **Minion Pro** | Alternativa cuando hay grandes áreas de texto, en publicaciones profesionales. |
| **Secundaria Serif** | **Georgia** | Alternativa de escritorio cuando no se cuenta con Minion Pro. |

**Para esta skill (entregables de alumnos hechos en Word) la fuente correcta es Arial.** El propio manual designa Arial como la tipografía oficial para uso de escritorio cuando Neue Haas Grotesk no está disponible — y Word no incluye Neue Haas Grotesk por defecto. La papelería oficial del Tec (hoja carta, capítulo 2.27) y la firma electrónica (capítulo 2.34) **especifican Arial Regular** para el cuerpo del mensaje, así que estamos exactamente en la práctica oficial.

Pesos aprobados de Arial: **Regular, Italic, Bold, Bold Italic**. No se debe sustituir por Calibri, Times, Comic Sans ni ninguna otra fuente.

### Tamaños de referencia (adaptados a entregables académicos tamaño carta)

Tomados del capítulo 2.27 (Hoja carta) y capítulo 3 (Diplomas), adaptados:

| Elemento | Estilo | Tamaño |
|----------|--------|--------|
| Título del documento (portada) | Arial Bold | 32 pt, Azul Tec |
| Subtítulo / nombre de materia (portada) | Arial Regular | 16 pt, negro |
| Bloque de datos del alumno (portada) | Arial 12 pt, Bold para etiquetas | 12 pt |
| H1 dentro del cuerpo | Arial Bold | 18 pt, Azul Tec |
| H2 dentro del cuerpo | Arial Bold | 14 pt, Azul Tec |
| H3 dentro del cuerpo | Arial Bold Italic | 12 pt, negro |
| Cuerpo de texto | Arial Regular | **10–12 pt** (la papelería oficial usa 10/12), interlineado 1.15, justificado |
| Citas / pies de imagen | Arial Italic | 10 pt, gris `#4A4A4A` |
| Encabezado y pie de página | Arial Regular | 9 pt, gris `#4A4A4A` |
| Tablas — encabezado | Arial Bold blanco | 11 pt, fondo Azul Tec |
| Tablas — celdas | Arial Regular | 10–11 pt |

---

## 3. Logotipo

### Versiones disponibles (en `assets/`)

| Archivo | Cuándo usar |
|---------|-------------|
| `logo-horizontal-azul.png` | **Versión primaria.** Encabezado, portada, footer sobre fondo claro. |
| `logo-horizontal-negro.png` | Impresión a una tinta o cuando el azul no se reproduce bien. |
| `logo-horizontal-blanco.png` | Sobre fondos azules, negros o grises oscuros. |
| `logo-vertical-azul.png` | Cuando el espacio horizontal es muy estrecho (≤ 3 cm de ancho). |
| `logo-vertical-blanco.png` | Vertical sobre fondo oscuro. |
| `logo-vertical-negro.png` | Vertical a una tinta. |

### Tamaños mínimos

- Horizontal impreso: **0.5 cm de alto** mínimo (idealmente ≥ 1.2 cm en portada).
- Horizontal digital: **25 px de alto** mínimo.
- Vertical impreso: **1.5 cm de alto** mínimo.
- Vertical digital: **75 px de alto** mínimo.

Tamaños mínimos incluyendo área de protección: 100 px / 2 cm horizontal; 120 px / 2.4 cm vertical.

### Área de protección

Reservar alrededor del logo un margen libre de texto u otros elementos equivalente a **la mitad de la altura del símbolo** (la antorcha). En la práctica, dejar un cuadrado de aire del tamaño del isotipo alrededor del logo.

### Posición en la página (referencia: hoja carta oficial, manual §2.27)

La hoja carta institucional del Tec coloca el Logotipo **horizontal centrado en la parte superior**, a 2 cm del borde superior, con 1.3 cm de aire hasta la primera línea de contenido. Márgenes: 2.7 cm izquierdo, 3 cm derecho, 3 cm inferior. Esta skill aplica esta misma lógica en la **portada** del entregable. En las páginas siguientes, por economía de espacio, el logo va **alineado a la izquierda** en el encabezado (con la línea divisoria azul abajo), lo cual no contradice el manual — el manual no especifica encabezado para hoja carta de varias páginas, así que esta es una extensión razonable.

### Lo que NUNCA hay que hacer

Tomado del capítulo 2 del manual de logotipo, en particular para entregables:

- No distorsionar, no rotar, no reescalar de forma no proporcional.
- No cambiar los colores ni aplicar degradados, sombras, bisel, relieve, contorno o transparencia.
- No abreviar ("TdM", "ITESM", "Tec MTY") ni recrear las letras.
- No modificar el orden de elementos ni separar la antorcha de la signatura.
- No combinar el logo con otra marca (en entregables, sólo el logo del Tec) ni encerrarlo en una figura.
- No colocar el logo sobre fotografías recargadas, fondos rojos o amarillos.
- No usar el logo en señalización, basureros, identificación de equipos, tapetes o gráficos de piso (no aplica a entregables digitales pero por completitud).

---

## 4. Layout para entregables académicos

Estos lineamientos no salen literalmente del manual (que cubre diplomas oficiales, hoja carta y materiales promocionales) sino que son una **adaptación coherente con la identidad** para entregables de alumnos. Mantienen el espíritu del manual: limpios, formales, jerarquía clara, mucho espacio en blanco. Donde es posible me apego a la hoja carta oficial (§2.27).

### Página y márgenes

- Tamaño: Carta (8.5 × 11 in / 21.59 × 27.94 cm). Mismo del manual.
- Márgenes: 2.54 cm (1") en los cuatro lados (cercano a los 2.7/3 cm de la hoja carta oficial). Pueden bajar a 2.0 cm si hay mucho contenido.

### Encabezado en todas las páginas (excepto portada)

- Logo horizontal azul a la **izquierda**, ~1 cm de alto.
- Línea divisoria horizontal Azul Tec de 1 pt **debajo** del encabezado.
- Opcional a la derecha: nombre de la materia en Arial Regular 9 pt, gris.

### Pie de página en todas las páginas

- Pie izquierdo: nombre del alumno (o "Equipo: ...") en Arial Regular 9 pt gris.
- Pie centro: número de página "Página X de Y" en Arial Regular 9 pt gris.
- Pie derecho: fecha en Arial Regular 9 pt gris.

### Portada

Estructura recomendada (de arriba a abajo):

1. **Logo horizontal azul centrado**, ~2 cm de alto, con su área de protección. (Misma posición que la hoja carta oficial.)
2. Espacio (~3 cm).
3. **Título del documento** en Arial Bold 32 pt, color Azul Tec, centrado. Hasta 2 líneas.
4. Subtítulo opcional en Arial Regular 16 pt, negro, centrado.
5. Espacio (~2 cm).
6. Bloque institucional, centrado, Arial 12 pt:
   - Materia en Arial Bold
   - Profesor(a) precedido por la etiqueta "Profesor(a):" en Arial Regular
   - Campus opcional
7. Espacio (~3 cm).
8. **Bloque de alumnos**, centrado, Arial 12 pt:
   - Si es **individual**: una línea con `Nombre completo` en Arial Bold y debajo `Matrícula: A01234567` en Arial Regular.
   - Si es **grupal**: una tabla sin bordes con dos columnas (`Nombre`, `Matrícula`), encabezado Arial Bold blanco sobre fondo Azul Tec, filas Arial Regular. Una fila por integrante. Antes de la tabla, una etiqueta "Equipo X" en Arial Bold 14 pt, Azul Tec.
9. Espacio flexible que empuje el siguiente bloque al pie.
10. **Fecha** en la parte baja de la portada, formato largo en español: `Monterrey, N.L., a 27 de abril de 2026`. Arial Italic 12 pt, centrado.

### Cuerpo del documento

- Primera página de contenido empieza después de un salto de página.
- Encabezados con la jerarquía descrita en la sección de Tipografía.
- Espaciado antes de H1: 18 pt; después: 6 pt.
- Texto justificado, primera línea sin sangría.
- Listas con viñetas circulares (•) o numeradas; sangría de 0.5 cm.
- Tablas con encabezado azul + texto blanco; filas alternadas opcionales en gris muy claro `#F2F2F2`.
- Imágenes centradas con caption en Arial Italic 10 pt gris debajo, "Figura N. ...".

---

## 5. Datos que el documento siempre debe llevar

Todo entregable producido con esta skill **siempre** debe mostrar:

1. **Título del documento** (portada).
2. **Materia** (portada y opcionalmente encabezado).
3. **Profesor(a)** (portada).
4. **Fecha** (portada y pie de página).
5. **Modalidad: individual o grupal**, con
   - Nombre completo y matrícula del alumno (individual), o
   - Nombre + matrícula de cada integrante del equipo (grupal).

Si alguno de estos datos no fue proporcionado por el usuario, **preguntar antes de generar el documento**. El bloque de alumnos no puede ir vacío ni con texto inventado; en último caso, dejar plantilla con `[Nombre completo]` / `[A01234567]` para que el alumno la complete.

---

## 6. Formato de matrícula del Tec

Las matrículas del Tec siguen el patrón `A` + 8 dígitos (ej. `A01234567`). Si el usuario da algo distinto (por ejemplo "01234567" o "L01234567"), aceptarlo como válido pero conservar el formato exactamente como lo dio.

---

## 7. Formato de fecha

Por defecto en español, formato largo: `Ciudad, Estado, a DD de mes de AAAA`. Ejemplo: `Monterrey, N.L., a 27 de abril de 2026`. Si el usuario pide otro formato (corto, ISO), respetarlo. La hoja carta oficial usa este mismo formato (ej. `México, D.F., a 10 de diciembre de 2016`).

---

## 8. Aplicaciones que NO cubre esta skill (referencia)

El manual cubre muchas aplicaciones que esta skill NO genera. Si en el futuro hay que extenderla, aquí queda el mapa:

- Tarjeta de presentación (§2.24): 9 × 5 cm, Neue Haas Grotesk Text 75 / 56 / 55, colores Pantone 286 + Negro.
- Sobres carta, oficio, media carta, bolsa (§2.28-2.30): mismas tipografías y colores.
- Domicilios institucionales (§2.31): predeterminados por campus, no inventar.
- Firma electrónica (§2.34): Arial Regular 12 pt cuerpo, Arial Negrillas 14 pt nombre en azul `#0039A6`.
- Folletos / portadas (§2.39): logo en posición prominente, fondos sólidos de color con buen contraste permitidos (naranja, azul claro, verde han salido en ejemplos).
- Pendones, banderas, uniformes, vehículos, artículos promocionales (§2.41-§2.55): mantener proporciones y colores oficiales.
- Diplomas, certificados, constancias (capítulo 3): usan **Escudo** (Pantone 281), no Logotipo. Reservados a Educación Continua, Servicios Escolares, etc. **No son entregables de alumno**, no aplica esta skill.
