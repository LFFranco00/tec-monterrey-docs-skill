#!/usr/bin/env python3
"""
build_tec_docx.py — Genera un .docx con la identidad visual del Tec de Monterrey.

Uso:
    python build_tec_docx.py config.json

donde config.json es un archivo con la siguiente estructura:

{
  "titulo": "Título del entregable",
  "subtitulo": "Subtítulo opcional",          // opcional
  "materia": "Nombre de la materia",
  "profesor": "Nombre del profesor",
  "fecha": "Monterrey, N.L., a 27 de abril de 2026",  // texto que aparece en portada
  "modalidad": "individual",                  // "individual" o "grupal"
  "alumnos": [
    {"nombre": "Luis Fernando Franco", "matricula": "A01234567"}
    // ...una entrada si modalidad=individual; varias si grupal
  ],
  "equipo_nombre": "Equipo 4",                // opcional, sólo si modalidad=grupal
  "campus": "Campus Monterrey",               // opcional, va en encabezado/pie
  "contenido_md": "# Introducción\n\nTexto en Markdown..."  // contenido del cuerpo
  // alternativamente:
  // "contenido_path": "ruta/a/contenido.md"
  "output": "ruta/de/salida.docx",            // opcional; default: <titulo>.docx
  "assets_dir": "ruta/a/assets/"              // opcional; default: ../assets relativo al script
}

El script aplica:
- Tipografía Arial en todo el documento.
- Color institucional Azul Tec (#0039A6) en títulos, headings y encabezados de tabla.
- Logo horizontal azul en portada, encabezado de cada página.
- Pie de página con nombre(s), número de página y fecha.
- Bloque de portada con título, materia, profesor, alumno(s) y fecha.
- Conversión de Markdown del cuerpo a párrafos/headings/listas/tablas.

Requiere: python-docx  (pip install python-docx --break-system-packages)
Opcional: markdown-it-py para parseo más rico (si está instalado se usa).
"""

import argparse
import json
import os
import re
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor, Emu, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn, nsmap
    from docx.oxml import OxmlElement
    from docx.enum.section import WD_SECTION
except ImportError:
    sys.stderr.write(
        "ERROR: python-docx no está instalado.\n"
        "Instálalo con:  pip install python-docx --break-system-packages\n"
    )
    sys.exit(1)


# ---------------------------------------------------------------------------
# Constantes de marca (ver references/brand.md)
# ---------------------------------------------------------------------------
AZUL_TEC = RGBColor(0x00, 0x39, 0xA6)
NEGRO = RGBColor(0x00, 0x00, 0x00)
BLANCO = RGBColor(0xFF, 0xFF, 0xFF)
GRIS_TEXTO = RGBColor(0x4A, 0x4A, 0x4A)
GRIS_FONDO = "F2F2F2"  # hex sin '#', para shading

FONT_FAMILY = "Arial"


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def set_run_font(run, *, size=None, bold=None, italic=None, color=None, font_name=FONT_FAMILY):
    run.font.name = font_name
    # Forzar también la fuente "East Asia" para asegurar que Word use Arial siempre
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), font_name)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.font.italic = italic
    if color is not None:
        run.font.color.rgb = color


def add_styled_paragraph(doc_or_cell, text, *, size=11, bold=False, italic=False,
                          color=NEGRO, align=None, space_before=0, space_after=6,
                          line_spacing=1.15):
    p = doc_or_cell.add_paragraph()
    if align is not None:
        p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line_spacing
    if text:
        run = p.add_run(text)
        set_run_font(run, size=size, bold=bold, italic=italic, color=color)
    return p


def set_cell_shading(cell, hex_color):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tc_pr.append(shd)


def add_bottom_border(paragraph, color_hex="0039A6", size_pt=6):
    """Línea horizontal debajo del párrafo (útil para divider azul)."""
    p_pr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size_pt))
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color_hex)
    pBdr.append(bottom)
    p_pr.append(pBdr)


def add_page_number_field(paragraph, kind="PAGE"):
    """Inserta un campo PAGE o NUMPAGES con la formula adecuada."""
    run = paragraph.add_run()
    set_run_font(run, size=9, color=GRIS_TEXTO)

    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = f" {kind}   \\* MERGEFORMAT "
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "end")

    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)


# ---------------------------------------------------------------------------
# Construcción del documento
# ---------------------------------------------------------------------------

def configure_document(doc):
    """Márgenes, estilos por defecto."""
    section = doc.sections[0]
    section.page_height = Cm(27.94)
    section.page_width = Cm(21.59)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(2.54)
    section.right_margin = Cm(2.54)
    section.header_distance = Cm(1.0)
    section.footer_distance = Cm(1.0)

    # Estilo Normal
    normal = doc.styles["Normal"]
    normal.font.name = FONT_FAMILY
    normal.font.size = Pt(11)
    normal.font.color.rgb = NEGRO

    # Headings — color Azul Tec, Arial Bold
    for name, size in (("Heading 1", 18), ("Heading 2", 14), ("Heading 3", 12)):
        st = doc.styles[name]
        st.font.name = FONT_FAMILY
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = AZUL_TEC


def build_header(doc, materia, logo_path):
    section = doc.sections[0]
    # Encabezado distinto en la primera página (vacío en portada)
    section.different_first_page_header_footer = True

    header = section.header
    header_para = header.paragraphs[0]
    header_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    if logo_path and os.path.exists(logo_path):
        run = header_para.add_run()
        run.add_picture(logo_path, height=Cm(1.0))
    if materia:
        # Tab a la derecha con nombre de materia
        tab_para = header_para
        tab_run = tab_para.add_run("\t" + materia)
        set_run_font(tab_run, size=9, color=GRIS_TEXTO)
        # Configurar tab stop derecho
        from docx.enum.text import WD_TAB_ALIGNMENT
        tab_stops = tab_para.paragraph_format.tab_stops
        tab_stops.add_tab_stop(Cm(16.5), WD_TAB_ALIGNMENT.RIGHT)
    add_bottom_border(header_para, color_hex="0039A6", size_pt=6)


def build_footer(doc, alumnos_label):
    section = doc.sections[0]
    footer = section.footer
    footer_para = footer.paragraphs[0]
    from docx.enum.text import WD_TAB_ALIGNMENT
    tab_stops = footer_para.paragraph_format.tab_stops
    tab_stops.add_tab_stop(Cm(8.25), WD_TAB_ALIGNMENT.CENTER)
    tab_stops.add_tab_stop(Cm(16.5), WD_TAB_ALIGNMENT.RIGHT)

    left_run = footer_para.add_run(alumnos_label or "")
    set_run_font(left_run, size=9, color=GRIS_TEXTO)

    footer_para.add_run("\t")
    page_run_label = footer_para.add_run("Página ")
    set_run_font(page_run_label, size=9, color=GRIS_TEXTO)
    add_page_number_field(footer_para, "PAGE")
    of_run = footer_para.add_run(" de ")
    set_run_font(of_run, size=9, color=GRIS_TEXTO)
    add_page_number_field(footer_para, "NUMPAGES")

    footer_para.add_run("\t")
    # La fecha la deja vacía aquí; se inyecta en build_cover via parámetro
    return footer_para


def set_footer_right(footer_para, fecha):
    right_run = footer_para.add_run(fecha or "")
    set_run_font(right_run, size=9, color=GRIS_TEXTO)


def build_cover(doc, cfg, assets_dir):
    """Construye la portada en la primera página."""
    logo = os.path.join(assets_dir, "logo-horizontal-azul.png")

    # Logo centrado
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(36)
    if os.path.exists(logo):
        run = p.add_run()
        run.add_picture(logo, height=Cm(2.0))

    # Título
    titulo = cfg.get("titulo", "[Título del entregable]")
    add_styled_paragraph(
        doc, titulo,
        size=32, bold=True, color=AZUL_TEC,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before=12, space_after=12, line_spacing=1.1,
    )

    # Subtítulo
    if cfg.get("subtitulo"):
        add_styled_paragraph(
            doc, cfg["subtitulo"],
            size=16, color=NEGRO,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            space_before=0, space_after=24,
        )
    else:
        # Espaciador
        add_styled_paragraph(doc, "", space_after=24)

    # Materia
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(6)
    r1 = p.add_run("Materia: ")
    set_run_font(r1, size=12, color=GRIS_TEXTO)
    r2 = p.add_run(cfg.get("materia", "[Materia]"))
    set_run_font(r2, size=12, bold=True, color=NEGRO)

    # Profesor
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(6)
    r1 = p.add_run("Profesor(a): ")
    set_run_font(r1, size=12, color=GRIS_TEXTO)
    r2 = p.add_run(cfg.get("profesor", "[Profesor]"))
    set_run_font(r2, size=12, bold=True, color=NEGRO)

    # Campus opcional
    if cfg.get("campus"):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(24)
        r1 = p.add_run("Campus: ")
        set_run_font(r1, size=12, color=GRIS_TEXTO)
        r2 = p.add_run(cfg["campus"])
        set_run_font(r2, size=12, color=NEGRO)
    else:
        add_styled_paragraph(doc, "", space_after=24)

    # Bloque de alumnos
    modalidad = (cfg.get("modalidad") or "individual").lower()
    alumnos = cfg.get("alumnos") or []

    if modalidad == "grupal":
        equipo = cfg.get("equipo_nombre") or "Equipo"
        add_styled_paragraph(
            doc, equipo,
            size=14, bold=True, color=AZUL_TEC,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            space_before=12, space_after=8,
        )
        # Tabla de integrantes
        rows = max(1, len(alumnos))
        table = doc.add_table(rows=rows + 1, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        # Encabezado
        hdr = table.rows[0].cells
        for cell, label in zip(hdr, ("Nombre", "Matrícula")):
            cell.text = ""
            para = cell.paragraphs[0]
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            run = para.add_run(label)
            set_run_font(run, size=11, bold=True, color=BLANCO)
            set_cell_shading(cell, "0039A6")
        # Filas
        for i in range(rows):
            row = table.rows[i + 1].cells
            alumno = alumnos[i] if i < len(alumnos) else {"nombre": "[Nombre completo]", "matricula": "[A01234567]"}
            row[0].text = ""
            r = row[0].paragraphs[0].add_run(alumno.get("nombre", "[Nombre completo]"))
            set_run_font(r, size=11, color=NEGRO)
            row[1].text = ""
            r = row[1].paragraphs[0].add_run(alumno.get("matricula", "[A01234567]"))
            set_run_font(r, size=11, color=NEGRO)
            if i % 2 == 0:
                set_cell_shading(row[0], "F7F7F7")
                set_cell_shading(row[1], "F7F7F7")
    else:
        # Individual: una sola persona
        alumno = alumnos[0] if alumnos else {"nombre": "[Nombre completo]", "matricula": "[A01234567]"}
        add_styled_paragraph(
            doc, alumno.get("nombre", "[Nombre completo]"),
            size=14, bold=True, color=NEGRO,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            space_before=12, space_after=4,
        )
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = p.add_run("Matrícula: ")
        set_run_font(r1, size=12, color=GRIS_TEXTO)
        r2 = p.add_run(alumno.get("matricula", "[A01234567]"))
        set_run_font(r2, size=12, color=NEGRO)

    # Espacio flexible antes de la fecha
    add_styled_paragraph(doc, "", space_after=48)
    add_styled_paragraph(doc, "", space_after=48)

    # Fecha al pie de la portada
    add_styled_paragraph(
        doc, cfg.get("fecha", ""),
        size=12, italic=True, color=NEGRO,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before=0, space_after=0,
    )

    # Salto de página al cuerpo
    doc.add_page_break()


# ---------------------------------------------------------------------------
# Markdown -> docx (parser simple, suficiente para entregables)
# ---------------------------------------------------------------------------

INLINE_BOLD_RE = re.compile(r"\*\*(.+?)\*\*")
INLINE_ITALIC_RE = re.compile(r"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)")
INLINE_CODE_RE = re.compile(r"`([^`]+)`")


def add_inline_runs(paragraph, text, *, size=11, color=NEGRO):
    """Convierte **bold**, *italic*, `code` en runs con formato."""
    pos = 0
    # Strategy: tokenize on bold first, then italic, then code, sequentially.
    tokens = []
    # Use a single pass with a combined regex
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*\n]+\*|`[^`]+`)")
    last = 0
    for m in pattern.finditer(text):
        if m.start() > last:
            tokens.append(("plain", text[last:m.start()]))
        token = m.group(0)
        if token.startswith("**"):
            tokens.append(("bold", token[2:-2]))
        elif token.startswith("`"):
            tokens.append(("code", token[1:-1]))
        else:
            tokens.append(("italic", token[1:-1]))
        last = m.end()
    if last < len(text):
        tokens.append(("plain", text[last:]))

    for kind, content in tokens:
        run = paragraph.add_run(content)
        if kind == "bold":
            set_run_font(run, size=size, bold=True, color=color)
        elif kind == "italic":
            set_run_font(run, size=size, italic=True, color=color)
        elif kind == "code":
            set_run_font(run, size=size, color=color, font_name="Consolas")
        else:
            set_run_font(run, size=size, color=color)


def render_markdown(doc, md_text):
    """Renderiza Markdown sencillo a docx con estilos del Tec."""
    lines = md_text.replace("\r\n", "\n").split("\n")
    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        # Heading
        m = re.match(r"^(#{1,6})\s+(.+)$", stripped)
        if m:
            level = len(m.group(1))
            text = m.group(2).strip()
            if level == 1:
                p = add_styled_paragraph(doc, "", size=18, bold=True, color=AZUL_TEC,
                                         space_before=18, space_after=6)
            elif level == 2:
                p = add_styled_paragraph(doc, "", size=14, bold=True, color=AZUL_TEC,
                                         space_before=12, space_after=6)
            else:
                p = add_styled_paragraph(doc, "", size=12, bold=True, italic=(level >= 3),
                                         color=NEGRO, space_before=8, space_after=4)
            add_inline_runs(p, text, size=(18 if level == 1 else 14 if level == 2 else 12),
                            color=(AZUL_TEC if level <= 2 else NEGRO))
            i += 1
            continue

        # Tabla Markdown (| col | col |)
        if stripped.startswith("|") and i + 1 < len(lines) and re.match(r"^\|[\s\-:|]+\|\s*$", lines[i + 1].strip()):
            # Parse table
            header_cells = [c.strip() for c in stripped.strip("|").split("|")]
            i += 2
            body_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                row_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                body_rows.append(row_cells)
                i += 1
            ncols = len(header_cells)
            table = doc.add_table(rows=1 + len(body_rows), cols=ncols)
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            for j, h in enumerate(header_cells):
                cell = table.rows[0].cells[j]
                cell.text = ""
                run = cell.paragraphs[0].add_run(h)
                set_run_font(run, size=11, bold=True, color=BLANCO)
                set_cell_shading(cell, "0039A6")
            for r_idx, row_cells in enumerate(body_rows):
                for j in range(ncols):
                    cell = table.rows[1 + r_idx].cells[j]
                    cell.text = ""
                    val = row_cells[j] if j < len(row_cells) else ""
                    run = cell.paragraphs[0].add_run(val)
                    set_run_font(run, size=10, color=NEGRO)
                    if r_idx % 2 == 0:
                        set_cell_shading(cell, "F2F2F2")
            # Espacio después
            add_styled_paragraph(doc, "", space_after=6)
            continue

        # Listas (con viñeta o numeradas)
        bullet_match = re.match(r"^[-*+]\s+(.+)$", stripped)
        ordered_match = re.match(r"^(\d+)\.\s+(.+)$", stripped)
        if bullet_match or ordered_match:
            style = "List Bullet" if bullet_match else "List Number"
            text = bullet_match.group(1) if bullet_match else ordered_match.group(2)
            try:
                p = doc.add_paragraph(style=style)
            except KeyError:
                p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            add_inline_runs(p, text, size=11, color=NEGRO)
            i += 1
            continue

        # Línea horizontal
        if re.match(r"^-{3,}$", stripped):
            p = doc.add_paragraph()
            add_bottom_border(p, color_hex="0039A6", size_pt=4)
            i += 1
            continue

        # Línea en blanco
        if stripped == "":
            i += 1
            continue

        # Párrafo normal: junta líneas hasta encontrar línea en blanco u otro bloque
        para_lines = [stripped]
        j = i + 1
        while j < len(lines):
            nxt = lines[j].strip()
            if nxt == "" or re.match(r"^(#{1,6})\s+", nxt) or nxt.startswith("|") \
               or re.match(r"^[-*+]\s+", nxt) or re.match(r"^\d+\.\s+", nxt) \
               or re.match(r"^-{3,}$", nxt):
                break
            para_lines.append(nxt)
            j += 1
        full_text = " ".join(para_lines)
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing = 1.15
        add_inline_runs(p, full_text, size=11, color=NEGRO)
        i = j


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def slugify(text):
    text = re.sub(r"[^\w\s-]", "", text or "").strip().lower()
    text = re.sub(r"[\s_]+", "-", text)
    return text or "documento"


def alumnos_label(cfg):
    alumnos = cfg.get("alumnos") or []
    if not alumnos:
        return ""
    if (cfg.get("modalidad") or "individual").lower() == "grupal":
        nombres = [a.get("nombre", "") for a in alumnos if a.get("nombre")]
        if cfg.get("equipo_nombre"):
            return f"{cfg['equipo_nombre']}: " + ", ".join(nombres)
        return "Equipo: " + ", ".join(nombres)
    return alumnos[0].get("nombre", "")


def load_content(cfg):
    if cfg.get("contenido_md"):
        return cfg["contenido_md"]
    if cfg.get("contenido_path"):
        path = cfg["contenido_path"]
        with open(path, "r", encoding="utf-8") as f:
            return f.read()
    return ""


def main():
    parser = argparse.ArgumentParser(description="Genera un docx con identidad visual del Tec de Monterrey.")
    parser.add_argument("config", help="Ruta al archivo JSON de configuración.")
    args = parser.parse_args()

    with open(args.config, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    script_dir = Path(__file__).resolve().parent
    default_assets = script_dir.parent / "assets"
    assets_dir = cfg.get("assets_dir") or str(default_assets)

    output = cfg.get("output") or f"{slugify(cfg.get('titulo', 'documento'))}.docx"

    doc = Document()
    configure_document(doc)

    # Encabezado y pie (no aparecen en la primera página gracias a different_first_page)
    build_header(doc, cfg.get("materia", ""), os.path.join(assets_dir, "logo-horizontal-azul.png"))
    footer_para = build_footer(doc, alumnos_label(cfg))
    set_footer_right(footer_para, cfg.get("fecha", ""))

    # Portada
    build_cover(doc, cfg, assets_dir)

    # Cuerpo
    contenido = load_content(cfg)
    if contenido.strip():
        render_markdown(doc, contenido)
    else:
        add_styled_paragraph(
            doc, "[Reemplaza este texto con el contenido del entregable.]",
            italic=True, color=GRIS_TEXTO,
        )

    Path(output).parent.mkdir(parents=True, exist_ok=True)
    doc.save(output)
    print(f"OK: documento generado en {output}")


if __name__ == "__main__":
    main()
