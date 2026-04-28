#!/usr/bin/env python3
"""
build_tec_pptx.py — Genera una presentación .pptx con la identidad visual del Tecnológico de Monterrey.

Uso:
    python build_tec_pptx.py config.json

donde config.json define los datos institucionales (título, materia, etc.) y
una lista de slides. Cada slide tiene un `layout` y los datos que ese layout necesita.

Layouts disponibles (ver SKILL.md sección PPTX para detalles y ejemplos):

    cover         — generado automáticamente desde los metadatos top-level
    agenda        — slide blanco con título "Agenda" y lista numerada
    section       — separador de sección, fondo Azul Tec, título grande blanco
    content       — slide blanco con título arriba en azul + bullets
    two_column    — slide blanco con título + 2 columnas (texto, texto/imagen)
    stat          — número grande Azul Tec + descripción debajo (ideal para pitch)
    quote         — frase en grande con autor abajo
    conclusiones  — variante de content con etiqueta "Conclusiones" arriba
    closing       — fondo Azul Tec con "¡Gracias!" o texto similar y datos del equipo

Estructura del JSON:

{
  "titulo": "Título de la presentación",
  "subtitulo": "Subtítulo opcional",
  "materia": "...",
  "profesor": "...",
  "campus": "Campus Monterrey",
  "fecha": "Monterrey, N.L., a 27 de abril de 2026",
  "modalidad": "grupal",
  "equipo_nombre": "Equipo 4",
  "alumnos": [
    {"nombre": "...", "matricula": "A01234567"}
  ],
  "tipo": "exposicion",   // exposicion | defensa | pitch (opcional, sólo afecta sugerencias)
  "incluir_cover": true,  // default true
  "incluir_closing": true, // default true
  "slides": [
    {"layout": "agenda", "titulo": "Agenda", "items": ["Intro", "Resultados", "Conclusiones"]},
    {"layout": "section", "titulo": "Introducción", "numero": "01"},
    {"layout": "content", "titulo": "Contexto", "bullets": ["Punto 1", "Punto 2"]},
    {"layout": "two_column", "titulo": "Comparación",
     "left": {"titulo": "Antes", "bullets": ["a", "b"]},
     "right": {"titulo": "Después", "bullets": ["c", "d"]}},
    {"layout": "stat", "numero": "94%", "descripcion": "de eficiencia obtenida"},
    {"layout": "quote", "texto": "La simplicidad es la sofisticación máxima.", "autor": "Leonardo da Vinci"},
    {"layout": "conclusiones", "bullets": ["Conclusión 1", "Conclusión 2"]}
  ],
  "closing_texto": "¡Gracias!",  // opcional
  "output": "ruta/de/salida.pptx",
  "assets_dir": "../assets"
}
"""

import argparse
import json
import os
import sys
from pathlib import Path

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.oxml.ns import qn
    from lxml import etree
except ImportError:
    sys.stderr.write(
        "ERROR: python-pptx no está instalado.\n"
        "Instálalo con:  pip install python-pptx --break-system-packages\n"
    )
    sys.exit(1)


# Paleta Tec
AZUL_TEC = RGBColor(0x00, 0x39, 0xA6)
NEGRO = RGBColor(0x00, 0x00, 0x00)
BLANCO = RGBColor(0xFF, 0xFF, 0xFF)
GRIS_TEXTO = RGBColor(0x4A, 0x4A, 0x4A)
GRIS_CLARO = RGBColor(0xF2, 0xF2, 0xF2)
GRIS_LINEA = RGBColor(0xD9, 0xD9, 0xD9)

FONT = "Arial"

# 16:9 widescreen estándar
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def set_slide_background(slide, rgb):
    """Pinta el fondo de un slide con un color sólido."""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = rgb


def add_textbox(slide, left, top, width, height, text, *, size=18, bold=False,
                italic=False, color=NEGRO, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
                font=FONT, line_spacing=1.15):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = line_spacing
    run = p.add_run()
    run.text = text or ""
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return tb


def add_bullets(slide, left, top, width, height, items, *, size=20, color=NEGRO,
                font=FONT, line_spacing=1.25, bullet_char="•"):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = line_spacing
        p.space_after = Pt(8)
        run = p.add_run()
        run.text = f"{bullet_char}  {item}"
        run.font.name = font
        run.font.size = Pt(size)
        run.font.color.rgb = color
    return tb


def add_rectangle(slide, left, top, width, height, fill_color, *, line_color=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line_color
    shape.shadow.inherit = False
    return shape


def add_logo(slide, assets_dir, *, variant="azul", left=None, top=None, height=Inches(0.7)):
    """Inserta el logo horizontal del Tec. variant ∈ {azul, blanco, negro}."""
    fname = f"logo-horizontal-{variant}.png"
    path = os.path.join(assets_dir, fname)
    if not os.path.exists(path):
        return None
    pic = slide.shapes.add_picture(path, Emu(0), Emu(0), height=height)
    if left is None:
        left = Inches(0.5)
    if top is None:
        top = Inches(0.4)
    pic.left = left
    pic.top = top
    return pic


def make_blank_slide(prs):
    """Slide totalmente vacío (layout 6: blank)."""
    blank_layout = prs.slide_layouts[6]
    return prs.slides.add_slide(blank_layout)


# ---------------------------------------------------------------------------
# Layouts
# ---------------------------------------------------------------------------

def slide_cover(prs, cfg, assets_dir):
    """Portada: banda azul superior, logo, título grande, datos institucionales abajo."""
    slide = make_blank_slide(prs)
    set_slide_background(slide, BLANCO)

    # Banda azul superior delgada
    add_rectangle(slide, Emu(0), Emu(0), SLIDE_W, Inches(0.35), AZUL_TEC)

    # Logo horizontal azul, centrado en parte superior
    pic = add_logo(slide, assets_dir, variant="azul", height=Inches(1.0))
    if pic is not None:
        pic.left = int((SLIDE_W - pic.width) / 2)
        pic.top = Inches(0.8)

    # Título
    titulo = cfg.get("titulo", "[Título de la presentación]")
    add_textbox(
        slide,
        Inches(0.8), Inches(2.4), SLIDE_W - Inches(1.6), Inches(2.0),
        titulo, size=48, bold=True, color=AZUL_TEC,
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05,
    )

    # Subtítulo
    if cfg.get("subtitulo"):
        add_textbox(
            slide,
            Inches(0.8), Inches(4.5), SLIDE_W - Inches(1.6), Inches(0.6),
            cfg["subtitulo"], size=22, color=NEGRO,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP,
        )

    # Línea divisoria delgada
    add_rectangle(
        slide,
        Inches(5.3), Inches(5.25), Inches(2.7), Emu(15000),
        AZUL_TEC,
    )

    # Bloque institucional: materia, profesor, equipo/alumnos, fecha
    info_top = Inches(5.5)
    info_lines = []
    materia = cfg.get("materia", "")
    profesor = cfg.get("profesor", "")
    if materia:
        info_lines.append(("Materia: ", materia))
    if profesor:
        info_lines.append(("Profesor(a): ", profesor))
    if cfg.get("campus"):
        info_lines.append(("Campus: ", cfg["campus"]))

    # Construyo un solo textbox con varios párrafos para datos institucionales
    tb = slide.shapes.add_textbox(Inches(0.8), info_top, SLIDE_W - Inches(1.6), Inches(0.9))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, (label, value) in enumerate(info_lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        p.line_spacing = 1.2
        r1 = p.add_run()
        r1.text = label
        r1.font.name = FONT
        r1.font.size = Pt(14)
        r1.font.color.rgb = GRIS_TEXTO
        r2 = p.add_run()
        r2.text = value
        r2.font.name = FONT
        r2.font.size = Pt(14)
        r2.font.bold = True
        r2.font.color.rgb = NEGRO

    # Bloque de alumnos
    modalidad = (cfg.get("modalidad") or "individual").lower()
    alumnos = cfg.get("alumnos") or []
    bloque_top = Inches(6.4)

    if modalidad == "grupal":
        equipo = cfg.get("equipo_nombre") or "Equipo"
        # Etiqueta del equipo
        add_textbox(
            slide,
            Inches(0.8), bloque_top, SLIDE_W - Inches(1.6), Inches(0.4),
            equipo, size=14, bold=True, color=AZUL_TEC,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP,
        )
        # Lista de integrantes en una sola línea, separados por " · "
        nombres = []
        for a in alumnos:
            nombre = a.get("nombre", "")
            mat = a.get("matricula", "")
            if nombre and mat:
                nombres.append(f"{nombre} ({mat})")
            elif nombre:
                nombres.append(nombre)
        add_textbox(
            slide,
            Inches(0.6), bloque_top + Inches(0.4), SLIDE_W - Inches(1.2), Inches(0.4),
            "  ·  ".join(nombres) if nombres else "[Integrantes del equipo]",
            size=12, color=NEGRO, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP,
        )
    else:
        alumno = alumnos[0] if alumnos else {"nombre": "[Nombre completo]", "matricula": "[A01234567]"}
        add_textbox(
            slide,
            Inches(0.8), bloque_top, SLIDE_W - Inches(1.6), Inches(0.4),
            alumno.get("nombre", ""), size=14, bold=True, color=NEGRO,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP,
        )
        add_textbox(
            slide,
            Inches(0.8), bloque_top + Inches(0.4), SLIDE_W - Inches(1.6), Inches(0.4),
            f"Matrícula: {alumno.get('matricula', '')}",
            size=12, color=GRIS_TEXTO, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP,
        )

    # Fecha al pie
    add_textbox(
        slide,
        Inches(0.8), Inches(7.05), SLIDE_W - Inches(1.6), Inches(0.35),
        cfg.get("fecha", ""), size=11, italic=True, color=GRIS_TEXTO,
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP,
    )


def add_content_chrome(slide, assets_dir, *, page_num=None, total=None, fecha=None,
                       autor=None, materia=None):
    """Encabezado y pie estándar de slides de contenido (fondo blanco)."""
    # Logo top-right pequeño
    pic = add_logo(slide, assets_dir, variant="azul", height=Inches(0.45))
    if pic is not None:
        pic.left = SLIDE_W - pic.width - Inches(0.5)
        pic.top = Inches(0.3)
    # Línea divisoria azul debajo del header
    add_rectangle(slide, Inches(0.5), Inches(0.85), SLIDE_W - Inches(1.0), Emu(8000), AZUL_TEC)
    # Materia en header izquierdo
    if materia:
        add_textbox(
            slide,
            Inches(0.5), Inches(0.4), Inches(6.0), Inches(0.4),
            materia, size=10, color=GRIS_TEXTO,
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE,
        )
    # Footer: autor a la izq, página al centro, fecha a la der
    foot_y = SLIDE_H - Inches(0.45)
    if autor:
        add_textbox(slide, Inches(0.5), foot_y, Inches(5.5), Inches(0.3),
                    autor, size=9, color=GRIS_TEXTO, anchor=MSO_ANCHOR.TOP)
    if page_num is not None and total is not None:
        add_textbox(slide, Inches(5.5), foot_y, Inches(2.3), Inches(0.3),
                    f"{page_num} / {total}", size=9, color=GRIS_TEXTO,
                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    if fecha:
        add_textbox(slide, Inches(7.8), foot_y, SLIDE_W - Inches(8.3), Inches(0.3),
                    fecha, size=9, color=GRIS_TEXTO,
                    align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP)


def slide_section(prs, cfg, slide_cfg, assets_dir):
    """Separador de sección: fondo Azul Tec, título grande blanco."""
    slide = make_blank_slide(prs)
    set_slide_background(slide, AZUL_TEC)

    # Logo horizontal blanco abajo a la derecha (pequeño)
    pic = add_logo(slide, assets_dir, variant="blanco", height=Inches(0.55))
    if pic is not None:
        pic.left = SLIDE_W - pic.width - Inches(0.6)
        pic.top = SLIDE_H - pic.height - Inches(0.4)

    # Número de sección (opcional)
    if slide_cfg.get("numero"):
        add_textbox(
            slide,
            Inches(0.8), Inches(2.0), Inches(3.0), Inches(1.5),
            slide_cfg["numero"], size=120, bold=True, color=BLANCO,
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0,
        )
    # Línea divisora horizontal blanca
    add_rectangle(slide, Inches(0.8), Inches(4.0), Inches(4.0), Emu(20000), BLANCO)

    # Título grande
    add_textbox(
        slide,
        Inches(0.8), Inches(4.2), SLIDE_W - Inches(1.6), Inches(2.5),
        slide_cfg.get("titulo", "[Sección]"),
        size=54, bold=True, color=BLANCO,
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.05,
    )

    # Subtítulo opcional
    if slide_cfg.get("subtitulo"):
        add_textbox(
            slide,
            Inches(0.8), Inches(6.0), SLIDE_W - Inches(1.6), Inches(0.5),
            slide_cfg["subtitulo"], size=18, color=BLANCO,
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
        )


def slide_agenda(prs, cfg, slide_cfg, assets_dir, page_num, total):
    slide = make_blank_slide(prs)
    set_slide_background(slide, BLANCO)
    add_content_chrome(
        slide, assets_dir,
        page_num=page_num, total=total,
        fecha=cfg.get("fecha", ""),
        autor=_autor_short(cfg),
        materia=cfg.get("materia", ""),
    )

    # Título grande
    add_textbox(
        slide,
        Inches(0.6), Inches(1.2), SLIDE_W - Inches(1.2), Inches(0.9),
        slide_cfg.get("titulo", "Agenda"),
        size=40, bold=True, color=AZUL_TEC,
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
    )

    items = slide_cfg.get("items", [])
    # Lista numerada con número grande en azul
    tb = slide.shapes.add_textbox(Inches(1.0), Inches(2.4), SLIDE_W - Inches(2.0), Inches(4.3))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = 1.5
        p.space_after = Pt(8)
        r1 = p.add_run()
        r1.text = f"{i+1:02d}   "
        r1.font.name = FONT
        r1.font.size = Pt(28)
        r1.font.bold = True
        r1.font.color.rgb = AZUL_TEC
        r2 = p.add_run()
        r2.text = item
        r2.font.name = FONT
        r2.font.size = Pt(24)
        r2.font.color.rgb = NEGRO


def slide_content(prs, cfg, slide_cfg, assets_dir, page_num, total):
    slide = make_blank_slide(prs)
    set_slide_background(slide, BLANCO)
    add_content_chrome(
        slide, assets_dir,
        page_num=page_num, total=total,
        fecha=cfg.get("fecha", ""),
        autor=_autor_short(cfg),
        materia=cfg.get("materia", ""),
    )

    add_textbox(
        slide,
        Inches(0.6), Inches(1.2), SLIDE_W - Inches(1.2), Inches(0.9),
        slide_cfg.get("titulo", "[Título]"),
        size=32, bold=True, color=AZUL_TEC,
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.05,
    )

    body_top = Inches(2.2)
    body_h = SLIDE_H - body_top - Inches(0.7)

    if slide_cfg.get("texto"):
        add_textbox(
            slide,
            Inches(0.8), body_top, SLIDE_W - Inches(1.6), body_h,
            slide_cfg["texto"], size=20, color=NEGRO,
            anchor=MSO_ANCHOR.TOP, line_spacing=1.4,
        )
    elif slide_cfg.get("bullets"):
        add_bullets(
            slide,
            Inches(0.8), body_top, SLIDE_W - Inches(1.6), body_h,
            slide_cfg["bullets"], size=20, color=NEGRO,
        )


def slide_two_column(prs, cfg, slide_cfg, assets_dir, page_num, total):
    slide = make_blank_slide(prs)
    set_slide_background(slide, BLANCO)
    add_content_chrome(
        slide, assets_dir,
        page_num=page_num, total=total,
        fecha=cfg.get("fecha", ""),
        autor=_autor_short(cfg),
        materia=cfg.get("materia", ""),
    )

    add_textbox(
        slide,
        Inches(0.6), Inches(1.2), SLIDE_W - Inches(1.2), Inches(0.9),
        slide_cfg.get("titulo", "[Título]"),
        size=32, bold=True, color=AZUL_TEC,
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
    )

    col_top = Inches(2.2)
    col_h = SLIDE_H - col_top - Inches(0.7)
    col_w = (SLIDE_W - Inches(1.6) - Inches(0.6)) / 2

    def render_col(left, col_data):
        if isinstance(col_data, str):
            # texto plano
            add_textbox(slide, left, col_top, col_w, col_h, col_data,
                        size=18, color=NEGRO, anchor=MSO_ANCHOR.TOP, line_spacing=1.4)
            return
        if not isinstance(col_data, dict):
            return
        if col_data.get("imagen") and os.path.exists(col_data["imagen"]):
            slide.shapes.add_picture(col_data["imagen"], left, col_top,
                                     width=col_w, height=col_h)
            return
        # Encabezado de columna
        if col_data.get("titulo"):
            add_textbox(slide, left, col_top, col_w, Inches(0.5),
                        col_data["titulo"], size=20, bold=True, color=AZUL_TEC,
                        anchor=MSO_ANCHOR.TOP)
            inner_top = col_top + Inches(0.55)
            inner_h = col_h - Inches(0.55)
        else:
            inner_top = col_top
            inner_h = col_h
        if col_data.get("texto"):
            add_textbox(slide, left, inner_top, col_w, inner_h, col_data["texto"],
                        size=16, color=NEGRO, anchor=MSO_ANCHOR.TOP, line_spacing=1.4)
        elif col_data.get("bullets"):
            add_bullets(slide, left, inner_top, col_w, inner_h, col_data["bullets"],
                        size=16, color=NEGRO)

    render_col(Inches(0.8), slide_cfg.get("left"))
    render_col(Inches(0.8) + col_w + Inches(0.6), slide_cfg.get("right"))


def slide_stat(prs, cfg, slide_cfg, assets_dir, page_num, total):
    slide = make_blank_slide(prs)
    # Si fondo_azul True, fondo azul con número blanco gigante
    fondo_azul = slide_cfg.get("fondo_azul", False)
    if fondo_azul:
        set_slide_background(slide, AZUL_TEC)
        text_color = BLANCO
        sub_color = BLANCO
        # Logo blanco abajo derecha
        pic = add_logo(slide, assets_dir, variant="blanco", height=Inches(0.5))
        if pic is not None:
            pic.left = SLIDE_W - pic.width - Inches(0.5)
            pic.top = SLIDE_H - pic.height - Inches(0.4)
    else:
        set_slide_background(slide, BLANCO)
        add_content_chrome(slide, assets_dir, page_num=page_num, total=total,
                           fecha=cfg.get("fecha", ""), autor=_autor_short(cfg),
                           materia=cfg.get("materia", ""))
        text_color = AZUL_TEC
        sub_color = NEGRO

    add_textbox(
        slide,
        Inches(0.5), Inches(1.8), SLIDE_W - Inches(1.0), Inches(3.3),
        slide_cfg.get("numero", "00"),
        size=200, bold=True, color=text_color,
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0,
    )
    add_textbox(
        slide,
        Inches(1.5), Inches(5.4), SLIDE_W - Inches(3.0), Inches(1.4),
        slide_cfg.get("descripcion", ""),
        size=24, color=sub_color, italic=False,
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP, line_spacing=1.3,
    )


def slide_quote(prs, cfg, slide_cfg, assets_dir, page_num, total):
    slide = make_blank_slide(prs)
    set_slide_background(slide, GRIS_CLARO)
    add_content_chrome(slide, assets_dir, page_num=page_num, total=total,
                       fecha=cfg.get("fecha", ""), autor=_autor_short(cfg),
                       materia=cfg.get("materia", ""))
    # Comilla decorativa
    add_textbox(
        slide,
        Inches(0.8), Inches(1.4), Inches(2.0), Inches(2.0),
        "“", size=180, bold=True, color=AZUL_TEC,
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.0,
    )
    add_textbox(
        slide,
        Inches(2.2), Inches(2.0), SLIDE_W - Inches(3.0), Inches(3.5),
        slide_cfg.get("texto", ""),
        size=28, italic=True, color=NEGRO,
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.35,
    )
    if slide_cfg.get("autor"):
        add_textbox(
            slide,
            Inches(2.2), Inches(5.7), SLIDE_W - Inches(3.0), Inches(0.6),
            f"— {slide_cfg['autor']}",
            size=18, bold=True, color=AZUL_TEC,
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
        )


def slide_conclusiones(prs, cfg, slide_cfg, assets_dir, page_num, total):
    slide = make_blank_slide(prs)
    set_slide_background(slide, BLANCO)
    add_content_chrome(slide, assets_dir, page_num=page_num, total=total,
                       fecha=cfg.get("fecha", ""), autor=_autor_short(cfg),
                       materia=cfg.get("materia", ""))
    # Etiqueta "Conclusiones" arriba
    add_textbox(
        slide,
        Inches(0.6), Inches(1.2), Inches(4.0), Inches(0.5),
        "CONCLUSIONES", size=14, bold=True, color=AZUL_TEC,
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
    )
    add_textbox(
        slide,
        Inches(0.6), Inches(1.65), SLIDE_W - Inches(1.2), Inches(0.9),
        slide_cfg.get("titulo", "Lo que nos llevamos"),
        size=36, bold=True, color=NEGRO,
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
    )
    bullets = slide_cfg.get("bullets") or slide_cfg.get("items") or []
    add_bullets(slide, Inches(0.8), Inches(2.85), SLIDE_W - Inches(1.6),
                SLIDE_H - Inches(3.6), bullets, size=22, color=NEGRO)


def slide_closing(prs, cfg, assets_dir, texto):
    slide = make_blank_slide(prs)
    set_slide_background(slide, AZUL_TEC)

    # Logo blanco arriba-izquierda
    pic = add_logo(slide, assets_dir, variant="blanco", height=Inches(0.7))
    if pic is not None:
        pic.left = Inches(0.6)
        pic.top = Inches(0.5)

    add_textbox(
        slide,
        Inches(0.8), Inches(2.6), SLIDE_W - Inches(1.6), Inches(2.2),
        texto, size=84, bold=True, color=BLANCO,
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0,
    )

    # Subtítulo: equipo o autor + fecha
    autor = _autor_short(cfg)
    fecha = cfg.get("fecha", "")
    foot = "  ·  ".join(x for x in (autor, fecha) if x)
    if foot:
        add_textbox(
            slide,
            Inches(0.8), Inches(5.2), SLIDE_W - Inches(1.6), Inches(0.6),
            foot, size=18, color=BLANCO,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP,
        )

    # Materia y profesor más sutil abajo
    materia = cfg.get("materia", "")
    profesor = cfg.get("profesor", "")
    sub = "  |  ".join(x for x in (materia, profesor) if x)
    if sub:
        add_textbox(
            slide,
            Inches(0.8), Inches(6.0), SLIDE_W - Inches(1.6), Inches(0.5),
            sub, size=14, italic=True, color=BLANCO,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP,
        )


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def _autor_short(cfg):
    modalidad = (cfg.get("modalidad") or "individual").lower()
    alumnos = cfg.get("alumnos") or []
    if modalidad == "grupal":
        equipo = cfg.get("equipo_nombre", "")
        nombres = [a.get("nombre", "") for a in alumnos if a.get("nombre")]
        if equipo:
            return f"{equipo} · {', '.join(nombres)}" if nombres else equipo
        return ", ".join(nombres)
    if alumnos:
        return alumnos[0].get("nombre", "")
    return ""


LAYOUT_MAP = {
    "section": slide_section,
    "agenda": slide_agenda,
    "content": slide_content,
    "two_column": slide_two_column,
    "stat": slide_stat,
    "quote": slide_quote,
    "conclusiones": slide_conclusiones,
}


def build_presentation(cfg):
    script_dir = Path(__file__).resolve().parent
    default_assets = script_dir.parent / "assets"
    assets_dir = cfg.get("assets_dir") or str(default_assets)

    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    # Cuento total para mostrar "X / total"
    slides_cfg = cfg.get("slides", [])
    incluir_cover = cfg.get("incluir_cover", True)
    incluir_closing = cfg.get("incluir_closing", True)
    total_content = len(slides_cfg)

    if incluir_cover:
        slide_cover(prs, cfg, assets_dir)

    for i, sc in enumerate(slides_cfg, start=1):
        layout = sc.get("layout", "content")
        fn = LAYOUT_MAP.get(layout)
        if fn is None:
            sys.stderr.write(f"WARN: layout '{layout}' desconocido, uso 'content'.\n")
            fn = slide_content
        if layout == "section":
            slide_section(prs, cfg, sc, assets_dir)
        else:
            fn(prs, cfg, sc, assets_dir, i, total_content)

    if incluir_closing:
        texto = cfg.get("closing_texto") or "¡Gracias!"
        slide_closing(prs, cfg, assets_dir, texto)

    return prs


def main():
    parser = argparse.ArgumentParser(description="Genera un .pptx con la identidad visual del Tec de Monterrey.")
    parser.add_argument("config", help="Ruta al JSON de configuración")
    args = parser.parse_args()

    with open(args.config, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    prs = build_presentation(cfg)

    output = cfg.get("output") or "presentacion_tec.pptx"
    Path(output).parent.mkdir(parents=True, exist_ok=True)
    prs.save(output)
    print(f"OK: presentación generada en {output}")


if __name__ == "__main__":
    main()
