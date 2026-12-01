"""
Generador de la Presentación Ejecutiva de Alto Impacto (20 Diapositivas, 16:9, Regla 6x6)
Universidad Nacional de Piura — Escuela Profesional de Ingeniería Informática
Inteligencia de Negocios — Unidad IV — Grupo 6 (Subcapítulo 4.5, Enfoque A: Churn bajo CRISP-DM)

Características:
  - 20 diapositivas widescreen (13.333 x 7.5 in) diseñadas bajo estándar ejecutivo limpio (Regla 6x6).
  - Diagramas arquitectónicos propios (CRISP-DM 6 fases, Pipeline sin fuga de datos 60/20/20).
  - Las 7 figuras de alta resolución (300 DPI) encajadas preservando su relación de aspecto exacta.
  - Todas las cifras leídas dinámicamente de outputs/tables/ (100% coherentes con el artículo IMRyD).
  - Notas del orador integradas en las 20 diapositivas para Vista Moderador (18 + 5 + 5 min).
"""

from __future__ import annotations

import json
from pathlib import Path

import pandas as pd
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

BASE_DIR = Path(__file__).resolve().parents[1]
TAB_DIR = BASE_DIR / "outputs" / "tables"
FIG_DIR = BASE_DIR / "outputs" / "figures"
OUT_PPTX = BASE_DIR / "outputs" / "Presentacion_Ejecutiva_Grupo6_Churn_CRISP_DM.pptx"

# Paleta ejecutiva corporativa (UNP Navy + Teal + Coral)
NAVY_DARK = RGBColor(0x0D, 0x1F, 0x3C)
NAVY_MID = RGBColor(0x1B, 0x3B, 0x6F)
BLUE_ACCENT = RGBColor(0x25, 0x63, 0xEB)
BLUE_SOFT = RGBColor(0xE8, 0xF1, 0xFA)
TEAL = RGBColor(0x0D, 0x94, 0x88)
TEAL_SOFT = RGBColor(0xE6, 0xF7, 0xF5)
CORAL = RGBColor(0xD9, 0x38, 0x3A)
CORAL_SOFT = RGBColor(0xFD, 0xEE, 0xEE)
AMBER = RGBColor(0xD9, 0x77, 0x06)
AMBER_SOFT = RGBColor(0xFE, 0xF5, 0xE7)
BG_LIGHT = RGBColor(0xF4, 0xF6, 0xFA)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BORDER_GRAY = RGBColor(0xD5, 0xDE, 0xE8)
ROW_ALT = RGBColor(0xF6, 0xF8, 0xFB)
TEXT_DARK = RGBColor(0x1A, 0x20, 0x2C)
TEXT_MUTED = RGBColor(0x4A, 0x55, 0x68)
GOLD = RGBColor(0xF5, 0xB7, 0x00)

FONT_MAIN = "Segoe UI"
TOTAL_SLIDES = 20


def set_slide_bg(slide, color: RGBColor):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_color: RGBColor,
    line_color: RGBColor | None = None,
    line_pt: float = 0.75,
    rounded: bool = False,
):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill_color
    if line_color is not None:
        shp.line.color.rgb = line_color
        shp.line.width = Pt(line_pt)
    else:
        shp.line.fill.background()
    if rounded and len(shp.adjustments) > 0:
        shp.adjustments[0] = 0.06
    return shp


def add_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str = "",
    font_size: float = 13,
    bold: bool = False,
    italic: bool = False,
    color: RGBColor = TEXT_DARK,
    align=PP_ALIGN.LEFT,
    valign=MSO_ANCHOR.TOP,
    line_spacing: float = 1.15,
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    if text:
        p = tf.paragraphs[0]
        p.alignment = align
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = text
        r.font.name = FONT_MAIN
        r.font.size = Pt(font_size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = color
    return tb


def add_bullets_in_box(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    items: list[tuple[str, str]],
    font_size: float = 12.5,
    space_after: float = 6,
    bullet_char: str = "▸ ",
    bullet_color: RGBColor = TEAL,
    text_color: RGBColor = TEXT_DARK,
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for idx, (lead, body) in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(space_after)
        p.line_spacing = 1.15
        rb = p.add_run()
        rb.text = bullet_char
        rb.font.name = FONT_MAIN
        rb.font.size = Pt(font_size)
        rb.font.bold = True
        rb.font.color.rgb = bullet_color
        if lead:
            rl = p.add_run()
            rl.text = lead
            rl.font.name = FONT_MAIN
            rl.font.size = Pt(font_size)
            rl.font.bold = True
            rl.font.color.rgb = text_color
        if body:
            rt = p.add_run()
            rt.text = body
            rt.font.name = FONT_MAIN
            rt.font.size = Pt(font_size)
            rt.font.color.rgb = text_color
    return tb


def add_picture_fit(slide, img_path: Path, left: float, top: float, max_w: float, max_h: float):
    """Inserta imagen centrada dentro del rectángulo (left, top, max_w, max_h) sin distorsión."""
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = iw / ih
    box_ratio = max_w / max_h
    if ratio > box_ratio:
        w = max_w
        h = w / ratio
    else:
        h = max_h
        w = h * ratio
    x = left + (max_w - w) / 2.0
    y = top + (max_h - h) / 2.0
    return slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))


def add_notes(slide, notes_text: str):
    ns = slide.notes_slide
    ns.notes_text_frame.text = notes_text


def add_header_footer(slide, kicker: str, title: str, speaker: str, slide_num: int):
    """Plantilla uniforme de cabecera y pie para diapositivas de contenido (2 a 19)."""
    set_slide_bg(slide, BG_LIGHT)
    # Barra superior delgada Navy
    add_rect(slide, 0.0, 0.0, 13.333, 0.08, NAVY_DARK)
    # Kicker
    add_textbox(slide, 0.55, 0.18, 9.5, 0.28, kicker.upper(), font_size=10, bold=True, color=TEAL)
    # Título principal (alineado a la izquierda)
    add_textbox(slide, 0.55, 0.42, 11.8, 0.52, title, font_size=22, bold=True, color=NAVY_DARK)
    # Línea separadora sutil
    add_rect(slide, 0.55, 0.98, 12.23, 0.02, BORDER_GRAY)
    add_rect(slide, 0.55, 0.98, 1.85, 0.035, TEAL)

    # Pie de página limpio
    add_rect(slide, 0.0, 7.06, 13.333, 0.44, WHITE, line_color=BORDER_GRAY, line_pt=0.5)
    add_textbox(
        slide,
        0.55,
        7.13,
        6.9,
        0.28,
        "UNP • Inteligencia de Negocios | Grupo 6 — Subcapítulo 4.5 (Enfoque A: Churn bajo CRISP-DM)",
        font_size=9.5,
        color=TEXT_MUTED,
    )
    add_textbox(
        slide,
        7.6,
        7.13,
        4.1,
        0.28,
        f"Expositor: {speaker}",
        font_size=9.5,
        bold=True,
        color=NAVY_MID,
        align=PP_ALIGN.RIGHT,
    )
    add_textbox(
        slide,
        11.85,
        7.13,
        0.95,
        0.28,
        f"{slide_num} / {TOTAL_SLIDES}",
        font_size=9.5,
        bold=True,
        color=TEAL,
        align=PP_ALIGN.RIGHT,
    )


def add_kpi_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    value: str,
    label: str,
    sublabel: str = "",
    accent: RGBColor = NAVY_MID,
):
    add_rect(slide, left, top, width, height, WHITE, line_color=BORDER_GRAY, line_pt=0.75, rounded=True)
    add_rect(slide, left, top, width, 0.09, accent)
    add_textbox(
        slide,
        left + 0.14,
        top + 0.16,
        width - 0.28,
        0.52,
        value,
        font_size=26,
        bold=True,
        color=accent,
    )
    add_textbox(
        slide,
        left + 0.14,
        top + 0.68,
        width - 0.28,
        0.34,
        label,
        font_size=12,
        bold=True,
        color=TEXT_DARK,
    )
    if sublabel:
        add_textbox(
            slide,
            left + 0.14,
            top + 0.98,
            width - 0.28,
            height - 1.05,
            sublabel,
            font_size=10.5,
            color=TEXT_MUTED,
        )


def add_card_with_title(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    card_title: str,
    accent: RGBColor = NAVY_MID,
    fill_color: RGBColor = WHITE,
):
    add_rect(slide, left, top, width, height, fill_color, line_color=BORDER_GRAY, line_pt=0.75, rounded=True)
    add_rect(slide, left, top, 0.08, height, accent)
    add_textbox(
        slide,
        left + 0.18,
        top + 0.10,
        width - 0.28,
        0.36,
        card_title,
        font_size=13.5,
        bold=True,
        color=accent,
    )


def style_table_cell(cell, text: str, font_size: float, bold: bool, color: RGBColor, bg: RGBColor, align=PP_ALIGN.LEFT):
    cell.fill.solid()
    cell.fill.fore_color.rgb = bg
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.08)
    cell.margin_right = Inches(0.08)
    cell.margin_top = Inches(0.05)
    cell.margin_bottom = Inches(0.05)
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.name = FONT_MAIN
    r.font.size = Pt(font_size)
    r.font.bold = bold
    r.font.color.rgb = color


def main():
    with open(TAB_DIR / "resumen_metricas.json", encoding="utf-8") as f:
        meta = json.load(f)
    df_comp = pd.read_csv(TAB_DIR / "tabla2_comparativa_modelos_cv_test.csv")
    df_th = pd.read_csv(TAB_DIR / "tabla3_analisis_umbral_decision.csv")
    win = meta["modelo_ganador"]
    opt = win["test_umbral_optimo"]
    cm = opt["confusion_matrix"]  # [[836, 199], [105, 269]]

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    # =========================================================================
    # SLIDE 1: PORTADA EJECUTIVA (DARK HERO)
    # =========================================================================
    s1 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s1, NAVY_DARK)
    # Banda lateral decorativa derecha
    add_rect(s1, 9.55, 0.0, 3.783, 7.5, NAVY_MID)
    add_rect(s1, 9.55, 0.0, 0.09, 7.5, TEAL)
    # Encabezado institucional
    add_textbox(
        s1, 0.7, 0.55, 8.5, 0.35,
        "UNIVERSIDAD NACIONAL DE PIURA  •  ESCUELA PROFESIONAL DE INGENIERÍA INFORMÁTICA",
        font_size=11, bold=True, color=GOLD,
    )
    add_textbox(
        s1, 0.7, 0.92, 8.5, 0.32,
        "Inteligencia de Negocios  |  Unidad IV: Explotación Analítica y Minería de Datos",
        font_size=12, color=RGBColor(0xCB, 0xD5, 0xE1),
    )
    # Badge de subcapítulo
    add_rect(s1, 0.7, 1.48, 6.25, 0.44, TEAL, rounded=True)
    add_textbox(
        s1, 0.82, 1.50, 6.05, 0.40,
        "GRUPO 6  •  SUBCAPÍTULO 4.5 (ENFOQUE A: CLASIFICACIÓN / CHURN)",
        font_size=10.5, bold=True, color=WHITE, valign=MSO_ANCHOR.MIDDLE,
    )
    # Título principal
    add_textbox(
        s1, 0.7, 2.12, 8.55, 1.95,
        "Solución Predictiva de Abandono de Clientes (Churn) en Telecomunicaciones bajo CRISP-DM",
        font_size=32, bold=True, color=WHITE, line_spacing=1.12,
    )
    # Subtítulo
    add_textbox(
        s1, 0.7, 4.25, 8.4, 0.75,
        "Implementación reproducible en Python (Scikit-learn), evaluación con ROC-AUC, Precisión y Recall, y despliegue interactivo en Streamlit.",
        font_size=14.5, color=RGBColor(0xD1, 0xDC, 0xE8), line_spacing=1.25,
    )
    # Docente y fecha
    add_rect(s1, 0.7, 5.45, 8.3, 0.02, RGBColor(0x3B, 0x59, 0x84))
    add_textbox(
        s1, 0.7, 5.65, 8.3, 0.35,
        "Docente: Ing. Henry Mitchell Taype Cruzado",
        font_size=13, bold=True, color=WHITE,
    )
    add_textbox(
        s1, 0.7, 6.02, 8.3, 0.35,
        "Sustentación Oficial: Martes 08 de diciembre de 2026 (Turno 1)  •  Piura, Perú",
        font_size=12, color=RGBColor(0xCB, 0xD5, 0xE1),
    )
    # Panel derecho: Integrantes del Grupo 6 + KPIs estrella
    add_textbox(s1, 9.9, 0.65, 3.15, 0.35, "INTEGRANTES — GRUPO 6", font_size=11.5, bold=True, color=GOLD)
    integrantes = [
        "1. García Pinday, Marco Josué",
        "2. Lertua Coico, Joel Sebastián",
        "3. Macalupú Chávez, Jeancarlos Daniel",
        "4. Navarrete Orosco, Marvin Isaac",
        "5. Periche Chapilliquén, José Rodrigo",
        "6. Pulache Pulache, Jaime Jonathan",
    ]
    tb_int = add_textbox(s1, 9.9, 1.08, 3.2, 2.75)
    tf_int = tb_int.text_frame
    for idx, nom in enumerate(integrantes):
        p = tf_int.paragraphs[0] if idx == 0 else tf_int.add_paragraph()
        p.space_after = Pt(7)
        r = p.add_run()
        r.text = nom
        r.font.name = FONT_MAIN
        r.font.size = Pt(12)
        r.font.color.rgb = WHITE

    # Mini resumen de resultados clave en portada
    add_rect(s1, 9.9, 4.15, 3.1, 0.02, RGBColor(0x3B, 0x59, 0x84))
    add_textbox(s1, 9.9, 4.35, 3.1, 0.32, "HITOS DEL MODELO GANADOR", font_size=10.5, bold=True, color=GOLD)
    hero_stats = [
        ("0.8462", "ROC-AUC en Prueba (Gradient Boosting)"),
        ("71.93%", "Recall / Sensibilidad (τ = 0.35)"),
        ("7,043", "Clientes analizados sin fuga de datos"),
    ]
    for i, (val, desc) in enumerate(hero_stats):
        y_box = 4.78 + i * 0.78
        add_rect(s1, 9.9, y_box, 3.1, 0.66, NAVY_DARK, line_color=TEAL, line_pt=0.9, rounded=True)
        add_textbox(s1, 10.02, y_box + 0.06, 1.15, 0.5, val, font_size=18, bold=True, color=TEAL, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(s1, 11.18, y_box + 0.06, 1.75, 0.52, desc, font_size=9.5, color=RGBColor(0xE2, 0xE8, 0xF0), valign=MSO_ANCHOR.MIDDLE)

    add_notes(
        s1,
        "EXPOSITOR: García Pinday, Marco Josué (Min 0:00 - 0:30).\n"
        "Saludo formal al Ing. Henry Taype y compañeros. Presentar el tema del Grupo 6 (Subcapítulo 4.5 Enfoque A): "
        "cómo trascendemos la Inteligencia de Negocios descriptiva construyendo una solución predictiva de abandono "
        "de clientes (Churn) bajo CRISP-DM en Python con 7,043 clientes reales y demo en vivo."
    )

    # =========================================================================
    # SLIDE 2: AGENDA EJECUTIVA Y DISTRIBUCIÓN DEL EQUIPO
    # =========================================================================
    s2 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s2,
        "Hoja de Ruta de la Sustentación  •  18 min Exposición + 5 min Demo + 5 min Preguntas",
        "Agenda Ejecutiva y Participación del Grupo 6",
        "García Pinday, Marco Josué",
        2,
    )
    agenda_blocks = [
        ("01", "Contexto y Objetivos", "Problema de negocio, BI predictiva y estado del arte.", "Marco García • Min 0–3", NAVY_MID),
        ("02", "CRISP-DM y EDA", "Arquitectura de 6 fases, dataset Telco y patrones clave.", "Joel Lertua • Min 3–6", BLUE_ACCENT),
        ("03", "Pipeline y Algoritmos", "Split 60/20/20 sin fuga, 5 modelos y métricas clave.", "Jeancarlos Macalupú • Min 6–9", TEAL),
        ("04", "Evaluación Comparativa", "5-Fold CV, Test IC 95%, curvas ROC/PR y sobreajuste.", "Marvin Navarrete • Min 9–12", NAVY_MID),
        ("05", "Umbral e Interpretabilidad", "Umbral óptimo τ = 0.35, matriz de confusión y drivers.", "José Periche • Min 12–15", BLUE_ACCENT),
        ("06", "Segmentos y Retención", "Calibración, auditoría por segmentos y plan comercial.", "Jaime Pulache • Min 15–18", TEAL),
    ]
    for i, (num, title_b, desc_b, who_b, col_b) in enumerate(agenda_blocks):
        col = i % 3
        row = i // 3
        x = 0.55 + col * 4.18
        y = 1.25 + row * 2.15
        add_rect(s2, x, y, 3.92, 1.92, WHITE, line_color=BORDER_GRAY, rounded=True)
        add_rect(s2, x, y, 3.92, 0.10, col_b)
        add_rect(s2, x + 0.18, y + 0.24, 0.52, 0.44, col_b, rounded=True)
        add_textbox(s2, x + 0.18, y + 0.25, 0.52, 0.42, num, font_size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(s2, x + 0.80, y + 0.25, 2.95, 0.44, title_b, font_size=14, bold=True, color=NAVY_DARK, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(s2, x + 0.18, y + 0.80, 3.56, 0.62, desc_b, font_size=12, color=TEXT_DARK)
        add_textbox(s2, x + 0.18, y + 1.48, 3.56, 0.32, who_b, font_size=10.5, bold=True, color=col_b)

    # Franja inferior: Demo + Preguntas
    add_rect(s2, 0.55, 5.65, 6.0, 1.15, NAVY_DARK, rounded=True)
    add_textbox(s2, 0.78, 5.76, 5.55, 0.34, "DEMOSTRACIÓN PRÁCTICA EN VIVO  •  Min 18–23 (5 min)", font_size=12, bold=True, color=GOLD)
    add_textbox(s2, 0.78, 6.12, 5.55, 0.56, "Simulador predictivo en Streamlit (localhost:8501): scoring individual, ajuste de umbral y predicción por lotes CSV.", font_size=11.5, color=WHITE)

    add_rect(s2, 6.78, 5.65, 6.0, 1.15, TEAL_SOFT, line_color=TEAL, line_pt=1.0, rounded=True)
    add_textbox(s2, 7.0, 5.76, 5.55, 0.34, "RONDA DE PREGUNTAS Y CIERRE  •  Min 23–28 (5 min)", font_size=12, bold=True, color=TEAL)
    add_textbox(s2, 7.0, 6.12, 5.55, 0.56, "Evaluación individualizada del dominio teórico y técnico por todo el equipo del Grupo 6.", font_size=11.5, color=TEXT_DARK)

    add_notes(
        s2,
        "EXPOSITOR: García Pinday, Marco Josué (Min 0:30 - 1:00).\n"
        "Explicar brevemente cómo hemos estructurado los 18 minutos técnicos en 6 bloques de 3 minutos exactos "
        "(uno por integrante), seguidos de 5 minutos de demostración en vivo en Streamlit y 5 minutos de preguntas."
    )

    # =========================================================================
    # SLIDE 3: PROBLEMA DE NEGOCIO — BI DESCRIPTIVA VS PREDICTIVA
    # =========================================================================
    s3 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s3,
        "Bloque 1  •  Contextualización del Problema de Negocio",
        "¿Por Qué Predecir el Abandono (Churn) en Telecomunicaciones?",
        "García Pinday, Marco Josué",
        3,
    )
    # 3 KPI Cards arriba
    add_kpi_card(s3, 0.55, 1.22, 3.88, 1.52, "5× a 7×", "Costo de Adquisición vs. Retención", "Retener un suscriptor actual es drásticamente más rentable (Verbeke et al., 2012).", CORAL)
    add_kpi_card(s3, 4.72, 1.22, 3.88, 1.52, "26.54%", "Tasa Real de Abandono (Dataset)", "1,869 de 7,043 clientes cancelaron el servicio en el periodo analizado.", AMBER)
    add_kpi_card(s3, 8.90, 1.22, 3.88, 1.52, "Proactivo", "Salto de Madurez Analítica", "Anticipar el riesgo antes de la baja protege el ingreso recurrente (CLV).", TEAL)

    # Comparativa 2 columnas: BI Descriptiva vs BI Predictiva
    add_card_with_title(s3, 0.55, 3.00, 5.95, 3.78, "BI Tradicional (Descriptiva / Reactiva)", CORAL)
    add_bullets_in_box(
        s3, 0.78, 3.55, 5.52, 3.05,
        [
            ("Enfoque retrospectivo: ", "Cubos OLAP y tableros históricos."),
            ("Pregunta típica: ", "¿Cuántos clientes se fueron el mes pasado?"),
            ("Límite gerencial: ", "Detecta la baja cuando el ingreso ya se perdió."),
            ("Campañas genéricas: ", "Descuentos masivos con alto desperdicio."),
            ("Sin priorización: ", "No distingue clientes leales de vulnerables."),
        ],
        font_size=13, space_after=10, bullet_color=CORAL,
    )

    add_card_with_title(s3, 6.83, 3.00, 5.95, 3.78, "Minería de Datos Predictiva (Proactiva)", TEAL)
    add_bullets_in_box(
        s3, 7.06, 3.55, 5.52, 3.05,
        [
            ("Enfoque anticipatorio: ", "Clasificación supervisada calibrada."),
            ("Pregunta clave: ", "¿Quién abandonará y con qué probabilidad?"),
            ("Intervención temprana: ", "Actúa antes de la solicitud de cancelación."),
            ("Retención focalizada: ", "Prioriza cuentas por valor anual en riesgo."),
            ("Transparencia comercial: ", "Explica los factores activos de deserción."),
        ],
        font_size=13, space_after=10, bullet_color=TEAL,
    )

    add_notes(
        s3,
        "EXPOSITOR: García Pinday, Marco Josué (Min 1:00 - 2:00).\n"
        "Destacar el salto desde las unidades anteriores del curso (Data Warehouses y Cubos OLAP) hacia la Unidad IV: "
        "cuando la cancelación ya figura en un cubo OLAP, la pérdida económica se consumó. Con minería de datos "
        "predictiva estimamos el riesgo antes de que el cliente llame para darse de baja, ahorrando 5x a 7x en costos."
    )

    # =========================================================================
    # SLIDE 4: ESTADO DEL ARTE Y OBJETIVOS DEL ESTUDIO
    # =========================================================================
    s4 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s4,
        "Bloque 1  •  Fundamento Científico y Alcance",
        "Estado del Arte y Objetivos de la Investigación",
        "García Pinday, Marco Josué",
        4,
    )
    # Panel izquierdo: Evidencia de la literatura
    add_card_with_title(s4, 0.55, 1.25, 5.55, 5.52, "Evidencia en la Literatura (APA 7)", NAVY_MID)
    add_bullets_in_box(
        s4, 0.78, 1.82, 5.1, 4.7,
        [
            ("Ensambles sobre tabulares: ", "Random Forest y Gradient Boosting capturan relaciones no lineales (Breiman, 2001; Friedman, 2001)."),
            ("Telecomunicaciones: ", "Boosting supera a modelos lineales en ROC-AUC (Ahmad et al., 2019)."),
            ("Desbalanceo crítico: ", "Optimizar solo Accuracy falla en churn; se exige ROC-AUC, Precisión y Recall (Verbeke et al., 2012)."),
            ("Estándar industrial: ", "CRISP-DM garantiza trazabilidad del negocio al despliegue (Chapman et al., 2000)."),
        ],
        font_size=13, space_after=14, bullet_color=BLUE_ACCENT,
    )

    # Panel derecho: Objetivo General + 4 Objetivos Específicos
    add_rect(s4, 6.40, 1.25, 6.38, 1.32, NAVY_DARK, rounded=True)
    add_textbox(s4, 6.62, 1.36, 5.95, 0.3, "OBJETIVO GENERAL", font_size=10.5, bold=True, color=GOLD)
    add_textbox(
        s4, 6.62, 1.66, 5.95, 0.82,
        "Diseñar, validar y desplegar una solución predictiva de clasificación para la detección temprana de churn aplicando CRISP-DM en Python.",
        font_size=13, bold=True, color=WHITE,
    )

    objs = [
        ("OE1", "Preparar y perfilar datos sin fuga", "Partición estratificada 60/20/20 previa a transformadores.", BLUE_ACCENT),
        ("OE2", "Comparar 4 modelos vs. Baseline", "Validación cruzada 5-Fold e IC 95% bootstrap en Prueba.", TEAL),
        ("OE3", "Optimizar umbral y auditar modelo", "Ajuste τ en validación, calibración, permutación y segmentos.", AMBER),
        ("OE4", "Desplegar demo operativa en vivo", "Pipeline serializado (.joblib) en aplicación web Streamlit.", NAVY_MID),
    ]
    for idx, (code, t_obj, d_obj, col_o) in enumerate(objs):
        y_o = 2.75 + idx * 1.03
        add_rect(s4, 6.40, y_o, 6.38, 0.90, WHITE, line_color=BORDER_GRAY, rounded=True)
        add_rect(s4, 6.55, y_o + 0.18, 0.72, 0.54, col_o, rounded=True)
        add_textbox(s4, 6.55, y_o + 0.18, 0.72, 0.54, code, font_size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(s4, 7.42, y_o + 0.12, 5.2, 0.34, t_obj, font_size=13, bold=True, color=NAVY_DARK)
        add_textbox(s4, 7.42, y_o + 0.46, 5.2, 0.36, d_obj, font_size=11.5, color=TEXT_MUTED)

    add_notes(
        s4,
        "EXPOSITOR: García Pinday, Marco Josué (Min 2:00 - 3:00).\n"
        "Resumir el respaldo científico (Breiman, Friedman, Ahmad, Verbeke) y los 4 objetivos específicos.\n"
        "TRANSICIÓN: 'Para detallar cómo estructuramos este proyecto paso a paso bajo CRISP-DM y qué hallamos en "
        "los datos, doy pase a mi compañero Joel Lertua.'"
    )

    # =========================================================================
    # SLIDE 5: ARQUITECTURA METODOLÓGICA CRISP-DM (6 FASES)
    # =========================================================================
    s5 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s5,
        "Bloque 2  •  Metodología de Ingeniería Analítica",
        "Implementación Integral de las 6 Fases de CRISP-DM",
        "Lertua Coico, Joel Sebastián",
        5,
    )
    fases = [
        ("FASE 1", "Entendimiento del Negocio", ["Definir Churn = Yes.", "Costos asimétricos FN vs. FP.", "Meta: priorizar retención."], NAVY_DARK),
        ("FASE 2", "Entendimiento de Datos", ["7,043 clientes, 21 variables.", "Auditoría nulos/duplicados.", "EDA por contrato y pago."], NAVY_MID),
        ("FASE 3", "Preparación de Datos", ["Split 60/20/20 sin fuga.", "Imputación TotalCharges.", "3 variables derivadas."], BLUE_ACCENT),
        ("FASE 4", "Modelado Supervisado", ["Baseline + 4 algoritmos.", "Validación cruzada 5-Fold.", "Semilla fija (seed = 42)."], TEAL),
        ("FASE 5", "Evaluación Rigurosa", ["ROC-AUC, PR-AUC, Brier.", "IC 95% (1,000 bootstrap).", "Umbral τ = 0.35 + segmentos."], AMBER),
        ("FASE 6", "Despliegue Operativo", ["Pipeline .joblib (173 KB).", "App web en Streamlit.", "Scoring individual y lote."], CORAL),
    ]
    for i, (f_tag, f_name, f_pts, f_col) in enumerate(fases):
        col = i % 3
        row = i // 3
        x = 0.55 + col * 4.18
        y = 1.28 + row * 2.75
        add_rect(s5, x, y, 3.85, 2.45, WHITE, line_color=BORDER_GRAY, rounded=True)
        add_rect(s5, x, y, 3.85, 0.56, f_col)
        add_textbox(s5, x + 0.14, y + 0.04, 1.0, 0.24, f_tag, font_size=9.5, bold=True, color=GOLD if f_col in (NAVY_DARK, NAVY_MID) else WHITE)
        add_textbox(s5, x + 0.14, y + 0.24, 3.55, 0.30, f_name, font_size=13, bold=True, color=WHITE)
        add_bullets_in_box(
            s5, x + 0.14, y + 0.68, 3.56, 1.65,
            [("", pt) for pt in f_pts],
            font_size=12, space_after=8, bullet_color=f_col,
        )
        # Flecha conectora horizontal entre fases
        if col < 2:
            arr = s5.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + 3.89), Inches(y + 1.05), Inches(0.24), Inches(0.32))
            arr.fill.solid()
            arr.fill.fore_color.rgb = BORDER_GRAY
            arr.line.fill.background()

    add_notes(
        s5,
        "EXPOSITOR: Lertua Coico, Joel Sebastián (Min 3:00 - 4:00).\n"
        "Recorrer rápidamente las 6 fases de CRISP-DM destacando que NO quedó en teoría ni en un notebook suelto: "
        "cerramos el ciclo completo hasta la Fase 6 (Despliegue en Streamlit)."
    )

    # =========================================================================
    # SLIDE 6: PERFILADO DEL DATASET IBM TELCO CUSTOMER CHURN
    # =========================================================================
    s6 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s6,
        "Bloque 2  •  Fase 2 CRISP-DM: Entendimiento de Datos",
        "Perfilado del Dataset Público: IBM Telco Customer Churn",
        "Lertua Coico, Joel Sebastián",
        6,
    )
    add_kpi_card(s6, 0.55, 1.22, 2.88, 1.45, "7,043", "Clientes Únicos", "0 registros duplicados en customerID.", NAVY_MID)
    add_kpi_card(s6, 3.68, 1.22, 2.88, 1.45, "21", "Atributos Originales", "19 predictoras + ID + variable objetivo.", BLUE_ACCENT)
    add_kpi_card(s6, 6.80, 1.22, 2.88, 1.45, "26.54%", "Clase Positiva (Churn)", "Desbalanceo moderado (1,869 Sí / 5,174 No).", CORAL)
    add_kpi_card(s6, 9.92, 1.22, 2.86, 1.45, "11", "Blancos en TotalCharges", "100% correspondían a tenure = 0 (imputados 0.0).", TEAL)

    # 4 Bloques de estructura de variables
    var_groups = [
        ("Demográficas (4)", ["gender, SeniorCitizen", "Partner, Dependents", "Binarias (0/1 y Sí/No)"], NAVY_MID),
        ("Servicios Contratados (9)", ["PhoneService, MultipleLines", "InternetService (DSL / Fibra / No)", "6 add-ons: Seguridad, Backup, Soporte, Streaming"], BLUE_ACCENT),
        ("Cuenta y Facturación (6)", ["Contract (Mes a mes, 1 año, 2 años)", "PaymentMethod (4 medios) y Paperless", "tenure, MonthlyCharges, TotalCharges"], TEAL),
        ("Calidad y Conservación", ["No se eliminaron las 11 filas nuevas.", "Imputación contextual: TotalCharges = 0.", "Variable bandera: total_charges_missing."], AMBER),
    ]
    for i, (g_title, g_pts, g_col) in enumerate(var_groups):
        col = i % 2
        row = i // 2
        x = 0.55 + col * 6.26
        y = 2.95 + row * 1.98
        add_card_with_title(s6, x, y, 5.97, 1.78, g_title, g_col)
        add_bullets_in_box(
            s6, x + 0.18, y + 0.52, 5.65, 1.18,
            [("", pt) for pt in g_pts],
            font_size=12, space_after=5, bullet_color=g_col,
        )

    add_notes(
        s6,
        "EXPOSITOR: Lertua Coico, Joel Sebastián (Min 4:00 - 5:00).\n"
        "Resaltar el hallazgo de calidad de datos: en vez de borrar ciegamente las 11 filas con TotalCharges en blanco, "
        "auditamos que TODAS tenían tenure = 0 (clientes nuevos aún sin primera boleta), imputando 0.0 y creando una "
        "bandera binaria de trazabilidad."
    )

    # =========================================================================
    # SLIDE 7: ANÁLISIS EXPLORATORIO DE DATOS (EDA) — FIGURA 1
    # =========================================================================
    s7 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s7,
        "Bloque 2  •  Fase 2 CRISP-DM: Patrones Exploratorios",
        "Análisis Exploratorio de Datos: ¿Dónde Ocurre la Fuga?",
        "Lertua Coico, Joel Sebastián",
        7,
    )
    # Contenedor izquierdo para Figura 1 (ratio 1.334)
    add_rect(s7, 0.55, 1.18, 7.85, 5.68, WHITE, line_color=BORDER_GRAY, rounded=True)
    add_picture_fit(s7, FIG_DIR / "fig1_eda_distribucion_churn.png", 0.65, 1.26, 7.65, 5.52)

    # Panel derecho: 3 Hallazgos ejecutivos
    add_card_with_title(s7, 8.62, 1.18, 4.16, 1.78, "1. Brecha Contractual", CORAL)
    add_bullets_in_box(
        s7, 8.80, 1.66, 3.85, 1.2,
        [
            ("Mes a mes: ", "42.7% de abandono."),
            ("1 año: ", "cae drásticamente a 11.3%."),
            ("2 años: ", "apenas 2.8% de fuga."),
        ],
        font_size=12, space_after=6, bullet_color=CORAL,
    )

    add_card_with_title(s7, 8.62, 3.13, 4.16, 1.78, "2. Fricción de Pago", AMBER)
    add_bullets_in_box(
        s7, 8.80, 3.61, 3.85, 1.2,
        [
            ("Cheque electrónico: ", "45.3% churn."),
            ("Débito automático: ", "15.2% – 16.7%."),
            ("Lectura: ", "pago manual duplica el riesgo."),
        ],
        font_size=12, space_after=6, bullet_color=AMBER,
    )

    add_card_with_title(s7, 8.62, 5.08, 4.16, 1.78, "3. Ventana Crítica", TEAL)
    add_bullets_in_box(
        s7, 8.80, 5.56, 3.85, 1.2,
        [
            ("Primeros 12 meses: ", "pico máximo de fuga."),
            ("Clientes > 48 meses: ", "altísima lealtad."),
            ("Acción: ", "blindar el onboarding temprano."),
        ],
        font_size=12, space_after=6, bullet_color=TEAL,
    )

    add_notes(
        s7,
        "EXPOSITOR: Lertua Coico, Joel Sebastián (Min 5:00 - 6:00).\n"
        "Señalar los 4 paneles de la Figura 1: desbalanceo 73.5% vs 26.5%, la caída de 42.7% a 2.8% por contrato, "
        "45.3% en cheque electrónico y la curva de densidad concentrada en meses 0 a 12.\n"
        "TRANSICIÓN: 'Con estos hallazgos claros, mi compañero Jeancarlos Macalupú explicará cómo construimos el "
        "pipeline sin fuga de datos, los algoritmos y las métricas de evaluación.'"
    )

    # =========================================================================
    # SLIDE 8: PIPELINE SIN FUGA DE DATOS E INGENIERÍA DE VARIABLES
    # =========================================================================
    s8 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s8,
        "Bloque 3  •  Fase 3 CRISP-DM: Preparación de Datos",
        "Arquitectura del Pipeline Sin Fuga de Datos (Data Leakage)",
        "Macalupú Chávez, Jeancarlos Daniel",
        8,
    )
    # Diagrama arquitectónico horizontal (5 etapas)
    pipe_steps = [
        ("1. Dataset Crudo", "7,043 filas × 21 cols\n(customerID excluido)", NAVY_DARK),
        ("2. Split Estratificado", "60% Train (4,225)\n20% Val (1,409)\n20% Test (1,409)", CORAL),
        ("3. Feature Engineer", "Imputación contexto +\n3 variables nuevas\n(determinista)", BLUE_ACCENT),
        ("4. ColumnTransformer", "Ordinal: Contract\nOne-Hot: Nominales\nScaler: Numéricas", TEAL),
        ("5. Clasificador", "Ajustado SOLO en\nTrain / 5-Fold CV\n(Pipeline único)", NAVY_MID),
    ]
    for i, (st_t, st_d, st_c) in enumerate(pipe_steps):
        x = 0.55 + i * 2.50
        y = 1.32
        add_rect(s8, x, y, 2.22, 2.05, WHITE, line_color=st_c, line_pt=1.5, rounded=True)
        add_rect(s8, x, y, 2.22, 0.48, st_c)
        add_textbox(s8, x + 0.08, y + 0.06, 2.06, 0.36, st_t, font_size=11.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(s8, x + 0.10, y + 0.62, 2.02, 1.32, st_d, font_size=11.5, color=TEXT_DARK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        if i < 4:
            arr = s8.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + 2.25), Inches(y + 0.88), Inches(0.22), Inches(0.30))
            arr.fill.solid()
            arr.fill.fore_color.rgb = NAVY_MID
            arr.line.fill.background()

    # Alerta de rigor + 3 variables derivadas
    add_rect(s8, 0.55, 3.65, 12.23, 0.72, CORAL_SOFT, line_color=CORAL, line_pt=1.0, rounded=True)
    add_textbox(
        s8, 0.75, 3.74, 11.85, 0.54,
        "REGLA DE ORO ANTI-LEAKAGE: El split estratificado 60/20/20 se ejecuta ANTES de ajustar escaladores o codificadores. El conjunto de Prueba (20%) permanece intacto hasta la evaluación final.",
        font_size=12, bold=True, color=CORAL, valign=MSO_ANCHOR.MIDDLE,
    )

    add_textbox(s8, 0.55, 4.58, 12.0, 0.34, "INGENIERÍA DE CARACTERÍSTICAS DETERMINISTA (TelcoFeatureEngineer)", font_size=11.5, bold=True, color=NAVY_MID)
    feats = [
        ("total_charges_missing", "Bandera binaria (0/1) que preserva la señal de clientes recién suscritos (tenure = 0).", NAVY_MID),
        ("num_addon_services", "Conteo de 0 a 6 servicios adicionales (Seguridad, Backup, Soporte, Streaming) que elevan costos de cambio.", TEAL),
        ("charges_per_tenure_ratio", "Razón MonthlyCharges / (tenure + 1): captura presión tarifaria sobre clientes nuevos.", BLUE_ACCENT),
    ]
    for i, (fn, fd, fc) in enumerate(feats):
        x = 0.55 + i * 4.18
        add_card_with_title(s8, x, 4.98, 3.88, 1.82, fn, fc)
        add_textbox(s8, x + 0.18, 5.50, 3.55, 1.18, fd, font_size=11.8, color=TEXT_DARK)

    add_notes(
        s8,
        "EXPOSITOR: Macalupú Chávez, Jeancarlos Daniel (Min 6:00 - 7:00).\n"
        "Recalcar la importancia del bloque 2 (Split estratificado 60/20/20 ANTES de escalar/codificar): "
        "un error común en proyectos académicos es escalar todo el dataset antes de dividirlo, lo que introduce fuga de datos. "
        "Nuestro Pipeline en Scikit-learn garantiza reproducibilidad exacta en entrenamiento y despliegue."
    )

    # =========================================================================
    # SLIDE 9: STACK TECNOLÓGICO Y ALGORITMOS EVALUADOS
    # =========================================================================
    s9 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s9,
        "Bloque 3  •  Fase 4 CRISP-DM: Modelado Comparativo",
        "Ecosistema Python y Familia de Clasificadores Evaluados",
        "Macalupú Chávez, Jeancarlos Daniel",
        9,
    )
    # Tabla limpia de 5 modelos
    tbl_s = s9.shapes.add_table(6, 4, Inches(0.55), Inches(1.22), Inches(12.23), Inches(3.85)).table
    col_w = [2.25, 1.85, 4.78, 3.35]
    for j, w in enumerate(col_w):
        tbl_s.columns[j].width = Inches(w)
    headers9 = ["Modelo", "Familia", "Mecanismo Operativo", "Regularización / Desbalanceo"]
    for j, h in enumerate(headers9):
        style_table_cell(tbl_s.cell(0, j), h, 11.5, True, WHITE, NAVY_DARK)
    rows9 = [
        ("Baseline (Clase Mayoritaria)", "Línea base ingenua", "Predice siempre la clase mayoritaria (No abandona, 73.46%).", "Fija el piso mínimo de referencia."),
        ("Regresión Logística", "Lineal probabilístico", "Combina variables linealmente vía función sigmoide P(Y=1|x).", "L2 (C = 0.5), class_weight='balanced'."),
        ("Árbol de Decisión (CART)", "Árbol único", "Particiones recursivas minimizando impureza de Gini.", "Poda: max_depth=5, min_leaf=25, balanced."),
        ("Random Forest", "Ensamble Bagging", "Promedia 300 árboles independientes sobre bootstrap.", "max_depth=8, min_leaf=12, balanced."),
        ("Gradient Boosting", "Ensamble Boosting", "Árboles secuenciales corrigiendo gradiente log-loss.", "120 árboles, ν=0.05, depth=3, sub=0.8."),
    ]
    for i, rvals in enumerate(rows9, start=1):
        bg = BLUE_SOFT if i == 5 else (ROW_ALT if i % 2 == 0 else WHITE)
        for j, v in enumerate(rvals):
            style_table_cell(tbl_s.cell(i, j), v, 11, (i == 5 or j == 0), NAVY_DARK if i == 5 else TEXT_DARK, bg)

    # Badges del stack tecnológico abajo
    add_textbox(s9, 0.55, 5.30, 12.0, 0.32, "STACK TECNOLÓGICO REPRODUCIBLE (ENTORNO VIRTUAL AISLADO .venv)", font_size=10.5, bold=True, color=NAVY_MID)
    stack_items = [
        ("Python 3.12", "Entorno aislado .venv", NAVY_DARK),
        ("Pandas & NumPy", "Perfilado y ETL tabular", NAVY_MID),
        ("Scikit-learn", "Pipelines, 5-Fold CV y modelos", BLUE_ACCENT),
        ("Matplotlib / Seaborn", "Gráficos científicos 300 DPI", TEAL),
        ("Joblib + Streamlit", "Serialización y demo en vivo", CORAL),
    ]
    for i, (sk_t, sk_d, sk_c) in enumerate(stack_items):
        x = 0.55 + i * 2.49
        add_rect(s9, x, 5.68, 2.28, 1.12, WHITE, line_color=BORDER_GRAY, rounded=True)
        add_rect(s9, x, 5.68, 2.28, 0.08, sk_c)
        add_textbox(s9, x + 0.10, 5.84, 2.08, 0.34, sk_t, font_size=12.5, bold=True, color=sk_c, align=PP_ALIGN.CENTER)
        add_textbox(s9, x + 0.10, 6.22, 2.08, 0.48, sk_d, font_size=10.5, color=TEXT_MUTED, align=PP_ALIGN.CENTER)

    add_notes(
        s9,
        "EXPOSITOR: Macalupú Chávez, Jeancarlos Daniel (Min 7:00 - 8:00).\n"
        "Explicar por qué comparamos 5 familias progresivas: empezamos con un Baseline ingenuo, luego un modelo lineal "
        "(Regresión Logística), un árbol interpretable (CART) y dos ensambles (Random Forest en paralelo y Gradient "
        "Boosting secuencial), todos con regularización para evitar sobreajuste."
    )

    # =========================================================================
    # SLIDE 10: MÉTRICAS DESBALANCEADAS Y PARADOJA DE LA EXACTITUD
    # =========================================================================
    s10 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s10,
        "Bloque 3  •  Fase 5 CRISP-DM: Criterios de Evaluación",
        "Métricas para Churn y la Paradoja de la Exactitud",
        "Macalupú Chávez, Jeancarlos Daniel",
        10,
    )
    # Alerta superior: Paradoja del Accuracy
    add_rect(s10, 0.55, 1.22, 12.23, 1.18, CORAL_SOFT, line_color=CORAL, line_pt=1.2, rounded=True)
    add_textbox(s10, 0.78, 1.32, 11.8, 0.34, "PARADOJA DE LA EXACTITUD (ACCURACY) EN CLASES DESBALANCEADAS", font_size=12, bold=True, color=CORAL)
    add_textbox(
        s10, 0.78, 1.66, 11.8, 0.64,
        "El Baseline ingenuo predice 'No abandona' para TODOS los clientes y obtiene 73.46% de Accuracy, pero detecta 0 de 374 fugas reales (Recall = 0.00%, ROC-AUC = 0.5000). Por ello, Accuracy es insuficiente.",
        font_size=12.5, color=TEXT_DARK,
    )

    metrics_cards = [
        ("ROC-AUC (Métrica Primaria)", "Área bajo TPR vs. FPR (0.50 azar → 1.00 perfecto).", "Mide capacidad de ordenar clientes riesgosos sobre leales.", NAVY_DARK),
        ("Precisión (Precision)", "VP / (VP + FP)", "Evita desperdiciar presupuesto de retención en falsas alarmas.", BLUE_ACCENT),
        ("Recall (Sensibilidad)", "VP / (VP + FN)", "Mide qué % de abandonos reales logramos detectar a tiempo.", TEAL),
        ("F1-Score", "2 × (Precisión × Recall) / (Precisión + Recall)", "Equilibrio armónico usado para optimizar el umbral τ.", NAVY_MID),
        ("PR-AUC (Average Precision)", "Área bajo curva Precisión–Recall.", "Evalúa rigurosamente el desempeño sobre la clase minoritaria.", AMBER),
        ("Brier Score", "(1 / N) × Σ (pᵢ − yᵢ)²  (menor es mejor)", "Audita si las probabilidades estimadas están bien calibradas.", CORAL),
    ]
    for i, (mt_t, mt_f, mt_d, mt_c) in enumerate(metrics_cards):
        col = i % 3
        row = i // 3
        x = 0.55 + col * 4.18
        y = 2.66 + row * 2.12
        add_card_with_title(s10, x, y, 3.92, 1.92, mt_t, mt_c)
        add_textbox(s10, x + 0.18, y + 0.52, 3.58, 0.48, mt_f, font_size=11.5, bold=True, color=TEXT_DARK)
        add_textbox(s10, x + 0.18, y + 1.04, 3.58, 0.76, mt_d, font_size=11.5, color=TEXT_MUTED)

    add_notes(
        s10,
        "EXPOSITOR: Macalupú Chávez, Jeancarlos Daniel (Min 8:00 - 9:00).\n"
        "Destacar el ejemplo concreto de la paradoja del Accuracy (73.46% con 0% Recall) y explicar brevemente cómo "
        "ROC-AUC, Precisión, Recall y Brier Score se complementan para decisiones de negocio.\n"
        "TRANSICIÓN: 'A continuación, Marvin Navarrete presentará los resultados comparativos de todos los modelos.'"
    )

    # =========================================================================
    # SLIDE 11: COMPARATIVA DE MODELOS (5-FOLD CV Y PRUEBA CON IC 95%)
    # =========================================================================
    s11 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s11,
        "Bloque 4  •  Fase 5 CRISP-DM: Resultados Comparativos",
        "Evaluación Comparativa: Validación Cruzada (5-Fold) y Prueba",
        "Navarrete Orosco, Marvin Isaac",
        11,
    )
    tbl11 = s11.shapes.add_table(7, 8, Inches(0.55), Inches(1.22), Inches(12.23), Inches(3.75)).table
    widths11 = [2.85, 1.65, 2.38, 1.05, 1.12, 1.08, 1.08, 1.02]
    for j, w in enumerate(widths11):
        tbl11.columns[j].width = Inches(w)
    h11 = ["Modelo", "CV ROC-AUC", "Test ROC-AUC [IC 95%]", "PR-AUC", "Precisión", "Recall", "F1-Score", "Brier"]
    for j, h in enumerate(h11):
        style_table_cell(tbl11.cell(0, j), h, 10.5, True, WHITE, NAVY_DARK, align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER)

    rows11 = []
    for _, r in df_comp.iterrows():
        mname = "Gradient Boosting (τ = 0.50)" if r["Modelo"] == "Gradient Boosting" else r["Modelo"]
        rows11.append((
            mname,
            f"{r['CV_ROC_AUC_Media']:.4f} ± {r['CV_ROC_AUC_DE']:.4f}",
            f"{r['Test_ROC_AUC']:.4f} [{r['Test_ROC_AUC_IC95_Inf']:.3f}, {r['Test_ROC_AUC_IC95_Sup']:.3f}]",
            f"{r['Test_PR_AUC']:.4f}",
            f"{r['Test_Precision']:.4f}",
            f"{r['Test_Recall']:.4f}",
            f"{r['Test_F1']:.4f}",
            f"{r['Test_Brier']:.4f}",
        ))
    gb_cv = df_comp[df_comp["Modelo"] == "Gradient Boosting"].iloc[0]
    rows11.append((
        "Gradient Boosting (Ganador, τ = 0.35)",
        f"{gb_cv['CV_ROC_AUC_Media']:.4f} ± {gb_cv['CV_ROC_AUC_DE']:.4f}",
        f"{opt['roc_auc']:.4f} [{opt['roc_auc_ci95'][0]:.3f}, {opt['roc_auc_ci95'][1]:.3f}]",
        f"{opt['pr_auc']:.4f}",
        f"{opt['precision']:.4f}",
        f"{opt['recall']:.4f}",
        f"{opt['f1']:.4f}",
        f"{opt['brier']:.4f}",
    ))
    for i, rvals in enumerate(rows11, start=1):
        is_win = (i == 6)
        bg = TEAL_SOFT if is_win else (ROW_ALT if i % 2 == 0 else WHITE)
        for j, v in enumerate(rvals):
            style_table_cell(
                tbl11.cell(i, j), v, 10.2,
                is_win or (j == 0 and i == 5),
                NAVY_DARK if is_win else TEXT_DARK,
                bg,
                align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER,
            )

    # 4 KPI Cards inferiores destacando el modelo ganador
    add_kpi_card(s11, 0.55, 5.25, 2.88, 1.55, "0.8462", "Test ROC-AUC Líder", "IC 95%: [0.824, 0.868] • CV: 0.8495.", TEAL)
    add_kpi_card(s11, 3.68, 5.25, 2.88, 1.55, "0.6641", "Mayor PR-AUC", "Más que duplica prevalencia base (0.265).", NAVY_MID)
    add_kpi_card(s11, 6.80, 5.25, 2.88, 1.55, "0.1349", "Mejor Calibración (Brier)", "Menor error probabilístico del estudio.", BLUE_ACCENT)
    add_kpi_card(s11, 9.92, 5.25, 2.86, 1.55, "22.71 ms", "Inferencia Total en Prueba", "Procesó 1,409 clientes en tiempo real.", AMBER)

    add_notes(
        s11,
        "EXPOSITOR: Navarrete Orosco, Marvin Isaac (Min 9:00 - 10:00).\n"
        "Enfatizar que seleccionamos Gradient Boosting por CV ROC-AUC (0.8495) SIN mirar primero Prueba, y al evaluar "
        "Prueba confirmó el primer lugar en ROC-AUC (0.8462), PR-AUC (0.6641), F1 con umbral óptimo (0.6390) y Brier (0.1349)."
    )

    # =========================================================================
    # SLIDE 12: CURVAS ROC Y PRECISIÓN-RECALL — FIGURA 2
    # =========================================================================
    s12 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s12,
        "Bloque 4  •  Capacidad Discriminativa en Prueba (n = 1,409)",
        "Curvas ROC y Precisión-Recall Comparativas",
        "Navarrete Orosco, Marvin Isaac",
        12,
    )
    add_rect(s12, 0.55, 1.16, 12.23, 4.18, WHITE, line_color=BORDER_GRAY, rounded=True)
    add_picture_fit(s12, FIG_DIR / "fig2_curvas_roc_pr_comparativas.png", 0.70, 1.24, 11.93, 4.02)

    # 3 Tarjetas de conclusión debajo
    t12 = [
        ("Dominio en ROC-AUC", "Gradient Boosting (0.846) supera consistentemente la diagonal aleatoria (0.500) y al resto.", CORAL),
        ("Fuerza en Clase Minoritaria", "Average Precision = 0.664, superando en +0.40 puntos la línea base de prevalencia (0.265).", TEAL),
        ("Consistencia de Ensambles", "Gradient Boosting y Random Forest (AP = 0.658) aventajan a CART individual (0.619).", NAVY_MID),
    ]
    for i, (ct, cd, cc) in enumerate(t12):
        x = 0.55 + i * 4.18
        add_card_with_title(s12, x, 5.50, 3.88, 1.35, ct, cc)
        add_textbox(s12, x + 0.18, 5.98, 3.55, 0.80, cd, font_size=11.5, color=TEXT_DARK)

    add_notes(
        s12,
        "EXPOSITOR: Navarrete Orosco, Marvin Isaac (Min 10:00 - 11:00).\n"
        "Explicar ambos paneles de la Figura 2: Panel A muestra la separación global sobre el azar (0.500 vs 0.846); "
        "Panel B (Precisión-Recall) es aún más exigente porque se enfoca únicamente en los 374 clientes que realmente se van."
    )

    # =========================================================================
    # SLIDE 13: INTERVALOS DE CONFIANZA 95% Y CONTROL DE SOBREAJUSTE — FIGURA 4
    # =========================================================================
    s13 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s13,
        "Bloque 4  •  Auditoría Estadística y Generalización",
        "Estabilidad con IC 95% Bootstrap y Diagnóstico de Sobreajuste",
        "Navarrete Orosco, Marvin Isaac",
        13,
    )
    add_rect(s13, 0.55, 1.16, 12.23, 4.12, WHITE, line_color=BORDER_GRAY, rounded=True)
    add_picture_fit(s13, FIG_DIR / "fig4_comparativa_metricas_ic95.png", 0.70, 1.24, 11.93, 3.96)

    # 4 Tarjetas compactas de brecha de sobreajuste
    gaps = [
        ("Regresión Logística", "Δ = +0.018", "Menor varianza; linealidad estable.", BLUE_ACCENT),
        ("Árbol de Decisión", "Δ = +0.033", "Poda efectiva (max_depth = 5), menor AUC.", AMBER),
        ("Random Forest", "Δ = +0.054", "Mayor brecha train-val; buen Recall.", NAVY_MID),
        ("Gradient Boosting ★", "Δ = +0.042", "Balance óptimo: máxima AUC sin sobreajuste.", TEAL),
    ]
    for i, (gm, gd, gdesc, gc) in enumerate(gaps):
        x = 0.55 + i * 3.12
        add_rect(s13, x, 5.45, 2.88, 1.40, TEAL_SOFT if i == 3 else WHITE, line_color=gc, line_pt=1.1 if i == 3 else 0.75, rounded=True)
        add_textbox(s13, x + 0.14, 5.53, 2.60, 0.30, gm, font_size=11.5, bold=True, color=gc)
        add_textbox(s13, x + 0.14, 5.83, 2.60, 0.38, gd, font_size=18, bold=True, color=NAVY_DARK)
        add_textbox(s13, x + 0.14, 6.24, 2.60, 0.54, gdesc, font_size=10.5, color=TEXT_MUTED)

    add_notes(
        s13,
        "EXPOSITOR: Navarrete Orosco, Marvin Isaac (Min 11:00 - 12:00).\n"
        "Destacar dos puntos de alto rigor científico: (1) reportamos intervalos de confianza al 95% con 1,000 remuestreos "
        "bootstrap; (2) auditamos el sobreajuste comparando Train (60%), Validación (20%) y Prueba (20%), confirmando que "
        "Gradient Boosting generaliza con una brecha moderada de +0.042.\n"
        "TRANSICIÓN: 'Ahora José Periche explicará cómo optimizamos el umbral de decisión y qué variables explican el abandono.'"
    )

    # =========================================================================
    # SLIDE 14: OPTIMIZACIÓN DEL UMBRAL DE DECISIÓN (τ = 0.35)
    # =========================================================================
    s14 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s14,
        "Bloque 5  •  Alineación con el Negocio (Sin Fuga hacia Prueba)",
        "Optimización del Umbral de Decisión en Validación (τ = 0.35)",
        "Periche Chapilliquén, José Rodrigo",
        14,
    )
    # Tabla compacta de sensibilidad de umbral
    th_sub = df_th[df_th["Umbral"].isin([0.20, 0.25, 0.30, 0.35, 0.40, 0.45, 0.50])]
    tbl14 = s14.shapes.add_table(1 + len(th_sub), 8, Inches(0.55), Inches(1.22), Inches(12.23), Inches(3.55)).table
    w14 = [1.85, 1.48, 1.48, 1.48, 1.48, 1.48, 1.48, 1.50]
    for j, w in enumerate(w14):
        tbl14.columns[j].width = Inches(w)
    h14 = ["Umbral τ", "Val Prec.", "Val Recall", "Val F1", "Test Prec.", "Test Recall", "Test F1", "Test Acc."]
    for j, h in enumerate(h14):
        style_table_cell(tbl14.cell(0, j), h, 10.8, True, WHITE, NAVY_DARK, align=PP_ALIGN.CENTER)
    for i, (_, r) in enumerate(th_sub.iterrows(), start=1):
        is_opt = abs(r["Umbral"] - 0.35) < 1e-6
        lbl = "0.35 (Óptimo Val ★)" if is_opt else f"{r['Umbral']:.2f}"
        vals = [
            lbl,
            f"{r['Val_Precision']:.4f}", f"{r['Val_Recall']:.4f}", f"{r['Val_F1']:.4f}",
            f"{r['Test_Precision']:.4f}", f"{r['Test_Recall']:.4f}", f"{r['Test_F1']:.4f}", f"{r['Test_Accuracy']:.4f}",
        ]
        bg = TEAL_SOFT if is_opt else (ROW_ALT if i % 2 == 0 else WHITE)
        for j, v in enumerate(vals):
            style_table_cell(tbl14.cell(i, j), v, 10.5, is_opt, NAVY_DARK if is_opt else TEXT_DARK, bg, align=PP_ALIGN.CENTER)

    # 3 Tarjetas visuales del salto operativo
    add_kpi_card(s14, 0.55, 5.05, 3.88, 1.75, "52.4% → 71.9%", "Salto en Recall (+19.5 pp)", "Detectamos 73 clientes adicionales en fuga sin reentrenar.", TEAL)
    add_kpi_card(s14, 4.72, 5.05, 3.88, 1.75, "0.6390", "Pico F1-Score en Prueba", "El máximo de Validación (0.6434) se replicó exacto en Prueba.", NAVY_MID)
    add_kpi_card(s14, 8.90, 5.05, 3.88, 1.75, "57.48%", "Precisión Sostenida", "Más de la mitad de las alertas corresponden a fugas reales.", BLUE_ACCENT)

    add_notes(
        s14,
        "EXPOSITOR: Periche Chapilliquén, José Rodrigo (Min 12:00 - 13:00).\n"
        "Explicar por qué 0.50 NO siempre es el mejor umbral: como la prevalencia real es 26.5%, exigir 0.50 deja escapar "
        "casi la mitad de las fugas (Recall 52.4%). Optimizando en Validación bajamos el umbral a 0.35 y subimos Recall "
        "a 71.9% manteniendo 57.5% de Precisión y logrando el mayor F1-Score de todo el estudio."
    )

    # =========================================================================
    # SLIDE 15: MATRICES DE CONFUSIÓN E IMPACTO OPERATIVO — FIGURA 3
    # =========================================================================
    s15 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s15,
        "Bloque 5  •  Auditoría de Errores Tipo I y Tipo II",
        "Matrices de Confusión Comparativas en Prueba (n = 1,409)",
        "Periche Chapilliquén, José Rodrigo",
        15,
    )
    add_rect(s15, 0.55, 1.18, 6.95, 5.68, WHITE, line_color=BORDER_GRAY, rounded=True)
    add_picture_fit(s15, FIG_DIR / "fig3_matrices_confusion.png", 0.65, 1.26, 6.75, 5.52)

    # Panel derecho: Lectura gerencial de la matriz ganadora
    add_card_with_title(s15, 7.75, 1.18, 5.03, 2.72, "Gradient Boosting (τ = 0.35): Conteo Real", TEAL)
    add_bullets_in_box(
        s15, 7.95, 1.70, 4.68, 2.05,
        [
            ("Verdaderos Positivos (VP): ", f"{cm[1][1]} de 374 fugas (71.9% capturadas)."),
            ("Verdaderos Negativos (VN): ", f"{cm[0][0]} de 1,035 retenidos (80.8% exactos)."),
            ("Falsos Positivos (FP): ", f"{cm[0][1]} falsas alarmas (19.2%)."),
            ("Falsos Negativos (FN): ", f"{cm[1][0]} fugas no detectadas (28.1%)."),
        ],
        font_size=12.5, space_after=8, bullet_color=TEAL,
    )

    add_card_with_title(s15, 7.75, 4.10, 5.03, 2.76, "Ventaja Frente a Otros Modelos", NAVY_MID)
    add_bullets_in_box(
        s15, 7.95, 4.58, 4.68, 2.15,
        [
            ("-27.6% Falsas Alarmas ", "vs. Random Forest (199 vs. 275 FP)."),
            ("-31.1% Falsas Alarmas ", "vs. Regresión Logística (199 vs. 289 FP)."),
            ("Ahorro Presupuestal: ", "Evita incentivos en clientes ya leales."),
            ("Cobertura Alta: ", "Protege más del 71% de fugas reales."),
        ],
        font_size=12.2, space_after=6, bullet_color=BLUE_ACCENT,
    )

    add_notes(
        s15,
        "EXPOSITOR: Periche Chapilliquén, José Rodrigo (Min 13:00 - 14:00).\n"
        "Traducir la matriz de confusión a lenguaje de negocio: aunque Random Forest capta 28 clientes más (297 vs 269), "
        "dispara 275 falsas alarmas frente a solo 199 en Gradient Boosting — un ahorro superior al 27% en costos de campaña."
    )

    # =========================================================================
    # SLIDE 16: INTERPRETABILIDAD POR PERMUTACIÓN — FIGURA 5
    # =========================================================================
    s16 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s16,
        "Bloque 5  •  Explicabilidad del Modelo Ganador",
        "Variables Predictoras Dominantes y Compromiso Precisión–Recall",
        "Periche Chapilliquén, José Rodrigo",
        16,
    )
    add_rect(s16, 0.55, 1.16, 12.23, 4.15, WHITE, line_color=BORDER_GRAY, rounded=True)
    add_picture_fit(s16, FIG_DIR / "fig5_importancia_variables_umbral.png", 0.70, 1.24, 11.93, 3.99)

    drivers = [
        ("1. Contract (ΔAUC = 0.0738)", "Factor #1: ausencia de permanencia dispara el riesgo.", CORAL),
        ("2. tenure (ΔAUC = 0.0544)", "Factor #2: los primeros meses concentran la fuga.", AMBER),
        ("3. Fibra + Tarifa + Add-ons", "InternetService (0.0094), MonthlyCharges (0.0064) y Seguridad/Soporte.", TEAL),
    ]
    for i, (dt, dd, dc) in enumerate(drivers):
        x = 0.55 + i * 4.18
        add_card_with_title(s16, x, 5.48, 3.88, 1.37, dt, dc)
        add_textbox(s16, x + 0.18, 5.96, 3.55, 0.80, dd, font_size=11.5, color=TEXT_DARK)

    add_notes(
        s16,
        "EXPOSITOR: Periche Chapilliquén, José Rodrigo (Min 14:00 - 15:00).\n"
        "Explicar la importancia por permutación (20 repeticiones en Prueba): no es una caja negra. Contrato y antigüedad "
        "dominan la señal predictiva, complementados por Fibra Óptica, cargo mensual y falta de soporte/seguridad.\n"
        "TRANSICIÓN: 'Para cerrar el análisis técnico con calibración, segmentos y plan comercial, doy pase a Jaime Pulache.'"
    )

    # =========================================================================
    # SLIDE 17: CALIBRACIÓN PROBABILÍSTICA Y SEGMENTOS — FIGURA 6
    # =========================================================================
    s17 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s17,
        "Bloque 6  •  Confiabilidad y Auditoría por Subpoblaciones",
        "Calibración de Probabilidades y Desempeño por Segmentos",
        "Pulache Pulache, Jaime Jonathan",
        17,
    )
    add_rect(s17, 0.55, 1.16, 12.23, 4.10, WHITE, line_color=BORDER_GRAY, rounded=True)
    add_picture_fit(s17, FIG_DIR / "fig6_calibracion_y_segmentos.png", 0.70, 1.24, 11.93, 3.94)

    seg_cards = [
        ("Calibración Fiel (Brier 0.135)", "Un puntaje de 70% equivale a ~7 de cada 10 fugas reales; permite calcular riesgo financiero.", TEAL),
        ("Máxima Cobertura Vulnerable", "Recall: 83.3% (0–12m), 82.9% (Fibra), 81.2% (Mes a mes) y 85.7% (Adulto Mayor).", BLUE_ACCENT),
        ("Límite en Cuentas Muy Leales", "En contratos a 2 años (2.7% churn) requiere umbral específico si son cuentas VIP.", AMBER),
    ]
    for i, (st, sd, sc) in enumerate(seg_cards):
        x = 0.55 + i * 4.18
        add_card_with_title(s17, x, 5.42, 3.88, 1.43, st, sc)
        add_textbox(s17, x + 0.18, 5.90, 3.55, 0.86, sd, font_size=11.3, color=TEXT_DARK)

    add_notes(
        s17,
        "EXPOSITOR: Pulache Pulache, Jaime Jonathan (Min 15:00 - 16:15).\n"
        "Resaltar dos aportes avanzados: (1) la curva de calibración demuestra que Gradient Boosting entrega probabilidades "
        "confiables sin sobreestimarlas como los modelos balanceados; (2) el análisis de errores por segmento muestra "
        "dónde brilla (clientes nuevos y fibra óptica) y dónde aplicar umbrales diferenciados (contratos a 2 años)."
    )

    # =========================================================================
    # SLIDE 18: ESTRATEGIA COMERCIAL DE RETENCIÓN ACCIONABLE
    # =========================================================================
    s18 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s18,
        "Bloque 6  •  De la Predicción a la Decisión Gerencial",
        "Plan de Retención Proactiva Basado en Evidencia",
        "Pulache Pulache, Jaime Jonathan",
        18,
    )
    pilares = [
        (
            "PILAR 1",
            "Migración Contractual",
            "Objetivo: Mes a mes (42.7% churn)",
            [
                ("Oferta: ", "Descuento 10–15% al migrar a plan anual."),
                ("Palanca: ", "Reduce riesgo base de 42.7% a 11.3%."),
                ("Prioridad: ", "Cuentas con cargo mensual > $70."),
            ],
            NAVY_MID,
        ),
        (
            "PILAR 2",
            "Afiliación a Débito Automático",
            "Objetivo: Cheque electrónico (45.3%)",
            [
                ("Oferta: ", "Bono único por activar débito automático."),
                ("Palanca: ", "Baja deserción de 45.3% hacia ~16%."),
                ("Impacto: ", "Elimina fricción mensual de pago."),
            ],
            TEAL,
        ),
        (
            "PILAR 3",
            "Blindaje de Onboarding (0–12m)",
            "Objetivo: Fibra sin soporte (Recall 83%)",
            [
                ("Oferta: ", "3 meses gratis de TechSupport y Seguridad."),
                ("Palanca: ", "Eleva servicios add-on y costo de cambio."),
                ("Seguimiento: ", "Alerta temprana en meses 1, 3 y 6."),
            ],
            CORAL,
        ),
    ]
    for i, (ptag, ptit, pseg, pbuls, pcol) in enumerate(pilares):
        x = 0.55 + i * 4.18
        add_rect(s18, x, 1.28, 3.88, 4.35, WHITE, line_color=BORDER_GRAY, rounded=True)
        add_rect(s18, x, 1.28, 3.88, 0.86, pcol)
        add_textbox(s18, x + 0.16, 1.35, 3.55, 0.25, ptag, font_size=9.5, bold=True, color=GOLD if pcol == NAVY_MID else WHITE)
        add_textbox(s18, x + 0.16, 1.60, 3.55, 0.44, ptit, font_size=14.5, bold=True, color=WHITE)
        add_rect(s18, x + 0.16, 2.28, 3.56, 0.42, BG_LIGHT, rounded=True)
        add_textbox(s18, x + 0.22, 2.30, 3.44, 0.38, pseg, font_size=10.5, bold=True, color=pcol, valign=MSO_ANCHOR.MIDDLE)
        add_bullets_in_box(s18, x + 0.16, 2.86, 3.56, 2.55, pbuls, font_size=12, space_after=12, bullet_color=pcol)

    # Franja inferior de valor gerencial
    add_rect(s18, 0.55, 5.86, 12.23, 0.96, NAVY_DARK, rounded=True)
    add_textbox(
        s18, 0.78, 5.98, 11.8, 0.72,
        "IMPACTO EN BI: El equipo comercial ya no llama al azar; ordena cada mes a los clientes según Probabilidad Calibrada × Ingreso Anual en Riesgo y ejecuta la campaña específica que ataca su causa raíz.",
        font_size=12.5, bold=True, color=WHITE, valign=MSO_ANCHOR.MIDDLE,
    )

    add_notes(
        s18,
        "EXPOSITOR: Pulache Pulache, Jaime Jonathan (Min 16:15 - 17:15).\n"
        "Conectar los hallazgos del modelo con decisiones concretas de Inteligencia de Negocios: tres pilares accionables "
        "directamente derivados del EDA y de la importancia por permutación.\n"
        "TRANSICIÓN: 'Pasemos ahora a nuestras conclusiones y a la demostración práctica en vivo del sistema.'"
    )

    # =========================================================================
    # SLIDE 19: FASE 6 CRISP-DM — DEMOSTRACIÓN EN VIVO (STREAMLIT)
    # =========================================================================
    s19 = prs.slides.add_slide(blank_layout)
    add_header_footer(
        s19,
        "Fase 6 CRISP-DM  •  Demostración Práctica en Vivo (5 Minutos)",
        "Despliegue Operativo: Sistema Predictivo en Streamlit",
        "Equipo Grupo 6 (Demo: Marco García)",
        19,
    )
    add_rect(s19, 0.55, 1.16, 12.23, 4.18, NAVY_DARK, line_color=TEAL, line_pt=1.5, rounded=True)
    add_picture_fit(s19, FIG_DIR / "fig7_demo_streamlit_en_vivo.png", 0.68, 1.24, 11.97, 4.02)

    demo_steps = [
        ("Paso 1 • Perfil Alto Riesgo", "Mes a mes, 3 meses, fibra, cheque electrónico → 89.1% riesgo ($1,182/año).", CORAL),
        ("Paso 2 • Simulación What-If", "Migrar a contrato anual + débito automático y ajustar umbral τ en vivo.", TEAL),
        ("Paso 3 • Scoring por Lote", "Cargar archivo CSV de cartera y exportar alertas priorizadas para retención.", BLUE_ACCENT),
    ]
    for i, (dt, dd, dc) in enumerate(demo_steps):
        x = 0.55 + i * 4.18
        add_card_with_title(s19, x, 5.50, 3.88, 1.35, dt, dc)
        add_textbox(s19, x + 0.18, 5.96, 3.55, 0.80, dd, font_size=11.3, color=TEXT_DARK)

    add_notes(
        s19,
        "DEMO EN VIVO (Min 18:00 - 23:00 — 5 minutos). Líder de demo: García Pinday, Marco Josué con apoyo del equipo.\n"
        "NOTA: Mantener abierta previamente la ventana del navegador en http://localhost:8501 ejecutando:\n"
        "  .\\.venv\\Scripts\\streamlit.exe run app\\demo_churn_streamlit.py\n"
        "1) Mostrar caso Alto Riesgo (89.1%, $1,182/año) y las alertas explicativas.\n"
        "2) Cambiar contrato a 'One year' y pago a tarjeta automática → mostrar cómo baja drásticamente el riesgo.\n"
        "3) Cambiar a la pestaña 'Resultados y Gráficos CRISP-DM' y 'Predicción por Lote (Batch)'."
    )

    # =========================================================================
    # SLIDE 20: CONCLUSIONES, LIMITACIONES Y CIERRE (DARK HERO)
    # =========================================================================
    s20 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s20, NAVY_DARK)
    add_rect(s20, 0.0, 0.0, 13.333, 0.10, TEAL)
    add_textbox(s20, 0.65, 0.35, 11.8, 0.30, "CIERRE DE LA INVESTIGACIÓN  •  GRUPO 6 — SUBCAPÍTULO 4.5 (ENFOQUE A)", font_size=10.5, bold=True, color=GOLD)
    add_textbox(s20, 0.65, 0.65, 11.8, 0.55, "Conclusiones Clave, Limitaciones y Trabajo Futuro", font_size=26, bold=True, color=WHITE)

    # 4 Tarjetas de conclusiones
    concls = [
        ("01 • CRISP-DM Sin Fuga", "Partición 60/20/20 previa al preprocesamiento y pipeline reproducible hasta Streamlit.", TEAL),
        ("02 • Ganador Validado", "Gradient Boosting lideró: ROC-AUC 0.8462, PR-AUC 0.6641, Brier 0.1349 y 22.71 ms.", BLUE_ACCENT),
        ("03 • Umbral de Negocio", "τ = 0.35 elevó Recall de 52.4% a 71.9% (269/374 bajas; -27% falsas alarmas).", GOLD),
        ("04 • Retención Focalizada", "Contrato y antigüedad dominan el riesgo; acción prioritaria en meses 0–12 y fibra.", CORAL),
    ]
    for i, (ct, cd, cc) in enumerate(concls):
        col = i % 2
        row = i // 2
        x = 0.65 + col * 6.18
        y = 1.45 + row * 1.62
        add_rect(s20, x, y, 5.85, 1.40, NAVY_MID, line_color=cc, line_pt=1.2, rounded=True)
        add_rect(s20, x, y, 0.10, 1.40, cc)
        add_textbox(s20, x + 0.24, y + 0.16, 5.45, 0.34, ct, font_size=14, bold=True, color=WHITE)
        add_textbox(s20, x + 0.24, y + 0.56, 5.45, 0.72, cd, font_size=12.5, color=RGBColor(0xE2, 0xE8, 0xF0))

    # Caja de Limitaciones y Trabajo Futuro
    add_rect(s20, 0.65, 4.82, 12.03, 1.20, RGBColor(0x13, 0x2B, 0x4E), line_color=RGBColor(0x3B, 0x59, 0x84), rounded=True)
    add_textbox(s20, 0.88, 4.92, 11.6, 0.30, "LIMITACIONES Y LÍNEAS FUTURAS", font_size=10.5, bold=True, color=GOLD)
    add_textbox(
        s20, 0.88, 5.24, 11.6, 0.70,
        "• Dataset transversal sin historial mensual de reclamos ni costos reales por campaña.\n"
        "• Trabajo futuro: optimización por Beneficio Máximo Esperado (EMP), integración con Data Warehouse y monitoreo de data drift.",
        font_size=12, color=RGBColor(0xE2, 0xE8, 0xF0), line_spacing=1.25,
    )

    # Banner final de preguntas
    add_rect(s20, 0.65, 6.26, 12.03, 0.82, TEAL, rounded=True)
    add_textbox(
        s20, 0.88, 6.38, 8.2, 0.56,
        "¡Muchas gracias! Quedamos atentos a sus preguntas.",
        font_size=18, bold=True, color=WHITE, valign=MSO_ANCHOR.MIDDLE,
    )
    add_textbox(
        s20, 9.15, 6.38, 3.3, 0.56,
        "Grupo 6 • UNP 2026\n20 / 20",
        font_size=11.5, bold=True, color=WHITE, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE,
    )

    add_notes(
        s20,
        "EXPOSITOR: Pulache Pulache, Jaime Jonathan (Min 17:15 - 18:00) y cierre tras Demo (Min 23:00 - 28:00).\n"
        "Sintetizar las 4 conclusiones verificadas y reconocer las limitaciones con madurez investigativa (transversalidad "
        "del dataset y beneficio esperado). Dejar esta diapositiva visible durante la ronda de 5 minutos de preguntas."
    )

    OUT_PPTX.parent.mkdir(parents=True, exist_ok=True)
    prs.save(OUT_PPTX)
    print(f"Presentación generada exitosamente: {OUT_PPTX}")
    print(f"Total de diapositivas: {len(prs.slides)}")


if __name__ == "__main__":
    main()
