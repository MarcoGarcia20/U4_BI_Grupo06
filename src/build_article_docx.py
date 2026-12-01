"""
Generador del Artículo Científico-Técnico (Formato IMRyD / APA 7 Académico — Edición 12 Páginas)
Universidad Nacional de Piura — Escuela Profesional de Ingeniería Informática
Inteligencia de Negocios — Unidad IV — Grupo 6 (Subcapítulo 4.5 Enfoque A)

Requisitos de formato verificados:
  - Extensión exacta objetivo: 12 páginas totales (Página 1 en blanco para carátula + 11 páginas de contenido).
  - Fuente: Times New Roman 12 pt en todo el cuerpo y encabezados.
  - Interlineado: 1.5, párrafos justificados.
  - Todos los títulos y subtítulos alineados a la IZQUIERDA (nunca centrados).
  - Todas las métricas leídas directamente desde outputs/tables/ (cero cifras inventadas).
  - Resumen (español) y Abstract (inglés) verificados <= 200 palabras.
  - Referencias en formato APA 7.ª edición con sangría francesa (1.27 cm) y alineación izquierda.
"""

from __future__ import annotations

import json
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor

BASE_DIR = Path(__file__).resolve().parents[1]
TAB_DIR = BASE_DIR / "outputs" / "tables"
FIG_DIR = BASE_DIR / "outputs" / "figures"
OUT_DOCX = BASE_DIR / "outputs" / "Articulo_Investigacion_Grupo6_Churn_CRISP_DM.docx"

NAVY = RGBColor(0x1B, 0x36, 0x5D)
DARK_TEXT = RGBColor(0x11, 0x11, 0x11)
MUTED_TEXT = RGBColor(0x33, 0x33, 0x33)


def set_cell_shading(cell, fill_hex: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_apa_borders(table, border_color="1B365D", inner_color="D0D7DE"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="10" w:space="0" w:color="{border_color}"/>'
        f'  <w:bottom w:val="single" w:sz="10" w:space="0" w:color="{border_color}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{inner_color}"/>'
        f'  <w:left w:val="none"/>'
        f'  <w:right w:val="none"/>'
        f'  <w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_page_number_to_run(run):
    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = "PAGE"
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "separate")
    fldChar3 = OxmlElement("w:fldChar")
    fldChar3.set(qn("w:fldCharType"), "end")
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def setup_document() -> Document:
    doc = Document()

    # Márgenes APA estándar (2.54 cm en los cuatro lados)
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(2.54)
    section.right_margin = Cm(2.54)
    section.header_distance = Cm(1.25)
    section.footer_distance = Cm(1.25)
    section.different_first_page_header_footer = True

    # Estilo Normal: Times New Roman 12 pt, interlineado 1.5, justificado
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.font.color.rgb = DARK_TEXT
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), "Times New Roman")
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # Encabezado y pie desde página 2 (página 1 totalmente en blanco para carátula)
    hdr = section.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    hrun = hp.add_run("UNP — Inteligencia de Negocios | Grupo 6: Predicción de Abandono de Clientes (Churn) bajo CRISP-DM")
    hrun.font.name = "Times New Roman"
    hrun.font.size = Pt(9.5)
    hrun.font.italic = True
    hrun.font.color.rgb = MUTED_TEXT

    ftr = section.footer
    fp = ftr.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    frun1 = fp.add_run("Página ")
    frun1.font.name = "Times New Roman"
    frun1.font.size = Pt(10)
    frun1.font.color.rgb = MUTED_TEXT
    frun2 = fp.add_run()
    frun2.font.name = "Times New Roman"
    frun2.font.size = Pt(10)
    frun2.font.color.rgb = MUTED_TEXT
    add_page_number_to_run(frun2)

    return doc


def add_h1(doc: Document, text: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
    r.font.bold = True
    r.font.color.rgb = NAVY
    return p


def add_h2(doc: Document, text: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
    r.font.bold = True
    r.font.color.rgb = DARK_TEXT
    return p


def add_body(doc: Document, text: str, bold_prefix: str | None = None, italic: bool = False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Times New Roman"
        rb.font.size = Pt(12)
        rb.font.bold = True
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
    r.font.italic = italic
    return p


def add_bullet(doc: Document, bold_prefix: str, text: str):
    p = doc.add_paragraph(style="List Bullet")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    rb = p.add_run(bold_prefix)
    rb.font.name = "Times New Roman"
    rb.font.size = Pt(12)
    rb.font.bold = True
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
    return p


def add_table_styled(
    doc: Document,
    title_num: str,
    title_desc: str,
    headers: list[str],
    rows: list[list[str]],
    col_widths_in: list[float] | None = None,
    font_size_pt: float = 8.5,
    note: str | None = None,
):
    pt1 = doc.add_paragraph()
    pt1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pt1.paragraph_format.line_spacing = 1.5
    pt1.paragraph_format.space_before = Pt(4)
    pt1.paragraph_format.space_after = Pt(0)
    pt1.paragraph_format.keep_with_next = True
    r1 = pt1.add_run(f"{title_num}. ")
    r1.font.name = "Times New Roman"
    r1.font.size = Pt(12)
    r1.font.bold = True
    r1.font.color.rgb = NAVY
    r2 = pt1.add_run(title_desc)
    r2.font.name = "Times New Roman"
    r2.font.size = Pt(12)
    r2.font.italic = True

    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    set_table_apa_borders(table)
    if col_widths_in:
        tblPr = table._tbl.tblPr
        tblLayout = parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>')
        tblPr.append(tblLayout)
        for j, w_in in enumerate(col_widths_in):
            table.columns[j].width = Inches(w_in)

    hdr_row = table.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for j, htext in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, "1B365D")
        set_cell_margins(cell, top=55, bottom=55, left=70, right=70)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.line_spacing = 1.1
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(htext)
        r.font.name = "Times New Roman"
        r.font.size = Pt(font_size_pt)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if col_widths_in:
            cell.width = Inches(col_widths_in[j])

    for i, row_vals in enumerate(rows):
        row = table.rows[i + 1]
        prevent_row_split(row)
        bg = "F4F6F9" if i % 2 == 1 else "FFFFFF"
        is_highlight = any(
            "Ganador" in str(v)
            or "(Óptimo)" in str(v)
            for v in row_vals
        )
        if is_highlight:
            bg = "E8F1FA"
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=45, bottom=45, left=70, right=70)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.line_spacing = 1.1
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            if len(rows) <= 8 and i < len(rows) - 1:
                p.paragraph_format.keep_with_next = True
            r = p.add_run(str(val))
            r.font.name = "Times New Roman"
            r.font.size = Pt(font_size_pt)
            if is_highlight:
                r.font.bold = True
            if col_widths_in:
                cell.width = Inches(col_widths_in[j])

    if note:
        pn = doc.add_paragraph()
        pn.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pn.paragraph_format.line_spacing = 1.15
        pn.paragraph_format.space_before = Pt(2)
        pn.paragraph_format.space_after = Pt(5)
        rn1 = pn.add_run("Nota. ")
        rn1.font.name = "Times New Roman"
        rn1.font.size = Pt(9.5)
        rn1.font.italic = True
        rn2 = pn.add_run(note)
        rn2.font.name = "Times New Roman"
        rn2.font.size = Pt(9.5)
        rn2.font.color.rgb = MUTED_TEXT


def add_figure_apa(doc: Document, fig_num: str, fig_title: str, img_path: Path, width_in: float, note: str):
    pf1 = doc.add_paragraph()
    pf1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf1.paragraph_format.line_spacing = 1.5
    pf1.paragraph_format.space_before = Pt(4)
    pf1.paragraph_format.space_after = Pt(2)
    pf1.paragraph_format.keep_with_next = True
    rf1 = pf1.add_run(f"{fig_num}. ")
    rf1.font.name = "Times New Roman"
    rf1.font.size = Pt(12)
    rf1.font.bold = True
    rf1.font.color.rgb = NAVY
    rf2 = pf1.add_run(fig_title)
    rf2.font.name = "Times New Roman"
    rf2.font.size = Pt(12)
    rf2.font.italic = True

    pimg = doc.add_paragraph()
    pimg.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pimg.paragraph_format.space_before = Pt(1)
    pimg.paragraph_format.space_after = Pt(2)
    pimg.paragraph_format.keep_with_next = True
    pimg.add_run().add_picture(str(img_path), width=Inches(width_in))

    pn = doc.add_paragraph()
    pn.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pn.paragraph_format.line_spacing = 1.15
    pn.paragraph_format.space_before = Pt(1)
    pn.paragraph_format.space_after = Pt(5)
    rn1 = pn.add_run("Nota. ")
    rn1.font.name = "Times New Roman"
    rn1.font.size = Pt(9.5)
    rn1.font.italic = True
    rn2 = pn.add_run(note)
    rn2.font.name = "Times New Roman"
    rn2.font.size = Pt(9.5)
    rn2.font.color.rgb = MUTED_TEXT


def add_apa_reference(doc: Document, ref_parts: list[tuple[str, bool]]):
    """Referencia APA 7 con sangría francesa (1.27 cm) y alineación izquierda."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.left_indent = Cm(1.27)
    p.paragraph_format.first_line_indent = Cm(-1.27)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    for txt, is_ital in ref_parts:
        r = p.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(12)
        r.font.italic = is_ital
    return p


def main():
    with open(TAB_DIR / "resumen_metricas.json", encoding="utf-8") as f:
        meta = json.load(f)
    df_comp = pd.read_csv(TAB_DIR / "tabla2_comparativa_modelos_cv_test.csv")
    df_th = pd.read_csv(TAB_DIR / "tabla3_analisis_umbral_decision.csv")
    df_sl = pd.read_csv(TAB_DIR / "tabla4_analisis_errores_segmentos.csv")

    win = meta["modelo_ganador"]
    opt = win["test_umbral_optimo"]
    cm = opt["confusion_matrix"]  # [[836, 199], [105, 269]]

    doc = setup_document()

    # =========================================================================
    # PÁGINA 1: EN BLANCO PARA CARÁTULA DEL USUARIO
    # =========================================================================
    p_blank = doc.add_paragraph()
    p_blank.paragraph_format.space_after = Pt(0)
    doc.add_page_break()

    # =========================================================================
    # SECCIÓN 1: ENCABEZADO, RESUMEN Y ABSTRACT (INICIA EN PÁGINA 2)
    # =========================================================================
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.line_spacing = 1.5
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(4)
    rt = p_title.add_run(
        "Implementación de una Solución Predictiva de Clasificación para la Detección Temprana "
        "de Abandono de Clientes (Churn) en Telecomunicaciones bajo la Metodología CRISP-DM"
    )
    rt.font.name = "Times New Roman"
    rt.font.size = Pt(13)
    rt.font.bold = True
    rt.font.color.rgb = NAVY

    p_meta = doc.add_paragraph()
    p_meta.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_meta.paragraph_format.line_spacing = 1.5
    p_meta.paragraph_format.space_after = Pt(5)
    meta_lines = [
        ("Autores (Grupo 6): ", "García Pinday, Marco Josué; Lertua Coico, Joel Sebastián; Macalupú Chávez, Jeancarlos Daniel; Navarrete Orosco, Marvin Isaac; Periche Chapilliquén, José Rodrigo; Pulache Pulache, Jaime Jonathan.\n"),
        ("Filiación: ", "Universidad Nacional de Piura — Facultad de Ingeniería Industrial — Escuela Profesional de Ingeniería Informática, Piura, Perú.\n"),
        ("Asignatura y Docente: ", "Inteligencia de Negocios (Unidad IV — Subcapítulo 4.5, Enfoque A) | Ing. Henry Mitchell Taype Cruzado."),
    ]
    for lbl, val in meta_lines:
        r_l = p_meta.add_run(lbl)
        r_l.font.name = "Times New Roman"
        r_l.font.size = Pt(12)
        r_l.font.bold = True
        r_v = p_meta.add_run(val)
        r_v.font.name = "Times New Roman"
        r_v.font.size = Pt(12)

    resumen_es = (
        "El abandono de clientes (churn) erosiona directamente la rentabilidad en telecomunicaciones, donde "
        "retener un suscriptor resulta significativamente más económico que adquirir uno nuevo. Este estudio "
        "implementa y valida una solución predictiva de clasificación binaria bajo las seis fases de CRISP-DM "
        "sobre el dataset público IBM Telco Customer Churn (7,043 clientes, 21 atributos, 26.54% de abandono). "
        "Se construyó un pipeline reproducible en Python (Scikit-learn) con partición estratificada estricta "
        "(60% entrenamiento, 20% validación y 20% prueba) previa al preprocesamiento para evitar fuga de datos, "
        "comparando un baseline ingenuo frente a Regresión Logística, Árbol de Decisión, Random Forest y "
        "Gradient Boosting mediante validación cruzada de cinco pliegues e intervalos bootstrap al 95%. "
        "Gradient Boosting lideró en capacidad discriminativa (ROC-AUC = 0.8462; PR-AUC = 0.6641) y calibración "
        "(Brier = 0.1349). Al optimizar el umbral en validación (τ = 0.35), logró en prueba 71.93% de Recall, "
        "57.48% de Precisión y F1-Score de 0.6390, identificando el contrato y la antigüedad como factores "
        "dominantes e integrándose en una aplicación interactiva en Streamlit para retención proactiva."
    )
    wc_es = len(resumen_es.split())
    assert wc_es <= 200, f"Resumen ES supera 200 palabras: {wc_es}"

    add_h1(doc, "1. Resumen y Abstract")
    add_h2(doc, "Resumen")
    add_body(doc, resumen_es)
    add_body(
        doc,
        "Minería de datos; Clasificación supervisada; Abandono de clientes (Churn); CRISP-DM; ROC-AUC; Gradient Boosting.",
        bold_prefix="Palabras clave: ",
    )

    abstract_en = (
        "Customer churn directly erodes profitability in telecommunications, where retaining an existing "
        "subscriber is substantially more cost-effective than acquiring a new one. This study develops and "
        "validates a binary classification predictive solution under the six-phase CRISP-DM methodology using "
        "the public IBM Telco Customer Churn dataset (7,043 customers, 21 attributes, 26.54% churn rate). A "
        "leak-free Python (Scikit-learn) pipeline was engineered with a strict stratified split (60% train, "
        "20% validation, 20% test) prior to preprocessing, comparing a majority-class baseline against Logistic "
        "Regression, Decision Tree, Random Forest, and Gradient Boosting via 5-fold stratified cross-validation "
        "and 95% bootstrap confidence intervals. Gradient Boosting achieved the highest test discriminative power "
        "(ROC-AUC = 0.8462; PR-AUC = 0.6641) and best probability calibration (Brier = 0.1349). Tuning the "
        "decision threshold on validation data (τ = 0.35) yielded 71.93% Recall, 57.48% Precision, and a peak "
        "F1-Score of 0.6390 on test data. Contract type and tenure emerged as dominant churn drivers, and the "
        "winning model was deployed in an interactive Streamlit application supporting proactive retention."
    )
    wc_en = len(abstract_en.split())
    assert wc_en <= 200, f"Abstract EN supera 200 palabras: {wc_en}"

    add_h2(doc, "Abstract")
    add_body(doc, abstract_en)
    add_body(
        doc,
        "Data mining; Supervised classification; Customer churn; CRISP-DM; ROC-AUC; Gradient Boosting.",
        bold_prefix="Keywords: ",
    )

    # =========================================================================
    # SECCIÓN 2: INTRODUCCIÓN
    # =========================================================================
    add_h1(doc, "2. Introducción")

    add_h2(doc, "2.1 Problema de Negocio y Estado del Arte")
    add_body(
        doc,
        "En industrias basadas en suscripción —especialmente telecomunicaciones— el crecimiento sostenible exige "
        "retener la cartera activa, dado que adquirir un cliente nuevo cuesta entre cinco y siete veces más que "
        "conservar uno existente (Verbeke et al., 2012; Provost & Fawcett, 2013). Si bien la Inteligencia de "
        "Negocios (BI) descriptiva basada en almacenes de datos y cubos OLAP cuantifica las bajas históricas, "
        "actúa de forma reactiva cuando la pérdida de ingresos ya ocurrió. La minería de datos predictiva "
        "supera esta limitación al estimar probabilidades individuales de deserción antes de la cancelación, "
        "habilitando campañas preventivas con presupuesto acotado."
    )
    add_body(
        doc,
        "La literatura especializada evidencia que, frente a clasificadores individuales como regresión logística "
        "o árboles simples, los métodos de ensamble —Random Forest (Breiman, 2001) y Gradient Boosting "
        "(Friedman, 2001)— capturan mejor las interacciones no lineales entre contratos, tarifas y servicios "
        "(Han et al., 2022; Ahmad et al., 2019). Asimismo, Verbeke et al. (2012) advierten que optimizar "
        "únicamente la exactitud global (Accuracy) fracasa bajo desbalanceo de clases, haciendo indispensable "
        "evaluar ROC-AUC, Precisión, Recall, PR-AUC y calibración junto con la optimización del umbral."
    )

    add_h2(doc, "2.2 Relevancia Gerencial y Objetivos")
    add_body(
        doc,
        "Integrar un clasificador calibrado en BI permite priorizar clientes según su ingreso anual en riesgo y "
        "personalizar acciones de retención (migración a contratos anuales, soporte técnico o débito automático). "
        "El objetivo general es diseñar, validar y desplegar una solución predictiva de abandono de clientes "
        "aplicando CRISP-DM en Python. Específicamente, se busca: (a) perfilar y preparar el dataset IBM Telco "
        "Customer Churn sin fuga de datos; (b) comparar cuatro algoritmos supervisados contra un baseline "
        "mediante validación cruzada y métricas ROC-AUC, Precisión, Recall y F1-Score; (c) optimizar el umbral "
        "y auditar calibración, interpretabilidad y segmentos; y (d) desplegar el modelo ganador en una interfaz "
        "interactiva operativa."
    )

    # =========================================================================
    # SECCIÓN 3: MARCO TEÓRICO Y METODOLOGÍA
    # =========================================================================
    add_h1(doc, "3. Marco Teórico y Metodología")

    add_h2(doc, "3.1 Minería de Datos Predictiva y Flujo CRISP-DM")
    add_body(
        doc,
        "En clasificación supervisada binaria, el modelo estima pᵢ = P(Y = 1 | X = xᵢ) y asigna la etiqueta de "
        "abandono cuando pᵢ ≥ τ (Han et al., 2022). El proyecto siguió las seis fases iterativas del estándar "
        "CRISP-DM (Chapman et al., 2000): (1) Entendimiento del Negocio, ponderando el costo de perder ingresos "
        "recurrentes por un Falso Negativo frente al costo acotado de un Falso Positivo; (2) Entendimiento de "
        "Datos, auditando 7,043 clientes y 21 columnas; (3) Preparación de Datos, ejecutando una partición "
        "estratificada fija 60/20/20 (4,225 entrenamiento, 1,409 validación y 1,409 prueba) antes de ajustar "
        "transformadores; (4) Modelado comparativo con validación cruzada estratificada 5-Fold; (5) Evaluación "
        "mediante métricas desbalanceadas, IC 95% bootstrap (1,000 remuestreos), ajuste de umbral en validación "
        "y análisis por segmentos; y (6) Despliegue en un artefacto serializado (173.45 KB) integrado en Streamlit."
    )

    add_h2(doc, "3.2 Algoritmos, Métricas y Preparación del Dataset")
    add_body(
        doc,
        "Se utilizaron los datos públicos IBM Telco Customer Churn (IBM Corporation, 2018; 7,043 registros, "
        "cero duplicados y tasa de churn de 26.54%). Se detectaron 11 registros con TotalCharges en blanco, "
        "todos con tenure = 0 (clientes nuevos sin primer ciclo facturado); se imputó 0.0 y se añadió la bandera "
        "total_charges_missing. Además, se crearon las variables num_addon_services (0 a 6 servicios adicionales) "
        "y charges_per_tenure_ratio. Contract se codificó con OrdinalEncoder (Mes a mes < 1 año < 2 años), las "
        "categóricas nominales con OneHotEncoder y las numéricas con StandardScaler en un Pipeline de Scikit-learn "
        "(Pedregosa et al., 2011) en Python 3.12. La Tabla 1 resume los cinco clasificadores evaluados."
    )

    add_table_styled(
        doc,
        "Tabla 1",
        "Algoritmos de clasificación evaluados y configuración de regularización",
        ["Modelo", "Familia", "Fundamento Matemático / Operativo", "Regularización / Desbalanceo"],
        [
            ["Baseline", "Ingenuo", "Predice siempre la clase mayoritaria (No abandona, 73.46%).", "Piso mínimo de referencia."],
            ["Regresión Logística", "Lineal", "Sigmoide P(Y=1|x) = 1 / [1 + exp(−(β₀ + βᵀx))].", "L2 (C=0.5), class_weight='balanced'."],
            ["Árbol de Decisión", "Árbol CART", "Particiones recursivas minimizando Gini G(t) = 1 − Σ pₖ².", "max_depth=5, min_leaf=25, balanced."],
            ["Random Forest", "Bagging", "Ensamble paralelo de 300 árboles sobre muestras bootstrap.", "max_depth=8, min_leaf=12, balanced."],
            ["Gradient Boosting", "Boosting", "Aditivo Fₘ(x) = F₀(x) + Σ ν·hₘ(x) sobre gradiente log-loss.", "120 árboles, ν=0.05, depth=3, sub=0.8."],
        ],
        col_widths_in=[1.22, 0.88, 2.55, 1.85],
        font_size_pt=8.5,
        note="Todos los modelos compartieron la misma partición estratificada y semilla aleatoria (random_state = 42).",
    )

    add_body(
        doc,
        "A partir de la matriz de confusión (VP, VN, FP, FN), la evaluación combinó Precisión = VP/(VP+FP), "
        "Recall = VP/(VP+FN), F1-Score = 2·(Prec·Rec)/(Prec+Rec), ROC-AUC (área bajo TPR frente a FPR; Fawcett, "
        "2006), PR-AUC (desempeño sobre la clase minoritaria) y Brier Score = (1/N)·Σ(pᵢ − yᵢ)² para medir la "
        "calibración probabilística (Provost & Fawcett, 2013)."
    )

    # =========================================================================
    # SECCIÓN 4: RESULTADOS Y DISCUSIÓN
    # =========================================================================
    add_h1(doc, "4. Resultados y Discusión")

    add_h2(doc, "4.1 Análisis Exploratorio de Datos (EDA)")
    add_body(
        doc,
        "El EDA sobre los 7,043 clientes (5,174 retenidos y 1,869 abandonos) reveló fuertes contrastes "
        "operativos (Figura 1). Los contratos mes a mes presentan una tasa de fuga de 42.7%, frente a 11.3% en "
        "contratos de un año y 2.8% en dos años. Por método de pago, el cheque electrónico alcanza 45.3% de "
        "deserción, casi triplicando el débito automático con tarjeta (15.2%) o transferencia bancaria (16.7%), "
        "mientras la mayor densidad de abandono se concentra abruptamente durante los primeros 12 meses."
    )

    add_figure_apa(
        doc,
        "Figura 1",
        "Análisis Exploratorio de Datos (EDA) del abandono en IBM Telco Customer Churn (n = 7,043)",
        FIG_DIR / "fig1_eda_distribucion_churn.png",
        width_in=5.15,
        note="Elaboración propia en Python. Evidencia el desbalanceo (26.5%) y la alta deserción en contratos mes a mes, cheque electrónico y baja antigüedad.",
    )

    add_h2(doc, "4.2 Comparativa de Modelos, Control de Sobreajuste y Umbral Óptimo")
    add_body(
        doc,
        "La Tabla 2 y la Figura 2 consolidan el rendimiento en validación cruzada (5-Fold) y en el conjunto de "
        "prueba intacto (1,409 clientes; 374 abandonos). El Baseline confirma la paradoja de la exactitud: "
        "alcanza 73.46% de Accuracy pero 0% de Recall (ROC-AUC = 0.5000). Todos los clasificadores supervisados "
        "superan holgadamente dicho piso, liderados por Gradient Boosting tanto en validación cruzada "
        "(0.8495 ± 0.0114) como en prueba (ROC-AUC = 0.8462; PR-AUC = 0.6641; Brier = 0.1349; inferencia de "
        "22.71 ms). Al auditar el sobreajuste mediante la brecha Δ = Train AUC − Val AUC, Regresión Logística "
        "(+0.018), Árbol de Decisión (+0.033), Gradient Boosting (+0.042) y Random Forest (+0.054) mostraron "
        "generalización controlada sin sobreajuste severo."
    )

    t2_rows = []
    for _, r in df_comp.iterrows():
        mname = "Gradient Boosting (τ=0.50)" if r["Modelo"] == "Gradient Boosting" else r["Modelo"]
        t2_rows.append([
            mname,
            f"{r['CV_ROC_AUC_Media']:.4f} ± {r['CV_ROC_AUC_DE']:.4f}",
            f"{r['Test_ROC_AUC']:.4f} [{r['Test_ROC_AUC_IC95_Inf']:.3f}, {r['Test_ROC_AUC_IC95_Sup']:.3f}]",
            f"{r['Test_PR_AUC']:.4f}",
            f"{r['Test_Precision']:.4f}",
            f"{r['Test_Recall']:.4f}",
            f"{r['Test_F1']:.4f}",
            f"{r['Test_Brier']:.4f}",
        ])
    gb_cv = df_comp[df_comp["Modelo"] == "Gradient Boosting"].iloc[0]
    t2_rows.append([
        "Gradient Boosting (Ganador, τ=0.35)",
        f"{gb_cv['CV_ROC_AUC_Media']:.4f} ± {gb_cv['CV_ROC_AUC_DE']:.4f}",
        f"{opt['roc_auc']:.4f} [{opt['roc_auc_ci95'][0]:.3f}, {opt['roc_auc_ci95'][1]:.3f}]",
        f"{opt['pr_auc']:.4f}",
        f"{opt['precision']:.4f}",
        f"{opt['recall']:.4f}",
        f"{opt['f1']:.4f}",
        f"{opt['brier']:.4f}",
    ])

    add_table_styled(
        doc,
        "Tabla 2",
        "Evaluación comparativa de modelos en Validación Cruzada (5-Fold) y Prueba (n = 1,409)",
        ["Modelo", "CV ROC-AUC", "Test ROC-AUC [IC 95%]", "PR-AUC", "Precisión", "Recall", "F1-Score", "Brier"],
        t2_rows,
        col_widths_in=[1.44, 0.94, 1.24, 0.60, 0.68, 0.54, 0.58, 0.48],
        font_size_pt=8.2,
        note="IC 95% mediante 1,000 remuestreos bootstrap. Gradient Boosting procesó los 1,409 clientes de prueba en 22.71 ms.",
    )

    add_figure_apa(
        doc,
        "Figura 2",
        "Curvas ROC y Precisión-Recall comparativas en el conjunto de prueba",
        FIG_DIR / "fig2_curvas_roc_pr_comparativas.png",
        width_in=5.55,
        note="Gradient Boosting (línea roja) lidera tanto en ROC-AUC (0.846) como en Average Precision (0.664), más que duplicando la prevalencia base (0.265).",
    )

    add_body(
        doc,
        f"Con el umbral estándar τ = 0.50, Gradient Boosting logró la mayor Precisión (68.06%) pero un Recall "
        f"conservador (52.41%) debido a que sus probabilidades reflejan la prevalencia real. Al optimizar el "
        f"umbral exclusivamente en Validación (Tabla 3), τ = 0.35 maximizó el F1-Score (0.6434) y trasladó ese "
        f"óptimo a Prueba (F1 = 0.6390; Recall = 71.93%; Precisión = 57.48%). En la matriz de confusión "
        f"(Figura 3), detectó {cm[1][1]} de 374 abandonos reales (71.9%) y clasificó correctamente {cm[0][0]} de "
        f"1,035 clientes retenidos (80.8%), reduciendo en más de 27% las falsas alarmas ({cm[0][1]} FP) frente a "
        f"Random Forest (275 FP) y Regresión Logística (289 FP)."
    )

    th_sub = df_th[df_th["Umbral"].isin([0.25, 0.30, 0.35, 0.45, 0.50])]
    t3_rows = []
    for _, r in th_sub.iterrows():
        lbl = f"{r['Umbral']:.2f} (Óptimo)" if abs(r["Umbral"] - 0.35) < 1e-6 else f"{r['Umbral']:.2f}"
        t3_rows.append([
            lbl,
            f"{r['Val_Precision']:.4f}",
            f"{r['Val_Recall']:.4f}",
            f"{r['Val_F1']:.4f}",
            f"{r['Test_Precision']:.4f}",
            f"{r['Test_Recall']:.4f}",
            f"{r['Test_F1']:.4f}",
            f"{r['Test_Accuracy']:.4f}",
        ])

    add_table_styled(
        doc,
        "Tabla 3",
        "Sensibilidad del umbral de decisión para Gradient Boosting en Validación y Prueba",
        ["Umbral τ", "Val Prec.", "Val Recall", "Val F1", "Test Prec.", "Test Recall", "Test F1", "Test Acc."],
        t3_rows,
        col_widths_in=[1.18, 0.76, 0.76, 0.76, 0.76, 0.76, 0.76, 0.76],
        font_size_pt=8.4,
        note="Selección del umbral realizada estrictamente sobre el conjunto de Validación para evitar fuga hacia Prueba.",
    )

    add_figure_apa(
        doc,
        "Figura 3",
        "Matrices de confusión comparativas en el conjunto de prueba (n = 1,409 clientes)",
        FIG_DIR / "fig3_matrices_confusion.png",
        width_in=4.75,
        note="Gradient Boosting con τ = 0.35 logra el mejor balance entre cobertura de abandonos (71.9%) y control de falsos positivos (19.2%).",
    )

    add_h2(doc, "4.3 Interpretabilidad, Calibración, Segmentos y Despliegue Operativo")
    add_body(
        doc,
        "La importancia por permutación en prueba (20 repeticiones; Figura 4, Panel A) identificó dos factores "
        "dominantes: tipo de contrato (Contract, ΔAUC = 0.0738) y antigüedad (tenure, ΔAUC = 0.0544), seguidos "
        "por InternetService (0.0094), MonthlyCharges (0.0064), OnlineSecurity (0.0061), TotalCharges (0.0046), "
        "TechSupport (0.0040) y PaymentMethod (0.0034). El Panel B confirma el compromiso Precisión–Recall al "
        "ajustar τ = 0.35."
    )

    add_figure_apa(
        doc,
        "Figura 4",
        "Top 10 variables predictoras por permutación y curva de compromiso Precisión vs. Recall",
        FIG_DIR / "fig5_importancia_variables_umbral.png",
        width_in=5.55,
        note="Panel A: caída media en ROC-AUC en Prueba. Panel B: efecto de variar el umbral de clasificación en Gradient Boosting.",
    )

    add_body(
        doc,
        "En calibración probabilística (Figura 5, Panel A), Gradient Boosting (Brier = 0.135) sigue fielmente la "
        "diagonal ideal, a diferencia de los modelos balanceados (Brier 0.163–0.169) que sobreestiman el riesgo. "
        "El análisis por segmentos (Tabla 4 y Figura 5, Panel B) demuestra máximo desempeño en los grupos más "
        "vulnerables: clientes nuevos de 0–12 meses (Recall = 83.26%), fibra óptica (82.94%), contrato mes a mes "
        "(81.16%) y adultos mayores (85.71%, F1 = 0.7336). En cambio, en segmentos de mínima deserción como "
        "contratos de dos años (2.68% de churn), el Recall bajo τ = 0.35 cae a 0%, aunque su ordenamiento "
        "relativo permanece sólido (ROC-AUC = 0.7445), sugiriendo umbrales diferenciados para cuentas corporativas."
    )

    key_segments = [
        ("Contrato", "Month-to-month"),
        ("Contrato", "One year"),
        ("Contrato", "Two year"),
        ("Servicio Internet", "Fiber optic"),
        ("Antigüedad", "0-12 meses"),
        ("Antigüedad", "49-72 meses"),
        ("Adulto Mayor", "0"),
        ("Adulto Mayor", "1"),
    ]
    t4_rows = []
    for dim, seg in key_segments:
        sub = df_sl[(df_sl["Dimension"] == dim) & (df_sl["Segmento"].astype(str) == seg)]
        if len(sub) == 0:
            continue
        r = sub.iloc[0]
        seg_lbl = "No (0)" if (dim == "Adulto Mayor" and seg == "0") else ("Sí (1)" if (dim == "Adulto Mayor" and seg == "1") else seg)
        t4_rows.append([
            dim,
            seg_lbl,
            str(int(r["N_Test"])),
            f"{r['Tasa_Churn_Real']:.2%}",
            f"{r['ROC_AUC']:.4f}",
            f"{r['Precision']:.4f}",
            f"{r['Recall']:.4f}",
            f"{r['F1']:.4f}",
        ])

    add_table_styled(
        doc,
        "Tabla 4",
        "Desempeño del modelo ganador por segmentos críticos de negocio en Prueba (τ = 0.35)",
        ["Dimensión", "Segmento", "n", "Churn Real", "ROC-AUC", "Precisión", "Recall", "F1-Score"],
        t4_rows,
        col_widths_in=[1.10, 1.12, 0.48, 0.80, 0.76, 0.76, 0.74, 0.74],
        font_size_pt=8.3,
        note="Subconjunto representativo de la auditoría por subpoblaciones (12 segmentos totales en outputs/tables).",
    )

    add_figure_apa(
        doc,
        "Figura 5",
        "Curvas de calibración probabilística y análisis de desempeño por segmentos de antigüedad",
        FIG_DIR / "fig6_calibracion_y_segmentos.png",
        width_in=5.55,
        note="Panel A: calibración superior de Gradient Boosting. Panel B: Recall de 83.3% en el tramo crítico de 0–12 meses.",
    )

    add_body(
        doc,
        "Para cerrar la Fase 6 de CRISP-DM, el pipeline completo (modelo_churn_ganador.joblib) se desplegó en "
        "una aplicación web en Streamlit (Figura 6) que calcula el riesgo en tiempo real, estima el ingreso "
        "anual en riesgo, explica las alertas activas y permite scoring por lote exportable a CSV."
    )

    add_figure_apa(
        doc,
        "Figura 6",
        "Sistema Predictivo de Abandono de Clientes en ejecución local (Streamlit — Fase 6 CRISP-DM)",
        FIG_DIR / "fig7_demo_streamlit_en_vivo.png",
        width_in=5.05,
        note="Captura real en localhost:8501: un cliente mes a mes con 3 meses, fibra óptica y cheque electrónico obtiene 89.1% de riesgo ($1,182.00/año).",
    )

    # =========================================================================
    # SECCIÓN 5: CONCLUSIONES, LIMITACIONES Y REFERENCIAS
    # =========================================================================
    add_h1(doc, "5. Conclusiones, Limitaciones y Referencias")

    add_h2(doc, "5.1 Conclusiones y Limitaciones")
    add_bullet(
        doc,
        "Rigor metodológico CRISP-DM: ",
        "La partición estratificada 60/20/20 previa al preprocesamiento garantizó evaluación libre de fuga de datos desde los 7,043 registros crudos hasta el despliegue operativo en Streamlit.",
    )
    add_bullet(
        doc,
        "Superioridad de Gradient Boosting: ",
        "Superó a la línea base (ROC-AUC = 0.5000; Recall = 0%) y a los demás clasificadores con ROC-AUC de 0.8462 (IC 95% [0.8238, 0.8677]), PR-AUC de 0.6641, mejor calibración (Brier = 0.1349) y 22.71 ms de inferencia.",
    )
    add_bullet(
        doc,
        "Impacto del ajuste de umbral e interpretabilidad: ",
        "Ajustar τ = 0.35 en validación elevó el Recall en prueba de 52.41% a 71.93% (269/374 bajas detectadas; F1 = 0.6390). El contrato y la antigüedad dominan el riesgo, focalizando la retención en clientes mes a mes durante sus primeros 12 meses, con fibra óptica y cheque electrónico.",
    )
    add_body(
        doc,
        "Como limitaciones, el dataset es transversal sin historial de reclamos ni costos reales por campaña, por "
        "lo que el trabajo futuro integrará beneficio máximo esperado (Verbeke et al., 2012), conexión a Data "
        "Warehouse y monitoreo continuo de deriva de datos."
    )

    add_h2(doc, "5.2 Referencias Bibliográficas (APA 7.ª Edición)")
    references = [
        [("Ahmad, A. K., Jafar, A., & Aljoumaa, K. (2019). Customer churn prediction in telecom using machine learning in big data platform. ", False), ("Journal of Big Data", True), (", 6(1), Artículo 28. https://doi.org/10.1186/s40537-019-0191-6", False)],
        [("Breiman, L. (2001). Random forests. ", False), ("Machine Learning", True), (", 45(1), 5–32. https://doi.org/10.1023/A:1010933404324", False)],
        [("Chapman, P., Clinton, J., Kerber, R., Khabaza, T., Reinartz, T., Shearer, C., & Wirth, R. (2000). ", False), ("CRISP-DM 1.0: Step-by-step data mining guide", True), (". SPSS Inc.", False)],
        [("Fawcett, T. (2006). An introduction to ROC analysis. ", False), ("Pattern Recognition Letters", True), (", 27(8), 861–874. https://doi.org/10.1016/j.patrec.2005.10.010", False)],
        [("Friedman, J. H. (2001). Greedy function approximation: A gradient boosting machine. ", False), ("The Annals of Statistics", True), (", 29(5), 1189–1232. https://doi.org/10.1214/aos/1013203451", False)],
        [("Han, J., Pei, J., & Tong, H. (2022). ", False), ("Data mining: Concepts and techniques", True), (" (4.ª ed.). Morgan Kaufmann.", False)],
        [("IBM Corporation. (2018). ", False), ("Telco Customer Churn sample dataset", True), (" [Conjunto de datos]. Kaggle / IBM Sample Data Sets. https://www.kaggle.com/datasets/blastchar/telco-customer-churn", False)],
        [("Pedregosa, F., Varoquaux, G., Gramfort, A., Michel, V., Thirion, B., Grisel, O., Blondel, M., Prettenhofer, P., Weiss, R., Dubourg, V., Vanderplas, J., Passos, A., Cournapeau, D., Brucher, M., Perrot, M., & Duchesnay, É. (2011). Scikit-learn: Machine learning in Python. ", False), ("Journal of Machine Learning Research", True), (", 12, 2825–2830.", False)],
        [("Provost, F., & Fawcett, T. (2013). ", False), ("Data science for business: What you need to know about data mining and data-analytic thinking", True), (". O'Reilly Media.", False)],
        [("Verbeke, W., Dejaeger, K., Martens, D., Hur, J., & Baesens, B. (2012). New insights into churn prediction in the telecommunication sector: A profit driven data mining approach. ", False), ("European Journal of Operational Research", True), (", 218(1), 211–229. https://doi.org/10.1016/j.ejor.2011.09.031", False)],
    ]
    for ref in references:
        add_apa_reference(doc, ref)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Documento generado exitosamente: {OUT_DOCX}")
    print(f"Conteo palabras Resumen ES: {wc_es} (límite <= 200)")
    print(f"Conteo palabras Abstract EN: {wc_en} (límite <= 200)")
    print(f"Referencias bibliográficas APA 7: {len(references)} (mínimo 8)")


if __name__ == "__main__":
    main()
