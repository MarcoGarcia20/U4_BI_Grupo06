"""
Generador del Guion de Exposición, Protocolo de Demo en Vivo y Banco de Preguntas
Universidad Nacional de Piura — Inteligencia de Negocios — Unidad IV — Grupo 6
Subcapítulo 4.5 (Enfoque A: Clasificación y Abandono/Churn bajo CRISP-DM)
"""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor

BASE_DIR = Path(__file__).resolve().parents[1]
OUT_DOCX = BASE_DIR / "outputs" / "Guion_Exposicion_Grupo6_Churn.docx"

NAVY = RGBColor(0x0D, 0x1F, 0x3C)
BLUE = RGBColor(0x1B, 0x3B, 0x6F)
TEAL = RGBColor(0x0D, 0x94, 0x88)
DARK = RGBColor(0x1A, 0x20, 0x2C)
MUTED = RGBColor(0x4A, 0x55, 0x68)


def set_cell_shading(cell, fill_hex: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=60, bottom=60, left=90, right=90):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="1B3B6F", inner_color="D5DEE8"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="8" w:space="0" w:color="{border_color}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{border_color}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{inner_color}"/>'
        f'  <w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_h1(doc: Document, text: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = NAVY
    return p


def add_h2(doc: Document, text: str, color: RGBColor = TEAL):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(12)
    r.font.bold = True
    r.font.color.rgb = color
    return p


def add_p(doc: Document, text: str, bold_prefix: str = "", space_after: float = 4):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.25
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(11)
        rb.font.bold = True
        rb.font.color.rgb = BLUE
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(11)
    r.font.color.rgb = DARK
    return p


def add_bullet(doc: Document, lead: str, body: str):
    p = doc.add_paragraph(style="List Bullet")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.2
    p.paragraph_format.space_after = Pt(3)
    rb = p.add_run(lead)
    rb.font.name = "Calibri"
    rb.font.size = Pt(10.5)
    rb.font.bold = True
    rb.font.color.rgb = NAVY
    r = p.add_run(body)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.color.rgb = DARK
    return p


def main():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(2.2)
    sec.right_margin = Cm(2.2)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    normal.font.color.rgb = DARK

    # Encabezado principal
    pt = doc.add_paragraph()
    pt.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pt.paragraph_format.space_after = Pt(2)
    rt = pt.add_run("GUION DE EXPOSICIÓN, DEMO EN VIVO Y BANCO DE PREGUNTAS — GRUPO 6")
    rt.font.name = "Calibri"
    rt.font.size = Pt(16)
    rt.font.bold = True
    rt.font.color.rgb = NAVY

    ps = doc.add_paragraph()
    ps.alignment = WD_ALIGN_PARAGRAPH.LEFT
    ps.paragraph_format.space_after = Pt(8)
    rs = ps.add_run(
        "Universidad Nacional de Piura • Inteligencia de Negocios (Unidad IV — Subcapítulo 4.5 Enfoque A: Churn bajo CRISP-DM)\n"
        "Docente: Ing. Henry Mitchell Taype Cruzado  |  Sustentación: Martes 08/12/2026 (Turno 1)  |  Tiempo Oficial: 18 + 5 + 5 min"
    )
    rs.font.name = "Calibri"
    rs.font.size = Pt(10.5)
    rs.font.italic = True
    rs.font.color.rgb = MUTED

    # =========================================================================
    # 1. TABLA MAESTRA DE DISTRIBUCIÓN
    # =========================================================================
    add_h1(doc, "1. Distribución Equitativa del Equipo (28 Minutos Totales)")
    tbl = doc.add_table(rows=8, cols=5)
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    tbl.autofit = False
    set_table_borders(tbl)
    widths = [0.65, 2.25, 0.95, 0.95, 2.00]
    headers = ["Orden", "Integrante (Grupo 6)", "Slides", "Tiempo", "Bloque Temático"]
    for j, h in enumerate(headers):
        cell = tbl.rows[0].cells[j]
        cell.width = Inches(widths[j])
        set_cell_shading(cell, "0D1F3C")
        set_cell_margins(cell)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(10)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    schedule = [
        ("1", "García Pinday, Marco Josué", "1 – 4", "0:00 – 3:00", "Apertura, problema de negocio, estado del arte y objetivos."),
        ("2", "Lertua Coico, Joel Sebastián", "5 – 7", "3:00 – 6:00", "Metodología CRISP-DM (6 fases), perfilado dataset y EDA."),
        ("3", "Macalupú Chávez, Jeancarlos Daniel", "8 – 10", "6:00 – 9:00", "Pipeline sin fuga 60/20/20, algoritmos y paradoja Accuracy."),
        ("4", "Navarrete Orosco, Marvin Isaac", "11 – 13", "9:00 – 12:00", "Comparativa 5-Fold/Prueba IC 95%, ROC/PR y sobreajuste."),
        ("5", "Periche Chapilliquén, José Rodrigo", "14 – 16", "12:00 – 15:00", "Umbral óptimo τ = 0.35, matrices confusión y drivers."),
        ("6", "Pulache Pulache, Jaime Jonathan", "17 – 18 (+20)", "15:00 – 18:00", "Calibración, segmentos, plan de retención y cierre."),
        ("DEMO", "Marco García + Todo el Grupo 6", "19 → App → 20", "18:00 – 28:00", "5 min Demo en vivo Streamlit + cierre Slide 20 + 5 min Preguntas."),
    ]
    for i, rvals in enumerate(schedule, start=1):
        bg = "E6F7F5" if i == 7 else ("F4F6FA" if i % 2 == 0 else "FFFFFF")
        for j, v in enumerate(rvals):
            cell = tbl.rows[i].cells[j]
            cell.width = Inches(widths[j])
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=45, bottom=45, left=80, right=80)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            r = p.add_run(v)
            r.font.name = "Calibri"
            r.font.size = Pt(9.8)
            if i == 7 or j in (0, 1):
                r.font.bold = (i == 7 or j == 0)

    # =========================================================================
    # 2. GUION DETALLADO POR EXPOSITOR (18 MINUTOS)
    # =========================================================================
    add_h1(doc, "2. Guion Hablado Diapositiva por Diapositiva (18 Minutos Técnicos)")

    bloques = [
        (
            "BLOQUE 1 — García Pinday, Marco Josué (Slides 1 a 4 | Min 0:00 – 3:00)",
            [
                ("Slide 1 (Portada — 30 s): ", "«Buenos días Ingeniero Henry Taype y compañeros. Somos el Grupo 6 y presentaremos nuestra investigación aplicada del Subcapítulo 4.5, Enfoque A: una solución predictiva de clasificación para detectar el abandono de clientes o churn en telecomunicaciones aplicando íntegramente CRISP-DM en Python.»"),
                ("Slide 2 (Agenda — 30 s): ", "«Hemos dividido nuestra exposición técnica en 6 bloques de 3 minutos exactos —uno por cada integrante—, seguidos de 5 minutos de demostración en vivo de nuestra aplicación en Streamlit y 5 minutos para sus preguntas.»"),
                ("Slide 3 (Problema de Negocio — 60 s): ", "«En las unidades previas dominamos Data Warehouses y cubos OLAP, pero esa analítica descriptiva es reactiva: nos dice cuántos clientes cancelaron cuando el ingreso ya se perdió. En telecomunicaciones, captar un cliente nuevo cuesta entre 5 y 7 veces más que retener uno actual, y en nuestro caso el 26.54% de la cartera abandonó. Con minería de datos predictiva pasamos a un enfoque proactivo: anticipar quién se irá antes de que solicite la baja.»"),
                ("Slide 4 (Estado del Arte y Objetivos — 60 s): ", "«La literatura especializada —Breiman, Friedman, Ahmad y Verbeke— demuestra que los métodos de ensamble superan a modelos simples en datos tabulares y que medir solo Accuracy fracasa ante clases desbalanceadas. Nuestro objetivo general es diseñar, validar y desplegar un modelo de churn bajo CRISP-DM sin fuga de datos, optimizando el umbral y entregando una app funcional. Doy pase a mi compañero Joel Lertua.»"),
            ],
        ),
        (
            "BLOQUE 2 — Lertua Coico, Joel Sebastián (Slides 5 a 7 | Min 3:00 – 6:00)",
            [
                ("Slide 5 (Arquitectura CRISP-DM — 60 s): ", "«Gracias Marco. Adoptamos el estándar industrial CRISP-DM en sus seis fases completas: partimos definiendo los costos asimétricos del negocio, auditamos 7,043 clientes, preparamos un pipeline sin fuga de datos, entrenamos 5 clasificadores en validación cruzada, los auditamos con métricas desbalanceadas e intervalos de confianza, y cerramos con despliegue real en Streamlit.»"),
                ("Slide 6 (Perfilado Dataset — 60 s): ", "«Trabajamos con el dataset público IBM Telco Customer Churn: 7,043 clientes únicos, cero duplicados, 21 columnas y una tasa de churn de 26.54%. Al auditar la calidad detectamos 11 registros con TotalCharges en blanco. En lugar de eliminarlos, comprobamos que el 100% correspondía a clientes recién suscritos con tenure igual a cero; por ello imputamos 0.0 y añadimos una variable bandera para preservar esa señal.»"),
                ("Slide 7 (EDA — 60 s): ", "«En la Figura 1 se observan tres hallazgos decisivos: primero, el contrato mes a mes tiene 42.7% de abandono frente a solo 2.8% en dos años; segundo, quienes pagan con cheque electrónico presentan 45.3% de deserción, casi el triple del débito automático; tercero, la densidad de bajas se concentra bruscamente en los primeros 12 meses. Doy pase a Jeancarlos Macalupú.»"),
            ],
        ),
        (
            "BLOQUE 3 — Macalupú Chávez, Jeancarlos Daniel (Slides 8 a 10 | Min 6:00 – 9:00)",
            [
                ("Slide 8 (Pipeline Sin Fuga — 60 s): ", "«Gracias Joel. Uno de los mayores cuidados técnicos fue impedir la fuga de datos o data leakage: aplicamos una partición estratificada fija 60% entrenamiento, 20% validación y 20% prueba ANTES de ajustar cualquier escalador o codificador. Dentro de un Pipeline de Scikit-learn integramos 3 variables derivadas deterministas: la bandera de cargos faltantes, el conteo de servicios adicionales (0 a 6) y la razón entre cargo mensual y antigüedad.»"),
                ("Slide 9 (Stack y Algoritmos — 60 s): ", "«Evaluamos cinco clasificadores progresivos bajo la misma semilla fija en Python 3.12: un Baseline ingenuo como piso mínimo, Regresión Logística penalizada L2, Árbol de Decisión CART podado, Random Forest con 300 árboles y Gradient Boosting secuencial con 120 árboles poco profundos y tasa de aprendizaje 0.05.»"),
                ("Slide 10 (Métricas y Paradoja Accuracy — 60 s): ", "«Aquí se aprecia la paradoja de la exactitud: el Baseline predice que nadie abandona y logra 73.46% de Accuracy, pero su Recall es 0% porque no detecta ni una sola fuga. Por eso evaluamos ROC-AUC, PR-AUC, Precisión, Recall, F1-Score y Brier Score para verificar calibración. Doy pase a Marvin Navarrete.»"),
            ],
        ),
        (
            "BLOQUE 4 — Navarrete Orosco, Marvin Isaac (Slides 11 a 13 | Min 9:00 – 12:00)",
            [
                ("Slide 11 (Tabla Comparativa — 60 s): ", "«Gracias Jeancarlos. En la Tabla 2 comparamos los cinco modelos en validación cruzada 5-Fold y luego una sola vez sobre los 1,409 clientes de Prueba. Gradient Boosting obtuvo el primer lugar en validación cruzada (0.8495) y confirmó su liderazgo en Prueba con ROC-AUC de 0.8462, mayor PR-AUC de 0.6641, menor error probabilístico Brier de 0.1349 e inferencia de apenas 22.71 milisegundos.»"),
                ("Slide 12 (Curvas ROC y PR — 60 s): ", "«Visualmente, en el Panel A la curva roja de Gradient Boosting domina por encima del azar (0.500), y en el Panel B —curva Precisión-Recall, clave para clases minoritarias— alcanza un Average Precision de 0.664, más que duplicando la prevalencia base de 0.265.»"),
                ("Slide 13 (IC 95% y Sobreajuste — 60 s): ", "«Para garantizar rigor estadístico calculamos intervalos de confianza al 95% con 1,000 remuestreos bootstrap y auditamos el sobreajuste midiendo la brecha entre entrenamiento y validación. Gradient Boosting mantiene una brecha controlada de +0.042, probando buena generalización gracias a su profundidad acotada y submuestreo. Doy pase a José Periche.»"),
            ],
        ),
        (
            "BLOQUE 5 — Periche Chapilliquén, José Rodrigo (Slides 14 a 16 | Min 12:00 – 15:00)",
            [
                ("Slide 14 (Umbral Óptimo τ = 0.35 — 60 s): ", "«Gracias Marvin. Con el umbral por defecto de 0.50, Gradient Boosting lograba 68.06% de Precisión pero solo 52.41% de Recall porque sus probabilidades están calibradas a la prevalencia real de 26.5%. Al barrer umbrales exclusivamente en Validación sin tocar Prueba, el umbral 0.35 maximizó el F1-Score y elevó el Recall en Prueba en casi 20 puntos porcentuales —hasta 71.93%— sosteniendo 57.48% de Precisión y el F1 más alto del estudio: 0.6390.»"),
                ("Slide 15 (Matrices de Confusión — 60 s): ", "«En la matriz de confusión de la Figura 3 vemos el impacto práctico: Gradient Boosting con umbral 0.35 capta 269 de los 374 abandonos reales y clasifica correctamente 836 de 1,035 clientes retenidos, generando 199 falsas alarmas frente a 275 en Random Forest y 289 en Regresión Logística —es decir, reduce en más de 27% el gasto en incentivos innecesarios.»"),
                ("Slide 16 (Interpretabilidad — 60 s): ", "«Mediante importancia por permutación (20 repeticiones en Prueba), abrimos la caja negra: el tipo de contrato (caída de 0.0738 en AUC) y la antigüedad (0.0544) dominan la predicción, seguidos por fibra óptica, cargo mensual y ausencia de seguridad o soporte técnico. Doy pase a Jaime Pulache.»"),
            ],
        ),
        (
            "BLOQUE 6 — Pulache Pulache, Jaime Jonathan (Slides 17 y 18 | Min 15:00 – 18:00 + Cierre Slide 20 tras Demo)",
            [
                ("Slide 17 (Calibración y Segmentos — 90 s): ", "«Gracias José. En el Panel A observamos otra ventaja decisiva de Gradient Boosting: su curva sigue la diagonal de calibración ideal (Brier 0.135), lo que significa que un 70% de riesgo predicho refleja realmente cerca de 7 fugas cada 10 clientes; los modelos balanceados, en cambio, sobreestiman la probabilidad. Por segmentos, logramos Recall superior al 81% en clientes nuevos de 0–12 meses, fibra óptica, mes a mes y adultos mayores, mientras en contratos a 2 años (2.7% de churn) conviene un umbral específico para cuentas corporativas.»"),
                ("Slide 18 (Estrategia de Retención — 90 s): ", "«Traducimos la analítica en tres acciones comerciales inmediatas: migrar clientes mes a mes a planes anuales, incentivar el paso de cheque electrónico a débito automático y ofrecer 3 meses bonificados de soporte técnico y seguridad durante el onboarding de los primeros 12 meses, priorizando siempre por Probabilidad × Ingreso Anual en Riesgo. Con esto completamos los 18 minutos técnicos y damos pase a la Slide 19 para la demostración práctica en vivo en Streamlit.»"),
                ("Slide 20 (Cierre tras la Demo en Vivo — 30 s antes de Preguntas): ", "«En conclusión, cerramos las 6 fases de CRISP-DM sin fuga de datos, con Gradient Boosting como ganador validado (ROC-AUC 0.8462, Recall 71.93% en τ = 0.35), dejando las limitaciones y líneas futuras claras. Muchas gracias, quedamos atentos a sus preguntas.»"),
            ],
        ),
    ]

    for b_title, items in bloques:
        add_h2(doc, b_title, TEAL)
        for lead, body in items:
            add_p(doc, body, bold_prefix=lead, space_after=3.5)

    # =========================================================================
    # 3. PROTOCOLO DEMO EN VIVO (5 MINUTOS)
    # =========================================================================
    add_h1(doc, "3. Protocolo de Demostración Práctica en Vivo (Min 18:00 – 23:00)")
    add_p(
        doc,
        "Antes de iniciar la sustentación, abrir PowerShell en la carpeta del proyecto y dejar corriendo Streamlit en http://localhost:8501 con el comando:",
        bold_prefix="Preparación previa (5 min antes de exponer): ",
    )
    add_p(
        doc,
        'cd "C:\\Users\\MARCO\\Desktop\\Proyectos_VSCode\\PROYECTOS PYTHON\\U4_BI_Grupo06" ; .\\.venv\\Scripts\\streamlit.exe run app\\demo_churn_streamlit.py',
        bold_prefix="Comando: ",
    )
    add_bullet(doc, "Min 18:00 – 19:30 (Caso 1 — Alto Riesgo): ", "Seleccionar el perfil 'Cliente de Alto Riesgo' (Month-to-month, 3 meses, Fiber optic, Electronic check, $98.50, sin soporte ni seguridad). Mostrar al docente el resultado en vivo: 89.1% de probabilidad de abandono, decisión ABANDONO bajo τ = 0.35, $1,182.00 anuales en riesgo y las alertas explicativas.")
    add_bullet(doc, "Min 19:30 – 21:00 (Caso 2 — Simulación What-If en tiempo real): ", "Manteniendo ese mismo cliente, aplicar las 3 palancas comerciales delante del docente: cambiar Contrato a 'One year', Método de Pago a 'Credit card (automatic)' y activar 'TechSupport = Yes' + 'OnlineSecurity = Yes'. Mostrar cómo la probabilidad cae drásticamente hacia riesgo bajo/medio en tiempo real.")
    add_bullet(doc, "Min 21:00 – 22:00 (Ajuste de Umbral y Gráficos): ", "Mover el deslizador del umbral τ en la barra lateral (de 0.50 a 0.35 y 0.25) explicando cómo el gerente regula la sensibilidad según el presupuesto comercial, y mostrar brevemente la pestaña 'Resultados y Gráficos CRISP-DM'.")
    add_bullet(doc, "Min 22:00 – 23:00 (Predicción por Lote / Batch): ", "Abrir la pestaña 'Predicción por Lote (Batch)', cargar un subconjunto CSV de clientes y mostrar la tabla priorizada con botón de descarga CSV lista para el CRM.")

    # =========================================================================
    # 4. BANCO DE 10 PREGUNTAS PROBABLES DEL DOCENTE
    # =========================================================================
    add_h1(doc, "4. Banco de 10 Preguntas Probables del Docente (Evaluación Individual)")
    add_p(
        doc,
        "Todos los integrantes deben estudiar estas 10 respuestas cortas y precisas para responder con solvencia ante cualquier pregunta individual del Ing. Henry Taype:",
    )

    qas = [
        ("1. ¿Por qué no usaron Accuracy (Exactitud) como métrica principal?",
         "Porque las clases están desbalanceadas (73.46% retenidos vs. 26.54% abandonos). Nuestro Baseline predice siempre 'No abandona' y logra 73.46% de Accuracy con 0% de Recall. Por eso usamos ROC-AUC, PR-AUC, Precisión, Recall y F1-Score."),
        ("2. ¿Cómo aseguraron que no hubo fuga de datos (data leakage)?",
         "Ejecutamos la partición estratificada 60/20/20 ANTES de ajustar cualquier transformador. Tanto el codificador ordinal, el OneHotEncoder como el StandardScaler se encapsularon dentro de un Pipeline de Scikit-learn que hace fit únicamente sobre entrenamiento."),
        ("3. ¿Por qué eligieron Gradient Boosting si Random Forest tuvo mayor Recall (79.4% vs. 71.9%)?",
         "Primero, seleccionamos al ganador por ROC-AUC en Validación Cruzada (0.8495 vs. 0.8471) sin sesgo de prueba. Segundo, Gradient Boosting obtuvo mayor Test ROC-AUC (0.8462), mayor PR-AUC (0.6641), mayor F1 (0.6390), probabilidades calibradas (Brier 0.1349 vs. 0.1632) y redujo en 27.6% las falsas alarmas (199 vs. 275 FP)."),
        ("4. ¿Cómo determinaron el umbral 0.35 y por qué no dejaron 0.50?",
         "El umbral 0.50 asume clases equilibradas y costos iguales. Como el churn real es 26.5%, con 0.50 el Recall bajaba a 52.4%. Probamos una rejilla de umbrales SOLO sobre el conjunto de Validación (20%) y 0.35 maximizó el F1 (0.6434), trasladando ese óptimo a Prueba (F1 = 0.6390, Recall = 71.9%)."),
        ("5. ¿Qué hicieron con los 11 valores faltantes de TotalCharges?",
         "Verificamos que las 11 filas tenían tenure = 0 (clientes nuevos sin primer mes facturado). En vez de borrarlas y perder señal de clientes recién llegados, imputamos 0.0 y creamos la variable binaria total_charges_missing."),
        ("6. ¿Qué significa el Brier Score de 0.1349 y por qué importa al negocio?",
         "El Brier Score mide el error cuadrático medio entre probabilidades predichas y resultados reales (0 es perfecto). Los modelos con class_weight='balanced' deforman sus probabilidades al alza (Brier ~0.168), mientras Gradient Boosting (0.1349) produce probabilidades calibradas confiables para calcular ingreso esperado en riesgo."),
        ("7. ¿Cómo comprobaron que el modelo no tiene sobreajuste (overfitting)?",
         "Comparamos ROC-AUC en Entrenamiento (60%), Validación (20%) y Prueba (20%), además de 5-Fold CV. La brecha Train–Val de Gradient Boosting fue de solo +0.042 (y Val vs. Test prácticamente idénticos: 0.842 vs. 0.846), gracias a max_depth = 3, learning_rate = 0.05 y subsample = 0.8."),
        ("8. ¿Cómo calcularon la importancia de variables y por qué usaron permutación?",
         "Usamos permutation_importance (20 repeticiones en Prueba midiendo la caída en ROC-AUC). A diferencia de la impureza interna de los árboles, la permutación es agnóstica al modelo, evita sesgo hacia variables de alta cardinalidad y evalúa la contribución real a la generalización."),
        ("9. En contratos a 2 años el Recall fue 0% con umbral 0.35. ¿El modelo falló?",
         "No: ese segmento tiene apenas 2.68% de churn (9 casos en 336 clientes), por lo que casi ninguno supera una probabilidad absoluta de 0.35. Sin embargo, su ROC-AUC sigue siendo 0.7445, lo que prueba que el modelo sí ordena bien el riesgo internamente; bastaría un umbral más bajo si se auditan cuentas corporativas VIP."),
        ("10. ¿Cómo se integraría esta solución a un entorno real de BI corporativo?",
         "El archivo modelo_churn_ganador.joblib se ejecutaría mensualmente en batch sobre las vistas del Data Warehouse (por ejemplo vía Airflow/cron o Python en SQL/Power BI), escribiendo la probabilidad calibrada en una tabla de hechos que alimentaría tableros ejecutivos en Power BI y listas de campaña en el CRM."),
    ]
    for q, a in qas:
        add_p(doc, a, bold_prefix=f"{q}\nRespuesta: ", space_after=5)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Guion generado exitosamente: {OUT_DOCX}")


if __name__ == "__main__":
    main()
