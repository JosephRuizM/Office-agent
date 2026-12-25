import os
import io
import time
import requests
from PIL import Image
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.utils import get_column_letter
from pptx import Presentation
from pptx.util import Inches as PptxInches, Pt as PptxPt
from pptx.dml.color import RGBColor as PptxRGB
from ddgs import DDGS


def buscar_internet(consulta: str) -> str:
    """Busca información actualizada en internet sobre un tema dado."""
    print(f"🔍 [Herramienta] Buscando en internet: '{consulta}'...")
    try:
        time.sleep(0.8)
        resultados = DDGS().text(consulta, max_results=5)
        texto_resultados = ""
        for r in resultados:
            texto_resultados += f"- Título: {r['title']}\n  URL: {r['href']}\n  Resumen: {r['body']}\n\n"
        return texto_resultados if texto_resultados else "No se encontraron resultados."
    except Exception as e:
        return f"Error al buscar en internet: {e}"


def _agregar_numero_pagina(section):
    """Agrega numeración de página en la esquina superior derecha (estándar APA 7 / MLA)."""
    header = section.header
    p = header.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = p.add_run()
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)
def crear_word_profesional(
    nombre_archivo: str,
    titulo: str,
    autor: str,
    institucion: str,
    secciones: list[dict],
    referencias: list[str],
    estilo: str = "apa7",
    idioma: str = "es"
) -> str:
    """
    Crea un documento Word (.docx) profesional soportando múltiples estándares y lo abre.
    - estilo: 'apa7' (académico general), 'ieee' (ingeniería/técnico), 'ejecutivo' (negocios/reportes), 'mla' (humanidades).
    - idioma: 'es' (Español) o 'en' (Inglés).
    - secciones: lista de diccionarios con 'subtitulo' (str) y 'parrafos' (list[str]).
    """
    estilo = estilo.lower().strip()
    idioma = idioma.lower().strip()
    print(f"📝 [Herramienta] Creando Word ({estilo.upper()} | {idioma.upper()}): '{nombre_archivo}'...")

    if not nombre_archivo.endswith(".docx"):
        nombre_archivo += ".docx"

    doc = docx.Document()

    etiquetas = {
        "es": {"curso": "Curso / Asignatura", "prof": "Profesor", "fecha": "Fecha", "ref": "Referencias"},
        "en": {"curso": "Course", "prof": "Instructor", "fecha": "Date", "ref": "References" if estilo != "mla" else "Works Cited"}
    }.get(idioma, {"curso": "Curso", "prof": "Profesor", "fecha": "Fecha", "ref": "Referencias"})

    for section in doc.sections:
        margen = Inches(0.75) if estilo == "ieee" else Inches(1.0)
        section.top_margin = margen
        section.bottom_margin = margen
        section.left_margin = margen
        section.right_margin = margen
        if estilo in ["apa7", "mla"]:
            _agregar_numero_pagina(section)

    style_normal = doc.styles['Normal']
    if estilo == "ejecutivo":
        style_normal.font.name = 'Calibri'
        style_normal.font.size = Pt(11)
        style_normal.paragraph_format.line_spacing = 1.15
        style_normal.paragraph_format.space_after = Pt(8)
    elif estilo == "ieee":
        style_normal.font.name = 'Times New Roman'
        style_normal.font.size = Pt(10)
        style_normal.paragraph_format.line_spacing = 1.0
        style_normal.paragraph_format.space_after = Pt(4)
    else:
        style_normal.font.name = 'Times New Roman'
        style_normal.font.size = Pt(12)
        style_normal.paragraph_format.line_spacing = 2.0
        style_normal.paragraph_format.space_after = Pt(0)

    if estilo == "apa7":
        for _ in range(3):
            doc.add_paragraph()
        p_tit = doc.add_paragraph()
        p_tit.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_tit.add_run(titulo).bold = True
        doc.add_paragraph()
        for dato in [autor, institucion, etiquetas["curso"], etiquetas["prof"], etiquetas["fecha"]]:
            p = doc.add_paragraph(dato)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_page_break()

        p_cuerpo_tit = doc.add_paragraph()
        p_cuerpo_tit.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cuerpo_tit.add_run(titulo).bold = True

    elif estilo == "mla":
        for dato in [autor, etiquetas["prof"], etiquetas["curso"], etiquetas["fecha"]]:
            p = doc.add_paragraph(dato)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_tit = doc.add_paragraph()
        p_tit.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_tit.add_run(titulo)

    elif estilo == "ieee":
        p_tit = doc.add_paragraph()
        p_tit.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_t = p_tit.add_run(titulo)
        run_t.bold = True
        run_t.font.size = Pt(18)

        p_aut = doc.add_paragraph()
        p_aut.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_aut.add_run(f"{autor}\n{institucion}").italic = True
        doc.add_paragraph()

    elif estilo == "ejecutivo":
        p_tit = doc.add_paragraph()
        run_t = p_tit.add_run(titulo.upper())
        run_t.bold = True
        run_t.font.size = Pt(20)
        run_t.font.color.rgb = RGBColor(15, 32, 67)

        p_meta = doc.add_paragraph()
        run_m = p_meta.add_run(f"{autor}  |  {institucion}")
        run_m.font.color.rgb = RGBColor(100, 110, 125)
        run_m.font.size = Pt(10)
        doc.add_paragraph()

    for idx, sec in enumerate(secciones, start=1):
        subtitulo = sec.get("subtitulo", "")
        parrafos = sec.get("parrafos", [])

        if subtitulo:
            p_sub = doc.add_paragraph()
            if estilo == "apa7":
                p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_sub.add_run(subtitulo).bold = True
            elif estilo == "ieee":
                p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r_sub = p_sub.add_run(f"{idx}. {subtitulo.upper()}")
                r_sub.bold = True
            elif estilo == "ejecutivo":
                p_sub.paragraph_format.space_before = Pt(12)
                r_sub = p_sub.add_run(subtitulo)
                r_sub.bold = True
                r_sub.font.size = Pt(13)
                r_sub.font.color.rgb = RGBColor(0, 120, 212)
            else:
                p_sub.add_run(subtitulo).bold = True

        for texto in parrafos:
            p = doc.add_paragraph(texto)
            if estilo in ["apa7", "mla"]:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.first_line_indent = Inches(0.5)
            elif estilo in ["ieee", "ejecutivo"]:
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    if referencias:
        if estilo in ["apa7", "mla"]:
            doc.add_page_break()
        p_ref_tit = doc.add_paragraph()
        if estilo == "apa7":
            p_ref_tit.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_ref_tit.add_run(etiquetas["ref"]).bold = True
        elif estilo == "mla":
            p_ref_tit.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_ref_tit.add_run(etiquetas["ref"])
        elif estilo == "ieee":
            p_ref_tit.paragraph_format.space_before = Pt(10)
            p_ref_tit.add_run(etiquetas["ref"].upper()).bold = True
        else:
            p_ref_tit.paragraph_format.space_before = Pt(14)
            r_ref = p_ref_tit.add_run(etiquetas["ref"])
            r_ref.bold = True
            r_ref.font.color.rgb = RGBColor(15, 32, 67)

        for i, ref in enumerate(referencias, start=1):
            p_ref = doc.add_paragraph()
            if estilo in ["apa7", "mla"]:
                p_ref.add_run(ref)
                p_ref.paragraph_format.left_indent = Inches(0.5)
                p_ref.paragraph_format.first_line_indent = Inches(-0.5)
            elif estilo == "ieee":
                p_ref.add_run(f"[{i}] {ref}")
            else:
                p_ref.add_run(f"• {ref}")

    doc.save(nombre_archivo)
    os.startfile(nombre_archivo)
    return f"Documento '{nombre_archivo}' creado con estándar '{estilo.upper()}' ({idioma.upper()}) y abierto."
def crear_excel_estadistico(
    nombre_archivo: str,
    nombre_hoja: str,
    encabezados: list[str],
    filas: list[list],
    tipo_grafico: str = "ninguno",
    incluir_totales: bool = False
) -> str:
    """
    Crea un Excel ejecutivo, centrado, con bordes, fila de totales opcional y gráfico estadístico.
    tipo_grafico: 'vertical', 'horizontal', 'histograma', 'pastel' o 'ninguno'.
    """
    print(f"📊 [Herramienta] Creando Excel profesional: '{nombre_archivo}'...")
    if not nombre_archivo.endswith(".xlsx"):
        nombre_archivo += ".xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = nombre_hoja[:31]
    ws.freeze_panes = "A2"

    estilo_header = PatternFill(start_color="0F2043", end_color="0F2043", fill_type="solid")
    fuente_header = Font(name="Calibri", color="FFFFFF", bold=True, size=11)
    fuente_datos = Font(name="Calibri", color="222222", size=11)
    alineacion_centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    borde_fino = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9")
    )

    ws.append(encabezados)
    ws.row_dimensions.height = 26
    for cell in ws[1]:
        cell.fill = estilo_header
        cell.font = fuente_header
        cell.alignment = alineacion_centro
        cell.border = borde_fino

    for fila in filas:
        fila_limpia = []
        for valor in fila:
            try:
                fila_limpia.append(float(valor))
            except (ValueError, TypeError):
                fila_limpia.append(valor)
        ws.append(fila_limpia)

    num_filas_datos = len(filas)

    for row in ws.iter_rows(min_row=2, max_row=num_filas_datos + 1):
        ws.row_dimensions[row[0].row].height = 22
        for cell in row:
            cell.font = fuente_datos
            cell.alignment = alineacion_centro
            cell.border = borde_fino
            if isinstance(cell.value, float):
                cell.number_format = '#,##0.00' if not cell.value.is_integer() else '#,##0'

    if incluir_totales and num_filas_datos > 0:
        fila_total_idx = num_filas_datos + 2
        ws.cell(row=fila_total_idx, column=1, value="TOTAL").font = Font(name="Calibri", bold=True)
        ws.cell(row=fila_total_idx, column=1).alignment = alineacion_centro

        for col_idx in range(2, len(encabezados) + 1):
            col_letra = get_column_letter(col_idx)
            primer_val = ws.cell(row=2, column=col_idx).value
            celda_tot = ws.cell(row=fila_total_idx, column=col_idx)
            if isinstance(primer_val, (int, float)):
                celda_tot.value = f"=SUM({col_letra}2:{col_letra}{num_filas_datos + 1})"
                celda_tot.number_format = '#,##0.00'
                celda_tot.font = Font(name="Calibri", bold=True)
                celda_tot.alignment = alineacion_centro
                celda_tot.border = Border(top=Side(style="thin", color="0F2043"), bottom=Side(style="double", color="0F2043"))

    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            val_str = str(cell.value or "")
            if not val_str.startswith("="):
                max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = max(max_len + 6, 15)

    if tipo_grafico != "ninguno" and num_filas_datos > 0 and len(encabezados) >= 2:
        data = Reference(ws, min_col=2, min_row=1, max_row=num_filas_datos + 1)
        cats = Reference(ws, min_col=1, min_row=2, max_row=num_filas_datos + 1)
        col_destino = get_column_letter(len(encabezados) + 2) + "2"

        if tipo_grafico in ["vertical", "horizontal", "histograma"]:
            chart = BarChart()
            chart.type = "bar" if tipo_grafico == "horizontal" else "col"
            if tipo_grafico == "histograma":
                chart.gapWidth = 0
            chart.title = f"{encabezados[1]} por {encabezados[0]}"
            chart.y_axis.title = encabezados[1]
            chart.x_axis.title = encabezados[0]
            chart.width = 16
            chart.height = 10
            chart.add_data(data, titles_from_data=True)
            chart.set_categories(cats)
            chart.legend = None
            ws.add_chart(chart, col_destino)

        elif tipo_grafico == "pastel":
            chart = PieChart()
            chart.title = f"Distribución: {encabezados[1]}"
            chart.width = 15
            chart.height = 10
            chart.add_data(data, titles_from_data=True)
            chart.set_categories(cats)
            ws.add_chart(chart, col_destino)

    wb.save(nombre_archivo)
    os.startfile(nombre_archivo)
    return f"Excel '{nombre_archivo}' generado profesionalmente y abierto."


def _descargar_imagen(consulta: str) -> io.BytesIO | None:
    """Busca una imagen evitando rate-limits, la convierte a PNG compatible con PowerPoint y la devuelve en memoria."""
    headers = {"User-Agent": "AsistenteEstudiantilIA/1.0 (contacto@ejemplo.com) Python-Requests"}
    urls_candidatas = []

    try:
        time.sleep(1.2)
        resultados = DDGS().images(consulta, max_results=5)
        urls_candidatas.extend([r.get("image") for r in resultados if r.get("image")])
    except Exception:
        print(f"⚠️ DDG limitado ({consulta}), buscando en Wikimedia...")

    try:
        wiki_api = "https://wikimedia.org"
        palabras_clave = " ".join(consulta.split()[:3])
        params = {
            "action": "query",
            "generator": "search",
            "gsrsearch": f"filetype:bitmap {palabras_clave}",
            "gsrnamespace": 6,
            "gsrlimit": 5,
            "prop": "imageinfo",
            "iiprop": "url",
            "format": "json"
        }
        resp_wiki = requests.get(wiki_api, params=params, headers=headers, timeout=6).json()
        pages = resp_wiki.get("query", {}).get("pages", {})
        for page in pages.values():
            info = page.get("imageinfo", [])
            if info:
                urls_candidatas.append(info[0].get("url"))
    except Exception:
        pass

    for url in urls_candidatas:
        try:
            resp = requests.get(url, headers=headers, timeout=6)
            if resp.status_code == 200:
                img = Image.open(io.BytesIO(resp.content)).convert("RGB")
                buffer_png = io.BytesIO()
                img.save(buffer_png, format="PNG")
                buffer_png.seek(0)
                print(f"🖼️ [Imagen agregada] {consulta}")
                return buffer_png
        except Exception:
            continue

    print(f"❌ No se pudo obtener imagen para: '{consulta}'")
    return None


def crear_powerpoint(nombre_archivo: str, titulo_presentacion: str, subtitulo: str, diapositivas: list[dict]) -> str:
    """
    Crea una presentación PowerPoint profesional (16:9) con diseño editorial alternado, pie de página e imágenes.
    Cada item en 'diapositivas' requiere: 'titulo' (str), 'puntos' (list[str], máx 4), 'busqueda_imagen' (str en inglés).
    """
    print(f"📽️ [Herramienta] Creando PowerPoint profesional: '{nombre_archivo}'...")
    if not nombre_archivo.endswith(".pptx"):
        nombre_archivo += ".pptx"

    if os.path.exists("plantilla.pptx"):
        prs = Presentation("plantilla.pptx")
    else:
        prs = Presentation()
        prs.slide_width = PptxInches(13.333)
        prs.slide_height = PptxInches(7.5)

    AZUL_OSCURO = PptxRGB(15, 32, 67)
    AZUL_ACENTO = PptxRGB(0, 120, 212)
    TEXTO_OSCURO = PptxRGB(40, 40, 40)
    GRIS_SUAVE = PptxRGB(130, 140, 155)
    BLANCO = PptxRGB(255, 255, 255)
    GRIS_FONDO = PptxRGB(245, 247, 250)

    layout_vacio = prs.slide_layouts[6]

    slide_portada = prs.slides.add_slide(layout_vacio)
    slide_portada.background.fill.solid()
    slide_portada.background.fill.fore_color.rgb = AZUL_OSCURO

    barra = slide_portada.shapes.add_shape(1, PptxInches(0), PptxInches(0), PptxInches(0.4), PptxInches(7.5))
    barra.fill.solid()
    barra.fill.fore_color.rgb = AZUL_ACENTO
    barra.line.fill.background()

    caja_titulo = slide_portada.shapes.add_textbox(PptxInches(1.2), PptxInches(2.3), PptxInches(10.8), PptxInches(2))
    tf_titulo = caja_titulo.text_frame
    tf_titulo.word_wrap = True
    p_tit = tf_titulo.paragraphs[0]
    p_tit.text = titulo_presentacion
    p_tit.font.size = PptxPt(44)
    p_tit.font.bold = True
    p_tit.font.color.rgb = BLANCO

    caja_sub = slide_portada.shapes.add_textbox(PptxInches(1.2), PptxInches(4.5), PptxInches(10.8), PptxInches(1))
    tf_sub = caja_sub.text_frame
    tf_sub.word_wrap = True
    p_sub = tf_sub.paragraphs[0]
    p_sub.text = subtitulo
    p_sub.font.size = PptxPt(22)
    p_sub.font.color.rgb = PptxRGB(180, 205, 235)

    total_slides = len(diapositivas) + 1

    for idx, slide_data in enumerate(diapositivas):
        slide = prs.slides.add_slide(layout_vacio)
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = GRIS_FONDO

        header_bg = slide.shapes.add_shape(1, PptxInches(0), PptxInches(0), PptxInches(13.333), PptxInches(1.15))
        header_bg.fill.solid()
        header_bg.fill.fore_color.rgb = AZUL_OSCURO
        header_bg.line.fill.background()

        caja_tit_slide = slide.shapes.add_textbox(PptxInches(0.8), PptxInches(0.25), PptxInches(11.5), PptxInches(0.75))
        p_t = caja_tit_slide.text_frame.paragraphs[0]
        p_t.text = slide_data.get("titulo", "")
        p_t.font.size = PptxPt(26)
        p_t.font.bold = True
        p_t.font.color.rgb = BLANCO

        es_par = (idx % 2 == 0)
        pos_x_texto = PptxInches(0.8) if es_par else PptxInches(5.8)
        pos_x_img = PptxInches(8.0) if es_par else PptxInches(0.8)

        caja_texto = slide.shapes.add_textbox(pos_x_texto, PptxInches(1.65), PptxInches(6.7), PptxInches(4.9))
        tf = caja_texto.text_frame
        tf.word_wrap = True

        for i, punto in enumerate(slide_data.get("puntos", [])[:4]):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text = f"▪  {punto}"
            p.font.size = PptxPt(19)
            p.font.color.rgb = TEXTO_OSCURO
            p.space_after = PptxPt(18)

        query_img = slide_data.get("busqueda_imagen", "")
        if query_img:
            img_stream = _descargar_imagen(query_img)
            if img_stream:
                try:
                    slide.shapes.add_picture(img_stream, pos_x_img, PptxInches(1.75), width=PptxInches(4.5))
                except Exception:
                    pass

        footer_box = slide.shapes.add_textbox(PptxInches(0.8), PptxInches(6.95), PptxInches(11.7), PptxInches(0.4))
        p_foot = footer_box.text_frame.paragraphs[0]
        p_foot.text = f"{titulo_presentacion}   |   {idx + 2} / {total_slides}"
        p_foot.font.size = PptxPt(11)
        p_foot.font.color.rgb = GRIS_SUAVE

    prs.save(nombre_archivo)
    os.startfile(nombre_archivo)
    return f"Presentación '{nombre_archivo}' creada con diseño ejecutivo e imágenes y abierta."
