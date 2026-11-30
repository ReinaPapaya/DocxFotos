import io
import json
import math
import os
from datetime import datetime
from flask import Flask, request, render_template, send_file, jsonify
from werkzeug.exceptions import HTTPException
from werkzeug.utils import secure_filename
from PIL import Image, ImageOps, UnidentifiedImageError
from PIL.ExifTags import TAGS
from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = int(os.environ.get('MAX_UPLOAD_MB', '100')) * 1024 * 1024
app.config['DEBUG'] = os.environ.get('FLASK_DEBUG', '0') == '1'


@app.errorhandler(413)
def upload_too_large(e):
    limite = int(app.config['MAX_CONTENT_LENGTH'] / 1024 / 1024)
    return jsonify({'error': 'La subida supera el límite de %s MB. Reduce las imágenes o aumenta MAX_UPLOAD_MB.' % limite}), 413


@app.errorhandler(Exception)
def unhandled_error(e):
    if isinstance(e, HTTPException):
        return e
    app.logger.exception('Error no controlado: %s', e)
    return jsonify({'error': 'Error interno al generar el documento: %s' % e}), 500


MAX_OUTPUT_PX = 4000
TARGET_DPI = 200
DEFAULT_CONTENT_WIDTH_IN = 6.5
MIN_IMAGE_HEIGHT_IN = 1.2


class ImageProcessError(ValueError):
    pass


def _exif_datetime_original(pil_img):
    try:
        exif = pil_img.getexif()
    except Exception:
        return None
    if not exif:
        return None
    raw = None
    for tag_id, value in exif.items():
        if TAGS.get(tag_id, tag_id) == 'DateTimeOriginal':
            raw = value
            break
    if not raw:
        return None
    raw = str(raw).strip().replace(chr(0), '')
    try:
        return datetime.strptime(raw, '%Y:%m:%d %H:%M:%S').strftime('%Y-%m-%d %H:%M')
    except (ValueError, TypeError):
        return None


def _content_width_in(doc):
    try:
        section = doc.sections[0]
        return (section.page_width - section.left_margin - section.right_margin) / 914400.0
    except Exception:
        return DEFAULT_CONTENT_WIDTH_IN


def _content_height_in(doc):
    try:
        section = doc.sections[0]
        return (section.page_height - section.top_margin - section.bottom_margin) / 914400.0
    except Exception:
        return 9.0


def _target_width_inches(config, content_width_in=None):
    if content_width_in is None:
        content_width_in = DEFAULT_CONTENT_WIDTH_IN
    try:
        width_val = float(config.get('ancho', 80) or 80)
    except (TypeError, ValueError):
        raise ImageProcessError('El ancho debe ser un número válido.')
    unit = config.get('unidad_ancho', '%')
    if unit == '%':
        return (width_val / 100.0) * content_width_in
    if unit in ('cm', 'centimetros'):
        return width_val / 2.54
    raise ImageProcessError('Unidad de ancho no válida: %s' % unit)


def optimize_image(raw_bytes, filename, config, content_width_in=None):
    try:
        pil = Image.open(io.BytesIO(raw_bytes))
        original_format = (pil.format or '').upper()
        original_mode = pil.mode
        original_size = pil.size
        pil.load()
    except (UnidentifiedImageError, OSError, ValueError) as exc:
        raise ImageProcessError(
            'No se pudo leer: %s. Usa un formato compatible JPG, PNG, WebP, GIF o BMP; '
            'no HEIC, JPEG XL ni AVIF. Detalle: %s' % (filename, exc)
        )

    try:
        pil = ImageOps.exif_transpose(pil)
    except Exception:
        pass

    date_text = _exif_datetime_original(pil)

    info = getattr(pil, 'info', {})
    had_alpha = (
        original_mode in ('RGBA', 'LA')
        or 'transparency' in info
        or (original_mode == 'P' and 'transparency' in info)
    )

    if had_alpha:
        rgba = pil.convert('RGBA')
        flattened = Image.new('RGB', rgba.size, (255, 255, 255))
        flattened.paste(rgba, mask=rgba.getchannel('A'))
        pil = flattened
    elif pil.mode != 'RGB':
        pil = pil.convert('RGB')

    use_png = had_alpha or original_mode in ('P', '1') or original_format == 'PNG'

    target_inches = _target_width_inches(config, content_width_in)
    max_px = max(1, int(round(target_inches * TARGET_DPI)))
    max_px = min(max_px, MAX_OUTPUT_PX)
    if pil.width > max_px:
        new_height = max(1, round(pil.height * max_px / pil.width))
        pil = pil.resize((max_px, new_height), Image.LANCZOS)

    out = io.BytesIO()
    if use_png:
        pil.save(out, format='PNG', optimize=True)
        out_fmt = 'PNG'
    else:
        pil.convert('RGB').save(out, format='JPEG', quality=88, optimize=True, progressive=True)
        out_fmt = 'JPEG'
    out.seek(0)

    app.logger.info(
        'Imagen %s: %d bytes %sx%s %s -> %d bytes %sx%s %s fondo blanco=%s',
        filename,
        len(raw_bytes),
        original_size[0],
        original_size[1],
        original_format or original_mode,
        len(out.getvalue()),
        pil.width,
        pil.height,
        out_fmt,
        'si' if had_alpha else 'no',
    )
    return out, {
        'date': date_text,
        'fmt': out_fmt,
        'width_px': pil.width,
        'height_px': pil.height,
    }


def _flag_value(config, name, default=False):
    try:
        return bool(config.get(name, default))
    except Exception:
        return default


def _caption_text(config, key, file, captions_custom, date_text, fig_num):
    has_flags = any(k in config for k in ('info_nombre', 'info_fecha', 'info_numeracion', 'info_personalizado'))
    if has_flags:
        flags = {
            'info_numeracion': _flag_value(config, 'info_numeracion', False),
            'info_personalizado': _flag_value(config, 'info_personalizado', False),
            'info_nombre': _flag_value(config, 'info_nombre', False),
            'info_fecha': _flag_value(config, 'info_fecha', False),
        }
    else:
        caption_type = config.get('caption_tipo', 'nombre_archivo')
        flags = {
            'info_numeracion': _flag_value(config, 'numeracion', True),
            'info_personalizado': caption_type == 'personalizado',
            'info_nombre': caption_type == 'nombre_archivo',
            'info_fecha': True,
        }

    parts = []
    if flags['info_numeracion'] and fig_num:
        parts.append(f'Figura {fig_num}')
    if flags['info_personalizado']:
        custom = captions_custom.get(key, '')
        if custom:
            parts.append(custom)
    if flags['info_nombre']:
        parts.append(file.filename)
    if flags['info_fecha'] and date_text:
        parts.append(date_text)
    return ' · '.join(parts)


def add_caption(paragraph, text):
    run = paragraph.add_run(text)
    run.bold = False
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0x59, 0x59, 0x59)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    try:
        paragraph.style = 'Caption'
    except Exception:
        pass


def _set_page_break_before(obj):
    try:
        if hasattr(obj, 'paragraph_format'):
            obj.paragraph_format.page_break_before = True
        elif hasattr(obj, 'rows') and obj.rows:
            cell = obj.rows[0].cells[0]
            p = cell.paragraphs[0] if cell.paragraphs else cell.add_paragraph()
            p.paragraph_format.page_break_before = True
    except Exception:
        pass


def insert_image_with_options(doc, img_bytes, config, fig_num, caption_text, content_width_in, page_break_before=False):
    alignment_map = {
        'izquierda': WD_ALIGN_PARAGRAPH.LEFT,
        'centrado': WD_ALIGN_PARAGRAPH.CENTER,
        'derecha': WD_ALIGN_PARAGRAPH.RIGHT,
    }
    align = alignment_map.get(config.get('alineacion', 'centrado'), WD_ALIGN_PARAGRAPH.CENTER)
    width_inches = min(_target_width_inches(config, content_width_in), content_width_in)
    spacing = float(config.get('espaciado_pt', 12) or 12)

    if config.get('pie_posicion', 'abajo') == 'lateral':
        caption_width = min(2.4, content_width_in * 0.35)
        image_width = min(width_inches, max(1.0, content_width_in - caption_width - 0.15))
        table = doc.add_table(rows=1, cols=2)
        table.autofit = False
        table.allow_autofit = False
        table.columns[0].width = Inches(image_width)
        table.columns[1].width = Inches(caption_width)
        cell_img = table.cell(0, 0)
        cell_cap = table.cell(0, 1)
        cell_img.width = Inches(image_width)
        cell_cap.width = Inches(caption_width)
        paragraph_img = cell_img.paragraphs[0] if cell_img.paragraphs else cell_img.add_paragraph()
        run = paragraph_img.add_run()
        run.add_picture(img_bytes, width=Inches(image_width))
        paragraph_img.alignment = align
        p_cap = cell_cap.paragraphs[0] if cell_cap.paragraphs else cell_cap.add_paragraph()
        add_caption(p_cap, caption_text)
        if page_break_before:
            _set_page_break_before(table)
        p_spacer = doc.add_paragraph()
        p_spacer.paragraph_format.space_before = Pt(0)
        p_spacer.paragraph_format.space_after = Pt(spacing)
        return [table, p_spacer]

    p_img = doc.add_paragraph()
    p_img.alignment = align
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(img_bytes, width=Inches(width_inches))

    p_cap = doc.add_paragraph()
    add_caption(p_cap, caption_text)
    p_cap.paragraph_format.space_before = Pt(2)
    p_cap.paragraph_format.space_after = Pt(spacing)

    if page_break_before:
        _set_page_break_before(p_img)
    return [p_img, p_cap]


def _iter_blocks(parent):
    body = parent.element.body
    for child in body.iterchildren():
        if child.tag == qn('w:p'):
            yield Paragraph(child, parent)
        elif child.tag == qn('w:tbl'):
            yield Table(child, parent)


def _iter_part_paragraphs(part):
    for p in part.paragraphs:
        yield p
    for t in part.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p


def _all_paragraphs(doc):
    for p in doc.paragraphs:
        yield p
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p
    for section in doc.sections:
        parts = (
            section.header,
            section.footer,
            section.first_page_header,
            section.first_page_footer,
            section.even_page_header,
            section.even_page_footer,
        )
        for part in parts:
            if part is None:
                continue
            for p in _iter_part_paragraphs(part):
                yield p


def _find_marker_paragraphs(doc, bookmark):
    clean = (bookmark or '').strip()
    found = []
    if not clean:
        return found
    seen = set()
    for p in _all_paragraphs(doc):
        element = getattr(p, '_element', None)
        if element is None or id(element) in seen:
            continue
        try:
            text = p.text.strip()
        except Exception:
            continue
        if text == clean or clean in text:
            seen.add(id(element))
            found.append(p)
    return found


def _estimate_text_lines(text, width_in, chars_per_inch=17):
    if not text:
        return 1
    max_chars = max(8, int(width_in * chars_per_inch))
    return max(1, math.ceil(len(text) / max_chars))


def _estimate_block_height_in(block, content_width_in):
    try:
        if hasattr(block, 'rows'):
            total = 0.0
            cols = max(1, len(block.columns))
            cell_width = max(0.8, content_width_in / cols)
            for row in block.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        total += _estimate_block_height_in(p, cell_width)
            return max(total, 0.25)
        text = getattr(block, 'text', '')
        size_pt = 11.0
        for run in getattr(block, 'runs', []):
            if run.font.size:
                size_pt = max(size_pt, run.font.size.pt)
        lines = _estimate_text_lines(text, content_width_in, 17 if size_pt <= 11 else 13)
        height = lines * size_pt * 1.2 / 72.0
        pf = getattr(block, 'paragraph_format', None)
        if pf is not None:
            before = pf.space_before.pt if pf.space_before else 0
            after = pf.space_after.pt if pf.space_after else 0
            height += (before + after) / 72.0
        return max(height, 0.15)
    except Exception:
        return 0.3


def _estimate_used_height_before(doc, marker_obj, content_width_in, content_height_in):
    if marker_obj is None:
        return 0.0
    target = getattr(marker_obj, '_element', None)
    total = 0.0
    for block in _iter_blocks(doc):
        if target is not None and block._element is target:
            break
        total += _estimate_block_height_in(block, content_width_in)
    return min(total, content_height_in)


def _caption_height_in(text, config, width_in, include_spacing=True):
    spacing = float(config.get('espaciado_pt', 12) or 12)
    lines = _estimate_text_lines(text, max(0.8, width_in), 16)
    height = lines * 9 * 1.2 / 72.0
    if include_spacing:
        height += (2 * spacing) / 72.0
    return height


def _insert_elements_at_marker(doc, bookmark, marker_obj, elements):
    if marker_obj is not None:
        try:
            target = marker_obj._element
            parent = target.getparent()
            index = parent.index(target)
            for element in elements:
                parent.insert(index, element)
                index += 1
            parent.remove(target)
        except Exception:
            for element in elements:
                doc.element.body.append(element)
    else:
        for element in elements:
            doc.element.body.append(element)

    for p in _find_marker_paragraphs(doc, bookmark):
        try:
            p._element.getparent().remove(p._element)
        except Exception:
            pass


# ---- Endpoints ----
@app.route('/')
def index():
    return render_template('index.html')


@app.route('/generar', methods=['POST'])
def generar():
    semilla = request.files.get('semilla')
    if not semilla or not semilla.filename:
        return jsonify({'error': 'Semilla requerida'}), 400

    imagenes = request.files.getlist('imagenes')
    if not any(f and f.filename for f in imagenes):
        return jsonify({'error': 'No se recibieron imágenes. Selecciona al menos una imagen.'}), 400

    config_json = request.form.get('config')
    try:
        config = json.loads(config_json) if config_json else {}
    except (TypeError, ValueError):
        return jsonify({'error': 'Configuración JSON no válida.'}), 400

    try:
        doc = Document(semilla.stream)
    except Exception as exc:
        return jsonify({'error': 'No se pudo leer el .docx de semilla: %s' % exc}), 400

    try:
        orden = json.loads(request.form.get('orden', '') or '[]')
        incluidos = json.loads(request.form.get('incluidos', '') or '[]')
        captions_custom = json.loads(request.form.get('captions_custom', '{}') or '{}')
    except (TypeError, ValueError):
        return jsonify({'error': 'Orden, incluidos o captions personalizados no válidos.'}), 400

    img_map = {}
    for key, file in zip(orden, imagenes):
        if file and file.filename:
            img_map[key] = file
    if not img_map:
        for i, file in enumerate(imagenes):
            if file and file.filename:
                img_map[f'img_{i}'] = file

    ordered_keys = orden if orden else list(img_map.keys())
    if incluidos:
        ordered_keys = [k for k in ordered_keys if k in incluidos and k in img_map]

    content_width_in = _content_width_in(doc)
    content_height_in = _content_height_in(doc)
    bookmark = (config.get('bookmark') or '###IMAGENES###').strip()
    marker_paragraphs = _find_marker_paragraphs(doc, bookmark)
    marker_obj = marker_paragraphs[0] if marker_paragraphs else None
    used_in = _estimate_used_height_before(doc, marker_obj, content_width_in, content_height_in)

    try:
        max_per_page = int(config.get('max_imagenes_pagina', 3) or 3)
    except (TypeError, ValueError):
        max_per_page = 3
    if config.get('modo_ajuste') == 'una_por_pagina':
        max_per_page = 1
    max_per_page = max(1, min(max_per_page, 20))

    numeracion_on = _flag_value(config, 'info_numeracion', _flag_value(config, 'numeracion', True))
    need_page_break_at_start = used_in > content_height_in * 0.85
    images_on_page = 0
    inserted_elements = []
    fig_counter = 1

    for key in ordered_keys:
        file = img_map[key]
        try:
            raw = file.read()
            img_bytes, meta = optimize_image(raw, file.filename, config, content_width_in)
        except ImageProcessError as exc:
            return jsonify({'error': str(exc)}), 400

        caption_text = _caption_text(
            config,
            key,
            file,
            captions_custom,
            meta.get('date'),
            fig_counter if numeracion_on else None,
        )

        width_inches = min(_target_width_inches(config, content_width_in), content_width_in)
        if config.get('pie_posicion', 'abajo') == 'lateral':
            caption_width = min(2.4, content_width_in * 0.35)
            width_inches = min(width_inches, max(1.0, content_width_in - caption_width - 0.15))
            caption_area = caption_width
            caption_h = _caption_height_in(caption_text, config, caption_area, False)
        else:
            caption_area = content_width_in
            caption_h = _caption_height_in(caption_text, config, caption_area)

        pixels_w = meta.get('width_px') or 1
        pixels_h = meta.get('height_px') or pixels_w
        image_height = width_inches * pixels_h / pixels_w
        if config.get('pie_posicion', 'abajo') == 'lateral':
            needed_height = max(image_height, caption_h)
        else:
            needed_height = image_height + caption_h
        needed_height = max(needed_height, MIN_IMAGE_HEIGHT_IN)

        if images_on_page == 0:
            page_break = need_page_break_at_start
        else:
            page_break = images_on_page >= max_per_page or (used_in + needed_height) > content_height_in

        if page_break:
            used_in = needed_height
            images_on_page = 1
            need_page_break_at_start = False
        else:
            used_in += needed_height
            images_on_page += 1

        elem = insert_image_with_options(
            doc,
            img_bytes,
            config,
            fig_counter if numeracion_on else None,
            caption_text,
            content_width_in,
            page_break,
        )
        if isinstance(elem, (list, tuple)):
            inserted_elements.extend(elem)
        else:
            inserted_elements.append(elem)
        fig_counter += 1

    elem_lxml = [e._element for e in inserted_elements if hasattr(e, '_element')]
    _insert_elements_at_marker(doc, bookmark, marker_obj, elem_lxml)

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)

    nombre_salida = secure_filename(request.form.get('nombre_salida') or 'documento_generado.docx')
    if not nombre_salida.lower().endswith('.docx'):
        nombre_salida += '.docx'

    return send_file(
        output,
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        as_attachment=True,
        download_name=nombre_salida,
    )


if __name__ == '__main__':
    app.run(debug=False, host='0.0.0.0', port=5000)