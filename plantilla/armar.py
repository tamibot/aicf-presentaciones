# -*- coding: utf-8 -*-
"""Plantilla de presentación del AI Content Fest 2026 (Martín, 4-dic).

v1 «una plantilla de branding para el ppt en general». v2 gráficos, imágenes, guía de logo/colores/letra.
v3 marca en una sola lámina, fotos en blanco y negro y cuándo usar color.
v4 (autocrítica aprobada): portadas con el celeste oficial, letra mínima 18 pt en los modelos, logo con su bajada,
logos de herramientas e íconos, y láminas de prompt, captura, video vertical, tabla, pregunta al público y QR.
Además se alinea con el manual v2 (direccion-creativa/marca/manual.src.html):
  · fondos solo negro o celeste; una sola tinta de letra (marfil sobre negro, cobalto sobre celeste);
  · lima, rosa y naranja solo en etiquetas chicas con letra negra;
  · títulos en Geist ExtraBold, apretados, con punto final y UNA palabra clave en recuadro marfil;
  · fotos en blanco y negro; sin degradados, sin tarjetas redondeadas y sin sombras de color.
Martín, 4-dic: «el logo de color se usa solo en el fondo celeste, lo demás es con el fondo blanco o negro».

    pip install python-pptx pillow lxml
    python plantilla/armar.py      ->  plantilla/plantilla-aicf-2026.pptx
"""
import re
from copy import deepcopy
from pathlib import Path
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION, XL_TICK_MARK
from pptx.oxml.ns import qn

AQUI = Path(__file__).resolve().parent
A, EJ = AQUI / 'assets', AQUI / 'assets' / 'ejemplos'
HEX = dict(negro='050505', celeste='43CBED', cobalto='1010CE', marfil='FFF7E7', lima='B6F52C', rosa='FF278C',
           naranja='FF642F', blanco='FFFFFF', gris='17171B', linea='3A3A40', suave='B9B7B0')
C = {k: RGBColor.from_string(v) for k, v in HEX.items()}
NORMAL, NEGRITA, TITULO = 'Geist', 'Geist', 'Geist ExtraBold'
W, H = Inches(13.333), Inches(7.5)
I = Inches
ALT = {'auditorio': 'Auditorio de la UPC con el escenario del AI Content Fest (imagen hecha con IA)',
       'ponencia': 'Charla en el escenario del AI Content Fest con el público (imagen hecha con IA)',
       'draco-o2': 'Escena de ejemplo de un speaker en el escenario', 'irene-o3': 'Escena de ejemplo de una speaker en el escenario',
       'andrea-o1': 'Escena de ejemplo de una speaker en el escenario', 'web-aicf': 'Captura de la web aicontentfest.com'}
DATOS = 'Sábado 12 de diciembre · por la tarde · UPC San Isidro · Ingreso gratuito'

for _f in ('auditorio', 'ponencia', 'draco-o2', 'irene-o3', 'andrea-o1'):   # copias en blanco y negro
    if not (EJ / f'{_f}-bn.jpg').exists():
        Image.open(EJ / f'{_f}.jpg').convert('L').save(EJ / f'{_f}-bn.jpg', quality=86)

prs = Presentation()
prs.slide_width, prs.slide_height = W, H
VACIA = prs.slide_layouts[6]
N = [0]


def nueva(color='negro'):
    s = prs.slides.add_slide(VACIA)
    f = s.background.fill
    f.solid()
    f.fore_color.rgb = C[color]
    N[0] += 1
    return s


def caja(s, x, y, w, h, color=None, borde=None, forma=MSO_SHAPE.RECTANGLE, grosor=1.25):
    r = s.shapes.add_shape(forma, x, y, w, h)
    r.shadow.inherit = False
    if color:
        r.fill.solid()
        r.fill.fore_color.rgb = C[color]
    else:
        r.fill.background()
    if borde:
        r.line.color.rgb = C[borde]
        r.line.width = Pt(grosor)
    else:
        r.line.fill.background()
    return r


def _run(p, txt, tam, color, peso, recuadro=False):
    r = p.add_run()
    r.text = txt
    fuente = TITULO if peso == 'titulo' else (NEGRITA if peso else NORMAL)
    r.font.name, r.font.size, r.font.bold = fuente, Pt(tam), (peso is True)
    r.font.color.rgb = C['negro' if recuadro else color]
    rPr = r._r.get_or_add_rPr()
    if peso == 'titulo':
        rPr.set('spc', str(int(-tam * 2.5)))          # apretada, como pide el manual
    if recuadro:                                       # palabra clave en recuadro marfil (resaltado de texto)
        hl = etree.Element(qn('a:highlight'))
        etree.SubElement(hl, qn('a:srgbClr'), val=HEX['marfil'])
        rPr.find(qn('a:solidFill')).addnext(hl)


def texto(s, x, y, w, h, lineas, abajo=False, centro=False, medio=False):
    """lineas: [(texto, tamaño, color, peso, espacio_antes)]; peso: True/False/'titulo'.
    Lo que va entre [corchetes] sale en recuadro marfil (una sola palabra clave por lámina)."""
    t = s.shapes.add_textbox(x, y, w, h)
    tf = t.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.BOTTOM if abajo else (MSO_ANCHOR.MIDDLE if medio else MSO_ANCHOR.TOP)
    for i, (txt, tam, color, peso, antes) in enumerate(lineas):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER if centro else PP_ALIGN.LEFT
        p.space_before = Pt(antes)
        p.line_spacing = 0.9 if tam >= 40 else 1.12
        for k, trozo in enumerate(re.split(r'\[(.+?)\]', txt)):
            if trozo:
                _run(p, '\u00a0' + trozo + '\u00a0' if k % 2 else trozo, tam, color, peso, recuadro=bool(k % 2))
    return t


def chip(s, x, y, txt, color='lima', tam=14):
    """Etiqueta chica: lima, rosa o naranja (o celeste) con letra negra, en mayúsculas."""
    w = I(0.4 + 0.135 * len(txt) * tam / 14)
    c = caja(s, x, y, w, I(0.36 * tam / 14))
    c.fill.solid()
    c.fill.fore_color.rgb = C[color]
    tf = c.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = I(0.12)
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    _run(p, txt.upper(), tam, 'negro', True)
    p.runs[0]._r.get_or_add_rPr().set('spc', '120')
    return c


def logo(s, cual, x, y, alto):
    p = s.shapes.add_picture(str(A / f'logo-{cual}.png'), x, y, height=alto)
    p._element.nvPicPr.cNvPr.set('descr', 'Logo del AI Content Fest 2026')
    return p


def firma(s, fondo, x=I(0.9), y=I(0.55), alto=I(0.95), tam=16):
    """Logo con su bajada «Evento de contenido con IA» al costado, arriba a la izquierda (manual v2)."""
    color = 'cobalto' if fondo == 'celeste' else 'marfil'
    p = logo(s, 'color' if fondo == 'celeste' else 'marfil', x, y, alto)
    texto(s, x + p.width + I(0.25), y, I(4), alto, [('Evento de contenido', tam, color, True, 0), ('con IA', tam, color, True, 0)], medio=True)


def esquina(s, fondo='negro'):
    logo(s, 'color' if fondo == 'celeste' else 'marfil', I(12.1), I(6.55), I(0.62))


def pie(s, fondo='negro'):
    """Número de lámina como campo de PowerPoint: se corrige solo al borrar la guía o duplicar láminas."""
    col = 'suave' if fondo == 'negro' else 'cobalto'
    t = texto(s, I(0.9), I(6.85), I(6), I(0.3), [('  ·  AI Content Fest 2026', 12, col, True, 0)])
    p = t.text_frame.paragraphs[0]._p
    fld = etree.Element(qn('a:fld'), id='{B6F52C00-0000-4000-8000-00000000AC26}', type='slidenum')
    fld.append(deepcopy(p.find(qn('a:r')).find(qn('a:rPr'))))
    etree.SubElement(fld, qn('a:t')).text = str(N[0])
    p.find(qn('a:r')).addprevious(fld)
    esquina(s, fondo)


def titulo(s, etiqueta, txt, tam=44, ancho=11.5, color_chip='lima', y=I(0.75)):
    chip(s, I(0.9), y, etiqueta, color_chip)
    texto(s, I(0.9), y + I(0.55), I(ancho), I(1.5), [(txt, tam, 'marfil', 'titulo', 0)])


def foto(s, ruta, x, y, w, h, arriba=0.2):
    """Imagen que llena la caja sin deformarse (recorta lo que sobra)."""
    iw, ih = Image.open(ruta).size
    p = s.shapes.add_picture(str(ruta), x, y, w, h)
    p._element.nvPicPr.cNvPr.set('descr', ALT.get(Path(ruta).stem.replace('-bn', ''), 'Imagen de ejemplo: cámbiala por la tuya'))
    caja_r, img_r = w / h, iw / ih
    if img_r > caja_r:
        sobra = 1 - caja_r / img_r
        p.crop_left = p.crop_right = sobra / 2
    else:
        sobra = 1 - img_r / caja_r
        p.crop_top, p.crop_bottom = sobra * arriba, sobra * (1 - arriba)
    return p


def si_no(s, x, y, ok):
    c = caja(s, x, y, I(0.42), I(0.42), 'lima' if ok else 'rosa', forma=MSO_SHAPE.OVAL)
    tf = c.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _run(p, '✓' if ok else '✕', 16, 'negro', True)


def regla(s, txt, ok=True, y=I(6.35)):
    chip(s, I(0.9), y, 'Sí' if ok else 'No', 'lima' if ok else 'rosa')
    texto(s, I(1.75), y - I(0.02), I(10.3), I(0.45), [(txt, 15, 'marfil', False, 0)], medio=True)


def nota(s, txt):
    s.notes_slide.notes_text_frame.text = txt


def estilo_grafico(ch):
    ch.font.name, ch.font.size = NORMAL, Pt(16)
    ch.font.color.rgb = C['marfil']
    ch.has_title = False
    ch.has_legend = False


def barras(s, x, y, w, h, tipo, cats, vals, destaca, fmt='0'):
    cd = CategoryChartData()
    cd.categories = cats
    cd.add_series('Serie', vals)
    ch = s.shapes.add_chart(tipo, x, y, w, h, cd).chart
    estilo_grafico(ch)
    pl = ch.plots[0]
    pl.gap_width = 50
    pl.has_data_labels = True
    pl.data_labels.number_format, pl.data_labels.number_format_is_linked = fmt, False
    pl.data_labels.font.size, pl.data_labels.font.bold = Pt(18), True
    pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    for i, pt in enumerate(pl.series[0].points):
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = C['celeste'] if i == destaca else C['linea']
    ch.value_axis.visible = False
    ch.value_axis.has_major_gridlines = False
    ch.value_axis.tick_label_position = XL_TICK_LABEL_POSITION.NONE   # Google Slides ignora «visible»
    ch.value_axis.major_tick_mark = XL_TICK_MARK.NONE
    ch.value_axis.format.line.fill.background()
    ch.category_axis.format.line.fill.background()
    ch.category_axis.tick_labels.font.size = Pt(18)
    return ch


def tile_logo(s, carpeta, nombre, color, x, y, alto):
    s.shapes.add_picture(str(A / carpeta / f'{nombre}-{color}.png'), x, y, height=alto)


# ══════════════════ GUÍA DE MARCA (1-6: se borran antes de presentar) ══════════════════

# 1 · Portada de la guía
s = nueva('celeste')
firma(s, 'celeste', alto=I(1.7), tam=24)
texto(s, I(0.9), I(2.4), I(11.5), I(3.4), [('GUÍA Y PLANTILLA', 16, 'cobalto', True, 0),
                                        ('Presentaciones del AI Content Fest 2026.', 64, 'cobalto', 'titulo', 10)], abajo=True)
texto(s, I(0.9), I(6.0), I(11), I(0.9), [('Láminas 1 a 6: cómo usar la marca. Desde la 7: modelos para duplicar.', 20, 'cobalto', False, 0),
                                      (DATOS, 16, 'cobalto', True, 6)])
nota(s, 'Las láminas 1 a 6 son la guía: bórralas antes de presentar. Para usar un modelo: clic derecho > Duplicar diapositiva.')

# 2 · Marca: logo, colores y letra
s = nueva()
titulo(s, 'Nuestra marca', 'Logo, colores y [letra].', tam=40, y=I(0.55))
texto(s, I(0.9), I(2.05), I(3.8), I(0.4), [('LOGO', 16, 'marfil', True, 0)])
for i, (fondo, version, nombre, uso, borde, col) in enumerate((
        ('celeste', 'color', 'A color', 'Solo sobre celeste', None, 'cobalto'),
        ('negro', 'marfil', 'Blanco', 'Sobre negro o fotos', 'linea', 'marfil'),
        ('blanco', 'negro', 'Negro', 'Sobre blanco o fotos claras', None, 'negro'))):
    y = I(2.5 + i * 1.3)
    caja(s, I(0.9), y, I(3.8), I(1.15), fondo, borde=borde)
    logo(s, version, I(1.1), y + I(0.12), I(0.91))
    texto(s, I(2.15), y + I(0.1), I(2.5), I(0.95), [(nombre, 18, col, True, 0), (uso, 14, col, False, 2)], medio=True)
texto(s, I(5.15), I(2.05), I(3.8), I(0.4), [('COLORES · BASE Y DETALLE', 16, 'marfil', True, 0)])
COLS = (('negro', 'Negro', '#050505', 'linea'), ('celeste', 'Celeste', '#43CBED', None), ('cobalto', 'Cobalto', '#1010CE', None),
        ('marfil', 'Marfil', '#FFF7E7', None), ('lima', 'Lima', '#B6F52C', None), ('rosa', 'Rosa', '#FF278C', None),
        ('naranja', 'Naranja', '#FF642F', None))
for i, (k, nombre, hx, borde) in enumerate(COLS):
    x, y = I(5.15 + (i % 4) * 0.98), I(2.5 + (i // 4) * 1.95)
    caja(s, x, y, I(0.85), I(0.95), k, borde=borde)
    texto(s, x, y + I(1.02), I(0.98), I(0.8), [(nombre, 14, 'marfil', True, 0), (hx, 12, 'suave', False, 0)])
texto(s, I(8.15), I(4.5), I(1.0), I(0.9), [('Detalle: solo en etiquetas chicas.', 12, 'suave', False, 0)])
texto(s, I(9.45), I(2.05), I(3.2), I(0.4), [('LETRA · GEIST', 16, 'marfil', True, 0)])
texto(s, I(9.45), I(2.4), I(3.2), I(1.3), [('Aa', 80, 'marfil', 'titulo', 0)])
for i, (muestra, tam, peso, uso) in enumerate((('Un [título].', 28, 'titulo', 'ExtraBold · 44–64 pt · con punto final'),
                                               ('Texto de apoyo', 18, False, 'Regular · 20–24 pt'),
                                               ('ETIQUETA', 14, True, 'Bold · en recuadro de color'))):
    y = I(3.75 + i * 0.85)
    caja(s, I(9.45), y, I(3.2), I(0.01), 'linea')
    texto(s, I(9.45), y + I(0.08), I(3.2), I(0.8), [(muestra, tam, 'marfil', peso, 0), (uso, 12, 'suave', False, 2)])
regla(s, 'Logo a color fuera del celeste · más de 4 colores por lámina · lima, rosa o naranja como letra.', ok=False, y=I(6.4))
nota(s, 'Martín (4-dic): el logo de color solo sobre celeste; lo demás, blanco o negro. '
        'Una sola tinta de letra: marfil sobre negro, cobalto sobre celeste. Lima, rosa y naranja solo en etiquetas chicas con letra negra.')
pie(s)

# 3 · Logos e íconos
s = nueva()
titulo(s, 'Logos e íconos', 'Todo en una [tinta].', tam=40, y=I(0.55))
texto(s, I(0.9), I(2.05), I(5.4), I(0.4), [('NUESTRO LOGO', 16, 'marfil', True, 0)])
caja(s, I(0.9), I(2.5), I(5.4), I(1.55), None, borde='linea')
firma(s, 'negro', x=I(1.15), y=I(2.8), alto=I(0.95))
texto(s, I(0.9), I(4.2), I(5.4), I(1.6), [('Con su bajada al costado, arriba a la izquierda en portada y cierre. En las demás láminas, chico abajo a la derecha.', 15, 'suave', False, 0),
                                       ('Aire alrededor: el ancho de la «A».', 15, 'marfil', True, 8)])
texto(s, I(6.9), I(2.05), I(5.6), I(0.4), [('LOGOS DE HERRAMIENTAS', 16, 'marfil', True, 0)])
for i, n in enumerate(('openai', 'claude', 'googlegemini', 'elevenlabs', 'meta', 'tiktok', 'instagram', 'youtube', 'figma', 'n8n')):
    tile_logo(s, 'logos', n, 'marfil', I(6.9 + (i % 5) * 1.15), I(2.55 + (i // 5) * 0.8), I(0.5))
texto(s, I(6.9), I(4.2), I(5.6), I(0.4), [('ÍCONOS', 16, 'marfil', True, 0)])
for i, n in enumerate(('lapiz', 'micro', 'moneda', 'agente', 'panel', 'user', 'ticket', 'sol')):
    tile_logo(s, 'iconos', n, 'marfil', I(6.9 + i * 0.72), I(4.7), I(0.45))
texto(s, I(6.9), I(5.35), I(5.6), I(0.9), [('Logos e íconos en marfil sobre negro o en cobalto sobre celeste, todos a la misma altura.', 15, 'suave', False, 0)])
regla(s, 'Logos de herramientas a color · mezclar íconos de estilos distintos · el logo del fest pegado a otro logo.', ok=False, y=I(6.4))
nota(s, 'Los logos de herramientas están en assets/logos y los íconos en assets/iconos (marfil y cobalto). '
        'Para otros: simpleicons.org (logos) y lucide.dev (íconos); descárgalos en SVG y píntalos de una sola tinta.')
pie(s)

# 4 · Imágenes en blanco y negro
s = nueva()
titulo(s, 'Imágenes · lo normal', 'Las fotos van en [blanco y negro].', tam=40, y=I(0.55))
for i, (ruta, nombre, uso) in enumerate(((EJ / 'martin-bn.png', 'Retrato recortado', 'Con borde blanco, sobre celeste o negro.'),
                                         (EJ / 'ponencia-bn.jpg', 'Foto con franja', 'El texto va en una franja negra, no encima.'),
                                         (EJ / 'auditorio-bn.jpg', 'Lugar o público', 'Ambiente, equipo, contexto: en gris.'))):
    x = I(0.9 + i * 3.95)
    if i == 0:
        caja(s, x, I(2.25), I(3.6), I(2.8), 'celeste')
        s.shapes.add_picture(str(ruta), x + I(0.65), I(2.4), height=I(2.65))
    elif i == 1:
        foto(s, ruta, x, I(2.25), I(3.6), I(2.0))
        caja(s, x, I(4.25), I(3.6), I(0.8), 'negro', borde='linea')
        texto(s, x + I(0.2), I(4.25), I(3.2), I(0.8), [('Texto en la franja.', 18, 'marfil', 'titulo', 0)], medio=True)
    else:
        foto(s, ruta, x, I(2.25), I(3.6), I(2.8))
    si_no(s, x + I(3.05), I(2.4), True)
    texto(s, x, I(5.2), I(3.6), I(1.1), [(nombre, 18, 'marfil', True, 0), (uso, 15, 'suave', False, 4)])
regla(s, 'Texto encima de una foto sin franja · fotos pixeladas · imágenes de IA con manos o letras raras.', ok=False, y=I(6.4))
nota(s, 'Para pasar una foto a blanco y negro en PowerPoint: clic en la imagen > Formato de imagen > Color > Saturación 0 %.')
pie(s)

# 5 · Imágenes a color
s = nueva()
titulo(s, 'Imágenes · a color', 'A color, solo si es tu [ejemplo].', tam=40, y=I(0.55))
for i, (ok, nombre, uso) in enumerate(((True, 'Una pieza hecha con IA', 'Es tu trabajo: a color y con marco celeste.'),
                                       (True, 'El después', 'Antes en gris y después a color: el ojo va al resultado.'),
                                       (False, 'Foto a color de fondo', 'Compite con la marca. Pásala a blanco y negro.'))):
    x = I(0.9 + i * 3.95)
    if i == 0:
        foto(s, EJ / 'draco-o2.jpg', x, I(2.25), I(3.6), I(2.8))
        caja(s, x, I(2.25), I(3.6), I(2.8), None, borde='celeste', grosor=2.5)
    elif i == 1:
        foto(s, EJ / 'auditorio-bn.jpg', x, I(2.25), I(1.75), I(2.8))
        foto(s, EJ / 'ponencia.jpg', x + I(1.85), I(2.25), I(1.75), I(2.8))
        caja(s, x + I(1.85), I(2.25), I(1.75), I(2.8), None, borde='celeste', grosor=2.5)
    else:
        foto(s, EJ / 'ponencia.jpg', x, I(2.25), I(3.6), I(2.8))
        texto(s, x + I(0.25), I(3.9), I(3.1), I(0.7), [('Una frase encima', 22, 'marfil', 'titulo', 0)])
    si_no(s, x + I(3.05), I(2.4), ok)
    texto(s, x, I(5.2), I(3.6), I(1.1), [(nombre, 18, 'marfil', True, 0), (uso, 15, 'suave', False, 4)])
regla(s, 'A color: piezas, capturas de herramientas y resultados. En gris: personas, lugares y fondos.', ok=True, y=I(6.4))
pie(s)

# 6 · Gráficos y tablas
s = nueva()
titulo(s, 'Gráficos y tablas', 'Un dato en [celeste], el resto en gris.', tam=40, y=I(0.55))
ch = barras(s, I(0.9), I(2.2), I(6.4), I(4.0), XL_CHART_TYPE.COLUMN_CLUSTERED, ['Lun', 'Mar', 'Mié', 'Jue', 'Vie'], (36, 41, 38, 52, 74), 4)
ch.category_axis.tick_labels.font.color.rgb = C['suave']
texto(s, I(7.9), I(2.3), I(4.6), I(3.9), [
    ('Cómo se hacen', 20, 'marfil', True, 0),
    ('· Un solo color para lo que importa; el resto, gris.', 17, 'suave', False, 10),
    ('· Sin líneas de fondo ni leyendas.', 17, 'suave', False, 8),
    ('· El número escrito sobre la barra.', 17, 'suave', False, 8),
    ('· La fuente abajo, siempre.', 17, 'suave', False, 8),
    ('· Tablas: encabezado celeste, filas negras, máximo 5 filas.', 17, 'suave', False, 8),
    ('Clic derecho en el gráfico > Editar datos.', 17, 'marfil', True, 16)])
texto(s, I(0.9), I(6.35), I(6), I(0.3), [('Datos de ejemplo', 14, 'suave', False, 0)])
pie(s)

# ══════════════════ MODELOS ══════════════════

# 7 · Portada de charla (igual que las portadas del escenario)
s = nueva()
s.shapes.add_picture(str(EJ / 'martin-bn.png'), I(0.55), I(1.55), height=I(5.95))
caja(s, I(6.07), 0, I(7.27), H, 'celeste')
logo(s, 'color', I(11.55), I(0.45), I(1.15))
texto(s, I(6.75), I(2.6), I(6.1), I(4.0), [('BLOQUE DE LA CHARLA', 16, 'cobalto', True, 0),
                                        ('Título de tu charla en dos líneas.', 48, 'cobalto', 'titulo', 10),
                                        ('Tu nombre', 24, 'cobalto', True, 18), ('Tu empresa o cargo', 18, 'cobalto', False, 4)], abajo=True)
nota(s, 'Cambia la foto: clic derecho > Cambiar imagen (recorte en blanco y negro con borde blanco). '
        'O pon a pantalla completa la portada que bajaste del kit de speakers.')

# 8 · Quién te habla
s = nueva()
caja(s, I(0.9), I(0.9), I(4.3), I(5.6), 'celeste')
s.shapes.add_picture(str(EJ / 'martin-bn.png'), I(0.9), I(1.2), height=I(5.3))
chip(s, I(5.9), I(0.9), 'Quién te habla')
texto(s, I(5.9), I(1.45), I(6.6), I(2.0), [('Tu nombre.', 56, 'marfil', 'titulo', 0), ('Tu cargo · Tu empresa', 22, 'suave', False, 8)])
for i, (cifra, que) in enumerate((('+00 mil', 'seguidores'), ('00 años', 'de experiencia'), ('+00', 'marcas'))):
    x = I(5.9 + i * 2.25)
    caja(s, x, I(4.2), I(0.07), I(1.5), 'celeste')
    texto(s, x + I(0.3), I(4.2), I(1.9), I(1.7), [(cifra, 34, 'marfil', 'titulo', 0), (que, 18, 'suave', False, 6)])
pie(s)

# 8b · Índice
s = nueva()
titulo(s, 'Índice', 'Lo que vas a ver [hoy].')
for i, (t_, d_) in enumerate((('Qué es la IA', 'Lo básico, sin palabras raras'), ('Las herramientas', 'Cuál usar para cada cosa'),
                               ('Paso a paso', 'De la idea a la pieza publicada'))):
    y = I(2.55 + i * 1.25)
    caja(s, I(0.9), y, I(11.5), I(0.01), 'linea')
    texto(s, I(0.9), y + I(0.2), I(1.3), I(0.9), [(f'0{i + 1}', 40, 'marfil', 'titulo', 0)])
    texto(s, I(2.4), y + I(0.22), I(10), I(0.9), [(t_, 28, 'marfil', 'titulo', 0), (d_, 18, 'suave', False, 2)])
nota(s, 'Tres o cuatro partes, no más. Usa los mismos nombres que en los separadores.')
pie(s)

# 9 · Separador
s = nueva('celeste')
texto(s, I(0.9), I(0.5), I(6), I(3), [('01', 160, 'cobalto', 'titulo', 0)])
texto(s, I(0.9), I(3.9), I(10.5), I(2.6), [('PARTE 1 DE 3', 16, 'cobalto', True, 0), ('Qué es la IA.', 66, 'cobalto', 'titulo', 10),
                                        ('Lo básico, sin palabras raras.', 24, 'cobalto', False, 14)])
logo(s, 'color', I(10.4), I(0.6), I(2.3))

# 10 · Título y texto
s = nueva()
titulo(s, 'Qué es la IA', 'Un asistente que crea lo que le [pides].', tam=52, ancho=10.5)
texto(s, I(0.9), I(3.8), I(8.6), I(2.6), [
    ('Aprendió de millones de ejemplos y genera texto, imágenes, video o voz a partir de una instrucción: el prompt.', 24, 'marfil', False, 0),
    ('Tú pones la idea y apruebas.', 24, 'marfil', True, 16)])
pie(s)

# 11 · Tres tipos (con logos de herramientas)
s = nueva()
titulo(s, 'Las herramientas', 'Tres tipos de IA que verás [hoy].')
for i, (col, tit, desc, logos) in enumerate((('lima', 'Texto', 'Ideas, guiones y textos.', ('claude', 'openai', 'googlegemini')),
                                             ('rosa', 'Imagen', 'Fotos, afiches y portadas.', ('openai', 'googlegemini')),
                                             ('naranja', 'Video y voz', 'Tomas de 8 s y voces.', ('googlegemini', 'elevenlabs')))):
    x = I(0.9 + i * 3.95)
    caja(s, x, I(2.75), I(3.6), I(3.6), 'gris')
    caja(s, x, I(2.75), I(3.6), I(0.08), col)
    for k, n in enumerate(logos):
        tile_logo(s, 'logos', n, 'marfil', x + I(0.35 + k * 0.7), I(3.15), I(0.48))
    texto(s, x + I(0.35), I(3.95), I(2.9), I(2.2), [(tit, 28, 'marfil', 'titulo', 0), (desc, 20, 'suave', False, 8)])
pie(s)

# 12 · Paso a paso (con íconos)
s = nueva()
titulo(s, 'Paso a paso', 'De la idea a la pieza [publicada].')
for i, (ico, t, d) in enumerate((('lapiz', 'Idea', 'Qué quieres contar'), ('agente', 'Guion', 'Lo escribe la IA y lo apruebas'),
                                 ('panel', 'Imagen y video', 'Se generan y se revisan'), ('ticket', 'Publicar', 'Con texto y etiquetas'))):
    x = I(0.9 + i * 2.95)
    caja(s, x, I(2.8), I(1.0), I(1.0), 'celeste')
    tile_logo(s, 'iconos', ico, 'cobalto', x + I(0.22), I(3.02), I(0.56))
    if i < 3:
        caja(s, x + I(1.15), I(3.28), I(1.65), I(0.04), 'linea')
    texto(s, x, I(4.1), I(2.65), I(2), [(f'{i + 1}. {t}', 24, 'marfil', 'titulo', 0), (d, 18, 'suave', False, 6)])
pie(s)

# 13 · Comparación
s = nueva()
titulo(s, 'Comparación', 'Dos formas de hacer una [pieza].')
caja(s, I(0.9), I(2.7), I(5.6), I(3.7), 'celeste')
texto(s, I(1.3), I(3.05), I(4.8), I(3.1), [('LO CREA LA IA', 16, 'cobalto', True, 0), ('Un modelo lo inventa.', 32, 'cobalto', 'titulo', 8),
                                       ('Fotos, tomas de video y voces. Sale distinto cada vez y se aprueba.', 20, 'cobalto', False, 12)])
caja(s, I(6.83), I(2.7), I(5.6), I(3.7), None, borde='celeste', grosor=1.5)
texto(s, I(7.23), I(3.05), I(4.8), I(3.1), [('LO ARMA EL CÓDIGO', 16, 'marfil', True, 0), ('La computadora lo dibuja.', 32, 'marfil', 'titulo', 8),
                                         ('Textos, gráficos y cortes. Gratis, exacto y sale igual siempre.', 20, 'suave', False, 12)])
pie(s)

# 14 · Prompt y resultado
s = nueva()
titulo(s, 'Prompt y resultado', 'Lo que pediste y lo que [salió].')
caja(s, I(0.9), I(2.3), I(5.6), I(4.0), 'gris', borde='linea')
chip(s, I(1.15), I(2.5), 'Prompt', 'celeste')
texto(s, I(1.15), I(3.05), I(5.1), I(3.1), [
    ('«Foto realista desde la mitad del público mirando al escenario de un auditorio universitario en Lima, antes de una charla. '
     'Butacas rojas, pantalla grande al centro con el logo del festival, luz cálida de sala. Sin texto extra ni gente deformada.»', 18, 'marfil', False, 0)])
foto(s, EJ / 'auditorio.jpg', I(6.83), I(2.3), I(5.6), I(4.0))
caja(s, I(6.83), I(2.3), I(5.6), I(4.0), None, borde='celeste', grosor=2.5)
chip(s, I(7.05), I(2.5), 'ChatGPT · 1 intento', 'lima')
nota(s, 'Muestra el prompt completo o un extracto entre comillas. El resultado va a color con marco celeste porque es tu ejemplo.')
pie(s)

# 15 · Captura de una herramienta (ventana de navegador)
s = nueva()
titulo(s, 'Captura', 'Así se ve la [herramienta].', ancho=4.7, tam=36)
texto(s, I(0.9), I(3.5), I(4.4), I(3), [('Pon la captura dentro de la ventana para que no quede suelta.', 20, 'suave', False, 0),
                                     ('Marca con un recuadro lo que tienen que mirar.', 20, 'marfil', True, 12)])
vx, vy, vw, vh = I(5.75), I(1.0), I(6.7), I(5.3)
caja(s, vx, vy, vw, vh, 'gris', borde='linea')
for k, col in enumerate(('rosa', 'naranja', 'lima')):
    caja(s, vx + I(0.2 + k * 0.25), vy + I(0.14), I(0.14), I(0.14), col, forma=MSO_SHAPE.OVAL)
caja(s, vx + I(1.1), vy + I(0.08), I(4.2), I(0.26), 'negro')
texto(s, vx + I(1.25), vy + I(0.08), I(4), I(0.26), [('aicontentfest.com', 12, 'suave', False, 0)], medio=True)
foto(s, EJ / 'web-aicf.png', vx + I(0.06), vy + I(0.42), vw - I(0.12), vh - I(0.48), arriba=0)
caja(s, vx + I(3.85), vy + I(3.5), I(2.75), I(0.6), None, borde='lima', grosor=3)
nota(s, 'Cambia la captura: clic derecho > Cambiar imagen. Mueve el recuadro lima a lo que quieras señalar.')
pie(s)

# 16 · Video vertical
s = nueva()
titulo(s, 'Video', 'Un reel se ve [vertical].', ancho=7.3, tam=40)
texto(s, I(0.9), I(3.5), I(6), I(3), [('Inserta tu video en el marco: Insertar > Vídeo, y ajústalo al tamaño del celular.', 20, 'suave', False, 0),
                                   ('Qué es · cuánto duró · con qué se hizo', 20, 'marfil', True, 14)])
cel_x, cel_y, cel_w, cel_h = I(8.6), I(0.6), I(3.35), I(6.1)
caja(s, cel_x, cel_y, cel_w, cel_h, 'gris', borde='linea', grosor=2)
foto(s, EJ / 'draco-o2.jpg', cel_x + I(0.12), cel_y + I(0.12), cel_w - I(0.24), cel_h - I(0.24), arriba=0.5)
caja(s, cel_x + I(0.12), cel_y + I(0.12), cel_w - I(0.24), cel_h - I(0.24), None, borde='celeste', grosor=2.5)
caja(s, cel_x + cel_w / 2 - I(0.45), cel_y + cel_h / 2 - I(0.45), I(0.9), I(0.9), 'marfil', forma=MSO_SHAPE.OVAL)
tri = caja(s, cel_x + cel_w / 2 - I(0.12), cel_y + cel_h / 2 - I(0.2), I(0.36), I(0.4), 'negro', forma=MSO_SHAPE.ISOSCELES_TRIANGLE)
tri.rotation = 90
pie(s)

# 17 · Imagen y texto (ejemplo a color)
s = nueva()
foto(s, EJ / 'auditorio.jpg', I(0.9), I(0.8), I(7.6), I(5.6))
caja(s, I(0.9), I(0.8), I(7.6), I(5.6), None, borde='celeste', grosor=2.5)
chip(s, I(9.0), I(0.8), 'Ejemplo')
texto(s, I(9.0), I(1.35), I(3.5), I(5.0), [('El escenario antes de [armarlo].', 34, 'marfil', 'titulo', 0),
                                        ('Una foto del lugar y el plano, y ChatGPT muestra cómo quedará.', 20, 'suave', False, 14),
                                        ('ChatGPT · 2 minutos', 20, 'marfil', True, 16)])
pie(s)

# 18 · Foto a todo el ancho con franja negra
s = nueva()
foto(s, EJ / 'ponencia-bn.jpg', 0, 0, W, I(4.9), arriba=0.35)
texto(s, I(0.9), I(5.15), I(11.5), I(1.5), [('FOTO A TODO EL ANCHO', 16, 'suave', True, 0), ('La IA prepara. Tú [decides].', 60, 'marfil', 'titulo', 6)])
pie(s)

# 19 · Galería
s = nueva()
titulo(s, 'Galería', 'Tres speakers, una misma [línea].')
for i, (n, txt) in enumerate((('draco-o2', 'Draco · relaciones públicas'), ('irene-o3', 'Irene · ventas con IA'), ('andrea-o1', 'Andrea · de 1 idea a 15 videos'))):
    x = I(0.9 + i * 3.95)
    foto(s, EJ / f'{n}-bn.jpg', x, I(2.45), I(3.6), I(3.45))
    texto(s, x, I(6.0), I(3.6), I(0.4), [(txt, 18, 'marfil', True, 0)])
pie(s)

# 20 · Antes y después
s = nueva()
titulo(s, 'Antes y después', 'De la sala vacía a la [charla].')
for i, (n, et) in enumerate((('auditorio-bn', 'Antes'), ('ponencia', 'Después'))):
    x = I(0.9 + i * 5.93)
    foto(s, EJ / f'{n}.jpg', x, I(2.45), I(5.6), I(3.7))
    if i:
        caja(s, x, I(2.45), I(5.6), I(3.7), None, borde='celeste', grosor=2.5)
    chip(s, x + I(0.2), I(2.65), et, 'lima' if i else 'naranja')
texto(s, I(6.25), I(3.85), I(0.6), I(1), [('→', 40, 'marfil', True, 0)], centro=True)
pie(s)

# 21 · Tabla comparativa
s = nueva()
titulo(s, 'Tabla', 'Qué usar para [cada cosa].')
filas = (('Herramienta', 'Para qué', 'Cómo se paga'),
         ('ChatGPT', 'Imágenes, textos y edición de fotos', 'Plan mensual'),
         ('Claude', 'Guiones, textos y dirigir a las otras IAs', 'Plan mensual'),
         ('Gemini · Nano Banana', 'Imágenes rápidas y ver videos', 'Plan Google AI Pro'),
         ('Veo', 'Tomas de video de 8 s', 'Créditos por toma'),
         ('ElevenLabs', 'Voces y música', 'Plan mensual'))
tb = s.shapes.add_table(len(filas), 3, I(0.9), I(2.4), I(11.5), I(3.9)).table
tb._tbl.tblPr.find(qn('a:tableStyleId')).text = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'   # sin estilo ni rejilla
for j, ancho in enumerate((3.2, 5.6, 2.7)):
    tb.columns[j].width = I(ancho)
for r, fila in enumerate(filas):
    for j, val in enumerate(fila):
        celda = tb.cell(r, j)
        celda.fill.solid()
        celda.fill.fore_color.rgb = C['celeste'] if r == 0 else (C['gris'] if r % 2 else C['negro'])
        celda.margin_left = I(0.2)
        celda.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = celda.text_frame.paragraphs[0]
        _run(p, val, 16 if r == 0 else 20, 'cobalto' if r == 0 else ('marfil' if j == 0 else 'suave'), r == 0 or j == 0)
texto(s, I(0.9), I(6.4), I(9), I(0.3), [('Ejemplo · revisa precios y planes en la web de cada herramienta', 14, 'suave', False, 0)])
nota(s, 'Máximo 5 filas: si hay más, parte la tabla en dos láminas.')
pie(s)

# 22 · Gráfico de barras
s = nueva()
titulo(s, 'Gráfico', 'La herramienta que más [usamos].')
# orden inverso en los datos (no con reverse_order): así sale igual en PowerPoint y en Google Slides
ch = barras(s, I(0.9), I(2.3), I(11.5), I(4.0), XL_CHART_TYPE.BAR_CLUSTERED, ['ElevenLabs', 'Veo', 'Gemini', 'Claude', 'ChatGPT'],
            (17, 21, 48, 64, 82), 4, fmt='0"%"')
ch.value_axis.maximum_scale = 100
texto(s, I(0.9), I(6.4), I(9), I(0.3), [('Datos de ejemplo · Fuente: pon de dónde salen', 14, 'suave', False, 0)])
pie(s)

# 23 · Dona y cifras
s = nueva()
titulo(s, 'Proporción', 'Casi todo es [combinado].')
cd = CategoryChartData()
cd.categories = ['Combinado', 'Con IA', 'Con código']
cd.add_series('Piezas', (60, 25, 15))
ch = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, I(0.7), I(2.3), I(4.6), I(4.0), cd).chart
estilo_grafico(ch)
pl = ch.plots[0]
hs = pl._element.find(qn('c:holeSize'))
if hs is None:
    hs = etree.SubElement(pl._element, qn('c:holeSize'))
hs.set('val', '62')
for pt, col in zip(pl.series[0].points, ('celeste', 'suave', 'linea')):
    pt.format.fill.solid()
    pt.format.fill.fore_color.rgb = C[col]
    pt.format.line.color.rgb = C['negro']
for i, (num, que, col) in enumerate((('60 %', 'Combinado: la IA hace las piezas y el código las ordena', 'celeste'),
                                     ('25 %', 'Lo crea la IA', 'suave'), ('15 %', 'Lo arma el código', 'linea'))):
    y = I(2.4 + i * 1.3)
    caja(s, I(6.0), y, I(0.07), I(1.05), col)
    texto(s, I(6.3), y, I(6.2), I(1.2), [(num, 32, 'marfil', 'titulo', 0), (que, 18, 'suave', False, 4)])
texto(s, I(0.9), I(6.4), I(9), I(0.3), [('Datos de ejemplo', 14, 'suave', False, 0)])
pie(s)

# 24 · Cifra grande
s = nueva()
chip(s, I(0.9), I(0.9), 'El dato')
texto(s, I(0.9), I(1.3), I(11.5), I(3.4), [('+700', 210, 'marfil', 'titulo', 0)])
texto(s, I(0.9), I(4.85), I(9.5), I(1.6), [('inscritos al AI Content Fest [2026].', 34, 'marfil', 'titulo', 0),
                                        ('Fuente: Luma y formulario, 4-dic', 16, 'suave', False, 10)])
pie(s)

# 25 · Pregunta al público
s = nueva('celeste')
texto(s, I(0.9), I(0.9), I(4), I(0.4), [('PREGUNTA AL PÚBLICO', 16, 'cobalto', True, 0)])
texto(s, I(0.9), I(1.5), I(11.2), I(3.8), [('¿Quién ya usó IA para crear contenido esta semana?', 66, 'cobalto', 'titulo', 0)])
texto(s, I(0.9), I(5.5), I(9), I(0.8), [('Levanten la mano.', 28, 'cobalto', True, 0)])
pie(s, 'celeste')

# 26 · Frase
s = nueva()
texto(s, I(0.9), I(0.5), I(2), I(2), [('“', 190, 'marfil', 'titulo', 0)])
texto(s, I(0.9), I(2.3), I(11), I(3.4), [('Promptear es un [arte].', 66, 'marfil', 'titulo', 0),
                                      ('Frase del banco del AI Content Fest', 20, 'suave', False, 22)])
pie(s)

# 27 · QR
s = nueva()
titulo(s, 'Llévatelo', 'Escanea y entra a la [web].', ancho=7.0, tam=40)
texto(s, I(0.9), I(3.4), I(6.4), I(3), [('Pon aquí tu perfil, un recurso o tu presentación. El QR va grande para que se lea desde atrás.', 20, 'suave', False, 0),
                                     ('aicontentfest.com', 26, 'marfil', 'titulo', 18)])
caja(s, I(8.15), I(0.9), I(4.3), I(4.3), 'marfil')
s.shapes.add_picture(str(A / 'qr-aicf.png'), I(8.3), I(1.05), height=I(4.0))
texto(s, I(8.15), I(5.35), I(4.3), I(0.5), [('Haz tu QR gratis en qr-code-generator.com o desde Canva.', 14, 'suave', False, 0)])
pie(s)

# 28 · Cierre
s = nueva('celeste')
firma(s, 'celeste', alto=I(1.7), tam=24)
texto(s, I(0.9), I(2.45), I(11.5), I(2.1), [('GRACIAS', 16, 'cobalto', True, 0), ('Sigamos conversando.', 64, 'cobalto', 'titulo', 10)])
texto(s, I(0.9), I(4.7), I(11.5), I(0.6), [('@tuusuario  ·  tu-web.com', 26, 'cobalto', True, 0)])
texto(s, I(0.9), I(5.75), I(8), I(1.2), [('@aicontentfest  ·  aicontentfest.com', 20, 'cobalto', True, 0), (DATOS, 16, 'cobalto', False, 8)])
nota(s, 'Cierra con tu usuario y el del fest, @aicontentfest.')

for s in prs.slides:
    textos = [sh.text_frame.text for sh in s.shapes if sh.has_text_frame and len(sh.text_frame.text) > 8]
    if textos:
        s._element.cSld.set('name', max(textos[:3], key=len).replace('\u00a0', ' ')[:60])
    if not s.has_notes_slide or not s.notes_slide.notes_text_frame.text:
        nota(s, 'Duplica esta lámina (clic derecho > Duplicar diapositiva) y cambia el texto. Una idea por lámina.')

out = AQUI / 'plantilla-aicf-2026.pptx'
prs.save(out)
print(out, len(prs.slides), 'láminas')
