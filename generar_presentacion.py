# -*- coding: utf-8 -*-
"""
Generador de Presentación Ejecutiva
Proyecto: Control de Tiempos por Centro / Proveedor
Estilo visual inspirado en la marca HEINEKEN (verde + estrella roja + blanco)

REQUISITOS:
    pip install python-pptx

USO:
    python generar_presentacion.py

RESULTADO:
    Control_de_Tiempos_Heineken.pptx  (16:9, editable)
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ----------------------------------------------------------------------
# PALETA DE COLORES (inspiración Heineken) - modificala libremente aqui
# ----------------------------------------------------------------------
GREEN_DARK    = RGBColor(0x00, 0x47, 0x1B)   # Verde profundo
GREEN_PRIMARY = RGBColor(0x00, 0x82, 0x00)   # Verde Heineken
GREEN_BRIGHT  = RGBColor(0x00, 0xA0, 0x3E)   # Verde brillante (acento)
RED_STAR      = RGBColor(0xE2, 0x00, 0x1A)   # Rojo estrella Heineken
WHITE         = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GREY    = RGBColor(0xF4, 0xF4, 0xF4)
MID_GREY      = RGBColor(0xD9, 0xD9, 0xD9)
DARK_TEXT     = RGBColor(0x1A, 0x1A, 0x1A)
SILVER        = RGBColor(0xB9, 0xB9, 0xB9)

FONT       = "Arial"            # Tipografia corporativa
EMOJI_FONT = "Segoe UI Emoji"   # Para que los iconos a color se vean bien

# ----------------------------------------------------------------------
# CONFIGURACION GENERAL
# ----------------------------------------------------------------------
prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
SW, SH = prs.slide_width, prs.slide_height

# ----------------------------------------------------------------------
# HELPERS
# ----------------------------------------------------------------------
def add_slide():
    return prs.slides.add_slide(BLANK)

def set_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color

def _style(shape, color, line_color=None, line_w=None):
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    if line_color is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line_color
        if line_w:
            shape.line.width = line_w
    shape.shadow.inherit = False
    return shape

def rect(slide, l, t, w, h, color, line_color=None, line_w=None):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, l, t, w, h)
    return _style(s, color, line_color, line_w)

def round_rect(slide, l, t, w, h, color, line_color=None, line_w=None):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, l, t, w, h)
    return _style(s, color, line_color, line_w)

def star(slide, l, t, size, color):
    s = slide.shapes.add_shape(MSO_SHAPE.STAR_5_POINT, l, t, size, size)
    return _style(s, color)

def chevron(slide, l, t, w, h, color):
    s = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, l, t, w, h)
    return _style(s, color)

def _fill_tf(tf, paragraphs, wrap=True, anchor=MSO_ANCHOR.TOP):
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, p in enumerate(paragraphs):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = p.get("align", PP_ALIGN.LEFT)
        para.line_spacing = p.get("line_spacing", 1.05)
        if p.get("space_before") is not None:
            para.space_before = p["space_before"]
        para.space_after = p.get("space_after", Pt(4))
        pfont = p.get("font", FONT)
        runs = p.get("runs") or [(p.get("text", ""), p.get("size", 18),
                                  p.get("color", DARK_TEXT), p.get("bold", False))]
        for text, size, color, bold in runs:
            r = para.add_run()
            r.text = text
            r.font.size = Pt(size)
            r.font.color.rgb = color
            r.font.bold = bold
            r.font.name = pfont

def textbox(slide, l, t, w, h, paragraphs, anchor=MSO_ANCHOR.TOP, wrap=True):
    tb = slide.shapes.add_textbox(l, t, w, h)
    _fill_tf(tb.text_frame, paragraphs, wrap, anchor)
    return tb

def shape_text(shape, paragraphs, anchor=MSO_ANCHOR.MIDDLE, wrap=True):
    _fill_tf(shape.text_frame, paragraphs, wrap, anchor)
    return shape

def content_header(slide, title):
    """Encabezado estandar: banda verde + estrella roja + titulo blanco."""
    set_bg(slide, WHITE)
    rect(slide, 0, 0, SW, Inches(1.15), GREEN_PRIMARY)
    star(slide, Inches(0.5), Inches(0.3), Inches(0.55), RED_STAR)
    textbox(slide, Inches(1.3), 0, SW - Inches(2.4), Inches(1.15),
            [{"text": title, "size": 27, "color": WHITE, "bold": True}],
            anchor=MSO_ANCHOR.MIDDLE)
    rect(slide, 0, SH - Inches(0.14), SW, Inches(0.14), GREEN_PRIMARY)

def footer(slide, n):
    textbox(slide, Inches(0.5), Inches(7.12), Inches(7), Inches(0.22),
            [{"text": "Control de Tiempos por Centro / Proveedor  -  Resumen Ejecutivo",
              "size": 8.5, "color": SILVER}], anchor=MSO_ANCHOR.MIDDLE)
    textbox(slide, Inches(11.0), Inches(7.12), Inches(1.83), Inches(0.22),
            [{"text": f"{n:02d} / 08", "size": 8.5, "color": SILVER,
              "align": PP_ALIGN.RIGHT}], anchor=MSO_ANCHOR.MIDDLE)

def emoji(slide, l, t, w, h, glyph, size, align=PP_ALIGN.CENTER, color=DARK_TEXT):
    textbox(slide, l, t, w, h,
            [{"text": glyph, "size": size, "color": color,
              "align": align, "font": EMOJI_FONT}], anchor=MSO_ANCHOR.MIDDLE)

# ======================================================================
# DIAPOSITIVA 1 - PORTADA
# ======================================================================
s = add_slide()
set_bg(s, GREEN_PRIMARY)
rect(s, Inches(9.0), 0, SW - Inches(9.0), SH, GREEN_DARK)          # banda derecha
star(s, Inches(9.75), Inches(2.5), Inches(2.4), RED_STAR)         # estrella grande
star(s, Inches(0.7), Inches(0.7), Inches(0.65), RED_STAR)        # marca pequena
textbox(s, Inches(1.55), Inches(0.7), Inches(6.5), Inches(0.65),
        [{"text": "PROTOTIPO FUNCIONAL - PRESENTACION GERENCIAL",
          "size": 13, "color": SILVER, "bold": True}], anchor=MSO_ANCHOR.MIDDLE)
textbox(s, Inches(0.7), Inches(2.55), Inches(8.0), Inches(2.0),
        [{"text": "Control de Tiempos", "size": 47, "color": WHITE, "bold": True,
          "space_after": Pt(2)},
         {"text": "por Centro / Proveedor", "size": 47, "color": WHITE, "bold": True}])
rect(s, Inches(0.75), Inches(4.62), Inches(3.3), Inches(0.07), RED_STAR)
textbox(s, Inches(0.75), Inches(4.85), Inches(8.0), Inches(0.7),
        [{"text": "Autonomia, agilidad y control total del proceso para el negocio",
          "size": 19, "color": WHITE}])

# ======================================================================
# DIAPOSITIVA 2 - EL DESAFIO ACTUAL
# ======================================================================
s = add_slide()
content_header(s, "1.  El Desafio Actual (Problematica)")
cards = [
    ("[!]", "Dependencia Operativa",
     "La gestion de reglas para la captura de tiempos depende de solicitudes de soporte tecnico o procesos manuales."),
    ("[!]", "Riesgo Operativo",
     "Mayor probabilidad de errores en capturas, retrasos en la operacion y falta de agilidad ante cambios urgentes."),
    ("[?]", "Falta de Visibilidad",
     "Dificultad para auditar quien realizo los cambios y cuando se aplicaron."),
]
left0, top, cw, ch, gap = Inches(0.7), Inches(1.7), Inches(3.74), Inches(4.85), Inches(0.35)
for i, (ic, t, d) in enumerate(cards):
    x = Inches(0.7 + i * (3.74 + 0.35))
    round_rect(s, x, top, cw, ch, WHITE, line_color=MID_GREY, line_w=Pt(1))
    emoji(s, x, top + Inches(0.45), cw, Inches(1.1), ic, 42, color=GREEN_PRIMARY)
    textbox(s, x + Inches(0.2), top + Inches(1.65), cw - Inches(0.4), Inches(0.8),
            [{"text": t, "size": 19, "color": GREEN_DARK, "bold": True,
              "align": PP_ALIGN.CENTER}], anchor=MSO_ANCHOR.MIDDLE)
    rect(s, x + cw / 2 - Inches(0.6), top + Inches(2.5), Inches(1.2), Inches(0.04), GREEN_BRIGHT)
    textbox(s, x + Inches(0.3), top + Inches(2.75), cw - Inches(0.6), Inches(1.9),
            [{"text": d, "size": 14.5, "color": DARK_TEXT, "align": PP_ALIGN.CENTER,
              "line_spacing": 1.2}])
footer(s, 2)

# ======================================================================
# DIAPOSITIVA 3 - LA SOLUCION
# ======================================================================
s = add_slide()
content_header(s, "2.  La Solucion: Prototipo Funcional")
textbox(s, Inches(0.7), Inches(1.35), Inches(11.9), Inches(0.9),
        [{"text": "Una herramienta digital centralizada que devuelve el control total del "
          "proceso al negocio de forma autonoma, agil y segura.",
          "size": 17, "color": DARK_TEXT, "line_spacing": 1.2}])
# Panel izquierdo
round_rect(s, Inches(0.7), Inches(2.55), Inches(6.0), Inches(3.95), LIGHT_GREY, line_color=MID_GREY)
shape_text(round_rect(s, Inches(0.7), Inches(2.55), Inches(6.0), Inches(0.75), GREEN_PRIMARY),
           [{"text": "Que permite hacer?", "size": 18, "color": WHITE, "bold": True,
             "align": PP_ALIGN.CENTER}])
acciones = ["Consultar reglas de operacion", "Registrar nuevas reglas",
            "Modificar reglas vigentes", "Dar de baja reglas",
            "Todo desde una unica pantalla visual y amigable"]
textbox(s, Inches(1.1), Inches(3.55), Inches(5.3), Inches(2.8),
        [{"runs": [("OK  ", 16, GREEN_PRIMARY, True), (a, 15.5, DARK_TEXT, False)],
          "space_after": Pt(9), "line_spacing": 1.1} for a in acciones])
# Panel derecho (Apagado Express)
round_rect(s, Inches(7.0), Inches(2.55), Inches(5.63), Inches(3.95), GREEN_PRIMARY)
emoji(s, Inches(7.0), Inches(2.85), Inches(5.63), Inches(1.0), "[ON/OFF]", 32, color=WHITE)
textbox(s, Inches(7.2), Inches(3.95), Inches(5.23), Inches(0.7),
        [{"text": "Apagado Express", "size": 22, "color": WHITE, "bold": True,
          "align": PP_ALIGN.CENTER}])
textbox(s, Inches(7.4), Inches(4.7), Inches(4.83), Inches(1.6),
        [{"text": "Boton de control rapido para activar o desactivar la captura de "
          "tiempos de cualquier proveedor de manera inmediata.",
          "size": 15.5, "color": WHITE, "align": PP_ALIGN.CENTER, "line_spacing": 1.25}])
footer(s, 3)

# ======================================================================
# DIAPOSITIVA 4 - BENEFICIOS ESTRATEGICOS
# ======================================================================
s = add_slide()
content_header(s, "3.  Beneficios Estrategicos")
benef = [
    ("[1]", "Mayor Control", "Reglas administradas bajo un proceso claro y con responsables asignados."),
    ("[2]", "Reduccion de Errores", "Validaciones automaticas que impiden registrar datos incorrectos o duplicados."),
    ("[3]", "Agilidad Comercial", "Respuesta inmediata ante nuevas necesidades operativas, sin depender de TI."),
    ("[4]", "Trazabilidad Total", "Registro automatico de auditoria: quien creo/modifico cada regla y cuando."),
    ("[5]", "Escalabilidad", "Disenado para evolucionar hacia flujos de aprobacion y tableros ejecutivos."),
]
rtop, rh, rgap = 1.42, 1.0, 0.1
for i, (ic, t, d) in enumerate(benef):
    y = Inches(rtop + i * (rh + rgap))
    if i % 2 == 0:
        rect(s, Inches(0.7), y, Inches(11.93), Inches(rh), LIGHT_GREY)
    round_rect(s, Inches(0.95), y + Inches(0.1), Inches(0.8), Inches(0.8), GREEN_PRIMARY)
    emoji(s, Inches(0.95), y + Inches(0.1), Inches(0.8), Inches(0.8), ic, 18, color=WHITE)
    textbox(s, Inches(2.05), y, Inches(10.3), Inches(rh),
            [{"runs": [(t + "   ", 17, GREEN_DARK, True), (d, 14.5, DARK_TEXT, False)],
              "line_spacing": 1.1}], anchor=MSO_ANCHOR.MIDDLE)
footer(s, 4)

# ======================================================================
# DIAPOSITIVA 5 - ALCANCE (FASE 1 vs FASE 2)
# ======================================================================
s = add_slide()
content_header(s, "4.  Alcance del Prototipo")
def panel(x, w, header, color, items, icon):
    round_rect(s, x, Inches(1.55), w, Inches(5.05), LIGHT_GREY, line_color=MID_GREY)
    shape_text(round_rect(s, x, Inches(1.55), w, Inches(0.8), color),
               [{"text": header, "size": 18, "color": WHITE, "bold": True,
                 "align": PP_ALIGN.CENTER}])
    textbox(s, x + Inches(0.45), Inches(2.65), w - Inches(0.8), Inches(3.7),
            [{"runs": [(icon + "  ", 16, color, True), (it, 15.5, DARK_TEXT, False)],
              "space_after": Pt(14), "line_spacing": 1.15} for it in items])
panel(Inches(0.7), Inches(5.97), "FASE 1 - Lo que SI incluye", GREEN_PRIMARY,
      ["Pantalla de control centralizada", "Altas, bajas y cambios en vivo",
       "Validaciones de datos en tiempo real", "Control de accesos por perfil"], "OK")
panel(Inches(6.97), Inches(5.66), "FASE 2 - Evaluacion futura", GREEN_DARK,
      ["Flujos de aprobacion automaticos", "Notificaciones por correo electronico",
       "Tableros de control y analiticos (Dashboards)"], ">>")
footer(s, 5)

# ======================================================================
# DIAPOSITIVA 6 - PLAN DE TRABAJO
# ======================================================================
s = add_slide()
content_header(s, "5.  Plan de Trabajo e Implementacion")
textbox(s, Inches(0.7), Inches(1.35), Inches(11.9), Inches(0.6),
        [{"text": "Cuatro pasos clave para un despliegue seguro:", "size": 17,
          "color": DARK_TEXT, "bold": True}])
pasos = [
    ("1", "Alineacion", "Validar el alcance con las areas involucradas.", GREEN_DARK),
    ("2", "Construccion", "Disenar y configurar el prototipo funcional.", GREEN_PRIMARY),
    ("3", "Pruebas (UAT)", "Validar la herramienta con usuarios clave del negocio.", GREEN_BRIGHT),
    ("4", "Liberacion", "Despliegue controlado con capacitacion previa.", GREEN_PRIMARY),
]
cw = 3.05
for i, (n, t, d, col) in enumerate(pasos):
    x = Inches(0.7 + i * 2.95)
    chv = chevron(s, x, Inches(2.35), Inches(cw), Inches(1.7), col)
    shape_text(chv, [{"text": n, "size": 30, "color": WHITE, "bold": True,
                      "align": PP_ALIGN.CENTER, "space_after": Pt(0)},
                     {"text": t, "size": 15, "color": WHITE, "bold": True,
                      "align": PP_ALIGN.CENTER}])
    textbox(s, x + Inches(0.15), Inches(4.35), Inches(2.6), Inches(2.0),
            [{"text": d, "size": 14, "color": DARK_TEXT, "align": PP_ALIGN.CENTER,
              "line_spacing": 1.2}])
star(s, Inches(11.85), Inches(2.45), Inches(0.5), RED_STAR)  # estrella en "Liberacion"
footer(s, 6)

# ======================================================================
# DIAPOSITIVA 7 - CRITERIOS DE EXITO
# ======================================================================
s = add_slide()
content_header(s, "6.  Criterios de Exito")
textbox(s, Inches(0.7), Inches(1.4), Inches(11.9), Inches(0.6),
        [{"text": "El proyecto sera exitoso si el negocio logra:", "size": 18,
          "color": GREEN_DARK, "bold": True}])
exitos = [
    "Operar el proceso de forma mas simple, controlada y confiable.",
    "Eliminar la dependencia de ajustes manuales y soporte tecnico continuo.",
    "Demostrar beneficios claros y medibles que justifiquen su adopcion definitiva en toda la organizacion.",
]
for i, e in enumerate(exitos):
    y = Inches(2.25 + i * 1.45)
    round_rect(s, Inches(0.7), y, Inches(11.93), Inches(1.25), LIGHT_GREY, line_color=MID_GREY)
    star(s, Inches(1.05), y + Inches(0.35), Inches(0.55), RED_STAR)
    textbox(s, Inches(2.0), y, Inches(10.3), Inches(1.25),
            [{"text": e, "size": 17, "color": DARK_TEXT, "line_spacing": 1.2}],
            anchor=MSO_ANCHOR.MIDDLE)
footer(s, 7)

# ======================================================================
# DIAPOSITIVA 8 - CIERRE
# ======================================================================
s = add_slide()
set_bg(s, GREEN_PRIMARY)
rect(s, 0, 0, Inches(4.2), SH, GREEN_DARK)
star(s, Inches(1.15), Inches(2.85), Inches(1.9), RED_STAR)
textbox(s, Inches(4.7), Inches(2.5), Inches(8.0), Inches(1.2),
        [{"text": "Control. Agilidad. Trazabilidad.", "size": 36, "color": WHITE,
          "bold": True}])
rect(s, Inches(4.75), Inches(3.7), Inches(3.0), Inches(0.07), RED_STAR)
textbox(s, Inches(4.75), Inches(3.95), Inches(7.8), Inches(1.5),
        [{"text": "Siguiente paso: validar el alcance e iniciar la Fase 1 del prototipo.",
          "size": 19, "color": WHITE, "line_spacing": 1.3}])
textbox(s, Inches(4.75), Inches(6.6), Inches(7.8), Inches(0.5),
        [{"text": "Control de Tiempos por Centro / Proveedor", "size": 13,
          "color": SILVER}])

# ----------------------------------------------------------------------
prs.save("Control_de_Tiempos_Heineken.pptx")
print("Presentacion generada: Control_de_Tiempos_Heineken.pptx")
