# -*- coding: utf-8 -*-
"""
MÓDULO — DISCLAIMER CAPITARIA
--------------------------------
Provee funciones reutilizables para insertar la
Nota de Riesgo en distintos formatos de informes.

Uso típico en el proyecto:
- Informes Word
- Informes PDF
- Emails
- Web / HTML
"""

from __future__ import annotations


# =========================================================
# TEXTO OFICIAL DISCLAIMER
# =========================================================

DISCLAIMER_TEXT = """
Nota de Riesgo

Este informe, así como los datos, opiniones, estimaciones y/o previsiones contenidas en el mismo,
han sido elaborados con la finalidad de proporcionar información de carácter general y está sujeto
a cambios sin previo aviso. Capitaria no asume compromiso alguno de comunicar dichos cambios ni
de actualizar el contenido del presente informe.

Su contenido no constituye una recomendación de inversión, oferta, invitación o solicitud de compra
o venta de divisas, o cancelación de operaciones existentes, ni puede servir de base para ningún
compromiso o decisión de ningún tipo. Confiar en las opiniones, declaraciones o afirmaciones que
pueda contener este informe será sólo a cuenta y riesgo del lector.

Ni Capitaria ni ninguno de sus empleados o representantes serán responsables en cuanto a la exactitud,
error, omisión o uso de cualquier contenido de este informe, o de su puntualidad o integridad.

El lector debe ser consciente de que las operaciones a las que hace referencia este informe pueden
no ser adecuadas para sus objetivos específicos de inversión, su posición financiera o su perfil
de riesgo, ya que dichas variables no han sido tenidas en cuenta en la elaboración de este informe.

El lector debe adoptar sus propias decisiones de inversión y/o especulación teniendo en cuenta
dichas circunstancias.

El contenido del presente informe se basa en informaciones que se estiman disponibles para el público,
obtenidas de fuentes que se consideran fiables, pero dichas informaciones no han sido objeto de
verificación independiente por parte de Capitaria, por lo que no se ofrece ninguna garantía,
expresa o implícita, en cuanto a su precisión, integridad o corrección.

Capitaria no asume responsabilidad alguna por cualquier pérdida monetaria ocurrida en el mercado,
directa o indirecta, que pudiera resultar del uso de la información que contiene este informe.

Ninguna parte de esta publicación puede ser reproducida o transmitida en cualquier forma, o por
cualquier medio, ya sea electrónico, mecánico, fotocopia, grabación, o de otra forma, sin el
permiso escrito de Capitaria y de la autora.

Capitaria ofrece instrumentos incluidos en la Ley 21.521 - Ley Fintec. Infórmese sobre los riesgos
relacionados con esa actividad en www.capitaria.com.

Capitaria no es asesor de inversiones según la Ley 21.521 y normativa aplicable.
""".strip()


# =========================================================
# FUNCIONES PRINCIPALES
# =========================================================

def get_disclaimer_text() -> str:
    """
    Retorna el texto completo del disclaimer.

    Uso:
    text = get_disclaimer_text()
    """
    return DISCLAIMER_TEXT


def add_disclaimer_to_word(document):
    """
    Inserta el disclaimer en un documento Word (python-docx).

    Parameters
    ----------
    document : docx.Document

    Uso:
    from docx import Document
    from disclaimer_capitaria import add_disclaimer_to_word

    doc = Document()
    add_disclaimer_to_word(doc)
    doc.save("reporte.docx")
    """

    document.add_page_break()

    document.add_heading("Nota de Riesgo", level=2)

    for paragraph in DISCLAIMER_TEXT.split("\n\n"):
        document.add_paragraph(paragraph.strip())


def get_disclaimer_html() -> str:
    """
    Retorna el disclaimer en formato HTML.
    """

    paragraphs = DISCLAIMER_TEXT.split("\n\n")

    html = '<div class="disclaimer">\n'
    html += '<h3>Nota de Riesgo</h3>\n'

    for p in paragraphs:
        html += f"<p>{p}</p>\n"

    html += "</div>"

    return html


# =========================================================
# TEST RÁPIDO
# =========================================================

if __name__ == "__main__":

    print("===== DISCLAIMER CAPITARIA =====\n")
    print(get_disclaimer_text())