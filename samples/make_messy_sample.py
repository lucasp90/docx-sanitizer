"""Generate samples/messy_sample.docx: a deliberately messy Word file for trying the sanitizer."""

from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.shared import Pt, RGBColor

d = docx.Document()
d.add_paragraph("  Capítulo   uno  ", style="Title")
d.add_paragraph("")
d.add_paragraph("")
p = d.add_paragraph("\t\tEra una noche oscura ... y \"tormentosa\" -- dijo él , sin mirar . ")
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
p.paragraph_format.first_line_indent = Pt(24)
run = p.add_run("Texto en negrita roja")
run.bold = True
run.font.color.rgb = RGBColor(0xFF, 0, 0)
run.font.name = "Comic Sans MS"
run.font.size = Pt(18)
p.add_run(" y ")
run = p.add_run("cursiva resaltada")
run.italic = True
run.font.highlight_color = WD_COLOR_INDEX.YELLOW
p.add_run(" con un 50 % de descuento - o no.")
d.add_paragraph("")
d.add_paragraph("Un subtítulo", style="Heading 2")
d.add_paragraph("Texto con estilo Body Text  y  espacios dobles.", style="Body Text")
d.add_paragraph("Primer punto", style="List Bullet")
d.add_paragraph("Segundo punto", style="List Bullet 2")
d.add_paragraph("Una cita importante, 'entre comillas simples'.", style="Intense Quote")
d.add_paragraph("")
out = Path(__file__).with_name("messy_sample.docx")
d.save(out)
print(out)
