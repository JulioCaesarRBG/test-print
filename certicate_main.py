import pandas as pd
from docx.shared import Mm
from docxtpl import DocxTemplate, InlineImage


doc = DocxTemplate("certificate.docx")

context = {
    'name': 'Reycha',
}

doc.render(context)
doc.save("generated_certificate.docx")