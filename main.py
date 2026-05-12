import pandas as pd
from docx.shared import Mm
from docxtpl import DocxTemplate, InlineImage

todos_df = pd.DataFrame({
    'title': ['Buy Domain', 'Buy Hosting', 'Design Website', 'Develop Website'],
    'description': ['Buy Domain for company', 'Buy Hosting for company', 'Design Website for company', 'Develop Website for company'],
    'notes': ['', '', 'also create logo', 'complete by end of month']
})

doc = DocxTemplate("template.docx")
logo = InlineImage(doc, 'logo.png', width=Mm(30))

context = {
    'project_name': 'Website Development',
    'project_deadline': '2024-12-31',
    'person_in_charge': 'reycha',
    'dedicated_budget': '$5000',
    'todos': todos_df.to_dict(orient='records'),
    'logo': logo
}

doc.render(context)
doc.save("generated_report.docx")