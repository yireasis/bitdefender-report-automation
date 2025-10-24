from docxtpl import DocxTemplate

def generar_reporte_docx(contexto, output_path, template_path="templates/reporte_template.docx"):
    """
    Genera un reporte Word rellenando la plantilla con los datos
    proporcionados en el diccionario 'contexto'.
    """

    doc = DocxTemplate(template_path)
    doc.render(contexto)
    doc.save(output_path)
