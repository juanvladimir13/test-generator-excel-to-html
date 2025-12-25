# -*- coding: utf-8 -*-
import os
import string

from jinja2 import Environment, FileSystemLoader

from app.reader_test_content import ReaderTestContent

env = Environment(
    loader=FileSystemLoader("templates/")
)

def generate_excel_html(archivo, output_dir, cantidad_opciones, indice_respuesta):
    template = env.get_template('questions.html')

    abecedario_minusculas = list(string.ascii_lowercase)
    options = abecedario_minusculas[:cantidad_opciones]

    wb = ReaderTestContent(archivo, cantidad_opciones, indice_respuesta)
    os.mkdir(output_dir)

    areas = []
    for index_sheet in range(wb.workbooks_sheet_size()):
        wb.set_workbooks_sheet(index_sheet)
        rows = wb.read_rows(2)
        preguntas_respuestas = wb.process_rows(rows)
        area = wb.get_name_workbooks_sheet(index_sheet)

        text = (template.render(area=area, preguntas_respuestas=preguntas_respuestas, options=options))
        filename = area.replace(" ", "-").lower()
        fichero = open(output_dir + '/' + filename + '.html', 'w')
        fichero.write(text)
        fichero.close()
        areas.append({'name': area, 'filename': filename + '.html'})

    template = env.get_template('index.html')
    text = (template.render(areas=areas))
    fichero = open(output_dir + '/' + 'index.html', 'w')
    fichero.write(text)
    fichero.close()
