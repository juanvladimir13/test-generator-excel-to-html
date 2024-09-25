# -*- coding: utf-8 -*-
import string

from openpyxl import load_workbook
from jinja2 import Environment, FileSystemLoader

env = Environment(
    loader=FileSystemLoader("templates/")
)


class ReaderCentralizador():
    def __init__(self, filename, cantidad_opciones, indice_respuesta):
        self.wb = load_workbook(filename=filename)
        self.wb.encoding = 'utf-8'
        self.sheets = self.wb.sheetnames
        self.cantidad_opciones = cantidad_opciones
        self.indice_respuesta = indice_respuesta

    def set_workbooks_sheet(self, index):
        self.ws = self.wb[self.sheets[index]]

    def workbooks_sheet_size(self):
        return len(self.sheets)

    def read_row_question(self, row):
        question = self.ws.cell(row, 1).value
        response = self.ws.cell(row, self.indice_respuesta).value
        category = self.ws.cell(row, self.indice_respuesta + 1).value

        if question is None:
            return None

        responses = []
        for index in range(self.cantidad_opciones):
            value = self.ws.cell(row, index + 2).value
            responses.append(value.strip() if value else '')

        return [
            question.strip(),
            *responses,
            response,
            category.strip() if category else 'Sin categoria'
        ]

    def read_rows(self, row_index=2):
        question = self.read_row_question(row_index)
        rows = []

        while not question is None:
            rows.append(question)
            row_index = row_index + 1
            question = self.read_row_question(row_index)

        return rows

    def process_rows(self, rows):
        area = 'Sin categoria'
        preguntas_respuestas = []
        for row in rows:
            enunciado = row[0]
            respuesta = row[-2]
            area = row[-1]

            respuestas = []

            for index, item in enumerate(row[1:self.cantidad_opciones + 1]):
                respuestas.append(
                    {
                        'content': item,
                        'correcta': index + 1 == respuesta
                    }
                )
            preguntas_respuestas.append({'enunciado': enunciado, 'respuestas': respuestas})
        return area, preguntas_respuestas


def generate_excel_html(archivo, cantidad_opciones, indice_respuesta):
    template = env.get_template('questions.html')

    abecedario_minusculas = list(string.ascii_lowercase)
    options = abecedario_minusculas[:cantidad_opciones]

    wb = ReaderCentralizador(archivo, cantidad_opciones, indice_respuesta)

    areas = []
    for index_sheet in range(wb.workbooks_sheet_size()):
        wb.set_workbooks_sheet(index_sheet)
        rows = wb.read_rows(2)
        area, preguntas_respuestas = wb.process_rows(rows)
        text = (template.render(area=area, preguntas_respuestas=preguntas_respuestas, options=options))
        filename = area.replace(" ", "-").lower()
        fichero = open('./dist/' + filename + '.html', 'w')
        fichero.write(text)
        fichero.close()

        areas.append({'name': area, 'filename': filename + '.html'})

    template = env.get_template('index.html')
    text = (template.render(areas=areas))
    fichero = open('./dist/index.html', 'w')
    fichero.write(text)
    fichero.close()


DATABASE = 'database.xlsx'
CANTIDAD_OPCIONES = 4
INDICE_RESPUESTA = 7

generate_excel_html(DATABASE, CANTIDAD_OPCIONES, INDICE_RESPUESTA)
