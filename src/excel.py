# -*- coding: utf-8 -*-
from openpyxl import load_workbook


class Excel:
    def __init__(self, filename, cantidad_opciones, indice_respuesta):
        self.wb = load_workbook(filename=filename)
        self.wb.encoding = 'utf-8'
        self.sheets = self.wb.sheetnames
        self.cantidad_opciones = cantidad_opciones
        self.indice_respuesta = indice_respuesta

    def set_workbooks_sheet(self, index):
        self.ws = self.wb[self.sheets[index]]

    def get_name_workbooks_sheet(self, index):
        return self.wb.sheetnames[index]

    def workbooks_sheet_size(self):
        return len(self.sheets)
