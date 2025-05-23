# -*- coding: utf-8 -*-
import sys

from src.main import generate_excel_html

CANTIDAD_OPCIONES = 5
INDICE_RESPUESTA = 7
filename = sys.argv[1]
output_dir = sys.argv[2]
generate_excel_html(filename, output_dir, CANTIDAD_OPCIONES, INDICE_RESPUESTA)
