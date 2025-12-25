# -*- coding: utf-8 -*-
import sys

from app.generator import generate_excel_html

if (len(sys.argv) > 1):
    CANTIDAD_OPCIONES = 5
    INDICE_RESPUESTA = 7

    filename = sys.argv[1]
    output_dir = sys.argv[2]
    generate_excel_html(filename, output_dir, CANTIDAD_OPCIONES,
                        INDICE_RESPUESTA)
