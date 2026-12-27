"""Uso: python3 ejemplo.py plantilla.pptx salida.pptx   (datos ficticios)

La plantilla debe tener el encabezado en las 4 primeras formas de la diapositiva 6:
fondo, circulo, icono y cuadro de texto con titulo y subtitulo.
"""
import sys
from formato_pptx import *

p, (s,) = abrir(sys.argv[1], [5])
clean(s, 'TITULO', 'SUBTITULO')
titular(s, 'Mensaje principal de la diapositiva')
bar(s, .25, 2.42, 12.8, 'Cifras clave', '📊')
for i, (nombre, valor) in enumerate([('DATO A', '100'), ('DATO B', '200')]):
    box(s, .3 + i * 3.21, 3.04, 3.09, 1.36, nombre, BLUE, al=A.CENTER,
        paras=[[(nombre, 12, True, TXT)], [(valor, 26, True, NAVY)]])
p.save(sys.argv[2])
