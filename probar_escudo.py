"""Prueba de un escudo como imagen en celda para Crear en lote."""
from datetime import datetime
from io import BytesIO
from pathlib import Path
from urllib.parse import urlparse
from urllib.request import urlopen
import zipfile
from xml.etree import ElementTree
from openpyxl import load_workbook
from PIL import Image
import xlsxwriter

BASE_DIR = Path(__file__).resolve().parent


def generar_prueba(modo='anclada'):
    archivos = list(BASE_DIR.glob('liga_*.xlsx'))
    if not archivos:
        raise ValueError('Primero genera el Excel de la liga con main.py.')
    origen = max(archivos, key=lambda p: p.stat().st_mtime)
    libro = load_workbook(origen, read_only=True, data_only=True)
    try:
        filas = libro['Canva_Posiciones'].values
        columnas = next(filas)
        datos = next((dict(zip(columnas, f)) for f in filas if dict(zip(columnas, f)).get('escudo_1')), None)
    finally:
        libro.close()
    if not datos:
        raise ValueError('El Excel no contiene un enlace para escudo_1.')
    url = str(datos['escudo_1'])
    if urlparse(url).scheme != 'https':
        raise ValueError('Se requiere un enlace HTTPS para el escudo.')
    # No se envía la API key al servidor de imágenes.
    with urlopen(url, timeout=30) as respuesta:
        contenido = respuesta.read(10 * 1024 * 1024 + 1)
    if len(contenido) > 10 * 1024 * 1024:
        raise ValueError('El escudo excede el tamaño máximo de 10 MB.')
    imagen = BytesIO()
    with Image.open(BytesIO(contenido)) as original:
        original.convert('RGBA').save(imagen, format='PNG')
    imagen.seek(0)
    nombre = f'prueba_escudo_{modo}_{datetime.now():%Y-%m-%d_%H%M%S}'
    numero = 1
    while True:
        destino = BASE_DIR / (nombre + (f'_{numero}' if numero > 1 else '') + '.xlsx')
        try:
            archivo = destino.open('xb')
            break
        except FileExistsError:
            numero += 1
    try:
        with archivo:
            with xlsxwriter.Workbook(archivo, {'strings_to_formulas': False, 'strings_to_urls': False}) as salida:
                hoja = salida.add_worksheet('Prueba_escudo')
                formato = salida.add_format({'bold': True, 'bg_color': '#182D59', 'font_color': 'white'})
                hoja.write_row('A1', ['equipo_1', 'escudo_1'], formato)
                hoja.write_string('A2', str(datos.get('equipo_1') or ''))
                hoja.set_column('A:A', 30)
                hoja.set_column('B:B', 22)
                hoja.set_row(1, 110)
                opciones = {'image_data': imagen, 'description': str(datos.get('equipo_1') or 'Escudo')}
                if modo == 'anclada':
                    with Image.open(BytesIO(imagen.getvalue())) as png:
                        escala = min(140 / png.width, 140 / png.height)
                    opciones.update(object_position=1, x_scale=escala, y_scale=escala, x_offset=2, y_offset=2)
                    hoja.insert_image('B2', 'escudo.png', opciones)
                else:
                    hoja.embed_image('B2', 'escudo.png', opciones)
                hoja.freeze_panes(1, 0)
        with zipfile.ZipFile(destino) as paquete:
            assert paquete.testzip() is None
            esperado = 'xl/drawings/drawing1.xml' if modo == 'anclada' else 'xl/richData/rdrichvalue.xml'
            assert esperado in paquete.namelist()
            assert any(n.startswith('xl/media/') for n in paquete.namelist())
            for nombre_xml in paquete.namelist():
                if nombre_xml.endswith('.xml'):
                    ElementTree.fromstring(paquete.read(nombre_xml))
        return destino
    except Exception:
        destino.unlink(missing_ok=True)
        raise


if __name__ == '__main__':
    print('Archivo generado:', generar_prueba())

