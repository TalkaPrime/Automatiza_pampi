"""Descarga escudos como datos: sin API key y sin ejecutar archivos remotos."""
from pathlib import Path
from io import BytesIO
from hashlib import sha256
import ipaddress
import json
import re
import socket
import warnings
from urllib.parse import urlsplit
from urllib.request import Request, build_opener, HTTPRedirectHandler, ProxyHandler
from PIL import Image

MAX_BYTES = 10 * 1024 * 1024
MAX_PIXELS = 20_000_000
EXTENSIONES = {'PNG': '.png', 'JPEG': '.jpg', 'WEBP': '.webp', 'GIF': '.gif'}


def validar_url(url):
    partes = urlsplit(url)
    if partes.scheme != 'https' or not partes.hostname or partes.username or partes.password:
        raise ValueError('Se requiere una URL HTTPS sin credenciales.')
    if partes.port not in (None, 443):
        raise ValueError('Puerto de imagen no permitido.')
    direcciones = socket.getaddrinfo(partes.hostname, 443, type=socket.SOCK_STREAM)
    if not direcciones or any(not ipaddress.ip_address(d[4][0]).is_global for d in direcciones):
        raise ValueError('No se descargan imágenes desde direcciones locales o privadas.')


class RedireccionHTTPS(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        validar_url(newurl)
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def extension_imagen(contenido):
    with warnings.catch_warnings():
        warnings.simplefilter('error', Image.DecompressionBombWarning)
        with Image.open(BytesIO(contenido)) as imagen:
            if imagen.width * imagen.height > MAX_PIXELS:
                raise ValueError('Imagen demasiado grande en píxeles.')
            extension = EXTENSIONES.get(imagen.format)
            if not extension:
                raise ValueError('Formato de imagen no admitido (se permiten PNG, JPEG, WEBP y GIF).')
            imagen.verify()
        # verify comprueba estructura; load comprueba que pueda decodificarse.
        with Image.open(BytesIO(contenido)) as imagen:
            imagen.load()
    return extension


def descargar_escudos(campeonato, equipos, carpeta, progreso=lambda mensaje: None):
    # Llamar con IDs validados por el exportador; no se usan como rutas arbitrarias.
    if not re.fullmatch(r'[A-Za-z0-9_-]+', campeonato):
        raise ValueError('ID de campeonato inválido.')
    destino = Path(carpeta) / 'source' / campeonato
    destino.mkdir(parents=True, exist_ok=True)
    registros, errores = [], []
    vistos = set()
    opener = build_opener(ProxyHandler({}), RedireccionHTTPS())
    for equipo in equipos:
        url = equipo.get('photo')
        if not url:
            continue
        equipo_id = str(equipo.get('id') or '')
        clave = (equipo_id, str(url))
        if clave in vistos:
            continue
        vistos.add(clave)
        nombre = str(equipo.get('name') or 'equipo')
        identidad = re.sub(r'[^A-Za-z0-9_-]', '_', equipo_id)[:60] or 'sin_id'
        etiqueta = re.sub(r'[^\w-]', '_', nombre, flags=re.UNICODE).strip('_')[:60] or 'equipo'
        base = f'{identidad}_{etiqueta}_{sha256(str(url).encode()).hexdigest()[:16]}'
        progreso(f'Descargando escudo: {nombre}')
        try:
            existentes = [p for p in destino.glob(base + '.*') if p.suffix in EXTENSIONES.values()]
            archivo = None
            for candidato in existentes:
                if candidato.stat().st_size <= MAX_BYTES:
                    try:
                        ext = extension_imagen(candidato.read_bytes())
                        if ext == candidato.suffix:
                            archivo = candidato
                            break
                    except Exception:
                        pass
            if archivo is None:
                validar_url(str(url))
                request = Request(str(url), headers={'Accept': 'image/*', 'User-Agent': 'CopaFacil-Exportador/1.0'})
                with opener.open(request, timeout=30) as respuesta:
                    longitud = respuesta.headers.get('Content-Length')
                    if longitud and int(longitud) > MAX_BYTES:
                        raise ValueError('El archivo supera 10 MB.')
                    contenido = respuesta.read(MAX_BYTES + 1)
                if len(contenido) > MAX_BYTES:
                    raise ValueError('El archivo supera 10 MB.')
                ext = extension_imagen(contenido)
                archivo = destino / (base + ext)
                numero = 2
                while True:
                    try:
                        handle = archivo.open('xb')
                        break
                    except FileExistsError:
                        archivo = destino / (base + f'_{numero}' + ext)
                        numero += 1
                try:
                    with handle:
                        handle.write(contenido)
                except Exception:
                    archivo.unlink(missing_ok=True)
                    raise
            registros.append({'equipo_id': equipo_id, 'equipo': nombre, 'archivo': archivo.name})
        except Exception:
            # No imprimir URLs con tokens ni encabezados; los demás equipos continúan.
            errores.append({'ruta': 'source', 'error': f'No se pudo descargar o validar el escudo de {nombre} (ID {equipo_id}).'})
    # El índice describe la ejecución actual; las imágenes de otras ejecuciones se conservan.
    nombre_indice = destino / 'indice.json'
    temporal = destino / 'indice.json.tmp'
    temporal.write_text(json.dumps({'campeonato': campeonato, 'imagenes': registros, 'incidencias': errores}, ensure_ascii=False, indent=2), encoding='utf-8')
    temporal.replace(nombre_indice)
    return registros, errores
