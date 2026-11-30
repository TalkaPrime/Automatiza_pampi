"""Exporta los endpoints documentados de Copa Fácil a un libro Excel."""
from datetime import datetime
from pathlib import Path
import json
import os
import re
from urllib.request import Request, urlopen
from urllib.parse import quote, urlencode
from urllib.error import HTTPError, URLError
from dotenv import load_dotenv
from canva_reportes import agregar_hojas, guardar_fuentes_canva
from descargar_imagenes import descargar_escudos
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / '.env', override=False, encoding='utf-8-sig')


class ErrorAPI(RuntimeError):
    def __init__(self, mensaje, estado=None):
        super().__init__(mensaje)
        self.estado = estado


def validar_id(valor):
    valor = valor.strip()
    if not re.fullmatch(r'[A-Za-z0-9_-]+', valor):
        raise ValueError('Escribe el ID solamente, con letras, números, guiones o guiones bajos.')
    return valor


class ClienteAPI:
    def __init__(self, campeonato):
        self.clave = os.getenv('COPAFACIL_API_KEY', '').strip()
        if not self.clave:
            raise ValueError('Falta COPAFACIL_API_KEY en el archivo .env junto al script o en el sistema.')
        self.base = 'https://copafacil.com/api2/tournament/' + quote(campeonato, safe='')

    def get(self, ruta, parametros=None):
        url = self.base + ruta
        if parametros:
            url += '?' + urlencode(parametros, doseq=True)
        headers = {'x-api-key': self.clave, 'lang': 'es', 'Accept': 'application/json'}
        # La API acepta un desplazamiento entero en horas, no una zona IANA.
        desplazamiento = datetime.now().astimezone().utcoffset().total_seconds() / 3600
        if desplazamiento.is_integer():
            headers['gmt'] = str(int(desplazamiento))
        try:
            with urlopen(Request(url, headers=headers), timeout=30) as respuesta:
                return json.load(respuesta)
        except HTTPError as error:
            mensajes = {401: 'API key ausente o inválida', 403: 'Acceso denegado: revisa clave y permisos',
                        404: 'Recurso no encontrado', 429: 'Límite de consultas alcanzado'}
            raise ErrorAPI(f"HTTP {error.code}: {mensajes.get(error.code, 'falló la consulta')}", error.code) from None
        except (URLError, TimeoutError, OSError):
            raise ErrorAPI('No se pudo conectar con Copa Fácil o se agotó el tiempo de espera.') from None
        except (ValueError, UnicodeError):
            raise ErrorAPI('La API no devolvió JSON válido.') from None


def aplanar(objeto, prefijo=''):
    salida = {}
    for clave, valor in objeto.items():
        nombre = f'{prefijo}.{clave}' if prefijo else str(clave)
        if isinstance(valor, dict):
            salida.update(aplanar(valor, nombre))
        elif isinstance(valor, list):
            salida[nombre] = json.dumps(valor, ensure_ascii=False)
        else:
            salida[nombre] = valor
    return salida


def registros(valor):
    if not isinstance(valor, list) or any(not isinstance(v, dict) for v in valor):
        raise ErrorAPI('Formato inesperado: se esperaba una lista de registros.')
    return valor


CAMPOS_CANVA = ['campeonato_id', 'fase_id', 'fase', 'grupo', 'pagina', 'paginas', 'cantidad_equipos'] + [
    f'{campo}_{i}' for i in range(1, 9)
    for campo in ('posicion', 'equipo', 'puntos', 'pj', 'df', 'escudo')]


def grupos_tabla(tabla):
    """Admite tanto equipos directos como contenedores de grupos de Copa Fácil."""
    bloques = registros(tabla.get('teams', []))
    directos = [b for b in bloques if 'teams' not in b]
    resultado = [('', directos)] if directos else []
    resultado.extend((str(b.get('group') or ''), registros(b['teams'])) for b in bloques if 'teams' in b)
    return resultado


def filas_canva(campeonato, fase, grupo, equipos, encabezados):
    alias = {'puntos': {'pts', 'puntos', 'points', 'pt'},
             'pj': {'j', 'pj', 'jugados', 'played', 'matches played', 'games played'},
             'df': {'dif', 'df', 'dg', 'gd', 'goal difference', 'diferencia de goles'}}
    codigos = {}
    for campo, nombres in alias.items():
        for h in encabezados:
            titulos = {str(h.get(k) or '').strip().lower() for k in ('title1', 'title2')}
            if titulos & nombres:
                codigos[campo] = str(h['cod'])
                break
    def orden(equipo):
        try:
            return float(equipo['position'])
        except (TypeError, ValueError, KeyError):
            return float('inf')
    equipos = sorted(equipos, key=orden)
    paginas = (len(equipos) + 7) // 8
    filas = []
    for inicio in range(0, len(equipos), 8):
        fila = dict.fromkeys(CAMPOS_CANVA, '')
        fila.update(campeonato_id=campeonato, fase_id=str(fase['id']), fase=fase.get('title', ''),
                    grupo=grupo, pagina=inicio // 8 + 1, paginas=paginas, cantidad_equipos=len(equipos))
        for i, equipo in enumerate(equipos[inicio:inicio + 8], 1):
            fila[f'posicion_{i}'] = inicio + i  # Puesto visible dentro del grupo, desde 1.
            fila[f'equipo_{i}'] = equipo.get('name', '')
            fila[f'escudo_{i}'] = equipo.get('photo') or ''
            datos = {str(d['cod']): d.get('value') for d in equipo.get('tableData', [])}
            for campo in alias:
                valor = datos.get(codigos.get(campo), '')
                # Diferencias positivas se muestran como +7, igual que en la plantilla.
                if campo == 'df' and valor is not None:
                    try:
                        numero = int(str(valor))
                        valor = f'+{numero}' if numero > 0 else str(numero)
                    except (ValueError, TypeError):
                        pass
                fila[f'{campo}_{i}'] = '' if valor is None else valor
        filas.append(fila)
    return filas, [c for c in alias if c not in codigos] if equipos else []


def exportar(campeonato, progreso=lambda mensaje: None, cliente=None, carpeta=None, descargar_imagenes=True):
    campeonato = validar_id(campeonato)
    api = cliente if cliente is not None else ClienteAPI(campeonato)
    libro = Workbook()
    libro.remove(libro.active)
    incidencias = []
    consultas = []

    def consultar(ruta, parametros=None):
        progreso('Consultando ' + ruta)
        try:
            resultado = api.get(ruta, parametros)
            consultas.append({'ruta': ruta, 'estado': 'OK'})
            return resultado
        except ErrorAPI as error:
            if error.estado in (401, 403, 429):
                raise
            incidencias.append({'ruta': ruta, 'error': str(error)})
            consultas.append({'ruta': ruta, 'estado': 'ERROR'})
            return None

    def hoja(nombre, filas, columnas=()):
        nombre = re.sub(r'[\\/*?:\[\]]', '_', nombre).strip("'")[:31] or 'Datos'
        original, numero = nombre, 2
        while nombre.lower() in [n.lower() for n in libro.sheetnames]:
            nombre = original[:26] + f'_{numero}'
            numero += 1
        ws = libro.create_sheet(nombre)
        filas = [aplanar(f) for f in filas]
        claves = list(dict.fromkeys(list(columnas) + [k for f in filas for k in f]))
        if not claves:
            claves = ['Sin registros']
        ws.append(claves)
        for fila in filas:
            ws.append([fila.get(k) for k in claves])
        # Los textos remotos se guardan como texto, nunca como fórmulas.
        for fila in ws:
            for celda in fila:
                if isinstance(celda.value, str):
                    celda.data_type = 's'
        for celda in ws[1]:
            celda.font = Font(bold=True, color='FFFFFF')
            celda.fill = PatternFill('solid', fgColor='182D59')
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = ws.dimensions
        for i, columna in enumerate(ws.columns, 1):
            largo = max(len(str(c.value or '')) for c in columna)
            ws.column_dimensions[get_column_letter(i)].width = min(55, max(14, largo + 2))

    def lista(ruta, parametros=None, campo=None):
        valor = consultar(ruta, parametros)
        if valor is None:
            return []
        if campo is not None:
            if not isinstance(valor, dict) or campo not in valor:
                raise ErrorAPI(f'Formato inesperado en {ruta}: falta {campo}.')
            valor = valor[campo]
        return registros(valor)

    try:
        fases = lista('/stages')
        hoja('Fases', fases, ['id', 'title', 'round_robin', 'last_modify'])
        columnas_equipo = lista('/teams/keys', campo='header')
        parametros_equipos = [('key', c['key']) for c in columnas_equipo if c.get('key')]
        equipos_resultado = consultar('/teams', parametros_equipos)
        if equipos_resultado is not None and not isinstance(equipos_resultado, dict):
            raise ErrorAPI('Formato inesperado en /teams.')
        equipos = registros((equipos_resultado or {}).get('teams', []))
        hoja('Equipos', equipos, ['id', 'name'])
        hoja('Columnas equipos', (equipos_resultado or {}).get('header', []), ['key', 'title'])
        ids_equipos = {str(e['id']) for e in equipos if e.get('id')}
        rondas_todas, partidos_todos = [], []
        canva_todas = []
        escudos_equipos = []
        for indice, fase in enumerate(fases, 1):
            if not fase.get('id'):
                raise ErrorAPI('Una fase no contiene su ID.')
            ruta = '/stages/' + quote(str(fase['id']), safe='')
            contexto = {'fase_id': str(fase['id']), 'fase': fase.get('title')}
            tabla = consultar(ruta + '/table')
            if tabla is not None:
                if not isinstance(tabla, dict):
                    raise ErrorAPI('Formato inesperado en la clasificación.')
                encabezados = registros(tabla.get('header', []))
                columnas = {str(h['cod']): str(h.get('title1') or h.get('title2') or h['cod']) for h in encabezados}
                filas = []
                for grupo, equipos_grupo in grupos_tabla(tabla):
                    canva, faltantes = filas_canva(campeonato, fase, grupo, equipos_grupo, encabezados)
                    canva_todas.extend(canva)
                    if faltantes:
                        incidencias.append({'ruta': ruta + '/table', 'error':
                            f"Canva: columnas no identificadas ({', '.join(faltantes)}) en grupo {grupo}; quedan vacías."})
                    escudos_equipos.extend(equipos_grupo)
                    for equipo in equipos_grupo:
                        if equipo.get('id'):
                            ids_equipos.add(str(equipo['id']))
                        fila = {**contexto, 'grupo': grupo, **{k: v for k, v in equipo.items() if k != 'tableData'}}
                        for dato in equipo.get('tableData', []):
                            codigo = str(dato['cod'])
                            fila[f"{columnas.get(codigo, 'Dato')} [{codigo}]"] = dato.get('value')
                        filas.append(fila)
                hoja(f'Tabla {indice} {fase.get("title", "")}', filas,
                     ['fase_id', 'fase', 'position', 'name', 'id', 'photo'] + [f'{v} [{k}]' for k, v in columnas.items()])
            rondas = lista(ruta + '/rounds')
            for ronda in rondas:
                rondas_todas.append({**contexto, **ronda})
                if not ronda.get('id'):
                    raise ErrorAPI('Una ronda no contiene su ID.')
                partidos = lista(ruta + '/rounds/' + quote(str(ronda['id']), safe='') + '/matchs')
                partidos_todos.extend({**contexto, 'ronda_id': str(ronda['id']), 'ronda': ronda.get('title'), **p} for p in partidos)
        hoja('Canva_Posiciones', canva_todas, CAMPOS_CANVA)
        hoja('Rondas', rondas_todas, ['fase', 'id', 'title'])
        hoja('Partidos', partidos_todos, ['fase', 'ronda', 'id', 'title', 'status'])
        rankings = lista('/rankings')
        hoja('Tipos ranking', rankings, ['id', 'title1', 'title2', 'headers'])
        for indice, ranking in enumerate(rankings, 1):
            datos = consultar('/rankings/' + quote(str(ranking['id']), safe=''))
            if datos is None:
                continue
            if not isinstance(datos, dict):
                raise ErrorAPI('Formato inesperado en un ranking.')
            filas = []
            for jugador in registros(datos.get('players', [])):
                fila = {k: v for k, v in jugador.items() if k != 'data'}
                for i, valor in enumerate(jugador.get('data', [])):
                    titulos = datos.get('header', [])
                    titulo = titulos[i] if i < len(titulos) else 'Dato'
                    fila[f'{titulo} [{i + 1}]'] = valor
                filas.append(fila)
            hoja(f'Ranking {indice} {datos.get("title", "")}', filas, ['position', 'name', 'teamName'])
        columnas_jugadores = lista('/players/keys', campo='header')
        hoja('Columnas jugadores', columnas_jugadores, ['key', 'title'])
        hoja('Claves equipos', columnas_equipo, ['key', 'title'])
        jugadores = []
        if ids_equipos:
            for equipo_id in sorted(ids_equipos):
                parametros = [('team', equipo_id)] + [('key', c['key']) for c in columnas_jugadores if c.get('key')]
                jugadores.extend(lista('/players', parametros, 'players'))
        else:
            incidencias.append({'ruta': '/players', 'error': 'No se recibieron IDs de equipos; no se pudo consultar jugadores.'})
        hoja('Jugadores', jugadores, ['name', 'team', 'i'])
        # La documentación no ofrece paginación: se solicita explícitamente su límite por defecto.
        galeria = lista('/gallery', {'max': 20})
        hoja('Galeria', galeria, ['id', 'leg', 'url', 'creation_date'])
        incidencias.extend(agregar_hojas(libro, campeonato))
        if descargar_imagenes:
            try:
                imagenes, errores_imagenes = descargar_escudos(campeonato, escudos_equipos,
                    Path(carpeta) if carpeta is not None else BASE_DIR, progreso)
                incidencias.extend(errores_imagenes)
                hoja('Escudos locales', imagenes, ['equipo_id', 'equipo', 'archivo'])
            except OSError:
                incidencias.append({'ruta': 'source', 'error': 'No se pudo crear la carpeta de escudos o su índice; los Excel se conservan.'})
        hoja('Resumen', [
            {'campo': 'Campeonato', 'valor': campeonato},
            {'campo': 'Exportado', 'valor': datetime.now().astimezone().isoformat(timespec='seconds')},
            {'campo': 'Fuente', 'valor': 'https://copafacil.com/api2/tournament/' + campeonato},
            {'campo': 'Estado', 'valor': 'PARCIAL: revisar Incidencias' if incidencias else 'Completo'},
            {'campo': 'Galería', 'valor': 'Hasta 20 elementos; no se descargan imágenes'},
            {'campo': 'Jugadores', 'valor': 'Sin personal técnico; todas las columnas disponibles; sin filtro de fase'},
        ], ['campo', 'valor'])
        libro.move_sheet('Resumen', offset=-libro.sheetnames.index('Resumen'))
        hoja('Consultas', consultas, ['ruta', 'estado'])
        hoja('Incidencias', incidencias, ['ruta', 'error'])
        progreso('Guardando Excel…')
        carpeta = Path(carpeta) if carpeta is not None else BASE_DIR
        nombre = f'liga_{campeonato}_{datetime.now():%Y-%m-%d_%H%M%S}'
        consecutivo = 1
        while True:
            sufijo = '' if consecutivo == 1 else f'_{consecutivo}'
            destino = carpeta / f'{nombre}{sufijo}.xlsx'
            try:
                archivo = destino.open('xb')
                break
            except FileExistsError:
                consecutivo += 1
        try:
            with archivo:
                libro.save(archivo)
        except Exception:
            destino.unlink(missing_ok=True)
            raise
        try:
            guardar_fuentes_canva(libro, carpeta, destino.stem)
        except (OSError, ValueError) as error:
            incidencias.append({'ruta': 'Fuentes Canva', 'error': f'El reporte completo se guardó, pero no se pudieron crear ambas fuentes: {error}'})
        return destino, incidencias
    finally:
        libro.close()



