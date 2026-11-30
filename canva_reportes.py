"""Prepara resultados y defensa para las plantillas de Canva."""
from collections import OrderedDict
import re
from decimal import Decimal, InvalidOperation
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

RESULTADOS = ['campeonato_id', 'fase_id', 'fase', 'ronda_id', 'ronda', 'pagina', 'paginas'] + [
    f'{campo}_{i}' for i in range(1, 5) for campo in (
        'partido_id', 'local', 'visita', 'goles_local', 'goles_visita', 'marcador', 'penales', 'estado')]
DEFENSA = ['campeonato_id', 'fase_id', 'fase', 'grupo', 'pagina', 'paginas'] + [
    f'{campo}_{i}' for i in range(1, 5) for campo in ('posicion', 'equipo', 'goles_recibidos', 'pj', 'escudo')]


def numero(valor):
    if valor is None or isinstance(valor, bool) or str(valor).strip() == '':
        return None
    try:
        n = Decimal(str(valor))
        return n if n.is_finite() and n >= 0 else None
    except InvalidOperation:
        return None


def filas_resultados(campeonato, partidos):
    grupos = OrderedDict()
    avisos = []
    for p in partidos:
        if p.get('status') != 'STATUS_FINISHED':
            continue
        if numero(p.get('result.pts1')) is None or numero(p.get('result.pts2')) is None:
            avisos.append({'ruta': 'Canva_Resultados', 'error': f"Partido {p.get('id')}: finalizado sin marcador válido; se omite."})
            continue
        clave = (p.get('fase_id'), p.get('ronda_id'))
        grupos.setdefault(clave, []).append(p)
    filas = []
    for (fase_id, ronda_id), juegos in grupos.items():
        for inicio in range(0, len(juegos), 4):
            fila = dict.fromkeys(RESULTADOS, '')
            fila.update(campeonato_id=campeonato, fase_id=fase_id, fase=juegos[0].get('fase'),
                        ronda_id=ronda_id, ronda=juegos[0].get('ronda'), pagina=inicio // 4 + 1,
                        paginas=(len(juegos) + 3) // 4)
            for i, p in enumerate(juegos[inicio:inicio + 4], 1):
                valores = {'partido_id': p.get('id'), 'local': p.get('teams.team_1.name'),
                           'visita': p.get('teams.team_2.name'), 'goles_local': p['result.pts1'],
                           'goles_visita': p['result.pts2'],
                           'marcador': f"{p['result.pts1']}-{p['result.pts2']}", 'estado': p.get('status'), 'penales': ''}
                a, b = numero(p.get('result.penalt1')), numero(p.get('result.penalt2'))
                if a is not None and b is not None and (a > 0 or b > 0):
                    valores['penales'] = f"Penales {p['result.penalt1']}-{p['result.penalt2']}"
                for campo, valor in valores.items():
                    fila[f'{campo}_{i}'] = '' if valor is None else valor
            filas.append(fila)
    return filas, avisos


def filas_defensa(campeonato, equipos):
    grupos = OrderedDict()
    avisos = []
    for e in equipos:
        gc, pj = numero(e.get('gc')), numero(e.get('pj'))
        if pj == 0:
            continue  # Una fase sin juegos no tiene un ranking de defensa representativo.
        if gc is None or pj is None:
            avisos.append({'ruta': 'Canva_Defensa', 'error':
                          f"{e.get('name')}: faltan GC o PJ válidos en fase {e.get('fase')}; se omite."})
            continue
        clave = (e.get('fase_id'), e.get('grupo') or '')
        grupos.setdefault(clave, []).append(e)
    filas = []
    for (fase_id, grupo), lista in grupos.items():
        lista = sorted(lista, key=lambda e: numero(e['gc']))  # Empates conservan el orden de origen.
        for inicio in range(0, len(lista), 4):
            fila = dict.fromkeys(DEFENSA, '')
            fila.update(campeonato_id=campeonato, fase_id=fase_id, fase=lista[0].get('fase'),
                        grupo=grupo, pagina=inicio // 4 + 1, paginas=(len(lista) + 3) // 4)
            for i, e in enumerate(lista[inicio:inicio + 4], 1):
                for campo, valor in {'posicion': inicio + i, 'equipo': e.get('name'),
                                     'goles_recibidos': e['gc'], 'pj': e['pj'], 'escudo': e.get('photo') or ''}.items():
                    fila[f'{campo}_{i}'] = valor
            filas.append(fila)
    return filas, avisos


def leer(hoja):
    filas = hoja.values
    columnas = next(filas)
    return [dict(zip(columnas, f)) for f in filas]


def escribir(libro, nombre, filas, columnas):
    if nombre in libro.sheetnames:
        raise ValueError(f'Ya existe {nombre}; no se reemplaza automáticamente.')
    hoja = libro.create_sheet(nombre)
    hoja.append(columnas)
    for fila in filas:
        hoja.append([fila.get(c) for c in columnas])
    for fila in hoja:
        for celda in fila:
            if isinstance(celda.value, str):
                celda.data_type = 's'
    for c in hoja[1]:
        c.font = Font(bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor='182D59')
    hoja.freeze_panes = 'A2'
    hoja.auto_filter.ref = hoja.dimensions
    for i, columna in enumerate(hoja.columns, 1):
        hoja.column_dimensions[get_column_letter(i)].width = min(50, max(14, max(len(str(c.value if c.value is not None else '')) for c in columna) + 2))


def agregar_hojas(libro, campeonato):
    resultados, avisos = filas_resultados(campeonato, leer(libro['Partidos']))
    equipos = []
    for hoja in list(libro):
        if not hoja.title.startswith('Tabla '):
            continue
        columnas = [c.value for c in hoja[1]]
        def buscar(nombres):
            return next((c for c in columnas if str(c).split(' [')[0].strip().lower() in nombres), None)
        gc = buscar({'gc', 'goles recibidos', 'goals against', 'ga'})
        pj = buscar({'j', 'pj', 'jugados', 'played', 'matches played', 'games played'})
        for e in leer(hoja):
            equipos.append({**e, 'gc': e.get(gc), 'pj': e.get(pj)})
    defensa, otros = filas_defensa(campeonato, equipos)
    escribir(libro, 'Canva_Resultados', resultados, RESULTADOS)
    escribir(libro, 'Canva_Defensa', defensa, DEFENSA)
    agregar_liga(libro)
    return avisos + otros

def agregar_liga(libro):
    """Una fila por fase, con posiciones actuales y última ronda con resultados."""
    tablas = leer(libro['Canva_Posiciones'])
    resultados = leer(libro['Canva_Resultados'])
    defensa = leer(libro['Canva_Defensa']) if 'Canva_Defensa' in libro.sheetnames else []
    fases = OrderedDict()
    for fila in tablas + resultados + defensa:
        fases.setdefault(str(fila['fase_id']), {'tablas': [], 'resultados': [], 'defensa': []})
    for fila in tablas:
        fases[str(fila['fase_id'])]['tablas'].append(fila)
    for fila in resultados:
        fases[str(fila['fase_id'])]['resultados'].append(fila)
    for fila in defensa:
        fases[str(fila['fase_id'])]['defensa'].append(fila)
    campos_defensa = ('posicion', 'equipo', 'goles_recibidos', 'pj', 'escudo')
    campos_tabla = ('posicion', 'equipo', 'puntos', 'pj', 'df', 'escudo')
    campos_resultado = ('partido_id', 'local', 'visita', 'goles_local', 'goles_visita', 'marcador', 'penales', 'estado')
    filas = []
    for fase_id, datos in fases.items():
        referencia = (datos['tablas'] + datos['resultados'] + datos['defensa'])[0]
        candidatas = datos['resultados']
        # Rondas sigue el orden proporcionado por la API; no se comparan IDs como fechas.
        orden = [str(r['id']) for r in leer(libro['Rondas']) if str(r.get('fase_id')) == fase_id]
        disponibles = {str(r['ronda_id']) for r in candidatas}
        ultima = next((r for r in reversed(orden) if r in disponibles), None)
        elegidas = [r for r in candidatas if str(r['ronda_id']) == ultima]
        fila = {k: referencia.get(k) for k in ('campeonato_id', 'fase_id', 'fase')}
        fila.update(tabla_paginas=len(datos['tablas']), resultado_paginas=len(elegidas),
                    resultado_ronda_id=ultima or '', resultado_ronda=elegidas[0].get('ronda') if elegidas else '',
                    criterio_resultados='Última ronda con finalizados en orden de API; no necesariamente completa')
        # Se respetan los bloques de 8 por grupo; no se compactan grupos diferentes.
        for bloque, tabla in enumerate(datos['tablas'], 1):
            fila[f'tabla_grupo_pagina_{bloque}'] = tabla.get('grupo') or ''
            for i in range(1, 9):
                numero = (bloque - 1) * 8 + i
                for campo in campos_tabla:
                    fila[f'tabla_{campo}_{numero}'] = tabla.get(f'{campo}_{i}')
        for bloque, resultado in enumerate(elegidas, 1):
            for i in range(1, 5):
                numero = (bloque - 1) * 4 + i
                for campo in campos_resultado:
                    fila[f'resultado_{campo}_{numero}'] = resultado.get(f'{campo}_{i}')
        fila['defensa_paginas'] = len(datos['defensa'])
        for bloque, pagina in enumerate(datos['defensa'], 1):
            fila[f'defensa_grupo_pagina_{bloque}'] = pagina.get('grupo') or ''
            for i in range(1, 5):
                numero = (bloque - 1) * 4 + i
                for campo in campos_defensa:
                    fila[f'defensa_{campo}_{numero}'] = pagina.get(f'{campo}_{i}')
        filas.append(fila)
    base = ['campeonato_id', 'fase_id', 'fase', 'tabla_paginas', 'resultado_paginas',
            'resultado_ronda_id', 'resultado_ronda', 'criterio_resultados']
    # Incluso un campeonato vacío mantiene los campos de una primera plantilla.
    base += [f'tabla_{c}_{i}' for i in range(1, 9) for c in campos_tabla]
    base += [f'resultado_{c}_{i}' for i in range(1, 5) for c in campos_resultado]
    columnas = list(dict.fromkeys(base + [c for f in filas for c in f if not c.startswith('defensa_')]
                                    + ['defensa_paginas']
                                    + [f'defensa_{c}_{i}' for i in range(1, 5) for c in campos_defensa]
                                    + [c for f in filas for c in f if c.startswith('defensa_')]))
    # Solo campos que alimentan las plantillas: los reportes completos conservan el resto.
    patron = re.compile(r'(tabla_(posicion|equipo|puntos|pj|df)_\d+|'
                        r'resultado_(local|visita|marcador)_\d+|'
                        r'defensa_(equipo|goles_recibidos)_\d+|'
                        r'(tabla|defensa)_grupo_pagina_\d+)')
    columnas = [c for c in columnas if c in ('fase', 'resultado_ronda') or patron.fullmatch(c)]
    if len(columnas) > 150 or len(filas) > 300:
        raise ValueError(f'Canva_Liga necesita {len(columnas)} columnas y {len(filas)} filas. '
                         'Canva admite 150 columnas y 300 filas; reduce las páginas de la plantilla. '
                         'No se recortan datos automáticamente.')
    for f in filas:
        for c in columnas:
            if f.get(c) in (None, ''):
                # Canva omite columnas totalmente vacías: marcador explícito autorizado.
                es_espacio = re.fullmatch(r'(tabla_(posicion|equipo|puntos|pj|df)|'
                                         r'resultado_(local|visita|marcador)|'
                                         r'defensa_(equipo|goles_recibidos))_\d+', c)
                f[c] = '—' if es_espacio else ''
    escribir(libro, 'Canva_Liga', filas, columnas)


def guardar_fuentes_canva(libro, carpeta, sufijo):
    """Dos fuentes pequeñas para las páginas ya vinculadas de la plantilla."""
    from pathlib import Path
    from openpyxl import Workbook
    filas = leer(libro['Canva_Liga'])
    columnas = [c.value for c in libro['Canva_Liga'][1]]
    tabla = re.compile(r'tabla_(posicion|equipo|puntos|pj|df)_\d+')
    defensa = re.compile(r'defensa_(equipo|goles_recibidos)_[1-4]')
    resultado = re.compile(r'resultado_(local|visita|marcador)_\d+')
    selecciones = [
        ('canva_posiciones_defensa', 'Posiciones_Defensa',
         [c for c in columnas if tabla.fullmatch(c) or defensa.fullmatch(c)]
         + [f'tabla_escudo_{i}' for i in range(1, max(16, max(
             [int(c.rsplit('_', 1)[1]) for c in columnas if tabla.fullmatch(c)] or [0])) + 1)]),
        ('canva_resultados', 'Resultados', [c for c in columnas if c in ('fase', 'resultado_ronda') or resultado.fullmatch(c)]
         + [f'resultado_escudo_{lado}_{i}' for i in range(1, max(8, max(
             [int(c.rsplit('_', 1)[1]) for c in columnas if resultado.fullmatch(c)] or [0])) + 1)
            for lado in ('local', 'visita')]),
    ]
    # Cada campo de imagen queda junto a los datos del mismo equipo.
    for _, hoja, campos in selecciones:
        if hoja == 'Posiciones_Defensa':
            escudos = {c for c in campos if re.fullmatch(r'tabla_escudo_\d+', c)}
            ordenados = []
            for campo in campos:
                if campo in escudos:
                    continue
                ordenados.append(campo)
                if re.fullmatch(r'tabla_df_\d+', campo):
                    escudo = 'tabla_escudo_' + campo.rsplit('_', 1)[1]
                    if escudo in escudos:
                        ordenados.append(escudo)
            ordenados.extend(c for c in campos if c in escudos and c not in ordenados)
            campos[:] = ordenados
        elif hoja == 'Resultados':
            partidos = sorted({int(c.rsplit('_', 1)[1]) for c in campos
                               if re.fullmatch(r'resultado_local_\d+', c)})
            ordenados = [c for c in campos if c in ('fase', 'resultado_ronda')]
            for numero in partidos:
                for campo in ('local', 'escudo_local', 'marcador', 'visita', 'escudo_visita'):
                    nombre = f'resultado_{campo}_{numero}'
                    if nombre in campos:
                        ordenados.append(nombre)
            ordenados.extend(c for c in campos if c not in ordenados)
            campos[:] = ordenados
    # Validar ambas antes de crear archivos; nunca truncar silenciosamente por el límite.
    for _, nombre, campos in selecciones:
        if len(campos) > 104 or len(filas) + 1 > 1000 or len(campos) * (len(filas) + 1) > 26000:
            raise ValueError(f'{nombre} supera el límite de importación (104 columnas, 1000 filas, 26000 celdas).')
    destinos = []
    try:
        for prefijo, hoja, campos in selecciones:
            salida = Workbook()
            salida.remove(salida.active)
            try:
                escribir(salida, hoja, filas, campos)
                nombre = f'{prefijo}_{sufijo}'
                numero = 1
                while True:
                    destino = Path(carpeta) / (nombre + (f'_{numero}' if numero > 1 else '') + '.xlsx')
                    try:
                        archivo = destino.open('xb')
                        break
                    except FileExistsError:
                        numero += 1
                destinos.append(destino)
                with archivo:
                    salida.save(archivo)
            finally:
                salida.close()
        return destinos
    except Exception:
        # Solo se retiran los archivos nuevos de esta operación, nunca los anteriores.
        for destino in destinos:
            destino.unlink(missing_ok=True)
        raise
