# Copa Fácil → Excel

## Preparación
Requiere Python 3.10 o superior con Tcl/Tk. Desde esta carpeta:

```powershell
py -m pip install -r requirements.txt
py main.py
```

Si el lanzador informa `No installed Python found!`, instala Python con Tcl/Tk. Si usas otro equipo o Python, instala las dependencias allí también.

Crea `.env` junto a `main.py` y `exportador.py`:

```dotenv
COPAFACIL_API_KEY=tu_clave_real
```

La variable del sistema tiene prioridad. No compartas `.env`. La clave no se guarda en el Excel.

## Exportación
Escribe el ID de campeonato (por ejemplo `-hypib`) y pulsa **Generar Excel**. La ventana muestra la consulta actual y permanece activa mientras trabaja. No es necesario ingresar IDs de fases, rondas o rankings: se descubren automáticamente.

Se genera un único archivo junto al script, con fecha y hora local del equipo: `liga_-hypib_2026-11-14_153045.xlsx`. Si existe, se agrega `_2`, `_3`, etc. Nunca se sobrescriben archivos.

Hojas:
- **Resumen**: campeonato, fecha, origen y estado de la exportación.
- **Fases** y una **Tabla** por fase: clasificación y estadísticas enlazadas por su código, no por posición.
- **Rondas** y **Partidos**: todas las fases y rondas; equipos, marcadores, penales y demás datos devueltos.
- **Equipos**: todas las columnas disponibles. **Columnas equipos** y **Claves equipos** describen los campos de la API.
- **Tipos ranking** y una hoja **Ranking** por tipo: jugadores y estadísticas.
- **Jugadores**: todas las columnas disponibles para cada ID de equipo descubierto en equipos o clasificación. No incluye personal técnico y no filtra por fase.
- **Columnas jugadores**: nombres y claves de los campos disponibles.
- **Galeria**: hasta 20 elementos (límite predeterminado documentado). Guarda enlaces, no descarga imágenes.
- **Consultas** e **Incidencias**: indican consultas correctas y datos que no pudieron recuperarse.

Los encabezados y códigos originales se conservan para evitar confundir estadísticas. Los objetos anidados se separan en columnas con punto; las listas sin formato tabular específico se conservan como JSON. Los valores faltantes quedan vacíos y los ceros se conservan.

La API recibe `lang: es` y el desplazamiento horario entero del equipo. La exportación no recalcula posiciones ni resultados: conserva lo devuelto por Copa Fácil. En caso de conexión lenta cada consulta puede tardar hasta 30 segundos.

Si falla una consulta se guardan los datos recuperados y se avisa que la exportación es parcial. Un error de autenticación (401/403), límite de consultas (429) o formato inesperado detiene la exportación. Las hojas vacías con encabezados pueden corresponder a secciones sin datos; revisa Incidencias para distinguirlas de consultas fallidas.

Este Excel es un reporte por hojas. El formato específico para conectar campos con las plantillas de Canva se preparará después.

## Crear en lote en Canva: tabla de posiciones
La hoja `Canva_Posiciones` contiene una fila por página de 8 equipos, separando fases y grupos. El último bloque deja vacíos los espacios sobrantes. `campeonato_id`, `fase`, `grupo`, `pagina` y `paginas` identifican cada versión; elige solamente las filas de la fase y grupo que quieras generar.

Para cada espacio del 1 al 8 hay `posicion_1`, `equipo_1`, `puntos_1`, `pj_1`, `df_1` y `escudo_1`, etc. Las posiciones se deben vincular también: la segunda página empieza con los puestos 9, 10, etc. Se conserva el orden por posición de la API; Canva muestra puestos consecutivos desde 1 dentro de cada grupo. Las hojas Tabla conservan position original; no se recalculan estadísticas ni desempates. Diferencias positivas llevan signo +. Si falta una estadística, queda vacía y se registra en Incidencias.

En Canva: Crear en lote → Sube los datos → seleccionar `Canva_Posiciones`. Vincula cada texto con su columna mediante Conectar datos. Selecciona las filas deseadas y genera las páginas. Las filas vacías no eliminan las formas ni los fondos de la plantilla: revisa el último bloque antes de exportar.

Los campos `escudo_N` son enlaces de las imágenes de la API, no imágenes incrustadas en Excel. Su vinculación como imágenes debe comprobarse en Canva y puede requerir preparar una fuente de imágenes compatible; no se actualizarán por conectar solamente los textos. Evita dejar escudos fijos cuando cambie el orden de los equipos.


## Prueba de escudo para Canva
`probar_escudo.py` toma el Excel `liga_*.xlsx` más reciente, descarga el primer `escudo_1` disponible y crea un archivo `prueba_escudo_canva_FECHA_HORA.xlsx` con una hoja `Prueba_escudo`. La imagen se incrusta en la celda B2 mediante XlsxWriter; no es un enlace ni una imagen flotante. No modifica el reporte original y no usa la API key para descargar el escudo.

Para repetir la prueba: instala las dependencias actualizadas (`py -m pip install -r requirements.txt`) y ejecuta `py probar_escudo.py`. En Canva carga el archivo de prueba en Crear en lote, selecciona `Prueba_escudo` y comprueba si `escudo_1` aparece como campo de imagen vinculable al marco. La compatibilidad con la importación de Canva está pendiente de esa prueba; la exportación normal todavía conserva los enlaces de escudos.

Segunda prueba: `py probar_escudo.py` ahora genera `prueba_escudo_anclada_FECHA_HORA.xlsx` con un dibujo anclado a B2 (formato DrawingML tradicional). La primera prueba de imagen en celda fue omitida por el importador de Canva. Esta segunda variante aún requiere comprobarse allí; no cambia el exportador normal ni las vinculaciones de la plantilla.

## Resultados y portería-defensa en Canva
- `Canva_Resultados`: una fila por bloque de 4 partidos finalizados (`STATUS_FINISHED`), sin mezclar fases ni rondas. Campos `local_1`, `visita_1`, `marcador_1` (ejemplo `0-0`), `goles_local_1`, `goles_visita_1`, `penales_1`, etc., hasta el 4. Los encuentros pendientes o con estado desconocido no entran; un marcador ausente en un finalizado genera incidencia. Los penales aparecen aparte solo si existe una tanda con algún gol; no se suman al resultado. Local/visita corresponden a team_1/team_2 de la API. El orden de partidos es el de la API. No se dividen por grupo porque la respuesta de partidos no identifica el grupo.
- `Canva_Defensa`: una fila por bloque de 4 equipos de una misma fase y grupo, ordenados por total de GC ascendente. Los empates conservan el orden de origen; no es un criterio oficial de desempate. Campos `equipo_1`, `goles_recibidos_1`, `pj_1`, `posicion_1`, `escudo_1`, etc., hasta el 4. Es una comparación de equipos, no de porteros individuales ni de promedios. PJ=0 se excluye; GC o PJ ausente/inválido se omite y se registra como incidencia. Si tienen distinto PJ, los totales no ajustan esa diferencia.

Selecciona las filas de fase/ronda/grupo deseadas en Crear en lote y vincula los textos de sus respectivas plantillas. Los espacios sobrantes quedan vacíos, pero no eliminan formas o imágenes fijas de Canva. Los escudos siguen siendo enlaces de referencia: las pruebas de importación de imágenes desde Excel no lograron reemplazarlos; esa automatización permanece pendiente.

## Una sola fuente: Canva_Liga (prueba de varias páginas)
`Canva_Liga` reúne en una sola fila cada fase y todas sus páginas de posiciones actuales, más las páginas de la última ronda que tenga partidos finalizados según el orden de Rondas de la API. No significa necesariamente la última ronda completamente terminada y no reconstruye tablas históricas. Selecciona solo la fila de la fase deseada en Canva.

Los campos de posiciones son `tabla_equipo_1`, `tabla_puntos_1`, `tabla_posicion_1`, `tabla_pj_1`, `tabla_df_1`. Una segunda página usa 9 a 16; los grupos mantienen bloques de 8 sin mezclarse. `tabla_grupo_pagina_1`, etc. identifica cada bloque. Los campos de resultados son `resultado_local_1`, `resultado_marcador_1`, `resultado_visita_1`; la segunda página usa 5 a 8. `resultado_ronda` identifica la ronda. Consulta `tabla_paginas` y `resultado_paginas` para saber cuántas páginas necesita la fase.

Duplica el diseño para esta prueba. Carga la hoja Canva_Liga una sola vez, vincula en cada página los campos correspondientes y prueba generar únicamente las páginas preparadas. La generación conjunta y la persistencia de las vinculaciones al reemplazar el archivo aún requieren validación en Canva. No existe sincronización automática ni ocultación automática de páginas/filas vacías. Defensa conserva su hoja separada por ahora. Los escudos permanecen como enlaces de referencia y no se actualizan automáticamente.

### Defensa en la fuente unificada
Canva_Liga ahora incluye `defensa_equipo_1`, `defensa_goles_recibidos_1`, `defensa_pj_1`, `defensa_posicion_1`, `defensa_escudo_1`, etc. Cada página tiene 4 espacios; la segunda utiliza 5 a 8 y así sucesivamente. `defensa_grupo_pagina_N` identifica el grupo y `defensa_paginas` cuenta sus bloques, manteniendo separados fase y grupo. El orden sigue GC ascendente de Canva_Defensa, sin ajustar por PJ; PJ cero queda excluido. Para la página de Portería-Defensa del diseño, conecta nombres a defensa_equipo_N y goles recibidos a defensa_goles_recibidos_N. Los enlaces de escudos siguen sin actualizar las imágenes automáticamente. Los nombres y el orden de los campos existentes de posiciones y resultados se conservan; prueba la nueva carga en una copia de la plantilla.

### Límite de columnas de Canva
Canva_Liga ahora es una vista compacta: conserva los nombres de los campos de texto vinculados (tabla: posición/equipo/puntos/PJ/DF; resultados: local/marcador/visita; defensa: equipo/goles recibidos), fase, ronda y etiquetas de grupo por página. Los IDs, enlaces de escudos, estados, desgloses del marcador y demás auxiliares permanecen en las hojas completas, fuera de Canva_Liga. Si una liga requiere más de 150 columnas o 300 filas aun después de compactarla, el exportador muestra un error explícito en lugar de truncar información o crear una carga inválida. Las vinculaciones de textos usan los mismos nombres; verifica la carga en una copia de la plantilla.

### Espacios sobrantes de las plantillas
En Canva_Liga los campos de texto de posiciones, resultados y defensa sin datos ahora contienen `—`. Esto permite probar su importación como campos vinculables aunque una columna no tenga datos reales. Los valores reales, incluidos ceros, no cambian; las otras hojas conservan sus vacíos originales. En Canva conecta también los espacios 7/8 de resultados y 15/16 de posiciones para que reemplacen los textos antiguos por `—`. Los guiones son marcadores de ausencia, no equipos ni resultados. Las formas, fondos y escudos fijos no se ocultan automáticamente.

## Dos archivos para importar en Canva Sheets
Además del reporte completo, el exportador genera dos archivos con fecha/hora y sin sobrescribir:
- `canva_posiciones_defensa_...xlsx`, hoja `Posiciones_Defensa`: todas las columnas de posiciones y los cuatro puestos de la primera página de Defensa (el primer grupo con datos), más fase y etiquetas de grupos. Los demás bloques de Defensa permanecen en el reporte completo, en Canva_Defensa/Canva_Liga.
- `canva_resultados_...xlsx`, hoja `Resultados`: local, marcador y visita de todos los espacios preparados, más fase y ronda.

Se conservan los nombres de campos ya vinculados y los marcadores `—`. Cada archivo contiene una sola hoja y se valida contra 104 columnas, 1000 filas y 26000 celdas. No son fuentes separadas por Grupo A y B: una se usa para las páginas de posiciones/Defensa y la otra para resultados. Se hacen dos ejecuciones de Crear en lote, conservando los diseños originales y sus copias de trabajo. Los archivos solo contienen textos; agregar imágenes reales desde Canva Sheets sigue siendo manual y debe respetar el espacio restante de columnas. Una exportación real vuelve a consultar la API; las copias creadas a partir de reportes existentes no actualizan los datos.

### Encabezados de escudos preparados
La fuente Posiciones_Defensa incluye ahora `tabla_escudo_1` a `tabla_escudo_16`, con celdas vacías destinadas a imágenes reales añadidas en Canva Sheets. Para mantener 104 columnas se retiraron solo fase y etiquetas de grupo de esa fuente; los 88 campos de texto vinculados se conservan. El reporte completo mantiene la información de fase y grupo. En el ejemplo actual, fila 2 corresponde a 1ª Fase y fila 3 a 2ª Fase: confirma en el reporte completo si otras ligas tienen un orden distinto. Los espacios sin equipo no necesitan escudo. Importa como página nueva para conservar la prueba anterior; las imágenes añadidas manualmente en Canva no se transfieren automáticamente al importar un archivo nuevo. `guia_escudos_...txt` identifica los equipos de esta copia preparada, sin actualizar la API. No se han incrustado imágenes en los nuevos campos ni se ha comprobado aún su importación de 104 columnas en Canva.

## Descarga opcional de escudos a source
La ventana incluye `Descargar escudos a source`, activada por defecto. Se descargan las fotos de equipos devueltas por las clasificaciones a `source/<campeonato>/` junto al script (o junto a los Excel si se usa una carpeta de salida). No descarga fotos de jugadores ni archivos de galería.

Los nombres incluyen ID del equipo, nombre saneado y una huella de la URL. Imágenes válidas ya existentes se reutilizan; no se sobrescriben otras imágenes. `indice.json` se actualiza por ejecución con equipo_id, equipo y archivo local; no contiene la API key ni las URL. La hoja Escudos locales del reporte completo identifica los archivos. Los fallos de descarga se registran en Incidencias y no impiden exportar los Excel.

Se exige HTTPS en el enlace y sus redirecciones, se rechazan direcciones locales/privadas, se limita la descarga a 10 MB y a 20 millones de píxeles, y Pillow comprueba formato y decodificación. Solo se admiten PNG, JPEG, WEBP y GIF; no SVG, HTML ni ejecutables. Se descarga sin encabezado x-api-key y sin usar proxies del entorno. Estas comprobaciones reducen riesgos, pero no garantizan la seguridad absoluta de archivos remotos; mantén Pillow y el software visor actualizados.

La descarga NO rellena imágenes en Canva: permite subir los archivos locales desde source en lugar de buscarlos. La colocación en las celdas y su correspondencia con cada fila sigue siendo manual. Para omitir escudos desde código: exportar(..., descargar_imagenes=False).

### Orden de columnas de Posiciones_Defensa
Cada `tabla_escudo_N` aparece inmediatamente después de `tabla_df_N`, junto a los textos del equipo correspondiente. Se mantienen los nombres de campos, los datos y el límite de 104 columnas. Los escudos siguen siendo celdas vacías para completar en Canva Sheets.

### Orden de columnas de Resultados
Después de fase y ronda, cada partido se agrupa como local → escudo local → marcador → visita → escudo visita. Se mantienen los nombres de los campos y los valores; con ocho espacios son 42 columnas. Las celdas de escudos permanecen vacías para añadir imágenes en Canva Sheets.
