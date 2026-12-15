# BO SWI Generador

Convierte un Excel de obras al archivo **SWI** de BackOffice Music Services (BO LATAM) en los
tres formatos que acepta BO, después de revisarlo contra todas las reglas del
*Layout SWI File v1.4*:

| Formato | Detalle |
|---|---|
| **Access (.mdb)** | Tabla `SWI`. No necesita Access instalado (usa el motor Jet que trae Windows). |
| **TXT** | Ancho fijo, 1013 caracteres por línea, codificación ANSI. |
| **CSV** | UTF-8 delimitado por comas. |

## Cómo usarlo

1. Doble clic en **`Iniciar.bat`**. Se abre el programa en el navegador.
2. La primera vez, entra a **Mi editorial** (arriba a la derecha) y pon el nombre, el CAE/IPI,
   las sociedades y el país de tu editorial.
3. Descarga la **plantilla Excel**, llénala y arrástrala al programa.
4. Si todo está bien, descarga el `.mdb`, el `.txt` o el `.csv` y súbelo a BO.
   Si hay errores, el programa te dice la fila y el campo exactos.

Todo corre en tu computador (`127.0.0.1`). Ningún archivo sale a internet; la única excepción es
**Buscar ISRC**, que envía a Spotify el artista y el título de cada obra.
Los resultados también quedan guardados en la carpeta `salida/`.

## Qué revisa y qué corrige

**Corrige solo** (y te lo muestra en la pestaña *Correcciones*):

- Separador `;` o `,`, porcentajes con `%` o con coma decimal, y porcentajes en formato % de Excel.
- Sociedades escritas por nombre (`SAYCO`) o como `84 - SAYCO`, que pasan a `84`.
- **Territorio siempre Colombia.** `ORI_TERRITORY_CODE` y `ADM_TERRITORY_CODE` salen siempre en `CO`, aunque el
  Excel diga `2WL` u otro país: documentar otros territorios abriría contra-reclamos. Los campos están bloqueados en pantalla.
- Obras cuyos autores no suman 100 %: agrega `WRITER UNKNOWN` / `PUBLISHER UNKNOWN` con el resto
  (se puede apagar).
- Al `PUBLISHER UNKNOWN` le pone el mismo territorio que a los demás editores y le borra los datos de editor local.
- Completa CAE, sociedades y país de **tu** editorial cuando están vacíos.

**Bloquea** (errores que BO rechazaría):

- Campos obligatorios vacíos, textos más largos que el layout, caracteres no ANSI.
- Códigos de sociedad, territorio o rol que no están en las tablas de BO.
- `ADM_TERRITORY_CODE` que no es un solo país, y collect fuera de 0 a 100 o que suma más de 100 por país.
- Datos de editor local incompletos, filas duplicadas y títulos distintos para el mismo código.

## Plantilla MDB oficial

Si tienes la plantilla `.mdb` de la Intranet de BO, guárdala como `plantillas/SWI_oficial.mdb` y
el programa la usará en lugar de crear la tabla.

## Desarrollo

```
python -m unittest discover -s tests -v
```

Estructura:

```
app.py              servidor local + endpoints
web/index.html      interfaz
swi/tablas.py       layout, sociedades, territorios y roles de la guía v1.4
swi/procesador.py   lectura, normalización, correcciones y validación
swi/escritores.py   CSV, TXT y MDB
swi/plantilla.py    plantilla Excel con listas desplegables
swi/isrc.py         búsqueda de ISRC en Spotify y Excel obra → ISRC
```

## Dos formas de trabajar

**Documentar obras (formulario).** Para el día a día. Eliges los autores y la editorial una sola vez
(quedan guardados en `datos.json`, en este computador) y por cada obra solo escribes el código interno
y el título. Enter agrega la obra al lote y deja el formulario listo para la siguiente. Al final,
"Generar Access" crea el `.mdb`.

**Carga masiva.** Para muchas obras que ya están en un Excel o CSV: se arrastra el archivo.

Las dos pasan por las mismas correcciones y validaciones de la guía SWI. BO está recibiendo solo el
archivo de Access, así que el `.mdb` es la descarga principal; el TXT y el CSV quedan en "Otros formatos".

## Buscar ISRC

Tercer modo del programa: arrastras el SWI de BO (o cualquier Excel/CSV con columnas de artista y obra)
y recibes un Excel con los ISRC de cada obra, tomados de la Web API de Spotify.

**Configuración (una sola vez).** Copia `.env.ejemplo` como `.env` y pon el Client ID y el Client Secret
de tu app de [Spotify for Developers](https://developer.spotify.com/dashboard). El `.env` está en el
`.gitignore`: las credenciales nunca se suben al repositorio.

**Cómo decide.** Por cada obra busca "artista + título" y solo acepta grabaciones donde aparece ese artista.

| Estado | Cuándo |
|---|---|
| **Asociado** | Mismo artista y mismo título (se ignoran sufijos como *En Vivo*, *Remix*, *Versión…*). |
| **Por confirmar** | Título parecido (`Vive La Vida` para `Viva La Vida`) o artista acreditado con otro nombre (`G Black`). La nota dice el motivo. |
| **No encontrada** | Ninguna grabación de ese artista con ese título. |

Un ISRC sale una sola vez por obra: si varios lanzamientos comparten ISRC queda una fila (la nota dice
cuántos eran). Si la obra tiene grabaciones distintas (estudio, en vivo, remix) sale una fila por cada ISRC.

También funciona sin abrir la página:

```
python -m swi.isrc "BO - SWI - Autor.csv"
```

### Archivo de ISRC para BO

Después de buscar, **Generar Access para BO (.mdb)** crea el archivo de carga con la tabla `ISRC` del
ejemplo oficial de BO (*BO - ISRC - SAMPLE - VER 1.4*):

| Campo | De dónde sale |
|---|---|
| `Songcode`, `SongTitle` | Código y título de la obra en tu archivo. |
| `SongOwners` | Autores del SWI como `APELLIDO NOMBRE / APELLIDO NOMBRE` (sin `WRITER UNKNOWN`). |
| `ISRC` | El encontrado en Spotify. |
| `ReleasePerformer` | Artistas de la grabación en Spotify. |
| `ISRC_Share` | `100.00`. |
| `Notes` | Vacío. |

Antes de generar, la pantalla pide revisar: (1) cada coincidencia *Por confirmar* con **Sí, es esta obra** / **No es**,
(2) las obras sin ISRC, donde se puede pegar un ISRC a mano, y (3) las coincidencias exactas, que ya van incluidas.
El archivo no se genera mientras quede alguna coincidencia sin decidir, y un ISRC manual mal escrito se rechaza.
Si guardas el ejemplo oficial como `plantillas/ISRC_oficial.mdb`, el programa copia ese archivo, le borra
las filas de ejemplo y pone las tuyas, así la estructura queda idéntica a la de BO.

### Continuar una búsqueda ya hecha

Cada búsqueda queda guardada en su carpeta de `salida/` (archivo `busqueda.json`) junto con lo que ya se
revisó: decisiones, ISRC quitados y los agregados a mano. En **Asociar ISRC a las obras** aparece la lista
*Continuar una búsqueda ya hecha*, con el estado de cada una (falta revisar, falta generar, archivo generado).
Retomarla no vuelve a consultar Spotify.

### Si Spotify corta la búsqueda

Spotify limita cuántas consultas puede hacer una app. Para no llegar al límite, el programa hace una consulta
cada 0,7 segundos (unas 800 obras toman cerca de 15 minutos) y deja de consultar una obra en cuanto encuentra
una coincidencia exacta. El avance se guarda obra por obra: si Spotify pausa la app o se cierra el programa,
la búsqueda aparece como *sin terminar* en la lista y **Reanudar la búsqueda** sigue desde la obra en que quedó.

### Dos fuentes: Spotify y Deezer

La búsqueda consulta primero Spotify. Si Spotify no tiene la grabación, o tiene la app en pausa, consulta el
catálogo público de Deezer (`api.deezer.com`), que no pide credenciales y también publica el ISRC. Las filas
que vienen de Deezer lo dicen en la nota («Encontrada en Deezer») y su enlace lleva a Deezer.
Sin credenciales de Spotify el programa busca solo en Deezer.

### Volver a buscar las no encontradas

Cuando Spotify corta a mitad de un lote, las obras restantes se buscan solo en Deezer. El botón
**Volver a buscar las N no encontradas** (en la lista de búsquedas y con la búsqueda abierta) consulta de nuevo
solo esas obras y conserva todo lo ya revisado. Si Spotify sigue en pausa, se detiene en la primera consulta,
dice hasta qué hora esperar y no cambia nada. Si no quedan obras pendientes de Spotify, vuelve a consultar
todas las no encontradas que tengan intérprete.
