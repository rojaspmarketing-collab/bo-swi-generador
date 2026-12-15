# -*- coding: utf-8 -*-
"""
Busca en Spotify los ISRC de las obras de un archivo SWI (o de cualquier Excel/CSV con artista y obra).

Por cada obra busca "artista + titulo", se queda solo con las grabaciones del artista y entrega
un ISRC por fila: si varios lanzamientos comparten ISRC queda uno; si la obra tiene grabaciones
distintas (estudio, en vivo, remix) salen todas.

Credenciales: SPOTIFY_CLIENT_ID y SPOTIFY_CLIENT_SECRET, como variables de entorno o en un archivo
.env en la carpeta del programa. Nunca van en el codigo ni en el repositorio.

Tambien se puede usar sin la pagina:   python -m swi.isrc archivo.csv [salida.xlsx]
"""
import base64
import io
import json
import os
import re
import sys
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from collections import OrderedDict
from difflib import SequenceMatcher

from .procesador import leer_archivo

OK, REV, NO = "Asociado", "Por confirmar", "No encontrada"
LIMITE_BUSQUEDA = 10       # maximo que permite Spotify por busqueda desde febrero de 2026
UMBRAL_CASI = 0.90         # titulos casi iguales ("Viva La Vida" / "Vive La Vida")
UMBRAL_MIN = 0.62          # por debajo de esto la pista se descarta
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# Palabras de version: cambian la grabacion, no la obra.
_VERSION = (r"en vivo|live|remix|version\w*|versao|aleteo|champeta|emisora|audio animado|"
            r"video oficial|oficial|remaster\w*|radio edit|edit|acustic\w*|feat\.?.*|ft\.?.*")

COLUMNAS = ["SONG_CODE", "SONG_TITLE (obra)", "Artista (archivo)", "ISRC", "Título de la grabación",
            "Artistas de la grabación", "Duración", "Link (Spotify o Deezer)", "Estado", "Nota"]


class ErrorSpotify(Exception):
    pass


class EsperaSpotify(ErrorSpotify):
    """Spotify bloqueo temporalmente la app por exceso de consultas (429 con espera larga)."""
    def __init__(self, segundos):
        self.segundos = int(segundos)
        h, m = divmod(max(self.segundos, 60) // 60, 60)
        super().__init__("Spotify pausó las consultas de esta app por " +
                         (f"{h} h {m} min" if h else f"{m} min") + ".")


PAUSA = 0.7     # segundos entre consultas: 781 obras toman ~15 min, pero Spotify no bloquea la app


# ------------------------------------------------------------------ coincidencia
def norm(s):
    s = unicodedata.normalize("NFD", s or "")
    s = "".join(c for c in s if unicodedata.category(c) != "Mn").lower()
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9 ]", " ", s)).strip()


def titulo_base(t):
    """Titulo sin sufijos de version: 'Yo Soy - En Vivo' -> 'yo soy'."""
    t = re.sub(r"[\(\[][^\)\]]*[\)\]]", " ", t or "")
    t = re.split(r"\s+-\s+", t)[0]
    n = norm(t)
    return re.sub(rf"\b({_VERSION})\b.*$", "", n).strip() or n


def artista_principal(interprete):
    p = re.split(r"\s+feat\.?\s+|\s+ft\.?\s+|\s+-\s+|\s*&\s*|\s*,\s*|\s*/\s*", interprete or "", flags=re.I)[0]
    return norm(p)


def sim_titulo(obra, pista, artista=""):
    a, b = titulo_base(obra), titulo_base(pista)
    if artista:                 # 'Ando Rulay GiBlack' -> 'ando rulay'
        b = re.sub(r"\s+", " ", re.sub(rf"\b{re.escape(artista)}\b", " ", b)).strip() or b
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    r = SequenceMatcher(None, a, b).ratio()
    # parecido de letras no basta ('Amor Enfermizo' / 'Guayabo Enfermizo'): tienen que compartir
    # la mitad de las palabras o ser casi el mismo texto ('Tumbatecho' / 'Tumba Techo')
    pa, pb = set(a.split()), set(b.split())
    if len(pa & pb) / len(pa | pb) < 0.5 and \
       SequenceMatcher(None, a.replace(" ", ""), b.replace(" ", "")).ratio() < 0.9:
        r = 0.0
    # el titulo de la obra va completo dentro del de la pista: 'El Machuca' en 'Soy Tu Hombre (El Machuca)'
    if re.search(rf"\b{re.escape(a)}\b", norm(pista)) or re.search(rf"\b{re.escape(b)}\b", norm(obra)):
        r = max(r, 0.80)
    return r


def sim_artista(principal, artistas_pista):
    """1.0 mismo nombre; 0.7 casi igual ('G Black' / 'Giblack'); 0 si el artista no esta en la pista."""
    mejor, p0 = 0.0, principal.replace(" ", "")
    for a in artistas_pista:
        n = norm(a)
        if n == principal:
            return 1.0
        n0 = n.replace(" ", "")
        if n0 == p0 or SequenceMatcher(None, n0, p0).ratio() >= 0.85 or \
           (len(p0) >= 5 and re.search(rf"\b{re.escape(principal)}\b", n)):
            mejor = 0.7
    return mejor


def clasificar(obra, interprete, pista):
    """(estado, puntaje, nota) o None si la pista no es de ese artista o el titulo no corresponde."""
    principal = artista_principal(interprete)
    st = sim_titulo(obra, pista["name"], principal)
    sa = sim_artista(principal, [a["name"] for a in pista["artists"]])
    if sa == 0 or st < UMBRAL_MIN:
        return None
    notas = []
    if sa < 1:
        notas.append("artista acreditado con otro nombre")
    if st < 1:
        notas.append("título distinto en Spotify")
    return (OK if sa == 1 and st == 1 else REV), round(st * 0.7 + sa * 0.3, 3), "; ".join(notas)


# ------------------------------------------------------------------ Spotify
def leer_credenciales():
    """(client_id, client_secret) desde el entorno o desde .env; (None, None) si faltan."""
    valores = {}
    # .env.txt: asi lo guarda el Bloc de notas de Windows cuando las extensiones estan ocultas
    for nombre in (".env", ".env.txt"):
        ruta = os.path.join(BASE_DIR, nombre)
        if not os.path.exists(ruta):
            continue
        with open(ruta, encoding="utf-8-sig", errors="replace") as fh:
            for linea in fh:
                if "=" in linea and not linea.lstrip().startswith("#"):
                    k, v = linea.strip().split("=", 1)
                    valores.setdefault(k.strip(), v.strip().strip('"').strip("'"))
    cid = os.environ.get("SPOTIFY_CLIENT_ID") or valores.get("SPOTIFY_CLIENT_ID")
    sec = os.environ.get("SPOTIFY_CLIENT_SECRET") or valores.get("SPOTIFY_CLIENT_SECRET")
    return (cid, sec) if cid and sec else (None, None)


class Spotify:
    def __init__(self, cid, secreto):
        self.cid, self.secreto, self.token, self.vence = cid, secreto, None, 0
        self.pausa, self._ultima = PAUSA, 0.0

    def _pedir(self, req):
        with urllib.request.urlopen(req, timeout=30) as r:
            return json.loads(r.read().decode("utf-8"))

    def _auth(self):
        if self.token and time.time() < self.vence - 60:
            return
        clave = base64.b64encode(f"{self.cid}:{self.secreto}".encode()).decode()
        req = urllib.request.Request("https://accounts.spotify.com/api/token",
                                     data=b"grant_type=client_credentials",
                                     headers={"Authorization": "Basic " + clave,
                                              "Content-Type": "application/x-www-form-urlencoded"})
        try:
            j = self._pedir(req)
        except urllib.error.HTTPError as e:
            if e.code in (400, 401):
                raise ErrorSpotify("Spotify rechazó las credenciales. Revisa SPOTIFY_CLIENT_ID y "
                                   "SPOTIFY_CLIENT_SECRET en el archivo .env.")
            raise ErrorSpotify(f"Spotify respondió {e.code} al pedir acceso.")
        except urllib.error.URLError as e:
            raise ErrorSpotify(f"No pude conectarme a Spotify ({e.reason}). Revisa la conexión a internet.")
        self.token, self.vence = j["access_token"], time.time() + j["expires_in"]

    def get(self, ruta, **params):
        url = "https://api.spotify.com/v1" + ruta + ("?" + urllib.parse.urlencode(params) if params else "")
        for intento in range(6):
            self._auth()
            falta = self.pausa - (time.time() - self._ultima)      # nunca mas de una consulta cada 'pausa' segundos
            if falta > 0:
                time.sleep(falta)
            self._ultima = time.time()
            try:
                return self._pedir(urllib.request.Request(url, headers={"Authorization": "Bearer " + self.token}))
            except urllib.error.HTTPError as e:
                if e.code == 429:
                    espera = int(e.headers.get("Retry-After") or 5) + 1
                    if espera > 60:
                        raise EsperaSpotify(espera)
                    time.sleep(espera)
                    self.pausa = min(self.pausa * 1.5, 3)       # Spotify aviso: ir mas despacio el resto del lote
                elif e.code == 401:
                    self.token = None
                elif e.code in (500, 502, 503, 504):
                    time.sleep(2 * (intento + 1))
                else:
                    raise ErrorSpotify(f"Spotify respondió {e.code} en {ruta}.")
            except urllib.error.URLError as e:
                if intento == 5:
                    raise ErrorSpotify(f"No pude conectarme a Spotify ({e.reason}).")
                time.sleep(2)
        raise ErrorSpotify("Spotify no respondió después de varios intentos.")

    def armar_consultas(self, base, principal, interprete, obra):
        return [f'track:"{base}" artist:"{principal}"', f"{principal} {base}", f"{interprete} {obra}"]

    def buscar(self, q):
        j = self.get("/search", q=q, type="track", limit=LIMITE_BUSQUEDA)
        return [t for t in (j.get("tracks") or {}).get("items") or [] if t]

    def isrc(self, pista):
        v = (pista.get("external_ids") or {}).get("isrc")
        if not v:       # la busqueda normalmente ya lo trae; si no, se pide la pista
            v = (self.get("/tracks/" + pista["id"]).get("external_ids") or {}).get("isrc")
        return (v or "").replace("-", "").upper()


class Deezer:
    """
    Catalogo publico de Deezer (api.deezer.com): no pide credenciales y publica el ISRC de cada grabacion.
    Es la segunda fuente: se usa cuando Spotify no tiene la grabacion o tiene la app en pausa.
    Entrega las pistas con la misma forma que Spotify para reutilizar la clasificacion.
    """
    nombre = "Deezer"

    def __init__(self, pausa=0.25):
        self.pausa, self._ultima = pausa, 0.0       # el limite de Deezer es 50 consultas cada 5 segundos

    def get(self, ruta, **params):
        url = "https://api.deezer.com" + ruta + ("?" + urllib.parse.urlencode(params) if params else "")
        for intento in range(5):
            falta = self.pausa - (time.time() - self._ultima)
            if falta > 0:
                time.sleep(falta)
            self._ultima = time.time()
            try:
                with urllib.request.urlopen(urllib.request.Request(url, headers={"User-Agent": "bo-swi-generador"}),
                                            timeout=30) as r:
                    j = json.loads(r.read().decode("utf-8"))
            except (urllib.error.URLError, ValueError) as e:
                if intento == 4:
                    raise ErrorSpotify(f"No pude conectarme a Deezer ({getattr(e, 'reason', e)}).")
                time.sleep(2 * (intento + 1))
                continue
            err = j.get("error") if isinstance(j, dict) else None
            if err and err.get("code") == 4:        # cuota: esperar la ventana de 5 segundos
                time.sleep(5)
                continue
            if err:
                return {}
            return j
        return {}

    def armar_consultas(self, base, principal, interprete, obra):
        return [f'artist:"{principal}" track:"{base}"', f"{principal} {base}"]

    def _pista(self, t):
        artistas = [c["name"] for c in t.get("contributors") or []] or [(t.get("artist") or {}).get("name", "")]
        return {"id": str(t["id"]), "name": t.get("title") or "", "artists": [{"name": a} for a in artistas if a],
                "external_ids": {"isrc": t.get("isrc") or ""}, "duration_ms": (t.get("duration") or 0) * 1000,
                "external_urls": {"spotify": t.get("link") or ""}}

    def buscar(self, q):
        j = self.get("/search", q=q, limit=LIMITE_BUSQUEDA)
        return [self._pista(t) for t in (j.get("data") or []) if t and t.get("id")]

    def isrc(self, pista):
        v = (pista.get("external_ids") or {}).get("isrc")
        if not v:       # la busqueda de Deezer no trae el ISRC: se pide la pista (y de paso todos sus artistas)
            d = self.get("/track/" + pista["id"])
            if d.get("id"):
                pista.update(self._pista(d))
                v = pista["external_ids"]["isrc"]
        return (v or "").replace("-", "").upper()


class Fuentes:
    """Spotify primero; Deezer si Spotify no encuentra la grabacion o tiene la app en pausa."""

    def __init__(self, spotify=None, deezer=None):
        self.spotify, self.deezer, self.pausa = spotify, deezer, None

    def buscar_obra(self, codigo, obra, interprete):
        filas = None
        if self.spotify and not self.pausa and interprete:
            try:
                filas = buscar_obra(self.spotify, codigo, obra, interprete)
            except EsperaSpotify as e:
                if not self.deezer:
                    raise
                self.pausa = e                      # el resto del lote sigue solo con Deezer
        if filas and filas[0][8] != NO:
            return filas
        if self.deezer and interprete:
            otras = buscar_obra(self.deezer, codigo, obra, interprete)
            if otras[0][8] != NO:
                for f in otras:
                    f[9] = "; ".join(x for x in (f[9], "Encontrada en Deezer") if x)
                return otras
            if filas is None:
                otras[0][9] = "Sin grabaciones de ese artista con ese título en Deezer (Spotify estaba en pausa)" \
                    if self.pausa else "Sin grabaciones de ese artista con ese título en Deezer"
                return otras
            filas[0][9] = "Sin grabaciones de ese artista con ese título en Spotify ni en Deezer"
        return filas or buscar_obra(None, codigo, obra, "")


# ------------------------------------------------------------------ obras y busqueda
def _col(encabezado, *nombres):
    claves = {norm(c).replace(" ", ""): i for i, c in enumerate(encabezado) if c}
    for n in nombres:
        if n in claves:
            return claves[n]
    return None


def obras_de_filas(filas):
    """[(codigo, titulo, interprete)] sin repetir. Acepta el SWI de BO o columnas artista/obra."""
    filas = [f for f in filas if any((c or "").strip() for c in f)]
    if not filas:
        raise ValueError("El archivo está vacío")
    cab = None
    for i, f in enumerate(filas[:15]):
        t = _col(f, "songtitle", "obra", "titulo", "title", "cancion")
        a = _col(f, "performername", "artista", "cantante", "performer", "interprete", "artist")
        if t is not None and a is not None:
            cab = (i, t, a, _col(f, "songcode", "codigo", "codigointerno", "code"))
            break
    if cab is None:
        raise ValueError("No encuentro las columnas de obra y artista (SONG_TITLE y PERFORMER_NAME, "
                         "o 'obra' y 'artista').")
    i, ct, ca, cc = cab
    val = lambda f, c: (f[c] if c is not None and c < len(f) else "").strip()
    obras = OrderedDict()
    for f in filas[i + 1:]:
        tit, art, cod = val(f, ct), val(f, ca), val(f, cc)
        if not tit:
            continue
        clave = cod or (norm(tit), norm(art))
        if clave not in obras or (not obras[clave][2] and art):     # una obra trae una fila por autor
            obras[clave] = (cod, tit, art)
    return list(obras.values())


def autores_de_filas(filas):
    """{(codigo, titulo): 'APELLIDO NOMBRE / APELLIDO NOMBRE'} a partir del SWI; vacio si el archivo no trae autores."""
    filas = [f for f in filas if any((c or "").strip() for c in f)]
    for i, f in enumerate(filas[:15]):
        ct, cl = _col(f, "songtitle", "obra", "titulo", "title", "cancion"), _col(f, "writerlastname")
        if ct is None or cl is None:
            continue
        cc, cn = _col(f, "songcode", "codigo", "codigointerno", "code"), _col(f, "writerfirstname")
        val = lambda g, c: (g[c] if c is not None and c < len(g) else "").strip()
        autores = OrderedDict()
        for g in filas[i + 1:]:
            nombre = " ".join(x for x in (val(g, cl), val(g, cn)) if x).upper()
            lista = autores.setdefault((val(g, cc), val(g, ct)), [])
            if nombre and "UNKNOWN" not in nombre and nombre not in lista:
                lista.append(nombre)
        return {k: " / ".join(v) for k, v in autores.items()}
    return {}


def limpiar_isrc(valor):
    """'co-f01-25-00595' -> 'COF012500595'. Lanza ValueError si no quedan los 12 caracteres de un ISRC."""
    v = re.sub(r"[^A-Z0-9]", "", str(valor or "").upper())
    if not re.fullmatch(r"[A-Z]{2}[A-Z0-9]{3}\d{7}", v):
        raise ValueError(f"«{valor}» no es un ISRC válido (12 caracteres, ej. COF012500595)")
    return v


def filas_manuales(manuales):
    """ISRC que el usuario escribe a mano, en el mismo formato de fila que los encontrados."""
    filas = []
    for m in manuales or []:
        if not isinstance(m, dict):
            raise ValueError("ISRC manual no válido")
        tit = str(m.get("titulo") or "").strip()
        if not tit:
            raise ValueError("Falta la obra del ISRC manual")
        interprete = str(m.get("interprete") or "").strip()
        filas.append([str(m.get("codigo") or "").strip(), tit, interprete, limpiar_isrc(m.get("isrc")),
                      "", interprete, "", "", OK, "Agregado a mano"])
    return filas


def registros_bo(filas, autores=None, indices=None):
    """
    Filas para la tabla ISRC de BO. Sin 'indices' van solo las coincidencias exactas (Asociado);
    las 'Por confirmar' entran unicamente si el usuario las marca.
    Devuelve (registros, avisos).
    """
    autores = autores or {}
    elegidas = [f for i, f in enumerate(filas) if f[3] and (f[8] == OK if indices is None else i in set(indices))]
    registros, avisos, vistos = [], [], set()
    for f in elegidas:
        cod, tit, isrc_ = f[0], f[1], f[3]
        if (cod, isrc_) in vistos:
            continue
        vistos.add((cod, isrc_))
        if not cod:
            avisos.append(f"«{tit}» no tiene código de obra (Songcode); BO lo necesita para asociar el ISRC.")
        elif len(cod) > 14:
            avisos.append(f"El código {cod} tiene más de 14 caracteres, el máximo de Songcode.")
        if not re.fullmatch(r"[A-Z]{2}[A-Z0-9]{3}\d{7}", isrc_):
            avisos.append(f"El ISRC {isrc_} de «{tit}» no tiene el formato de 12 caracteres.")
        registros.append({"Songcode": cod[:14], "SongTitle": tit.upper()[:100],
                          "SongOwners": autores.get((cod, tit), "")[:100], "ISRC": isrc_,
                          "ReleasePerformer": (f[5] or f[2]).upper()[:100], "ISRC_Share": "100.00", "Notes": ""})
    if registros and not any(r["SongOwners"] for r in registros):
        avisos.append("El archivo no trae autores, así que SongOwners queda vacío.")
    return registros, avisos


def _dur(ms):
    s = round((ms or 0) / 1000)
    return f"{s // 60}:{s % 60:02d}"


def buscar_obra(sp, codigo, obra, interprete, pausa=0):
    """Filas del reporte para una obra: una por ISRC distinto, o una sola 'No encontrada'."""
    if not interprete:
        return [[codigo, obra, "", "", "", "", "", "", NO, "La obra no trae intérprete en el archivo"]]
    base, principal = titulo_base(obra), artista_principal(interprete)
    arma = getattr(sp, "armar_consultas", None)
    consultas = list(OrderedDict.fromkeys(
        arma(base, principal, interprete, obra) if arma else
        [f'track:"{base}" artist:"{principal}"', f"{principal} {base}", f"{interprete} {obra}"]))
    vistos, cands = set(), []
    for q in consultas:
        for t in sp.buscar(q):
            if t["id"] in vistos:
                continue
            vistos.add(t["id"])
            c = clasificar(obra, interprete, t)
            if c:
                cands.append((c, t))
        if any(c[0] == OK for c, _ in cands):      # ya hay coincidencia exacta: no gastar mas consultas
            break
        if pausa:
            time.sleep(pausa)
    # con una coincidencia exacta sobran las que solo comparten parte del titulo ('Mala' / 'Mala Mujer')
    if any(c[0] == OK for c, _ in cands):
        cands = [(c, t) for c, t in cands
                 if c[0] == OK or sim_titulo(obra, t["name"], principal) >= UMBRAL_CASI]
    por_isrc = OrderedDict()
    for (estado, puntaje, nota), t in cands:
        isrc = sp.isrc(t)
        if not isrc:
            continue
        orden = (0 if estado == OK else 1, -puntaje)
        g = por_isrc.setdefault(isrc, {"n": 0, "mejor": None})
        g["n"] += 1
        if g["mejor"] is None or orden < g["mejor"][0]:
            g["mejor"] = (orden, estado, nota, t)
    if not por_isrc:
        return [[codigo, obra, interprete, "", "", "", "", "", NO,
                 "Sin grabaciones de ese artista con ese título en Spotify"]]
    filas = []
    for isrc, g in sorted(por_isrc.items(), key=lambda kv: kv[1]["mejor"][0]):
        _, estado, nota, t = g["mejor"]
        if sim_artista(principal, [a["name"] for a in t["artists"]]) == 0:
            continue        # Deezer completa los artistas al pedir la pista: si el nuestro no esta, se descarta
        if g["n"] > 1:
            nota = "; ".join(x for x in (nota, f"{g['n']} lanzamientos con este ISRC") if x)
        filas.append([codigo, obra, interprete, isrc, t["name"], ", ".join(a["name"] for a in t["artists"]),
                      _dur(t.get("duration_ms")), (t.get("external_urls") or {}).get("spotify", ""), estado, nota])
    return filas or [[codigo, obra, interprete, "", "", "", "", "", NO,
                      "Sin grabaciones de ese artista con ese título en Spotify"]]


def buscar_isrc(obras, sp, progreso=None, filas=None, desde=0, guardar=None):
    """
    Busca obra por obra. 'filas' y 'desde' permiten retomar una busqueda interrumpida;
    'guardar(filas, hechas)' se llama tras cada obra para no perder el avance si Spotify corta.
    """
    filas = filas if filas is not None else []
    for i, (cod, tit, art) in enumerate(obras, 1):
        if i <= desde:
            continue
        if progreso:
            progreso(i, len(obras), tit)
        una = getattr(sp, "buscar_obra", None)      # Fuentes (Spotify + Deezer) o un cliente simple
        filas += una(cod, tit, art) if una else buscar_obra(sp, cod, tit, art)     # si falla, no queda a medias
        if guardar:
            guardar(filas, i)
    return filas


def por_rebuscar(filas):
    """
    Indices de las obras 'No encontrada' que vale la pena consultar otra vez: primero las que no llegaron
    a consultarse en Spotify porque estaba en pausa; si no hay ninguna, todas las no encontradas con interprete.
    """
    sin = [i for i, f in enumerate(filas) if f[8] == NO and f[2]]
    pausa = [i for i in sin if "Spotify estaba en pausa" in (f := filas[i])[9]]
    return pausa or sin


def reemplazar_fila(filas, i, nuevas, revision):
    """
    Cambia la fila i (una obra no encontrada) por las filas de la nueva busqueda y corre los indices de la
    revision, para que lo ya decidido siga apuntando a las mismas grabaciones.
    """
    corr = len(nuevas) - 1
    filas[i:i + 1] = nuevas
    mover = lambda k: k + corr if k > i else k
    revision["decision"] = {str(mover(int(k))): v for k, v in (revision.get("decision") or {}).items() if int(k) != i}
    revision["quitar"] = [mover(int(k)) for k in (revision.get("quitar") or []) if int(k) != i]
    revision.setdefault("manuales", [])
    return corr


def resumen(filas):
    obras = OrderedDict()
    for f in filas:
        obras.setdefault((f[0], f[1], f[2]), set()).add(f[8])
    return {"obras": len(obras),
            "obras_ok": sum(1 for e in obras.values() if OK in e),
            "obras_revisar": sum(1 for e in obras.values() if OK not in e and REV in e),
            "obras_no": sum(1 for e in obras.values() if e == {NO}),
            "isrc": sum(1 for f in filas if f[3]),
            "filas_revisar": sum(1 for f in filas if f[8] == REV)}


# ------------------------------------------------------------------ Excel
def generar_excel(filas):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    ws = wb.active
    ws.title = "Obra - ISRC"
    ws.append(COLUMNAS)
    color = {OK: "E2F0D9", REV: "FFF2CC", NO: "F8CBAD"}
    for f in filas:
        ws.append(f)
        r = ws.max_row
        if f[7]:
            ws.cell(r, 8).hyperlink = f[7]
        ws.cell(r, 9).fill = PatternFill("solid", fgColor=color[f[8]])
    for fila in ws.iter_rows():
        for c in fila:
            c.font = Font(name="Arial", size=10, bold=c.row == 1, color="FFFFFF" if c.row == 1 else "000000")
            c.alignment = Alignment(vertical="top", wrap_text=c.column == 10)
    for c in ws[1]:
        c.fill = PatternFill("solid", fgColor="1F3864")
    for i, w in enumerate([12, 36, 22, 16, 36, 42, 9, 56, 15, 55], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ------------------------------------------------------------------ linea de comandos
def main(argv):
    if len(argv) < 2:
        print(__doc__)
        return 2
    entrada = argv[1]
    salida = argv[2] if len(argv) > 2 else os.path.splitext(entrada)[0] + " - ISRC.xlsx"
    cid, sec = leer_credenciales()
    if not cid:
        print("Faltan SPOTIFY_CLIENT_ID y SPOTIFY_CLIENT_SECRET (archivo .env o variables de entorno).")
        return 1
    with open(entrada, "rb") as fh:
        obras = obras_de_filas(leer_archivo(entrada, fh.read()))
    try:
        filas = buscar_isrc(obras, Spotify(cid, sec),
                            lambda i, n, t: print(f"[{i}/{n}] {t}", flush=True))
    except ErrorSpotify as e:
        print("Error:", e)
        return 1
    with open(salida, "wb") as fh:
        fh.write(generar_excel(filas))
    r = resumen(filas)
    print(f"\nListo: {salida}\n  {r['obras_ok']} obras asociadas, {r['obras_revisar']} por confirmar, "
          f"{r['obras_no']} no encontradas ({r['isrc']} ISRC)")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
