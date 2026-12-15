# -*- coding: utf-8 -*-
"""
BO SWI Generador - aplicacion local.
Abre una pagina en el navegador donde arrastras tu Excel y obtienes el SWI en Access, TXT y CSV.
Todo corre en tu computador (127.0.0.1); ningun archivo sale a internet.
La unica excepcion es "Buscar ISRC": envia a Spotify el artista y el titulo de cada obra.
"""
import io
import json
import os
import re
import socket
import sys
import threading
import time
import traceback
import uuid
import webbrowser
import zipfile
from collections import OrderedDict
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import quote, unquote

from swi import __version__
from swi.procesador import procesar, procesar_filas, fmt_pct, suma_share
from swi.escritores import generar_csv, generar_txt, generar_mdb, generar_csv_isrc, generar_mdb_isrc
from swi.plantilla import generar_plantilla
from swi import isrc
from swi.procesador import leer_archivo
from swi.tablas import TERRITORIO_FIJO
from swi.tablas import SOCIEDADES, PAISES, GRUPOS, ROLES, WRI_UNK, FIELDS

BASE = os.path.dirname(os.path.abspath(__file__))
WEB = os.path.join(BASE, "web")
SALIDA = os.path.join(BASE, "salida")
CONFIG = os.path.join(BASE, "config.json")
DATOS = os.path.join(BASE, "datos.json")   # autores, editoriales y lote del formulario
PLANTILLA_OFICIAL = os.path.join(BASE, "plantillas", "SWI_oficial.mdb")
PLANTILLA_ISRC = os.path.join(BASE, "plantillas", "ISRC_oficial.mdb")
PUERTO = 8765
MAX_SUBIDA = 30 * 1024 * 1024
NOMBRE_REPORTE = "_REVISION (no subir a BO).log"

TRABAJOS = {}


def leer_config():
    try:
        with open(CONFIG, encoding="utf-8") as fh:
            cfg = json.load(fh)
        cfg["territorio"] = TERRITORIO_FIJO     # siempre Colombia, aunque el archivo guardado diga otra cosa
        return cfg
    except Exception:
        return {"nombre": "", "cae": "", "pr_soc": "", "mr_soc": "", "territorio": "CO", "completar_100": True}


def guardar_config(cfg):
    limpio = {k: str(cfg.get(k, "") or "").strip() for k in ("nombre", "cae", "pr_soc", "mr_soc", "territorio")}
    limpio["territorio"] = TERRITORIO_FIJO       # siempre Colombia
    limpio["completar_100"] = bool(cfg.get("completar_100", True))
    with open(CONFIG, "w", encoding="utf-8") as fh:
        json.dump(limpio, fh, ensure_ascii=False, indent=2)
    return limpio


DATOS_VACIOS = {"autores": [], "editoriales": [], "reparto": [], "lote": [], "interprete": ""}


def leer_datos():
    try:
        with open(DATOS, encoding="utf-8") as fh:
            d = json.load(fh)
        return {k: d.get(k, v) for k, v in DATOS_VACIOS.items()}
    except Exception:
        return dict(DATOS_VACIOS)


def guardar_datos(d):
    if not isinstance(d, dict):
        raise ValueError("Datos no válidos")
    limpio = {}
    for k, v in DATOS_VACIOS.items():
        x = d.get(k, v)
        limpio[k] = x if isinstance(x, type(v)) else v
    tmp = DATOS + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(limpio, fh, ensure_ascii=False, indent=1)
    os.replace(tmp, DATOS)      # nunca deja el archivo a medias
    return limpio


def nombre_base(nombre):
    base = os.path.splitext(os.path.basename(nombre))[0]
    base = re.sub(r"\s*\((comas|punto y coma)\)\s*$", "", base, flags=re.I)
    base = re.sub(r'[<>:"/\\|?*]+', " ", base).strip() or "SWI"
    return base[:80]


def resumen_obras(registros, errores):
    filas_con_error = {e["fila"] for e in errores if e["fila"]}
    obras = OrderedDict()
    for r in registros:
        o = obras.setdefault(r["SONG_CODE"], {"codigo": r["SONG_CODE"], "titulo": r["SONG_TITLE"],
                                              "interprete": r["PERFORMER_NAME"], "autores": [],
                                              "total": "0", "error": False, "agregado": False})
        nombre = (r["WRITER_LAST_NAME"] + (", " + r["WRITER_FIRST_NAME"] if r["WRITER_FIRST_NAME"] else ""))
        o["autores"].append({"nombre": nombre, "pct": fmt_pct(r["COPYRIGHT_SHARE"]),
                             "editor": r["ORI_PUBLISHER_NAME"], "nuevo": bool(r.get("_nuevo"))})
        o.setdefault("_rs", []).append(r)
        if r.get("_nuevo"):
            o["agregado"] = True
        if r["_fila"] in filas_con_error and not r.get("_nuevo"):
            o["error"] = True
    for o in obras.values():
        o["total"] = fmt_pct(suma_share(o.pop("_rs")))
    return list(obras.values())


def procesar_subida(nombre, contenido, opciones):
    cfg = leer_config()
    completar = opciones.get("completar_100", cfg.get("completar_100", True))
    return entregar(nombre, procesar(nombre, contenido, cfg=cfg, completar_100=completar))


def procesar_formulario(pedido):
    """Obras escritas en el formulario: llegan como lista de {CAMPO: valor} y siguen el mismo proceso."""
    cfg = leer_config()
    filas = pedido.get("filas")
    if not isinstance(filas, list) or not filas:
        raise ValueError("No hay obras en el lote")
    tabla = [list(FIELDS)] + [[str((f or {}).get(c, "") or "") for c in FIELDS] for f in filas]
    completar = bool(pedido.get("completar_100", cfg.get("completar_100", True)))
    nombre = str(pedido.get("nombre") or "").strip() or "SWI"
    return entregar(nombre, procesar_filas(tabla, cfg=cfg, completar_100=completar))


def entregar(nombre, res):
    obra_de = {r["_fila"]: r["SONG_CODE"] for r in res.registros}
    for lista in (res.errores, res.avisos, res.correcciones):
        for x in lista:
            x["obra"] = obra_de.get(x["fila"], "")
    obras = resumen_obras(res.registros, res.errores)
    salida = {
        "ok": not res.errores,
        "archivo": nombre,
        "filas": len(res.registros),
        "obras": obras,
        "errores": res.errores,
        "avisos": res.avisos,
        "correcciones": res.correcciones,
    }
    if res.errores:
        return salida

    base = nombre_base(nombre)
    archivos = OrderedDict()
    mdb_error = None
    try:        # el Access va primero: es el unico formato que BO esta recibiendo
        plantilla = PLANTILLA_OFICIAL if os.path.exists(PLANTILLA_OFICIAL) else None
        archivos[base + ".mdb"] = generar_mdb(res.registros, plantilla)
    except Exception as e:
        mdb_error = str(e)
    archivos[base + ".csv"] = generar_csv(res.registros)
    archivos[base + ".txt"] = generar_txt(res.registros)
    reporte = ["BO SWI Generador " + __version__, f"Archivo: {nombre}", f"Fecha: {datetime.now():%Y-%m-%d %H:%M}",
               f"Obras: {len(obras)}  Filas: {len(res.registros)}", "", "CORRECCIONES AUTOMÁTICAS:"]
    reporte += [f"  Fila {c['fila']} {c['campo'] or ''}: {c['msg']}" for c in res.correcciones] or ["  (ninguna)"]
    reporte += ["", "AVISOS:"]
    reporte += [f"  Fila {a['fila']} {a['campo'] or ''}: {a['msg']}" for a in res.avisos] or ["  (ninguno)"]
    # el reporte se guarda aparte y con un nombre que no se confunda con el TXT del SWI
    reporte_bytes = "\r\n".join(reporte).encode("utf-8-sig")

    carpeta = os.path.join(SALIDA, f"{datetime.now():%Y-%m-%d_%H%M%S} {base}")
    os.makedirs(carpeta, exist_ok=True)
    for n, datos in archivos.items():
        with open(os.path.join(carpeta, n), "wb") as fh:
            fh.write(datos)
    with open(os.path.join(carpeta, NOMBRE_REPORTE), "wb") as fh:
        fh.write(reporte_bytes)
    job = uuid.uuid4().hex[:12]
    TRABAJOS[job] = {"carpeta": carpeta, "archivos": archivos, "base": base}
    salida.update({
        "job": job,
        "carpeta": carpeta,
        "descargas": [{"nombre": n, "tam": len(d)} for n, d in archivos.items()],
        "mdb_error": mdb_error,
        "plantilla_oficial": os.path.exists(PLANTILLA_OFICIAL),
    })
    return salida


# ---------------------------------------------------------------- busqueda de ISRC
BUSQUEDAS = {}      # job -> estado; el navegador lo consulta mientras Spotify responde
ARCHIVO_BUSQUEDA = "busqueda.json"      # la busqueda y su revision, para poder continuarla otro dia
REVISION_VACIA = {"decision": {}, "quitar": [], "manuales": []}


def guardar_busqueda(t):
    """Deja en la carpeta de la busqueda todo lo necesario para retomarla sin volver a consultar Spotify."""
    datos = {"nombre": t["nombre"], "fecha": t["fecha"], "base": t["base"], "filas": t["filas"],
             "obras": t.get("obras"), "hechas": t.get("hechas"), "pausa": t.get("pausa", ""),
             "autores": [[c, ti, a] for (c, ti), a in t["autores"].items()],
             "revision": t.get("revision") or dict(REVISION_VACIA), "generado": t.get("generado", "")}
    tmp = os.path.join(t["carpeta"], ARCHIVO_BUSQUEDA + ".tmp")
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(datos, fh, ensure_ascii=False)
    os.replace(tmp, os.path.join(t["carpeta"], ARCHIVO_BUSQUEDA))


def _leer_busqueda(carpeta):
    with open(os.path.join(carpeta, ARCHIVO_BUSQUEDA), encoding="utf-8") as fh:
        return json.load(fh)


def _pendientes(filas, revision):
    decididas = set(str(k) for k in (revision.get("decision") or {}))
    return sum(1 for i, f in enumerate(filas) if f[8] == isrc.REV and str(i) not in decididas)


def historial_isrc():
    """Busquedas guardadas, la mas reciente primero."""
    lista = []
    for nombre in sorted(os.listdir(SALIDA), reverse=True) if os.path.isdir(SALIDA) else []:
        carpeta = os.path.join(SALIDA, nombre)
        if not os.path.exists(os.path.join(carpeta, ARCHIVO_BUSQUEDA)):
            continue
        try:
            d = _leer_busqueda(carpeta)
            total = len(d.get("obras") or [])
            falta = total and (d.get("hechas") or 0) < total
            lista.append({"id": nombre, "nombre": d["nombre"], "fecha": d["fecha"], "resumen": isrc.resumen(d["filas"]),
                          "incompleta": bool(falta), "hechas": d.get("hechas") or 0, "total": total,
                          "rebuscables": 0 if falta else len(isrc.por_rebuscar(d["filas"])),
                          "pausa": d.get("pausa", "") if falta else "",
                          "pendientes": _pendientes(d["filas"], d.get("revision") or {}),
                          "manuales": len((d.get("revision") or {}).get("manuales") or []),
                          "generado": d.get("generado", "")})
        except Exception:
            continue        # una carpeta danada no debe tumbar la lista
    return lista


def abrir_busqueda(pedido):
    """Carga una busqueda guardada y devuelve lo mismo que entrega una busqueda recien hecha."""
    nombre = os.path.basename(str(pedido.get("id") or ""))      # solo carpetas directas de salida/
    carpeta = os.path.join(SALIDA, nombre)
    if not nombre or not os.path.exists(os.path.join(carpeta, ARCHIVO_BUSQUEDA)):
        raise ValueError("Esa búsqueda ya no está en la carpeta de salida")
    d = _leer_busqueda(carpeta)
    if d.get("obras") and (d.get("hechas") or 0) < len(d["obras"]):
        raise ValueError("Esa búsqueda no terminó. Usa «Reanudar la búsqueda» para completarla.")
    archivos = OrderedDict()
    for n in sorted(os.listdir(carpeta)):
        if n.lower().endswith((".xlsx", ".mdb", ".csv")):
            with open(os.path.join(carpeta, n), "rb") as fh:
                archivos[n] = fh.read()
    job = uuid.uuid4().hex[:12]
    TRABAJOS[job] = {"carpeta": carpeta, "archivos": archivos, "base": d["base"], "nombre": d["nombre"],
                     "fecha": d["fecha"], "filas": d["filas"], "autores": {(c, ti): a for c, ti, a in d["autores"]},
                     "revision": d.get("revision") or dict(REVISION_VACIA), "generado": d.get("generado", "")}
    return {"job": job, "nombre": d["nombre"], "fecha": d["fecha"], "archivo": d["base"] + ".xlsx",
            "filas": d["filas"], "resumen": isrc.resumen(d["filas"]), "revision": TRABAJOS[job]["revision"],
            "generado": [n for n in archivos if " - ISRC BO." in n]}


def guardar_revision(pedido):
    t = TRABAJOS.get(str(pedido.get("job") or ""))
    if not t or "filas" not in t:
        raise ValueError("Esa búsqueda ya no existe; ábrela de nuevo desde la lista")
    r = pedido.get("revision") or {}
    t["revision"] = {"decision": {str(k): bool(v) for k, v in (r.get("decision") or {}).items()},
                     "quitar": [int(i) for i in (r.get("quitar") or [])],
                     "manuales": [m for m in (r.get("manuales") or []) if isinstance(m, dict)]}
    guardar_busqueda(t)
    return {"ok": True}


def _fuentes():
    """Spotify (si hay credenciales) con Deezer de respaldo. Sin credenciales se busca solo en Deezer."""
    cid, secreto = isrc.leer_credenciales()
    return isrc.Fuentes(isrc.Spotify(cid, secreto) if cid else None, isrc.Deezer())


def _lanzar_busqueda(t):
    """Corre (o retoma) la busqueda de t en un hilo. El avance se guarda en disco tras cada obra."""
    fuentes = _fuentes()
    obras = [tuple(o) for o in t["obras"]]
    job = uuid.uuid4().hex[:12]
    estado = BUSQUEDAS[job] = {"listo": False, "error": None, "hecho": t["hechas"], "total": len(obras), "obra": ""}

    def avance(i, n, titulo):
        estado.update(hecho=i - 1, obra=titulo)

    def guardar(filas, hechas):
        t.update(filas=filas, hechas=hechas)
        if hechas % 5 == 0 or hechas == len(obras):
            guardar_busqueda(t)

    def trabajar():
        try:
            t["pausa"] = ""
            filas = isrc.buscar_isrc(obras, fuentes, avance, t["filas"], t["hechas"], guardar)
            if fuentes.pausa:           # Spotify corto a mitad de camino y el lote siguio con Deezer
                t["pausa"] = f"{datetime.fromtimestamp(time.time() + fuentes.pausa.segundos):%Y-%m-%d %H:%M}"
            base = t["base"]
            archivos = OrderedDict([(base + ".xlsx", isrc.generar_excel(filas))])
            for n, datos in archivos.items():
                with open(os.path.join(t["carpeta"], n), "wb") as fh:
                    fh.write(datos)
            t.update(archivos=archivos, filas=filas, hechas=len(obras))
            guardar_busqueda(t)
            TRABAJOS[job] = t
            estado.update(hecho=len(obras), listo=True, carpeta=t["carpeta"], archivo=base + ".xlsx", nombre=t["nombre"],
                          fecha=t["fecha"], columnas=isrc.COLUMNAS, filas=filas, resumen=isrc.resumen(filas),
                          revision=t["revision"],
                          aviso=(str(fuentes.pausa) + " Las obras que faltaban se buscaron solo en Deezer.") if fuentes.pausa else "")
        except isrc.ErrorSpotify as e:
            quedo = f" Quedó en la obra {t['hechas']} de {len(obras)} y el avance está guardado: "
            if isinstance(e, isrc.EsperaSpotify):
                hasta = datetime.fromtimestamp(time.time() + e.segundos)
                t["pausa"] = f"{hasta:%Y-%m-%d %H:%M}"
                quedo += f"reanúdala después de las {hasta:%H:%M} desde «Continuar una búsqueda ya hecha»."
            else:
                quedo += "reanúdala desde «Continuar una búsqueda ya hecha»."
            guardar_busqueda(t)
            estado.update(listo=True, error=str(e) + quedo)
        except Exception as e:
            traceback.print_exc()
            guardar_busqueda(t)
            estado.update(listo=True, error="Falló la búsqueda: " + str(e) + ". El avance quedó guardado.")

    threading.Thread(target=trabajar, daemon=True).start()
    return {"job": job, "total": len(obras), "hecho": t["hechas"]}


def iniciar_isrc(nombre, contenido):
    tabla = leer_archivo(nombre, contenido)
    obras = isrc.obras_de_filas(tabla)
    if not obras:
        raise ValueError("El archivo no tiene obras")
    base = nombre_base(nombre) + " - ISRC"
    carpeta = os.path.join(SALIDA, f"{datetime.now():%Y-%m-%d_%H%M%S} {base}")
    os.makedirs(carpeta, exist_ok=True)
    t = {"carpeta": carpeta, "archivos": OrderedDict(), "base": base, "nombre": nombre,
         "fecha": f"{datetime.now():%Y-%m-%d %H:%M}", "filas": [], "autores": isrc.autores_de_filas(tabla),
         "obras": [list(o) for o in obras], "hechas": 0, "pausa": "",
         "revision": dict(REVISION_VACIA), "generado": ""}
    guardar_busqueda(t)             # desde el primer momento: si algo corta, se puede retomar
    return _lanzar_busqueda(t)


def reanudar_busqueda(pedido):
    """Continua una busqueda que Spotify o un cierre del programa dejaron a medias."""
    nombre = os.path.basename(str(pedido.get("id") or ""))
    carpeta = os.path.join(SALIDA, nombre)
    if not nombre or not os.path.exists(os.path.join(carpeta, ARCHIVO_BUSQUEDA)):
        raise ValueError("Esa búsqueda ya no está en la carpeta de salida")
    d = _leer_busqueda(carpeta)
    if not d.get("obras"):
        raise ValueError("Esa búsqueda no se puede reanudar; vuelve a subir el archivo")
    t = {"carpeta": carpeta, "archivos": OrderedDict(), "base": d["base"], "nombre": d["nombre"], "fecha": d["fecha"],
         "filas": d["filas"], "autores": {(c, ti): a for c, ti, a in d["autores"]}, "obras": d["obras"],
         "hechas": d.get("hechas") or 0, "pausa": "", "revision": d.get("revision") or dict(REVISION_VACIA),
         "generado": d.get("generado", "")}
    return _lanzar_busqueda(t)


def rebuscar_no_encontradas(pedido):
    """
    Vuelve a consultar las obras que quedaron 'No encontrada' (sobre todo las que Spotify no dejo consultar),
    conservando lo ya revisado. Si Spotify sigue en pausa se detiene de inmediato y no cambia nada.
    """
    t = TRABAJOS.get(str(pedido.get("job") or ""))
    nombre = os.path.basename(t["carpeta"]) if t else os.path.basename(str(pedido.get("id") or ""))
    carpeta = os.path.join(SALIDA, nombre)
    if not nombre or not os.path.exists(os.path.join(carpeta, ARCHIVO_BUSQUEDA)):
        raise ValueError("Esa búsqueda ya no está en la carpeta de salida")
    d = _leer_busqueda(carpeta)
    if d.get("obras") and (d.get("hechas") or 0) < len(d["obras"]):
        raise ValueError("Esa búsqueda no terminó. Usa «Reanudar la búsqueda» primero.")
    t = {"carpeta": carpeta, "archivos": OrderedDict(), "base": d["base"], "nombre": d["nombre"], "fecha": d["fecha"],
         "filas": d["filas"], "autores": {(c, ti): a for c, ti, a in d["autores"]}, "obras": d.get("obras"),
         "hechas": d.get("hechas"), "pausa": d.get("pausa", ""), "revision": d.get("revision") or dict(REVISION_VACIA),
         "generado": d.get("generado", "")}
    total = len(isrc.por_rebuscar(t["filas"]))
    if not total:
        raise ValueError("No hay obras para volver a buscar")
    fuentes = _fuentes()
    job = uuid.uuid4().hex[:12]
    estado = BUSQUEDAS[job] = {"listo": False, "error": None, "hecho": 0, "total": total, "obra": ""}

    def trabajar():
        hechas = nuevas = 0
        try:
            vistos = set()                      # cada obra se consulta una sola vez por pasada
            while True:
                pend = [i for i in isrc.por_rebuscar(t["filas"]) if (t["filas"][i][0], t["filas"][i][1]) not in vistos]
                if not pend or hechas >= total:
                    break
                i = pend[0]
                f = t["filas"][i]
                vistos.add((f[0], f[1]))
                estado.update(hecho=hechas, obra=f[1])
                filas = fuentes.buscar_obra(f[0], f[1], f[2])
                if fuentes.pausa:               # Spotify sigue bloqueado: seguir solo repetiria lo de Deezer
                    hasta = datetime.fromtimestamp(time.time() + fuentes.pausa.segundos)
                    t["pausa"] = f"{hasta:%Y-%m-%d %H:%M}"
                    guardar_busqueda(t)
                    estado.update(listo=True, error=f"{fuentes.pausa} Vuelve a intentarlo después de las {hasta:%H:%M}"
                                  f" del {hasta:%d/%m}. Consulté {hechas} obras y encontré {nuevas}; lo demás quedó igual.")
                    return
                if filas[0][8] != isrc.NO:
                    nuevas += 1
                isrc.reemplazar_fila(t["filas"], i, filas, t["revision"])
                hechas += 1
                if hechas % 5 == 0:
                    guardar_busqueda(t)
            t["pausa"] = ""
            base = t["base"]
            t["archivos"][base + ".xlsx"] = isrc.generar_excel(t["filas"])
            with open(os.path.join(carpeta, base + ".xlsx"), "wb") as fh:
                fh.write(t["archivos"][base + ".xlsx"])
            guardar_busqueda(t)
            TRABAJOS[job] = t
            estado.update(hecho=total, listo=True, carpeta=carpeta, archivo=base + ".xlsx", nombre=t["nombre"],
                          fecha=t["fecha"], columnas=isrc.COLUMNAS, filas=t["filas"], resumen=isrc.resumen(t["filas"]),
                          revision=t["revision"],
                          aviso_ok=f"Volví a buscar {hechas} obras y encontré grabaciones para {nuevas}. "
                                   "Lo que ya habías revisado se conservó.")
        except isrc.ErrorSpotify as e:
            guardar_busqueda(t)
            estado.update(listo=True, error=f"{e} Consulté {hechas} obras antes del corte; ese avance quedó guardado.")
        except Exception as e:
            traceback.print_exc()
            guardar_busqueda(t)
            estado.update(listo=True, error="Falló la búsqueda: " + str(e) + ". El avance quedó guardado.")

    threading.Thread(target=trabajar, daemon=True).start()
    return {"job": job, "total": total, "hecho": 0}


def generar_isrc_bo(pedido):
    """Access (.mdb) con la tabla ISRC de BO para las filas que el usuario marco."""
    t = TRABAJOS.get(str(pedido.get("job") or ""))
    if not t or "filas" not in t:
        raise ValueError("Esa búsqueda ya no existe; vuelve a subir el archivo")
    indices = pedido.get("filas")
    if indices is not None and not isinstance(indices, list):
        raise ValueError("Selección no válida")
    manuales = isrc.filas_manuales(pedido.get("manuales"))       # ValueError si algun ISRC esta mal escrito
    todas = t["filas"] + manuales
    if indices is not None:
        indices = [i for i in indices if isinstance(i, int)] + list(range(len(t["filas"]), len(todas)))
    registros, avisos = isrc.registros_bo(todas, t["autores"], indices)
    if not registros:
        raise ValueError("No hay ISRC marcados para cargar")
    base = t["base"].replace(" - ISRC", "") + " - ISRC BO"
    nuevos, mdb_error = OrderedDict(), None
    try:
        nuevos[base + ".mdb"] = generar_mdb_isrc(registros, PLANTILLA_ISRC if os.path.exists(PLANTILLA_ISRC) else None)
    except Exception as e:
        mdb_error = str(e)
    nuevos[base + ".csv"] = generar_csv_isrc(registros)
    for n, datos in nuevos.items():
        with open(os.path.join(t["carpeta"], n), "wb") as fh:
            fh.write(datos)
    t["archivos"].update(nuevos)
    if not mdb_error:
        t["generado"] = f"{datetime.now():%Y-%m-%d %H:%M}"
    if "nombre" in t:
        guardar_busqueda(t)
    return {"registros": len(registros), "obras": len({r["Songcode"] or r["SongTitle"] for r in registros}), "avisos": avisos, "mdb_error": mdb_error,
            "plantilla_oficial": os.path.exists(PLANTILLA_ISRC),
            "descargas": [{"nombre": n, "tam": len(d)} for n, d in nuevos.items()]}


class Handler(BaseHTTPRequestHandler):
    server_version = "BOSWI/" + __version__

    def log_message(self, fmt, *args):
        pass

    def _json(self, datos, codigo=200):
        cuerpo = json.dumps(datos, ensure_ascii=False, default=str).encode("utf-8")
        self.send_response(codigo)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(cuerpo)))
        self.end_headers()
        self.wfile.write(cuerpo)

    def _archivo(self, datos, nombre, tipo="application/octet-stream"):
        self.send_response(200)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(datos)))
        self.send_header("Content-Disposition",
                         "attachment; filename*=UTF-8''" + quote(nombre))
        self.end_headers()
        self.wfile.write(datos)

    def _leer_cuerpo(self):
        n = int(self.headers.get("Content-Length") or 0)
        if n > MAX_SUBIDA:
            raise ValueError("El archivo es demasiado grande")
        return self.rfile.read(n)

    def _mismo_origen(self):
        origen = self.headers.get("Origin")
        return origen is None or origen.startswith(("http://127.0.0.1:", "http://localhost:"))

    def do_GET(self):
        try:
            ruta = unquote(self.path.split("?")[0])
            if ruta in ("/", "/index.html"):
                with open(os.path.join(WEB, "index.html"), "rb") as fh:
                    datos = fh.read()
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(datos)))
                self.end_headers()
                self.wfile.write(datos)
            elif ruta == "/api/config":
                cfg = leer_config()
                cfg["version"] = __version__
                cfg["plantilla_oficial"] = os.path.exists(PLANTILLA_OFICIAL)
                self._json(cfg)
            elif ruta == "/api/datos":
                self._json(leer_datos())
            elif ruta == "/api/isrc/historial":
                self._json(historial_isrc())
            elif ruta == "/api/isrc/config":
                self._json({"configurado": bool(isrc.leer_credenciales()[0])})
            elif ruta.startswith("/api/isrc/estado/"):
                e = BUSQUEDAS.get(ruta.rsplit("/", 1)[-1])
                self._json(e or {"error": "Esa búsqueda ya no existe; vuelve a subir el archivo", "listo": True},
                           200 if e else 404)
            elif ruta == "/api/tablas":
                self._json({
                    "sociedades": [{"codigo": c, "nombre": n, "pais": p} for c, (n, p) in SOCIEDADES.items()],
                    "territorios": [{"codigo": c, "nombre": n, "tipo": "País"} for c, n in PAISES.items()]
                                   + [{"codigo": c, "nombre": n, "tipo": "Grupo"} for c, n in GRUPOS.items()],
                    "roles": [{"codigo": c, "nombre": n} for c, n in ROLES.items()],
                })
            elif ruta == "/api/plantilla":
                self._archivo(generar_plantilla(leer_config()), "Plantilla SWI.xlsx",
                              "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            elif ruta.startswith("/api/descargar/"):
                _, _, _, job, nombre = ruta.split("/", 4)
                t = TRABAJOS.get(job)
                if not t:
                    return self._json({"error": "Ese resultado ya no existe; vuelve a procesar el archivo"}, 404)
                if nombre == "todo.zip":
                    buf = io.BytesIO()
                    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
                        for n, d in t["archivos"].items():
                            z.writestr(n, d)
                    return self._archivo(buf.getvalue(), t["base"] + ".zip", "application/zip")
                if nombre not in t["archivos"]:
                    return self._json({"error": "Archivo no encontrado"}, 404)
                self._archivo(t["archivos"][nombre], nombre)
            else:
                self._json({"error": "No encontrado"}, 404)
        except Exception as e:
            traceback.print_exc()
            self._json({"error": str(e)}, 500)

    def do_POST(self):
        if not self._mismo_origen():
            return self._json({"error": "Origen no permitido"}, 403)
        try:
            ruta = self.path.split("?")[0]
            if ruta == "/api/procesar":
                nombre = unquote(self.headers.get("X-Filename") or "archivo.xlsx")
                opciones = json.loads(unquote(self.headers.get("X-Opciones") or "{}"))
                self._json(procesar_subida(nombre, self._leer_cuerpo(), opciones))
            elif ruta == "/api/isrc":
                nombre = unquote(self.headers.get("X-Filename") or "archivo.csv")
                try:
                    self._json(iniciar_isrc(nombre, self._leer_cuerpo()))
                except ValueError as e:
                    self._json({"error": str(e)}, 400)
            elif ruta in ("/api/isrc/abrir", "/api/isrc/revision", "/api/isrc/reanudar", "/api/isrc/rebuscar"):
                try:
                    f = {"abrir": abrir_busqueda, "revision": guardar_revision,
                         "reanudar": reanudar_busqueda, "rebuscar": rebuscar_no_encontradas}[ruta.rsplit("/", 1)[-1]]
                    self._json(f(json.loads(self._leer_cuerpo() or b"{}")))
                except ValueError as e:
                    self._json({"error": str(e)}, 400)
            elif ruta == "/api/isrc/bo":
                try:
                    self._json(generar_isrc_bo(json.loads(self._leer_cuerpo() or b"{}")))
                except ValueError as e:
                    self._json({"error": str(e)}, 400)
            elif ruta == "/api/config":
                self._json(guardar_config(json.loads(self._leer_cuerpo() or b"{}")))
            elif ruta == "/api/datos":
                self._json(guardar_datos(json.loads(self._leer_cuerpo() or b"{}")))
            elif ruta == "/api/generar":
                self._json(procesar_formulario(json.loads(self._leer_cuerpo() or b"{}")))
            elif ruta.startswith("/api/abrir/"):
                t = TRABAJOS.get(ruta.rsplit("/", 1)[-1])
                if t:
                    os.startfile(t["carpeta"])
                self._json({"ok": bool(t)})
            else:
                self._json({"error": "No encontrado"}, 404)
        except Exception as e:
            traceback.print_exc()
            self._json({"error": str(e)}, 500)


def puerto_libre(preferido):
    for p in [preferido] + list(range(preferido + 1, preferido + 20)):
        with socket.socket() as s:
            try:
                s.bind(("127.0.0.1", p))
                return p
            except OSError:
                continue
    return 0


def main():
    os.makedirs(SALIDA, exist_ok=True)
    puerto = puerto_libre(PUERTO)
    srv = ThreadingHTTPServer(("127.0.0.1", puerto), Handler)
    url = f"http://127.0.0.1:{srv.server_port}/"
    print("=" * 56)
    print(f"  BO SWI Generador {__version__}")
    print(f"  Abierto en: {url}")
    print("  No cierres esta ventana mientras uses el programa.")
    print("=" * 56)
    if "--no-browser" not in sys.argv:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
