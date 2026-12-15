# -*- coding: utf-8 -*-
import io
import os
import sys
import time
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from swi import isrc
from swi.tablas import FIELDS


def pista(id_, nombre, artistas, codigo, ms=200000):
    return {"id": id_, "name": nombre, "artists": [{"name": a} for a in artistas],
            "external_ids": {"isrc": codigo}, "duration_ms": ms,
            "external_urls": {"spotify": "https://open.spotify.com/track/" + id_}}


class SpotifyFalso:
    """Devuelve siempre el mismo catalogo; la seleccion la hace swi.isrc."""
    isrc = isrc.Spotify.isrc

    def __init__(self, catalogo):
        self.catalogo, self.consultas = catalogo, []

    def buscar(self, q):
        self.consultas.append(q)
        return list(self.catalogo)


CATALOGO = [
    pista("a1", "Mala", ["Giblack"], "ESA012173678"),
    pista("a2", "Mala", ["Giblack"], "ESA012173678"),                 # mismo ISRC, otro lanzamiento
    pista("a3", "Mala - En Vivo", ["El Imperio", "Giblack"], "FR0000000001"),
    pista("a4", "Mala Mujer", ["Giblack", "Mc Car"], "ES75E2408679"),  # otra obra
    pista("a5", "Mala", ["Otro Artista"], "US0000000009"),             # otro artista
]


class TestCoincidencia(unittest.TestCase):
    def c(self, obra, interprete, nombre, artistas):
        return isrc.clasificar(obra, interprete, pista("x", nombre, artistas, "X"))

    def test_exacta_con_sufijos_de_version(self):
        self.assertEqual(self.c("Yo Soy", "Giblack", "Yo Soy - En Vivo", ["Giblack", "Wilfran Jr"])[0], isrc.OK)
        self.assertEqual(self.c("Se Acabo El Respeto (Feat. DJ Nicolas Jr & K7 Studio) [En Vivo]",
                                "Giblack Feat. DJ Nicolas Jr & K7 Studio",
                                "Se Acabó El Respeto - En Vivo", ["Giblack"])[0], isrc.OK)
        self.assertEqual(self.c("Ando Rulay", "Giblack", "Ando Rulay GiBlack - Version Emisora",
                                ["LOS DE LA X", "Giblack"])[0], isrc.OK)

    def test_titulo_parecido_queda_por_confirmar(self):
        self.assertEqual(self.c("Viva La Vida", "Giblack", "Vive La Vida", ["Giblack"])[0], isrc.REV)
        self.assertEqual(self.c("El Machuca", "Giblack - Jota L", "Soy Tu Hombre (El Machuca) - En Vivo",
                                ["El Imperio de Cartagena", "Giblack"])[0], isrc.REV)

    def test_artista_con_otro_nombre_queda_por_confirmar(self):
        r = self.c("La Cama Floja", "Giblack", "La Cama Floja", ["Jeivy Dance", "G Black"])
        self.assertEqual(r[0], isrc.REV)
        self.assertIn("artista", r[2])

    def test_descarta_otro_artista_y_otro_titulo(self):
        self.assertIsNone(self.c("El Esclavo", "Giblack", "El Esclavo", ["Mr Black El Presidente"]))
        self.assertIsNone(self.c("Amor Enfermizo", "Giblack", "Guayabo Enfermizo", ["Giblack"]))


class TestBusqueda(unittest.TestCase):
    def test_un_isrc_por_fila_y_distintos_se_conservan(self):
        filas = isrc.buscar_obra(SpotifyFalso(CATALOGO), "DF1", "Mala", "Giblack", pausa=0)
        codigos = [f[3] for f in filas]
        self.assertEqual(codigos, ["ESA012173678", "FR0000000001"])       # sin repetir, sin 'Mala Mujer'
        self.assertIn("2 lanzamientos", filas[0][9])
        self.assertTrue(all(f[8] == isrc.OK for f in filas))

    def test_no_encontrada(self):
        filas = isrc.buscar_obra(SpotifyFalso(CATALOGO), "DF2", "El Trofeo", "Giblack", pausa=0)
        self.assertEqual([(f[3], f[8]) for f in filas], [("", isrc.NO)])

    def test_sin_interprete_no_consulta(self):
        sp = SpotifyFalso(CATALOGO)
        filas = isrc.buscar_obra(sp, "DF3", "Mala", "", pausa=0)
        self.assertEqual(filas[0][8], isrc.NO)
        self.assertEqual(sp.consultas, [])

    def test_parecida_se_conserva_si_no_hay_exacta(self):
        cat = [pista("b1", "Vive La Vida", ["Giblack"], "COAF42391122")]
        filas = isrc.buscar_obra(SpotifyFalso(cat), "DF4", "Viva La Vida", "Giblack", pausa=0)
        self.assertEqual([(f[3], f[8]) for f in filas], [("COAF42391122", isrc.REV)])


class TestArchivo(unittest.TestCase):
    def test_swi_una_obra_por_codigo(self):
        cab = list(FIELDS)
        def fila(cod, tit, art, autor):
            d = dict(SONG_CODE=cod, SONG_TITLE=tit, PERFORMER_NAME=art, WRITER_LAST_NAME=autor)
            return [d.get(c, "") for c in cab]
        filas = [cab, fila("DF1", "El Lío", "", "WRITER UNKNOWN"), fila("DF1", "El Lío", "Giblack", "Alvarez"),
                 fila("DF2", "Mala", "Giblack", "Alvarez")]
        self.assertEqual(isrc.obras_de_filas(filas), [("DF1", "El Lío", "Giblack"), ("DF2", "Mala", "Giblack")])

    def test_archivo_simple_artista_obra(self):
        filas = [["Artista", "Obra"], ["Giblack", "Mala"], ["Giblack", "Mala"], ["Giblack", "F5"]]
        self.assertEqual(isrc.obras_de_filas(filas), [("", "Mala", "Giblack"), ("", "F5", "Giblack")])

    def test_sin_columnas(self):
        with self.assertRaises(ValueError):
            isrc.obras_de_filas([["a", "b"], ["1", "2"]])

    def test_excel_y_resumen(self):
        sp = SpotifyFalso(CATALOGO)
        filas = isrc.buscar_isrc([("DF1", "Mala", "Giblack"), ("DF2", "El Trofeo", "Giblack")], sp)
        r = isrc.resumen(filas)
        self.assertEqual((r["obras"], r["obras_ok"], r["obras_no"], r["isrc"]), (2, 1, 1, 2))
        import openpyxl
        ws = openpyxl.load_workbook(io.BytesIO(isrc.generar_excel(filas))).active
        self.assertEqual([c.value for c in ws[1]], isrc.COLUMNAS)
        self.assertEqual(ws.max_row, 4)


class TestReanudar(unittest.TestCase):
    def test_guarda_tras_cada_obra_y_retoma_sin_repetir(self):
        class Corta(SpotifyFalso):
            def buscar(self, q):
                if "Tercera" in q and not self.ya:
                    raise isrc.EsperaSpotify(3600)
                return super().buscar(q)
        obras = [("A", "Mala", "Giblack"), ("B", "El Trofeo", "Giblack"), ("C", "Tercera", "Giblack")]
        sp, guardado = Corta(CATALOGO), {}
        sp.ya = False
        with self.assertRaises(isrc.EsperaSpotify) as ctx:
            isrc.buscar_isrc(obras, sp, guardar=lambda f, h: guardado.update(filas=list(f), hechas=h))
        self.assertIn("1 h", str(ctx.exception))
        self.assertEqual(guardado["hechas"], 2)                 # las dos primeras quedaron guardadas
        antes = len(sp.consultas)
        sp.ya = True
        filas = isrc.buscar_isrc(obras, sp, filas=guardado["filas"], desde=guardado["hechas"])
        self.assertEqual([f[0] for f in filas], ["A", "A", "B", "C"])
        self.assertTrue(all("Mala" not in q and "Trofeo" not in q for q in sp.consultas[antes:]))   # no repite

    def test_una_consulta_basta_si_hay_coincidencia_exacta(self):
        sp = SpotifyFalso(CATALOGO)
        isrc.buscar_obra(sp, "A", "Mala", "Giblack")
        self.assertEqual(len(sp.consultas), 1)


class DeezerFalso(isrc.Deezer):
    """Deezer con respuestas fijas: la busqueda no trae ISRC ni coautores, el detalle si (como el real)."""
    def __init__(self, pistas):
        super().__init__(pausa=0)
        self.pistas, self.pedidos = {t["id"]: t for t in pistas}, []

    def get(self, ruta, **params):
        self.pedidos.append(ruta)
        if ruta == "/search":
            return {"data": [{k: v for k, v in t.items() if k not in ("isrc", "contributors")} for t in self.pistas.values()]}
        return self.pistas.get(int(ruta.rsplit("/", 1)[-1]), {})


DZ = [{"id": 11, "title": "El Trofeo", "artist": {"name": "Giblack"}, "contributors": [{"name": "Giblack"}],
       "isrc": "COAF42100001", "duration": 200, "link": "https://www.deezer.com/track/11"},
      {"id": 12, "title": "El Trofeo", "artist": {"name": "Otro"}, "contributors": [{"name": "Otro"}],
       "isrc": "US0000000001", "duration": 200, "link": "https://www.deezer.com/track/12"}]


class TestDeezer(unittest.TestCase):
    def test_deezer_solo_pide_el_detalle_de_las_que_coinciden(self):
        dz = DeezerFalso(DZ)
        filas = isrc.buscar_obra(dz, "DF2", "El Trofeo", "Giblack")
        self.assertEqual([(f[3], f[8], f[7]) for f in filas], [("COAF42100001", isrc.OK, "https://www.deezer.com/track/11")])
        self.assertEqual(dz.pedidos, ["/search", "/track/11"])

    def test_spotify_primero_y_deezer_si_no_encuentra(self):
        f = isrc.Fuentes(SpotifyFalso(CATALOGO), DeezerFalso(DZ))
        self.assertEqual(f.buscar_obra("DF1", "Mala", "Giblack")[0][3], "ESA012173678")
        self.assertEqual(f.deezer.pedidos, [])                              # Spotify la tenia: Deezer ni se consulta
        r = f.buscar_obra("DF2", "El Trofeo", "Giblack")
        self.assertEqual((r[0][3], r[0][9]), ("COAF42100001", "Encontrada en Deezer"))
        r = f.buscar_obra("DF3", "No Existe", "Giblack")
        self.assertEqual((r[0][8], "ni en Deezer" in r[0][9]), (isrc.NO, True))

    def test_si_spotify_esta_en_pausa_el_lote_sigue_con_deezer(self):
        class Pausado(SpotifyFalso):
            def buscar(self, q):
                self.consultas.append(q)
                raise isrc.EsperaSpotify(1424 * 60)
        sp = Pausado(CATALOGO)
        f = isrc.Fuentes(sp, DeezerFalso(DZ))
        filas = isrc.buscar_isrc([("DF2", "El Trofeo", "Giblack"), ("DF3", "No Existe", "Giblack")], f)
        self.assertEqual([x[3] for x in filas], ["COAF42100001", ""])
        self.assertIn("23 h 44 min", str(f.pausa))
        self.assertEqual(len(sp.consultas), 1)                              # no vuelve a tocar a Spotify
        self.assertIn("Spotify estaba en pausa", filas[1][9])

    def test_sin_deezer_la_pausa_de_spotify_detiene_la_busqueda(self):
        class Pausado(SpotifyFalso):
            def buscar(self, q):
                raise isrc.EsperaSpotify(600)
        with self.assertRaises(isrc.EsperaSpotify):
            isrc.Fuentes(Pausado(CATALOGO), None).buscar_obra("A", "Mala", "Giblack")


class TestRebuscar(unittest.TestCase):
    def test_reemplazar_conserva_las_decisiones(self):
        filas = [["A", "Uno", "X", "ISRC00000001", "", "", "", "", isrc.REV, ""],
                 ["B", "Dos", "X", "", "", "", "", "", isrc.NO, "… (Spotify estaba en pausa)"],
                 ["C", "Tres", "X", "ISRC00000003", "", "", "", "", isrc.REV, ""],
                 ["D", "Cuatro", "X", "ISRC00000004", "", "", "", "", isrc.OK, ""]]
        rev = {"decision": {"0": True, "2": False}, "quitar": [3], "manuales": []}
        self.assertEqual(isrc.por_rebuscar(filas), [1])
        nuevas = [["B", "Dos", "X", "ISRC0000002A", "", "", "", "", isrc.OK, ""],
                  ["B", "Dos", "X", "ISRC0000002B", "", "", "", "", isrc.REV, ""]]
        isrc.reemplazar_fila(filas, 1, nuevas, rev)
        self.assertEqual([f[3] for f in filas], ["ISRC00000001", "ISRC0000002A", "ISRC0000002B", "ISRC00000003", "ISRC00000004"])
        self.assertEqual(rev["decision"], {"0": True, "3": False})      # la decision sigue en 'Tres'
        self.assertEqual(rev["quitar"], [4])                            # y la quitada sigue en 'Cuatro'

    def test_sin_pendientes_de_spotify_rebusca_todas_las_no_encontradas(self):
        filas = [["A", "Uno", "X", "", "", "", "", "", isrc.NO, "ni en Deezer"],
                 ["B", "Dos", "", "", "", "", "", "", isrc.NO, "sin intérprete"]]
        self.assertEqual(isrc.por_rebuscar(filas), [0])                 # la que no tiene interprete no se consulta


class TestArchivoBO(unittest.TestCase):
    FILAS = [
        ["DF1", "Mala", "Giblack", "ESA012173678", "Mala", "Giblack", "3:06", "u", isrc.OK, ""],
        ["DF1", "Mala", "Giblack", "FR0000000001", "Mala - En Vivo", "El Imperio, Giblack", "4:00", "u", isrc.OK, ""],
        ["DF3", "Viva La Vida", "Giblack", "COAF42391122", "Vive La Vida", "Giblack", "4:01", "u", isrc.REV, "x"],
        ["DF2", "El Trofeo", "Giblack", "", "", "", "", "", isrc.NO, "x"],
    ]
    SWI = [["SONG_CODE", "SONG_TITLE", "PERFORMER_NAME", "WRITER_LAST_NAME", "WRITER_FIRST_NAME"],
           ["DF1", "Mala", "Giblack", "Alvarez Serna", "Gustavo Andres"],
           ["DF1", "Mala", "Giblack", "Perez", "Juan"],
           ["DF3", "Viva La Vida", "Giblack", "WRITER UNKNOWN", ""],
           ["DF3", "Viva La Vida", "Giblack", "Alvarez Serna", "Gustavo Andres"]]

    def test_autores_como_el_ejemplo_de_bo(self):
        a = isrc.autores_de_filas(self.SWI)
        self.assertEqual(a[("DF1", "Mala")], "ALVAREZ SERNA GUSTAVO ANDRES / PEREZ JUAN")
        self.assertEqual(a[("DF3", "Viva La Vida")], "ALVAREZ SERNA GUSTAVO ANDRES")

    def test_por_defecto_solo_asociados(self):
        regs, avisos = isrc.registros_bo(self.FILAS, isrc.autores_de_filas(self.SWI))
        self.assertEqual([r["ISRC"] for r in regs], ["ESA012173678", "FR0000000001"])
        self.assertEqual(regs[0], {"Songcode": "DF1", "SongTitle": "MALA",
                                   "SongOwners": "ALVAREZ SERNA GUSTAVO ANDRES / PEREZ JUAN", "ISRC": "ESA012173678",
                                   "ReleasePerformer": "GIBLACK", "ISRC_Share": "100.00", "Notes": ""})
        self.assertEqual(avisos, [])

    def test_seleccion_del_usuario_incluye_por_confirmar(self):
        regs, _ = isrc.registros_bo(self.FILAS, {}, [0, 2, 3])
        self.assertEqual([r["ISRC"] for r in regs], ["ESA012173678", "COAF42391122"])

    def test_isrc_manual_se_limpia_y_se_valida(self):
        self.assertEqual(isrc.limpiar_isrc("co-f01-25-00595 "), "COF012500595")
        for malo in ("", "COF0125005", "12F012500595", "COF01250059X"):
            with self.assertRaises(ValueError):
                isrc.limpiar_isrc(malo)
        m = isrc.filas_manuales([{"codigo": "DF2", "titulo": "El Trofeo", "isrc": "cof012600999", "interprete": "Otro"}])
        regs, _ = isrc.registros_bo(self.FILAS + m, {}, [0, len(self.FILAS)])
        self.assertEqual([(r["Songcode"], r["ISRC"], r["ReleasePerformer"]) for r in regs],
                         [("DF1", "ESA012173678", "GIBLACK"), ("DF2", "COF012600999", "OTRO")])

    def test_csv_con_las_columnas_del_ejemplo(self):
        from swi.escritores import generar_csv_isrc, ISRC_FIELDS
        regs, _ = isrc.registros_bo(self.FILAS, {})
        lineas = generar_csv_isrc(regs).decode("utf-8-sig").split("\r\n")
        self.assertEqual(lineas[0], "Songcode,SongTitle,SongOwners,ISRC,ReleasePerformer,ISRC_Share,Notes")
        self.assertEqual(len(lineas), 3)
        self.assertEqual(ISRC_FIELDS[3], "ISRC")

    @unittest.skipUnless(os.name == "nt", "MDB solo en Windows")
    def test_mdb_isrc(self):
        from swi.escritores import generar_mdb_isrc
        regs, _ = isrc.registros_bo(self.FILAS, {})
        self.assertGreater(len(generar_mdb_isrc(regs)), 1000)


class TestServidor(unittest.TestCase):
    def test_flujo_completo_con_spotify_simulado(self):
        import app
        import tempfile
        app.SALIDA = tempfile.mkdtemp()
        viejo = (isrc.leer_credenciales, isrc.Spotify)
        isrc.leer_credenciales = lambda: ("id", "secreto")
        isrc.Spotify = lambda cid, sec: SpotifyFalso(CATALOGO)
        deezer_real, isrc.Deezer = isrc.Deezer, lambda: None       # las pruebas no salen a internet
        try:
            csv = "SONG_CODE,SONG_TITLE,PERFORMER_NAME\r\nDF1,Mala,Giblack\r\nDF2,El Trofeo,Giblack\r\n"
            d = app.iniciar_isrc("obras.csv", csv.encode("utf-8"))
            e = app.BUSQUEDAS[d["job"]]
            for _ in range(200):
                if e["listo"]:
                    break
                time.sleep(0.05)
            self.assertIsNone(e["error"])
            self.assertEqual(e["resumen"]["isrc"], 2)
            self.assertIn("obras - ISRC.xlsx", app.TRABAJOS[d["job"]]["archivos"])
            r = app.generar_isrc_bo({"job": d["job"]})
            self.assertEqual(r["registros"], 2)
            r = app.generar_isrc_bo({"job": d["job"], "filas": [0],
                                     "manuales": [{"codigo": "DF2", "titulo": "El Trofeo", "isrc": "COF012600999"}]})
            self.assertEqual((r["registros"], r["obras"]), (2, 2))
            with self.assertRaises(ValueError):
                app.generar_isrc_bo({"job": d["job"], "filas": [0], "manuales": [{"titulo": "X", "isrc": "malo"}]})
            self.assertFalse(app.historial_isrc()[0]["incompleta"])
            # la busqueda y su revision quedan guardadas y se pueden retomar
            app.guardar_revision({"job": d["job"], "revision": {"decision": {"0": True}, "quitar": [1],
                                  "manuales": [{"codigo": "DF2", "titulo": "El Trofeo", "isrc": "COF012600999"}]}})
            h = app.historial_isrc()
            self.assertEqual((len(h), h[0]["nombre"], h[0]["manuales"]), (1, "obras.csv", 1))
            app.TRABAJOS.clear()
            r = app.abrir_busqueda({"id": h[0]["id"]})
            self.assertEqual(r["revision"]["quitar"], [1])
            self.assertEqual(len(r["filas"]), len(e["filas"]))
            self.assertEqual(app.generar_isrc_bo({"job": r["job"]})["registros"], 2)
            with self.assertRaises(ValueError):
                app.abrir_busqueda({"id": "../otra"})
            self.assertIn("obras - ISRC BO.csv", app.TRABAJOS[r["job"]]["archivos"])
        finally:
            isrc.leer_credenciales, isrc.Spotify = viejo
            isrc.Deezer = deezer_real

    def test_sin_credenciales_avisa(self):
        import app
        viejo = isrc.leer_credenciales
        isrc.leer_credenciales = lambda: (None, None)
        try:
            self.assertIsNone(app._fuentes().spotify)       # sin credenciales: solo Deezer
            self.assertIsNotNone(app._fuentes().deezer)
        finally:
            isrc.leer_credenciales = viejo


class TestServidorPausa(unittest.TestCase):
    def test_spotify_corta_y_se_reanuda_desde_el_historial(self):
        import app
        import tempfile
        app.SALIDA = tempfile.mkdtemp()
        corte = {"activo": True}

        class Corta(SpotifyFalso):
            def buscar(self, q):
                if corte["activo"] and "Trofeo" in q:
                    raise isrc.EsperaSpotify(7200)
                return super().buscar(q)
        viejo = (isrc.leer_credenciales, isrc.Spotify)
        isrc.leer_credenciales = lambda: ("id", "secreto")
        isrc.Spotify = lambda cid, sec: Corta(CATALOGO)
        deezer_real, isrc.Deezer = isrc.Deezer, lambda: None       # sin respaldo: el corte debe pausar la busqueda

        def esperar(job):
            e = app.BUSQUEDAS[job]
            for _ in range(200):
                if e["listo"]:
                    return e
                time.sleep(0.05)
        try:
            csv = "SONG_CODE,SONG_TITLE,PERFORMER_NAME\r\nDF1,Mala,Giblack\r\nDF2,El Trofeo,Giblack\r\n"
            e = esperar(app.iniciar_isrc("obras.csv", csv.encode("utf-8"))["job"])
            self.assertIn("Quedó en la obra 1 de 2", e["error"])
            h = app.historial_isrc()[0]
            self.assertTrue(h["incompleta"])
            self.assertEqual((h["hechas"], h["total"]), (1, 2))
            self.assertTrue(h["pausa"])
            with self.assertRaises(ValueError):
                app.abrir_busqueda({"id": h["id"]})
            corte["activo"] = False
            e = esperar(app.reanudar_busqueda({"id": h["id"]})["job"])
            self.assertIsNone(e["error"])
            self.assertEqual(e["resumen"]["obras"], 2)
            h = app.historial_isrc()
            self.assertEqual((len(h), h[0]["incompleta"]), (1, False))
        finally:
            isrc.leer_credenciales, isrc.Spotify = viejo
            isrc.Deezer = deezer_real


class TestServidorRebuscar(unittest.TestCase):
    def _servidor(self, spotify):
        import app
        import tempfile
        app.SALIDA = tempfile.mkdtemp()
        self.viejo = (isrc.leer_credenciales, isrc.Spotify, isrc.Deezer)
        isrc.leer_credenciales = lambda: ("id", "secreto")
        isrc.Spotify = lambda cid, sec: spotify["cliente"]
        isrc.Deezer = lambda: DeezerFalso([])
        self.addCleanup(lambda: setattr(isrc, "leer_credenciales", self.viejo[0]) or
                        setattr(isrc, "Spotify", self.viejo[1]) or setattr(isrc, "Deezer", self.viejo[2]))
        return app

    def _esperar(self, app, job):
        e = app.BUSQUEDAS[job]
        for _ in range(200):
            if e["listo"]:
                return e
            time.sleep(0.05)

    def test_rebusca_solo_las_que_faltaron_y_conserva_la_revision(self):
        class Pausado(SpotifyFalso):
            def buscar(self, q):
                if "Mala" in q:
                    raise isrc.EsperaSpotify(3600)
                return super().buscar(q)
        sp = {"cliente": Pausado([pista("b1", "Vive La Vida", ["Giblack"], "COAF42391122")])}
        app = self._servidor(sp)
        csv = "SONG_CODE,SONG_TITLE,PERFORMER_NAME\r\nDF3,Viva La Vida,Giblack\r\nDF1,Mala,Giblack\r\n"
        e = self._esperar(app, app.iniciar_isrc("obras.csv", csv.encode("utf-8"))["job"])
        self.assertIsNone(e["error"])
        self.assertEqual([f[8] for f in e["filas"]], [isrc.REV, isrc.NO])      # Mala quedo sin consultar en Spotify
        h = app.historial_isrc()[0]
        self.assertEqual(h["rebuscables"], 1)
        app.TRABAJOS.clear()
        j = app.abrir_busqueda({"id": h["id"]})["job"]
        app.guardar_revision({"job": j, "revision": {"decision": {"0": True}, "quitar": [], "manuales": []}})

        # Spotify sigue en pausa: no cambia nada y lo dice
        e = self._esperar(app, app.rebuscar_no_encontradas({"id": h["id"]})["job"])
        self.assertIn("Vuelve a intentarlo", e["error"])
        self.assertEqual(app.historial_isrc()[0]["rebuscables"], 1)

        # Spotify ya responde: encuentra la que faltaba y la decision anterior se conserva
        sp["cliente"] = SpotifyFalso(CATALOGO + [pista("b1", "Vive La Vida", ["Giblack"], "COAF42391122")])
        e = self._esperar(app, app.rebuscar_no_encontradas({"id": h["id"]})["job"])
        self.assertIsNone(e["error"])
        self.assertEqual([(f[0], f[8]) for f in e["filas"]], [("DF3", isrc.REV), ("DF1", isrc.OK), ("DF1", isrc.OK)])
        self.assertEqual(e["revision"]["decision"], {"0": True})
        self.assertEqual(app.historial_isrc()[0]["rebuscables"], 0)
        self.assertIn("encontré grabaciones para 1", e["aviso_ok"])


if __name__ == "__main__":
    unittest.main()
