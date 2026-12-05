import importlib.util
import unittest
from datetime import date
from pathlib import Path

import pandas as pd

_spec = importlib.util.spec_from_file_location("pf", Path(__file__).parent / "GetData" / "PropuestasFlujos.py")
pf = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(pf)
ag = pf.agente

ITEM = {"id": -1, "titulo": "ON GENNEIA CLASE L", "emisor": "GENNEIA", "moneda": "USD",
        "fechaLiquidacion": "2026-11-05T03:00:00.000Z", "fechaVencimiento": "2029-11-05T03:00:00.000Z",
        "variableLicitar": "TASA", "valor_Corte": "TASA DE CORTE: 6.25%", "valor_corte_num": 6.25,
        "monto_Adjudicado": 50_000_000}

IA = {
    "legible": True, "clase": "L", "ticker": "GNCLO", "isin": "AR0844430410", "moneda": "USD",
    "tipoAjuste": "HARD_DOLLAR", "monedaPago": "USD", "ley": "Nacional",
    "fechaEmision": "2026-11-05", "inicioDevengamiento": "2026-11-05", "vencimiento": "2029-11-05",
    "tipoTasa": "FIJA", "tramosTasa": [{"desde": "2026-11-05", "tasaPct": 6.25}], "referencia": None,
    "margenPct": None, "base": "30/360",
    "fechasInteres": ["2027-05-05", "2027-11-05", "2028-05-05", "2028-11-05", "2029-05-05", "2029-11-05"],
    "amortizaciones": [{"fecha": "2029-11-05", "pct": 100}], "reapertura": False, "emisionOriginales": None,
    "calificacion": "AA(arg)", "sector": "Electricidad",
    "cambios": [{"campo": "cupón", "antes": "vacío", "despues": "6,25%", "cita": "Tasa de Corte: 6,25% nominal anual"}],
    "dudas": [],
}


def armar(ia=IA):
    return pf.armar_con_terminos(ITEM, ag.terminos_desde_ia(ia))


class ControlesTest(unittest.TestCase):
    def test_isin(self):
        self.assertTrue(ag.isin_valido("AR0844430410"))
        self.assertFalse(ag.isin_valido("AR0844430411"))
        self.assertFalse(ag.isin_valido("AR08444304"))

    def test_la_on_que_arma_el_agente_pasa_todo(self):
        p = ag.completar(armar(), IA)
        self.assertEqual(ag.controles(p, pf.datos_a3(ITEM)), [])
        self.assertEqual(p["request"]["maestro"]["ticker"], "GNCLO")
        self.assertEqual(len(p["request"]["flujos"]), 6)
        self.assertAlmostEqual(p["request"]["flujos"][0]["interes"], 3.125)

    def test_marca_lo_inconsistente(self):
        p = ag.completar(armar(), IA)
        r = p["request"]
        r["maestro"]["fechaVencimiento"] = "2030-11-05"
        r["flujos"][2]["capital"] = 10
        r["flujos"][0]["interes"] = 4.0
        r["flujos"][0]["flujo"] = 4.0
        r["tyc"]["isin"] = "AR0844430411"
        r["tyc"]["sector"] = None
        fallas = " ".join(ag.controles(p, pf.datos_a3(ITEM)))
        for texto in ("ISIN", "no coincide con el que informa A3", "último pago", "suma", "sector",
                      "interés del pago 1"):
            self.assertIn(texto, fallas)

    def test_la_tasa_del_aviso_no_la_pisa_a3_pero_se_marca(self):
        item = {**ITEM, "valor_Corte": "TASA DE CORTE: 2.00%", "valor_corte_num": 2.0}
        p = ag.completar(pf.armar_con_terminos(item, ag.terminos_desde_ia(IA)), IA)
        self.assertAlmostEqual(p["request"]["tyc"]["cuponFijoPct"], 0.0625)
        self.assertAlmostEqual(p["request"]["flujos"][0]["interes"], 3.125)
        fallas = ag.controles(p, pf.datos_a3(item))
        self.assertEqual(len(fallas), 1)
        self.assertIn("no coincide con el corte que informa A3 (2%)", fallas[0])

    def test_margen_distinto_del_corte_se_marca(self):
        t = {"spreadTamar": 0.03}
        self.assertEqual(ag._control_corte("ON_TAMAR", t, {"variableLicitar": "MARGEN",
                                                            "valor_Corte": "MARGEN DE CORTE: 3.00%"}), [])
        self.assertTrue(ag._control_corte("ON_TAMAR", t, {"variableLicitar": "MARGEN",
                                                           "valor_Corte": "MARGEN DE CORTE: 4%"}))

    def test_escalonada_calcula_cada_tramo(self):
        ia = {**IA, "tipoTasa": "ESCALONADA",
              "tramosTasa": [{"desde": "2026-11-05", "tasaPct": 5}, {"desde": "2027-11-05", "tasaPct": 8}]}
        t = ag.terminos_desde_ia(ia)
        f = ag.flujos_escalonados(t["inicioDevengamiento"], t, t["tramos"])
        self.assertAlmostEqual(f[0]["interes"], 2.5)
        self.assertAlmostEqual(f[2]["interes"], 4.0)


_spec_rc = importlib.util.spec_from_file_location("rc", Path(__file__).parent / "GetData" / "RevisionClaude.py")
rc = importlib.util.module_from_spec(_spec_rc)
_spec_rc.loader.exec_module(rc)


class DudasTest(unittest.TestCase):
    def test_todo_cierra_se_manda_sin_mas(self):
        self.assertIsNone(rc.puede_mandar([], [], False, 0))

    def test_sin_resolver_no_se_manda_sin_la_marca_ni_sin_explicar(self):
        self.assertIn("--con-dudas", rc.puede_mandar(["La tasa no coincide."], [], False, 5))
        self.assertIn("explicada", rc.puede_mandar(["La tasa no coincide."], [], True, 5))
        self.assertIsNone(rc.puede_mandar(["La tasa no coincide."], ["El aviso dice 7%: «Tasa: 7,00%»"], True, 0))

    def test_lo_que_puede_aparecer_se_espera_el_plazo(self):
        fallas, dudas = ["Falta el ticker.", "Falta el ISIN."], ["No está en los avisos, MAE ni internet."]
        self.assertIn("próxima corrida", rc.puede_mandar(fallas, dudas, True, 1))
        self.assertIsNone(rc.puede_mandar(fallas, dudas, True, 3))

    def test_dias_habiles(self):
        hoy = pd.Timestamp("2026-12-07", tz="America/Argentina/Buenos_Aires")   # lunes
        self.assertEqual(rc.dias_habiles_desde("2026-12-03", hoy), 2)            # jueves → viernes, lunes
        self.assertEqual(rc.dias_habiles_desde("2026-12-07", hoy), 0)


SECTORES_MONITOR = [
    {"emisor": "GENNEIA S.A.", "sector": "Electricidad", "crudo": "Energia", "tickers": "GNCXO GN49O"},
    {"emisor": "BANCO BBVA ARGENTINA S.A.", "sector": "Finanzas", "crudo": "Bancos", "tickers": "BF37O"},
    {"emisor": "Crédito Directo S.A.", "sector": "Finanzas", "crudo": "Financiero", "tickers": "CXCWO"},
    {"emisor": "LOMA NEGRA C.I.A.S.A.", "sector": "Materiales", "crudo": None, "tickers": "LOC5O"},
    {"emisor": "LOMA NEGRA", "sector": "Construcción", "crudo": "Construccion", "tickers": "LOC6O"},
]


class SectorTest(unittest.TestCase):
    def test_el_emisor_cargado_se_reconoce_aunque_cambie_la_escritura(self):
        self.assertEqual(rc.sector_del_emisor("GENNEIA", SECTORES_MONITOR)["sector"], "Electricidad")
        self.assertEqual(rc.sector_del_emisor("CREDITO DIRECTO S.A.", SECTORES_MONITOR)["sector"], "Finanzas")
        self.assertEqual(rc.sector_del_emisor("BANCO BBVA ARGENTINA", SECTORES_MONITOR)["tickers"], ["BF37O"])
        self.assertIsNone(rc.sector_del_emisor("ELCOR S.A.", SECTORES_MONITOR))
        self.assertIsNone(rc.sector_del_emisor("BANCO DE VALORES S.A.", SECTORES_MONITOR))

    def test_la_propuesta_usa_el_sector_que_ya_tiene_el_emisor(self):
        genneia = rc.sector_del_emisor("GENNEIA S.A.", SECTORES_MONITOR)
        self.assertEqual(ag._control_sector("Electricidad", genneia), [])
        self.assertIn("usá ese", ag._control_sector("Diversificado", genneia)[0])
        self.assertEqual(ag._control_sector("Industria", None), [])

    def test_dos_sectores_para_el_mismo_emisor_se_marcan(self):
        loma = rc.sector_del_emisor("LOMA NEGRA C.I.A.S.A.", SECTORES_MONITOR)
        self.assertIsNone(loma["sector"])
        self.assertIn("más de un sector", ag._control_sector("Materiales", loma)[0])

    def test_el_control_corre_dentro_de_controles(self):
        p = ag.completar(armar(), IA)
        a3 = {**pf.datos_a3(ITEM), "sectorMonitor": rc.sector_del_emisor("GENNEIA", SECTORES_MONITOR)}
        self.assertEqual(ag.controles(p, a3), [])
        p["request"]["tyc"]["sector"] = "Diversificado"
        self.assertTrue(any("no coincide con el que el monitor ya usa" in f for f in ag.controles(p, a3)))


CARGADAS = [
    {"ticker": "SOC40", "isin": None, "emisor": "Special Grains S.A - Petroagro S.A.", "tabla": "on_tyc"},
    {"ticker": "CACEO", "isin": "AR0388712082", "emisor": "CAPEX", "tabla": "on_tyc"},
    {"ticker": "MUC4O", "isin": None, "emisor": "HIJOS DE SALVADOR MUÑOZ", "tabla": "on_tamar_tyc"},
]


class YaCargadaTest(unittest.TestCase):
    def test_se_reconoce_por_ticker_isin_o_el_cero_por_o(self):
        self.assertEqual(ag.ya_cargada("SOC4O", None, CARGADAS)["ticker"], "SOC40")
        self.assertEqual(ag.ya_cargada(None, "AR0388712082", CARGADAS)["ticker"], "CACEO")
        self.assertEqual(ag.ya_cargada("MUC4O ", None, CARGADAS)["tabla"], "on_tamar_tyc")
        self.assertEqual(ag.ya_cargada("VBC9D CACEO", None, CARGADAS)["ticker"], "CACEO")
        self.assertIsNone(ag.ya_cargada("GNCLO", "AR0844430410", CARGADAS))

    def test_una_ya_cargada_no_se_manda_nunca(self):
        p = ag.completar(armar(), IA)
        a3 = {**pf.datos_a3(ITEM), "cargadas": [{"ticker": "GNCLO", "isin": None, "emisor": "GENNEIA", "tabla": "on_tyc"}]}
        fallas = ag.controles(p, a3)
        self.assertTrue(fallas and fallas[0].startswith("Esta ON ya está cargada"))
        self.assertEqual(rc.puede_mandar(fallas, ["duda"], True, 9), "ya está cargada en el monitor")
        p["esReapertura"] = True   # una reapertura comparte ticker con la original: no es un duplicado
        self.assertEqual(ag.controles(p, a3), [])


class CabeceraTest(unittest.TestCase):
    def test_corregida_cita_la_fuente(self):
        lector = armar({**IA, "ticker": None})
        lector["request"]["tyc"]["cuponFijoPct"] = 0.055   # el lector tomó la tasa de otra clase
        nueva = ag.completar(armar(), IA)
        av = ag.cabecera(lector, nueva, [], IA)
        self.assertTrue(av[0].startswith("Corregida por Claude"))
        self.assertTrue(any("ticker: None → GNCLO" in a or "ticker: vacío → GNCLO" in a for a in av))
        self.assertTrue(any("Tasa de Corte: 6,25%" in a for a in av))

    def test_resuelta_y_pendientes(self):
        nueva = ag.completar(armar(), IA)
        self.assertTrue(ag.cabecera(None, nueva, [], IA)[0].startswith("Resuelta por Claude"))
        self.assertIn("controles pendientes", ag.cabecera(None, nueva, ["Falta el ISIN."], IA)[0])


if __name__ == "__main__":
    unittest.main()
