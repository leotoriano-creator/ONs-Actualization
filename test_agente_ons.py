import importlib.util
import unittest
from datetime import date
from pathlib import Path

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

    def test_escalonada_calcula_cada_tramo(self):
        ia = {**IA, "tipoTasa": "ESCALONADA",
              "tramosTasa": [{"desde": "2026-11-05", "tasaPct": 5}, {"desde": "2027-11-05", "tasaPct": 8}]}
        t = ag.terminos_desde_ia(ia)
        f = ag.flujos_escalonados(t["inicioDevengamiento"], t, t["tramos"])
        self.assertAlmostEqual(f[0]["interes"], 2.5)
        self.assertAlmostEqual(f[2]["interes"], 4.0)


class RevisarTest(unittest.TestCase):
    def setUp(self):
        self.llamar, self.clave = ag._llamar, ag.API_KEY
        ag.API_KEY = "x"

    def tearDown(self):
        ag._llamar, ag.API_KEY = self.llamar, self.clave

    def test_corrige_al_lector_y_cita_el_aviso(self):
        lector = armar({**IA, "tramosTasa": [{"desde": "2026-11-05", "tasaPct": 5.5}], "ticker": None})
        # el lector se confundió de clase: tasa 5,5% y sin ticker
        lector["request"]["tyc"]["cuponFijoPct"] = 0.055
        ag._llamar = lambda entrada: (IA, {})
        out = ag.revisar(ITEM, lector, [("a.pdf", b"%PDF")], pf.armar_con_terminos, pf.datos_a3(ITEM), lambda *_: None)
        self.assertTrue(out["advertencias"][0].startswith("Corregida por IA"))
        self.assertEqual(out["request"]["tyc"]["cuponFijoPct"], 0.0625)
        self.assertTrue(any("ticker: vacío → GNCLO" in a for a in out["advertencias"]))
        self.assertTrue(any("Tasa de Corte: 6,25%" in a for a in out["advertencias"]))

    def test_resuelve_lo_que_el_lector_no_pudo(self):
        ag._llamar = lambda entrada: (IA, {})
        out = ag.revisar(ITEM, None, [("a.pdf", b"%PDF")], pf.armar_con_terminos, pf.datos_a3(ITEM), lambda *_: None)
        self.assertTrue(out["advertencias"][0].startswith("Resuelta por IA"))
        self.assertEqual(ag.controles(out, pf.datos_a3(ITEM)), [])

    def test_si_falla_un_control_le_devuelve_las_fallas_al_modelo(self):
        llamadas = []

        def llamar(entrada):
            llamadas.append(entrada)
            if len(llamadas) == 1:
                return {**IA, "vencimiento": "2030-11-05",
                        "fechasInteres": IA["fechasInteres"] + ["2030-05-05", "2030-11-05"],
                        "amortizaciones": [{"fecha": "2030-11-05", "pct": 100}]}, {}
            return IA, {}
        ag._llamar = llamar
        out = ag.revisar(ITEM, None, [("a.pdf", b"%PDF")], pf.armar_con_terminos, pf.datos_a3(ITEM), lambda *_: None)
        self.assertEqual(len(llamadas), 2)
        self.assertIn("no coincide con el que informa A3", llamadas[1][-1]["content"][0]["text"])
        self.assertEqual(out["request"]["maestro"]["fechaVencimiento"], "2029-11-05")

    def test_sin_clave_va_la_del_lector_con_los_controles_a_la_vista(self):
        ag.API_KEY = ""
        lector = armar()
        out = ag.revisar(ITEM, lector, [("a.pdf", b"%PDF")], pf.armar_con_terminos, pf.datos_a3(ITEM), lambda *_: None)
        self.assertTrue(out["advertencias"][0].startswith("Sin revisión de IA"))

    def test_un_error_del_modelo_no_frena_la_corrida(self):
        def falla(entrada):
            raise RuntimeError("timeout")
        ag._llamar = falla
        lector = armar()
        out = ag.revisar(ITEM, lector, [("a.pdf", b"%PDF")], pf.armar_con_terminos, pf.datos_a3(ITEM), lambda *_: None)
        self.assertIs(out, lector)


if __name__ == "__main__":
    unittest.main()
