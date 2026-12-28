import unittest
from datetime import date

import pandas as pd

from ExcelModifier.ModifyExcel import _clave_emision, emisor_base, quitar_repetidas_a3, tiene_forma_societaria


class EmisoresDuplicadosTest(unittest.TestCase):
    def test_la_forma_societaria_no_distingue_emisores(self):
        for nombre in ("Betania Construcciones", "Betania Construcciones S.R.L.", "BETANIA CONSTRUCCIONES SRL",
                       "Betania Construcciones S. R. L.", "Betania Construcciones, Sociedad de Responsabilidad Limitada"):
            self.assertEqual(emisor_base(nombre), "BETANIA CONSTRUCCIONES", nombre)
        for nombre in ("Generación Mediterránea S.A.", "GENERACION MEDITERRANEA SA", "Generación Mediterránea S.A.U.",
                       "Generación Mediterránea S.A.I.C.", "Generacion Mediterranea Sociedad Anónima"):
            self.assertEqual(emisor_base(nombre), "GENERACION MEDITERRANEA", nombre)

    def test_no_confunde_emisores_distintos(self):
        self.assertNotEqual(emisor_base("Banco de Galicia S.A."), emisor_base("Banco Galicia Más S.A."))
        self.assertEqual(emisor_base("Salta Refrescos"), "SALTA REFRESCOS")
        self.assertEqual(emisor_base("S.A."), "SA")  # nunca queda vacío
        self.assertFalse(tiene_forma_societaria("Betania Construcciones"))
        self.assertTrue(tiene_forma_societaria("Betania Construcciones S.R.L."))

    def test_clase_y_moneda_si_distinguen(self):
        base = _clave_emision(date(2026, 12, 14), "Betania S.R.L.", "Serie I", "USD")
        self.assertEqual(base, _clave_emision(date(2026, 12, 14), "Betania", "SERIE I", "USD"))
        self.assertNotEqual(base, _clave_emision(date(2026, 12, 14), "Betania", "Serie II", "USD"))
        self.assertNotEqual(base, _clave_emision(date(2026, 12, 14), "Betania", "Serie I", "$"))

    def test_repetida_en_el_mismo_listado_de_a3(self):
        fila = {"Fecha de Emisión y Liquidación": pd.Timestamp("2026-12-14"), "Sociedad": "Betania", "Serie/Clase": "Serie I",
                "Moneda": "USD", "Monto nominal (moneda emisión)": 1300000, "TNA inicial": 0.0875, "Plazo (meses)": 36,
                "Precio de corte": 1, "Margen": None}
        out = quitar_repetidas_a3(pd.DataFrame([fila, {**fila, "Sociedad": "Betania S.R.L."}, {**fila, "TNA inicial": 0.09}]))
        self.assertEqual(list(out["Sociedad"]), ["Betania S.R.L.", "Betania"])
        self.assertEqual(list(out["TNA inicial"]), [0.0875, 0.09])


if __name__ == "__main__":
    unittest.main()
