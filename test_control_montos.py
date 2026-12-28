import unittest
from datetime import date, timedelta

from ExcelModifier.ModifyExcel import mismo_emisor_con_otro_nombre
from GetData.GetDataFromA3 import controlar_montos, monto_desde_aviso

# Aviso de Resultados de Banco Comafi, 16/12/2026.
COMAFI = """Obligaciones Negociables Clase XXVIII: 1. Valor nominal a emitirse: US$27.727.545 2. Valor nominal de Ofertas
recibidas: US$27.877.545 3. Cantidad de Ofertas recibidas: 202. 8. Tasa de Interés: 5,00%
Obligaciones Negociables Clase XXIX: 1. Valor nominal a emitirse: US$5.003.143. 2. Valor nominal de Ofertas recibidas:
US$5.203.143. 3. Cantidad de Ofertas recibidas: 75. 8. Tasa de Interés: 5,50%"""


def fila(id_, clase, monto, dias=2, corte="TASA DE CORTE: 5.0%"):
    return {"id": id_, "titulo": f"ON BANCO COMAFI CLASE {clase}", "emisor": "BANCO COMAFI S.A.", "monto_Adjudicado": monto,
            "fechaLiquidacion": f"{date.today() + timedelta(days=dias)}T03:00:00Z", "valor_Corte": corte}


class ControlMontosTest(unittest.TestCase):
    def test_lee_el_monto_de_cada_clase(self):
        self.assertEqual(monto_desde_aviso(COMAFI, "ON BANCO COMAFI CLASE XXVIII"), 27727545)
        self.assertEqual(monto_desde_aviso(COMAFI, "ON BANCO COMAFI CLASE XXIX"), 5003143)
        self.assertIsNone(monto_desde_aviso(COMAFI, "ON BANCO COMAFI CLASE XXX"))

    def test_ignora_circulacion_y_ofertas(self):
        texto = ("Clase 5: 2) Valor Nominal ofertado: US$8.810.354. 3) Valor Nominal a ser emitido : US$8.422.937. "
                 "14) Valor nominal total en circulación de la clase 5 luego de la emisión : US$28.422.937")
        self.assertEqual(monto_desde_aviso(texto, "ON PLAZA LOGISTICA CLASE 5 ADICIONALES"), 8422937)

    def test_monto_repetido_se_corrige_con_el_aviso(self):
        data = [fila(1, "XXVIII", 27727545), fila(2, "XXIX", 27727545)]
        controlar_montos(data, leer=lambda i: (monto_desde_aviso(COMAFI, i["titulo"]), COMAFI))
        self.assertEqual([x["monto_Adjudicado"] for x in data], [27727545, 5003143])
        self.assertTrue(all(x["monto_confirmado"] for x in data))
        self.assertFalse(any(x.get("monto_dudoso") for x in data))

    def test_monto_repetido_sin_aviso_queda_en_duda(self):
        data = [fila(1, "XXVIII", 27727545), fila(2, "XXIX", 27727545), fila(3, "XXX", 9000000)]
        controlar_montos(data, leer=lambda i: (None, ""))
        self.assertEqual([bool(x.get("monto_dudoso")) for x in data], [True, True, False])
        self.assertEqual(data[1]["monto_Adjudicado"], 27727545)

    def test_si_el_monto_de_a3_esta_en_el_aviso_no_lo_pisa(self):
        data = [fila(1, "XXVIII", 27877545)]
        controlar_montos(data, leer=lambda i: (27727545, COMAFI))
        self.assertEqual(data[0]["monto_Adjudicado"], 27877545)
        self.assertNotIn("monto_confirmado", data[0])

    def test_mismo_emisor_con_nombre_corto_y_largo(self):
        largo = "Compañía de Transporte de Energía Eléctrica en Alta Tensión Transener S.A."
        self.assertTrue(mismo_emisor_con_otro_nombre("Transener S.A.", largo))
        self.assertFalse(mismo_emisor_con_otro_nombre("Transba S.A.", largo))
        self.assertFalse(mismo_emisor_con_otro_nombre("Banco Galicia S.A.", "Banco Macro S.A."))


if __name__ == "__main__":
    unittest.main()
