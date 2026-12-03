import unittest

from GetData.GetDataFromA3 import clase_desde_titulo, elegir_aviso_resultado, tasa_desde_aviso

# Fragmento real del Aviso de Resultado de VMOS Clase 1 Adicionales (26/11/2026), como lo devuelve pypdf.
VMOS = """Obligaciones Negociables Clase 1 Adicionales denominadas, a ser suscriptas, integradas y pagaderas en D\ufffdlares
en Argentina, a tasa de inter\ufffds fija nominal anual de 6,25%, con vencimiento el 22 de septiembre de 2030
4. Valor Nominal de las Obligaciones Negociables a emitirse: US$66.345.627
5. Tasa de Inter\ufffds de las Obligaciones Negociables Clase 1 Adicionales: 6,25%.
6. Precio de Emisi\ufffdn: 98,66% del valor nominal.
12. Factor de prorrateo 61,3760%"""


class TasaAvisoResultadoTest(unittest.TestCase):
    def test_vmos_lee_la_tasa_del_punto_de_resultados(self):
        titulo = "ON CON RECURSO LIMITADO VACA MUERTA OIL SUR CLASE 1 ADICIONALES"
        self.assertEqual(clase_desde_titulo(titulo), "1")
        self.assertEqual(tasa_desde_aviso(VMOS, titulo), 6.25)

    def test_varias_clases_usa_la_del_titulo(self):
        texto = """Clase 5: Tasa de Interés de las Obligaciones Negociables Clase 5: 7,50%.
        Clase 6: Tasa de Interés de las Obligaciones Negociables Clase 6: 8,00%."""
        self.assertEqual(tasa_desde_aviso(texto, "ON YPF CLASE 6"), 8.0)
        self.assertEqual(tasa_desde_aviso(texto, "ON YPF CLASE 5"), 7.5)
        # Sin clase reconocible y con tasas distintas no adivina.
        self.assertIsNone(tasa_desde_aviso(texto, "ON YPF"))

    def test_ignora_tasas_variables(self):
        texto = "Tasa de Interés: TAMAR Privada más un Margen de Corte: 4,00%."
        self.assertIsNone(tasa_desde_aviso(texto, "ON ARCOR CLASE 9"))

    def test_respaldo_en_el_encabezado(self):
        texto = "a tasa de interés fija nominal anual del 9,75%, con vencimiento en 2028"
        self.assertEqual(tasa_desde_aviso(texto, "ON X CLASE 2"), 9.75)

    def test_elige_el_aviso_antes_que_el_resumen(self):
        archivos = [
            {"nombre": "2026-11-26 RESUMEN ON VACA MUERTA OIL SUR CLASE 1 ADICIONALES.pdf", "url": "a"},
            {"nombre": "MPA3-ANU-ON VMOS-Aviso de Suscripcion 24-11-26.pdf", "url": "b"},
            {"nombre": "MPA3-RES-ON VMOS-Aviso de Resultado 26-11-26.pdf", "url": "c"},
        ]
        self.assertEqual(elegir_aviso_resultado(archivos)["url"], "c")
        self.assertIsNone(elegir_aviso_resultado([archivos[1]]))
        # Cresud Clase LIII: "Aviso de Rdos".
        cresud = [
            {"nombre": "2026-08-26 RESUMEN ON CRESUD SERIE 36 CLASE LIII ADICIONALES.pdf", "url": "r"},
            {"nombre": "MPA3-RES-ON CRESUD CLASE LIII ADICIONALES-Aviso de Rdos 26-08-26.pdf", "url": "d"},
        ]
        self.assertEqual(elegir_aviso_resultado(cresud)["url"], "d")


if __name__ == "__main__":
    unittest.main()
