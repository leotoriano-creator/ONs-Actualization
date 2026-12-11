import importlib.util
import unittest
from datetime import date
from pathlib import Path

_spec = importlib.util.spec_from_file_location("pf", Path(__file__).parent / "GetData" / "PropuestasFlujos.py")
pf = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(pf)

# Fragmentos reales del Aviso de Suscripción de VMOS Clase 1 Adicionales (24/11/2026), con los cortes de pypdf.
VMOS = """Obligaciones Negociables Clase 1 Adicionales denominadas, a ser suscriptas, integradas y pagaderas en Dólares Estadounidenses
en Argentina, a tasa de interés fija nominal anual de 6,25%, con vencimiento el 22 de septiembre de 2030
Las Obligaciones Negociables Clase 1 Adicionales serán adicionales a las obligaciones negociables clase 1 originalmente ofrecidas mediante
el suplemento de fecha 15 de septiembre de 2026, emitidas con fecha 22 de septiembre de 2026 por un valor nominal de US$233.654.373
12) Fecha de Emisión y Liquidación: Será el 30 de noviembre de 2026.
23) Moneda de Denominación , Suscripción, Integración y Pago de las Obligaciones Negociables : Las Obligaciones
Negociables estarán denominadas en Dólares Estadounidenses.
Si en cualquier Fecha de Pago de Intereses y/o Fecha de Amortización, la Sociedad no tuviera acceso a Dólares Estadounidenses
podrá pagar en Pesos al tipo de cambio aplicable.
33) Fecha de Vencimiento: Será el 22 de septiembre de 2030 (la “Fecha de Vencimiento”).
34) Amortización: El capital de las Obligaciones Negociables será amortizado en un único pago en la Fecha de Vencimiento, es
decir, el 22 de septiembre de 2030 (la “Fecha de Amortización”).
35) Tasa de Interés: Las Obligaciones Negociables devengarán intereses a una tasa de interés fija nominal anual del 6,25% (la “Tasa
de Interés”).
36) Fechas de Pago de Intereses: Los intereses de las Obligaciones Negociables Clase 1 Adicionales se pagarán en forma trimestral,
por período vencido, en las siguientes fechas: 22 de marzo de 2027, 22 de junio de 2027, 22 de septiembre de 2027, 22 de dici embre
de 2027, 22 de marzo de 20 28, 22 de junio de 2028, 22 de septiembre de 2028, 22 de diciembre de 2028, 22 de marzo de 2029, 22 de
junio de 2029, 22 de septiembre de 2029, 22 de diciembre de 2029, 22 de marzo de 2030, 22 de junio de 2030, y en la Fecha de
Vencimiento, es decir, el 22 de septiembre de 2030 (cada una, una “Fecha de Pago de Intereses”).
38) Base de Cálculo para el Pago de los Intereses: Los intereses se computarán en base a cantidad real de días transcurridos sobre
un año de 365 días (trescientos sesenta y cinco) (cantidad real de días transcurridos/365).
45) Ley Aplicable: Las Obligaciones Negociables se regirán por, y serán interpretadas de conformidad con, las leyes de la República
Argentina.
"""

TITULO = "ON CON RECURSO LIMITADO VACA MUERTA OIL SUR CLASE 1 ADICIONALES"


class AvisoSuscripcionTest(unittest.TestCase):
    def test_vmos_hard_dollar_aunque_mencione_pesos_al_tipo_de_cambio(self):
        t = pf.interpretar_aviso(VMOS, TITULO)
        self.assertEqual((t["moneda"], t["tipoAjuste"], t["monedaPago"]), ("USD", "HARD_DOLLAR", "USD"))
        self.assertEqual(t["fechaEmision"], date(2026, 11, 30))
        self.assertEqual(t["vencimiento"], date(2030, 9, 22))
        self.assertEqual((t["tasa"], t["tipoTasa"]), (6.25, "FIJA"))
        self.assertEqual(t["base"], "ACT/365")
        self.assertEqual(t["ley"], "Nacional")
        self.assertEqual(len(t["fechasInteres"]), 15)
        self.assertEqual(t["frecuenciaMeses"], 3)
        self.assertEqual(t["capital"], {date(2030, 9, 22): 100.0})
        self.assertTrue(t["reapertura"])
        self.assertEqual(t["inicioDevengamiento"], date(2026, 9, 22))

    def test_vmos_cronograma_por_vn_100(self):
        item = {"id": -1086, "titulo": TITULO, "emisor": "VMOS S.A.", "fechaLiquidacion": "2026-11-30T03:00:00Z",
                "monto_Adjudicado": 66345627, "variableLicitar": "PRECIO", "valor_corte_num": 0.9866}
        p = pf.armar_propuesta(item, pf.interpretar_aviso(VMOS, TITULO), None)
        flujos = p["request"]["flujos"]
        self.assertEqual(len(flujos), 15)
        self.assertAlmostEqual(flujos[0]["interes"], 100 * 0.0625 * 181 / 365, places=6)
        self.assertAlmostEqual(flujos[1]["interes"], 100 * 0.0625 * 92 / 365, places=6)
        self.assertEqual(flujos[-1]["capital"], 100.0)
        self.assertTrue(all(abs(f["flujo"] - f["capital"] - f["interes"]) < 1e-9 for f in flujos))
        self.assertEqual(p["request"]["tyc"]["cuponFijoPct"], 0.0625)
        self.assertEqual(p["request"]["tyc"]["pagoInteres"], "Trimestral")
        self.assertEqual(p["request"]["maestro"]["precioEmision"], 98.66)
        self.assertIsNone(p["request"]["maestro"]["ticker"])
        self.assertTrue(any("Reapertura" in a for a in p["advertencias"]))

    def test_dolar_linked_por_el_encabezado(self):
        texto = """Obligaciones Negociables Clase 9 denominadas en Dólares Estadounidenses, a ser suscriptas, integradas y
        pagaderas en Pesos al Tipo de Cambio Aplicable, a tasa de interés fija del 0%.
        1) Fecha de Emisión y Liquidación: 5 de octubre de 2026.
        2) Fecha de Vencimiento: 5 de octubre de 2028.
        3) Amortización: en un único pago en la Fecha de Vencimiento.
        4) Tasa de Interés: 0,00% nominal anual.
        """
        t = pf.interpretar_aviso(texto, "ON ARCOR CLASE 9")
        self.assertEqual((t["moneda"], t["tipoAjuste"], t["monedaPago"]), ("ARS", "DLK", "ARS"))

    def test_amortizacion_en_cuotas_con_porcentaje(self):
        cuerpo = ("el capital se amortizara en tres cuotas: 33,33% el 15 de mayo de 2028, 33,33% el 15 de mayo de 2029 "
                  "y 33,34% el 15 de mayo de 2030")
        capital, tipo, avisos = pf.amortizacion(pf.plano(cuerpo), date(2030, 5, 15))
        self.assertEqual(tipo, "Amortizable")
        self.assertEqual(capital, {date(2028, 5, 15): 33.33, date(2029, 5, 15): 33.33, date(2030, 5, 15): 33.34})
        self.assertEqual(avisos, [])

    def test_genera_fechas_semestrales_si_no_vienen_listadas(self):
        texto = """1) Fecha de Emisión y Liquidación: 10 de diciembre de 2026.
        2) Fecha de Vencimiento: 10 de diciembre de 2028.
        3) Amortización: en un único pago en la Fecha de Vencimiento.
        4) Tasa de Interés: 7,50% nominal anual. Denominadas en Dólares Estadounidenses.
        5) Fechas de Pago de Intereses: los intereses se pagarán semestralmente, por período vencido.
        6) Base de Cálculo para el Pago de los Intereses: 30/360 (doce meses de 30 días).
        """
        t = pf.interpretar_aviso(texto, "ON YPF CLASE L")
        self.assertEqual(t["fechasInteres"], [date(2027, 6, 10), date(2027, 12, 10), date(2028, 6, 10), date(2028, 12, 10)])
        self.assertEqual(t["base"], "30/360")
        self.assertTrue(any("se generaron" in a for a in t["advertencias"]))

    def test_tarifa_dolar_linked_del_emisor_no_hace_linked_a_la_on(self):
        texto = ("Obligaciones Negociables Clase 1 denominadas, a ser suscriptas, integradas y pagaderas en Dólares "
                 "Estadounidenses en Argentina. Los tenedores tendrán recurso limitado a los cobros de la tarifa dólar "
                 "linked bajo los contratos de transporte.")
        self.assertEqual(pf.moneda_y_ajuste(pf.plano(texto))[1], "HARD_DOLLAR")

    def test_on_en_pesos_aunque_mencione_us(self):
        texto = ("Obligaciones Negociables Clase 7 denominadas, a ser suscriptas, integradas y pagaderas en Pesos a tasa "
                 "de interés fija. Programa por hasta US$ 1.000.000.000 en Dólares Estadounidenses.")
        self.assertEqual(pf.moneda_y_ajuste(pf.plano(texto)), (None, None, None))

    def test_cuotas_por_porcentaje_con_la_ultima_en_el_vencimiento(self):
        # Scania Clase 4, Aviso de Resultado.
        cuerpo = ("el capital sera amortizado en once cuotas: (i) la primera, por el 9% del capital de las obligaciones "
                  "negociables, el 8 de marzo de 2027; " +
                  "".join(f"(x) la siguiente, por el 9% del capital de las obligaciones negociables, el 8 de {m}; "
                          for m in ("junio de 2027", "septiembre de 2027", "diciembre de 2027", "marzo de 2028",
                                    "junio de 2028", "septiembre de 2028", "diciembre de 2028", "marzo de 2029",
                                    "junio de 2029")) +
                  "y (xi) la undecima, por el 10% del capital de las obligaciones negociables, en la fecha de vencimiento "
                  "de las obligaciones negociables, es decir, el 8 de septiembre de 2029.")
        capital, tipo, _ = pf.amortizacion(cuerpo, date(2029, 9, 8), date(2026, 9, 8))
        self.assertEqual(len(capital), 11)
        self.assertEqual(capital[date(2029, 9, 8)], 10.0)
        self.assertAlmostEqual(sum(capital.values()), 100.0)

    def test_cuotas_iguales_en_meses_desde_la_emision(self):
        # Crown Point Clase X.
        cuerpo = ("el capital sera amortizado en 8 (ocho) cuotas consecutivas, iguales y trimestrales, pagaderas en los "
                  "meses 15, 18, 21, 24, 27, 30, 33 y 36 contados desde la fecha de emision y liquidacion")
        capital, _, _ = pf.amortizacion(cuerpo, date(2029, 9, 3), date(2026, 9, 3))
        self.assertEqual(min(capital), date(2027, 12, 3))
        self.assertEqual(max(capital), date(2029, 9, 3))
        self.assertTrue(all(v == 12.5 for v in capital.values()))

    def test_resultado_de_varias_clases_lee_el_bloque_de_la_suya(self):
        # Comafi XXVI / XXVII: un bloque numerado por clase, con ticker e ISIN.
        res = ("se informan los resultados: Obligaciones Negociables Clase XXVI: 1. Emisora: Banco Comafi. "
               "7. Fecha de Vencimiento: 26 de agosto de 2027. 9. Tasa Aplicable: 3,50%. 15. Ticker: AFCRO. "
               "16. ISIN: AR0125130507. Obligaciones Negociables Clase XXVII: 1. Emisora: Banco Comafi. "
               "7. Fecha de Vencimiento: 26 de agosto de 2028. 9. Tasa Aplicable: 5,50%. 15. Ticker: AFCSO.")
        sus = "Obligaciones Negociables denominadas en Dólares Estadounidenses. Fecha de Emisión y Liquidación: 26 de agosto de 2026."
        t = pf.interpretar_aviso(sus, "ON BANCO COMAFI CLASE XXVII", res)
        self.assertEqual(t["vencimiento"], date(2028, 8, 26))
        self.assertEqual(t["ticker"], "AFCSO")
        self.assertEqual(pf.a3.tasa_desde_aviso(res, "ON BANCO COMAFI CLASE XXVII"), 5.5)
        self.assertEqual(pf.a3.tasa_desde_aviso(res, "ON BANCO COMAFI CLASE XXVI"), 3.5)

    def test_cada_clase_con_su_moneda(self):
        # Gastaldi Serie I: Clase I hard dollar, Clase II dólar linked; BST: XXX en UVA (se saltea), XXXI dólar MEP.
        gastaldi = ("ON PYME Serie I. CLASE I DENOMINADAS, A SER SUSCRIPTAS, INTEGRADAS Y PAGADERAS EN DÓLARES "
                    "ESTADOUNIDENSES EN LA REPÚBLICA ARGENTINA, A UNA TASA DE INTERÉS FIJA. CLASE II DENOMINADAS EN "
                    "DÓLARES ESTADOUNIDENSES, A SER SUSCRIPTAS E INTEGRADAS EN PESOS AL TIPO DE CAMBIO INICIAL Y "
                    "PAGADERAS EN PESOS AL TIPO DE CAMBIO APLICABLE.")
        self.assertEqual(pf.moneda_y_ajuste(pf.plano(gastaldi), "GASTALDI SERIE I CLASE I")[1], "HARD_DOLLAR")
        self.assertEqual(pf.moneda_y_ajuste(pf.plano(gastaldi), "GASTALDI SERIE I CLASE II")[1], "DLK")
        bst = ("OBLIGACIONES NEGOCIABLES CLASE XXX ADICIONALES DENOMINADAS EN UNIDADES DE VALOR ADQUISITIVO, A SER "
               "SUSCRIPTAS E INTEGRADAS EN PESOS AL VALOR UVA INICIAL. OBLIGACIONES NEGOCIABLES CLASE XXXI "
               "DENOMINADAS, A SER SUSCRIPTAS, INTEGRADAS Y PAGADERAS EN DÓLARES ESTADOUNIDENSES (DÓLAR MEP).")
        self.assertEqual(pf.moneda_y_ajuste(pf.plano(bst), "BST CLASE XXX ADICIONALES"), (None, None, None))
        self.assertEqual(pf.moneda_y_ajuste(pf.plano(bst), "BST CLASE XXXI")[1], "HARD_DOLLAR")

    def test_ticker_sale_del_punto_numerado_y_no_del_canje(self):
        res = ("mediante la entrega de las obligaciones negociables clase III (Código de Especie BYMA-A3 Mercados: "
               "MU32O - Código CVSA: 58363). Obligaciones Negociables Clase V Serie II: 1. Total de Órdenes: 7. "
               "7. Fecha de Vencimiento: 4 de diciembre de 2028. 12. Código de Especie: MU52O. 13. Código CVSA: 59999.")
        t = pf.interpretar_aviso("Denominadas en Dólares Estadounidenses.", "MUÑOZ CLASE V SERIE II", res)
        self.assertEqual(t["ticker"], "MU52O")

    def test_aviso_rectificatorio_va_ultimo(self):
        archivos = [{"nombre": "MP A3-RES-ON CGC CLASE 41 Aviso de Rdos Rectificatorio 04-09-26.pdf"},
                    {"nombre": "MP A3-RES-ON CGC CLASE 41 Aviso de resultados 02-09-2026.pdf"}]
        self.assertIn("02-09-2026", pf.a3.elegir_aviso_resultado(archivos)["nombre"])

    def test_tasa_variable_no_se_propone(self):
        self.assertEqual(pf.tasa_fija("tamar privada mas un margen de 3,00%")[1], "VARIABLE")

    # ------------------------------------------------------------------ ON en pesos

    def test_margen_del_aviso_y_de_a3(self):
        self.assertEqual(pf.margen_desde("10. margen aplicable : -1,50%. 11. fechas de pago"), -1.5)
        self.assertEqual(pf.margen_desde("margen de corte de la clase xx: 3,99%. 9. fecha"), 3.99)
        self.assertEqual(pf.margen_desde("margen diferencial de corte: 7,00%."), 7.0)
        self.assertEqual(pf.margen_desde("margen aplicable del 4,00%. 9) fechas"), 4.0)
        # La suscripción describe el margen sin número: no hay margen.
        self.assertIsNone(pf.margen_desde("margen aplicable: es la cantidad de puntos basicos a ser adicionado"))
        self.assertEqual(pf.margen_a3({"variableLicitar": "MARGEN", "valor_Corte": "MARGEN DE CORTE:  -0.5%"}), -0.5)
        self.assertIsNone(pf.margen_a3({"variableLicitar": "MARGEN", "valor_Corte": "MARGEN DE CORTE:  %"}))

    def test_referencia_de_la_on_en_pesos(self):
        self.assertEqual(pf.referencia_pesos("tasa tamar privada mas el margen aplicable"), "TAMAR")
        # Bizland: la describe sin nombrarla.
        self.assertEqual(pf.referencia_pesos("promedio de la tasa mayorista argentina para depositos"), "TAMAR")
        self.assertEqual(pf.referencia_pesos("", "tasa badlar bancos privados mas margen"), "BADLAR")
        self.assertEqual(pf.referencia_pesos("tna caucion aplicable mas 15 puntos"), "CAUCION")
        self.assertIsNone(pf.referencia_pesos("la tasa de referencia mas el margen aplicable"))

    def test_on_tamar_con_margen_negativo_y_cuotas(self):
        # Lodiser Clase I: aviso de resultado (la suscripción define la TAMAR), margen negativo, 3 cuotas.
        res = ("AVISO DE RESULTADO. 7. Fecha de Emisión y Liquidación: 25 de agosto de 2026. 8. Fecha de "
               "Vencimiento: 25 de agosto de 2028. 9. Fechas de Pago de Intereses: los intereses se pagarán "
               "trimestralmente en las siguientes fechas: 25 de noviembre de 2026, 25 de febrero de 2027, 25 de mayo "
               "de 2027, 25 de agosto de 2027, 25 de noviembre de 2027, 25 de febrero de 2028, 25 de mayo de 2028 y "
               "25 de agosto de 2028.\n10. Margen Aplicable : -1,50%.\n11. Fechas de Pago de Amortización : en 3 pagos: "
               "(i) 33% del valor nominal a ser realizado el 25 de febrero de 2028; (ii) 33% del valor nominal el 25 de "
               "mayo de 2028; y (iii) el 34% del valor nominal el 25 de agosto de 2028.\n12. Ticker: LDS1L.")
        sus = ("Obligaciones Negociables denominadas, integradas y pagaderas en Pesos, a tasa variable. "
               "Tasa de Interés: Tasa TAMAR Privada más el Margen Aplicable. Base de cálculo: cantidad real de días "
               "transcurridos/365.")
        item = {"id": -732, "titulo": "ON BAJO IMPACTO LODISER CLASE I", "emisor": "LODISER S.A.",
                "moneda": "ARS PESOS", "variableLicitar": "MARGEN", "valor_Corte": "MARGEN DE CORTE: -1.5%",
                "fechaLiquidacion": "2026-08-25T03:00:00Z", "monto_Adjudicado": 4_000_000_000}
        t = pf.interpretar_aviso(sus, item["titulo"], res)
        p = pf.armar_propuesta(item, t, None)
        r = p["request"]
        self.assertEqual(r["tipoInstrumento"], "ON_TAMAR")
        self.assertEqual(r["tyc"]["spreadTamar"], -0.015)
        self.assertEqual(r["tyc"]["pagoInteres"], "TRIMESTRAL")
        self.assertEqual(r["tyc"]["amortizacion"], "AMORTIZABLE")
        self.assertEqual(r["tyc"]["baseCalculo"], "ACT/365")
        self.assertEqual(r["maestro"]["instrumento"], "LODISER S.A. 2028 Tamar -1.50%")
        self.assertEqual(r["maestro"]["ticker"], "LDS1L")
        self.assertEqual([f["capital"] for f in r["flujos"]], [0, 0, 0, 0, 0, 33, 33, 34])
        # Los intereses de una ON TAMAR los proyecta el monitor.
        self.assertTrue(all(f["interes"] == 0 for f in r["flujos"]))

    def test_cuadro_de_pago_de_servicios(self):
        # SION Serie VI: cuadro con fechas dd-mm-aaaa, trimestral y después mensual con la amortización.
        texto = pf.plano("Cuadro de pago de servicios\nFechas de Pago de \nServicios de Capital \nPorcentaje de \n"
                         "Amortización \nFechas de Pago de \nServicios de Intereses \n  28-01-2027 \n  28-04-2027 \n"
                         "28-07-2027 25% 28-07-2027 \n28-08-2027 25% 28-08-2027 \n28-09-2027 25% 28-09-2027 \n"
                         "05-11-2027 25% 05-11-2027 \n \nLa fecha de este aviso es 05 de noviembre de 2026.")
        fechas, capital = pf.cuadro_servicios(texto)
        self.assertEqual(len(fechas), 6)
        self.assertEqual(capital, {date(2027, 7, 28): 25.0, date(2027, 8, 28): 25.0,
                                   date(2027, 9, 28): 25.0, date(2027, 11, 5): 25.0})

    def test_lista_de_fechas_de_amortizacion_sin_porcentaje(self):
        # Colgas: "9. Fechas de Amortización: 29 de enero de 2027, ..." -> cuotas iguales, con aviso.
        cap, tipo, av = pf.amortizacion("29 de enero de 2027, 29 de abril de 2027, 29 de julio de 2027 y "
                                        "29 de octubre de 2027.", date(2027, 10, 29))
        self.assertEqual(tipo, "Amortizable")
        self.assertEqual(sorted(cap.values()), [25.0, 25.0, 25.0, 25.0])
        self.assertTrue(av)

    def test_anual_de_la_tasa_no_es_la_periodicidad(self):
        self.assertIsNone(pf.frecuencia_meses("a una tasa variable anual equivalente a la tamar"))
        self.assertEqual(pf.frecuencia_meses("los intereses se pagaran en forma anual"), 12)
        self.assertEqual(pf.frecuencia_meses("seran pagados trimestralmente"), 3)

    def test_pago_unico_de_intereses_al_vencimiento(self):
        sus = ("17) Fecha de Vencimiento: será en la fecha en que se cumplan 12 (doce) meses contados desde la Fecha "
               "de Emisión. 22) Fechas de Pago de Intereses: los intereses serán pagaderos en un único pago, por "
               "período vencido, en la Fecha de Vencimiento.")
        t = pf.interpretar_aviso(sus, "ON DQD SERIE I", "", date(2026, 8, 27))
        self.assertEqual(t["fechasInteres"], [date(2027, 8, 27)])

    def test_vencimiento_sin_dos_puntos_en_el_bloque_de_la_clase(self):
        # Arcor: clase 7 en dólares a 36 meses y clase 8 en pesos a 18, un bloque por clase sin ":" en los rótulos.
        sus = ("Términos particulares de las Obligaciones Negociables Clase 7\n1. Moneda dólares.\n"
               "7. Fecha de Vencimiento de la Clase 7 el día en que se cumplan 36 meses contados desde la Fecha de "
               "Emisión.\nTérminos particulares de las Obligaciones Negociables Clase 8\n1. Moneda pesos.\n"
               "6. Fecha de Vencimiento de la Clase 8 el día en que se cumplan 18 meses contados desde la Fecha de "
               "Emisión.\n10. Fechas de Pago de Intereses de la Clase 8 Los intereses serán pagados trimestralmente.")
        t = pf.interpretar_aviso(sus, "ON ARCOR CLASE 8", "", date(2026, 10, 5))
        self.assertEqual(t["vencimiento"], date(2028, 4, 5))
        self.assertEqual(t["frecuenciaMeses"], 3)
        self.assertEqual(pf.interpretar_aviso(sus, "ON ARCOR CLASE 7", "", date(2026, 10, 5))["vencimiento"],
                         date(2029, 10, 5))


class OnPymeTest(unittest.TestCase):
    """Las ON PyME (bajo o mediano impacto) quedan en A3 para los totales, pero no se les proponen flujos."""

    def _item(self, id_, tipo, titulo):
        return {"id": id_, "tipo": tipo, "titulo": titulo, "valor_Corte": "8,50%", "monto_Adjudicado": 1_000_000,
                "fechaLiquidacion": "2026-12-01T00:00:00Z"}

    def test_reconoce_pyme_por_tipo_o_titulo(self):
        self.assertTrue(pf.es_pyme(self._item(1, "Privada - ON/VCP BAJO IMPACTO", "ON BAJO IMPACTO TOSTEX SERIE I")))
        self.assertTrue(pf.es_pyme(self._item(2, "Privada - ON/VCP MEDIANO IMPACTO", "ON MEDIANO IMPACTO PROMEDON SERIE II")))
        self.assertTrue(pf.es_pyme(self._item(3, "Privada - ON VS/SVS", "ON BAJO IMPACTO SVS SUMATORIA CLASE IX")))
        self.assertTrue(pf.es_pyme(self._item(4, "Privada - ON", "ON PYME CNV GARANTIZADA VITALCAN SERIE I")))
        self.assertFalse(pf.es_pyme(self._item(5, "Privada - ON", "ON GENNEIA CLASE L")))
        self.assertFalse(pf.es_pyme(self._item(6, "Privada - ON VS/SVS", "ON GENNEIA CLASE L")))

    def test_candidatas_saltea_las_pyme(self):
        import pandas as pd
        df = pd.DataFrame([
            self._item(10, "Privada - ON", "ON GENNEIA CLASE L"),
            self._item(11, "Privada - ON/VCP BAJO IMPACTO", "ON BAJO IMPACTO AUTOFERRO SERIE I"),
            self._item(12, "Privada - ON/VCP MEDIANO IMPACTO", "ON MEDIANO IMPACTO CHAMICAL SOLAR I SERIE I"),
        ])
        ids = [int(i["id"]) for i in pf.candidatas(df, hoy=date(2026, 12, 11))]
        self.assertEqual(ids, [10])


if __name__ == "__main__":
    unittest.main()
