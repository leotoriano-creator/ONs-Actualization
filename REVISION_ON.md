# Revisión diaria de ON nuevas (la hace Claude)

Al cierre de cada día hábil, Claude revisa las ON corporativas que liquidaron en A3 y todavía no están en el
monitor. Para cada una arma la ficha completa (TyC + cronograma) y la manda como **propuesta** a Estación de
carga. Un admin la aprueba: nada se carga solo. El aviso lo ven sólo los admins.

La regla es una sola: **todos los datos tienen que salir de los avisos y cerrar perfecto.** Ante la duda, no se
adivina: se relee el aviso.

## Pasos

```bash
pip install -r requirements.txt
python GetData/GetDataFromA3.py                 # baja las licitaciones de A3 (MAE)
python GetData/RevisionClaude.py preparar        # deja revision/<a3Id>/ para cada ON pendiente
```

Para cada carpeta `revision/<a3Id>/`:

1. Leé `a3.json` (lo oficial de A3: título, moneda, liquidación, vencimiento, monto, variable licitada y corte),
   `mae_emision.json` (la emisión en MAE: especie = ticker, ISIN, calificación, ley; null si MAE no la lista,
   como pasa con muchas PyME), `lector.json` (lo que armó el lector automático, puede estar mal o en null) y `controles.txt`.
2. Leé **los PDFs completos** con la herramienta Read (`aviso_de_suscripcion.pdf` y `aviso_de_resultado.pdf`;
   pueden ser escaneados: miralos como imagen). Los `.txt` son sólo el texto extraído, pueden venir cortados.
3. Escribí `revision/<a3Id>/terminos.json` con los términos de **la clase/serie del título de A3** (formato abajo).
4. `python GetData/RevisionClaude.py armar <a3Id>`: arma la ON con el código del lector y corre los controles.
   Si algo falla, volvé a los avisos, corregí `terminos.json` y repetí. Revisá también el cronograma que imprime
   (fechas, VR, capital, intereses) contra el aviso, aunque los controles pasen.
5. `python GetData/RevisionClaude.py enviar <a3Id>` cuando todos los controles pasan y no quedan dudas.
6. Si después de agotar todo (ver "Dudas") queda algo sin resolver: `enviar <a3Id> --con-dudas`. Los admins lo
   ven como pop-up en la app y lo resuelven al aprobar.

Al final, un resumen: cuántas se mandaron, cuáles con dudas (y cuáles), cuáles no y por qué.

## Dudas

El objetivo es que quede perfecto **sin** ayuda: una duda es el último recurso, no un atajo.

1. Antes de declarar una duda, agotá todo: releé los dos avisos completos (incluidas tablas, notas al pie y
   anexos), `mae_emision.json`, el prospecto o suplemento si el aviso lo cita, y recién después internet (BYMA,
   CNV/AIF, la web del emisor o de los colocadores).
2. `dudas` es **sólo** lo que un admin tiene que decidir o completar. Lo que resolviste con una fuente no es una
   duda: va en `cambios` con la cita (por ejemplo, el sector según la actividad del emisor).
3. Cada duda dice qué falta o qué no cierra, dónde buscaste y, si hay dos cifras, cuál dice cada fuente con la
   cita. Ejemplo: "Tasa: el Aviso de Resultado dice «Tasa Aplicable: 7,00%» y A3 informa corte 2,00%; usé 7%."
4. Ticker, ISIN o calificación que todavía no aparecen: MAE suele publicarlos unos días después. `enviar` no
   deja mandarlos con dudas hasta 3 días hábiles después de la liquidación; antes, quedan para la corrida
   siguiente (que los vuelve a buscar). Pasado el plazo, se mandan con `--con-dudas` y el admin los completa.
5. Lo que esperar no arregla (una tasa o un vencimiento que no cierran con A3, un cronograma raro), si ya
   releíste todo y la duda sigue, se manda con `--con-dudas` sin esperar.

## Reglas

- **Las ON PyME no se revisan.** Las de bajo o mediano impacto (o con "PYME" en el título) quedan en A3 para
  los totales emitidos, pero no llevan flujos, ticker ni ISIN, y no se mandan al monitor: `preparar` las saltea y
  `enviar` las rechaza. No las propongas ni declares dudas sobre ellas.
- **No hay apuro.** La corrida puede tardar lo que haga falta; lo único que importa es que no haya errores.
  Antes de `enviar`, volvé a comparar campo por campo la propuesta que imprime `armar` contra los avisos:
  ticker, ISIN, emisión, vencimiento, tasa o margen, base, cada fecha de pago, cada amortización y el VR.
  Si algo no lo podés confirmar con una cita, no se manda.
- **La tasa y el margen salen del aviso**, no de A3. Si no coinciden con el corte que informa A3, el control lo
  marca: releé el Aviso de Resultado. Si el aviso confirma su cifra, citalo en `dudas` y mandala con
  `--con-dudas`; si no queda claro cuál es la correcta, también va con `--con-dudas`, explicando las dos.
- **Una clase por vez.** Un aviso puede traer varias clases: usá sólo la del título de A3. No mezcles fechas,
  tasas ni montos de otra clase.
- **El Aviso de Resultado manda** sobre el de Suscripción: tasa o margen de corte, vencimiento, fechas
  definitivas, ticker, ISIN, monto emitido. A3 es la fuente oficial de la moneda, la liquidación y el monto.
- **Ticker obligatorio.** Buscalo en el Aviso de Resultado y en el de Suscripción ("Código de especie",
  "Ticker", "Código BYMA/MAE/A3"). ISIN, calificación y sector también salen de ahí (la calificación suele estar
  en la Suscripción: "calificado ... AA+.ar por Moody's", "AA(arg) por FIX"). Si no figuran en los avisos, usá
  `mae_emision.json` (es el registro oficial de la emisión en MAE). Sólo si tampoco está, buscalos en internet
  (BYMA, CNV/AIF, la web del emisor o de los colocadores) y anotá la fuente en `cambios`. Si no hay ticker en
  ningún lado, se sigue buscando en las corridas siguientes (ver "Dudas", punto 4). Si el aviso y MAE no
  coinciden, los controles lo marcan: releé y explicá cuál es el correcto.
- **Lo que ya está cargado no se propone.** `preparar` saltea las ON cuya emisión de MAE ya está en el monitor
  (quedan en `revision/ya_cargadas.json`) y el control frena cualquier propuesta con un ticker o ISIN ya cargado
  (`revision/on_cargadas.json`); `enviar` no la manda nunca. Las reaperturas (ADICIONALES) sí se proponen: comparten
  ticker con la original. Contalas en el resumen como "ya cargadas".
- **Sector: el mismo que ya usa el monitor.** Si el emisor ya tiene ON cargadas, `sector_monitor.json` trae el
  sector con el que la app lo muestra: usá ése, aunque vos lo clasificarías distinto (el control lo exige). Si es un
  emisor nuevo, elegilo de la lista de abajo mirando cómo están clasificadas en `revision/sectores_monitor.json`
  las empresas que hacen lo mismo (si los bancos y financieras están como Finanzas, otro banco también; si las
  petroleras están como Petróleo y Gas, otra petrolera también). Anotá en `cambios` con qué empresas comparaste.
  Si el monitor tiene al emisor con dos sectores distintos, es una duda para el admin.
- **Nada inventado.** Si un dato no está, `null` y explicalo en `dudas`. Cada dato que cambies o completes
  respecto del lector va en `cambios` con la cita textual (o la URL).
- **El cronograma no se calcula a mano:** lo arma `armar` desde las fechas, amortizaciones, tasa y base.
- Si un control falla y el aviso realmente dice eso (por ejemplo A3 informa mal el vencimiento), explicalo en
  `dudas` con la cita y mandala con `enviar <a3Id> --con-dudas`: el admin lo ve en el pop-up.
- Las UVA y las de pesos a tasa fija, BADLAR o caución se arman igual; quedan marcadas porque el monitor todavía
  no tiene familia para ellas.

## terminos.json

```json
{
  "legible": true,
  "clase": "Clase L",
  "ticker": "XX00O",                  // EJEMPLO: nunca copies estos valores, salen del aviso o de MAE
  "isin": "AR0000000000",
  "moneda": "USD",                    // USD | ARS | UVA (la de A3)
  "tipoAjuste": "HARD_DOLLAR",        // HARD_DOLLAR | DLK | PESOS | UVA
  "monedaPago": "USD",                // USD | ARS
  "ley": "Nacional",                  // Nacional | Nueva York | Otra
  "fechaEmision": "2026-11-05",       // emisión y liquidación de esta clase
  "inicioDevengamiento": "2026-11-05",// en una reapertura, la de las originales si así lo dice el aviso
  "vencimiento": "2029-11-05",
  "tipoTasa": "FIJA",                 // FIJA | ESCALONADA | VARIABLE (TAMAR/BADLAR + margen) | CERO
  "tramosTasa": [{"desde": "2026-11-05", "tasaPct": 6.25}],  // FIJA: uno; ESCALONADA: uno por cambio; VARIABLE: []
  "referencia": null,                 // TAMAR | BADLAR | CAUCION | OTRA | null
  "margenPct": null,                  // margen sobre la referencia, en puntos: -1,50% = -1.5
  "base": "30/360",                   // 30/360 | ACT/365 | ACT/ACT | ACT/360
  "fechasInteres": ["2027-05-05", "2027-11-05", "2028-05-05", "2028-11-05", "2029-05-05", "2029-11-05"],
  "amortizaciones": [{"fecha": "2029-11-05", "pct": 100}],   // % del VN original; suman 100
  "reapertura": false,
  "emisionOriginales": null,
  "calificacion": "AA(arg)",
  "sector": "Electricidad",           // uno de: Petróleo y Gas, Electricidad, Gas, Finanzas, Real Estate,
                                      // Agroindustria, Alimentos y Bebidas, Consumo, Materiales, Construcción,
                                      // Infraestructura, Telecomunicaciones, Industria, Tecnología, Salud,
                                      // Entretenimiento, Diversificado
  "cambios": [{"campo": "cupón", "antes": "vacío", "despues": "6,25%", "cita": "Tasa de Corte: 6,25%"}],
  "dudas": []
}
```

Fechas en AAAA-MM-DD; porcentajes en puntos (6,25% = 6.25). `fechasInteres` lleva todas las fechas de pago de
intereses, incluida la del vencimiento; si el aviso sólo da la periodicidad, generalas desde el vencimiento hacia
atrás. Los comentarios `//` son explicación: el archivo real es JSON sin comentarios.
