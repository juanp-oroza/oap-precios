# Precios mayoristas diarios de productos agropecuarios en Bolivia (OAP)

**Base de datos de precios mayoristas diarios de 51 productos agropecuarios y agroindustriales
en 10 ciudades de Bolivia, construida a partir de los boletines en PDF del Observatorio
Agroambiental y Productivo (OAP) y actualizada automáticamente cada día hábil.**

El OAP publica un boletín en PDF por día hábil, y cada uno trae la semana en curso (de lunes a viernes).
Los datos no se pueden descargar como serie de tiempo. Este proyecto descarga los boletines,
lee sus tablas y las convierte en un CSV en formato largo, listo para análisis.

| | |
|---|---|
| **Boletines procesados** | 233 (enero – diciembre 2026) |
| **Cobertura con precios** | Santa Cruz: 5-ene-2026 → hoy · La Paz: 19-may-2026 → hoy · El Alto, Tarija, Sucre, Potosí, Oruro, Cobija y Trinidad: 20-jul-2026 → hoy · Cochabamba: 4-ago-2026 → hoy (regular desde el 17-ago) |
| **Frecuencia** | Diaria (días hábiles) |
| **Actualización** | Automática, de lunes a viernes a las 19:40 (hora de Bolivia), vía GitHub Actions; la PC baja los datos a las 02:15 (tarea `\Scraping\OAP sincronizar`) |
| **Fuente original** | Ministerio de Producción Sostenible, Medio Ambiente y Agua – OAP, [oap.produccion.gob.bo](https://oap.produccion.gob.bo/boletin-diario-page/) |
| **Autor** | Juan Pablo Oroza Zambrana |

---

## Contenido

| Archivo | Unidad de observación | Filas* | Contenido |
|---|---|---:|---|
| `data/precios_diarios.csv` | día × ciudad × producto | 63.444 | Precio mayorista en bolivianos |
| `data/productos.csv` | producto × unidad | 54 | Catálogo: categoría, unidad de venta, periodo y ciudades con dato |
| `data/raw/*.csv` | registro del boletín | — | Contenido de cada boletín tal como viene en el PDF, sin consolidar |
| `data/registro_descargas.csv` | boletín | — | Boletines procesados, estado (`ok`, `404`, `error`) y número de registros |
| `OAP_precios.xlsx` | — | — | Datos largos más una hoja por ciudad (fechas en filas, productos en columnas) |

\* Al 4 de diciembre de 2026.

### Diccionario de `precios_diarios.csv`

| Variable | Descripción |
|---|---|
| `fecha` | Día al que corresponde el precio (AAAA-MM-DD) |
| `ciudad` | LA PAZ, SANTA CRUZ, EL ALTO, COCHABAMBA, TARIJA, SUCRE, POTOSI, ORURO, COBIJA, TRINIDAD |
| `categoria` | TUBERCULOS - RAICES, HORTALIZAS, FRUTAS, CARNES - HUEVOS, GRANOS - AGROINDUSTRIALES |
| `producto` | Producto y su característica, tal como aparece en el boletín (p. ej. `Papa Desiree (Mediana)`) |
| `unidad` | Unidad de venta mayorista: `1 @` (arroba), `1 qq.` (quintal), `100 unid.`, `1 Kg.`, `Caja 21 Kg.`, etc. |
| `precio_bs` | Precio mayorista en bolivianos por esa unidad. Vacío = "n.s.r." (no se registró) |
| `boletin` | Boletín del que se tomó el dato |

**Categorías y productos:** tubérculos y raíces (papa Desiree, papa Huaycha, yuca), hortalizas (ajo,
ají, arveja, cebolla, haba, locoto, choclo, nabo, pimentón, tomate, vainita, zanahoria, zapallo), frutas
(banana, limón, manzana, palta, papaya, piña, plátano), carnes y huevos (pollo, cerdo, res, huevo,
pacú, sábalo) y granos y agroindustriales (aceite, arroz, azúcar, café, chuño, fideo, fréjol, harina,
manteca, maní, maíz, quinua, sorgo, soya, trigo, tunta).

---

## Metodología

1. **Descarga.** El script recorre el listado paginado del OAP, identifica los PDF
   `BOLETIN_DIARIO_AAAA-MM-DD.pdf` y descarga solo los nuevos. `registro_descargas.csv` evita repetir descargas.
2. **Extracción.** Cada página del PDF trae dos ciudades lado a lado. Para cada ciudad hay una columna por día de la
   semana y otra con la variación semanal, que se descarta. Con `pdfplumber`, cada valor se asigna a su día según su
   posición horizontal, tomando como referencia la fila de fechas del encabezado. Así el lector funciona con el
   formato de 1 página (enero–julio) y con el de 5 páginas (desde el 20 de julio).
3. **Normalización.** Se interpretan los separadores de miles (`1.050.00` → 1050), se unifican los nombres de ciudad
   (`POTOSÍ` → `POTOSI`) y las variantes de unidad (`@` → `1 @`, `kg.` → `1 Kg.`).
4. **Consolidación.** Un mismo día aparece en todos los boletines posteriores de esa semana. Para cada
   (fecha, ciudad, producto) se toma el boletín **más reciente** que tenga dato.

---

## Limitaciones conocidas

- **Filas sin precio al inicio:** los boletines de enero a julio traen solo La Paz y Santa Cruz, y en esos
  boletines La Paz figura como "n.s.r." (no se registró) en todas las columnas hasta el 18 de mayo de 2026.
  Desde el 20 de julio se suman las otras 8 ciudades, pero Cochabamba también figura como "n.s.r." hasta el
  4 de agosto. El CSV conserva esas filas con `precio_bs` vacío porque así vienen en el PDF. Para series de
  tiempo, usa cada ciudad desde su fecha de inicio (tabla de arriba) o descarta las filas sin precio.
  En total, el 22% de las observaciones son "n.s.r.". Los boletines del 1 y 2 de enero, 1 de mayo y 4 y 5 de junio
  figuran en el listado, pero el servidor responde 404.
- **Cambios de unidad:** algunos productos cambiaron de unidad durante el año: el tomate pasó de `Caja 21 Kg.`
  a `Kg.`, el aceite envasado de `12 Unid. (900 c.c.)` a `Botella 900 cc.` y la harina importada de
  `SACO 50 Kg.` a `SACO 46 Kg.`. **Filtra siempre por `producto` y `unidad`** antes de armar una serie.
- **Vacíos de diciembre de 2026 (auditoría del 21-dic):** desde el boletín del 11-dic, el OAP marca "n.s.r."
  28 combinaciones de producto y ciudad que antes cotizaba (sábalo en 8 ciudades; café molido, pacú, soya, trigo,
  tunta, sorgo, maíz y otros en Cobija, Trinidad, Potosí, Sucre, Oruro y Tarija). Por eso el vacío diario pasó de
  ~3,5% a ~9%. Además, Tarija el 15-dic y Cobija el 18-dic vienen enteras en "n.s.r.", y eso lleva esos días a
  18,6% y 17,3%. Se comparó celda por celda con los PDF y se reprocesaron los boletines del 11 al 18-dic: el lector
  no tiene errores, los vacíos están en la fuente. El boletín del 11-dic también borró precios de esas
  combinaciones para el 7–10-dic que el del 10-dic sí traía; el CSV conserva esos valores, porque para cada día usa
  el boletín más reciente que tenga dato.
- **Archivos con sufijo:** cuando el OAP vuelve a subir un boletín, WordPress le agrega `-1`, `-2`, `-3`… al
  nombre (por ejemplo `BOLETIN_DIARIO_2026-12-16-3.pdf` es la cuarta subida del 16-dic). El listado enlaza
  siempre la última, y esa es la que se descarga.
- **Errores de la fuente:** hay valores atípicos que vienen así en el PDF original. Por ejemplo, el huevo en Oruro
  aparece a Bs 9.900–10.200 por 300 unidades la semana del 17 al 21 de agosto de 2026, cuando lo normal es ~Bs 300.
  No se corrigen.
- **Primera carga:** los datos iniciales (hasta el 4-dic-2026) se extrajeron con el mismo método de posiciones
  desde el navegador, y para los días repetidos se pudo tomar un boletín de la misma semana que no es el último.
  Para rehacer todo con el script, borra `data/raw` y `data/registro_descargas.csv` y ejecuta
  `python oap_precios.py --historico`.
- Ante cualquier diferencia, **prevalecen los boletines oficiales del OAP**.

---

## Uso

Requiere Python 3.10 o superior.

```
pip install -r requirements.txt

python oap_precios.py               # boletines nuevos (uso diario)
python oap_precios.py --historico   # recorre todo el listado
python oap_precios.py --reprocesar  # vuelve a leer los PDF de data/pdf (sin internet)
python oap_precios.py --consolidar  # solo regenera el CSV y el Excel desde data/raw
python oap_precios.py --reintentar  # vuelve a probar los boletines que dieron 404
python oap_precios.py --desde 2026-12-11   # vuelve a descargar y leer los boletines desde esa fecha
python oap_precios.py --sincronizar        # solo git pull y revisión de status.json (tarea de Windows)
```

El servidor del OAP se satura si se le piden muchos PDF seguidos. Por eso el script espera 1,5 s entre descargas.

### Monitoreo

Al final de cada corrida el script escribe `status.json` (UTF-8) con `ultima_ejecucion_inicio`,
`ultima_ejecucion_fin`, `estado` (`ok` / `parcial` / `error`), `registros_obtenidos` (registros leídos de los
boletines nuevos), `fecha_dato_mas_reciente` (última fecha con precio en el CSV), `campos_faltantes_o_nulos` y
`mensaje_error`. `campos_faltantes_o_nulos` siempre trae el % de `precio_bs` vacío en la última fecha, con la
mediana de los 20 días hábiles anteriores como referencia (por ejemplo `precio_bs: 17.3% vacío el 2026-12-18 (88 de
510; mediana 20 días previos 9.2%)`). Es `parcial` si un boletín dio 404, error o vino sin datos, si falta un campo
crítico, si `precio_bs` está vacío en más del 15% de la última fecha, si una ciudad no trae ningún precio o no aparece
ese día, o si el dato más reciente tiene más de 7 días; en ese último caso el script sale con código 2. Una falla sale con código 1. El log va a `logs/oap_precios.log` (rotativo, UTF-8).

Además, si el dato más reciente es anterior al último día hábil (sin contar hoy), el estado es `parcial` con el
mensaje `falta el boletín de AAAA-MM-DD`, que aclara si el OAP todavía no lo publicó. El script no conoce los
feriados, así que un feriado también aparece como día faltante.

### Corrida automática

El scraper corre en **GitHub Actions** (`.github/workflows/actualizar.yml`) de lunes a viernes a las 19:40, aunque
GitHub suele atrasar varias horas las corridas programadas. El bot guarda los datos y `status.json` en el repo.

En la PC, la tarea **`\Scraping\OAP sincronizar`** del Programador de tareas corre todos los días a las 02:15
`oap_precios.py --sincronizar`, que hace `git pull --ff-only` y revisa el `status.json` del bot sin modificarlo.
Sale con código 1 si falla el pull o el bot está en `error`, y con código 2 si el bot no corrió cuando debía. Deja
su resultado en `logs/ultima_sincronizacion.json` y `logs/sincronizar.log`. Para registrarla (una sola vez):

```
cd "C:\Users\juanp\.06 Datos y código\Data sets\Scraping\OAP"
powershell -ExecutionPolicy Bypass -File registrar_tarea.ps1
```

Para probarla sin esperar: `Start-ScheduledTask -TaskPath "\Scraping\" -TaskName "OAP sincronizar"`. Necesita que
la sesión de Windows esté iniciada, aunque puede estar bloqueada. Si tienes cambios sin subir en archivos del repo,
el pull falla: súbelos o descártalos primero.

`python oap_precios.py --registrar` agrega o actualiza la entrada `oap-precios` en
`..\scrapers_registry.json`, sin tocar las de los otros scrapers.

Ejemplo en Python:

```python
import pandas as pd

df = pd.read_csv("data/precios_diarios.csv", parse_dates=["fecha"])
papa = df[(df.producto == "Papa Huaycha o Imilla (Mediana)") & (df.unidad == "1 @")]
papa.pivot(index="fecha", columns="ciudad", values="precio_bs").plot(title="Papa Huaycha (Bs/arroba)")
```

---

## Posibles aplicaciones

- Dispersión de precios entre ciudades e integración de mercados (ley de un solo precio).
- Transmisión de shocks: bloqueos de carreteras, escasez de combustible, heladas o sequías.
- Inflación de alimentos de alta frecuencia frente al IPC del INE.
- Márgenes entre zonas productoras (Santa Cruz, Cochabamba) y zonas de consumo (La Paz, El Alto, Oruro).
- Efecto del tipo de cambio y de la brecha cambiaria sobre los precios de productos importados (harina, aceite).

---

## Cómo citar

> Oroza Zambrana, J. P. (2026). *Precios mayoristas diarios de productos agropecuarios en Bolivia (OAP)* [Base de datos].
> GitHub. Fuente original: Observatorio Agroambiental y Productivo, Ministerio de Producción Sostenible, Medio Ambiente y Agua.

## Licencia

- Código (`*.py`): MIT.
- Datos (`data/`, `OAP_precios.xlsx`): CC BY 4.0, citando al autor y al OAP como fuente original.

Este proyecto es independiente y no está afiliado al Ministerio ni al OAP.
