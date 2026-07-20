# WKO Firmen Scraper

Extrae el directorio de empresas de un rubro de la Cámara de Comercio austriaca
([firmen.wko.at](https://firmen.wko.at)) y lo vuelca a un CSV listo para Excel.

## Instalación

```bash
pip install -r requirements.txt
```

## Uso

```bash
# Rubro por defecto: chemieprodukteabfüllung
python wko_scraper.py

# Otro rubro, con salida personalizada
python wko_scraper.py bäckerei -o baecker.csv

# Solo datos del listado (rápido, sin visitar cada ficha)
python wko_scraper.py chemieprodukteabfüllung --no-detail
```

El `término` es el mismo slug que aparece en la URL del rubro en firmen.wko.at
(p. ej. `https://firmen.wko.at/chemieprodukteabfüllung` → `chemieprodukteabfüllung`).

## Modo masivo: todas las Branchen (reanudable)

Scrapea **todas** las categorías del índice
[`branchen.aspx`](https://firmen.wko.at/branchen.aspx) (~900 categorías únicas):

```bash
# Todas las categorías, con detalle completo, a la carpeta output/
python wko_scraper.py --all-branchen

# Prueba acotada (solo 3 categorías) y sin detalle (rápido)
python wko_scraper.py --all-branchen --limit 3 --no-detail

# Al terminar, fusionar todo en output/master.csv
python wko_scraper.py --all-branchen --merge
```

Genera en la carpeta de salida (`output/` por defecto):

- `<slug>.csv` — un CSV por categoría (mismas columnas que el modo simple + dos al
  frente: `category_slug`, `category_name`).
- `_categories.json` — índice de categorías descubierto (se cachea; usar
  `--refresh-categories` para regenerarlo).
- `_progress.json` — estado de avance (`completed` / `failed`).
- `_detail_cache.json` — caché de fichas de detalle por empresa (evita re-descargar
  empresas que aparecen en varias categorías).
- `master.csv` — todo junto (solo con `--merge`).

**Reanudable**: cada categoría se marca como completada solo tras escribir su CSV
(escritura atómica). Si el proceso se corta (Ctrl-C, caída de red, apagón), basta con
**volver a lanzar el mismo comando**: salta las categorías ya completas, reintenta las
que fallaron y continúa. Es seguro interrumpir en cualquier momento.

> ⚠️ **Escala**: con `--all-branchen` y detalle completo son potencialmente decenas de
> miles de empresas, cada una con un request extra. Con los límites de velocidad del
> sitio (429 / cierres de conexión) puede tardar **horas o días**. Está pensado para
> correr por tandas gracias a la reanudación. Para ir más rápido usa `--no-detail`.

### Opciones

| Flag | Descripción | Default |
|---|---|---|
| `term` | Rubro/término de búsqueda (posicional; modo simple) | `chemieprodukteabfüllung` |
| `-o, --output` | Ruta del CSV de salida (modo simple) | `<term>.csv` |
| `--no-detail` | No visitar las fichas de detalle (solo listado) | desactivado |
| `--delay` | Pausa base entre requests (segundos) | `1.0` |
| `--max-pages` | Límite de "páginas" (clicks de *Mehr laden* + 1) | sin límite |
| `--all-branchen` | Scrapear todas las categorías del índice (reanudable) | desactivado |
| `--output-dir` | Carpeta de salida del modo masivo | `output` |
| `--merge` | Fusionar todos los CSV en `master.csv` al terminar | desactivado |
| `--limit` | Modo masivo: procesar solo N categorías (pruebas) | sin límite |
| `--refresh-categories` | Re-descargar el índice de categorías | desactivado |

### Proxy (opcional)

```bash
export WKO_PROXY="http://usuario:clave@host:puerto"
python wko_scraper.py
```

## Salida (CSV)

- Separador `;` y codificación **UTF-8 con BOM** → se abre directo en Excel AT/DE
  con las columnas separadas y los umlauts (ä/ö/ü) correctos.
- **Formato largo: una fila por Berechtigung (Gewerbeberechtigung).** Una empresa
  con varias autorizaciones aparece en varias filas, con los datos de la empresa
  repetidos y las tres columnas de Berechtigung distintas en cada fila. Las
  empresas sin Berechtigungen ocupan una sola fila con esos campos vacíos.
- Como se parte del listado, una empresa con varias **sucursales** también genera
  varias filas base (sin deduplicar).

Columnas:

`name; firmenname; description; phone; email; website; street; plz; city;
uid_nummer; gln; firmenbuchnummer; rechtsform; geschaeftsfuehrer;
berechtigung_titel; gisa_zahl; gewerbewortlaut; firmaid; detail_url`

- `name` es el título del listado; `firmenname` es el nombre oficial de la ficha
  de detalle (suelen coincidir).
- `berechtigung_titel` / `gisa_zahl` / `gewerbewortlaut`: título de la
  Gewerbeberechtigung, su número GISA y el texto legal de la actividad. Una por fila.

Los campos de contacto y societarios (UID, GLN, Firmenbuch, Rechtsform, gerencia,
Berechtigungen) pueden venir vacíos: muchos registros son personas físicas
(Einzelunternehmer) sin número de registro mercantil ni UID públicos.

## Notas técnicas

- El sitio renderiza en el servidor y no aplica antibot fuerte, así que se usa un
  cliente HTTP ligero (`curl_cffi` con impersonación de Chrome) en vez de un
  navegador headless.
- La paginación **no** es por `?page=N` (ese parámetro redirige a error): es un
  botón *"Mehr laden"* que dispara un **postback ASP.NET WebForms**. El scraper
  reenvía el formulario (`__VIEWSTATE`, `__EVENTVALIDATION`, …) hasta cargar todos
  los resultados.
- El sitio limita por ráfagas (HTTP 429). El scraper reintenta con backoff
  creciente y hace una segunda pasada sobre los detalles que fallaron. Si aun así
  quedan fallos, se avisa por consola y esos campos quedan vacíos. Subir `--delay`
  reduce los 429 a costa de tiempo.
