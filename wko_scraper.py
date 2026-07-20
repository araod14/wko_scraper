#!/usr/bin/env python3
"""
Scraper del directorio de empresas de la Cámara de Comercio austriaca (WKO).

Recorre las páginas de resultados de un rubro en https://firmen.wko.at, extrae los
datos de cada empresa del listado y (opcionalmente) los enriquece con la página de
detalle (UID, Firmenbuch, Rechtsform, gerencia). Vuelca todo a un CSV apto para
Excel AT/DE (separador ';' + BOM UTF-8).

Uso:
    python wko_scraper.py [TERM] [-o salida.csv] [--no-detail] [--delay 0.7] [--max-pages N]

Ejemplos:
    python wko_scraper.py
    python wko_scraper.py chemieprodukteabfüllung -o quimicas.csv
    python wko_scraper.py bäckerei --no-detail
"""

from __future__ import annotations

import argparse
import csv
import json
import os
import random
import re
import sys
import time
from dataclasses import dataclass, asdict, field
from urllib.parse import urljoin, urlparse, parse_qs, quote, unquote

from bs4 import BeautifulSoup
from curl_cffi import requests as curl_requests

BASE_URL = "https://firmen.wko.at"
BRANCHEN_URL = "https://firmen.wko.at/branchen.aspx"
DEFAULT_TERM = "chemieprodukteabfüllung"

# Proxy opcional: exportar WKO_PROXY="http://user:pass@host:port". No hardcodear.
PROXY = os.environ.get("WKO_PROXY")

# El sitio renderiza en servidor y no fingerprintea TLS, pero curl_cffi con
# impersonate="chrome" da un set de UA/headers coherente gratis.
IMPERSONATE = "chrome"

# Marcadores que deben aparecer en una respuesta válida (distinto por tipo de página).
LISTING_MARKER = "search-result"
DETAIL_MARKER = "company-data-list-item"

# Nombre del botón "Mehr laden" (postback ASP.NET WebForms que carga la página siguiente).
NEXT_BUTTON = "ctl00$ContentPlaceHolder1$nextPageButton"


@dataclass
class Company:
    name: str = ""
    firmenname: str = ""
    description: str = ""
    phone: str = ""
    email: str = ""
    website: str = ""
    street: str = ""
    plz: str = ""
    city: str = ""
    uid_nummer: str = ""
    gln: str = ""
    firmenbuchnummer: str = ""
    rechtsform: str = ""
    geschaeftsfuehrer: str = ""
    firmaid: str = ""
    detail_url: str = ""
    # Lista de Berechtigungen; se "explota" a una fila por autorización al escribir.
    berechtigungen: list = field(default_factory=list)


# Columnas comunes (datos de la empresa/sucursal), repetidas en cada fila explotada.
COMMON_COLUMNS = [
    "name", "firmenname", "description", "phone", "email", "website",
    "street", "plz", "city", "uid_nummer", "gln", "firmenbuchnummer",
    "rechtsform", "geschaeftsfuehrer", "firmaid", "detail_url",
]
# Columnas específicas de cada Berechtigung.
BERECHTIGUNG_COLUMNS = ["berechtigung_titel", "gisa_zahl", "gewerbewortlaut"]
# Orden final: los datos de Berechtigung se insertan antes de firmaid/detail_url.
COLUMNS = (
    COMMON_COLUMNS[:-2] + BERECHTIGUNG_COLUMNS + COMMON_COLUMNS[-2:]
)
# Columnas de categoría (modo masivo): al frente de cada fila.
CATEGORY_COLUMNS = ["category_slug", "category_name"]
ALL_COLUMNS = CATEGORY_COLUMNS + COLUMNS


def log(msg: str) -> None:
    print(msg, file=sys.stderr, flush=True)


def norm(text: str | None) -> str:
    """Colapsa espacios en blanco (incluye &nbsp; ya decodificado) y recorta."""
    if not text:
        return ""
    return re.sub(r"\s+", " ", text.replace("\xa0", " ")).strip()


def make_session() -> curl_requests.Session:
    session = curl_requests.Session(impersonate=IMPERSONATE)
    if PROXY:
        session.proxies = {"http": PROXY, "https": PROXY}
    return session


def request(
    session: curl_requests.Session,
    url: str,
    *,
    method: str = "GET",
    data: dict | None = None,
    marker: str = "",
    retries: int = 4,
) -> str | None:
    """Request con reintentos, backoff exponencial + jitter.

    Valida status 200 y, si se pasa ``marker``, que aparezca en el cuerpo (evita
    dar por buena una página de error). Trata el 429 (rate limit) como reintentable.
    """
    for attempt in range(1, retries + 1):
        status = None
        try:
            if method == "POST":
                resp = session.post(url, data=data, timeout=30, headers={"Referer": url})
            else:
                resp = session.get(url, timeout=30)
            status = resp.status_code
            if status == 200 and (not marker or marker in resp.text):
                return resp.text
            log(f"  intento {attempt}/{retries} status={status} url={url}")
        except Exception as exc:  # noqa: BLE001 - queremos reintentar ante cualquier fallo de red
            log(f"  intento {attempt}/{retries} error: {exc}")
        if attempt < retries:
            # El sitio limita por ráfagas (429); en ese caso conviene una espera
            # mucho más larga y creciente que el backoff normal.
            if status == 429:
                time.sleep(5 * attempt + random.uniform(0, 1.5))
            else:
                time.sleep(2 ** attempt + random.uniform(0, 0.5))
    return None


def fetch(session: curl_requests.Session, url: str) -> str | None:
    """GET de una página de detalle (valida el marcador de detalle)."""
    return request(session, url, marker=DETAIL_MARKER)


def polite_sleep(delay: float) -> None:
    time.sleep(delay + random.uniform(0, 0.4))


# --------------------------------------------------------------------------- #
# Parsing del listado
# --------------------------------------------------------------------------- #

def parse_total(soup: BeautifulSoup) -> int | None:
    """Extrae el total de 'Treffer' del texto de la página."""
    m = re.search(r"(\d[\d.\s]*)\s*Treffer", soup.get_text())
    if not m:
        return None
    return int(re.sub(r"[.\s]", "", m.group(1)))


def parse_place(text: str) -> tuple[str, str]:
    """'1100  Wien' -> ('1100', 'Wien'). PLZ = primer bloque numérico."""
    text = norm(text)
    m = re.match(r"(\d{4})\s*(.*)", text)
    if m:
        return m.group(1), m.group(2).strip()
    return "", text


def firmaid_from_url(url: str) -> str:
    qs = parse_qs(urlparse(url).query)
    return (qs.get("firmaid") or [""])[0]


def parse_listing(html: str) -> list[Company]:
    soup = BeautifulSoup(html, "lxml")
    companies: list[Company] = []

    for art in soup.select("article.search-result-article"):
        try:
            c = Company()

            title = art.select_one("a.title-link")
            if title:
                h3 = title.select_one("h3")
                c.name = norm(h3.get_text() if h3 else title.get_text())
                href = title.get("href", "")
                c.detail_url = urljoin(BASE_URL, href) if href else ""
                c.firmaid = firmaid_from_url(c.detail_url)

            details = art.select_one("div.title-details")
            c.description = norm(details.get_text()) if details else ""

            phone = art.select_one("a[itemprop=telephone]")
            if phone:
                span = phone.select_one("span")
                c.phone = norm(span.get_text() if span else phone.get_text())

            email = art.select_one('a[itemprop=email][href^="mailto:"]')
            if email:
                c.email = email["href"].removeprefix("mailto:").strip()

            web = art.select_one("a[itemprop=url][href]")
            if web:
                c.website = web["href"].strip()

            street = art.select_one("div.street")
            c.street = norm(street.get_text()) if street else ""

            place = art.select_one("div.place")
            if place:
                c.plz, c.city = parse_place(place.get_text())

            companies.append(c)
        except Exception as exc:  # noqa: BLE001 - un artículo roto no debe abortar todo
            log(f"  aviso: fallo parseando un artículo: {exc}")

    return companies


# --------------------------------------------------------------------------- #
# Parsing del detalle
# --------------------------------------------------------------------------- #

def _dd_after(dt) -> str:
    """Devuelve el texto del primer <dd> hermano tras un <dt>."""
    for sib in dt.find_next_siblings():
        if sib.name == "dd":
            return norm(sib.get_text())
        if sib.name == "dt":
            break
    return ""


def _dd_number(dt) -> str:
    """Valor de un <dd> que trae número + botón 'copiar': usa span.number si existe,
    si no el primer trozo de texto (descarta 'In die Zwischenablage kopieren')."""
    dd = dt.find_next_sibling("dd")
    if not dd:
        return ""
    span = dd.select_one("span.number")
    if span:
        return norm(span.get_text())
    return next((norm(s) for s in dd.stripped_strings if norm(s)), "")


def _card_field(card, label: str) -> str:
    """Dentro de una card de Berechtigung, valor del <dd> cuyo <dt> empieza con label."""
    for dt in card.select("dt"):
        if norm(dt.get_text()).startswith(label):
            dd = dt.find_next_sibling("dd")
            return norm(dd.get_text()) if dd else ""
    return ""


def parse_berechtigungen(soup: BeautifulSoup) -> list[dict[str, str]]:
    """Lista de Berechtigungen (Gewerbe); cada una con título, GISA-Zahl y Gewerbewortlaut."""
    sec = soup.select_one("section.permissions")
    if not sec:
        return []
    result = []
    for card in sec.select("div.card.card-content"):
        heading = card.select_one(".card-heading")
        result.append({
            "berechtigung_titel": norm(heading.get_text()) if heading else "",
            "gisa_zahl": _card_field(card, "GISA-Zahl"),
            "gewerbewortlaut": _card_field(card, "Gewerbewortlaut"),
        })
    return result


def parse_detail(html: str) -> dict[str, str]:
    soup = BeautifulSoup(html, "lxml")
    out: dict = {
        "firmenname": "", "uid_nummer": "", "gln": "", "firmenbuchnummer": "",
        "rechtsform": "", "geschaeftsfuehrer": "", "berechtigungen": [],
    }

    for dt in soup.find_all("dt"):
        label = norm(dt.get_text())
        if label.startswith("Firmenname"):
            out["firmenname"] = _dd_after(dt)
        elif label.startswith("UID-Nummer"):
            out["uid_nummer"] = _dd_number(dt)
        elif label.startswith("GLN"):
            out["gln"] = _dd_number(dt)
        elif label.startswith("Firmenbuchnummer"):
            out["firmenbuchnummer"] = _dd_after(dt)
        elif label.startswith("Rechtsform"):
            out["rechtsform"] = _dd_after(dt)
        elif label.startswith("Geschäftsführer"):
            # Puede haber varios <dd> consecutivos (varias personas).
            names = []
            for sib in dt.find_next_siblings():
                if sib.name == "dd":
                    names.append(norm(sib.get_text()))
                elif sib.name == "dt":
                    break
            out["geschaeftsfuehrer"] = "; ".join(n for n in names if n)

    out["berechtigungen"] = parse_berechtigungen(soup)
    return out


# --------------------------------------------------------------------------- #
# Orquestación
# --------------------------------------------------------------------------- #

def collect_hidden_fields(soup: BeautifulSoup) -> dict[str, str]:
    """Reúne todos los <input type=hidden> del form (VIEWSTATE, EVENTVALIDATION, ...)."""
    return {
        inp["name"]: (inp.get("value") or "")
        for inp in soup.select("input[type=hidden]")
        if inp.get("name")
    }


def has_more(soup: BeautifulSoup) -> bool:
    return soup.find("input", {"name": NEXT_BUTTON}) is not None


def fetch_listing(session: curl_requests.Session, term: str, *, delay: float,
                  max_pages: int | None) -> BeautifulSoup | None:
    """Carga la página de resultados y pulsa 'Mehr laden' (postback ASP.NET) hasta
    tener todos los resultados. La respuesta es acumulativa, así que devuelve el
    último soup, que ya contiene TODOS los artículos cargados."""
    base = f"{BASE_URL}/{quote(term)}/"
    html = request(session, base, marker=LISTING_MARKER)
    if html is None:
        return None
    soup = BeautifulSoup(html, "lxml")

    total = parse_total(soup)
    count = len(soup.select("article.search-result-article"))
    log(f"Total de resultados reportados: {total} (página inicial: {count})")

    clicks = 0
    # Cada postback añade ~10 resultados. Guardas: botón presente, no superar el
    # total, tope de páginas y que el conteo siga creciendo (evita bucle infinito).
    while has_more(soup) and (total is None or count < total):
        if max_pages and (clicks + 1) >= max_pages:
            break
        polite_sleep(delay)
        payload = collect_hidden_fields(soup)
        payload["__EVENTTARGET"] = ""
        payload["__EVENTARGUMENT"] = ""
        payload[NEXT_BUTTON] = "Mehr laden"

        html = request(session, base, method="POST", data=payload, marker=LISTING_MARKER)
        if html is None:
            log("  'Mehr laden' falló; se conserva lo cargado hasta ahora.")
            break
        soup = BeautifulSoup(html, "lxml")
        new_count = len(soup.select("article.search-result-article"))
        clicks += 1
        log(f"  Mehr laden #{clicks}: {new_count} resultados")
        if new_count <= count:  # no creció → fin defensivo
            break
        count = new_count

    return soup


def scrape(term: str, *, with_detail: bool, delay: float, max_pages: int | None,
           session: curl_requests.Session | None = None,
           detail_cache: dict[str, dict[str, str]] | None = None) -> list[Company]:
    """Extrae una categoría. Si se pasa ``session`` la reutiliza (modo masivo); si se
    pasa ``detail_cache`` (firmaid → detalle) lo comparte entre categorías."""
    session = session or make_session()

    soup = fetch_listing(session, term, delay=delay, max_pages=max_pages)
    if soup is None:
        log("No se pudo obtener la página de resultados.")
        return []

    all_companies = parse_listing(str(soup))
    log(f"Empresas extraídas del listado: {len(all_companies)}")

    if with_detail:
        enrich_details(session, all_companies, delay, cache=detail_cache)

    return all_companies


def enrich_details(session, companies: list[Company], delay: float,
                   cache: dict[str, dict[str, str]] | None = None) -> None:
    # Un firmaid representativo por empresa (con su URL y nombre para el log).
    unique: dict[str, tuple[str, str]] = {}
    for c in companies:
        if c.firmaid and c.detail_url and c.firmaid not in unique:
            unique[c.firmaid] = (c.detail_url, c.name)

    if cache is None:
        cache = {}
    # Empresas cuyo detalle aún no está cacheado (evita refetch entre categorías).
    pending = [fid for fid in unique if fid not in cache]
    cached_n = len(unique) - len(pending)
    log(f"Enriqueciendo detalle: {len(unique)} únicas "
        f"({cached_n} ya en caché, {len(pending)} por descargar)...")
    failed: list[str] = []

    def do_pass(ids: list[str], label: str, gap: float) -> list[str]:
        still_failed: list[str] = []
        for i, fid in enumerate(ids, 1):
            url, name = unique[fid]
            html = fetch(session, url)
            if html is None:
                log(f"  {label} {i}/{len(ids)}: FALLÓ (rate limit) {name}")
                still_failed.append(fid)
            else:
                cache[fid] = parse_detail(html)
                log(f"  {label} {i}/{len(ids)}: {name}")
            polite_sleep(gap)
        return still_failed

    # Primera pasada (solo los pendientes).
    failed = do_pass(pending, "detalle", delay)

    # Segunda pasada sobre los que fallaron por rate limit, más pausada.
    if failed:
        log(f"Reintentando {len(failed)} detalles que fallaron (pausa mayor)...")
        time.sleep(10)
        failed = do_pass(failed, "reintento", max(delay * 3, 3.0))

    if failed:
        log(f"AVISO: {len(failed)} detalles no se pudieron obtener; sus campos "
            f"societarios quedarán vacíos.")

    # Volcar los datos cacheados a cada fila.
    for c in companies:
        if c.firmaid in cache:
            for key, val in cache[c.firmaid].items():
                setattr(c, key, val)


def write_csv(companies: list[Company], path: str, *,
              fieldnames: list[str] | None = None,
              extra: dict[str, str] | None = None) -> int:
    """Escribe el CSV en formato largo: una fila por Berechtigung. Las empresas sin
    Berechtigungen producen una única fila con esos campos vacíos. Devuelve nº de filas.

    ``extra`` se añade a cada fila (p. ej. category_slug/category_name en el modo masivo);
    ``fieldnames`` permite ampliar/ordenar las columnas (default: COLUMNS)."""
    fieldnames = fieldnames or COLUMNS
    extra = extra or {}
    empty_ber = {col: "" for col in BERECHTIGUNG_COLUMNS}
    written = 0
    with open(path, "w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=fieldnames, delimiter=";",
                                extrasaction="ignore")
        writer.writeheader()
        for c in companies:
            data = asdict(c)
            common = {col: data[col] for col in COMMON_COLUMNS}
            berechtigungen = c.berechtigungen or [empty_ber]
            for ber in berechtigungen:
                writer.writerow({**extra, **common, **empty_ber, **ber})
                written += 1
    return written


# --------------------------------------------------------------------------- #
# Modo masivo: todas las Branchen del índice branchen.aspx
# --------------------------------------------------------------------------- #

LETTERS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"


def slug_from_href(href: str) -> str:
    """'https://firmen.wko.at/chemieprodukteabf%C3%BCllung' -> 'chemieprodukteabfüllung'."""
    return unquote(urlparse(href).path).strip("/")


def safe_filename(slug: str) -> str:
    """Nombre de archivo seguro a partir de un slug (conserva letras/números/.-_)."""
    return re.sub(r"[^\w.-]", "-", slug) or "categoria"


def parse_category_links(soup: BeautifulSoup) -> dict[str, str]:
    """Extrae {slug: nombre} de la lista de categorías de una página del índice."""
    out: dict[str, str] = {}
    for a in soup.select("ul.link-list li a.link"):
        href = a.get("href", "")
        if not href:
            continue
        slug = slug_from_href(href)
        if slug:
            out.setdefault(slug, norm(a.get_text()))
    return out


def fetch_all_categories(session: curl_requests.Session, *, delay: float) -> dict[str, str]:
    """Recorre el índice alfabético (postback WebForms por letra) y devuelve
    {slug: nombre} deduplicado por slug para todas las Branchen A–Z."""
    html = request(session, BRANCHEN_URL, marker="link-list")
    if html is None:
        raise RuntimeError("No se pudo cargar branchen.aspx")
    soup = BeautifulSoup(html, "lxml")

    cats: dict[str, str] = dict(parse_category_links(soup))
    log(f"Índice: letra por defecto → {len(cats)} categorías")

    btn = {(i.get("value") or ""): i["name"]
           for i in soup.select("input[name*=letterButton]") if i.get("name")}

    for letter in LETTERS:
        name = btn.get(letter)
        if not name:
            continue
        polite_sleep(delay)
        payload = collect_hidden_fields(soup)
        payload["__EVENTTARGET"] = ""
        payload["__EVENTARGUMENT"] = ""
        payload[name] = letter
        html = request(session, BRANCHEN_URL, method="POST", data=payload, marker="link-list")
        if html is None:
            log(f"  letra {letter}: no se pudo obtener (se omite)")
            continue
        soup = BeautifulSoup(html, "lxml")
        # Refrescar los nombres de botón (el VIEWSTATE cambió en cada respuesta).
        btn = {(i.get("value") or ""): i["name"]
               for i in soup.select("input[name*=letterButton]") if i.get("name")}
        found = parse_category_links(soup)
        for slug, nm in found.items():
            cats.setdefault(slug, nm)
        log(f"  letra {letter}: {len(found)} categorías (acumulado únicos: {len(cats)})")

    return cats


def _load_json(path: str, default):
    if os.path.exists(path):
        try:
            with open(path, encoding="utf-8") as fh:
                return json.load(fh)
        except (json.JSONDecodeError, OSError) as exc:
            log(f"  aviso: no se pudo leer {path} ({exc}); se empieza de cero")
    return default


def _save_json_atomic(path: str, data) -> None:
    tmp = f"{path}.tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=1)
    os.replace(tmp, path)


def merge_master(output_dir: str) -> int:
    """Concatena todos los <slug>.csv en master.csv (misma cabecera). Devuelve nº filas."""
    master = os.path.join(output_dir, "master.csv")
    parts = sorted(
        f for f in os.listdir(output_dir)
        if f.endswith(".csv") and f != "master.csv"
    )
    rows = 0
    with open(master, "w", encoding="utf-8-sig", newline="") as out:
        out.write(";".join(ALL_COLUMNS) + "\r\n")
        for fname in parts:
            with open(os.path.join(output_dir, fname), encoding="utf-8-sig", newline="") as fh:
                next(fh, None)  # saltar cabecera
                for line in fh:
                    out.write(line)
                    rows += 1
    log(f"master.csv: {rows} filas de {len(parts)} categorías → {master}")
    return rows


def scrape_all_branchen(*, output_dir: str, with_detail: bool, delay: float,
                        limit: int | None, merge: bool, refresh_categories: bool,
                        reverse: bool = False) -> int:
    os.makedirs(output_dir, exist_ok=True)
    cat_path = os.path.join(output_dir, "_categories.json")
    prog_path = os.path.join(output_dir, "_progress.json")
    cache_path = os.path.join(output_dir, "_detail_cache.json")

    session = make_session()

    # 1) Categorías (con caché en disco).
    categories: dict[str, str] = {} if refresh_categories else _load_json(cat_path, {})
    if not categories:
        log("Descubriendo categorías del índice branchen.aspx...")
        categories = fetch_all_categories(session, delay=delay)
        _save_json_atomic(cat_path, categories)
    log(f"Total categorías únicas: {len(categories)}")

    # 2) Estado y caché de detalle.
    progress = _load_json(prog_path, {"completed": {}, "failed": {}})
    detail_cache: dict[str, dict[str, str]] = _load_json(cache_path, {}) if with_detail else {}

    completed = progress["completed"]
    pending = [s for s in categories if s not in completed]
    if reverse:
        pending.reverse()  # 661, 660, 659, ... (se aplica antes de --limit)
    if limit:
        pending = pending[:limit]
    log(f"Estado: {len(completed)} completas / {len(pending)} a procesar / "
        f"{len(categories)} totales{' (reverso)' if reverse else ''}")

    processed = 0
    try:
        for idx, slug in enumerate(pending, 1):
            name = categories[slug]
            log(f"\n=== [{idx}/{len(pending)}] {name}  ({slug}) ===")
            try:
                companies = scrape(slug, with_detail=with_detail, delay=delay,
                                   max_pages=None, session=session,
                                   detail_cache=detail_cache)
                fname = safe_filename(slug) + ".csv"
                fpath = os.path.join(output_dir, fname)
                tmp = fpath + ".tmp"
                rows = write_csv(companies, tmp, fieldnames=ALL_COLUMNS,
                                 extra={"category_slug": slug, "category_name": name})
                os.replace(tmp, fpath)

                completed[slug] = {"file": fname, "companies": len(companies),
                                   "rows": rows, "ts": int(time.time())}
                progress["failed"].pop(slug, None)
                _save_json_atomic(prog_path, progress)
                if with_detail:
                    _save_json_atomic(cache_path, detail_cache)
                log(f"  ✓ {len(companies)} empresas → {rows} filas en {fname}")
            except KeyboardInterrupt:
                raise
            except Exception as exc:  # noqa: BLE001 - un fallo aislado no aborta la corrida
                progress["failed"][slug] = {"error": str(exc), "ts": int(time.time())}
                _save_json_atomic(prog_path, progress)
                log(f"  ✗ FALLÓ {slug}: {exc} (se reintentará en la próxima corrida)")
            processed += 1
            polite_sleep(delay)
    except KeyboardInterrupt:
        log("\nInterrumpido por el usuario; progreso guardado. Reejecuta para retomar.")
        if with_detail:
            _save_json_atomic(cache_path, detail_cache)

    log(f"\nResumen: {len(completed)} completas, {len(progress['failed'])} con fallo "
        f"pendiente de reintento.")
    if merge:
        merge_master(output_dir)
    return processed


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Scraper de firmen.wko.at → CSV")
    p.add_argument("term", nargs="?", default=DEFAULT_TERM,
                   help=f"Rubro/término de búsqueda (default: {DEFAULT_TERM})")
    p.add_argument("-o", "--output", help="Ruta del CSV de salida (default: <term>.csv)")
    p.add_argument("--no-detail", action="store_true",
                   help="No visitar páginas de detalle (solo datos del listado)")
    p.add_argument("--delay", type=float, default=1.0,
                   help="Pausa base entre requests en segundos (default: 1.0)")
    p.add_argument("--max-pages", type=int, default=None,
                   help="Límite de páginas de listado a recorrer")
    # Modo masivo: todas las categorías del índice branchen.aspx.
    p.add_argument("--all-branchen", action="store_true",
                   help="Scrapea TODAS las categorías del índice (reanudable)")
    p.add_argument("--output-dir", default="output",
                   help="Carpeta de salida del modo masivo (default: output)")
    p.add_argument("--merge", action="store_true",
                   help="Al terminar, fusiona todos los CSV en master.csv")
    p.add_argument("--limit", type=int, default=None,
                   help="Modo masivo: procesar solo N categorías (para pruebas)")
    p.add_argument("--reverse", action="store_true",
                   help="Modo masivo: procesar las categorías en orden inverso "
                        "(de la última a la primera)")
    p.add_argument("--refresh-categories", action="store_true",
                   help="Modo masivo: re-descargar el índice de categorías")
    return p.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)

    if args.all_branchen:
        scrape_all_branchen(
            output_dir=args.output_dir,
            with_detail=not args.no_detail,
            delay=args.delay,
            limit=args.limit,
            merge=args.merge,
            refresh_categories=args.refresh_categories,
            reverse=args.reverse,
        )
        return 0

    output = args.output or f"{args.term}.csv"
    companies = scrape(
        args.term,
        with_detail=not args.no_detail,
        delay=args.delay,
        max_pages=args.max_pages,
    )

    if not companies:
        log("No se extrajo ninguna empresa. ¿Término correcto?")
        return 1

    rows = write_csv(companies, output)
    log(f"OK: {len(companies)} empresas → {rows} filas (una por Berechtigung) en {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
