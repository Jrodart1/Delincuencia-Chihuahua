import csv
import io
import json
import os
import re
import zipfile
from datetime import datetime, timezone
from html import unescape
from urllib.parse import parse_qs, urlencode, urljoin, urlparse

import requests

PAGINA_SESNSP = (
    "https://www.gob.mx/sesnsp/acciones-y-programas/"
    "datos-abiertos-de-incidencia-delictiva"
)

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    )
}

PATRON_LINK = re.compile(
    r'<a[^>]+href=["\']([^"\']+)["\'][^>]*>(.*?)</a>',
    re.IGNORECASE | re.DOTALL,
)
PATRON_TAGS = re.compile(r"<[^>]+>")


def limpiar_texto(html_texto):
    return " ".join(unescape(PATRON_TAGS.sub(" ", html_texto)).split())


def buscar_link_municipal_2026(session):
    resp = session.get(PAGINA_SESNSP, headers=HEADERS, timeout=30)
    resp.raise_for_status()

    candidatos = []
    for href, raw_texto in PATRON_LINK.findall(resp.text):
        url = urljoin(resp.url, unescape(href.strip()))
        texto = limpiar_texto(raw_texto)
        t_low = texto.lower()
        u_low = url.lower()

        es_delitos_mun = (
            "municipal" in t_low
            and "delito" in t_low
            and "tablero" not in t_low
            and "diccionario" not in t_low
            and "2015" not in t_low
            and "2011" not in t_low
            and ("zip" in u_low or "rnid" in u_low)
        )
        if es_delitos_mun:
            candidatos.append({"texto": texto, "url": url})

    return candidatos[0] if candidatos else None


def armar_estrategias_sharepoint(url_original):
    estrategias = []
    sep = "&" if "?" in url_original else "?"
    estrategias.append(("download_1", f"{url_original}{sep}download=1"))

    parsed = urlparse(url_original)
    qs = parse_qs(parsed.query)
    ruta_limpia = re.sub(r"^/:[a-zA-Z]:/[a-zA-Z]", "", parsed.path)
    base_site = (
        ruta_limpia.split("/_layouts/")[0]
        if "/_layouts/" in ruta_limpia
        else ""
    )
    dl_aspx = f"{parsed.scheme}://{parsed.netloc}{base_site}/_layouts/15/download.aspx"

    if "share" in qs:
        estrategias.append(
            ("download_aspx_share", f"{dl_aspx}?{urlencode({'share': qs['share'][0]})}")
        )
    if "id" in qs:
        estrategias.append(
            ("download_aspx_sourceurl", f"{dl_aspx}?{urlencode({'SourceUrl': qs['id'][0]})}")
        )
    return estrategias


def intentar_descarga(session, url, ruta_zip):
    info = {"status": None, "content_type": None, "url_final": None, "es_zip": False, "bytes": 0, "muestra": ""}
    try:
        with session.get(url, headers=HEADERS, stream=True, timeout=90, allow_redirects=True) as r:
            info["status"] = r.status_code
            info["content_type"] = r.headers.get("Content-Type")
            info["url_final"] = r.url[:180]

            bloques = r.iter_content(chunk_size=65536)
            primero = next(bloques, b"")

            if primero.startswith(b"PK\x03\x04"):
                total = 0
                with open(ruta_zip, "wb") as out:
                    out.write(primero)
                    total += len(primero)
                    for b in bloques:
                        if b:
                            out.write(b)
                            total += len(b)
                info["es_zip"] = zipfile.is_zipfile(ruta_zip)
                info["bytes"] = total
            else:
                info["muestra"] = primero[:220].decode("utf-8", errors="replace").replace("\n", " ")
    except Exception as exc:
        info["error"] = str(exc)
    return info


def inspeccionar_zip(ruta_zip):
    resumen = {"archivos": [], "csv_info": None}
    with zipfile.ZipFile(ruta_zip, "r") as zf:
        for zinfo in zf.infolist():
            resumen["archivos"].append({"nombre": zinfo.filename, "bytes": zinfo.file_size})

        csvs = [n for n in zf.namelist() if n.lower().endswith(".csv")]
        if not csvs:
            return resumen

        nombre_csv = csvs[0]
        with zf.open(nombre_csv) as f:
            crudo = f.read(65536)

        try:
            crudo.decode("utf-8-sig")
            codificacion = "utf-8-sig"
        except UnicodeDecodeError:
            codificacion = "latin-1"

        primera_linea = crudo.decode(codificacion, errors="replace").splitlines()[0]
        delimitador = ";" if primera_linea.count(";") > primera_linea.count(",") else ","

        columnas = []
        ejemplo_primera = []
        ejemplos_oro = []
        total_filas = 0

        with zf.open(nombre_csv) as f:
            texto = io.TextIOWrapper(f, encoding=codificacion, newline="", errors="replace")
            lector = csv.reader(texto, delimiter=delimitador)
            columnas = next(lector, [])
            for fila in lector:
                total_filas += 1
                if total_filas == 1:
                    ejemplo_primera = fila
                unida = " ".join(fila).lower()
                if ("08059" in unida or "francisco del oro" in unida) and len(ejemplos_oro) < 2:
                    ejemplos_oro.append(fila)

        resumen["csv_info"] = {
            "archivo": nombre_csv,
            "encoding": codificacion,
            "delimitador": delimitador,
            "total_filas": total_filas,
            "columnas": columnas,
            "primera_fila": ejemplo_primera,
            "ejemplos_san_francisco_del_oro": ejemplos_oro,
        }
    return resumen


def main():
    ruta_zip = "/tmp/rnid_prueba.zip"
    session = requests.Session()
    resultado = {
        "revisado_utc": datetime.now(timezone.utc).isoformat(),
        "enlace": None,
        "estrategia_exitosa": None,
        "intentos": [],
        "zip_info": None,
    }

    enlace = buscar_link_municipal_2026(session)
    resultado["enlace"] = enlace
    if not enlace:
        print("NO se encontró el enlace de Delitos Municipal 2026.")
    else:
        print(f"Enlace encontrado: {enlace['texto']}")
        print(f"URL limpia: {enlace['url']}")

        # Visita previa para capturar cookies de SharePoint
        try:
            r_init = session.get(enlace["url"], headers=HEADERS, timeout=30, allow_redirects=True)
            print(f"Visita previa -> status: {r_init.status_code}, content-type: {r_init.headers.get('Content-Type')}")
        except Exception as exc:
            print(f"Visita previa error: {exc}")

        for nombre, url_dl in armar_estrategias_sharepoint(enlace["url"]):
            info = intentar_descarga(session, url_dl, ruta_zip)
            info["estrategia"] = nombre
            resultado["intentos"].append(info)
            print(f"[{nombre}] status={info['status']} es_zip={info['es_zip']} bytes={info['bytes']} ct={info['content_type']}")
            if info["es_zip"]:
                resultado["estrategia_exitosa"] = nombre
                resultado["zip_info"] = inspeccionar_zip(ruta_zip)
                break
            elif info.get("muestra"):
                print(f"   muestra: {info['muestra']}")

    os.makedirs("data", exist_ok=True)
    with open("data/fuentes_detectadas.json", "w", encoding="utf-8") as f:
        json.dump(resultado, f, indent=2, ensure_ascii=False)

    if resultado["zip_info"]:
        print("\n=== CONTENIDO DEL ZIP ===")
        print(json.dumps(resultado["zip_info"], indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
