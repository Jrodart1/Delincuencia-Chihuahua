import json
import os
import re
from datetime import datetime, timezone
from html import unescape
from urllib.parse import urljoin

import requests

PAGINAS_INICIALES = [
    "https://www.gob.mx/sesnsp/acciones-y-programas/datos-abiertos-de-incidencia-delictiva",
    "https://www.gob.mx/sesnsp",
]

HEADERS = {
    "User-Agent": "Mozilla/5.0 (compatible; DelincuenciaChihuahuaBot/1.0)"
}

PATRON_LINK = re.compile(
    r'<a[^>]+href=["\']([^"\']+)["\'][^>]*>(.*?)</a>',
    re.IGNORECASE | re.DOTALL,
)
PATRON_TAGS = re.compile(r"<[^>]+>")

CLAVES_ARCHIVO = (
    ".csv",
    ".zip",
    ".xlsx",
    "drive.google.com",
    "docs.google.com",
    "datos.gob.mx",
    "uc?export",
    "/file/d/",
    "/folders/",
)
CLAVES_TEXTO = (
    "municipal",
    "incidencia",
    "delictiv",
    "datos abiertos",
    "víctima",
    "victima",
    "fuero común",
    "fuero comun",
    "rnid",
    "registro nacional",
)


def limpiar_texto(html_texto):
    return " ".join(unescape(PATRON_TAGS.sub(" ", html_texto)).split())


def escanear_pagina(url):
    resultado = {"pagina": url, "status": None, "enlaces": [], "error": None}
    try:
        resp = requests.get(url, headers=HEADERS, timeout=25)
        resultado["status"] = resp.status_code
        if resp.status_code != 200:
            return resultado

        vistos = set()
        for href, raw_texto in PATRON_LINK.findall(resp.text):
            href_limpio = href.strip()
            if href_limpio.lower().startswith(("javascript:", "mailto:", "#")):
                continue

            absoluto = urljoin(resp.url, href_limpio)
            texto = limpiar_texto(raw_texto)
            bajo_url = absoluto.lower()
            bajo_txt = texto.lower()

            es_descarga = any(c in bajo_url for c in CLAVES_ARCHIVO)
            es_tema = any(c in bajo_txt for c in CLAVES_TEXTO)

            if (es_descarga or es_tema) and absoluto not in vistos:
                vistos.add(absoluto)
                resultado["enlaces"].append({
                    "tipo": "descarga" if es_descarga else "pagina",
                    "texto": texto[:120],
                    "url": absoluto,
                })

        resultado["enlaces"].sort(key=lambda x: x["tipo"] != "descarga")
    except Exception as exc:
        resultado["error"] = str(exc)
    return resultado


def main():
    hallazgos = {
        "revisado_utc": datetime.now(timezone.utc).isoformat(),
        "paginas": [escanear_pagina(u) for u in PAGINAS_INICIALES],
    }

    os.makedirs("data", exist_ok=True)
    with open("data/fuentes_detectadas.json", "w", encoding="utf-8") as f:
        json.dump(hallazgos, f, indent=2, ensure_ascii=False)

    for p in hallazgos["paginas"]:
        print(f"=== {p['pagina']} (status: {p['status']}, error: {p['error']}) ===")
        print(f"Enlaces encontrados: {len(p['enlaces'])}")
        for item in p["enlaces"][:25]:
            print(f" [{item['tipo']}] {item['texto']} -> {item['url']}")


if __name__ == "__main__":
    main()
