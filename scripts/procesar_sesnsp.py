import csv
import io
import json
import os
import re
import unicodedata
import zipfile
from collections import defaultdict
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

MESES = [
    "Enero",
    "Febrero",
    "Marzo",
    "Abril",
    "Mayo",
    "Junio",
    "Julio",
    "Agosto",
    "Septiembre",
    "Octubre",
    "Noviembre",
    "Diciembre",
]

PATRON_LINK = re.compile(
    r'<a[^>]+href=["\']([^"\']+)["\'][^>]*>(.*?)</a>',
    re.IGNORECASE | re.DOTALL,
)
PATRON_TAGS = re.compile(r"<[^>]+>")


def limpiar_texto(html_texto):
    return " ".join(unescape(PATRON_TAGS.sub(" ", html_texto)).split())


def normalizar(texto):
    if not texto:
        return ""
    sin_acentos = "".join(
        c
        for c in unicodedata.normalize("NFKD", str(texto))
        if not unicodedata.combining(c)
    )
    return " ".join(sin_acentos.lower().split())


def a_entero(valor):
    if valor is None:
        return 0
    limpio = str(valor).strip().replace(",", "")
    if not limpio:
        return 0
    try:
        return int(float(limpio))
    except ValueError:
        return 0


def calc_variacion_pct(actual, anterior):
    if anterior is None or anterior == 0:
        return None
    return round(((actual - anterior) / anterior) * 100, 1)


def buscar_link_municipal(session):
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
            and "víctima" not in t_low
            and "victima" not in t_low
            and "tablero" not in t_low
            and "diccionario" not in t_low
            and "2015" not in t_low
            and "2011" not in t_low
            and ("zip" in u_low or "rnid" in u_low)
        )
        if es_delitos_mun:
            anios = [int(a) for a in re.findall(r"20\d{2}", f"{texto} {url}")]
            anio_max = max(anios) if anios else 0
            candidatos.append((anio_max, texto, url))

    if not candidatos:
        raise RuntimeError("No se encontró el enlace RNID de delitos municipal.")

    candidatos.sort(key=lambda x: x[0], reverse=True)
    _, texto, url = candidatos[0]
    return {"texto": texto, "url": url}


def armar_estrategias_sharepoint(url_original):
    estrategias = []
    parsed = urlparse(url_original)
    qs = parse_qs(parsed.query)
    ruta_limpia = re.sub(r"^/:[a-zA-Z]:/[a-zA-Z]", "", parsed.path)
    base_site = (
        ruta_limpia.split("/_layouts/")[0]
        if "/_layouts/" in ruta_limpia
        else ""
    )
    dl_aspx = f"{parsed.scheme}://{parsed.netloc}{base_site}/_layouts/15/download.aspx"

    # Prioridad a la estrategia ya validada con SharePoint
    if "share" in qs:
        estrategias.append(
            ("download_aspx_share", f"{dl_aspx}?{urlencode({'share': qs['share'][0]})}")
        )
    if "id" in qs:
        estrategias.append(
            ("download_aspx_sourceurl", f"{dl_aspx}?{urlencode({'SourceUrl': qs['id'][0]})}")
        )
    sep = "&" if "?" in url_original else "?"
    estrategias.append(("download_1", f"{url_original}{sep}download=1"))
    return estrategias


def descargar_zip(session, url_pagina_archivo, ruta_zip):
    # Visita previa para obtener cookies de sesión de SharePoint
    session.get(url_pagina_archivo, headers=HEADERS, timeout=30, allow_redirects=True)

    for nombre, url_dl in armar_estrategias_sharepoint(url_pagina_archivo):
        try:
            with session.get(
                url_dl, headers=HEADERS, stream=True, timeout=120, allow_redirects=True
            ) as r:
                bloques = r.iter_content(chunk_size=65536)
                primero = next(bloques, b"")
                if not primero.startswith(b"PK\x03\x04"):
                    continue

                with open(ruta_zip, "wb") as out:
                    out.write(primero)
                    for b in bloques:
                        if b:
                            out.write(b)

                if zipfile.is_zipfile(ruta_zip):
                    print(f"ZIP descargado con [{nombre}] ({os.path.getsize(ruta_zip):,} bytes)")
                    return nombre
        except Exception as exc:
            print(f"Intento [{nombre}] falló: {exc}")

    raise RuntimeError("No se pudo descargar un ZIP válido desde SharePoint.")


def procesar_zip(ruta_zip, config):
    entidad_norm_obj = normalizar(config.get("entidad", "Chihuahua"))
    top_n = int(config.get("top_n", 10))
    municipios_cfg = config["municipios"]

    clave_a_id = {}
    nombre_a_id = {}
    for m in municipios_cfg:
        clave_5 = str(m["clave"]).strip().zfill(5)
        clave_a_id[clave_5] = clave_5
        nombre_a_id[normalizar(m["nombre"])] = clave_5

    suma_nacional = defaultdict(int)
    # datos[clave_5][anio] -> estructura acumulada por municipio y año
    datos = defaultdict(
        lambda: defaultdict(
            lambda: {
                "meses_total": [0] * 12,
                "subtipos": defaultdict(
                    lambda: {
                        "tipo": "",
                        "bien_juridico": "",
                        "meses": [0] * 12,
                        "modalidades": defaultdict(lambda: [0] * 12),
                    }
                ),
            }
        )
    )

    with zipfile.ZipFile(ruta_zip, "r") as zf:
        csvs = [n for n in zf.namelist() if n.lower().endswith(".csv")]
        if not csvs:
            raise RuntimeError("El ZIP descargado no contiene ningún archivo CSV.")
        nombre_csv = csvs[0]

        with zf.open(nombre_csv) as f:
            texto = io.TextIOWrapper(f, encoding="utf-8-sig", newline="", errors="replace")
            lector = csv.DictReader(texto)
            if not lector.fieldnames:
                raise RuntimeError("El CSV no tiene encabezados.")

            col_map = {normalizar(col): col for col in lector.fieldnames}
            col_anio = col_map.get("ano") or col_map.get("año")
            col_ent = col_map.get("entidad")
            col_cve_mun = col_map.get("cve. municipio") or col_map.get("cve municipio")
            col_mun = col_map.get("municipio")
            col_bien = col_map.get("bien juridico afectado")
            col_tipo = col_map.get("tipo de delito")
            col_sub = col_map.get("subtipo de delito")
            col_mod = col_map.get("modalidad")
            cols_mes = [col_map.get(normalizar(m)) for m in MESES]

            if not all([col_anio, col_mun, col_sub]) or not all(cols_mes):
                raise RuntimeError(f"Columnas inesperadas en el CSV: {lector.fieldnames}")

            for fila in lector:
                anio = a_entero(fila.get(col_anio))
                valores_mes = [a_entero(fila.get(c)) for c in cols_mes]

                for idx, val in enumerate(valores_mes):
                    if val:
                        suma_nacional[(anio, idx)] += val

                cve_5 = str(fila.get(col_cve_mun, "")).strip().zfill(5) if col_cve_mun else ""
                muni_id = clave_a_id.get(cve_5)
                if not muni_id and col_ent:
                    if normalizar(fila.get(col_ent)) == entidad_norm_obj:
                        muni_id = nombre_a_id.get(normalizar(fila.get(col_mun)))

                if not muni_id:
                    continue

                subtipo = (fila.get(col_sub) or "").strip() or "No especificado"
                tipo = (fila.get(col_tipo) or "").strip() if col_tipo else subtipo
                bien = (fila.get(col_bien) or "").strip() if col_bien else ""
                modalidad = (fila.get(col_mod) or "").strip() if col_mod else "No especificado"

                bucket = datos[muni_id][anio]
                entrada = bucket["subtipos"][subtipo]
                entrada["tipo"] = tipo
                entrada["bien_juridico"] = bien
                mod_meses = entrada["modalidades"][modalidad]

                for idx, val in enumerate(valores_mes):
                    if val:
                        bucket["meses_total"][idx] += val
                        entrada["meses"][idx] += val
                        mod_meses[idx] += val

    if not suma_nacional:
        raise RuntimeError("No se encontraron cifras válidas en el CSV.")

    anio_actual = max(a for a, _ in suma_nacional.keys())
    meses_publicados = [idx for idx in range(12) if suma_nacional.get((anio_actual, idx), 0) > 0]
    if not meses_publicados:
        raise RuntimeError(f"No hay meses con datos publicados en {anio_actual}.")

    ultimo_idx = max(meses_publicados)

    if ultimo_idx > 0:
        prev_ref = (anio_actual, ultimo_idx - 1)
    elif suma_nacional.get((anio_actual - 1, 11), 0) > 0:
        prev_ref = (anio_actual - 1, 11)
    else:
        prev_ref = None

    municipios_salida = []
    for m in municipios_cfg:
        clave_5 = str(m["clave"]).strip().zfill(5)
        actual = datos[clave_5][anio_actual]
        prev_bucket = datos[clave_5][prev_ref[0]] if prev_ref else None

        total_ultimo_mes = actual["meses_total"][ultimo_idx]
        total_mes_ant = prev_bucket["meses_total"][prev_ref[1]] if prev_bucket else None
        total_acum = sum(actual["meses_total"][: ultimo_idx + 1])

        # --- Ranking del último mes ---
        filas_mes = []
        for subtipo, info in actual["subtipos"].items():
            cant = info["meses"][ultimo_idx]
            if cant <= 0:
                continue
            cant_ant = (
                prev_bucket["subtipos"][subtipo]["meses"][prev_ref[1]]
                if prev_bucket and subtipo in prev_bucket["subtipos"]
                else (0 if prev_bucket else None)
            )
            modalidades = [
                {"nombre": nom, "cantidad": vals[ultimo_idx]}
                for nom, vals in info["modalidades"].items()
                if vals[ultimo_idx] > 0
            ]
            modalidades.sort(key=lambda x: (-x["cantidad"], x["nombre"]))

            filas_mes.append(
                {
                    "subtipo": subtipo,
                    "tipo": info["tipo"],
                    "bien_juridico": info["bien_juridico"],
                    "cantidad": cant,
                    "porcentaje": round((cant / total_ultimo_mes) * 100, 1) if total_ultimo_mes else 0.0,
                    "mes_anterior": cant_ant,
                    "variacion_pct": calc_variacion_pct(cant, cant_ant),
                    "modalidades": modalidades,
                }
            )
        filas_mes.sort(key=lambda x: (-x["cantidad"], x["subtipo"]))
        top_mes = [
            {"puesto": i + 1, **item} for i, item in enumerate(filas_mes[:top_n])
        ]

        # --- Ranking acumulado del año ---
        filas_acum = []
        for subtipo, info in actual["subtipos"].items():
            serie = info["meses"][: ultimo_idx + 1]
            cant = sum(serie)
            if cant <= 0:
                continue
            modalidades = [
                {"nombre": nom, "cantidad": sum(vals[: ultimo_idx + 1])}
                for nom, vals in info["modalidades"].items()
                if sum(vals[: ultimo_idx + 1]) > 0
            ]
            modalidades.sort(key=lambda x: (-x["cantidad"], x["nombre"]))

            filas_acum.append(
                {
                    "subtipo": subtipo,
                    "tipo": info["tipo"],
                    "bien_juridico": info["bien_juridico"],
                    "cantidad": cant,
                    "porcentaje": round((cant / total_acum) * 100, 1) if total_acum else 0.0,
                    "serie_mensual": serie,
                    "modalidades": modalidades,
                }
            )
        filas_acum.sort(key=lambda x: (-x["cantidad"], x["subtipo"]))
        top_acum = [
            {"puesto": i + 1, **item} for i, item in enumerate(filas_acum[:top_n])
        ]

        serie_total = [
            {"mes": MESES[i], "total": actual["meses_total"][i]}
            for i in range(ultimo_idx + 1)
        ]

        municipios_salida.append(
            {
                "clave": clave_5,
                "nombre": m["nombre"],
                "ultimo_mes": {
                    "total": total_ultimo_mes,
                    "total_mes_anterior": total_mes_ant,
                    "variacion_pct": calc_variacion_pct(total_ultimo_mes, total_mes_ant),
                    "top_10": top_mes,
                },
                "acumulado": {
                    "total": total_acum,
                    "top_10": top_acum,
                },
                "serie_total_mensual": serie_total,
            }
        )

    return nombre_csv, {
        "anio": anio_actual,
        "ultimo_mes_num": ultimo_idx + 1,
        "ultimo_mes": MESES[ultimo_idx],
        "mes_anterior_anio": prev_ref[0] if prev_ref else None,
        "mes_anterior": MESES[prev_ref[1]] if prev_ref else None,
        "rango_acumulado": (
            f"Enero - {MESES[ultimo_idx]} {anio_actual}"
            if ultimo_idx > 0
            else f"Enero {anio_actual}"
        ),
    }, municipios_salida


def main():
    with open("config.json", "r", encoding="utf-8") as f:
        config = json.load(f)

    ruta_zip = "/tmp/rnid_delitos.zip"
    session = requests.Session()

    enlace = buscar_link_municipal(session)
    print(f"Fuente detectada: {enlace['texto']}")
    descargar_zip(session, enlace["url"], ruta_zip)

    nombre_csv, periodo, municipios = procesar_zip(ruta_zip, config)

    salida = {
        "actualizado_utc": datetime.now(timezone.utc).isoformat(),
        "fuente": {
            "titulo": enlace["texto"],
            "archivo_csv": nombre_csv,
            "url_pagina": PAGINA_SESNSP,
        },
        "periodo": periodo,
        "top_n": int(config.get("top_n", 10)),
        "municipios": municipios,
    }

    os.makedirs("data", exist_ok=True)
    with open("data/top10.json", "w", encoding="utf-8") as f:
        json.dump(salida, f, indent=2, ensure_ascii=False)

    print(f"\n=== PERIODO: {periodo['rango_acumulado']} ===")
    for muni in municipios:
        print(
            f"\n[{muni['nombre']}] Último mes ({periodo['ultimo_mes']}): "
            f"{muni['ultimo_mes']['total']} delitos | Acumulado: {muni['acumulado']['total']}"
        )
        for item in muni["acumulado"]["top_10"][:3]:
            print(f"  #{item['puesto']} {item['subtipo']}: {item['cantidad']} ({item['porcentaje']}%)")


if __name__ == "__main__":
    main()
