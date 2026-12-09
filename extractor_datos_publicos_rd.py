import io
import re
from urllib.parse import urlparse
import pandas as pd
import requests
from bs4 import BeautifulSoup

try:
    from curl_cffi import requests as curl_requests
    CURL_CFFI_OK = True
except ImportError:
    CURL_CFFI_OK = False

try:
    import cloudscraper
    CLOUDSCRAPER_OK = True
except ImportError:
    CLOUDSCRAPER_OK = False


def obtener_headers_navegador_rd(url: str) -> dict:
    parsed = urlparse(url)
    origen = f"{parsed.scheme}://{parsed.netloc}/"
    return {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,*/*;q=0.8",
        "Accept-Language": "es-DO,es-419;q=0.9,es;q=0.8,en;q=0.7",
        "Accept-Encoding": "gzip, deflate, br",
        "Referer": origen,
        "Origin": origen.rstrip("/"),
        "Connection": "keep-alive",
        "Upgrade-Insecure-Requests": "1",
        "Sec-Fetch-Dest": "document",
        "Sec-Fetch-Mode": "navigate",
        "Sec-Fetch-Site": "same-origin",
        "Sec-Fetch-User": "?1",
    }


def descargar_recurso_publico_resiliente(url: str, timeout: int = 25) -> tuple[bytes, str, str]:
    """
    Descarga recursos públicos (Ley 200-04) usando perfiles de navegador estándar
    y negociación de sesión oficial para evitar falsos bloqueos HTTP 403.
    Retorna: (contenido_bytes, content_type, metodo_exitoso)
    """
    headers = obtener_headers_navegador_rd(url)
    parsed = urlparse(url)
    url_raiz = f"{parsed.scheme}://{parsed.netloc}/"

    # Nivel 1: curl_cffi (huella TLS idéntica a Chrome 124/131)
    if CURL_CFFI_OK:
        try:
            resp = curl_requests.get(url, headers=headers, impersonate="chrome", timeout=timeout, allow_redirects=True)
            if resp.status_code == 200 and resp.content:
                return resp.content, resp.headers.get("Content-Type", ""), "Navegador TLS Chrome (Nivel 1)"
        except Exception:
            pass

    # Nivel 2: Cloudscraper con pre-visita a la portada para obtener cookies de sesión válidas
    if CLOUDSCRAPER_OK:
        try:
            scraper = cloudscraper.create_scraper(browser={"browser": "chrome", "platform": "windows", "mobile": False})
            scraper.get(url_raiz, headers=headers, timeout=12)
            resp = scraper.get(url, headers=headers, timeout=timeout, allow_redirects=True)
            if resp.status_code == 200 and resp.content:
                return resp.content, resp.headers.get("Content-Type", ""), "Sesión Cloudscraper con Cookies (Nivel 2)"
        except Exception:
            pass

    # Nivel 3: requests.Session con calentamiento de cookies en raíz del portal
    try:
        sesion = requests.Session()
        sesion.headers.update(headers)
        sesion.get(url_raiz, timeout=12, allow_redirects=True)
        resp = sesion.get(url, timeout=timeout, allow_redirects=True)
        if resp.status_code == 200 and resp.content:
            return resp.content, resp.headers.get("Content-Type", ""), "Sesión HTTP con Cookies Institucionales (Nivel 3)"
        ultimo_status = resp.status_code
    except Exception as e:
        ultimo_status = str(e)

    # Nivel 4: Lector público de páginas web (útil para portales HTML de transparencia)
    try:
        jina_url = f"https://r.jina.ai/{url}"
        resp_jina = requests.get(jina_url, headers={"Accept": "text/plain"}, timeout=timeout)
        if resp_jina.status_code == 200 and len(resp_jina.text.strip()) > 100:
            return resp_jina.content, "text/markdown; charset=utf-8", "Extractor Público HTML/Texto (Nivel 4)"
    except Exception:
        pass

    raise PermissionError(
        f"El portal devolvió HTTP {ultimo_status}. Si el portal bloquea IPs de servidores en la nube (Streamlit/Render), "
        "use la búsqueda automática en Datos Abiertos RD (datos.gob.do) o descargue el archivo en su navegador y súbalo en la Pestaña 1."
    )


def buscar_datasets_datos_abiertos_rd(consulta: str, limite: int = 10) -> pd.DataFrame:
    """Consulta la API oficial CKAN de Datos Abiertos de República Dominicana (datos.gob.do)."""
    api_url = "https://datos.gob.do/api/3/action/package_search"
    params = {"q": consulta, "rows": limite}
    try:
        resp = requests.get(api_url, params=params, timeout=20)
        if resp.status_code == 200:
            data = resp.json()
            resultados = data.get("result", {}).get("results", [])
            filas = []
            for pkg in resultados:
                org = pkg.get("organization", {}).get("title", "Institución Pública RD")
                titulo_pkg = pkg.get("title", "")
                for res in pkg.get("resources", []):
                    formato = str(res.get("format", "")).upper()
                    url_rec = res.get("url", "")
                    if url_rec and formato in ["CSV", "XLSX", "XLS", "PDF", "JSON", "DOCX"]:
                        filas.append({
                            "Institucion": org,
                            "Dataset": titulo_pkg,
                            "Recurso": res.get("name", titulo_pkg),
                            "Formato": formato,
                            "URL_Directa": url_rec,
                            "Actualizado": res.get("last_modified") or pkg.get("metadata_modified", "")[:10]
                        })
            return pd.DataFrame(filas)
    except Exception:
        pass
    return pd.DataFrame(columns=["Institucion", "Dataset", "Recurso", "Formato", "URL_Directa", "Actualizado"])
