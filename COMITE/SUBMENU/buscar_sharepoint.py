"""Buscador y descargador de SharePoint. Se lanza desde comite.py."""
import json
import os
import sys
import time
from urllib.parse import quote, unquote

import requests

BASE_URL = "https://ripleycorp.sharepoint.com"
SITE = "/sites/DespachoOmnicanal"

# SUBMENU está dentro de la carpeta principal
RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CARPETA_EXCEL = os.path.join(RAIZ, "DESCARGAS")
COOKIES_FILE = os.path.join(RAIZ, "cookies.txt")
CACHE_FILE = os.path.join(CARPETA_EXCEL, "ultra_cache.json")

_DOCS = f"{BASE_URL}{SITE}/Documentos%20compartidos/Archivos"
_NS = f"{_DOCS}/NS%20FLUJOS%20OMNICANALES/NS%202026"
_BD = f"{_NS}/BD's%202026"

RUTAS = {
    "SFS NIVEL DE SERVICIO - BD ACTUALIZADO.xlsx": f"{_DOCS}/BD%20SFS/BD%20SFS%20NIVEL%20DE%20SERVICIO%20-%2025.11%20%2B/SFS%20NIVEL%20DE%20SERVICIO%20-%20BD%20ACTUALIZADO.xlsx",
    "NS S2S 2026.xlsx": f"{_DOCS}/S2S/NS%20S2S/NS%20S2S%202026.xlsx",
    "FASE 01 - NIVEL DE SERVICIO 2026.xlsx": f"{_DOCS}/FASE%2001/FASE%2001%20-%20NIVEL%20DE%20SERVICIO%202026.xlsx",
    "NSA RC - FFC 2026.xlsx": f"{_DOCS}/Documentos%20RC/RETIRO%20CERCANO/NSA%20RC%20-%20FFC%202026.xlsx",
    "NS CXDR 2026.xlsx": f"{_DOCS}/CrossxDock%20Seller/NS%20CXD/NS%20CXDR%202026.xlsx",
    "BASE CXD 2026.xlsx": f"{_BD}/BASE%20CXD%202026.xlsx",
    "BASE F1 2026.xlsx": f"{_BD}/BASE%20F1%202026.xlsx",
    "BASE FFC 2026.xlsx": f"{_BD}/BASE%20FFC%202026.xlsx",
    "BASE RC 2026.xlsx": f"{_BD}/BASE%20RC%202026.xlsx",
    "BASE S2S 2026.xlsx": f"{_BD}/BASE%20S2S%202026.xlsx",
    "BASE SFS 2026.xlsx": f"{_BD}/BASE%20SFS%202026.xlsx",
    "NIVEL DE SERVICIO OMNICANAL 2026.xlsx": f"{_NS}/NIVEL%20DE%20SERVICIO%20OMNICANAL%202026.xlsx",
}

session = requests.Session()


def cargar_cookies():
    if not os.path.exists(COOKIES_FILE):
        with open(COOKIES_FILE, "w", encoding="utf-8") as f:
            f.write("FedAuth=\nrtFa=\n")
        sys.exit(f"Se creó {COOKIES_FILE}. Pega tus cookies ahí y vuelve a ejecutar.")

    valores = {}
    with open(COOKIES_FILE, encoding="utf-8-sig") as f:
        for linea in f:
            if "=" in linea:
                clave, valor = linea.split("=", 1)  # el valor puede terminar en '='
                valores[clave.strip()] = valor.strip().strip('"').rstrip(";")

    for clave in ("FedAuth", "rtFa"):
        if not valores.get(clave):
            sys.exit(f"Falta {clave} en {COOKIES_FILE}")
        session.cookies.set(clave, valores[clave], domain="ripleycorp.sharepoint.com")


def pedir(url, intentos=3, **kwargs):
    for _ in range(intentos):
        try:
            res = session.get(url, timeout=120, **kwargs)
            if res.status_code in (401, 403):
                sys.exit("❌ Cookies vencidas o sin permiso. Actualiza cookies.txt")
            if res.status_code == 200:
                return res
            print(f"   HTTP {res.status_code}, reintentando...")
        except requests.RequestException as e:
            print(f"   Error de red: {e}")
        time.sleep(2)
    return None


def buscar(texto, limite=50):
    """Devuelve [(nombre, url, fecha_modificacion)], el más reciente primero."""
    texto = texto.replace('"', "").replace("'", "''")
    consulta = f'filename:"{texto}" path:"{BASE_URL}{SITE}"'
    res = pedir(
        f"{BASE_URL}{SITE}/_api/search/query",
        params={"querytext": f"'{consulta}'", "rowlimit": limite},
        headers={"Accept": "application/json;odata=verbose"},
    )
    if res is None:
        return []

    try:
        filas = res.json()["d"]["query"]["PrimaryQueryResult"]["RelevantResults"]["Table"]["Rows"]["results"]
    except (ValueError, KeyError, TypeError):
        print("❌ Respuesta inesperada (revisa las cookies)")
        return []

    encontrados = []
    for fila in filas:
        info = {c["Key"]: c["Value"] for c in fila["Cells"]["results"]}
        ruta = info.get("Path") or ""
        nombre = ruta.rsplit("/", 1)[-1]
        encontrados.append((nombre, ruta, info.get("LastModifiedTime") or ""))

    return sorted(encontrados, key=lambda x: x[2], reverse=True)


def fecha_directa(url):
    """Fecha de modificación de un archivo del que ya se conoce la ruta."""
    ruta = url[len(BASE_URL):].replace("'", "''")
    res = pedir(
        f"{BASE_URL}{SITE}/_api/web/GetFileByServerRelativePath(decodedurl=@f)",
        params={"@f": f"'{ruta}'", "$select": "TimeLastModified"},
        headers={"Accept": "application/json;odata=nometadata"},
    )
    try:
        return res.json()["TimeLastModified"]
    except (AttributeError, ValueError, KeyError):
        return None


def descargar(url, destino):
    res = pedir(f"{BASE_URL}{SITE}/_layouts/15/download.aspx?SourceUrl={quote(url, safe='')}")
    # un xlsx válido es un zip y empieza con 'PK' (si no, es la página de login)
    if res is None or not res.content.startswith(b"PK"):
        return False
    with open(destino, "wb") as f:
        f.write(res.content)
    return True


def subcarpeta(archivo):
    if archivo.startswith("BASE "):
        return "BD POR FLUJO"
    if archivo.startswith("NIVEL DE SERVICIO"):
        return "NIVEL DE SERVICIO"
    return "NS POR FLUJO"


def main():
    cargar_cookies()

    # Modo búsqueda
    if len(sys.argv) > 1:
        texto = " ".join(sys.argv[1:])
        resultados = buscar(texto)
        print(f"\n🔎 {len(resultados)} resultado(s) para '{texto}':")
        for nombre, url, fecha in resultados:
            print(f"\n- {nombre}\n  Modificado: {fecha}\n  {url}")
        return

    # Modo ETL
    os.makedirs(CARPETA_EXCEL, exist_ok=True)
    cache = {}
    if os.path.exists(CACHE_FILE):
        with open(CACHE_FILE, encoding="utf-8") as f:
            cache = json.load(f)

    fallidos = []

    for archivo in RUTAS:
        print(f"\n🔎 {archivo}")
        url = unquote(RUTAS.get(archivo, ""))
        fecha = fecha_directa(url) if url else None
        if not fecha:  # sin ruta o ruta incorrecta: buscar por nombre
            exactos = [r for r in buscar(archivo) if r[0].lower() == archivo.lower()]
            url, fecha = exactos[0][1:] if exactos else (None, None)

        if not fecha:
            print("❌ No encontrado")
            fallidos.append(archivo)
            continue

        carpeta = os.path.join(CARPETA_EXCEL, subcarpeta(archivo))
        os.makedirs(carpeta, exist_ok=True)
        ruta = os.path.join(carpeta, archivo)

        if cache.get(archivo, {}).get("modificado") == fecha and os.path.exists(ruta):
            print("⚡ Sin cambios")
            continue

        if not descargar(url, ruta):
            print("❌ Error de descarga")
            fallidos.append(archivo)
            continue

        print("📥 Descargado")
        cache[archivo] = {"url": url, "modificado": fecha}
        with open(CACHE_FILE, "w", encoding="utf-8") as f:
            json.dump(cache, f, indent=4)

    print("\n🚀 Proceso terminado")
    if fallidos:
        print("Con errores:", ", ".join(fallidos))


if __name__ == "__main__":
    main()