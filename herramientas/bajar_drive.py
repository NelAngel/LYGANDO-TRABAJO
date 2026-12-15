# -*- coding: utf-8 -*-
"""Baja los carteles de ofertas desde una carpeta PUBLICA de Google Drive a `images/`.

Asi el flujo desde Drive queda:
    python3 herramientas/bajar_drive.py "<link de la carpeta>"
    python3 herramientas/ocr_lote.py IMG-AAAAMMDD     # OCR del lote bajado
    (registrar las ofertas nuevas en ofertas.xlsx como siempre)

La carpeta debe estar compartida como "Cualquiera con el enlace" (Lector).
No necesita API key ni gdown: usa el listado publico `embeddedfolderview`
y descarga cada archivo con `uc?export=download`.

Uso:
    python3 herramientas/bajar_drive.py "https://drive.google.com/drive/folders/XXXX?usp=sharing"
    python3 herramientas/bajar_drive.py XXXX                # solo el ID
    python3 herramientas/bajar_drive.py "<link>" --secar     # solo lista, no baja
    python3 herramientas/bajar_drive.py "<link>" --forzar    # vuelve a bajar aunque exista
    python3 herramientas/bajar_drive.py "<link>" --todo      # incluye PDF/no-imagen

Solo baja lo que falte (si el archivo ya esta en `images/` se salta).
"""
import os
import re
import sys

import requests
from bs4 import BeautifulSoup

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
IMGS = os.path.join(BASE, "images")
UA = ("Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")
EXT_IMG = (".jpg", ".jpeg", ".png", ".gif", ".webp", ".bmp", ".heic")


def extraer_id(texto):
    """Saca el ID de carpeta de un link de Drive o lo toma tal cual."""
    m = re.search(r"/folders/([A-Za-z0-9_-]+)", texto)
    if m:
        return m.group(1)
    m = re.search(r"[?&]id=([A-Za-z0-9_-]+)", texto)
    if m:
        return m.group(1)
    return texto.strip()


def listar(folder_id):
    """Devuelve [(file_id, nombre)] de una carpeta publica de Drive."""
    url = "https://drive.google.com/embeddedfolderview"
    r = requests.get(url, params={"id": folder_id}, timeout=40,
                     headers={"User-Agent": UA})
    if r.status_code == 401 or "accounts.google.com" in r.url:
        raise RuntimeError(
            "La carpeta no es publica. En Drive: Compartir > Acceso general > "
            "\"Cualquiera con el enlace\" (Lector).")
    r.raise_for_status()
    soup = BeautifulSoup(r.text, "html.parser")
    salida = []
    for entrada in soup.select("div.flip-entry"):
        ident = entrada.get("id", "")
        fid = ident[6:] if ident.startswith("entry-") else ""
        titulo = entrada.select_one(".flip-entry-title")
        nombre = titulo.get_text(strip=True) if titulo else ""
        if not fid:
            enlace = entrada.select_one("a[href*='/file/d/']")
            if enlace:
                m = re.search(r"/file/d/([A-Za-z0-9_-]+)", enlace.get("href", ""))
                fid = m.group(1) if m else ""
        if fid:
            salida.append((fid, nombre or fid))
    return salida


def _resolver_confirmacion(sesion, resp, params):
    """Algunos archivos grandes devuelven un formulario de confirmacion."""
    m = re.search(r"<form[^>]+action=\"([^\"]+)\"", resp.text)
    if not m:
        return resp
    accion = m.group(1).replace("&amp;", "&")
    datos = dict(re.findall(
        r"<input[^>]+name=\"([^\"]+)\"[^>]+value=\"([^\"]*)\"", resp.text))
    datos.pop("", None)
    return sesion.get(accion, params=datos, stream=True, timeout=120,
                      headers={"User-Agent": UA})


def descargar(file_id, destino):
    sesion = requests.Session()
    resp = sesion.get("https://drive.google.com/uc",
                      params={"export": "download", "id": file_id},
                      stream=True, timeout=120, headers={"User-Agent": UA})
    tipo = resp.headers.get("Content-Type", "")
    if "text/html" in tipo:
        resp = _resolver_confirmacion(sesion, resp, {"export": "download", "id": file_id})
    resp.raise_for_status()
    if "text/html" in resp.headers.get("Content-Type", ""):
        raise RuntimeError("Drive devolvio una pagina (revisa que sea publica)")
    os.makedirs(os.path.dirname(destino), exist_ok=True)
    with open(destino, "wb") as fh:
        for trozo in resp.iter_content(65536):
            if trozo:
                fh.write(trozo)
    if os.path.getsize(destino) == 0:
        os.remove(destino)
        raise RuntimeError("Archivo vacio")


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    banderas = {a for a in sys.argv[1:] if a.startswith("--")}
    if not args:
        print(__doc__)
        return
    folder_id = extraer_id(args[0])
    try:
        archivos = listar(folder_id)
    except Exception as exc:
        print("No se pudo leer la carpeta:", exc)
        return
    print("archivos en la carpeta:", len(archivos))
    if not archivos:
        print("No se listo nada. Verifica que la carpeta sea publica "
              "(Cualquiera con el enlace) y que el link sea de CARPETA.")
        return
    os.makedirs(IMGS, exist_ok=True)
    todo = "--todo" in banderas
    forzar = "--forzar" in banderas
    secar = "--secar" in banderas
    jobs = 6
    for a in sys.argv[1:]:
        if a.startswith("--jobs="):
            jobs = max(1, int(a.split("=", 1)[1]))
    tareas, saltados, omitidos = [], 0, 0
    for fid, nombre in archivos:
        nombre = os.path.basename(nombre.strip())
        if not nombre:
            continue
        ext = os.path.splitext(nombre)[1].lower()
        if not todo and ext not in EXT_IMG:
            print("  omitido (no imagen):", nombre)
            omitidos += 1
            continue
        destino = os.path.join(IMGS, nombre)
        if os.path.exists(destino) and not forzar:
            saltados += 1
            continue
        if secar:
            print("  [secar]", nombre, fid)
            continue
        tareas.append((fid, nombre, destino))
    print("a bajar:", len(tareas), "| ya estaban:", saltados)
    bajados = errores = 0

    def trabajo(tarea):
        fid, nombre, destino = tarea
        try:
            descargar(fid, destino)
            return nombre, None
        except Exception as exc:
            return nombre, exc

    if tareas:
        from concurrent.futures import ThreadPoolExecutor, as_completed
        with ThreadPoolExecutor(max_workers=jobs) as ex:
            futuros = [ex.submit(trabajo, t) for t in tareas]
            for i, fut in enumerate(as_completed(futuros), 1):
                nombre, exc = fut.result()
                if exc:
                    print("  ERROR:", nombre, "->", exc)
                    errores += 1
                else:
                    bajados += 1
                if i % 50 == 0:
                    print("  ... %d/%d" % (i, len(tareas)))
    print("Resumen: bajados=%d saltados=%d omitidos=%d errores=%d"
          % (bajados, saltados, omitidos, errores))
    if bajados:
        print("Siguiente: python3 herramientas/ocr_lote.py <prefijo del lote>")


if __name__ == "__main__":
    main()
