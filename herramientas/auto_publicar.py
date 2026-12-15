# -*- coding: utf-8 -*-
"""AUTO-PUBLICACION desde Google Drive (para correr en GitHub Actions).

Pensado para que NADIE haga git push a mano: el workflow `.github/workflows/
auto_drive.yml` lo ejecuta cada 6 h, y este script:

  1. Lista la carpeta publica de Drive y toma SOLO los carteles que no estan en
     `herramientas/drive_procesadas.json` (estado versionado).
  2. Los baja a `images/` y les hace OCR (solo a los nuevos).
  3. Intenta extraer la oferta (titulo, lugar, descripcion, numero) con reglas
     conservadoras. SOLO agrega al Excel las que estan claras.
  4. Las dudosas (no se lee el titulo, parece venta/alquiler, numero repetido...)
     NO se publican: quedan en `herramientas/revision_pendiente.*`.
  5. Marca como procesadas, guarda `ofertas.xlsx`, regenera `datos.js`.

El workflow despues hace commit/push y publica. No hay intervencion humana.

Uso local:
    python3 herramientas/auto_publicar.py --dry-run --limite 5
    python3 herramientas/auto_publicar.py --limite 30 --jobs 4
"""
import argparse
import datetime
import json
import os
import re
import subprocess
import sys

from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import bajar_drive as bd          # noqa: E402
import ocr_lote as ol             # noqa: E402
from actualizar_drive import (    # noqa: E402
    DEFAULT_FOLDER, REV_JSON, REV_TXT, EXCEL,
    numeros, texto_mejor,
)

ESTADO = os.path.join(BASE, "herramientas", "drive_procesadas.json")

NO_OFERTA = [
    "se vende", "en venta", "alquila", "alquiler", "traspas", "lote", "terreno",
    "minidepart", "se remata", "remata", "vehiculo", "camioneta", "moto lineal",
    "se alquila", "cuarto", "habitacion", "local comercial", "oficina en alquiler",
    "promocion", "chip claro", "wow phone", "recibo de luz", "andamios",
]
OFERTA_KW = [
    "se necesita", "se solicita", "se busca", "se requiere", "requiere",
    "buscamos", "necesitamos", "practicante", "operador", "operaria", "conductor",
    "cocinero", "cocinera", "moz", "meser", "ayudante", "vajill", "personal",
    "postula", "convocatoria", "trabajo", "turno", "experiencia", "curriculum",
    "cv", "sueldo", "jornal", "peon", "oficial", "tecnico", "vendedor",
]
AGENCIA = {"988850241", "942668911"}

CIUDADES = {
    "espinar": "Espinar - Cusco", "cusco": "Cusco", "arequipa": "Arequipa",
    "lima": "Lima", "trujillo": "La Libertad", "chiclayo": "Lambayeque",
    "juliaca": "Puno", "puno": "Puno", "ica": "Ica", "piura": "Piura",
    "huancayo": "Junin", "chimbote": "Ancash", "tacna": "Tacna",
    "moquegua": "Moquegua", "abancay": "Apurimac", "puerto maldonado": "Madre de Dios",
}


def norm_num(n):
    n = re.sub(r"\D", "", str(n or ""))
    if len(n) == 11 and n.startswith("51"):
        n = n[2:]
    if len(n) == 10 and n.startswith("0"):
        n = n[1:]
    return n


def una_linea(texto):
    return re.sub(r"\s+", " ", (texto or "")).strip()


def lineas(texto):
    return [re.sub(r"[ \t]+", " ", l).strip() for l in (texto or "").splitlines()]


def elegir_titulo(texto):
    low = texto.lower()
    mejor, puntos = "", -1
    for i, l in enumerate(lineas(texto)):
        s = l.strip(" -_*·|:.")
        if len(s) < 4 or len(s) > 90:
            continue
        if re.search(r"\d{2,}", s.replace(" ", "")) and not re.search(r"[A-Za-zÁÉÍÓÚÑ]{4}", s):
            continue
        if re.search(r"s/\s*\d|whatsapp|cel\.?|tel\.?|@|\bwww\.|\.com", s, re.I):
            continue
        if any(k in s.lower() for k in ("anuncia con nosotros",)):
            continue
        if any(k in s.lower() for k in NO_OFERTA):
            continue
        letras = len(re.findall(r"[A-Za-zÁÉÍÓÚÑáéíóúñ]", s))
        if letras < 4:
            continue
        p = 0
        if any(k in s.lower() for k in OFERTA_KW):
            p += 4
        ratio_mayus = sum(c.isupper() for c in s if c.isalpha()) / max(1, letras)
        if ratio_mayus > 0.6:
            p += 3
        if 10 <= len(s) <= 55:
            p += 2
        p -= i * 0.05
        if p > puntos:
            mejor, puntos = s, p
    return mejor


def elegir_ubicacion(texto):
    low = texto.lower()
    for clave, valor in CIUDADES.items():
        if re.search(r"\b" + re.escape(clave) + r"\b", low):
            return valor
    return "Espinar - Cusco"


def es_no_oferta(texto):
    low = texto.lower()
    tiene_oferta = any(k in low for k in OFERTA_KW)
    tiene_no = any(k in low for k in NO_OFERTA)
    return tiene_no and not tiene_oferta


def extraer(texto):
    texto = texto or ""
    low = texto.lower()
    nums = sorted({norm_num(n) for n in numeros(texto)} - AGENCIA)
    nums = [n for n in nums if len(n) == 9 and n.startswith("9")]
    titulo = elegir_titulo(texto)
    ubicacion = elegir_ubicacion(texto)
    sueldo = ""
    m = re.search(r"s/\s*([\d.,]+)", low)
    if m:
        sueldo = "S/ " + m.group(1)
    if re.search(r"whatsapp|wsp|wasap|guasap", low):
        contacto = "whatsapp"
    elif re.search(r"\bcel\b|llamar|llamada|telefono|\btel\b", low):
        contacto = "llamada"
    else:
        contacto = "whatsapp"
    motivo = ""
    if not nums:
        motivo = "sin numero de contacto"
    elif not titulo:
        motivo = "no se pudo leer un titulo"
    elif es_no_oferta(texto):
        motivo = "parece venta/alquiler (no oferta)"
    return {
        "titulo": titulo,
        "ubicacion": ubicacion,
        "sueldo": sueldo,
        "descripcion": una_linea(texto)[:700],
        "whatsapp": nums[0] if nums else "",
        "contacto": contacto,
        "numeros": nums,
        "motivo": motivo,
    }


def cargar_estado():
    if os.path.exists(ESTADO):
        try:
            with open(ESTADO, encoding="utf-8") as fh:
                return json.load(fh)
        except Exception:  # noqa: BLE001
            pass
    return {"procesadas": []}


def guardar_estado(estado):
    estado["actualizado"] = datetime.date.today().isoformat()
    tmp = ESTADO + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(estado, fh, ensure_ascii=False, indent=0)
    os.replace(tmp, ESTADO)


def numeros_existentes(ws, hdr):
    i_w = hdr.index("whatsapp")
    i_d = hdr.index("descripcion")
    ex = {}
    for r in ws.iter_rows(min_row=2, values_only=True):
        for src in (r[i_w], r[i_d]):
            for n in numeros(src):
                ex.setdefault(norm_num(n), []).append(r[hdr.index("id")])
    return ex


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--folder", default=DEFAULT_FOLDER)
    ap.add_argument("--prefijo", default="")
    ap.add_argument("--limite", type=int, default=30)
    ap.add_argument("--jobs", type=int, default=4)
    ap.add_argument("--dry-run", action="store_true", help="no escribe Excel/estado")
    ap.add_argument("--todo", action="store_true", help="ignora el estado (reprocesa todo)")
    args = ap.parse_args()

    estado = cargar_estado()
    hechas = set() if args.todo else set(estado.get("procesadas", []))
    print("ya procesadas:", len(hechas), flush=True)

    try:
        entradas = bd.listar(bd.extraer_id(args.folder))
    except Exception as exc:  # noqa: BLE001
        print("No se pudo leer Drive:", exc)
        return 1

    nuevas = []
    for fid, nombre in entradas:
        nombre = os.path.basename(nombre.strip())
        if not nombre or not nombre.startswith(args.prefijo):
            continue
        if os.path.splitext(nombre)[1].lower() not in bd.EXT_IMG:
            continue
        if nombre in hechas:
            continue
        nuevas.append((fid, nombre))
    nuevas.sort(key=lambda x: x[1])
    if args.limite > 0:
        nuevas = nuevas[:args.limite]
    print("nuevas en Drive:", len(nuevas), flush=True)
    if not nuevas:
        print("sin novedades")
        return 0

    # 1) bajar
    os.makedirs(bd.IMGS, exist_ok=True)
    bajados = []

    def bajar(t):
        fid, nombre = t
        ruta = os.path.join(bd.IMGS, nombre)
        try:
            bd.descargar(fid, ruta)
            return nombre, None
        except Exception as exc:  # noqa: BLE001
            return nombre, exc

    from concurrent.futures import ThreadPoolExecutor, as_completed
    with ThreadPoolExecutor(max_workers=args.jobs) as ex:
        for fut in as_completed([ex.submit(bajar, t) for t in nuevas]):
            nombre, exc = fut.result()
            if exc:
                print("  ERROR bajando", nombre, exc, flush=True)
            else:
                bajados.append(nombre)
                print("  bajado", nombre, flush=True)
    if not bajados:
        return 0

    # 2) OCR (solo los bajados, reanudable dentro de la corrida)
    datos = {}
    if os.path.exists(ol.SALIDA):
        try:
            with open(ol.SALIDA, encoding="utf-8") as fh:
                datos = json.load(fh)
        except Exception:  # noqa: BLE001
            datos = {}

    def hacer(f):
        salida = {}
        for png in ol.recortes(os.path.join(ol.IMGS, f)):
            for psm in ol.PSM:
                salida[os.path.basename(png) + ":" + psm] = ol.ocr(png, psm)
        return f, salida

    pend = [f for f in bajados if f not in datos]
    print("OCR:", len(pend), flush=True)
    with ThreadPoolExecutor(max_workers=args.jobs) as ex:
        for i, fut in enumerate(as_completed([ex.submit(hacer, f) for f in pend]), 1):
            f, salida = fut.result()
            datos[f] = salida
            print("  OCR", f, "(%d/%d)" % (i, len(pend)), flush=True)
            if i % 5 == 0:
                ol.guardar(datos)
    ol.guardar(datos)

    # 3) extraer y decidir
    wb = load_workbook(EXCEL)
    ws = wb["Ofertas"]
    hdr = [c.value for c in ws[1]]
    i_id = hdr.index("id")
    ids = [r[i_id] for r in ws.iter_rows(min_row=2, values_only=True) if isinstance(r[i_id], int)]
    siguiente = (max(ids) + 1) if ids else 1
    existentes = numeros_existentes(ws, hdr)

    nuevas_ok, dudosas, dups = [], [], []
    for f in bajados:
        texto = texto_mejor(datos.get(f, {}))
        o = extraer(texto)
        if o["motivo"]:
            dudosas.append({"archivo": f, "motivo": o["motivo"], "texto": o["descripcion"]})
            continue
        if any(n in existentes for n in o["numeros"]):
            dups.append({"archivo": f, "numeros": o["numeros"],
                         "ya_existe": {n: existentes[n] for n in o["numeros"] if n in existentes}})
            continue
        fila = {
            "id": siguiente, "titulo": o["titulo"], "empresa": "",
            "ubicacion": o["ubicacion"], "sueldo": o["sueldo"],
            "descripcion": o["descripcion"], "enlace": "",
            "whatsapp": o["whatsapp"], "fecha": datetime.date.today().isoformat(),
            "fuente": "Foto", "destacado": "no", "visible": "si",
            "contacto": o["contacto"],
        }
        if not args.dry_run:
            ws.append([fila.get(h, "") for h in hdr])
        for n in o["numeros"]:
            existentes.setdefault(n, []).append(siguiente)
        nuevas_ok.append({"id": None if args.dry_run else siguiente, **o})
        siguiente += 1

    # 4) guardar
    if not args.dry_run:
        wb.save(EXCEL)
        with open(REV_JSON, "w", encoding="utf-8") as fh:
            json.dump({"agregadas": nuevas_ok, "dudosas": dudosas, "duplicadas": dups},
                      fh, ensure_ascii=False, indent=1)
        with open(REV_TXT, "w", encoding="utf-8") as fh:
            fh.write("AUTO desde Drive - %s\n" % datetime.date.today().isoformat())
            fh.write("agregadas: %d | dudosas: %d | duplicadas: %d\n\n" % (
                len(nuevas_ok), len(dudosas), len(dups)))
            for x in nuevas_ok:
                fh.write("[AGREGADA] %s -> %s | %s | %s\n" % (
                    x["archivo"], x["titulo"], x["ubicacion"], x["whatsapp"]))
            for x in dudosas:
                fh.write("[DUDA] %s -> %s\n" % (x["archivo"], x["motivo"]))
            for x in dups:
                fh.write("[DUPLICADA] %s -> %s\n" % (x["archivo"], x["numeros"]))
        estado["procesadas"] = sorted(hechas | set(bajados))
        guardar_estado(estado)
        if nuevas_ok:
            subprocess.run([sys.executable, os.path.join(BASE, "generar_datos_js.py")], check=False)
    else:
        print("(dry-run: no se escribe Excel ni estado)")

    print("\n--- AUTO ---")
    print("agregadas:", len(nuevas_ok), "| dudosas:", len(dudosas), "| duplicadas:", len(dups))
    for x in nuevas_ok:
        print("  +", x["titulo"], "|", x["ubicacion"], "|", x["whatsapp"])
    return 0


if __name__ == "__main__":
    sys.exit(main())
