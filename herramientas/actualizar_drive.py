# -*- coding: utf-8 -*-
"""Actualizacion SEMI-AUTOMATICA desde Google Drive.

Hace solo el trabajo pesado y deja las ofertas nuevas LISTAS PARA REVISAR
(no escribe nada en ofertas.xlsx ni publica por su cuenta, para no inventar
datos: respeta la REGLA DE ORO y el ANTI-DUPLICADOS).

Pasos:
  1. Baja de la carpeta publica de Drive las imagenes que falten en `images/`.
  2. Hace OCR solo de las imagenes NUEVAS de esta corrida (reanudable).
  3. Genera `herramientas/revision_pendiente.json` y `.txt` con, por cartel:
     texto leido, numeros, si el numero YA existe en el Excel (duplicado) y
     una pista de si parece oferta o no.

Uso:
    python3 herramientas/actualizar_drive.py                 # baja + OCR + revision
    python3 herramientas/actualizar_drive.py --prefijo IMG-202610
    python3 herramientas/actualizar_drive.py --no-descargar   # solo OCR/revision
    python3 herramientas/actualizar_drive.py --no-ocr          # solo baja + revision
    python3 herramientas/actualizar_drive.py --todo            # OCR de todo lo pendiente
    python3 herramientas/actualizar_drive.py --revisar         # revisar lo ya OCR'd
    python3 herramientas/actualizar_drive.py --jobs=6

Para que corra "solo" (cron cada 6 h, deja la bandeja lista para revisar):
    0 */6 * * * cd /var/www/html/Pagina_trabajo && python3 herramientas/actualizar_drive.py --jobs=4 >> /tmp/actualizar_drive.log 2>&1

IMPORTANTE: revisar `revision_pendiente` y registrar las que correspondan
(con `git commit`/`push` para publicar). El script NO publica solo.
"""
import datetime
import json
import os
import re
import sys
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import bajar_drive as bd          # noqa: E402
import ocr_lote as ol             # noqa: E402

DEFAULT_FOLDER = "1WkXyMareszXXN1LbLtQMl56Pjo-c8CP2"
REV_JSON = os.path.join(BASE, "herramientas", "revision_pendiente.json")
REV_TXT = os.path.join(BASE, "herramientas", "revision_pendiente.txt")
EXCEL = os.path.join(BASE, "ofertas.xlsx")
ESTADO = os.path.join(BASE, "herramientas", "drive_procesadas.json")

NO_OFERTA = ["se vende", "en venta", "alquila", "traspas", "lote", "terreno",
             "casa", "minidepart", "alquiler", "promocion", "chip", "claro",
             "wow phone", "celular", "recibo", "andamios", "encomienda",
             "consultorio de ecografias" , "se remata"]
OFERTA_KW = ["se necesita", "se solicita", "se busca", "requiere", "buscamos",
             "practicante", "operador", "conductor", "cocinero", "moz", "ayudante",
             "vajill", "personal", "postula", "convocatoria", "trabajo", "turno",
             "experiencia", "curriculum", "cv", "sueldo"]


def numeros(texto):
    return {re.sub(r"\D", "", m) for m in re.findall(r"9(?:\d[ .\-]?){8}", str(texto or ""))}


def texto_mejor(pasadas):
    return max(pasadas.values(), key=len) if pasadas else ""


def limpiar(texto):
    lineas = [re.sub(r"[ \t]+", " ", l).strip() for l in (texto or "").splitlines()]
    return " | ".join(l for l in lineas if len(l) >= 3)


def cargar_numeros_excel():
    existentes = {}
    if not os.path.exists(EXCEL):
        return existentes
    wb = load_workbook(EXCEL, read_only=True)
    ws = wb["Ofertas"]
    hdr = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    i_id = hdr.index("id")
    i_t = hdr.index("titulo")
    i_w = hdr.index("whatsapp")
    i_d = hdr.index("descripcion")
    for r in ws.iter_rows(min_row=2, values_only=True):
        for src in (r[i_w], r[i_d]):
            for n in numeros(src):
                existentes.setdefault(n, []).append({"id": r[i_id], "titulo": r[i_t]})
    wb.close()
    return existentes


def cargar_estado(ruta):
    if os.path.exists(ruta):
        try:
            with open(ruta, encoding="utf-8") as fh:
                return json.load(fh)
        except Exception:  # noqa: BLE001
            pass
    return {"procesadas": []}


def guardar_estado(ruta, estado):
    estado["actualizado"] = datetime.date.today().isoformat()
    tmp = ruta + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(estado, fh, ensure_ascii=False, indent=0)
    os.replace(tmp, ruta)


def descargar(folder_id, prefijo, jobs, hechas=None, limite=0):
    hechas = hechas or set()
    archivos = bd.listar(folder_id)
    tareas = []
    for fid, nombre in archivos:
        nombre = os.path.basename(nombre.strip())
        if not nombre or not nombre.startswith(prefijo):
            continue
        if os.path.splitext(nombre)[1].lower() not in bd.EXT_IMG:
            continue
        if nombre in hechas:
            continue
        destino = os.path.join(bd.IMGS, nombre)
        if os.path.exists(destino):
            continue
        tareas.append((fid, nombre, destino))
    tareas.sort(key=lambda t: t[1])
    if limite and limite > 0:
        tareas = tareas[:limite]
    print("por bajar de Drive:", len(tareas), flush=True)
    if not tareas:
        return []
    os.makedirs(bd.IMGS, exist_ok=True)

    def tarea(t):
        fid, nombre, destino = t
        try:
            bd.descargar(fid, destino)
            return nombre, None
        except Exception as exc:  # noqa: BLE001
            return nombre, exc

    bajados = []
    from concurrent.futures import ThreadPoolExecutor, as_completed
    with ThreadPoolExecutor(max_workers=jobs) as ex:
        for fut in as_completed([ex.submit(tarea, t) for t in tareas]):
            nombre, exc = fut.result()
            if exc:
                print("  ERROR", nombre, exc, flush=True)
            else:
                bajados.append(nombre)
                print("  bajado", nombre, flush=True)
    return bajados


def hacer_ocr(archivos, jobs):
    datos = {}
    if os.path.exists(ol.SALIDA):
        try:
            with open(ol.SALIDA, encoding="utf-8") as fh:
                datos = json.load(fh)
        except Exception:  # noqa: BLE001
            datos = {}
    pendientes = [f for f in archivos if f not in datos]
    print("OCR pendientes:", len(pendientes), "de", len(archivos), flush=True)
    if not pendientes:
        return datos, []

    hechos = []

    def proc(f):
        ruta = os.path.join(ol.IMGS, f)
        salida = {}
        for png in ol.recortes(ruta):
            for psm in ol.PSM:
                salida[os.path.basename(png) + ":" + psm] = ol.ocr(png, psm)
        return f, salida

    from concurrent.futures import ThreadPoolExecutor, as_completed
    with ThreadPoolExecutor(max_workers=jobs) as ex:
        for i, fut in enumerate(as_completed([ex.submit(proc, f) for f in pendientes]), 1):
            f, salida = fut.result()
            datos[f] = salida
            hechos.append(f)
            print("  OCR", f, "(%d/%d)" % (i, len(pendientes)), flush=True)
            if i % 5 == 0:
                ol.guardar(datos)
    ol.guardar(datos)
    return datos, hechos


def main():
    args = [a for a in sys.argv[1:]]
    if "-h" in args or "--help" in args:
        print(__doc__)
        return
    banderas = {a for a in args if a.startswith("--")}
    folder = DEFAULT_FOLDER
    for i, a in enumerate(args):
        if a == "--folder" and i + 1 < len(args):
            folder = bd.extraer_id(args[i + 1])
        elif a.startswith("--folder="):
            folder = bd.extraer_id(a.split("=", 1)[1])
    prefijo = ""
    for i, a in enumerate(args):
        if a == "--prefijo" and i + 1 < len(args):
            prefijo = args[i + 1]
        elif a.startswith("--prefijo="):
            prefijo = a.split("=", 1)[1]
    jobs = 6
    for a in args:
        if a.startswith("--jobs="):
            jobs = max(1, int(a.split("=", 1)[1]))
        elif a == "--jobs" and args.index(a) + 1 < len(args):
            jobs = max(1, int(args[args.index(a) + 1]))
    limite = 0
    for i, a in enumerate(args):
        if a.startswith("--limite="):
            limite = max(0, int(a.split("=", 1)[1]))
        elif a == "--limite" and i + 1 < len(args):
            limite = max(0, int(args[i + 1]))
    estado_path = ESTADO
    for i, a in enumerate(args):
        if a.startswith("--estado="):
            estado_path = a.split("=", 1)[1]
        elif a == "--estado" and i + 1 < len(args):
            estado_path = args[i + 1]
    forzar_ocr_todo = "--todo" in banderas
    revisar_todo = "--revisar" in banderas
    usar_estado = "--no-estado" not in banderas

    hechas = set()
    if usar_estado and not forzar_ocr_todo:
        hechas = set(cargar_estado(estado_path).get("procesadas", []))
    print("ya procesadas (estado):", len(hechas), flush=True)

    bajados = []
    if "--no-descargar" not in banderas:
        try:
            bajados = descargar(folder, prefijo, jobs, hechas=hechas, limite=limite)
        except Exception as exc:  # noqa: BLE001
            print("No se pudo leer/bajar de Drive:", exc)
            bajados = []
    else:
        print("(sin descargar)")

    datos = {}
    if os.path.exists(ol.SALIDA):
        try:
            with open(ol.SALIDA, encoding="utf-8") as fh:
                datos = json.load(fh)
        except Exception:  # noqa: BLE001
            datos = {}

    objetivo_ocr = []
    if "--no-ocr" not in banderas:
        if forzar_ocr_todo:
            objetivo_ocr = sorted(f for f in os.listdir(ol.IMGS)
                                  if f.startswith(prefijo) and f.lower().endswith((".jpg", ".jpeg", ".png")))
        else:
            objetivo_ocr = bajados
        datos, _ = hacer_ocr(objetivo_ocr, jobs)
    else:
        print("(sin OCR)")

    if usar_estado and bajados:
        est = cargar_estado(estado_path)
        base = set(est.get("procesadas", []))
        listos = [f for f in bajados if f in datos]
        if listos:
            est["procesadas"] = sorted(base | set(listos))
            guardar_estado(estado_path, est)
            print("estado: +%d procesadas" % len(listos), flush=True)

    # que carteles entrar a la bandeja de revision
    if revisar_todo:
        revisar = sorted(f for f in datos if f.startswith(prefijo))
    else:
        revisar = sorted(set(bajados) | set(objetivo_ocr))
        revisar = [f for f in revisar if f in datos]

    if not revisar:
        print("\nSin novedades para revisar (no hay imagenes nuevas ni OCR nuevo).")
        return

    existentes = cargar_numeros_excel()
    entradas = []
    nums_lote = {}
    for f in revisar:
        texto = texto_mejor(datos.get(f, {}))
        low = texto.lower()
        nums = sorted(numeros(texto) - {"988850241", "942668911"})
        ya = {n: existentes[n] for n in nums if n in existentes}
        for n in nums:
            nums_lote.setdefault(n, []).append(f)
        pos = any(k in low for k in OFERTA_KW) and not any(k in low for k in NO_OFERTA)
        motivo = "posible oferta" if pos else "revisar (no parece oferta)"
        if ya:
            motivo = "DUPLICADO por numero"
        entradas.append({
            "archivo": f,
            "posible_oferta": pos,
            "motivo": motivo,
            "numeros": nums,
            "ya_existe": ya,
            "texto": limpiar(texto),
        })

    with open(REV_JSON, "w", encoding="utf-8") as fh:
        json.dump(entradas, fh, ensure_ascii=False, indent=1)

    with open(REV_TXT, "w", encoding="utf-8") as fh:
        fh.write("REVISION DE CARTELES NUEVOS - confirmar antes de registrar\n")
        fh.write("=" * 60 + "\n")
        for e in entradas:
            fh.write("\n### %s  [%s]\n" % (e["archivo"], e["motivo"]))
            if e["numeros"]:
                fh.write("numeros: %s\n" % ", ".join(e["numeros"]))
            if e["ya_existe"]:
                for n, v in e["ya_existe"].items():
                    fh.write("  YA EXISTE %s -> %s\n" % (n, v))
            fh.write(e["texto"] + "\n")

    con_num = sum(1 for e in entradas if e["numeros"])
    dup = sum(1 for e in entradas if e["ya_existe"])
    posibles = sum(1 for e in entradas if e["posible_oferta"])
    print("\n--- REVISION LISTA ---")
    print("carteles nuevos:", len(entradas))
    print("con numero:", con_num, "| posibles ofertas:", posibles, "| duplicados:", dup)
    print("archivo:", REV_JSON)
    print("legible:", REV_TXT)
    print("\nSiguiente: revisar y decir que ofertas registrar; luego commit/push.")


if __name__ == "__main__":
    main()
