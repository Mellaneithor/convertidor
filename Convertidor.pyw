#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CONVERTIDOR  ·  PDF · EPUB · Word y mas
=======================================

Un solo archivo. Lo unico que necesitas es Python 3 (python.org).

  * Doble clic en este archivo para abrirlo.
  * La primera vez instala solo las piezas que le faltan
    (necesita internet unos minutos, una sola vez).
  * Despues funciona sin internet y tus archivos nunca salen de tu computador.

Uso por terminal (opcional):
  python Convertidor.pyw libro.epub pdf
  python Convertidor.pyw documento.pdf docx
  python Convertidor.pyw --probar
"""

import heapq
import importlib
import importlib.util
import logging
import math
import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import warnings
from functools import lru_cache
from pathlib import Path

warnings.filterwarnings("ignore")

# Con pythonw (sin consola) stdout/stderr no existen: los redirigimos a la nada.
for _nombre in ("stdout", "stderr"):
    if getattr(sys, _nombre) is None:
        setattr(sys, _nombre, open(os.devnull, "w", encoding="utf-8"))

ES_WINDOWS = sys.platform.startswith("win")
ES_MAC = sys.platform == "darwin"
CONGELADO = getattr(sys, "frozen", False)  # True cuando corre como .exe


def carpeta_base():
    return Path(sys.executable).parent if CONGELADO else Path(os.path.abspath(__file__)).parent

# En Windows, evita que aparezcan ventanas negras al usar herramientas internas.
if ES_WINDOWS:
    _SIN_VENTANA = 0x08000000
    _popen_original = subprocess.Popen.__init__

    def _popen_silencioso(self, *a, **kw):
        kw["creationflags"] = kw.get("creationflags", 0) | _SIN_VENTANA
        _popen_original(self, *a, **kw)

    subprocess.Popen.__init__ = _popen_silencioso


# =============================================================================
#  PIEZAS NECESARIAS (se instalan solas la primera vez)
# =============================================================================

PAQUETES = [
    # (nombre visible, paquete pip, para que sirve, obligatorio)
    ("PyMuPDF", "pymupdf", "Lee y crea PDF y EPUB", True),
    ("pdf2docx", "pdf2docx", "Convierte PDF a Word", True),
    ("Pandoc", "pypandoc_binary", "Word, EPUB, HTML, Markdown", True),
    ("Arrastrar y soltar", "tkinterdnd2", "Opcional, para soltar archivos", False),
]


def _pandoc_ok():
    try:
        import pypandoc
        pypandoc.get_pandoc_version()
        return True
    except Exception:
        return False


def paquete_instalado(pip_name):
    if pip_name == "pypandoc_binary":
        return importlib.util.find_spec("pypandoc") is not None and _pandoc_ok()
    return importlib.util.find_spec(pip_name) is not None


def faltan_obligatorios():
    if CONGELADO:
        return []
    return [p for p in PAQUETES if p[3] and not paquete_instalado(p[1])]


def python_consola():
    """El python.exe (no pythonw.exe) para ejecutar pip."""
    exe = Path(sys.executable)
    if exe.name.lower() == "pythonw.exe":
        alt = exe.with_name("python.exe")
        if alt.exists():
            return str(alt)
    return str(exe)


def python_ventana():
    """El pythonw.exe para reabrir la app sin consola."""
    exe = Path(sys.executable)
    if ES_WINDOWS and exe.name.lower() == "python.exe":
        alt = exe.with_name("pythonw.exe")
        if alt.exists():
            return str(alt)
    return str(exe)


def instalar_paquete(pip_name, linea=lambda s: None):
    """Instala un paquete con pip. Devuelve (ok, ultimas_lineas)."""
    base = [python_consola(), "-m", "pip", "install", "--disable-pip-version-check",
            "--no-warn-script-location", pip_name]
    ultimas = []
    for intento in range(2):
        p = subprocess.Popen(base, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                             text=True, encoding="utf-8", errors="replace")
        for l in p.stdout:
            l = l.strip()
            if l:
                ultimas = (ultimas + [l])[-6:]
                linea(l)
        if p.wait() == 0:
            importlib.invalidate_caches()
            return True, ultimas
        texto = " ".join(ultimas).lower()
        if intento == 0 and "no module named pip" in texto:
            linea("Preparando el instalador de Python...")
            subprocess.run([python_consola(), "-m", "ensurepip", "--upgrade"],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            continue
        break
    return False, ultimas


# =============================================================================
#  MOTOR DE CONVERSION
# =============================================================================

def _buscar_programa(nombres, rutas_extra):
    for n in nombres:
        p = shutil.which(n)
        if p:
            return p
    for r in rutas_extra:
        if Path(r).exists():
            return r
    return None


CALIBRE = _buscar_programa(["ebook-convert"], [
    r"C:\Program Files\Calibre2\ebook-convert.exe",
    r"C:\Program Files (x86)\Calibre2\ebook-convert.exe",
    "/Applications/calibre.app/Contents/MacOS/ebook-convert",
])
LIBREOFFICE = _buscar_programa(["soffice", "libreoffice"], [
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
])


class _ProgresoPdf2docx(logging.Handler):
    """Lee los mensajes de pdf2docx para saber en que pagina va."""

    def __init__(self, prog):
        super().__init__()
        self.prog, self.fase = prog, 0

    def emit(self, rec):
        try:
            m = rec.getMessage()
        except Exception:
            return
        if "[4/4]" in m:
            self.fase = 1
        r = re.search(r"\((\d+)/(\d+)\)\s*Page", m)
        if r:
            i, n = int(r.group(1)), int(r.group(2))
            self.prog(0.04 + 0.48 * self.fase + 0.48 * i / max(n, 1))


def pdf_a_docx(ent, sal, prog):
    from pdf2docx import Converter
    h = _ProgresoPdf2docx(prog)
    raiz = logging.getLogger()
    nivel = raiz.level
    raiz.addHandler(h)
    raiz.setLevel(logging.INFO)
    try:
        cv = Converter(str(ent))
        try:
            cv.convert(str(sal))
        finally:
            cv.close()
    finally:
        raiz.removeHandler(h)
        raiz.setLevel(nivel)


def pdf_a_txt(ent, sal, prog):
    import pymupdf
    partes = []
    with pymupdf.open(str(ent)) as doc:
        n = doc.page_count
        for i, pag in enumerate(doc):
            partes.append(pag.get_text())
            prog((i + 1) / max(n, 1))
    sal.write_text("\n\n".join(partes), encoding="utf-8")


def pdf_a_html(ent, sal, prog):
    import pymupdf
    partes = []
    with pymupdf.open(str(ent)) as doc:
        n = doc.page_count
        for i, pag in enumerate(doc):
            partes.append(pag.get_text("html"))
            prog((i + 1) / max(n, 1))
    sal.write_text("<!DOCTYPE html><html><head><meta charset='utf-8'></head><body>\n"
                   + "\n".join(partes) + "\n</body></html>", encoding="utf-8")


def epub_a_pdf(ent, sal, prog):
    import pymupdf
    with pymupdf.open(str(ent)) as doc:
        doc.layout(width=420, height=595, fontsize=11)  # tamano de libro (A5)
        n = doc.page_count
        out = pymupdf.open()
        paso = 25
        for i in range(0, n, paso):
            j = min(i + paso, n) - 1
            with pymupdf.open("pdf", doc.convert_to_pdf(i, j)) as parte:
                out.insert_pdf(parte)
            prog((j + 1) / max(n, 1) * 0.95)
        try:  # indice de capitulos (marcadores)
            toc = [e for e in doc.get_toc() if 1 <= e[2] <= n]
            if toc:
                out.set_toc(toc)
        except Exception:
            pass
        out.save(str(sal), garbage=3, deflate=True)
        out.close()


PANDOC_FMT = {"epub": "epub", "docx": "docx", "odt": "odt",
              "html": "html", "md": "markdown", "txt": "plain"}


def con_pandoc(origen, destino):
    def conv(ent, sal, prog):
        import pypandoc
        fmt_in = "markdown" if origen == "txt" else PANDOC_FMT[origen]
        args = ["--standalone"]
        if destino == "html":
            args.append("--embed-resources")
        if destino == "epub":
            args += ["--metadata", f"title={ent.stem}"]
        pypandoc.convert_file(str(ent), PANDOC_FMT[destino], format=fmt_in,
                              outputfile=str(sal), extra_args=args)
    return conv


def con_calibre(ent, sal, prog):
    p = subprocess.Popen([CALIBRE, str(ent), str(sal)], stdout=subprocess.PIPE,
                         stderr=subprocess.STDOUT, text=True, encoding="utf-8", errors="replace")
    cola = []
    for l in p.stdout:
        cola = (cola + [l.strip()])[-8:]
        m = re.match(r"\s*(\d+)%", l)
        if m:
            prog(int(m.group(1)) / 100)
    if p.wait() != 0:
        raise RuntimeError("Calibre no pudo convertirlo. " + " ".join(cola[-2:]))


def con_libreoffice(ent, sal, prog):
    with tempfile.TemporaryDirectory() as tmp:
        r = subprocess.run([LIBREOFFICE, "--headless", "--convert-to", "pdf", "--outdir", tmp,
                            str(ent)], stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        hecho = Path(tmp) / (ent.stem + ".pdf")
        if r.returncode != 0 or not hecho.exists():
            raise RuntimeError("LibreOffice no pudo convertirlo.")
        shutil.move(str(hecho), str(sal))


def construir_grafo():
    g = {}

    def add(a, b, costo, fn, nombre):
        if (a, b) not in g or g[(a, b)][0] > costo:
            g[(a, b)] = (costo, fn, nombre)

    add("pdf", "docx", 1, pdf_a_docx, "pdf2docx")
    add("pdf", "txt", 1, pdf_a_txt, "PyMuPDF")
    add("pdf", "html", 2, pdf_a_html, "PyMuPDF")
    add("epub", "pdf", 1, epub_a_pdf, "PyMuPDF")
    for a in PANDOC_FMT:
        for b in PANDOC_FMT:
            if a != b:
                add(a, b, 1, con_pandoc(a, b), "Pandoc")
    if LIBREOFFICE:
        for a in ("docx", "doc", "odt", "rtf", "html", "txt"):
            add(a, "pdf", 0.5, con_libreoffice, "LibreOffice")
    if CALIBRE:
        for a in ["epub", "mobi", "azw3", "fb2", "pdf", "docx", "txt", "html", "odt", "rtf"]:
            for b in ["epub", "mobi", "azw3", "fb2", "pdf", "docx", "txt"]:
                if a != b:
                    add(a, b, 1.5 if (a, b) == ("pdf", "docx") else 0.8, con_calibre, "Calibre")
    return g


GRAFO = construir_grafo()
ENTRADAS = sorted({a for a, _ in GRAFO})
SALIDAS = sorted({b for _, b in GRAFO})


@lru_cache(maxsize=None)
def buscar_ruta(origen, destino):
    dist, previo, cola = {origen: 0}, {}, [(0, origen)]
    while cola:
        d, nodo = heapq.heappop(cola)
        if nodo == destino:
            break
        if d > dist.get(nodo, 1e9):
            continue
        for (a, b), (costo, fn, nombre) in GRAFO.items():
            if a == nodo:
                nd = d + costo + 0.3
                if nd < dist.get(b, 1e9):
                    dist[b] = nd
                    previo[b] = (a, fn, nombre)
                    heapq.heappush(cola, (nd, b))
    if destino not in previo:
        return None
    ruta, nodo = [], destino
    while nodo != origen:
        a, fn, nombre = previo[nodo]
        ruta.append((a, nodo, fn, nombre))
        nodo = a
    return tuple(reversed(ruta))


def formato_de(ruta):
    ext = Path(ruta).suffix.lower().lstrip(".")
    return {"htm": "html", "xhtml": "html", "markdown": "md", "text": "txt"}.get(ext, ext)


def convertir(entrada, destino, carpeta=None, progreso=None):
    """Convierte un archivo. progreso(fraccion, limite_del_paso)."""
    progreso = progreso or (lambda f, lim: None)
    entrada = Path(entrada).resolve()
    origen = formato_de(entrada)
    destino = {"word": "docx"}.get(destino.lower().lstrip("."), destino.lower().lstrip("."))
    if not entrada.exists():
        raise FileNotFoundError("No se encontró el archivo.")
    if origen == destino:
        raise ValueError("Ya está en ese formato.")
    ruta = buscar_ruta(origen, destino)
    if not ruta:
        raise ValueError(f"No se puede pasar de {origen.upper()} a {destino.upper()}.")

    carpeta = Path(carpeta) if carpeta else entrada.parent
    carpeta.mkdir(parents=True, exist_ok=True)
    salida = carpeta / f"{entrada.stem}.{destino}"
    n = 1
    while salida.exists():
        salida = carpeta / f"{entrada.stem} ({n}).{destino}"
        n += 1

    total = len(ruta)
    with tempfile.TemporaryDirectory() as tmp:
        actual = entrada
        for i, (a, b, fn, nombre) in enumerate(ruta):
            base, fin = i / total, (i + 1) / total
            progreso(base, fin)
            sig = Path(tmp) / f"paso{i}.{b}"
            fn(actual, sig, lambda p, base=base, fin=fin:
               progreso(base + (fin - base) * max(0.0, min(1.0, p)), fin))
            actual = sig
        if not actual.exists() or actual.stat().st_size == 0:
            raise RuntimeError("El archivo resultante salió vacío.")
        shutil.move(str(actual), str(salida))
    progreso(1, 1)
    return salida


def mensaje_amigable(e):
    t = str(e)
    tl = t.lower()
    if isinstance(e, FileNotFoundError):
        return "No se encontró el archivo."
    if "password" in tl or "encrypt" in tl:
        return "El archivo tiene contraseña."
    if isinstance(e, MemoryError):
        return "El archivo es demasiado grande para la memoria."
    t = re.sub(r"\s+", " ", t).strip()
    return (t[:150] + "...") if len(t) > 150 else (t or type(e).__name__)


PRUEBAS = [("md", "epub", "Texto  →  EPUB"), ("epub", "pdf", "EPUB  →  PDF"),
           ("pdf", "docx", "PDF  →  Word"), ("docx", "pdf", "Word  →  PDF"),
           ("pdf", "epub", "PDF  →  EPUB"), ("epub", "txt", "EPUB  →  Texto")]


def ejecutar_pruebas(al_empezar, al_terminar):
    with tempfile.TemporaryDirectory() as tmp:
        base = Path(tmp) / "prueba.md"
        base.write_text("# Capitulo 1\n\nHola, esto es una **prueba**: ñandú, canción, café.\n\n"
                        "- uno\n- dos\n\n# Capitulo 2\n\nFin de la prueba.\n", encoding="utf-8")
        hechos = {"md": base}
        bien = 0
        for i, (a, b, nombre) in enumerate(PRUEBAS):
            al_empezar(i)
            try:
                if a not in hechos:
                    raise RuntimeError("fallo un paso anterior")
                sal = convertir(hechos[a], b, Path(tmp) / f"t{i}")
                hechos.setdefault(b, sal)
                bien += 1
                al_terminar(i, True, "")
            except Exception as e:
                al_terminar(i, False, mensaje_amigable(e))
    return bien


# =============================================================================
#  ICONO Y CREACION DEL PROGRAMA .EXE
# =============================================================================

def _png(w, h, rgba):
    import struct
    import zlib
    filas = b"".join(b"\x00" + rgba[y * w * 4:(y + 1) * w * 4] for y in range(h))

    def bloque(tipo, datos):
        return (struct.pack(">I", len(datos)) + tipo + datos
                + struct.pack(">I", zlib.crc32(tipo + datos) & 0xffffffff))
    return (b"\x89PNG\r\n\x1a\n" + bloque(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 6, 0, 0, 0))
            + bloque(b"IDAT", zlib.compress(filas, 9)) + bloque(b"IEND", b""))


def crear_icono_png(n=256):
    """Dibuja el icono (cuadro con degradado y dos flechas) pixel por pixel."""
    r = n * .27
    pix = bytearray(n * n * 4)

    def en_flechas(x, y):
        for cy, dirc in ((.37 * n, 1), (.63 * n, -1)):
            if abs(y - cy) <= .036 * n and .25 * n <= x <= .75 * n:
                if (dirc == 1 and x <= .62 * n) or (dirc == -1 and x >= .38 * n):
                    return True
            base = .60 * n if dirc == 1 else .40 * n
            punta = .78 * n if dirc == 1 else .22 * n
            f = (x - base) / (punta - base)
            if 0 <= f <= 1 and abs(y - cy) <= .12 * n * (1 - f):
                return True
        return False

    muestras = ((.25, .25), (.75, .25), (.25, .75), (.75, .75))
    for y in range(n):
        for x in range(n):
            # transparencia de las esquinas redondeadas (suavizada)
            dx = max(r - (x + .5), (x + .5) - (n - r), 0)
            dy = max(r - (y + .5), (y + .5) - (n - r), 0)
            a = max(0.0, min(1.0, r - math.hypot(dx, dy) + .5))
            if a <= 0:
                continue
            R, G, B = _rgb(grad((x + y) / (2 * n) * .35))
            blanco = sum(en_flechas(x + sx, y + sy) for sx, sy in muestras) / 4
            R, G, B = (int(R + (255 - R) * blanco), int(G + (255 - G) * blanco), int(B + (255 - B) * blanco))
            i = (y * n + x) * 4
            pix[i:i + 4] = bytes((R, G, B, int(255 * a)))
    return _png(n, n, bytes(pix))


def logo_png(n, margen=0.0):
    """Logo "Mellapps M-Convert": hoja con una M y una insignia de conversion.
    Se dibuja con PyMuPDF (bordes suaves) y se pinta con degradados usando numpy.
    margen: aire alrededor (los iconos de Mac usan ~10%)."""
    total = n
    n = max(8, int(round(n * (1 - 2 * margen))))
    try:
        import numpy as np
        import pymupdf
    except Exception:
        return crear_icono_png(total)

    def rgb(h):
        return np.array([int(h[i:i + 2], 16) for i in (1, 3, 5)], float) / 255.0

    def gradiente(colores, ang=45):
        y, x = np.mgrid[0:n, 0:n] / max(n - 1, 1)
        a = math.radians(ang)
        u = np.clip((x * math.cos(a) + y * math.sin(a)) / (math.cos(a) + math.sin(a)), 0, 1)
        u = u * (len(colores) - 1)
        i = np.minimum(u.astype(int), len(colores) - 2)
        f = (u - i)[..., None]
        c = np.array([rgb(k) for k in colores])
        return c[i] * (1 - f) + c[i + 1] * f

    def mascara(dibujar):
        doc = pymupdf.open()
        pag = doc.new_page(width=256, height=256)
        sh = pag.new_shape()
        dibujar(sh)
        sh.commit()
        pm = pag.get_pixmap(matrix=pymupdf.Matrix(n / 256, n / 256), alpha=True)
        return np.frombuffer(pm.samples, np.uint8).reshape(pm.h, pm.w, pm.n)[..., 3] / 255.0

    img = np.zeros((n, n, 4))

    def capa(m, color):
        a = m[..., None]
        img[..., :3] = img[..., :3] * (1 - a) + np.broadcast_to(color, (n, n, 3)) * a
        img[..., 3] = img[..., 3] * (1 - m) + m

    def poli(sh, pts, ancho=0, relleno=True, cerrar=True, union=1, punta=0):
        sh.draw_polyline(pts + ([pts[0]] if cerrar else []))
        sh.finish(color=(0, 0, 0) if ancho else None, fill=(0, 0, 0) if relleno else None,
                  width=ancho or 1, lineJoin=union, lineCap=punta, closePath=cerrar)

    def fondo(sh):
        sh.draw_rect(pymupdf.Rect(6, 6, 250, 250), radius=58 / 244)
        sh.finish(color=None, fill=(0, 0, 0))
    capa(mascara(fondo), gradiente(STOPS[:4]))
    capa(mascara(lambda sh: poli(sh, [(62, 42), (152, 42), (188, 78), (188, 222), (62, 222)])) * .22,
         rgb("#2a0a4a"))
    capa(mascara(lambda sh: poli(sh, [(56, 34), (146, 34), (182, 70), (182, 214), (56, 214)], ancho=10)),
         rgb("#ffffff"))
    capa(mascara(lambda sh: poli(sh, [(146, 34), (146, 70), (182, 70)], ancho=10)), rgb("#e4d8ff"))
    capa(mascara(lambda sh: poli(sh, [(80, 160), (80, 90), (115, 132), (150, 90), (150, 160)], ancho=24,
                                 relleno=False, cerrar=False, punta=1)),
         gradiente(["#6a3dff", "#c03cff", "#ff3d8c"], ang=0))
    cx, cy, R = 190, 194, 50

    def circulo(r):
        def d(sh):
            sh.draw_circle((cx, cy), r)
            sh.finish(color=None, fill=(0, 0, 0))
        return d
    capa(mascara(circulo(R)), rgb("#ffffff"))
    capa(mascara(circulo(R - 9)), gradiente(["#ff4d9d", "#ff8a4d"], ang=60))

    def flechas(sh):
        r = 22
        for a0, a1 in ((200, 330), (20, 150)):
            pts = [(cx + r * math.cos(math.radians(a0 + (a1 - a0) * k / 23)),
                    cy + r * math.sin(math.radians(a0 + (a1 - a0) * k / 23))) for k in range(24)]
            poli(sh, pts, ancho=8, relleno=False, cerrar=False, punta=1)
            a = math.radians(a1)
            px, py = cx + r * math.cos(a), cy + r * math.sin(a)
            tx, ty, nx, ny = -math.sin(a), math.cos(a), math.cos(a), math.sin(a)
            poli(sh, [(px + tx * 13, py + ty * 13), (px + nx * 11, py + ny * 11), (px - nx * 11, py - ny * 11)],
                 ancho=2)
    capa(mascara(flechas), rgb("#ffffff"))
    datos = (np.clip(img, 0, 1) * 255 + .5).astype(np.uint8)
    if total != n:
        a = (total - n) // 2
        datos = np.pad(datos, ((a, total - n - a), (a, total - n - a), (0, 0)))
    return _png(total, total, datos.tobytes())


TAMANOS_ICO = (16, 24, 32, 48, 64, 128, 256)


def crear_ico():
    """Archivo .ico con varios tamanos, para que se vea nitido en todas partes."""
    import struct
    pngs = [logo_png(t) for t in TAMANOS_ICO]
    cab = struct.pack("<HHH", 0, 1, len(pngs))
    pos = 6 + 16 * len(pngs)
    entradas = b""
    for t, png in zip(TAMANOS_ICO, pngs):
        entradas += struct.pack("<BBBBHHII", t % 256, t % 256, 0, 0, 1, 32, len(png), pos)
        pos += len(png)
    return cab + entradas + b"".join(pngs)


def carpeta_datos():
    if ES_MAC:
        base = str(Path.home() / "Library" / "Application Support")
    else:
        base = os.environ.get("LOCALAPPDATA") or str(Path.home() / ".local" / "share")
    d = Path(base) / "Mellapps" / "Convertidor"
    d.mkdir(parents=True, exist_ok=True)
    return d


def archivo_icono():
    """Guarda (una sola vez) el icono .ico y lo devuelve."""
    ico = carpeta_datos() / "convertidor_v2.ico"
    if not ico.exists():
        ico.write_bytes(crear_ico())
    return ico


VERSION = "1.0"
NOMBRE_REGISTRO = "MellappsConvertidor"

PASOS_EXE = ["Descargar el empaquetador (PyInstaller)", "Preparar ícono y pantalla de carga",
             "Empaquetar el programa  ·  tarda 2 a 6 minutos", "Crear el instalador  ·  1 a 3 minutos",
             "Guardar el instalador en el Escritorio"]


def _powershell(script):
    r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", script],
                       stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
                       encoding="utf-8", errors="replace")
    return r.returncode, r.stdout.strip(), r.stderr.strip()


def carpeta_escritorio():
    if not ES_WINDOWS:
        return Path.home()
    cod, out, err = _powershell("[Environment]::GetFolderPath('Desktop')")
    lineas = [l for l in out.splitlines() if l.strip()]
    return Path(lineas[-1].strip()) if cod == 0 and lineas else Path.home() / "Desktop"


def crear_accesos_directos(exe, argumentos="", icono=None, escritorio=True):
    q = lambda v: str(v).replace("'", "''")  # noqa: E731
    icono = icono or exe
    carpetas = "[Environment]::GetFolderPath('Programs')"
    if escritorio:
        carpetas = "[Environment]::GetFolderPath('Desktop'), " + carpetas
    ps = f"""$sh = New-Object -ComObject WScript.Shell
foreach ($d in @({carpetas})) {{
  $l = $sh.CreateShortcut((Join-Path $d 'Convertidor.lnk'))
  $l.TargetPath = '{q(exe)}'
  $l.Arguments = '{q(argumentos)}'
  $l.WorkingDirectory = '{q(Path(exe).parent)}'
  $l.IconLocation = '{q(icono)},0'
  $l.Description = 'Mellapps - Convertidor de documentos'
  $l.Save()
}}"""
    cod, out, err = _powershell(ps)
    if cod != 0:
        raise RuntimeError("No se pudieron crear los accesos directos. " + err[-200:])


def carpeta_instalacion():
    base = os.environ.get("LOCALAPPDATA") or str(Path.home() / ".local" / "share")
    return Path(base) / "Programs" / "Mellapps"


def registrar_desinstalador(exe, carpeta, desinstalar_cmd=None, icono=None):
    """Hace que aparezca en Configuracion > Aplicaciones (sin pedir administrador)."""
    import winreg
    peso = sum(f.stat().st_size for f in Path(carpeta).rglob("*") if f.is_file()) // 1024
    desinstalar_cmd = desinstalar_cmd or f'"{exe}" --desinstalar'
    icono = icono or exe
    clave = winreg.CreateKey(winreg.HKEY_CURRENT_USER,
                             r"Software\Microsoft\Windows\CurrentVersion\Uninstall" + "\\" + NOMBRE_REGISTRO)
    for nombre, valor in (("DisplayName", "Convertidor (Mellapps)"), ("DisplayVersion", VERSION),
                          ("Publisher", "Mellapps"), ("DisplayIcon", f"{icono},0"),
                          ("InstallLocation", str(carpeta)),
                          ("UninstallString", desinstalar_cmd)):
        winreg.SetValueEx(clave, nombre, 0, winreg.REG_SZ, valor)
    for nombre, valor in (("NoModify", 1), ("NoRepair", 1), ("EstimatedSize", int(peso))):
        winreg.SetValueEx(clave, nombre, 0, winreg.REG_DWORD, valor)
    winreg.CloseKey(clave)


def _misma_ruta(a, b):
    try:
        return os.path.normcase(str(Path(a).resolve())) == os.path.normcase(str(Path(b).resolve()))
    except OSError:
        return False


def carpeta_programa():
    return carpeta_instalacion() / "Convertidor"


def esta_instalado_aqui():
    """True si este archivo ya es la copia instalada."""
    if ES_MAC:
        b = carpeta_base()
        return b.name == "Resources" and b.parent.name == "Contents" and b.parent.parent.suffix == ".app"
    return _misma_ruta(carpeta_base(), carpeta_programa())


def leer_config():
    import json
    try:
        return json.loads((carpeta_datos() / "config.json").read_text(encoding="utf-8"))
    except Exception:
        return {}


def guardar_config(**cambios):
    import json
    try:
        cfg = leer_config()
        cfg.update(cambios)
        (carpeta_datos() / "config.json").write_text(json.dumps(cfg), encoding="utf-8")
    except Exception:
        pass


def instalar_pyw(prog=lambda f, txt: None, escritorio=True):
    """Instalacion rapida en este PC: copia el programa, crea el icono y los accesos directos."""
    destino = carpeta_programa()
    prog(.08, "Copiando el programa…")
    destino.mkdir(parents=True, exist_ok=True)
    script = destino / "Convertidor.pyw"
    origen = Path(os.path.abspath(__file__))
    if not _misma_ruta(origen, script):
        shutil.copy2(origen, script)
    prog(.35, "Dibujando el ícono…")
    ico = destino / "convertidor.ico"
    ico.write_bytes(crear_ico())
    pyw = python_ventana()
    if ES_WINDOWS:
        prog(.65, "Creando accesos directos…")
        crear_accesos_directos(pyw, f'"{script}"', ico, escritorio=escritorio)
        prog(.88, "Registrando en Aplicaciones…")
        registrar_desinstalador(pyw, destino, f'"{pyw}" "{script}" --desinstalar', ico)
    prog(1.0, "Listo")
    guardar_config(bienvenida=True)
    return script


# ----------------------------------------------------------------- Mac

def ruta_app_mac():
    """Donde vive Convertidor.app (si ya existe, ahi mismo; si no, en Aplicaciones)."""
    sistema = Path("/Applications/Convertidor.app")
    usuario = Path.home() / "Applications" / "Convertidor.app"
    for r in (sistema, usuario):
        if r.exists():
            return r
    return sistema if os.access("/Applications", os.W_OK) else usuario


def crear_icns():
    """Icono de Mac (.icns) con todos los tamanos, en formato PNG."""
    import struct
    tipos = [("icp4", 16), ("icp5", 32), ("ic07", 128), ("ic08", 256), ("ic09", 512), ("ic10", 1024),
             ("ic11", 32), ("ic12", 64), ("ic13", 256), ("ic14", 512)]
    hechos = {}
    cuerpo = b""
    for tipo, n in tipos:
        if n not in hechos:
            hechos[n] = logo_png(n, margen=.09)
        cuerpo += tipo.encode() + struct.pack(">I", 8 + len(hechos[n])) + hechos[n]
    return b"icns" + struct.pack(">I", 8 + len(cuerpo)) + cuerpo


# El instalador de Mac trae su propio Python (portatil) y avisa con esta variable.
PYTHON_PORTATIL = os.environ.get("MELLAPPS_PYTHON_PORTATIL") == "1"

LANZADOR_MAC = """#!/bin/bash
# Abre Convertidor (Mellapps) con el Python que viene dentro de la app.
DIR="$(cd "$(dirname "$0")/../Resources" && pwd)"
PYDIR="$DIR/python"
if [ -x "$PYDIR/bin/python3" ]; then
  for d in "$PYDIR"/lib/tcl[89].[0-9]*; do [ -f "$d/init.tcl" ] && export TCL_LIBRARY="$d"; done
  for d in "$PYDIR"/lib/tk[89].[0-9]*; do [ -f "$d/tk.tcl" ] && export TK_LIBRARY="$d"; done
  exec "$PYDIR/bin/python3" "$DIR/Convertidor.py" "$@"
fi
for PY in {pythons}; do
  if [ -x "$PY" ]; then exec "$PY" "$DIR/Convertidor.py" "$@"; fi
done
/usr/bin/osascript -e 'display dialog "Falta una parte de Convertidor. Abre otra vez Instalar Convertidor para repararlo." buttons {{"OK"}} default button 1 with title "Convertidor" with icon caution'
"""


def agregar_al_dock(app):
    try:
        r = subprocess.run(["defaults", "read", "com.apple.dock", "persistent-apps"],
                           stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True)
        if str(app) in r.stdout:
            return
        entrada = ("<dict><key>tile-data</key><dict><key>file-data</key><dict>"
                   f"<key>_CFURLString</key><string>{app}</string>"
                   "<key>_CFURLStringType</key><integer>0</integer></dict></dict></dict>")
        subprocess.run(["defaults", "write", "com.apple.dock", "persistent-apps", "-array-add", entrada])
        subprocess.run(["killall", "Dock"])
    except Exception:
        pass


def instalar_mac(prog=lambda f, txt: None, dock=True):
    """Crea Convertidor.app en Aplicaciones (con su icono) que abre el programa con Python."""
    import plistlib
    import shlex
    app = ruta_app_mac()
    app.parent.mkdir(parents=True, exist_ok=True)
    nuevo = app.with_name("Convertidor.app.nuevo")
    shutil.rmtree(nuevo, ignore_errors=True)
    prog(.08, "Creando la aplicación…")
    (nuevo / "Contents" / "MacOS").mkdir(parents=True)
    (nuevo / "Contents" / "Resources").mkdir(parents=True)
    shutil.copy2(os.path.abspath(__file__), nuevo / "Contents" / "Resources" / "Convertidor.py")
    prog(.15, "Dibujando el ícono…")
    (nuevo / "Contents" / "Resources" / "convertidor.icns").write_bytes(crear_icns())
    if PYTHON_PORTATIL:  # la app se lleva su propio Python con todos los componentes
        prog(.3, "Copiando componentes…")
        shutil.copytree(sys.prefix, nuevo / "Contents" / "Resources" / "python", symlinks=True,
                        ignore=shutil.ignore_patterns("__pycache__"))
    prog(.7, "Preparando la aplicación…")
    with open(nuevo / "Contents" / "Info.plist", "wb") as fh:
        plistlib.dump({
            "CFBundleName": "Convertidor", "CFBundleDisplayName": "Convertidor",
            "CFBundleIdentifier": "com.mellapps.convertidor", "CFBundleExecutable": "Convertidor",
            "CFBundleIconFile": "convertidor", "CFBundlePackageType": "APPL",
            "CFBundleInfoDictionaryVersion": "6.0", "CFBundleVersion": VERSION,
            "CFBundleShortVersionString": VERSION, "LSMinimumSystemVersion": "10.13",
            "NSHighResolutionCapable": True, "NSHumanReadableCopyright": "Mellapps",
        }, fh)
    pythons = [] if PYTHON_PORTATIL else [sys.executable]
    pythons += ["/Library/Frameworks/Python.framework/Versions/Current/bin/python3",
               "/usr/local/bin/python3", "/opt/homebrew/bin/python3"]
    lanzador = nuevo / "Contents" / "MacOS" / "Convertidor"
    lanzador.write_text(LANZADOR_MAC.format(pythons=" ".join(shlex.quote(p) for p in pythons)), encoding="utf-8")
    os.chmod(lanzador, 0o755)
    if app.exists():
        try:
            shutil.rmtree(app)
        except OSError:
            raise RuntimeError("Cierra Convertidor y vuelve a intentar.")
    nuevo.rename(app)
    os.utime(app)
    try:  # que el Finder y el Launchpad vean el icono enseguida
        subprocess.run(["/System/Library/Frameworks/CoreServices.framework/Frameworks/LaunchServices.framework"
                        "/Support/lsregister", "-f", str(app)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except Exception:
        pass
    if dock and ES_MAC:
        prog(.9, "Agregando al Dock…")
        agregar_al_dock(app)
    prog(1.0, "Listo")
    guardar_config(bienvenida=True)
    return app


def instalar_pyw_completo(escritorio=True, prog=lambda f, txt: None):
    """Instalador del archivo descargado: primero los componentes, luego el programa y el icono."""
    faltan = [p for p in PAQUETES if not paquete_instalado(p[1])]
    tramo = .7 if faltan else 0.0
    for i, (nombre, pip_name, desc, oblig) in enumerate(faltan):
        base, ancho = tramo * i / len(faltan), tramo / len(faltan)
        cuenta = [0]
        prog(base, f"Descargando {nombre}…  (solo la primera vez)")

        def linea(_, base=base, ancho=ancho, nombre=nombre, cuenta=cuenta):
            cuenta[0] += 1
            prog(base + ancho * (1 - .85 ** cuenta[0]) * .95, f"Descargando {nombre}…  (solo la primera vez)")
        ok, ult = instalar_paquete(pip_name, linea)
        if not ok and oblig:
            raise RuntimeError(f"No se pudo descargar {nombre}. Revisa tu conexión a internet y presiona Reintentar.")
    final = instalar_mac if ES_MAC else instalar_pyw
    return final(lambda f, txt: prog(tramo + (1 - tramo) * f, txt), escritorio)


def instalar_app(zip_app, escritorio=True, prog=lambda f, txt: None):
    """Lo que hace el instalador: copia el programa y crea los accesos directos."""
    import zipfile
    base = carpeta_instalacion()
    destino = base / "Convertidor"
    prog(0.01, "Preparando…")
    if destino.exists():
        try:
            shutil.rmtree(destino)
        except OSError:
            raise RuntimeError("Cierra el Convertidor que ya está abierto y vuelve a intentar.")
    base.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(zip_app) as z:
        infos = z.infolist()
        total = sum(i.file_size for i in infos) or 1
        hecho = 0
        for i in infos:
            ruta = z.extract(i, base)
            modo = i.external_attr >> 16
            if modo and not ES_WINDOWS:  # el zip no conserva los permisos: se devuelven
                os.chmod(ruta, modo & 0o7777)
            hecho += i.file_size
            prog(.02 + .88 * hecho / total, "Copiando archivos…")
    exe = destino / ("Convertidor.exe" if ES_WINDOWS else "Convertidor")
    if not ES_WINDOWS:
        os.chmod(exe, 0o755)
    if ES_WINDOWS:
        prog(.93, "Creando accesos directos…")
        crear_accesos_directos(exe, escritorio=escritorio)
        prog(.97, "Registrando en Aplicaciones…")
        registrar_desinstalador(exe, destino)
    prog(1.0, "Listo")
    return exe


def desinstalar():
    """Se ejecuta con: Convertidor.exe --desinstalar (desde Configuracion > Aplicaciones)."""
    from tkinter import messagebox
    raiz = tk.Tk()
    raiz.withdraw()
    if not messagebox.askyesno("Desinstalar Convertidor",
                               "¿Quieres quitar Convertidor (Mellapps) de este computador?"):
        return
    if ES_WINDOWS:
        _powershell("foreach ($d in @([Environment]::GetFolderPath('Desktop'), "
                    "[Environment]::GetFolderPath('Programs'))) { "
                    "Remove-Item -LiteralPath (Join-Path $d 'Convertidor.lnk') -ErrorAction SilentlyContinue }")
        try:
            import winreg
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER,
                             r"Software\Microsoft\Windows\CurrentVersion\Uninstall" + "\\" + NOMBRE_REGISTRO)
        except OSError:
            pass
    shutil.rmtree(carpeta_datos(), ignore_errors=True)
    if CONGELADO:
        carpeta = Path(sys.executable).parent
    else:
        carpeta = carpeta_base() if esta_instalado_aqui() else None
    messagebox.showinfo("Desinstalar Convertidor", "Convertidor se desinstaló. ¡Gracias por usarlo!")
    raiz.destroy()
    if carpeta and ES_WINDOWS:
        # La carpeta se borra unos segundos despues, cuando este programa ya se cerro.
        subprocess.Popen(f'cmd /c ping 127.0.0.1 -n 4 >nul & rmdir /s /q "{carpeta}"',
                         cwd=str(Path.home()), creationflags=0x00000008)


def crear_splash_png():
    """Imagen negra con la marca, que se ve mientras el instalador se prepara."""
    import pymupdf
    W, H = 560, 320
    doc = pymupdf.open()
    pg = doc.new_page(width=W, height=H)
    pg.draw_rect(pg.rect, color=None, fill=(0, 0, 0))
    palabra, tam = "Mellapps", 56
    total = pymupdf.get_text_length(palabra, fontname="hebo", fontsize=tam)
    x = (W - total) / 2
    for i, ch in enumerate(palabra):
        c = [v / 255 for v in _rgb(grad(i / len(palabra) * .45))]
        pg.insert_text((x, H / 2 + 4), ch, fontname="hebo", fontsize=tam, color=c)
        x += pymupdf.get_text_length(ch, fontname="hebo", fontsize=tam)
    n = 60
    for k in range(n):
        u = (k + .5) / n
        b = math.sin(math.pi * u) ** .8
        c = [v / 255 * b for v in _rgb(grad(u * .6))]
        xa = (W - total) / 2 - 20 + (total + 40) * k / n
        pg.draw_line((xa, H / 2 + 26), (xa + (total + 40) / n + .5, H / 2 + 26), color=c, width=2)
    sub = "Preparando el instalador…"
    pg.insert_text(((W - pymupdf.get_text_length(sub, fontname="helv", fontsize=12)) / 2, H / 2 + 62),
                   sub, fontname="helv", fontsize=12, color=(.55, .57, .72))
    return pg.get_pixmap().tobytes("png")


def _correr_pyinstaller(args, linea, cwd):
    p = subprocess.Popen(args, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True,
                         encoding="utf-8", errors="replace", cwd=str(cwd))
    cola = []
    for l in p.stdout:
        l = l.strip()
        if l:
            cola = (cola + [l])[-25:]
            linea(re.sub(r"^\d+\s+(INFO|WARNING):\s*", "", l))
    if p.wait() != 0:
        raise RuntimeError("PyInstaller falló:\n" + "\n".join(cola[-12:]))


def crear_exe(paso, linea):
    """Fabrica el programa y su instalador "Instalar Convertidor.exe".
    paso(i, estado), linea(texto). Devuelve la ruta del instalador."""
    import zipfile
    trabajo = Path(tempfile.gettempdir()) / "mellapps_build"
    shutil.rmtree(trabajo, ignore_errors=True)
    trabajo.mkdir(parents=True, exist_ok=True)

    paso(0, "trabajando")
    ok, ult = instalar_paquete("pyinstaller", linea)
    if not ok:
        raise RuntimeError("No se pudo descargar PyInstaller. Revisa tu internet. " + " ".join(ult[-2:]))
    if not paquete_instalado("tkinterdnd2"):
        instalar_paquete("tkinterdnd2", linea)
    paso(0, "listo")

    paso(1, "trabajando")
    ico = trabajo / "convertidor.ico"
    ico.write_bytes(crear_ico())
    splash = trabajo / "splash.png"
    splash.write_bytes(crear_splash_png())
    for n in (64, 128, 256):
        (trabajo / f"logo_{n}.png").write_bytes(logo_png(n))
    script = trabajo / "Convertidor.py"
    shutil.copy(os.path.abspath(__file__), script)
    paso(1, "listo")

    py = python_consola()
    paso(2, "trabajando")
    args = [py, "-m", "PyInstaller", "--noconfirm", "--clean", "--windowed",
            "--name", "Convertidor", "--icon", str(ico),
            "--distpath", str(trabajo / "dist"), "--workpath", str(trabajo / "build"),
            "--specpath", str(trabajo),
            "--collect-all", "pypandoc", "--collect-all", "tkinterdnd2",
            "--collect-submodules", "pdf2docx"]
    for sobra in ("matplotlib", "IPython", "pandas", "scipy", "onnxruntime", "pymupdf4llm",
                  "pymupdf.layout", "networkx", "sympy", "PIL.ImageQt", "PyQt5", "PySide6"):
        args += ["--exclude-module", sobra]
    _correr_pyinstaller(args + [str(script)], linea, trabajo)
    hecho = trabajo / "dist" / "Convertidor"
    for sobra in ("pymupdf/layout", "pymupdf/mupdf-devel"):  # partes que no se usan
        shutil.rmtree(hecho / "_internal" / sobra, ignore_errors=True)
    paso(2, "listo")

    paso(3, "trabajando")
    linea("Comprimiendo el programa…")
    zip_app = trabajo / "app.zip"
    with zipfile.ZipFile(zip_app, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
        for f in hecho.rglob("*"):
            if f.is_file():
                z.write(f, Path("Convertidor") / f.relative_to(hecho))
    sep = os.pathsep
    args = [py, "-m", "PyInstaller", "--noconfirm", "--onefile", "--windowed",
            "--name", "Instalar Convertidor", "--icon", str(ico), "--splash", str(splash),
            "--add-data", f"{zip_app}{sep}.",
            "--distpath", str(trabajo / "dist_inst"), "--workpath", str(trabajo / "build_inst"),
            "--specpath", str(trabajo)]
    for n in (64, 128, 256):
        args += ["--add-data", f"{trabajo / f'logo_{n}.png'}{sep}."]
    for sobra in ("pymupdf", "fitz", "pdf2docx", "pypandoc", "cv2", "numpy", "tkinterdnd2", "docx",
                  "lxml", "fontTools", "PIL", "onnxruntime", "matplotlib", "scipy", "pandas"):
        args += ["--exclude-module", sobra]
    _correr_pyinstaller(args + [str(script)], linea, trabajo)
    paso(3, "listo")

    paso(4, "trabajando")
    nombre = "Instalar Convertidor" + (".exe" if ES_WINDOWS else "")
    destino = carpeta_escritorio() / nombre
    try:
        if destino.exists():
            destino.unlink()
        shutil.copy2(trabajo / "dist_inst" / nombre, destino)
    except OSError:
        raise RuntimeError("No se pudo guardar el instalador en el Escritorio. ¿Está abierto?")
    paso(4, "listo")
    shutil.rmtree(trabajo, ignore_errors=True)
    return destino


# =============================================================================
#  DISENO
# =============================================================================

BG = "#0b0c16"
CARD = "#131529"
CARD2 = "#1a1d36"
CARD3 = "#23274a"
BORDER = "#2a2e52"
TEXT = "#eef0ff"
MUTED = "#8b90b8"
DIM = "#555a85"
GREEN = "#3ee08f"
RED = "#ff5c7a"
AMBER = "#ffb84d"
WHITE = "#ffffff"
STOPS = ["#7c5cff", "#b44dff", "#ff4d9d", "#ff8a4d", "#ff4d9d", "#b44dff"]

COLOR_FMT = {"pdf": "#ff5c5c", "epub": "#3ecf8e", "docx": "#4d8dff", "doc": "#4d8dff",
             "odt": "#36b5e0", "html": "#ff9f43", "txt": "#a7acd0", "md": "#b48cff",
             "rtf": "#8e9bff", "mobi": "#f4c542", "azw3": "#f4c542", "fb2": "#5fd3c4"}

INFO_FMT = [("pdf", "PDF", "Leer e imprimir"), ("epub", "EPUB", "Libro electrónico"),
            ("docx", "WORD", "Editable (.docx)"), ("odt", "ODT", "LibreOffice / Docs"),
            ("html", "HTML", "Página web"), ("txt", "TXT", "Solo texto"),
            ("md", "MARKDOWN", "Texto con formato"), ("azw3", "AZW3", "Kindle"),
            ("mobi", "MOBI", "Kindle antiguo"), ("fb2", "FB2", "FictionBook")]
INFO_FMT = [x for x in INFO_FMT if x[0] in SALIDAS]
PUEDE_CREAR_EXE = ES_WINDOWS and not CONGELADO
PUEDE_CREAR_ACCESO = ES_WINDOWS and not CONGELADO

S = 1.0  # escala para pantallas de alta resolucion


def P(v):
    return v * S


@lru_cache(maxsize=8192)
def _rgb(h):
    return int(h[1:3], 16), int(h[3:5], 16), int(h[5:7], 16)


def mix(a, b, t):
    t = 0.0 if t < 0 else 1.0 if t > 1 else t
    A, B = _rgb(a), _rgb(b)
    return "#%02x%02x%02x" % tuple(int(A[i] + (B[i] - A[i]) * t) for i in range(3))


def grad(u):
    u %= 1.0
    n = len(STOPS)
    x = u * n
    i = int(x)
    return mix(STOPS[i % n], STOPS[(i + 1) % n], x - i)


def ease(t):
    t = max(0.0, min(1.0, t))
    return 1 - (1 - t) ** 3


def rr(c, x1, y1, x2, y2, r, **kw):
    r = max(0, min(r, (x2 - x1) / 2, (y2 - y1) / 2))
    pts = [x1 + r, y1, x1 + r, y1, x2 - r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y1 + r,
           x2, y2 - r, x2, y2 - r, x2, y2, x2 - r, y2, x2 - r, y2, x1 + r, y2, x1 + r, y2,
           x1, y2, x1, y2 - r, x1, y2 - r, x1, y1 + r, x1, y1 + r, x1, y1]
    return c.create_polygon(pts, smooth=True, **kw)


def grad_rr(c, x1, y1, x2, y2, r, color_de, paso=2, hasta=None):
    """Rectangulo redondeado relleno con degradado (lineas verticales)."""
    w = max(1, x2 - x1)
    r = max(0, min(r, w / 2, (y2 - y1) / 2))
    lim = x2 if hasta is None else min(x2, hasta)
    x = x1
    while x < lim:
        xm = x + paso / 2
        dy = 0
        if xm < x1 + r:
            dx = x1 + r - xm
            dy = r - math.sqrt(max(0, r * r - dx * dx))
        elif xm > x2 - r:
            dx = xm - (x2 - r)
            dy = r - math.sqrt(max(0, r * r - dx * dx))
        p_ = 1 if (xm < x1 + r or xm > x2 - r) else paso  # esquinas mas suaves
        xm = x + p_ / 2
        if xm < x1 + r:
            dy = r - math.sqrt(max(0, r * r - (x1 + r - xm) ** 2))
        elif xm > x2 - r:
            dy = r - math.sqrt(max(0, r * r - (xm - (x2 - r)) ** 2))
        c.create_line(xm, y1 + dy, xm, y2 - dy, width=p_ + (1 if p_ > 1 else 0), fill=color_de((xm - x1) / w))
        x += p_


def icono_check(c, cx, cy, r, color, trazo=BG):
    c.create_oval(cx - r, cy - r, cx + r, cy + r, fill=color, outline="")
    c.create_line(cx - r * .42, cy + r * .02, cx - r * .1, cy + r * .34, cx + r * .44, cy - r * .3,
                  fill=trazo, width=max(2, r * .22), capstyle="round", joinstyle="round")


def icono_x(c, cx, cy, r, color, trazo=BG, circulo=True):
    if circulo:
        c.create_oval(cx - r, cy - r, cx + r, cy + r, fill=color, outline="")
    k = r * .36
    col = trazo if circulo else color
    for sx in (1, -1):
        c.create_line(cx - k, cy - k * sx, cx + k, cy + k * sx, fill=col,
                      width=max(2, r * .2), capstyle="round")


def ruedita(c, cx, cy, r, t, ancho=None):
    ancho = ancho or max(2, r * .28)
    c.create_oval(cx - r, cy - r, cx + r, cy + r, outline=CARD3, width=ancho)
    c.create_arc(cx - r, cy - r, cx + r, cy + r, start=-t * 400 % 360, extent=100 + 80 * math.sin(t * 3),
                 style="arc", outline=grad(t * .3), width=ancho)


def tamano_legible(n):
    for u in ("B", "KB", "MB", "GB"):
        if n < 1024 or u == "GB":
            return f"{n:.0f} {u}" if u in ("B", "KB") else f"{n:.1f} {u}"
        n /= 1024


def abrir_archivo(ruta, seleccionar=False):
    try:
        if ES_WINDOWS:
            if seleccionar:
                subprocess.Popen(["explorer", "/select,", str(ruta)])
            else:
                os.startfile(str(ruta))
        elif ES_MAC:
            subprocess.Popen(["open", "-R", str(ruta)] if seleccionar else ["open", str(ruta)])
        else:
            subprocess.Popen(["xdg-open", str(Path(ruta).parent if seleccionar else ruta)])
    except Exception:
        pass


# =============================================================================
#  INTERFAZ
# =============================================================================

try:
    import tkinter as tk  # noqa: E402
    from tkinter import filedialog, font as tkfont  # noqa: E402
except ImportError:  # sin interfaz grafica: solo funciona el modo terminal
    class tk:  # noqa: N801
        Canvas = object
        TclError = Exception
    filedialog = tkfont = None

FAMILIA = "TkDefaultFont"
_fuentes = {}


FACTOR_LETRA = 1.3 if ES_MAC else 1.0  # en Mac 1 punto = 1 pixel: se agranda para que se vea igual


def F(tam, peso="normal"):
    return (FAMILIA, int(round(tam * FACTOR_LETRA)), peso)


def medir(texto, fuente):
    f = _fuentes.get(fuente)
    if f is None:
        f = _fuentes[fuente] = tkfont.Font(family=fuente[0], size=fuente[1], weight=fuente[2])
    return f.measure(texto)


def recortar(texto, fuente, ancho, medio=False):
    if medir(texto, fuente) <= ancho:
        return texto
    if medio:
        fin = texto[-10:]
        ini = texto[:-10]
        while ini and medir(ini + "…" + fin, fuente) > ancho:
            ini = ini[:-1]
        return ini + "…" + fin
    while texto and medir(texto + "…", fuente) > ancho:
        texto = texto[:-1]
    return texto + "…"


class Lienzo(tk.Canvas):
    """Canvas con zonas clicables y animacion."""

    def __init__(self, app, padre=None, bg=BG):
        super().__init__(padre or app.root, bg=bg, highlightthickness=0, bd=0)
        self.app, self.zonas, self.hover = app, [], None
        self.w = self.h = 1
        self.bind("<Configure>", self._conf)
        self.bind("<Motion>", self._mov)
        self.bind("<Leave>", self._salir)
        self.bind("<Button-1>", self._clic)

    def _conf(self, e):
        self.w, self.h = e.width, e.height
        self.dibujar()

    def zona(self, x1, y1, x2, y2, clave):
        self.zonas.append((x1, y1, x2, y2, clave))

    def clave_en(self, x, y):
        for x1, y1, x2, y2, k in reversed(self.zonas):
            if x1 <= x <= x2 and y1 <= y <= y2:
                return k
        return None

    def _mov(self, e):
        k = self.clave_en(e.x, e.y)
        if k != self.hover:
            self.hover = k
            self.config(cursor="hand2" if self.es_boton(k) else "")
            self.al_cambiar_hover()

    def _salir(self, e):
        self.hover = None
        self.config(cursor="")
        self.al_cambiar_hover()

    def _clic(self, e):
        k = self.clave_en(e.x, e.y)
        if k is not None:
            self.al_clic(k)

    def es_boton(self, k):
        return k is not None

    def al_cambiar_hover(self):
        pass

    def al_clic(self, k):
        pass

    def dibujar(self):
        pass

    def animar(self, t):
        pass


# ---------------------------------------------------------------- Encabezado

class Encabezado(Lienzo):
    def dibujar(self):
        self.delete("all")
        self.logo, self.linea = [], []
        w, h = self.w, self.h
        x0, cy, L = P(30), h / 2 - P(2), P(50)
        y0 = cy - L / 2
        if self.app.logo_img is not None:
            self.create_image(x0 + L / 2, cy, image=self.app.logo_img)
            L = P(52)
            self._texto_encabezado(w, h, x0, cy, L)
            return
        # logo con degradado animado
        r = P(15)
        x, paso = x0, 2
        while x < x0 + L:
            xm = x + paso / 2
            dy = 0
            if xm < x0 + r:
                dy = r - math.sqrt(max(0, r * r - (x0 + r - xm) ** 2))
            elif xm > x0 + L - r:
                dy = r - math.sqrt(max(0, r * r - (xm - (x0 + L - r)) ** 2))
            self.logo.append((self.create_line(xm, y0 + dy, xm, y0 + L - dy, width=paso + 1),
                              (xm - x0) / L))
            x += paso
        cx, s = x0 + L / 2, P(11)
        self.create_line(cx - s, cy - P(6), cx + s, cy - P(6), fill=WHITE, width=P(2.6),
                         arrow="last", arrowshape=(P(7), P(8), P(4)), capstyle="round")
        self.create_line(cx + s, cy + P(6), cx - s, cy + P(6), fill=WHITE, width=P(2.6),
                         arrow="last", arrowshape=(P(7), P(8), P(4)), capstyle="round")
        self._texto_encabezado(w, h, x0, cy, L)

    def _texto_encabezado(self, w, h, x0, cy, L):
        tx = x0 + L + P(18)
        self.create_text(tx, cy - P(11), text="Convertidor", anchor="w", fill=TEXT, font=F(21, "bold"))
        self.create_text(tx, cy + P(15), anchor="w", fill=MUTED, font=F(10),
                         text="PDF · EPUB · Word y más  —  todo en tu computador, sin subir nada")
        # herramientas extra
        xr = w - P(30)
        for nombre, ok in (("LibreOffice", LIBREOFFICE), ("Calibre", CALIBRE)):
            fnt = F(9)
            tw = medir(nombre, fnt)
            pw = tw + P(44)
            rr(self, xr - pw, cy - P(15), xr, cy + P(15), P(15), fill=CARD, outline=BORDER)
            col = GREEN if ok else DIM
            self.create_oval(xr - pw + P(14), cy - P(4), xr - pw + P(22), cy + P(4), fill=col, outline="")
            self.create_text(xr - P(15), cy, text=nombre, anchor="e", font=fnt,
                             fill=TEXT if ok else DIM)
            xr -= pw + P(10)
        if not (LIBREOFFICE or CALIBRE):
            self.create_text(xr, cy, text="Extras opcionales:", anchor="e", font=F(9), fill=DIM)
        # linea inferior animada
        self.linea = []
        x = 0
        while x < w:
            self.linea.append((self.create_line(x, h - 1, x + 6, h - 1, width=2), x / max(w, 1)))
            x += 6
        self.animar(time.perf_counter() - self.app.t0)

    def animar(self, t):
        for i, u in self.logo:
            self.itemconfig(i, fill=grad(u * .35 + t * .08))
        for i, u in self.linea:
            a = math.sin(math.pi * u) ** 1.5
            self.itemconfig(i, fill=mix(BG, grad(u * .8 - t * .06), .15 + .55 * a))


# ---------------------------------------------------------------- Zona para soltar

class ZonaSoltar(Lienzo):
    def __init__(self, app):
        super().__init__(app)
        self.h_anim, self.arrastrando = 0.0, False

    def dibujar(self):
        self.delete("all")
        self.zonas = []
        w, h = self.w, self.h
        rr(self, 0, 0, w, h, P(20), fill=CARD, outline="")
        m = P(12)
        self.borde = rr(self, m, m, w - m, h - m, P(14), fill=CARD, outline=BORDER,
                        dash=(6, 5), width=max(1, int(P(1.5))))
        cx, cy = w / 2, h / 2 - P(22)
        R = P(27)
        self.halo = self.create_oval(cx - R - P(7), cy - R - P(7), cx + R + P(7), cy + R + P(7),
                                     fill=CARD, outline="")
        self.circ = self.create_oval(cx - R, cy - R, cx + R, cy + R, fill=CARD2, outline=BORDER,
                                     width=max(1, int(P(2))))
        self.flecha = self.create_line(cx, cy + P(6), cx, cy - P(10), fill=TEXT, width=P(2.6),
                                       arrow="last", arrowshape=(P(8), P(9), P(4.5)), capstyle="round")
        self.create_line(cx - P(11), cy + P(3), cx - P(11), cy + P(11), cx + P(11), cy + P(11),
                         cx + P(11), cy + P(3), fill=MUTED, width=P(2.2), capstyle="round",
                         joinstyle="round")
        self.cx, self.cy = cx, cy
        titulo = "Arrastra tus archivos aquí" if self.app.dnd else "Haz clic para elegir tus archivos"
        sub = ("o haz clic para buscarlos" if self.app.dnd else "puedes elegir varios a la vez") + \
              "  ·  PDF, EPUB, Word, ODT, HTML, TXT…"
        self.t1 = self.create_text(cx, h / 2 + P(28), text=titulo, fill=TEXT, font=F(13, "bold"))
        self.create_text(cx, h / 2 + P(52), text=recortar(sub, F(9), w - P(40)), fill=MUTED, font=F(9))
        self.zona(0, 0, w, h, "agregar")
        self.animar(time.perf_counter() - self.app.t0)

    def al_cambiar_hover(self):
        pass

    def al_clic(self, k):
        self.app.elegir_archivos()

    def animar(self, t):
        if not hasattr(self, "borde"):
            return
        meta = 1.0 if (self.hover or self.arrastrando) else 0.0
        self.h_anim += (meta - self.h_anim) * .18
        e = self.h_anim
        acc = grad(t * .12)
        self.itemconfig(self.borde, outline=mix(BORDER, acc, e), fill=mix(CARD, CARD2, e * .55))
        try:
            self.itemconfig(self.borde, dashoffset=int(t * 18) % 11)
        except tk.TclError:
            pass
        pulso = .5 + .5 * math.sin(t * 2.2)
        self.itemconfig(self.halo, fill=mix(mix(CARD, CARD2, e * .55), acc, (.10 + .12 * pulso) * (.35 + .65 * e)))
        self.itemconfig(self.circ, outline=mix(BORDER, acc, .35 + .65 * e))
        d = math.sin(t * 3.2) * P(2.5) * (.5 + .9 * e) - P(3) * e
        cx, cy = self.cx, self.cy
        self.coords(self.flecha, cx, cy + P(6) + d, cx, cy - P(10) + d)
        self.itemconfig(self.t1, fill=mix(TEXT, WHITE, e))


# ---------------------------------------------------------------- Lista de archivos

class ListaArchivos(Lienzo):
    def __init__(self, app):
        super().__init__(app)
        self.filas = Filas(app, self)

    def dibujar(self):
        self.delete("all")
        self.zonas = []
        w, h = self.w, self.h
        rr(self, 0, 0, w, h, P(20), fill=CARD, outline="")
        n = len(self.app.archivos)
        self.create_text(P(24), P(31), text="Archivos", anchor="w", fill=TEXT, font=F(13, "bold"))
        if n:
            tx = P(24) + medir("Archivos", F(13, "bold")) + P(10)
            txt = str(n)
            pw = medir(txt, F(9, "bold")) + P(16)
            rr(self, tx, P(21), tx + pw, P(41), P(10), fill=CARD3, outline="")
            self.create_text(tx + pw / 2, P(31), text=txt, fill=TEXT, font=F(9, "bold"))
            if not self.app.trabajando:
                col = TEXT if self.hover == "limpiar" else MUTED
                tw = medir("Quitar todos", F(9))
                self.create_text(w - P(24), P(31), text="Quitar todos", anchor="e", fill=col, font=F(9))
                self.zona(w - P(24) - tw - P(6), P(18), w - P(16), P(44), "limpiar")
        self.filas.place(x=P(12), y=P(56), width=max(1, w - P(24)), height=max(1, h - P(68)))

    def al_cambiar_hover(self):
        self.dibujar()

    def al_clic(self, k):
        if k == "limpiar" and not self.app.trabajando:
            self.app.archivos.clear()
            self.app.archivos_cambiaron()


class Filas(Lienzo):
    ALTO = 62

    def __init__(self, app, padre):
        super().__init__(app, padre, bg=CARD)
        self.scroll, self.sucio = 0.0, True

    def es_boton(self, k):
        return k is not None and k[0] != "fila"

    def al_cambiar_hover(self):
        self.sucio = True

    def al_clic(self, k):
        tipo, f = k
        if tipo == "quitar" and not self.app.trabajando:
            self.app.archivos.remove(f)
            self.app.archivos_cambiaron()
        elif tipo == "abrir" and f.get("salida"):
            abrir_archivo(f["salida"])
        elif tipo == "carpeta" and f.get("salida"):
            abrir_archivo(f["salida"], seleccionar=True)

    def rueda(self, delta):
        self.scroll -= delta
        self.limitar_scroll()
        self.sucio = True

    def limitar_scroll(self):
        total = len(self.app.archivos) * (P(self.ALTO) + P(8))
        self.scroll = max(0, min(self.scroll, max(0, total - self.h)))

    def dibujar(self):
        self.sucio = True

    def animar(self, t):
        archivos = self.app.archivos
        mover = False
        for f in archivos:
            if f["entrada"] < 1:
                f["entrada"] = min(1, f["entrada"] + .07)
                mover = True
            if f["estado"] == "trabajando":
                if f["limite"] > f["prog"]:
                    f["prog"] += (f["limite"] * .985 - f["prog"]) * .006
                mover = True
            if abs(f["prog"] - f["visto"]) > .001:
                f["visto"] += (f["prog"] - f["visto"]) * .16
                mover = True
            if f["estado"] in ("listo", "error", "omitido") and f["pop"] < 1:
                f["pop"] = min(1, f["pop"] + .08)
                mover = True
        if not (mover or self.sucio or not archivos):
            return
        self.sucio = False
        self._pintar(t)

    def _pintar(self, t):
        self.delete("all")
        self.zonas = []
        w, h = self.w, self.h
        archivos = self.app.archivos
        if not archivos:
            cx, cy = w / 2, h / 2 - P(16)
            flota = math.sin(t * 1.6) * P(3)
            for i, (dx, dy, col) in enumerate(((-P(16), P(6), CARD2), (P(16), P(6), CARD2), (0, 0, CARD3))):
                x1 = cx + dx - P(22)
                y1 = cy + dy - P(28) + (flota if i == 2 else flota * .4)
                rr(self, x1, y1, x1 + P(44), y1 + P(56), P(8), fill=col, outline=BORDER)
                if i == 2:
                    for k in range(3):
                        yy = y1 + P(16) + k * P(10)
                        self.create_line(x1 + P(10), yy, x1 + P(34) - (k == 2) * P(10), yy,
                                         fill=DIM, width=P(2), capstyle="round")
            self.create_text(cx, cy + P(52), text="Aún no hay archivos", fill=MUTED, font=F(11, "bold"))
            self.create_text(cx, cy + P(74), text="Agrégalos arriba y aparecerán aquí", fill=DIM, font=F(9))
            return
        self.limitar_scroll()
        RH, GAP = P(self.ALTO), P(8)
        for i, f in enumerate(archivos):
            e = ease(f["entrada"])
            y = i * (RH + GAP) - self.scroll
            if y + RH < 0 or y > h:
                continue
            x0 = (1 - e) * P(40)
            x1, x2 = x0, w - P(2)
            sobre = self.hover is not None and self.hover[1] is f
            fondo = mix(CARD, mix(CARD2, CARD3, .45 if sobre else 0), e)
            borde = BORDER if sobre else fondo
            if f["estado"] == "listo":
                borde = mix(fondo, GREEN, .35 * f["pop"])
            elif f["estado"] == "error":
                borde = mix(fondo, RED, .45 * f["pop"])
            elif f["estado"] == "trabajando":
                borde = mix(fondo, grad(t * .2), .55)
            rr(self, x1, y, x2, y + RH, P(14), fill=fondo, outline=borde)
            self.zona(x1, y, x2, y + RH, ("fila", f))
            # insignia de formato
            col = COLOR_FMT.get(f["fmt"], MUTED)
            bx, by = x1 + P(12), y + (RH - P(40)) / 2
            rr(self, bx, by, bx + P(40), by + P(40), P(10), fill=mix(fondo, col, e), outline="")
            etiqueta = f["fmt"].upper()[:4] or "?"
            self.create_text(bx + P(20), by + P(20), text=etiqueta, fill=BG,
                             font=F(8 if len(etiqueta) > 3 else 9, "bold"))
            # textos
            tx = bx + P(54)
            ancho_txt = x2 - tx - (P(205) if f["estado"] == "listo" else P(130))
            self.create_text(tx, y + RH * .36, anchor="w", fill=mix(fondo, TEXT, e), font=F(10, "bold"),
                             text=recortar(f["nombre"], F(10, "bold"), ancho_txt, medio=True))
            if f["estado"] == "error":
                sub, col_sub = f["error"], RED
            elif f["estado"] == "omitido":
                sub, col_sub = f"Ya es {f['fmt'].upper()}, no hace falta convertirlo", MUTED
            elif f["estado"] == "listo":
                sub, col_sub = "Guardado como  " + Path(f["salida"]).name, GREEN
            elif f["estado"] == "trabajando":
                sub, col_sub = "Convirtiendo a " + self.app.nombre_fmt(f.get("destino", "")) + "…", MUTED
            else:
                sub, col_sub = f["tam"] + "   ·   " + f["carpeta"], DIM
            self.create_text(tx, y + RH * .68, anchor="w", fill=mix(fondo, col_sub, e), font=F(9),
                             text=recortar(sub, F(9), ancho_txt))
            # estado a la derecha
            cx, cy = x2 - P(26), y + RH / 2
            est = f["estado"]
            if est == "trabajando":
                ruedita(self, cx, cy, P(11), t)
                self.create_text(cx - P(22), cy, text=f"{int(f['visto'] * 100)}%", anchor="e",
                                 fill=TEXT, font=F(10, "bold"))
                py = y + RH - P(5)
                self.create_line(tx, py, x2 - P(16), py, fill=CARD, width=P(3), capstyle="round")
                px = tx + (x2 - P(16) - tx) * f["visto"]
                if px > tx + 1:
                    self.create_line(tx, py, px, py, fill=grad(t * .25), width=P(3), capstyle="round")
            elif est == "listo":
                rad = P(11) * (0.6 + 0.4 * ease(f["pop"]) + .15 * math.sin(f["pop"] * math.pi))
                icono_check(self, cx, cy, rad, GREEN)
                for etiqueta, clave, dx in (("Abrir", "abrir", P(22)), ("Carpeta", "carpeta", P(22) + P(62))):
                    sob = self.hover == (clave, f)
                    fnt = F(9, "bold")
                    tw = medir(etiqueta, fnt)
                    xr = cx - dx
                    rr(self, xr - tw - P(20), cy - P(13), xr, cy + P(13), P(13),
                       fill=CARD3 if sob else CARD2, outline=BORDER)
                    self.create_text(xr - P(10), cy, text=etiqueta, anchor="e", font=fnt,
                                     fill=WHITE if sob else TEXT)
                    self.zona(xr - tw - P(20), cy - P(13), xr, cy + P(13), (clave, f))
            elif est == "error":
                icono_x(self, cx, cy, P(11) * (0.6 + 0.4 * ease(f["pop"])), RED)
                self._boton_quitar(cx - P(30), cy, f)
            elif est == "omitido":
                r_ = P(11)
                self.create_oval(cx - r_, cy - r_, cx + r_, cy + r_, fill=CARD3, outline="")
                self.create_line(cx - r_ * .4, cy, cx + r_ * .4, cy, fill=MUTED, width=P(2), capstyle="round")
                self._boton_quitar(cx - P(30), cy, f)
            else:
                self._boton_quitar(cx, cy, f)
        # indicador de scroll
        total = len(archivos) * (RH + GAP)
        if total > h:
            alto = max(P(30), h * h / total)
            y = (h - alto) * self.scroll / max(1, total - h)
            self.create_line(w - P(1), y + P(4), w - P(1), y + alto - P(4), fill=BORDER, width=P(3),
                             capstyle="round")

    def _boton_quitar(self, cx, cy, f):
        if self.app.trabajando:
            if f["estado"] == "espera":
                self.create_text(cx + P(10), cy, text="En espera", anchor="e", fill=DIM, font=F(9))
            return
        sob = self.hover == ("quitar", f)
        r = P(13)
        self.create_oval(cx - r, cy - r, cx + r, cy + r, fill=mix(CARD2, RED, .25) if sob else CARD2,
                         outline=BORDER if not sob else RED)
        icono_x(self, cx, cy, P(11), RED if sob else MUTED, circulo=False)
        self.zona(cx - r, cy - r, cx + r, cy + r, ("quitar", f))


# ---------------------------------------------------------------- Panel derecho

class PanelDerecho(Lienzo):
    def __init__(self, app):
        super().__init__(app)
        self.anim = {}

    def es_boton(self, k):
        if k == "convertir":
            return not self.app.trabajando
        if isinstance(k, tuple) and k[0] == "fmt":
            return self.app.alcanzable(k[1]) and not self.app.trabajando
        return k is not None

    def al_clic(self, k):
        app = self.app
        if isinstance(k, tuple) and k[0] == "fmt":
            if not app.trabajando and app.alcanzable(k[1]):
                app.destino = k[1]
        elif k == "convertir":
            if not app.archivos:
                app.elegir_archivos()
            elif not app.trabajando:
                app.convertir_todo()
        elif k == "carpeta" and not app.trabajando:
            c = filedialog.askdirectory(title="¿Dónde guardo los archivos convertidos?")
            if c:
                app.carpeta = c
        elif k == "carpeta_reset":
            app.carpeta = None
        elif k == "verificar" and not app.trabajando:
            app.abrir_verificacion()
        elif k == "instalar_pc" and not app.trabajando:
            app.abrir_superpuesta(PantallaBienvenida)
        elif k == "crear_exe" and not app.trabajando:
            app.abrir_superpuesta(PantallaCrearExe)

    def a(self, clave, meta, vel=.2):
        v = self.anim.get(clave, 0.0)
        v += (meta - v) * vel
        self.anim[clave] = v
        return v

    def dibujar(self):
        pass

    def animar(self, t):
        app = self.app
        self.delete("all")
        self.zonas = []
        w, h = self.w, self.h
        if w < 10:
            return
        rr(self, 0, 0, w, h, P(20), fill=CARD, outline="")
        pad = P(22)
        self.create_text(pad, P(31), text="Convertir a", anchor="w", fill=TEXT, font=F(13, "bold"))
        self.create_text(pad, P(53), text="Elige el formato final", anchor="w", fill=MUTED, font=F(9))
        # medidas
        alto_boton = P(58)
        y_boton2 = h - P(52)
        y_boton1 = y_boton2 - alto_boton
        y_dest = y_boton1 - P(84)
        top = P(72)
        cols = 2
        filas = math.ceil(len(INFO_FMT) / cols)
        gap = P(10)
        th = (y_dest - P(16) - top - gap * (filas - 1)) / max(filas, 1)
        th = max(P(40), min(P(60), th))
        tw = (w - 2 * pad - gap * (cols - 1)) / cols
        for idx, (fmt, nombre, desc) in enumerate(INFO_FMT):
            c, r_ = idx % cols, idx // cols
            x1 = pad + c * (tw + gap)
            y1 = top + r_ * (th + gap)
            ok = app.alcanzable(fmt)
            sel = app.destino == fmt
            hv = self.a(("h", fmt), 1.0 if (self.hover == ("fmt", fmt) and ok) else 0.0)
            sv = self.a(("s", fmt), 1.0 if sel else 0.0, .25)
            lift = hv * P(2)
            y1 -= lift
            acc = grad(t * .1 + idx * .07)
            fondo = mix(mix(CARD2, CARD3, hv * .8), acc, .10 * sv)
            if not ok:
                fondo = mix(CARD, CARD2, .6)
            borde = mix(mix(fondo, BORDER, .9), acc, sv)
            rr(self, x1, y1, x1 + tw, y1 + th, P(13), fill=fondo, outline=borde,
               width=max(1, int(P(1 + sv))))
            colf = COLOR_FMT.get(fmt, MUTED) if ok else DIM
            cy = y1 + th / 2
            self.create_oval(x1 + P(14), cy - P(5), x1 + P(24), cy + P(5), fill=colf, outline="")
            dos_lineas = th >= P(50)
            self.create_text(x1 + P(34), cy - (P(8) if dos_lineas else 0), text=nombre, anchor="w",
                             fill=(TEXT if ok else DIM), font=F(10, "bold"))
            if dos_lineas:
                self.create_text(x1 + P(34), cy + P(10), anchor="w", fill=MUTED if ok else DIM, font=F(8),
                                 text=recortar(desc, F(8), tw - P(64)))
            if sv > .05:
                icono_check(self, x1 + tw - P(18), cy, P(9) * sv, acc, WHITE)
            self.zona(x1, y1, x1 + tw, y1 + th, ("fmt", fmt))
        # destino
        self.create_line(pad, y_dest, w - pad, y_dest, fill=BORDER)
        yd = y_dest + P(24)
        self.create_text(pad, yd, text="Guardar en", anchor="w", fill=MUTED, font=F(9))
        if app.carpeta:
            texto = app.carpeta
            rst = self.hover == "carpeta_reset"
            tr = medir("Restablecer", F(9))
            self.create_text(pad + medir("Guardar en", F(9)) + P(12), yd, text="Restablecer", anchor="w",
                             fill=TEXT if rst else DIM, font=F(9, "underline" if rst else "normal"))
            xr = pad + medir("Guardar en", F(9)) + P(12)
            self.zona(xr - P(4), yd - P(10), xr + tr + P(4), yd + P(10), "carpeta_reset")
        else:
            texto = "La misma carpeta del archivo original"
        cam = self.hover == "carpeta"
        fnt = F(9, "bold")
        bw = medir("Cambiar", fnt) + P(26)
        yb = yd + P(28)
        rr(self, w - pad - bw, yb - P(15), w - pad, yb + P(15), P(15),
           fill=CARD3 if cam else CARD2, outline=BORDER)
        self.create_text(w - pad - bw / 2, yb, text="Cambiar", fill=WHITE if cam else TEXT, font=fnt)
        self.zona(w - pad - bw, yb - P(15), w - pad, yb + P(15), "carpeta")
        self.create_text(pad, yb, anchor="w", fill=TEXT, font=F(10),
                         text=recortar(texto, F(10), w - 2 * pad - bw - P(12), medio=True))
        # boton principal
        x1, x2 = pad, w - pad
        hv = self.a("btn", 1.0 if self.hover == "convertir" else 0.0)
        hay = bool(app.archivos)
        if app.trabajando:
            p = app.progreso_total()
            rr(self, x1, y_boton1, x2, y_boton2, P(18), fill=CARD2, outline=BORDER)
            grad_rr(self, x1, y_boton1, x2, y_boton2, P(18),
                    lambda u: grad(u * .5 - t * .15), paso=2, hasta=x1 + (x2 - x1) * p)
            # brillo que recorre la barra
            bx = x1 + ((t * .6) % 1.3 - .15) * (x2 - x1) * max(p, .05)
            if x1 < bx < x1 + (x2 - x1) * p - P(10):
                self.create_line(bx, y_boton1 + P(10), bx, y_boton2 - P(10), fill=mix(grad(t), WHITE, .5),
                                 width=P(10), capstyle="round")
            hechos = sum(1 for f in app.trabajos if f["estado"] in ("listo", "error"))
            n = len(app.trabajos)
            actual = min(hechos + 1, n)
            self.create_text((x1 + x2) / 2, (y_boton1 + y_boton2) / 2, fill=WHITE, font=F(12, "bold"),
                             text=f"Convirtiendo {actual} de {n}   ·   {int(p * 100)}%")
        elif hay:
            glow = mix(CARD, grad(t * .1), .25 + .45 * hv + .1 * math.sin(t * 2.4))
            rr(self, x1 - P(4), y_boton1 - P(4), x2 + P(4), y_boton2 + P(4), P(22), fill=CARD, outline=glow,
               width=max(1, int(P(2))))
            grad_rr(self, x1, y_boton1, x2, y_boton2, P(18),
                    lambda u: mix(grad(u * .5 + t * .06), WHITE, .14 * hv), paso=2)
            n = sum(1 for f in app.archivos if f["fmt"] != app.destino)
            txt = f"Convertir {n} archivo{'s' if n != 1 else ''} a {app.nombre_fmt(app.destino)}"
            cy = (y_boton1 + y_boton2) / 2
            tw_ = medir(txt, F(12, "bold"))
            cx = (x1 + x2) / 2 - P(10)
            self.create_text(cx, cy, text=txt, fill=WHITE, font=F(12, "bold"))
            ax = cx + tw_ / 2 + P(14) + hv * P(4) + math.sin(t * 4) * P(1.5)
            self.create_line(ax - P(7), cy, ax + P(7), cy, fill=WHITE, width=P(2.4), arrow="last",
                             arrowshape=(P(7), P(8), P(4)), capstyle="round")
        else:
            rr(self, x1, y_boton1, x2, y_boton2, P(18), fill=mix(CARD2, CARD3, hv), outline=BORDER)
            self.create_text((x1 + x2) / 2, (y_boton1 + y_boton2) / 2, fill=MUTED if hv < .5 else TEXT,
                             font=F(11, "bold"), text="Agrega archivos para empezar")
        self.zona(x1, y_boton1, x2, y_boton2, "convertir")
        # enlaces inferiores
        enlaces = [("Verificar" if PUEDE_CREAR_ACCESO else "Verificar que todo funciona", "verificar", GREEN)]
        if PUEDE_CREAR_ACCESO and not app.instalado:
            enlaces.append(("Instalar en este PC", "instalar_pc", "#4d8dff"))
        if PUEDE_CREAR_EXE:
            enlaces.append(("Crear instalador .exe", "crear_exe", grad(t * .1)))
        cy = h - P(26)
        sep = P(26)
        anchos = [medir(tx, F(9)) + P(16) for tx, _, _ in enlaces]
        if sum(anchos) + sep * (len(enlaces) - 1) > w - P(30):  # ventana angosta: textos cortos
            cortos = {"verificar": "Verificar", "instalar_pc": "Instalar", "crear_exe": "Crear .exe"}
            enlaces = [(cortos.get(k, tx), k, c) for tx, k, c in enlaces]
            anchos = [medir(tx, F(9)) + P(16) for tx, _, _ in enlaces]
            sep = P(18)
        x = w / 2 - (sum(anchos) + sep * (len(enlaces) - 1)) / 2
        for (tx, clave, punto), aw in zip(enlaces, anchos):
            sob = self.hover == clave and not app.trabajando
            col = TEXT if sob else (DIM if app.trabajando else MUTED)
            self.create_oval(x, cy - P(4), x + P(8), cy + P(4), fill=DIM if app.trabajando else punto, outline="")
            self.create_text(x + P(16), cy, text=tx, anchor="w", fill=col, font=F(9, "underline" if sob else "normal"))
            self.zona(x - P(4), cy - P(12), x + aw + P(4), cy + P(12), clave)
            x += aw + sep


# ---------------------------------------------------------------- Aviso flotante

class Aviso(Lienzo):
    def __init__(self, app):
        super().__init__(app)
        self.texto, self.color, self.carpeta, self.v, self.hasta = "", GREEN, None, 0.0, 0

    def mostrar(self, texto, color=GREEN, carpeta=None, segundos=7):
        self.texto, self.color, self.carpeta = texto, color, carpeta
        self.hasta = time.perf_counter() + segundos
        self.dibujar()

    def es_boton(self, k):
        return k in ("carpeta", "cerrar")

    def al_cambiar_hover(self):
        self.dibujar()

    def al_clic(self, k):
        if k == "carpeta" and self.carpeta:
            abrir_archivo(self.carpeta, seleccionar=True)
        self.hasta = 0

    def dibujar(self):
        self.delete("all")
        self.zonas = []
        w, h = self.w, self.h
        rr(self, 0, 0, w, h, P(18), fill=CARD3, outline=mix(CARD3, self.color, .6), width=max(1, int(P(1.5))))
        cy = h / 2
        if self.color == GREEN:
            icono_check(self, P(30), cy, P(12), GREEN)
        else:
            icono_x(self, P(30), cy, P(12), self.color)
        xr = w - P(16)
        if self.carpeta:
            fnt = F(9, "bold")
            bw = medir("Abrir carpeta", fnt) + P(26)
            sob = self.hover == "carpeta"
            rr(self, xr - bw, cy - P(15), xr, cy + P(15), P(15), fill=mix(CARD2, self.color, .35 if sob else .18),
               outline=self.color)
            self.create_text(xr - bw / 2, cy, text="Abrir carpeta", fill=WHITE, font=fnt)
            self.zona(xr - bw, cy - P(15), xr, cy + P(15), "carpeta")
            xr -= bw + P(10)
        self.create_text(P(52), cy, anchor="w", fill=TEXT, font=F(10, "bold"),
                         text=recortar(self.texto, F(10, "bold"), xr - P(56)))
        self.zona(0, 0, w, h, "cerrar")

    def animar(self, t):
        meta = 1.0 if (time.perf_counter() < self.hasta or self.hover in ("carpeta",)) else 0.0
        v = self.v + (meta - self.v) * .16
        if abs(v - self.v) < .0005 and meta == self.v:
            return
        self.v = v if abs(v - meta) > .002 else meta
        W, H = self.app.root.winfo_width(), self.app.root.winfo_height()
        ancho = min(P(520), W - P(60))
        if self.v <= 0.001:
            self.place_forget()
            return
        y = H - P(24) - P(64) * ease(self.v) + P(0)
        self.place(x=(W - ancho) / 2, y=y + (1 - ease(self.v)) * P(40), width=ancho, height=P(60))
        self.tk.call("raise", self._w)


# ---------------------------------------------------------------- Pantallas superpuestas

class Superpuesta(Lienzo):
    """Base para la pantalla de instalacion y la de verificacion."""

    def __init__(self, app):
        super().__init__(app)
        self.v = 0.0
        self.place(x=0, y=0, relwidth=1, relheight=1)
        self.tk.call("raise", self._w)

    def tarjeta(self, ancho, alto, t):
        self.v = min(1, self.v + .06)
        e = ease(self.v)
        w, h = self.w, self.h
        x1 = (w - ancho) / 2
        y1 = (h - alto) / 2 + (1 - e) * P(30)
        borde = mix(BG, grad(t * .08), .35 * e)
        rr(self, x1 - P(1), y1 - P(1), x1 + ancho + P(1), y1 + alto + P(1), P(25), fill=borde, outline="")
        rr(self, x1, y1, x1 + ancho, y1 + alto, P(24), fill=mix(BG, CARD, e), outline="")
        return x1, y1, e

    def logo(self, cx, cy, L, t):
        grad_rr(self, cx - L / 2, cy - L / 2, cx + L / 2, cy + L / 2, L * .3,
                lambda u: grad(u * .35 + t * .08), paso=2)
        s = L * .22
        self.create_line(cx - s, cy - L * .12, cx + s, cy - L * .12, fill=WHITE, width=P(2.6),
                         arrow="last", arrowshape=(P(7), P(8), P(4)))
        self.create_line(cx + s, cy + L * .12, cx - s, cy + L * .12, fill=WHITE, width=P(2.6),
                         arrow="last", arrowshape=(P(7), P(8), P(4)))

    def boton(self, cx, cy, texto, clave, t, principal=True):
        fnt = F(10, "bold")
        bw = medir(texto, fnt) + P(44)
        sob = self.hover == clave
        x1, x2 = cx - bw / 2, cx + bw / 2
        if principal:
            grad_rr(self, x1, cy - P(21), x2, cy + P(21), P(21),
                    lambda u: mix(grad(u * .4 + t * .06), WHITE, .14 if sob else 0), paso=2)
        else:
            rr(self, x1, cy - P(21), x2, cy + P(21), P(21), fill=CARD3 if sob else CARD2, outline=BORDER)
        self.create_text(cx, cy, text=texto, fill=WHITE, font=fnt)
        self.zona(x1, cy - P(21), x2, cy + P(21), clave)


class PantallaInstalacion(Superpuesta):
    def __init__(self, app):
        super().__init__(app)
        self.estado = {p[1]: "espera" for p in PAQUETES}
        for p in PAQUETES:
            if paquete_instalado(p[1]):
                self.estado[p[1]] = "listo"
        self.linea, self.error, self.fin = "", None, False
        self.q = queue.Queue()
        self.empezar()

    def empezar(self):
        self.error = None
        threading.Thread(target=self._trabajo, daemon=True).start()

    def _trabajo(self):
        for nombre, pip_name, desc, oblig in PAQUETES:
            if self.estado[pip_name] == "listo":
                continue
            self.q.put(("estado", pip_name, "trabajando"))
            ok, ultimas = instalar_paquete(pip_name, lambda l: self.q.put(("linea", l)))
            if ok:
                self.q.put(("estado", pip_name, "listo"))
            elif oblig:
                self.q.put(("estado", pip_name, "error"))
                self.q.put(("error", nombre, " ".join(ultimas[-2:])))
                return
            else:
                self.q.put(("estado", pip_name, "omitido"))
        self.q.put(("fin",))

    def es_boton(self, k):
        return k is not None

    def al_clic(self, k):
        if k == "reintentar":
            for p in PAQUETES:
                if self.estado[p[1]] == "error":
                    self.estado[p[1]] = "espera"
            self.empezar()

    def animar(self, t):
        while True:
            try:
                m = self.q.get_nowait()
            except queue.Empty:
                break
            if m[0] == "estado":
                self.estado[m[1]] = m[2]
            elif m[0] == "linea":
                self.linea = m[1]
            elif m[0] == "error":
                self.error = (m[1], m[2])
            elif m[0] == "fin" and not self.fin:
                self.fin = True
                self.linea = "¡Todo listo! Abriendo el convertidor…"
                self.app.root.after(1400, self.app.reiniciar)
        self.delete("all")
        self.zonas = []
        if self.w < 10:
            return
        ancho, alto = min(P(560), self.w - P(40)), P(470)
        x1, y1, e = self.tarjeta(ancho, alto, t)
        cx = x1 + ancho / 2
        self.logo(cx, y1 + P(56), P(54), t)
        self.create_text(cx, y1 + P(112), text="Preparando el convertidor", fill=TEXT, font=F(17, "bold"))
        self.create_text(cx, y1 + P(138), fill=MUTED, font=F(9),
                         text="Solo la primera vez  ·  necesita internet unos minutos")
        y = y1 + P(170)
        for nombre, pip_name, desc, oblig in PAQUETES:
            est = self.estado[pip_name]
            rr(self, x1 + P(28), y, x1 + ancho - P(28), y + P(48), P(12), fill=CARD2,
               outline=mix(CARD2, grad(t * .2), .6) if est == "trabajando" else CARD2)
            self.create_text(x1 + P(46), y + P(16), text=nombre, anchor="w", fill=TEXT, font=F(10, "bold"))
            self.create_text(x1 + P(46), y + P(33), text=desc, anchor="w", fill=MUTED, font=F(8))
            ix, iy = x1 + ancho - P(50), y + P(24)
            if est == "listo":
                icono_check(self, ix, iy, P(10), GREEN)
            elif est == "trabajando":
                ruedita(self, ix, iy, P(10), t)
            elif est == "error":
                icono_x(self, ix, iy, P(10), RED)
            elif est == "omitido":
                self.create_text(ix + P(10), iy, text="omitido", anchor="e", fill=DIM, font=F(8))
            else:
                self.create_oval(ix - P(4), iy - P(4), ix + P(4), iy + P(4), fill=DIM, outline="")
            y += P(56)
        y += P(8)
        if self.error:
            self.create_text(cx, y + P(8), fill=RED, font=F(10, "bold"),
                             text=f"No se pudo instalar {self.error[0]}.")
            self.create_text(cx, y + P(28), fill=MUTED, font=F(9),
                             text="Revisa que tengas internet y vuelve a intentar.")
            self.boton(cx, y + P(64), "Reintentar", "reintentar", t)
        else:
            bx1, bx2 = x1 + P(28), x1 + ancho - P(28)
            rr(self, bx1, y, bx2, y + P(8), P(4), fill=CARD2, outline="")
            listos = sum(1 for v in self.estado.values() if v in ("listo", "omitido"))
            p = listos / len(PAQUETES)
            if self.fin:
                p = 1
            ancho_barra = (bx2 - bx1)
            fin_x = bx1 + max(P(16), ancho_barra * p)
            grad_rr(self, bx1, y, fin_x, y + P(8), P(4), lambda u: grad(u * .4 - t * .2), paso=3)
            if not self.fin:
                sx = bx1 + ((t * .5) % 1) * (fin_x - bx1)
                self.create_line(max(bx1 + 4, sx - P(14)), y + P(4), min(fin_x - 4, sx + P(14)), y + P(4),
                                 fill=mix(WHITE, grad(t), .3), width=P(4), capstyle="round")
            self.create_text(cx, y + P(32), fill=GREEN if self.fin else DIM, font=F(8, "bold" if self.fin else "normal"),
                             text=recortar(self.linea or "Comenzando…", F(8), ancho - P(60)))


class PantallaVerificacion(Superpuesta):
    def __init__(self, app):
        super().__init__(app)
        self.estado = ["espera"] * len(PRUEBAS)
        self.msg = [""] * len(PRUEBAS)
        self.fin, self.bien = False, 0
        self.q = queue.Queue()
        threading.Thread(target=self._trabajo, daemon=True).start()

    def _trabajo(self):
        bien = ejecutar_pruebas(lambda i: self.q.put(("i", i)),
                                lambda i, ok, m: self.q.put(("f", i, ok, m)))
        self.q.put(("fin", bien))

    def es_boton(self, k):
        return k == "cerrar" and self.fin

    def al_clic(self, k):
        if k == "cerrar" and self.fin:
            self.app.cerrar_verificacion()

    def animar(self, t):
        while True:
            try:
                m = self.q.get_nowait()
            except queue.Empty:
                break
            if m[0] == "i":
                self.estado[m[1]] = "trabajando"
            elif m[0] == "f":
                self.estado[m[1]] = "listo" if m[2] else "error"
                self.msg[m[1]] = m[3]
            elif m[0] == "fin":
                self.fin, self.bien = True, m[1]
        self.delete("all")
        self.zonas = []
        if self.w < 10:
            return
        ancho = min(P(540), self.w - P(40))
        alto = P(200) + len(PRUEBAS) * P(50) + P(64)
        x1, y1, e = self.tarjeta(ancho, alto, t)
        cx = x1 + ancho / 2
        self.logo(cx, y1 + P(52), P(50), t)
        self.create_text(cx, y1 + P(104), text="Verificando el convertidor", fill=TEXT, font=F(16, "bold"))
        info = f"Python {sys.version.split()[0]}   ·   LibreOffice: {'sí' if LIBREOFFICE else 'no'}   ·   Calibre: {'sí' if CALIBRE else 'no'}"
        self.create_text(cx, y1 + P(128), text=info, fill=MUTED, font=F(9))
        y = y1 + P(156)
        for i, (a, b, nombre) in enumerate(PRUEBAS):
            est = self.estado[i]
            rr(self, x1 + P(28), y, x1 + ancho - P(28), y + P(42), P(12), fill=CARD2,
               outline=mix(CARD2, grad(t * .2), .6) if est == "trabajando" else CARD2)
            self.create_text(x1 + P(46), y + P(21), text=nombre, anchor="w", fill=TEXT, font=F(10, "bold"))
            ix, iy = x1 + ancho - P(50), y + P(21)
            if est == "listo":
                icono_check(self, ix, iy, P(10), GREEN)
                self.create_text(ix - P(18), iy, text="Funciona", anchor="e", fill=GREEN, font=F(9))
            elif est == "error":
                icono_x(self, ix, iy, P(10), RED)
                self.create_text(ix - P(18), iy, anchor="e", fill=RED, font=F(8),
                                 text=recortar(self.msg[i], F(8), ancho - P(220)))
            elif est == "trabajando":
                ruedita(self, ix, iy, P(10), t)
            else:
                self.create_oval(ix - P(4), iy - P(4), ix + P(4), iy + P(4), fill=DIM, outline="")
            y += P(50)
        y += P(14)
        if self.fin:
            if self.bien == len(PRUEBAS):
                self.create_text(cx, y + P(6), text="¡Todo funciona perfecto!", fill=GREEN, font=F(12, "bold"))
            else:
                self.create_text(cx, y + P(6), fill=AMBER, font=F(11, "bold"),
                                 text=f"{len(PRUEBAS) - self.bien} prueba(s) fallaron · toma una captura de pantalla")
            self.boton(cx, y + P(52), "Cerrar", "cerrar", t)
        else:
            self.create_text(cx, y + P(6), text="Haciendo conversiones de prueba…", fill=MUTED, font=F(10))


# ---------------------------------------------------------------- Pantalla de carga Mellapps

def precargar_motores():
    """Carga los motores en segundo plano para que la primera conversion sea mas rapida."""
    for mod in ("pymupdf", "pypandoc", "pdf2docx"):
        try:
            importlib.import_module(mod)
        except Exception:
            pass

class PantallaCarga:
    """Ventana negra con la marca Mellapps mientras se cargan los motores."""
    MINIMO = 2.8
    NEGRO = "#000000"

    def __init__(self, app, al_terminar):
        self.app, self.al_terminar = app, al_terminar
        self.win = tk.Toplevel(app.root)
        self.win.overrideredirect(True)
        self.win.configure(bg=self.NEGRO)
        W, H = int(P(600)), int(P(340))
        sw, sh = self.win.winfo_screenwidth(), self.win.winfo_screenheight()
        self.win.geometry(f"{W}x{H}+{(sw - W) // 2}+{(sh - H) // 2}")
        try:
            self.win.attributes("-topmost", True)
        except tk.TclError:
            pass
        self.c = tk.Canvas(self.win, bg=self.NEGRO, highlightthickness=0, bd=0)
        self.c.pack(fill="both", expand=True)
        self.W, self.H = W, H
        self.t0 = time.perf_counter()
        self.prog, self.visto, self.listo, self.cierre, self.terminado = 0.0, 0.0, False, None, False
        self.estado = "Iniciando…"
        self.prog, self.listo = 1.0, True

    def terminar(self):
        if self.terminado:
            return
        self.terminado = True
        try:
            self.win.destroy()
        finally:
            self.al_terminar()

    def animar(self, _):
        if self.terminado:
            return
        t = time.perf_counter() - self.t0
        if t > 25:  # por seguridad, nunca se queda pegada
            self.listo = True
        if self.cierre is None and self.listo and t >= self.MINIMO:
            self.cierre = t
        luz = 1.0
        if self.cierre is not None:
            luz = 1 - ease((t - self.cierre) / .5)
            if luz <= 0.01:
                self.terminar()
                return
        c, W, H, N = self.c, self.W, self.H, self.NEGRO
        c.delete("all")
        palabra = "Mellapps"
        fnt = F(44, "bold")
        anchos = [medir(ch, fnt) for ch in palabra]
        sep = P(1)
        total = sum(anchos) + sep * (len(palabra) - 1)
        x = W / 2 - total / 2
        cy = H / 2 - P(24)
        for i, ch in enumerate(palabra):
            e = ease((t - .25 - i * .09) / .55)
            col = mix(N, mix(grad(i / len(palabra) * .45 + t * .05), WHITE, .12), e * luz)
            c.create_text(x + anchos[i] / 2, cy + (1 - e) * P(16), text=ch, font=fnt, fill=col)
            x += anchos[i] + sep
        # linea que crece desde el centro
        e = ease((t - 1.0) / .7)
        mitad = (total / 2 + P(20)) * e
        if mitad > 2:
            yl = cy + P(42)
            x0 = W / 2 - mitad
            pasos = 40
            for k in range(pasos):
                xa = x0 + 2 * mitad * k / pasos
                xb = x0 + 2 * mitad * (k + 1) / pasos
                u = (k + .5) / pasos
                brillo = math.sin(math.pi * u) ** .8
                c.create_line(xa, yl, xb + 1, yl, width=max(1, P(2)),
                              fill=mix(N, grad(u * .6 - t * .1), brillo * luz))
        e2 = ease((t - 1.35) / .6)
        c.create_text(W / 2, cy + P(70), text="C  O  N  V  E  R  T  I  D  O  R", font=F(10, "bold"),
                      fill=mix(N, "#9a9fc4", e2 * luz))
        # barra de carga
        self.visto += (min(self.prog, t / self.MINIMO) - self.visto) * .12
        if self.listo and t >= self.MINIMO:
            self.visto += (1 - self.visto) * .3
        if t > self.MINIMO * .8:
            self.estado = "Listo"
        bw, by = P(200), H - P(52)
        bx = W / 2 - bw / 2
        e3 = ease((t - .5) / .6)
        c.create_line(bx, by, bx + bw, by, width=P(3), capstyle="round", fill=mix(N, "#1d1d2b", e3 * luz))
        if self.visto > .01:
            c.create_line(bx, by, bx + bw * self.visto, by, width=P(3), capstyle="round",
                          fill=mix(N, grad(t * .2), e3 * luz))
        c.create_text(W / 2, by + P(20), text=self.estado, font=F(8), fill=mix(N, "#5d6185", e3 * luz))


class PantallaCrearExe(Superpuesta):
    """Fabrica el .exe con PyInstaller y crea los accesos directos."""

    def __init__(self, app):
        super().__init__(app)
        self.fase = "intro"  # intro, trabajando, listo, error
        self.estado = ["espera"] * len(PASOS_EXE)
        self.linea, self.error, self.resultado = "", "", None
        self.q = queue.Queue()

    def empezar(self):
        self.fase = "trabajando"
        self.estado = ["espera"] * len(PASOS_EXE)
        self.error = ""
        threading.Thread(target=self._trabajo, daemon=True).start()

    def _trabajo(self):
        try:
            r = crear_exe(lambda i, e: self.q.put(("paso", i, e)), lambda l: self.q.put(("linea", l)))
            self.q.put(("listo", r))
        except Exception as e:
            import traceback
            self.q.put(("error", str(e) or type(e).__name__, traceback.format_exc()))

    def es_boton(self, k):
        return k is not None

    def al_clic(self, k):
        if k == "empezar":
            self.empezar()
        elif k == "cancelar":
            self.app.cerrar_superpuesta()
        elif k == "abrir" and self.resultado:
            try:
                subprocess.Popen([str(self.resultado)], cwd=str(Path(self.resultado).parent))
                self.app.root.after(800, self.app.root.destroy)
            except Exception:
                pass
        elif k == "zip" and self.resultado:
            abrir_archivo(self.resultado, seleccionar=True)

    def animar(self, t):
        while True:
            try:
                m = self.q.get_nowait()
            except queue.Empty:
                break
            if m[0] == "paso":
                self.estado[m[1]] = m[2]
            elif m[0] == "linea":
                self.linea = m[1]
            elif m[0] == "listo":
                self.fase, self.resultado = "listo", m[1]
            elif m[0] == "error":
                self.fase, self.error = "error", m[1]
                self.estado = ["error" if e == "trabajando" else e for e in self.estado]
                self.app._anotar("Error al crear el .exe\n" + m[2])
        self.delete("all")
        self.zonas = []
        if self.w < 10:
            return
        ancho = min(P(600), self.w - P(40))
        if self.fase == "intro":
            alto = P(460)
            x1, y1, e = self.tarjeta(ancho, alto, t)
            cx = x1 + ancho / 2
            self.logo(cx, y1 + P(56), P(54), t)
            self.create_text(cx, y1 + P(114), text="Crear el instalador de Convertidor", fill=TEXT, font=F(16, "bold"))
            self.create_text(cx, y1 + P(140), fill=MUTED, font=F(9),
                             text="Una versión que funciona sin Python, con su propio ícono")
            puntos = ["Un instalador «Instalar Convertidor» en tu Escritorio",
                      "Al instalar: ícono en el Escritorio y en el menú Inicio",
                      "Sirve para cualquier PC con Windows, aunque no tenga Python",
                      "Se desinstala desde Configuración → Aplicaciones",
                      "Tarda unos minutos y necesita internet una vez"]
            y = y1 + P(178)
            for txt in puntos:
                icono_check(self, x1 + P(56), y, P(8), grad(t * .1), WHITE)
                self.create_text(x1 + P(74), y, text=txt, anchor="w", fill=TEXT, font=F(10))
                y += P(32)
            self.boton(cx - P(80), y1 + alto - P(56), "Cancelar", "cancelar", t, principal=False)
            self.boton(cx + P(80), y1 + alto - P(56), "Empezar", "empezar", t)
            return
        alto = P(190) + len(PASOS_EXE) * P(52) + P(120)
        x1, y1, e = self.tarjeta(ancho, alto, t)
        cx = x1 + ancho / 2
        self.logo(cx, y1 + P(52), P(50), t)
        titulo = {"trabajando": "Creando el instalador…", "listo": "¡Instalador creado!",
                  "error": "No se pudo terminar"}[self.fase]
        self.create_text(cx, y1 + P(104), text=titulo, fill=TEXT, font=F(16, "bold"))
        sub = {"trabajando": "No cierres esta ventana",
               "listo": "Quedó en tu Escritorio como «Instalar Convertidor»",
               "error": "Los detalles quedaron en convertidor_errores.txt"}[self.fase]
        self.create_text(cx, y1 + P(128), text=sub, fill=MUTED, font=F(9))
        y = y1 + P(154)
        for i, nombre in enumerate(PASOS_EXE):
            est = self.estado[i]
            rr(self, x1 + P(28), y, x1 + ancho - P(28), y + P(44), P(12), fill=CARD2,
               outline=mix(CARD2, grad(t * .2), .6) if est == "trabajando" else CARD2)
            self.create_text(x1 + P(46), y + P(22), text=nombre, anchor="w", fill=TEXT if est != "espera" else MUTED,
                             font=F(10, "bold"))
            ix, iy = x1 + ancho - P(50), y + P(22)
            if est == "listo":
                icono_check(self, ix, iy, P(10), GREEN)
            elif est == "trabajando":
                ruedita(self, ix, iy, P(10), t)
            elif est == "error":
                icono_x(self, ix, iy, P(10), RED)
            else:
                self.create_oval(ix - P(4), iy - P(4), ix + P(4), iy + P(4), fill=DIM, outline="")
            y += P(52)
        y += P(10)
        if self.fase == "trabajando":
            bx1, bx2 = x1 + P(28), x1 + ancho - P(28)
            rr(self, bx1, y, bx2, y + P(8), P(4), fill=CARD2, outline="")
            hechos = sum(1 for v in self.estado if v == "listo")
            fin_x = bx1 + max(P(16), (bx2 - bx1) * (hechos + .5) / len(PASOS_EXE))
            grad_rr(self, bx1, y, fin_x, y + P(8), P(4), lambda u: grad(u * .4 - t * .2), paso=3)
            sx = bx1 + ((t * .5) % 1) * (fin_x - bx1)
            self.create_line(max(bx1 + 4, sx - P(14)), y + P(4), min(fin_x - 4, sx + P(14)), y + P(4),
                             fill=mix(WHITE, grad(t), .3), width=P(4), capstyle="round")
            self.create_text(cx, y + P(32), fill=DIM, font=F(8),
                             text=recortar(self.linea or "Comenzando…", F(8), ancho - P(60)))
        elif self.fase == "listo":
            self.boton(cx - P(90), y + P(40), "Ver en el Escritorio", "zip", t, principal=False)
            self.boton(cx + P(90), y + P(40), "Instalar ahora", "abrir", t)
        else:
            self.create_text(cx, y + P(10), fill=RED, font=F(9, "bold"),
                             text=recortar(self.error.splitlines()[0] if self.error else "", F(9, "bold"), ancho - P(60)))
            self.boton(cx - P(80), y + P(52), "Cerrar", "cancelar", t, principal=False)
            self.boton(cx + P(80), y + P(52), "Reintentar", "empezar", t)


# ---------------------------------------------------------------- Bienvenida (primera vez)

class PantallaBienvenida(Superpuesta):
    """La primera vez: ofrece instalar en este PC (o al menos crea el acceso directo)."""

    def __init__(self, app):
        super().__init__(app)
        self.fase, self.prog, self.visto, self.texto, self.error = "pregunta", 0.0, 0.0, "", ""
        self.q = queue.Queue()

    def es_boton(self, k):
        return k is not None

    def al_clic(self, k):
        if k == "instalar":
            self.fase, self.error, self.prog, self.visto = "instalando", "", 0.0, 0.0
            threading.Thread(target=self._trabajo, daemon=True).start()
        elif k == "ahora_no":
            guardar_config(bienvenida=True)
            self.app.cerrar_superpuesta()
            if PUEDE_CREAR_ACCESO:
                self.app.crear_acceso_directo()
        elif k == "continuar":
            self.app.cerrar_superpuesta()
        elif k == "carpeta":
            abrir_archivo(Path(os.path.abspath(__file__)), seleccionar=True)

    def _trabajo(self):
        try:
            instalar_pyw(lambda f, txt: self.q.put(("prog", f, txt)))
            self.q.put(("listo",))
        except Exception as e:
            import traceback
            self.app._anotar(traceback.format_exc())
            self.q.put(("error", mensaje_amigable(e)))

    def animar(self, t):
        while True:
            try:
                m = self.q.get_nowait()
            except queue.Empty:
                break
            if m[0] == "prog":
                self.prog, self.texto = m[1], m[2]
            elif m[0] == "listo":
                self.fase, self.prog = "listo", 1.0
                self.app.instalado = True
            elif m[0] == "error":
                self.fase, self.error = "error", m[1]
        self.visto += (self.prog - self.visto) * .15
        self.delete("all")
        self.zonas = []
        if self.w < 10:
            return
        ancho, alto = min(P(560), self.w - P(40)), P(470)
        x1, y1, e = self.tarjeta(ancho, alto, t)
        cx = x1 + ancho / 2
        logo = self.app._logos.get(64) if getattr(self.app, "_logos", None) else None
        ly = y1 + P(62)
        if logo is not None:
            self.create_image(cx, ly + math.sin(t * 1.8) * P(3), image=logo)
        else:
            self.logo(cx, ly, P(56), t)
        if self.fase == "pregunta":
            self.create_text(cx, y1 + P(126), text="¡Bienvenido a Convertidor!", fill=TEXT, font=F(17, "bold"))
            self.create_text(cx, y1 + P(152), text="¿Quieres instalarlo en este computador?", fill=MUTED, font=F(10))
            puntos = [("Ícono M-Convert en el Escritorio y en el menú Inicio", "Para abrirlo con un doble clic"),
                      ("Queda guardado en su propia carpeta", "Ya puedes borrar el archivo que descargaste"),
                      ("Aparece en Configuración → Aplicaciones", "Para desinstalarlo cuando quieras")]
            y = y1 + P(196)
            for titulo, sub in puntos:
                icono_check(self, x1 + P(52), y + P(4), P(9), grad(t * .1), WHITE)
                self.create_text(x1 + P(72), y - P(4), text=titulo, anchor="w", fill=TEXT, font=F(10, "bold"))
                self.create_text(x1 + P(72), y + P(13), text=sub, anchor="w", fill=MUTED, font=F(9))
                y += P(48)
            self.create_text(cx, y1 + alto - P(98), fill=DIM, font=F(8),
                             text="Si eliges «Ahora no», igual te creo el acceso directo en el Escritorio")
            self.boton(cx - P(84), y1 + alto - P(52), "Ahora no", "ahora_no", t, principal=False)
            self.boton(cx + P(84), y1 + alto - P(52), "Instalar", "instalar", t)
        elif self.fase == "instalando":
            self.create_text(cx, y1 + P(126), text="Instalando…", fill=TEXT, font=F(17, "bold"))
            self.create_text(cx, y1 + P(152), text="Solo toma unos segundos", fill=MUTED, font=F(10))
            bx1, bx2 = x1 + P(48), x1 + ancho - P(48)
            y = y1 + P(220)
            rr(self, bx1, y, bx2, y + P(12), P(6), fill=CARD2, outline="")
            fin = bx1 + max(P(14), (bx2 - bx1) * self.visto)
            grad_rr(self, bx1, y, fin, y + P(12), P(6), lambda u: grad(u * .4 - t * .2), paso=2)
            self.create_text(cx, y + P(44), text=f"{int(self.visto * 100)}%", fill=TEXT, font=F(14, "bold"))
            self.create_text(cx, y + P(70), text=self.texto, fill=DIM, font=F(9))
        elif self.fase == "listo":
            icono_check(self, cx + P(28), ly + P(28), P(13), GREEN)
            self.create_text(cx, y1 + P(126), text="¡Convertidor quedó instalado!", fill=TEXT, font=F(17, "bold"))
            self.create_text(cx, y1 + P(152), text="Ya tienes el ícono en el Escritorio y en el menú Inicio",
                             fill=MUTED, font=F(10))
            self.create_text(cx, y1 + P(214), fill=TEXT, font=F(10), justify="center", width=ancho - P(80),
                             text="Desde ahora ábrelo con el ícono M-Convert.\n"
                                  "El archivo que descargaste ya no hace falta: puedes borrarlo.")
            self.boton(cx - P(96), y1 + alto - P(52), "Ver archivo descargado", "carpeta", t, principal=False)
            self.boton(cx + P(96), y1 + alto - P(52), "Continuar", "continuar", t)
        else:
            icono_x(self, cx + P(28), ly + P(28), P(13), RED)
            self.create_text(cx, y1 + P(126), text="No se pudo instalar", fill=TEXT, font=F(17, "bold"))
            self.create_text(cx, y1 + P(170), fill=RED, font=F(10), width=ancho - P(80), justify="center",
                             text=self.error)
            self.boton(cx - P(84), y1 + alto - P(52), "Ahora no", "ahora_no", t, principal=False)
            self.boton(cx + P(84), y1 + alto - P(52), "Reintentar", "instalar", t)


# ---------------------------------------------------------------- Instalador

def al_frente(root):
    """Pone la ventana delante (en Mac, al abrir desde Python Launcher, queda detras)."""
    root.lift()
    try:
        root.attributes("-topmost", True)
        root.after(500, lambda: root.attributes("-topmost", False))
        root.focus_force()
    except tk.TclError:
        pass


def configurar_estilo(root):
    """Escala para pantallas con zoom y tipo de letra."""
    global S, FAMILIA
    if ES_WINDOWS:
        try:
            S = max(1.0, root.winfo_fpixels("1i") / 96)
        except Exception:
            S = 1.0
    familias = set(tkfont.families(root))
    for fam in ("Segoe UI", "SF Pro Text", "Helvetica Neue", "Inter", "Ubuntu", "Cantarell",
                "Noto Sans", "DejaVu Sans", "Helvetica", "Arial"):
        if fam in familias:
            FAMILIA = fam
            break


def recurso(nombre):
    return Path(getattr(sys, "_MEIPASS", carpeta_base())) / nombre


ES_INSTALADOR = CONGELADO and recurso("app.zip").exists()


class PantallaInstalador(Lienzo):
    def __init__(self, app):
        super().__init__(app)
        self.modo = getattr(app, "modo", "exe")
        if self.modo == "mac":
            self.ya = ruta_app_mac().exists()
        else:
            self.ya = self.modo == "pyw" and (carpeta_programa() / "Convertidor.pyw").exists()
        self.faltan = self.modo in ("pyw", "mac") and bool(
            [p for p in PAQUETES if p[3] and not paquete_instalado(p[1])])
        self.fase, self.escritorio = "inicio", True
        self.prog, self.visto, self.texto, self.error, self.exe = 0.0, 0.0, "", "", None
        self.q = queue.Queue()

    def es_boton(self, k):
        return k is not None

    def al_clic(self, k):
        if k == "escritorio" and self.fase == "inicio":
            self.escritorio = not self.escritorio
        elif k == "instalar":
            self.fase, self.error = "instalando", ""
            self.prog = self.visto = 0.0
            threading.Thread(target=self._trabajo, daemon=True).start()
        elif k == "cerrar":
            self.app.root.destroy()
        elif k == "abrir" and (self.exe or self.ya):
            try:
                if self.modo == "mac":
                    subprocess.Popen(["open", str(self.exe or ruta_app_mac())])
                elif self.modo == "pyw":
                    script = self.exe or carpeta_programa() / "Convertidor.pyw"
                    subprocess.Popen([python_ventana(), str(script)], cwd=str(Path(script).parent))
                else:
                    subprocess.Popen([str(self.exe)], cwd=str(self.exe.parent))
            finally:
                self.app.root.after(500, self.app.root.destroy)

    def _trabajo(self):
        try:
            avance = lambda f, txt: self.q.put(("prog", f, txt))  # noqa: E731
            if self.modo in ("pyw", "mac"):
                exe = instalar_pyw_completo(self.escritorio, avance)
            else:
                exe = instalar_app(recurso("app.zip"), self.escritorio, avance)
            self.q.put(("listo", exe))
        except Exception as e:
            self.q.put(("error", mensaje_amigable(e)))

    def boton(self, cx, cy, texto, clave, t, principal=True):
        Superpuesta.boton(self, cx, cy, texto, clave, t, principal)

    def animar(self, t):
        while True:
            try:
                m = self.q.get_nowait()
            except queue.Empty:
                break
            if m[0] == "prog":
                self.prog, self.texto = m[1], m[2]
            elif m[0] == "listo":
                self.fase, self.exe, self.prog = "listo", m[1], 1.0
                if hasattr(self.app, "_preparar_logos"):  # ahora ya se puede dibujar el logo M-Convert
                    threading.Thread(target=self.app._preparar_logos, daemon=True).start()
            elif m[0] == "error":
                self.fase, self.error = "error", m[1]
        self.visto += (self.prog - self.visto) * .15
        self.delete("all")
        self.zonas = []
        w, h = self.w, self.h
        if w < 10:
            return
        # fondo con un brillo suave arriba
        for k in range(24):
            y = k * P(6)
            self.create_rectangle(0, y, w, y + P(6), outline="", fill=mix(BG, grad(t * .05 + k / 60), .10 * (1 - k / 24)))
        cx = w / 2
        logo = self.app.logos.get("grande")
        ly = P(92)
        if logo is not None:
            flota = math.sin(t * 1.8) * P(3) if self.fase != "instalando" else 0
            self.create_image(cx, ly + flota, image=logo)
        if self.fase == "inicio":
            titulo = "Convertidor ya está instalado" if self.ya else "Instalar Convertidor"
            self.create_text(cx, P(168), text=titulo, fill=TEXT, font=F(19, "bold"))
            sub = ("Puedes abrirlo, o actualizarlo con esta versión" if self.ya else
                   f"Mellapps  ·  Convertidor de documentos  ·  versión {VERSION}")
            self.create_text(cx, P(194), text=sub, fill=MUTED, font=F(9))
            x1, x2 = P(56), w - P(56)
            y = P(228)
            if self.modo in ("pyw", "mac"):
                espacio = ("Componentes", "Se descargan una sola vez: 1 a 3 minutos, unos 400 MB" if self.faltan
                           else "Ya están listos en este computador")
            else:
                espacio = ("Espacio necesario", "Unos 600 MB")
            primera = (("Se instala en Aplicaciones", "La abres desde el Launchpad o el Dock") if self.modo == "mac"
                       else ("Se instala solo para tu usuario", "No pide permisos de administrador"))
            filas = [primera, espacio,
                     ("Después funciona sin internet", "Tus archivos nunca salen de tu computador")]
            for titulo, sub in filas:
                icono_check(self, x1 + P(12), y + P(4), P(9), grad(t * .1), WHITE)
                self.create_text(x1 + P(32), y - P(4), text=titulo, anchor="w", fill=TEXT, font=F(10, "bold"))
                self.create_text(x1 + P(32), y + P(13), text=sub, anchor="w", fill=MUTED, font=F(9))
                y += P(46)
            # interruptor del acceso directo
            y += P(4)
            rr(self, x1, y - P(20), x2, y + P(20), P(12), fill=CARD2, outline=BORDER)
            self.create_text(x1 + P(16), y, anchor="w", fill=TEXT, font=F(10),
                             text="Agregar al Dock" if self.modo == "mac" else "Crear acceso directo en el Escritorio")
            sx = x2 - P(56)
            on = self.escritorio
            rr(self, sx, y - P(11), sx + P(40), y + P(11), P(11), fill=mix(CARD3, grad(t * .1), .9 if on else 0),
               outline="")
            px = sx + (P(29) if on else P(11))
            self.create_oval(px - P(8), y - P(8), px + P(8), y + P(8), fill=WHITE, outline="")
            self.zona(x1, y - P(20), x2, y + P(20), "escritorio")
            if self.ya:
                self.boton(cx - P(96), h - P(46), "Abrir Convertidor", "abrir", t, principal=False)
                self.boton(cx + P(90), h - P(46), "Actualizar", "instalar", t)
            else:
                self.boton(cx - P(84), h - P(46), "Cancelar", "cerrar", t, principal=False)
                self.boton(cx + P(84), h - P(46), "Instalar", "instalar", t)
        elif self.fase == "instalando":
            self.create_text(cx, P(168), text="Instalando…", fill=TEXT, font=F(19, "bold"))
            self.create_text(cx, P(194), fill=MUTED, font=F(9),
                             text="La primera vez tarda de 1 a 3 minutos" if self.faltan else "Esto toma unos segundos")
            x1, x2 = P(60), w - P(60)
            y = P(262)
            rr(self, x1, y, x2, y + P(12), P(6), fill=CARD2, outline="")
            fin = x1 + max(P(14), (x2 - x1) * self.visto)
            grad_rr(self, x1, y, fin, y + P(12), P(6), lambda u: grad(u * .4 - t * .2), paso=2)
            sx = x1 + ((t * .6) % 1) * (fin - x1)
            if fin - x1 > P(40):
                self.create_line(max(x1 + 6, sx - P(16)), y + P(6), min(fin - 6, sx + P(16)), y + P(6),
                                 fill=mix(WHITE, grad(t), .35), width=P(5), capstyle="round")
            self.create_text(cx, y + P(42), text=f"{int(self.visto * 100)}%", fill=TEXT, font=F(14, "bold"))
            self.create_text(cx, y + P(68), text=self.texto, fill=DIM, font=F(9))
        elif self.fase == "listo":
            icono_check(self, cx + P(30), ly + P(30), P(14), GREEN)
            self.create_text(cx, P(168), text="¡Convertidor quedó instalado!", fill=TEXT, font=F(19, "bold"))
            if self.modo == "mac":
                donde = "en Aplicaciones y en el Launchpad" + (" (y en el Dock)" if self.escritorio else "")
            else:
                donde = "en el Escritorio y en el menú Inicio" if self.escritorio else "en el menú Inicio"
            self.create_text(cx, P(194), text=f"Lo encuentras {donde}", fill=MUTED, font=F(10))
            if self.modo in ("pyw", "mac"):
                self.create_text(cx, P(240), fill=TEXT, font=F(10), justify="center",
                                 text="El archivo que descargaste ya no hace falta: puedes borrarlo.")
            self.create_text(cx, P(272), fill=DIM, font=F(9), justify="center", width=w - P(60),
                             text=("Para desinstalarla: arrastra Convertidor desde Aplicaciones a la Papelera"
                                   if self.modo == "mac" else
                                   "Para desinstalarlo: Configuración  →  Aplicaciones  →  Convertidor (Mellapps)"))
            self.boton(cx - P(84), h - P(46), "Cerrar", "cerrar", t, principal=False)
            self.boton(cx + P(96), h - P(46), "Abrir Convertidor", "abrir", t)
        else:
            icono_x(self, cx + P(30), ly + P(30), P(14), RED)
            self.create_text(cx, P(168), text="No se pudo instalar", fill=TEXT, font=F(19, "bold"))
            self.create_text(cx, P(200), fill=RED, font=F(10), width=w - P(80), justify="center",
                             text=self.error)
            self.boton(cx - P(84), h - P(46), "Cerrar", "cerrar", t, principal=False)
            self.boton(cx + P(84), h - P(46), "Reintentar", "instalar", t)


class Instalador:
    """Ventana de instalacion: "Instalar Convertidor.exe" (modo exe) o el archivo descargado (modo pyw)."""

    def __init__(self, modo="exe"):
        self.modo = modo
        self.t0 = time.perf_counter()
        self.root = tk.Tk()
        configurar_estilo(self.root)
        r = self.root
        r.title("Instalar Convertidor  ·  Mellapps")
        r.configure(bg=BG)
        W, H = int(P(560)), int(P(560))
        sw, sh = r.winfo_screenwidth(), r.winfo_screenheight()
        r.geometry(f"{W}x{H}+{(sw - W) // 2}+{max(0, (sh - H) // 2 - 20)}")
        r.resizable(False, False)
        self.logos = {}
        self.pantalla = None
        self.datos_logo = None
        if modo == "exe":
            self._poner_logos({n: str(recurso(f"logo_{n}.png")) for n in (64, 128, 256)})
            self._mostrar()
        else:
            threading.Thread(target=self._preparar_logos, daemon=True).start()
            r.withdraw()
            self.carga = PantallaCarga(self, self._mostrar)
        r.after(16, self.latido)

    def _preparar_logos(self):
        """Logo M-Convert si ya se puede dibujar; si no, el icono sencillo."""
        puede = bool(importlib.util.find_spec("pymupdf") and importlib.util.find_spec("numpy"))
        datos = {}
        for n in (64, 128, 256):
            f = carpeta_datos() / f"logo_v2_{n}.png"
            try:
                if f.exists():
                    datos[n] = f.read_bytes()
                elif puede:
                    datos[n] = logo_png(n)
                    f.write_bytes(datos[n])
                else:
                    datos[n] = crear_icono_png(n)
            except Exception:
                pass
        self.datos_logo = datos

    def _poner_logos(self, fuentes):
        import base64
        try:
            imgs = {}
            for n, v in fuentes.items():
                imgs[n] = (tk.PhotoImage(data=base64.b64encode(v).decode()) if isinstance(v, bytes)
                           else tk.PhotoImage(file=v))
            self.root.iconphoto(True, *[imgs[n] for n in (256, 64) if n in imgs])
            grande = imgs.get(128) if S >= 1.6 else imgs.get(64)
            if S >= 2.4:
                grande = imgs.get(256)
            self.logos = {"grande": grande, **imgs}
        except Exception:
            pass

    def _mostrar(self):
        self.carga = None
        self.root.deiconify()
        al_frente(self.root)
        self.pantalla = PantallaInstalador(self)
        self.pantalla.pack(fill="both", expand=True)

    def latido(self):
        try:
            t = time.perf_counter() - self.t0
            if self.datos_logo:
                self._poner_logos(self.datos_logo)
                self.datos_logo = None
            if getattr(self, "carga", None) is not None:
                try:
                    self.carga.animar(t)
                except Exception:
                    self.carga.terminar()
            elif self.pantalla is not None:
                self.pantalla.animar(t)
        except tk.TclError:
            return
        except Exception:
            pass
        self.root.after(30, self.latido)

    def correr(self):
        self.root.mainloop()


# ---------------------------------------------------------------- Aplicacion

class App:
    def __init__(self):
        global S, FAMILIA
        self.dnd = None
        self.t0 = time.perf_counter()
        try:
            from tkinterdnd2 import TkinterDnD, DND_FILES
            self.root = TkinterDnD.Tk()
            self.dnd = DND_FILES
        except Exception:
            self.root = tk.Tk()
        root = self.root
        configurar_estilo(root)
        root.title("Convertidor  ·  Mellapps")
        root.configure(bg=BG)
        sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
        W = int(min(P(1080), sw * .92))
        H = int(min(P(720), sh * .88))
        root.geometry(f"{W}x{H}+{(sw - W) // 2}+{max(0, (sh - H) // 2 - 20)}")
        root.minsize(int(min(P(880), W)), int(min(P(600), H)))
        self._icono()
        self.logo_img = None
        self.instalado = CONGELADO or esta_instalado_aqui()
        self.errores_vistos = set()
        root.report_callback_exception = lambda tipo, valor, tb: self._anotar(
            "".join(__import__("traceback").format_exception(tipo, valor, tb)))

        self.archivos, self.trabajos = [], []
        self.destino, self.carpeta = "pdf", None
        self.trabajando = False
        self.q = queue.Queue()
        self.vivos = []
        self.verif = None
        self._id = 0

        root.withdraw()
        self.carga = None
        try:
            self.carga = PantallaCarga(self, self._despues_de_cargar)
        except Exception:
            self._despues_de_cargar()
        root.after(16, self.latido)

    def _despues_de_cargar(self):
        self.carga = None
        root = self.root
        root.deiconify()
        al_frente(root)
        if faltan_obligatorios():
            self.instalacion = PantallaInstalacion(self)
            self.vivos = [self.instalacion]
        else:
            self.construir()
            if not CONGELADO and not self.dnd and not paquete_instalado("tkinterdnd2"):
                threading.Thread(target=instalar_paquete, args=("tkinterdnd2",), daemon=True).start()
            root.after(1500, lambda: threading.Thread(target=precargar_motores, daemon=True).start())
            root.after(300, self.preparar_logo)


    def _icono(self):
        try:
            n = 64
            img = tk.PhotoImage(width=n, height=n)
            filas = []
            for y in range(n):
                filas.append("{" + " ".join(grad((x + y) / (2 * n) * .35) for x in range(n)) + "}")
            img.put(" ".join(filas))
            r = 16
            for y in range(n):
                for x in range(n):
                    dx = max(r - x, x - (n - 1 - r), 0)
                    dy = max(r - y, y - (n - 1 - r), 0)
                    if dx * dx + dy * dy > r * r:
                        img.transparency_set(x, y, True)
            for k in range(-14, 15):  # flechas blancas
                for g in (-1, 0, 1):
                    img.put(WHITE, (32 + k, 24 + g))
                    img.put(WHITE, (32 + k, 40 + g))
            for k in range(7):
                for g in range(-k, k + 1):
                    img.put(WHITE, (46 - k, 24 + g))
                    img.put(WHITE, (18 + k, 40 + g))
            self.root.iconphoto(True, img)
            self._img = img
        except Exception:
            pass

    def construir(self):
        r = self.root
        self.encabezado = Encabezado(self)
        self.zona = ZonaSoltar(self)
        self.lista = ListaArchivos(self)
        self.panel = PanelDerecho(self)
        self.aviso = Aviso(self)
        self.vivos = [self.encabezado, self.zona, self.lista.filas, self.panel, self.aviso]
        r.bind("<Configure>", self.acomodar, add="+")
        r.bind_all("<MouseWheel>", self._rueda)
        r.bind_all("<Button-4>", lambda e: self._rueda(e, 120))
        r.bind_all("<Button-5>", lambda e: self._rueda(e, -120))
        r.bind("<Control-o>", lambda e: self.elegir_archivos())
        if self.dnd:
            for wdg in (r, self.encabezado, self.zona, self.lista, self.lista.filas, self.panel):
                try:
                    wdg.drop_target_register(self.dnd)
                    wdg.dnd_bind("<<DropEnter>>", self._dnd_entra)
                    wdg.dnd_bind("<<DropLeave>>", self._dnd_sale)
                    wdg.dnd_bind("<<Drop>>", self._dnd_suelta)
                except Exception:
                    pass
        self.acomodar()

    def acomodar(self, e=None):
        if e is not None and e.widget is not self.root:
            return
        W, H = self.root.winfo_width(), self.root.winfo_height()
        if W < 50:
            W, H = self.root.winfo_reqwidth(), self.root.winfo_reqheight()
        pad, top = P(26), P(92)
        lw = (W - 3 * pad) * .57
        rx = pad * 2 + lw
        rw = W - rx - pad
        zh = P(188)
        self.encabezado.place(x=0, y=0, width=W, height=top)
        self.zona.place(x=pad, y=top + P(6), width=lw, height=zh)
        self.lista.place(x=pad, y=top + P(6) + zh + P(16), width=lw, height=H - top - zh - P(22) - pad)
        self.panel.place(x=rx, y=top + P(6), width=rw, height=H - top - P(6) - pad)

    # ------- tiempo y animacion
    def latido(self):
        try:
            t = time.perf_counter() - self.t0
            if self.carga is not None:
                try:
                    self.carga.animar(t)
                except Exception:
                    import traceback
                    self._anotar(traceback.format_exc())
                    self.carga.terminar()
                return
            self._seguro(self._mensajes)
            for v in list(self.vivos) + ([self.verif] if self.verif is not None else []):
                self._seguro(v.animar, t)
        finally:
            self.root.after(30, self.latido)

    def _seguro(self, fn, *args):
        """Ejecuta algo sin que un error detenga la app; lo anota en un archivo."""
        try:
            fn(*args)
        except Exception:
            import traceback
            self._anotar(traceback.format_exc())

    def _anotar(self, texto):
        clave = texto.strip().splitlines()[-1]
        if clave in self.errores_vistos:
            return
        self.errores_vistos.add(clave)
        try:
            reg = carpeta_base() / "convertidor_errores.txt"
            with open(reg, "a", encoding="utf-8") as fh:
                fh.write(time.strftime("%Y-%m-%d %H:%M:%S") + f"  Python {sys.version.split()[0]}"
                         f"  Tk {tk.TkVersion}  escala {S:.2f}\n" + texto + "\n")
        except Exception:
            pass

    def reiniciar(self):
        """Tras instalar las piezas, abre de nuevo el programa ya completo."""
        try:
            subprocess.Popen([python_ventana(), os.path.abspath(__file__)],
                             cwd=os.path.dirname(os.path.abspath(__file__)))
        finally:
            self.root.destroy()

    # ------- archivos
    def nombre_fmt(self, fmt):
        for f, n, _ in INFO_FMT:
            if f == fmt:
                return n.capitalize() if n == "MARKDOWN" else ("Word" if f == "docx" else n)
        return fmt.upper()

    def alcanzable(self, fmt):
        if not self.archivos:
            return True
        return any(f["fmt"] != fmt and buscar_ruta(f["fmt"], fmt) for f in self.archivos)

    def elegir_archivos(self):
        if self.trabajando:
            return
        tipos = [("Documentos y libros", " ".join(f"*.{e}" for e in ENTRADAS + ["htm", "markdown"])),
                 ("Todos los archivos", "*.*")]
        rutas = filedialog.askopenfilenames(title="Elige los archivos que quieres convertir", filetypes=tipos)
        self.agregar(rutas)

    def agregar(self, rutas):
        if self.trabajando:
            return
        existentes = {f["ruta"] for f in self.archivos}
        nuevos, raros = 0, []
        for r in rutas:
            p = Path(r)
            if p.is_dir():
                continue
            if formato_de(p) not in ENTRADAS:
                raros.append(p.name)
                continue
            if str(p) in existentes:
                continue
            self._id += 1
            try:
                tam = tamano_legible(p.stat().st_size)
            except OSError:
                tam = "?"
            self.archivos.append({
                "id": self._id, "ruta": str(p), "nombre": p.name, "fmt": formato_de(p), "tam": tam,
                "carpeta": p.parent.name or str(p.parent), "estado": "espera", "prog": 0.0, "visto": 0.0,
                "limite": 0.0, "salida": None, "error": None, "hecho_fmt": None,
                "entrada": -0.15 * nuevos, "pop": 0.0})
            existentes.add(str(p))
            nuevos += 1
        if raros:
            self.aviso.mostrar(f"No sé convertir: {', '.join(raros[:3])}{'…' if len(raros) > 3 else ''}", RED)
        self.archivos_cambiaron()
        if nuevos and not self.alcanzable(self.destino):
            for fmt in ("pdf", "epub", "docx", "txt", "html", "odt", "md"):
                if self.alcanzable(fmt):
                    self.destino = fmt
                    break

    def archivos_cambiaron(self):
        self.lista.dibujar()
        self.lista.filas.sucio = True

    # ------- arrastrar y soltar
    def _dnd_entra(self, e):
        self.zona.arrastrando = True
        return e.action

    def _dnd_sale(self, e):
        self.zona.arrastrando = False
        return e.action

    def _dnd_suelta(self, e):
        self.zona.arrastrando = False
        try:
            self.agregar(self.root.tk.splitlist(e.data))
        except Exception:
            pass
        return e.action

    def _rueda(self, e, delta=None):
        if delta is not None:
            d = delta / 120 * 40
        elif ES_MAC:
            d = e.delta * 8
        else:
            d = e.delta / 120 * 40
        try:
            wdg = self.root.winfo_containing(e.x_root, e.y_root)
        except Exception:
            wdg = None
        if wdg in (self.lista, self.lista.filas):
            self.lista.filas.rueda(d * S)

    # ------- conversion
    def convertir_todo(self):
        destino = self.destino
        for f in self.archivos:
            if f["fmt"] == destino:
                f.update(estado="omitido", pop=0.0, prog=0.0, visto=0.0)
            elif f["estado"] == "omitido":
                f.update(estado="espera")
        trabajos = [f for f in self.archivos if f["estado"] != "omitido"
                    and not (f["estado"] == "listo" and f["hecho_fmt"] == destino)]
        self.lista.filas.sucio = True
        if not trabajos:
            self.aviso.mostrar(f"Ya están todos convertidos a {self.nombre_fmt(destino)}", GREEN)
            return
        for f in trabajos:
            f.update(estado="espera", prog=0.0, visto=0.0, limite=0.0, salida=None, error=None, pop=0.0,
                     destino=destino)
        self.trabajos = trabajos
        self.trabajando = True
        self.lista.dibujar()
        threading.Thread(target=self._trabajador, args=(trabajos, destino, self.carpeta), daemon=True).start()

    def _trabajador(self, trabajos, destino, carpeta):
        ok, ultimo = 0, None
        for f in trabajos:
            self.q.put(("inicio", f))
            try:
                sal = convertir(f["ruta"], destino, carpeta,
                                lambda p, lim, f=f: self.q.put(("prog", f, p, lim)))
                self.q.put(("listo", f, str(sal), destino))
                ok += 1
                ultimo = str(sal)
            except Exception as e:
                self.q.put(("error", f, mensaje_amigable(e)))
        self.q.put(("fin", ok, len(trabajos), ultimo))

    def _mensajes(self):
        while True:
            try:
                m = self.q.get_nowait()
            except queue.Empty:
                return
            tipo = m[0]
            if tipo == "aviso":
                self.aviso.mostrar(m[1], m[2])
            elif tipo == "inicio":
                m[1].update(estado="trabajando", prog=.01, limite=.3)
            elif tipo == "prog":
                f = m[1]
                f["prog"] = max(f["prog"], m[2])
                f["limite"] = max(f["limite"], m[3])
            elif tipo == "listo":
                m[1].update(estado="listo", prog=1.0, salida=m[2], hecho_fmt=m[3], pop=0.0)
            elif tipo == "error":
                m[1].update(estado="error", error=m[2], pop=0.0)
            elif tipo == "fin":
                _, ok, n, ultimo = m
                self.trabajando = False
                self.lista.dibujar()
                self.lista.filas.sucio = True
                if ok == n:
                    self.aviso.mostrar(f"¡Listo! {n} archivo{'s' if n != 1 else ''} convertido{'s' if n != 1 else ''}",
                                       GREEN, ultimo)
                elif ok:
                    self.aviso.mostrar(f"{ok} de {n} convertidos · revisa los que tienen error", AMBER, ultimo)
                else:
                    self.aviso.mostrar("No se pudo convertir · mira el detalle en la lista", RED)

    def progreso_total(self):
        if not self.trabajos:
            return 0
        return sum(1.0 if f["estado"] in ("listo", "error") else f["visto"] for f in self.trabajos) / len(self.trabajos)

    # ------- acceso directo con icono propio (version .pyw)
    def crear_acceso_directo(self):
        def trabajo():
            try:
                ico = archivo_icono()
                crear_accesos_directos(python_ventana(), f'"{os.path.abspath(__file__)}"', ico)
                self.q.put(("aviso", "Acceso directo creado en el Escritorio y en el menú Inicio", GREEN))
            except Exception as e:
                import traceback
                self._anotar(traceback.format_exc())
                self.q.put(("aviso", "No se pudo crear el acceso directo: " + mensaje_amigable(e), RED))
        self.aviso.mostrar("Creando acceso directo…", AMBER, segundos=3)
        threading.Thread(target=trabajo, daemon=True).start()

    # ------- logo
    def preparar_logo(self):
        """Carga el logo M-Convert (lo dibuja y guarda la primera vez)."""
        tam = int(round(P(52)))

        def trabajo():
            datos = {}
            try:
                carpeta = carpeta_datos()
                for n in (tam, 32, 64, 256):
                    f = carpeta / f"logo_v2_{n}.png"
                    if not f.exists():
                        f.write_bytes(logo_png(n))
                    datos[n] = f.read_bytes()
                if ES_WINDOWS and not CONGELADO:
                    archivo_icono()
            except Exception:
                import traceback
                self._anotar(traceback.format_exc())
                return
            self.root.after(0, lambda: self._aplicar_logo(datos, tam))
        threading.Thread(target=trabajo, daemon=True).start()

    def _aplicar_logo(self, datos, tam):
        import base64
        try:
            imgs = {n: tk.PhotoImage(data=base64.b64encode(b).decode()) for n, b in datos.items()}
        except tk.TclError:
            return
        self._logos = imgs
        self.logo_img = imgs.get(tam)
        try:
            self.root.iconphoto(True, imgs[256], imgs[64], imgs[32])
        except (tk.TclError, KeyError):
            pass
        if getattr(self, "encabezado", None) is not None:
            self.encabezado.dibujar()

    # ------- verificacion
    def abrir_verificacion(self):
        self.abrir_superpuesta(PantallaVerificacion)

    def abrir_superpuesta(self, clase):
        if self.verif is None:
            self.verif = clase(self)

    def cerrar_superpuesta(self):
        if self.verif is not None:
            self.verif.destroy()
            self.verif = None

    cerrar_verificacion = cerrar_superpuesta

    def correr(self):
        self.root.mainloop()


# =============================================================================
#  INICIO
# =============================================================================

def modo_terminal(args):
    if args[0] in ("-h", "--help", "/?"):
        print(__doc__)
        return 0
    if args[0] == "--probar":
        faltan = faltan_obligatorios()
        for nombre, pip_name, _, _ in faltan:
            print(f"Instalando {nombre}…")
            instalar_paquete(pip_name, lambda l: None)
        print(f"Python {sys.version.split()[0]} · LibreOffice: {'si' if LIBREOFFICE else 'no'} · "
              f"Calibre: {'si' if CALIBRE else 'no'}\n")
        bien = ejecutar_pruebas(lambda i: None, lambda i, ok, m: print(
            f"  [{'OK' if ok else 'FALLO'}]  {PRUEBAS[i][2]}" + ("" if ok else f"   ({m})")))
        print("\n>>> TODO FUNCIONA BIEN <<<" if bien == len(PRUEBAS) else "\n>>> Hubo fallos <<<")
        return 0 if bien == len(PRUEBAS) else 1
    if len(args) < 2:
        print(__doc__)
        return 1
    *entradas, destino = args
    errores = 0
    for e in entradas:
        try:
            ultimo = [-1]

            def prog(p, lim, ultimo=ultimo):
                v = int(p * 100)
                if v // 10 != ultimo[0] // 10:
                    ultimo[0] = v
                    print(f"\r  {Path(e).name}: {v}%", end="", flush=True)
            sal = convertir(e, destino, progreso=prog)
            print(f"\r  {Path(e).name}  →  {sal}")
        except Exception as ex:
            print(f"\r  ERROR con {Path(e).name}: {mensaje_amigable(ex)}")
            errores += 1
    return 1 if errores else 0


def main():
    try:  # cierra la imagen de carga del instalador, si la hay
        import pyi_splash
        pyi_splash.close()
    except Exception:
        pass
    args = sys.argv[1:]
    if args and args[0] == "--desinstalar":
        return desinstalar()
    if args and args[0] == "--instalador-mac":  # abierto por "Instalar Convertidor.app"
        return Instalador(modo="mac").correr()
    if args and not ES_INSTALADOR:
        sys.exit(modo_terminal(args))
    if ES_WINDOWS:
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass
        try:  # icono propio en la barra de tareas
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("convertidor.personal.1")
        except Exception:
            pass
    if ES_WINDOWS and not CONGELADO and not esta_instalado_aqui():
        return Instalador(modo="pyw").correr()
    if ES_MAC and not CONGELADO and not esta_instalado_aqui():
        return Instalador(modo="mac").correr()
    if ES_INSTALADOR:
        if args and args[0] == "--silencioso":  # instalacion sin ventana (para pruebas)
            print(instalar_app(recurso("app.zip"), True, lambda f, t: None))
            return
        return Instalador().correr()
    App().correr()


if __name__ == "__main__":
    main()
