#!/usr/bin/env python3
"""Genera los QR (PNG y SVG, corrección H, logo al centro) y los carteles A5 por sede,
y escanea cada QR para comprobar que abre la URL esperada.

Uso:  python scripts/qr.py --version 02 --fecha 16/12/2026
Los QR codifican la URL fija de cada sede (config/sedes.json → base_url + slug/),
así que NO hace falta volver a generarlos cuando cambie el IPERC; solo si cambia
la URL. Los carteles muestran versión y fecha: reimprímalos con cada versión nueva
si quiere que coincidan (el QR sigue siendo el mismo).
"""
from __future__ import annotations

import argparse
import base64
import io
import json
from pathlib import Path

import cv2
import numpy as np
import segno
from PIL import Image, ImageDraw, ImageFont
from reportlab.lib.pagesizes import A5
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

RAIZ = Path(__file__).resolve().parent.parent
SALIDA = RAIZ / "qr"
LOGO = RAIZ / "assets" / "logo-la-nuez.png"
MARRON = (74, 36, 24)
F_REG = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
F_BOLD = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
LOGO_FRAC = 0.22   # lado del logo / lado del QR (≈5 % del área; el nivel H tolera ~30 %)


def logo_circular(lado: int) -> Image.Image:
    lg = Image.open(LOGO).convert("RGBA")
    lienzo = Image.new("RGBA", (lado, lado), (0, 0, 0, 0))
    m = Image.new("L", (lado, lado), 0)
    ImageDraw.Draw(m).ellipse((0, 0, lado - 1, lado - 1), fill=255)
    fondo = Image.new("RGBA", (lado, lado), (255, 255, 255, 255))
    lienzo.paste(fondo, (0, 0), m)
    interior = int(lado * 0.92)
    k = interior / max(lg.width, lg.height)
    lg = lg.resize((max(1, round(lg.width * k)), max(1, round(lg.height * k))), Image.LANCZOS)
    lienzo.alpha_composite(lg, ((lado - lg.width) // 2, (lado - lg.height) // 2))
    return lienzo


def qr_png(url: str, texto: str, ruta: Path, escala=20):
    q = segno.make(url, error="h", boost_error=False)
    buf = io.BytesIO()
    q.save(buf, kind="png", scale=escala, border=4, dark="#000000", light="#ffffff")
    img = Image.open(io.BytesIO(buf.getvalue())).convert("RGBA")
    W = img.width
    lado = int((W - 8 * escala) * LOGO_FRAC)
    img.alpha_composite(logo_circular(lado), ((W - lado) // 2, (W - lado) // 2))
    # texto inferior
    fz = max(20, W // 22)
    fuente = ImageFont.truetype(F_BOLD, fz)
    lineas = partir(texto, fuente, W - 6 * escala)
    alto_txt = len(lineas) * int(fz * 1.3) + escala * 2
    final = Image.new("RGBA", (W, W + alto_txt), "white")
    final.paste(img, (0, 0))
    d = ImageDraw.Draw(final)
    y = W - escala
    for ln in lineas:
        w = d.textlength(ln, font=fuente)
        d.text(((W - w) / 2, y), ln, font=fuente, fill=MARRON)
        y += int(fz * 1.3)
    final.convert("RGB").save(ruta, dpi=(600, 600))
    return q


def partir(texto, fuente, ancho):
    palabras, lineas, cur = texto.split(), [], ""
    for p in palabras:
        t = (cur + " " + p).strip()
        if fuente.getlength(t) <= ancho:
            cur = t
        else:
            lineas.append(cur)
            cur = p
    lineas.append(cur)
    return lineas


def qr_svg(q, texto: str, ruta: Path):
    escala = 10
    buf = io.BytesIO()
    q.save(buf, kind="svg", scale=escala, border=4, xmldecl=False, svgns=True, nl=False)
    svg = buf.getvalue().decode()
    n = q.symbol_size(scale=escala, border=4)[0]
    lado = int((n - 8 * escala) * LOGO_FRAC)
    b = io.BytesIO()
    logo_circular(400).save(b, "PNG")
    b64 = base64.b64encode(b.getvalue()).decode()
    x = (n - lado) / 2
    alto = n + 60
    extra = (f'<image x="{x}" y="{x}" width="{lado}" height="{lado}" href="data:image/png;base64,{b64}"/>'
             f'<text x="{n/2}" y="{n + 22}" text-anchor="middle" font-family="DejaVu Sans, Arial, sans-serif" '
             f'font-weight="700" font-size="{max(14, n//26)}" fill="#4a2418">{texto}</text>')
    svg = svg.replace(f'height="{n}"', f'height="{alto}"', 1).replace(f'viewBox="0 0 {n} {n}"', f'viewBox="0 0 {n} {alto}"', 1)
    svg = svg.replace("</svg>", f'<rect y="{n}" width="{n}" height="60" fill="#fff"/>{extra}</svg>')
    # fondo blanco de todo el QR
    svg = svg.replace("<path", f'<rect width="{n}" height="{n}" fill="#fff"/><path', 1)
    ruta.write_text(svg, encoding="utf-8")


def leer_qr(png: Path) -> str:
    img = cv2.imread(str(png))
    det = cv2.QRCodeDetector()
    for f in (1.0, 0.5, 0.25):
        im = cv2.resize(img, None, fx=f, fy=f, interpolation=cv2.INTER_AREA) if f != 1 else img
        txt, _, _ = det.detectAndDecode(im)
        if txt:
            return txt
    return ""


def cartel(sede, url, png_qr: Path, ruta: Path, version, fecha, codigo):
    pdfmetrics.registerFont(TTFont("DV", F_REG))
    pdfmetrics.registerFont(TTFont("DVB", F_BOLD))
    W, H = A5
    c = canvas.Canvas(str(ruta), pagesize=A5)
    c.setTitle(f"Cartel QR IPERC – Sede {sede['nombre']}")
    c.setAuthor("GreenPulse SAC")
    # banda superior
    c.setFillColorRGB(*[v / 255 for v in MARRON])
    c.rect(0, H - 34 * mm, W, 34 * mm, fill=1, stroke=0)
    c.drawImage(ImageReader(logo_circular(400)), 10 * mm, H - 29 * mm, 24 * mm, 24 * mm, mask="auto")
    c.setFillColorRGB(1, 1, 1)
    c.setFont("DV", 9)
    c.drawString(38 * mm, H - 13 * mm, "GRUPO LA NUEZ · SEGURIDAD Y SALUD EN EL TRABAJO")
    c.setFont("DVB", 20)
    c.drawString(38 * mm, H - 22 * mm, "IPERC – Sede " + sede["nombre"])
    c.setFont("DV", 8.5)
    c.drawString(38 * mm, H - 28 * mm, sede["direccion"][:70])
    # instrucción
    c.setFillColorRGB(*[v / 255 for v in MARRON])
    c.setFont("DVB", 15)
    c.drawCentredString(W / 2, H - 46 * mm, "Apunta la cámara de tu celular")
    c.setFont("DV", 9.5)
    c.setFillColorRGB(0.25, 0.22, 0.2)
    c.drawCentredString(W / 2, H - 52 * mm, "Peligros, riesgos y controles de esta sede · sin iniciar sesión")
    # QR (PNG con texto inferior incluido)
    im = Image.open(png_qr)
    lado = 100 * mm
    alto = lado * im.height / im.width
    c.drawImage(ImageReader(im), (W - lado) / 2, H - 57 * mm - alto, lado, alto)
    y = H - 57 * mm - alto - 7 * mm
    c.setFont("DV", 8)
    c.setFillColorRGB(0.35, 0.32, 0.3)
    c.drawCentredString(W / 2, y, url)
    # pie
    c.setStrokeColorRGB(*[v / 255 for v in MARRON])
    c.setLineWidth(0.8)
    c.line(10 * mm, 22 * mm, W - 10 * mm, 22 * mm)
    c.setFillColorRGB(*[v / 255 for v in MARRON])
    c.setFont("DVB", 10)
    c.drawCentredString(W / 2, 16 * mm, f"{codigo} · Versión {version} · {fecha}")
    c.setFont("DV", 7.5)
    c.setFillColorRGB(0.3, 0.28, 0.26)
    c.drawCentredString(W / 2, 11.5 * mm, "Documento controlado: la página siempre muestra la versión vigente del IPERC.")
    c.drawCentredString(W / 2, 7.5 * mm, "Colocar junto al mapa de riesgos. Consultas: Comité / Supervisor de SST.")
    c.showPage()
    c.save()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--version", required=True)
    ap.add_argument("--fecha", required=True)
    ap.add_argument("--codigo", default="R-SSOMA-P1-F1")
    a = ap.parse_args()
    cfg = json.loads((RAIZ / "config" / "sedes.json").read_text(encoding="utf-8"))
    SALIDA.mkdir(exist_ok=True)
    errores = 0
    for s in cfg["sedes"]:
        url = cfg["base_url"] + s["slug"] + "/"
        texto = f"Escanea para ver el IPERC – Sede {s['nombre']}"
        base = SALIDA / f"QR_IPERC_{s['slug']}"
        q = qr_png(url, texto, base.with_suffix(".png"))
        qr_svg(q, texto, base.with_suffix(".svg"))
        cartel(s, url, base.with_suffix(".png"), SALIDA / f"Cartel_A5_IPERC_{s['slug']}.pdf", a.version, a.fecha, a.codigo)
        leido = leer_qr(base.with_suffix(".png"))
        ok = leido == url
        errores += not ok
        print(f"{'OK ' if ok else 'ERR'} {s['nombre']:<12} v{q.version} {q.error}  → {leido}")
    if errores:
        raise SystemExit(f"{errores} QR no se leyeron correctamente")


if __name__ == "__main__":
    main()
