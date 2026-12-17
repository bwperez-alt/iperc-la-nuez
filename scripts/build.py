#!/usr/bin/env python3
"""Regenera el sitio del IPERC por sede desde el Excel R-SSOMA-P1-F1.

Uso:
    python scripts/build.py data/R-SSOMA-P1-F1_Matriz_IPERC_Grupo_La_Nuez.xlsx [--sedes norte,sur] [--sin-pdf]

Produce en docs/ (carpeta que publica GitHub Pages):
    index.html                       índice de sedes
    <sede>/index.html                página de la sede (la URL del QR)
    <sede>/IPERC_Sede_<Sede>.pdf     PDF de la sede (requiere playwright + Chrome)
    reporte_build.txt                avisos de validación
Las URL no dependen de la versión: el QR impreso sigue siendo válido.
Las páginas y los PDF NO muestran razón social ni RUC: cada sede ve una sola matriz
consolidada (si una tarea tiene evaluaciones distintas, se muestra la de mayor nivel).
"""
from __future__ import annotations

import argparse
import datetime as dt
import html
import json
import re
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import iperc_lib as L  # noqa: E402

RAIZ = Path(__file__).resolve().parent.parent
DOCS = RAIZ / "docs"
XLSX_PUBLICO = "R-SSOMA-P1-F1_Matriz_IPERC_Grupo_La_Nuez.xlsx"
CORTO = {
    "IPERC - Panif Industrial": "Panificación Industrial",
    "IPERC - Ind Panadera": "Industria Panadera",
    "IPERC - Panificadora": "Panificadora",
    "IPERC - Almendra Cafe 2": "Almendra Café 2",
    "IPERC - Panaderia La Nuez": "Panadería La Nuez",
    "IPERC - Inv Luvan": "Inversiones Luvan",
}


def separar_hallazgos(texto: str, sede: str, sedes: list[str]):
    """Devuelve (texto sin la línea de hallazgos, hallazgo de esta sede)."""
    lineas, propio = [], ""
    patron = re.compile(r";\s*(?=(?:%s):)" % "|".join(map(re.escape, sedes)))
    for ln in texto.split("\n"):
        if ln.strip().upper().startswith("HALLAZGO AUDITORÍA:"):
            cuerpo = ln.split(":", 1)[1].strip()
            for seg in patron.split(cuerpo):
                nom, _, desc = seg.partition(":")
                if nom.strip().lower() == sede.lower():
                    propio = desc.strip()
        else:
            lineas.append(ln)
    return "\n".join(lineas).strip(), propio


def fila_json(f: L.Fila, sede: str, sedes: list[str]):
    ce, hall = [], ""
    for c in f.controles_existentes:
        t, h = separar_hallazgos(c["texto"], sede, sedes)
        hall = hall or h
        if t.strip(" -—"):
            ce.append([c["nivel"], t])
    return {
        "f": f.fila, "fen": f.fen, "a": f.area, "p": f.puesto, "ac": f.actividad, "t": f.tarea,
        "ta": f.tipo_actividad, "ge": f.gestante, "c": f.codigo, "tr": f.tipo_riesgo, "pe": f.peligro,
        "ev": f.evento, "co": f.consecuencia, "ce": ce, "h": hall,
        "ii": [f.ini[k] for k in ("IE", "IP", "IC", "IF")], "si": f.ini["sev"], "ni": f.ini["nivel"], "gi": f.ini["grado"],
        "rr": [f.res[k] for k in ("IE", "IP", "IC", "IF")], "sr": f.res["sev"], "nr": f.res["nivel"], "gr": f.res["grado"],
        "ci": [[c["nivel"], c["texto"]] for c in f.controles],
    }


def excluida(area: str, prefijos: list[str]) -> bool:
    a = area.upper()
    for p in prefijos:
        p = p.upper()
        # también excluye su versión del bloque FEN, p. ej. "PRODUCCIÓN – HORNOS Y COCINA (FEN)"
        if a.startswith(p):
            return True
    return False


def _orden_area(filas):
    """Conserva el orden de las áreas tal como aparecen en el Excel."""
    orden = {}
    for f in filas:
        orden.setdefault((f["fen"], f["a"]), len(orden))
    return sorted(filas, key=lambda f: (f["fen"], orden[(f["fen"], f["a"])], f["_i"]))


def consolidar(listas):
    """Une las filas de las razones sociales de la sede SIN mostrar la razón social.
    Filas iguales = misma área, puesto, tarea y código de peligro. Si las evaluaciones
    difieren, se conserva la fila completa (índices, controles y residual) con mayor
    nivel inicial y, a igualdad, mayor residual: criterio conservador."""
    elegido, primero, n = {}, {}, 0
    for filas in listas:
        for f in filas:
            k = (f["fen"], f["a"], f["p"], f["t"], f["c"])
            f = dict(f, _i=n)
            n += 1
            primero.setdefault(k, f["_i"])
            act = elegido.get(k)
            if act is None or (f["ni"] or 0, f["nr"] or 0) > (act["ni"] or 0, act["nr"] or 0):
                if act is not None and not f["h"]:
                    f["h"] = act["h"]
                elegido[k] = f
            elif not act["h"] and f["h"]:
                act["h"] = f["h"]
    out = []
    for k, f in elegido.items():
        f = dict(f, _i=primero[k])
        out.append(f)
    out = _orden_area(out)
    for f in out:
        f.pop("_i", None)
        f.pop("f", None)   # la fila del Excel depende de la hoja (razón social)
    return out


def pagina_sede(tpl, sede, hojas_por_nombre, todas_sedes, generado):
    listas, hoja0 = [], None
    for r in sede["razones"]:
        h = hojas_por_nombre[r["hoja"]]
        hoja0 = hoja0 or h
        listas.append([fila_json(f, sede["nombre"], todas_sedes) for f in h.filas
                       if not excluida(f.area, sede.get("areas_excluidas", []))])
    filas = consolidar(listas)
    trab = sum(r["trabajadores"] for r in sede["razones"])
    pdf = f"IPERC_Sede_{sede['nombre'].replace(' ', '_')}.pdf"
    nota = ""
    if sede.get("areas_excluidas"):
        nota = " No aplican en esta sede: " + ", ".join(a.lower() for a in sede["areas_excluidas"]) + "."
    data = json.dumps({"sede": sede["nombre"], "trab": trab, "filas": filas}, ensure_ascii=False).replace("</", "<\\/")
    out = (tpl.replace("__SEDE__", html.escape(sede["nombre"]))
              .replace("__DIRECCION__", html.escape(sede["direccion"]))
              .replace("__CODIGO__", html.escape(hoja0.codigo_doc))
              .replace("__VERSION__", html.escape(hoja0.version))
              .replace("__FECHA__", html.escape(hoja0.fecha))
              .replace("__PDF__", pdf)
              .replace("__AREAS_NOTA__", html.escape(nota))
              .replace("__GENERADO__", generado)
              .replace("__DATA__", data))
    d = DOCS / sede["slug"]
    d.mkdir(parents=True, exist_ok=True)
    (d / "index.html").write_text(out, encoding="utf-8")
    return d / "index.html", d / pdf, len(filas)


def pagina_indice(cfg, hojas_por_nombre, generado):
    h0 = next(iter(hojas_por_nombre.values()))
    items = []
    for s in cfg["sedes"]:
        trab = sum(r["trabajadores"] for r in s["razones"])
        items.append(f'<a class="s" href="{s["slug"]}/"><b>{html.escape(s["nombre"])}</b>'
                     f'<span>{html.escape(s["direccion"])}</span><small>{trab} trabajadores</small></a>')
    tpl = (RAIZ / "templates" / "indice.html").read_text(encoding="utf-8")
    out = (tpl.replace("__ITEMS__", "\n".join(items)).replace("__VERSION__", h0.version)
              .replace("__FECHA__", h0.fecha).replace("__CODIGO__", h0.codigo_doc)
              .replace("__GENERADO__", generado))
    (DOCS / "index.html").write_text(out, encoding="utf-8")


def imprimir_pdfs(pares):
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        print("playwright no está instalado: se omiten los PDF")
        return
    with sync_playwright() as p:
        try:
            br = p.chromium.launch()
        except Exception:
            br = p.chromium.launch(channel="chrome")
        pg = br.new_page()
        for html_path, pdf_path in pares:
            pg.goto(html_path.resolve().as_uri() + "?print=1")
            pg.emulate_media(media="print")
            pg.pdf(path=str(pdf_path), format="A4", landscape=True, print_background=True,
                   display_header_footer=True, header_template="<span></span>",
                   footer_template='<div style="font-size:8px;width:100%;text-align:center;color:#666">'
                                   'Copia no controlada al imprimir · Página <span class="pageNumber"></span> de <span class="totalPages"></span></div>',
                   margin={"top": "10mm", "bottom": "12mm", "left": "8mm", "right": "8mm"})
            print("PDF", pdf_path.relative_to(RAIZ))
        br.close()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("excel")
    ap.add_argument("--sedes", help="slugs separados por coma (por defecto, todas)")
    ap.add_argument("--sin-pdf", action="store_true")
    a = ap.parse_args()

    cfg = json.loads((RAIZ / "config" / "sedes.json").read_text(encoding="utf-8"))
    wb, _tabla, hojas, avisos = L.leer_libro(a.excel)
    for h in hojas:
        avisos += h.avisos
    avisos += L.validar_indice(wb, hojas) + L.validar_amarre(wb, hojas)
    por_nombre = {h.hoja: h for h in hojas}
    versiones = {(h.version, h.fecha) for h in hojas}
    if len(versiones) > 1:
        avisos.append(f"Las hojas tienen versiones o fechas distintas: {sorted(versiones)}")
    for s in cfg["sedes"]:
        for r in s["razones"]:
            if r["hoja"] not in por_nombre:
                sys.exit(f"ERROR: la sede {s['nombre']} usa la hoja '{r['hoja']}', que no está en el Excel")
    # Trabajadores por RUC: suma de sedes = N.° de trabajadores de la hoja
    for h in hojas:
        suma = sum(r["trabajadores"] for s in cfg["sedes"] for r in s["razones"] if r["hoja"] == h.hoja)
        if h.trabajadores is not None and suma != h.trabajadores:
            avisos.append(f"{h.razon_social}: la hoja dice {h.trabajadores} trabajadores y las sedes suman {suma}")

    elegidas = set(a.sedes.split(",")) if a.sedes else None
    generado = dt.datetime.now().strftime("%d/%m/%Y %H:%M")
    tpl = (RAIZ / "templates" / "sede.html").read_text(encoding="utf-8")
    todas = [s["nombre"] for s in cfg["sedes"]]
    (DOCS / "assets").mkdir(parents=True, exist_ok=True)
    shutil.copyfile(RAIZ / "assets" / "logo-la-nuez.png", DOCS / "assets" / "logo-la-nuez.png")
    # El Excel original (con razones sociales y RUC) NO se publica en el sitio
    shutil.rmtree(DOCS / "descargas", ignore_errors=True)
    (DOCS / ".nojekyll").write_text("")

    pares = []
    for s in cfg["sedes"]:
        if elegidas and s["slug"] not in elegidas:
            continue
        html_p, pdf_p, n = pagina_sede(tpl, s, por_nombre, todas, generado)
        print(f"Sede {s['nombre']}: {n} filas → {html_p.relative_to(RAIZ)}")
        pares.append((html_p, pdf_p))
    pagina_indice(cfg, por_nombre, generado)
    if not a.sin_pdf:
        imprimir_pdfs(pares)

    rep = DOCS / "reporte_build.txt"
    rep.write_text(f"Build {generado}\nExcel: {Path(a.excel).name}\nAvisos: {len(avisos)}\n" + "\n".join(avisos), encoding="utf-8")
    print(f"Avisos de validación: {len(avisos)}")
    for x in avisos:
        print("  -", x)


if __name__ == "__main__":
    main()
