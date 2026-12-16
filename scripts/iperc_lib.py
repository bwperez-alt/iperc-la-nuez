"""Lectura de la Matriz IPERC R-SSOMA-P1-F1 del Grupo La Nuez.

Lee cada hoja "IPERC - <razón social>", resuelve los códigos de peligro con la
"TABLA DE ID.P Y R." y recalcula los niveles con la misma fórmula del Excel:
    nivel = (IE + IP + IC + IF) × severidad
    ≤4 TRIVIAL · ≤8 TOLERABLE · ≤16 MODERADO · ≤24 IMPORTANTE · ≤36 INTOLERABLE
No inventa datos: si falta algo o una fórmula no es la estándar, lo anota en
`avisos`.
"""
from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass, field, asdict

import openpyxl

TABLA = "TABLA DE ID.P Y R."
JERARQUIA = ["Eliminación", "Sustitución", "Controles de ingeniería",
             "Señalización / controles administrativos", "EPP"]
COLS_EXIST = ["Q", "R", "S", "T", "U"]
COLS_IMPL = ["AD", "AE", "AF", "AG", "AH"]
VACIO = {"", "---", "-", "—", "NA", "N/A"}


def grado(n: int | None) -> str:
    if not n:
        return ""
    if n <= 4:
        return "TRIVIAL"
    if n <= 8:
        return "TOLERABLE"
    if n <= 16:
        return "MODERADO"
    if n <= 24:
        return "IMPORTANTE"
    if n <= 36:
        return "INTOLERABLE"
    return "FUERA DE ESCALA"


def _txt(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%d/%m/%Y")
    return str(v).strip()


def _num(v):
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    try:
        return int(float(str(v).strip()))
    except ValueError:
        return None


def _controles(ws, r, cols):
    out = []
    for nombre, col in zip(JERARQUIA, cols):
        t = _txt(ws[f"{col}{r}"].value)
        if t.strip(" -—") and t.upper() not in VACIO:
            out.append({"nivel": nombre, "texto": t})
    return out


@dataclass
class Fila:
    hoja: str
    fila: int
    fen: bool
    area: str
    puesto: str
    actividad: str
    tarea: str
    tipo_actividad: str
    gestante: str
    codigo: str
    tipo_riesgo: str
    peligro: str
    evento: str
    consecuencia: str
    controles_existentes: list
    ini: dict
    controles: list
    res: dict


@dataclass
class Hoja:
    hoja: str
    razon_social: str
    ruc: str
    codigo_doc: str
    version: str
    fecha: str
    trabajadores: int | None
    filas: list = field(default_factory=list)
    avisos: list = field(default_factory=list)


def _merged_lookup(ws):
    m = {}
    for rng in ws.merged_cells.ranges:
        tl = ws.cell(rng.min_row, rng.min_col).value
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                m[(r, c)] = tl
    return m


def leer_tabla(wb):
    ws = wb[TABLA]
    tabla = {}
    for r in range(3, ws.max_row + 1):
        cod = _txt(ws.cell(r, 1).value)
        if cod:
            if cod in tabla:
                tabla.setdefault("__dup__", []).append(cod)
            tabla[cod] = {"tipo": _txt(ws.cell(r, 2).value), "peligro": _txt(ws.cell(r, 3).value),
                          "evento": _txt(ws.cell(r, 4).value), "consecuencia": _txt(ws.cell(r, 5).value),
                          "fila_tabla": r}
    return tabla


FORM_STD = {
    "Z": "=SUM(V{r}:Y{r})", "AB": "=Z{r}*AA{r}", "AM": "=SUM(AI{r}:AL{r})", "AO": "=AM{r}*AN{r}",
}


def leer_hoja(wb, nombre, tabla) -> Hoja:
    ws = wb[nombre]
    mg = _merged_lookup(ws)

    def val(r, col):
        c = ws[f"{col}{r}"]
        v = c.value
        if v is None:
            v = mg.get((c.row, c.column))
        return v

    h = Hoja(
        hoja=nombre,
        razon_social=_txt(ws["D6"].value),
        ruc=_txt(ws["K6"].value),
        codigo_doc=_txt(ws["AM1"].value).replace("Código:", "").strip(),
        version=_txt(ws["AM2"].value).replace("Versión:", "").strip(),
        fecha=_txt(ws["AM3"].value).replace("Fecha:", "").strip(),
        trabajadores=_num(ws["AI6"].value),
    )
    fen_ini = fin = None
    for r in range(12, ws.max_row + 1):
        a = _txt(ws[f"A{r}"].value).upper()
        if fen_ini is None and a.startswith("FENÓMENO EL NIÑO"):
            fen_ini = r
        if a.startswith("EN EL CASO DE TRABAJADORAS"):
            fin = r
            break
    if fen_ini is None:
        h.avisos.append(f"{nombre}: no encontré el encabezado del bloque Fenómeno El Niño")
    if fin is None:
        fin = ws.max_row + 1
        h.avisos.append(f"{nombre}: no encontré la nota de gestantes que cierra la matriz")

    for r in range(12, fin):
        cod = _txt(ws[f"L{r}"].value)
        if not cod:
            continue
        t = tabla.get(cod)
        if t is None:
            h.avisos.append(f"{nombre} fila {r}: el código {cod} no está en la {TABLA}")
            t = {"tipo": "", "peligro": "", "evento": "", "consecuencia": "", "fila_tabla": 0}
        elif t["fila_tabla"] > 161:
            h.avisos.append(f"{nombre} fila {r}: {cod} está fuera del rango del BUSCARV ($A$3:$E$161)")
        # Si M–P no son fórmula (texto escrito a mano), se respeta el texto de la hoja
        campos = {}
        for col, k in zip("MNOP", ["tipo", "peligro", "evento", "consecuencia"]):
            raw = ws[f"{col}{r}"].value
            if isinstance(raw, str) and raw.startswith("="):
                campos[k] = t[k]
            else:
                campos[k] = _txt(raw) or t[k]
                if _txt(raw) and _txt(raw) != t[k]:
                    h.avisos.append(f"{nombre} fila {r}: {col} tiene texto fijo distinto de la tabla ({cod})")
        for col, f in FORM_STD.items():
            raw = ws[f"{col}{r}"].value
            if _txt(raw).replace(" ", "").upper() != f.format(r=r).upper():
                h.avisos.append(f"{nombre} fila {r}: la celda {col} no tiene la fórmula estándar ({_txt(raw)[:40]})")

        def eva(cols, sev_col):
            ie, ip, ic, if_ = (_num(ws[f"{c}{r}"].value) for c in cols)
            sev = _num(ws[f"{sev_col}{r}"].value)
            faltan = [n for n, v in zip(["IE", "IP", "IC", "IF", "IS"], [ie, ip, ic, if_, sev]) if v is None]
            if faltan:
                h.avisos.append(f"{nombre} fila {r} ({cod}): faltan índices {', '.join(faltan)}")
                return {"IE": ie, "IP": ip, "IC": ic, "IF": if_, "prob": None, "sev": sev, "nivel": None, "grado": ""}
            p = ie + ip + ic + if_
            n = p * sev
            return {"IE": ie, "IP": ip, "IC": ic, "IF": if_, "prob": p, "sev": sev, "nivel": n, "grado": grado(n)}

        ini = eva(["V", "W", "X", "Y"], "AA")
        res = eva(["AI", "AJ", "AK", "AL"], "AN")
        if ini["nivel"] and res["nivel"] and res["nivel"] > ini["nivel"]:
            h.avisos.append(f"{nombre} fila {r} ({cod}): el residual ({res['nivel']}) es mayor que el inicial ({ini['nivel']})")
        tipo = [n for n, c in [("Rutinario", "I"), ("No rutinario", "J"), ("Emergencia", "K")] if _txt(ws[f"{c}{r}"].value)]
        area = _txt(val(r, "A"))
        if not area:
            h.avisos.append(f"{nombre} fila {r} ({cod}): sin área")
        h.filas.append(Fila(
            hoja=nombre, fila=r, fen=bool(fen_ini and r > fen_ini), area=area,
            puesto=_txt(val(r, "B")), actividad=_txt(val(r, "C")), tarea=_txt(val(r, "D")),
            tipo_actividad=" / ".join(tipo), gestante=_txt(ws[f"H{r}"].value), codigo=cod,
            tipo_riesgo=campos["tipo"], peligro=campos["peligro"], evento=campos["evento"],
            consecuencia=campos["consecuencia"], controles_existentes=_controles(ws, r, COLS_EXIST),
            ini=ini, controles=_controles(ws, r, COLS_IMPL), res=res))
    return h


def leer_libro(path):
    wb = openpyxl.load_workbook(path)
    tabla = leer_tabla(wb)
    hojas = [leer_hoja(wb, n, tabla) for n in wb.sheetnames if n.startswith("IPERC - ")]
    avisos = [f"Código duplicado en la tabla: {c}" for c in tabla.pop("__dup__", [])]
    return wb, tabla, hojas, avisos


def validar_indice(wb, hojas):
    """Cruza los conteos de la hoja ÍNDICE con lo recalculado."""
    avisos = []
    if "ÍNDICE" not in wb.sheetnames:
        return ["No hay hoja ÍNDICE"]
    ws = wb["ÍNDICE"]
    por_hoja = {h.hoja: h for h in hojas}
    for r in range(7, ws.max_row + 1):
        hoja = _txt(ws.cell(r, 12).value)
        if hoja not in por_hoja:
            continue
        h = por_hoja[hoja]
        g = [f.ini["grado"] for f in h.filas]
        calc = {
            "Peligros": len(h.filas), "Intolerable": g.count("INTOLERABLE"),
            "Importante": g.count("IMPORTANTE"), "Moderado": g.count("MODERADO"),
            "Tolerable / Trivial": g.count("TOLERABLE") + g.count("TRIVIAL"),
            "Importante residual": sum(f.res["grado"] in ("IMPORTANTE", "INTOLERABLE") for f in h.filas),
        }
        idx = dict(zip(["Peligros", "Intolerable", "Importante", "Moderado", "Tolerable / Trivial", "Importante residual"],
                       [_num(ws.cell(r, c).value) for c in range(5, 11)]))
        for k in calc:
            if idx[k] is not None and idx[k] != calc[k]:
                avisos.append(f"ÍNDICE – {h.razon_social}: '{k}' dice {idx[k]} y la matriz da {calc[k]}")
        if _num(ws.cell(r, 3).value) != h.trabajadores:
            avisos.append(f"ÍNDICE – {h.razon_social}: trabajadores {ws.cell(r,3).value} vs hoja {h.trabajadores}")
    return avisos


def validar_amarre(wb, hojas):
    """Compara los niveles citados en las hojas AMARRE con los de la matriz."""
    avisos = []
    for h in hojas:
        nom = h.hoja.replace("IPERC - ", "AMARRE - ")
        if nom not in wb.sheetnames:
            continue
        ws = wb[nom]
        por_cod = {}
        for f in h.filas:
            if not f.fen:
                por_cod.setdefault(f.codigo, []).append(f)
        for r in range(5, ws.max_row + 1):
            cod = _txt(ws.cell(r, 5).value)
            if cod not in por_cod:
                continue
            for col, k in [(6, "ini"), (10, "res")]:
                m = re.match(r"([A-ZÁÉÍÓÚ]+)\s*\((\d+)\)", _txt(ws.cell(r, col).value))
                if not m:
                    continue
                niveles = {getattr(f, k)["nivel"] for f in por_cod[cod]}
                if int(m.group(2)) not in niveles:
                    avisos.append(f"{nom} fila {r} ({cod}): cita {m.group(0)} y la matriz da {sorted(niveles)}")
    return avisos


def a_dict(h: Hoja):
    d = asdict(h)
    return d
