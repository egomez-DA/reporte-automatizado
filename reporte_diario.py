"""Uso: python reporte_diario.py archivo.xlsx [--fecha 2026-01-22] [--corte 16:00]"""
import argparse, datetime as dt, re
from xml.sax.saxutils import escape
from openpyxl import load_workbook
from reportlab.lib import colors
from reportlab.graphics.shapes import Drawing, PolyLine, Circle, Rect, String
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table

p = argparse.ArgumentParser()
p.add_argument("archivo"); p.add_argument("--fecha"); p.add_argument("--corte", default="16:00")
a = p.parse_args()
wb = load_workbook(a.archivo, data_only=True)
sur, mxm = wb["Surveys"], wb["MXM"]

def buscar(hoja, patron):
    for fila in hoja.iter_rows(max_row=12):
        for c in fila:
            x = re.match(patron, str(c.value or "").strip(), re.I)
            if x: return c, x
    return None, None

def texto(etiqueta):  # "Pozo: Well 1" en una sola celda
    _, x = buscar(sur, etiqueta + r"\s*:?\s*(.+)")
    return x.group(1) if x else "N/D"

def a_la_derecha(etiqueta):
    c, _ = buscar(mxm, etiqueta)
    if c:
        for col in range(c.column + 1, c.column + 5):
            v = mxm.cell(c.row, col).value
            if v not in (None, ""): return v

def hora(v):
    if isinstance(v, dt.datetime): return v.time()
    if isinstance(v, dt.time): return v
    if isinstance(v, (int, float)): return (dt.datetime.min + dt.timedelta(days=v % 1)).time()
    return dt.datetime.strptime(str(v).strip(), "%H:%M:%S").time()

regs, avisos = [], []
for n, r in enumerate(mxm.iter_rows(values_only=True), 1):
    if len(r) < 24 or not isinstance(r[0], (int, float)) or not isinstance(r[1], (int, float)): continue
    if not isinstance(r[4], dt.datetime):
        avisos.append(f"Fila {n}: fecha no reconocida, omitida"); continue
    ini = dt.datetime.combine(r[4].date(), hora(r[5]))
    fin = dt.datetime.combine(r[4].date(), hora(r[6]))
    if fin < ini: fin += dt.timedelta(days=1)  # cruce de medianoche
    mins = (r[7] or 0) + (r[8] or 0)
    if abs((fin - ini).total_seconds() / 60 - mins) > 1: avisos.append(f"Fila {n}: minutos no coinciden con las horas")
    if regs and r[0] != regs[-1]["r"][1]: avisos.append(f"Fila {n}: salto o traslape de profundidad")
    regs.append(dict(r=r, fin=fin, min=mins))
if not regs: raise SystemExit("No se encontraron registros en MXM")

dia = dt.date.fromisoformat(a.fecha) if a.fecha else max(x["fin"] for x in regs).date()
corte = dt.datetime.combine(dia, dt.time.fromisoformat(a.corte))
hasta = [x for x in regs if x["fin"] <= corte]
periodo = [x for x in hasta if x["fin"] > corte - dt.timedelta(days=1)]
if not periodo: raise SystemExit("No hay metros en el periodo elegido")

def metros(l): return sum(x["r"][1] - x["r"][0] for x in l)
def rop(l):
    h = sum(x["min"] for x in l) / 60
    return metros(l) / h if h else 0

ult = hasta[-1]; u = ult["r"]
inicio = a_la_derecha("FECHA INICIO")
def f(v): return v.strftime("%d/%m/%Y") if hasattr(v, "strftime") else (v or "N/D")

est = getSampleStyleSheet(); doc = []
def grafica(titulo, pts, ejex, ejey, invertir=False, igual=False):
    """pts = [(x, y)]; el punto rojo es la última estación."""
    d = Drawing(160, 170)
    xs, ys = zip(*pts)
    x0, x1, y0, y1 = min(xs), max(xs), min(ys), max(ys)
    rx, ry = (x1 - x0) or 1, (y1 - y0) or 1
    if igual:  # misma escala en ambos ejes (vista de planta)
        rx = ry = max(rx, ry)
        x0, x1 = (x0 + x1 - rx) / 2, (x0 + x1 + rx) / 2
        y0, y1 = (y0 + y1 - ry) / 2, (y0 + y1 + ry) / 2
    def pos(x, y):
        fy = (y - y0) / ry
        return 38 + 110 * (x - x0) / rx, 35 + 110 * (1 - fy if invertir else fy)
    d.add(Rect(33, 30, 120, 120, fillColor=None, strokeColor=colors.grey))
    d.add(PolyLine([c for q in pts for c in pos(*q)], strokeColor=colors.HexColor("#1f4e79"), strokeWidth=1.5))
    d.add(Circle(*pos(*pts[-1]), 2.5, fillColor=colors.red, strokeColor=None))
    def rotulo(x, y, t, ancla="middle", tam=6):
        d.add(String(x, y, t, fontSize=tam, textAnchor=ancla))
    rotulo(93, 158, titulo, tam=8)
    rotulo(33, 21, f"{x0:.0f}"); rotulo(153, 21, f"{x1:.0f}"); rotulo(93, 10, ejex)
    abajo, arriba = (y1, y0) if invertir else (y0, y1)
    rotulo(31, 32, f"{abajo:.0f}", "end"); rotulo(31, 144, f"{arriba:.0f}", "end")
    rotulo(33, 2, "Vertical: " + ejey, "start")
    return d

def seccion(titulo, datos):
    t = Table(datos, hAlign="LEFT", colWidths=[520 / len(datos[0])] * len(datos[0]))
    t.setStyle([("GRID", (0,0), (-1,-1), .5, colors.grey), ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#dbe5f1")),
                ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold")])
    doc.extend([Paragraph(titulo, est["Heading3"]), t])

doc.append(Paragraph("Reporte diario direccional", est["Title"]))
doc.append(Paragraph(f"Corte: {corte:%d/%m/%Y %H:%M}", est["Normal"]))
def lineas(titulo, textos):
    doc.append(Paragraph(titulo, est["Heading3"]))
    doc.extend(Paragraph(escape(t), est["Normal"]) for t in textos)

traza = sorted((r for r in sur.iter_rows(values_only=True) if len(r) >= 8
    and all(isinstance(r[k], (int, float)) for k in (1, 4, 5, 6, 7)) and r[1] <= ult["r"][1]), key=lambda r: r[1])
inicio_doc = len(doc)
lineas("Datos del pozo", [f"{k}: {v}" for k, v in [("Pozo", texto("Pozo")), ("Equipo", texto("Equipo")),
    ("Tipo", texto("Tipo")), ("PERA", texto("PERA")), ("Región", texto("Región")),
    ("Etapa", a_la_derecha("ETAPA") or "N/D"), ("Fecha inicio", f(inicio)),
    ("Primer / último registro", f"{f(regs[0]['fin'])} - {f(ult['fin'])}")]])
texto_pozo = doc[inicio_doc:]
del doc[inicio_doc:]
if traza:
    planta = grafica("Vista de planta", [(r[6], r[5]) for r in traza], "E(+) / O(-), m", "N(+) / S(-) m", igual=True)
    lateral = grafica("Vista lateral", [(r[7], r[4]) for r in traza], "Sec. V. (m)", "P.V.V. (m)", invertir=True)
    t = Table([[texto_pozo, planta, lateral]], colWidths=[200, 160, 160], hAlign="LEFT")
    t.setStyle([("VALIGN", (0,0), (-1,-1), "TOP"), ("LEFTPADDING", (0,0), (-1,-1), 0), ("RIGHTPADDING", (0,0), (-1,-1), 0)])
    doc.append(t)
else:
    doc.extend(texto_pozo)
seccion("Avance", [["Indicador", "Periodo", "Acumulado"],
    ["Metros perforados", f"{metros(periodo):g}", f"{metros(hasta):g}"],
    ["ROP general (m/h)", f"{rop(periodo):.2f}", f"{rop(hasta):.2f}"],
    ["Profundidad actual (m)", "", f"{u[1]:g}"]])
lineas("Últimos 3 metros", [f"{x['r'][0]:g} - {x['r'][1]:g} m: {x['min']:g} minutos" for x in hasta[-3:]])
filas = [r for r in sur.iter_rows(values_only=True) if len(r) >= 11 and isinstance(r[1], (int, float)) and r[1] <= u[1]]
filas = sorted(filas, key=lambda r: r[1])[-3:]
seccion("Últimas 3 desviaciones", [["MD (m)", "INC (°)", "AZI (°)", "TVD (m)", "VS (m)", "DLS (°/30m)"]] +
    [[f"{r[i]:.2f}" for i in (1, 2, 3, 4, 7, 10)] for r in filas])
seccion("Condiciones de operación (último metro)", [["PSB (Ton)", "GPM", "EPM", "RPM", "Torque (amp)", "PSI (BBA)"],
    [f"{u[12]} - {u[13]}", u[19], f"{u[20]:.0f}", u[16], f"{u[17]} - {u[18]}", u[21]]])
if avisos:
    doc.append(Paragraph(f"Avisos de validación: {len(avisos)} (ver consola)", est["Heading3"]))
    print("\n".join(avisos))
salida = f"reporte_{dia}.pdf"
SimpleDocTemplate(salida, pagesize=letter).build(doc)
print("Generado:", salida)
