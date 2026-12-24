"""Genera demo_pozo.xlsx con datos 100% ficticios."""
import datetime as dt, random
from openpyxl import Workbook
random.seed(1)
wb = Workbook(); s = wb.active; s.title = "Surveys"
s["F1"] = "SURVEYS DIRECCIONALES"
for i, t in enumerate(["Pozo: Demo-1", "Equipo: RIG Demo", "Tipo: S", "PERA 1", "Región Z"]):
    s.cell(3 + i, 6, t)
for c, t in enumerate(["Estación","PROFUND.","INC.","AZIM.","P.V.V.","N/S","E/O","Sec. V.","DIST CIR.","DIR CIR.","P.D.P.","CONTR.","GIRO"], 1):
    s.cell(9, c, t)
for i in range(8):
    md = 4280 + i * 30
    s.append([i+1, md, round(12+i*.4,2), round(131+i*.3,2), round(md-95-i*.8,2), -120-i*5, 150+i*6,
              round(190+i*6.4,2), 195+i*7, 128.5, round(random.uniform(.2,.9),2), .4, .3])
m = wb.create_sheet("MXM")
m["C2"] = "REPORTE METRO A METRO"
m["B4"], m["U4"], m["V4"] = "POZO:", "ETAPA", '10 5/8" X 12 1/4"'
m["B5"] = "EQUIPO:"; m["B9"], m["C9"] = "FECHA INICIO", dt.datetime(2026,1,21)
m["A11"], m["E11"], m["F11"] = "PROFUNDIDAD", "Fecha", "HORA"
for c, t in enumerate(["INICIA","TERMINA","ACUM.","DESLIZADO"], 1): m.cell(13, c, t)
t = dt.datetime(2026,1,21,20,0); acum = 0
for i in range(150):
    mins = random.randint(7,18)
    if i % 25 == 24: t += dt.timedelta(minutes=30)
    fin = t + dt.timedelta(minutes=mins); acum += mins
    m.append([4350+i, 4351+i, i+1, "ROTADO", dt.datetime.combine(t.date(), dt.time()), t.time(), fin.time(),
              mins, 0, f"{acum//60}:{acum%60:02d}", round(acum/60,3), round((i+1)/(acum/60),2),
              4, 6, 80, "-", 80, 7000, 8000, 500, 172, 4300, 2.02, 2.02])
    t = fin
for r in m.iter_rows(min_row=14):
    r[4].number_format = "dd-mmm"; r[5].number_format = r[6].number_format = "h:mm:ss"
wb.save("demo_pozo.xlsx")
