# 🛢️ Automatización del reporte diario de campo

> Prototipo que transforma un archivo Excel de campo en un reporte diario en PDF mediante un solo comando. Desarrollado con fines didácticos, probado con **datos ficticios** y corroborado con **datos reales**.

## 📌 Contexto y problema
Preparar manualmente un reporte diario implica localizar datos en varias pestañas, calcular indicadores y transcribirlos. Es una tarea repetitiva y propensa a errores. La actualización es constante, al menos dos reportes por día. Se requiere una vista rápida y simple para entender el contexto y avance operativo.

## 💡 Por qué automatizar
- **Consistencia:** aplica las mismas reglas en cada ejecución.
- **Menos errores de captura:** elimina la transcripción manual de datos al reporte.
- **Trazabilidad:** la lógica de cálculo queda documentada en el código.
- **Enfoque en el análisis:** libera tiempo para interpretar resultados y tomar decisiones.

## ⚙️ Flujo de la solución
`Excel (Surveys + MXM)` → `Lectura y validación` → `Cálculo de indicadores` → `Reporte PDF`

## 📊 Contenido del reporte
| Sección | Información |
|---|---|
| Datos del pozo | Identificación, etapa y fechas |
| Avance | Metros perforados, ROP y profundidad actual |
| Últimos 3 metros | Intervalo y minutos |
| Desviaciones | 3 estaciones más recientes en profundidad |
| Operación | PSB, GPM, EPM, RPM, torque y presión |

## 🧰 Herramientas
Claude (IA) · Python · openpyxl · reportlab · Google Colab 

## ▶️ Ejecución
```bash
!pip install openpyxl reportlab
!python reporte_diario.py //content/reporte_pozo.xlsx --fecha 2023-01-27 --corte 15:00
```

![Ejemplo del reporte](reporte.png)

## 👤 Mi participación
**El código se desarrolló con apoyo de Claude.**

- 1. Estructuré y definí los requisitos.
- 2. Ejecuté la solución en Colab.
- 3. Revisé fórmulas y resultados consistentes.
- 4. Solicité mejoras de formato y distribución.
- 5. Aprobé.
  
## ⚠️ Alcance y limitaciones
- El reporte se ejecuta en 5 segundos.
- Requiere la misma estructura de pestañas y columnas.
- Las validaciones son básicas y no sustituyen la revisión técnica.
  
## 🚀 Próximos pasos
- [ ] Crear una interfaz sencilla para cargar el archivo.
