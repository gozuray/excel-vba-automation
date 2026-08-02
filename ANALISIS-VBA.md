# Análisis: ¿dónde encaja VBA/Excel en mis repos?

Evaluación práctica de qué proyectos existentes en `~/Projects/` se beneficiarían
de una integración real con Excel/VBA (exportación, reporte o automatización).
Solo se incluyen los repos donde tendría sentido genuino, no forzado.

## job-tracker

Encaje natural e inmediato. El tracker ya persiste el pipeline de candidaturas
en `data.json`; un módulo VBA (o un export JSON→CSV consumido por el toolkit de
consolidación de este proyecto) permitiría generar un **Excel semanal del
pipeline**: candidaturas por estado, tiempo medio por etapa, fuentes con mejor
ratio de respuesta y lista de seguimientos pendientes con formato condicional.
Para un recruiter o hiring manager que vive en Excel, un `Pipeline_Report.pdf`
auto-generado es exactamente el tipo de artefacto que espera recibir. Además,
demuestra la narrativa "automatizo mi propia búsqueda de empleo".

## finance-dashboard

El dashboard (Next.js + Prisma/SQLite) ya expone una API de gastos e ingresos.
Aquí VBA encaja como **capa de reporte mensual para stakeholders no técnicos**:
un workbook que llama a la API (vía Power Query o `WinHttp`), consolida los
movimientos del mes, aplica el formato corporativo de `modReporting.bas` y
exporta un PDF de cierre mensual enviado por Outlook con `modEmailAutomation.bas`.
Es el caso de uso más parecido al reporting operativo que hago en Accenture:
mismo patrón (datos → limpieza → formato → PDF → email), distinto dominio.

## ai-job-hunter

Similar a job-tracker pero con volumen suficiente para justificar deduplicado y
limpieza: las ofertas scrapeadas/generadas por los agentes se consolidan en una
hoja maestra donde `modDataCleaning.bas` elimina duplicados por URL/título y
normaliza fechas de publicación. El resultado alimentaría un ranking manual en
Excel sobre el scoring automático de la IA — un buen ejemplo de "AI propone,
humano decide en Excel".

## ai-lead-enrichment / n8n-lead-enrichment

Los leads enriquecidos terminan casi siempre en manos de equipos de ventas que
trabajan en Excel/CSV. Una integración realista: exportar los leads enriquecidos
a CSV en una carpeta y dejar que `modConsolidation.bas` construya un maestro
incremental con columna `SourceFile` por lote. VBA actuaría como la última milla
de entrega del pipeline de enriquecimiento.

## ai-document-intake

El intake extrae datos estructurados de documentos; el destino típico en
entornos corporativos es una tabla Excel de control (facturas recibidas,
importes, estados de validación). `modDataCleaning.bas` cubriría la
normalización de fechas e importes extraídos por OCR, que es donde los datos de
intake suelen llegar más sucios.

## Repos donde NO encaja (y por qué)

- **rag-document-qa / PixelRAG**: la salida es conversacional (chat con citas);
  un export a Excel no añade valor sobre la propia UI.
- **SnackTrack**: app Android; su reporte natural es in-app o PPTX (ya tiene
  `generate_pptx.py`), no Excel.
- **portfolio / linkedin-to-chatgpt / natively / openclaw-pixel-agents /
  nvidia-broadcast-linux / onetake**: herramientas o front-ends sin un flujo de
  datos tabulares que reportar. Forzar VBA aquí sería ruido en el portfolio.

## Conclusión

El patrón común de los encajes válidos: **proyectos que producen datos tabulares
cuyo consumidor final trabaja en Excel**. job-tracker y finance-dashboard son
los dos casos más fuertes y los que mejor refuerzan la narrativa de
automatización de reporting operativo; este toolkit (`excel-vba-automation`) es
la pieza reutilizable que los conecta.
