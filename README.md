# Monitoring Analytics Dashboard

Dashboard operativo para importar Excel, consolidar periodos en SQLite y analizar productividad, calidad y desercion.

> **English summary:** Local analytics dashboard that imports Excel data, stores normalized records in SQLite and produces operational KPI views and Excel exports.

![Dashboard operativo](docs/screenshot.png)

## Que demuestra

- modelado y normalizacion de datos semiestructurados;
- almacenamiento historico en SQLite;
- filtros y comparativos entre periodos;
- KPIs, alertas, rankings y visualizaciones sin librerias externas;
- exportacion de un libro Excel con datos, analisis y dashboard.

## Ejecutar

Requisito recomendado: Python 3.12.

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python app.py
```

Abre `http://localhost:8000`.

Si la base esta vacia, la aplicacion carga automaticamente **32 registros sinteticos** distribuidos en cuatro trimestres. No necesitas archivos privados para explorar la demo.

## Formatos aceptados

- hojas trimestrales nombradas como `2026-1`, `2026-2`, etc.;
- tablas limpias con columnas equivalentes a analista, turno, estado, seguimientos e incidencias.

## Arquitectura

```text
Excel -> normalizacion -> SQLite -> API local -> dashboard web
                                      |
                                      +-> exportacion Excel
```

## Pruebas

```bash
python -m pytest
```

## Privacidad

La base SQLite, cargas y exportaciones se ignoran. Los nombres y metricas de la demo son ficticios.

## Tecnologias

Python, SQLite, `openpyxl`, HTML, CSS y JavaScript.

## Autor

[Jaime Leonardo Gonzalez Garcia](https://github.com/JLeonardoGG)

## Licencia

MIT
