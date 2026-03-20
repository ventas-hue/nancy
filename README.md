# 📊 Consolidador de Reportes de Productividad

Aplicación web para consolidar reportes quincenales de productividad hospitalaria en un solo archivo Excel con dashboard profesional.

## Características

- Sube 2 archivos Excel (Quincena 1 y Quincena 2)
- Combina pacientes automáticamente por nombre
- Genera dashboard interactivo en pantalla
- Descarga Excel consolidado con:
  - **Hoja DASHBOARD**: KPIs, Top 15 pacientes, diagnósticos, unidades
  - **Hoja DATOS**: Tabla completa con sesiones Q1, Q2 y Total

## Instalación

```bash
pip install -r requirements.txt
```

## Uso

```bash
streamlit run app.py
```

## Tecnologías

- **Streamlit** - Interfaz web
- **openpyxl** - Procesamiento de archivos Excel
