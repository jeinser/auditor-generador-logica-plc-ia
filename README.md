# Asistente Generador y Auditor de Lógica PLC (TIA Portal / CADe_SIMU)

Sistema de apoyo a la ingeniería de automatización desarrollado en Python con **Google Gemini (`google-genai`)**, **Visión Artificial (`Pillow`)** y **OpenPyXL** para diseñar maniobras industriales y auditar diagramas eléctricos o lógica escalera (Ladder).

## Funcionalidades Principales
* **Generación de Ingeniería PLC:** Crea automáticamente la **Tabla de Variables (Tags `%I`, `%Q`, `%M`, `TON`)** y la descripción de segmentos Ladder en un libro de Excel de dos hojas.
* **Auditoría Visual de Diagramas:** Analiza capturas de **CADe_SIMU**, **TIA Portal** o planos eléctricos para verificar contactos NO/NC, enclavamientos entre contactores y seguridad positiva en paros de emergencia.
* **Seguridad de Credenciales:** Implementación mediante variables de entorno `.env` (`python-dotenv`).

## Cómo ejecutarlo
1. Instala las dependencias:
   ```bash
   pip install google-genai openpyxl pillow python-dotenv
   ```
2. Crea un archivo `.env` con tu clave `GEMINI_API_KEY`.
3. Ejecuta el auditor:
   ```bash
   python auditor_plc.py
   ```
