import json
import os
import shutil
from datetime import datetime
from dotenv import load_dotenv
from google import genai
from google.genai import types
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from PIL import Image, ImageOps

# Cargar API Key segura desde .env
load_dotenv()
client = genai.Client(api_key=os.environ.get("GEMINI_API_KEY"))

# Esquema estricto para generar Tabla de Variables PLC y Auditoría Técnica
esquema_plc = types.GenerateContentConfig(
    response_mime_type="application/json",
    response_schema={
        "type": "OBJECT",
        "properties": {
            "Nombre_Proceso": {"type": "STRING"},
            "Plataforma_Objetivo": {"type": "STRING"},
            "Tabla_Variables": {
                "type": "ARRAY",
                "items": {
                    "type": "OBJECT",
                    "properties": {
                        "Simbolo": {"type": "STRING"},
                        "Direccion_PLC": {"type": "STRING"},
                        "Tipo_Dato": {"type": "STRING"},
                        "Tipo_Contacto_o_Accion": {"type": "STRING"},
                        "Comentario_Tecnico": {"type": "STRING"}
                    },
                    "required": ["Simbolo", "Direccion_PLC", "Tipo_Dato", "Tipo_Contacto_o_Accion", "Comentario_Tecnico"]
                }
            },
            "Logica_Paso_a_Paso": {"type": "STRING"},
            "Auditoria_Seguridad_y_Enclavamientos": {"type": "STRING"}
        },
        "required": ["Nombre_Proceso", "Plataforma_Objetivo", "Tabla_Variables", "Logica_Paso_a_Paso", "Auditoria_Seguridad_y_Enclavamientos"]
    }
)

def exportar_proyecto_plc_excel(datos):
    libro = openpyxl.Workbook()
    
    # --- HOJA 1: TABLA DE VARIABLES (TAGS PLC) ---
    hoja_vars = libro.active
    hoja_vars.title = "Tabla de Variables PLC"

    azul_siemens = PatternFill(start_color="005F87", end_color="005F87", fill_type="solid")
    gris_claro = PatternFill(start_color="F2F4F8", end_color="F2F4F8", fill_type="solid")
    alerta_seguridad = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fuente_titulo = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    fuente_encabezado = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fuente_negrita = Font(name="Calibri", size=11, bold=True)
    borde = Border(
        left=Side(style="thin", color="BFBFBF"),
        right=Side(style="thin", color="BFBFBF"),
        top=Side(style="thin", color="BFBFBF"),
        bottom=Side(style="thin", color="BFBFBF")
    )

    anchos = {"A": 24, "B": 18, "C": 15, "D": 24, "E": 52}
    for col, ancho in anchos.items():
        hoja_vars.column_dimensions[col].width = ancho

    hoja_vars.merge_cells("A1:E1")
    hoja_vars["A1"] = f"INGENIERÍA PLC ({datos['Plataforma_Objetivo'].upper()}): {datos['Nombre_Proceso'].upper()}"
    hoja_vars["A1"].font = fuente_titulo
    hoja_vars["A1"].fill = azul_siemens
    hoja_vars["A1"].alignment = Alignment(horizontal="center", vertical="center")
    hoja_vars.row_dimensions[1].height = 32

    hoja_vars["A2"] = "Fecha de Diseño:"
    hoja_vars["A2"].font = fuente_negrita
    hoja_vars["B2"] = datetime.now().strftime("%d/%m/%Y %H:%M")

    hoja_vars.append([])
    encabezados = ["Símbolo / Tag", "Dirección (I/Q/M/T)", "Tipo de Dato", "Configuración (NO/NC)", "Función en el Proceso"]
    hoja_vars.append(encabezados)
    hoja_vars.row_dimensions[4].height = 26

    for celda in hoja_vars[4]:
        celda.font = fuente_encabezado
        celda.fill = azul_siemens
        celda.alignment = Alignment(horizontal="center", vertical="center")
        celda.border = borde

    for idx, var in enumerate(datos["Tabla_Variables"], start=5):
        hoja_vars.append([
            var["Simbolo"],
            var["Direccion_PLC"],
            var["Tipo_Dato"],
            var["Tipo_Contacto_o_Accion"],
            var["Comentario_Tecnico"]
        ])
        hoja_vars.row_dimensions[idx].height = 24
        for col_idx, celda in enumerate(hoja_vars[idx], start=1):
            celda.border = borde
            if col_idx in (2, 3, 4):
                celda.alignment = Alignment(horizontal="center", vertical="center")
            else:
                celda.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # --- HOJA 2: LÓGICA ESCALERA Y AUDITORÍA DE SEGURIDAD ---
    hoja_logica = libro.create_sheet(title="Logica y Auditoria")
    hoja_logica.column_dimensions["A"].width = 25
    hoja_logica.column_dimensions["B"].width = 85

    hoja_logica.merge_cells("A1:B1")
    hoja_logica["A1"] = "DESCRIPCIÓN DE LÓGICA ESCALERA (LADDER) Y AUDITORÍA DE SEGURIDAD"
    hoja_logica["A1"].font = fuente_titulo
    hoja_logica["A1"].fill = azul_siemens
    hoja_logica["A1"].alignment = Alignment(horizontal="center", vertical="center")
    hoja_logica.row_dimensions[1].height = 32

    hoja_logica["A3"] = "Secuencia Ladder:"
    hoja_logica["A3"].font = fuente_negrita
    hoja_logica["B3"] = datos["Logica_Paso_a_Paso"]
    hoja_logica["B3"].alignment = Alignment(wrap_text=True, vertical="top")
    hoja_logica["B3"].fill = gris_claro
    hoja_logica.row_dimensions[3].height = 180

    hoja_logica["A5"] = "Auditoría y Seguridad:"
    hoja_logica["A5"].font = fuente_negrita
    hoja_logica["B5"] = datos["Auditoria_Seguridad_y_Enclavamientos"]
    hoja_logica["B5"].alignment = Alignment(wrap_text=True, vertical="top")
    hoja_logica["B5"].fill = alerta_seguridad
    hoja_logica.row_dimensions[5].height = 150

    nombre_archivo = f"Ingenieria_PLC_{datetime.now().strftime('%H%M%S')}.xlsx"
    libro.save(nombre_archivo)
    return nombre_archivo

print("=== ASISTENTE GENERADOR Y AUDITOR DE LÓGICA PLC ===")
print("1. Diseñar lógica desde cero (Descripción de maniobra -> Tabla de Variables + Ladder)")
print("2. Auditar un diagrama existente (Captura de CADe_SIMU, TIA Portal o plano eléctrico)")
modo = input("Elige una opción (1 o 2): ").strip()

plataforma = input("Plataforma (ej. Siemens TIA Portal S7-1200, LOGO!, CADe_SIMU): ").strip() or "Siemens TIA Portal S7-1200"

prompt_ingeniero = f"""Eres un ingeniero senior especialista en automatización industrial, programación de PLCs ({plataforma}) y seguridad eléctrica normativa.
Genera una respuesta técnica rigurosa:
- En Tabla_Variables: lista todas las entradas (I), salidas (Q), marcas (M) y temporizadores (T) necesarios con nomenclatura estándar.
- En Logica_Paso_a_Paso: detalla cada segmento (Network / Rung) en lenguaje escalera (Ladder) explicando contactos normalmente abiertos (NO), normalmente cerrados (NC), enclavamientos y bobinas.
- En Auditoria_Seguridad_y_Enclavamientos: revisa y advierte sobre paros de emergencia físicos (NC por seguridad positiva), relés térmicos, enclavamientos eléctricos y por software para evitar cortocircuitos entre fases o arranques simultáneos."""

if modo == "2":
    ruta_img = input("Arrastra aquí la captura del diagrama en CADe_SIMU, TIA Portal o plano: ").lstrip("& ").strip("'\"")
    if not os.path.exists(ruta_img):
        print("No encuentro esa imagen. Verifica la ruta.")
        exit()
    duda = input("¿Qué deseas auditar o corregir en este diagrama?: ")
    print("\nAuditando diagrama PLC y verificando enclavamientos con Gemini Vision...")
    shutil.copyfile(ruta_img, "temp_diagrama.png")
    imagen = ImageOps.exif_transpose(Image.open("temp_diagrama.png"))
    response = client.models.generate_content(
        model="models/gemini-3.5-flash-lite",
        contents=[imagen, f"{prompt_ingeniero}\nAudita este diagrama e identifica errores de cableado, lógica escalera o falta de protecciones. Consulta del técnico: {duda}"],
        config=esquema_plc
    )
else:
    maniobra = input("Describe la maniobra o proceso a automatizar: ")
    print("\nDiseñando Tabla de Variables, Lógica Ladder y Auditoría de Seguridad...")
    response = client.models.generate_content(
        model="models/gemini-3.5-flash-lite",
        contents=f"{prompt_ingeniero}\nDiseña la automatización completa para el siguiente proceso: {maniobra}",
        config=esquema_plc
    )

datos_plc = json.loads(response.text)
archivo_generado = exportar_proyecto_plc_excel(datos_plc)

print(f"\n¡DOCUMENTACIÓN DE INGENIERÍA PLC GENERADA CON ÉXITO!")
print(f"Archivo guardado como: {archivo_generado}")
print("\n--- RESUMEN DE AUDITORÍA Y SEGURIDAD ---")
print(datos_plc["Auditoria_Seguridad_y_Enclavamientos"])