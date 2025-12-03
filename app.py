import os
from flask import Flask, request, jsonify, send_file
from google.genai import Client
import json
from docx import Document
from docx.shared import Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from io import BytesIO

app = Flask(__name__)

# --- CONFIGURACIÓN DE GEMINI API (¡VERSIÓN SEGURA!) ---
API_KEY = os.environ.get("GEMINI_API_KEY")

if not API_KEY:
    print("FATAL: La variable de entorno GEMINI_API_KEY no está configurada.")
    print("Instrucción: Ejecute el comando 'set GEMINI_API_KEY=\"TU_CLAVE_AQUI\"' (Windows CMD) o '$env:GEMINI_API_KEY=\"TU_CLAVE_AQUI\"' (PowerShell) antes de iniciar.")
    # Usamos una clave de ejemplo para que el código compile, pero el error es intencional si falta la clave real.
    API_KEY = "AIzaSyBkRw72byw6DJkmWEJWFkWtjVPxuTURC4E"

try:
    client = Client(api_key=API_KEY)
except Exception as e:
    print(f"ERROR: No se pudo crear el cliente Gemini. Detalle: {e}")

# Variable global para almacenar la última sesión generada
ultima_sesion = None

@app.route('/')
def index():
    try:
        with open('index.html', 'r', encoding='utf-8') as f:
             return f.read()
    except FileNotFoundError:
        return "Error: No se encuentra el archivo index.html.", 500


@app.route('/suggest', methods=['POST'])
def generar_sugerencias():
    """Genera una lista de 3-5 sugerencias para un campo específico usando Gemini."""
    try:
        datos = request.json
        campo_solicitado = datos.get('campo') # 'competencia', 'capacidad', 'desempeno', etc.
        tema = datos.get('tema', 'N/A')
        nivel = datos.get('nivel', 'N/A')
        grado = datos.get('grado', 'N/A')
        area = datos.get('area', 'N/A')

        if not campo_solicitado or tema == 'N/A':
            return jsonify({'error': 'Faltan datos de entrada para la sugerencia (Tema, Nivel, Grado, Área).'}), 400

        # Define el prompt basado en el campo
        prompt = f"""
Eres un experto en diseño curricular del MINEDU (Perú). Basado en el Tema: '{tema}', Nivel: '{nivel}', Grado: '{grado}', y Área: '{area}', genera una lista de 3 a 5 opciones de {campo_solicitado} relevantes al currículo nacional.

IMPORTANTE: Responde ÚNICAMENTE con un objeto JSON válido, sin texto adicional antes o después. El JSON debe contener una clave llamada '{campo_solicitado}_sugerencias' con una lista de strings.

Ejemplo de JSON esperado:
{{
    "{campo_solicitado}_sugerencias": [
        "Opción 1 de {campo_solicitado}.",
        "Opción 2 de {campo_solicitado}.",
        "Opción 3 de {campo_solicitado}."
    ]
}}
"""
        response = client.models.generate_content(
            model='gemini-2.5-flash',
            contents=prompt
        )

        response_text = response.text.strip()
        
        # Limpieza de la respuesta para el JSON
        if response_text.startswith('```json'):
            response_text = response_text[7:].strip()
        if response_text.endswith('```'):
            response_text = response_text[:-3].strip()

        sugerencias_data = json.loads(response_text)
        
        # Verifica que la IA haya devuelto la clave esperada
        key = campo_solicitado + '_sugerencias'
        if key not in sugerencias_data:
             raise ValueError("La IA no devolvió la lista esperada en el formato correcto.")

        return jsonify({'sugerencias': sugerencias_data[key]})

    except json.JSONDecodeError:
        return jsonify({'error': 'Error de formato JSON en la respuesta de IA. Intente de nuevo.'}), 500
    except Exception as e:
        return jsonify({'error': f'Error al generar sugerencias (API/Servidor): {str(e)}'}), 500


@app.route('/generate', methods=['POST'])
def generar_sesion():
    global ultima_sesion

    try:
        datos = request.json

        # OBTENER TODOS LOS DATOS DEL FORMULARIO
        tema = datos.get('tema', 'Tema no especificado')
        nivel = datos.get('nivel', 'N/A')
        grado = datos.get('grado', 'N/A')
        area = datos.get('area', 'N/A')
        competencia = datos.get('competencia', 'N/A')
        capacidad = datos.get('capacidad', 'N/A')
        desempeno = datos.get('desempeno', 'N/A')
        comp_transversal = datos.get('comp_transversal', 'N/A')
        cap_transversal = datos.get('cap_transversal', 'N/A')
        enfoque = datos.get('enfoque', 'N/A')
        valor = datos.get('valor', 'N/A')
        
        try:
            tiempo = int(datos.get('tiempo', 90))
        except ValueError:
            tiempo = 90
            
        inicio_min = round(tiempo * 0.2)
        desarrollo_min = round(tiempo * 0.6)
        cierre_min = round(tiempo * 0.2)


        # --- PROMPT MAESTRO AMPLIADO ---
        prompt = f"""
Eres un experto en diseño curricular del MINEDU (Perú). Genera una Sesión de Aprendizaje basada en los siguientes datos.
IMPORTANTE: Debes responder ÚNICAMENTE con un objeto JSON válido, sin texto adicional antes o después.

- Tema: {tema}
- Nivel: {nivel} y Grado: {grado}
- Área: {area}
- Tiempo total: {tiempo} minutos.
- Competencia principal: {competencia}
- Capacidad relacionada: {capacidad}
- Desempeño Principal: {desempeno}
- Competencia Transversal: {comp_transversal}
- Capacidad Transversal: {cap_transversal}
- Enfoque Transversal: {enfoque}
- Valor asociado: {valor}

El JSON debe tener exactamente esta estructura:
{{
    "titulo_sesion": "Genera un título atractivo y profesional para la sesión.",
    "proposito": "Descripción clara del propósito de aprendizaje (2-3 líneas).",
    "evidencia": "Descripción de la evidencia observable del aprendizaje.",
    "datos_adicionales": {{
        "competencia_transversal": "{comp_transversal}",
        "capacidad_transversal": "{cap_transversal}",
        "enfoque_transversal": "{enfoque}",
        "valor_asociado": "{valor}",
        "tiempo_total": "{tiempo} minutos"
    }},
    "criterios_evaluacion": [
        "Criterio 1 basado en el Desempeño y observable.",
        "Criterio 2 basado en la Competencia y medible."
    ],
    "secuencia_didactica": {{
        "inicio": "Descripción detallada de las actividades de inicio ({inicio_min} min) con motivación y saberes previos. Mínimo 150 palabras.",
        "desarrollo": "Descripción detallada de las actividades de desarrollo ({desarrollo_min} min) con pasos, materiales y rol del docente. Mínimo 250 palabras.",
        "cierre": "Descripción detallada de las actividades de cierre ({cierre_min} min) con metacognición y evaluación final. Mínimo 100 palabras."
    }}
}}
"""

        # Llamada a la API de Gemini
        response = client.models.generate_content(
            model='gemini-2.5-flash',
            contents=prompt
        )

        response_text = response.text.strip()

        # Limpieza de la respuesta para el JSON
        if response_text.startswith('```json'):
            response_text = response_text[7:].strip()
        if response_text.endswith('```'):
            response_text = response_text[:-3].strip()

        sesion_data = json.loads(response_text)

        # Guardar la sesión para la descarga
        ultima_sesion = {
            'datos_form': datos,
            'sesion': sesion_data
        }

        # Devolver el JSON de la sesión
        return jsonify({'sesion': sesion_data})

    except json.JSONDecodeError as e:
        error_msg = f"Error de formato JSON en la respuesta de IA: {str(e)}"
        print(f"TRACEBACK: {error_msg}")
        return jsonify({'error': 'La IA devolvió un formato incorrecto. Revise la terminal.'}), 500

    except Exception as e:
        error_msg = f"Error al generar la sesión (API/Servidor): {str(e)}"
        print(f"TRACEBACK: {error_msg}")
        return jsonify({'error': error_msg}), 500

@app.route('/download')
def descargar_word():
    global ultima_sesion

    if not ultima_sesion:
        return jsonify({'error': 'No hay sesión generada'}), 400

    try:
        doc = Document()
        sections = doc.sections
        for section in sections:
            section.top_margin = Inches(0.8)
            section.bottom_margin = Inches(0.8)
            section.left_margin = Inches(0.8)
            section.right_margin = Inches(0.8)

        sesion = ultima_sesion['sesion']
        datos = ultima_sesion['datos_form']
        datos_adicionales = sesion.get('datos_adicionales', {})
        
        # Calcular los tiempos para el documento
        try:
            tiempo_total = int(datos_adicionales.get('tiempo_total', '90 minutos').split(' ')[0])
        except ValueError:
            tiempo_total = 90
            
        inicio_min_doc = round(tiempo_total * 0.2)
        desarrollo_min_doc = round(tiempo_total * 0.6)
        cierre_min_doc = round(tiempo_total * 0.2)


        # Título y subtítulo
        titulo = doc.add_heading('SESIÓN DE APRENDIZAJE: ALLIMA PUNCHAW AMAWTA', 0)
        titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

        subtitulo = doc.add_heading(sesion.get('titulo_sesion', 'Sesión sin Título'), 1)
        subtitulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

        doc.add_paragraph()

        # 1. Tabla de datos generales y curriculares
        doc.add_heading('1. Información General y Curricular', 2).runs[0].font.color.rgb = RGBColor(0x52, 0xC4, 0x1A)
        tabla_general = doc.add_table(rows=7, cols=2)
        tabla_general.style = 'Light Grid Accent 5'

        celdas_general = [
            ('NIVEL:', datos['nivel']),
            ('GRADO:', datos['grado']),
            ('ÁREA:', datos.get('area', 'N/A')),
            ('TEMA:', datos['tema']),
            ('TIEMPO TOTAL:', datos_adicionales.get('tiempo_total', 'N/A')),
            ('COMPETENCIA:', datos['competencia']),
            ('CAPACIDAD:', datos.get('capacidad', 'N/A'))
        ]

        for i, (label, valor) in enumerate(celdas_general):
            row = tabla_general.rows[i]
            row.cells[0].text = label
            row.cells[0].paragraphs[0].runs[0].font.bold = True
            row.cells[1].text = valor

        # 2. Propósito y Evidencia
        doc.add_heading('2. Propósito y Evidencia', 2).runs[0].font.color.rgb = RGBColor(0xE5, 0x4C, 0x6A)
        tabla_proposito = doc.add_table(rows=2, cols=2)
        tabla_proposito.style = 'Light Grid Accent 5'

        tabla_proposito.rows[0].cells[0].text = 'PROPÓSITO DE APRENDIZAJE'
        tabla_proposito.rows[0].cells[0].paragraphs[0].runs[0].font.bold = True
        tabla_proposito.rows[0].cells[1].text = sesion.get('proposito', 'N/A')

        tabla_proposito.rows[1].cells[0].text = 'EVIDENCIA DE APRENDIZAJE'
        tabla_proposito.rows[1].cells[0].paragraphs[0].runs[0].font.bold = True
        tabla_proposito.rows[1].cells[1].text = sesion.get('evidencia', 'N/A')
        
        # 3. Marcos Transversales
        doc.add_heading('3. Marcos Transversales', 2).runs[0].font.color.rgb = RGBColor(0x52, 0xC4, 0x1A)
        tabla_transversal = doc.add_table(rows=4, cols=2)
        tabla_transversal.style = 'Light Grid Accent 5'
        
        celdas_transversal = [
            ('COMPETENCIA TRANSVERSAL:', datos_adicionales.get('competencia_transversal', 'N/A')),
            ('CAPACIDAD TRANSVERSAL:', datos_adicionales.get('capacidad_transversal', 'N/A')),
            ('ENFOQUE TRANSVERSAL:', datos_adicionales.get('enfoque_transversal', 'N/A')),
            ('VALOR ASOCIADO:', datos_adicionales.get('valor_asociado', 'N/A'))
        ]
        
        for i, (label, valor) in enumerate(celdas_transversal):
            row = tabla_transversal.rows[i]
            row.cells[0].text = label
            row.cells[0].paragraphs[0].runs[0].font.bold = True
            row.cells[1].text = valor

        # 4. Criterios de Evaluación
        doc.add_heading('4. Criterios de Evaluación', 2).runs[0].font.color.rgb = RGBColor(0xE5, 0x4C, 0x6A)
        for criterio in sesion.get('criterios_evaluacion', []):
            doc.add_paragraph(f"✓ {criterio}", style='List Bullet')

        doc.add_paragraph()

        # 5. Secuencia Didáctica
        doc.add_heading('5. Secuencia Didáctica', 2).runs[0].font.color.rgb = RGBColor(0x52, 0xC4, 0x1A)

        tabla_secuencia = doc.add_table(rows=3, cols=2)
        tabla_secuencia.style = 'Light Grid Accent 5'

        # Contenido de la secuencia
        secuencia_didactica = sesion.get('secuencia_didactica', {})

        tabla_secuencia.rows[0].cells[0].text = f'INICIO ({inicio_min_doc} min)'
        tabla_secuencia.rows[0].cells[0].paragraphs[0].runs[0].font.bold = True
        tabla_secuencia.rows[0].cells[1].text = secuencia_didactica.get('inicio', 'N/A')

        tabla_secuencia.rows[1].cells[0].text = f'DESARROLLO ({desarrollo_min_doc} min)'
        tabla_secuencia.rows[1].cells[0].paragraphs[0].runs[0].font.bold = True
        tabla_secuencia.rows[1].cells[1].text = secuencia_didactica.get('desarrollo', 'N/A')

        tabla_secuencia.rows[2].cells[0].text = f'CIERRE ({cierre_min_doc} min)'
        tabla_secuencia.rows[2].cells[0].paragraphs[0].runs[0].font.bold = True
        tabla_secuencia.rows[2].cells[1].text = secuencia_didactica.get('cierre', 'N/A')

        # Guardar en memoria
        file_stream = BytesIO()
        doc.save(file_stream)
        file_stream.seek(0)

        return send_file(
            file_stream,
            as_attachment=True,
            download_name='Sesion_ALLIMA_PUNCHAW.docx',
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        )

    except Exception as e:
        return jsonify({'error': f'Error al crear el documento Word: {str(e)}'}), 500

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=int(os.environ.get('PORT', 5000)))
