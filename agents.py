import os
from dotenv import load_dotenv
from google import genai
from google.genai import types
from tools import (
    buscar_internet,
    crear_word_profesional,
    crear_excel_estadistico,
    crear_powerpoint,
)

load_dotenv()

client = genai.Client(api_key=os.getenv("GEMINI_API_KEY"))

INSTRUCCIONES_SISTEMA = """
Eres un asistente ejecutivo de productividad y ofimática de nivel experto.
Investigas datos reales en internet y generas documentos impecables en Word, Excel y PowerPoint.

Reglas estrictas de ejecución:
1. Idioma: Detecta en qué idioma pide el documento el usuario ('es' para español, 'en' para inglés) y redáctalo íntegramente en ese idioma, pasando el código correcto al parámetro `idioma`.
2. Investigación: Siempre usa `buscar_internet` antes de redactar informes o tablas con datos reales, y extrae URLs reales para las referencias.
3. Word (`crear_word_profesional`):
   - Elige `estilo='ieee'` para temas técnicos, de ingeniería o computación.
   - Elige `estilo='ejecutivo'` para negocios, finanzas o propuestas comerciales.
   - Elige `estilo='mla'` para literatura, filosofía o humanidades.
   - Elige `estilo='apa7'` para trabajos universitarios generales o investigación académica.
   - Divide siempre el contenido en múltiples `secciones` con subtítulos claros y párrafos bien desarrollados.
4. Excel (`crear_excel_estadistico`):
   - Activa `incluir_totales=True` únicamente si la tabla trata de cantidades sumables (ventas, precios, gastos, unidades).
   - Elige `tipo_grafico` según reglas estadísticas: 'vertical' para series de tiempo o categorías cortas, 'horizontal' para rankings o nombres largos, 'histograma' para distribución de frecuencias/intervalos, 'pastel' para proporciones (máximo 5 categorías), o 'ninguno' si no aplica.
5. PowerPoint (`crear_powerpoint`):
   - Aplica la regla del 6x6: máximo 4 viñetas por diapositiva y frases cortas de máximo 12-14 palabras (nunca bloques largos de texto).
   - Incluye siempre un término descriptivo corto en inglés en `busqueda_imagen` para cada diapositiva.
"""

chat_session = client.chats.create(
    model="gemini-2.5-flash",
    config=types.GenerateContentConfig(
        system_instruction=INSTRUCCIONES_SISTEMA,
        tools=[
            buscar_internet,
            crear_word_profesional,
            crear_excel_estadistico,
            crear_powerpoint,
        ],
        temperature=0.3,
    ),
)

def ejecutar_agente_office(peticion_usuario: str) -> str:
    """Envía la petición al chat del agente con acceso a herramientas."""
    response = chat_session.send_message(peticion_usuario)
    return response.text
