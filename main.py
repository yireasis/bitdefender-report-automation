import os
import pandas as pd
from datetime import datetime
from docxtpl import DocxTemplate
from dotenv import load_dotenv
from openai import OpenAI

# === Cargar variables de entorno ===
load_dotenv()
api_key = os.getenv("OPENAI_API_KEY")

if not api_key:
    raise ValueError("❌ No se encontró la variable OPENAI_API_KEY en .env")

client = OpenAI(api_key=api_key)

TEMPLATE_PATH = "templates/reporte_template.docx"
DATA_PATH = "data/Incidents_assigned_to_you.csv"
OUTPUT_DIR = "output"

os.makedirs(OUTPUT_DIR, exist_ok=True)


# === Función para clasificar severidad ===
def clasificar_severidad(puntuacion):
    try:
        puntuacion = float(puntuacion)
    except (ValueError, TypeError):
        return "Desconocido"

    if puntuacion <= 20:
        return "Bajo 🟢"
    elif 21 <= puntuacion <= 30:
        return "Medio 🟡"
    elif 31 <= puntuacion <= 40:
        return "Alto 🟠"
    elif 41 <= puntuacion <= 60:
        return "Crítico 🔴"
    else:
        return "Desconocido"


# === Función para generar texto con ChatGPT ===
def generar_texto_chatgpt(activo, usuario, severidad, fecha, descripcion):
    """
    Genera texto técnico y contextual del incidente con ChatGPT.
    Incluye descripción, método de detección y acciones realizadas/pedientes.
    """

    prompt = f"""
Eres un analista SOC y necesitas redactar un reporte técnico claro y profesional de un incidente detectado por Bitdefender GravityZone.

Datos del incidente:
- Activo comprometido: {activo}
- Usuario asignado: {usuario}
- Severidad: {severidad}
- Fecha de detección: {fecha}
- Descripción corta: {descripcion}

Instrucciones:
1. Redacta una descripción técnica detallada del incidente.
2. Explica brevemente el método o tecnología de detección.
3. En "Acciones realizadas", indica que el incidente fue asignado a la persona indicada ({usuario}).  
   Si el usuario es "No asignado" o "Pendiente", indica que aún no se ha asignado responsable.
4. En "Acciones pendientes", sugiere una acción lógica (por ejemplo: revisión del endpoint, análisis forense o cierre del caso).

Devuelve el resultado en formato JSON con exactamente estos campos:
{{
  "DESCRIPCION_DETALLADA": "...",
  "METODO_DETECCION": "...",
  "ACCIONES_REALIZADAS": "...",
  "ACCIONES_PENDIENTES": "..."
}}
"""

    try:
        response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[{"role": "user", "content": prompt}],
            temperature=0.4,
            response_format={"type": "json_object"}
        )
        data = response.choices[0].message.content
        return eval(data)
    except Exception as e:
        print("⚠️ Error al generar texto con ChatGPT:", e)
        return {
            "DESCRIPCION_DETALLADA": "No se pudo generar descripción detallada.",
            "METODO_DETECCION": "Bitdefender GravityZone.",
            "ACCIONES_REALIZADAS": f"Incidente asignado a {usuario}.",
            "ACCIONES_PENDIENTES": "Revisión del incidente en la consola de Bitdefender pendiente."
        }



# === Función para generar DOCX ===
def generar_reporte_docx(contexto, output_path):
    doc = DocxTemplate(TEMPLATE_PATH)
    doc.render(contexto)
    doc.save(output_path)


# === Función para traducir correo a nombre completo ===
def nombre_legible(correo):
    if not correo or not isinstance(correo, str):
        return "Desconocido"

    correo = correo.strip().lower()

    if "xmedina@aspintegraopciones.com" in correo:
        return "Ximena Medina"
    elif "mimarquez@aspintegraopciones.com" in correo:
        return "Michel Marquez"
    elif "jacevedo@aspintegraopciones.com" in correo:
        return "Jesús Acevedo"
    else:
        # Si no está en la lista, intenta limpiar el nombre del correo
        base = correo.split("@")[0]
        base = base.replace(".", " ").replace("_", " ")
        return base.title()



# === MAIN ===
def main():
    print("📄 Buscando incidente con ID 99...\n")

    # === Leer CSV ===
    print("📂 Leyendo archivo CSV de Bitdefender...")

    df = pd.read_csv(DATA_PATH, encoding="latin1")
    df.columns = [c.strip().lower() for c in df.columns]

    # Limpiar columna 'id' y quitar símbolo #
    if "id" not in df.columns:
        print("❌ No se encontró la columna 'id' en el CSV.")
        print("Columnas disponibles:", df.columns.tolist())
        return

    df["id"] = df["id"].astype(str).str.replace("#", "").str.strip()
    df["id_num"] = pd.to_numeric(df["id"], errors="coerce")

    # Buscar el incidente con ID 99
    row = df.loc[df["id_num"] == 99].squeeze()

    if row is None or row.empty:
        print("❌ No se encontró el incidente con ID 99 en el CSV.")
        return

    # === Obtener y procesar datos del CSV ===
    creado_el = row.get("creado el", "")
    fecha_str, hora_str = "", ""
    if creado_el:
        try:
            fecha_obj = datetime.strptime(creado_el, "%Y-%m-%d %H:%M:%S")
            fecha_str = fecha_obj.strftime("%Y-%m-%d")
            hora_str = fecha_obj.strftime("%H:%M:%S")
        except Exception:
            fecha_str = creado_el
            hora_str = "No disponible"

    activo = row.get("endpoint", "No especificado")
    usuario_email = row.get("usuario asignado", "No asignado")
    usuario = nombre_legible(usuario_email)
    puntuacion = row.get("puntuación de gravedad", row.get("score", 0))
    severidad = clasificar_severidad(puntuacion)
    descripcion = row.get("desencadenante del incidente", "Sin descripción disponible")

    # === Generar texto con ChatGPT ===
    print("🤖 Generando texto con ChatGPT...")
    texto_ai = generar_texto_chatgpt(activo, usuario, severidad, fecha_str, descripcion)
    fecha_reporte = datetime.now().strftime("%d/%m/%Y")

    # === Contexto para Word ===
    contexto = {
        "FECHA_REPORTE": fecha_reporte,
        "FECHA": fecha_str,
        "HORA": hora_str,
        "ID_INCIDENTE": "99",
        "CLASIFICACION": row.get("técnicas att&ck", "T1082 - System Information Discovery"),
        "NOMBRE_QUIEN_DETECTO": usuario,
        "ACTIVO": activo,
        "PUNTUACION": severidad,
        "DESCRIPCION_DETALLADA": texto_ai["DESCRIPCION_DETALLADA"],
        "METODO_DETECCION": texto_ai["METODO_DETECCION"],
        "ACCIONES_REALIZADAS": texto_ai["ACCIONES_REALIZADAS"],
        "ACCIONES_PENDIENTES": texto_ai["ACCIONES_PENDIENTES"]
    }

    # === Guardar reporte ===
    nombre_archivo = "Reporte_de_Incidentes_de_Seguridad_de_la_Información_99.docx"
    output_path = os.path.join(OUTPUT_DIR, nombre_archivo)

    print("🧾 Generando reporte Word...")
    generar_reporte_docx(contexto, output_path)
    print(f"\n✅ Reporte generado correctamente: {output_path}")


if __name__ == "__main__":
    main()
