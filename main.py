import os
import pandas as pd
import re
from datetime import datetime
from docxtpl import DocxTemplate
from dotenv import load_dotenv
from openai import OpenAI
import unicodedata


# === Cargar variables de entorno ===
load_dotenv()
api_key = os.getenv("OPENAI_API_KEY")

if not api_key:
    raise ValueError("❌ No se encontró la variable OPENAI_API_KEY en .env")

client = OpenAI(api_key=api_key)

TEMPLATE_PATH = "templates/reporte_template.docx"
DATA_PATH = "data/Incidents_assigned_to_you.csv"
INV_PATH = "data/Inv_sucursales.xlsx"

OUTPUT_DIR = "output"

os.makedirs(OUTPUT_DIR, exist_ok=True)


# === Función para clasificar severidad ===
def clasificar_severidad(puntuacion):
    """
    Interpreta el valor de 'puntuación' y devuelve el nivel de severidad correspondiente.
    Soporta valores tipo texto, con espacios o símbolos.
    """

    if puntuacion is None or str(puntuacion).strip() == "":
        return "Desconocido"

    # Extraer número del texto (por si viene "Puntuación: 35" o "35 🟠")
    match = re.search(r"(\d+(\.\d+)?)", str(puntuacion))
    if not match:
        return "Desconocido"

    try:
        valor = float(match.group(1))
    except ValueError:
        return "Desconocido"

    # Clasificación por rangos
    if valor <= 20:
        return "Bajo 🟢"
    elif 21 <= valor <= 30:
        return "Medio 🟡"
    elif 31 <= valor <= 40:
        return "Alto 🟠"
    elif valor >= 41:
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
    print("📄 Generación de reportes de Bitdefender...\n")

    # === Leer CSV ===
    print("📂 Leyendo archivo CSV de Bitdefender...")

    import csv
    with open(DATA_PATH, 'r', encoding='latin1') as f:
        dialect = csv.Sniffer().sniff(f.read(2048))
        f.seek(0)
        df = pd.read_csv(f, encoding='latin1', delimiter=dialect.delimiter)
        # === Leer inventario de sucursales ===
        print("🏢 Cargando archivo de inventario de sucursales...")
        try:
            df_inv = pd.read_excel(INV_PATH, dtype=str)
            df_inv.columns = [c.strip().lower() for c in df_inv.columns]
            df_inv.rename(columns={"endpoint": "endpoint", "sucursal": "sede"}, inplace=True)

            # Limpiar endpoints y sedes
            if "endpoint" in df_inv.columns:
                df_inv["endpoint"] = (
                    df_inv["endpoint"]
                    .astype(str)
                    .apply(lambda x: unicodedata.normalize("NFKD", x))
                    .str.replace(r"[^A-Za-z0-9_-]", "", regex=True)  # elimina espacios raros y símbolos
                    .str.strip()
                    .str.upper()
                )

            if "sede" in df_inv.columns:
                df_inv["sede"] = (
                    df_inv["sede"]
                    .astype(str)
                    .apply(lambda x: unicodedata.normalize("NFKD", x))
                    .str.strip()
                    .replace("nan", "No disponible", regex=False)
                )

        except Exception as e:
            print("⚠️ No se pudo cargar Inv_sucursales.xlsx:", e)
            df_inv = pd.DataFrame(columns=["endpoint", "sede"])

        # === Normalizar CSV ===
        df.columns = [
            unicodedata.normalize("NFKD", c)
            .encode("ascii", "ignore")
            .decode("utf-8")
            .strip()
            .lower()
            for c in df.columns
        ]

        # === Limpiar endpoint del CSV con el mismo criterio ===
        if "endpoint" in df.columns:
            df["endpoint"] = (
                df["endpoint"]
                .astype(str)
                .apply(lambda x: unicodedata.normalize("NFKD", x))
                .str.replace(r"[^A-Za-z0-9_-]", "", regex=True)
                .str.strip()
                .str.upper()
            )

        # === Comparar antes del merge para depurar ===
        print("\n🧩 Ejemplo de endpoints normalizados:")
        print("CSV:", df["endpoint"].unique()[:5])
        print("XLSX:", df_inv["endpoint"].unique()[:5])

        # === Merge ===
        if "endpoint" in df.columns and "endpoint" in df_inv.columns:
            df = pd.merge(df, df_inv[["endpoint", "sede"]], on="endpoint", how="left")
        else:
            df["sede"] = "No disponible"

        df["sede"] = df["sede"].fillna("No disponible")

        print("\n✅ Comprobación post-merge:")
        print(df[["endpoint", "sede"]].head(20))


        # Normalizar columnas eliminando acentos, bytes raros y espacios
        df.columns = [
            unicodedata.normalize("NFKD", c)
            .encode("ascii", "ignore")
            .decode("utf-8")
            .strip()
            .lower()
            for c in df.columns
        ]
    # === Asegurar columna ID ===
    if "id" not in df.columns:
        posibles_ids = [c for c in df.columns if "id" in c]
        if posibles_ids:
            df.rename(columns={posibles_ids[0]: "id"}, inplace=True)
        else:
            print("❌ No se encontró la columna 'ID' en el CSV.")
            print("Columnas disponibles:", df.columns.tolist())
            return

    # === Limpiar IDs (quitar símbolo # y convertir a número) ===
    df["id"] = df["id"].astype(str).str.replace("#", "").str.strip()
    df["id_num"] = pd.to_numeric(df["id"], errors="coerce")

    # === Mostrar IDs disponibles ===
    print("🧾 Primeros incidentes detectados:")
    print(df[["id", "usuario asignado"]].head(10))

    # === Solicitar rango de incidentes ===
    try:
        inicio = int(input("\n🔢 Introduce ID inicial: "))
        fin = int(input("🔢 Introduce ID final: "))
    except ValueError:
        print("❌ Debes ingresar números válidos.")
        return

    # === Filtrar por rango ===
    rango_df = df[(df["id_num"] >= inicio) & (df["id_num"] <= fin)]

    if rango_df.empty:
        print(f"⚠️ No se encontraron incidentes entre {inicio} y {fin}.")
        return

    print(f"\n📂 Generando reportes para incidentes del {inicio} al {fin}...\n")


    for _, row in rango_df.iterrows():
        print(df[["endpoint", "sede"]].head(20))
        id_incidente = int(row["id_num"])
        creado_el = row.get("creado el", "")
        activo = row.get("endpoint", "No especificado")
        usuario_email = row.get("usuario asignado", "No asignado")
        sede = row.get("sede", "No disponible")

        
         # === Fecha y hora del incidente ===
        fecha_str, hora_str = "", ""
        if creado_el:
            # El formato esperado es algo como: "08 Aug 2025 18:43 UTC"
            try:
                partes = str(creado_el).split()
                if len(partes) >= 4:
                    # Ejemplo → ["08", "Aug", "2025", "18:43", "UTC"]
                    fecha_str = " ".join(partes[:3])        # "08 Aug 2025"
                    hora_str = " ".join(partes[3:])         # "18:43 UTC"
                else:
                    fecha_str = creado_el
                    hora_str = "No disponible"
            except Exception:
                fecha_str = creado_el
                hora_str = "No disponible"
        # === Detectar columna de puntuación automáticamente ===
        col_puntuacion = next((c for c in df.columns if "gravedad" in c or "puntuacion" in c), None)

        if not col_puntuacion:
            print("⚠️ No se encontró columna de puntuación en el CSV. Columnas disponibles:")
            print(df.columns.tolist())
            puntuacion = 0
        else:
            puntuacion = row.get(col_puntuacion, 0)

        # Limpiar puntuación (quitar espacios, símbolos raros o comas)
        if isinstance(puntuacion, str):
            puntuacion = puntuacion.replace(",", ".").strip()

        print(f"🔎 ID {id_incidente} → Columna usada: '{col_puntuacion}' → Valor bruto: {puntuacion}")
        severidad = clasificar_severidad(puntuacion)
        print(f"⚙️ Severidad clasificada: {severidad}")
        # Limpiar puntuación (quitar espacios, símbolos raros o comas)
        if isinstance(puntuacion, str):
            puntuacion = puntuacion.replace(",", ".").strip()

        # Clasificar severidad con función mejorada
        severidad = clasificar_severidad(puntuacion)


        # === Convertir nombre legible ===
        usuario_legible = nombre_legible(usuario_email)

        # === Fecha del reporte ===
        fecha_reporte = datetime.now().strftime("%d/%m/%Y")

        descripcion = row.get("desencadenante del incidente", "Sin descripción disponible")

        # === Generar texto con ChatGPT ===
        print(f"🤖 Generando texto con ChatGPT para incidente #{id_incidente}...")
        texto_ai = generar_texto_chatgpt(activo, usuario_legible, severidad, fecha_str, descripcion)

        # === Crear contexto del reporte ===
        contexto = {
            "FECHA_REPORTE": fecha_reporte,
            "SEDE": sede,
            "FECHA": fecha_str,
            "HORA": hora_str,
            "ID_INCIDENTE": id_incidente,
            "CLASIFICACION": row.get("técnicas att&ck", "T1082 - System Information Discovery"),
            "NOMBRE_QUIEN_DETECTO": usuario_legible,
            "ACTIVO": activo,
            "PUNTUACION": severidad,
            "DESCRIPCION_DETALLADA": texto_ai["DESCRIPCION_DETALLADA"],
            "METODO_DETECCION": texto_ai["METODO_DETECCION"],
            "ACCIONES_REALIZADAS": texto_ai["ACCIONES_REALIZADAS"],
            "ACCIONES_PENDIENTES": texto_ai["ACCIONES_PENDIENTES"]
        }

        # === Guardar reporte ===
        nombre_archivo = f"Reporte_de_Incidentes_de_Seguridad_de_la_Información_{id_incidente}.docx"
        output_path = os.path.join(OUTPUT_DIR, nombre_archivo)

        generar_reporte_docx(contexto, output_path)
        print(f"✅ Reporte generado: {nombre_archivo}")

    print(f"\n🎉 Todos los reportes del {inicio} al {fin} fueron generados exitosamente en '{OUTPUT_DIR}'")


if __name__ == "__main__":
    main()
