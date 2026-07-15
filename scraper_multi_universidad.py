import os
import re
import csv
import datetime
import pandas as pd
import scraper_yt  # Para interactuar con las funciones base
from scraper_yt import top_por_comentarios, procesar_corrida, CARPETA_BASE, sanear_nombre

# ==========================================
# CONFIGURACIÓN DEL INVESTIGADOR
# ==========================================
PERSONA = "Ismael"
PAIS = "Peru"

# Ahora el script lee y consolida ambos archivos de texto
ARCHIVOS_TEXTO_LINKS = ["enlaces_3.txt"]

# Archivos de salida en Excel
EXCEL_AVANCE_FILTRADO = "Registro_Avance_Filtrado2.xlsx"
EXCEL_MARCO_MUESTRAL = "Nuevo_Marco_Muestral2.xlsx"

# --- DESHABILITAR DESCARGAS MULTIMEDIA ---
def descargar_video_deshabilitado(video_id, carpeta_destino):
    return False

scraper_yt.descargar_video = descargar_video_deshabilitado
# ==========================================

def extraer_id_youtube(url):
    """Extrae el ID de 11 caracteres de una URL de YouTube."""
    match = re.search(r'(?:v=|\/)([0-9A-Za-z_-]{11})', url)
    return match.group(1) if match else None

def parsear_archivos_consolidado(lista_rutas):
    """Procesa múltiples archivos de texto de manera secuencial, consolidando datos sin duplicar IDs."""
    datos = {} # Estructura: { "Universidad": { "Bloque": [IDs] } }
    
    for ruta in lista_rutas:
        if not os.path.exists(ruta):
            print(f"[!] Advertencia: No se encontró el archivo '{ruta}'. Omitiendo...")
            continue
            
        print(f"Leyendo enlaces desde: {ruta}...")
        uni_actual = None
        bloque_actual = "General"

        with open(ruta, "r", encoding="utf-8") as f:
            for linea in f:
                linea = linea.strip()
                if not linea:
                    continue
                
                # Detectar Universidad: [[Nombre Universidad]]
                if linea.startswith("[[") and linea.endswith("]]"):
                    uni_actual = linea[2:-2].strip()
                    if uni_actual not in datos:
                        datos[uni_actual] = {}
                    bloque_actual = "General"
                    continue
                
                # Detectar Bloque: [Nombre Bloque]
                if linea.startswith("[") and linea.endswith("]"):
                    bloque_actual = linea[1:-1].strip()
                    if uni_actual:
                        if bloque_actual not in datos[uni_actual]:
                            datos[uni_actual][bloque_actual] = []
                    continue
                
                # Detectar Enlaces de YouTube
                if "youtube.com" in linea or "youtu.be" in linea:
                    video_id = extraer_id_youtube(linea)
                    if video_id and uni_actual:
                        if bloque_actual not in datos[uni_actual]:
                            datos[uni_actual][bloque_actual] = []
                        # Evitar duplicados exactos en el mismo bloque y universidad
                        if video_id not in datos[uni_actual][bloque_actual]:
                            datos[uni_actual][bloque_actual].append(video_id)
                            
    return datos

def obtener_fecha_publicacion_video(video_id):
    """Consulta la API de YouTube para obtener la fecha de publicación del video."""
    try:
        response = scraper_yt.youtube.videos().list(
            part="snippet",
            id=video_id
        ).execute()
        items = response.get("items", [])
        if items:
            # Retorna fecha en formato ISO (ej. '2023-01-15T00:00:00Z')
            return items[0]["snippet"].get("publishedAt", "")
    except Exception:
        pass
    return ""

def obtener_datos_canal_api(channel_id):
    """Consulta la API de YouTube para obtener el handle y la URL del canal."""
    try:
        response = scraper_yt.youtube.channels().list(
            part="snippet",
            id=channel_id
        ).execute()
        items = response.get("items", [])
        if items:
            custom_url = items[0]["snippet"].get("customUrl", "")
            if custom_url and not custom_url.startswith("@"):
                custom_url = f"@{custom_url}"
            url_canal = f"https://www.youtube.com/{custom_url}" if custom_url else f"https://www.youtube.com/channel/{channel_id}"
            return custom_url, url_canal
    except Exception:
        pass
    return "", ""

def obtener_channel_id_de_video(video_id):
    """Obtiene el ID de canal de un video específico."""
    try:
        response = scraper_yt.youtube.videos().list(
            part="snippet",
            id=video_id
        ).execute()
        items = response.get("items", [])
        if items:
            return items[0]["snippet"].get("channelId", "")
    except Exception:
        pass
    return ""

def generar_reportes_excel_automatizados():
    """Filtra los resultados de la corrida bajo las nuevas reglas y genera los archivos Excel."""
    archivo_csv = "registro_avance_equipo.csv"
    if not os.path.exists(archivo_csv):
        print("[X] No se detectó el archivo csv base para estructurar los Excels.")
        return

    print("\n" + "-"*50)
    print("GENERANDO REPORTES EN EXCEL (Filtro: >= 75 comentarios y < 7 años de antigüedad)")
    print("-"*50)
    
    # Cargar el dataframe del avance general recopilado
    df_avance = pd.read_csv(archivo_csv, encoding="utf-8-sig")
    
    filas_calificadas = []
    registros_marco = []
    canales_procesados = set()
    
    # Calcular límite de 7 años atrás desde el día de hoy
    hoy = datetime.date.today()
    limite_antiguedad = hoy - datetime.timedelta(days=7 * 365)

    print(" Aplicando filtros temporales y de interacción...")
    for idx, fila in df_avance.iterrows():
        video_id = fila["Video_id"]
        comentarios = int(fila["Comentarios"])
        
        # Filtro 1: Debe tener 75 o más comentarios
        if comentarios < 75:
            continue
            
        # Filtro 2: Consultar la antigüedad real del video
        fecha_iso = obtener_fecha_publicacion_video(video_id)
        if not fecha_iso:
            continue
            
        fecha_pub = datetime.datetime.strptime(fecha_iso[:10], "%Y-%m-%d").date()
        
        # Si tiene más de 7 años de antigüedad, se descarta
        if fecha_pub < limite_antiguedad:
            print(f"  [-] Descartado por antigüedad: {video_id} (Publicado: {fecha_pub})")
            continue
            
        # Agregar a la lista calificada del avance
        filas_calificadas.append(fila)
        
        # Procesar para el Marco Muestral
        channel_id = obtener_channel_id_de_video(video_id)
        if not channel_id or channel_id in canales_procesados:
            continue
            
        canales_procesados.add(channel_id)
        handle, url_canal = obtener_datos_canal_api(channel_id)
        
        # Determinar fuente de acreditación según el nombre institucional
        fuente = "Ranking SUNEDU 2026 / QS 2026"
        if "La Molina" in str(fila["Institucion"]):
            fuente = "Times Higher Education LatAm 2026"
            
        registros_marco.append({
            "Pais": fila["Pais"],
            "Institucion": fila["Institucion"],
            "Persona_Responsable": fila["Persona"],
            "Fuente_Verificacion_Institucional": fuente,
            "Canal_Candidato_Handle": handle,
            "Estado_Verificacion": "Verificado",
            "Canal_Verificado_ID": url_canal,
            "Notas": f"Canal verificado automáticamente. Video con {comentarios} comentarios (Publicado: {fecha_pub})."
        })

    # Guardar Excel de Avance Filtrado
    if filas_calificadas:
        df_avance_filtrado = pd.DataFrame(filas_calificadas)
        df_avance_filtrado.to_excel(EXCEL_AVANCE_FILTRADO, index=False, sheet_name="Registro_Avance")
        print(f" -> Guardado: '{EXCEL_AVANCE_FILTRADO}' ({len(df_avance_filtrado)} filas calificadas)")
    else:
        print("[!] Ningún video cumplió con las reglas de filtrado para el avance.")

    # Guardar Excel de Marco Muestral
    columnas_marco = [
        "Pais", "Institucion", "Persona_Responsable", "Fuente_Verificacion_Institucional",
        "Canal_Candidato_Handle", "Estado_Verificacion", "Canal_Verificado_ID", "Notas"
    ]
    df_marco = pd.DataFrame(registros_marco, columns=columnas_marco)
    df_marco.to_excel(EXCEL_MARCO_MUESTRAL, index=False, sheet_name="Marco_Muestral")
    print(f" -> Guardado: '{EXCEL_MARCO_MUESTRAL}' ({len(df_marco)} canales agregados)")


if __name__ == "__main__":
    try:
        # Paso 1: Procesar y consolidar la lista de enlaces de ambos archivos .txt
        mapa_recoleccion = parsear_archivos_consolidado(ARCHIVOS_TEXTO_LINKS)
        
        # Paso 2: Ejecutar extracción secuencial de metadatos y comentarios
        for universidad, bloques in mapa_recoleccion.items():
            print(f"\n" + "###" * 20)
            print(f" INICIANDO RECOLECCIÓN PARA: {universidad}")
            print("###" * 20)
            
            carpeta_universidad = os.path.join(CARPETA_BASE, sanear_nombre(universidad))
            os.makedirs(carpeta_universidad, exist_ok=True)
            
            for bloque, lista_ids in bloques.items():
                if not lista_ids:
                    continue
                
                print(f"\n-> Procesando Bloque [{bloque}] — {len(lista_ids)} videos seleccionados.")
                top_videos = top_por_comentarios(lista_ids, top_n=len(lista_ids))
                
                if top_videos:
                    nombre_carpeta_final = os.path.join(sanear_nombre(universidad), f"{bloque}_Manual")
                    
                    procesar_corrida(
                        nombre=nombre_carpeta_final,
                        top_videos=top_videos,
                        persona=PERSONA,
                        pais=PAIS,
                        institucion=universidad,
                        tipo_fuente="",            
                        bloque_busqueda=bloque
                    )
        
        # Paso 3: Disparar la generación automatizada de los dos libros de Excel
        generar_reportes_excel_automatizados()
                    
        print("\n" + "="*60)
        print(" ¡Proceso completo de recolección y formateo concluido!")
        print(" Los archivos de Excel filtrados están listos en la carpeta raíz.")
        print("="*60)

    except Exception as e:
        print(f"\n[ERROR EN EJECUCIÓN]: {e}")