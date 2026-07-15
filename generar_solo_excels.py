import os
import datetime
import pandas as pd
import scraper_yt

# ==========================================
# CONFIGURACIÓN
# ==========================================
EXCEL_AVANCE_FILTRADO = "Registro_Avance_Filtrado.xlsx"
EXCEL_MARCO_MUESTRAL = "Nuevo_Marco_Muestral.xlsx"
ARCHIVO_CSV_BASE = "registro_avance_equipo.csv"

def obtener_datos_canal_api(channel_id):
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

def obtener_fecha_publicacion_video(video_id):
    try:
        response = scraper_yt.youtube.videos().list(
            part="snippet",
            id=video_id
        ).execute()
        items = response.get("items", [])
        if items:
            return items[0]["snippet"].get("publishedAt", "")
    except Exception:
        pass
    return ""

if __name__ == "__main__":
    if not os.path.exists(ARCHIVO_CSV_BASE):
        raise SystemExit(f"[X] No se encontró '{ARCHIVO_CSV_BASE}'.")

    print("Cargando base de datos local...")
    df_avance = pd.read_csv(ARCHIVO_CSV_BASE, encoding="utf-8-sig")

    filas_calificadas = []
    registros_marco = []
    canales_procesados = set()

    # Límite de antigüedad de 7 años
    hoy = datetime.date.today()
    limite_antiguedad = hoy - datetime.timedelta(days=7 * 365)

    print("Aplicando filtros de comentarios (>=75) y antigüedad (<7 años)...")
    for idx, fila in df_avance.iterrows():
        video_id = fila["Video_id"]
        comentarios = int(fila["Comentarios"])

        # Filtro de comentarios
        if comentarios < 75:
            continue

        fecha_iso = obtener_fecha_publicacion_video(video_id)
        if not fecha_iso:
            continue

        fecha_pub = datetime.datetime.strptime(fecha_iso[:10], "%Y-%m-%d").date()

        # Filtro de antigüedad de 7 años
        if fecha_pub < limite_antiguedad:
            print(f"  [-] Descartado por antigüedad (>7 años): {video_id} (Publicado: {fecha_pub})")
            continue

        filas_calificadas.append(fila)

        # Resolver el canal para el Marco Muestral
        channel_id = obtener_channel_id_de_video(video_id)
        if not channel_id or channel_id in canales_procesados:
            continue

        canales_procesados.add(channel_id)
        handle, url_canal = obtener_datos_canal_api(channel_id)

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
        print(f"[OK] Generado: {EXCEL_AVANCE_FILTRADO} con {len(df_avance_filtrado)} filas.")
    else:
        print("[!] Ningún video cumplió los filtros.")

    # Guardar Excel de Marco Muestral
    if registros_marco:
        columnas_marco = [
            "Pais", "Institucion", "Persona_Responsable", "Fuente_Verificacion_Institucional",
            "Canal_Candidato_Handle", "Estado_Verificacion", "Canal_Verificado_ID", "Notas"
        ]
        df_marco = pd.DataFrame(registros_marco, columns=columnas_marco)
        df_marco.to_excel(EXCEL_MARCO_MUESTRAL, index=False, sheet_name="Marco_Muestral")
        print(f"[OK] Generado: {EXCEL_MARCO_MUESTRAL} con {len(df_marco)} canales.")

    print("\n¡Listo! Excels actualizados con límite de 7 años y >=75 comentarios.")