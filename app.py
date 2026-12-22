import streamlit as st
import pandas as pd
from PIL import Image, ImageDraw, ImageFont
from datetime import datetime
from zoneinfo import ZoneInfo
import pypdfium2 as pdfium
import gspread
from google.oauth2.service_account import Credentials
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
import io
import zipfile
import uuid
import os
import re

# ==========================================
# 1. CONFIGURACIÓN INICIAL Y CONEXIONES
# ==========================================
st.set_page_config(page_title="Plataforma Certificados COIL-UCT", layout="wide")

if os.path.exists("Banner_COIL_UCT_corregido.webp"):
    st.image("Banner_COIL_UCT_corregido.webp", use_container_width=True)

@st.cache_resource
def conectar_gsheets():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ]
    creds = Credentials.from_service_account_info(
        st.secrets["gcp_service_account"], scopes=scopes
    )
    client = gspread.authorize(creds)
    sheet = client.open(st.secrets["sheet_name"])
    return sheet

@st.cache_resource
def inicializar_hojas(_sheet):
    ws_sol = _sheet.worksheet("Solicitudes")
    ws_est = _sheet.worksheet("Estudiantes")
    return ws_sol, ws_est

import unicodedata

def normalizar_texto_col(texto):
    t = str(texto).strip().lower()
    t = "".join(
        c for c in unicodedata.normalize("NFD", t)
        if unicodedata.category(c) != "Mn"
    )
    return t

def cargar_excel_estudiantes(archivo, invertir_apellidos=False):
    if archivo.name.endswith('.xlsx'):
        df = pd.read_excel(archivo)
    else:
        raw_bytes = archivo.getvalue()
        try:
            texto_csv = raw_bytes.decode('utf-8-sig')
            cod = 'utf-8-sig'
        except UnicodeDecodeError:
            texto_csv = raw_bytes.decode('latin1')
            cod = 'latin1'
        primera_linea = texto_csv.splitlines()[0]
        sep = ';' if ';' in primera_linea else ','
        df = pd.read_csv(io.BytesIO(raw_bytes), sep=sep, encoding=cod)

    # 1. Normalizar nombres de columnas (mayúsculas y tildes)
    mapa_cols = {}
    for c in df.columns:
        clave = normalizar_texto_col(c)
        if clave == "nombre":
            mapa_cols[c] = "Nombre"
        elif clave == "carrera":
            mapa_cols[c] = "Carrera"
        elif clave == "institucion":
            mapa_cols[c] = "Institucion"
    df = df.rename(columns=mapa_cols)

    # 2. Si hay columnas Unnamed entre Nombre y Carrera, fusionarlas
    cols_unnamed = [c for c in df.columns if str(c).startswith("Unnamed:")]
    if "Nombre" in df.columns and cols_unnamed:
        def unir_nombre(row):
            partes = [str(row["Nombre"]).strip()] + [
                str(row[c]).strip() for c in cols_unnamed
                if pd.notna(row[c]) and str(row[c]).strip() != ""
            ]
            # Si viene partido en 3 (Apellido1, Apellido2, Nombres) y se pidió invertir:
            if invertir_apellidos and len(partes) == 3:
                return f"{partes[2]} {partes[0]} {partes[1]}"
            return " ".join(partes)

        df["Nombre"] = df.apply(unir_nombre, axis=1)
        df = df.drop(columns=cols_unnamed)

    # 3. Limpiar espacios extra
    for col in ["Nombre", "Carrera", "Institucion"]:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip()

    return df
    
def obtener_fecha_chile():
    meses = [
        "enero", "febrero", "marzo", "abril", "mayo", "junio",
        "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"
    ]
    ahora = datetime.now(ZoneInfo("America/Santiago"))
    return f"Temuco, {ahora.day} de {meses[ahora.month - 1]} de {ahora.year}"

def formatear_lista_coordinadores(lista_str):
    """Une 1, 2, 3 o más elementos con comas y 'y' antes del último."""
    items = [x.strip() for x in lista_str if x.strip()]
    if len(items) == 0:
        return ""
    if len(items) == 1:
        return items[0]
    if len(items) == 2:
        return f"{items[0]} y {items[1]}"
    return ", ".join(items[:-1]) + f" y {items[-1]}"

def parsear_coordinadores(texto_coords):
    """Extrae lista de diccionarios [{'nombre': ..., 'institucion': ...}] desde 'Juan (UCT) y María (UNAM)'."""
    partes = re.split(r',\s*|\s+y\s+', str(texto_coords))
    coords = []
    for p in partes:
        p = p.strip()
        m = re.match(r'^(.*?)\s*\(([^)]+)\)$', p)
        if m:
            coords.append({"nombre": m.group(1).strip(), "institucion": m.group(2).strip()})
        elif p:
            coords.append({"nombre": p, "institucion": "Universidad Católica de Temuco"})
    return coords

def cargar_fuente(nombres_archivo, tamano):
    """Acepta un nombre o lista de nombres candidatos y los busca en mayúsculas/minúsculas."""
    if isinstance(nombres_archivo, str):
        nombres_archivo = [nombres_archivo]
    for nombre in nombres_archivo:
        for ruta in (nombre, nombre.lower(), nombre.upper()):
            if os.path.exists(ruta):
                return ImageFont.truetype(ruta, tamano)
    return ImageFont.load_default(size=tamano)

# ==========================================
# 2. MOTOR DE RENDERIZADO JUSTIFICADO Y FIRMA
# ==========================================
def dibujar_parrafo_justificado(draw, segmentos, x_inicio, y_inicio, ancho_max, interlineado, fuente_reg, fuente_bold, color_texto="#222222"):
    # Guardamos cada palabra como una lista de "trozos" [(texto, fuente), ...]
    # para que una coma después de un texto en negrita quede pegada sin espacio.
    tokens = []
    puntuacion = {",", ".", ";", ":", ")", "»"}

    for texto, es_bold in segmentos:
        fuente = fuente_bold if es_bold else fuente_reg
        for p in texto.split(" "):
            if p == "":
                continue
            # Si empieza con signo de puntuación, se pega al token anterior
            if tokens and p[0] in puntuacion:
                tokens[-1].append((p, fuente))
            else:
                tokens.append([(p, fuente)])

    # Calcular ancho de cada token completo
    palabras = []
    for trozos in tokens:
        w_total = sum(f.getlength(t) for t, f in trozos)
        palabras.append((trozos, w_total))

    lineas = []
    linea_actual = []
    ancho_actual = 0
    ancho_espacio = fuente_reg.getlength(" ")

    for trozos, w_palabra in palabras:
        if not linea_actual:
            linea_actual.append((trozos, w_palabra))
            ancho_actual = w_palabra
        elif ancho_actual + ancho_espacio + w_palabra <= ancho_max:
            linea_actual.append((trozos, w_palabra))
            ancho_actual += ancho_espacio + w_palabra
        else:
            lineas.append(linea_actual)
            linea_actual = [(trozos, w_palabra)]
            ancho_actual = w_palabra
    if linea_actual:
        lineas.append(linea_actual)

    y_cursor = y_inicio
    for idx, linea in enumerate(lineas):
        es_ultima_linea = (idx == len(lineas) - 1)
        total_ancho_palabras = sum(item[1] for item in linea)
        num_espacios = len(linea) - 1

        if es_ultima_linea or num_espacios == 0:
            espacio = ancho_espacio
        else:
            espacio = (ancho_max - total_ancho_palabras) / num_espacios

        x_cursor = x_inicio
        for trozos, w_palabra in linea:
            x_trozo = x_cursor
            for t, f in trozos:
                draw.text((x_trozo, y_cursor), t, font=f, fill=color_texto)
                x_trozo += f.getlength(t)
            x_cursor += w_palabra + espacio

        y_cursor += interlineado

    return y_cursor

def cargar_plantilla_base():
    for nombre in ["plantilla_base.png", "plantilla_base.jpg", "plantilla_base.pdf"]:
        if os.path.exists(nombre):
            if nombre.endswith(".pdf"):
                pdf = pdfium.PdfDocument(nombre)
                bitmap = pdf[0].render(scale=300/72)
                img = bitmap.to_pil().convert("RGB")
                pdf.close()
                return img
            else:
                return Image.open(nombre).convert("RGB")
    return None

def construir_diploma(plantilla, datos_curso, est, nombre_director, cargo_director, cfg):
    cert = plantilla.copy()
    draw = ImageDraw.Draw(cert)
    ancho_img, alto_img = cert.size

    f_nombre = cargar_fuente("CALIBRIB.TTF", cfg["size_nombre"])
    f_reg = cargar_fuente("CALIBRI.TTF", cfg["size_cuerpo"])
    f_bold = cargar_fuente("CALIBRIB.TTF", cfg["size_cuerpo"])
    # Calibri Light Italic para el texto de cierre (con respaldo automático)
    f_cierre = cargar_fuente(
        ["CALIBRILI.TTF", "CALIBRII.TTF", "CALIBRIL.TTF", "CALIBRI.TTF"],
        max(12, cfg["size_cuerpo"] - 4)
    )
    f_dir = cargar_fuente("CALIBRIB.TTF", cfg["size_firma_txt"])
    f_cargo = cargar_fuente("CALIBRI.TTF", max(10, cfg["size_firma_txt"] - 4))
    f_fecha = cargar_fuente("CALIBRI.TTF", cfg["size_fecha"])

    # Distancia simétrica entre: encabezado -> nombre -> párrafo principal
    gap_vertical = max(40, cfg["y_cuerpo"] - cfg["y_nombre"])
    y_autoridad = cfg["y_nombre"] - gap_vertical

    # 1. Encabezado de autoridad
    linea_autoridad = f"{nombre_director}, Director de Relaciones Internacionales, deja constancia que:"
    draw.text(
        (ancho_img / 2, y_autoridad),
        linea_autoridad,
        fill="#333333",
        anchor="mm",
        font=f_reg
    )

    # 2. Nombre del Estudiante (Centrado)
    draw.text(
        (ancho_img / 2, cfg["y_nombre"]),
        str(est["Nombre"]).strip().upper(),
        fill="#0070C0",
        anchor="mm",
        font=f_nombre
    )

    # 3. Cuerpo del texto justificado con negritas dinámicas
    segmentos_cuerpo = [
        ("Estudiante de la carrera de ", False),
        (str(est["Carrera"]).strip(), True),
        (" de ", False),
        (str(est["Institucion"]).strip(), True),
        (", aprobó exitosamente el curso ", False),
        (f"«{datos_curso['Nombre_Curso']}»", True),
        (", desarrollado bajo la metodología Collaborative Online International Learning (COIL) durante el ", False),
        (f"{datos_curso['Semestre']} semestre de {datos_curso['Anio']}", True),
        (", con una duración total de ", False),
        (f"{datos_curso['Horas']} horas cronológicas", True),
        (", bajo la coordinación académica de ", False),
        (f"{datos_curso['Coordinadores']}.", True),
    ]

    def dibujar_parrafo_justificado(draw, segmentos, x_inicio, y_inicio, ancho_max, interlineado, fuente_reg, fuente_bold, color_texto="#222222"):
    # Guardamos cada palabra como una lista de "trozos" [(texto, fuente), ...]
    # para que una coma después de un texto en negrita quede pegada sin espacio.
    tokens = []
    puntuacion = {",", ".", ";", ":", ")", "»"}

    for texto, es_bold in segmentos:
        fuente = fuente_bold if es_bold else fuente_reg
        for p in texto.split(" "):
            if p == "":
                continue
            # Si empieza con signo de puntuación, se pega al token anterior
            if tokens and p[0] in puntuacion:
                tokens[-1].append((p, fuente))
            else:
                tokens.append([(p, fuente)])

    # Calcular ancho de cada token completo
    palabras = []
    for trozos in tokens:
        w_total = sum(f.getlength(t) for t, f in trozos)
        palabras.append((trozos, w_total))

    lineas = []
    linea_actual = []
    ancho_actual = 0
    ancho_espacio = fuente_reg.getlength(" ")

    for trozos, w_palabra in palabras:
        if not linea_actual:
            linea_actual.append((trozos, w_palabra))
            ancho_actual = w_palabra
        elif ancho_actual + ancho_espacio + w_palabra <= ancho_max:
            linea_actual.append((trozos, w_palabra))
            ancho_actual += ancho_espacio + w_palabra
        else:
            lineas.append(linea_actual)
            linea_actual = [(trozos, w_palabra)]
            ancho_actual = w_palabra
    if linea_actual:
        lineas.append(linea_actual)

    y_cursor = y_inicio
    for idx, linea in enumerate(lineas):
        es_ultima_linea = (idx == len(lineas) - 1)
        total_ancho_palabras = sum(item[1] for item in linea)
        num_espacios = len(linea) - 1

        if es_ultima_linea or num_espacios == 0:
            espacio = ancho_espacio
        else:
            espacio = (ancho_max - total_ancho_palabras) / num_espacios

        x_cursor = x_inicio
        for trozos, w_palabra in linea:
            x_trozo = x_cursor
            for t, f in trozos:
                draw.text((x_trozo, y_cursor), t, font=f, fill=color_texto)
                x_trozo += f.getlength(t)
            x_cursor += w_palabra + espacio

        y_cursor += interlineado

    return y_cursor

    # 4. Frase de cierre en Calibri Light cursiva (eje Y 1700 por defecto)
    draw.text(
        (ancho_img / 2, cfg["y_cierre"]),
        "Se extiende la presente constancia para los fines que el estudiante estime convenientes.",
        fill="#0070C0",
        anchor="mm",
        font=f_cierre
    )

    # 5. Imagen de Firma + Nombre y Cargo CENTRADO debajo de ella
    if os.path.exists("firma.png"):
        firma_img = Image.open("firma.png").convert("RGBA")
        ratio = cfg["ancho_firma"] / firma_img.width
        nuevo_alto = int(firma_img.height * ratio)
        firma_img = firma_img.resize((cfg["ancho_firma"], nuevo_alto), Image.Resampling.LANCZOS)
        pos_x_firma = int((ancho_img - cfg["ancho_firma"]) / 2)
        cert.paste(firma_img, (pos_x_firma, cfg["y_firma_img"]), firma_img)

    draw.text((ancho_img / 2, cfg["y_firma_nombre"]), nombre_director, fill="#111111", anchor="mm", font=f_dir)
    draw.text(
        (ancho_img / 2, cfg["y_firma_nombre"] + cfg["size_firma_txt"] + 16),
        cargo_director,
        fill="#333333",
        anchor="ma",
        align="center",
        font=f_cargo
    )

    # 6. Fecha esquina inferior derecha
    draw.text(
        (ancho_img - cfg["margen_x"], alto_img - cfg["margen_y_fecha"]),
        obtener_fecha_chile(),
        fill="#333333",
        anchor="rm",
        font=f_fecha
    )

    return cert

def construir_constancia_academico(plantilla, datos_curso, coord, todas_instituciones, nombre_director, cargo_director, cfg, trato="el/la académico/a"):
    cert = plantilla.copy()
    draw = ImageDraw.Draw(cert)
    ancho_img, alto_img = cert.size

    f_titulo = cargar_fuente("CALIBRIB.TTF", max(14, cfg["size_nombre"] - 8))
    f_nombre = cargar_fuente("CALIBRIB.TTF", cfg["size_nombre"])
    f_reg = cargar_fuente("CALIBRI.TTF", cfg["size_cuerpo"])
    f_bold = cargar_fuente("CALIBRIB.TTF", cfg["size_cuerpo"])
    f_cierre = cargar_fuente(
        ["CALIBRILI.TTF", "CALIBRII.TTF", "CALIBRIL.TTF", "CALIBRI.TTF"],
        max(12, cfg["size_cuerpo"] - 4)
    )
    f_dir = cargar_fuente("CALIBRIB.TTF", cfg["size_firma_txt"])
    f_cargo = cargar_fuente("CALIBRI.TTF", max(10, cfg["size_firma_txt"] - 4))
    f_fecha = cargar_fuente("CALIBRI.TTF", cfg["size_fecha"])

    gap_vertical = max(40, cfg["y_cuerpo"] - cfg["y_nombre"])
    y_autoridad = cfg["y_nombre"] - gap_vertical

    # 2. Encabezado de autoridad
    linea_autoridad = f"{nombre_director}, Director de Relaciones Internacionales, deja constancia que:"
    draw.text(
        (ancho_img / 2, y_autoridad),
        linea_autoridad,
        fill="#333333",
        anchor="mm",
        font=f_reg
    )

    # 3. Nombre del Académico (Centrado, Azul)
    draw.text(
        (ancho_img / 2, cfg["y_nombre"]),
        str(coord["nombre"]).strip(),
        fill="#0070C0",
        anchor="mm",
        font=f_nombre
    )

    # 4. Párrafo 1 (Justificado)
    sem_txt = str(datos_curso["Semestre"]).lower()
    seg_p1 = [
        ("Académico/a de ", False),
        (str(coord["institucion"]).strip(), False),
        (", participó exitosamente en calidad de ", False),
        ("docente coordinador", True),
        (" en el curso COIL ", False),
        (f"{datos_curso['Nombre_Curso']}", True),
        (f", desarrollado durante el {sem_txt} semestre de {datos_curso['Anio']}.", False),
    ]
    y_fin_p1 = dibujar_parrafo_justificado(
        draw=draw,
        segmentos=seg_p1,
        x_inicio=cfg["margen_x"],
        y_inicio=cfg["y_cuerpo"],
        ancho_max=ancho_img - (2 * cfg["margen_x"]),
        interlineado=int(cfg["size_cuerpo"] * 1.45),
        fuente_reg=f_reg,
        fuente_bold=f_bold
    )

    # 5. Párrafo 2 (Justificado)
    inst_unidas = formatear_lista_coordinadores(todas_instituciones)
    seg_p2 = [
        ("Esta experiencia de aprendizaje colaborativo internacional (Collaborative Online International Learning – COIL) fue ejecutada conjuntamente entre ", False),
        (f"{inst_unidas}", False),
        (", promoviendo el intercambio académico e intercultural entre estudiantes de ambas instituciones, y contempló una dedicación total de ", False),
        (f"{datos_curso['Horas']} horas cronológicas.", False),
    ]
    dibujar_parrafo_justificado(
        draw=draw,
        segmentos=seg_p2,
        x_inicio=cfg["margen_x"],
        y_inicio=y_fin_p1 + 25,
        ancho_max=ancho_img - (2 * cfg["margen_x"]),
        interlineado=int(cfg["size_cuerpo"] * 1.45),
        fuente_reg=f_reg,
        fuente_bold=f_bold
    )

    # 6. Frase de cierre en Calibri Light cursiva (eje Y 1700 por defecto)
    draw.text(
        (ancho_img / 2, cfg["y_cierre"]),
        f"Se extiende la presente constancia para los fines que {trato} estime convenientes.",
        fill="#0070C0",
        anchor="mm",
        font=f_cierre
    )

    # 7. Firma y cargo CENTRADO
    if os.path.exists("firma.png"):
        firma_img = Image.open("firma.png").convert("RGBA")
        ratio = cfg["ancho_firma"] / firma_img.width
        nuevo_alto = int(firma_img.height * ratio)
        firma_img = firma_img.resize((cfg["ancho_firma"], nuevo_alto), Image.Resampling.LANCZOS)
        pos_x_firma = int((ancho_img - cfg["ancho_firma"]) / 2)
        cert.paste(firma_img, (pos_x_firma, cfg["y_firma_img"]), firma_img)

    draw.text((ancho_img / 2, cfg["y_firma_nombre"]), nombre_director, fill="#111111", anchor="mm", font=f_dir)
    draw.text(
        (ancho_img / 2, cfg["y_firma_nombre"] + cfg["size_firma_txt"] + 16),
        cargo_director,
        fill="#333333",
        anchor="ma",
        align="center",
        font=f_cargo
    )

    # 8. Fecha
    draw.text(
        (ancho_img - cfg["margen_x"], alto_img - cfg["margen_y_fecha"]),
        obtener_fecha_chile(),
        fill="#333333",
        anchor="rm",
        font=f_fecha
    )

    return cert

def guardar_pdf_optimizado(imagen, buffer, ancho_max=2000, quality=85):
    img_opt = imagen.convert("RGB")
    if img_opt.width > ancho_max:
        ratio = ancho_max / img_opt.width
        nuevo_alto = int(img_opt.height * ratio)
        img_opt = img_opt.resize((ancho_max, nuevo_alto), Image.Resampling.LANCZOS)
    img_opt.save(buffer, format="PDF", resolution=150.0, quality=quality, optimize=True)

# ==========================================
# 3. ENVÍO DE CORREO ELECTRÓNICO
# ==========================================
def enviar_zip_por_correo(destinatario, datos_curso, buffer_zip, total_est):
    remitente = st.secrets["email"]["sender"]
    password = st.secrets["email"]["password"]
    smtp_server = st.secrets["email"]["smtp_server"]
    smtp_port = st.secrets["email"]["smtp_port"]

    msg = MIMEMultipart()
    msg["From"] = remitente
    msg["To"] = destinatario
    msg["Subject"] = f"Certificados Aprobados COIL-UCT | {datos_curso['Nombre_Curso']}"

    cuerpo_mail = f"""Estimado/a Coordinador/a Académico/a,

Su solicitud de certificación para el curso COIL "{datos_curso['Nombre_Curso']}" ({datos_curso['Semestre']} semestre {datos_curso['Anio']}) ha sido revisada y aprobada por la administración de Relaciones Internacionales UCT.

Adjunto encontrará el archivo comprimido (.zip) con los {total_est} certificados de estudiantes y las constancias correspondientes en formato PDF.

Saludos cordiales,
Equipo COIL - Universidad Católica de Temuco
"""
    msg.attach(MIMEText(cuerpo_mail, "plain", "utf-8"))

    parte = MIMEBase("application", "zip")
    parte.set_payload(buffer_zip.getvalue())
    encoders.encode_base64(parte)
    nombre_archivo = f"Certificados_COIL_{datos_curso['ID_Solicitud']}.zip"
    parte.add_header("Content-Disposition", f'attachment; filename="{nombre_archivo}"')
    msg.attach(parte)

    with smtplib.SMTP(smtp_server, smtp_port) as server:
        server.starttls()
        server.login(remitente, password)
        server.send_message(msg)

# ==========================================
# 4. INTERFAZ PRINCIPAL (2 PESTAÑAS)
# ==========================================
st.title("🎓 Sistema de Gestión y Certificación COIL-UCT")

tab_academico, tab_admin = st.tabs(["📝 Portal Académicos (Solicitud)", "🔐 Panel Administrador (Revisión y Emisión)"])

# ------------------------------------------
# PESTAÑA 1: PORTAL DE ACADÉMICOS
# ------------------------------------------
with tab_academico:
    st.subheader("Solicitud de Emisión de Certificados COIL")
    st.write("Complete los datos del curso y adjunte la nómina de estudiantes aprobados. Una vez validada por la administración, recibirá los certificados en su correo electrónico.")

    if "num_coords" not in st.session_state:
        st.session_state.num_coords = 2

    col1, col2 = st.columns(2)
    with col1:
        nombre_curso = st.text_input("Nombre del Curso COIL *")
        email_contacto = st.text_input("Correo electrónico donde recibirá los certificados *")
    with col2:
        c_sem, c_anio, c_hrs = st.columns(3)
        with c_sem:
            semestre = st.selectbox("Semestre *", ["Primer", "Segundo"])
        with c_anio:
            anio = st.number_input("Año *", min_value=2024, max_value=2035, value=2026, step=1)
        with c_hrs:
            horas = st.number_input("Horas cronológicas *", min_value=1, max_value=500, value=16, step=1)

    st.markdown("---")
    st.markdown("**Académicos/as Coordinadores/as del Curso COIL ***")

    lista_coords_input = []
    for i in range(st.session_state.num_coords):
        c_nom, c_inst = st.columns(2)
        with c_nom:
            nom = st.text_input(
                f"Nombre Académico/a {i+1}",
                placeholder="Ej: Dr. Juan Pérez",
                key=f"coord_nom_{i}"
            )
        with c_inst:
            inst_default = "Universidad Católica de Temuco" if i == 0 else ""
            inst = st.text_input(
                f"Institución {i+1}",
                value=inst_default,
                placeholder="Ej: Universidad Nacional Autónoma de México",
                key=f"coord_inst_{i}"
            )
        if nom.strip() and inst.strip():
            lista_coords_input.append(f"{nom.strip()} ({inst.strip()})")

    col_add, col_rem, _ = st.columns([1.2, 1.2, 3])
    with col_add:
        if st.button("➕ Agregar otro académico"):
            st.session_state.num_coords += 1
            st.rerun()
    with col_rem:
        if st.session_state.num_coords > 1:
            if st.button("➖ Quitar último"):
                st.session_state.num_coords -= 1
                st.rerun()

    st.markdown("---")
    st.markdown("**Nómina de Estudiantes Aprobados**")
    st.caption("El archivo Excel (.xlsx) o CSV debe contener exactamente las columnas: `Nombre`, `Carrera` e `Institución` (o `Institucion`).")
    archivo_est = st.file_uploader("Subir base de datos de estudiantes *", type=["xlsx", "csv"])
    invertir_apellidos = st.checkbox(
    "Si el archivo trae el nombre partido en 3 columnas (Apellido1 / Apellido2 / Nombres), reordenarlo a Nombre Apellido",
    value=True
)

    if st.button("📤 Enviar Solicitud a Revisión", type="primary"):
        if not all([nombre_curso, email_contacto, archivo_est]) or len(lista_coords_input) == 0:
            st.error("⚠️ Por favor complete los datos del curso, al menos un académico coordinador (nombre e institución) y adjunte la nómina.")
        else:
            try:
                texto_coordinadores = formatear_lista_coordinadores(lista_coords_input)

                df_est = cargar_excel_estudiantes(archivo_est, invertir_apellidos=invertir_apellidos)
                df_est = df_est.rename(columns={"Institución": "Institucion"})
                columnas_req = {"Nombre", "Carrera", "Institucion"}

                if not columnas_req.issubset(set(df_est.columns)):
                    st.error(f"⚠️ La planilla debe tener las columnas: `Nombre`, `Carrera` e `Institución`. Columnas detectadas: {list(df_est.columns)}")
                else:
                    df_est = df_est.dropna(subset=["Nombre", "Carrera", "Institucion"]).reset_index(drop=True)
                    if len(df_est) == 0:
                        st.error("⚠️ La planilla no contiene filas válidas.")
                    else:
                        with st.spinner("Registrando solicitud en la base de datos institucional..."):
                            sheet = conectar_gsheets()
                            ws_sol, ws_est = inicializar_hojas(sheet)

                            id_sol = f"COIL-{datetime.now().strftime('%Y%m%d')}-{str(uuid.uuid4())[:5].upper()}"
                            fecha_envio = obtener_fecha_chile()

                            ws_sol.append_row([
                                id_sol, fecha_envio, email_contacto.strip(), texto_coordinadores,
                                nombre_curso.strip(), int(horas), semestre, int(anio),
                                "Pendiente", "", ""
                            ])

                            filas_estudiantes = [
                                [id_sol, str(r["Nombre"]).strip(), str(r["Carrera"]).strip(), str(r["Institucion"]).strip()]
                                for _, r in df_est.iterrows()
                            ]
                            ws_est.append_rows(filas_estudiantes)

                        st.success(f"✅ ¡Solicitud **{id_sol}** enviada exitosamente con **{len(df_est)}** estudiantes! Queda en espera de aprobación por el administrador.")
            except Exception as e:
                st.error(f"⚠️ Ocurrió un error al procesar la solicitud: {e}")

# ------------------------------------------
# PESTAÑA 2: PANEL ADMINISTRADOR (MOISÉS)
# ------------------------------------------
with tab_admin:
    st.subheader("Panel de Revisión y Emisión Condicional")

    if "admin_password" not in st.secrets:
        st.warning("⚠️ Falta configurar `admin_password` en Streamlit Cloud -> Settings -> Secrets.")
        st.stop()

    clave = st.text_input("Ingrese contraseña de Administrador:", type="password")

    if clave == st.secrets["admin_password"]:
        st.success("🔓 Sesión de Administrador activa")

        plantilla = cargar_plantilla_base()
        if plantilla is None:
            st.error("⚠️ No se encontró `plantilla_base.png` (ni `.pdf`/`.jpg`) en GitHub. Súbela al repositorio para continuar.")
            st.stop()

        ancho_p, alto_p = plantilla.size

        with st.expander("⚙️ Configuración de Autoridad Firmante y Diseño del Diploma", expanded=False):
            c_dir1, c_dir2 = st.columns(2)
            with c_dir1:
                nombre_director = st.text_input("Nombre Director/a Firmante (Confirmar antes de emitir):", value="Nombre Director/a")
            with c_dir2:
                cargo_director = st.text_input("Cargo Institucional:", value="Director/a de Relaciones Internacionales\nUniversidad Católica de Temuco")

            st.markdown("**Coordenadas y Tamaños (en píxeles)**")
            g1, g2, g3, g4 = st.columns(4)
            cfg_diseno = {
                "y_nombre": g1.number_input("Eje Y Nombre", 0, alto_p, int(alto_p * 0.42), 10),
                "size_nombre": g2.number_input("Tamaño Nombre", 20, 200, 120, 2),
                "y_cuerpo": g3.number_input("Eje Y Inicio Párrafo", 0, alto_p, int(alto_p * 0.49), 10),
                "size_cuerpo": g4.number_input("Tamaño Párrafo", 15, 120, 54, 2),
                "margen_x": g1.number_input("Margen Lateral (X)", 50, 1000, 220, 10),
                "y_cierre": g2.number_input("Eje Y Frase Cierre", 0, alto_p, 1750, 10),
                "y_firma_img": g3.number_input("Eje Y Imagen Firma", 0, alto_p, 1930, 10),
                "ancho_firma": g4.number_input("Ancho Imagen Firma", 100, 1000, 320, 10),
                "y_firma_nombre": g1.number_input("Eje Y Texto Director", 0, alto_p, 2180, 10),
                "size_firma_txt": g2.number_input("Tamaño Texto Director", 14, 80, 34, 2),
                "margen_y_fecha": g3.number_input("Distancia Inferior Fecha", 30, 500, 110, 10),
                "size_fecha": g4.number_input("Tamaño Fecha", 14, 100, 42, 2),
            }

        sheet = conectar_gsheets()
        ws_sol, ws_est = inicializar_hojas(sheet)
        df_solicitudes = pd.DataFrame(ws_sol.get_all_records())
        df_estudiantes_all = pd.DataFrame(ws_est.get_all_records())

        if df_solicitudes.empty:
            st.info("No hay solicitudes registradas aún.")
        else:
            filtro_estado = st.radio("Filtrar solicitudes:", ["Pendiente", "Aprobado", "Todas"], horizontal=True)
            df_mostrar = df_solicitudes if filtro_estado == "Todas" else df_solicitudes[df_solicitudes["Estado"] == filtro_estado]

            st.dataframe(df_mostrar, use_container_width=True)

            if not df_mostrar.empty:
                id_seleccionado = st.selectbox("Seleccione una Solicitud para revisar:", df_mostrar["ID_Solicitud"].tolist())
                datos_curso = df_solicitudes[df_solicitudes["ID_Solicitud"] == id_seleccionado].iloc[0].to_dict()
                est_solicitud = df_estudiantes_all[df_estudiantes_all["ID_Solicitud"] == id_seleccionado].reset_index(drop=True)

                st.markdown("---")
                st.markdown(f"### 📋 Revisión de Solicitud: `{id_seleccionado}`")
                st.write(f"**Curso:** {datos_curso['Nombre_Curso']} | **Horas:** {datos_curso['Horas']} | **Periodo:** {datos_curso['Semestre']} {datos_curso['Anio']}")
                st.write(f"**Coordinadores:** {datos_curso['Coordinadores']}")
                st.write(f"**Correo de envío:** {datos_curso['Email_Contacto']}")

                st.markdown("**Nómina de Estudiantes (editable antes de aprobar):**")
                est_editados = st.data_editor(est_solicitud[["Nombre", "Carrera", "Institucion"]], num_rows="dynamic", use_container_width=True)

                if not est_editados.empty:
                    st.markdown("### 👀 Vista Previa del Certificado (Primer estudiante)")
                    preview = construir_diploma(
                        plantilla=plantilla,
                        datos_curso=datos_curso,
                        est=est_editados.iloc[0],
                        nombre_director=nombre_director,
                        cargo_director=cargo_director,
                        cfg=cfg_diseno
                    )
                    st.image(preview, use_container_width=True)

                    st.markdown("---")
                    incluir_academicos = st.checkbox(
                        "👨‍🏫 Incluir Constancias de Académicos Coordinadores (en carpeta `Academicos/` dentro del ZIP)",
                        value=True
                    )
                    coords_lista = parsear_coordinadores(datos_curso["Coordinadores"])
                    insts_unicas = list(dict.fromkeys([c["institucion"] for c in coords_lista]))

                    if incluir_academicos and coords_lista:
                        with st.expander("👀 Vista Previa Constancia Académico (Primer coordinador)", expanded=False):
                            preview_acad = construir_constancia_academico(
                                plantilla=plantilla,
                                datos_curso=datos_curso,
                                coord=coords_lista[0],
                                todas_instituciones=insts_unicas,
                                nombre_director=nombre_director,
                                cargo_director=cargo_director,
                                cfg=cfg_diseno
                            )
                            st.image(preview_acad, use_container_width=True)

                    st.markdown("---")
                    col_btn1, col_btn2 = st.columns(2)

                    with col_btn1:
                        if st.button("✅ APROBAR, GENERAR Y ENVIAR POR CORREO", type="primary"):
                            with st.spinner("Generando certificados PDF (Estudiantes y Académicos) y enviando correo..."):
                                buffer_zip = io.BytesIO()
                                with zipfile.ZipFile(buffer_zip, "w") as zf:
                                    for _, fila_est in est_editados.iterrows():
                                        diploma = construir_diploma(
                                            plantilla=plantilla,
                                            datos_curso=datos_curso,
                                            est=fila_est,
                                            nombre_director=nombre_director,
                                            cargo_director=cargo_director,
                                            cfg=cfg_diseno
                                        )
                                        buf_pdf = io.BytesIO()
                                        guardar_pdf_optimizado(diploma, buf_pdf)
                                        zf.writestr(f"Estudiantes/Certificado_{str(fila_est['Nombre']).strip()}.pdf", buf_pdf.getvalue())

                                    if incluir_academicos:
                                        for c in coords_lista:
                                            const = construir_constancia_academico(
                                                plantilla=plantilla,
                                                datos_curso=datos_curso,
                                                coord=c,
                                                todas_instituciones=insts_unicas,
                                                nombre_director=nombre_director,
                                                cargo_director=cargo_director,
                                                cfg=cfg_diseno
                                            )
                                            buf_pdf_a = io.BytesIO()
                                            guardar_pdf_optimizado(const, buf_pdf_a)
                                            zf.writestr(f"Academicos/Constancia_{c['nombre']}.pdf", buf_pdf_a.getvalue())

                                enviar_zip_por_correo(
                                    destinatario=datos_curso["Email_Contacto"],
                                    datos_curso=datos_curso,
                                    buffer_zip=buffer_zip,
                                    total_est=len(est_editados)
                                )

                                celda = ws_sol.find(id_seleccionado)
                                ws_sol.update_cell(celda.row, 9, "Aprobado")
                                ws_sol.update_cell(celda.row, 10, obtener_fecha_chile())
                                ws_sol.update_cell(celda.row, 11, nombre_director)

                            st.balloons()
                            st.success(f"🎉 ¡Certificados aprobados y enviados automáticamente a {datos_curso['Email_Contacto']}!")

                    with col_btn2:
                        if st.button("⬇️ Generar solo copia de respaldo (.zip)"):
                            buffer_zip_local = io.BytesIO()
                            with zipfile.ZipFile(buffer_zip_local, "w") as zf:
                                for _, fila_est in est_editados.iterrows():
                                    diploma = construir_diploma(plantilla, datos_curso, fila_est, nombre_director, cargo_director, cfg_diseno)
                                    buf_pdf = io.BytesIO()
                                    diploma.save(buf_pdf, format="PDF", resolution=300.0)
                                    zf.writestr(f"Estudiantes/Certificado_{str(fila_est['Nombre']).strip()}.pdf", buf_pdf.getvalue())
                                if incluir_academicos:
                                    for c in coords_lista:
                                        const = construir_constancia_academico(plantilla, datos_curso, c, insts_unicas, nombre_director, cargo_director, cfg_diseno)
                                        buf_pdf_a = io.BytesIO()
                                        const.save(buf_pdf_a, format="PDF", resolution=300.0)
                                        zf.writestr(f"Academicos/Constancia_{c['nombre']}.pdf", buf_pdf_a.getvalue())

                            st.download_button(
                                label="Descargar ZIP de respaldo",
                                data=buffer_zip_local.getvalue(),
                                file_name=f"Respaldo_{id_seleccionado}.zip",
                                mime="application/zip"
                            )

    elif clave != "":
        st.error("❌ Contraseña incorrecta.")

st.markdown("---")
st.markdown("<p style='text-align: center; color: gray;'>Sistema Autónomo de Certificación COIL - UCT<br>Temuco, 2026 | <b>Desarrollado por Moisés Morales</b></p>", unsafe_allow_html=True)
