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

if os.path.exists("banner.png"):
    st.image("banner.png", use_container_width=True)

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

def inicializar_hojas(sheet):
    ws_sol = sheet.worksheet("Solicitudes")
    if not ws_sol.row_values(1):
        ws_sol.append_row([
            "ID_Solicitud", "Fecha_Envio", "Email_Contacto", "Coordinadores",
            "Nombre_Curso", "Horas", "Semestre", "Anio",
            "Estado", "Fecha_Aprobacion", "Director_Firmante"
        ])
    ws_est = sheet.worksheet("Estudiantes")
    if not ws_est.row_values(1):
        ws_est.append_row(["ID_Solicitud", "Nombre", "Carrera", "Institucion"])
    return ws_sol, ws_est

def cargar_excel_estudiantes(archivo):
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
    df.columns = df.columns.str.strip()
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

def cargar_fuente(nombre_archivo, tamano):
    """Busca la fuente en mayúsculas o minúsculas; si no existe, usa fuente por defecto."""
    for ruta in (nombre_archivo, nombre_archivo.lower(), nombre_archivo.upper()):
        if os.path.exists(ruta):
            return ImageFont.truetype(ruta, tamano)
    return ImageFont.load_default(size=tamano)

# ==========================================
# 2. MOTOR DE RENDERIZADO JUSTIFICADO Y FIRMA
# ==========================================
def dibujar_parrafo_justificado(draw, segmentos, x_inicio, y_inicio, ancho_max, interlineado, fuente_reg, fuente_bold, color_texto="#222222"):
    palabras = []
    for texto, es_bold in segmentos:
        fuente = fuente_bold if es_bold else fuente_reg
        for p in texto.split(" "):
            if p != "":
                palabras.append((p, fuente))

    lineas = []
    linea_actual = []
    ancho_actual = 0
    ancho_espacio = fuente_reg.getlength(" ")

    for palabra, fuente in palabras:
        w_palabra = fuente.getlength(palabra)
        if not linea_actual:
            linea_actual.append((palabra, fuente, w_palabra))
            ancho_actual = w_palabra
        elif ancho_actual + ancho_espacio + w_palabra <= ancho_max:
            linea_actual.append((palabra, fuente, w_palabra))
            ancho_actual += ancho_espacio + w_palabra
        else:
            lineas.append(linea_actual)
            linea_actual = [(palabra, fuente, w_palabra)]
            ancho_actual = w_palabra
    if linea_actual:
        lineas.append(linea_actual)

    y_cursor = y_inicio
    for idx, linea in enumerate(lineas):
        es_ultima_linea = (idx == len(lineas) - 1)
        total_ancho_palabras = sum(item[2] for item in linea)
        num_espacios = len(linea) - 1

        if es_ultima_linea or num_espacios == 0:
            espacio = ancho_espacio
        else:
            espacio = (ancho_max - total_ancho_palabras) / num_espacios

        x_cursor = x_inicio
        for palabra, fuente, w_palabra in linea:
            draw.text((x_cursor, y_cursor), palabra, font=fuente, fill=color_texto)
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
    f_dir = cargar_fuente("CALIBRIB.TTF", cfg["size_firma_txt"])
    f_cargo = cargar_fuente("CALIBRI.TTF", max(10, cfg["size_firma_txt"] - 4))
    f_fecha = cargar_fuente("CALIBRIB.TTF", cfg["size_fecha"])

    # 1. Nombre del Estudiante (Centrado)
    draw.text(
        (ancho_img / 2, cfg["y_nombre"]),
        str(est["Nombre"]).strip().upper(),
        fill="#0070C0",
        anchor="mm",
        font=f_nombre
    )

    # 2. Cuerpo del texto justificado con negritas dinámicas
    segmentos_cuerpo = [
        ("Estudiante de la carrera de ", False),
        (str(est["Carrera"]).strip(), True),
        (" de ", False),
        (str(est["Institucion"]).strip(), True),
        (", por haber aprobado exitosamente el curso ", False),
        (f"«{datos_curso['Nombre_Curso']}»", True),
        (", desarrollado bajo la metodología Collaborative Online International Learning (COIL) durante el ", False),
        (f"{datos_curso['Semestre']} semestre de {datos_curso['Anio']}", True),
        (", con una duración total de ", False),
        (f"{datos_curso['Horas']} horas cronológicas", True),
        (", bajo
