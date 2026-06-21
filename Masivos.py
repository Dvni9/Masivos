"""Aplicación para el envío masivo de correos electrónicos personalizados."""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import smtplib
import csv 
import os
import time
from email.mime.multipart import MIMEMultipart 
from email.mime.text import MIMEText
from email.utils import formatdate, make_msgid
import openpyxl
from PIL import Image, ImageTk
import threading
import json
import ctypes
from ctypes import wintypes
import sys
import unicodedata

# API de Windows para leer formato HTML del portapapeles
try:
    OpenClipboard = ctypes.windll.user32.OpenClipboard
    OpenClipboard.argtypes = [wintypes.HWND]
    OpenClipboard.restype = wintypes.BOOL

    CloseClipboard = ctypes.windll.user32.CloseClipboard
    CloseClipboard.argtypes = []
    CloseClipboard.restype = wintypes.BOOL

    GetClipboardData = ctypes.windll.user32.GetClipboardData
    GetClipboardData.argtypes = [wintypes.UINT]
    GetClipboardData.restype = wintypes.HANDLE

    RegisterClipboardFormat = ctypes.windll.user32.RegisterClipboardFormatW
    RegisterClipboardFormat.argtypes = [wintypes.LPCWSTR]
    RegisterClipboardFormat.restype = wintypes.UINT

    GlobalLock = ctypes.windll.kernel32.GlobalLock
    GlobalLock.argtypes = [wintypes.HANDLE]
    GlobalLock.restype = ctypes.c_void_p

    GlobalUnlock = ctypes.windll.kernel32.GlobalUnlock
    GlobalUnlock.argtypes = [wintypes.HANDLE]
    GlobalUnlock.restype = wintypes.BOOL
except Exception:
    OpenClipboard = None


if getattr(sys, 'frozen', False):
    SCRIPT_DIR = os.path.dirname(sys.executable)
else:
    SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

ARCHIVO_EMAILS = os.path.join(SCRIPT_DIR, "emailMasivo.xlsx")
ARCHIVO_PLANTILLA = os.path.join(SCRIPT_DIR, "plantilla_email.json")


def configurar_tema_moderno(root):
    """
    Aplica una configuración de estilos personalizada sobre la interfaz gráfica.
    
    Establece la paleta de colores corporativa (azul/gris) y configura fuentes,
    bordes y comportamientos dinámicos de hover y selección en los elementos
    de ttk (Frames, Notebook, Treeview, Entries, Buttons y Comboboxes).
    """
    style = ttk.Style()
    style.theme_use('clam')
    
    bg_principal = "#F8FAFC"
    bg_tarjeta = "#FFFFFF"
    brand_color = "#2478BE"
    brand_dark = "#1E6099"
    accent_color = "#06B6D4"
    text_primary = "#1E293B"
    text_muted = "#64748B"
    border_color = "#E2E8F0"
    
    root.configure(bg=bg_principal)
    
    style.configure(".", background=bg_principal, foreground=text_primary, font=("Segoe UI", 10))
    style.configure("TFrame", background=bg_principal)
    
    style.configure("TNotebook", background=bg_principal, borderwidth=0)
    style.configure("TNotebook.Tab", 
                    background="#E2E8F0", 
                    foreground=text_muted, 
                    font=("Segoe UI", 10), 
                    padding=[16, 8], 
                    lightcolor="#E2E8F0", 
                    bordercolor="#E2E8F0")
    
    style.map("TNotebook.Tab",
              background=[("selected", "#FFFFFF"), ("active", "#F1F5F9")],
              foreground=[("selected", brand_color), ("active", text_primary)],
              lightcolor=[("selected", "#FFFFFF")],
              bordercolor=[("selected", "#E2E8F0")])
              
    style.configure("TLabelframe", background=bg_principal, bordercolor=border_color, borderwidth=1, relief="solid")
    style.configure("TLabelframe.Label", font=("Segoe UI", 10, "bold"), foreground=brand_color, background=bg_principal, padding=[8, 0])
    
    style.configure("TLabel", background=bg_principal, foreground=text_primary, font=("Segoe UI", 10))
    style.configure("Title.TLabel", font=("Segoe UI", 16, "bold"), foreground=brand_color, background=bg_principal)
    style.configure("Subtitle.TLabel", font=("Segoe UI", 11, "bold"), foreground=text_primary, background=bg_principal)
    style.configure("Muted.TLabel", font=("Segoe UI", 9, "italic"), foreground=text_muted, background=bg_principal)
    
    style.configure("TButton", 
                    background=brand_color, 
                    foreground="#FFFFFF", 
                    font=("Segoe UI", 10, "bold"), 
                    padding=[14, 8], 
                    borderwidth=0, 
                    relief="flat")
    style.map("TButton",
              background=[("active", brand_dark), ("disabled", "#CBD5E1")],
              foreground=[("disabled", "#94A3B8")])
              
    style.configure("Secondary.TButton", 
                    background="#FFFFFF", 
                    foreground=text_primary, 
                    font=("Segoe UI", 10), 
                    padding=[14, 8], 
                    borderwidth=1, 
                    relief="solid", 
                    bordercolor=border_color)
    style.map("Secondary.TButton",
              background=[("active", "#F1F5F9"), ("disabled", "#F8FAFC")],
              foreground=[("disabled", "#94A3B8")],
              bordercolor=[("active", "#CBD5E1")])
              
    style.configure("TCheckbutton", background=bg_principal, font=("Segoe UI", 10), foreground=text_primary)
    
    style.configure("TEntry", 
                    fieldbackground="#FFFFFF", 
                    background="#FFFFFF",
                    foreground=text_primary, 
                    bordercolor=border_color, 
                    lightcolor=border_color, 
                    darkcolor=border_color,
                    insertcolor=text_primary,
                    padding=6,
                    font=("Segoe UI", 10))
    style.map("TEntry",
              bordercolor=[("focus", brand_color), ("active", border_color)])
              
    style.configure("TCombobox",
                    fieldbackground="#FFFFFF",
                    background="#FFFFFF",
                    foreground=text_primary,
                    bordercolor=border_color,
                    arrowcolor=text_muted,
                    padding=6,
                    font=("Segoe UI", 10))
    style.map("TCombobox",
              bordercolor=[("focus", brand_color)])
    
    style.configure("Treeview", 
                    background="#FFFFFF", 
                    foreground=text_primary, 
                    rowheight=30,
                    fieldbackground="#FFFFFF", 
                    font=("Segoe UI", 10),
                    borderwidth=0)
    
    style.configure("Treeview.Heading", 
                    background="#F1F5F9", 
                    foreground=text_primary, 
                    font=("Segoe UI", 10, "bold"), 
                    padding=[0, 10],
                    borderwidth=1,
                    relief="flat")
                    
    style.map("Treeview", 
              background=[("selected", "#EEF2F6")], 
              foreground=[("selected", brand_color)])


def sanear_email(email_str):
    """
    Sanea una dirección de correo electrónico:
    - Elimina cualquier tipo de espacio en blanco (incluido \xa0).
    - Convierte 'ñ' a 'n' y letras con tildes a sus equivalentes sin tilde.
    - Elimina otros caracteres especiales no permitidos en la parte local (deja solo letras, números, '.', '_', '-', '+').
    - Codifica el dominio a Punycode (IDNA) y limpia caracteres especiales inválidos en el dominio.
    """
    if not email_str:
        return ""
    cleaned = (
        email_str.replace('\xa0', '')
        .replace(' ', '')
        .replace('\t', '')
        .replace('\n', '')
        .replace('\r', '')
        .strip()
    )
    
    if "@" in cleaned:
        local, domain = cleaned.rsplit("@", 1)
        
        # 1. Procesar parte local
        try:
            # Normalizar para separar acentos y eñes (ej: ñ -> n + tilde comb.)
            local_normalized = unicodedata.normalize('NFKD', local)
            local_ascii = local_normalized.encode('ascii', 'ignore').decode('ascii')
            # Filtrar para dejar solo caracteres alfanuméricos y los símbolos estándar de email
            local_saneada = "".join(c for c in local_ascii if c.isalnum() or c in "._-+")
        except Exception:
            local_saneada = local
            
        # 2. Procesar parte de dominio
        try:
            # Limpiar caracteres especiales inválidos en el dominio, manteniendo letras, números, guión, punto y no-ASCII
            domain_clean = "".join(c for c in domain if c.isalnum() or c in ".-" or ord(c) > 127)
            domain_ascii = domain_clean.encode('idna').decode('ascii')
            # Por seguridad extra, filtrar el resultado ASCII del dominio
            domain_saneado = "".join(c for c in domain_ascii if c.isalnum() or c in ".-")
        except Exception:
            domain_saneado = domain
            
        cleaned = f"{local_saneada}@{domain_saneado}"
        
    return cleaned


class VentanaLogin:
    """
    Gestiona la ventana modal de inicio de sesión previa al arranque de la aplicación.
    
    Permite seleccionar usuarios preconfigurados desde el archivo local 'ini.xlsx'
    o introducir de forma manual la dirección de correo y la contraseña SMTP.
    """

    def __init__(self, root, es_cambio=False):
        self.root = root
        self.es_cambio = es_cambio 
        self.servidor = None  
        self.email_usuario = None

        self.ventana = tk.Toplevel(root)
        self.ventana.title("Envío Masivo de Correos")
        self.ventana.configure(bg="#F8FAFC")
        self.ventana.resizable(False, False)
        
        self.ventana.grab_set()  

        icon_path = os.path.join(getattr(sys, '_MEIPASS', SCRIPT_DIR), "logoMas.ico")
        if os.path.exists(icon_path):
            try:
                self.ventana.iconbitmap(icon_path)
            except Exception:
                try:
                    img = Image.open(icon_path)
                    photo = ImageTk.PhotoImage(img)
                    self.ventana.iconphoto(True, photo)
                except Exception:
                    pass

        self.usuarios = {}
        archivo_ini = os.path.join(SCRIPT_DIR, "ini.xlsx")
        if os.path.exists(archivo_ini):
            try:
                wb = openpyxl.load_workbook(archivo_ini)
                sheet = wb.active
                rows = list(sheet.iter_rows(values_only=True))
                if len(rows) > 1:
                    headers = [str(h).strip().lower() if h else "" for h in rows[0]]
                    col_nombre = None
                    col_correo = None
                    col_pass = None
                    col_host = None
                    col_user = None
                    for idx, header in enumerate(headers):
                        if header in ["nombre", "name", "contacto", "contact"] or (("nombre" in header or "contacto" in header) and "fecha" not in header and "último" not in header and "ultimo" not in header):
                            col_nombre = idx
                        elif "correo" in header or "email" in header or "correo_1" in header or "correo1" in header:
                            col_correo = idx
                        elif "contrase" in header or "pass" in header:
                            col_pass = idx
                        elif "servidor" in header or "host" in header or "smtp" in header:
                            col_host = idx
                        elif "usuario" in header or "login" in header or "user" in header:
                            col_user = idx
                    
                    if col_nombre is not None and col_correo is not None and col_pass is not None:
                        for row in rows[1:]:
                            max_col = max(col_nombre, col_correo, col_pass)
                            if col_host is not None:
                                max_col = max(max_col, col_host)
                            if col_user is not None:
                                max_col = max(max_col, col_user)
                            if len(row) > max_col:
                                name = str(row[col_nombre]).strip() if row[col_nombre] is not None else ""
                                email = str(row[col_correo]).strip() if row[col_correo] is not None else ""
                                passwd = str(row[col_pass]).strip() if row[col_pass] is not None else ""
                                host = str(row[col_host]).strip() if col_host is not None and row[col_host] is not None else ""
                                user = str(row[col_user]).strip() if col_user is not None and row[col_user] is not None else ""
                                if name and email and passwd:
                                    self.usuarios[name] = (email, passwd, host, user)
                
                if not self.usuarios:
                    messagebox.showwarning(
                        "Advertencia de Configuración",
                        f"El archivo 'ini.xlsx' fue encontrado en:\n{archivo_ini}\n\nPero no se pudieron cargar usuarios válidos. Verifica las columnas de Nombre, Correo y Contraseña.",
                        parent=self.ventana
                    )
            except Exception as e:
                messagebox.showerror(
                    "Error de Configuración",
                    f"Se encontró el archivo 'ini.xlsx' pero ocurrió un error al intentar abrirlo:\n{e}",
                    parent=self.ventana
                )
        else:
            messagebox.showwarning(
                "Archivo 'ini.xlsx' No Encontrado",
                f"No se encontró el archivo de configuración 'ini.xlsx' en:\n{SCRIPT_DIR}\n\nPor favor, asegúrate de colocar 'ini.xlsx' en la misma carpeta para poder seleccionar usuarios en la app.",
                parent=self.ventana
            )

        if self.usuarios:
            self.ventana.geometry("400x150")
        else:
            self.ventana.geometry("400x190")

        self.ventana.update_idletasks()
        
        w = 400
        h = 150 if self.usuarios else 190
        x = (self.ventana.winfo_screenwidth() // 2) - (w // 2)
        y = (self.ventana.winfo_screenheight() // 2) - (h // 2)
        self.ventana.geometry(f"+{x}+{y}")

        frame = ttk.Frame(self.ventana, padding=20)
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(1, weight=1)

        if self.usuarios:
            ttk.Label(frame, text="Usuario:").grid(row=0, column=0, sticky="w", pady=8, padx=5)
            valores = ["Seleccionar usuario ->"] + list(self.usuarios.keys())
            self.combo_usuario = ttk.Combobox(frame, values=valores, state="readonly", width=30)
            self.combo_usuario.grid(row=0, column=1, pady=8, padx=5, sticky="ew")
            self.combo_usuario.current(0)  

            self.btn_login = ttk.Button(frame, text="Conectar", command=self.intentar_login)
            self.btn_login.grid(row=1, column=0, columnspan=2, pady=15, sticky="ew")
        else:
            ttk.Label(frame, text="Email:").grid(row=0, column=0, sticky="w", pady=6, padx=5)
            self.entrada_email = ttk.Entry(frame, width=30)
            self.entrada_email.grid(row=0, column=1, pady=6, padx=5, sticky="ew")

            ttk.Label(frame, text="Contraseña:").grid(row=1, column=0, sticky="w", pady=6, padx=5)
            self.entrada_pass = ttk.Entry(frame, width=30, show="*")
            self.entrada_pass.grid(row=1, column=1, pady=6, padx=5, sticky="ew")

            self.btn_login = ttk.Button(frame, text="Conectar", command=self.intentar_login)
            self.btn_login.grid(row=2, column=0, columnspan=2, pady=15, sticky="ew")

        self.ventana.protocol("WM_DELETE_WINDOW", self.al_cerrar)

    def intentar_login(self):
        host_config = ""
        user_login = ""
        if self.usuarios:
            usuario_sel = self.combo_usuario.get()
            if not usuario_sel or usuario_sel == "Seleccionar usuario ->":
                messagebox.showwarning("Aviso", "Selecciona primero un usuario", parent=self.ventana)
                return
            datos_usr = self.usuarios[usuario_sel]
            email = datos_usr[0]
            passwd = datos_usr[1]
            host_config = datos_usr[2] if len(datos_usr) > 2 else ""
            user_login = datos_usr[3] if len(datos_usr) > 3 else ""
        else:
            email = self.entrada_email.get().strip()
            passwd = self.entrada_pass.get().strip()

        if email:
            email = email.replace('\xa0', '').replace(' ', '').strip()
        if user_login:
            user_login = user_login.replace('\xa0', '').replace(' ', '').strip()
        if passwd:
            passwd = passwd.replace('\xa0', ' ').strip()
            passwd_no_spaces = passwd.replace(' ', '')
            if len(passwd_no_spaces) == 16 and passwd_no_spaces.isalpha():
                passwd = passwd_no_spaces

        if not email or not passwd:
            messagebox.showwarning("Aviso", "¡Rellena los campos primero!", parent=self.ventana)
            return

        email_lower = email.lower()
        if host_config:
            smtp_server = host_config
        elif any(dom in email_lower for dom in ["outlook.", "hotmail.", "live.", "office365.", "msn."]):
            smtp_server = "smtp.office365.com"
        else:
            smtp_server = "smtp.gmail.com"

        try:
            servidor = smtplib.SMTP(smtp_server, 587)
            servidor.ehlo()
            servidor.starttls()
            
            login_username = user_login if user_login else email
            servidor.login(login_username, passwd)

            self.email_usuario = email
            self.passwd_usuario = passwd
            self.host_usuario = host_config
            self.user_usuario = user_login
            
            try:
                servidor.quit()
            except Exception:
                pass
                
            self.ventana.destroy()

        except smtplib.SMTPAuthenticationError:
            messagebox.showerror("Error", "Credenciales incorrectas.", parent=self.ventana)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo conectar:\n{e}", parent=self.ventana) 

    def al_cerrar(self):
        if self.es_cambio:
            self.ventana.destroy()
        else:
            self.root.destroy()


class AppCongresos:
    """
    Clase principal que coordina el panel de control y las pestañas de envío de correos masivos.
    """

    def __init__(self, root, email_login=None, passwd_login=None, host_login=None, user_login=None):
        self.root = root
        self.email_remitente = email_login
        self.passwd_remitente = passwd_login
        self.host_remitente = host_login
        self.user_remitente = user_login
        self.root.title("Envío de Correos Masivos")
        self.root.state('zoomed')
        self.root.geometry("850x660")
        
        self.root.pack_propagate(False)
        
        self.frame_estado = ttk.Frame(self.root, padding=(10, 5))
        self.frame_estado.pack(fill="x", side="bottom")
        
        self.lbl_usuario_activo = ttk.Label(self.frame_estado, text=f"Conectado como: {self.email_remitente}", style="Muted.TLabel")
        self.lbl_usuario_activo.pack(side="left")
        
        self.btn_cambiar_cuenta = ttk.Button(self.frame_estado, text="Cambiar de Cuenta", command=self.cambiar_de_cuenta, style="Secondary.TButton")
        self.btn_cambiar_cuenta.pack(side="right")
        
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=10, pady=10)
        
        self.tab_bd = ttk.Frame(self.notebook)
        self.tab_email = ttk.Frame(self.notebook)
        self.tab_copia = ttk.Frame(self.notebook)
        
        self.notebook.add(self.tab_bd, text="Base de Datos")
        self.notebook.add(self.tab_email, text="Enviar Email")
        self.notebook.add(self.tab_copia, text="Copia")
        
        self.lista_checkbox_vars = {}
        self.nombre_separado = False
        
        self.ruta_bd_actual = ARCHIVO_EMAILS
        self.nombre_bd_actual = os.path.basename(ARCHIVO_EMAILS)
        
        self.enviando_masivo = False
        self.cancelar_envio = False
        
        self.nombre_separado = self.verificar_nombre_separado()
        self.correos_separados = self.verificar_correos_separados()
        
        self.montar_bd()
        self.montar_formulario_email()
        self.montar_pestana_copia()

        self.root.protocol("WM_DELETE_WINDOW", self.guardar_plantilla_y_cerrar)
        
    def detectar_columnas(self, headers):
        """
        Deduce el índice numérico de las columnas Nombre y Correo en base a las cabeceras.
        """
        col_n = None
        col_nom = None
        col_ape = None
        col_car = None
        col_emp = None
        col_cor = None
        
        for idx, h in enumerate(headers):
            h_clean = str(h).strip().lower() if h else ""
            if h_clean in ["n", "id", "id_contacto", "numero", "número", "nº", "num"]:
                col_n = idx
            elif h_clean in ["nombre", "name", "contacto", "contact"] or (("nombre" in h_clean or "contacto" in h_clean) and "fecha" not in h_clean and "último" not in h_clean and "ultimo" not in h_clean):
                col_nom = idx
            elif "apellido" in h_clean or "surname" in h_clean:
                col_ape = idx
            elif "cargo" in h_clean or "puesto" in h_clean or "position" in h_clean or "role" in h_clean:
                col_car = idx
            elif "empresa" in h_clean or "company" in h_clean or "compañía" in h_clean:
                col_emp = idx
            elif "correo" in h_clean or "email" in h_clean or "mail" in h_clean or "correo_1" in h_clean or "correo1" in h_clean:
                col_cor = idx

        # Fallbacks automáticos si no se detectan cabeceras claras
        if col_nom is None:
            col_nom = 0
        if col_cor is None:
            col_cor = 1 if len(headers) > 1 else 0

        return col_n, col_nom, col_ape, col_car, col_emp, col_cor

    def conectar_smtp(self):
        email_lower = self.email_remitente.lower()
        if self.host_remitente:
            smtp_server = self.host_remitente
        elif any(dom in email_lower for dom in ["outlook.", "hotmail.", "live.", "office365.", "msn."]):
            smtp_server = "smtp.office365.com"
        else:
            smtp_server = "smtp.gmail.com"
            
        servidor = smtplib.SMTP(smtp_server, 587)
        servidor.ehlo()
        servidor.starttls()
        
        login_username = self.user_remitente if self.user_remitente else self.email_remitente
        servidor.login(login_username, self.passwd_remitente)
        return servidor

    def leer_contactos_de_ruta(self, ruta):
        contactos = []
        if not os.path.exists(ruta):
            return contactos
            
        if ruta.lower().endswith(".csv"):
            contenido_rows = []
            try:
                with open(ruta, "r", newline="", encoding="utf-8-sig") as csv_f:
                    line = csv_f.readline()
                    delim = ","
                    if ";" in line:
                        delim = ";"
                    elif "\t" in line:
                        delim = "\t"
                    csv_f.seek(0)
                    reader = csv.reader(csv_f, delimiter=delim)
                    contenido_rows = list(reader)
            except UnicodeDecodeError:
                try:
                    with open(ruta, "r", newline="", encoding="latin-1") as csv_f:
                        line = csv_f.readline()
                        delim = ","
                        if ";" in line:
                            delim = ";"
                        elif "\t" in line:
                            delim = "\t"
                        csv_f.seek(0)
                        reader = csv.reader(csv_f, delimiter=delim)
                        contenido_rows = list(reader)
                except Exception as e:
                    print("Error leyendo CSV (latin-1):", e)
                    return contactos
            except Exception as e:
                print("Error leyendo CSV (utf-8):", e)
                return contactos

            if not contenido_rows:
                return contactos

            headers = [str(h).strip().lower() for h in contenido_rows[0]]
            _, col_nombre, _, _, _, col_correo = self.detectar_columnas(headers)

            col_enviado = None
            for idx, h in enumerate(headers):
                if str(h).strip().lower() == "enviado":
                    col_enviado = idx
                    break

            for idx, row in enumerate(contenido_rows[1:], start=2):
                if not row or not any(row):
                    continue
                
                def val_row(idx_col, default=""):
                    if idx_col is not None and idx_col < len(row) and row[idx_col] is not None:
                        return str(row[idx_col]).strip()
                    return default

                contactos.append({
                    "Nombre": val_row(col_nombre),
                    "Correo": val_row(col_correo),
                    "Enviado": val_row(col_enviado) if col_enviado is not None else "",
                    "RowIndex": idx
                })

        else:
            try:
                wb = openpyxl.load_workbook(ruta)
                hoja = wb.active
                rows = list(hoja.iter_rows(values_only=True))
                if len(rows) > 0:
                    cabeceras = [str(celda).lower().strip() if celda else "" for celda in rows[0]]
                    _, col_nombre, _, _, _, col_correo = self.detectar_columnas(cabeceras)
                    
                    col_enviado = None
                    for idx, h in enumerate(cabeceras):
                        if str(h).strip().lower() == "enviado":
                            col_enviado = idx
                            break

                    for idx, fila in enumerate(rows[1:], start=2):
                        if not any(fila): continue
                        
                        def val_cell(idx_col, default=""):
                            if idx_col is not None and idx_col < len(fila) and fila[idx_col] is not None:
                                return str(fila[idx_col]).strip()
                            return default
                            
                        contactos.append({
                            "Nombre": val_cell(col_nombre),
                            "Correo": val_cell(col_correo),
                            "Enviado": val_cell(col_enviado) if col_enviado is not None else "",
                            "RowIndex": idx
                        })
            except Exception as e:
                print("Error leyendo Excel:", e)
        return contactos
                
    def guardar_contactos_a_ruta(self, ruta, contactos):
        if ruta.lower().endswith(".csv"):
            delim = ";"
            if os.path.exists(ruta):
                try:
                    with open(ruta, "r", encoding="utf-8") as f:
                        line = f.readline()
                        if "," in line:
                            delim = ","
                        elif "\t" in line:
                            delim = "\t"
                except Exception:
                    pass
            
            try:
                with open(ruta, "w", newline="", encoding="utf-8-sig") as csv_f:
                    writer = csv.writer(csv_f, delimiter=delim)
                    writer.writerow(["Nombre", "Correo"])
                    for d in contactos:
                        writer.writerow([
                            d.get("Nombre", ""),
                            d.get("Correo", "")
                        ])
            except Exception as e:
                print("Error escribiendo CSV:", e)
                raise e
        else:
            try:
                wb = openpyxl.Workbook()
                sheet = wb.active
                sheet.title = "Contactos"
                sheet.append(["Nombre", "Correo"])
                for d in contactos:
                    sheet.append([
                        d.get("Nombre", ""),
                        d.get("Correo", "")
                    ])
                wb.save(ruta)
            except Exception as e:
                print("Error escribiendo Excel:", e)
                raise e

    def agregar_contacto_a_global(self, d):
        if not os.path.exists(ARCHIVO_EMAILS):
            try:
                self.guardar_contactos_a_ruta(ARCHIVO_EMAILS, [])
            except Exception:
                pass

        try:
            contactos_maestros = self.leer_contactos_de_ruta(ARCHIVO_EMAILS)
            contactos_existentes = []
            for row in contactos_maestros:
                contactos_existentes.append(row.get("Correo", "").lower().strip())

            key_new = d.get("Correo", "").lower().strip()

            if key_new not in contactos_existentes:
                nuevo_contacto = {
                    "Nombre": d.get("Nombre", ""),
                    "Correo": d.get("Correo", "")
                }
                contactos_maestros.append(nuevo_contacto)
                self.guardar_contactos_a_ruta(ARCHIVO_EMAILS, contactos_maestros)
        except Exception as e:
            print("Error al guardar en el Excel maestro de segundo plano:", e)

    def montar_bd(self):
        self.lbl_bd = ttk.Label(self.tab_bd, text="Base de datos: " + self.nombre_bd_actual, style="Title.TLabel")
        self.lbl_bd.pack(pady=15)
        
        columnas = ("Nombre", "Correo")
        
        frame_tabla = ttk.Frame(self.tab_bd)
        frame_tabla.pack(fill="both", expand=True, padx=20, pady=10)
        
        frame_tabla.rowconfigure(0, weight=1)
        frame_tabla.columnconfigure(0, weight=1)
        
        self.tabla = ttk.Treeview(frame_tabla, columns=columnas, show="headings", height=8)
        scrollbar_y = ttk.Scrollbar(frame_tabla, orient="vertical", command=self.tabla.yview)
        scrollbar_x = ttk.Scrollbar(frame_tabla, orient="horizontal", command=self.tabla.xview)
        self.tabla.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)
        
        for col in columnas:
            self.tabla.heading(col, text=col)
            if col == "Correo":
                self.tabla.column(col, width=320, anchor="w", stretch=False)
            else:
                self.tabla.column(col, width=180, anchor="w", stretch=False)
            
        self.tabla.grid(row=0, column=0, sticky="nsew")
        scrollbar_y.grid(row=0, column=1, sticky="ns")
        scrollbar_x.grid(row=1, column=0, sticky="ew")
        
        frame_botones = ttk.Frame(self.tab_bd)
        frame_botones.pack(pady=15)
        
        btn_cargar = ttk.Button(frame_botones, text="Refrescar Tabla", command=self.cargar_csv_prueba, style="Secondary.TButton")
        btn_cargar.pack(side="left", padx=8)
        
        btn_importar = ttk.Button(frame_botones, text="Importar Excel/CSV", command=self.importar_excel)
        btn_importar.pack(side="left", padx=8)
        
        self.tabla.bind("<<TreeviewSelect>>", self.al_seleccionar_fila)

        self.cargar_csv_prueba()

    def cargar_csv_prueba(self):
        if hasattr(self, 'lbl_bd'):
            self.lbl_bd.config(text="Base de datos: " + self.nombre_bd_actual)

        for item in self.tabla.get_children():
            self.tabla.delete(item)
            
        if not os.path.exists(self.ruta_bd_actual):
            if self.ruta_bd_actual == ARCHIVO_EMAILS:
                try:
                    self.guardar_contactos_a_ruta(ARCHIVO_EMAILS, [])
                except Exception as e:
                    print("Error creando emailMasivo.xlsx vacío:", e)
                messagebox.showinfo("Aviso, no se ha detectado ningún Excel", "Se ha creado emailMasivo.xlsx vacío en la carpeta.")
            self.actualizar_contactos_totales()
            return
            
        try:
            # Leer todas las columnas y filas del Excel/CSV dinámicamente
            if self.ruta_bd_actual.lower().endswith(".csv"):
                import csv
                contenido_rows = []
                try:
                    with open(self.ruta_bd_actual, "r", newline="", encoding="utf-8-sig") as csv_f:
                        line = csv_f.readline()
                        delim = ","
                        if ";" in line: delim = ";"
                        elif "\t" in line: delim = "\t"
                        csv_f.seek(0)
                        reader = csv.reader(csv_f, delimiter=delim)
                        contenido_rows = list(reader)
                except UnicodeDecodeError:
                    with open(self.ruta_bd_actual, "r", newline="", encoding="latin-1") as csv_f:
                        line = csv_f.readline()
                        delim = ","
                        if ";" in line: delim = ";"
                        elif "\t" in line: delim = "\t"
                        csv_f.seek(0)
                        reader = csv.reader(csv_f, delimiter=delim)
                        contenido_rows = list(reader)
                
                if not contenido_rows:
                    return
                headers = [str(h).strip() for h in contenido_rows[0]]
                filas_datos = contenido_rows[1:]
            else:
                wb = openpyxl.load_workbook(self.ruta_bd_actual)
                hoja = wb.active
                rows = list(hoja.iter_rows(values_only=True))
                if not rows:
                    return
                headers = [str(h).strip() if h is not None else "" for h in rows[0]]
                filas_datos = rows[1:]

            # Detectar índices de columnas permitidas: Nombre/Contacto, el siguiente a la derecha (apellidos), y Correo(s)
            headers_lower = [h.lower().strip() for h in headers]
            
            col_nombre = -1
            for idx, h in enumerate(headers_lower):
                if h in ["nombre", "name", "contacto", "contact"]:
                    col_nombre = idx
                    break
            if col_nombre == -1:
                for idx, h in enumerate(headers_lower):
                    if ("nombre" in h or "contacto" in h) and "fecha" not in h and "último" not in h and "ultimo" not in h:
                        col_nombre = idx
                        break
            if col_nombre == -1:
                col_nombre = 0
                
            col_correo = -1
            for idx, h in enumerate(headers_lower):
                if h in ["correo", "email", "mail", "correo_1", "correo1"]:
                    col_correo = idx
                    break
            if col_correo == -1:
                for idx, h in enumerate(headers_lower):
                    if "correo" in h or "email" in h or "mail" in h or "correo_1" in h or "correo1" in h:
                        col_correo = idx
                        break
            if col_correo == -1:
                col_correo = 1 if len(headers) > 1 else 0

            indices_permitidos = []
            if 0 <= col_nombre < len(headers):
                indices_permitidos.append(col_nombre)
                col_apellidos = col_nombre + 1
                if col_apellidos < len(headers):
                    header_apellidos = headers[col_apellidos]
                    # Solo incluimos la columna de la derecha si está vacía (columna de apellidos generada)
                    if header_apellidos is None or str(header_apellidos).strip() == "":
                        if col_apellidos not in indices_permitidos:
                            indices_permitidos.append(col_apellidos)
            
            if 0 <= col_correo < len(headers):
                for idx in range(col_correo, len(headers)):
                    if idx not in indices_permitidos:
                        indices_permitidos.append(idx)
            
            indices_permitidos.sort()

            # Generar nombres únicos para cabeceras del Treeview (si están vacías) filtrados
            tree_headers = []
            for idx in indices_permitidos:
                h = headers[idx]
                if h == "":
                    tree_headers.append(f"Columna_{idx+1}")
                else:
                    tree_headers.append(h)
            
            # Configurar dinámicamente las columnas del Treeview
            self.tabla["columns"] = tree_headers
            for i, col_name in enumerate(tree_headers):
                self.tabla.heading(col_name, text=col_name)
                orig_idx = indices_permitidos[i]
                
                if orig_idx >= col_correo:
                    self.tabla.column(col_name, width=320, anchor="w", stretch=False)
                elif orig_idx == col_nombre or orig_idx == col_nombre + 1:
                    self.tabla.column(col_name, width=180, anchor="w", stretch=False)
                else:
                    self.tabla.column(col_name, width=120, anchor="w", stretch=False)

            for fila in filas_datos:
                if not fila or not any(cell is not None for cell in fila):
                    continue
                valores = []
                for idx in indices_permitidos:
                    val = str(fila[idx]).strip() if idx < len(fila) and fila[idx] is not None else ""
                    valores.append(val)
                self.tabla.insert("", "end", values=valores)
                
            if hasattr(self, 'actualizar_controles_excel'):
                self.actualizar_controles_excel()
            self.actualizar_contactos_totales()
        except Exception as e:
            print("Error cargando contactos dinámicamente:", e)

    def importar_excel(self):
        ruta = filedialog.askopenfilename(
            title="Selecciona archivo de contactos", 
            filetypes=[
                ("Archivos compatibles", "*.xlsx *.xls *.csv"),
                ("Archivos Excel", "*.xlsx *.xls"), 
                ("Archivos CSV", "*.csv"),
                ("Todos los archivos", "*.*")
            ]
        )
        if not ruta: return
        
        try:
            contactos_maestros = self.leer_contactos_de_ruta(ARCHIVO_EMAILS)
            contactos_existentes_dict = {}
            for d in contactos_maestros:
                key_ex = d.get("Correo", "").lower().strip()
                if key_ex:
                    contactos_existentes_dict[key_ex] = d

            nuevos_contactos = self.leer_contactos_de_ruta(ruta)
            datos_importados_count = 0

            for c in nuevos_contactos:
                key_val = c.get("Correo", "").lower().strip()
                if not key_val:
                    continue
                    
                if key_val not in contactos_existentes_dict:
                    nuevo_d = {
                        "Nombre": c.get("Nombre", ""),
                        "Correo": c.get("Correo", "")
                    }
                    contactos_existentes_dict[key_val] = nuevo_d
                    datos_importados_count += 1

            self.guardar_contactos_a_ruta(ARCHIVO_EMAILS, list(contactos_existentes_dict.values()))
                
            self.ruta_bd_actual = ruta
            self.nombre_bd_actual = os.path.basename(ruta)
            
            self.cargar_csv_prueba()
            
            messagebox.showinfo("Éxito", f"Importación finalizada. Se añadieron {datos_importados_count} contactos nuevos a emailMasivo.xlsx. Ahora trabajas con {self.nombre_bd_actual}.")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo importar el archivo:\n{e}")

    def montar_formulario_email(self):
        # Banner de Estado del Envío Masivo
        self.frame_estado_envio = tk.Frame(self.tab_email, bg="#EFF6FF", bd=1, relief="solid", highlightbackground="#DBEAFE", highlightthickness=1)
        self.frame_estado_envio.pack(padx=25, pady=(10, 5), fill="x")
        
        self.lbl_estado_envio = tk.Label(
            self.frame_estado_envio, 
            text="Estado: Inactivo (Listo para enviar)", 
            font=("Segoe UI", 10, "bold"), 
            bg="#EFF6FF", 
            fg="#1E40AF", 
            anchor="w", 
            padx=15, 
            pady=8
        )
        self.lbl_estado_envio.pack(fill="x")

        # Banner de Archivo Activo
        self.frame_archivo_activo = tk.Frame(self.tab_email, bg="#EFF6FF", bd=1, relief="solid", highlightbackground="#DBEAFE", highlightthickness=1)
        self.frame_archivo_activo.pack(padx=25, pady=(0, 5), fill="x")
        
        self.lbl_info_excel = tk.Label(
            self.frame_archivo_activo, 
            text=f"Archivo activo: {self.nombre_bd_actual}", 
            font=("Segoe UI", 10, "bold"), 
            bg="#EFF6FF", 
            fg="#1E40AF", 
            anchor="w", 
            padx=15, 
            pady=8
        )
        self.lbl_info_excel.pack(fill="x")

        # Configuración de Envío Masivo (Control de Flujo)
        frame_flow = ttk.LabelFrame(self.tab_email, text="Configuración de Tanda Masiva (Antispam)", padding=[15, 10])
        frame_flow.pack(padx=25, pady=5, fill="x")
        frame_flow.columnconfigure(1, weight=1)
        frame_flow.columnconfigure(3, weight=1)
        frame_flow.columnconfigure(5, weight=1)

        # Contactos totales y advertencia en row=0
        ttk.Label(frame_flow, text="Contactos totales:").grid(row=0, column=0, pady=4, padx=10, sticky="e")
        self.lbl_contactos_totales = ttk.Label(frame_flow, text="0", font=("Segoe UI", 10, "bold"), foreground="#2478BE")
        self.lbl_contactos_totales.grid(row=0, column=1, pady=4, padx=10, sticky="w")

        # Advertencia en rojo arriba del límite de máximos
        self.lbl_advertencia_max = ttk.Label(
            frame_flow, 
            text="No pasarse de 300 excepto permiso explícito.\nEs importante acordarse de que en el momento de que pones a alguien en copia, este límite baja drásticamente, ya que cuentan como correo enviado.\nEj: Si marcas una persona en copia, el límite será de 150, si pones a 2, será de 100…", 
            font=("Segoe UI", 9, "bold"), 
            foreground="#DC2626",
            justify="left"
        )
        self.lbl_advertencia_max.grid(row=0, column=4, columnspan=2, pady=4, padx=10, sticky="w")

        # Configuración de tanda en row=1
        ttk.Label(frame_flow, text="Emails por tanda:").grid(row=1, column=0, pady=4, padx=10, sticky="e")
        self.entry_batch_size = ttk.Entry(frame_flow, width=15)
        self.entry_batch_size.grid(row=1, column=1, pady=4, padx=10, sticky="w")
        self.entry_batch_size.insert(0, "75")

        ttk.Label(frame_flow, text="Tiempo espera (mins):").grid(row=1, column=2, pady=4, padx=10, sticky="e")
        self.entry_cooldown_mins = ttk.Entry(frame_flow, width=15)
        self.entry_cooldown_mins.grid(row=1, column=3, pady=4, padx=10, sticky="w")
        self.entry_cooldown_mins.insert(0, "40")

        ttk.Label(frame_flow, text="Límite máximo:").grid(row=1, column=4, pady=4, padx=10, sticky="e")
        self.entry_max_emails = ttk.Entry(frame_flow, width=15)
        self.entry_max_emails.grid(row=1, column=5, pady=4, padx=10, sticky="w")
        self.entry_max_emails.insert(0, "300")

        lbl_nota_flow = ttk.Label(frame_flow, text="Nota: La app puede estar minimizada, pero no se puede cerrar el portátil ni suspender el equipo, dejar la pantalla encendida.", style="Muted.TLabel")
        lbl_nota_flow.grid(row=2, column=0, columnspan=6, pady=(4, 0), padx=10, sticky="w")

        # Botones de Acción
        frame_btn = ttk.Frame(self.tab_email)
        frame_btn.pack(pady=10)
        
        self.btn_masivo = ttk.Button(frame_btn, text="Iniciar Envío Masivo", command=self.enviar_masivo)
        self.btn_masivo.pack(side="left", padx=8)

        self.btn_cancelar_masivo = ttk.Button(frame_btn, text="Cancelar Envío Masivo", command=self.cancelar_envio_masivo, state="disabled", style="Secondary.TButton")
        self.btn_cancelar_masivo.pack(side="left", padx=8)

        self.btn_separar = ttk.Button(frame_btn, text="Separar Nombre", command=self.ejecutar_separar_nombre)
        self.btn_separar.pack(side="left", padx=8)

        self.btn_separar_correos = ttk.Button(frame_btn, text="Separar Correos", command=self.ejecutar_separar_correos)
        self.btn_separar_correos.pack(side="left", padx=8)

        # Personalización del Email
        frame_custom = ttk.LabelFrame(self.tab_email, text="Personalización del Email", padding=[20, 15])
        frame_custom.pack(padx=25, pady=5, fill="both", expand=True)
        frame_custom.columnconfigure(1, weight=1)

        ttk.Label(frame_custom, text="Asunto:").grid(row=0, column=0, pady=6, padx=10, sticky="w")
        self.entry_asunto = ttk.Entry(frame_custom, width=50)
        self.entry_asunto.grid(row=0, column=1, pady=6, padx=10, sticky="ew")

        # Formato (Con o sin marco)
        ttk.Label(frame_custom, text="Formato:").grid(row=1, column=0, pady=6, padx=10, sticky="w")
        frame_radio = ttk.Frame(frame_custom)
        frame_radio.grid(row=1, column=1, pady=6, padx=10, sticky="w")
        
        self.var_formato_email = tk.StringVar(value="marco")
        self.rad_marco = ttk.Radiobutton(frame_radio, text="Diseño con marco", variable=self.var_formato_email, value="marco")
        self.rad_marco.pack(side="left", padx=(0, 15))
        
        self.rad_normal = ttk.Radiobutton(frame_radio, text="Texto sin marco", variable=self.var_formato_email, value="normal")
        self.rad_normal.pack(side="left")

        lbl_greeting_preview = ttk.Label(frame_custom, text="Buenas [nombre],", font=("Segoe UI", 10), foreground="#2478BE")
        lbl_greeting_preview.grid(row=2, column=1, pady=(6, 0), padx=10, sticky="w")

        # Cuerpo central con botón de enlace y de examinar Word
        frame_cuerpo_header = ttk.Frame(frame_custom)
        frame_cuerpo_header.grid(row=3, column=0, pady=4, padx=10, sticky="nw")
        ttk.Label(frame_cuerpo_header, text="Cuerpo central:").pack(anchor="w")
        btn_link_cuerpo = ttk.Button(frame_cuerpo_header, text="🔗 Enlace", width=15, style="Secondary.TButton", 
                                     command=lambda: self.insertar_hipervinculo(self.text_cuerpo))
        btn_link_cuerpo.pack(anchor="w", pady=(5, 0), fill="x")
        btn_word_cuerpo = ttk.Button(frame_cuerpo_header, text="📂 Examinar Word", width=15, style="Secondary.TButton", 
                                     command=self.cargar_word_cuerpo)
        btn_word_cuerpo.pack(anchor="w", pady=(5, 0), fill="x")

        self.text_cuerpo = tk.Text(frame_custom, height=5, width=50, wrap="word",
                                   font=("Segoe UI", 10), bg="#FFFFFF", fg="#1E293B",
                                   relief="solid", bd=1, highlightthickness=1,
                                   highlightbackground="#E2E8F0", highlightcolor="#2478BE",
                                   padx=8, pady=8)
        self.text_cuerpo.grid(row=3, column=1, pady=6, padx=10, sticky="ew")

        # Firma con botón de enlace
        frame_firma_header = ttk.Frame(frame_custom)
        frame_firma_header.grid(row=4, column=0, pady=4, padx=10, sticky="nw")
        ttk.Label(frame_firma_header, text="Firma:").pack(anchor="w")
        btn_link_firma = ttk.Button(frame_firma_header, text="🔗 Enlace", width=8, style="Secondary.TButton", 
                                    command=lambda: self.insertar_hipervinculo(self.text_firma))
        btn_link_firma.pack(anchor="w", pady=(5, 0))

        self.text_firma = tk.Text(frame_custom, height=3, width=50, wrap="word",
                                  font=("Segoe UI", 10), bg="#FFFFFF", fg="#1E293B",
                                  relief="solid", bd=1, highlightthickness=1,
                                  highlightbackground="#E2E8F0", highlightcolor="#2478BE",
                                  padx=8, pady=8)
        self.text_firma.grid(row=4, column=1, pady=6, padx=10, sticky="ew")

        self.cargar_plantilla_usuario()
        
        # Vincular pegado de HTML desde portapapeles
        self.vincular_pegar_html(self.text_cuerpo)
        self.vincular_pegar_html(self.text_firma)

        self.actualizar_controles_excel()
        self.actualizar_contactos_totales()

    def insertar_hipervinculo(self, text_widget):
        try:
            texto_sel = text_widget.get(tk.SEL_FIRST, tk.SEL_LAST)
        except tk.TclError:
            texto_sel = ""

        from tkinter import simpledialog
        url = simpledialog.askstring(
            "Insertar Enlace", 
            f"Introduce la dirección web (URL) para el texto seleccionado '{texto_sel}':" if texto_sel else "Introduce la dirección web (URL):",
            parent=self.root
        )
        if not url:
            return

        if not url.startswith("http://") and not url.startswith("https://"):
            url = "https://" + url

        if texto_sel:
            text_widget.delete(tk.SEL_FIRST, tk.SEL_LAST)
            text_widget.insert(tk.INSERT, f'<a href="{url}" style="color: #2478BE; font-weight: bold;">{texto_sel}</a>')
        else:
            texto_mostrar = simpledialog.askstring(
                "Texto a mostrar",
                "Introduce el texto clickeable (ej. 'haz clic aquí'):",
                parent=self.root
            )
            if not texto_mostrar:
                texto_mostrar = url
            text_widget.insert(tk.INSERT, f'<a href="{url}" style="color: #2478BE; font-weight: bold;">{texto_mostrar}</a>')

    def vincular_pegar_html(self, text_widget):
        text_widget.bind("<Control-v>", lambda e: self.pegar_html_portapapeles(text_widget))
        text_widget.bind("<Control-V>", lambda e: self.pegar_html_portapapeles(text_widget))
        text_widget.bind("<Shift-Insert>", lambda e: self.pegar_html_portapapeles(text_widget))

    def pegar_html_portapapeles(self, text_widget):
        html_data = self.obtener_html_portapapeles_os()
        if html_data:
            fragment = self.extraer_fragmento_html(html_data)
            if fragment:
                try:
                    text_widget.delete(tk.SEL_FIRST, tk.SEL_LAST)
                except tk.TclError:
                    pass
                text_widget.insert(tk.INSERT, fragment)
                return "break"
        return None

    def obtener_html_portapapeles_os(self):
        if not OpenClipboard:
            return None
        CF_HTML = RegisterClipboardFormat("HTML Format")
        if not CF_HTML:
            return None
            
        if not OpenClipboard(None):
            return None
            
        try:
            handle = GetClipboardData(CF_HTML)
            if not handle:
                return None
                
            ptr = GlobalLock(handle)
            if not ptr:
                return None
                
            try:
                data = ctypes.c_char_p(ptr).value
                if data:
                    return data.decode("utf-8", errors="ignore")
            finally:
                GlobalUnlock(handle)
        finally:
            CloseClipboard()
        return None

    def extraer_fragmento_html(self, html_str):
        if not html_str:
            return None
        start_marker = "<!--StartFragment-->"
        end_marker = "<!--EndFragment-->"
        start_idx = html_str.find(start_marker)
        end_idx = html_str.find(end_marker)
        if start_idx != -1 and end_idx != -1:
            return html_str[start_idx + len(start_marker):end_idx].strip()
        return html_str.strip()

    def crear_mensaje(self, nombre, email_dest, asunto, cuerpo_base, firma, diseno_mode="marco"):
        """
        Construye un mensaje de correo electrónico multipart (MIME) con diseño responsivo.
        """
        msg = MIMEMultipart('alternative')
        msg['From'] = sanear_email(self.email_remitente)
        msg['To'] = sanear_email(email_dest)
        
        emails_cc = self.obtener_emails_cc()
        if emails_cc:
            emails_cc_saneados = [sanear_email(cc) for cc in emails_cc if cc.strip()]
            msg['Cc'] = ", ".join(emails_cc_saneados)
            
        msg['Subject'] = asunto
        msg['Date'] = formatdate(localtime=True)
        
        domain = self.email_remitente.split('@')[-1] if '@' in self.email_remitente else 'gmail.com'
        msg['Message-ID'] = make_msgid(domain=domain)
        msg['MIME-Version'] = '1.0'

        # Texto alternativo plano
        cuerpo_plain = f"Buenas {nombre},\n\n{cuerpo_base}\n\n{firma}"
        part_plain = MIMEText(cuerpo_plain, 'plain', 'utf-8')
        msg.attach(part_plain)

        # Convertir saltos de línea de texto a saltos HTML <br> para la versión de correo HTML
        cuerpo_html_val = cuerpo_base.replace('\n', '<br>')
        firma_html_val = firma.replace('\n', '<br>')

        if diseno_mode == "marco":
            # Diseño HTML responsivo premium (Con marco)
            cuerpo_html = f"""<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <style>
    body {{
      font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
      background-color: #F8FAFC;
      margin: 0;
      padding: 0;
      -webkit-font-smoothing: antialiased;
    }}
    .container {{
      max-width: 600px;
      margin: 40px auto;
      background: #FFFFFF;
      border-radius: 12px;
      box-shadow: 0 4px 15px rgba(0,0,0,0.03);
      border: 1px solid #E2E8F0;
      overflow: hidden;
    }}
    .header {{
      background: linear-gradient(135deg, #2478BE, #06B6D4);
      padding: 24px;
      text-align: center;
      color: #FFFFFF;
    }}
    .header h1 {{
      margin: 0;
      font-size: 20px;
      font-weight: 700;
    }}
    .content {{
      padding: 30px;
      color: #1E293B;
      line-height: 1.6;
    }}
    .greeting {{
      font-size: 16px;
      font-weight: normal;
      margin-bottom: 15px;
    }}
    .message {{
      font-size: 15px;
      margin-bottom: 25px;
      white-space: pre-wrap;
    }}
    .signature {{
      font-size: 14px;
      color: #64748B;
      border-top: 1px solid #E2E8F0;
      padding-top: 15px;
      margin-top: 25px;
      white-space: pre-wrap;
    }}
  </style>
</head>
<body>
  <div class="container">
    <div class="header">
      <h1>{asunto}</h1>
    </div>
    <div class="content">
      <div class="greeting">Buenas {nombre},</div>
      <div class="message">{cuerpo_html_val}</div>
      <div class="signature">{firma_html_val}</div>
    </div>
  </div>
</body>
</html>
"""
        else:
            # Diseño HTML simple de texto corrido (Sin marco / Plain text email style)
            cuerpo_html = f"""<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <style>
    body {{
      font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
      color: #1E293B;
      line-height: 1.6;
      background-color: #ffffff;
      margin: 0;
      padding: 20px;
    }}
    .greeting {{
      font-size: 16px;
      font-weight: normal;
      margin-bottom: 15px;
    }}
    .message {{
      font-size: 15px;
      margin-bottom: 25px;
      white-space: pre-wrap;
    }}
    .signature {{
      font-size: 14px;
      color: #64748B;
      border-top: 1px solid #E2E8F0;
      padding-top: 15px;
      margin-top: 25px;
      white-space: pre-wrap;
    }}
  </style>
</head>
<body>
  <div class="greeting">Buenas {nombre},</div>
  <div class="message">{cuerpo_html_val}</div>
  <div class="signature">{firma_html_val}</div>
</body>
</html>
"""

        part_html = MIMEText(cuerpo_html, 'html', 'utf-8')
        msg.attach(part_html)

        return msg

    def enviar_masivo(self):
        if not self.nombre_separado:
            messagebox.showwarning("Envío bloqueado", "Debes separar el nombre y apellidos primero pulsando el botón 'Separar Nombre' en esta misma pestaña para poder enviar correos.")
            return

        if not self.correos_separados:
            messagebox.showwarning("Envío bloqueado", "Debes separar los correos primero pulsando el botón 'Separar Correos' en esta misma pestaña para poder enviar correos.")
            return

        if not os.path.exists(self.ruta_bd_actual):
            messagebox.showerror("Error", f"No existe el archivo {self.nombre_bd_actual}")
            return
            
        try:
            batch_size = int(self.entry_batch_size.get().strip())
            if batch_size <= 0:
                raise ValueError()
        except ValueError:
            messagebox.showerror("Error de entrada", "La cantidad de correos por tanda debe ser un número entero positivo.")
            return

        try:
            cooldown_mins = float(self.entry_cooldown_mins.get().strip())
            if cooldown_mins < 0:
                raise ValueError()
        except ValueError:
            messagebox.showerror("Error de entrada", "El tiempo de espera debe ser un número positivo (puede tener decimales).")
            return

        try:
            max_emails_str = self.entry_max_emails.get().strip()
            if max_emails_str:
                max_emails = int(max_emails_str)
                if max_emails < 0:
                    raise ValueError()
        except ValueError:
            messagebox.showerror("Error de entrada", "El límite máximo de correos debe ser un número entero positivo.")
            return
            
        if not messagebox.askyesno("Confirmar", "¿Seguro que quieres iniciar el envío masivo?"):
            return
            
        asunto = self.entry_asunto.get().strip()
        cuerpo_base = self.text_cuerpo.get("1.0", tk.END).strip()
        firma = self.text_firma.get("1.0", tk.END).strip()
        formato = self.var_formato_email.get()

        self.btn_masivo.config(state="disabled")
        self.btn_cancelar_masivo.config(state="normal")
        self.entry_batch_size.config(state="disabled")
        self.entry_cooldown_mins.config(state="disabled")
        if hasattr(self, 'entry_max_emails'):
            self.entry_max_emails.config(state="disabled")
        
        self.enviando_masivo = True
        self.cancelar_envio = False
        
        hilo = threading.Thread(
            target=self._hilo_enviar_masivo, 
            args=(asunto, cuerpo_base, firma, batch_size, cooldown_mins, formato), 
            daemon=True
        )
        hilo.start()

    def obtener_contactos_para_envio(self):
        contactos = []
        if not os.path.exists(self.ruta_bd_actual):
            return contactos
            
        try:
            if self.ruta_bd_actual.lower().endswith(".csv"):
                import csv
                contenido_rows = []
                try:
                    with open(self.ruta_bd_actual, "r", newline="", encoding="utf-8-sig") as csv_f:
                        line = csv_f.readline()
                        delim = ","
                        if ";" in line: delim = ";"
                        elif "\t" in line: delim = "\t"
                        csv_f.seek(0)
                        reader = csv.reader(csv_f, delimiter=delim)
                        contenido_rows = list(reader)
                except UnicodeDecodeError:
                    with open(self.ruta_bd_actual, "r", newline="", encoding="latin-1") as csv_f:
                        line = csv_f.readline()
                        delim = ","
                        if ";" in line: delim = ";"
                        elif "\t" in line: delim = "\t"
                        csv_f.seek(0)
                        reader = csv.reader(csv_f, delimiter=delim)
                        contenido_rows = list(reader)
                
                if not contenido_rows:
                    return contactos
                headers = [str(h).lower().strip() for h in contenido_rows[0]]
                filas_datos = contenido_rows[1:]
                
                col_enviado = -1
                for idx, h in enumerate(headers):
                    if h == "enviado":
                        col_enviado = idx
                        break
            else:
                wb = openpyxl.load_workbook(self.ruta_bd_actual)
                hoja = wb.active
                rows = list(hoja.iter_rows(values_only=True))
                if not rows:
                    return contactos
                headers = [str(h).lower().strip() if h else "" for h in rows[0]]
                filas_datos = rows[1:]
                
                col_enviado = -1
                for idx, h in enumerate(headers):
                    if h == "enviado":
                        col_enviado = idx
                        break

            # Detectar columna Nombre
            col_nombre = 0
            for idx, h in enumerate(headers):
                if h in ["nombre", "name", "contacto", "contact"] or (("nombre" in h or "contacto" in h) and "fecha" not in h and "último" not in h and "ultimo" not in h):
                    col_nombre = idx
                    break
                    
            # Detectar primera columna Correo
            col_correo = 1
            for idx, h in enumerate(headers):
                if "correo" in h or "email" in h or "correo_1" in h or "correo1" in h:
                    col_correo = idx
                    break

            for r_idx, fila in enumerate(filas_datos, start=2):
                if not fila or not any(cell is not None for cell in fila):
                    continue
                
                if col_enviado != -1 and col_enviado < len(fila):
                    if str(fila[col_enviado]).strip().lower() == "sí":
                        continue
                
                nombre = str(fila[col_nombre]).strip() if col_nombre < len(fila) and fila[col_nombre] is not None else ""
                
                emails = []
                for c_idx in range(col_correo, len(fila)):
                    if c_idx == col_enviado:
                        continue
                    if c_idx < len(fila):
                        val = str(fila[c_idx]).strip() if fila[c_idx] is not None else ""
                        if val and "@" in val:
                            emails.append(val)
                        
                for email in emails:
                    contactos.append({
                        "Nombre": nombre,
                        "Correo": email,
                        "RowIndex": r_idx
                    })
        except Exception as e:
            print("Error al obtener contactos para envío:", e)
            
        return contactos

    def _hilo_enviar_masivo(self, asunto, cuerpo_base, firma, batch_size, cooldown_mins, formato):
        servidor = None
        total_enviados_actual = 0
        try:
            try:
                max_emails_str = self.entry_max_emails.get().strip()
                max_emails = int(max_emails_str) if max_emails_str else None
                if max_emails is not None and max_emails <= 0:
                    max_emails = None
            except ValueError:
                max_emails = None

            filas = []
            if os.path.exists(self.ruta_bd_actual):
                filas = self.obtener_contactos_para_envio()
                
            filas_validas = [f for f in filas if f.get("Correo", "").strip()]
            total_total = len(filas_validas)
            
            if not filas_validas:
                self.root.after(0, lambda: messagebox.showwarning("Aviso", "No hay destinatarios con correos válidos pendientes para enviar."))
                return

            limite_alcanzado = False
            idx = 0
            while idx < total_total and not self.cancelar_envio:
                if max_emails is not None and total_enviados_actual >= max_emails:
                    limite_alcanzado = True
                    break

                self.actualizar_ui_estado("Conectando al servidor SMTP para tanda...")
                servidor = self.conectar_smtp()
                
                batch_sent = 0
                while batch_sent < batch_size and idx < total_total and not self.cancelar_envio:
                    if max_emails is not None and total_enviados_actual >= max_emails:
                        limite_alcanzado = True
                        break

                    fila = filas_validas[idx]
                    email_dest = fila.get("Correo", "").strip()
                    nombre = fila.get("Nombre", "").strip()
                    row_index = fila.get("RowIndex")
                    
                    msg = self.crear_mensaje(nombre, email_dest, asunto, cuerpo_base, firma, formato)
                    servidor.send_message(msg)
                    
                    if row_index is not None:
                        self.registrar_enviado_en_archivo(self.ruta_bd_actual, row_index, email_dest)
                    
                    total_enviados_actual += 1
                    if max_emails is not None and total_enviados_actual >= max_emails:
                        limite_alcanzado = True
                    batch_sent += 1
                    idx += 1
                    
                    self.actualizar_ui_estado(
                        f"Enviando... Tanda actual: {batch_sent}/{batch_size} (Total enviados: {total_enviados_actual}/{total_total})"
                    )
                    
                    if batch_sent < batch_size and idx < total_total and not self.cancelar_envio:
                        if limite_alcanzado:
                            break
                        time.sleep(1.5)
                
                try:
                    servidor.quit()
                    servidor = None
                except Exception:
                    pass
                
                if limite_alcanzado:
                    break
                
                if idx < total_total and not self.cancelar_envio and not limite_alcanzado:
                    cooldown_seconds = int(cooldown_mins * 60)
                    while cooldown_seconds > 0 and not self.cancelar_envio:
                        mins, secs = divmod(cooldown_seconds, 60)
                        self.actualizar_ui_estado(
                            f"Espera de Cooldown (Enviados: {total_enviados_actual}/{total_total}) - Próxima tanda en: {mins:02d}m {secs:02d}s"
                        )
                        time.sleep(1)
                        cooldown_seconds -= 1
            
            if limite_alcanzado:
                self.reproducir_ping()
                self.actualizar_ui_estado(f"Límite alcanzado. Se enviaron {total_enviados_actual} correos.")
                self.root.after(0, lambda: messagebox.showinfo("Límite Alcanzado", f"Se ha alcanzado el límite máximo de {max_emails} correos.\nSe enviaron {total_enviados_actual} correos con éxito."))
            elif self.cancelar_envio:
                self.actualizar_ui_estado(f"Cancelado. Se enviaron {total_enviados_actual} correos en total.")
                self.root.after(0, lambda: messagebox.showinfo("Cancelado", f"El envío se canceló. Se enviaron {total_enviados_actual} correos en total."))
            else:
                self.reproducir_ping()
                self.actualizar_ui_estado(f"Completado. Enviados {total_enviados_actual}/{total_total} correos.")
                self.root.after(0, lambda: messagebox.showinfo("Envío Masivo", f"Se han enviado {total_enviados_actual} correos electrónicos con éxito."))
        except Exception as e:
            self.actualizar_ui_estado(f"Error en el envío: {e}")
            self.root.after(0, lambda err=e: messagebox.showerror("Error", f"Fallo durante el envío masivo:\n{err}"))
        finally:
            if servidor:
                try:
                    servidor.quit()
                except Exception:
                    pass
            self.enviando_masivo = False
            self.root.after(0, self.restaurar_botones_envio)

    def cancelar_envio_masivo(self):
        if hasattr(self, 'enviando_masivo') and self.enviando_masivo:
            if messagebox.askyesno("Confirmar", "¿Seguro que quieres cancelar el envío masivo restante?"):
                self.cancelar_envio = True
                self.actualizar_ui_estado("Cancelando envío masivo...")

    def actualizar_ui_estado(self, texto):
        self.root.after(0, lambda: self.lbl_estado_envio.config(text=f"Estado: {texto}"))

    def restaurar_botones_envio(self):
        self.btn_masivo.config(state="normal")
        self.btn_cancelar_masivo.config(state="disabled")
        self.entry_batch_size.config(state="normal")
        self.entry_cooldown_mins.config(state="normal")
        if hasattr(self, 'entry_max_emails'):
            self.entry_max_emails.config(state="normal")

    def reproducir_ping(self):
        try:
            import winsound
            import time
            winsound.Beep(1200, 120)
            time.sleep(0.05)
            winsound.Beep(1500, 120)
            time.sleep(0.05)
            winsound.Beep(1800, 250)
        except Exception:
            try:
                import winsound
                winsound.MessageBeep()
            except Exception:
                pass

    def mostrar_dialogo_reintentar(self, titulo, mensaje):
        result = [None]
        event = threading.Event()
        def ask():
            res = messagebox.askretrycancel(titulo, mensaje)
            result[0] = res
            event.set()
        self.root.after(0, ask)
        event.wait()
        return result[0]

    def registrar_enviado_en_archivo(self, ruta_file, row_index, email_dest):
        while True:
            try:
                if ruta_file.lower().endswith((".xlsx", ".xls")):
                    wb = openpyxl.load_workbook(ruta_file)
                    hoja = wb.active
                    
                    headers = [str(cell.value).strip() if cell.value is not None else "" for cell in hoja[1]]
                    col_enviado = -1
                    for idx, h in enumerate(headers):
                        if h.lower() == "enviado":
                            col_enviado = idx + 1
                            break
                    if col_enviado == -1:
                        col_enviado = len(headers) + 1
                        hoja.cell(row=1, column=col_enviado, value="Enviado")
                    
                    hoja.cell(row=row_index, column=col_enviado, value="Sí")
                    wb.save(ruta_file)
                    wb.close()
                else:
                    delim = ";"
                    if os.path.exists(ruta_file):
                        try:
                            with open(ruta_file, "r", encoding="utf-8") as f:
                                line = f.readline()
                                if "," in line:
                                    delim = ","
                                elif "\t" in line:
                                    delim = "\t"
                        except Exception:
                            pass
                    
                    contenido_rows = []
                    try:
                        with open(ruta_file, "r", newline="", encoding="utf-8-sig") as csv_f:
                            reader = csv.reader(csv_f, delimiter=delim)
                            contenido_rows = list(reader)
                    except UnicodeDecodeError:
                        with open(ruta_file, "r", newline="", encoding="latin-1") as csv_f:
                            reader = csv.reader(csv_f, delimiter=delim)
                            contenido_rows = list(reader)
                    
                    if contenido_rows:
                        headers = [str(h).strip() for h in contenido_rows[0]]
                        col_enviado = -1
                        for idx, h in enumerate(headers):
                            if h.lower() == "enviado":
                                col_enviado = idx
                                break
                        if col_enviado == -1:
                            col_enviado = len(headers)
                            contenido_rows[0].append("Enviado")
                        
                        for r_idx in range(1, len(contenido_rows)):
                            while len(contenido_rows[r_idx]) < len(contenido_rows[0]):
                                contenido_rows[r_idx].append("")
                        
                        if row_index - 1 < len(contenido_rows):
                            contenido_rows[row_index - 1][col_enviado] = "Sí"
                            
                        with open(ruta_file, "w", newline="", encoding="utf-8-sig") as csv_f:
                            writer = csv.writer(csv_f, delimiter=delim)
                            writer.writerows(contenido_rows)
                break
            except PermissionError:
                titulo = "Archivo Bloqueado"
                mensaje = f"El archivo '{os.path.basename(ruta_file)}' está abierto por otro programa (como Excel).\n\nPor favor, ciérrelo y haga clic en Reintentar para continuar con el envío masivo."
                reintentar = self.mostrar_dialogo_reintentar(titulo, mensaje)
                if not reintentar:
                    raise Exception("El usuario canceló el guardado del archivo de contactos por estar bloqueado.")

    def al_seleccionar_fila(self, evento):
        pass

    def cargar_word_cuerpo(self):
        """
        Permite al usuario seleccionar un documento de Word (.docx) y cargar su contenido
        de texto en el cuerpo del correo.
        """
        ruta = filedialog.askopenfilename(
            title="Seleccionar documento de Word",
            filetypes=[
                ("Documentos de Word", "*.docx"),
                ("Todos los archivos", "*.*")
            ]
        )
        if not ruta:
            return
            
        try:
            import docx
            doc = docx.Document(ruta)
            parrafos = [p.text for p in doc.paragraphs]
            texto_completo = "\n".join(parrafos)
            
            self.text_cuerpo.delete("1.0", tk.END)
            self.text_cuerpo.insert("1.0", texto_completo.strip())
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo leer el archivo Word:\n{e}")

    def verificar_nombre_separado(self):
        if not os.path.exists(self.ruta_bd_actual):
            return False
        try:
            if self.ruta_bd_actual.lower().endswith(".csv"):
                import csv
                try:
                    with open(self.ruta_bd_actual, "r", newline="", encoding="utf-8-sig") as csv_f:
                        first_row = next(csv.reader(csv_f), None)
                except UnicodeDecodeError:
                    with open(self.ruta_bd_actual, "r", newline="", encoding="latin-1") as csv_f:
                        first_row = next(csv.reader(csv_f), None)
            else:
                wb = openpyxl.load_workbook(self.ruta_bd_actual)
                hoja = wb.active
                first_row = next(hoja.iter_rows(values_only=True), None)
                
            if not first_row:
                return False
                
            col_nombre = -1
            for idx, cell in enumerate(first_row):
                if cell:
                    c_lower = str(cell).lower().strip()
                    if c_lower in ["nombre", "name", "contacto", "contact"] or (("nombre" in c_lower or "contacto" in c_lower) and "fecha" not in c_lower and "último" not in c_lower and "ultimo" not in c_lower):
                        col_nombre = idx
                        break
            if col_nombre != -1 and col_nombre + 1 < len(first_row):
                next_cell = first_row[col_nombre + 1]
                if next_cell is None or str(next_cell).strip() == "":
                    return True
        except Exception:
            pass
        return False

    def verificar_correos_separados(self):
        if not os.path.exists(self.ruta_bd_actual):
            return True
        if self.ruta_bd_actual.lower().endswith(".csv"):
            return True
        try:
            wb = openpyxl.load_workbook(self.ruta_bd_actual)
            hoja = wb.active
            rows = list(hoja.iter_rows(values_only=True))
            if not rows:
                return True
            
            first_row = rows[0]
            headers = [str(h).lower().strip() if h else "" for h in first_row]
            col_correo = -1
            for idx, h in enumerate(headers):
                if "correo" in h or "email" in h or "correo_1" in h or "correo1" in h:
                    col_correo = idx
                    break
            
            if col_correo == -1:
                return True
                
            # Check if there are other email headers to the right
            for idx in range(col_correo + 1, len(headers)):
                h = headers[idx]
                if "correo" in h or "email" in h:
                    return False
                    
            # Check if there are any actual @ values to the right of col_correo in any data row
            for fila in rows[1:]:
                for c_idx in range(col_correo + 1, len(fila)):
                    val = str(fila[c_idx]).strip() if fila[c_idx] is not None else ""
                    if val and "@" in val:
                        return False
            
            # Check if there are multiple emails inside any single email cell (separated by ;, spaces, etc.)
            import re
            for fila in rows[1:]:
                for c_idx in range(col_correo, len(fila)):
                    val = str(fila[c_idx]).strip() if fila[c_idx] is not None else ""
                    if val:
                        tokens = [t for t in re.split(r'[;,\s\n\r]+', val) if t.strip() and "@" in t]
                        if len(tokens) > 1:
                            return False
        except Exception:
            pass
        return True

    def actualizar_controles_excel(self):
        self.nombre_separado = self.verificar_nombre_separado()
        self.correos_separados = self.verificar_correos_separados()
        if hasattr(self, 'btn_separar'):
            if self.nombre_separado:
                self.btn_separar.config(state="disabled")
            else:
                self.btn_separar.config(state="normal")
        if hasattr(self, 'btn_separar_correos'):
            if self.nombre_separado and not self.correos_separados:
                self.btn_separar_correos.config(state="normal")
            else:
                self.btn_separar_correos.config(state="disabled")

    def actualizar_contactos_totales(self):
        if hasattr(self, 'lbl_contactos_totales') and self.lbl_contactos_totales.winfo_exists():
            count = 0
            if os.path.exists(self.ruta_bd_actual):
                try:
                    if self.ruta_bd_actual.lower().endswith(".csv"):
                        import csv
                        try:
                            with open(self.ruta_bd_actual, "r", newline="", encoding="utf-8-sig") as csv_f:
                                reader = csv.reader(csv_f)
                                filas = list(reader)
                        except UnicodeDecodeError:
                            with open(self.ruta_bd_actual, "r", newline="", encoding="latin-1") as csv_f:
                                reader = csv.reader(csv_f)
                                filas = list(reader)
                        # Count data rows that are not entirely empty
                        data_rows = [f for f in filas[1:] if f and any(str(cell).strip() for cell in f if cell is not None)]
                        count = len(data_rows)
                    else:
                        wb = openpyxl.load_workbook(self.ruta_bd_actual, read_only=True)
                        hoja = wb.active
                        first_row = True
                        for row in hoja.iter_rows(values_only=True):
                            if first_row:
                                first_row = False
                                continue
                            if any(cell is not None and str(cell).strip() != "" for cell in row):
                                count += 1
                except Exception as e:
                    print("Error counting total rows:", e)
            self.lbl_contactos_totales.config(text=str(count))

    def ejecutar_separar_nombre(self):
        if not os.path.exists(self.ruta_bd_actual):
            messagebox.showerror("Error", "No existe o no se ha cargado ninguna base de datos activa.")
            return
            
        if self.ruta_bd_actual.lower().endswith(".csv"):
            messagebox.showwarning("Aviso", "Esta operación solo está disponible para archivos Excel (.xlsx). Por favor, importa un Excel primero.")
            return
            
        try:
            wb = openpyxl.load_workbook(self.ruta_bd_actual)
            hoja = wb.active
            rows = list(hoja.iter_rows(values_only=True))
            if not rows:
                messagebox.showwarning("Aviso", "El archivo Excel está vacío.")
                return
                
            first_row = rows[0]
            col_nombre = -1
            for idx, cell in enumerate(first_row):
                if cell:
                    c_lower = str(cell).lower().strip()
                    if c_lower in ["nombre", "name", "contacto", "contact"] or (("nombre" in c_lower or "contacto" in c_lower) and "fecha" not in c_lower and "último" not in c_lower and "ultimo" not in c_lower):
                        col_nombre = idx
                        break
                    
            if col_nombre == -1:
                messagebox.showerror("Error", "No se encontró ninguna columna que contenga 'Nombre' o 'Contacto' en la cabecera.")
                return
                
            # Verificar si ya está separado
            if col_nombre + 1 < len(first_row):
                next_cell = first_row[col_nombre + 1]
                if next_cell is None or str(next_cell).strip() == "":
                    messagebox.showinfo("Información", "La columna de nombre ya se encuentra separada.")
                    return
            
            nuevas_filas = []
            
            # Cabecera: Insertar columna vacía
            cabecera_original = list(first_row)
            cabecera_nueva = cabecera_original[:col_nombre+1] + [""] + cabecera_original[col_nombre+1:]
            nuevas_filas.append(cabecera_nueva)
            
            # Procesar datos
            for fila in rows[1:]:
                fila_lista = list(fila)
                while len(fila_lista) < len(first_row):
                    fila_lista.append(None)
                    
                nombre_completo = str(fila_lista[col_nombre]).strip() if fila_lista[col_nombre] is not None else ""
                partes = nombre_completo.split(" ", 1)
                primer_nombre = partes[0]
                resto_nombre = partes[1] if len(partes) > 1 else ""
                
                fila_nueva = fila_lista[:col_nombre] + [primer_nombre, resto_nombre] + fila_lista[col_nombre+1:]
                nuevas_filas.append(fila_nueva)
                
            hoja.delete_rows(1, hoja.max_row + 1)
            for r in nuevas_filas:
                hoja.append(r)
                
            wb.save(self.ruta_bd_actual)
            
            # Refrescar
            self.nombre_separado = True
            self.actualizar_controles_excel()
            self.cargar_csv_prueba()
            
            messagebox.showinfo("Éxito", "Columna de nombre separada correctamente. Se ha insertado la columna de apellidos a la derecha.")
        except Exception as e:
            messagebox.showerror("Error", f"Ocurrió un error al separar el nombre:\n{e}")

    def ejecutar_separar_correos(self):
        if not os.path.exists(self.ruta_bd_actual):
            messagebox.showerror("Error", "No existe o no se ha cargado ninguna base de datos activa.")
            return
            
        if self.ruta_bd_actual.lower().endswith(".csv"):
            messagebox.showwarning("Aviso", "Esta operación solo está disponible para archivos Excel (.xlsx). Por favor, importa un Excel primero.")
            return
            
        if not self.nombre_separado:
            messagebox.showwarning("Aviso", "Debes separar el nombre primero.")
            return
            
        try:
            wb = openpyxl.load_workbook(self.ruta_bd_actual)
            hoja = wb.active
            rows = list(hoja.iter_rows(values_only=True))
            if not rows:
                messagebox.showwarning("Aviso", "El archivo Excel está vacío.")
                return
                
            first_row = rows[0]
            headers = [str(h).lower().strip() if h else "" for h in first_row]
            
            # Detectar primera columna Correo
            col_correo = -1
            for idx, h in enumerate(headers):
                if "correo" in h or "email" in h or "correo_1" in h or "correo1" in h:
                    col_correo = idx
                    break
                    
            if col_correo == -1:
                messagebox.showerror("Error", "No se encontró ninguna columna de correo en la cabecera.")
                return
                
            # Verificar si ya está separado
            ya_separado = self.verificar_correos_separados()
                            
            if ya_separado:
                messagebox.showinfo("Información", "Los correos ya se encuentran separados.")
                return
                
            nuevas_filas = []
            
            # Cabecera: solo hasta col_correo
            cabecera_original = list(first_row)
            cabecera_nueva = cabecera_original[:col_correo+1]
            nuevas_filas.append(cabecera_nueva)
            
            # Procesar datos
            import re
            for fila in rows[1:]:
                fila_lista = list(fila)
                while len(fila_lista) < len(first_row):
                    fila_lista.append(None)
                    
                prefix = fila_lista[:col_correo]
                
                # Extraer todos los correos válidos a partir de col_correo (y dividirlos por comas, punto y coma, espacios)
                emails = []
                for c_idx in range(col_correo, len(fila_lista)):
                    val = str(fila_lista[c_idx]).strip() if fila_lista[c_idx] is not None else ""
                    if val:
                        tokens = re.split(r'[;,\s\n\r]+', val)
                        for token in tokens:
                            token_clean = token.strip()
                            if token_clean and "@" in token_clean:
                                emails.append(token_clean)
                                
                if not emails:
                    original_val = fila_lista[col_correo] if col_correo < len(fila_lista) else None
                    nuevas_filas.append(prefix + [original_val])
                else:
                    for email in emails:
                        nuevas_filas.append(prefix + [email])
                        
            # Eliminar y reescribir
            hoja.delete_rows(1, hoja.max_row + 1)
            for r in nuevas_filas:
                hoja.append(r)
                
            wb.save(self.ruta_bd_actual)
            
            # Refrescar
            self.correos_separados = True
            self.actualizar_controles_excel()
            self.cargar_csv_prueba()
            
            messagebox.showinfo("Éxito", "Correos separados correctamente en filas individuales. Se han eliminado las columnas de correos adicionales.")
        except Exception as e:
            messagebox.showerror("Error", f"Ocurrió un error al separar los correos:\n{e}")

    def montar_pestana_copia(self):
        lbl_info = ttk.Label(self.tab_copia, text="Seleccione los usuarios a poner en copia (CC) en los correos enviados:", style="Subtitle.TLabel")
        lbl_info.pack(anchor="w", padx=20, pady=15)
        
        frame_acciones = ttk.Frame(self.tab_copia)
        frame_acciones.pack(fill="x", padx=20, pady=5)
        
        self.var_seleccionar_todos = tk.BooleanVar(value=False)
        self.chk_todos = ttk.Checkbutton(frame_acciones, text="Seleccionar todos", variable=self.var_seleccionar_todos, command=self.toggle_seleccionar_todos)
        self.chk_todos.pack(side="left")

        frame_lista_outer = ttk.Frame(self.tab_copia, style="TLabelframe")
        frame_lista_outer.pack(fill="both", expand=True, padx=20, pady=15)
        
        canvas = tk.Canvas(frame_lista_outer, borderwidth=0, highlightthickness=0, bg="#F8FAFC")
        scrollbar = ttk.Scrollbar(frame_lista_outer, orient="vertical", command=canvas.yview)
        self.frame_scrollable = ttk.Frame(canvas)
        
        self.frame_scrollable.bind(
            "<Configure>",
            lambda e: canvas.configure(
                scrollregion=canvas.bbox("all")
            )
        )
        
        canvas.create_window((0, 0), window=self.frame_scrollable, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        self.cargar_check_usuarios()

    def cargar_usuarios_ini(self):
        usuarios_ini = []
        archivo_ini = os.path.join(SCRIPT_DIR, "ini.xlsx")
        if os.path.exists(archivo_ini):
            try:
                wb = openpyxl.load_workbook(archivo_ini)
                sheet = wb.active
                rows = list(sheet.iter_rows(values_only=True))
                if len(rows) > 1:
                    headers = [str(h).strip().lower() if h else "" for h in rows[0]]
                    col_nombre = None
                    col_correo = None
                    for idx, header in enumerate(headers):
                        if header in ["nombre", "name", "contacto", "contact"] or (("nombre" in header or "contacto" in header) and "fecha" not in header and "último" not in header and "ultimo" not in header):
                            col_nombre = idx
                        elif "correo" in header or "email" in header or "correo_1" in header or "correo1" in header:
                            col_correo = idx
                    
                    if col_nombre is not None and col_correo is not None:
                        for row in rows[1:]:
                            max_col = max(col_nombre, col_correo)
                            if len(row) > max_col:
                                name = str(row[col_nombre]).strip() if row[col_nombre] is not None else ""
                                email = str(row[col_correo]).strip() if row[col_correo] is not None else ""
                                if name and email:
                                    usuarios_ini.append((name, email))
            except Exception as e:
                print("Error cargando usuarios en pestaña Copia:", e)
        return usuarios_ini

    def cargar_check_usuarios(self):
        for widget in self.frame_scrollable.winfo_children():
            widget.destroy()
            
        self.lista_checkbox_vars.clear()
        
        usuarios = self.cargar_usuarios_ini()
        
        remitente_clean = self.email_remitente.strip() if self.email_remitente else ""
        remitente_lower = remitente_clean.lower()
        
        if remitente_clean:
            sender_in_list = False
            for name, email in usuarios:
                if email and email.lower().strip() == remitente_lower:
                    sender_in_list = True
                    break
            if not sender_in_list:
                usuarios.insert(0, ("Tú (Remitente)", remitente_clean))
                
        if not usuarios:
            lbl_vacio = ttk.Label(self.frame_scrollable, text="No se encontraron usuarios.", font=("", 10, "italic"))
            lbl_vacio.pack(padx=10, pady=10)
            return
            
        for name, email in usuarios:
            email_clean = email.strip() if email else ""
            if not email_clean:
                continue
                
            var = tk.BooleanVar(value=False)
            self.lista_checkbox_vars[email_clean] = var
            
            frame_row = ttk.Frame(self.frame_scrollable)
            frame_row.pack(fill="x", anchor="w", pady=3, padx=10)
            
            chk = ttk.Checkbutton(frame_row, text=f"{name} ({email_clean})", variable=var)
            chk.pack(side="left")

    def toggle_seleccionar_todos(self):
        val = self.var_seleccionar_todos.get()
        for var in self.lista_checkbox_vars.values():
            var.set(val)

    def obtener_emails_cc(self):
        emails_cc = []
        for email, var in self.lista_checkbox_vars.items():
            if var.get():
                emails_cc.append(email)
        return emails_cc

    def cargar_plantilla_usuario(self):
        asunto_defecto = "Información Importante"
        cuerpo_defecto = "Escribe el cuerpo del correo aquí."
        firma_defecto = "Atentamente,\n[Tu Nombre/Empresa]"
        formato_defecto = "marco"

        if os.path.exists(ARCHIVO_PLANTILLA) and self.email_remitente:
            try:
                with open(ARCHIVO_PLANTILLA, "r", encoding="utf-8") as f:
                    datos_totales = json.load(f)
                    user_key = self.email_remitente.lower().strip()
                    if user_key in datos_totales:
                        datos_user = datos_totales[user_key]
                        asunto_defecto = datos_user.get("asunto", asunto_defecto)
                        cuerpo_defecto = datos_user.get("cuerpo", cuerpo_defecto)
                        firma_defecto = datos_user.get("firma", firma_defecto)
                        formato_defecto = datos_user.get("formato", formato_defecto)
                    elif "asunto" in datos_totales and "cuerpo" in datos_totales:
                        asunto_defecto = datos_totales.get("asunto", asunto_defecto)
                        cuerpo_defecto = datos_totales.get("cuerpo", cuerpo_defecto)
                        firma_defecto = datos_totales.get("firma", firma_defecto)
                        formato_defecto = datos_totales.get("formato", formato_defecto)
            except Exception as e:
                print("Error al cargar plantilla por usuario:", e)

        if hasattr(self, 'entry_asunto') and self.entry_asunto.winfo_exists():
            self.entry_asunto.delete(0, tk.END)
            self.entry_asunto.insert(0, asunto_defecto)
            
        if hasattr(self, 'text_cuerpo') and self.text_cuerpo.winfo_exists():
            self.text_cuerpo.delete("1.0", tk.END)
            self.text_cuerpo.insert("1.0", cuerpo_defecto)

        if hasattr(self, 'text_firma') and self.text_firma.winfo_exists():
            self.text_firma.delete("1.0", tk.END)
            self.text_firma.insert("1.0", firma_defecto)

        if hasattr(self, 'var_formato_email'):
            self.var_formato_email.set(formato_defecto)

    def guardar_plantilla_actual(self):
        asunto = self.entry_asunto.get()
        cuerpo = self.text_cuerpo.get("1.0", tk.END).strip()
        firma = self.text_firma.get("1.0", tk.END).strip()
        formato = self.var_formato_email.get() if hasattr(self, 'var_formato_email') else "marco"
        try:
            datos_totales = {}
            if os.path.exists(ARCHIVO_PLANTILLA):
                try:
                    with open(ARCHIVO_PLANTILLA, "r", encoding="utf-8") as f:
                        datos_totales = json.load(f)
                        if "asunto" in datos_totales and "cuerpo" in datos_totales:
                            datos_totales = {}
                except Exception:
                    pass
            
            if self.email_remitente:
                user_key = self.email_remitente.lower().strip()
                datos_totales[user_key] = {
                    "asunto": asunto,
                    "cuerpo": cuerpo,
                    "firma": firma,
                    "formato": formato
                }
                with open(ARCHIVO_PLANTILLA, "w", encoding="utf-8") as f:
                    json.dump(datos_totales, f, ensure_ascii=False, indent=4)
        except Exception as e:
            print("Error al guardar plantilla por usuario:", e)

    def guardar_plantilla_y_cerrar(self):
        self.guardar_plantilla_actual()
        self.root.destroy()

    def cambiar_de_cuenta(self):
        self.guardar_plantilla_actual()
        self.root.withdraw()
        
        login = VentanaLogin(self.root, es_cambio=True)
        self.root.wait_window(login.ventana)
        
        if login.email_usuario:
            self.email_remitente = login.email_usuario
            self.passwd_remitente = login.passwd_usuario
            self.host_remitente = login.host_usuario
            self.user_remitente = login.user_usuario
            
            self.lbl_usuario_activo.config(text=f"Conectado como: {self.email_remitente}")
            
            self.cargar_plantilla_usuario()
            self.cargar_check_usuarios()
            
        self.root.deiconify()


if __name__ == "__main__":
    root = tk.Tk()
    
    configurar_tema_moderno(root)
    
    root.withdraw()  

    icon_path = os.path.join(getattr(sys, '_MEIPASS', SCRIPT_DIR), "logoMas.ico")
    if os.path.exists(icon_path):
        try:
            root.iconbitmap(icon_path)
        except Exception:
            try:
                img = Image.open(icon_path)
                photo = ImageTk.PhotoImage(img)
                root.iconphoto(True, photo)
            except Exception:
                pass

    login = VentanaLogin(root)

    root.wait_window(login.ventana)

    if login.email_usuario:
        root.deiconify()
        app = AppCongresos(
            root,
            email_login=login.email_usuario,
            passwd_login=login.passwd_usuario,
            host_login=login.host_usuario,
            user_login=login.user_usuario
        )
        root.mainloop()
